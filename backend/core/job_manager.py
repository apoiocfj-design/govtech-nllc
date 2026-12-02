# -*- coding: utf-8 -*-
"""
GERENCIADOR DE FILA ASSÍNCRONA DE JOBS E STREAMING EM DISCO (ENTERPRISE)
========================================================================
Elimina completamente erros HTTP 502/504 (Gateway Timeout), condições TOCTOU
e OOM (Error 137) em lotes médios, grandes e extremos (50, 150, 300+ itens):
1. File Jobs (`submit_file_job`): escreve pacotes .ZIP grandes direto em disco
   com contagem de referência (`active_downloads`) durante o streaming HTTP.
2. JSON Jobs (`submit_json_job`): executa pesquisas em lote pesadas (`batch-research`)
   em background com progresso real item a item, gravando o JSON resultante em disco
   temporário para consumo O(1) RAM.
3. Temp Blob Store (`store_temp_blob` / `get_temp_blob`): guarda PDFs originais
   importados em disco (TTL 45 min), evitando manter ou reenviar dezenas de MB em Base64.
"""

from __future__ import annotations

import json
import os
import tempfile
import threading
import time
import uuid
from concurrent.futures import ThreadPoolExecutor
from contextlib import contextmanager
from typing import Any, Callable, Dict, Iterator, Optional


class BatchJobManager:
    """Gerenciador thread-safe de tarefas pesadas em background com limpeza segura (TTL + refcount)."""

    def __init__(
        self,
        max_workers: int = 2,
        ttl_seconds: int = 1800,
        max_jobs: int = 24,
        max_active_jobs: int = 10,
    ):
        self._lock = threading.Lock()
        self._jobs: Dict[str, Dict[str, Any]] = {}
        self._blobs: Dict[str, Dict[str, Any]] = {}
        self._executor = ThreadPoolExecutor(max_workers=max_workers, thread_name_prefix="govtech-job")
        self._ttl_seconds = ttl_seconds
        self._max_jobs = max_jobs
        self._max_active_jobs = max_active_jobs

    def _safe_unlink(self, path: Optional[str]) -> None:
        if not path:
            return
        try:
            if os.path.exists(path):
                os.remove(path)
        except OSError:
            pass

    def _cleanup_expired_locked(self) -> None:
        now = time.time()
        to_delete = []
        for jid, info in self._jobs.items():
            if info.get("active_downloads", 0) > 0:
                continue
            age = now - info.get("updated_at", now)
            if info.get("status") in ("done", "error") and age > self._ttl_seconds:
                to_delete.append(jid)

        if len(self._jobs) - len(to_delete) > self._max_jobs:
            finished = [
                (info.get("updated_at", 0), jid)
                for jid, info in self._jobs.items()
                if jid not in to_delete
                and info.get("status") in ("done", "error")
                and info.get("active_downloads", 0) == 0
            ]
            finished.sort()
            excess = (len(self._jobs) - len(to_delete)) - self._max_jobs
            for _, jid in finished[:max(0, excess)]:
                to_delete.append(jid)

        for jid in to_delete:
            info = self._jobs.pop(jid, None)
            if info:
                self._safe_unlink(info.get("file_path"))

        # Limpeza de blobs temporários (ex.: PDF original Compras.gov.br)
        blob_del = [
            bid for bid, b in self._blobs.items()
            if now - b.get("created_at", now) > 2700
        ]
        if len(self._blobs) - len(blob_del) > 16:
            oldest_blobs = sorted(
                ((b.get("created_at", 0), bid) for bid, b in self._blobs.items() if bid not in blob_del)
            )
            for _, bid in oldest_blobs[: max(0, (len(self._blobs) - len(blob_del)) - 16)]:
                blob_del.append(bid)
        for bid in blob_del:
            b = self._blobs.pop(bid, None)
            if b:
                self._safe_unlink(b.get("path"))

    def store_temp_blob(self, content: bytes, filename: str = "documento.pdf") -> str:
        """Salva um binário temporário em disco e devolve um token curto."""
        token = f"blob_{uuid.uuid4().hex[:20]}"
        fd, tmp_path = tempfile.mkstemp(prefix="govtech_blob_", suffix=".bin")
        with os.fdopen(fd, "wb") as f:
            f.write(content)
        with self._lock:
            self._cleanup_expired_locked()
            self._blobs[token] = {
                "path": tmp_path,
                "filename": filename,
                "size": len(content),
                "created_at": time.time(),
            }
        return token

    def get_temp_blob(self, token: str) -> Optional[tuple[bytes, str]]:
        """Recupera (bytes, filename) de um blob salvo em disco."""
        if not token:
            return None
        with self._lock:
            b = self._blobs.get(token)
            if not b:
                return None
            path = b.get("path")
            fname = b.get("filename") or "documento.pdf"
            b["created_at"] = time.time()
        if not path or not os.path.exists(path):
            return None
        try:
            with open(path, "rb") as f:
                return f.read(), fname
        except OSError:
            return None

    def _check_capacity_locked(self) -> None:
        active = sum(1 for j in self._jobs.values() if j.get("status") in ("queued", "running"))
        if active >= self._max_active_jobs:
            raise RuntimeError(
                f"Fila de processamento ocupada ({active} tarefas simultâneas em execução). "
                "Aguarde alguns segundos e tente novamente."
            )

    def submit_file_job(
        self,
        kind: str,
        filename: str,
        content_type: str,
        total_items: int,
        worker_fn: Callable[[str, Callable[[int, int, str], None]], str],
    ) -> Dict[str, Any]:
        with self._lock:
            self._cleanup_expired_locked()
            self._check_capacity_locked()

        job_id = f"job_{uuid.uuid4().hex[:16]}"
        fd, tmp_path = tempfile.mkstemp(prefix=f"govtech_{kind}_", suffix=".tmp")
        os.close(fd)

        now = time.time()
        record: Dict[str, Any] = {
            "job_id": job_id,
            "kind": kind,
            "job_mode": "file",
            "status": "queued",
            "percent": 0,
            "done_steps": 0,
            "total_steps": max(1, total_items),
            "total_items": total_items,
            "stage": "Na fila de processamento assíncrono...",
            "created_at": now,
            "updated_at": now,
            "finished_at": None,
            "file_path": tmp_path,
            "filename": filename,
            "content_type": content_type,
            "file_size": 0,
            "active_downloads": 0,
            "error": None,
        }

        with self._lock:
            self._jobs[job_id] = record

        def _progress_cb(done: int, total: int, stage: str) -> None:
            pct = int(round((done / max(1, total)) * 100)) if total > 0 else 0
            pct = max(0, min(99, pct))
            with self._lock:
                j = self._jobs.get(job_id)
                if j and j["status"] in ("queued", "running"):
                    j["status"] = "running"
                    j["done_steps"] = done
                    j["total_steps"] = max(1, total)
                    j["percent"] = pct
                    j["stage"] = stage
                    j["updated_at"] = time.time()

        def _run() -> None:
            with self._lock:
                j = self._jobs.get(job_id)
                if j:
                    j["status"] = "running"
                    j["stage"] = "Iniciando motor de consolidação em alta performance..."
                    j["updated_at"] = time.time()
            try:
                out_path = worker_fn(tmp_path, _progress_cb)
                fsize = os.path.getsize(out_path) if os.path.exists(out_path) else 0
                with self._lock:
                    j = self._jobs.get(job_id)
                    if j:
                        j["status"] = "done"
                        j["percent"] = 100
                        j["done_steps"] = j["total_steps"]
                        j["stage"] = "Arquivo pronto para download!"
                        j["file_path"] = out_path
                        j["file_size"] = fsize
                        j["finished_at"] = time.time()
                        j["updated_at"] = time.time()
            except Exception as exc:
                self._safe_unlink(tmp_path)
                with self._lock:
                    j = self._jobs.get(job_id)
                    if j:
                        j["status"] = "error"
                        j["error"] = str(exc)
                        j["stage"] = f"Erro no processamento: {exc}"
                        j["finished_at"] = time.time()
                        j["updated_at"] = time.time()

        self._executor.submit(_run)
        return self.get_status(job_id) or {}

    def submit_json_job(
        self,
        kind: str,
        total_items: int,
        worker_fn: Callable[[Callable[[int, int, str], None]], Dict[str, Any]],
    ) -> Dict[str, Any]:
        """Executa job assíncrono que retorna um payload JSON grande (gravado em disco p/ poupar RAM)."""
        with self._lock:
            self._cleanup_expired_locked()
            self._check_capacity_locked()

        job_id = f"job_{uuid.uuid4().hex[:16]}"
        fd, tmp_path = tempfile.mkstemp(prefix=f"govtech_{kind}_", suffix=".json")
        os.close(fd)

        now = time.time()
        record: Dict[str, Any] = {
            "job_id": job_id,
            "kind": kind,
            "job_mode": "json",
            "status": "queued",
            "percent": 0,
            "done_steps": 0,
            "total_steps": max(1, total_items),
            "total_items": total_items,
            "stage": "Iniciando pesquisa paralela em lote...",
            "created_at": now,
            "updated_at": now,
            "finished_at": None,
            "file_path": tmp_path,
            "filename": f"{kind}.json",
            "content_type": "application/json; charset=utf-8",
            "file_size": 0,
            "active_downloads": 0,
            "error": None,
        }

        with self._lock:
            self._jobs[job_id] = record

        def _progress_cb(done: int, total: int, stage: str) -> None:
            pct = int(round((done / max(1, total)) * 100)) if total > 0 else 0
            pct = max(0, min(99, pct))
            with self._lock:
                j = self._jobs.get(job_id)
                if j and j["status"] in ("queued", "running"):
                    j["status"] = "running"
                    j["done_steps"] = done
                    j["total_steps"] = max(1, total)
                    j["percent"] = pct
                    j["stage"] = stage
                    j["updated_at"] = time.time()

        def _run() -> None:
            with self._lock:
                j = self._jobs.get(job_id)
                if j:
                    j["status"] = "running"
                    j["updated_at"] = time.time()
            try:
                result_dict = worker_fn(_progress_cb)
                with open(tmp_path, "w", encoding="utf-8") as f:
                    json.dump(result_dict, f, ensure_ascii=False, separators=(",", ":"))
                del result_dict
                fsize = os.path.getsize(tmp_path) if os.path.exists(tmp_path) else 0
                with self._lock:
                    j = self._jobs.get(job_id)
                    if j:
                        j["status"] = "done"
                        j["percent"] = 100
                        j["done_steps"] = j["total_steps"]
                        j["stage"] = "Pesquisa concluída!"
                        j["file_size"] = fsize
                        j["finished_at"] = time.time()
                        j["updated_at"] = time.time()
            except Exception as exc:
                self._safe_unlink(tmp_path)
                with self._lock:
                    j = self._jobs.get(job_id)
                    if j:
                        j["status"] = "error"
                        j["error"] = str(exc)
                        j["stage"] = f"Erro na pesquisa: {exc}"
                        j["finished_at"] = time.time()
                        j["updated_at"] = time.time()

        self._executor.submit(_run)
        return self.get_status(job_id) or {}

    def get_status(self, job_id: str) -> Optional[Dict[str, Any]]:
        with self._lock:
            j = self._jobs.get(job_id)
            if not j:
                return None
            elapsed = round((j["finished_at"] or time.time()) - j["created_at"], 2)
            return {
                "job_id": j["job_id"],
                "kind": j["kind"],
                "job_mode": j.get("job_mode", "file"),
                "status": j["status"],
                "percent": j["percent"],
                "done_steps": j["done_steps"],
                "total_steps": j["total_steps"],
                "total_items": j["total_items"],
                "stage": j["stage"],
                "filename": j["filename"],
                "file_size": j["file_size"],
                "elapsed_sec": elapsed,
                "error": j["error"],
            }

    @contextmanager
    def checkout_download(self, job_id: str) -> Iterator[Optional[Dict[str, Any]]]:
        """Protege o arquivo do job contra remoção por TTL/LRU enquanto o streaming HTTP está ativo."""
        info_out: Optional[Dict[str, Any]] = None
        with self._lock:
            j = self._jobs.get(job_id)
            if j and j["status"] == "done" and j.get("file_path") and os.path.exists(j["file_path"]):
                j["active_downloads"] = j.get("active_downloads", 0) + 1
                j["updated_at"] = time.time()
                info_out = {
                    "file_path": j["file_path"],
                    "filename": j["filename"],
                    "content_type": j["content_type"],
                    "file_size": os.path.getsize(j["file_path"]),
                }
        try:
            yield info_out
        finally:
            if info_out is not None:
                with self._lock:
                    j = self._jobs.get(job_id)
                    if j:
                        j["active_downloads"] = max(0, j.get("active_downloads", 1) - 1)
                        j["updated_at"] = time.time()

    def get_download_info(self, job_id: str) -> Optional[Dict[str, Any]]:
        with self._lock:
            j = self._jobs.get(job_id)
            if not j or j["status"] != "done":
                return None
            if not j.get("file_path") or not os.path.exists(j["file_path"]):
                return None
            j["updated_at"] = time.time()
            return {
                "file_path": j["file_path"],
                "filename": j["filename"],
                "content_type": j["content_type"],
                "file_size": os.path.getsize(j["file_path"]),
            }


batch_job_manager = BatchJobManager(max_workers=2, ttl_seconds=1800, max_jobs=24, max_active_jobs=10)
