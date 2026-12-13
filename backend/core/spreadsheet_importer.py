# -*- coding: utf-8 -*-
"""
IMPORTADOR DE PLANILHAS (.XLSX / .CSV) PARA MONTAGEM DE LOTE EM ESCALA
Lê planilhas de setores requisitantes (DFD / TR / Mapa de Demandas) em modo
streaming (`read_only=True` no openpyxl para consumo O(1) de RAM), detectando
automaticamente a linha de cabeçalho e as colunas de Código CATMAT/CATSER,
Descrição, Unidade e Quantidade, e resolvendo descrições oficiais no Catálogo CNBS.
"""

from __future__ import annotations

import csv
import io
import re
import unicodedata
from typing import Any, Dict, List, Optional, Tuple

import openpyxl


def _norm_hdr(val: Any) -> str:
    txt = str(val or "").strip()
    nfkd = unicodedata.normalize("NFKD", txt)
    return "".join(c for c in nfkd if not unicodedata.combining(c)).lower()


def _parse_qty(val: Any) -> float:
    if isinstance(val, (int, float)):
        return max(1.0, float(val))
    s = re.sub(r"[^\d,\.]", "", str(val or "").strip())
    if not s:
        return 1.0
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        v = float(s)
        return max(1.0, v) if v > 0 else 1.0
    except ValueError:
        return 1.0


def _detect_columns(rows: List[List[Any]]) -> Tuple[int, Dict[str, int]]:
    """Identifica o índice da linha de cabeçalho e o mapa de colunas (incluindo CSV do Pesquisa de Preços LITE)."""
    code_keys = (
        "catmat", "catser", "codigo do item", "codigo catmat", "codigo catser",
        "codigo", "cod", "br", "siasg", "item catalogo",
    )
    desc_keys = (
        "descricao do item", "descricao detalhada", "descricao", "especificacao",
        "objeto", "item", "material", "servico", "nome",
    )
    unit_keys = ("unidade de fornecimento", "unid", "unidade", "und", "u.m", "medida", "fornecimento")
    qty_keys = ("quantidade estimada", "qtd", "qtde", "quant", "quantidade", "total un", "demanda")
    type_keys = ("tipo do item", "tipo", "natureza", "classe")

    for r_idx, row in enumerate(rows[:15]):
        norm_cells = [_norm_hdr(c) for c in row]
        col_map: Dict[str, int] = {}
        for c_idx, cell in enumerate(norm_cells):
            if not cell:
                continue
            if "code" not in col_map and any(k in cell for k in code_keys):
                col_map["code"] = c_idx
            elif "qty" not in col_map and any(k in cell for k in qty_keys):
                col_map["qty"] = c_idx
            elif "unit" not in col_map and any(k in cell for k in unit_keys):
                col_map["unit"] = c_idx
            elif "type" not in col_map and any(k == cell or cell.startswith(k) for k in type_keys):
                col_map["type"] = c_idx
            elif "desc" not in col_map and any(k in cell for k in desc_keys):
                col_map["desc"] = c_idx
        if "code" in col_map or ("desc" in col_map and ("qty" in col_map or "unit" in col_map)):
            return r_idx + 1, col_map

    # Sem cabeçalho explícito: assume colunas [0]=código ou desc, [1]=qtd/desc, [2]=unid
    return 0, {}


def parse_batch_spreadsheet(
    file_bytes: bytes,
    filename: str,
    catalog_engine: Any = None,
    max_rows: int = 500,
) -> Dict[str, Any]:
    """Lê .xlsx ou .csv e retorna lista normalizada pronta para popular o Lote."""
    if not file_bytes:
        raise ValueError("Planilha vazia.")

    fname_l = (filename or "").lower()
    raw_rows: List[List[Any]] = []

    if fname_l.endswith(".csv") or fname_l.endswith(".txt"):
        text = None
        for enc in ("utf-8-sig", "latin-1", "cp1252"):
            try:
                text = file_bytes.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            text = file_bytes.decode("utf-8", errors="ignore")
        sample = text[:2048]
        delim = ";" if sample.count(";") >= sample.count(",") else ","
        if "\t" in sample and sample.count("\t") > max(sample.count(";"), sample.count(",")):
            delim = "\t"
        reader = csv.reader(io.StringIO(text), delimiter=delim)
        for idx_r, row in enumerate(reader):
            if idx_r >= max_rows + 20:
                break
            if any(str(c or "").strip() for c in row):
                raw_rows.append(row)
    else:
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
        try:
            ws = wb.active
            for idx_r, row in enumerate(ws.iter_rows(values_only=True)):
                if idx_r >= max_rows + 20:
                    break
                row_list = list(row)
                if any(c is not None and str(c).strip() for c in row_list):
                    raw_rows.append(row_list)
        finally:
            wb.close()

    if not raw_rows:
        raise ValueError("Nenhuma linha com dados encontrada na planilha.")

    start_row, col_map = _detect_columns(raw_rows)
    extracted: List[Dict[str, Any]] = []

    for row in raw_rows[start_row : start_row + max_rows]:
        code_val: Optional[int] = None
        desc_val = ""
        unit_val = "UN"
        qty_val = 1.0
        item_type = "MATERIAL"

        if col_map:
            if "code" in col_map and col_map["code"] < len(row):
                digits = re.sub(r"\D", "", str(row[col_map["code"]] or ""))
                if 3 <= len(digits) <= 8:
                    code_val = int(digits)
            if "desc" in col_map and col_map["desc"] < len(row):
                desc_val = re.sub(r"\s+", " ", str(row[col_map["desc"]] or "")).strip()
            if "unit" in col_map and col_map["unit"] < len(row):
                u_raw = str(row[col_map["unit"]] or "").strip().upper()
                if u_raw and len(u_raw) <= 15:
                    unit_val = u_raw
            if "qty" in col_map and col_map["qty"] < len(row):
                qty_val = _parse_qty(row[col_map["qty"]])
            if "type" in col_map and col_map["type"] < len(row):
                t_raw = str(row[col_map["type"]] or "").strip().upper()
                if "SERV" in t_raw or "CATSER" in t_raw:
                    item_type = "SERVICO"
        else:
            # Modo sem cabeçalho: busca 1º código numérico 4-8 dígitos na linha
            for c in row:
                s = str(c or "").strip()
                if not s:
                    continue
                if code_val is None and re.fullmatch(r"\d{4,8}", s):
                    code_val = int(s)
                elif len(s) > 8 and not desc_val:
                    desc_val = re.sub(r"\s+", " ", s)
                elif re.fullmatch(r"\d+(?:[.,]\d+)?", s) and qty_val == 1.0:
                    qty_val = _parse_qty(s)
                elif re.fullmatch(r"[A-Za-zÀ-ÿ]{1,8}", s) and unit_val == "UN":
                    unit_val = s.upper()

        # Se não tem código mas a descrição começa com "613323 - ..."
        if code_val is None and desc_val:
            m_c = re.match(r"^(\d{4,8})\s*[-–]\s*(.+)$", desc_val)
            if m_c:
                code_val = int(m_c.group(1))
                desc_val = m_c.group(2).strip()

        # Se ainda não tem código, tenta resolver via catálogo CNBS pela descrição
        if code_val is None and desc_val and catalog_engine is not None:
            try:
                res = catalog_engine.search(desc_val[:80], item_type="ALL", limit=1)
                hits = (res or {}).get("results") or []
                if hits:
                    code_val = int(hits[0].get("codigo") or 0) or None
                    item_type = str(hits[0].get("item_type") or item_type).upper()
                    if not desc_val:
                        desc_val = str(hits[0].get("descricao") or "")
            except Exception:
                pass
        elif code_val is not None and (not desc_val or len(desc_val) < 6) and catalog_engine is not None:
            try:
                res = catalog_engine.search(str(code_val), item_type="ALL", limit=1)
                hits = (res or {}).get("results") or []
                if hits:
                    desc_val = str(hits[0].get("descricao") or desc_val)
                    item_type = str(hits[0].get("item_type") or item_type).upper()
            except Exception:
                pass

        if code_val is None:
            continue

        extracted.append({
            "code": code_val,
            "type": item_type,
            "description": desc_val or f"{'CATSER' if item_type == 'SERVICO' else 'CATMAT'} {code_val}",
            "unit": unit_val or "UN",
            "qty": int(qty_val) if float(qty_val).is_integer() else qty_val,
        })

    if not extracted:
        raise ValueError(
            "Nenhum código CATMAT/CATSER ou descrição válida foi reconhecido na planilha. "
            "Verifique se há colunas de Código/CATMAT, Descrição, Unidade e Quantidade."
        )

    return {
        "status": "SUCCESS",
        "filename": filename,
        "total_imported": len(extracted),
        "items": extracted,
    }
