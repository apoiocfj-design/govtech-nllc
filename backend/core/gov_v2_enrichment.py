# -*- coding: utf-8 -*-
"""
ENRIQUECIMENTO ISOLADO VIA API DE DADOS ABERTOS COMPRAS.GOV.BR v2.0 (FEV/2026)
Módulo 100% isolado (zero impacto em links PNCP, saneamento ou pesquisa principal):
  1. Natureza de Despesa (ND) oficial por CATMAT/PDM ou CATSER:
     - GET /modulo-material/4_consultarItemMaterial (resolve codigoPdm)
     - GET /modulo-material/5_consultarMaterialNaturezaDespesa
     - GET /modulo-servico/8_consultarNaturezaDespesaServico
  2. Dados Oficiais do SICAF (Fornecedor Ativo, Porte, CNAE, Município/UF):
     - GET /modulo-fornecedor/1_consultarFornecedor?cnpj=...&ativo=true
"""

from __future__ import annotations

import re
from typing import Any, Dict, List, Optional

import requests

try:
    from core.ttl_cache import BoundedTTLCache
except ImportError:
    from ttl_cache import BoundedTTLCache

COMPRAS_GOV_API_BASE = "https://dadosabertos.compras.gov.br"
_HEADERS = {
    "Accept": "application/json",
    "User-Agent": "GovTech-NLLC-Enrichment/2.0 (Lei 14.133/2021)",
}

_nd_cache = BoundedTTLCache(maxsize=1024, ttl_seconds=12 * 3600)
_sicaf_cache = BoundedTTLCache(maxsize=1024, ttl_seconds=6 * 3600)


def _format_nd_code(raw_code: str) -> str:
    """Formata código de Natureza de Despesa (ex: '33903017' -> '33.90.30-17' ou '339030')."""
    digits = re.sub(r"\D", "", str(raw_code or ""))
    if len(digits) == 8:
        return f"{digits[0:2]}.{digits[2:4]}.{digits[4:6]}-{digits[6:8]}"
    if len(digits) == 6:
        return f"{digits[0:2]}.{digits[2:4]}.{digits[4:6]}"
    return digits or str(raw_code or "")


def fetch_natureza_despesa(
    catalog_code: int,
    item_type: str = "MATERIAL",
    timeout: float = 6.0,
) -> Dict[str, Any]:
    """
    Consulta a(s) Natureza(s) de Despesa (ND) oficiais vinculadas a um código CATMAT ou CATSER
    na API de Dados Abertos Compras.gov.br v2.0. Nunca lança exceção.
    """
    itype = (item_type or "MATERIAL").strip().upper()
    code_int = int(catalog_code or 0)
    if code_int <= 0:
        return {"status": "NO_DATA", "code": code_int, "item_type": itype, "naturezas": []}

    cache_key = f"ND:{itype}:{code_int}"
    cached = _nd_cache.get(cache_key)
    if cached is not None:
        return cached

    naturezas: List[Dict[str, str]] = []
    seen: set = set()
    pdm_code: Optional[int] = None

    try:
        if itype == "SERVICO":
            r = requests.get(
                f"{COMPRAS_GOV_API_BASE}/modulo-servico/8_consultarNaturezaDespesaServico",
                params={"codigoServico": code_int, "pagina": 1},
                headers=_HEADERS,
                timeout=timeout,
            )
            if r.status_code == 200:
                for row in (r.json().get("resultado") or []):
                    nd_raw = str(row.get("codigoNaturezaDespesa") or "").strip()
                    if nd_raw and nd_raw not in seen:
                        seen.add(nd_raw)
                        naturezas.append({
                            "codigo": nd_raw,
                            "codigo_formatado": _format_nd_code(nd_raw),
                            "nome": str(row.get("nomeNaturezaDespesa") or "").strip(),
                        })
        else:
            # 1. Resolve codigoPdm a partir do codigoItem CATMAT
            r_item = requests.get(
                f"{COMPRAS_GOV_API_BASE}/modulo-material/4_consultarItemMaterial",
                params={"codigoItem": code_int, "pagina": 1},
                headers=_HEADERS,
                timeout=timeout,
            )
            if r_item.status_code == 200:
                rows_item = r_item.json().get("resultado") or []
                if rows_item:
                    pdm_raw = rows_item[0].get("codigoPdm")
                    if pdm_raw is not None:
                        pdm_code = int(pdm_raw)

            if pdm_code:
                r_nd = requests.get(
                    f"{COMPRAS_GOV_API_BASE}/modulo-material/5_consultarMaterialNaturezaDespesa",
                    params={"codigoPdm": pdm_code, "pagina": 1, "tamanhoPagina": 20},
                    headers=_HEADERS,
                    timeout=timeout,
                )
                if r_nd.status_code == 200:
                    for row in (r_nd.json().get("resultado") or []):
                        nd_raw = str(row.get("codigoNaturezaDespesa") or "").strip()
                        if nd_raw and nd_raw not in seen:
                            seen.add(nd_raw)
                            naturezas.append({
                                "codigo": nd_raw,
                                "codigo_formatado": _format_nd_code(nd_raw),
                                "nome": str(row.get("nomeNaturezaDespesa") or "").strip(),
                            })
    except Exception:
        pass

    result = {
        "status": "SUCCESS" if naturezas else "NO_DATA",
        "code": code_int,
        "item_type": itype,
        "codigo_pdm": pdm_code,
        "naturezas": naturezas[:8],
        "source": "API Dados Abertos Compras.gov.br v2.0",
    }
    _nd_cache.set(cache_key, result)
    return result


def fetch_sicaf_supplier_info(cnpj: str, timeout: float = 6.0) -> Dict[str, Any]:
    """
    Consulta dados cadastrais oficiais do fornecedor no SICAF via API Compras.gov.br v2.0
    (`/modulo-fornecedor/1_consultarFornecedor`). Nunca lança exceção.
    """
    digits = re.sub(r"\D", "", str(cnpj or ""))
    if len(digits) != 14:
        return {"status": "INVALID_CNPJ", "ativo_sicaf": None}

    cached = _sicaf_cache.get(digits)
    if cached is not None:
        return cached

    out: Dict[str, Any] = {
        "status": "NOT_FOUND",
        "ativo_sicaf": False,
        "razao_social": "",
        "nome_fantasia": "",
        "porte": "",
        "cnae_codigo": "",
        "cnae_descricao": "",
        "municipio": "",
        "uf": "",
        "natureza_juridica": "",
        "habilitado_licitar": None,
        "source": "SICAF — API Dados Abertos Compras.gov.br v2.0",
    }

    try:
        r = requests.get(
            f"{COMPRAS_GOV_API_BASE}/modulo-fornecedor/1_consultarFornecedor",
            params={"cnpj": digits, "ativo": "true", "pagina": 1, "tamanhoPagina": 10},
            headers=_HEADERS,
            timeout=timeout,
        )
        if r.status_code == 200:
            rows = r.json().get("resultado") or []
            if rows:
                row = rows[0]
                out.update({
                    "status": "FOUND",
                    "ativo_sicaf": bool(row.get("ativo", True)),
                    "razao_social": str(row.get("nomeRazaoSocialFornecedor") or "").strip(),
                    "nome_fantasia": str(row.get("nomeFantasia") or "").strip(),
                    "porte": str(row.get("porteEmpresaNome") or row.get("nomePorteEmpresa") or "").strip(),
                    "cnae_codigo": str(row.get("codigoCnae") or "").strip(),
                    "cnae_descricao": str(row.get("nomeCnae") or "").strip(),
                    "municipio": str(row.get("nomeMunicipio") or "").strip(),
                    "uf": str(row.get("ufSigla") or "").strip(),
                    "natureza_juridica": str(row.get("naturezaJuridicaNome") or "").strip(),
                    "habilitado_licitar": row.get("habilitadoLicitar"),
                })
    except Exception:
        out["status"] = "API_UNAVAILABLE"

    _sicaf_cache.set(digits, out)
    return out
