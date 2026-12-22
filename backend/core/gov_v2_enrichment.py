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
from requests.adapters import HTTPAdapter

try:
    from core.ttl_cache import BoundedTTLCache
except ImportError:
    from ttl_cache import BoundedTTLCache

COMPRAS_GOV_API_BASE = "https://dadosabertos.compras.gov.br"
_HEADERS = {
    "Accept": "application/json",
    "User-Agent": "GovTech-NLLC-Enrichment/2.0 (Lei 14.133/2021)",
}

# Sessão HTTP persistente com pool de conexões keep-alive (reduz latência TLS em ~50%)
_SESSION = requests.Session()
_ADAPTER = HTTPAdapter(pool_connections=16, pool_maxsize=16)
_SESSION.mount("https://", _ADAPTER)
_SESSION.mount("http://", _ADAPTER)
_SESSION.headers.update(_HEADERS)

_nd_cache = BoundedTTLCache(maxsize=1024, ttl_seconds=12 * 3600)
_sicaf_cache = BoundedTTLCache(maxsize=1024, ttl_seconds=6 * 3600)
_arp_saldo_cache = BoundedTTLCache(maxsize=512, ttl_seconds=1800)
_pgc_cache = BoundedTTLCache(maxsize=256, ttl_seconds=1800)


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
            r = _SESSION.get(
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
            r_item = _SESSION.get(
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
                r_nd = _SESSION.get(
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
        r = _SESSION.get(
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


def fetch_arp_saldo_e_caronas(
    numero_ata: str,
    unidade_gerenciadora: str,
    numero_item: Optional[str] = None,
    timeout: float = 8.0,
) -> Dict[str, Any]:
    """
    BLOCO B (ITEM 7): Consulta sob demanda saldos de empenho, unidades participantes e adesões ("caronas")
    de uma Ata de Registro de Preços (ARP) via API Compras.gov.br v2.0 (Jan/2026):
      - /modulo-arp/4_consultarEmpenhosSaldoItem
      - /modulo-arp/5_consultarAdesoesItem
      - /modulo-arp/3_consultarUnidadesItem
    """
    ata_clean = str(numero_ata or "").strip()
    uasg_clean = re.sub(r"\D", "", str(unidade_gerenciadora or ""))[:6]
    item_clean = re.sub(r"\D", "", str(numero_item or ""))

    if not ata_clean or len(uasg_clean) < 5:
        return {
            "status": "INVALID_PARAMS",
            "message": "Informe o número da Ata e a UASG gerenciadora (6 dígitos).",
        }

    cache_key = f"ARP:{uasg_clean}:{ata_clean}:{item_clean}"
    cached = _arp_saldo_cache.get(cache_key)
    if cached is not None:
        return cached

    empenhos: List[Dict[str, Any]] = []
    adesoes: List[Dict[str, Any]] = []
    unidades: List[Dict[str, Any]] = []

    try:
        r_emp = _SESSION.get(
            f"{COMPRAS_GOV_API_BASE}/modulo-arp/4_consultarEmpenhosSaldoItem",
            params={
                "numeroAta": ata_clean,
                "unidadeGerenciadora": uasg_clean,
                "pagina": 1,
                "tamanhoPagina": 50,
            },
            headers=_HEADERS,
            timeout=timeout,
        )
        if r_emp.status_code == 200:
            empenhos = r_emp.json().get("resultado") or []
    except Exception:
        pass

    try:
        r_unid = _SESSION.get(
            f"{COMPRAS_GOV_API_BASE}/modulo-arp/3_consultarUnidadesItem",
            params={
                "numeroAta": ata_clean,
                "unidadeGerenciadora": uasg_clean,
                "pagina": 1,
                "tamanhoPagina": 50,
            },
            headers=_HEADERS,
            timeout=timeout,
        )
        if r_unid.status_code == 200:
            unidades = r_unid.json().get("resultado") or []
    except Exception:
        pass

    if item_clean:
        try:
            r_ad = _SESSION.get(
                f"{COMPRAS_GOV_API_BASE}/modulo-arp/5_consultarAdesoesItem",
                params={
                    "numeroAta": ata_clean,
                    "unidadeGerenciadora": uasg_clean,
                    "numeroItem": item_clean,
                    "pagina": 1,
                    "tamanhoPagina": 50,
                },
                headers=_HEADERS,
                timeout=timeout,
            )
            if r_ad.status_code == 200:
                adesoes = r_ad.json().get("resultado") or []
        except Exception:
            pass

    qtd_registrada = sum(float(u.get("quantidadeRegistrada") or u.get("quantidadeHomologada") or 0) for u in unidades)
    qtd_empenhada = sum(float(e.get("quantidadeEmpenhada") or 0) for e in empenhos)
    saldo_empenho = sum(float(e.get("saldoEmpenho") or e.get("quantidadeSaldo") or 0) for e in empenhos)
    qtd_aderida = sum(float(a.get("quantidadeSolicitada") or a.get("quantidadeAprovada") or 0) for a in adesoes)

    # Limites legais Art. 86, §§ 4º e 5º da Lei nº 14.133/2021 (50% por órgão / 200% global)
    limite_por_orgao = round(qtd_registrada * 0.5, 2) if qtd_registrada > 0 else None
    limite_global_carona = round(qtd_registrada * 2.0, 2) if qtd_registrada > 0 else None
    saldo_global_carona = round(max(0.0, limite_global_carona - qtd_aderida), 2) if limite_global_carona is not None else None

    out = {
        "status": "SUCCESS" if (empenhos or unidades or adesoes) else "NO_DATA",
        "numero_ata": ata_clean,
        "unidade_gerenciadora": uasg_clean,
        "numero_item": item_clean or None,
        "resumo": {
            "total_unidades": len(unidades),
            "total_empenhos": len(empenhos),
            "total_adesoes_carona": len(adesoes),
            "qtd_registrada": round(qtd_registrada, 2),
            "qtd_empenhada": round(qtd_empenhada, 2),
            "saldo_empenho": round(saldo_empenho, 2),
            "qtd_aderida_carona": round(qtd_aderida, 2),
            "limite_50pct_por_orgao": limite_por_orgao,
            "limite_200pct_global": limite_global_carona,
            "saldo_global_carona": saldo_global_carona,
        },
        "unidades": unidades[:20],
        "empenhos": empenhos[:20],
        "adesoes": adesoes[:20],
        "base_legal": "Art. 86, §§ 4º e 5º da Lei nº 14.133/2021 (50% por órgão não participante; 200% limite global de adesões).",
        "source": "API Dados Abertos Compras.gov.br v2.0 (Módulo ARP)",
    }
    _arp_saldo_cache.set(cache_key, out)
    return out


def fetch_pgc_items_by_uasg(
    codigo_uasg: str,
    ano_pca: int = 2026,
    orgao_override: str = "",
    timeout: float = 8.0,
) -> Dict[str, Any]:
    """
    BLOCO B (ITEM 8): Resolve a UASG via `/modulo-uasg/1_consultarUasg` e importa itens planejados
    do Plano de Contratações Anual (PCA/PGC) via `/modulo-pgc/1_consultarPgcDetalhe`
    prontos para carga em bloco no Passo 1 (Montar o Lote).
    """
    uasg = re.sub(r"\D", "", str(codigo_uasg or ""))[:6]
    ano = max(2023, min(int(ano_pca or 2026), 2030))
    if len(uasg) < 5:
        return {"status": "ERROR", "error": "Informe um código UASG válido (6 dígitos, ex.: 782340).", "items": []}

    cache_key = f"PGC:{uasg}:{ano}:{orgao_override}"
    cached = _pgc_cache.get(cache_key)
    if cached is not None:
        return cached

    uasg_info: Dict[str, Any] = {"codigo_uasg": uasg, "nome_uasg": "", "uf": "", "codigo_orgao": ""}
    candidate_orgaos: List[str] = []
    if orgao_override and str(orgao_override).strip().isdigit():
        candidate_orgaos.append(str(orgao_override).strip())

    try:
        r_u = _SESSION.get(
            f"{COMPRAS_GOV_API_BASE}/modulo-uasg/1_consultarUasg",
            params={"codigoUasg": uasg, "statusUasg": "true", "pagina": 1},
            headers=_HEADERS,
            timeout=timeout,
        )
        if r_u.status_code == 200:
            rows_u = r_u.json().get("resultado") or []
            if rows_u:
                u0 = rows_u[0]
                uasg_info["nome_uasg"] = str(u0.get("nomeUasg") or "").strip()
                uasg_info["uf"] = str(u0.get("siglaUf") or "").strip()
                cod_org = str(u0.get("codigoOrgao") or "").strip()
                uasg_info["codigo_orgao"] = cod_org
                if cod_org and cod_org not in candidate_orgaos:
                    candidate_orgaos.append(cod_org)
                cod_sup = str(u0.get("codigoOrgaoSuperior") or "").strip()
                if cod_sup and cod_sup not in candidate_orgaos:
                    candidate_orgaos.append(cod_sup)
    except Exception:
        pass

    # Fallback para Marinha / Defesa se a UASG começar com 7 (padrão OM da Marinha)
    if uasg.startswith("7"):
        for fallback_org in ("52131", "52000"):
            if fallback_org not in candidate_orgaos:
                candidate_orgaos.append(fallback_org)

    raw_rows: List[Dict[str, Any]] = []
    used_orgao = ""
    for org_code in candidate_orgaos[:3]:
        try:
            r_pgc = _SESSION.get(
                f"{COMPRAS_GOV_API_BASE}/modulo-pgc/1_consultarPgcDetalhe",
                params={
                    "orgao": org_code,
                    "anoPcaProjetoCompra": ano,
                    "codigoUasg": uasg,
                    "pagina": 1,
                    "tamanhoPagina": 100,
                },
                headers=_HEADERS,
                timeout=timeout,
            )
            if r_pgc.status_code == 200:
                res_list = r_pgc.json().get("resultado") or []
                if res_list:
                    raw_rows = res_list
                    used_orgao = org_code
                    break
        except Exception:
            continue

    items_out: List[Dict[str, Any]] = []
    seen_codes: set = set()
    for row in raw_rows:
        cod_raw = str(
            row.get("codigoItem") or row.get("codigoCatalogo") or row.get("codigoPdm") or ""
        ).strip()
        cod_digits = re.sub(r"\D", "", cod_raw)
        if not cod_digits or not cod_digits.isdigit():
            continue
        code_int = int(cod_digits)
        if code_int <= 0 or code_int in seen_codes:
            continue
        seen_codes.add(code_int)

        cat_raw = str(row.get("categoriaItemPcaNome") or row.get("tipoItem") or "MATERIAL").upper()
        itype = "SERVICO" if ("SERVI" in cat_raw or cat_raw == "S") else "MATERIAL"
        desc = str(row.get("descricaoItem") or row.get("descricao") or f"Item PGC {code_int}").strip()[:300]
        unit = str(row.get("unidadeFornecimento") or row.get("unidadeMedida") or "UN").strip().upper()[:30]
        try:
            qty = max(1.0, float(row.get("quantidadeEstimada") or row.get("quantidade") or 1))
        except (TypeError, ValueError):
            qty = 1.0

        items_out.append({
            "code": code_int,
            "type": itype,
            "description": desc,
            "unit": unit or "UN",
            "qty": qty,
            "selected": True,
        })

    out = {
        "status": "SUCCESS" if items_out else "NO_DATA",
        "uasg": uasg_info,
        "ano_pca": ano,
        "orgao_consultado": used_orgao or (candidate_orgaos[0] if candidate_orgaos else ""),
        "total_imported": len(items_out),
        "items": items_out[:200],
        "message": (
            f"{len(items_out)} item(ns) localizado(s) no PCA/PGC {ano} da UASG {uasg}"
            + (f" ({uasg_info['nome_uasg']})" if uasg_info.get("nome_uasg") else "")
            if items_out
            else f"Nenhum item aberto localizado no PCA/PGC {ano} para a UASG {uasg}"
            + (f" ({uasg_info['nome_uasg']})" if uasg_info.get("nome_uasg") else "")
            + ". Algumas OMs publicam o PGC consolidado no órgão central ou ainda não enviaram o exercício."
        ),
        "source": "API Dados Abertos Compras.gov.br v2.0 (Módulo PGC + UASG)",
    }
    _pgc_cache.set(cache_key, out)
    return out

