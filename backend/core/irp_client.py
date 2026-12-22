"""
Cliente de Consulta e Motor de Busca Híbrido para Intenções de Registro de Preços (IRP),
Editais SRP e Atas de Registro de Preços (ARP / Adesão Carona) por Unidade da Federação (UF).
Integrado ao Portal Nacional de Contratações Públicas (PNCP) e Compras.gov.br.
Regulado pela Lei nº 14.133/2021 (Art. 86) e Decreto nº 11.462/2023.
"""

from __future__ import annotations

import re
import time
from datetime import date, datetime, timedelta
from typing import Any, Dict, List, Optional

import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json, text/plain, */*",
    "Referer": "https://pncp.gov.br/app/irp",
    "Origin": "https://pncp.gov.br",
}

try:
    from core.ttl_cache import BoundedTTLCache
except ImportError:
    from ttl_cache import BoundedTTLCache

# Cache em memória Thread-Safe para buscas e detalhes com TTL de 5 minutos
_IRP_SEARCH_CACHE = BoundedTTLCache(maxsize=256, ttl_seconds=300, copy_values=True)
_IRP_DETAIL_CACHE = BoundedTTLCache(maxsize=256, ttl_seconds=300, copy_values=True)
CACHE_TTL_SECONDS = 300

VALID_UFS = {
    "AC", "AL", "AM", "AP", "BA", "CE", "DF", "ES", "GO",
    "MA", "MG", "MS", "MT", "PA", "PB", "PE", "PI", "PR",
    "RJ", "RN", "RO", "RR", "RS", "SC", "SE", "SP", "TO",
}


def _build_resilient_session() -> requests.Session:
    """Cria sessão HTTP com connection pooling e retry automático para resiliência contra WAF/502/503/504."""
    session = requests.Session()
    session.headers.update(HEADERS)
    retry = Retry(
        total=3,
        read=2,
        connect=2,
        backoff_factor=0.6,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=frozenset(["GET"]),
        raise_on_status=False,
    )
    adapter = HTTPAdapter(max_retries=retry, pool_connections=10, pool_maxsize=10)
    session.mount("https://", adapter)
    session.mount("http://", adapter)
    return session


_HTTP_SESSION = _build_resilient_session()


def _build_compras_gov_session() -> requests.Session:
    """Sessão dedicada para dadosabertos.compras.gov.br (sem Origin/Referer de outro domínio para evitar WAF 403)."""
    session = requests.Session()
    session.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/126.0.0.0 Safari/537.36",
        "Accept": "application/json",
    })
    retry = Retry(
        total=2,
        read=2,
        connect=2,
        backoff_factor=0.5,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=frozenset(["GET"]),
        raise_on_status=False,
    )
    adapter = HTTPAdapter(max_retries=retry, pool_connections=10, pool_maxsize=10)
    session.mount("https://", adapter)
    session.mount("http://", adapter)
    return session


_COMPRAS_SESSION = _build_compras_gov_session()


def _parse_datetime(dt_str: Optional[str]) -> Optional[datetime]:
    if not dt_str:
        return None
    try:
        clean = str(dt_str).replace("Z", "").split(".")[0].strip()
        if "T" in clean:
            parts = clean.split("T")
            time_parts = parts[1].split(":")
            if len(time_parts) == 3:
                return datetime.strptime(clean, "%Y-%m-%dT%H:%M:%S")
            return datetime.strptime(clean, "%Y-%m-%dT%H:%M")
        return datetime.strptime(clean[:10], "%Y-%m-%d")
    except Exception:
        return None


def _format_datetime_br(dt_str: Optional[str]) -> str:
    dt = _parse_datetime(dt_str)
    if not dt:
        return str(dt_str or "Não informado")
    if dt.hour == 0 and dt.minute == 0 and "T" not in str(dt_str or ""):
        return dt.strftime("%d/%m/%Y")
    return dt.strftime("%d/%m/%Y às %H:%M")


def _calculate_days_remaining(prazo_str: Optional[str]) -> Optional[int]:
    dt = _parse_datetime(prazo_str)
    if not dt:
        return None
    now = datetime.now()
    diff = dt - now
    if diff.total_seconds() < 0:
        return -1
    return diff.days


def _build_status_badge(dias_rest: Optional[int], doc_type: str) -> Dict[str, Any]:
    is_edital = doc_type == "edital"
    is_ata = doc_type == "ata"
    open_prefix = "Ata Vigente" if is_ata else ("Recebendo Propostas" if is_edital else "IRP Aberta")

    if dias_rest is not None:
        if dias_rest > 5:
            return {
                "label": f"{open_prefix} ({dias_rest} dias)",
                "color": "emerald",
                "is_open": True,
                "urgency": "normal",
            }
        if dias_rest >= 0:
            return {
                "label": f"Crítico (Encerra em {dias_rest} dias)",
                "color": "amber",
                "is_open": True,
                "urgency": "critical",
            }
        return {
            "label": "Prazo Encerrado",
            "color": "slate",
            "is_open": False,
            "urgency": "closed",
        }

    return {
        "label": (
            "Ata SRP Vigente (Adesão)"
            if is_ata
            else ("Recebendo Propostas (SRP)" if is_edital else "Aberta para Manifestação")
        ),
        "color": "emerald",
        "is_open": True,
        "urgency": "normal",
    }


def _format_search_item(it: Dict[str, Any], default_doc_type: str = "irp") -> Dict[str, Any]:
    """Padroniza um item vindo do índice /api/search/ do PNCP (irp, edital ou ata)."""
    doc_type = str(it.get("document_type") or default_doc_type).lower()
    is_edital = doc_type == "edital"
    is_ata = doc_type == "ata"

    cnpj = str(it.get("orgao_cnpj") or "").strip()
    ano = str(it.get("ano") or "").strip()
    seq = str(it.get("numero_sequencial") or it.get("numero") or "").strip()
    seq_compra_ata = str(it.get("numero_sequencial_compra_ata") or "").strip()

    item_url = str(it.get("item_url") or "").strip()
    if item_url:
        parts = [p for p in item_url.strip("/").split("/") if p]
        # Exemplos de item_url no PNCP:
        # /irp/{cnpj}/{ano}/{seq}
        # /compras/{cnpj}/{ano}/{seq}
        # /atas/{cnpj}/{ano}/{seq_compra}/{seq_ata}
        if len(parts) >= 4:
            cnpj = cnpj or parts[1]
            ano = ano or parts[2]
            if is_ata and len(parts) >= 5:
                seq_compra_ata = seq_compra_ata or parts[3]
                seq = seq or parts[4]
            else:
                seq = seq or parts[3]

    # Para atas de registro de preços, o endpoint de itens no PNCP usa o sequencial da COMPRA mãe
    detail_seq = seq_compra_ata if (is_ata and seq_compra_ata) else seq

    prazo_raw = (
        it.get("prazo_manifestacao_interesse")
        or it.get("data_fim_recebimento_propostas")
        or it.get("data_fim_vigencia")
    )
    dias_rest = _calculate_days_remaining(prazo_raw)
    prazo_br = _format_datetime_br(prazo_raw)
    status_badge = _build_status_badge(dias_rest, doc_type)

    if is_ata:
        if cnpj and ano and seq_compra_ata and seq:
            link_pncp = f"https://pncp.gov.br/app/atas/{cnpj}/{ano}/{seq_compra_ata}/{seq}"
        elif cnpj and ano and detail_seq:
            link_pncp = f"https://pncp.gov.br/app/editais/{cnpj}/{ano}/{detail_seq}"
        else:
            link_pncp = "https://pncp.gov.br/app/atas"
        title_display = it.get("title") or f"Ata SRP nº {seq}/{ano}"
    elif is_edital:
        link_pncp = (
            f"https://pncp.gov.br/app/editais/{cnpj}/{ano}/{detail_seq}"
            if (cnpj and ano and detail_seq)
            else "https://pncp.gov.br/app/editais"
        )
        title_display = it.get("title") or f"Edital SRP nº {detail_seq}/{ano}"
    else:
        link_pncp = (
            f"https://pncp.gov.br/app/irp/{cnpj}/{ano}/{detail_seq}"
            if (cnpj and ano and detail_seq)
            else "https://pncp.gov.br/app/irp"
        )
        title_display = it.get("title") or f"IRP {detail_seq}/{ano}"

    permite_adesao = it.get("permite_adesao")
    if permite_adesao is None:
        permite_adesao = True

    return {
        "id": it.get("id") or f"{doc_type}_{cnpj}_{ano}_{detail_seq}_{seq}",
        "document_type": doc_type,
        "is_edital": is_edital,
        "is_ata": is_ata,
        "title": title_display,
        "description": it.get("description") or "Sem descrição informada no PNCP.",
        "numero_irp": detail_seq,
        "numero_exibicao": it.get("numero") or seq or detail_seq,
        "numero_sequencial_compra_ata": seq_compra_ata,
        "ano_irp": ano,
        "numero_controle_pncp": it.get("numero_controle_pncp") or "",
        "orgao_cnpj": cnpj,
        "orgao_nome": it.get("orgao_nome") or "Órgão Não Informado",
        "unidade_nome": it.get("unidade_nome") or "",
        "uf": str(it.get("uf") or "").upper(),
        "municipio_nome": it.get("municipio_nome") or "",
        "esfera_nome": it.get("esfera_nome") or "Federal / Estadual / Municipal",
        "modalidade_nome": it.get("modalidade_licitacao_nome") or (
            "Ata de Registro de Preços (SRP)" if is_ata else "Pregão Eletrônico (SRP)"
        ),
        "permite_adesao": bool(permite_adesao),
        "tipo_item_irp": it.get("tipo_item_irp") or "M",
        "prazo_manifestacao": prazo_raw,
        "prazo_manifestacao_formatado": prazo_br,
        "dias_restantes": dias_rest,
        "status_badge": status_badge,
        "data_publicacao": _format_datetime_br(it.get("data_publicacao_pncp")),
        "link_pncp": link_pncp,
        "cnpj_ano_seq": f"{cnpj}_{ano}_{detail_seq}",
    }


def _query_pncp_search_api(params: Dict[str, Any]) -> Dict[str, Any]:
    """Executa chamada resiliente ao motor de busca /api/search/ do PNCP."""
    url = "https://pncp.gov.br/api/search/"
    resp = _HTTP_SESSION.get(url, params=params, timeout=10)
    if resp.status_code != 200:
        raise RuntimeError(f"PNCP Search HTTP {resp.status_code}")
    data = resp.json()
    if not isinstance(data, dict):
        raise RuntimeError("Resposta inesperada da API Search do PNCP")
    return data


def _fallback_consulta_v1_by_uf(
    q_clean: str,
    uf_clean: str,
    pagina_num: int,
    tam_pagina_num: int,
) -> Dict[str, Any]:
    """
    Fallback oficial via API Consulta v1 do PNCP (/api/consulta/v1/contratacoes/proposta)
    quando /api/search/ sofre bloqueio ou indisponibilidade. Filtra nativamente por UF.
    """
    url = "https://pncp.gov.br/api/consulta/v1/contratacoes/proposta"
    params: Dict[str, Any] = {
        "dataFinal": "20271231",
        "codigoModalidadeContratacao": "6",  # Pregão Eletrônico
        "pagina": str(pagina_num),
        "tamanhoPagina": str(min(50, max(15, tam_pagina_num))),
    }
    if uf_clean and uf_clean in VALID_UFS:
        params["uf"] = uf_clean

    resp = _HTTP_SESSION.get(url, params=params, timeout=12)
    if resp.status_code != 200:
        raise RuntimeError(f"PNCP Consulta v1 HTTP {resp.status_code}")

    payload = resp.json()
    raw_list = payload.get("data") or []
    total_registros = int(payload.get("totalRegistros") or len(raw_list))

    q_lower = q_clean.lower()
    formatted: List[Dict[str, Any]] = []

    for row in raw_list:
        unidade = row.get("unidadeOrgao") or {}
        orgao = row.get("orgaoEntidade") or {}
        row_uf = str(unidade.get("ufSigla") or "").upper()
        if uf_clean and row_uf != uf_clean:
            continue

        obj = str(row.get("objetoCompra") or "Sem descrição informada.")
        if q_lower and q_lower not in obj.lower() and q_lower not in str(orgao.get("razaoSocial") or "").lower():
            continue

        cnpj = str(orgao.get("cnpj") or "").strip()
        ano = str(row.get("anoCompra") or "").strip()
        seq = str(row.get("sequencialCompra") or "").strip()
        num_compra = str(row.get("numeroCompra") or seq).strip()
        prazo_raw = row.get("dataEncerramentoProposta")
        dias_rest = _calculate_days_remaining(prazo_raw)
        prazo_br = _format_datetime_br(prazo_raw)
        is_srp = bool(row.get("srp", True))

        link_pncp = (
            f"https://pncp.gov.br/app/editais/{cnpj}/{ano}/{seq}"
            if (cnpj and ano and seq)
            else "https://pncp.gov.br/app/editais"
        )

        formatted.append({
            "id": row.get("numeroControlePNCP") or f"edital_{cnpj}_{ano}_{seq}",
            "document_type": "edital",
            "is_edital": True,
            "is_ata": False,
            "title": f"{row.get('tipoInstrumentoConvocatorioNome') or 'Edital'} nº {num_compra}/{ano}" + (" (SRP)" if is_srp else ""),
            "description": obj,
            "numero_irp": seq,
            "numero_exibicao": num_compra,
            "numero_sequencial_compra_ata": "",
            "ano_irp": ano,
            "numero_controle_pncp": row.get("numeroControlePNCP") or "",
            "orgao_cnpj": cnpj,
            "orgao_nome": orgao.get("razaoSocial") or "Órgão Não Informado",
            "unidade_nome": unidade.get("nomeUnidade") or "",
            "uf": row_uf,
            "municipio_nome": unidade.get("municipioNome") or "",
            "esfera_nome": "Federal" if str(orgao.get("esferaId")) == "F" else ("Estadual" if str(orgao.get("esferaId")) == "E" else "Municipal"),
            "modalidade_nome": (row.get("modalidadeNome") or "Pregão - Eletrônico") + (" (SRP)" if is_srp else ""),
            "permite_adesao": is_srp,
            "tipo_item_irp": "M",
            "prazo_manifestacao": prazo_raw,
            "prazo_manifestacao_formatado": prazo_br,
            "dias_restantes": dias_rest,
            "status_badge": _build_status_badge(dias_rest, "edital"),
            "data_publicacao": _format_datetime_br(row.get("dataPublicacaoPncp")),
            "link_pncp": link_pncp,
            "cnpj_ano_seq": f"{cnpj}_{ano}_{seq}",
        })

    return {
        "total": total_registros if not q_lower else len(formatted),
        "items": formatted[:tam_pagina_num],
    }


def _extract_pncp_parts(ctrl: str) -> tuple[str, str, str]:
    """Extrai (cnpj, ano, seq) de um numeroControlePNCP (ex: 05587519000131-1-000046/2026)."""
    m = re.match(r"^(\d{14})-\d+-(\d+)/(\d{4})", str(ctrl or "").strip())
    if not m:
        return "", "", ""
    return m.group(1), m.group(3), str(int(m.group(2)))


def _search_compras_gov_contratacoes_srp(
    q_clean: str,
    uf_clean: str,
    esfera_clean: str,
    pagina_num: int,
    tam_pagina_num: int,
) -> Dict[str, Any]:
    """
    Consulta oficial de Editais/Pregões SRP via API Dados Abertos Compras.gov.br
    (/modulo-contratacoes/1_consultarContratacoes_PNCP_14133).
    100% imune ao bloqueio WAF de pncp.gov.br em servidores cloud.
    """
    today = date.today()
    d_ini = (today - timedelta(days=90)).strftime("%Y-%m-%d")
    d_fim = today.strftime("%Y-%m-%d")
    url = "https://dadosabertos.compras.gov.br/modulo-contratacoes/1_consultarContratacoes_PNCP_14133"

    # Quando há termo de busca 'q', puxamos lote maior para filtrar localmente com precisão
    fetch_size = 100 if q_clean else min(50, max(20, tam_pagina_num * 2))
    params: Dict[str, Any] = {
        "pagina": pagina_num,
        "tamanhoPagina": fetch_size,
        "dataPublicacaoPncpInicial": d_ini,
        "dataPublicacaoPncpFinal": d_fim,
        "codigoModalidade": 6,  # Pregão Eletrônico
    }
    if uf_clean and uf_clean in VALID_UFS:
        params["unidadeOrgaoUfSigla"] = uf_clean

    resp = _COMPRAS_SESSION.get(url, params=params, timeout=15)
    if resp.status_code != 200:
        raise RuntimeError(f"Compras.gov Contratacoes HTTP {resp.status_code}")

    payload = resp.json() or {}
    raw_rows = payload.get("resultado") or []
    total_api = int(payload.get("totalRegistros") or len(raw_rows))

    # Se houver busca textual e 1ª página trouxe poucos matches, consulta página 2 também
    q_lower = q_clean.lower()
    if q_lower and len(raw_rows) >= fetch_size:
        try:
            p2 = dict(params, pagina=pagina_num + 1)
            r2 = _COMPRAS_SESSION.get(url, params=p2, timeout=12)
            if r2.status_code == 200:
                raw_rows.extend((r2.json() or {}).get("resultado") or [])
        except Exception:
            pass

    srp_rows: List[Dict[str, Any]] = []
    other_rows: List[Dict[str, Any]] = []
    for row in raw_rows:
        if not isinstance(row, dict) or row.get("contratacaoExcluida"):
            continue
        row_uf = str(row.get("unidadeOrgaoUfSigla") or "").upper()
        if uf_clean and row_uf != uf_clean:
            continue
        row_esf = str(row.get("orgaoEntidadeEsferaId") or "").upper()
        if esfera_clean and row_esf and row_esf != esfera_clean:
            continue

        obj = str(row.get("objetoCompra") or "Sem descrição informada.")
        orgao_nome = str(row.get("orgaoEntidadeRazaoSocial") or "Órgão Não Informado")
        unid_nome = str(row.get("unidadeOrgaoNomeUnidade") or "")
        if q_lower and q_lower not in obj.lower() and q_lower not in orgao_nome.lower() and q_lower not in unid_nome.lower():
            continue

        cnpj = str(row.get("orgaoEntidadeCnpj") or "").strip()
        ano = str(row.get("anoCompraPncp") or "").strip()
        seq = str(row.get("sequencialCompraPncp") or "").strip()
        num_compra = str(row.get("numeroCompra") or seq).strip()
        id_compra = str(row.get("idCompra") or "").strip()
        ctrl = str(row.get("numeroControlePNCP") or "").strip()
        is_srp = bool(row.get("srp"))
        prazo_raw = row.get("dataEncerramentoPropostaPncp") or row.get("dataAberturaPropostaPncp")
        dias_rest = _calculate_days_remaining(prazo_raw)
        prazo_br = _format_datetime_br(prazo_raw)

        link_pncp = (
            f"https://pncp.gov.br/app/editais/{cnpj}/{ano}/{seq}"
            if (cnpj and ano and seq)
            else "https://pncp.gov.br/app/editais"
        )
        esf_map = {"F": "Federal", "E": "Estadual", "M": "Municipal", "D": "Distrital"}
        item_obj = {
            "id": ctrl or id_compra or f"edital_{cnpj}_{ano}_{seq}",
            "id_compra": id_compra,
            "document_type": "edital",
            "is_edital": True,
            "is_ata": False,
            "title": f"{row.get('tipoInstrumentoConvocatorioNome') or 'Edital'} nº {num_compra}/{ano}" + (" (SRP)" if is_srp else ""),
            "description": obj,
            "numero_irp": seq,
            "numero_exibicao": num_compra,
            "numero_ata": "",
            "numero_sequencial_compra_ata": "",
            "ano_irp": ano,
            "numero_controle_pncp": ctrl,
            "orgao_cnpj": cnpj,
            "orgao_nome": orgao_nome,
            "unidade_nome": unid_nome,
            "unidade_codigo": str(row.get("unidadeOrgaoCodigoUnidade") or ""),
            "uasg": str(row.get("unidadeOrgaoCodigoUnidade") or ""),
            "uf": row_uf,
            "municipio_nome": str(row.get("unidadeOrgaoMunicipioNome") or ""),
            "esfera_nome": esf_map.get(row_esf, "Federal / Estadual / Municipal"),
            "modalidade_nome": f"{row.get('modalidadeNome') or 'Pregão Eletrônico'}" + (" (SRP)" if is_srp else ""),
            "permite_adesao": is_srp,
            "tipo_item_irp": "M",
            "prazo_manifestacao": prazo_raw,
            "prazo_manifestacao_formatado": prazo_br,
            "dias_restantes": dias_rest,
            "status_badge": _build_status_badge(dias_rest, "edital"),
            "data_publicacao": _format_datetime_br(row.get("dataPublicacaoPncp")),
            "link_pncp": link_pncp,
            "cnpj_ano_seq": f"{cnpj}_{ano}_{seq}",
        }
        if is_srp:
            srp_rows.append(item_obj)
        else:
            other_rows.append(item_obj)

    combined = srp_rows + other_rows
    return {
        "total": len(combined) if q_lower else total_api,
        "items": combined[:tam_pagina_num],
    }


def _search_compras_gov_arp(
    q_clean: str,
    uf_clean: str,
    esfera_clean: str,
    pagina_num: int,
    tam_pagina_num: int,
) -> Dict[str, Any]:
    """
    Consulta oficial de Atas de Registro de Preços (ARP) vigentes para Adesão (Carona)
    via API Dados Abertos Compras.gov.br (/modulo-arp/1_consultarARP).
    """
    today = date.today()
    d_ini = (today - timedelta(days=180)).strftime("%Y-%m-%d")
    d_fim = today.strftime("%Y-%m-%d")
    url = "https://dadosabertos.compras.gov.br/modulo-arp/1_consultarARP"

    fetch_size = 100 if q_clean else min(50, max(15, tam_pagina_num))
    params: Dict[str, Any] = {
        "pagina": pagina_num,
        "tamanhoPagina": fetch_size,
        "dataVigenciaInicialMin": d_ini,
        "dataVigenciaInicialMax": d_fim,
    }
    resp = _COMPRAS_SESSION.get(url, params=params, timeout=15)
    if resp.status_code != 200:
        raise RuntimeError(f"Compras.gov ARP HTTP {resp.status_code}")

    payload = resp.json() or {}
    raw_rows = payload.get("resultado") or []
    total_api = int(payload.get("totalRegistros") or len(raw_rows))

    q_lower = q_clean.lower()
    if q_lower and len(raw_rows) >= fetch_size:
        try:
            p2 = dict(params, pagina=pagina_num + 1)
            r2 = _COMPRAS_SESSION.get(url, params=p2, timeout=12)
            if r2.status_code == 200:
                raw_rows.extend((r2.json() or {}).get("resultado") or [])
        except Exception:
            pass

    formatted: List[Dict[str, Any]] = []
    for row in raw_rows:
        if not isinstance(row, dict) or row.get("ataExcluido"):
            continue
        obj = str(row.get("objeto") or "Ata de Registro de Preços vigente (Compras.gov.br).")
        orgao_nome = str(row.get("nomeOrgao") or "Órgão Gerenciador Federal")
        unid_nome = str(row.get("nomeUnidadeGerenciadora") or "")
        num_ata = str(row.get("numeroAtaRegistroPreco") or "").strip()
        uasg = str(row.get("codigoUnidadeGerenciadora") or "").strip()

        if q_lower and q_lower not in obj.lower() and q_lower not in orgao_nome.lower() and q_lower not in unid_nome.lower() and q_lower not in num_ata.lower():
            continue

        ctrl_compra = str(row.get("numeroControlePncpCompra") or "").strip()
        ctrl_ata = str(row.get("numeroControlePncpAta") or "").strip()
        cnpj, ano_pncp, seq_pncp = _extract_pncp_parts(ctrl_compra or ctrl_ata)
        ano = ano_pncp or str(row.get("anoCompra") or today.year)
        seq = seq_pncp or str(row.get("numeroCompra") or "")
        id_compra = str(row.get("idCompra") or "").strip()

        prazo_raw = row.get("dataVigenciaFinal")
        dias_rest = _calculate_days_remaining(prazo_raw)
        prazo_br = _format_datetime_br(prazo_raw)

        link_pncp = row.get("linkAtaPNCP") or row.get("linkCompraPNCP")
        if not link_pncp:
            if cnpj and ano and seq:
                link_pncp = f"https://pncp.gov.br/app/editais/{cnpj}/{ano}/{seq}"
            else:
                link_pncp = "https://pncp.gov.br/app/atas"

        formatted.append({
            "id": ctrl_ata or id_compra or f"ata_{uasg}_{num_ata}",
            "id_compra": id_compra,
            "document_type": "ata",
            "is_edital": False,
            "is_ata": True,
            "title": f"Ata SRP nº {num_ata} — UASG {uasg}" if num_ata else f"Ata SRP ({ano})",
            "description": obj,
            "numero_irp": seq or num_ata,
            "numero_exibicao": num_ata or seq,
            "numero_ata": num_ata,
            "numero_sequencial_compra_ata": seq,
            "ano_irp": ano,
            "numero_controle_pncp": ctrl_ata or ctrl_compra,
            "orgao_cnpj": cnpj,
            "orgao_nome": orgao_nome,
            "unidade_nome": unid_nome,
            "unidade_codigo": uasg,
            "uasg": uasg,
            "uf": uf_clean or "BR",
            "municipio_nome": "",
            "esfera_nome": "Federal (SISG / Compras.gov.br)",
            "modalidade_nome": f"Ata de Registro de Preços ({row.get('nomeModalidadeCompra') or 'Pregão'})",
            "permite_adesao": True,
            "tipo_item_irp": "M",
            "prazo_manifestacao": prazo_raw,
            "prazo_manifestacao_formatado": prazo_br,
            "dias_restantes": dias_rest,
            "status_badge": _build_status_badge(dias_rest, "ata"),
            "data_publicacao": _format_datetime_br(row.get("dataAssinatura") or row.get("dataVigenciaInicial")),
            "link_pncp": link_pncp,
            "cnpj_ano_seq": f"{cnpj}_{ano}_{seq}",
            "valor_total": float(row.get("valorTotal") or 0.0),
            "quantidade_itens": int(row.get("quantidadeItens") or 0),
        })

    return {
        "total": len(formatted) if q_lower else total_api,
        "items": formatted[:tam_pagina_num],
    }


def search_irps(
    q: str = "",
    status: str = "aberta",
    uf: str = "",
    esfera: str = "",
    pagina: int = 1,
    tam_pagina: int = 20,
) -> Dict[str, Any]:
    """
    Pesquisa Intenções de Registro de Preços (IRP), Editais SRP e Atas de Registro de Preços (ARP)
    no PNCP com filtragem rigorosa por Unidade da Federação (UF) e Esfera (F/E/M/D).

    status suportados:
      - 'aberta': IRPs Abertas + Oportunidades SRP/ARP vigentes na UF selecionada
      - 'em_andamento': IRPs Em Andamento / Divulgadas
      - 'todas': Todas as IRPs e Oportunidades SRP na UF
      - 'srp_edital': Editais e Pregões SRP recebendo propostas
      - 'ata_vigente': Atas de Registro de Preços (ARP) vigentes para Adesão (Carona)
    esfera suportados:
      - '' (todas), 'F' (Federal), 'E' (Estadual), 'M' (Municipal), 'D' (Distrital)
    """
    q_clean = (q or "").strip()
    status_clean = (status or "aberta").strip().lower()
    uf_clean = (uf or "").strip().upper()
    if uf_clean and uf_clean not in VALID_UFS:
        uf_clean = ""

    esfera_clean = (esfera or "").strip().upper()
    if esfera_clean not in {"F", "E", "M", "D"}:
        esfera_clean = ""

    pagina_num = max(1, int(pagina))
    tam_pagina_num = min(50, max(10, int(tam_pagina)))

    cache_key = f"{q_clean.lower()}|{status_clean}|{uf_clean}|{esfera_clean}|{pagina_num}|{tam_pagina_num}"
    cached = _IRP_SEARCH_CACHE.get(cache_key)
    if cached is not None:
        return cached

    def _matches_esfera(it: Dict[str, Any]) -> bool:
        if not esfera_clean:
            return True
        eid = str(it.get("esfera_id") or "").upper()
        enome = str(it.get("esfera_nome") or "").upper()
        if eid:
            return eid == esfera_clean
        if esfera_clean == "F":
            return "FED" in enome
        if esfera_clean == "E":
            return "EST" in enome
        if esfera_clean == "M":
            return "MUN" in enome
        if esfera_clean == "D":
            return "DIST" in enome
        return True

    is_srp_edital = status_clean in ["srp_edital", "edital_srp", "edital"]
    is_ata_vigente = status_clean in ["ata_vigente", "ata", "arp"]

    formatted_items: List[Dict[str, Any]] = []
    total_found = 0
    source_mode = status_clean

    try:
        # MOTOR PRIMÁRIO OFICIAL: API Dados Abertos Compras.gov.br (100% online em cloud, sem bloqueio WAF)
        if is_ata_vigente:
            res_arp = _search_compras_gov_arp(q_clean, uf_clean, esfera_clean, pagina_num, tam_pagina_num)
            formatted_items = res_arp["items"]
            total_found = res_arp["total"]
            source_mode = "compras_gov_arp"
        elif is_srp_edital:
            res_ed = _search_compras_gov_contratacoes_srp(q_clean, uf_clean, esfera_clean, pagina_num, tam_pagina_num)
            formatted_items = res_ed["items"]
            total_found = res_ed["total"]
            source_mode = "compras_gov_srp_edital"
        else:
            # Modo padrão ('aberta', 'em_andamento', 'todas'): combina Editais SRP (filtráveis por UF/Esfera)
            # + Atas SRP vigentes (Compras.gov.br), garantindo resultados reais e imediatos!
            ed_res = {"total": 0, "items": []}
            arp_res = {"total": 0, "items": []}
            try:
                ed_res = _search_compras_gov_contratacoes_srp(q_clean, uf_clean, esfera_clean, pagina_num, tam_pagina_num)
            except Exception:
                pass
            if not uf_clean and (not esfera_clean or esfera_clean == "F"):
                try:
                    arp_res = _search_compras_gov_arp(q_clean, uf_clean, esfera_clean, pagina_num, max(6, tam_pagina_num // 2))
                except Exception:
                    pass

            ed_items = ed_res.get("items") or []
            arp_items = arp_res.get("items") or []
            combined: List[Dict[str, Any]] = []
            max_len = max(len(ed_items), len(arp_items))
            for i in range(max_len):
                if i < len(ed_items):
                    combined.append(ed_items[i])
                if i < len(arp_items):
                    combined.append(arp_items[i])

            formatted_items = combined[:tam_pagina_num]
            total_found = int(ed_res.get("total") or 0) + int(arp_res.get("total") or 0)
            source_mode = "compras_gov_hybrid_srp"

        if formatted_items:
            out = {
                "status": "SUCCESS",
                "total": total_found,
                "page": pagina_num,
                "page_size": tam_pagina_num,
                "uf_filter": uf_clean,
                "esfera_filter": esfera_clean,
                "source_mode": source_mode,
                "is_edital_mode": is_srp_edital,
                "items": formatted_items,
            }
            _IRP_SEARCH_CACHE.set(cache_key, out)
            return out

        # Se 0 itens (ex: termo de busca específico), tenta complementar no PNCP Search (timeout curto)
        try:
            params: Dict[str, Any] = {
                "tipos_documento": "ata" if is_ata_vigente else ("edital" if is_srp_edital else "irp"),
                "ordenacao": "-data",
                "pagina": pagina_num,
                "tam_pagina": tam_pagina_num,
                "status": "vigente" if is_ata_vigente else ("recebendo_proposta" if is_srp_edital else "aberta"),
            }
            if q_clean:
                params["q"] = q_clean
            if uf_clean:
                params["ufs"] = uf_clean
            if esfera_clean:
                params["esferas"] = esfera_clean
            resp_pncp = requests.get("https://pncp.gov.br/api/search/", params=params, headers=HEADERS, timeout=4)
            if resp_pncp.status_code == 200:
                pncp_items = (resp_pncp.json() or {}).get("items") or []
                formatted_items = [_format_search_item(it, params["tipos_documento"]) for it in pncp_items]
                total_found = int((resp_pncp.json() or {}).get("total") or len(formatted_items))
        except Exception:
            pass

        out = {
            "status": "SUCCESS",
            "total": total_found,
            "page": pagina_num,
            "page_size": tam_pagina_num,
            "uf_filter": uf_clean,
            "esfera_filter": esfera_clean,
            "source_mode": source_mode,
            "is_edital_mode": is_srp_edital,
            "items": formatted_items,
        }
        _IRP_SEARCH_CACHE.set(cache_key, out)
        return out

    except Exception as primary_exc:
        return {
            "status": "ERROR",
            "message": f"Falha temporária na consulta ao Compras.gov.br / PNCP ({primary_exc})",
            "total": 0,
            "items": [],
        }


def get_irp_detail(
    cnpj: str,
    ano: str,
    sequencial: str,
    doc_type: str = "auto",
    id_compra: str = "",
    numero_ata: str = "",
    uasg: str = "",
) -> Dict[str, Any]:
    """
    Recupera os detalhes completos da IRP, Edital SRP ou Ata SRP:
    prioriza a API Oficial de Dados Abertos Compras.gov.br (100% online em cloud)
    via idCompra ou numeroAtaRegistroPreco + UASG, com fallback para pncp.gov.br.
    """
    cnpj_clean = "".join(ch for ch in str(cnpj or "") if ch.isdigit())
    ano_clean = "".join(ch for ch in str(ano or "") if ch.isdigit())
    seq_raw = "".join(ch for ch in str(sequencial or "") if ch.isdigit())
    seq_clean = str(int(seq_raw)) if seq_raw else ""
    doc_type_clean = (doc_type or "auto").strip().lower()
    id_compra_clean = str(id_compra or "").strip()
    numero_ata_clean = str(numero_ata or "").strip()
    uasg_clean = str(uasg or "").strip()

    if not id_compra_clean and not (numero_ata_clean and uasg_clean) and not (cnpj_clean and ano_clean and seq_clean):
        return {
            "status": "ERROR",
            "message": "Parâmetros insuficientes para consultar os itens.",
            "itens": [],
            "arquivos": [],
        }

    cache_key = f"{cnpj_clean}_{ano_clean}_{seq_clean}_{doc_type_clean}_{id_compra_clean}_{numero_ata_clean}_{uasg_clean}"
    cached = _IRP_DETAIL_CACHE.get(cache_key)
    if cached is not None:
        return cached

    # 1. CAMINHO PRIMÁRIO: API Dados Abertos Compras.gov.br (zero bloqueio WAF)
    if id_compra_clean or (numero_ata_clean and uasg_clean):
        try:
            cleaned_items: List[Dict[str, Any]] = []
            resolved_kind = "ata" if (doc_type_clean == "ata" or numero_ata_clean) else "edital"
            orgao_nome = "Órgão Gerenciador (Compras.gov.br)"
            unid_nome = f"UASG {uasg_clean}" if uasg_clean else ""
            uf_val = ""
            objeto_val = ""
            prazo_val = ""
            ctrl_pncp = ""

            if id_compra_clean:
                r_it = _COMPRAS_SESSION.get(
                    "https://dadosabertos.compras.gov.br/modulo-contratacoes/2.1_consultarItensContratacoes_PNCP_14133_Id",
                    params={"tipo": "idCompra", "codigo": id_compra_clean},
                    timeout=15,
                )
                if r_it.status_code == 200:
                    rows = (r_it.json() or {}).get("resultado") or []
                    for it in rows:
                        if not isinstance(it, dict):
                            continue
                        if not ctrl_pncp and it.get("idContratacaoPNCP"):
                            ctrl_pncp = str(it.get("idContratacaoPNCP"))
                        if not cnpj_clean and it.get("orgaoEntidadeCnpj"):
                            cnpj_clean = str(it.get("orgaoEntidadeCnpj"))
                        mat_serv = str(it.get("materialOuServico") or "M").upper()
                        cleaned_items.append({
                            "numero_item": it.get("numeroItemPncp") or it.get("numeroItemCompra"),
                            "categoria": it.get("materialOuServicoNome") or ("Serviço" if mat_serv == "S" else "Material"),
                            "tipo_codigo": "SERVICO" if mat_serv == "S" else "MATERIAL",
                            "descricao": it.get("descricaoResumida") or it.get("descricaodetalhada") or it.get("descricao") or "Item sem descrição",
                            "quantidade": float(it.get("quantidade") or 1.0),
                            "unidade_fornecimento": it.get("unidadeMedida") or "UN",
                            "criterio_julgamento": it.get("criterioJulgamentoNome") or "Menor Preço",
                            "valor_unitario_estimado": float(it.get("valorUnitarioEstimado") or 0.0),
                            "valor_total": float(it.get("valorTotal") or 0.0),
                            "indicador_sigiloso": bool(it.get("orcamentoSigiloso") or False),
                            "codigo_item_catalogo": str(it.get("codItemCatalogo") or ""),
                        })

            if not cleaned_items and numero_ata_clean and uasg_clean:
                today = date.today()
                r_arp = _COMPRAS_SESSION.get(
                    "https://dadosabertos.compras.gov.br/modulo-arp/2_consultarARPItem",
                    params={
                        "pagina": 1,
                        "tamanhoPagina": 100,
                        "dataVigenciaInicialMin": (today - timedelta(days=360)).strftime("%Y-%m-%d"),
                        "dataVigenciaInicialMax": today.strftime("%Y-%m-%d"),
                        "numeroAtaRegistroPreco": numero_ata_clean,
                        "codigoUnidadeGerenciadora": uasg_clean,
                    },
                    timeout=15,
                )
                if r_arp.status_code == 200:
                    rows = (r_arp.json() or {}).get("resultado") or []
                    for it in rows:
                        if not isinstance(it, dict):
                            continue
                        if not prazo_val and it.get("dataVigenciaFinal"):
                            prazo_val = str(it.get("dataVigenciaFinal"))
                        tipo_item = str(it.get("tipoItem") or "Material")
                        cleaned_items.append({
                            "numero_item": it.get("numeroItem"),
                            "categoria": tipo_item,
                            "tipo_codigo": "SERVICO" if "serv" in tipo_item.lower() else "MATERIAL",
                            "descricao": it.get("descricaoItem") or "Item da Ata SRP",
                            "quantidade": float(it.get("quantidadeHomologadaItem") or 1.0),
                            "unidade_fornecimento": "UN",
                            "criterio_julgamento": "Menor Preço (Ata SRP)",
                            "valor_unitario_estimado": float(it.get("valorUnitario") or 0.0),
                            "valor_total": float(it.get("valorTotal") or 0.0),
                            "indicador_sigiloso": False,
                            "codigo_item_catalogo": str(it.get("codigoItem") or ""),
                        })

            if cleaned_items:
                link_oficial = (
                    f"https://pncp.gov.br/app/editais/{cnpj_clean}/{ano_clean}/{seq_clean}"
                    if (cnpj_clean and ano_clean and seq_clean)
                    else "https://pncp.gov.br/app/atas"
                )
                out = {
                    "status": "SUCCESS",
                    "resolved_kind": resolved_kind,
                    "cnpj": cnpj_clean,
                    "ano": ano_clean,
                    "sequencial": seq_clean or numero_ata_clean,
                    "numero_controle_pncp": ctrl_pncp,
                    "processo": id_compra_clean,
                    "objeto": objeto_val or f"Contratação / Ata SRP ({len(cleaned_items)} itens recuperados via Dados Abertos Compras.gov.br)",
                    "orgao_nome": orgao_nome,
                    "unidade_nome": unid_nome,
                    "uf": uf_val,
                    "municipio": "",
                    "modalidade": "Ata de Registro de Preços (SRP)" if resolved_kind == "ata" else "Pregão Eletrônico (SRP)",
                    "amparo_legal": "Lei nº 14.133/2021 • Decreto nº 11.462/2023",
                    "valor_total_estimado": sum(x["valor_total"] for x in cleaned_items),
                    "valor_total_homologado": sum(x["valor_total"] for x in cleaned_items),
                    "prazo_manifestacao": prazo_val,
                    "prazo_manifestacao_formatado": _format_datetime_br(prazo_val) if prazo_val else "Vigente",
                    "dias_restantes": _calculate_days_remaining(prazo_val) if prazo_val else None,
                    "total_itens": len(cleaned_items),
                    "itens": cleaned_items,
                    "total_arquivos": 0,
                    "arquivos": [],
                    "link_oficial_pncp": link_oficial,
                    "link_plataforma_origem": link_oficial,
                }
                _IRP_DETAIL_CACHE.set(cache_key, out)
                return out
        except Exception:
            pass

    if not (cnpj_clean and ano_clean and seq_clean):
        return {
            "status": "ERROR",
            "message": "Não foi possível carregar os itens para este registro no Compras.gov.br.",
            "itens": [],
            "arquivos": [],
        }

    try:
        header_data: Dict[str, Any] = {}
        items_data: List[Dict[str, Any]] = []
        files_data: List[Dict[str, Any]] = []
        resolved_kind = "irp"

        # Ordem de tentativa inteligente conforme tipo do documento
        try_irp_first = doc_type_clean in ["irp", "auto"]

        if try_irp_first:
            irp_api_url = f"https://pncp.gov.br/api/pncp/v1/orgaos/{cnpj_clean}/irp/{ano_clean}/{seq_clean}"
            r_hdr = _HTTP_SESSION.get(irp_api_url, timeout=8)
            if r_hdr.status_code == 200:
                try:
                    header_data = r_hdr.json() or {}
                except Exception:
                    header_data = {}

            if header_data:
                r_it = _HTTP_SESSION.get(f"{irp_api_url}/itens", timeout=8)
                if r_it.status_code == 200:
                    try:
                        items_data = r_it.json() or []
                    except Exception:
                        items_data = []
                r_fl = _HTTP_SESSION.get(f"{irp_api_url}/arquivos", timeout=8)
                if r_fl.status_code == 200:
                    try:
                        files_data = r_fl.json() or []
                    except Exception:
                        files_data = []

        # Se não era IRP (ou se é Edital / Ata SRP), consulta os endpoints de Compras do PNCP
        if not header_data:
            resolved_kind = "edital" if doc_type_clean != "ata" else "ata"
            compra_consulta_url = f"https://pncp.gov.br/api/consulta/v1/orgaos/{cnpj_clean}/compras/{ano_clean}/{seq_clean}"
            compra_api_url = f"https://pncp.gov.br/api/pncp/v1/orgaos/{cnpj_clean}/compras/{ano_clean}/{seq_clean}"

            r_hdr = _HTTP_SESSION.get(compra_consulta_url, timeout=10)
            if r_hdr.status_code == 200:
                try:
                    header_data = r_hdr.json() or {}
                except Exception:
                    header_data = {}

            r_it = _HTTP_SESSION.get(f"{compra_api_url}/itens?pagina=1&tamanhoPagina=100", timeout=10)
            if r_it.status_code == 200:
                try:
                    items_data = r_it.json() or []
                except Exception:
                    items_data = []

            r_fl = _HTTP_SESSION.get(f"{compra_api_url}/arquivos", timeout=10)
            if r_fl.status_code == 200:
                try:
                    files_data = r_fl.json() or []
                except Exception:
                    files_data = []

        prazo = (
            header_data.get("dataHoraFinalManifestacaoInteresse")
            or header_data.get("dataEncerramentoProposta")
            or header_data.get("dataAberturaProposta")
        )
        dias_rest = _calculate_days_remaining(prazo)
        prazo_br = _format_datetime_br(prazo)

        cleaned_items: List[Dict[str, Any]] = []
        for it in items_data:
            if not isinstance(it, dict):
                continue
            mat_ou_serv = str(it.get("materialOuServico") or "M").upper()
            cat_nome = (
                it.get("categoriaItemNome")
                or it.get("itemCategoriaNome")
                or it.get("materialOuServicoNome")
                or ("Serviço" if mat_ou_serv == "S" else "Material")
            )
            unid = (
                it.get("unidadeFornecimento")
                or it.get("unidadeMedida")
                or "UN"
            )
            cod_cat = (
                it.get("codigoItemCatalogo")
                or it.get("catalogoCodigoItem")
                or ""
            )
            cleaned_items.append({
                "numero_item": it.get("numeroItem"),
                "categoria": cat_nome,
                "tipo_codigo": "SERVICO" if mat_ou_serv == "S" else "MATERIAL",
                "descricao": it.get("descricao") or "Item sem descrição informada",
                "quantidade": float(it.get("quantidade") or 1.0),
                "unidade_fornecimento": unid,
                "criterio_julgamento": it.get("criterioJulgamentoNome") or "Menor Preço",
                "valor_unitario_estimado": float(it.get("valorUnitarioEstimado") or 0.0),
                "valor_total": float(it.get("valorTotal") or 0.0),
                "indicador_sigiloso": bool(it.get("indicadorValorSigiloso") or it.get("orcamentoSigiloso") or False),
                "codigo_item_catalogo": str(cod_cat),
            })

        cleaned_files: List[Dict[str, Any]] = []
        resource_path = "irp" if resolved_kind == "irp" else "compras"
        for f in files_data:
            if not isinstance(f, dict):
                continue
            seq_doc = f.get("sequencialDocumento") or 1
            cleaned_files.append({
                "sequencial": seq_doc,
                "titulo": f.get("titulo") or f"Documento_{seq_doc}",
                "tipo": f.get("tipoDocumentoNome") or "Anexo / Edital / Termo de Referência",
                "url": (
                    f.get("url")
                    or f.get("uri")
                    or f.get("urlDownload")
                    or f"https://pncp.gov.br/api/pncp/v1/orgaos/{cnpj_clean}/{resource_path}/{ano_clean}/{seq_clean}/arquivos/{seq_doc}"
                ),
            })

        orgao_ent = header_data.get("orgaoEntidade") or {}
        unid_org = header_data.get("unidadeOrgao") or {}
        amparo_obj = header_data.get("amparoLegal") or {}
        amparo_nome = (
            header_data.get("amparoLegalNome")
            or (amparo_obj.get("nome") if isinstance(amparo_obj, dict) else "")
            or "Lei nº 14.133/2021"
        )

        link_oficial = (
            f"https://pncp.gov.br/app/irp/{cnpj_clean}/{ano_clean}/{seq_clean}"
            if resolved_kind == "irp"
            else f"https://pncp.gov.br/app/editais/{cnpj_clean}/{ano_clean}/{seq_clean}"
        )

        out = {
            "status": "SUCCESS",
            "resolved_kind": resolved_kind,
            "cnpj": cnpj_clean,
            "ano": ano_clean,
            "sequencial": seq_clean,
            "numero_controle_pncp": header_data.get("numeroControlePNCP") or "",
            "processo": header_data.get("processo") or "",
            "objeto": header_data.get("objetoIrp") or header_data.get("objetoCompra") or "",
            "orgao_nome": orgao_ent.get("razaoSocial") or "Órgão Não Informado",
            "unidade_nome": unid_org.get("nomeUnidade") or "",
            "uf": unid_org.get("ufSigla") or "",
            "municipio": unid_org.get("municipioNome") or "",
            "modalidade": header_data.get("modalidadeNome") or "Pregão Eletrônico (SRP)",
            "amparo_legal": amparo_nome,
            "valor_total_estimado": float(header_data.get("valorTotalEstimado") or 0.0),
            "valor_total_homologado": float(header_data.get("valorTotalHomologado") or 0.0),
            "prazo_manifestacao": prazo,
            "prazo_manifestacao_formatado": prazo_br,
            "dias_restantes": dias_rest,
            "total_itens": len(cleaned_items),
            "itens": cleaned_items,
            "total_arquivos": len(cleaned_files),
            "arquivos": cleaned_files,
            "link_oficial_pncp": link_oficial,
            "link_plataforma_origem": header_data.get("urlPlataformaOrigem") or header_data.get("linkSistemaOrigem") or "",
        }
        _IRP_DETAIL_CACHE.set(cache_key, out)
        return out
    except Exception as exc:
        return {
            "status": "ERROR",
            "message": f"Erro ao recuperar detalhes no PNCP: {str(exc)}",
            "itens": [],
            "arquivos": [],
        }
