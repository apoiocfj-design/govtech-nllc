# -*- coding: utf-8 -*-
"""
MÓDULO IMPORTADOR DE PESQUISA DE PREÇO OFICIAL DO COMPRAS.GOV.BR (.PDF)
Lê o "Relatório de pesquisa de preço — Relatório Detalhado" exportado diretamente
do módulo Pesquisa de Preços do Compras.gov.br (Governo Federal), extraindo:
  - Metadados da pesquisa (Número, UASG, Status, Editado por, Título, Período)
  - Todos os itens cotados (Código CATMAT/CATSER, Descrição, Unidade, Quantidade, Método)
  - Todas as cotações individuais (Órgão, UASG, Esfera, Forma, Modalidade, Fornecedor,
    CNPJ, Marca/Modelo, Preço Unitário, Data, Compõe Sim/Não, Id da Compra 17 dígitos,
    UF/Município e hiperlinks reais do PNCP embutidos nas anotações do PDF)
  - Opção explícita do operador: aplicar ou não o saneamento estatístico automático (IN 65/2021).

Retorna payload 100% compatível com `/api/v1/prices/batch-research`, permitindo
inspeção imediata, curadoria de preços/preço alvo e geração direta do Pacote .ZIP
sem realizar nenhuma chamada externa às APIs do Compras.gov.br.
"""

from __future__ import annotations

import io
import re
from dataclasses import asdict
from typing import Any, Dict, List, Optional, Tuple

import pdfplumber

try:
    from core.stat_engine import (
        AuditedQuoteOutput,
        IN65ResearchReport,
        IN65StatisticalEngine,
        RawQuoteInput,
        StatisticalMetrics,
        round_2,
    )
    from core.gov_api_client import (
        GovProcurementAPIClient,
        build_temporal_legal_validation,
    )
except ImportError:
    from stat_engine import (
        AuditedQuoteOutput,
        IN65ResearchReport,
        IN65StatisticalEngine,
        RawQuoteInput,
        StatisticalMetrics,
        round_2,
    )
    from gov_api_client import (
        GovProcurementAPIClient,
        build_temporal_legal_validation,
    )


UNIT_NORMALIZATION_MAP: Dict[str, str] = {
    "unidade": "UN",
    "un": "UN",
    "unid": "UN",
    "unid.": "UN",
    "caixa": "CX",
    "cx": "CX",
    "pacote": "PCT",
    "pct": "PCT",
    "par": "PAR",
    "metro": "M",
    "m": "M",
    "litro": "L",
    "l": "L",
    "quilograma": "KG",
    "kg": "KG",
    "grama": "G",
    "g": "G",
    "frasco": "FR",
    "fr": "FR",
    "rolo": "RL",
    "rl": "RL",
    "kit": "KIT",
    "conjunto": "CJ",
    "cj": "CJ",
    "peça": "PÇ",
    "peca": "PÇ",
    "pç": "PÇ",
    "saco": "SC",
    "sc": "SC",
    "galão": "GL",
    "galao": "GL",
    "gl": "GL",
    "resma": "RESMA",
    "serviço": "SERV",
    "servico": "SERV",
    "serv": "SERV",
    "hora": "HR",
    "hr": "HR",
    "mês": "MES",
    "mes": "MES",
    "lata": "LT",
    "lt": "LT",
    "pote": "PT",
    "pt": "PT",
    "tubo": "TB",
    "tb": "TB",
    "fardo": "FD",
    "fd": "FD",
    "jogo": "JG",
    "jg": "JG",
    "bloco": "BL",
    "bl": "BL",
    "balde": "BD",
    "bd": "BD",
}

INCISO_LABEL_MAP: Dict[str, str] = {
    "I": "Inciso I - Compras.gov.br (PDF Oficial)",
    "II": "Inciso II - Contratações Similares (PDF Oficial)",
    "III": "Inciso III - Mídia Especializada / Sítios (PDF Oficial)",
    "IV": "Inciso IV - Pesquisa Direta com Fornecedores (PDF Oficial)",
    "V": "Inciso V - Base Nacional de Notas Fiscais (PDF Oficial)",
}


def _normalize_unit(raw_unit: str) -> str:
    cleaned = re.sub(r"\s+", " ", (raw_unit or "").strip())
    if not cleaned:
        return "UN"
    key = cleaned.lower()
    if key in UNIT_NORMALIZATION_MAP:
        return UNIT_NORMALIZATION_MAP[key]
    return cleaned.upper()[:12]


def _parse_br_number(text: str) -> float:
    cleaned = re.sub(r"[^\d,\.]", "", (text or "").strip())
    if not cleaned:
        return 0.0
    if "," in cleaned:
        cleaned = cleaned.replace(".", "").replace(",", ".")
    try:
        return float(cleaned)
    except ValueError:
        return 0.0


def _br_date_to_iso(br_date: str) -> str:
    m = re.match(r"(\d{2})/(\d{2})/(\d{4})", (br_date or "").strip())
    if not m:
        return (br_date or "").strip()
    return f"{m.group(3)}-{m.group(2)}-{m.group(1)}"


def _normalize_window_months(raw_months: int) -> int:
    if raw_months <= 12:
        return 12
    if raw_months <= 24:
        return 24
    if raw_months <= 36:
        return 36
    return 48


def _extract_pages_and_hyperlinks_single_pass(
    pdf: pdfplumber.PDF,
    progress_cb=None,
) -> Tuple[str, List[str], Dict[str, Dict[str, str]]]:
    """
    Percorre todas as páginas do PDF em UMA ÚNICA PASSAGEM, extraindo texto,
    coordenadas das chaves de 17 dígitos e anotações de hiperlink, chamando
    `page.flush_cache()` ao final de cada página para manter o uso de RAM O(1)
    mesmo em relatórios gigantes (200–400 páginas).
    """
    key_to_links: Dict[str, Dict[str, str]] = {}
    last_seen_key: Optional[str] = None
    pages_text: List[str] = []
    first_page_text = ""
    total_pages = len(pdf.pages)

    def _register(chave: str, uri: str) -> None:
        if not chave or not uri:
            return
        bucket = key_to_links.setdefault(chave, {})
        if "pncp.gov.br/app/editais/" in uri:
            bucket["pncp_uri"] = uri
        elif "contratos.sistema.gov.br/transparencia/arp-item" in uri:
            bucket["ata_uri"] = uri
        elif "ConsultaLicitacoes/Download" in uri or "edital" in uri.lower():
            bucket["edital_uri"] = uri
        elif "comprasnet-web" in uri or "serpro.gov.br" in uri:
            bucket["comprasnet_uri"] = uri
        elif "pncp_uri" not in bucket:
            bucket["pncp_uri"] = uri

    for idx_p, page in enumerate(pdf.pages):
        try:
            if progress_cb is not None and (idx_p == 0 or (idx_p + 1) % 2 == 0 or (idx_p + 1) == total_pages):
                progress_cb(idx_p + 1, max(1, total_pages + 2), f"Lendo página {idx_p + 1} de {total_pages} do PDF oficial...")
            raw_txt = page.extract_text() or ""
            if idx_p == 0:
                first_page_text = raw_txt
            pages_text.append(_clean_page_text(raw_txt))

            links = page.hyperlinks or []
            words = page.extract_words(use_text_flow=False) or [] if links else []
            key_positions: List[Tuple[float, str]] = []
            if links:
                for w in words:
                    txt = (w.get("text") or "").strip()
                    if re.fullmatch(r"\d{17}", txt):
                        key_positions.append((float(w.get("top", 0.0)), txt))
                key_positions.sort(key=lambda item: item[0])
            else:
                # Mesmo em páginas sem hiperlink, atualiza last_seen_key pelo texto extraído
                for m_k in re.finditer(r"\b(\d{17})\b", raw_txt):
                    last_seen_key = m_k.group(1)

            for lk in links:
                uri = str(lk.get("uri") or "").strip()
                if not uri or not uri.startswith("http"):
                    continue

                m_direct = re.search(r"compra=(\d{17})", uri)
                if m_direct:
                    _register(m_direct.group(1), uri)
                    continue

                m_dl = re.search(r"coduasg=(\d{6})&numprp=(\d{5,9})&modprp=(\d{1,2})", uri, re.I)
                if m_dl:
                    uasg6, numprp, modp = m_dl.group(1), m_dl.group(2), m_dl.group(3).zfill(2)
                    if len(numprp) == 9:
                        _register(f"{uasg6}{modp}{numprp}", uri)
                        continue
                m_arp = re.search(r"arp-item/(\d{6})/(\d{1,2})/(\d{5,9})/", uri, re.I)
                if m_arp:
                    uasg6, modp, numprp = m_arp.group(1), m_arp.group(2).zfill(2), m_arp.group(3)
                    if len(numprp) == 9:
                        _register(f"{uasg6}{modp}{numprp}", uri)
                        continue

                lk_top = float(lk.get("top", 0.0))
                matched_key: Optional[str] = None
                if key_positions:
                    if lk_top < key_positions[0][0] - 15.0 and last_seen_key:
                        matched_key = last_seen_key
                    else:
                        for idx_k, (k_top, k_val) in enumerate(key_positions):
                            next_top = key_positions[idx_k + 1][0] if idx_k + 1 < len(key_positions) else 999999.0
                            if k_top - 15.0 <= lk_top < next_top - 5.0:
                                matched_key = k_val
                                break
                        if not matched_key:
                            matched_key = min(key_positions, key=lambda kp: abs(kp[0] - lk_top))[1]
                elif last_seen_key:
                    matched_key = last_seen_key

                if matched_key:
                    _register(matched_key, uri)

            if key_positions:
                last_seen_key = key_positions[-1][1]
        finally:
            try:
                page.flush_cache()
            except Exception:
                pass

    return first_page_text, pages_text, key_to_links


def _clean_page_text(text: str) -> str:
    """Remove rodapés de paginação ('2 de 43') e legendas repetitivas do PDF."""
    lines = text.splitlines()
    cleaned: List[str] = []
    for line in lines:
        s = line.strip()
        if re.fullmatch(r"\d+\s+de\s+\d+", s):
            continue
        if s in (
            "Legenda:",
            "Compra ou item com evento alteração de situação após homologação.",
            "Compra ou item sofreu atualização após homologação.",
        ):
            continue
        cleaned.append(line)
    return "\n".join(cleaned)


def _parse_header_metadata(first_page_text: str) -> Dict[str, Any]:
    meta: Dict[str, Any] = {
        "numero_pesquisa": "",
        "uasg": "",
        "status": "",
        "editado_por": "",
        "titulo": "",
        "emitido_em": "",
        "total_itens_declarados": 0,
        "valor_total_declarado": 0.0,
    }
    m_em = re.search(r"Relatório emitido em\s+([^\n]+)", first_page_text)
    if m_em:
        meta["emitido_em"] = m_em.group(1).strip()

    m_basic = re.search(
        r"Número da Pesquisa\s+UASG\s+Status\s+Editado por\s*\n\s*(\S+)\s+(\d{5,6})\s+(\S+)\s+([^\n]+)",
        first_page_text,
    )
    if m_basic:
        meta["numero_pesquisa"] = m_basic.group(1).strip()
        meta["uasg"] = m_basic.group(2).strip()
        meta["status"] = m_basic.group(3).strip()
        meta["editado_por"] = m_basic.group(4).strip()

    m_tit = re.search(r"Título:\s*([^\n]+)", first_page_text)
    if m_tit:
        meta["titulo"] = m_tit.group(1).strip()

    m_tot = re.search(r"Total de itens cotados:\s*(\d+)", first_page_text)
    if m_tot:
        meta["total_itens_declarados"] = int(m_tot.group(1))

    m_val = re.search(r"Valor total da pesquisa de preços:\s*R\$\s*([\d\.,]+)", first_page_text)
    if m_val:
        meta["valor_total_declarado"] = _parse_br_number(m_val.group(1))

    return meta


def _parse_item_header(item_header_text: str, item_num: int) -> Dict[str, Any]:
    code = 0
    description = f"Item {item_num}"
    unit = "UN"
    qty = 1.0
    adopted_pdf_method = ""
    window_months = 12

    m_desc_block = re.search(
        r"Descrição do item\s+Unidade de Fornecimento\s+Quantidade\s*\n(.*?)(?:\nConsolidação dos preços cotados|\nMétodo de cálculo|\Z)",
        item_header_text,
        re.S,
    )
    if m_desc_block:
        raw_desc_lines = [ln.strip() for ln in m_desc_block.group(1).splitlines() if ln.strip()]
        # Detecta e remove o par "Unidade Quantidade" que o pdfplumber mescla em uma das linhas (ou em linha própria)
        unit_qty_re = re.compile(
            r"^(?:(.*?)\s+)?(Unidade|UN|Caixa|CX|Pacote|PCT|Par|PAR|Metro|M|Litro|L|Quilograma|KG|Grama|G|"
            r"Frasco|FR|Rolo|RL|Kit|KIT|Conjunto|CJ|Peça|Peca|PÇ|Saco|SC|Galão|Galao|GL|Resma|"
            r"Serviço|Servico|SERV|Hora|HR|Mês|Mes|Lata|LT|Pote|PT|Tubo|TB|Fardo|FD|Jogo|JG|Bloco|BL|Balde|BD)\s+"
            r"(\d+(?:[.,]\d+)?)\s*$",
            re.I,
        )
        cleaned_desc_lines: List[str] = []
        found_uq = False
        for ln in raw_desc_lines:
            if not found_uq:
                m_uq = unit_qty_re.match(ln)
                if m_uq:
                    left_part = (m_uq.group(1) or "").strip()
                    unit = _normalize_unit(m_uq.group(2))
                    qty = max(1.0, _parse_br_number(m_uq.group(3)))
                    if left_part:
                        cleaned_desc_lines.append(left_part)
                    found_uq = True
                    continue
            cleaned_desc_lines.append(ln)

        full_desc = re.sub(r"\s+", " ", " ".join(cleaned_desc_lines)).strip()
        m_code = re.match(r"^(\d{3,8})\s*-\s*(.+)$", full_desc)
        if m_code:
            code = int(m_code.group(1))
            description = m_code.group(2).strip()
        elif full_desc:
            description = full_desc

    m_method = re.search(r"Método de cálculo adotado:\s*([^\n]+)", item_header_text, re.I)
    if m_method:
        raw_m = m_method.group(1).strip().lower()
        if "mediana" in raw_m:
            adopted_pdf_method = "MEDIANA"
        elif "menor" in raw_m:
            adopted_pdf_method = "MENOR_PRECO"
        elif "média" in raw_m or "media" in raw_m:
            adopted_pdf_method = "MEDIA"

    m_per = re.search(r"Período:\s*(\d+)\s*Meses", item_header_text, re.I)
    if m_per:
        window_months = _normalize_window_months(int(m_per.group(1)))

    # Detecta se é serviço (CATSER) pelo texto/unidade
    item_type = "SERVICO" if unit in ("SERV", "HR", "MES") or "serviço" in description.lower()[:40] else "MATERIAL"

    return {
        "item_num": item_num,
        "code": code,
        "description": description,
        "unit": unit,
        "qty": qty,
        "type": item_type,
        "adopted_pdf_method": adopted_pdf_method,
        "window_months": window_months,
    }


def _parse_single_quote_block(
    block_text: str,
    item_meta: Dict[str, Any],
    key_to_url: Dict[str, Dict[str, str]],
    fallback_idx: int,
) -> Optional[Tuple[RawQuoteInput, bool]]:
    """
    Faz o parsing de um bloco de cotação (entre dois cabeçalhos 'Nº Inciso Nome...').
    Retorna (RawQuoteInput, compoe_sim: bool) ou None se o bloco não contiver preço válido.
    """
    # 1. Cabeçalho da cotação (antes de 'Id da Compra Comprado em')
    parts_id = re.split(r"(?m)^Id da Compra\s+Comprado em\s+N°?\s*do Item\s+Objeto da Compra\s*$", block_text, maxsplit=1)
    top_part = parts_id[0].strip()
    rest_part = parts_id[1] if len(parts_id) > 1 else ""

    m_price = re.search(
        r"R\$\s*([\d\.]+,\d{2,4})\s+(\d{2}/\d{2}/\d{4})\s+(Sim|Não|Nao)\b",
        top_part,
        re.I,
    )
    if not m_price:
        return None

    unit_price = _parse_br_number(m_price.group(1))
    if unit_price <= 0:
        return None
    purchase_date_iso = _br_date_to_iso(m_price.group(2))
    compoe_sim = m_price.group(3).strip().lower() == "sim"

    # Extrai Inciso, Quantidade e Unidade da linha do preço
    inciso_roman = "I"
    qty_homolog = 1.0
    supply_unit = item_meta["unit"]
    buyer_org_lines: List[str] = []

    top_flat = re.sub(r"\s+", " ", top_part).strip()[:500]
    before_rs = top_flat.split("R$", 1)[0].strip()
    m_row = re.match(
        r"^(?:i?\d+)\s+(I{1,3}|IV|V)\s+(.+)\s+(\d+(?:[.,]\d+)?)\s+([^\s\d]+)$",
        before_rs,
    )
    if m_row:
        inciso_roman = m_row.group(1).strip().upper()
        buyer_org_lines.append(m_row.group(2).strip())
        qty_homolog = max(1.0, _parse_br_number(m_row.group(3)))
        supply_unit = _normalize_unit(m_row.group(4))
    else:
        m_inc = re.search(r"\b(?:i?\d+)\s+(I{1,3}|IV|V)\b", before_rs)
        if m_inc:
            inciso_roman = m_inc.group(1).strip().upper()
        m_qu = re.search(r"(\d+(?:[.,]\d+)?)\s+([A-Za-zÀ-ÿ]+)\s*$", before_rs)
        if m_qu:
            qty_homolog = max(1.0, _parse_br_number(m_qu.group(1)))
            supply_unit = _normalize_unit(m_qu.group(2))

    # 2. Id da Compra / Objeto
    purchase_key = ""
    numero_item_compra = ""
    objeto_compra = ""
    parts_esf = re.split(r"(?m)^Esfera\s+UASG\s+Nome UASG\s+Forma\s*$", rest_part, maxsplit=1)
    id_section = parts_esf[0].strip() if rest_part else ""
    after_esf = parts_esf[1] if len(parts_esf) > 1 else ""

    m_key = re.search(r"\b(\d{17})\b\s+(\d{2}/\d{2}/\d{4})\s+(\d+)", id_section)
    if m_key:
        purchase_key = m_key.group(1)
        numero_item_compra = m_key.group(3)
        # Remove chave/data/item para ficar com o objeto da compra
        obj_clean = re.sub(r"\b\d{17}\b\s+\d{2}/\d{2}/\d{4}\s+\d+", "", id_section).strip()
        objeto_compra = re.sub(r"\s+", " ", obj_clean)[:400]
    else:
        m_k2 = re.search(r"\b(\d{17})\b", id_section)
        if m_k2:
            purchase_key = m_k2.group(1)

    # 3. Esfera / UASG / Nome UASG / Forma
    esfera = ""
    buyer_uasg = ""
    nome_uasg = ""
    forma_compra = ""
    parts_forn = re.split(r"(?m)^Fornecedor\s+Ni Fornecedor\s+Marca/modelo\s+Modalidade\s*$", after_esf, maxsplit=1)
    esf_section = parts_forn[0].strip() if after_esf else ""
    after_forn = parts_forn[1] if len(parts_forn) > 1 else ""

    esf_flat = re.sub(r"\s+", " ", esf_section).strip()
    m_esf_tok = re.search(r"\b(Federal|Estadual|Municipal|Distrital)\b", esf_flat, re.I)
    if m_esf_tok:
        esfera = m_esf_tok.group(1).capitalize()
        esf_flat = (esf_flat[: m_esf_tok.start()] + " " + esf_flat[m_esf_tok.end() :]).strip()
    m_uasg_tok = re.search(r"\b(\d{6})\b", esf_flat)
    if m_uasg_tok:
        buyer_uasg = m_uasg_tok.group(1)
        esf_flat = (esf_flat[: m_uasg_tok.start()] + " " + esf_flat[m_uasg_tok.end() :]).strip()
    elif len(purchase_key) == 17:
        buyer_uasg = purchase_key[:6]
    m_forma_tok = re.search(r"\b(SISPP|SISRP|SRP|PP)\b", esf_flat, re.I)
    if m_forma_tok:
        forma_compra = m_forma_tok.group(1).upper()
        esf_flat = (esf_flat[: m_forma_tok.start()] + " " + esf_flat[m_forma_tok.end() :]).strip()
    nome_uasg = re.sub(r"\s+", " ", esf_flat).strip()[:160]

    # 4. Fornecedor / CNPJ / Marca / Modalidade
    supplier_name = "FORNECEDOR REGISTRADO NO COMPRAS.GOV.BR"
    supplier_cnpj = ""
    brand = ""
    modalidade = ""
    parts_idx = re.split(r"(?m)^Índice e Valor\s+Ata\s+Edital\s+Compra\s*$", after_forn, maxsplit=1)
    forn_section = parts_idx[0].strip() if after_forn else ""
    after_idx = parts_idx[1] if len(parts_idx) > 1 else ""

    # Junta CNPJ quebrado em linha (ex: "68.101.529/0001-\n35" ou com Marca/Modalidade no meio)
    forn_joined = re.sub(r"(\d{2}\.\d{3}\.\d{3}/\d{4}-)\s*\n?\s*(\d{2})", r"\1\2", forn_section)
    forn_flat = re.sub(r"\s+", " ", forn_joined).strip()

    m_mod = re.search(r"\b(Pregão|Dispensa|Inexigibilidade|Concorrência|Leilão|Diálogo Competitivo)\b", forn_flat, re.I)
    if m_mod:
        modalidade = m_mod.group(1)

    m_cnpj = re.search(r"(\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2})", forn_flat)
    if not m_cnpj:
        # Caso pdfplumber tenha colocado Marca/Modalidade entre "XX.XXX.XXX/XXXX-" e o dígito verificador "XX" (linear O(N))
        m_prefix = re.search(r"(\d{2}\.\d{3}\.\d{3}/\d{4}-)", forn_flat)
        if m_prefix:
            tail_str = forn_flat[m_prefix.end():].strip()
            m_tail_dv = re.search(r"^([^\n]{1,140}?)\s+(\d{2})(?:\s|$)", tail_str)
            if m_tail_dv:
                supplier_cnpj = m_prefix.group(1) + m_tail_dv.group(2)
                before_c = forn_flat[: m_prefix.start()].strip()
                mid_c = m_tail_dv.group(1).strip()
                after_c = tail_str[m_tail_dv.end():].strip()
                if before_c:
                    supplier_name = before_c[:160]
                brand_raw = re.sub(r"\b(Pregão|Dispensa|Inexigibilidade|Concorrência|Leilão|Diálogo Competitivo)\b", "", f"{mid_c} {after_c}", flags=re.I)
                brand = re.sub(r"\s+", " ", brand_raw).strip(" -")[:80]
    if m_cnpj:
        supplier_cnpj = m_cnpj.group(1)
        before_cnpj = forn_flat[: m_cnpj.start()].strip()
        after_cnpj = forn_flat[m_cnpj.end() :].strip()
        if before_cnpj:
            supplier_name = before_cnpj[:160]
        if m_mod:
            brand_cand = re.sub(r"\b(Pregão|Dispensa|Inexigibilidade|Concorrência|Leilão|Diálogo Competitivo)\b", "", after_cnpj, flags=re.I)
            brand = re.sub(r"\s+", " ", brand_cand).strip(" -")[:80]
        else:
            brand = after_cnpj[:80]
    elif not supplier_cnpj and forn_flat:
        supplier_name = forn_flat[:160]

    # 5. Critério de Julgamento & Locais de Entrega (UF / Município)
    criterio = ""
    m_crit = re.search(r"Critério Julgamento Item\s*\n\s*([^\n]+)", after_idx)
    if m_crit:
        criterio = m_crit.group(1).strip()

    buyer_uf = "BR"
    municipio = ""
    uf_pos = after_idx.find("UF / Município")
    if uf_pos != -1:
        uf_slice = after_idx[uf_pos : uf_pos + 260]
        m_uf = re.search(r"\n\s*([A-Z]{2})/([^\n]+)", uf_slice)
        if m_uf:
            buyer_uf = m_uf.group(1).strip().upper()
            mun_raw = m_uf.group(2).strip()
            municipio = re.split(r"\s{2,}|\s+(?:Rua|Avenida|Av\.|Rodovia|Estrada|Praça|Alameda|Travessa|\d{5,8})\b", mun_raw, maxsplit=1)[0].strip()[:80]

    # 6. Nome do Órgão Comprador
    buyer_org_name = nome_uasg or (" ".join(buyer_org_lines).replace(" - Compras.gov.br", "").replace(" - Compras. gov.br", "").strip()) or f"UASG {buyer_uasg}"

    # 7. Número/Ano da compra derivado da chave de 17 dígitos (UASG 6 + Mod 2 + Num 5 + Ano 4)
    purchase_num_year = f"{purchase_key[-9:-4]}/{purchase_key[-4:]}" if len(purchase_key) == 17 else f"PDF-{fallback_idx:03d}"

    # 8. Links reais de auditoria (PNCP + Comprasnet + Edital + Ata extraídos do PDF)
    links_bundle = key_to_url.get(purchase_key, {}) if purchase_key else {}
    comprasnet_uri = (
        links_bundle.get("comprasnet_uri")
        or (GovProcurementAPIClient.build_comprasnet_direct_uri(purchase_key) if purchase_key else "")
    )
    pncp_uri = (
        links_bundle.get("pncp_uri")
        or comprasnet_uri
        or links_bundle.get("edital_uri")
        or links_bundle.get("ata_uri")
        or "https://www.gov.br/compras"
    )
    pncp_control_number: Optional[str] = None
    if "/app/editais/" in pncp_uri:
        m_pncp = re.match(r"https?://pncp\.gov\.br/app/editais/(\d{14})/(\d{4})/(\d+)", pncp_uri)
        if m_pncp:
            pncp_control_number = f"{m_pncp.group(1)}-1-{m_pncp.group(3).zfill(6)}/{m_pncp.group(2)}"

    source_inciso = INCISO_LABEL_MAP.get(inciso_roman, f"Inciso {inciso_roman} - Compras.gov.br (PDF Oficial)")

    quote = RawQuoteInput(
        id_compra_item=f"{purchase_key}_{numero_item_compra or fallback_idx}" if purchase_key else f"PDF_{item_meta['code']}_{fallback_idx}",
        purchase_number_year=purchase_num_year,
        buyer_uasg=buyer_uasg or "000000",
        buyer_org_name=buyer_org_name[:160],
        buyer_uf=buyer_uf,
        supplier_cnpj=supplier_cnpj or "Não informado",
        supplier_name=supplier_name[:160],
        supply_unit=supply_unit or item_meta["unit"],
        quantity_homologated=qty_homolog,
        unit_price=unit_price,
        purchase_date=purchase_date_iso,
        pncp_or_compras_uri=pncp_uri,
        brand=brand or None,
        pncp_control_number=pncp_control_number,
        purchase_key=purchase_key or None,
        forma_compra=forma_compra or None,
        modalidade_codigo=modalidade or None,
        municipio=municipio or None,
        nome_uasg=nome_uasg or None,
        objeto_compra=objeto_compra or None,
        source_inciso=source_inciso,
        esfera=esfera or None,
        numero_item_compra=numero_item_compra or None,
        criterio_julgamento=criterio or None,
        is_extended_24m=item_meta["window_months"] > 12,
        comprasnet_uri=comprasnet_uri or None,
    )
    return quote, compoe_sim


def _build_unsanitized_report(
    item_meta: Dict[str, Any],
    compoe_sim: List[RawQuoteInput],
    compoe_nao: List[RawQuoteInput],
    pdf_meta: Dict[str, Any],
) -> Dict[str, Any]:
    """
    Constrói o relatório IN 65 preservando integralmente as cotações 'Compõe = Sim'
    do PDF oficial do Compras.gov.br, sem aplicar corte estatístico automático.
    """
    all_raw = compoe_sim + compoe_nao
    raw_metrics = IN65StatisticalEngine._compute_metrics([q.unit_price for q in all_raw], k_std=1.0)
    sanitized_metrics = IN65StatisticalEngine._compute_metrics([q.unit_price for q in compoe_sim], k_std=1.0)

    cv_final = sanitized_metrics.cv_percent or 0.0
    is_homogeneous = cv_final <= 25.0
    has_min_three = sanitized_metrics.sample_size >= 3

    pdf_method = item_meta.get("adopted_pdf_method") or ""
    if pdf_method == "MEDIA" and sanitized_metrics.mean is not None:
        adopted_param = "MEDIA"
        final_price = round_2(sanitized_metrics.mean)
    elif pdf_method == "MEDIANA" and sanitized_metrics.median is not None:
        adopted_param = "MEDIANA"
        final_price = round_2(sanitized_metrics.median)
    elif pdf_method == "MENOR_PRECO" and sanitized_metrics.min_price is not None:
        adopted_param = "MENOR_PRECO"
        final_price = round_2(sanitized_metrics.min_price)
    elif is_homogeneous and sanitized_metrics.mean is not None:
        adopted_param = "MEDIA"
        final_price = round_2(sanitized_metrics.mean)
    else:
        adopted_param = "MEDIANA"
        final_price = round_2(sanitized_metrics.median or 0.0)

    valid_list: List[AuditedQuoteOutput] = [
        AuditedQuoteOutput(**asdict(q), is_outlier=False, purge_status="VALIDA", purge_justification=None)
        for q in compoe_sim
    ]
    purged_list: List[AuditedQuoteOutput] = [
        AuditedQuoteOutput(
            **asdict(q),
            is_outlier=True,
            purge_status="EXPURGADA_MANUAL",
            purge_justification="Desmarcada no Relatório Oficial do Compras.gov.br (Compõe = Não).",
        )
        for q in compoe_nao
    ]

    num_pesq = pdf_meta.get("numero_pesquisa") or "S/N"
    uasg_pesq = pdf_meta.get("uasg") or "N/I"
    justification = (
        f"Pesquisa de preços importada diretamente do Relatório Detalhado Oficial do Compras.gov.br "
        f"(Pesquisa nº {num_pesq} — UASG {uasg_pesq}), preservando integralmente as {len(valid_list)} cotações "
        f"marcadas como 'Compõe = Sim' sem aplicação de saneamento estatístico adicional (opção do operador). "
        f"Parâmetro adotado: {adopted_param} (R$ {final_price:.2f}; CV = {cv_final:.2f}%)."
    )

    window_months = int(item_meta.get("window_months") or 12)
    temporal_val = build_temporal_legal_validation(window_months)

    report = IN65ResearchReport(
        catmat_catser_code=item_meta["code"],
        item_description=item_meta["description"],
        target_supply_unit=item_meta["unit"],
        cv_homogeneity_threshold_percent=25.0,
        std_dev_multiplier=1.0,
        raw_metrics=raw_metrics,
        sanitized_metrics=sanitized_metrics,
        is_homogeneous=is_homogeneous,
        has_minimum_three_quotes=has_min_three,
        adopted_parameter=adopted_param,
        final_estimated_unit_price=final_price,
        legal_methodology_justification=justification,
        valid_quotes=valid_list,
        purged_quotes=purged_list,
        search_window_months=window_months,
        is_extended_24m=window_months > 12,
        temporal_spectrum=temporal_val["spectrum_code"],
        temporal_legal_validation=temporal_val,
    )
    rep_dict = report.to_dict()
    rep_dict["item_type"] = item_meta["type"]
    rep_dict["source_origin"] = "IMPORTACAO_PDF_COMPRAS_GOV"
    rep_dict["apply_sanitization"] = False
    rep_dict["gov_pdf_metadata"] = pdf_meta
    return rep_dict


def _build_sanitized_report(
    item_meta: Dict[str, Any],
    compoe_sim: List[RawQuoteInput],
    compoe_nao: List[RawQuoteInput],
    pdf_meta: Dict[str, Any],
) -> Dict[str, Any]:
    """
    Aplica o Motor Estatístico Oficial IN 65/2021 (duplo estágio: IQR + μ ± σ)
    sobre as cotações 'Compõe = Sim' importadas do PDF oficial do Compras.gov.br.
    """
    engine = IN65StatisticalEngine()
    # Normaliza a unidade das cotações que já compõem o item no PDF oficial
    # para evitar falso expurgo por variação textual (ex.: 'Unidade' vs 'UN')
    normalized_sim: List[RawQuoteInput] = []
    for q in compoe_sim:
        q_copy = RawQuoteInput(**asdict(q))
        if not q_copy.supply_unit or q_copy.supply_unit.upper() == item_meta["unit"].upper():
            q_copy.supply_unit = item_meta["unit"]
        normalized_sim.append(q_copy)

    report = engine.process_quotes(
        catmat_code=item_meta["code"],
        item_description=item_meta["description"],
        target_unit=item_meta["unit"],
        quotes=normalized_sim,
    )
    # Adiciona cotações que vieram com 'Compõe = Não' no PDF como expurgadas manuais
    for q in compoe_nao:
        report.purged_quotes.append(
            AuditedQuoteOutput(
                **asdict(q),
                is_outlier=True,
                purge_status="EXPURGADA_MANUAL",
                purge_justification="Desmarcada no Relatório Oficial do Compras.gov.br (Compõe = Não).",
            )
        )

    window_months = int(item_meta.get("window_months") or 12)
    temporal_val = build_temporal_legal_validation(window_months)
    report.search_window_months = window_months
    report.is_extended_24m = window_months > 12
    report.temporal_spectrum = temporal_val["spectrum_code"]
    report.temporal_legal_validation = temporal_val

    num_pesq = pdf_meta.get("numero_pesquisa") or "S/N"
    uasg_pesq = pdf_meta.get("uasg") or "N/I"
    report.legal_methodology_justification = (
        f"[Origem: Relatório Detalhado Oficial do Compras.gov.br — Pesquisa nº {num_pesq} / UASG {uasg_pesq} | "
        f"Saneamento Estatístico Automático IN 65/2021 Ativado] "
        + report.legal_methodology_justification
    )

    rep_dict = report.to_dict()
    rep_dict["item_type"] = item_meta["type"]
    rep_dict["source_origin"] = "IMPORTACAO_PDF_COMPRAS_GOV"
    rep_dict["apply_sanitization"] = True
    rep_dict["gov_pdf_metadata"] = pdf_meta
    return rep_dict


def parse_gov_price_research_pdf(
    pdf_bytes: bytes,
    apply_sanitization: bool = True,
    progress_cb=None,
) -> Dict[str, Any]:
    """
    Ponto de entrada principal: lê bytes de um PDF oficial "Relatório Detalhado"
    do Compras.gov.br e retorna um payload 100% compatível com `/api/v1/prices/batch-research`.
    """
    if not pdf_bytes or len(pdf_bytes) < 100:
        raise ValueError("Arquivo PDF vazio ou inválido.")

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        if not pdf.pages:
            raise ValueError("O arquivo PDF não contém páginas legíveis.")
        first_page_text, pages_text, key_to_url = _extract_pages_and_hyperlinks_single_pass(
            pdf, progress_cb=progress_cb
        )
        if progress_cb is not None:
            progress_cb(len(pdf.pages) + 1, max(1, len(pdf.pages) + 2), "Extraindo itens, cotações e aplicando estatística IN 65/2021...")
        if "Relatório de pesquisa de preço" not in first_page_text and "Itens cotados" not in first_page_text:
            raise ValueError(
                "O PDF enviado não parece ser um 'Relatório de pesquisa de preço — Relatório Detalhado' "
                "exportado do Compras.gov.br."
            )
        pdf_meta = _parse_header_metadata(first_page_text)
        full_text = "\n".join(pages_text)
        del pages_text

    # Divide o documento em blocos por 'Item: N'
    item_splits = list(re.finditer(r"(?m)^Item:\s*(\d+)\s*$", full_text))
    if not item_splits:
        raise ValueError("Nenhum bloco 'Item: N' foi localizado no Relatório Detalhado do Compras.gov.br.")

    results: List[Dict[str, Any]] = []
    for i, match in enumerate(item_splits):
        item_num = int(match.group(1))
        start_pos = match.end()
        end_pos = item_splits[i + 1].start() if i + 1 < len(item_splits) else len(full_text)
        item_body = full_text[start_pos:end_pos].strip()

        quote_blocks = re.split(
            r"(?m)^Nº\s+Inciso\s+Nome\s+Quantidade\s+Unidade\s+Preço\s+unitário\s+Data\s+Compõe\s*$",
            item_body,
        )
        item_header_text = quote_blocks[0]
        item_meta = _parse_item_header(item_header_text, item_num)

        compoe_sim: List[RawQuoteInput] = []
        compoe_nao: List[RawQuoteInput] = []

        for q_idx, q_block in enumerate(quote_blocks[1:], start=1):
            parsed_q = _parse_single_quote_block(q_block, item_meta, key_to_url, q_idx)
            if not parsed_q:
                continue
            q_obj, is_sim = parsed_q
            if is_sim:
                compoe_sim.append(q_obj)
            else:
                compoe_nao.append(q_obj)

        # Fallback de segurança: se todas vieram como Não, usa todas para não zerar
        if not compoe_sim and compoe_nao:
            compoe_sim = compoe_nao
            compoe_nao = []

        has_data = len(compoe_sim) > 0
        if has_data:
            if apply_sanitization:
                rep_dict = _build_sanitized_report(item_meta, compoe_sim, compoe_nao, pdf_meta)
            else:
                rep_dict = _build_unsanitized_report(item_meta, compoe_sim, compoe_nao, pdf_meta)
            unit_est = float(rep_dict.get("final_estimated_unit_price") or 0.0)
        else:
            unit_est = 0.0
            rep_dict = {
                "catmat_catser_code": item_meta["code"],
                "item_description": item_meta["description"],
                "target_supply_unit": item_meta["unit"],
                "valid_quotes": [],
                "purged_quotes": [],
                "sanitized_metrics": None,
                "raw_metrics": None,
                "search_window_months": item_meta["window_months"],
                "is_extended_24m": item_meta["window_months"] > 12,
                "source_origin": "IMPORTACAO_PDF_COMPRAS_GOV",
                "apply_sanitization": apply_sanitization,
            }

        qty = float(item_meta["qty"])
        results.append({
            "item_index": item_num,
            "code": item_meta["code"],
            "type": item_meta["type"],
            "unit": item_meta["unit"],
            "qty": qty,
            "has_data": has_data,
            "status": "SUCCESS" if has_data else "NO_DATA",
            "message": (
                f"Importado do PDF Oficial Compras.gov.br ({len(compoe_sim) + len(compoe_nao)} cotações extraídas; "
                f"{'saneamento IN 65 aplicado' if apply_sanitization else 'cotações preservadas sem saneamento'})"
                if has_data
                else "Item sem cotações legíveis no PDF."
            ),
            "search_window_months": item_meta["window_months"],
            "is_extended_24m": item_meta["window_months"] > 12,
            "unit_price": unit_est,
            "total_price": round_2(qty * unit_est),
            "report": rep_dict,
        })

    total_lote = round_2(sum(r["total_price"] for r in results))
    total_quotes = sum(
        len((r["report"].get("valid_quotes") or [])) + len((r["report"].get("purged_quotes") or []))
        for r in results
    )

    return {
        "status": "SUCCESS",
        "source_origin": "IMPORTACAO_PDF_COMPRAS_GOV",
        "apply_sanitization": apply_sanitization,
        "metadata": {
            **pdf_meta,
            "total_quotes_extracted": total_quotes,
            "hyperlinks_resolved": len(key_to_url),
        },
        "total_items": len(results),
        "total_lote": total_lote,
        "results": results,
    }
