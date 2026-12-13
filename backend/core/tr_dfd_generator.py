# -*- coding: utf-8 -*-
"""
GERADOR DE MINUTA PRÉ-PREENCHIDA DE DFD / TERMO DE REFERÊNCIA (.DOCX PADRÃO AGU / MARINHA)
Ponte direta da Aba 1 (Pesquisa de Preços em Lote) -> Peça de Planejamento pronta para edição no SEI:
  - Brasão Oficial da República + Cabeçalho Institucional (Comando da Marinha / OM)
  - Seção 1: Definição do Objeto e Tabela Completa de Itens (CATMAT/CATSER, Descrição, Unid, Qtd, Unit., Total)
  - Seção 2: Fundamentação Legal e Metodologia da Estimativa de Preços (Art. 23 Lei 14.133/2021 + IN 65/2021)
  - Seção 3: Controle de Não-Fracionamento da Despesa (Art. 75, § 1º — PDM/Classe CNBS)
  - Seção 4: Critérios de Sustentabilidade, Entrega e Recebimento (Art. 140)
  - Bloco de Assinaturas (Setor Requisitante / Equipe de Planejamento / Ordenador de Despesas)
"""

from __future__ import annotations

import io
import os
from datetime import date
from typing import Any, Dict, List

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Inches, Pt, RGBColor

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BRASAO_PATH = os.path.join(BASE_DIR, "brasao_oficial.png")

MESES_PT = [
    "", "janeiro", "fevereiro", "março", "abril", "maio", "junho",
    "julho", "agosto", "setembro", "outubro", "novembro", "dezembro",
]


def _fmt_brl(val: float) -> str:
    return f"R$ {float(val or 0.0):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _shade_cell(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>'))


def build_tr_dfd_draft_docx_bytes(
    items_results: List[Dict[str, Any]],
    om_name: str = "MARINHA DO BRASIL",
    elaborador_nome: str = "ENCARREGADO DO SETOR DE OBTENÇÃO",
    ordenador_nome: str = "ORDENADOR DE DESPESAS",
    doc_kind: str = "TR_DFD",
    processo_titulo: str = "",
) -> bytes:
    """Gera minuta .DOCX pré-preenchida com todos os itens, códigos e preços estimados do lote."""
    doc = docx.Document()
    for sec in doc.sections:
        sec.top_margin = Inches(0.7)
        sec.bottom_margin = Inches(0.7)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)

    # 1. Brasão e Cabeçalho Institucional
    if os.path.exists(BRASAO_PATH):
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_after = Pt(2)
        p_img.add_run().add_picture(BRASAO_PATH, width=Inches(0.95))

    p_hdr = doc.add_paragraph()
    p_hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_hdr.paragraph_format.line_spacing = 1.08
    p_hdr.paragraph_format.space_after = Pt(8)
    r_h = p_hdr.add_run(
        f"REPÚBLICA FEDERATIVA DO BRASIL\nMINISTÉRIO DA DEFESA\nCOMANDO DA MARINHA\n{om_name.upper()}\n"
    )
    r_h.bold = True
    r_h.font.name = "Calibri"
    r_h.font.size = Pt(10.5)
    r_h.font.color.rgb = RGBColor(15, 23, 42)

    p_tit = doc.add_paragraph()
    p_tit.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_tit.paragraph_format.space_after = Pt(10)
    r_t = p_tit.add_run("MINUTA DE TERMO DE REFERÊNCIA / DOCUMENTO DE FORMALIZAÇÃO DA DEMANDA (DFD)\n")
    r_t.bold = True
    r_t.font.name = "Calibri"
    r_t.font.size = Pt(12)
    r_t.font.color.rgb = RGBColor(30, 45, 61)
    r_sub = p_tit.add_run("Lei Federal nº 14.133/2021 • Instrução Normativa SEGES/ME nº 65/2021 • Padrão AGU")
    r_sub.font.name = "Calibri"
    r_sub.font.size = Pt(9)
    r_sub.font.color.rgb = RGBColor(71, 85, 105)

    def _add_sec(title: str):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(title)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(11)
        r.font.color.rgb = RGBColor(30, 45, 61)

    def _add_p(text: str, bold_prefix: str = ""):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.line_spacing = 1.15
        if bold_prefix:
            rb = p.add_run(bold_prefix)
            rb.bold = True
            rb.font.name = "Calibri"
            rb.font.size = Pt(10)
        r = p.add_run(text)
        r.font.name = "Calibri"
        r.font.size = Pt(10)

    # Calcula totalizadores
    total_global = 0.0
    pdms_seen = set()
    ext_count = 0
    for it in items_results:
        rep = it.get("report") or {}
        qty = float(it.get("qty", 1) or 1)
        u_est = float(rep.get("final_estimated_unit_price") or it.get("unit_price") or 0.0)
        total_global += qty * u_est
        if rep.get("nome_pdm"):
            pdms_seen.add(str(rep["nome_pdm"]))
        if int(rep.get("search_window_months") or 12) > 12 or rep.get("is_extended_24m"):
            ext_count += 1

    # SEÇÃO 1: OBJETO E PLANILHA DE ITENS
    _add_sec("1. CONDIÇÕES GERAIS DA CONTRATAÇÃO E DEFINIÇÃO DO OBJETO (Art. 6º, XXIII, 'a' da Lei nº 14.133/2021)")
    _add_p(
        f"Aquisição/contratação de {len(items_results)} item(ns) especificados na tabela abaixo, nos termos da tabela "
        f"consolidada de preços estimados, conforme condições e exigências estabelecidas neste instrumento, visando atender "
        f"às necessidades administrativas e operacionais de {om_name.upper()}.",
        bold_prefix="1.1. ",
    )

    tbl = doc.add_table(rows=1, cols=7)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    headers = ["ITEM", "CATMAT / CATSER", "ESPECIFICAÇÃO DO OBJETO", "UNID.", "QTD.", "VALOR UNIT. EST.", "VALOR TOTAL EST."]
    widths = [Inches(0.48), Inches(0.95), Inches(2.85), Inches(0.55), Inches(0.55), Inches(0.95), Inches(1.0)]
    for i, h in enumerate(headers):
        cell = tbl.rows[0].cells[i]
        cell.width = widths[i]
        _shade_cell(cell, "1E2D3D")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(8)
        r.font.color.rgb = RGBColor(255, 255, 255)

    for idx, it in enumerate(items_results, start=1):
        rep = it.get("report") or {}
        code = str(rep.get("catmat_catser_code") or it.get("code") or "—")
        itype = "CATSER" if str(it.get("type") or rep.get("item_type") or "").upper() == "SERVICO" else "CATMAT"
        desc = str(rep.get("item_description") or it.get("description") or f"Item {code}")
        unit = str(rep.get("target_supply_unit") or it.get("unit") or "UN")
        qty = float(it.get("qty", 1) or 1)
        u_est = float(rep.get("final_estimated_unit_price") or it.get("unit_price") or 0.0)
        tot = qty * u_est

        row = tbl.add_row().cells
        vals = [str(idx), f"{itype} {code}", desc[:180], unit, f"{qty:g}", _fmt_brl(u_est), _fmt_brl(tot)]
        for ci, v in enumerate(vals):
            row[ci].width = widths[ci]
            if idx % 2 == 0:
                _shade_cell(row[ci], "F8FAFC")
            p = row[ci].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci == 2 else (WD_ALIGN_PARAGRAPH.RIGHT if ci in (5, 6) else WD_ALIGN_PARAGRAPH.CENTER)
            r = p.add_run(v)
            r.font.name = "Calibri"
            r.font.size = Pt(8)
            if ci == 6:
                r.bold = True

    # Linha Total Geral
    tot_row = tbl.add_row().cells
    tot_row[0].merge(tot_row[5])
    _shade_cell(tot_row[0], "FEF3C7")
    _shade_cell(tot_row[6], "E2EFDA")
    p_tl = tot_row[0].paragraphs[0]
    p_tl.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r_tl = p_tl.add_run(f"VALOR GLOBAL ESTIMADO DA CONTRATAÇÃO ({len(items_results)} ITENS): ")
    r_tl.bold = True
    r_tl.font.name = "Calibri"
    r_tl.font.size = Pt(8.5)
    p_tv = tot_row[6].paragraphs[0]
    p_tv.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r_tv = p_tv.add_run(_fmt_brl(total_global))
    r_tv.bold = True
    r_tv.font.name = "Calibri"
    r_tv.font.size = Pt(9)

    # SEÇÃO 2: ESTIMATIVA DE PREÇOS E METODOLOGIA
    _add_sec("2. ESTIMATIVA DO VALOR DA CONTRATAÇÃO E METODOLOGIA (Art. 23 da Lei nº 14.133/2021)")
    _add_p(
        f"O custo estimado total da contratação é de {_fmt_brl(total_global)}, apurado por meio de pesquisa de preços "
        f"conduzida em estrita observância à Instrução Normativa SEGES/ME nº 65/2021, priorizando compras homologadas "
        f"no Compras.gov.br e comprovantes verificáveis no Portal Nacional de Contratações Públicas (PNCP), com "
        f"saneamento estatístico de outliers e memória de cálculo detalhada em anexo (Nota Técnica e Mapa Comparativo).",
        bold_prefix="2.1. ",
    )
    if ext_count > 0:
        _add_p(
            f"Registra-se que {ext_count} item(ns) utilizaram janela temporal ampliada (> 12 meses) diante da baixa "
            f"liquidez na janela prioritária, com ressalva circunstanciada e/ou atualização monetária pelo IPCA "
            f"(Acórdão TCU nº 1.875/2021-Plenário) devidamente documentada nos autos.",
            bold_prefix="2.2. ",
        )

    # SEÇÃO 3: NÃO-FRACIONAMENTO E PLANEJAMENTO
    _add_sec("3. FUNDAMENTAÇÃO DA NECESSIDADE, NATUREZA DE DESPESA E NÃO-FRACIONAMENTO (Art. 75, § 1º)")
    pdm_txt = ", ".join(sorted(pdms_seen)[:8]) if pdms_seen else "conforme classificação CNBS/PDM constante no Mapa Comparativo"
    _add_p(
        f"A presente demanda encontra-se alinhada ao planejamento anual desta Organização Militar e ao controle do "
        f"somatório de despesas de mesma natureza (PDM/Classe: {pdm_txt}), observando-se os limites vigentes do "
        f"Decreto Federal nº 12.343/2024 c/c Art. 75, § 1º da Lei nº 14.133/2021 para vedação ao fracionamento.",
        bold_prefix="3.1. ",
    )

    # Enriquecimento isolado (best-effort) de Naturezas de Despesa oficiais via API v2.0 (limitado aos 10 primeiros itens distintos para latência mínima)
    nd_codes_found = set()
    try:
        try:
            from core.gov_v2_enrichment import fetch_natureza_despesa
        except ImportError:
            from gov_v2_enrichment import fetch_natureza_despesa
        seen_c = set()
        for it in (items_results or [])[:10]:
            c_num = int(it.get("code") or 0)
            if c_num > 0 and c_num not in seen_c:
                seen_c.add(c_num)
                nd_res = fetch_natureza_despesa(c_num, str(it.get("type") or "MATERIAL"), timeout=2.5)
                for nd_obj in (nd_res.get("naturezas") or [])[:2]:
                    fmt = nd_obj.get("codigo_formatado") or nd_obj.get("codigo")
                    if fmt:
                        nd_codes_found.add(fmt)
    except Exception:
        pass
    if nd_codes_found:
        _add_p(
            f"Natureza(s) de Despesa sugerida(s) pelo Catálogo Oficial Compras.gov.br (API v2.0): "
            f"{', '.join(sorted(nd_codes_found)[:8])} (sujeita à confirmação do Setor de Execução Financeira/SIAFI).",
            bold_prefix="3.2. ",
        )

    # SEÇÃO 4: ENTREGA, RECEBIMENTO E SUSTENTABILIDADE
    _add_sec("4. MODELO DE EXECUÇÃO, RECEBIMENTO E CRITÉRIOS DE SUSTENTABILIDADE")
    _add_p(
        "Os bens/serviços deverão ser entregues conforme especificações técnicas do CATMAT/CATSER, sujeitos a "
        "recebimento provisório e definitivo nos termos do Art. 140 da Lei nº 14.133/2021, observando-se, no que "
        "couber, os critérios de sustentabilidade ambiental da IN SLTI/MPOG nº 01/2010, da Lei nº 12.305/2010 e "
        "do Guia de Sustentabilidade SEGES/MGI (alinhado à ISO 20400).",
        bold_prefix="4.1. ",
    )

    # SEÇÃO 5: PREMISSAS TRIBUTÁRIAS DA TRANSIÇÃO (REFORMA TRIBUTÁRIA 2026)
    _add_sec("5. PREMISSAS TRIBUTÁRIAS DA TRANSIÇÃO (REFORMA TRIBUTÁRIA — GUIA SEGES/MGI NOV/2026)")
    _add_p(
        "Em atenção ao Guia '8 Cuidados para preparar as compras públicas para a Reforma Tributária' (SEGES/MGI, "
        "Nov/2026), à EC nº 132/2023 e à LC nº 214/2025, registra-se que os preços de referência coletados refletem "
        "a carga tributária vigente na data da pesquisa. Na fase de seleção e execução contratual durante o período "
        "de transição para IBS/CBS, deverão ser observados o regime tributário do fornecedor (SICAF/RFB), a "
        "classificação fiscal aplicável (NCM/SH ou NBS) e o disposto no Art. 134 da Lei nº 14.133/2021.",
        bold_prefix="5.1. ",
    )

    # BLOCO DE ASSINATURAS
    hoje = date.today()
    p_dt = doc.add_paragraph()
    p_dt.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_dt.paragraph_format.space_before = Pt(14)
    p_dt.paragraph_format.space_after = Pt(16)
    r_dt = p_dt.add_run(f"Em {hoje.day} de {MESES_PT[hoje.month]} de {hoje.year}.")
    r_dt.font.name = "Calibri"
    r_dt.font.size = Pt(9.5)

    sig_t = doc.add_table(rows=1, cols=2)
    sig_t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for idx_s, (nome, cargo) in enumerate([
        (elaborador_nome.upper(), "RESPONSÁVEL PELO PLANEJAMENTO / SETOR REQUISITANTE"),
        (ordenador_nome.upper(), "ORDENADOR DE DESPESAS / AUTORIDADE COMPETENTE"),
    ]):
        c = sig_t.rows[0].cells[idx_s]
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = p.add_run("________________________________________\n")
        r1.bold = True
        r2 = p.add_run(f"{nome}\n")
        r2.bold = True
        r2.font.size = Pt(9)
        r3 = p.add_run(cargo)
        r3.font.size = Pt(8)
        r3.font.color.rgb = RGBColor(71, 85, 105)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()
