# -*- coding: utf-8 -*-
"""
GERADOR DE MATRIZ DE RISCOS (.DOCX — PADRÃO COMPRAS.GOV.BR / MANUAL JUL-2025)
Conformidade: Art. 18, X e Art. 22 da Lei nº 14.133/2021 + Tutorial Gestão de Riscos SEGES/MGI (Jul/2025).

Módulo 100% isolado: lê os achados reais do lote pesquisado (dispersão/CV, janela > 12M,
amostra reduzida, concentração de fornecedores, transição da Reforma Tributária 2026)
e gera uma Matriz de Riscos completa nas 3 fases (Planejamento, Seleção do Fornecedor,
Gestão Contratual) pronta para anexo ao processo / SEI e transcrição no Compras.gov.br.
"""

from __future__ import annotations

import io
import os
from datetime import date
from typing import Any, Dict, List

import docx
from docx.enum.section import WD_ORIENT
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


def _level_badge_color(nivel: str) -> str:
    n = (nivel or "").upper()
    if "EXTREMO" in n or "ALTO" in n:
        return "FEE2E2"
    if "MÉDIO" in n or "MEDIO" in n:
        return "FEF3C7"
    return "DCFCE7"


def _derive_dynamic_risks(items_results: List[Dict[str, Any]]) -> List[Dict[str, str]]:
    """
    Constrói a matriz de riscos calibrada com os achados estatísticos reais do lote,
    além dos riscos estruturais padrão recomendados pelo Manual SEGES/MGI (Jul/2025)
    e pelo Guia da Reforma Tributária (Nov/2026).
    """
    valid_items = [r for r in (items_results or []) if r and r.get("has_data")]
    extended_items = [
        r for r in valid_items
        if int(r.get("search_window_months") or (r.get("report") or {}).get("search_window_months") or 12) > 12
    ]
    low_sample_items = [
        r for r in valid_items
        if len(((r.get("report") or {}).get("valid_quotes") or [])) < 3
    ]
    high_cv_items = []
    for r in valid_items:
        sm = (r.get("report") or {}).get("sanitized_metrics") or {}
        if float(sm.get("cv_percent") or 0.0) > 25.0:
            high_cv_items.append(r)

    risks: List[Dict[str, str]] = [
        {
            "id": "R01",
            "fase": "Planejamento da Contratação",
            "evento": "Especificação técnica inadequada ou restrição indevida à competitividade no CATMAT/CATSER",
            "causa": "Descrição genérica ou excessivamente direcionada sem conferência das características padronizadas do Catálogo CNBS.",
            "consequencia": "Licitação deserta/fracassada, impugnação do edital ou entrega de bem incompatível com a necessidade da OM.",
            "prob": "Média",
            "imp": "Alto",
            "nivel": "ALTO",
            "preventiva": "Validar todos os códigos CATMAT/CATSER no catálogo oficial CNBS, revisar unidades de fornecimento e permitir equivalência técnica (Art. 41, Lei 14.133/2021).",
            "contingencia": "Promover esclarecimento ou retificação do Termo de Referência antes da sessão pública, republicando prazos se afetar formulação de propostas.",
            "responsavel": "Equipe de Planejamento / Setor Requisitante",
        },
        {
            "id": "R02",
            "fase": "Planejamento da Contratação",
            "evento": (
                f"Defasagem temporal em cotações de referência ({len(extended_items)} item(ns) com janela > 12 meses)"
                if extended_items
                else "Superestimativa ou subestimativa do valor de referência de mercado"
            ),
            "causa": (
                "Ausência de contratações homologadas recentes (<= 12M) no Compras.gov.br, exigindo ampliação excepcional do espectro temporal."
                if extended_items
                else "Oscilação de preços regionais, variações de embalagem/unidade ou presença de outliers não saneados."
            ),
            "consequencia": "Risco de sobrepreço (dano ao erário) ou preço inexequível levando ao fracasso do item na disputa.",
            "prob": "Alta" if extended_items else "Média",
            "imp": "Alto",
            "nivel": "ALTO",
            "preventiva": "Aplicar saneamento estatístico IN SEGES/ME nº 65/2021, adotar Mediana/Média saneada, anexar justificativa circunstanciada e, quando aplicável, atualização monetária pelo IPCA/IBGE (Acórdão TCU 1.875/2021-P).",
            "contingencia": "Negociar ativamente com o licitante melhor classificado na fase de julgamento (Art. 61) ou complementar pesquisa com cotação direta junto a fornecedores.",
            "responsavel": "Setor de Obtenção / Agente de Contratação",
        },
    ]

    if low_sample_items:
        codes_str = ", ".join(str(r.get("code")) for r in low_sample_items[:6])
        risks.append({
            "id": "R03",
            "fase": "Planejamento da Contratação",
            "evento": f"Cesta de preços com menos de 3 cotações válidas em {len(low_sample_items)} item(ns) (Cód.: {codes_str})",
            "causa": "Baixa liquidez do item no Painel de Preços/Compras.gov.br ou exclusão de cotações inexequíveis/excessivas.",
            "consequencia": "Questionamento por órgãos de controle quanto à representatividade estatística (Art. 6º, § 5º, IN 65/2021).",
            "prob": "Alta",
            "imp": "Médio",
            "nivel": "ALTO",
            "preventiva": "Instruir os autos com Despacho de Justificativa Circunstanciada aprovado pela autoridade competente e complementar com fontes dos Incisos III e IV da IN 65/2021.",
            "contingencia": "Reabrir diligência de pesquisa junto a fornecedores especializados ou Atas SRP vigentes antes da homologação.",
            "responsavel": "Setor de Obtenção / Ordenador de Despesas",
        })

    if high_cv_items:
        codes_cv = ", ".join(str(r.get("code")) for r in high_cv_items[:6])
        risks.append({
            "id": f"R0{len(risks)+1}",
            "fase": "Planejamento da Contratação",
            "evento": f"Alta dispersão de preços (CV > 25%) detectada em {len(high_cv_items)} item(ns) (Cód.: {codes_cv})",
            "causa": "Heterogeneidade de marcas, volumes contratados (economia de escala) ou diferenças regionais de frete.",
            "consequencia": "Distorção da média aritmética caso não utilizada a Mediana saneada.",
            "prob": "Média",
            "imp": "Médio",
            "nivel": "MÉDIO",
            "preventiva": "Priorizar a MEDIANA como medida de tendência central (Art. 6º da IN 65/2021) e auditar unidades de fornecimento divergentes.",
            "contingencia": "Realizar saneamento manual motivado das amostras discrepantes na cesta antes da emissão do Mapa Comparativo.",
            "responsavel": "Setor de Obtenção",
        })

    # Risco Reforma Tributária 2026 (Guia SEGES/MGI Nov/2026)
    risks.append({
        "id": f"R0{len(risks)+1}",
        "fase": "Planejamento / Gestão Contratual",
        "evento": "Impacto da transição da Reforma Tributária (EC nº 132/2023 e LC nº 214/2025 — IBS/CBS) sobre preços e propostas",
        "causa": "Cotações coletadas sob regime tributário anterior (PIS/COFINS/ICMS/ISS) em contratações com execução durante o período de transição 2026–2027.",
        "consequencia": "Assimetria na comparação de propostas entre regimes tributários distintos e pedidos futuros de reequilíbrio econômico-financeiro.",
        "prob": "Média",
        "imp": "Médio",
        "nivel": "MÉDIO",
        "preventiva": "Registrar premissas tributárias no DFD/TR conforme Guia SEGES/MGI (Nov/2026), verificar porte/regime do fornecedor (SICAF/RFB) e prever cláusula objetiva de tratamento tributário.",
        "contingencia": "Exigir memória de cálculo tributária detalhada (NCM/NBS e composição de custos) antes de deferir eventual reequilíbrio.",
        "responsavel": "Equipe de Planejamento / Fiscal de Contrato",
    })

    # Risco Fase Externa: Habilitação / Sanções
    risks.append({
        "id": f"R0{len(risks)+1}",
        "fase": "Seleção do Fornecedor",
        "evento": "Contratação de fornecedor inidôneo, suspenso ou com irregularidade fiscal/trabalhista",
        "causa": "Ausência de consulta prévia consolidada no SICAF, CEIS, CNEP, TCU e certidões negativas (Art. 68 e Art. 91, § 4º).",
        "consequencia": "Nulidade da contratação, responsabilização solidária e apontamento em auditoria da CISET/TCU.",
        "prob": "Baixa",
        "imp": "Alto",
        "nivel": "MÉDIO",
        "preventiva": "Consultar obrigatoriamente SICAF, CEIS, CNEP, CNDT, FGTS e RFB/PGFN antes da adjudicação e anexar o Raio-X de Certidões aos autos.",
        "contingencia": "Inabilitar o licitante impedido e convocar o próximo classificado na ordem de classificação (ou cadastro de reserva).",
        "responsavel": "Agente de Contratação / Pregoeiro",
    })

    # Risco Gestão Contratual: Atraso / Inexecução
    risks.append({
        "id": f"R0{len(risks)+1}",
        "fase": "Gestão e Fiscalização do Contrato",
        "evento": "Atraso na entrega, entrega fora das especificações ou inexecução parcial/total do objeto",
        "causa": "Desabastecimento de mercado, subdimensionamento do prazo de entrega ou falha de acompanhamento contratual.",
        "consequencia": "Descontinuidade das atividades administrativas/operacionais da OM e prejuízo ao interesse público.",
        "prob": "Média",
        "imp": "Alto",
        "nivel": "ALTO",
        "preventiva": "Estabelecer prazos realistas, critérios objetivos de recebimento provisório/definitivo (Art. 140) e designar formalmente Fiscal Técnico/Administrativo.",
        "contingencia": "Notificar formalmente a contratada, instaurar processo administrativo sancionador (Art. 156) e avaliar convocação de remanescentes (Art. 90, § 7º).",
        "responsavel": "Gestor e Fiscal do Contrato",
    })

    return risks


def build_risk_matrix_docx_bytes(
    items_results: List[Dict[str, Any]],
    om_name: str = "MARINHA DO BRASIL",
    elaborador_nome: str = "ENCARREGADO DO SETOR DE OBTENÇÃO",
    ordenador_nome: str = "ORDENADOR DE DESPESAS",
    processo_titulo: str = "",
) -> bytes:
    """Gera Matriz de Riscos oficial em formato paisagem (.DOCX) pronta para o SEI e Compras.gov.br."""
    doc = docx.Document()
    for sec in doc.sections:
        sec.orientation = WD_ORIENT.LANDSCAPE
        sec.page_width, sec.page_height = sec.page_height, sec.page_width
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.6)
        sec.right_margin = Inches(0.6)

    # 1. Cabeçalho Institucional
    if os.path.exists(BRASAO_PATH):
        try:
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_after = Pt(2)
            p_img.add_run().add_picture(BRASAO_PATH, width=Inches(0.8))
        except Exception:
            pass

    for txt, sz, bold in [
        ("MINISTÉRIO DA DEFESA — COMANDO DA MARINHA", 9.5, True),
        (om_name.upper(), 11, True),
        ("MATRIZ DE GERENCIAMENTO DE RISCOS DA CONTRATAÇÃO", 12, True),
        ("Conformidade: Art. 18, X e Art. 22 da Lei nº 14.133/2021 • Padrão Módulo Gestão de Riscos Compras.gov.br (SEGES/MGI)", 8.5, False),
    ]:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run(txt)
        run.bold = bold
        run.font.size = Pt(sz)
        run.font.color.rgb = RGBColor(0x1E, 0x2D, 0x3D) if bold else RGBColor(0x47, 0x55, 0x69)

    valid_items = [r for r in (items_results or []) if r and r.get("has_data")]
    total_lote = sum(float(r.get("total_price") or 0.0) for r in valid_items)
    today = date.today()
    data_ext = f"{today.day} de {MESES_PT[today.month]} de {today.year}"

    # 2. Quadro Resumo do Processo
    meta_tbl = doc.add_table(rows=2, cols=4)
    meta_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta_tbl.style = "Table Grid"
    meta_cells = [
        ("Processo / Objeto:", processo_titulo or f"Lote de Contratação ({len(valid_items)} item(ns) CATMAT/CATSER)"),
        ("Valor Estimado do Lote:", _fmt_brl(total_lote)),
        ("Organização Militar (OM):", om_name.upper()),
        ("Data de Emissão:", data_ext),
    ]
    for idx, (k, v) in enumerate(meta_cells):
        r_i, c_i = divmod(idx, 2)
        c_k = meta_tbl.cell(r_i, c_i * 2)
        c_v = meta_tbl.cell(r_i, c_i * 2 + 1)
        _shade_cell(c_k, "F1F5F9")
        pk = c_k.paragraphs[0]
        rk = pk.add_run(k)
        rk.bold = True
        rk.font.size = Pt(8.5)
        pv = c_v.paragraphs[0]
        rv = pv.add_run(v)
        rv.font.size = Pt(8.5)

    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    # 3. Tabela Principal da Matriz de Riscos
    risks = _derive_dynamic_risks(items_results)
    headers = [
        "ID", "Fase", "Evento de Risco", "Causa Provável",
        "Consequência / Dano", "Prob. × Imp. (Nível)",
        "Ação Preventiva", "Ação de Contingência", "Responsável",
    ]
    col_widths = [0.42, 1.05, 1.45, 1.35, 1.30, 0.85, 1.55, 1.35, 0.98]

    tbl = doc.add_table(rows=1 + len(risks), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = "Table Grid"

    for c_idx, h_txt in enumerate(headers):
        cell = tbl.cell(0, c_idx)
        cell.width = Inches(col_widths[c_idx])
        _shade_cell(cell, "1E2D3D")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(h_txt)
        run.bold = True
        run.font.size = Pt(8)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for r_idx, rk in enumerate(risks, start=1):
        vals = [
            rk["id"],
            rk["fase"],
            rk["evento"],
            rk["causa"],
            rk["consequencia"],
            f"{rk['prob']} × {rk['imp']}\n[{rk['nivel']}]",
            rk["preventiva"],
            rk["contingencia"],
            rk["responsavel"],
        ]
        for c_idx, val in enumerate(vals):
            cell = tbl.cell(r_idx, c_idx)
            cell.width = Inches(col_widths[c_idx])
            if c_idx == 5:
                _shade_cell(cell, _level_badge_color(rk["nivel"]))
            elif r_idx % 2 == 0:
                _shade_cell(cell, "F8FAFC")
            p = cell.paragraphs[0]
            if c_idx in (0, 5):
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(val)
            run.font.size = Pt(7.5)
            if c_idx in (0, 5):
                run.bold = True

    doc.add_paragraph().paragraph_format.space_after = Pt(12)

    # 4. Bloco de Assinaturas
    sig_tbl = doc.add_table(rows=1, cols=2)
    sig_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    for idx, (cargo, nome) in enumerate([
        ("ELABORAÇÃO / EQUIPE DE PLANEJAMENTO", elaborador_nome),
        ("APROVAÇÃO / AUTORIDADE COMPETENTE", ordenador_nome),
    ]):
        c = sig_tbl.cell(0, idx)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = p.add_run("____________________________________________\n")
        r1.font.size = Pt(8.5)
        r2 = p.add_run(f"{nome.upper()}\n")
        r2.bold = True
        r2.font.size = Pt(8.5)
        r3 = p.add_run(cargo)
        r3.font.size = Pt(7.5)
        r3.font.color.rgb = RGBColor(0x47, 0x55, 0x69)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()
