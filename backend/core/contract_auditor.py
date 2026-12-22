# -*- coding: utf-8 -*-
"""
SUBMÓDULO 2B — CORRETOR & AUDITOR CIRÚRGICO DE CONTRATOS ADMINISTRATIVOS E ADITIVOS
Hermenêutica e Jurisprudência Aplicadas:
- Lei nº 14.133/2021: Art. 92 (19 incisos obrigatórios + §§ 1º e 3º), Art. 94 (PNCP 20/10 dias úteis),
  Art. 96–99 (Garantia 5%/10%), Arts. 105–114 (Vigência/Prorrogação), Art. 117 (Gestão/Fiscalização),
  Art. 124–125 (Alterações e tetos 25%/50%), Art. 134–136 (Reajuste, Repactuação, Fato do Príncipe, Apostilamento),
  Art. 137–139 (Extinção), Art. 140 (Recebimento Provisório/Definitivo), Arts. 155–163 (Sanções).
- Jurisprudência TCU:
  * Acórdão TCU nº 749/2010-Plenário (Vedação à compensação entre acréscimos e supressões no cálculo dos 25%)
  * Art. 92, § 3º / Jurisprudência TCU (Data-base do reajuste vinculada à data do ORÇAMENTO ESTIMADO, não da assinatura)
- Normas 2025/2026:
  * Manual Operacional de Gestão e Fiscalização Contratual SEGES/MGI (Jun/2025)
  * Contratos.gov.br v2.14 (Set/2026 — IMR/Glosa, Recebimento Provisório/Definitivo)
  * Guia SEGES Reforma Tributária (Nov/2026 — EC 132/2023, LC 214/2025, IBS/CBS, NCM/NBS, PCFP/DEMO)
  * Guia Reembolso-Creche nos Contratos Federais (Abr/2026 — DEMO)
"""

from __future__ import annotations

import io
import os
import re
from datetime import date
from typing import Any, Dict, List
from xml.sax.saxutils import escape as _xml_escape

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Inches, Pt, RGBColor
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

try:
    from core.dossier_ingestor import ingest_dossier_bytes
except ImportError:
    from dossier_ingestor import ingest_dossier_bytes

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BRASAO_PATH = os.path.join(BASE_DIR, "brasao_oficial.png")

# Mapa completo das 19 cláusulas obrigatórias do Art. 92 da Lei nº 14.133/2021
ART92_MANDATORY_CLAUSES = [
    ("Inc. I", "Objeto e elementos característicos", [r"cl[aá]usula\s+primeira|do\s+objeto|objeto\s+do\s+presente\s+instrumento"]),
    ("Inc. II", "Vinculação ao edital / TR / proposta vencedora", [r"vinculam\s+esta\s+contrata|vincula[cç][aã]o\s+ao\s+(?:edital|termo|aviso)"]),
    ("Inc. III", "Legislação aplicável (Lei nº 14.133/2021) e casos omissos", [r"14\.133/2021|14\.133,?\s+de\s+2021|casos\s+omissos"]),
    ("Inc. IV", "Regime de execução ou forma de fornecimento", [r"regime\s+de\s+execu[cç][aã]o|forma\s+de\s+fornecimento|modelo\s+de\s+execu[cç][aã]o"]),
    ("Inc. V", "Preço, condições de pagamento e data-base do reajuste", [r"do\s+pre[cç]o|condi[cç][oõ]es\s+de\s+pagamento|reajuste|repactua[cç][aã]o"]),
    ("Inc. VI", "Critérios de medição, liquidação e pagamento (IMR/Glosa)", [r"medi[cç][aã]o|liquida[cç][aã]o|glosa|\bimr\b|nota\s+fiscal"]),
    ("Inc. VII", "Prazos de início, conclusão, entrega e recebimento (Art. 140)", [r"recebimento\s+provis[oó]rio|recebimento\s+definitivo|prazo\s+de\s+(?:entrega|execu[cç][aã]o|vig[eê]ncia)"]),
    ("Inc. VIII", "Crédito / Dotação Orçamentária (PTRES / ND / Empenho)", [r"dota[cç][aã]o\s+or[cç]ament|cr[eé]dito\s+or[cç]ament|\bptres\b|nota\s+de\s+empenho"]),
    ("Inc. IX", "Matriz de Riscos (quando aplicável — Art. 22/103)", [r"matriz\s+de\s+risco|aloca[cç][aã]o\s+de\s+risco"]),
    ("Inc. X-XI", "Prazo de resposta a pedido de repactuação/reequilíbrio", [r"reequil[ií]brio\s+econ[oô]mico|repactua[cç][aã]o|restabelecimento\s+do\s+equil[ií]brio"]),
    ("Inc. XII", "Garantia de Execução (Art. 96–99) ou dispensa motivada", [r"garantia\s+de\s+execu[cç][aã]o|garantia\s+contratual|n[aã]o\s+haver[aá]\s+exig[eê]ncia\s+de\s+garantia"]),
    ("Inc. XIII", "Garantia técnica mínima / assistência / manutenção", [r"garantia\s+(?:t[eé]cnica|do\s+objeto|legal)|assist[eê]ncia\s+t[eé]cnica"]),
    ("Inc. XIV", "Direitos, responsabilidades e sanções (Arts. 155–163)", [r"infra[cç][oõ]es\s+e\s+san[cç][oõ]es|obriga[cç][oõ]es\s+do\s+contratante|obriga[cç][oõ]es\s+do\s+contratado"]),
    ("Inc. XVI", "Obrigação de manter condições de habilitação (Art. 68/92, XVI)", [r"manter.*condi[cç][oõ]es\s+de\s+habilita|regularidade\s+fiscal\s+durante"]),
    ("Inc. XVII", "Reserva de cargos PCD / Reabilitados / Aprendiz (Art. 92, XVII)", [r"reserva\s+de\s+cargos|pessoa\s+com\s+defici[eê]ncia|reabilitado\s+da\s+previd"]),
    ("Inc. XVIII", "Modelo de Gestão e Fiscalização do Contrato (Art. 117)", [r"gest[aã]o\s+(?:e\s+fiscaliza[cç][aã]o\s+)?do\s+contrato|fiscal\s+(?:t[eé]cnico|administrativo)|art\.?\s*117"]),
    ("Inc. XIX", "Hipóteses de Extinção Contratual (Arts. 137–139)", [r"da\s+extin[cç][aã]o|extin[cç][aã]o\s+contratual|art\.?\s*137"]),
    ("Art. 92, § 1º", "Foro da Justiça Federal (Seção Judiciária competente)", [r"foro|justi[cç]a\s+federal|se[cç][aã]o\s+judici[aá]ria"]),
    ("Art. 94 / LGPD", "Publicação no PNCP (condição de eficácia) + LGPD (Lei 13.709/18)", [r"\bpncp\b|portal\s+nacional\s+de\s+contrata|lgpd|13\.709/2018"]),
]


def audit_contract_text(
    text: str,
    contract_kind: str = "GERAL",
    filename: str = "Minuta_Contrato.docx",
) -> Dict[str, Any]:
    """
    Audita minuciosamente uma minuta de Contrato Administrativo ou Termo Aditivo.
    100% determinístico, reproduzível e isento de alucinação.
    """
    raw = str(text or "")
    low = raw.lower()
    kind_up = str(contract_kind or "GERAL").upper()

    clauses_matrix: List[Dict[str, Any]] = []
    present_cnt = 0
    for inc, titulo, pats in ART92_MANDATORY_CLAUSES:
        ok = any(re.search(p, low, flags=re.I) for p in pats)
        if ok:
            present_cnt += 1
        clauses_matrix.append({
            "inciso": inc,
            "clausula": titulo,
            "status": "CONFORME" if ok else "AUSENTE_OU_INCOMPLETA",
            "ok": ok,
        })

    findings: List[Dict[str, str]] = []

    # 1. Legislação revogada (vício insanável)
    if re.search(r"lei\s*n?[º°]?\s*8\.?666|lei\s*n?[º°]?\s*10\.?520|decreto\s*n?[º°]?\s*10\.?024", low):
        findings.append({
            "id": "C01",
            "criticidade": "CRITICO",
            "clausula": "Preâmbulo / Fundamentação Legal",
            "achado": "Detectada remissão a norma expressamente revogada (Lei nº 8.666/1993, Lei nº 10.520/2002 ou Decreto nº 10.024/2019).",
            "fundamentacao": "Art. 193, II da Lei nº 14.133/2021 (revogação integral).",
            "correcao_sugerida": "Substituir todas as remissões revogadas pela Lei nº 14.133/2021 e regulamentos vigentes (IN SEGES/ME nº 65/2021, nº 67/2021 e nº 73/2022).",
        })

    # 2. Erro clássico TCU: data-base do reajuste vinculada à assinatura em vez do orçamento estimado (Art. 92, § 3º)
    if re.search(r"reajuste.*(?:data\s+da\s+assinatura|assinatura\s+do\s+contrato|apresenta[cç][aã]o\s+da\s+proposta)", low):
        findings.append({
            "id": "C02",
            "criticidade": "CRITICO",
            "clausula": "Cláusula de Reajuste (Art. 92, § 3º)",
            "achado": "A minuta vincula o interregno de 12 meses do reajuste à data da assinatura ou da proposta, violando o Art. 92, § 3º da Lei nº 14.133/2021.",
            "fundamentacao": "Art. 92, § 3º e Art. 25, § 7º da Lei nº 14.133/2021 + Modelos AGU 14.133.",
            "correcao_sugerida": "Alterar a data-base do reajuste estritamente para a DATA DO ORÇAMENTO ESTIMADO (ou data da planilha/pesquisa de preços consolidada).",
        })

    # 3. Termo Aditivo — limites Art. 125 (25% / 50%) e vedação de compensação (Acórdão TCU 749/2010-P)
    is_aditivo = kind_up == "ADITIVO" or bool(re.search(r"termo\s+aditivo|acr[eé]scimo|supress[aã]o", low))
    if is_aditivo:
        pcts = [float(m.group(1).replace(",", ".")) for m in re.finditer(r"(\d{1,2}(?:[,\.]\d{1,2})?)\s*%", raw)]
        over_25 = [p for p in pcts if p > 25.0 and p != 50.0]
        if over_25:
            findings.append({
                "id": "C03",
                "criticidade": "CRITICO",
                "clausula": "Limites de Alteração Quantitativa (Art. 125)",
                "achado": f"Percentual detectado ({max(over_25):.1f}%) excede o limite ordinário de 25% do valor inicial atualizado do contrato.",
                "fundamentacao": "Art. 125 da Lei nº 14.133/2021 e Acórdão TCU nº 749/2010-Plenário (vedada compensação entre acréscimos e supressões).",
                "correcao_sugerida": "Limitar acréscimos/supressões isoladamente a 25% (ou 50% exclusivamente para acréscimo em reforma de edifício ou equipamento).",
            })

    # 4. Publicação no PNCP (condição indispensável de eficácia — Art. 94)
    if not re.search(r"\bpncp\b|portal\s+nacional\s+de\s+contrata", low):
        findings.append({
            "id": "C04",
            "criticidade": "ALTO",
            "clausula": "Publicação no PNCP (Art. 94)",
            "achado": "Ausência de cláusula expressa de divulgação no Portal Nacional de Contratações Públicas (PNCP).",
            "fundamentacao": "Art. 94 da Lei nº 14.133/2021 (condição indispensável para eficácia do contrato: 20 dias úteis licitação / 10 dias úteis contratação direta).",
            "correcao_sugerida": "Inserir Cláusula de Publicação vinculando a eficácia do instrumento à divulgação no PNCP no prazo legal.",
        })

    # 5. Reforma Tributária 2026 (Guia SEGES Nov/2026)
    if not re.search(r"ibs|cbs|reforma\s+tribut|ec\s*n?[º°]?\s*132|lc\s*n?[º°]?\s*214", low):
        findings.append({
            "id": "C05",
            "criticidade": "MEDIO",
            "clausula": "Premissas da Reforma Tributária (EC 132/2023 / LC 214/2025)",
            "achado": "Minuta sem cláusula de tratamento tributário para a transição IBS/CBS (2026–2027).",
            "fundamentacao": "Guia SEGES/MGI (Nov/2026) + Art. 134 da Lei nº 14.133/2021.",
            "correcao_sugerida": "Incluir cláusula de premissas tributárias (NCM/NBS, regime tributário e revisão por fato do príncipe mediante comprovação na planilha).",
        })

    # 6. Cláusula ilegal vedando reequilíbrio tributário (Art. 134)
    if re.search(r"vedado\s+qualquer\s+reequil[ií]brio.*tribut", low):
        findings.append({
            "id": "C06",
            "criticidade": "CRITICO",
            "clausula": "Vedação Ilegal a Revisão Tributária",
            "achado": "Cláusula proíbe revisão por criação/alteração de tributos, contrariando expressamente o Art. 134 da Lei nº 14.133/2021.",
            "fundamentacao": "Art. 134 da Lei nº 14.133/2021 (alteração superveniente de tributos ou encargos legais).",
            "correcao_sugerida": "Excluir a vedação absoluta e adotar a redação padrão AGU assegurando análise técnica de impacto real.",
        })

    # 7. DEMO (Dedicação Exclusiva de Mão de Obra) — PCFP, Conta Vinculada e Reembolso-Creche (Abr/2026)
    is_demo = kind_up == "DEMO" or bool(re.search(r"dedica[cç][aã]o\s+exclusiva|\bpcfp\b|posto\s+de\s+trabalho", low))
    if is_demo and not re.search(r"conta[- ]dep[oó]sito\s+vinculada|fato\s+gerador", low):
        findings.append({
            "id": "C07",
            "criticidade": "ALTO",
            "clausula": "Proteção Trabalhista em DEMO (Art. 121, § 3º)",
            "achado": "Contrato com Dedicação Exclusiva de Mão de Obra sem previsão de Conta-Depósito Vinculada ou Pagamento pelo Fato Gerador.",
            "fundamentacao": "Art. 121, § 3º da Lei nº 14.133/2021 + IN SEGES/MP nº 05/2017 + Guia Reforma Tributária DEMO (Nov/2026).",
            "correcao_sugerida": "Inserir mecanismo obrigatório de controle trabalhista (Conta Vinculada ou Fato Gerador) e cláusula de repactuação por CCT.",
        })

    # 8. Cláusulas ausentes do Art. 92
    missing_clauses = [c for c in clauses_matrix if not c["ok"]]
    for idx_m, mc in enumerate(missing_clauses[:8], start=1):
        findings.append({
            "id": f"M{idx_m:02d}",
            "criticidade": "ALTO",
            "clausula": f"Art. 92 ({mc['inciso']}) — {mc['clausula']}",
            "achado": f"Cláusula obrigatória não localizada ou incompleta: {mc['clausula']}.",
            "fundamentacao": f"Art. 92, {mc['inciso']} da Lei nº 14.133/2021 (Modelos Oficiais AGU).",
            "correcao_sugerida": f"Inserir redação padrão AGU contemplando integralmente '{mc['clausula']}'.",
        })

    base_score = round((present_cnt / len(ART92_MANDATORY_CLAUSES)) * 100.0, 1)
    crit_count = sum(1 for f in findings if f["criticidade"] == "CRITICO")
    score = max(10.0, round(base_score - crit_count * 12.0, 1))

    return {
        "status": "SUCCESS",
        "filename": filename,
        "contract_kind": kind_up,
        "compliance_score": score,
        "clausulas_conformes": present_cnt,
        "total_clausulas_art92": len(ART92_MANDATORY_CLAUSES),
        "art92_matrix": clauses_matrix,
        "findings": findings,
        "critical_count": crit_count,
        "original_text_preview": raw[:3000],
    }


def audit_contract_file_bytes(file_bytes: bytes, filename: str = "Contrato.docx", contract_kind: str = "GERAL") -> Dict[str, Any]:
    text, files_read = ingest_dossier_bytes(file_bytes, filename)
    if len(text.strip()) < 30:
        raise ValueError("Não foi possível extrair texto da minuta de contrato enviada.")
    res = audit_contract_text(text, contract_kind=contract_kind, filename=filename)
    res["files_read"] = files_read
    return res


def build_contract_audit_report_docx(audit: Dict[str, Any], om_name: str = "MARINHA DO BRASIL") -> bytes:
    """Gera Parecer Técnico de Auditoria Contratual (.DOCX) com mapa dos 19 incisos do Art. 92 e plano de correção."""
    doc = docx.Document()
    for s in doc.sections:
        s.top_margin = Inches(0.65)
        s.bottom_margin = Inches(0.65)
        s.left_margin = Inches(0.75)
        s.right_margin = Inches(0.75)

    if os.path.exists(BRASAO_PATH):
        try:
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.add_run().add_picture(BRASAO_PATH, width=Inches(0.85))
        except Exception:
            pass

    for txt, sz, b in [
        ("MINISTÉRIO DA DEFESA — COMANDO DA MARINHA", 9.5, True),
        (om_name.upper(), 11, True),
        ("PARECER TÉCNICO DE AUDITORIA DE MINUTA CONTRATUAL (ART. 92 — LEI Nº 14.133/2021)", 11.5, True),
        (f"Arquivo auditado: {audit.get('filename', 'Contrato')} • Score de Conformidade: {audit.get('compliance_score', 0)}% • Emitido em {date.today().strftime('%d/%m/%Y')}", 8.5, False),
    ]:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(txt)
        r.bold = b
        r.font.size = Pt(sz)

    # Tabela 1: Achados e Correções Cirúrgicas (destaque Amarelo = Alteração / Vermelho = Crítico)
    p_h1 = doc.add_paragraph()
    p_h1.paragraph_format.space_before = Pt(8)
    r_h1 = p_h1.add_run("1. ACHADOS JURÍDICOS E CORREÇÕES RECOMENDADAS (PADRÃO AGU / TCU)")
    r_h1.bold = True
    r_h1.font.size = Pt(10)

    findings = audit.get("findings") or []
    if not findings:
        p_ok = doc.add_paragraph("Nenhuma inconformidade crítica ou ausência relevante detectada nos 19 incisos do Art. 92.")
        p_ok.runs[0].font.size = Pt(9)
    else:
        for f in findings:
            pf = doc.add_paragraph()
            pf.paragraph_format.space_after = Pt(4)
            r_tag = pf.add_run(f"[{f['id']} — {f['criticidade']}] {f['clausula']}: ")
            r_tag.bold = True
            r_tag.font.size = Pt(8.5)
            r_tag.font.highlight_color = WD_COLOR_INDEX.RED if f["criticidade"] == "CRITICO" else WD_COLOR_INDEX.YELLOW
            r_body = pf.add_run(f"{f['achado']}\nBase Legal: {f['fundamentacao']}\nCorreção Sugerida: {f['correcao_sugerida']}")
            r_body.font.size = Pt(8.5)

    # Tabela 2: Mapa dos 19 Incisos do Art. 92
    p_h2 = doc.add_paragraph()
    p_h2.paragraph_format.space_before = Pt(8)
    r_h2 = p_h2.add_run("2. CHECKLIST INTEGRAL DAS CLÁUSULAS OBRIGATÓRIAS (ART. 92 DA LEI Nº 14.133/2021)")
    r_h2.bold = True
    r_h2.font.size = Pt(10)

    mat = audit.get("art92_matrix") or []
    tbl = doc.add_table(rows=1 + len(mat), cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = "Table Grid"
    for ci, h in enumerate(["Dispositivo", "Cláusula Obrigatória (AGU)", "Situação"]):
        c = tbl.cell(0, ci)
        tcPr = c._tc.get_or_add_tcPr()
        tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="1E2D3D"/>'))
        r = c.paragraphs[0].add_run(h)
        r.bold = True
        r.font.size = Pt(8)
        r.font.color.rgb = RGBColor(255, 255, 255)
    for ri, row in enumerate(mat, start=1):
        vals = [row["inciso"], row["clausula"], "CONFORME" if row["ok"] else "AUSENTE / REVISAR"]
        for ci, v in enumerate(vals):
            c = tbl.cell(ri, ci)
            if ci == 2:
                fill = "DCFCE7" if row["ok"] else "FEE2E2"
                c._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill}"/>'))
            r = c.paragraphs[0].add_run(v)
            r.font.size = Pt(7.8)
            if ci == 2:
                r.bold = True

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def build_contract_audit_report_pdf(audit: Dict[str, Any], om_name: str = "MARINHA DO BRASIL") -> bytes:
    """Gera Parecer Técnico de Auditoria Contratual em PDF A4 oficial."""
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, leftMargin=1.6 * cm, rightMargin=1.6 * cm, topMargin=1.5 * cm, bottomMargin=1.5 * cm)
    styles = getSampleStyleSheet()
    st_t = ParagraphStyle("CT", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=11, leading=14, alignment=1, textColor=colors.HexColor("#1e2d3d"))
    st_s = ParagraphStyle("CS", parent=styles["Normal"], fontName="Helvetica", fontSize=8, leading=11, alignment=1, textColor=colors.HexColor("#475569"))
    st_b = ParagraphStyle("CB", parent=styles["Normal"], fontName="Helvetica", fontSize=8, leading=10.5, textColor=colors.HexColor("#1e293b"))

    els = [
        Paragraph(_xml_escape(om_name.upper()), st_t),
        Paragraph("PARECER TÉCNICO DE AUDITORIA CONTRATUAL (ART. 92 — LEI Nº 14.133/2021)", st_t),
        Paragraph(_xml_escape(f"Arquivo: {audit.get('filename', 'Contrato')} | Score: {audit.get('compliance_score', 0)}% | Emitido em {date.today().strftime('%d/%m/%Y')}"), st_s),
        Spacer(1, 0.35 * cm),
    ]

    for f in (audit.get("findings") or []):
        bg = "#fee2e2" if f["criticidade"] == "CRITICO" else "#fef3c7"
        els.append(Paragraph(
            f"<font backColor='{bg}'><b>[{_xml_escape(f['id'])} - {_xml_escape(f['criticidade'])}] {_xml_escape(f['clausula'])}</b></font><br/>"
            f"{_xml_escape(f['achado'])}<br/>"
            f"<b>Base Legal:</b> {_xml_escape(f['fundamentacao'])}<br/>"
            f"<b>Correção:</b> {_xml_escape(f['correcao_sugerida'])}",
            st_b,
        ))
        els.append(Spacer(1, 0.2 * cm))

    rows = [[Paragraph("<b>Dispositivo</b>", st_b), Paragraph("<b>Cláusula Obrigatória (Art. 92)</b>", st_b), Paragraph("<b>Status</b>", st_b)]]
    for row in (audit.get("art92_matrix") or []):
        col = "#065f46" if row["ok"] else "#991b1b"
        st_lbl = "CONFORME" if row["ok"] else "AUSENTE"
        rows.append([
            Paragraph(_xml_escape(row["inciso"]), st_b),
            Paragraph(_xml_escape(row["clausula"]), st_b),
            Paragraph(f"<font color='{col}'><b>{st_lbl}</b></font>", st_b),
        ])
    t = Table(rows, colWidths=[2.8 * cm, 11.8 * cm, 3.0 * cm], repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#e2e8f0")),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#cbd5e1")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("PADDING", (0, 0), (-1, -1), 4),
    ]))
    els.append(t)
    doc.build(els)
    return buf.getvalue()
