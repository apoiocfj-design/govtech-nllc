# -*- coding: utf-8 -*-
"""
SUBMÓDULO 2A — MOTOR HERMENÊUTICO DO PROCESSO COMPLETO DA DESPESA & DISPENSAS
Fundamentação Oficial:
- Lei nº 14.133/2021 (Arts. 18, 23, 53, 68, 72, 74, 75 e 94)
- IPPC Geral AGU/MGI (Fev/2024) & IPPC Obras e Serviços de Engenharia AGU/MGI
- IN SEGES/ME nº 65/2021 (Pesquisa de Preços) & IN SEGES/ME nº 67/2021 (Dispensa Eletrônica)
- IN SEGES/ME nº 58/2022 (ETP e dispensa facultativa)
- Decreto Federal nº 12.343/2024 (Atualização anual dos valores da Lei nº 14.133/2021):
    * Art. 75, I (Obras/Engenharia/Manutenção de veículos): R$ 125.451,15
    * Art. 75, II (Outros serviços e compras): R$ 62.725,59
- ON AGU nº 69/2021 (Dispensa de manifestação jurídica em contratações de pequeno valor)
- Guia SEGES/MGI — Reforma Tributária nas Compras Públicas (Nov/2026) & ISO 20400 (Abr/2025)
"""

from __future__ import annotations

import re
from typing import Any, Dict, List

# Limites vigentes atualizados pelo Decreto Federal nº 12.343/2024 (c/c Art. 182 da Lei 14.133/2021)
LIMITE_ART75_I_ENGENHARIA = 125451.15
LIMITE_ART75_II_COMPRAS_SERVICOS = 62725.59


def _has_any(text_low: str, patterns: List[str]) -> bool:
    return any(re.search(p, text_low, flags=re.I) for p in patterns)


def _extract_max_currency(text: str) -> float:
    vals: List[float] = []
    for m in re.finditer(r"R\$\s*([\d\.]+,\d{2})", text or ""):
        try:
            v = float(m.group(1).replace(".", "").replace(",", "."))
            if 0 < v < 1e11:
                vals.append(v)
        except ValueError:
            pass
    return max(vals) if vals else 0.0


def evaluate_expense_process(text: str, filename: str = "") -> Dict[str, Any]:
    """
    Executa análise completa da instrução processual da despesa (IPPC AGU/MGI + Art. 72 + Novo DC),
    retornando enquadramento do rito, matriz das 11 peças obrigatórias, checagem de limites
    do Decreto nº 12.343/2024, alertas de normas revogadas e Reforma Tributária 2026.
    """
    raw = str(text or "")
    low = raw.lower()
    valor_estimado = _extract_max_currency(raw)

    # 1. Enquadramento automático do rito da despesa
    is_engenharia = _has_any(low, [r"\bobra\b", r"servi[cç]o\s+de\s+engenharia", r"\bsinapi\b", r"\bsicro\b", r"\bbdi\b", r"manuten[cç][aã]o\s+de\s+ve[ií]culos"])
    is_inex = _has_any(low, [r"inexigibilidade", r"art\.?\s*74", r"fornecedor\s+exclusivo", r"not[oó]ria\s+especializa"])
    is_dispensa = _has_any(low, [r"dispensa\s+de\s+licita", r"dispensa\s+eletr[oô]nica", r"art\.?\s*75", r"contrata[cç][aã]o\s+direta"])
    is_emergencia = _has_any(low, [r"art\.?\s*75.*viii", r"emerg[eê]ncia", r"calamidade", r"mp\s*n?[º°]?\s*1\.?221"])
    is_pregao = _has_any(low, [r"preg[aã]o\s+eletr[oô]nico", r"concorr[eê]ncia", r"sistema\s+de\s+registro\s+de\s+pre[cç]os", r"\bsrp\b"])

    if is_inex:
        rito = "INEXIGIBILIDADE (Art. 74, Lei nº 14.133/2021)"
        enquadramento_ndc = "Novo DC — Contratação Direta Sem Disputa (Inexigibilidade)"
    elif is_emergencia:
        rito = "DISPENSA EMERGENCIAL / CALAMIDADE (Art. 75, VIII / MP 1.221/2024)"
        enquadramento_ndc = "Novo DC — Dispensa Sem Disputa"
    elif is_dispensa:
        rito = (
            "DISPENSA EM RAZÃO DO VALOR — OBRAS/ENGENHARIA (Art. 75, I)"
            if is_engenharia
            else "DISPENSA EM RAZÃO DO VALOR — COMPRAS/SERVIÇOS (Art. 75, II)"
        )
        enquadramento_ndc = "Novo DC — Dispensa Eletrônica Com Disputa (IN SEGES/ME nº 67/2021 — 3 dias úteis)"
    elif is_pregao:
        rito = "LICITAÇÃO — PREGÃO / CONCORRÊNCIA (Lei nº 14.133/2021)"
        enquadramento_ndc = "Novo DC — Licitação Eletrônica (IN SEGES/ME nº 73/2022)"
    else:
        rito = "PROCESSO DE CONTRATAÇÃO PÚBLICA (Fase Preparatória — Art. 18)"
        enquadramento_ndc = "Novo Divulgação de Compras (Compras.gov.br / PNCP)"

    # 2. Verificação dos limites atualizados (Decreto nº 12.343/2024) e ON AGU nº 69/2021
    limite_aplicavel = LIMITE_ART75_I_ENGENHARIA if is_engenharia else LIMITE_ART75_II_COMPRAS_SERVICOS
    limite_ok = True
    alerta_limite = ""
    if is_dispensa and not is_emergencia and valor_estimado > 0:
        if valor_estimado > limite_aplicavel:
            limite_ok = False
            alerta_limite = (
                f"CRÍTICO: Valor identificado (R$ {valor_estimado:,.2f}) ultrapassa o teto vigente do Art. 75 "
                f"atualizado pelo Decreto nº 12.343/2024 (R$ {limite_aplicavel:,.2f}). "
                f"Veda-se contratação direta por valor; exigir Pregão/Concorrência."
            )
        else:
            alerta_limite = (
                f"Valor identificado (R$ {valor_estimado:,.2f}) compatível com o teto vigente do Decreto nº 12.343/2024 "
                f"(R$ {limite_aplicavel:,.2f}). Aplicável ON AGU nº 69/2021 se usada minuta padronizada."
            )

    # 3. Matriz das 11 Peças Obrigatórias do IPPC AGU/MGI & Art. 72 da Lei nº 14.133/2021
    pecas_spec = [
        ("1. DFD — Formalização da Demanda", "Art. 72, I / Art. 18", [r"\bdfd\b", r"documento\s+de\s+formaliza[cç][aã]o\s+da\s+demanda", r"necessidade\s+da\s+contrata"]),
        ("2. ETP ou Justificativa de Dispensa (IN 58/2022)", "Art. 72, I / IN 58/2022", [r"\betp\b", r"estudo\s+t[eé]cnico\s+preliminar", r"dispensa\s+do\s+etp", r"art\.?\s*14.*58/2022"]),
        ("3. Matriz / Gerenciamento de Riscos", "Art. 18, X / Art. 72, I", [r"matriz\s+de\s+risco", r"mapa\s+de\s+risco", r"gerenciamento\s+de\s+risco"]),
        ("4. Termo de Referência / Projeto Básico", "Art. 6º, XXIII / Art. 72, I", [r"termo\s+de\s+refer[eê]ncia", r"projeto\s+b[aá]sico", r"especifica[cç][aã]o\s+do\s+objeto"]),
        ("5. Pesquisa de Preços (IN 65/2021)", "Art. 23 / Art. 72, II", [r"pesquisa\s+de\s+pre[cç]o", r"in\s*(?:seges/me\s*)?n?[º°]?\s*65", r"mapa\s+comparativo", r"mediana"]),
        ("6. Adequação Orçamentária (PTRES/ND/LRF)", "Art. 72, IV / LRF Art. 16", [r"adequa[cç][aã]o\s+or[cç]ament", r"disponibilidade\s+or[cç]ament", r"\bptres\b", r"natureza\s+de\s+despesa", r"dota[cç][aã]o"]),
        ("7. Controle de Não-Fracionamento (Art. 75, § 1º)", "Art. 75, § 1º / IN 67/2021", [r"fracionamento", r"art\.?\s*75,?\s*§\s*1", r"ramo\s+de\s+atividade", r"12\.343/2024"]),
        ("8. Habilitação & Regularidade (RFB/FGTS/CNDT/SICAF)", "Art. 68 / Art. 72, V", [r"regularidade\s+fiscal", r"\bsicaf\b", r"\bcndt\b", r"\bceis\b", r"\bfgts\b", r"art\.?\s*68"]),
        ("9. Razão da Escolha + Justificativa do Preço", "Art. 72, VI e VII", [r"raz[aã]o\s+da\s+escolha", r"justificativa\s+do\s+pre[cç]o", r"menor\s+pre[cç]o\s+ofertado"]),
        ("10. Autorização do Ordenador + Divulgação PNCP", "Art. 72, VIII e § único / Art. 94", [r"autoriza[cç][aã]o\s+da\s+autoridade", r"ordenador\s+de\s+despesas", r"\bpncp\b", r"novo\s+divulga"]),
        ("11. Parecer Jurídico ou ON AGU nº 69/2021", "Art. 53 / Art. 72, III", [r"parecer\s+jur[ií]dico", r"consultoria\s+jur[ií]dica", r"on\s*(?:agu\s*)?n?[º°]?\s*69", r"advocacia-geral"]),
    ]

    checklist: List[Dict[str, Any]] = []
    present_count = 0
    for titulo, base_legal, pats in pecas_spec:
        ok = _has_any(low, pats)
        if ok:
            present_count += 1
        checklist.append({
            "peca": titulo,
            "base_legal": base_legal,
            "status": "PRESENTE" if ok else "AUSENTE",
            "ok": ok,
        })

    # 4. Alertas críticos transversais (normas revogadas, Reforma Tributária 2026, Sustentabilidade)
    alertas: List[Dict[str, str]] = []
    if _has_any(low, [r"lei\s*n?[º°]?\s*8\.?666", r"lei\s*n?[º°]?\s*10\.?520", r"decreto\s*n?[º°]?\s*10\.?024"]):
        alertas.append({
            "nivel": "CRITICO",
            "titulo": "Remissão a Legislação Revogada (Lei 8.666/93, Lei 10.520/02 ou Dec. 10.024/19)",
            "recomendacao": "Substituir imediatamente todas as referências revogadas pela Lei nº 14.133/2021 e IN SEGES/ME nº 73/2022 ou nº 67/2021.",
        })
    if not limite_ok:
        alertas.append({
            "nivel": "CRITICO",
            "titulo": "Ultrapassagem do Teto Legal de Dispensa (Decreto nº 12.343/2024)",
            "recomendacao": alerta_limite,
        })
    if not _has_any(low, [r"ibs", r"cbs", r"reforma\s+tribut", r"ec\s*n?[º°]?\s*132", r"lc\s*n?[º°]?\s*214"]):
        alertas.append({
            "nivel": "MEDIO",
            "titulo": "Premissas da Reforma Tributária 2026 não mencionadas (Guia SEGES Nov/2026)",
            "recomendacao": "Incluir cláusula de premissas tributárias da transição IBS/CBS (NCM/NBS e Art. 134 da Lei 14.133/2021).",
        })
    if not _has_any(low, [r"sustentabilidade", r"iso\s*20400", r"in\s*(?:slti/mpog\s*)?n?[º°]?\s*0?1/2010", r"12\.305/2010"]):
        alertas.append({
            "nivel": "MEDIO",
            "titulo": "Critérios de Sustentabilidade ausentes (Art. 11, IV e Guia SEGES ISO 20400)",
            "recomendacao": "Inserir critérios de sustentabilidade ambiental/social ou justificar formalmente a inaplicabilidade.",
        })

    score = round((present_count / len(pecas_spec)) * 100.0, 1)
    if not limite_ok:
        score = min(score, 40.0)

    return {
        "status": "SUCCESS",
        "filename": filename,
        "rito_identificado": rito,
        "enquadramento_novo_dc": enquadramento_ndc,
        "valor_estimado_identificado": valor_estimado,
        "limite_decreto_12343": limite_aplicavel,
        "limite_ok": limite_ok,
        "alerta_limite": alerta_limite,
        "score_instrucao": score,
        "pecas_presentes": present_count,
        "total_pecas": len(pecas_spec),
        "checklist_ippc_art72": checklist,
        "alertas_transversais": alertas,
    }
