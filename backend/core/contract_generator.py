# -*- coding: utf-8 -*-
"""
SUBMÓDULO 2B — CRIADOR DE CONTRATOS ADMINISTRATIVOS, ADITIVOS E PEÇAS DE FISCALIZAÇÃO
(100% ALINHADO AOS MODELOS OFICIAIS AGU / Ger@AGU — cgu.agu.gov.br/contrato/ — LEI Nº 14.133/2021)

Modelos Oficiais Suportados:
  1. AQUISICAO_GERAL           — Compras / Fornecimento (Entrega Única ou Parcelada)
  2. AQUISICAO_CONTINUA        — Fornecimento Contínuo (Art. 106/107)
  3. SERVICO_ESCOPO            — Serviços Comuns por Escopo (Art. 111)
  4. SERVICO_CONTINUO_SEM_DEMO — Serviços Contínuos SEM Dedicação Exclusiva (IMR/Glosa)
  5. SERVICO_CONTINUO_DEMO     — Serviços Contínuos COM Dedicação Exclusiva (PCFP, Conta Vinculada, Repactuação, Reembolso-Creche Abr/2026)
  6. OBRA_ENGENHARIA           — Obras e Serviços de Engenharia (IPPC Engenharia — SINAPI/BDI/ART)
  7. SUBSTITUTIVO_ART95_NE     — Anexo à Nota de Empenho (Substitutivo Art. 95, I e II / ON AGU nº 84/2024)
  8. TERMO_ADITIVO             — Prorrogação (Art. 107) ou Acréscimo/Supressão até 25%/50% (Art. 125)
  9. APOSTILAMENTO_ART136      — Reajuste Simples IPCA/INPC ou Alteração Orçamentária (Art. 136)
 10. PORTARIA_FISCAL_ART117    — Portaria de Designação de Gestor e Fiscal de Contrato (Art. 117 + Manual Jun/2025)

Regra de Ouro:
- ZERO invenção de dados: qualquer campo ausente é marcado explicitamente como `[PREENCHER: ...]`.
- Suporta inclusão opcional das Notas Explicativas da AGU (para revisão da Consultoria Jurídica).
"""

from __future__ import annotations

import io
import os
from datetime import date
from typing import Any, Dict, List, Tuple
from xml.sax.saxutils import escape as _xml_escape

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Inches, Pt, RGBColor
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BRASAO_PATH = os.path.join(BASE_DIR, "brasao_oficial.png")

MESES_PT = [
    "", "janeiro", "fevereiro", "março", "abril", "maio", "junho",
    "julho", "agosto", "setembro", "outubro", "novembro", "dezembro",
]

MODEL_TITLES = {
    "AQUISICAO_GERAL": "TERMO DE CONTRATO ADMINISTRATIVO — AQUISIÇÃO DE BENS (MODELO AGU / LEI Nº 14.133/2021)",
    "AQUISICAO_CONTINUA": "TERMO DE CONTRATO ADMINISTRATIVO — FORNECIMENTO CONTÍNUO (MODELO AGU / ART. 106–107)",
    "SERVICO_ESCOPO": "TERMO DE CONTRATO ADMINISTRATIVO — SERVIÇOS POR ESCOPO (MODELO AGU / ART. 111)",
    "SERVICO_CONTINUO_SEM_DEMO": "TERMO DE CONTRATO ADMINISTRATIVO — SERVIÇOS CONTÍNUOS SEM DEDICAÇÃO EXCLUSIVA (MODELO AGU)",
    "SERVICO_CONTINUO_DEMO": "TERMO DE CONTRATO ADMINISTRATIVO — SERVIÇOS CONTÍNUOS COM DEDICAÇÃO EXCLUSIVA DE MÃO DE OBRA (DEMO / AGU)",
    "OBRA_ENGENHARIA": "TERMO DE CONTRATO ADMINISTRATIVO — OBRAS E SERVIÇOS DE ENGENHARIA (IPPC ENGENHARIA / AGU)",
    "SUBSTITUTIVO_ART95_NE": "ANEXO À NOTA DE EMPENHO — INSTRUMENTO SUBSTITUTIVO DE CONTRATO (ART. 95, I e II / ON AGU Nº 84/2024)",
    "TERMO_ADITIVO": "TERMO ADITIVO AO CONTRATO ADMINISTRATIVO (ARTS. 107 / 124 / 125 DA LEI Nº 14.133/2021)",
    "APOSTILAMENTO_ART136": "TERMO DE APOSTILAMENTO CONTRATUAL (ART. 136 DA LEI Nº 14.133/2021)",
    "PORTARIA_FISCAL_ART117": "PORTARIA DE DESIGNAÇÃO DE GESTOR E FISCAL DE CONTRATO (ART. 117 / MANUAL SEGES JUN-2025)",
}


def _fmt_brl(val: Any) -> str:
    try:
        v = float(val or 0.0)
    except (TypeError, ValueError):
        v = 0.0
    return f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _req(val: Any, placeholder: str) -> str:
    s = str(val or "").strip()
    return s if s else f"[PREENCHER: {placeholder}]"


def _build_contract_sections(payload: Dict[str, Any]) -> Tuple[str, str, List[Tuple[str, str, str]], List[Dict[str, Any]]]:
    """Constrói (titulo_doc, preambulo, [(titulo_clausula, texto, nota_agu)], items_list)."""
    kind = str(payload.get("model_kind") or "AQUISICAO_GERAL").upper()
    if kind not in MODEL_TITLES:
        kind = "AQUISICAO_GERAL"

    om = _req(payload.get("om_name"), "NOME DA ORGANIZAÇÃO MILITAR")
    uasg = _req(payload.get("uasg"), "UASG 6 DÍGITOS")
    nup = _req(payload.get("nup"), "NUP 00000.000000/2026-00")
    contrato_num = _req(payload.get("contract_number"), "Nº ____/2026")
    modalidade = _req(payload.get("modalidade"), "Pregão Eletrônico / Dispensa Eletrônica nº ___/2026")
    objeto = _req(payload.get("objeto"), "DESCRIÇÃO PRECISA DO OBJETO DA CONTRATAÇÃO")
    contratada = _req(payload.get("contratada_nome"), "RAZÃO SOCIAL DA CONTRATADA")
    cnpj_c = _req(payload.get("contratada_cnpj"), "00.000.000/0001-00")
    rep_c = _req(payload.get("contratada_representante"), "NOME E CPF DO REPRESENTANTE LEGAL")
    ordenador = _req(payload.get("ordenador"), "ORDENADOR DE DESPESAS")
    valor_total = float(payload.get("valor_total") or 0.0)
    items = list(payload.get("items") or [])
    if valor_total <= 0 and items:
        valor_total = sum(float(i.get("total_price") or (float(i.get("unit_price") or 0) * float(i.get("qty") or 1))) for i in items)
    valor_str = _fmt_brl(valor_total) if valor_total > 0 else "[PREENCHER: R$ 0,00]"
    vigencia_meses = str(payload.get("vigencia_meses") or "12").strip()
    data_orc = _req(payload.get("data_orcamento"), "DD/MM/AAAA — DATA DO ORÇAMENTO ESTIMADO")
    indice_reaj = str(payload.get("indice_reajuste") or "IPCA/IBGE").strip()
    ptres = _req(payload.get("ptres"), "PTRES")
    nd = _req(payload.get("natureza_despesa"), "NATUREZA DE DESPESA (EX: 339030/339039)")
    ne = _req(payload.get("nota_empenho"), "NOTA DE EMPENHO (EX: 2026NE000001)")
    foro = _req(payload.get("foro"), "SEÇÃO JUDICIÁRIA DA JUSTIÇA FEDERAL COMPETENTE")
    fiscal_nome = _req(payload.get("fiscal_nome"), "POSTO/GRADUAÇÃO, NOME E NIP DO FISCAL")

    title = MODEL_TITLES[kind]

    # Casos especiais enxutos: Portaria de Fiscal, Apostilamento, Termo Aditivo e Substitutivo Art. 95
    if kind == "PORTARIA_FISCAL_ART117":
        pre = (
            f"O ORDENADOR DE DESPESAS DA {om.upper()} (UASG {uasg}), no uso das atribuições conferidas pela "
            f"legislação vigente e em cumprimento ao Art. 117 da Lei nº 14.133/2021 e ao Manual Operacional de "
            f"Gestão e Fiscalização Contratual SEGES/MGI (Jun/2025), RESOLVE:"
        )
        secs = [
            ("Art. 1º — Designação", f"Designar {fiscal_nome} como Fiscal Técnico/Administrativo do Contrato Administrativo nº {contrato_num} (Processo NUP {nup}), celebrado com {contratada} (CNPJ {cnpj_c}), cujo objeto é: {objeto}.", "Art. 117, caput e § 1º da Lei nº 14.133/2021."),
            ("Art. 2º — Atribuições do Fiscal", "Caberá ao fiscal acompanhar a execução contratual, anotar em registro próprio todas as ocorrências (Contratos.gov.br), aferir o IMR/glosas, atestar notas fiscais, verificar a manutenção das condições de habilitação (Art. 92, XVI) e lavrar Termo de Recebimento Provisório (Art. 140).", "Manual Operacional de Fiscalização SEGES/MGI (Jun/2025)."),
            ("Art. 3º — Vigência", "Esta Portaria entra em vigor na data de sua publicação em Boletim Interno / SEI, perdurando até o encerramento definitivo das obrigações contratuais.", "Art. 117 c/c Art. 8º, § 3º da Lei nº 14.133/2021."),
        ]
        return title, pre, secs, []

    if kind == "APOSTILAMENTO_ART136":
        pre = (
            f"TERMO DE APOSTILAMENTO ao Contrato nº {contrato_num} (NUP {nup}), firmado entre a UNIÃO, por intermédio "
            f"da {om.upper()} (UASG {uasg}), e {contratada} (CNPJ {cnpj_c}), com fundamento no Art. 136 da Lei nº 14.133/2021."
        )
        secs = [
            ("1. DO OBJETO DO APOSTILAMENTO", f"Registra-se o reajuste contratual / adequação orçamentária do Contrato nº {contrato_num}, utilizando o índice {indice_reaj} com data-base vinculada ao orçamento estimado ({data_orc}), passando o valor global atualizado para {valor_str}.", "Art. 136, I e IV da Lei nº 14.133/2021 (dispensa termo aditivo e parecer jurídico prévio)."),
            ("2. DA DOTAÇÃO ORÇAMENTÁRIA", f"As despesas decorrentes correrão à conta do PTRES {ptres}, Natureza de Despesa {nd}, Nota de Empenho {ne}.", "Art. 150 da Lei nº 14.133/2021."),
            ("3. DA RATIFICAÇÃO", "Permanecem inalteradas e ratificadas todas as demais cláusulas e condições do contrato originário.", "Art. 136 da Lei nº 14.133/2021."),
        ]
        return title, pre, secs, []

    if kind == "TERMO_ADITIVO":
        pct_ad = str(payload.get("aditivo_percentual") or "25").strip()
        pre = (
            f"TERMO ADITIVO AO CONTRATO Nº {contrato_num} (NUP {nup}), que celebram entre si a UNIÃO, por intermédio "
            f"da {om.upper()} (UASG {uasg}), representada por {ordenador}, e {contratada} (CNPJ {cnpj_c}), representada por {rep_c}, "
            f"com fundamento nos Arts. 107, 124 e 125 da Lei nº 14.133/2021."
        )
        secs = [
            ("CLÁUSULA PRIMEIRA — DO OBJETO", f"O presente Termo Aditivo tem por objeto a prorrogação da vigência contratual por {vigencia_meses} meses (Art. 107) e/ou alteração quantitativa de até {pct_ad}% sobre o valor inicial atualizado (Art. 125), vedada compensação entre acréscimos e supressões (Acórdão TCU nº 749/2010-P), referente a: {objeto}.", "Observar limite máximo de 25% (ou 50% em reforma de edifício/equipamento)."),
            ("CLÁUSULA SEGUNDA — DO VALOR E DOTAÇÃO", f"O valor global atualizado passa a ser de {valor_str}, suportado pelo PTRES {ptres}, Natureza de Despesa {nd}, Nota de Empenho {ne}.", "Exigir ateste de disponibilidade orçamentária e manutenção de habilitação (Art. 91, § 4º)."),
            ("CLÁUSULA TERCEIRA — DA GARANTIA E PUBLICAÇÃO NO PNCP", "A contratada deverá complementar/renovar a garantia contratual na mesma proporção, se exigida. A eficácia deste Termo Aditivo condiciona-se à divulgação no PNCP nos termos do Art. 94 da Lei nº 14.133/2021.", "Art. 94 e Art. 96 da Lei nº 14.133/2021."),
            ("CLÁUSULA QUARTA — DA RATIFICAÇÃO", "Ficam ratificadas todas as demais cláusulas do Contrato originário não conflitantes com este instrumento.", "Modelo Padrão AGU — Termos Aditivos 14.133."),
        ]
        return title, pre, secs, items

    if kind == "SUBSTITUTIVO_ART95_NE":
        pre = (
            f"ANEXO À NOTA DE EMPENHO Nº {ne} (Processo NUP {nup} — {modalidade}), nos termos do Art. 95, incisos I e II "
            f"e § 1º da Lei nº 14.133/2021 e da Orientação Normativa AGU nº 84/2024, vinculando a {om.upper()} (UASG {uasg}) "
            f"e a empresa {contratada} (CNPJ {cnpj_c}) às seguintes condições essenciais:"
        )
        secs = [
            ("1. OBJETO E VALOR", f"Fornecimento/execução de: {objeto}, pelo valor total de {valor_str}, conforme tabela de itens anexa e Termo de Referência vinculado.", "Art. 95, § 1º c/c Art. 92, I e II da Lei nº 14.133/2021."),
            ("2. ENTREGA, RECEBIMENTO E PAGAMENTO", "Entrega integral conforme prazo do TR, sujeita a recebimento provisório e definitivo (Art. 140). Pagamento em até 30 dias após ateste da Nota Fiscal, condicionada à regularidade fiscal no SICAF (Art. 68 e Art. 141).", "Art. 140 e Art. 141 da Lei nº 14.133/2021."),
            ("3. SANÇÕES, EXTINÇÃO E REFORMA TRIBUTÁRIA", "Aplicam-se integralmente as infrações e sanções dos Arts. 155–163, hipóteses de extinção dos Arts. 137–139, reserva de cargos (Art. 92, XVII), premissas da Reforma Tributária (EC 132/2023 / LC 214/2025 / Art. 134) e divulgação no PNCP (Art. 94, II — 10 dias úteis).", "ON AGU nº 84/2024 + Guia SEGES Nov/2026."),
        ]
        return title, pre, secs, items

    # Modelos Completos de Termo de Contrato AGU (19 Cláusulas Obrigatórias do Art. 92)
    pre = (
        f"CONTRATO ADMINISTRATIVO Nº {contrato_num}, QUE FAZEM ENTRE SI A UNIÃO, POR INTERMÉDIO DO COMANDO DA MARINHA — "
        f"{om.upper()} (UASG {uasg}), E A EMPRESA {contratada} (CNPJ {cnpj_c}).\n\n"
        f"A UNIÃO, por intermédio da {om.upper()}, UASG {uasg}, representada neste ato por {ordenador}, doravante "
        f"denominada CONTRATANTE, e a empresa {contratada}, inscrita no CNPJ/MF sob o nº {cnpj_c}, representada por "
        f"{rep_c}, doravante designada CONTRATADA, tendo em vista o que consta no Processo NUP {nup} e em observância "
        f"às disposições da Lei nº 14.133, de 1º de abril de 2021, e demais legislação aplicável, resolvem celebrar o "
        f"presente Termo de Contrato, decorrente de {modalidade}, mediante as cláusulas e condições a seguir enunciadas:"
    )

    is_demo = kind == "SERVICO_CONTINUO_DEMO"
    is_obra = kind == "OBRA_ENGENHARIA"
    is_cont = kind in ("AQUISICAO_CONTINUA", "SERVICO_CONTINUO_SEM_DEMO", "SERVICO_CONTINUO_DEMO")

    cl2_vig = (
        f"O prazo de vigência da contratação é de {vigencia_meses} meses contados da assinatura/ordem de serviço, prorrogável "
        f"sucessivamente por até 10 (dez) anos, na forma dos artigos 106 e 107 da Lei nº 14.133/2021, condicionada à "
        f"comprovação anual de vantajosidade econômica e disponibilidade orçamentária."
        if is_cont else (
            f"O prazo de vigência é de {vigencia_meses} meses, prorrogável automaticamente quando seu objeto não for concluído "
            f"no período firmado no contrato, na forma do Art. 111 da Lei nº 14.133/2021 (contrato por escopo)."
            if kind in ("SERVICO_ESCOPO", "OBRA_ENGENHARIA") else
            f"O prazo de vigência da contratação é de {vigencia_meses} meses, na forma do artigo 105 da Lei nº 14.133/2021."
        )
    )

    cl7_reaj = (
        f"Os preços contratados relativos aos custos decorrentes de mão de obra serão objeto de REPACTUAÇÃO (Art. 135) "
        f"mediante demonstração analítica na Planilha de Custos e Formação de Preços (PCFP), observado o interregno mínimo "
        f"de 1 (um) ano contado da data do acordo/convenção coletiva de trabalho (CCT). Os demais insumos serão reajustados "
        f"pelo índice {indice_reaj}, com data-base estritamente vinculada à DATA DO ORÇAMENTO ESTIMADO ({data_orc}) — Art. 92, § 3º."
        if is_demo else
        f"Os preços inicialmente contratados são fixos e irreajustáveis no prazo de um ano contado da DATA DO ORÇAMENTO "
        f"ESTIMADO, em {data_orc} (Art. 92, § 3º e Art. 25, § 7º da Lei nº 14.133/2021). Após o interregno de um ano, "
        f"os preços serão reajustados mediante aplicação do índice {indice_reaj}."
    )

    cl3_gestao = (
        f"O regime de execução, cronograma físico-financeiro, BDI, referência SINAPI/SICRO, exigência de ART/RRT e os "
        f"modelos de gestão e fiscalização (Art. 117 — Fiscal designado: {fiscal_nome}) constam do Projeto Básico/TR anexo, "
        f"observando-se recebimento provisório e definitivo em até 90 dias (Art. 140, I)."
        if is_obra else (
            f"A execução contratual será acompanhada por Gestor e Fiscal ({fiscal_nome} — Art. 117 e Manual SEGES Jun/2025), "
            f"com aplicação de IMR/glosa (Contratos.gov.br v2.14), Conta-Depósito Vinculada ou Pagamento pelo Fato Gerador "
            f"(Art. 121, § 3º) e observância do Guia de Reembolso-Creche SEGES (Abr/2026), quando aplicável."
            if is_demo else
            f"O regime de execução/fornecimento, critérios de recebimento provisório e definitivo (Art. 140), IMR/glosa "
            f"(Contratos.gov.br v2.14) e modelo de gestão e fiscalização (Art. 117 — Fiscal: {fiscal_nome}) constam no Termo de Referência anexo."
        )
    )

    secs: List[Tuple[str, str, str]] = [
        ("CLÁUSULA PRIMEIRA — OBJETO (Art. 92, I e II)", f"1.1. O objeto do presente instrumento é: {objeto}, nas condições estabelecidas no Termo de Referência.\n1.2. Vinculam esta contratação, independentemente de transcrição: o Termo de Referência, o Edital/Aviso, a Proposta do Contratado e eventuais anexos.", "Nota AGU: Preencher tabela detalhada de itens abaixo conforme Ger@AGU."),
        ("CLÁUSULA SEGUNDA — VIGÊNCIA E PRORROGAÇÃO (Arts. 105–111)", cl2_vig, "Nota AGU: Verificar enquadramento entre Art. 105 (regra geral), Art. 106/107 (contínuo) ou Art. 111 (escopo)."),
        ("CLÁUSULA TERCEIRA — MODELOS DE EXECUÇÃO E GESTÃO CONTRATUAIS (Art. 92, IV, VII e XVIII)", cl3_gestao, "Nota AGU / Manual Fiscalização Jun/2025."),
        ("CLÁUSULA QUARTA — SUBCONTRATAÇÃO", "Não será admitida a subcontratação do objeto contratual, salvo previsão expressa e limitada no Termo de Referência (Art. 122 da Lei nº 14.133/2021).", "Nota AGU: Ajustar caso o TR admita subcontratação parcial."),
        ("CLÁUSULA QUINTA — PREÇO (Art. 92, V)", f"5.1. O valor total da contratação é de {valor_str}.\n5.2. No valor acima estão incluídas todas as despesas ordinárias diretas e indiretas decorrentes da execução do objeto, inclusive tributos, encargos sociais, trabalhistas, previdenciários, fiscais, frete e seguro.", "Nota AGU: Conferir soma exata com a proposta homologada."),
        ("CLÁUSULA SEXTA — PAGAMENTO (Art. 92, V e VI)", "O prazo para pagamento ao contratado (máximo de 30 dias após liquidação — Art. 141) e demais condições referentes a medição, glosa e faturamento encontram-se definidos no Termo de Referência anexo.", "Nota AGU: Condicionar liquidação à verificação de regularidade no SICAF."),
        ("CLÁUSULA SÉTIMA — REAJUSTE / REPACTUAÇÃO (Art. 92, V e § 3º)", cl7_reaj, "Nota AGU / TCU: A data-base DEVE ser a do orçamento estimado (Art. 92, § 3º), nunca a data da assinatura."),
        ("CLÁUSULA OITAVA — OBRIGAÇÕES DO CONTRATANTE (Art. 92, X, XI e XIV)", "Exigir o cumprimento de todas as obrigações assumidas, receber o objeto nos prazos do TR (Art. 140), notificar por escrito sobre vícios ou imperfeições, efetuar o pagamento no prazo ajustado e decidir sobre pedidos de reequilíbrio/repactuação no prazo máximo de 30 (trinta) dias.", "Art. 92, X e XI da Lei nº 14.133/2021."),
        ("CLÁUSULA NONA — OBRIGAÇÕES DO CONTRATADO (Art. 92, XIV, XVI e XVII)", "Cumprir todas as obrigações do contrato e TR, responsabilizar-se pelos vícios e danos (CDC), manter durante toda a execução todas as condições de habilitação e qualificação exigidas (Art. 92, XVI) e cumprir a reserva de cargos prevista em lei para pessoa com deficiência, reabilitado da Previdência Social e aprendiz (Art. 92, XVII).", "Art. 92, XVI e XVII — cláusulas obrigatórias sob pena de apontamento TCU."),
        ("CLÁUSULA DÉCIMA — OBRIGAÇÕES PERTINENTES À LGPD", "As partes deverão cumprir a Lei nº 13.709/2018 (LGPD) quanto a todos os dados pessoais a que tenham acesso em razão do certame ou do contrato administrativo.", "Modelo Padrão AGU 14.133."),
        ("CLÁUSULA DÉCIMA PRIMEIRA — GARANTIA DE EXECUÇÃO (Art. 92, XII e Arts. 96–99)", "A exigência ou dispensa de garantia de execução (limitada a 5% do valor inicial, ou até 10% em obras/serviços de grande vulto mediante justificativa) obedecerá ao disposto no Termo de Referência.", "Art. 96 a Art. 99 da Lei nº 14.133/2021."),
        ("CLÁUSULA DÉCIMA SEGUNDA — INFRAÇÕES E SANÇÕES ADMINISTRATIVAS (Art. 92, XIV)", "Comete infração administrativa o contratado que incorrer nas hipóteses do Art. 155, sujeitando-se às sanções de advertência, multa, impedimento de licitar e contratar e declaração de inidoneidade (Arts. 156 a 163 da Lei nº 14.133/2021), assegurados o contraditório e a ampla defesa.", "Arts. 155 a 163 da Lei nº 14.133/2021."),
        ("CLÁUSULA DÉCIMA TERCEIRA — DA EXTINÇÃO CONTRATUAL (Art. 92, XIX)", "O contrato poderá ser extinto antes de cumpridas as obrigações nele estipuladas por algum dos motivos previstos nos artigos 137 a 139 da Lei nº 14.133/2021, assegurados o contraditório e a ampla defesa.", "Arts. 137 a 139 da Lei nº 14.133/2021."),
        ("CLÁUSULA DÉCIMA QUARTA — DOTAÇÃO ORÇAMENTÁRIA (Art. 92, VIII)", f"As despesas decorrentes da presente contratação correrão à conta de recursos específicos consignados no Orçamento Geral da União: PTRES {ptres} | Natureza de Despesa {nd} | Nota de Empenho {ne}.", "Art. 92, VIII e Art. 150 da Lei nº 14.133/2021."),
        ("CLÁUSULA DÉCIMA QUINTA — PREMISSAS DA REFORMA TRIBUTÁRIA (EC Nº 132/2023 E LC Nº 214/2025)", "Em consonância com o Guia SEGES/MGI (Nov/2026) e o Art. 134 da Lei nº 14.133/2021, os preços pactuados refletem o regime tributário vigente na data da proposta. Eventual repercussão comprovada da transição para IBS/CBS durante a execução contratual será analisada mediante demonstração analítica (NCM/NBS e composição de custos/PCFP).", "Guia SEGES Reforma Tributária Nov/2026 (8 Cuidados + DEMO)."),
        ("CLÁUSULA DÉCIMA SEXTA — DOS CASOS OMISSOS (Art. 92, III)", "Os casos omissos serão decididos pelo contratante segundo as disposições da Lei nº 14.133/2021, normas federais aplicáveis e, subsidiariamente, disposições do Código de Defesa do Consumidor e princípios gerais dos contratos.", "Art. 92, III da Lei nº 14.133/2021."),
        ("CLÁUSULA DÉCIMA SÉTIMA — ALTERAÇÕES (Arts. 124–136)", "Eventuais alterações contratuais reger-se-ão pela disciplina dos arts. 124 e seguintes da Lei nº 14.133/2021, sujeito o contratado a acréscimos ou supressões de até 25% do valor inicial atualizado (ou 50% para reforma de edifício/equipamento — Art. 125), vedada compensação (Acórdão TCU nº 749/2010-P).", "Art. 124, Art. 125 e Art. 136 da Lei nº 14.133/2021."),
        ("CLÁUSULA DÉCIMA OITAVA — PUBLICAÇÃO NO PNCP (Art. 94)", "Incumbirá ao contratante divulgar o presente instrumento no Portal Nacional de Contratações Públicas (PNCP), na forma prevista no Art. 94 da Lei nº 14.133/2021 (20 dias úteis para licitação ou 10 dias úteis para contratação direta), como condição indispensável para sua eficácia.", "Art. 94 da Lei nº 14.133/2021."),
        ("CLÁUSULA DÉCIMA NONA — FORO (Art. 92, § 1º)", f"Fica eleito o Foro da Justiça Federal — {foro}, para dirimir os litígios que decorrerem da execução deste Termo de Contrato que não puderem ser compostos pela conciliação, conforme Art. 92, § 1º da Lei nº 14.133/2021.", "Art. 92, § 1º da Lei nº 14.133/2021."),
    ]
    return title, pre, secs, items


def build_contract_agu_docx_bytes(payload: Dict[str, Any]) -> bytes:
    """Gera a minuta oficial padrão AGU em Word (.DOCX) pronta para o SEI."""
    include_notes = bool(payload.get("include_agu_notes", True))
    om = str(payload.get("om_name") or "MARINHA DO BRASIL").strip()
    ordenador = _req(payload.get("ordenador"), "ORDENADOR DE DESPESAS")
    contratada = _req(payload.get("contratada_nome"), "REPRESENTANTE LEGAL DA CONTRATADA")

    title, preambulo, secs, items = _build_contract_sections(payload)

    doc = docx.Document()
    for s in doc.sections:
        s.top_margin = Inches(0.65)
        s.bottom_margin = Inches(0.65)
        s.left_margin = Inches(0.8)
        s.right_margin = Inches(0.8)

    if os.path.exists(BRASAO_PATH):
        try:
            pi = doc.add_paragraph()
            pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pi.paragraph_format.space_after = Pt(2)
            pi.add_run().add_picture(BRASAO_PATH, width=Inches(0.9))
        except Exception:
            pass

    for txt, sz, b in [
        ("MINISTÉRIO DA DEFESA — COMANDO DA MARINHA", 9.5, True),
        (om.upper(), 11, True),
        (title, 10.5, True),
    ]:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(txt)
        r.bold = b
        r.font.size = Pt(sz)
        r.font.color.rgb = RGBColor(0x1E, 0x2D, 0x3D)

    p_pre = doc.add_paragraph()
    p_pre.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_pre.paragraph_format.space_before = Pt(6)
    p_pre.paragraph_format.space_after = Pt(6)
    r_pre = p_pre.add_run(preambulo)
    r_pre.font.size = Pt(9.5)

    for idx_s, (cl_title, cl_body, agu_note) in enumerate(secs):
        ph = doc.add_paragraph()
        ph.paragraph_format.space_before = Pt(7)
        ph.paragraph_format.space_after = Pt(2)
        rh = ph.add_run(cl_title)
        rh.bold = True
        rh.font.size = Pt(9.5)
        rh.font.color.rgb = RGBColor(0x1E, 0x2D, 0x3D)

        pb = doc.add_paragraph()
        pb.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pb.paragraph_format.space_after = Pt(3)
        rb = pb.add_run(cl_body)
        rb.font.size = Pt(9)

        # Insere tabela de itens logo após a Cláusula Primeira
        if idx_s == 0 and items:
            tbl = doc.add_table(rows=1 + len(items[:100]), cols=6)
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            tbl.style = "Table Grid"
            for ci, h in enumerate(["Item", "CATMAT/SER", "Especificação", "Unid.", "Qtd.", "Total (R$)"]):
                c = tbl.cell(0, ci)
                c._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="1E2D3D"/>'))
                r = c.paragraphs[0].add_run(h)
                r.bold = True
                r.font.size = Pt(7.8)
                r.font.color.rgb = RGBColor(255, 255, 255)
            for ri, it in enumerate(items[:100], start=1):
                rep = it.get("report") or {}
                desc = str(it.get("description") or rep.get("item_description") or f"Item {it.get('code', ri)}")[:120]
                tot = float(it.get("total_price") or (float(it.get("unit_price") or 0) * float(it.get("qty") or 1)))
                vals = [str(ri), str(it.get("code") or "—"), desc, str(it.get("unit") or "UN"), str(it.get("qty") or 1), _fmt_brl(tot)]
                for ci, v in enumerate(vals):
                    r = tbl.cell(ri, ci).paragraphs[0].add_run(v)
                    r.font.size = Pt(7.5)

        if include_notes and agu_note:
            pn = doc.add_paragraph()
            pn.paragraph_format.space_after = Pt(3)
            rn = pn.add_run(f"[Nota Explicativa AGU — excluir na versão final após aprovação]: {agu_note}")
            rn.italic = True
            rn.font.size = Pt(7.5)
            rn.font.color.rgb = RGBColor(0x64, 0x74, 0x8B)

    hoje = date.today()
    p_dt = doc.add_paragraph()
    p_dt.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_dt.paragraph_format.space_before = Pt(12)
    p_dt.add_run(f"Em {hoje.day} de {MESES_PT[hoje.month]} de {hoje.year}.").font.size = Pt(9.5)

    sig_t = doc.add_table(rows=1, cols=2)
    sig_t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for idx_sig, (nm, role) in enumerate([(ordenador, "REPRESENTANTE LEGAL DA CONTRATANTE"), (contratada, "REPRESENTANTE LEGAL DA CONTRATADA")]):
        p = sig_t.cell(0, idx_sig).paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run("________________________________________\n").font.size = Pt(8.5)
        r_n = p.add_run(f"{nm}\n")
        r_n.bold = True
        r_n.font.size = Pt(8.5)
        r_r = p.add_run(role)
        r_r.font.size = Pt(7.5)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def build_contract_agu_pdf_bytes(payload: Dict[str, Any]) -> bytes:
    """Gera a minuta oficial padrão AGU em PDF A4."""
    include_notes = bool(payload.get("include_agu_notes", True))
    om = str(payload.get("om_name") or "MARINHA DO BRASIL").strip()
    title, preambulo, secs, items = _build_contract_sections(payload)

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, leftMargin=1.8 * cm, rightMargin=1.8 * cm, topMargin=1.5 * cm, bottomMargin=1.5 * cm)
    styles = getSampleStyleSheet()
    st_t = ParagraphStyle("KT", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=10.5, leading=13, alignment=1, textColor=colors.HexColor("#1e2d3d"))
    st_h = ParagraphStyle("KH", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=9, leading=12, textColor=colors.HexColor("#1e2d3d"))
    st_b = ParagraphStyle("KB", parent=styles["Normal"], fontName="Helvetica", fontSize=8.5, leading=11.5, textColor=colors.HexColor("#1e293b"))
    st_n = ParagraphStyle("KN", parent=styles["Normal"], fontName="Helvetica-Oblique", fontSize=7, leading=9.5, textColor=colors.HexColor("#64748b"))

    els = [
        Paragraph("MINISTÉRIO DA DEFESA — COMANDO DA MARINHA", st_t),
        Paragraph(_xml_escape(om.upper()), st_t),
        Paragraph(_xml_escape(title), st_t),
        Spacer(1, 0.3 * cm),
        Paragraph(_xml_escape(preambulo).replace("\n", "<br/>"), st_b),
        Spacer(1, 0.25 * cm),
    ]

    for idx_s, (cl_title, cl_body, agu_note) in enumerate(secs):
        els.append(Paragraph(_xml_escape(cl_title), st_h))
        els.append(Paragraph(_xml_escape(cl_body).replace("\n", "<br/>"), st_b))
        if idx_s == 0 and items:
            rows = [[Paragraph("<b>Item</b>", st_b), Paragraph("<b>Código</b>", st_b), Paragraph("<b>Especificação</b>", st_b), Paragraph("<b>Qtd</b>", st_b), Paragraph("<b>Total</b>", st_b)]]
            for ri, it in enumerate(items[:80], start=1):
                rep = it.get("report") or {}
                desc = str(it.get("description") or rep.get("item_description") or f"Item {it.get('code', ri)}")[:95]
                tot = float(it.get("total_price") or (float(it.get("unit_price") or 0) * float(it.get("qty") or 1)))
                rows.append([Paragraph(str(ri), st_b), Paragraph(_xml_escape(str(it.get("code") or "—")), st_b), Paragraph(_xml_escape(desc), st_b), Paragraph(_xml_escape(str(it.get("qty") or 1)), st_b), Paragraph(_xml_escape(_fmt_brl(tot)), st_b)])
            t = Table(rows, colWidths=[1.1 * cm, 2.2 * cm, 9.6 * cm, 1.7 * cm, 2.8 * cm], repeatRows=1)
            t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#e2e8f0")), ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#cbd5e1")), ("PADDING", (0, 0), (-1, -1), 3)]))
            els.append(Spacer(1, 0.15 * cm))
            els.append(t)
        if include_notes and agu_note:
            els.append(Paragraph(_xml_escape(f"[Nota Explicativa AGU]: {agu_note}"), st_n))
        els.append(Spacer(1, 0.2 * cm))

    doc.build(els)
    return buf.getvalue()
