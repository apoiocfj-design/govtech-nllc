# -*- coding: utf-8 -*-
"""
INGESTOR UNIVERSAL DE DOSSIÊ DE EXECUÇÃO DE DESPESA (PDF / DOCX / ZIP)
+ FILTRO HERMENÊUTICO DE CABIMENTO CONTRATUAL (ART. 95 LEI 14.133/2021 + ON AGU Nº 84/2024)

Segurança e Performance (Render 512 MB RAM):
- Proteção anti-zip-bomb (máx. 40 MB descomprimidos, máx. 35 arquivos internos).
- Leitura em streaming de PDFs com `page.flush_cache()` por página (RAM O(1)).
- ZERO invenção de dados: campos não encontrados no dossiê retornam vazios para
  preenchimento explícito `[PREENCHER: ...]` no gerador de contratos AGU.
"""

from __future__ import annotations

import io
import os
import re
import zipfile
from typing import Any, Dict, List, Tuple

import docx
import pdfplumber

try:
    from core.expense_process_rules import (
        LIMITE_ART75_I_ENGENHARIA,
        LIMITE_ART75_II_COMPRAS_SERVICOS,
        evaluate_expense_process,
    )
except ImportError:
    from expense_process_rules import (
        LIMITE_ART75_I_ENGENHARIA,
        LIMITE_ART75_II_COMPRAS_SERVICOS,
        evaluate_expense_process,
    )

MAX_ZIP_FILES = 35
MAX_ZIP_UNCOMPRESSED_BYTES = 40 * 1024 * 1024  # 40 MB
MAX_PDF_PAGES_PER_FILE = 80


def _extract_pdf_text_o1(pdf_bytes: bytes) -> str:
    chunks: List[str] = []
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for pg in pdf.pages[:MAX_PDF_PAGES_PER_FILE]:
                txt = (pg.extract_text() or "").strip()
                if txt:
                    chunks.append(txt)
                pg.flush_cache()
    except Exception:
        pass
    return "\n".join(chunks)


def _extract_docx_text(docx_bytes: bytes) -> str:
    chunks: List[str] = []
    try:
        d = docx.Document(io.BytesIO(docx_bytes))
        for p in d.paragraphs:
            t = p.text.strip()
            if t:
                chunks.append(t)
        for tbl in d.tables:
            for row in tbl.rows:
                cells = [c.text.strip().replace("\n", " ") for c in row.cells]
                line = " | ".join(c for c in cells if c)
                if line:
                    chunks.append(line)
    except Exception:
        pass
    return "\n".join(chunks)


def ingest_dossier_bytes(file_bytes: bytes, filename: str = "dossie.pdf") -> Tuple[str, List[str]]:
    """
    Lê qualquer arquivo de execução de despesa (.PDF, .DOCX, .ZIP ou .TXT)
    e devolve (texto_consolidado, lista_de_arquivos_lidos).
    """
    ext = os.path.splitext(str(filename or "").lower())[1]
    files_read: List[str] = []

    if ext == ".pdf" or file_bytes[:4] == b"%PDF":
        files_read.append(filename)
        return _extract_pdf_text_o1(file_bytes), files_read

    if ext == ".docx":
        files_read.append(filename)
        return _extract_docx_text(file_bytes), files_read

    if ext == ".zip" or file_bytes[:2] == b"PK":
        try:
            with zipfile.ZipFile(io.BytesIO(file_bytes)) as zf:
                # Verifica se é DOCX renomeado
                names = zf.namelist()
                if "word/document.xml" in names:
                    files_read.append(filename)
                    return _extract_docx_text(file_bytes), files_read

                total_uncomp = 0
                texts: List[str] = []
                for info in zf.infolist():
                    if info.is_dir():
                        continue
                    if len(files_read) >= MAX_ZIP_FILES:
                        break
                    total_uncomp += info.file_size
                    if total_uncomp > MAX_ZIP_UNCOMPRESSED_BYTES:
                        break
                    inner_name = info.filename
                    inner_ext = os.path.splitext(inner_name.lower())[1]
                    if inner_ext not in (".pdf", ".docx", ".txt", ".csv"):
                        continue
                    try:
                        data = zf.read(info)
                    except Exception:
                        continue
                    if inner_ext == ".pdf":
                        t = _extract_pdf_text_o1(data)
                    elif inner_ext == ".docx":
                        t = _extract_docx_text(data)
                    else:
                        t = data.decode("utf-8", errors="replace")
                    if t.strip():
                        files_read.append(inner_name)
                        texts.append(f"\n=== ARQUIVO: {inner_name} ===\n{t[:45000]}")
                return "\n".join(texts), files_read
        except zipfile.BadZipFile:
            raise ValueError("Arquivo .ZIP corrompido ou inválido.")

    # Texto simples
    files_read.append(filename)
    return file_bytes.decode("utf-8", errors="replace"), files_read


def _extract_structured_fields(text: str) -> Dict[str, Any]:
    """Extração determinística de campos jurídicos/orçamentários do dossiê (sem inventar dados)."""
    def _first(pattern: str, group: int = 1) -> str:
        m = re.search(pattern, text, flags=re.I)
        return m.group(group).strip() if m and m.group(group) else ""

    nup = _first(r"(?:NUP|Processo(?:\s+Administrativo)?)\s*[:nº°\.\-]*\s*(\d{5}\.\d{6}/\d{4}-\d{2})")
    uasg = _first(r"UASG\s*[:nº°\.\-]*\s*(\d{6})")
    ptres = _first(r"PTRES\s*[:\-\s]*(\d{6})")
    nd = _first(r"(?:Natureza\s+de\s+Despesa|ND|Elemento)\s*[:\-\s]*(\d{2}\.?\d{2}\.?\d{2}(?:-\d{2})?)")
    ne = _first(r"(?:Nota\s+de\s+Empenho|NE)\s*[:nº°\.\-\s]*(\d{4}NE\d{6})")

    # CNPJs encontrados (filtra o CNPJ padrão da Marinha 00.394.502/...)
    cnpjs = re.findall(r"\b(\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2})\b", text)
    cnpj_contratada = next((c for c in cnpjs if not c.startswith("00.394.502")), "")

    # Objeto (busca após "Objeto:" ou "DO OBJETO")
    objeto = _first(r"(?:OBJETO(?:\s+DA\s+CONTRATA[ÇC][ÃA]O)?)\s*[:\-]\s*([^\n]{15,350})")
    if not objeto:
        objeto = _first(r"1\.\s*DO\s+OBJETO\s*\n+([^\n]{15,350})")

    # Valor total estimado / homologado
    valor_total = 0.0
    m_tot = re.search(r"(?:valor\s+(?:total|global)(?:\s+estimado|\s+homologado)?|total\s+geral)\s*[:\-]?\s*R\$\s*([\d\.]+,\d{2})", text, flags=re.I)
    if m_tot:
        try:
            valor_total = float(m_tot.group(1).replace(".", "").replace(",", "."))
        except ValueError:
            pass
    if valor_total == 0.0:
        all_vals = []
        for m in re.finditer(r"R\$\s*([\d\.]+,\d{2})", text):
            try:
                v = float(m.group(1).replace(".", "").replace(",", "."))
                if 0 < v < 1e11:
                    all_vals.append(v)
            except ValueError:
                pass
        if all_vals:
            valor_total = max(all_vals)

    # OM / Órgão
    om_name = _first(r"(CAPITANIA\s+FLUVIAL[^\n,]{0,60}|COMANDO\s+DO[^\n,]{0,60}|BASE\s+NAVAL[^\n,]{0,60}|CENTRO\s+DE[^\n,]{0,60})")

    return {
        "nup": nup,
        "uasg": uasg,
        "om_name": om_name,
        "objeto": objeto,
        "valor_total": round(valor_total, 2),
        "cnpj_contratada": cnpj_contratada,
        "ptres": ptres,
        "natureza_despesa": nd,
        "nota_empenho": ne,
    }


def analyze_expense_dossier_for_contract(file_bytes: bytes, filename: str = "dossie.pdf") -> Dict[str, Any]:
    """
    Pipeline completo:
      1. Ingestão universal (.PDF / .DOCX / .ZIP).
      2. Análise do Processo da Despesa (IPPC + Art. 72).
      3. Filtro Hermenêutico de Cabimento Contratual (Art. 95 Lei 14.133/2021 + ON AGU nº 84/2024).
      4. Recomendação automática do Modelo Oficial AGU (Ger@AGU).
    """
    text, files_read = ingest_dossier_bytes(file_bytes, filename)
    if len(text.strip()) < 40:
        raise ValueError("Não foi possível extrair texto legível do arquivo enviado (verifique se o PDF não é imagem escaneada sem OCR).")

    low = text.lower()
    fields = _extract_structured_fields(text)
    expense_audit = evaluate_expense_process(text, filename=filename)

    # 1. Verifica incompatibilidade absoluta com Termo de Contrato Administrativo
    is_diarias_scdp = bool(re.search(r"\bscdp\b|concess[aã]o\s+de\s+di[aá]rias\s+e\s+passagens|afastamento\s+a\s+servi[cç]o", low))
    is_suprimento = bool(re.search(r"suprimento\s+de\s+fundos|cart[aã]o\s+de\s+pagamento\s+do\s+governo\s+federal|\bcpgf\b", low))
    is_indenizacao = bool(re.search(r"reconhecimento\s+de\s+d[ií]vida|indeniza[cç][aã]o\s+sem\s+cobertura\s+contratual", low))

    if is_diarias_scdp or is_suprimento or is_indenizacao:
        motivo = (
            "Despesa de Diárias e Passagens (SCDP — rito próprio, sem instrumento contratual administrativo)."
            if is_diarias_scdp else (
                "Despesa executada via Suprimento de Fundos / CPGF (Art. 95, § 2º — regime de pronto pagamento)."
                if is_suprimento else
                "Reconhecimento de Dívida / Indenização (vedada formalização retroativa de Termo de Contrato; aplica-se Art. 149 da Lei nº 14.133/2021)."
            )
        )
        return {
            "status": "SUCCESS",
            "files_read": files_read,
            "extracted_fields": fields,
            "expense_audit": expense_audit,
            "cabimento_contrato": {
                "decisao": "INCOMPATIVEL_BLOQUEADO",
                "permite_gerar_contrato": False,
                "titulo": "Natureza da Despesa Incompatível com Termo de Contrato",
                "fundamentacao": motivo,
                "base_legal": "Art. 89, Art. 95, § 2º e Art. 149 da Lei nº 14.133/2021.",
                "modelo_agu_recomendado": None,
            },
        }

    # 2. Classificação da natureza da contratação (Taxonomia Ger@AGU — cgu.agu.gov.br/contrato/)
    is_demo = bool(re.search(r"dedica[cç][aã]o\s+exclusiva\s+de\s+m[aã]o\s+de\s+obra|\bpcfp\b|posto\s+de\s+trabalho|terceiriza[cç][aã]o|conta[- ]dep[oó]sito\s+vinculada", low))
    is_obra_eng = bool(re.search(r"\bobra(?:s)?\s+(?:de\s+engenharia|p[uú]blica|civil)|execu[cç][aã]o\s+de\s+obra|servi[cç]o(?:s)?\s+de\s+engenharia|\bsinapi\b|\bsicro\b|\bbdi\b|\bart/rrt\b", low)) and not is_demo
    is_continuo = bool(re.search(r"servi[cç]o\s+cont[ií]nuo|fornecimento\s+cont[ií]nuo|vig[eê]ncia\s+de\s+12\s+meses|prorroga[cç][aã]o\s+sucessiva|art\.?\s*106|art\.?\s*107", low))
    is_servico = bool(re.search(r"presta[cç][aã]o\s+de\s+servi[cç]o|contrata[cç][aã]o\s+de\s+servi[cç]o|\bcatser\b", low))
    has_obrigacoes_futuras = bool(re.search(r"assist[eê]ncia\s+t[eé]cnica|garantia\s+(?:estendida|contratual|de\s+\d+\s+meses)|entrega\s+parcelada|manuten[cç][aã]o\s+preventiva", low))
    is_dispensa_valor = bool(re.search(r"dispensa\s+(?:de\s+licita|eletr[oô]nica)|art\.?\s*75", low))
    val = fields.get("valor_total") or 0.0
    teto = LIMITE_ART75_I_ENGENHARIA if is_obra_eng else LIMITE_ART75_II_COMPRAS_SERVICOS

    if is_demo:
        modelo_agu = "SERVICO_CONTINUO_DEMO"
    elif is_obra_eng:
        modelo_agu = "OBRA_ENGENHARIA"
    elif is_servico and is_continuo:
        modelo_agu = "SERVICO_CONTINUO_SEM_DEMO"
    elif is_servico:
        modelo_agu = "SERVICO_ESCOPO"
    elif is_continuo:
        modelo_agu = "AQUISICAO_CONTINUA"
    else:
        modelo_agu = "AQUISICAO_GERAL"

    # 3. Filtro Hermenêutico Art. 95 (Lei 14.133/2021) + ON AGU nº 84/2024
    is_entrega_imediata_sem_futuro = (modelo_agu == "AQUISICAO_GERAL") and (not has_obrigacoes_futuras)
    is_pequeno_valor = is_dispensa_valor and (val == 0.0 or val <= teto)

    if (is_pequeno_valor or is_entrega_imediata_sem_futuro) and not is_demo and not is_continuo and not is_obra_eng:
        decisao = "FACULTATIVO_SUBSTITUIVEL_NE"
        titulo = "Termo de Contrato FACULTATIVO (Art. 95, I e II — Substituível por Nota de Empenho)"
        fund = (
            "Nos termos do Art. 95, incisos I e II, da Lei nº 14.133/2021 e da Orientação Normativa AGU nº 84/2024, "
            "o instrumento de contrato é facultativo nas dispensas em razão do valor e nas compras com entrega imediata "
            "e integral sem obrigações futuras, podendo ser substituído por Nota de Empenho acompanhada de Anexo de Obrigações "
            "(Art. 95, § 1º). Caso a OM deseje formalizar garantias ou obrigações acessórias, poderá emitir o Termo de Contrato AGU."
        )
        modelo_rec = "SUBSTITUTIVO_ART95_NE"
    else:
        decisao = "OBRIGATORIO"
        titulo = "Termo de Contrato OBRIGATÓRIO (Art. 95, caput, Lei nº 14.133/2021)"
        fund = (
            f"A natureza da despesa ({modelo_agu.replace('_', ' ')}) envolve obrigações contínuas, futuras, execução por escopo "
            f"ou valor superior à dispensa simples, exigindo formalização de Termo de Contrato Administrativo conforme "
            f"Art. 95, caput, e todas as 19 cláusulas obrigatórias do Art. 92 da Lei nº 14.133/2021."
        )
        modelo_rec = modelo_agu

    return {
        "status": "SUCCESS",
        "files_read": files_read,
        "extracted_fields": fields,
        "expense_audit": expense_audit,
        "cabimento_contrato": {
            "decisao": decisao,
            "permite_gerar_contrato": True,
            "titulo": titulo,
            "fundamentacao": fund,
            "base_legal": "Arts. 89, 92 e 95 da Lei nº 14.133/2021; ON AGU nº 84/2024; IPPC AGU/MGI.",
            "modelo_agu_recomendado": modelo_rec,
            "modelo_agu_contrato_pleno": modelo_agu,
        },
    }
