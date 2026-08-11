"""
Motor de Extracao — Analisador de Tributos Recolhidos (DARF / DAS)
====================================================================
HEC Assessoria Contabil S/S Ltda.

Le PDFs de "Comprovante de Arrecadacao" da Receita Federal (DARF e DAS,
inclusive Simples Nacional) e extrai, de cada comprovante, os tributos
listados no campo "Composicao do Documento de Arrecadacao": codigo,
descricao, valor principal, valor da multa e valor dos juros.

Cada PDF pode conter VARIOS comprovantes (um por pagina — e o padrao
de relatorios anuais/mensais baixados do e-CAC). Cada pagina e tratada
como um documento independente; um mesmo documento pode ter mais de um
codigo de tributo (comum no DAS do Simples Nacional, que soma IRPJ,
CSLL, COFINS, PIS etc. num unico documento).

Para cada codigo de tributo, o motor soma Principal + Multa + Juros e
confere se bate com o valor "Total" que o proprio comprovante informa
naquela linha (conferencia automatica, tolerancia de R$ 0,01 por
arredondamento).

Tambem extrai, por documento: CNPJ, Razao Social, tipo (DARF/DAS),
competencia (ou periodo de apuracao — o rotulo varia conforme o
tributo), data de vencimento, numero do documento e a data de
arrecadacao (paga), que fica no rodape da folha.
"""

import re
from pathlib import Path

import pdfplumber

# ══════════════════════════════════════════════════════════════════════════
#  HELPERS NUMERICOS
# ══════════════════════════════════════════════════════════════════════════

NUM = r"(-|[0-9]{1,3}(?:\.[0-9]{3})*,[0-9]{2})"


def _norm(v):
    """Converte um valor no formato brasileiro (ou '-') para float."""
    if v is None:
        return 0.0
    v = v.strip()
    if v in ("", "-", "--"):
        return 0.0
    v = v.replace(".", "").replace(",", ".")
    try:
        return float(v)
    except ValueError:
        return 0.0


def _fmt(v):
    if v is None:
        return ""
    return f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


COLUNAS_EXCEL = [
    ("arquivo", "Arquivo"), ("pagina", "Pagina"),
    ("tipo_documento", "Tipo (DARF/DAS)"),
    ("cnpj", "CNPJ"), ("razao_social", "Razao Social"),
    ("competencia", "Competencia / Periodo de Apuracao"),
    ("data_vencimento", "Data de Vencimento"),
    ("numero_documento", "Numero do Documento"),
    ("codigo", "Codigo do Imposto"), ("descricao", "Descricao"),
    ("valor_principal", "Valor Principal"), ("valor_multa", "Valor Multa"),
    ("valor_juros", "Valor Juros"),
    ("valor_total_calculado", "Total Calculado (Principal+Multa+Juros)"),
    ("valor_total_documento", "Total Informado no Documento"),
    ("confere", "Confere?"),
    ("data_arrecadacao", "Data de Arrecadacao"),
    ("erro", "Erro / Aviso"),
]

CAMPOS_VALORES = ["valor_principal", "valor_multa", "valor_juros"]


# ══════════════════════════════════════════════════════════════════════════
#  PADROES DE BUSCA (regex)
# ══════════════════════════════════════════════════════════════════════════

_MARCA_COMPROVANTE = re.compile(
    r"registro\s+de\s+[Aa]rrecada[çc][ãa]o", re.IGNORECASE
)

_PAT_TIPO_DOC = re.compile(
    r"[Aa]rrecada[çc][ãa]o\s*(?:\(|de\s+)(DARF|DAS)\)?", re.IGNORECASE
)

_PAT_CNPJ_RAZAO = re.compile(
    r"CNPJ\s+Raz[ãa]o\s+Social\s*\n\s*([\d./-]+)\s+(.+)", re.IGNORECASE
)

_PAT_PERIODO = re.compile(
    r"(Per[íi]odo\s+Apura[çc][ãa]o|Compet[êe]ncia)\s+Data\s+de\s+Vencimento\s+"
    r"N[úu]mero\s+do\s+Documento\s*\n\s*(\S+)\s+(\d{2}/\d{2}/\d{4})\s+(\d+)",
    re.IGNORECASE,
)

_PAT_DATA_ARRECADACAO = re.compile(
    r"Banco\s+Data\s+de\s+Arrecada[çc][ãa]o\s*\n(.+?)\s+(\d{2}/\d{2}/\d{4})\s*$",
    re.IGNORECASE | re.MULTILINE,
)

_PAT_LINHA_TRIBUTO = re.compile(
    r"^(\d{2,4})\s+(.+?)\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s*$",
    re.MULTILINE,
)

_PAT_LINHA_TOTAIS = re.compile(
    r"^Totais\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s*$",
    re.MULTILINE,
)


# ══════════════════════════════════════════════════════════════════════════
#  DIVISAO DO PDF EM PAGINAS/DOCUMENTOS
# ══════════════════════════════════════════════════════════════════════════

def _e_comprovante(texto_pagina: str) -> bool:
    return bool(_MARCA_COMPROVANTE.search(texto_pagina[:400]))


def _analisar_pagina(texto: str) -> dict:
    """Extrai os metadados do documento e a lista de linhas de tributo
    de uma pagina (um comprovante de arrecadacao)."""
    doc = {
        "tipo_documento": "", "cnpj": "", "razao_social": "",
        "competencia": "", "data_vencimento": "", "numero_documento": "",
        "data_arrecadacao": "", "erro": "",
    }

    m = _PAT_TIPO_DOC.search(texto)
    if m:
        doc["tipo_documento"] = m.group(1).upper()

    m = _PAT_CNPJ_RAZAO.search(texto)
    if m:
        doc["cnpj"] = m.group(1).strip()
        doc["razao_social"] = m.group(2).strip()

    m = _PAT_PERIODO.search(texto)
    if m:
        doc["competencia"] = m.group(2).strip()
        doc["data_vencimento"] = m.group(3).strip()
        doc["numero_documento"] = m.group(4).strip()

    m = _PAT_DATA_ARRECADACAO.search(texto)
    if m:
        doc["data_arrecadacao"] = m.group(2).strip()

    linhas = []
    for lm in _PAT_LINHA_TRIBUTO.finditer(texto):
        codigo = lm.group(1)
        descricao = re.sub(r"\s+", " ", lm.group(2)).strip()
        principal = _norm(lm.group(3))
        multa = _norm(lm.group(4))
        juros = _norm(lm.group(5))
        total_doc = _norm(lm.group(6))
        total_calc = round(principal + multa + juros, 2)
        confere = abs(total_calc - total_doc) <= 0.01
        linhas.append({
            "codigo": codigo, "descricao": descricao,
            "valor_principal": _fmt(principal), "valor_multa": _fmt(multa),
            "valor_juros": _fmt(juros),
            "valor_total_calculado": _fmt(total_calc),
            "valor_total_documento": _fmt(total_doc),
            "confere": "OK" if confere else "DIVERGENTE",
            "_principal_float": principal, "_multa_float": multa,
            "_juros_float": juros, "_total_calc_float": total_calc,
            "_total_doc_float": total_doc,
        })

    if not linhas:
        doc["erro"] = (
            "Campo 'Composicao do Documento de Arrecadacao' nao encontrado "
            "ou sem nenhuma linha de tributo reconhecida."
        )

    doc["linhas"] = linhas

    mt = _PAT_LINHA_TOTAIS.search(texto)
    if mt:
        soma_principal = sum(l["_principal_float"] for l in linhas)
        soma_multa = sum(l["_multa_float"] for l in linhas)
        soma_juros = sum(l["_juros_float"] for l in linhas)
        soma_total = sum(l["_total_calc_float"] for l in linhas)
        tot_principal, tot_multa, tot_juros, tot_total = (
            _norm(mt.group(1)), _norm(mt.group(2)), _norm(mt.group(3)), _norm(mt.group(4))
        )
        doc["totais_confere"] = (
            abs(soma_principal - tot_principal) <= 0.01
            and abs(soma_multa - tot_multa) <= 0.01
            and abs(soma_juros - tot_juros) <= 0.01
            and abs(soma_total - tot_total) <= 0.01
        )
    else:
        doc["totais_confere"] = None

    return doc


def analisar_pdf(caminho: Path) -> list:
    """Analisa um PDF (que pode conter varios comprovantes, um por
    pagina) e devolve uma lista de dicts, um por linha de tributo
    encontrada em cada comprovante."""
    caminho = Path(caminho)
    resultados = []

    try:
        with pdfplumber.open(caminho) as pdf:
            textos_paginas = [pg.extract_text() or "" for pg in pdf.pages]
    except Exception as e:
        return [{
            "arquivo": caminho.name, "pagina": 0, "erro": f"Falha ao abrir/ler o PDF: {e}",
            "tipo_documento": "", "cnpj": "", "razao_social": "", "competencia": "",
            "data_vencimento": "", "numero_documento": "", "codigo": "", "descricao": "",
            "valor_principal": "", "valor_multa": "", "valor_juros": "",
            "valor_total_calculado": "", "valor_total_documento": "", "confere": "",
            "data_arrecadacao": "",
        }]

    if not textos_paginas:
        return [{
            "arquivo": caminho.name, "pagina": 0, "erro": "PDF sem paginas.",
            "tipo_documento": "", "cnpj": "", "razao_social": "", "competencia": "",
            "data_vencimento": "", "numero_documento": "", "codigo": "", "descricao": "",
            "valor_principal": "", "valor_multa": "", "valor_juros": "",
            "valor_total_calculado": "", "valor_total_documento": "", "confere": "",
            "data_arrecadacao": "",
        }]

    for i, texto in enumerate(textos_paginas, start=1):
        base = {"arquivo": caminho.name, "pagina": i}

        if not texto.strip():
            base.update({
                "erro": "Pagina sem texto extraivel (pode ser imagem/escaneada).",
                "tipo_documento": "", "cnpj": "", "razao_social": "", "competencia": "",
                "data_vencimento": "", "numero_documento": "", "codigo": "", "descricao": "",
                "valor_principal": "", "valor_multa": "", "valor_juros": "",
                "valor_total_calculado": "", "valor_total_documento": "", "confere": "",
                "data_arrecadacao": "",
            })
            resultados.append(base)
            continue

        if not _e_comprovante(texto):
            base.update({
                "erro": "Pagina nao reconhecida como Comprovante de Arrecadacao.",
                "tipo_documento": "", "cnpj": "", "razao_social": "", "competencia": "",
                "data_vencimento": "", "numero_documento": "", "codigo": "", "descricao": "",
                "valor_principal": "", "valor_multa": "", "valor_juros": "",
                "valor_total_calculado": "", "valor_total_documento": "", "confere": "",
                "data_arrecadacao": "",
            })
            resultados.append(base)
            continue

        doc = _analisar_pagina(texto)
        linhas = doc.pop("linhas")

        if not linhas:
            linha = dict(base)
            linha.update(doc)
            linha.update({
                "codigo": "", "descricao": "", "valor_principal": "", "valor_multa": "",
                "valor_juros": "", "valor_total_calculado": "", "valor_total_documento": "",
                "confere": "",
            })
            resultados.append(linha)
            continue

        for l in linhas:
            linha = dict(base)
            linha.update({k: v for k, v in doc.items() if not k.startswith("_") and k != "totais_confere"})
            linha.update({k: v for k, v in l.items() if not k.startswith("_")})
            resultados.append(linha)

    return resultados
