import os
import io
import zipfile
from flask import Flask, render_template, request, send_file, jsonify
from docx import Document
from docx.shared import Pt
from copy import deepcopy

app = Flask(__name__)

# ─────────────────────────────────────────────
#  BANCO DE HORÁRIOS
# ─────────────────────────────────────────────
horarios_2026 = {
    "6º ANO A - ENSINO FUNDAMENTAL": {
        "Segunda": [
            {"disc": "PORTUGUÊS", "prof": "Wilma"},
            {"disc": "PORTUGUÊS", "prof": "Wilma"},
            {"disc": "REDAÇÃO", "prof": "Lidiana"},
            {"disc": "GEOGRAFIA", "prof": "Carlos"},
            {"disc": "GEOGRAFIA", "prof": "Carlos"},
            {"disc": "GEOGRAFIA", "prof": "Carlos"},
            {"disc": "BILÍNGUE", "prof": "Júlia"},
        ],
        "Terça": [
            {"disc": "BILÍNGUE", "prof": "Júlia"},
            {"disc": "CIÊNCIAS", "prof": "Joab"},
            {"disc": "CIÊNCIAS", "prof": "Joab"},
            {"disc": "REDAÇÃO", "prof": "Lidiana"},
            {"disc": "MATEMÁTICA", "prof": "Júlio"},
            {"disc": "MATEMÁTICA", "prof": "Júlio"},
            {"disc": "", "prof": ""},
        ],
        "Quarta": [
            {"disc": "CIÊNCIAS", "prof": "Joab"},
            {"disc": "CIÊNCIAS", "prof": "Joab"},
            {"disc": "HISTÓRIA", "prof": "Jaira"},
            {"disc": "LÍDER EM MIM", "prof": "Jaira"},
            {"disc": "BILÍNGUE", "prof": "Júlia"},
            {"disc": "BILÍNGUE", "prof": "Júlia"},
            {"disc": "", "prof": ""},
        ],
        "Quinta": [
            {"disc": "ARTES", "prof": "Celino"},
            {"disc": "ARTES", "prof": "Celino"},
            {"disc": "PORTUGUÊS", "prof": "Wilma"},
            {"disc": "BILÍNGUE", "prof": "Júlia"},
            {"disc": "MATEMÁTICA", "prof": "Júlio"},
            {"disc": "MATEMÁTICA", "prof": "Júlio"},
            {"disc": "", "prof": ""},
        ],
        "Sexta": [
            {"disc": "HISTÓRIA", "prof": "Arquimedes"},
            {"disc": "PORTUGUÊS", "prof": "Wilma"},
            {"disc": "ÉTICA", "prof": "Leidiana"},
            {"disc": "ED. FÍSICA", "prof": "Giordane"},
            {"disc": "MATEMÁTICA", "prof": "Júlio"},
            {"disc": "ED. FÍSICA", "prof": "Giordane"},
            {"disc": "", "prof": ""},
        ],
    },
    "6º ANO B - ENSINO FUNDAMENTAL": {
        "Segunda": [
            {"disc": "HISTÓRIA", "prof": "Leidiane"},
            {"disc": "HISTÓRIA", "prof": "Leidiane"},
            {"disc": "BILÍNGUE", "prof": "Júlia"},
            {"disc": "BILÍNGUE", "prof": "Júlia"},
            {"disc": "GEOGRAFIA", "prof": "Apolo"},
            {"disc": "HISTÓRIA", "prof": "Leidiane"},
            {"disc": "LEM / ÉTICA", "prof": "Leidiane"},
        ],
        "Terça": [
            {"disc": "PORTUGUÊS", "prof": "Napoleão"},
            {"disc": "PORTUGUÊS", "prof": "Napoleão"},
            {"disc": "CIÊNCIAS", "prof": "Leandro"},
            {"disc": "CIÊNCIAS", "prof": "Leandro"},
            {"disc": "PORTUGUÊS", "prof": "Napoleão"},
            {"disc": "CIÊNCIAS", "prof": "Leandro"},
            {"disc": "", "prof": ""},
        ],
        "Quarta": [
            {"disc": "MATEMÁTICA", "prof": "Júlio"},
            {"disc": "MATEMÁTICA", "prof": "Júlio"},
            {"disc": "REDAÇÃO", "prof": "Marília"},
            {"disc": "BILÍNGUE", "prof": "Júlia"},
            {"disc": "ED. FÍSICA", "prof": "Giordane"},
            {"disc": "REDAÇÃO", "prof": "Marília"},
            {"disc": "", "prof": ""},
        ],
        "Quinta": [
            {"disc": "GEOGRAFIA", "prof": "Apolo"},
            {"disc": "GEOGRAFIA", "prof": "Apolo"},
            {"disc": "MATEMÁTICA", "prof": "Júlio"},
            {"disc": "MATEMÁTICA", "prof": "Júlio"},
            {"disc": "BILÍNGUE", "prof": "Júlia"},
            {"disc": "BILÍNGUE", "prof": "Júlia"},
            {"disc": "GEOGRAFIA", "prof": "Apolo"},
        ],
        "Sexta": [
            {"disc": "HISTÓRIA", "prof": "Leidiane"},
            {"disc": "ARTES", "prof": "Leidiane"},
            {"disc": "MATEMÁTICA", "prof": "Júlio"},
            {"disc": "MATEMÁTICA", "prof": "Júlio"},
            {"disc": "ED. FÍSICA", "prof": "Giordane"},
            {"disc": "ÉTICA", "prof": "Arquimedes"},
            {"disc": "", "prof": ""},
        ],
    },
    "7º ANO A - ENSINO FUNDAMENTAL": {
        "Segunda": [
            {"disc": "BILÍNGUE", "prof": "Júlia"},
            {"disc": "HISTÓRIA", "prof": "Gleidson"},
            {"disc": "PORTUGUÊS", "prof": "Wilma"},
            {"disc": "PORTUGUÊS", "prof": "Wilma"},
            {"disc": "PORTUGUÊS", "prof": "Wilma"},
            {"disc": "HISTÓRIA", "prof": "Gleidson"},
            {"disc": "ED. FÍSICA", "prof": "Giordane"},
        ],
        "Terça": [
            {"disc": "MATEMÁTICA", "prof": "Gabriela"},
            {"disc": "MATEMÁTICA", "prof": "Gabriela"},
            {"disc": "GEOGRAFIA", "prof": "Carlos"},
            {"disc": "CIÊNCIAS", "prof": "Joab"},
            {"disc": "CIÊNCIAS", "prof": "Joab"},
            {"disc": "GEOGRAFIA", "prof": "Carlos"},
            {"disc": "", "prof": ""},
        ],
        "Quarta": [
            {"disc": "BILÍNGUE", "prof": "Júlia"},
            {"disc": "ARTES", "prof": "Celino"},
            {"disc": "BILÍNGUE", "prof": "Júlia"},
            {"disc": "CIÊNCIAS", "prof": "Joab"},
            {"disc": "CIÊNCIAS", "prof": "Joab"},
            {"disc": "ED. FÍSICA", "prof": "Giordane"},
            {"disc": "", "prof": ""},
        ],
        "Quinta": [
            {"disc": "PORTUGUÊS", "prof": "Wilma"},
            {"disc": "REDAÇÃO", "prof": "Fátima"},
            {"disc": "MATEMÁTICA", "prof": "Vanessa"},
            {"disc": "MATEMÁTICA", "prof": "Vanessa"},
            {"disc": "GEOGRAFIA", "prof": "Carlos"},
            {"disc": "PORTUGUÊS", "prof": "Wilma"},
            {"disc": "ARTES", "prof": "Celino"},
        ],
        "Sexta": [
            {"disc": "MATEMÁTICA", "prof": "Vanessa"},
            {"disc": "HISTÓRIA", "prof": "Arquimedes"},
            {"disc": "PORTUGUÊS", "prof": "Wilma"},
            {"disc": "ÉTICA", "prof": "Vanessa"},
            {"disc": "BILÍNGUE", "prof": "Júlia"},
            {"disc": "BILÍNGUE", "prof": "Júlia"},
            {"disc": "", "prof": ""},
        ],
    },
    "7º ANO B - ENSINO FUNDAMENTAL": {
        "Segunda": [
            {"disc": "MATEMÁTICA", "prof": "Gabriela"},
            {"disc": "MATEMÁTICA", "prof": "Gabriela"},
            {"disc": "HISTÓRIA", "prof": "Leidiane"},
            {"disc": "HISTÓRIA", "prof": "Leidiane"},
            {"disc": "HISTÓRIA", "prof": "Leidiane"},
            {"disc": "BILÍNGUE", "prof": "Apolo"},
            {"disc": "", "prof": ""},
        ],
        "Terça": [
            {"disc": "CIÊNCIAS", "prof": "Leandro"},
            {"disc": "CIÊNCIAS", "prof": "Leandro"},
            {"disc": "PORTUGUÊS", "prof": "Napoleão"},
            {"disc": "PORTUGUÊS", "prof": "Napoleão"},
            {"disc": "CIÊNCIAS", "prof": "Leandro"},
            {"disc": "PORTUGUÊS", "prof": "Napoleão"},
            {"disc": "", "prof": ""},
        ],
        "Quarta": [
            {"disc": "ED. FÍSICA", "prof": "Giordane"},
            {"disc": "ED. FÍSICA", "prof": "Giordane"},
            {"disc": "PORTUGUÊS", "prof": "Marcelo"},
            {"disc": "REDAÇÃO", "prof": "Marcelo"},
            {"disc": "REDAÇÃO", "prof": "Marcelo"},
            {"disc": "CIÊNCIAS", "prof": "Leandro"},
            {"disc": "", "prof": ""},
        ],
        "Quinta": [
            {"disc": "MATEMÁTICA", "prof": "Gabriela"},
            {"disc": "MATEMÁTICA", "prof": "Gabriela"},
            {"disc": "BILÍNGUE", "prof": "Apolo"},
            {"disc": "PORTUGUÊS", "prof": "Marcelo"},
            {"disc": "GEOGRAFIA", "prof": "Apolo"},
            {"disc": "GEOGRAFIA", "prof": "Apolo"},
            {"disc": "GEOGRAFIA", "prof": "Apolo"},
        ],
        "Sexta": [
            {"disc": "MATEMÁTICA", "prof": "Gabriela"},
            {"disc": "MATEMÁTICA", "prof": "Gabriela"},
            {"disc": "GEOGRAFIA", "prof": "Apolo"},
            {"disc": "GEOGRAFIA", "prof": "Apolo"},
            {"disc": "BILÍNGUE", "prof": "Apolo"},
            {"disc": "ÉTICA", "prof": "Leidiane"},
            {"disc": "ARTES", "prof": "Leidiane"},
        ],
    },
    "8º ANO A - ENSINO FUNDAMENTAL": {
        "Segunda": [
            {"disc": "PORTUGUÊS", "prof": "Lidiana"},
            {"disc": "GEOGRAFIA", "prof": "Carlos"},
            {"disc": "ÉTICA", "prof": "Germanio"},
            {"disc": "BILÍNGUE", "prof": "Lidiana"},
            {"disc": "HISTÓRIA", "prof": "Arquimedes"},
            {"disc": "HISTÓRIA", "prof": "Arquimedes"},
            {"disc": "BILÍNGUE", "prof": "Lidiana"},
        ],
        "Terça": [
            {"disc": "CIÊNCIAS", "prof": "Joab"},
            {"disc": "BILÍNGUE", "prof": "Lidiana"},
            {"disc": "BILÍNGUE", "prof": "Lidiana"},
            {"disc": "GEOGRAFIA", "prof": "Carlos"},
            {"disc": "GEOGRAFIA", "prof": "Carlos"},
            {"disc": "CIÊNCIAS", "prof": "Joab"},
            {"disc": "BILÍNGUE", "prof": "Lidiana"},
        ],
        "Quarta": [
            {"disc": "MATEMÁTICA", "prof": "Pedro"},
            {"disc": "MATEMÁTICA", "prof": "Pedro"},
            {"disc": "CIÊNCIAS", "prof": "Joab"},
            {"disc": "ÉTICA", "prof": "Leandro"},
            {"disc": "PORTUGUÊS", "prof": "Lidiana"},
            {"disc": "PORTUGUÊS", "prof": "Lidiana"},
            {"disc": "", "prof": ""},
        ],
        "Quinta": [
            {"disc": "MATEMÁTICA", "prof": "Vanessa"},
            {"disc": "ED. FÍSICA", "prof": "Giordane"},
            {"disc": "ARTES", "prof": "Celino"},
            {"disc": "GEOGRAFIA", "prof": "Carlos"},
            {"disc": "ARTES", "prof": "Celino"},
            {"disc": "", "prof": ""},
            {"disc": "", "prof": ""},
        ],
        "Sexta": [
            {"disc": "REDAÇÃO", "prof": "Wilma"},
            {"disc": "MATEMÁTICA", "prof": "Vanessa"},
            {"disc": "HISTÓRIA", "prof": "Arquimedes"},
            {"disc": "REDAÇÃO", "prof": "Wilma"},
            {"disc": "MATEMÁTICA", "prof": "Vanessa"},
            {"disc": "PORTUGUÊS", "prof": "Lidiana"},
            {"disc": "", "prof": ""},
        ],
    },
    "8º ANO B - ENSINO FUNDAMENTAL": {
        "Segunda": [
            {"disc": "CIÊNCIAS", "prof": "Pedro"},
            {"disc": "CIÊNCIAS", "prof": "Pedro"},
            {"disc": "PORTUGUÊS", "prof": "Fátima"},
            {"disc": "PORTUGUÊS", "prof": "Fátima"},
            {"disc": "ÉTICA", "prof": "Gleidson"},
            {"disc": "MATEMÁTICA", "prof": "Gabriela"},
            {"disc": "MATEMÁTICA", "prof": "Gabriela"},
        ],
        "Terça": [
            {"disc": "REDAÇÃO", "prof": "Lidiana"},
            {"disc": "BILÍNGUE", "prof": "Victor"},
            {"disc": "CIÊNCIAS", "prof": "Pedro"},
            {"disc": "BILÍNGUE", "prof": "Victor"},
            {"disc": "MATEMÁTICA", "prof": "Gabriela"},
            {"disc": "REDAÇÃO", "prof": "Lidiana"},
            {"disc": "MATEMÁTICA", "prof": "Gabriela"},
        ],
        "Quarta": [
            {"disc": "GEOGRAFIA", "prof": "Jaira"},
            {"disc": "GEOGRAFIA", "prof": "Jaira"},
            {"disc": "HISTÓRIA", "prof": "Celino"},
            {"disc": "HISTÓRIA", "prof": "Celino"},
            {"disc": "GEOGRAFIA", "prof": "Jaira"},
            {"disc": "", "prof": ""},
            {"disc": "HISTÓRIA", "prof": "Celino"},
        ],
        "Quinta": [
            {"disc": "PORTUGUÊS", "prof": "Fátima"},
            {"disc": "MATEMÁTICA", "prof": "Vanessa"},
            {"disc": "PORTUGUÊS", "prof": "Fátima"},
            {"disc": "PORTUGUÊS", "prof": "Fátima"},
            {"disc": "ED. FÍSICA", "prof": "Giordane"},
            {"disc": "MATEMÁTICA", "prof": "Vanessa"},
            {"disc": "", "prof": ""},
        ],
        "Sexta": [
            {"disc": "BILÍNGUE", "prof": "Victor"},
            {"disc": "ARTES", "prof": "Lidiana"},
            {"disc": "MATEMÁTICA", "prof": "Vanessa"},
            {"disc": "BILÍNGUE", "prof": "Victor"},
            {"disc": "ÉTICA", "prof": "Leidiane"},
            {"disc": "BILÍNGUE", "prof": "Victor"},
            {"disc": "", "prof": ""},
        ],
    },
    "9º ANO - ENSINO FUNDAMENTAL": {
        "Segunda": [
            {"disc": "MATEMÁTICA", "prof": "Leandro"},
            {"disc": "MATEMÁTICA", "prof": "Leandro"},
            {"disc": "HISTÓRIA", "prof": "Gleidson"},
            {"disc": "HISTÓRIA", "prof": "Gleidson"},
            {"disc": "MATEMÁTICA", "prof": "Leandro"},
            {"disc": "REDAÇÃO", "prof": "Lidiana"},
            {"disc": "", "prof": ""},
        ],
        "Terça": [
            {"disc": "GEOGRAFIA", "prof": "Carlos"},
            {"disc": "PORTUGUÊS", "prof": "Marília"},
            {"disc": "BILÍNGUE", "prof": "Victor"},
            {"disc": "PORTUGUÊS", "prof": "Marília"},
            {"disc": "PORTUGUÊS", "prof": "Marília"},
            {"disc": "BILÍNGUE", "prof": "Victor"},
            {"disc": "", "prof": ""},
        ],
        "Quarta": [
            {"disc": "ARTES", "prof": "Celino"},
            {"disc": "PORTUGUÊS", "prof": "Marília"},
            {"disc": "MATEMÁTICA", "prof": "Leandro"},
            {"disc": "PORTUGUÊS", "prof": "Marília"},
            {"disc": "MATEMÁTICA", "prof": "Leandro"},
            {"disc": "ÉTICA", "prof": "Celino"},
            {"disc": "CIÊNCIAS", "prof": "Leandro"},
        ],
        "Quinta": [
            {"disc": "GEOGRAFIA", "prof": "Carlos"},
            {"disc": "GEOGRAFIA", "prof": "Carlos"},
            {"disc": "ED. FÍSICA", "prof": "Giordane"},
            {"disc": "ARTES", "prof": "Celino"},
            {"disc": "BILÍNGUE", "prof": "Germanio"},
            {"disc": "ÉTICA", "prof": "Leidiane"},
            {"disc": "", "prof": ""},
        ],
        "Sexta": [
            {"disc": "MATEMÁTICA", "prof": "Leandro"},
            {"disc": "BILÍNGUE", "prof": "Victor"},
            {"disc": "BILÍNGUE", "prof": "Victor"},
            {"disc": "REDAÇÃO", "prof": "Lidiana"},
            {"disc": "HISTÓRIA / CULTURA", "prof": "Rian"},
            {"disc": "CIÊNCIAS", "prof": "Leandro"},
            {"disc": "CIÊNCIAS", "prof": "Leandro"},
        ],
    },
    "1º ANO - ENSINO MÉDIO": {
        "Segunda": [
            {"disc": "HISTÓRIA", "prof": "Arquimedes"},
            {"disc": "REDAÇÃO", "prof": "Lidiana"},
            {"disc": "MATEMÁTICA 1", "prof": "Pedro"},
            {"disc": "QUÍMICA", "prof": "Girlene"},
            {"disc": "HISTÓRIA", "prof": "Vandcarlos"},
            {"disc": "HISTÓRIA", "prof": "Vandcarlos"},
            {"disc": "MATEMÁTICA 1", "prof": "Pedro"},
        ],
        "Terça": [
            {"disc": "BILÍNGUE", "prof": "Victor"},
            {"disc": "MATEMÁTICA 1", "prof": "Pedro"},
            {"disc": "FÍSICA", "prof": "Cristiano"},
            {"disc": "MATEMÁTICA 1", "prof": "Pedro"},
            {"disc": "QUÍMICA", "prof": "Girlene"},
            {"disc": "QUÍMICA", "prof": "Girlene"},
            {"disc": "PROJ. DE VIDA", "prof": "Leandro"},
        ],
        "Quarta": [
            {"disc": "PORTUGUÊS", "prof": "Marcelo"},
            {"disc": "ÉTICA", "prof": "Leandro"},
            {"disc": "BILÍNGUE", "prof": "Juliana"},
            {"disc": "MATEMÁTICA 1", "prof": "Pedro"},
            {"disc": "BILÍNGUE", "prof": "Juliana"},
            {"disc": "MATEMÁTICA 1", "prof": "Pedro"},
            {"disc": "PORTUGUÊS", "prof": "Marcelo"},
        ],
        "Quinta": [
            {"disc": "SOCIOLOGIA", "prof": "Rian"},
            {"disc": "LITERATURA", "prof": "Wilma"},
            {"disc": "PORTUGUÊS", "prof": "Marcelo"},
            {"disc": "ED. FÍSICA", "prof": "Giordane"},
            {"disc": "PORTUGUÊS", "prof": "Marcelo"},
            {"disc": "PORTUGUÊS", "prof": "Marcelo"},
            {"disc": "BILÍNGUE", "prof": "Victor"},
        ],
        "Sexta": [
            {"disc": "GEOGRAFIA", "prof": "Rian"},
            {"disc": "BIOLOGIA", "prof": "Leandro"},
            {"disc": "REDAÇÃO", "prof": "Lidiana"},
            {"disc": "GEOGRAFIA", "prof": "Rian"},
            {"disc": "LITERATURA", "prof": "Wilma"},
            {"disc": "FILOSOFIA", "prof": "Rian"},
            {"disc": "FÍSICA", "prof": "Cristiano"},
        ],
    },
    "2º ANO A - ENSINO MÉDIO": {
        "Segunda": [
            {"disc": "FILOSOFIA", "prof": "Gleidson"},
            {"disc": "HISTÓRIA", "prof": "Arquimedes"},
            {"disc": "QUÍMICA", "prof": "Girlene"},
            {"disc": "BIOLOGIA", "prof": "Leandro"},
            {"disc": "QUÍMICA", "prof": "Girlene"},
            {"disc": "LITERATURA", "prof": "Wilma"},
            {"disc": "HISTÓRIA", "prof": "Vandcarlos"},
        ],
        "Terça": [
            {"disc": "QUÍMICA", "prof": "Girlene"},
            {"disc": "BILÍNGUE", "prof": "Juliana"},
            {"disc": "BILÍNGUE", "prof": "Juliana"},
            {"disc": "FÍSICA", "prof": "Cristiano"},
            {"disc": "ARTES", "prof": "Lidiana"},
            {"disc": "BILÍNGUE", "prof": "Juliana"},
            {"disc": "FÍSICA", "prof": "Cristiano"},
        ],
        "Quarta": [
            {"disc": "BIOLOGIA", "prof": "Leandro"},
            {"disc": "PORTUGUÊS", "prof": "Marcelo"},
            {"disc": "REDAÇÃO", "prof": "Lidiana"},
            {"disc": "REDAÇÃO", "prof": "Lidiana"},
            {"disc": "MATEMÁTICA 1", "prof": "Pedro"},
            {"disc": "HISTÓRIA", "prof": "Jaira"},
            {"disc": "MATEMÁTICA 1", "prof": "Pedro"},
        ],
        "Quinta": [
            {"disc": "PORTUGUÊS", "prof": "Marcelo"},
            {"disc": "PORTUGUÊS", "prof": "Marcelo"},
            {"disc": "SOCIOLOGIA", "prof": "Carlos"},
            {"disc": "BILÍNGUE", "prof": "Germanio"},
            {"disc": "GEOGRAFIA", "prof": "Rian"},
            {"disc": "BILÍNGUE", "prof": "Germanio"},
            {"disc": "", "prof": ""},
        ],
        "Sexta": [
            {"disc": "MATEMÁTICA 2", "prof": "Renato"},
            {"disc": "MATEMÁTICA 2", "prof": "Renato"},
            {"disc": "ED. FÍSICA", "prof": "Giordane"},
            {"disc": "MATEMÁTICA 2", "prof": "Renato"},
            {"disc": "HISTÓRIA", "prof": "Arquimedes"},
            {"disc": "LITERATURA", "prof": "Wilma"},
            {"disc": "GEOGRAFIA", "prof": "Rian"},
        ],
    },
    "2º ANO B - ENSINO MÉDIO": {
        "Segunda": [
            {"disc": "PORTUGUÊS", "prof": "Fátima"},
            {"disc": "PORTUGUÊS", "prof": "Fátima"},
            {"disc": "BIOLOGIA", "prof": "Leandro"},
            {"disc": "BILÍNGUE", "prof": "Germanio"},
            {"disc": "PORTUGUÊS", "prof": "Fátima"},
            {"disc": "QUÍMICA", "prof": "Girlene"},
            {"disc": "BILÍNGUE", "prof": "Germanio"},
        ],
        "Terça": [
            {"disc": "HISTÓRIA", "prof": "Gleidson"},
            {"disc": "QUÍMICA", "prof": "Girlene"},
            {"disc": "HISTÓRIA", "prof": "Gleidson"},
            {"disc": "PORTUGUÊS", "prof": "Napoleão"},
            {"disc": "BILÍNGUE", "prof": "Victor"},
            {"disc": "MATEMÁTICA 1", "prof": "Pedro"},
            {"disc": "MATEMÁTICA 1", "prof": "Pedro"},
        ],
        "Quarta": [
            {"disc": "REDAÇÃO", "prof": "Lidiana"},
            {"disc": "REDAÇÃO", "prof": "Lidiana"},
            {"disc": "MATEMÁTICA 1", "prof": "Pedro"},
            {"disc": "BILÍNGUE", "prof": "Victor"},
            {"disc": "BILÍNGUE", "prof": "Victor"},
            {"disc": "LITERATURA", "prof": "Napoleão"},
            {"disc": "LITERATURA", "prof": "Napoleão"},
        ],
        "Quinta": [
            {"disc": "ED. FÍSICA", "prof": "Giordane"},
            {"disc": "SOCIOLOGIA", "prof": "Rian"},
            {"disc": "BILÍNGUE", "prof": "Germanio"},
            {"disc": "GEOGRAFIA", "prof": "Rian"},
            {"disc": "PORTUGUÊS", "prof": "Fátima"},
            {"disc": "PORTUGUÊS", "prof": "Fátima"},
            {"disc": "MATEMÁTICA 2", "prof": "Pedro"},
        ],
        "Sexta": [
            {"disc": "FÍSICA", "prof": "Cristiano"},
            {"disc": "GEOGRAFIA", "prof": "Rian"},
            {"disc": "FÍSICA", "prof": "Cristiano"},
            {"disc": "BIOLOGIA", "prof": "Leandro"},
            {"disc": "FÍSICA", "prof": "Cristiano"},
            {"disc": "FÍSICA", "prof": "Cristiano"},
            {"disc": "MATEMÁTICA 2", "prof": "Pedro"},
        ],
    },
    "3º ANO - ENSINO MÉDIO": {
        "Segunda": [
            {"disc": "QUÍMICA", "prof": "Girlene"},
            {"disc": "QUÍMICA", "prof": "Girlene"},
            {"disc": "HISTÓRIA", "prof": "Arquimedes"},
            {"disc": "HISTÓRIA", "prof": "Arquimedes"},
            {"disc": "REDAÇÃO", "prof": "Lidiana"},
            {"disc": "BIOLOGIA", "prof": "Leandro"},
            {"disc": "BIOLOGIA", "prof": "Leandro"},
        ],
        "Terça": [
            {"disc": "FÍSICA", "prof": "Cristiano"},
            {"disc": "FÍSICA", "prof": "Cristiano"},
            {"disc": "QUÍMICA", "prof": "Girlene"},
            {"disc": "HISTÓRIA", "prof": "Gleidson"},
            {"disc": "FÍSICA", "prof": "Cristiano"},
            {"disc": "PORTUGUÊS", "prof": "Marília"},
            {"disc": "BILÍNGUE", "prof": "Victor"},
        ],
        "Quarta": [
            {"disc": "PORTUGUÊS", "prof": "Marília"},
            {"disc": "BILÍNGUE", "prof": "Juliana"},
            {"disc": "MATEMÁTICA 1", "prof": "Cristiano"},
            {"disc": "ED. FÍSICA", "prof": "Giordane"},
            {"disc": "PORTUGUÊS", "prof": "Marília"},
            {"disc": "MATEMÁTICA 1", "prof": "Cristiano"},
            {"disc": "BIOLOGIA", "prof": "Leandro"},
        ],
        "Quinta": [
            {"disc": "BILÍNGUE", "prof": "Germanio"},
            {"disc": "BILÍNGUE", "prof": "Germanio"},
            {"disc": "GEOGRAFIA", "prof": "Rian"},
            {"disc": "LITERATURA", "prof": "Wilma"},
            {"disc": "LITERATURA", "prof": "Wilma"},
            {"disc": "SOCIOLOGIA", "prof": "Rian"},
            {"disc": "GEOGRAFIA", "prof": "Rian"},
        ],
        "Sexta": [
            {"disc": "REDAÇÃO", "prof": "Lidiana"},
            {"disc": "FÍSICA", "prof": "Cristiano"},
            {"disc": "MATEMÁTICA 2", "prof": "Renato"},
            {"disc": "FÍSICA", "prof": "Cristiano"},
            {"disc": "REDAÇÃO", "prof": "Lidiana"},
            {"disc": "MATEMÁTICA 2", "prof": "Renato"},
            {"disc": "MATEMÁTICA 2", "prof": "Renato"},
        ],
    },
}

DIAS_SEMANA = ["Segunda", "Terça", "Quarta", "Quinta", "Sexta"]
TURMAS = list(horarios_2026.keys())


# ─────────────────────────────────────────────
#  GERAÇÃO DO DOCUMENTO
# ─────────────────────────────────────────────
def substituir_texto_paragrafo(paragrafo, substituicoes):
    """Substitui tags no parágrafo preservando a formatação."""
    texto_completo = "".join(run.text for run in paragrafo.runs)
    for tag, valor in substituicoes.items():
        if tag in texto_completo:
            texto_completo = texto_completo.replace(tag, valor)
            # Limpar todos os runs e colocar no primeiro
            if paragrafo.runs:
                for i, run in enumerate(paragrafo.runs):
                    if i == 0:
                        run.text = texto_completo
                    else:
                        run.text = ""


def substituir_em_tabelas(doc, substituicoes):
    """Aplica substituições em todas as tabelas do documento."""
    for tabela in doc.tables:
        for linha in tabela.rows:
            for celula in linha.cells:
                for paragrafo in celula.paragraphs:
                    substituir_texto_paragrafo(paragrafo, substituicoes)


def gerar_docx_bytes(turma, dia_semana, data_formatada):
    """Gera o documento .docx em memória e retorna os bytes."""
    template_path = "modelo.docx"
    if not os.path.exists(template_path):
        raise FileNotFoundError("Arquivo modelo.docx não encontrado.")

    doc = Document(template_path)
    aulas = horarios_2026.get(turma, {}).get(dia_semana, [])

    if not aulas:
        raise ValueError(f"Horário não encontrado para {turma} na {dia_semana}.")

    substituicoes = {
        "[TURMA DO COLÉGIO]": turma,
        "[DATA DO DIA]": data_formatada,
    }
    for i, aula in enumerate(aulas, start=1):
        substituicoes[f"[PROF_{i}]"] = aula.get("prof", "")
        substituicoes[f"[DISC_{i}]"] = aula.get("disc", "")

    for paragrafo in doc.paragraphs:
        substituir_texto_paragrafo(paragrafo, substituicoes)
    substituir_em_tabelas(doc, substituicoes)

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.read()


# ─────────────────────────────────────────────
#  ROTAS
# ─────────────────────────────────────────────
@app.route("/")
def index():
    return render_template("index.html", turmas=TURMAS, dias=DIAS_SEMANA)


@app.route("/api/preview")
def preview():
    turma = request.args.get("turma")
    dia = request.args.get("dia")
    if not turma or not dia:
        return jsonify({"error": "Turma ou dia não informado"}), 400
    aulas = horarios_2026.get(turma, {}).get(dia, [])
    return jsonify({"turma": turma, "dia": dia, "aulas": aulas})


@app.route("/gerar", methods=["POST"])
def gerar():
    data = request.json
    turma = data.get("turma")
    dia = data.get("dia")
    data_fmt = data.get("data", "")

    try:
        docx_bytes = gerar_docx_bytes(turma, dia, data_fmt)
    except FileNotFoundError as e:
        return jsonify({"error": str(e)}), 404
    except ValueError as e:
        return jsonify({"error": str(e)}), 400

    nome = f"Roteiro_{turma.split()[0]}_{dia}_{data_fmt.replace('/', '-')}.docx"
    return send_file(
        io.BytesIO(docx_bytes),
        as_attachment=True,
        download_name=nome,
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


@app.route("/gerar-dia", methods=["POST"])
def gerar_dia():
    """Gera um ZIP com todos os documentos de todas as turmas para um dia."""
    data = request.json
    dia = data.get("dia")
    data_fmt = data.get("data", "")

    if not dia:
        return jsonify({"error": "Dia não informado"}), 400

    zip_buffer = io.BytesIO()
    erros = []

    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        for turma in TURMAS:
            aulas = horarios_2026.get(turma, {}).get(dia)
            if not aulas:
                continue
            try:
                docx_bytes = gerar_docx_bytes(turma, dia, data_fmt)
                nome_arquivo = f"Roteiro_{turma.replace(' ', '_')}_{dia}_{data_fmt.replace('/', '-')}.docx"
                zf.writestr(nome_arquivo, docx_bytes)
            except Exception as e:
                erros.append(f"{turma}: {str(e)}")

    if erros:
        # Se TODOS falharam (provavelmente modelo ausente)
        return jsonify({"error": "; ".join(erros)}), 500

    zip_buffer.seek(0)
    nome_zip = f"Roteiros_{dia}_{data_fmt.replace('/', '-')}.zip"
    return send_file(
        zip_buffer,
        as_attachment=True,
        download_name=nome_zip,
        mimetype="application/zip",
    )


if __name__ == "__main__":
    print("=" * 55)
    print("  Gerador de Roteiros Escolares")
    print("  Acesse: http://localhost:5000")
    print("=" * 55)
    app.run(debug=True, port=5000)