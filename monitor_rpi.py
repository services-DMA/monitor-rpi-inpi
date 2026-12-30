import os
import json
import time
import requests
import re
import zipfile
import io
import xml.etree.ElementTree as ET
import difflib
import unicodedata
from datetime import datetime
import pandas as pd
import gspread
from google.oauth2.service_account import Credentials

# --- CONFIGURAÇÕES ---
URL_PLANILHA = "https://docs.google.com/spreadsheets/d/1x2qvUfaWLM0G2DoJdHovATSoypwL_h-4lmgnqaGRWlM/edit?usp=sharing"
NOME_ABA_MARCAS = "Lista_Marcas"
URL_RPI = "https://revistas.inpi.gov.br/rpi/"
LIMIAR_SIMILARIDADE = 0.72

COLUNAS_PROCESSO_CANDIDATAS = {
    "numero do processo",
    "numero_do_processo",
    "processo",
    "processo_inpi",
    "numero",
}


def normalizar(texto):
    if not texto:
        return ""
    texto = unicodedata.normalize("NFKD", texto).encode("ASCII", "ignore").decode("ASCII")
    return texto.lower().strip()


def obter_ou_criar_aba(planilha, nome_aba, cabecalho):
    try:
        aba = planilha.worksheet(nome_aba)
    except gspread.WorksheetNotFound:
        aba = planilha.add_worksheet(title=nome_aba, rows=1000, cols=len(cabecalho))
        aba.append_row(cabecalho)
    return aba


def resolver_coluna_processo(df):
    mapa_colunas = {normalizar(str(col)): col for col in df.columns}
    for candidata in COLUNAS_PROCESSO_CANDIDATAS:
        if candidata in mapa_colunas:
            return mapa_colunas[candidata]
    raise ValueError(
        f"Coluna de processo não encontrada na aba '{NOME_ABA_MARCAS}'. "
        f"Colunas disponíveis: {list(df.columns)}"
    )


# 1. AUTENTICA VIA SERVICE ACCOUNT (SECRET DO GITHUB)
scopes = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]
creds_dict = json.loads(os.environ["GOOGLE_CREDENTIALS"])
creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
gc = gspread.authorize(creds)

planilha = gc.open_by_url(URL_PLANILHA)
aba_marcas = planilha.worksheet(NOME_ABA_MARCAS)
df_marcas = pd.DataFrame(aba_marcas.get_all_records())

MEUS_PROCESSOS = {}
MINHAS_MARCAS = []
MINHAS_CLASSES = []

if not df_marcas.empty:
    col_processo = resolver_coluna_processo(df_marcas)
    MEUS_PROCESSOS = {
        str(row[col_processo]).strip(): f"{row.get('Marca', '')} ({row.get('Tipo', '')})"
        for _, row in df_marcas.iterrows()
        if str(row.get(col_processo, "")).strip() not in {"", "nan", "None"}
    }
    if "Marca" in df_marcas.columns:
        MINHAS_MARCAS = list(
            {str(m).strip() for m in df_marcas["Marca"] if str(m).strip() not in {"", "nan", "None"}}
        )
    if "Classe" in df_marcas.columns:
        MINHAS_CLASSES = list(
            {str(c).strip() for c in df_marcas["Classe"] if str(c).strip() not in {"", "nan", "None"}}
        )

aba_historico = obter_ou_criar_aba(
    planilha,
    "Historico_RPI",
    [
        "Data Consulta",
        "RPI",
        "Total Processos na RPI",
        "Atualizações Próprias",
        "Possíveis Ofensores",
        "Status",
    ],
)
aba_alertas = obter_ou_criar_aba(
    planilha,
    "Alertas_RPI",
    [
        "Data Consulta",
        "RPI",
        "Tipo Alerta",
        "Processo",
        "Marca Publicada",
        "Referência / Similar a",
        "Similaridade",
        "Classes",
        "Despachos",
    ],
)

# 2. BAIXA O ÚLTIMO XML DA RPI
headers = {"User-Agent": "Mozilla/5.0"}
resp = requests.get(URL_RPI, headers=headers, timeout=30)
resp.raise_for_status()

links = re.findall(r"https?://revistas\.inpi\.gov\.br/txt/RM\d+\.zip", resp.text)
if not links:
    relativos = re.findall(r"txt/RM\d+\.zip", resp.text)
    links = [f"https://revistas.inpi.gov.br/{r}" for r in relativos]

url_zip = links[0]
codigo_rpi = url_zip.split("/")[-1].replace(".zip", "")
data_consulta = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

conteudo_zip = None
for tentativa in range(1, 5):
    try:
        print(f"   Tentativa {tentativa}/4 de download...")
        with requests.get(url_zip, headers=headers, timeout=120, stream=True) as r:
            r.raise_for_status()
            conteudo_zip = r.content
        break
    except (requests.exceptions.ChunkedEncodingError, requests.exceptions.RequestException) as e:
        print(f"   Conexão interrompida ({e}). Tentando novamente em 10s...")
        if tentativa == 4:
            raise
        time.sleep(10)

with zipfile.ZipFile(io.BytesIO(conteudo_zip)) as z:
    arquivo_xml = [f for f in z.namelist() if f.lower().endswith(".xml")][0]
    z.extract(arquivo_xml, ".")

# 3. ANALISA O XML
tree = ET.parse(arquivo_xml)
processos = tree.getroot().findall("processo")

linhas_alertas = []
qtd_proprias = 0
qtd_ofensores = 0

for processo in processos:
    numero = processo.attrib.get("numero", "").strip()
    marca_tag = processo.find("./marca/nome")
    nome_marca = marca_tag.text.strip() if (marca_tag is not None and marca_tag.text) else ""
    despachos = [
        f"{d.attrib.get('codigo', '')} - {d.attrib.get('nome', '')}"
        for d in processo.findall("./despachos/despacho")
    ]
    classes = [
        c.attrib.get("codigo", "")
        for c in processo.findall("./lista-classe-nice/classe-nice")
    ]

    if numero in MEUS_PROCESSOS:
        qtd_proprias += 1
        linhas_alertas.append([
            data_consulta,
            codigo_rpi,
            "NOSSO PROCESSO",
            numero,
            nome_marca or MEUS_PROCESSOS[numero],
            MEUS_PROCESSOS[numero],
            "100%",
            ", ".join(classes),
            "; ".join(despachos),
        ])
    elif nome_marca and (any(c in classes for c in MINHAS_CLASSES) or not classes):
        nome_norm = normalizar(nome_marca)
        for minha in MINHAS_MARCAS:
            minha_norm = normalizar(minha)
            sim = difflib.SequenceMatcher(None, minha_norm, nome_norm).ratio()
            if minha_norm in nome_norm or sim >= LIMIAR_SIMILARIDADE:
                qtd_ofensores += 1
                linhas_alertas.append([
                    data_consulta,
                    codigo_rpi,
                    "POSSÍVEL OFENSOR",
                    numero,
                    nome_marca,
                    minha,
                    f"{sim * 100:.1f}%",
                    ", ".join(classes),
                    "; ".join(despachos),
                ])
                break

# 4. GRAVA NO SHEETS
aba_historico.append_row([
    data_consulta,
    codigo_rpi,
    len(processos),
    qtd_proprias,
    qtd_ofensores,
    "Concluído",
])
if linhas_alertas:
    aba_alertas.append_rows(linhas_alertas)

webhook_url = os.environ.get("SHEETS_WEBHOOK_URL")
email_to = os.environ.get("EMAIL_TO")
email_cc = os.environ.get("EMAIL_CC", "")

if webhook_url and email_to:
    payload = {
        "rpi": codigo_rpi,
        "to": email_to,
    }
    if email_cc:
        payload["cc"] = email_cc

    resp = requests.post(webhook_url, json=payload, timeout=30)
    resp.raise_for_status()

print(f"Concluído: {codigo_rpi} | Próprias: {qtd_proprias} | Ofensores: {qtd_ofensores}")
