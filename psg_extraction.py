from __future__ import annotations

from pathlib import Path
from datetime import datetime
import hashlib
import os
import re
import sys
import traceback

import fitz  # PyMuPDF
import pandas as pd
from tqdm import tqdm
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.utils import get_column_letter

# ==========================================================
# CONFIGURAÇÃO — ALTERE APENAS ESTAS LINHAS
# ==========================================================
PASTA_PDFS = Path(os.environ.get("PSG_PDF_DIR", "private_inputs/pdfs"))
PASTA_SAIDA = Path(os.environ.get("PSG_EXTRACT_DIR", "private_outputs/extraction"))
SALT_ID = os.environ.get("PSG_PRIVATE_SALT", "")

# 0 = processar todos. Use 20 apenas para um teste inicial.
LIMITE_TESTE = 0
SALVAR_CHECKPOINT_A_CADA = 100
RETOMAR_CHECKPOINT = True

# ==========================================================
# NOMES DOS ARQUIVOS DE SAÍDA
# ==========================================================
ARQ_COMPLETO = PASTA_SAIDA / "PSG_resultados_completos.xlsx"
ARQ_ANONIMO = PASTA_SAIDA / "PSG_resultados_anonimizados.xlsx"
ARQ_CHAVE = PASTA_SAIDA / "PSG_chave_identificacao.xlsx"
ARQ_CHECKPOINT = PASTA_SAIDA / "checkpoint_psg.csv"

NUM = r"([0-9]+(?:[.,][0-9]+)?)"
DATA_RX = r"([0-9]{2}[-/][0-9]{2}[-/][0-9]{4})"


def n(valor):
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return None
    try:
        return float(str(valor).strip().replace(",", "."))
    except Exception:
        return None


def buscar(padrao: str, texto: str, flags=re.I | re.S):
    m = re.search(padrao, texto, flags)
    return m.group(1).strip() if m else None


def buscar_grupos(padrao: str, texto: str, flags=re.I | re.S):
    m = re.search(padrao, texto, flags)
    return m.groups() if m else None


def parse_data(valor):
    if not valor or pd.isna(valor):
        return None
    valor = str(valor).strip()
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(valor, fmt)
        except ValueError:
            pass
    return None


def idade_em_anos(nascimento, exame):
    dn = parse_data(nascimento)
    de = parse_data(exame)
    if not dn or not de:
        return None
    idade = de.year - dn.year - ((de.month, de.day) < (dn.month, dn.day))
    return idade if 0 <= idade <= 115 else None


def ler_pdf(pdf: Path) -> tuple[str, int]:
    partes = []
    paginas = 0
    with fitz.open(pdf) as doc:
        paginas = len(doc)
        for pagina in doc:
            partes.append(pagina.get_text("text"))
    return "\n".join(partes), paginas


def dados_do_nome(pdf: Path):
    stem = pdf.stem.strip()
    m = re.search(r"^(.*?)\s+(\d{2})\s+(\d{2})\s+(\d{4})(?:\s+.*)?$", stem)
    if not m:
        return stem, None
    return m.group(1).strip(), f"{m.group(2)}/{m.group(3)}/{m.group(4)}"


def id_estudo(caminho_relativo: str) -> str:
    bruto = f"{SALT_ID}|{caminho_relativo}".encode("utf-8", errors="ignore")
    return hashlib.sha256(bruto).hexdigest()[:14].upper()


def detectar_formato(texto: str) -> str:
    if "DADOS RESPIRATÓRIOS" in texto.upper() and "TEMPO TOTAL DE SONO" in texto.upper():
        return "portugues_legado"
    if "RESPIRATORY EVENTS" in texto.upper() and "SLEEP DATA" in texto.upper():
        return "sleepware_ingles"
    return "outro"


def detectar_tipo_exame(texto: str, arquivo: str) -> str:
    nome = arquivo.lower()
    inicio = texto[:3500].lower()

    if any(x in nome for x in ("mtls", "mslt")) or any(
        x in inicio for x in ("teste de latências múltiplas", "teste de latencias multiplas", "multiple sleep latency")
    ):
        return "MTLS/MSLT"

    if "eeg" in nome or "eletroencefalograma" in inicio:
        return "EEG"

    padroes_titulacao = (
        "titulação de cpap", "titulacao de cpap", "titulação com cpap", "titulacao com cpap",
        "polissonografia com titulação", "polissonografia com titulacao", "cpap titration",
        "bilevel titration", "split-night", "split night"
    )
    if any(x in nome for x in ("titulacao", "titulação", "cpap")) or any(x in inicio for x in padroes_titulacao):
        return "PSG_titulacao_CPAP"

    if any(x in inicio for x in ("polissonografia", "polysomnography", "sleepware")):
        return "PSG_basal"

    return "indefinido"


def extrair_idade(texto: str, data_arquivo: str | None):
    padroes = [
        r"Idade\s*:\s*([0-9]+)\s*anos?",
        r"Patient age\s*:\s*([0-9]+)\s*years?",
        r"Paciente de\s*([0-9]+)\s*anos?",
        r"Nascimento\s*:\s*[0-9]{2}[-/][0-9]{2}[-/][0-9]{4}\s*\(([0-9]+)\s*anos?\)",
    ]
    for p in padroes:
        v = buscar(p, texto)
        if v is not None:
            return n(v)

    nascimento = buscar(r"(?:Nascimento|Data de nascimento|Birth date)\s*:\s*" + DATA_RX, texto)
    data_exame = buscar(r"(?:Data do Exame|Data)\s*:\s*" + DATA_RX, texto) or data_arquivo
    return idade_em_anos(nascimento, data_exame)


def extrair_sexo(texto: str):
    v = buscar(r"Sexo\s*:\s*(Masculino|Feminino|M|F)\b", texto)
    if v is None:
        v = buscar(r"Sex\s*:\s*(M|F)\b", texto)
    if v is None:
        return None
    v = v.upper()
    return "M" if v.startswith("M") else "F"


def extrair_ahi_rdi(texto: str):
    out = {k: None for k in ("ahi_total", "ahi_rem", "ahi_nrem", "rdi_total", "rdi_rem", "rdi_nrem")}

    # Formato português detalhado
    out["ahi_total"] = n(buscar(r"IAH\s*TTS\s*\(#/h\)\s*" + NUM, texto))
    out["ahi_rem"] = n(buscar(r"IAH\s*REM\s*\(#/h\)\s*" + NUM, texto))
    out["ahi_nrem"] = n(buscar(r"IAH\s*NREM\s*\(#/h\)\s*" + NUM, texto))
    out["rdi_total"] = n(buscar(r"IDR\s*TTS\s*\(#/h\)\s*" + NUM, texto))
    out["rdi_rem"] = n(buscar(r"IDR\s*REM\s*\(#/h\)\s*" + NUM, texto))
    out["rdi_nrem"] = n(buscar(r"IDR\s*NREM\s*\(#/h\)\s*" + NUM, texto))

    # Tabelas REM / NREM / total
    if out["ahi_total"] is None:
        g = buscar_grupos(r"\b(?:AHI|IAH)\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM, texto)
        if g:
            out["ahi_rem"], out["ahi_nrem"], out["ahi_total"] = map(n, g)

    if out["rdi_total"] is None:
        g = buscar_grupos(r"\b(?:RDI|IDR)\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM, texto)
        if g:
            out["rdi_rem"], out["rdi_nrem"], out["rdi_total"] = map(n, g)

    # Texto corrido/conclusão
    if out["ahi_total"] is None:
        out["ahi_total"] = n(buscar(r"\bIAH\s*[:=]\s*" + NUM, texto))
    if out["ahi_rem"] is None:
        out["ahi_rem"] = n(buscar(r"\bIAH\s*REM\s*[:=]\s*" + NUM, texto))
    if out["ahi_rem"] is None:
        out["ahi_rem"] = n(buscar(r"\bIAHREM\s*[:=]\s*" + NUM, texto))
    if out["ahi_nrem"] is None:
        out["ahi_nrem"] = n(buscar(r"\bIAH\s*NREM\s*[:=]\s*" + NUM, texto))
    if out["rdi_total"] is None:
        out["rdi_total"] = n(buscar(r"\b(?:RDI|IDR)\s*[:=]\s*" + NUM, texto))

    return out


def extrair_t90(texto: str):
    # Formato português: tabela de minutos — Abaixo 90% TTS/REM/NREM/Acordado
    ocorrencias = list(re.finditer(
        r"Abaixo\s+90%\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM,
        texto, re.I
    ))
    # Em vários laudos a primeira ocorrência é porcentagem e a segunda é minutos.
    if ocorrencias:
        vals = [tuple(n(x) for x in m.groups()) for m in ocorrencias]
        if len(vals) >= 2:
            return vals[-1][0], vals[0][0]
        return vals[0][0], None

    # Formato inglês: <90 ... Total Dur Total %
    g = buscar_grupos(
        r"<90\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM +
        r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM,
        texto
    )
    if g:
        return n(g[6]), n(g[7])
    return None, None


def extrair_eventos_total(texto: str):
    out = {
        "eventos_respiratorios_n": None,
        "hipopneias_n": None,
        "apneias_obstrutivas_n": None,
        "apneias_centrais_n": None,
        "duracao_evento_media_s": None,
        "duracao_evento_max_s": None,
        "duracao_eventos_total_min": None,
    }

    # Português — Tempo Total Sono / NREM detalhado
    sec = buscar(r"Tempo Total Sono(.*?)(?:DADOS DE OXIMETRIA|DADOS CARDÍACOS|DESPERTARES)", texto)
    if sec:
        g = buscar_grupos(r"# Ocorrências\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)", sec)
        if g:
            out["apneias_centrais_n"] = int(g[0])
            out["apneias_obstrutivas_n"] = int(g[1])
            out["hipopneias_n"] = int(g[4])
            out["eventos_respiratorios_n"] = int(g[7])
        g = buscar_grupos(r"Duração Max\.\s*\(seg\)\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM, sec)
        if g:
            out["duracao_evento_max_s"] = n(g[5])
        g = buscar_grupos(r"Duração Média\s*\(seg\)\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM, sec)
        if g:
            out["duracao_evento_media_s"] = n(g[5])
        g = buscar_grupos(r"Duração Total\s*\(min\)\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM, sec)
        if g:
            out["duracao_eventos_total_min"] = n(g[5])

    # Inglês — Respiratory events summary (Total sleep time)
    if out["eventos_respiratorios_n"] is None:
        sec = buscar(r"Respiratory events summary \(Total sleep time\)(.*?)(?:Central apnea summary|HEART RATE SUMMARY|OXIMETRY SUMMARY)", texto)
        if sec:
            g = buscar_grupos(r"Number\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)", sec)
            if g:
                out["apneias_centrais_n"] = int(g[0])
                out["apneias_obstrutivas_n"] = int(g[1])
                out["hipopneias_n"] = int(g[4])
                out["eventos_respiratorios_n"] = int(g[7])
            g = buscar_grupos(r"Max \(sec\.\)\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM, sec)
            if g:
                out["duracao_evento_max_s"] = n(g[5])
            g = buscar_grupos(r"Mean \(sec\.\)\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM, sec)
            if g:
                out["duracao_evento_media_s"] = n(g[5])
            g = buscar_grupos(r"Tot duration \(min\)\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM + r"\s+" + NUM, sec)
            if g:
                out["duracao_eventos_total_min"] = n(g[5])

    return out


def extrair_um_pdf(pdf: Path, raiz: Path) -> dict:
    rel = str(pdf.relative_to(raiz))
    nome_arquivo, data_arquivo = dados_do_nome(pdf)
    base = {
        "id_estudo": id_estudo(rel),
        "arquivo": pdf.name,
        "caminho_relativo": rel,
        "nome_paciente_arquivo": nome_arquivo,
        "data_exame_arquivo": data_arquivo,
        "status_extracao": "OK",
        "erro": None,
    }

    try:
        texto, paginas = ler_pdf(pdf)
    except Exception as exc:
        base.update({"status_extracao": "ERRO_LEITURA", "erro": str(exc)})
        return base

    base["paginas"] = paginas
    base["caracteres_extraidos"] = len(texto)
    base["formato_laudo"] = detectar_formato(texto)
    base["tipo_exame"] = detectar_tipo_exame(texto, pdf.name)

    if len(texto.strip()) < 500:
        base["status_extracao"] = "REVISAR_TEXTO_CURTO"

    base["nome_paciente_laudo"] = buscar(r"(?:Nome|Paciente)\s*:\s*([^\n\r]+)", texto)
    base["data_exame_laudo"] = buscar(r"(?:Data do Exame|Data)\s*:\s*" + DATA_RX, texto)
    base["nascimento"] = buscar(r"(?:Nascimento|Data de nascimento|Birth date)\s*:\s*" + DATA_RX, texto)
    base["idade_anos"] = extrair_idade(texto, data_arquivo)
    base["sexo"] = extrair_sexo(texto)

    base["peso_kg"] = n(buscar(r"Peso\s*:\s*" + NUM + r"\s*Kg", texto))
    base["altura_m"] = n(buscar(r"Altura\s*:\s*" + NUM + r"\s*m", texto))
    base["imc"] = n(buscar(r"\b(?:IMC|BMI)\s*[:=]\s*" + NUM, texto))
    if base["imc"] is None:
        base["imc"] = n(buscar(r"\(IMC\s*=\s*" + NUM + r"\)", texto))
    if base["imc"] is None and base["peso_kg"] and base["altura_m"]:
        alt = base["altura_m"] / 100 if base["altura_m"] > 3 else base["altura_m"]
        if alt > 0:
            base["imc"] = round(base["peso_kg"] / (alt * alt), 2)

    base["tib_min"] = n(buscar(r"\bTIB\s*:\s*" + NUM + r"\s*min", texto))
    if base["tib_min"] is None:
        base["tib_min"] = n(buscar(r"Tempo no Leito\s*-\s*TTL\s*\(min\)\s*" + NUM, texto))

    base["tst_min"] = n(buscar(r"\bTST\s*:\s*" + NUM + r"\s*min", texto))
    if base["tst_min"] is None:
        base["tst_min"] = n(buscar(r"Tempo Total de Sono\s*-\s*TTS\s*\(min\)\s*" + NUM, texto))
    if base["tst_min"] is None:
        base["tst_min"] = n(buscar(r"Tempo Total Sono\s*" + NUM + r"\s*min", texto))

    base["waso_min"] = n(buscar(r"\bWASO\s*:\s*" + NUM + r"\s*min", texto))
    if base["waso_min"] is None:
        base["waso_min"] = n(buscar(r"Acordado após início do sono\s*\(WASO\)\s*\(min\)\s*" + NUM, texto))

    base["sleep_efficiency_pct"] = n(buscar(r"Sleep efficiency\s*:\s*" + NUM + r"\s*%", texto))
    if base["sleep_efficiency_pct"] is None:
        base["sleep_efficiency_pct"] = n(buscar(r"Efici[eê]ncia do Sono TTS\s*:\s*" + NUM, texto))

    base["rem_min"] = n(buscar(r"REM duration\s*:\s*" + NUM + r"\s*min", texto))
    if base["rem_min"] is None:
        base["rem_min"] = n(buscar(r"Tempo em REM\s*\(min\)\s*" + NUM, texto))
    base["nrem_min"] = n(buscar(r"NREM duration\s*:\s*" + NUM + r"\s*min", texto))
    if base["nrem_min"] is None:
        base["nrem_min"] = n(buscar(r"Tempo em NREM\s*\(min\)\s*" + NUM, texto))
    base["n3_min"] = n(buscar(r"SWS duration\s*:\s*" + NUM + r"\s*min", texto))
    if base["n3_min"] is None:
        base["n3_min"] = n(buscar(r"Tempo de ondas lentas\s*\(min\)\s*" + NUM, texto))

    base.update(extrair_ahi_rdi(texto))

    base["central_apnea_index"] = n(buscar(r"Total number of central apnea\s*:\s*[0-9]+\s+" + NUM + r"\s*CA/h", texto))
    if base["central_apnea_index"] is None:
        base["central_apnea_index"] = n(buscar(r"\bIAC\s*[:=]\s*" + NUM, texto))

    base.update(extrair_eventos_total(texto))

    base["spo2_min"] = n(buscar(r"Menor SpO2 com Evento Respiratório\s*" + NUM, texto))
    if base["spo2_min"] is None:
        base["spo2_min"] = n(buscar(r"Minimum of the resp\. event SpO2 min levels\s*:\s*([0-9]+)", texto))
    if base["spo2_min"] is None:
        base["spo2_min"] = n(buscar(r"m[ií]nima\s+SaO2\s+de\s+([0-9]+)", texto))
    if base["spo2_min"] is None:
        base["spo2_min"] = n(buscar(r"Menor SpO2\s*TST\s*:\s*([0-9]+)", texto))

    base["spo2_media"] = n(buscar(r"Média SpO2\s*TTS\s*:\s*([0-9]+)", texto))
    if base["spo2_media"] is None:
        base["spo2_media"] = n(buscar(r"Mean of the resp\. event SpO2 min levels\s*:\s*([0-9]+)", texto))

    base["t90_min"], base["t90_pct"] = extrair_t90(texto)
    base["odi"] = n(buscar(r"Índice de\s*Dessaturação\s*" + NUM, texto))

    base["arousal_index"] = n(buscar(r"Índice total de microdespertar\s*:\s*" + NUM, texto))
    if base["arousal_index"] is None:
        base["arousal_index"] = n(buscar(r"Arousal index\s*:\s*" + NUM, texto))
    if base["arousal_index"] is None:
        g = buscar_grupos(r"Total de Ocorrências\s+\d+\s+\d+\s+\d+\s+\d+\s+\d+\s+" + NUM, texto)
        if g:
            base["arousal_index"] = n(g[0])

    base["plms_index"] = n(buscar(r"Index de PLM durante Sono\s*" + NUM, texto))
    if base["plms_index"] is None:
        base["plms_index"] = n(buscar(r"Leg movements meeting PLM criteria\s+[0-9]+\s+" + NUM, texto))
    if base["plms_index"] is None:
        base["plms_index"] = n(buscar(r"movimentos peri[oó]dicos.*?índice de\s*" + NUM, texto))

    base["fc_media"] = n(buscar(r"Frequ[eê]ncia Card[ií]aca M[eé]dia\s*" + NUM, texto))
    if base["fc_media"] is None:
        base["fc_media"] = n(buscar(r"Average Heart Rate During Sleep\s+" + NUM + r"\s*bpm", texto))

    base["artefato_oximetria"] = "sim" if re.search(
        r"deslocamentos? do probe|artefato.*ox[ií]metr|movimentos?.*ox[ií]metr", texto, re.I
    ) else "não"

    concl = buscar(r"CONCLUSÕES?\s*:\s*(.*?)(?:Observa[cç][aã]o|Dra\.|Prof\.|Sleepware|Alice)", texto)
    base["conclusao"] = " ".join(concl.split()) if concl else None

    # Derivadas
    idade = base.get("idade_anos")
    base["grupo_etario"] = None if idade is None else ("pediatrico" if idade < 18 else "adulto")
    ahi = base.get("ahi_total")
    if ahi is None or base["grupo_etario"] is None:
        base["gravidade_ahi"] = None
    elif base["grupo_etario"] == "pediatrico":
        base["gravidade_ahi"] = "normal" if ahi < 1 else "leve" if ahi < 5 else "moderada" if ahi < 10 else "grave"
    else:
        base["gravidade_ahi"] = "normal" if ahi < 5 else "leve" if ahi < 15 else "moderada" if ahi < 30 else "grave"

    rem = base.get("ahi_rem")
    nrem = base.get("ahi_nrem")
    base["razao_rem_nrem"] = round(rem / nrem, 3) if rem is not None and nrem not in (None, 0) else None
    base["rem_predominante"] = "sim" if base["razao_rem_nrem"] is not None and base["razao_rem_nrem"] >= 2 else "não"

    base["elegivel_modelo_psg"] = "sim" if (
        base["tipo_exame"] == "PSG_basal" and base.get("ahi_total") is not None and base.get("spo2_min") is not None
    ) else "não"

    motivos = []
    if base["tipo_exame"] != "PSG_basal":
        motivos.append(base["tipo_exame"])
    if base.get("ahi_total") is None:
        motivos.append("IAH_ausente")
    if base.get("spo2_min") is None:
        motivos.append("SpO2_min_ausente")
    if base["status_extracao"] != "OK":
        motivos.append(base["status_extracao"])
    base["motivo_nao_elegivel"] = "; ".join(motivos) if motivos else None

    obrigatorios = ("idade_anos", "sexo", "imc", "tst_min", "ahi_total", "spo2_min", "arousal_index")
    faltantes = [c for c in obrigatorios if base.get(c) is None]
    base["campos_essenciais_faltantes"] = ", ".join(faltantes)
    base["revisao_manual"] = "sim" if faltantes or base["status_extracao"] != "OK" else "não"

    return base


def resumo_df(df: pd.DataFrame) -> pd.DataFrame:
    itens = [
        ("Arquivos processados", len(df)),
        ("PSG basal", int((df["tipo_exame"] == "PSG_basal").sum())),
        ("Titulação CPAP", int((df["tipo_exame"] == "PSG_titulacao_CPAP").sum())),
        ("MTLS/MSLT", int((df["tipo_exame"] == "MTLS/MSLT").sum())),
        ("EEG", int((df["tipo_exame"] == "EEG").sum())),
        ("Elegíveis para análise", int((df["elegivel_modelo_psg"] == "sim").sum())),
        ("Revisão manual", int((df["revisao_manual"] == "sim").sum())),
        ("IAH ausente", int(df["ahi_total"].isna().sum())),
        ("SpO2 mínima ausente", int(df["spo2_min"].isna().sum())),
        ("Idade ausente", int(df["idade_anos"].isna().sum())),
        ("IMC ausente", int(df["imc"].isna().sum())),
    ]
    return pd.DataFrame(itens, columns=["Indicador", "Valor"])


def dicionario_df() -> pd.DataFrame:
    definicoes = {
        "id_estudo": "Identificador anonimizado e reprodutível.",
        "tipo_exame": "PSG basal, titulação CPAP, MTLS/MSLT, EEG ou indefinido.",
        "elegivel_modelo_psg": "PSG basal com IAH e SpO2 mínima disponíveis.",
        "ahi_total/rem/nrem": "Índice de apneia-hipopneia total, REM e NREM.",
        "rdi_total/rem/nrem": "Índice de distúrbio respiratório total, REM e NREM.",
        "t90_min/t90_pct": "Tempo e percentual com SpO2 abaixo de 90%.",
        "arousal_index": "Índice total de microdespertares.",
        "plms_index": "Índice de movimentos periódicos de membros.",
        "revisao_manual": "Sinaliza ausência de campos essenciais ou texto insuficiente.",
        "artefato_oximetria": "Menção textual a artefato/deslocamento do oxímetro.",
    }
    return pd.DataFrame(definicoes.items(), columns=["Variável", "Definição"])


def formatar_excel(caminho: Path):
    wb = load_workbook(caminho)
    azul = "1F4E78"
    azul_claro = "D9EAF7"
    vermelho = "F4CCCC"

    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.fill = PatternFill("solid", fgColor=azul)
            cell.font = Font(color="FFFFFF", bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[1].height = 32

        for col_idx, col in enumerate(ws.iter_cols(1, ws.max_column), start=1):
            max_len = 0
            for cell in list(col)[:300]:
                valor = "" if cell.value is None else str(cell.value)
                max_len = max(max_len, len(valor))
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 2, 10), 38)

        if ws.title in ("Base_completa", "Base_anonimizada"):
            headers = {c.value: c.column for c in ws[1]}
            for nome in ("ahi_total", "spo2_min", "t90_min", "arousal_index"):
                if nome in headers:
                    letra = get_column_letter(headers[nome])
                    ws.conditional_formatting.add(
                        f"{letra}2:{letra}{ws.max_row}",
                        CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", fgColor=vermelho))
                    )
            if "revisao_manual" in headers:
                letra = get_column_letter(headers["revisao_manual"])
                ws.conditional_formatting.add(
                    f"{letra}2:{letra}{ws.max_row}",
                    FormulaRule(formula=[f'${letra}2="sim"'], fill=PatternFill("solid", fgColor=vermelho))
                )
            if "elegivel_modelo_psg" in headers:
                letra = get_column_letter(headers["elegivel_modelo_psg"])
                ws.conditional_formatting.add(
                    f"{letra}2:{letra}{ws.max_row}",
                    FormulaRule(formula=[f'${letra}2="sim"'], fill=PatternFill("solid", fgColor=azul_claro))
                )

    wb.save(caminho)


def salvar_excel(df: pd.DataFrame):
    PASTA_SAIDA.mkdir(parents=True, exist_ok=True)

    auditoria = df[(df["revisao_manual"] == "sim") | (df["elegivel_modelo_psg"] == "não")].copy()
    resumo = resumo_df(df)
    dicionario = dicionario_df()

    with pd.ExcelWriter(ARQ_COMPLETO, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Base_completa", index=False)
        auditoria.to_excel(writer, sheet_name="Auditoria", index=False)
        resumo.to_excel(writer, sheet_name="Resumo", index=False)
        dicionario.to_excel(writer, sheet_name="Dicionario", index=False)

    chave_cols = [
        "id_estudo", "arquivo", "caminho_relativo", "nome_paciente_arquivo",
        "nome_paciente_laudo", "data_exame_arquivo", "data_exame_laudo", "nascimento"
    ]
    df[[c for c in chave_cols if c in df.columns]].to_excel(ARQ_CHAVE, index=False)

    remover = [
        "arquivo", "caminho_relativo", "nome_paciente_arquivo", "nome_paciente_laudo",
        "nascimento", "data_exame_laudo", "data_exame_arquivo", "conclusao", "erro"
    ]
    anon = df.drop(columns=[c for c in remover if c in df.columns])
    resumo_anon = resumo_df(df)
    with pd.ExcelWriter(ARQ_ANONIMO, engine="openpyxl") as writer:
        anon.to_excel(writer, sheet_name="Base_anonimizada", index=False)
        resumo_anon.to_excel(writer, sheet_name="Resumo", index=False)
        dicionario.to_excel(writer, sheet_name="Dicionario", index=False)

    formatar_excel(ARQ_COMPLETO)
    formatar_excel(ARQ_ANONIMO)
    formatar_excel(ARQ_CHAVE)


def main():
    if not SALT_ID:
        raise RuntimeError("Set PSG_PRIVATE_SALT in your local environment before processing reports.")
    if not PASTA_PDFS.exists():
        print(f"ERRO: a pasta não existe: {PASTA_PDFS}")
        print("Edite PASTA_PDFS no início do script.")
        sys.exit(1)

    PASTA_SAIDA.mkdir(parents=True, exist_ok=True)
    pdfs = sorted(PASTA_PDFS.rglob("*.pdf"))
    if LIMITE_TESTE:
        pdfs = pdfs[:LIMITE_TESTE]

    print(f"PDFs encontrados: {len(pdfs)}")
    if not pdfs:
        sys.exit(1)

    linhas_existentes = []
    concluidos = set()
    if RETOMAR_CHECKPOINT and ARQ_CHECKPOINT.exists():
        try:
            chk = pd.read_csv(ARQ_CHECKPOINT, sep=";", encoding="utf-8-sig")
            linhas_existentes = chk.to_dict("records")
            concluidos = set(chk["caminho_relativo"].astype(str))
            print(f"Retomando checkpoint: {len(concluidos)} já processados.")
        except Exception:
            print("Checkpoint existente não pôde ser lido; iniciando do zero.")

    pendentes = [p for p in pdfs if str(p.relative_to(PASTA_PDFS)) not in concluidos]
    linhas = list(linhas_existentes)

    for i, pdf in enumerate(tqdm(pendentes, desc="Extraindo laudos"), start=1):
        try:
            linhas.append(extrair_um_pdf(pdf, PASTA_PDFS))
        except Exception as exc:
            rel = str(pdf.relative_to(PASTA_PDFS))
            linhas.append({
                "id_estudo": id_estudo(rel), "arquivo": pdf.name, "caminho_relativo": rel,
                "status_extracao": "ERRO_INESPERADO", "erro": f"{exc}\n{traceback.format_exc(limit=1)}",
                "revisao_manual": "sim", "elegivel_modelo_psg": "não"
            })

        if i % SALVAR_CHECKPOINT_A_CADA == 0:
            pd.DataFrame(linhas).to_csv(ARQ_CHECKPOINT, sep=";", index=False, encoding="utf-8-sig")

    df = pd.DataFrame(linhas)
    if "caminho_relativo" in df.columns:
        df = df.drop_duplicates(subset=["caminho_relativo"], keep="last")

    # Ordenação amigável
    ordem = [
        "id_estudo", "arquivo", "caminho_relativo", "tipo_exame", "elegivel_modelo_psg",
        "motivo_nao_elegivel", "revisao_manual", "campos_essenciais_faltantes",
        "nome_paciente_arquivo", "nome_paciente_laudo", "data_exame_arquivo", "data_exame_laudo",
        "nascimento", "idade_anos", "grupo_etario", "sexo", "peso_kg", "altura_m", "imc",
        "tib_min", "tst_min", "waso_min", "sleep_efficiency_pct", "rem_min", "nrem_min", "n3_min",
        "ahi_total", "ahi_rem", "ahi_nrem", "gravidade_ahi", "rdi_total", "rdi_rem", "rdi_nrem",
        "central_apnea_index", "apneias_centrais_n", "apneias_obstrutivas_n", "hipopneias_n",
        "eventos_respiratorios_n", "duracao_evento_media_s", "duracao_evento_max_s",
        "duracao_eventos_total_min", "spo2_media", "spo2_min", "t90_min", "t90_pct", "odi",
        "arousal_index", "plms_index", "fc_media", "razao_rem_nrem", "rem_predominante",
        "artefato_oximetria", "conclusao", "formato_laudo", "paginas", "caracteres_extraidos",
        "status_extracao", "erro"
    ]
    ordem = [c for c in ordem if c in df.columns] + [c for c in df.columns if c not in ordem]
    df = df[ordem]

    salvar_excel(df)
    df.to_csv(ARQ_CHECKPOINT, sep=";", index=False, encoding="utf-8-sig")

    print("\nFINALIZADO")
    print(f"Com identificação: {ARQ_COMPLETO}")
    print(f"Anonimizado:       {ARQ_ANONIMO}")
    print(f"Chave separada:    {ARQ_CHAVE}")
    print("\nResumo:")
    print(resumo_df(df).to_string(index=False))


if __name__ == "__main__":
    main()
