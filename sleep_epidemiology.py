from __future__ import annotations

from pathlib import Path
from datetime import datetime
import hashlib
import os
import math
import re
import unicodedata
import warnings

import numpy as np
import pandas as pd
from scipy import stats
import statsmodels.api as sm
from statsmodels.formula.api import ols, logit
from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore", category=FutureWarning)
warnings.filterwarnings("ignore", category=UserWarning)

# ============================================================================
# CONFIGURAÇÃO — normalmente não é necessário alterar
# ============================================================================
ARQUIVO_ENTRADA = Path(os.environ.get("PSG_INPUT", "private_outputs/extraction/PSG_resultados_completos.xlsx"))
ABA_ENTRADA = "Base_completa"
PASTA_SAIDA = Path(os.environ.get("PSG_EPIDEMIOLOGY_DIR", "private_outputs/epidemiology"))
ARQUIVO_SAIDA = PASTA_SAIDA / "sleep_epidemiology.xlsx"

# As quatro tabelas oficiais da OMS devem ficar na mesma pasta deste script.
PASTA_SCRIPT = Path(__file__).resolve().parent
WHO_GIRLS_0_5 = PASTA_SCRIPT / "bmi_girls_0_5.xlsx"
WHO_BOYS_0_5 = PASTA_SCRIPT / "bmi_boys_0_5.xlsx"
WHO_GIRLS_5_19 = PASTA_SCRIPT / "bmi_girls_5_19.xlsx"
WHO_BOYS_5_19 = PASTA_SCRIPT / "bmi_boys_5_19.xlsx"

SALT_PACIENTE = os.environ.get("PSG_PRIVATE_SALT", "")
ANO_INICIAL_ALVO = 2014

# ============================================================================
# UTILITÁRIOS
# ============================================================================

def normalizar_texto(x) -> str:
    if x is None or pd.isna(x):
        return ""
    s = unicodedata.normalize("NFKD", str(x)).encode("ascii", "ignore").decode("ascii")
    s = re.sub(r"[^A-Za-z0-9 ]+", " ", s.upper())
    return re.sub(r"\s+", " ", s).strip()


def para_data(s: pd.Series) -> pd.Series:
    return pd.to_datetime(s, errors="coerce", dayfirst=True)


def para_numero(s: pd.Series) -> pd.Series:
    return pd.to_numeric(
        s.astype(str).str.replace(",", ".", regex=False).replace({"None": np.nan, "nan": np.nan, "": np.nan}),
        errors="coerce",
    )


def coalesce_series(df: pd.DataFrame, cols: list[str]) -> pd.Series:
    out = pd.Series(pd.NA, index=df.index, dtype="object")
    for c in cols:
        if c in df.columns:
            out = out.fillna(df[c])
    return out


def hash_paciente(nome: str, nascimento: str, fallback: str) -> str:
    chave = f"{normalizar_texto(nome)}|{nascimento or ''}".strip("|")
    if not chave:
        chave = fallback
    return hashlib.sha256(f"{SALT_PACIENTE}|{chave}".encode("utf-8")).hexdigest()[:16].upper()


def idade_calendario_meses(nasc: pd.Timestamp, exame: pd.Timestamp) -> float:
    if pd.isna(nasc) or pd.isna(exame) or exame < nasc:
        return np.nan
    meses = (exame.year - nasc.year) * 12 + exame.month - nasc.month
    if exame.day < nasc.day:
        meses -= 1
    return float(meses)


def wilson_ci(k: int, n: int, alpha: float = 0.05) -> tuple[float, float]:
    if n <= 0:
        return np.nan, np.nan
    z = stats.norm.ppf(1 - alpha / 2)
    p = k / n
    den = 1 + z**2 / n
    centro = (p + z**2 / (2*n)) / den
    margem = z * math.sqrt((p*(1-p)/n) + z**2/(4*n**2)) / den
    return 100*(centro-margem), 100*(centro+margem)


def ci_media(x: pd.Series, alpha: float = 0.05) -> tuple[float, float]:
    x = pd.to_numeric(x, errors="coerce").dropna()
    if len(x) < 2:
        return np.nan, np.nan
    sem = stats.sem(x)
    h = stats.t.ppf(1-alpha/2, len(x)-1)*sem
    return x.mean()-h, x.mean()+h


def descricao_continua(df: pd.DataFrame, colunas: list[str], nome_grupo: str = "Total") -> pd.DataFrame:
    linhas = []
    for c in colunas:
        if c not in df.columns:
            continue
        x = pd.to_numeric(df[c], errors="coerce").dropna()
        lo, hi = ci_media(x)
        linhas.append({
            "grupo": nome_grupo,
            "variavel": c,
            "n": len(x),
            "faltantes": int(df[c].isna().sum()),
            "media": x.mean(),
            "dp": x.std(),
            "ic95_media_inf": lo,
            "ic95_media_sup": hi,
            "mediana": x.median(),
            "p25": x.quantile(.25),
            "p75": x.quantile(.75),
            "min": x.min(),
            "max": x.max(),
        })
    return pd.DataFrame(linhas)


def descricao_categorica(df: pd.DataFrame, coluna: str, denominador_preenchido: bool = True) -> pd.DataFrame:
    if coluna not in df.columns:
        return pd.DataFrame()
    s = df[coluna].astype("object").where(df[coluna].notna(), "Ausente")
    den = s.ne("Ausente").sum() if denominador_preenchido else len(s)
    linhas = []
    for categoria, n in s.value_counts(dropna=False).items():
        if denominador_preenchido and categoria == "Ausente":
            pct = 100*n/len(s) if len(s) else np.nan
            li, ls = wilson_ci(int(n), len(s))
            denom_usado = len(s)
        else:
            pct = 100*n/den if den else np.nan
            li, ls = wilson_ci(int(n), int(den)) if den else (np.nan, np.nan)
            denom_usado = den
        linhas.append({"variavel": coluna, "categoria": categoria, "n": int(n), "denominador": int(denom_usado),
                       "percentual": pct, "ic95_inf": li, "ic95_sup": ls})
    return pd.DataFrame(linhas)


def smd_continuo(x1: pd.Series, x2: pd.Series) -> float:
    a = pd.to_numeric(x1, errors="coerce").dropna()
    b = pd.to_numeric(x2, errors="coerce").dropna()
    if len(a)<2 or len(b)<2:
        return np.nan
    sp = math.sqrt(((len(a)-1)*a.var()+(len(b)-1)*b.var())/(len(a)+len(b)-2))
    return (a.mean()-b.mean())/sp if sp>0 else np.nan


def resumo_por_grupo(df: pd.DataFrame, grupo: str, variaveis: list[str]) -> pd.DataFrame:
    linhas = []
    if grupo not in df.columns:
        return pd.DataFrame()
    for nivel, sub in df.groupby(grupo, dropna=False):
        for var in variaveis:
            if var not in df.columns:
                continue
            x = pd.to_numeric(sub[var], errors="coerce").dropna()
            linhas.append({grupo: nivel, "variavel": var, "n": len(x), "media": x.mean(), "dp": x.std(),
                           "mediana": x.median(), "p25": x.quantile(.25), "p75": x.quantile(.75),
                           "min": x.min(), "max": x.max()})
    return pd.DataFrame(linhas)


def tabela_cruzada(df: pd.DataFrame, linha: str, coluna: str) -> pd.DataFrame:
    if linha not in df.columns or coluna not in df.columns:
        return pd.DataFrame()
    a = df[linha].astype("object").where(df[linha].notna(), "Ausente")
    b = df[coluna].astype("object").where(df[coluna].notna(), "Ausente")
    tab_n = pd.crosstab(a, b, margins=True)
    tab_pct = pd.crosstab(a, b, normalize="index")*100
    tab_pct = tab_pct.add_suffix("_%linha")
    return tab_n.join(tab_pct, how="left").reset_index()


def teste_sexo_continuo(df: pd.DataFrame, variaveis: list[str]) -> pd.DataFrame:
    if "sexo" not in df.columns:
        return pd.DataFrame()
    linhas=[]
    for v in variaveis:
        if v not in df.columns:
            continue
        m = pd.to_numeric(df.loc[df.sexo=="M", v], errors="coerce").dropna()
        f = pd.to_numeric(df.loc[df.sexo=="F", v], errors="coerce").dropna()
        if len(m)>=2 and len(f)>=2:
            _, p_t = stats.ttest_ind(m, f, equal_var=False, nan_policy="omit")
            _, p_mw = stats.mannwhitneyu(m, f, alternative="two-sided")
        else:
            p_t=p_mw=np.nan
        linhas.append({"variavel":v,"n_M":len(m),"media_M":m.mean(),"dp_M":m.std(),"mediana_M":m.median(),
                       "n_F":len(f),"media_F":f.mean(),"dp_F":f.std(),"mediana_F":f.median(),
                       "d_padronizado_M_menos_F":smd_continuo(m,f),"p_welch":p_t,"p_mann_whitney":p_mw})
    return pd.DataFrame(linhas)


def teste_categorico(df: pd.DataFrame, a: str, b: str) -> dict:
    if a not in df.columns or b not in df.columns:
        return {"variavel_1":a,"variavel_2":b,"qui2":np.nan,"gl":np.nan,"p":np.nan,"cramers_v":np.nan}
    tab = pd.crosstab(df[a], df[b])
    if tab.shape[0]<2 or tab.shape[1]<2:
        return {"variavel_1":a,"variavel_2":b,"qui2":np.nan,"gl":np.nan,"p":np.nan,"cramers_v":np.nan}
    chi2,p,gl,_ = stats.chi2_contingency(tab)
    n=tab.to_numpy().sum(); r,c=tab.shape
    v=math.sqrt(chi2/(n*max(1,min(r-1,c-1)))) if n else np.nan
    return {"variavel_1":a,"variavel_2":b,"qui2":chi2,"gl":gl,"p":p,"cramers_v":v}

# ============================================================================
# OMS: BMI-PARA-IDADE
# ============================================================================

def carregar_who(path: Path) -> pd.DataFrame:
    if not path.exists():
        raise FileNotFoundError(f"Tabela OMS não encontrada: {path}")
    df = pd.read_excel(path, sheet_name=0)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def z_lms_extendido(x: float, ref: pd.Series) -> float:
    if pd.isna(x):
        return np.nan
    L,M,S = float(ref["L"]),float(ref["M"]),float(ref["S"])
    if L == 0:
        z = math.log(x/M)/S
    else:
        z = ((x/M)**L - 1)/(L*S)
    # Extensão recomendada para valores além de ±3 DP, usando distâncias adjacentes.
    if z > 3 and "SD3" in ref and "SD2" in ref:
        d = float(ref["SD3"])-float(ref["SD2"])
        if d>0: z = 3 + (x-float(ref["SD3"]))/d
    if z < -3 and "SD3neg" in ref and "SD2neg" in ref:
        d = float(ref["SD2neg"])-float(ref["SD3neg"])
        if d>0: z = -3 + (x-float(ref["SD3neg"]))/d
    return z


def classificar_bmi_who(z: float, idade_meses: float) -> str | None:
    if pd.isna(z) or pd.isna(idade_meses):
        return None
    if idade_meses <= 60:
        if z < -3: return "Magreza acentuada"
        if z < -2: return "Magreza"
        if z <= 1: return "Eutrofia"
        if z <= 2: return "Risco de sobrepeso"
        if z <= 3: return "Sobrepeso"
        return "Obesidade"
    # 5–19 anos
    if z < -3: return "Magreza acentuada"
    if z < -2: return "Magreza"
    if z <= 1: return "Eutrofia"
    if z <= 2: return "Sobrepeso"
    return "Obesidade"


def classificar_bmi_adulto(imc: float) -> str | None:
    if pd.isna(imc): return None
    if imc < 18.5: return "Baixo peso"
    if imc < 25: return "Eutrofia"
    if imc < 30: return "Sobrepeso"
    if imc < 35: return "Obesidade grau I"
    if imc < 40: return "Obesidade grau II"
    return "Obesidade grau III"


def aplicar_imc_who(df: pd.DataFrame) -> pd.DataFrame:
    g05 = carregar_who(WHO_GIRLS_0_5).set_index("Day")
    b05 = carregar_who(WHO_BOYS_0_5).set_index("Day")
    g519 = carregar_who(WHO_GIRLS_5_19).set_index("Month")
    b519 = carregar_who(WHO_BOYS_5_19).set_index("Month")

    zs=[]; classes=[]; referencia=[]; status=[]
    for _,r in df.iterrows():
        bmi=r.get("imc"); sexo=r.get("sexo"); dias=r.get("idade_dias"); meses=r.get("idade_meses_completos")
        z=np.nan; refnome=None; st="não calculável"
        try:
            if pd.notna(bmi) and sexo in ("M","F") and pd.notna(dias) and 0<=dias<=1856:
                tab=b05 if sexo=="M" else g05
                chave=int(round(dias)); chave=min(max(chave,int(tab.index.min())),int(tab.index.max()))
                z=z_lms_extendido(float(bmi),tab.loc[chave]); refnome="OMS 2006 (0–5 anos)"; st="exato por dia"
            elif pd.notna(bmi) and sexo in ("M","F") and pd.notna(meses) and 61<=meses<=228:
                tab=b519 if sexo=="M" else g519
                chave=int(meses); chave=min(max(chave,int(tab.index.min())),int(tab.index.max()))
                z=z_lms_extendido(float(bmi),tab.loc[chave]); refnome="OMS 2007 (5–19 anos)"; st="exato por mês completo"
        except Exception:
            z=np.nan; refnome=None; st="erro na referência"
        zs.append(z); classes.append(classificar_bmi_who(z,meses)); referencia.append(refnome); status.append(st)
    df["imc_z_oms"] = zs
    df["imc_categoria_oms"] = classes
    df["imc_referencia_oms"] = referencia
    df["imc_status_calculo"] = status
    df["imc_categoria_adulto"] = [classificar_bmi_adulto(x) if pd.notna(m) and m>=240 else None
                                    for x,m in zip(df["imc"],df["idade_meses_completos"])]
    df["imc_categoria_integrada"] = df["imc_categoria_oms"].fillna(df["imc_categoria_adulto"])
    return df

# ============================================================================
# PREPARAÇÃO DA BASE
# ============================================================================

def preparar_base() -> tuple[pd.DataFrame,pd.DataFrame,pd.DataFrame]:
    if not ARQUIVO_ENTRADA.exists():
        raise FileNotFoundError(f"Arquivo de entrada não encontrado: {ARQUIVO_ENTRADA}")
    df=pd.read_excel(ARQUIVO_ENTRADA,sheet_name=ABA_ENTRADA)

    # Campos numéricos
    numericas=["idade_anos","peso_kg","altura_m","imc","tib_min","tst_min","waso_min","sleep_efficiency_pct",
              "rem_min","nrem_min","n3_min","ahi_total","ahi_rem","ahi_nrem","rdi_total","rdi_rem","rdi_nrem",
              "central_apnea_index","apneias_centrais_n","apneias_obstrutivas_n","hipopneias_n","eventos_respiratorios_n",
              "duracao_evento_media_s","duracao_evento_max_s","duracao_eventos_total_min","spo2_media","spo2_min",
              "t90_min","t90_pct","odi","arousal_index","plms_index","fc_media"]
    for c in numericas:
        if c in df.columns: df[c]=para_numero(df[c])

    df["data_exame"] = para_data(coalesce_series(df,["data_exame_laudo","data_exame_arquivo"]))
    df["data_nascimento"] = para_data(df["nascimento"]) if "nascimento" in df.columns else pd.NaT
    df["ano_exame"] = df["data_exame"].dt.year
    df["idade_dias"] = (df["data_exame"]-df["data_nascimento"]).dt.days
    df["idade_anos_exata"] = df["idade_dias"]/365.25
    df["idade_meses_completos"] = [idade_calendario_meses(n,e) for n,e in zip(df["data_nascimento"],df["data_exame"])]
    if "idade_anos" in df.columns:
        df["idade_anos_analise"] = df["idade_anos_exata"].fillna(df["idade_anos"])
    else:
        df["idade_anos_analise"] = df["idade_anos_exata"]

    nome = coalesce_series(df,["nome_paciente_laudo","nome_paciente_arquivo"])
    nasc_str = df["data_nascimento"].dt.strftime("%Y-%m-%d").fillna("")
    fallback = df["id_estudo"].astype(str) if "id_estudo" in df.columns else pd.Series(df.index.astype(str),index=df.index)
    df["id_paciente_hash"]=[hash_paciente(n,ns,fb) for n,ns,fb in zip(nome,nasc_str,fallback)]

    # Faixas etárias clínicas e antropométricas
    idade=df["idade_anos_analise"]
    df["grupo_clinico"] = pd.cut(idade,[-np.inf,17.999,59.999,np.inf],labels=["Pediátrico (<18)","Adulto (18–59)","Idoso (≥60)"])
    df["faixa_etaria"] = pd.cut(idade,[-np.inf,4.999,9.999,17.999,39.999,59.999,74.999,np.inf],
                                labels=["0–4","5–9","10–17","18–39","40–59","60–74","≥75"])
    df["faixa_oms_imc"] = pd.cut(df["idade_meses_completos"],[-np.inf,60,228,np.inf],labels=["OMS 0–5","OMS 5–19","Adulto ≥20"])

    # Classificação do IMC com referências OMS oficiais
    df=aplicar_imc_who(df)

    # Classificação da AOS quando necessário
    if "gravidade_ahi" not in df.columns:
        df["gravidade_ahi"]=None
    falt=df["gravidade_ahi"].isna() & df["ahi_total"].notna()
    ped=falt & (idade<18)
    ad=falt & (idade>=18)
    df.loc[ped,"gravidade_ahi"] = pd.cut(df.loc[ped,"ahi_total"],[-np.inf,0.999,4.999,9.999,np.inf],labels=["normal","leve","moderada","grave"]).astype(str)
    df.loc[ad,"gravidade_ahi"] = pd.cut(df.loc[ad,"ahi_total"],[-np.inf,4.999,14.999,29.999,np.inf],labels=["normal","leve","moderada","grave"]).astype(str)

    # Bases principais
    base_psg=df[df.get("tipo_exame","").eq("PSG_basal")].copy() if "tipo_exame" in df.columns else df.copy()
    base_psg=base_psg[(base_psg["ano_exame"].isna()) | (base_psg["ano_exame"]>=ANO_INICIAL_ALVO)]
    base_pacientes=base_psg.sort_values("data_exame").drop_duplicates("id_paciente_hash",keep="first").copy()
    base_repetidos=base_psg.sort_values(["id_paciente_hash","data_exame"]).copy()
    return df,base_psg,base_pacientes

# ============================================================================
# ANÁLISES
# ============================================================================

def analises(df_total: pd.DataFrame, exames: pd.DataFrame, pacientes: pd.DataFrame) -> dict[str,pd.DataFrame]:
    out={}
    # Fluxo
    tipo=df_total["tipo_exame"].value_counts(dropna=False) if "tipo_exame" in df_total.columns else pd.Series(dtype=int)
    fluxo=[{"indicador":"Relatórios totais","valor":len(df_total)},
           {"indicador":"PSG basais desde 2014","valor":len(exames)},
           {"indicador":"Pacientes únicos em PSG basal","valor":pacientes["id_paciente_hash"].nunique()},
           {"indicador":"Pacientes com >1 PSG basal","valor":int((exames.groupby("id_paciente_hash").size()>1).sum())},
           {"indicador":"Primeiro ano disponível","valor":int(exames.ano_exame.min()) if exames.ano_exame.notna().any() else None},
           {"indicador":"Último ano disponível","valor":int(exames.ano_exame.max()) if exames.ano_exame.notna().any() else None}]
    fluxo += [{"indicador":f"Tipo de exame: {k}","valor":int(v)} for k,v in tipo.items()]
    out["Fluxo_amostra"]=pd.DataFrame(fluxo)

    # Resumo executivo (paciente = primeiro exame)
    resumo=[]
    def add(ind,val,un=""):
        resumo.append({"indicador":ind,"valor":val,"unidade":un})
    add("Pacientes únicos",len(pacientes),"n")
    add("Exames PSG basais",len(exames),"n")
    add("Idade média",pacientes.idade_anos_analise.mean(),"anos")
    add("Idade mediana",pacientes.idade_anos_analise.median(),"anos")
    add("Sexo feminino",(pacientes.sexo=="F").sum(),"n")
    add("Sexo feminino",100*(pacientes.sexo=="F").sum()/pacientes.sexo.notna().sum() if pacientes.sexo.notna().sum() else np.nan,"%")
    add("IMC mediano",pacientes.imc.median(),"kg/m²")
    add("Sobrepeso/obesidade pelo critério apropriado",pacientes.imc_categoria_integrada.isin(["Sobrepeso","Obesidade","Obesidade grau I","Obesidade grau II","Obesidade grau III","Risco de sobrepeso"]).sum(),"n")
    add("IAH mediano",pacientes.ahi_total.median(),"eventos/h")
    add("AOS moderada/grave",pacientes.gravidade_ahi.astype(str).str.lower().isin(["moderada","grave"]).sum(),"n")
    out["Resumo_executivo"]=pd.DataFrame(resumo)

    cont=["idade_anos_analise","peso_kg","altura_m","imc","imc_z_oms","tst_min","sleep_efficiency_pct","waso_min","rem_min","n3_min",
          "ahi_total","ahi_rem","ahi_nrem","rdi_total","central_apnea_index","duracao_evento_media_s","duracao_evento_max_s",
          "spo2_media","spo2_min","t90_min","t90_pct","odi","arousal_index","plms_index","fc_media"]
    out["Demografia_pacientes"]=descricao_continua(pacientes,["idade_anos_analise","peso_kg","altura_m","imc","imc_z_oms"])
    out["PSG_descritiva"]=descricao_continua(exames,cont)

    cats=["sexo","grupo_clinico","faixa_etaria","imc_categoria_integrada","gravidade_ahi","rem_predominante","tipo_exame"]
    catframes=[]
    for c in cats:
        if c in pacientes.columns:
            catframes.append(descricao_categorica(pacientes,c))
    out["Categorias_pacientes"]=pd.concat(catframes,ignore_index=True) if catframes else pd.DataFrame()

    # IMC
    adultos=pacientes[pacientes.idade_meses_completos>=240]
    ped=pacientes[pacientes.idade_meses_completos<=228]
    out["IMC_adultos"]=descricao_categorica(adultos,"imc_categoria_adulto")
    out["IMC_pediatrico_OMS"]=descricao_categorica(ped,"imc_categoria_oms")
    out["IMC_ped_por_sexo"]=tabela_cruzada(ped,"sexo","imc_categoria_oms")
    out["IMC_adulto_por_sexo"]=tabela_cruzada(adultos,"sexo","imc_categoria_adulto")

    # Sexo e idade
    out["Sexo_idade_resumo"]=resumo_por_grupo(pacientes,"sexo",["idade_anos_analise","imc","imc_z_oms","ahi_total","spo2_min","t90_min"])
    out["Testes_sexo_continuos"]=teste_sexo_continuo(pacientes,["idade_anos_analise","imc","imc_z_oms","ahi_total","spo2_min","t90_min","arousal_index","sleep_efficiency_pct"])

    # Tabelas cruzadas de AOS
    out["AOS_por_sexo"]=tabela_cruzada(pacientes,"sexo","gravidade_ahi")
    out["AOS_por_idade"]=tabela_cruzada(pacientes,"faixa_etaria","gravidade_ahi")
    out["AOS_por_IMC"]=tabela_cruzada(pacientes,"imc_categoria_integrada","gravidade_ahi")

    # Volume e tendências por ano
    vol=exames.groupby("ano_exame",dropna=False).agg(exames=("id_estudo","size"),pacientes=("id_paciente_hash","nunique"),
                                                     pct_feminino=("sexo",lambda s:100*(s=="F").sum()/s.notna().sum() if s.notna().sum() else np.nan),
                                                     idade_mediana=("idade_anos_analise","median"),imc_mediano=("imc","median"),
                                                     ahi_mediano=("ahi_total","median"),spo2_min_mediana=("spo2_min","median")).reset_index()
    out["Volume_anual"]=vol
    tend=[]
    for v in ["idade_anos_analise","imc","ahi_total","spo2_min","t90_min","sleep_efficiency_pct"]:
        d=exames[["ano_exame",v]].dropna() if v in exames.columns else pd.DataFrame()
        if len(d)>=5 and d.ano_exame.nunique()>=3:
            rho,p=stats.spearmanr(d.ano_exame,d[v])
            lr=stats.linregress(d.ano_exame,d[v])
            tend.append({"variavel":v,"n":len(d),"rho_spearman":rho,"p_spearman":p,"slope_por_ano":lr.slope,
                         "ic95_slope_inf":lr.slope-1.96*lr.stderr,"ic95_slope_sup":lr.slope+1.96*lr.stderr,"p_slope":lr.pvalue})
    out["Tendencias_temporais"]=pd.DataFrame(tend)

    # Correlações Spearman
    corvars=[v for v in ["idade_anos_analise","imc","imc_z_oms","ahi_total","ahi_rem","ahi_nrem","spo2_min","t90_min","odi",
                         "arousal_index","sleep_efficiency_pct","duracao_evento_max_s","fc_media"] if v in exames.columns]
    corr=exames[corvars].corr(method="spearman")
    out["Correlacoes_spearman"]=corr.reset_index().rename(columns={"index":"variavel"})

    # Qui-quadrado principais
    testes=[teste_categorico(pacientes,"sexo","gravidade_ahi"),teste_categorico(pacientes,"faixa_etaria","gravidade_ahi"),
            teste_categorico(pacientes,"imc_categoria_integrada","gravidade_ahi"),teste_categorico(pacientes,"sexo","imc_categoria_integrada")]
    out["Testes_categoricos"]=pd.DataFrame(testes)

    # Modelos observacionais adultos e pediátricos
    modelos=[]
    def modelo_logistico(sub,nome):
        cols=["gravidade_ahi","idade_anos_analise","sexo","imc"]
        if any(c not in sub.columns for c in cols): return
        d=sub[cols].dropna().copy(); d["severa"] = d.gravidade_ahi.astype(str).str.lower().isin(["moderada","grave"]).astype(int)
        d["sexo_M"]=(d.sexo=="M").astype(int)
        if len(d)<100 or d.severa.nunique()<2:return
        X=sm.add_constant(d[["idade_anos_analise","sexo_M","imc"]]); y=d.severa
        m=sm.Logit(y,X).fit(disp=False)
        for var in m.params.index:
            modelos.append({"modelo":nome,"desfecho":"AOS moderada/grave","preditor":var,"OR":math.exp(m.params[var]),
                            "IC95_inf":math.exp(m.conf_int().loc[var,0]),"IC95_sup":math.exp(m.conf_int().loc[var,1]),"p":m.pvalues[var],"n":len(d)})
    modelo_logistico(pacientes[pacientes.idade_anos_analise>=18],"Adultos")
    # Pediátrico usa z-score OMS em vez de IMC absoluto
    pedm=pacientes[pacientes.idade_anos_analise<18].copy()
    if all(c in pedm.columns for c in ["gravidade_ahi","idade_anos_analise","sexo","imc_z_oms"]):
        d=pedm[["gravidade_ahi","idade_anos_analise","sexo","imc_z_oms"]].dropna().copy(); d["severa"]=d.gravidade_ahi.astype(str).str.lower().isin(["moderada","grave"]).astype(int); d["sexo_M"]=(d.sexo=="M").astype(int)
        if len(d)>=80 and d.severa.nunique()>1:
            X=sm.add_constant(d[["idade_anos_analise","sexo_M","imc_z_oms"]]); m=sm.Logit(d.severa,X).fit(disp=False)
            for var in m.params.index:
                modelos.append({"modelo":"Pediátricos","desfecho":"AOS moderada/grave","preditor":var,"OR":math.exp(m.params[var]),
                                "IC95_inf":math.exp(m.conf_int().loc[var,0]),"IC95_sup":math.exp(m.conf_int().loc[var,1]),"p":m.pvalues[var],"n":len(d)})
    out["Modelos_logisticos"]=pd.DataFrame(modelos)

    # Repetidos / longitudinal simples
    rep=exames.groupby("id_paciente_hash").filter(lambda x:len(x)>1).sort_values(["id_paciente_hash","data_exame"])
    diffs=[]
    for pid,g in rep.groupby("id_paciente_hash"):
        g=g.sort_values("data_exame"); a=g.iloc[0]; b=g.iloc[-1]
        linha={"id_paciente_hash":pid,"n_exames":len(g),"intervalo_anos":(b.data_exame-a.data_exame).days/365.25 if pd.notna(a.data_exame) and pd.notna(b.data_exame) else np.nan}
        for v in ["idade_anos_analise","imc","ahi_total","spo2_min","t90_min","sleep_efficiency_pct"]:
            if v in g.columns: linha[f"delta_{v}"] = b.get(v)-a.get(v) if pd.notna(a.get(v)) and pd.notna(b.get(v)) else np.nan
        diffs.append(linha)
    out["Longitudinal_repetidos"]=pd.DataFrame(diffs)
    out["Longitudinal_resumo"]=descricao_continua(pd.DataFrame(diffs),[c for c in pd.DataFrame(diffs).columns if c.startswith("delta_")]+["intervalo_anos"]) if diffs else pd.DataFrame()

    # Qualidade e faltantes
    falt=pd.DataFrame({"variavel":exames.columns,"n_faltante":[exames[c].isna().sum() for c in exames.columns],
                       "pct_faltante":[100*exames[c].isna().mean() for c in exames.columns],"n_preenchido":[exames[c].notna().sum() for c in exames.columns]}).sort_values("pct_faltante",ascending=False)
    out["Qualidade_faltantes"]=falt

    # Base anonimizada para auditoria / tabelas editáveis
    manter=["id_estudo","id_paciente_hash","ano_exame","idade_anos_analise","idade_meses_completos","grupo_clinico","faixa_etaria","sexo","peso_kg","altura_m","imc","imc_z_oms","imc_categoria_oms","imc_categoria_adulto","imc_categoria_integrada",
            "tipo_exame","tib_min","tst_min","waso_min","sleep_efficiency_pct","rem_min","nrem_min","n3_min","ahi_total","ahi_rem","ahi_nrem","gravidade_ahi","rdi_total","central_apnea_index","duracao_evento_media_s","duracao_evento_max_s","spo2_media","spo2_min","t90_min","t90_pct","odi","arousal_index","plms_index","fc_media","rem_predominante","artefato_oximetria","formato_laudo"]
    out["Base_analitica_anonima"]=exames[[c for c in manter if c in exames.columns]].copy()

    # Métodos e fontes
    fontes=[
        ["População","Retrato por pacientes únicos baseado no primeiro PSG basal; tendências usam todos os PSG basais."],
        ["Período","Exames com ano ≥2014; datas ausentes são mantidas apenas nas tabelas gerais."],
        ["IMC 0–5 anos","OMS 2006, BMI-for-age, idade exata em dias e tabelas específicas por sexo."],
        ["IMC 5–19 anos","OMS 2007, BMI-for-age, idade em meses completos e tabelas específicas por sexo."],
        ["IMC adulto","Aplicado a partir de 20 anos: <18,5; 18,5–24,9; 25–29,9; 30–34,9; 35–39,9; ≥40 kg/m²."],
        ["Fonte OMS 0–5","https://www.who.int/toolkits/child-growth-standards/standards/body-mass-index-for-age-bmi-for-age"],
        ["Fonte OMS 5–19","https://www.who.int/tools/growth-reference-data-for-5to19-years/indicators/bmi-for-age"],
        ["Observação","O estudo descreve uma população encaminhada a um laboratório terciário; não estima prevalência populacional."],
    ]
    out["Metodos_fontes"]=pd.DataFrame(fontes,columns=["item","descricao"])
    return out

# ============================================================================
# EXCEL EDITÁVEL E FORMATAÇÃO
# ============================================================================

def escrever_excel(tabelas: dict[str,pd.DataFrame]):
    PASTA_SAIDA.mkdir(parents=True,exist_ok=True)
    with pd.ExcelWriter(ARQUIVO_SAIDA,engine="openpyxl") as writer:
        for nome,tab in tabelas.items():
            nome=nome[:31]
            tab.to_excel(writer,sheet_name=nome,index=False)
    wb=load_workbook(ARQUIVO_SAIDA)
    azul="1F4E78"; azul2="D9EAF7"; cinza="E7E6E6"; branco="FFFFFF"; borda=Side(style="thin",color="D9E1F2")
    for ws in wb.worksheets:
        ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
        for cell in ws[1]:
            cell.fill=PatternFill("solid",fgColor=azul); cell.font=Font(color=branco,bold=True); cell.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.border=Border(bottom=borda); cell.alignment=Alignment(vertical="top",wrap_text=False)
                if isinstance(cell.value,float): cell.number_format="0.000"
        for col in range(1,ws.max_column+1):
            letra=get_column_letter(col); vals=[str(ws.cell(r,col).value or "") for r in range(1,min(ws.max_row,200)+1)]
            largura=min(max(10,max(len(v) for v in vals)+2),38); ws.column_dimensions[letra].width=largura
        if ws.max_row>2 and ws.max_column>1:
            ws.conditional_formatting.add(f"B2:{get_column_letter(ws.max_column)}{ws.max_row}",ColorScaleRule(start_type="min",start_color="F8696B",mid_type="percentile",mid_value=50,mid_color="FFEB84",end_type="max",end_color="63BE7B"))

    # Charts in Resumo_executivo/Volume_anual when available
    if "Volume_anual" in wb.sheetnames:
        ws=wb["Volume_anual"]
        if ws.max_row>=3:
            c=LineChart(); c.title="Volume de PSG basal por ano"; c.y_axis.title="Exames"; c.x_axis.title="Ano"
            c.add_data(Reference(ws,min_col=2,min_row=1,max_row=ws.max_row),titles_from_data=True)
            c.set_categories(Reference(ws,min_col=1,min_row=2,max_row=ws.max_row)); c.height=8; c.width=16; ws.add_chart(c,"J2")
    if "Categorias_pacientes" in wb.sheetnames:
        ws=wb["Categorias_pacientes"]
        # Chart de sexo: localizar bloco sexo
        rows=[r for r in range(2,ws.max_row+1) if ws.cell(r,1).value=="sexo" and ws.cell(r,2).value not in ("Ausente",None)]
        if rows:
            c=BarChart(); c.title="Distribuição por sexo"; c.y_axis.title="Pacientes"; c.add_data(Reference(ws,min_col=3,min_row=rows[0]-1,max_row=rows[-1]),titles_from_data=True); c.set_categories(Reference(ws,min_col=2,min_row=rows[0],max_row=rows[-1])); c.height=7; c.width=12; ws.add_chart(c,"J2")
    wb.save(ARQUIVO_SAIDA)


def main():
    if not SALT_PACIENTE:
        raise RuntimeError("Set PSG_PRIVATE_SALT in your local environment.")
    print("Lendo e preparando a base...")
    total,exames,pacientes=preparar_base()
    print(f"Relatórios: {len(total)} | PSG basais desde 2014: {len(exames)} | pacientes únicos: {len(pacientes)}")
    print("Executando análises...")
    tabelas=analises(total,exames,pacientes)
    escrever_excel(tabelas)
    print("\nFINALIZADO")
    print(f"Excel editável: {ARQUIVO_SAIDA}")
    print("Keep all individual-level outputs private.")

if __name__=="__main__":
    main()
