from __future__ import annotations

from pathlib import Path
import hashlib
import os
import re
import unicodedata
import warnings

import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from scipy import stats
from sklearn.base import clone
from sklearn.calibration import calibration_curve
from sklearn.compose import ColumnTransformer
from sklearn.impute import SimpleImputer
from sklearn.linear_model import LinearRegression, LogisticRegression, Ridge
from sklearn.metrics import (
    average_precision_score,
    brier_score_loss,
    confusion_matrix,
    mean_absolute_error,
    r2_score,
    roc_auc_score,
    roc_curve,
)
from sklearn.model_selection import GroupKFold, GroupShuffleSplit, KFold, cross_val_predict
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import OneHotEncoder, SplineTransformer, StandardScaler
import statsmodels.api as sm
from statsmodels.nonparametric.smoothers_lowess import lowess
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore", category=FutureWarning)
warnings.filterwarnings("ignore", category=UserWarning)

# ============================================================
# CONFIGURAÇÃO — normalmente não é preciso alterar
# ============================================================
ARQUIVO_ENTRADA = Path(os.environ.get("PSG_INPUT", "private_outputs/extraction/PSG_resultados_completos.xlsx"))
PASTA_SAIDA = Path(os.environ.get("PSG_ANALYSIS_DIR", "private_outputs/analysis"))
ABA_ENTRADA = "Base_completa"
SALT_PACIENTE = os.environ.get("PSG_PRIVATE_SALT", "")

# Análise principal: adultos, PSG basal, elegíveis e sem menção a artefato de oximetria.
APENAS_ADULTOS = True
EXCLUIR_ARTEFATO_OXIMETRIA = True
QUANTIL_HIPOXEMIA_DESPROPORCIONAL = 0.80
PROPORCAO_TESTE = 0.25
SEMENTE = 20260704

ARQUIVO_EXCEL = PASTA_SAIDA / "PSG_analise_estatistica.xlsx"
ARQUIVO_RESUMO = PASTA_SAIDA / "PSG_resumo_para_interpretacao.txt"
PASTA_FIGURAS = PASTA_SAIDA / "figuras"

# ============================================================
# FUNÇÕES AUXILIARES
# ============================================================

def normalizar_nome(valor) -> str:
    if valor is None or pd.isna(valor):
        return ""
    texto = unicodedata.normalize("NFKD", str(valor)).encode("ascii", "ignore").decode("ascii")
    texto = re.sub(r"[^A-Za-z0-9 ]+", " ", texto.upper())
    return re.sub(r"\s+", " ", texto).strip()


def hash_paciente(nome: str, fallback: str) -> str:
    base = nome if nome else fallback
    return hashlib.sha256(f"{SALT_PACIENTE}|{base}".encode("utf-8")).hexdigest()[:16].upper()


def para_numero(serie: pd.Series) -> pd.Series:
    return pd.to_numeric(
        serie.astype(str).str.replace(",", ".", regex=False).replace({"None": np.nan, "nan": np.nan}),
        errors="coerce",
    )


def resumo_continuo(df: pd.DataFrame, colunas: list[str]) -> pd.DataFrame:
    linhas = []
    for c in colunas:
        if c not in df.columns:
            continue
        x = pd.to_numeric(df[c], errors="coerce")
        linhas.append({
            "variavel": c,
            "n": int(x.notna().sum()),
            "faltantes": int(x.isna().sum()),
            "media": x.mean(),
            "dp": x.std(),
            "mediana": x.median(),
            "p25": x.quantile(0.25),
            "p75": x.quantile(0.75),
            "min": x.min(),
            "max": x.max(),
        })
    return pd.DataFrame(linhas)


def resumo_por_grupo(df: pd.DataFrame, grupo: str, colunas: list[str]) -> pd.DataFrame:
    linhas = []
    if grupo not in df.columns:
        return pd.DataFrame()
    for nivel, sub in df.groupby(grupo, dropna=False):
        for c in colunas:
            if c not in sub.columns:
                continue
            x = pd.to_numeric(sub[c], errors="coerce")
            linhas.append({
                grupo: nivel,
                "variavel": c,
                "n": int(x.notna().sum()),
                "mediana": x.median(),
                "p25": x.quantile(0.25),
                "p75": x.quantile(0.75),
                "media": x.mean(),
                "dp": x.std(),
            })
    return pd.DataFrame(linhas)


def tabela_faltantes(df: pd.DataFrame) -> pd.DataFrame:
    return pd.DataFrame({
        "variavel": df.columns,
        "n_faltante": [int(df[c].isna().sum()) for c in df.columns],
        "pct_faltante": [100 * df[c].isna().mean() for c in df.columns],
        "n_preenchido": [int(df[c].notna().sum()) for c in df.columns],
    }).sort_values(["pct_faltante", "variavel"], ascending=[False, True])


def flag_intervalos(df: pd.DataFrame) -> pd.DataFrame:
    regras = {
        "idade_anos": (0, 115),
        "imc": (8, 80),
        "tst_min": (20, 900),
        "sleep_efficiency_pct": (0, 100),
        "ahi_total": (0, 250),
        "ahi_rem": (0, 300),
        "ahi_nrem": (0, 300),
        "spo2_min": (30, 100),
        "spo2_media": (50, 100),
        "t90_min": (0, 900),
        "t90_pct": (0, 100),
        "odi": (0, 300),
        "arousal_index": (0, 250),
        "plms_index": (0, 300),
        "fc_media": (20, 220),
        "duracao_evento_media_s": (0, 300),
        "duracao_evento_max_s": (0, 600),
    }
    linhas = []
    for c, (lo, hi) in regras.items():
        if c not in df.columns:
            continue
        x = pd.to_numeric(df[c], errors="coerce")
        mask = x.notna() & ((x < lo) | (x > hi))
        for idx in df.index[mask]:
            linhas.append({
                "linha_original": int(idx) + 2,
                "id_estudo": df.at[idx, "id_estudo"] if "id_estudo" in df.columns else None,
                "variavel": c,
                "valor": x.at[idx],
                "intervalo_esperado": f"{lo} a {hi}",
            })
    return pd.DataFrame(linhas)


def cv_previsoes_spline(x: pd.Series, y: pd.Series, grupos: pd.Series | None, y_log=False):
    valid = x.notna() & y.notna()
    xv = np.log1p(x.loc[valid].astype(float)).to_numpy().reshape(-1, 1)
    y_original = y.loc[valid].astype(float).to_numpy()
    y_modelo = np.log1p(y_original) if y_log else y_original

    modelo = Pipeline([
        ("spline", SplineTransformer(n_knots=5, degree=3, include_bias=False)),
        ("ridge", Ridge(alpha=1.0)),
    ])

    grupos_validos = None
    if grupos is not None:
        grupos_validos = grupos.loc[valid].astype(str).to_numpy()
        n_grupos = len(np.unique(grupos_validos))
    else:
        n_grupos = 0

    if n_grupos >= 5:
        cv = GroupKFold(n_splits=min(10, n_grupos))
        pred = cross_val_predict(modelo, xv, y_modelo, cv=cv, groups=grupos_validos)
    else:
        cv = KFold(n_splits=min(10, max(3, len(y_modelo) // 50)), shuffle=True, random_state=SEMENTE)
        pred = cross_val_predict(modelo, xv, y_modelo, cv=cv)

    out = pd.Series(np.nan, index=x.index, dtype=float)
    out.loc[valid] = pred
    return out, valid, y_modelo, pred


def zpadrao(s: pd.Series) -> pd.Series:
    x = pd.to_numeric(s, errors="coerce")
    dp = x.std()
    if pd.isna(dp) or dp == 0:
        return pd.Series(np.nan, index=s.index)
    return (x - x.mean()) / dp


def dividir_treino_teste(df: pd.DataFrame):
    ids = df["id_paciente"].astype(str)
    datas = pd.to_datetime(df.get("data_exame"), errors="coerce", dayfirst=True)

    if datas.notna().mean() >= 0.70:
        temp = pd.DataFrame({"id": ids, "data": datas}).dropna()
        data_paciente = temp.groupby("id")["data"].min().sort_values()
        corte_pos = max(1, int(len(data_paciente) * (1 - PROPORCAO_TESTE)))
        treino_ids = set(data_paciente.iloc[:corte_pos].index)
        teste_ids = set(data_paciente.iloc[corte_pos:].index)
        sem_data = set(ids.unique()) - treino_ids - teste_ids
        treino_ids |= sem_data
        treino = ids.isin(treino_ids)
        teste = ids.isin(teste_ids)
        metodo = "divisao temporal por paciente"
    else:
        gss = GroupShuffleSplit(n_splits=1, test_size=PROPORCAO_TESTE, random_state=SEMENTE)
        idx_treino, idx_teste = next(gss.split(df, groups=ids))
        treino = pd.Series(False, index=df.index)
        teste = pd.Series(False, index=df.index)
        treino.iloc[idx_treino] = True
        teste.iloc[idx_teste] = True
        metodo = "divisao aleatoria por paciente"
    return treino, teste, metodo


def metricas_binarias(y, prob, limiar):
    pred = (prob >= limiar).astype(int)
    tn, fp, fn, tp = confusion_matrix(y, pred, labels=[0, 1]).ravel()
    sens = tp / (tp + fn) if tp + fn else np.nan
    esp = tn / (tn + fp) if tn + fp else np.nan
    vpp = tp / (tp + fp) if tp + fp else np.nan
    vpn = tn / (tn + fn) if tn + fn else np.nan
    return {
        "roc_auc": roc_auc_score(y, prob),
        "pr_auc": average_precision_score(y, prob),
        "brier": brier_score_loss(y, prob),
        "limiar": limiar,
        "sensibilidade": sens,
        "especificidade": esp,
        "vpp": vpp,
        "vpn": vpn,
        "n_teste": len(y),
        "eventos_teste": int(np.sum(y)),
    }


def limiar_youden(y, prob):
    fpr, tpr, limiares = roc_curve(y, prob)
    j = tpr - fpr
    return float(limiares[np.nanargmax(j)])


def calibracao_logistica(y, prob):
    p = np.clip(prob, 1e-6, 1 - 1e-6)
    logit = np.log(p / (1 - p))
    X = sm.add_constant(logit)
    try:
        mod = sm.Logit(y, X).fit(disp=False)
        return float(mod.params[0]), float(mod.params[1])
    except Exception:
        return np.nan, np.nan


def ajustar_modelo_logistico(df, desfecho, numericas, categoricas, treino, teste, nome_modelo):
    numericas = [c for c in numericas if c in df.columns and df.loc[treino, c].notna().sum() >= 30]
    categoricas = [c for c in categoricas if c in df.columns and df.loc[treino, c].notna().sum() >= 30]
    features = numericas + categoricas
    if not features:
        raise ValueError(f"Nenhuma variável disponível para {nome_modelo}")

    pre = ColumnTransformer([
        ("num", Pipeline([
            ("imp", SimpleImputer(strategy="median")),
            ("std", StandardScaler()),
        ]), numericas),
        ("cat", Pipeline([
            ("imp", SimpleImputer(strategy="most_frequent")),
            ("onehot", OneHotEncoder(handle_unknown="ignore", drop="if_binary")),
        ]), categoricas),
    ], remainder="drop")

    modelo = Pipeline([
        ("pre", pre),
        ("logit", LogisticRegression(max_iter=4000, C=1.0)),
    ])

    X_train = df.loc[treino, features]
    y_train = df.loc[treino, desfecho].astype(int)
    X_test = df.loc[teste, features]
    y_test = df.loc[teste, desfecho].astype(int)

    modelo.fit(X_train, y_train)
    prob_train = modelo.predict_proba(X_train)[:, 1]
    prob_test = modelo.predict_proba(X_test)[:, 1]
    limiar = limiar_youden(y_train, prob_train)
    met = metricas_binarias(y_test.to_numpy(), prob_test, limiar)
    cal_int, cal_slope = calibracao_logistica(y_test.to_numpy(), prob_test)
    met.update({
        "modelo": nome_modelo,
        "metodo_split": "",
        "calibracao_intercepto": cal_int,
        "calibracao_inclinacao": cal_slope,
        "n_treino": len(y_train),
        "eventos_treino": int(y_train.sum()),
    })

    pre_fitted = modelo.named_steps["pre"]
    nomes = pre_fitted.get_feature_names_out()
    betas = modelo.named_steps["logit"].coef_[0]
    coef = pd.DataFrame({
        "modelo": nome_modelo,
        "variavel_transformada": nomes,
        "beta": betas,
        "odds_ratio": np.exp(betas),
    }).sort_values("odds_ratio", ascending=False)

    predicoes = pd.DataFrame({
        "indice": y_test.index,
        "y": y_test.to_numpy(),
        f"prob_{nome_modelo}": prob_test,
    }).set_index("indice")
    return modelo, met, coef, predicoes


def formatar_excel(caminho: Path):
    wb = load_workbook(caminho)
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for c in ws[1]:
            c.fill = PatternFill("solid", fgColor="1F4E78")
            c.font = Font(color="FFFFFF", bold=True)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for i, col in enumerate(ws.iter_cols(1, ws.max_column), start=1):
            max_len = 0
            for cell in list(col)[:400]:
                max_len = max(max_len, len("" if cell.value is None else str(cell.value)))
            ws.column_dimensions[get_column_letter(i)].width = min(max(max_len + 2, 10), 34)
    wb.save(caminho)


# ============================================================
# ANÁLISE
# ============================================================
def main():
    if not SALT_PACIENTE:
        raise RuntimeError("Set PSG_PRIVATE_SALT in your local environment.")
    if not ARQUIVO_ENTRADA.exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {ARQUIVO_ENTRADA}")

    PASTA_SAIDA.mkdir(parents=True, exist_ok=True)
    PASTA_FIGURAS.mkdir(parents=True, exist_ok=True)

    df = pd.read_excel(ARQUIVO_ENTRADA, sheet_name=ABA_ENTRADA)
    n_bruto = len(df)

    # Identificador consistente por paciente, mantido apenas localmente.
    nome_laudo = df["nome_paciente_laudo"] if "nome_paciente_laudo" in df.columns else pd.Series(np.nan, index=df.index)
    nome_arq = df["nome_paciente_arquivo"] if "nome_paciente_arquivo" in df.columns else pd.Series(np.nan, index=df.index)
    nome_norm = nome_laudo.fillna(nome_arq).map(normalizar_nome)
    fallback = df["id_estudo"].astype(str) if "id_estudo" in df.columns else df.index.astype(str)
    df["id_paciente"] = [hash_paciente(nm, fb) for nm, fb in zip(nome_norm, fallback)]

    # Data do exame para validação temporal.
    if "data_exame_laudo" in df.columns:
        data = df["data_exame_laudo"].fillna(df.get("data_exame_arquivo", pd.Series(pd.NaT, index=df.index)))
    else:
        data = df.get("data_exame_arquivo", pd.Series(np.nan, index=df.index))
    df["data_exame"] = pd.to_datetime(data, errors="coerce", dayfirst=True)
    df["ano_exame"] = df["data_exame"].dt.year

    numericas = [
        "idade_anos", "peso_kg", "altura_m", "imc", "tib_min", "tst_min", "waso_min",
        "sleep_efficiency_pct", "rem_min", "nrem_min", "n3_min", "ahi_total", "ahi_rem",
        "ahi_nrem", "rdi_total", "rdi_rem", "rdi_nrem", "central_apnea_index",
        "apneias_centrais_n", "apneias_obstrutivas_n", "hipopneias_n", "eventos_respiratorios_n",
        "duracao_evento_media_s", "duracao_evento_max_s", "duracao_eventos_total_min",
        "spo2_media", "spo2_min", "t90_min", "t90_pct", "odi", "arousal_index",
        "plms_index", "fc_media", "razao_rem_nrem",
    ]
    for c in numericas:
        if c in df.columns:
            df[c] = para_numero(df[c])

    # Auditoria antes dos filtros.
    faltantes_bruto = tabela_faltantes(df)
    valores_suspeitos = flag_intervalos(df)
    duplicados = df.groupby("id_paciente").size().rename("n_exames").reset_index()
    duplicados = duplicados[duplicados["n_exames"] > 1].sort_values("n_exames", ascending=False)

    filtro = df["ahi_total"].between(0, 250) & df["spo2_min"].between(30, 100)
    if "t90_min" in df.columns:
        df.loc[~df["t90_min"].between(0, 900), "t90_min"] = np.nan
    if "tipo_exame" in df.columns:
        filtro &= df["tipo_exame"].eq("PSG_basal")
    if "elegivel_modelo_psg" in df.columns:
        filtro &= df["elegivel_modelo_psg"].astype(str).str.lower().eq("sim")
    if APENAS_ADULTOS and "grupo_etario" in df.columns:
        filtro &= df["grupo_etario"].astype(str).str.lower().eq("adulto")
    elif APENAS_ADULTOS and "idade_anos" in df.columns:
        filtro &= df["idade_anos"].ge(18)
    if EXCLUIR_ARTEFATO_OXIMETRIA and "artefato_oximetria" in df.columns:
        filtro &= ~df["artefato_oximetria"].astype(str).str.lower().eq("sim")

    analise = df.loc[filtro].copy()
    if len(analise) < 100:
        raise RuntimeError(f"Apenas {len(analise)} exames após os filtros. Revise as colunas e critérios.")

    # Recalcula gravidade adulta para consistência.
    analise["gravidade_ahi_analise"] = pd.cut(
        analise["ahi_total"], bins=[-np.inf, 5, 15, 30, np.inf],
        labels=["normal", "leve", "moderada", "grave"], right=False,
    )

    # Descritiva.
    cont_principais = [
        "idade_anos", "imc", "tst_min", "sleep_efficiency_pct", "rem_min", "n3_min",
        "ahi_total", "ahi_rem", "ahi_nrem", "rdi_total", "duracao_evento_media_s",
        "duracao_evento_max_s", "spo2_media", "spo2_min", "t90_min", "t90_pct", "odi",
        "arousal_index", "plms_index", "fc_media",
    ]
    descritiva = resumo_continuo(analise, cont_principais)
    por_gravidade = resumo_por_grupo(analise, "gravidade_ahi_analise", cont_principais)
    categorias = []
    for c in ["sexo", "gravidade_ahi_analise", "rem_predominante", "formato_laudo", "ano_exame"]:
        if c in analise.columns:
            tab = analise[c].value_counts(dropna=False).rename_axis("categoria").reset_index(name="n")
            tab["pct"] = 100 * tab["n"] / len(analise)
            tab.insert(0, "variavel", c)
            categorias.append(tab)
    categorias = pd.concat(categorias, ignore_index=True) if categorias else pd.DataFrame()

    # AI-assisted revision: define the outcome using training data only.
    # Training residuals are out-of-fold; test residuals use a model fit on training.
    treino, teste, metodo_split = dividir_treino_teste(analise)
    assert not set(analise.loc[treino, "id_paciente"]) & set(analise.loc[teste, "id_paciente"])

    def residual_component(column, log_target=False, reverse=False):
        valid_train = treino & analise[column].notna()
        valid_test = teste & analise[column].notna()
        training = analise.loc[valid_train]
        pred_train, _, observed_train, predicted_train = cv_previsoes_spline(
            training["ahi_total"], training[column], training["id_paciente"], y_log=log_target
        )
        model = Pipeline([
            ("spline", SplineTransformer(n_knots=5, degree=3, include_bias=False)),
            ("ridge", Ridge(alpha=1.0)),
        ])
        model.fit(np.log1p(training[["ahi_total"]].to_numpy()), observed_train)
        observed = analise[column].astype(float)
        if log_target:
            observed = np.log1p(observed)
        predictions = pd.Series(np.nan, index=analise.index, dtype=float)
        predictions.loc[valid_train] = pred_train
        if valid_test.any():
            predictions.loc[valid_test] = model.predict(np.log1p(analise.loc[valid_test, ["ahi_total"]].to_numpy()))
        residual = predictions - observed if reverse else observed - predictions
        center = residual.loc[valid_train].mean()
        scale = residual.loc[valid_train].std()
        z = (residual - center) / scale if scale > 0 else pd.Series(np.nan, index=analise.index)
        return predictions, residual, z, r2_score(observed_train, predicted_train), mean_absolute_error(observed_train, predicted_train)

    (analise["spo2_min_predita_pelo_ahi"], analise["residuo_spo2_pior_que_esperado"],
     analise["z_residuo_spo2"], r2_spo2, mae_spo2) = residual_component("spo2_min", reverse=True)
    tem_t90 = "t90_min" in analise.columns and analise.loc[treino, "t90_min"].notna().sum() >= max(100, int(.30 * treino.sum()))
    if tem_t90:
        (analise["log_t90_predito_pelo_ahi"], analise["residuo_t90_pior_que_esperado"],
         analise["z_residuo_t90"], r2_t90, mae_t90) = residual_component("t90_min", log_target=True)
    else:
        analise["residuo_t90_pior_que_esperado"] = np.nan
        analise["z_residuo_t90"] = np.nan
        r2_t90 = mae_t90 = np.nan
    components = analise[["z_residuo_spo2", "z_residuo_t90"]]
    analise["n_componentes_oxigenacao"] = components.notna().sum(axis=1)
    analise["escore_hipoxemia_desproporcional"] = components.mean(axis=1, skipna=True)
    score = analise["escore_hipoxemia_desproporcional"]
    limiar_alto = score.loc[treino].quantile(QUANTIL_HIPOXEMIA_DESPROPORCIONAL)
    analise["hipoxemia_desproporcional_alta"] = (score >= limiar_alto).where(score.notna()).astype("Int64")

    # Correlações com o escore.
    corr_linhas = []
    for c in cont_principais:
        if c not in analise.columns or c in ["spo2_min", "spo2_media", "t90_min", "t90_pct", "odi"]:
            continue
        sub = analise[[c, "escore_hipoxemia_desproporcional"]].dropna()
        if len(sub) < 30:
            continue
        rho, p = stats.spearmanr(sub[c], sub["escore_hipoxemia_desproporcional"])
        corr_linhas.append({"variavel": c, "n": len(sub), "rho_spearman": rho, "p_valor": p})
    correlacoes = pd.DataFrame(corr_linhas).sort_values("p_valor") if corr_linhas else pd.DataFrame()

    # Regressão linear multivariável do escore, com erros robustos HC3.
    pred_cont = [
        "ahi_total", "idade_anos", "imc", "tst_min", "sleep_efficiency_pct", "rem_min",
        "arousal_index", "duracao_evento_media_s", "duracao_evento_max_s",
        "central_apnea_index", "plms_index", "fc_media",
    ]
    pred_cont = [c for c in pred_cont if c in analise.columns and analise[c].notna().sum() >= 100]
    regdf = analise[["escore_hipoxemia_desproporcional", "sexo"] + pred_cont].copy()
    regdf = regdf[regdf["escore_hipoxemia_desproporcional"].notna()]
    for c in pred_cont:
        regdf[c] = regdf[c].fillna(regdf[c].median())
        sd = regdf[c].std()
        if sd and not pd.isna(sd):
            regdf[c] = (regdf[c] - regdf[c].mean()) / sd
    regdf["sexo_M"] = regdf["sexo"].astype(str).str.upper().eq("M").astype(int)
    Xreg = sm.add_constant(regdf[pred_cont + ["sexo_M"]])
    yreg = regdf["escore_hipoxemia_desproporcional"]
    mod_reg = sm.OLS(yreg, Xreg).fit(cov_type="HC3")
    reg_coef = pd.DataFrame({
        "variavel": mod_reg.params.index,
        "beta": mod_reg.params.values,
        "erro_padrao_robusto": mod_reg.bse.values,
        "IC95_inferior": mod_reg.conf_int()[0].values,
        "IC95_superior": mod_reg.conf_int()[1].values,
        "p_valor": mod_reg.pvalues.values,
    }).sort_values("p_valor")

    # Modelos binários: IAH isolado versus modelo expandido.
    modeldf = analise[analise["hipoxemia_desproporcional_alta"].notna()].copy()
    treino, teste = treino.loc[modeldf.index], teste.loc[modeldf.index]

    modelo_base, met_base, coef_base, pred_base = ajustar_modelo_logistico(
        modeldf, "hipoxemia_desproporcional_alta",
        numericas=["ahi_total"], categoricas=[],
        treino=treino, teste=teste, nome_modelo="IAH_isolado",
    )
    modelo_exp, met_exp, coef_exp, pred_exp = ajustar_modelo_logistico(
        modeldf, "hipoxemia_desproporcional_alta",
        numericas=[
            "ahi_total", "idade_anos", "imc", "tst_min", "sleep_efficiency_pct", "rem_min",
            "ahi_rem", "ahi_nrem", "arousal_index", "duracao_evento_media_s",
            "duracao_evento_max_s", "central_apnea_index", "plms_index", "fc_media", "ano_exame",
        ],
        categoricas=["sexo", "rem_predominante", "formato_laudo"],
        treino=treino, teste=teste, nome_modelo="modelo_expandido",
    )
    met_base["metodo_split"] = metodo_split
    met_exp["metodo_split"] = metodo_split
    metricas_modelos = pd.DataFrame([met_base, met_exp])
    coeficientes_logisticos = pd.concat([coef_base, coef_exp], ignore_index=True)
    predicoes = pred_base.join(pred_exp.drop(columns=["y"]), how="outer")

    # Perfil dos grupos de alta versus não alta discordância.
    perfil_alto = resumo_por_grupo(
        analise[analise["hipoxemia_desproporcional_alta"].notna()],
        "hipoxemia_desproporcional_alta", cont_principais + ["escore_hipoxemia_desproporcional"]
    )

    # Figuras.
    plotdf = analise[["ahi_total", "spo2_min"]].dropna().sort_values("ahi_total")
    if len(plotdf) > 5000:
        plot_pontos = plotdf.sample(5000, random_state=SEMENTE).sort_values("ahi_total")
    else:
        plot_pontos = plotdf
    suave = lowess(plotdf["spo2_min"], plotdf["ahi_total"], frac=0.20, return_sorted=True)
    plt.figure(figsize=(8, 5))
    plt.scatter(plot_pontos["ahi_total"], plot_pontos["spo2_min"], alpha=0.25, s=12)
    plt.plot(suave[:, 0], suave[:, 1], linewidth=2)
    plt.xlabel("Total AHI (events/h)")
    plt.ylabel("Minimum SpO₂ (%)")
    plt.title("AHI and minimum SpO₂")
    plt.tight_layout()
    plt.savefig(PASTA_FIGURAS / "01_ahi_spo2.png", dpi=180)
    plt.close()

    plt.figure(figsize=(8, 5))
    analise["escore_hipoxemia_desproporcional"].dropna().hist(bins=35)
    plt.axvline(limiar_alto, linestyle="--")
    plt.xlabel("Disproportionate hypoxemia score")
    plt.ylabel("Number of studies")
    plt.title("Distribution of the AHI–oxygenation discordance score")
    plt.tight_layout()
    plt.savefig(PASTA_FIGURAS / "02_distribuicao_escore.png", dpi=180)
    plt.close()

    plt.figure(figsize=(8, 5))
    for nome, col in [("AHI-only", "prob_IAH_isolado"), ("Expanded model", "prob_modelo_expandido")]:
        sub = predicoes[["y", col]].dropna()
        fpr, tpr, _ = roc_curve(sub["y"], sub[col])
        auc = roc_auc_score(sub["y"], sub[col])
        plt.plot(fpr, tpr, label=f"{nome} (AUC={auc:.3f})")
    plt.plot([0, 1], [0, 1], linestyle="--")
    plt.xlabel("1 − specificity")
    plt.ylabel("Sensitivity")
    plt.title("Test-set ROC curves")
    plt.legend()
    plt.tight_layout()
    plt.savefig(PASTA_FIGURAS / "03_roc_modelos.png", dpi=180)
    plt.close()

    plt.figure(figsize=(8, 5))
    for nome, col in [("AHI-only", "prob_IAH_isolado"), ("Expanded model", "prob_modelo_expandido")]:
        sub = predicoes[["y", col]].dropna()
        frac, medio = calibration_curve(sub["y"], sub[col], n_bins=10, strategy="quantile")
        plt.plot(medio, frac, marker="o", label=nome)
    plt.plot([0, 1], [0, 1], linestyle="--")
    plt.xlabel("Predicted probability")
    plt.ylabel("Observed frequency")
    plt.title("Test-set calibration")
    plt.legend()
    plt.tight_layout()
    plt.savefig(PASTA_FIGURAS / "04_calibracao_modelos.png", dpi=180)
    plt.close()

    # Resumo de fluxo e método.
    fluxo = pd.DataFrame([
        ("Arquivos/exames na base", n_bruto),
        ("Pacientes únicos estimados", df["id_paciente"].nunique()),
        ("Pacientes com exames repetidos", duplicados["id_paciente"].nunique()),
        ("Exames incluídos na análise principal", len(analise)),
        ("Exames com escore calculado", int(analise["escore_hipoxemia_desproporcional"].notna().sum())),
        ("Alta hipoxemia desproporcional", int(analise["hipoxemia_desproporcional_alta"].sum())),
        ("Percentil usado para alta discordância", QUANTIL_HIPOXEMIA_DESPROPORCIONAL * 100),
        ("Limiar do escore", limiar_alto),
        ("R² CV: AHI → SpO₂ mínima", r2_spo2),
        ("MAE CV: AHI → SpO₂ mínima", mae_spo2),
        ("R² CV: AHI → log(T90+1)", r2_t90),
        ("MAE CV: AHI → log(T90+1)", mae_t90),
        ("Método de divisão treino/teste", metodo_split),
    ], columns=["indicador", "valor"])

    # Base para saída sem nomes ou caminho.
    remover_identificadores = [
        "arquivo", "caminho_relativo", "nome_paciente_arquivo", "nome_paciente_laudo",
        "nascimento", "conclusao", "erro",
    ]
    base_saida = analise.drop(columns=[c for c in remover_identificadores if c in analise.columns])

    # Excel.
    with pd.ExcelWriter(ARQUIVO_EXCEL, engine="openpyxl") as writer:
        fluxo.to_excel(writer, sheet_name="Fluxo_e_modelos", index=False)
        descritiva.to_excel(writer, sheet_name="Descritiva", index=False)
        categorias.to_excel(writer, sheet_name="Categorias", index=False)
        por_gravidade.to_excel(writer, sheet_name="Por_gravidade_AHI", index=False)
        perfil_alto.to_excel(writer, sheet_name="Perfil_discordancia", index=False)
        correlacoes.to_excel(writer, sheet_name="Correlacoes", index=False)
        reg_coef.to_excel(writer, sheet_name="Regressao_continua", index=False)
        metricas_modelos.to_excel(writer, sheet_name="Modelos_metricas", index=False)
        coeficientes_logisticos.to_excel(writer, sheet_name="Modelos_coeficientes", index=False)
        faltantes_bruto.to_excel(writer, sheet_name="Faltantes_base_bruta", index=False)
        valores_suspeitos.to_excel(writer, sheet_name="Valores_suspeitos", index=False)
        duplicados.to_excel(writer, sheet_name="Exames_repetidos", index=False)
        base_saida.to_excel(writer, sheet_name="Base_analitica", index=False)
    formatar_excel(ARQUIVO_EXCEL)

    # Texto compacto para envio e interpretação.
    sig = reg_coef[(reg_coef["variavel"] != "const") & (reg_coef["p_valor"] < 0.05)].head(8)
    linhas = [
        "ANÁLISE ESTATÍSTICA DO BANCO DE POLISSONOGRAFIAS",
        "",
        f"Base bruta: {n_bruto} exames.",
        f"Análise principal: {len(analise)} PSG basais elegíveis" + (", somente adultos" if APENAS_ADULTOS else "") + ".",
        f"Pacientes únicos estimados: {df['id_paciente'].nunique()}.",
        f"Pacientes com mais de um exame: {duplicados['id_paciente'].nunique()}.",
        f"Escore de hipoxemia desproporcional calculado em {analise['escore_hipoxemia_desproporcional'].notna().sum()} exames.",
        f"Alta discordância definida pelo percentil {int(QUANTIL_HIPOXEMIA_DESPROPORCIONAL*100)}: {int(analise['hipoxemia_desproporcional_alta'].sum())} exames ({100*analise['hipoxemia_desproporcional_alta'].mean():.1f}%).",
        f"Relação AHI→SpO₂ mínima, validação cruzada: R²={r2_spo2:.3f}; MAE={mae_spo2:.2f} pontos percentuais.",
    ]
    if tem_t90:
        linhas.append(f"Relação AHI→log(T90+1), validação cruzada: R²={r2_t90:.3f}; MAE={mae_t90:.3f}.")
    linhas += [
        "",
        "MODELOS PREDITIVOS NO CONJUNTO DE TESTE",
    ]
    for _, r in metricas_modelos.iterrows():
        linhas.append(
            f"{r['modelo']}: ROC-AUC={r['roc_auc']:.3f}; PR-AUC={r['pr_auc']:.3f}; "
            f"Brier={r['brier']:.3f}; sensibilidade={r['sensibilidade']:.3f}; "
            f"especificidade={r['especificidade']:.3f}; calibração inclinação={r['calibracao_inclinacao']:.3f}."
        )
    linhas += ["", "ASSOCIAÇÕES MULTIVARIÁVEIS COM O ESCORE CONTÍNUO"]
    if len(sig):
        for _, r in sig.iterrows():
            linhas.append(
                f"{r['variavel']}: beta={r['beta']:.3f}; IC95% {r['IC95_inferior']:.3f} a {r['IC95_superior']:.3f}; p={r['p_valor']:.4g}."
            )
    else:
        linhas.append("Nenhuma associação atingiu p<0,05 no modelo multivariável.")
    linhas += [
        "",
        "ARQUIVOS GERADOS",
        str(ARQUIVO_EXCEL),
        str(PASTA_FIGURAS),
        "",
        "Observação: análise retrospectiva e associação não implica causalidade. O modelo necessita validação externa antes de uso clínico.",
    ]
    ARQUIVO_RESUMO.write_text("\n".join(linhas), encoding="utf-8")

    print("\nANÁLISE FINALIZADA")
    print(f"Excel: {ARQUIVO_EXCEL}")
    print(f"Resumo: {ARQUIVO_RESUMO}")
    print(f"Figuras: {PASTA_FIGURAS}")
    print("Keep all individual-level outputs private.")


if __name__ == "__main__":
    main()
