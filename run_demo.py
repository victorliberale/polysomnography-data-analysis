"""Generate entirely fictional PSG rows and run the adapted analysis locally."""
from pathlib import Path
import os
import numpy as np
import pandas as pd


def generate(n=600):
    rng = np.random.default_rng(20260704)
    age = rng.integers(18, 85, n)
    bmi = np.clip(rng.normal(29, 5, n), 17, 52)
    ahi = np.clip(rng.gamma(2, 11, n), 0, 120)
    burden = .4 * (bmi - 29) + .05 * (age - 50) + rng.normal(0, 3, n)
    spo2 = np.clip(96 - 5 * np.log1p(ahi / 8) - burden, 45, 100)
    t90 = np.clip(np.exp(.4 + .06 * ahi + .20 * burden + rng.normal(0, .6, n)) - 1, 0, 300)
    tst = rng.uniform(240, 480, n)
    return pd.DataFrame({
        "id_estudo": [f"SIM-{i:04d}" for i in range(n)],
        "nome_paciente_laudo": [f"Fictional participant {i % 540:04d}" for i in range(n)],
        "data_exame_laudo": pd.date_range("2020-01-01", periods=n, freq="3D"),
        "tipo_exame": "PSG_basal", "elegivel_modelo_psg": "sim", "grupo_etario": "adulto",
        "artefato_oximetria": "não", "idade_anos": age, "imc": bmi,
        "sexo": rng.choice(["M", "F"], n), "ahi_total": ahi,
        "ahi_rem": np.clip(ahi * rng.uniform(.8, 1.8, n), 0, 200),
        "ahi_nrem": np.clip(ahi * rng.uniform(.6, 1.1, n), 0, 200),
        "rdi_total": ahi + rng.uniform(0, 5, n), "spo2_min": spo2,
        "t90_min": np.minimum(t90, tst), "tst_min": tst,
        "sleep_efficiency_pct": rng.uniform(65, 99, n), "rem_min": rng.uniform(30, 100, n),
        "arousal_index": np.clip(ahi * .3 + rng.normal(12, 5, n), 0, 90),
        "duracao_evento_max_s": rng.uniform(20, 100, n),
        "fc_media": rng.uniform(45, 90, n), "formato_laudo": rng.choice(["legacy", "modern"], n),
    })

if __name__ == "__main__":
    folder = Path("demo_outputs")
    folder.mkdir(exist_ok=True)
    path = folder / "synthetic_input.xlsx"
    frame = generate()
    frame.to_excel(path, sheet_name="Base_completa", index=False)
    os.environ["PSG_INPUT"] = str(path)
    os.environ["PSG_ANALYSIS_DIR"] = str(folder / "analysis")
    os.environ["PSG_PRIVATE_SALT"] = "synthetic-demo-only-not-a-clinical-secret"
    from hypoxemia_analysis import main
    from data_quality_audit import audit
    main()
    print(audit(frame).to_string(index=False))
