"""AI-assisted adaptation of auditoria_psg.py: aggregate missingness only."""
from pathlib import Path
import argparse
import pandas as pd

FIELDS = ["idade_anos", "imc", "tst_min", "ahi_total", "rdi_total", "spo2_min", "arousal_index"]

def audit(frame):
    rows = []
    for field in FIELDS:
        actual = "spo2_min_resp_event" if field == "spo2_min" and field not in frame and "spo2_min_resp_event" in frame else field
        missing = int(frame[actual].isna().sum()) if actual in frame else len(frame)
        rows.append({"field": field, "missing": missing, "total": len(frame), "missing_pct": 100 * missing / len(frame) if len(frame) else None})
    return pd.DataFrame(rows)

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Summarize missingness without individual records.")
    parser.add_argument("input", type=Path)
    args = parser.parse_args()
    frame = pd.read_csv(args.input) if args.input.suffix.lower() == ".csv" else pd.read_excel(args.input)
    print(audit(frame).to_string(index=False))
