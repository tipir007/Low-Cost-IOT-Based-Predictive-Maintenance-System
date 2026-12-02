import math
import statistics as st
from pathlib import Path

base = Path(
    r"c:\Users\DELL\.cursor\projects\d-training-Android-studio-Project-site-thesis"
    r"\attachments\168a77e8-0d2b-4d34-910e-9803c4058b43"
)
cols = (
    "timestamp,machine_id,setpoint_rpm,rms_x,rms_y,rms_z,"
    "kurt_x,kurt_y,kurt_z,temp_c,voltage_v,current_a,power_w,burst_file,sent"
).split(",")
files = [
    "RIG01_vib_not_run.csv",
    "RIG01_vib_rpm100.csv",
    "RIG01_vib_rpm200.csv",
]


def parse(path: Path):
    rows = []
    for line in path.read_text(encoding="utf-8-sig").splitlines():
        if not line.strip():
            continue
        parts = line.split(",")
        if len(parts) < 10:
            continue
        if parts[0].lower().startswith("timestamp"):
            continue
        d = dict(zip(cols, parts + [""] * (len(cols) - len(parts))))
        try:
            d["_rx"] = float(d["rms_x"])
            d["_ry"] = float(d["rms_y"])
            d["_rz"] = float(d["rms_z"])
            d["_ky"] = float(d["kurt_y"])
            d["_t"] = float(d["temp_c"])
            d["_res"] = math.sqrt(d["_rx"] ** 2 + d["_ry"] ** 2 + d["_rz"] ** 2)
        except ValueError:
            continue
        rows.append(d)
    return rows


for name in files:
    rows = parse(base / name)
    print("====", name, "n=", len(rows))
    if not rows:
        continue
    print(" ts", rows[0]["timestamp"], "->", rows[-1]["timestamp"])
    idle = sum(1 for r in rows if r["_res"] < 0.02)
    run = sum(1 for r in rows if r["_res"] >= 0.05)
    mid = len(rows) - idle - run
    print(f"  kelas: diam={idle} transisi={mid} hidup={run}")
    for label, key in [
        ("rms_y", "_ry"),
        ("rms_x", "_rx"),
        ("rms_z", "_rz"),
        ("|rms|", "_res"),
        ("kurt_y", "_ky"),
        ("temp", "_t"),
    ]:
        v = [r[key] for r in rows]
        print(
            f"  {label}: med={st.median(v):.4f} mean={st.mean(v):.4f} "
            f"min={min(v):.4f} max={max(v):.4f}"
        )
    for tag, pred in [
        ("DIAM", lambda r: r["_res"] < 0.02),
        ("HIDUP", lambda r: r["_res"] >= 0.05),
    ]:
        sub = [r for r in rows if pred(r)]
        if len(sub) < 3:
            continue
        print(
            f"  -- subset {tag} n={len(sub)} "
            f"rms_y med={st.median([r['_ry'] for r in sub]):.4f} "
            f"|rms| med={st.median([r['_res'] for r in sub]):.4f}"
        )
    print()
