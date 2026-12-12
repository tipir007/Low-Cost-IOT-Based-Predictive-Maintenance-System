# -*- coding: utf-8 -*-
"""Gambar tambahan Bab III: Gantt timeline + salinan foto dokumentasi alat."""
from __future__ import annotations

import shutil
from datetime import datetime
from pathlib import Path

import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import openpyxl
from matplotlib.patches import Patch

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "aset_proposal_ad"
OUT.mkdir(parents=True, exist_ok=True)
XLSX = ROOT / "Timeline_Penelitian_Christopher_Gantt.xlsx"
FOTO = ROOT.parent / "Foto dokumentasi" / "Tahap 1"

# Warna per bagian (konsisten, akademik)
BAGIAN_COLOR = {
    "Fondasi (selesai)": "#64748B",
    "Kolokium": "#0F766E",
    "Tahap 1": "#1F4E79",
    "Tahap 2": "#B45309",
    "Gerbang": "#7C3AED",
    "Tahap 3 (stretch)": "#94A3B8",
    "Naskah": "#166534",
}


def _load_timeline():
    wb = openpyxl.load_workbook(XLSX, data_only=True)
    ws = wb["Data_Timeline"]
    rows = []
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0:
            continue
        if not row or not row[0]:
            continue
        mulai, selesai = row[3], row[4]
        if not isinstance(mulai, datetime) or not isinstance(selesai, datetime):
            continue
        rows.append(
            {
                "id": str(row[0]),
                "bagian": str(row[1]),
                "aktivitas": str(row[2]),
                "mulai": mulai,
                "selesai": selesai,
                "status": str(row[6] or ""),
                "catatan": str(row[7] or ""),
            }
        )
    return rows


def fig_gantt(path: Path) -> None:
    rows = _load_timeline()
    # Urutkan kronologis lalu tampilkan dari atas ke bawah (awal di atas)
    rows = sorted(rows, key=lambda r: (r["mulai"], r["selesai"]))
    n = len(rows)
    fig_h = max(4.2, 0.42 * n + 1.4)
    fig, ax = plt.subplots(figsize=(11.2, fig_h), dpi=180)
    fig.patch.set_facecolor("white")
    ax.set_facecolor("#FAFBFC")

    yticks = []
    ylabels = []
    for i, r in enumerate(rows):
        y = n - 1 - i
        color = BAGIAN_COLOR.get(r["bagian"], "#475569")
        start = mdates.date2num(r["mulai"])
        end = mdates.date2num(r["selesai"])
        width = max(end - start, 0.8)  # milestone tetap terlihat
        ax.barh(
            y,
            width,
            left=start,
            height=0.55,
            color=color,
            edgecolor="white",
            linewidth=0.8,
            alpha=0.92,
            zorder=2,
        )
        if r["status"].lower() == "milestone" or width <= 1.2:
            ax.scatter([start], [y], marker="D", s=55, color=color, zorder=3, edgecolors="white")
        short = r["aktivitas"]
        if len(short) > 52:
            short = short[:49] + "…"
        yticks.append(y)
        ylabels.append(f"{r['id']}  {short}")

    ax.set_yticks(yticks)
    ax.set_yticklabels(ylabels, fontsize=8)
    ax.xaxis.set_major_locator(mdates.MonthLocator())
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b-%y"))
    ax.set_xlabel("Waktu")
    ax.set_title("Timeline penelitian (Gantt)", fontsize=11, color="#1a1a1a", pad=10)
    ax.grid(True, axis="x", color="#D0D7DE", alpha=0.9, zorder=0)
    ax.set_axisbelow(True)
    for spine in ("top", "right"):
        ax.spines[spine].set_visible(False)

    # Gate marker Januari 2027
    gate = datetime(2027, 1, 5)
    ax.axvline(mdates.date2num(gate), color="#7C3AED", ls="--", lw=1.1, alpha=0.85, zorder=1)
    ax.text(
        mdates.date2num(gate),
        n - 0.15,
        "Gate data",
        color="#7C3AED",
        fontsize=7.5,
        ha="left",
        va="bottom",
        rotation=0,
    )

    legend_items = [
        Patch(facecolor=c, edgecolor="white", label=k)
        for k, c in BAGIAN_COLOR.items()
        if any(r["bagian"] == k for r in rows)
    ]
    ax.legend(
        handles=legend_items,
        loc="lower right",
        fontsize=7.5,
        frameon=True,
        fancybox=False,
        edgecolor="#CBD5E1",
        ncol=2,
    )

    fig.tight_layout()
    fig.savefig(path, bbox_inches="tight", facecolor="white", pad_inches=0.12)
    plt.close(fig)


def copy_foto() -> list[Path]:
    mapping = [
        ("perancangan alat.jpeg", "gambar_alat_perancangan.jpeg"),
        ("capture arus pzem ok.png", "gambar_alat_capture_pzem.png"),
        ("capture di csv ok.png", "gambar_alat_capture_csv.png"),
    ]
    out_paths = []
    for src_name, dst_name in mapping:
        src = FOTO / src_name
        dst = OUT / dst_name
        if not src.exists():
            raise FileNotFoundError(src)
        shutil.copy2(src, dst)
        out_paths.append(dst)
        print("COPIED", dst)
    return out_paths


def main() -> None:
    gantt = OUT / "gambar_bab3_timeline_gantt.png"
    fig_gantt(gantt)
    print("SAVED", gantt)
    copy_foto()


if __name__ == "__main__":
    main()
