# -*- coding: utf-8 -*-
"""Gambar Bab II: ilustrasi getaran/arus berwarna + alur konseptual (PNG inline)."""
from __future__ import annotations

from pathlib import Path

import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
import numpy as np

OUT = Path(__file__).resolve().parent / "aset_proposal_ad"
OUT.mkdir(parents=True, exist_ok=True)

# Palet akademik (bukan ungu/glow generik)
C_RMS = "#1F4E79"       # biru tua — tren RMS
C_ZONE = "#F4C430"      # kuning emas — zona tren naik
C_ZONE_EDGE = "#C9A227"
C_NORMAL = "#2E7D4F"    # hijau — sinyal normal
C_FAULT = "#C0392B"     # merah — gejala gangguan
C_GRID = "#D0D7DE"
C_BOX_FILL = "#EEF5FB"
C_BOX_EDGE = "#1F4E79"
C_ARROW = "#334155"
C_NOTE = "#334155"


def fig_getaran_arus(path: Path) -> None:
    rng = np.random.default_rng(7)
    t = np.linspace(0, 10, 400)
    rms = 0.20 + 0.01 * np.sin(0.8 * t) + rng.normal(0, 0.004, size=t.shape)
    rms = rms + np.clip((t - 6.5) * 0.035, 0, None)

    t2 = np.linspace(0, 0.08, 800)
    i_healthy = 0.55 * np.sin(2 * np.pi * 50 * t2)
    i_fault = 0.55 * np.sin(2 * np.pi * 50 * t2)
    i_fault += 0.08 * np.sin(2 * np.pi * 150 * t2)
    i_fault += 0.05 * rng.normal(0, 1, size=t2.shape) * (t2 > 0.035)

    fig, axes = plt.subplots(1, 2, figsize=(10.2, 3.6), dpi=180)
    fig.patch.set_facecolor("white")

    ax = axes[0]
    ax.axvspan(6.5, 10, color=C_ZONE, alpha=0.35, label="Zona tren naik (ilustrasi)", zorder=0)
    ax.axvline(6.5, color=C_ZONE_EDGE, ls="--", lw=1.0, alpha=0.9, zorder=1)
    ax.plot(t, rms, color=C_RMS, lw=1.8, zorder=2)
    ax.set_xlabel("Waktu (satuan relatif)")
    ax.set_ylabel("RMS getaran (satuan relatif)")
    ax.set_title("(a) Ilustrasi tren RMS getaran", color="#1a1a1a")
    ax.grid(True, color=C_GRID, alpha=0.9)
    ax.set_facecolor("#FAFBFC")
    ax.legend(loc="upper left", fontsize=8, frameon=True, fancybox=False, edgecolor="#CBD5E1")

    ax = axes[1]
    ax.plot(t2 * 1000, i_healthy, color=C_NORMAL, lw=1.35, label="Kondisi normal (ilustrasi)")
    ax.plot(t2 * 1000, i_fault + 1.6, color=C_FAULT, lw=1.35, label="Gejala gangguan (ilustrasi)")
    # penanda onset noise
    ax.axvline(35, color="#94A3B8", ls=":", lw=1.0, alpha=0.9)
    ax.set_xlabel("Waktu (ms)")
    ax.set_ylabel("Arus (satuan relatif)")
    ax.set_title("(b) Ilustrasi sinyal arus motor", color="#1a1a1a")
    ax.set_yticks([])
    ax.grid(True, color=C_GRID, alpha=0.9)
    ax.set_facecolor("#FAFBFC")
    ax.legend(loc="upper right", fontsize=8, frameon=True, fancybox=False, edgecolor="#CBD5E1")

    fig.tight_layout()
    fig.savefig(path, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def _linear_flow(path: Path, boxes: list[str], note: str, box_w=1.85) -> None:
    n = len(boxes)
    fig_w = max(10.5, 0.6 + n * (box_w + 0.55))
    fig, ax = plt.subplots(figsize=(fig_w, 2.5), dpi=200)
    ax.set_xlim(0, fig_w)
    ax.set_ylim(0, 2.2)
    ax.axis("off")
    fig.patch.set_facecolor("white")

    total = n * box_w + (n - 1) * 0.45
    x0 = (fig_w - total) / 2
    y, h = 0.55, 1.15
    for i, text in enumerate(boxes):
        x = x0 + i * (box_w + 0.45)
        ax.add_patch(
            FancyBboxPatch(
                (x, y),
                box_w,
                h,
                boxstyle="round,pad=0.02,rounding_size=0.08",
                linewidth=1.35,
                edgecolor=C_BOX_EDGE,
                facecolor=C_BOX_FILL,
            )
        )
        ax.text(
            x + box_w / 2,
            y + h / 2,
            text,
            ha="center",
            va="center",
            fontsize=8.5,
            fontweight="bold",
            color=C_BOX_EDGE,
        )
        if i < n - 1:
            ax.annotate(
                "",
                xy=(x + box_w + 0.38, y + h / 2),
                xytext=(x + box_w + 0.05, y + h / 2),
                arrowprops=dict(arrowstyle="->", color=C_ARROW, lw=1.4),
            )

    ax.text(fig_w / 2, 0.22, note, ha="center", va="center", fontsize=8, color=C_NOTE, style="italic")
    fig.tight_layout()
    fig.savefig(path, bbox_inches="tight", facecolor="white", pad_inches=0.08)
    plt.close(fig)


def fig_alur_sinyal(path: Path) -> None:
    _linear_flow(
        path,
        [
            "Sinyal\ngetaran / suhu / arus",
            "Jendela\nwaktu",
            "Fitur RMS, kurtosis,\nsuhu, arus",
            "Skor / keputusan\nanomali",
        ],
        "Alur konseptual conditional monitoring (bukan objek perancangan IoT/Android)",
        box_w=2.05,
    )


def fig_alur_sensor(path: Path) -> None:
    _linear_flow(
        path,
        ["Sensor", "CSV\nmicroSD", "Jendela", "Fitur X", "Model AD", "Skor\nanomali"],
        "Alur sensor menuju skor anomali",
        box_w=1.45,
    )


def main() -> None:
    p1 = OUT / "gambar_bab2_getaran_arus.png"
    p2 = OUT / "gambar_bab2_alur_sinyal.png"
    p3 = OUT / "gambar2_sensor.png"
    fig_getaran_arus(p1)
    fig_alur_sinyal(p2)
    fig_alur_sensor(p3)
    print("SAVED", p1)
    print("SAVED", p2)
    print("SAVED", p3)


if __name__ == "__main__":
    main()
