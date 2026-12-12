# -*- coding: utf-8 -*-
"""Diagram alir penelitian Bab III — gaya akademik top-down (contoh Lilik)."""
from __future__ import annotations

from pathlib import Path

import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch

OUT = Path(__file__).resolve().parent / "aset_proposal_ad" / "gambar1_alir.png"


def box(ax, x, y, w, h, title, lines, fs_title=8.5, fs_body=6.8):
    patch = FancyBboxPatch(
        (x, y),
        w,
        h,
        boxstyle="square,pad=0.01",
        linewidth=1.15,
        edgecolor="black",
        facecolor="white",
    )
    ax.add_patch(patch)
    ax.text(
        x + w / 2,
        y + h - 0.14,
        title,
        ha="center",
        va="top",
        fontsize=fs_title,
        fontweight="bold",
        color="black",
    )
    ax.text(
        x + 0.10,
        y + h - 0.36,
        "\n".join(lines),
        ha="left",
        va="top",
        fontsize=fs_body,
        color="black",
        linespacing=1.22,
    )
    return {"cx": x + w / 2, "top": y + h, "bottom": y, "left": x, "right": x + w}


def arrow_down(ax, x, y1, y2):
    ax.annotate(
        "",
        xy=(x, y2),
        xytext=(x, y1),
        arrowprops=dict(arrowstyle="->", color="black", lw=1.15),
    )


def connect_down(ax, x_from, y_from, x_to, y_to):
    """Turun vertikal, lalu horizontal, lalu turun ke target (jika beda x)."""
    mid = (y_from + y_to) / 2
    if abs(x_from - x_to) < 0.05:
        arrow_down(ax, x_from, y_from, y_to)
        return
    ax.plot([x_from, x_from], [y_from, mid], color="black", lw=1.05)
    ax.plot([x_from, x_to], [mid, mid], color="black", lw=1.05)
    ax.annotate(
        "",
        xy=(x_to, y_to),
        xytext=(x_to, mid),
        arrowprops=dict(arrowstyle="->", color="black", lw=1.05),
    )


def main() -> None:
    fig, ax = plt.subplots(figsize=(11.6, 15.2), dpi=200)
    ax.set_xlim(0, 11.6)
    ax.set_ylim(0, 15.2)
    ax.axis("off")
    fig.patch.set_facecolor("white")

    # 1) Sumber data
    y1, h1, w1 = 13.2, 1.55, 3.4
    gap = 0.22
    x_a = 0.5
    b1 = box(
        ax,
        x_a,
        y1,
        w1,
        h1,
        "Data empiris meja uji",
        [
            "• Motor gearbox 60 W (RIG01)",
            "• Getaran, suhu, V/I/P, setpoint",
            "• Normal + induksi anomali",
            "  terkontrol; CSV berstempel waktu",
        ],
    )
    b2 = box(
        ax,
        x_a + w1 + gap,
        y1,
        w1,
        h1,
        "Data publik pendukung",
        [
            "• FEMTO-PRONOSTIA",
            "• Getaran bearing RTF",
            "• Segmen awal = normal;",
            "  mendekati gagal = anomali",
        ],
    )
    b3 = box(
        ax,
        x_a + 2 * (w1 + gap),
        y1,
        w1,
        h1,
        "Log kerusakan (opsional)",
        [
            "• Event anonim (waktu, mode)",
            "• Contoh struktur weak label",
            "• Tidak digabung mentah ke",
            "  berkas sensor",
        ],
    )

    # 2) Penyiapan
    y2, h2 = 11.05, 1.55
    bp = box(
        ax,
        0.5,
        y2,
        10.6,
        h2,
        "Penyiapan data, protokol, dan fitur multimodal",
        [
            "• Sinkronisasi stempel waktu; jendela sinyal; pemeriksaan kelengkapan sampel",
            "• Fitur: RMS & kurtosis getaran, suhu, tegangan/arus/daya, setpoint (X terpisah dari Y/Ỹ)",
            "• Pembagian kronologis latih–validasi–uji; penskalaan hanya dari data latih",
            "• Protokol meja: normal (diam/setpoint) versus anomali induksi; metadata sesi terpisah",
        ],
        fs_title=9,
        fs_body=7.1,
    )
    for b in (b1, b2, b3):
        connect_down(ax, b["cx"], b["bottom"] - 0.02, bp["cx"], bp["top"] + 0.02)

    # 3) Lengan model paralel
    y3, h3, w3 = 7.55, 2.55, 2.0
    g3 = 0.12
    x0 = 0.4
    specs = [
        (
            "Lengan 1 — Baseline",
            ["• Ambang RMS–kurtosis", "• Rule / unsupervised", "• Interpretabel lantai", "  produksi"],
        ),
        (
            "Lengan 2 — IF / OCSVM",
            ["• Isolation Forest", "• Tabular multimodal", "• Unsupervised", "• Opsi One-Class SVM"],
        ),
        (
            "Lengan 3 — AE / LSTM-AE",
            ["• Dilatih data sehat", "• Skor galat", "  rekonstruksi", "• Jendela sekuens"],
        ),
        (
            "Lengan 4 — XGBoost / RF",
            ["• Supervised bila label", "  induksi tersedia", "• Pembanding berlabel", "• Fitur tabular sama"],
        ),
        (
            "Lengan 5 — Weak label",
            ["• Opsional bimbingan", "• Interval dari pola log", "• Semi-supervised", "• Tanpa merge log mentah"],
        ),
    ]
    arms = []
    for i, (title, lines) in enumerate(specs):
        xi = x0 + i * (w3 + g3)
        arms.append(box(ax, xi, y3, w3, h3, title, lines, fs_title=7.4, fs_body=6.4))

    # garis distribusi dari prep ke arms
    y_dist = bp["bottom"] - 0.28
    ax.plot([bp["cx"], bp["cx"]], [bp["bottom"] - 0.02, y_dist], color="black", lw=1.1)
    ax.plot([arms[0]["cx"], arms[-1]["cx"]], [y_dist, y_dist], color="black", lw=1.1)
    for a in arms:
        ax.annotate(
            "",
            xy=(a["cx"], a["top"] + 0.02),
            xytext=(a["cx"], y_dist),
            arrowprops=dict(arrowstyle="->", color="black", lw=1.05),
        )

    # 4) Evaluasi
    y4, h4 = 5.25, 1.55
    be = box(
        ax,
        0.5,
        y4,
        10.6,
        h4,
        "Evaluasi deteksi anomali (fitur, split, dan metrik sama antar lengan)",
        [
            "• ROC-AUC, PR-AUC, precision, recall, F1, dan FPR pada ambang operasi terpilih",
            "• Latensi deteksi meja: selang waktu sejak induksi hingga skor melewati ambang",
            "• FEMTO sebagai evaluasi pendukung; RMSE atau skor RUL bukan metrik utama",
        ],
        fs_title=9,
        fs_body=7.1,
    )
    y_merge = be["top"] + 0.28
    ax.plot([arms[0]["cx"], arms[-1]["cx"]], [y_merge, y_merge], color="black", lw=1.1)
    for a in arms:
        ax.plot([a["cx"], a["cx"]], [a["bottom"] - 0.02, y_merge], color="black", lw=1.05)
    ax.annotate(
        "",
        xy=(be["cx"], be["top"] + 0.02),
        xytext=(be["cx"], y_merge),
        arrowprops=dict(arrowstyle="->", color="black", lw=1.1),
    )

    # 5) Gate & simpulan
    y5, h5 = 3.15, 1.45
    bg = box(
        ax,
        0.5,
        y5,
        10.6,
        h5,
        "Gate bimbingan, analisis banding, dan simpulan",
        [
            "• Tabel metrik antar lengan dan bukti CSV meja kepada pembimbing",
            "• Ablation fitur (getaran saja versus multimodal) bila relevan",
            "• Simpulan kerangka AD multimodal; estimasi RUL sebagai kerja lanjutan",
        ],
        fs_title=9,
        fs_body=7.1,
    )
    arrow_down(ax, be["cx"], be["bottom"] - 0.02, bg["top"] + 0.02)

    ax.text(
        5.8,
        0.55,
        "Catatan: diagram merangkum rancangan penelitian proposal; rincian prosedur pada Subbab 3.1–3.7.",
        ha="center",
        va="center",
        fontsize=7.5,
        color="#222",
        style="italic",
    )

    fig.tight_layout()
    OUT.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(OUT, bbox_inches="tight", facecolor="white", pad_inches=0.12)
    plt.close(fig)
    print("SAVED", OUT)


if __name__ == "__main__":
    main()
