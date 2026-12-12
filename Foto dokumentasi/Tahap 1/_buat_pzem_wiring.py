# -*- coding: utf-8 -*-
"""Gambar wiring PZEM-004T 10A lengkap + orientasi terminal."""
from pathlib import Path

import matplotlib.pyplot as plt
from matplotlib.patches import Circle, FancyBboxPatch

OUT = Path(__file__).resolve().parent / "PZEM_wiring.png"


def main() -> None:
    fig = plt.figure(figsize=(13, 14), dpi=180, facecolor="white")
    fig.suptitle(
        "Wiring lengkap PZEM-004T 10A (RIG01) — lihat orientasi modul",
        fontsize=15,
        fontweight="bold",
        y=0.98,
        color="#0f172a",
    )

    # ----- Panel orientasi -----
    ax = fig.add_axes([0.06, 0.52, 0.88, 0.42])
    ax.set_xlim(0, 12)
    ax.set_ylim(0, 8)
    ax.axis("off")
    ax.set_title(
        "Orientasi: kabel data (TTL) di BAWAH — terminal AC di ATAS",
        fontsize=13,
        fontweight="bold",
        color="#1F4E79",
        pad=8,
    )

    ax.add_patch(
        FancyBboxPatch(
            (3.8, 1.0),
            4.4,
            6.2,
            boxstyle="round,pad=0.02,rounding_size=0.15",
            lw=2.5,
            edgecolor="#0F766E",
            facecolor="#ECFDF5",
        )
    )
    ax.text(6.0, 6.9, "PZEM-004T 10A", ha="center", fontsize=14, fontweight="bold", color="#0F766E")
    ax.text(6.0, 6.45, "casing hijau transparan", ha="center", fontsize=9, color="#64748B")

    ax.add_patch(
        FancyBboxPatch(
            (4.5, 4.35),
            3.0,
            1.85,
            boxstyle="square,pad=0",
            lw=1.8,
            edgecolor="#334155",
            facecolor="#F8FAFC",
        )
    )
    ax.text(6.0, 6.05, "Terminal AC (4 sekrup)", ha="center", fontsize=10, fontweight="bold", color="#0f172a")

    terms = [
        (5.85, "1 NOUT", "Netral KELUAR  ->  UX AC(N)", "#1D4ED8"),
        (5.40, "2 NIN", "Netral MASUK  <-  steker", "#1D4ED8"),
        (4.95, "3 LIN", "Fase MASUK  <-  fuse", "#C0392B"),
        (4.50, "4 LOUT", "Fase KELUAR  ->  UX AC(L)", "#C0392B"),
    ]
    for y, name, desc, c in terms:
        ax.add_patch(
            Circle((5.15, y + 0.12), 0.11, facecolor="#94A3B8", edgecolor="#334155", lw=1.2, zorder=5)
        )
        ax.text(5.45, y + 0.12, name, ha="left", va="center", fontsize=11, fontweight="bold", color=c)
        ax.annotate(
            desc,
            xy=(7.5, y + 0.12),
            xytext=(8.55, y + 0.12),
            fontsize=10,
            color=c,
            va="center",
            arrowprops=dict(arrowstyle="-", color=c, lw=1.2),
        )

    ax.add_patch(
        FancyBboxPatch(
            (4.55, 4.78),
            2.9,
            0.85,
            boxstyle="round,pad=0.01,rounding_size=0.05",
            lw=2,
            edgecolor="#B45309",
            facecolor="none",
            linestyle="--",
        )
    )
    ax.text(
        6.0,
        4.0,
        "2 sekrup TENGAH = NIN + LIN  (kabel dari steker)",
        ha="center",
        fontsize=10,
        color="#B45309",
        fontweight="bold",
    )

    ax.add_patch(
        FancyBboxPatch(
            (4.7, 1.35),
            2.6,
            1.1,
            boxstyle="round,pad=0.02,rounding_size=0.08",
            lw=1.5,
            edgecolor="#1F4E79",
            facecolor="#E8F1F8",
        )
    )
    ax.text(6.0, 2.15, "Kabel data TTL", ha="center", fontsize=10, fontweight="bold", color="#1F4E79")
    ax.text(6.0, 1.65, "5V · RX · TX · GND  →  ESP32", ha="center", fontsize=9, color="#334155")

    ax.annotate("", xy=(3.5, 5.9), xytext=(3.5, 5.0), arrowprops=dict(arrowstyle="->", color="#0f172a", lw=2))
    ax.text(3.5, 6.15, "ATAS", ha="center", fontsize=11, fontweight="bold")
    ax.annotate("", xy=(3.5, 1.5), xytext=(3.5, 2.4), arrowprops=dict(arrowstyle="->", color="#0f172a", lw=2))
    ax.text(3.5, 1.2, "BAWAH", ha="center", fontsize=11, fontweight="bold")

    ax.text(
        6.0,
        0.4,
        '"Paling atas" = sekrup paling JAUH dari kabel data TTL',
        ha="center",
        fontsize=11,
        color="#0f172a",
        style="italic",
        bbox=dict(boxstyle="round,pad=0.35", facecolor="#FEF3C7", edgecolor="#D97706"),
    )

    # ----- Panel alur -----
    ax2 = fig.add_axes([0.06, 0.04, 0.88, 0.44])
    ax2.set_xlim(0, 12)
    ax2.set_ylim(0, 7.2)
    ax2.axis("off")
    ax2.set_title(
        "Alur kabel lengkap (steker DICABUT saat pasang)",
        fontsize=13,
        fontweight="bold",
        color="#B45309",
        pad=6,
    )

    for x, y, w, h, t, ec, fc in [
        (0.3, 4.0, 2.0, 1.6, "Steker\n220V", "#C0392B", "#FEF2F2"),
        (2.7, 4.0, 2.0, 1.6, "Saklar\nON/OFF", "#64748B", "#F1F5F9"),
        (5.1, 4.0, 2.0, 1.6, "Fuse T2A\n(hanya di L)", "#D97706", "#FFFBEB"),
        (7.5, 3.6, 2.2, 2.4, "PZEM\nNIN / LIN\nNOUT / LOUT", "#0F766E", "#ECFDF5"),
        (10.0, 4.0, 1.8, 1.6, "UX-52\n+ Motor", "#1F4E79", "#E8F1F8"),
    ]:
        ax2.add_patch(
            FancyBboxPatch(
                (x, y),
                w,
                h,
                boxstyle="round,pad=0.02,rounding_size=0.1",
                lw=2,
                edgecolor=ec,
                facecolor=fc,
            )
        )
        ax2.text(
            x + w / 2,
            y + h / 2,
            t,
            ha="center",
            va="center",
            fontsize=10.5,
            fontweight="bold",
            color=ec,
            linespacing=1.35,
        )

    ax2.text(
        6.0,
        6.55,
        "L (fase): Steker → Saklar → Fuse → LIN → LOUT → UX AC(L)",
        ha="center",
        fontsize=11,
        color="#C0392B",
        fontweight="bold",
    )
    ax2.annotate(
        "",
        xy=(10.0, 5.5),
        xytext=(0.3, 5.5),
        arrowprops=dict(arrowstyle="->", color="#C0392B", lw=2.5),
    )

    ax2.text(
        6.0,
        3.2,
        "N (netral): Steker → Saklar → NIN → NOUT → UX AC(N)   [tidak lewat fuse]",
        ha="center",
        fontsize=11,
        color="#1D4ED8",
        fontweight="bold",
    )
    ax2.annotate(
        "",
        xy=(10.0, 3.7),
        xytext=(0.3, 3.7),
        arrowprops=dict(arrowstyle="->", color="#1D4ED8", lw=2.5),
    )

    ax2.add_patch(
        FancyBboxPatch(
            (0.3, 0.3),
            11.5,
            2.6,
            boxstyle="round,pad=0.02,rounding_size=0.1",
            lw=1.5,
            edgecolor="#94A3B8",
            facecolor="#F8FAFC",
        )
    )
    ax2.text(6.05, 2.55, "Ringkasan sambungan", ha="center", fontsize=11, fontweight="bold", color="#0f172a")
    for i, line in enumerate(
        [
            "1. Steker L  →  saklar  →  Fuse T2A  →  PZEM LIN",
            "2. Steker N  →  saklar  →  PZEM NIN",
            "3. PZEM LOUT  →  speed control AC (L)",
            "4. PZEM NOUT  →  speed control AC (N)",
            "5. TTL: PZEM TX→ESP32 GPIO16(RX), PZEM RX←ESP32 GPIO17(TX), 5V, GND",
        ]
    ):
        ax2.text(0.6, 2.1 - i * 0.35, line, ha="left", va="center", fontsize=10.5, color="#0f172a")

    fig.savefig(OUT, bbox_inches="tight", facecolor="white", pad_inches=0.25)
    plt.close()
    print("SAVED", OUT)


if __name__ == "__main__":
    main()
