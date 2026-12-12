# -*- coding: utf-8 -*-
"""Sisip flowchart editable (Insert → Shapes) menggantikan placeholder PNG.

Gaya seragam: kotak putih, garis hitam, panah kanan, font Calibri.
Objek dapat dipilih/diedit lewat tab Shape Format di Word.
"""
from __future__ import annotations

import shutil
import time
from pathlib import Path

import win32com.client as win32

DOC = Path(__file__).resolve().parent / "Proposal_Christopher_M0501252075_Rev01.docx"
WORK = Path(r"C:\temp\prop_rev01_flow.docx")

# msoAutoShapeType
MSO_RECT = 1
MSO_ROUNDED = 5
MSO_RIGHT_ARROW = 33
# Wrap
WD_WRAP_SQUARE = 0
WD_WRAP_TOP_BOTTOM = 4
# Position
WD_REL_MARGIN = 0
WD_REL_PAGE = 1


def find_range(doc, text: str):
    rng = doc.Content
    f = rng.Find
    f.ClearFormatting()
    f.Text = text
    f.Forward = True
    f.Wrap = 0
    f.MatchCase = True
    if f.Execute():
        return rng
    return None


def style_box(shape, *, font_size=9, bold=True):
    shape.Fill.Solid()
    shape.Fill.ForeColor.RGB = 0xFFFFFF
    shape.Line.ForeColor.RGB = 0x000000
    shape.Line.Weight = 1.25
    tf = shape.TextFrame
    tf.MarginLeft = 4
    tf.MarginRight = 4
    tf.MarginTop = 3
    tf.MarginBottom = 3
    tf.WordWrap = True
    tr = tf.TextRange
    tr.Font.Name = "Calibri"
    tr.Font.Size = font_size
    tr.Font.Bold = bold
    tr.Font.Color = 0x000000
    tr.ParagraphFormat.Alignment = 1  # center
    try:
        shape.TextFrame.VerticalAnchor = 3  # msoAnchorMiddle
    except Exception:
        pass


def style_arrow(shape):
    shape.Fill.Solid()
    shape.Fill.ForeColor.RGB = 0x000000
    shape.Line.ForeColor.RGB = 0x000000
    shape.Line.Weight = 0.75


def add_box(doc, left, top, width, height, text, *, rounded=False, font_size=9, bold=True):
    kind = MSO_ROUNDED if rounded else MSO_RECT
    sh = doc.Shapes.AddShape(kind, left, top, width, height)
    sh.TextFrame.TextRange.Text = text
    style_box(sh, font_size=font_size, bold=bold)
    sh.WrapFormat.Type = WD_WRAP_SQUARE
    return sh


def add_arrow(doc, left, top, width=14, height=10):
    sh = doc.Shapes.AddShape(MSO_RIGHT_ARROW, left, top, width, height)
    style_arrow(sh)
    sh.WrapFormat.Type = WD_WRAP_SQUARE
    return sh


def add_line(doc, x1, y1, x2, y2):
    # AddLine(BeginX, BeginY, EndX, EndY)
    ln = doc.Shapes.AddLine(x1, y1, x2, y2)
    ln.Line.ForeColor.RGB = 0x000000
    ln.Line.Weight = 1.1
    try:
        ln.Line.EndArrowheadStyle = 2  # msoArrowheadTriangle
    except Exception:
        pass
    ln.WrapFormat.Type = WD_WRAP_SQUARE
    return ln


def page_anchor_pts(doc, marker: str):
    rng = find_range(doc, marker)
    if rng is None:
        raise RuntimeError(f"marker tidak ada: {marker}")
    rng.Select()
    # posisi relatif halaman (points)
    left = float(rng.Information(5))  # wdHorizontalPositionRelativeToPage? 
    # 1=wdHorizontalPositionRelativeToPage in some versions; use Selection
    sel = doc.Application.Selection
    # Clear marker text first leaving empty para as anchor
    rng.Text = ""
    # Get insertion point coords
    # After delete, selection at empty para
    try:
        left = float(sel.Information(5))  # wdHorizontalPositionRelativeToPage = 5? 
        top = float(sel.Information(6))   # wdVerticalPositionRelativeToPage = 6?
    except Exception:
        left, top = 70.0, 200.0
    # Fallback sane margins (A4 content ~ left 4cm=113pt)
    if left < 40:
        left = 70.0
    if top < 40:
        top = 180.0
    return sel, left, top


def group_shapes(doc, shapes):
    if len(shapes) < 2:
        return shapes[0] if shapes else None
    names = []
    for i, sh in enumerate(shapes):
        # Samakan properti agar Group diizinkan Word
        try:
            sh.WrapFormat.Type = 3  # wdWrapNone / behind-ish floating
        except Exception:
            pass
        try:
            sh.RelativeHorizontalPosition = 1  # page
            sh.RelativeVerticalPosition = 1
        except Exception:
            pass
        sh.Name = f"FlowTmp{i}_{id(sh) % 100000}"
        names.append(sh.Name)
    try:
        rng = doc.Shapes.Range(names)
        grouped = rng.Group()
        try:
            grouped.WrapFormat.Type = WD_WRAP_TOP_BOTTOM
            grouped.WrapFormat.AllowOverlap = False
        except Exception:
            pass
        print(f"  grouped {len(names)} shapes")
        return grouped
    except Exception as exc:
        print("  group warn:", exc)
        # tetap editable sebagai shape terpisah
        return shapes[0]


def build_linear(doc, marker: str, labels: list[str], *, rounded=True, note: str | None = None):
    sel, left0, top0 = page_anchor_pts(doc, marker)
    # layout
    n = len(labels)
    box_w = 78.0
    box_h = 42.0
    gap = 18.0
    arrow_w = 12.0
    total_w = n * box_w + (n - 1) * gap
    # center in content width ~450pt
    content_w = 450.0
    left = left0
    if total_w < content_w:
        left = left0  # keep left margin of text
    top = top0 + 6
    shapes = []
    x = left
    for i, lab in enumerate(labels):
        shapes.append(
            add_box(doc, x, top, box_w, box_h, lab, rounded=rounded, font_size=9, bold=True)
        )
        if i < n - 1:
            ax = x + box_w + (gap - arrow_w) / 2
            ay = top + (box_h - 10) / 2
            shapes.append(add_arrow(doc, ax, ay, arrow_w, 10))
        x += box_w + gap
    if note:
        note_sh = add_box(
            doc,
            left,
            top + box_h + 8,
            total_w,
            22,
            note,
            rounded=False,
            font_size=8,
            bold=False,
        )
        # make note borderless look
        note_sh.Line.Visible = False
        note_sh.Fill.Visible = False
        shapes.append(note_sh)
    g = group_shapes(doc, shapes)
    print(f"  linear {marker}: {n} boxes")
    return g


def build_research_flow(doc, marker: str):
    """Diagram alir Bab III — hierarki editable (Shapes)."""
    sel, left0, top0 = page_anchor_pts(doc, marker)
    left = left0
    top = top0 + 4
    shapes = []

    # Row 1: 3 data boxes
    w1, h1 = 140.0, 72.0
    g1 = 8.0
    data = [
        "Data empiris meja uji\n• Gearbox 60 W (RIG01)\n• Getaran, suhu, V/I/P\n• Normal + induksi\n• CSV berstempel waktu",
        "Data publik pendukung\n• FEMTO-PRONOSTIA\n• Getaran bearing RTF\n• Awal=normal;\n  akhir=anomali",
        "Log kerusakan (opsional)\n• Event anonim\n• Contoh weak label\n• Tidak merge mentah\n  ke CSV sensor",
    ]
    row1 = []
    for i, txt in enumerate(data):
        x = left + i * (w1 + g1)
        sh = add_box(doc, x, top, w1, h1, txt, rounded=False, font_size=7.5, bold=False)
        # bold first line by leaving as is — TextFrame can't easily mixed; keep all regular, title via uppercase trick
        shapes.append(sh)
        row1.append(sh)

    # Row 2: prep
    top2 = top + h1 + 28
    w2 = 3 * w1 + 2 * g1
    prep_txt = (
        "Penyiapan data, protokol, dan fitur multimodal\n"
        "• Sinkronisasi waktu; jendela sinyal; cek kelengkapan\n"
        "• Fitur RMS, kurtosis, suhu, V/I/P, setpoint (X ≠ Y)\n"
        "• Split kronologis; skala hanya dari data latih\n"
        "• Protokol normal vs induksi anomali"
    )
    prep = add_box(doc, left, top2, w2, 78, prep_txt, rounded=False, font_size=7.5, bold=False)
    shapes.append(prep)

    # connectors row1 -> prep
    for sh in row1:
        cx = sh.Left + sh.Width / 2
        shapes.append(add_line(doc, cx, sh.Top + sh.Height, cx, top2))

    # Row 3: 5 arms
    top3 = top2 + 78 + 28
    w3, h3 = 84.0, 96.0
    g3 = 6.0
    arms = [
        "Lengan 1 — Baseline\n• Ambang RMS–kurtosis\n• Rule / unsupervised\n• Interpretabel",
        "Lengan 2 — IF/OCSVM\n• Isolation Forest\n• Tabular multimodal\n• Opsi OCSVM",
        "Lengan 3 — AE/LSTM-AE\n• Latih data sehat\n• Galat rekonstruksi\n• Jendela sekuens",
        "Lengan 4 — XGBoost/RF\n• Supervised (label)\n• Pembanding berlabel\n• Fitur tabular sama",
        "Lengan 5 — Weak label\n• Opsional bimbingan\n• Interval pola log\n• Semi-supervised",
    ]
    # center 5 arms under prep width
    total_arms = 5 * w3 + 4 * g3
    x0 = left + (w2 - total_arms) / 2
    arm_shapes = []
    for i, txt in enumerate(arms):
        x = x0 + i * (w3 + g3)
        sh = add_box(doc, x, top3, w3, h3, txt, rounded=False, font_size=7, bold=False)
        shapes.append(sh)
        arm_shapes.append(sh)

    # distribute line prep -> arms
    y_dist = top2 + 78 + 12
    shapes.append(add_line(doc, left + w2 / 2, top2 + 78, left + w2 / 2, y_dist))
    shapes.append(add_line(doc, arm_shapes[0].Left + w3 / 2, y_dist, arm_shapes[-1].Left + w3 / 2, y_dist))
    for sh in arm_shapes:
        cx = sh.Left + sh.Width / 2
        shapes.append(add_line(doc, cx, y_dist, cx, top3))

    # Row 4: evaluasi
    top4 = top3 + h3 + 28
    eval_txt = (
        "Evaluasi deteksi anomali (fitur, split, metrik sama antar lengan)\n"
        "• ROC-AUC, PR-AUC, precision, recall, F1, FPR\n"
        "• Latensi deteksi pada meja uji\n"
        "• FEMTO pendukung; RMSE/RUL bukan metrik utama"
    )
    ev = add_box(doc, left, top4, w2, 70, eval_txt, rounded=False, font_size=7.5, bold=False)
    shapes.append(ev)
    y_merge = top3 + h3 + 12
    shapes.append(add_line(doc, arm_shapes[0].Left + w3 / 2, y_merge, arm_shapes[-1].Left + w3 / 2, y_merge))
    for sh in arm_shapes:
        cx = sh.Left + sh.Width / 2
        shapes.append(add_line(doc, cx, sh.Top + sh.Height, cx, y_merge))
    shapes.append(add_line(doc, left + w2 / 2, y_merge, left + w2 / 2, top4))

    # Row 5: gate
    top5 = top4 + 70 + 24
    gate_txt = (
        "Gate bimbingan, analisis banding, dan simpulan\n"
        "• Tabel metrik + bukti CSV kepada pembimbing\n"
        "• Ablation fitur bila relevan; RUL sebagai kerja lanjutan"
    )
    gt = add_box(doc, left, top5, w2, 58, gate_txt, rounded=False, font_size=7.5, bold=False)
    shapes.append(gt)
    shapes.append(add_line(doc, left + w2 / 2, top4 + 70, left + w2 / 2, top5))

    g = group_shapes(doc, shapes)
    print("  research flow", marker)
    return g


def open_doc(word, path: Path):
    last = None
    for i in range(6):
        try:
            return word.Documents.Open(str(path), False, False, False)
        except Exception as exc:
            last = exc
            time.sleep(1.2)
    raise RuntimeError(last)


def main() -> int:
    if not DOC.exists():
        raise SystemExit(f"missing {DOC}")
    WORK.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(DOC, WORK)
    word = win32.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        doc = open_doc(word, WORK)
        # Keluar dari Compatibility Mode bila aktif
        try:
            if int(doc.CompatibilityMode) < 15:
                doc.Convert()
                print("converted from compatibility mode")
        except Exception as exc:
            print("convert skip:", exc)

        print("shapes before", doc.Shapes.Count)
        build_linear(
            doc,
            "<<FLOW_BAB2_KONSEP>>",
            [
                "Sinyal\ngetaran/suhu/arus",
                "Jendela\nwaktu",
                "Fitur RMS,\nkurtosis,\nsuhu, arus",
                "Skor /\nkeputusan\nanomali",
            ],
            rounded=True,
            note="Alur konseptual conditional monitoring (bukan objek perancangan IoT/Android)",
        )
        build_research_flow(doc, "<<FLOW_BAB3_ALIR>>")
        build_linear(
            doc,
            "<<FLOW_BAB3_SENSOR>>",
            ["Sensor", "CSV\nmicroSD", "Jendela", "Fitur X", "Model AD", "Skor\nanomali"],
            rounded=False,
            note="Alur sensor menuju skor anomali",
        )

        for m in ("<<FLOW_BAB2_KONSEP>>", "<<FLOW_BAB3_ALIR>>", "<<FLOW_BAB3_SENSOR>>"):
            if m in doc.Content.Text:
                raise RuntimeError(f"marker tersisa: {m}")

        print("shapes after", doc.Shapes.Count)
        doc.Save()
        doc.Close(True)
        shutil.copy2(WORK, DOC)
        print("OK", DOC)
        return 0
    finally:
        try:
            word.Quit()
        except Exception:
            pass


if __name__ == "__main__":
    raise SystemExit(main())
