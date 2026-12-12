# -*- coding: utf-8 -*-
"""Buat flowchart_all.docx — semua flowchart sebagai Shape di Drawing Canvas (editable).

Cara edit di Word: klik canvas/kotak → tab Shape Format.
"""
from __future__ import annotations

import time
from pathlib import Path

import win32com.client as win32

OUT = Path(__file__).resolve().parent / "flowchart_all.docx"

MSO_RECT = 1
MSO_ROUNDED = 5
MSO_RIGHT_ARROW = 33
WD_ALIGN_CENTER = 1
WD_ALIGN_LEFT = 0
WD_BREAK_PAGE = 7
WD_LINE_SOLID = 1


def style_text(tr, *, size=9, bold=True, align=WD_ALIGN_CENTER):
    tr.Font.Name = "Calibri"
    tr.Font.Size = size
    tr.Font.Bold = bold
    tr.Font.Color = 0x000000
    tr.ParagraphFormat.Alignment = align


def style_box(sh, *, size=9, bold=True):
    sh.Fill.Solid()
    sh.Fill.ForeColor.RGB = 0xFFFFFF
    sh.Line.ForeColor.RGB = 0x000000
    sh.Line.Weight = 1.25
    sh.Line.Visible = True
    tf = sh.TextFrame
    tf.WordWrap = True
    tf.MarginLeft = 4
    tf.MarginRight = 4
    tf.MarginTop = 3
    tf.MarginBottom = 3
    try:
        tf.VerticalAnchor = 3  # middle
    except Exception:
        pass
    style_text(tf.TextRange, size=size, bold=bold)


def add_box(canvas, left, top, width, height, text, *, rounded=False, size=9, bold=True):
    kind = MSO_ROUNDED if rounded else MSO_RECT
    sh = canvas.CanvasItems.AddShape(kind, left, top, width, height)
    sh.TextFrame.TextRange.Text = text
    style_box(sh, size=size, bold=bold)
    return sh


def add_arrow(canvas, left, top, width=16, height=11):
    sh = canvas.CanvasItems.AddShape(MSO_RIGHT_ARROW, left, top, width, height)
    sh.Fill.Solid()
    sh.Fill.ForeColor.RGB = 0x000000
    sh.Line.ForeColor.RGB = 0x000000
    return sh


def add_line(canvas, x1, y1, x2, y2):
    ln = canvas.CanvasItems.AddLine(x1, y1, x2, y2)
    ln.Line.ForeColor.RGB = 0x000000
    ln.Line.Weight = 1.15
    try:
        ln.Line.EndArrowheadStyle = 2
    except Exception:
        pass
    return ln


def heading(doc, text, size=14):
    p = doc.Paragraphs.Add()
    rng = p.Range
    rng.Text = text + "\r"
    rng.Font.Name = "Times New Roman"
    rng.Font.Size = size
    rng.Font.Bold = True
    rng.ParagraphFormat.Alignment = WD_ALIGN_CENTER
    rng.ParagraphFormat.SpaceAfter = 6
    return p


def note(doc, text):
    p = doc.Paragraphs.Add()
    rng = p.Range
    rng.Text = text + "\r"
    rng.Font.Name = "Times New Roman"
    rng.Font.Size = 10
    rng.Font.Italic = True
    rng.Font.Bold = False
    rng.ParagraphFormat.Alignment = WD_ALIGN_CENTER
    rng.ParagraphFormat.SpaceAfter = 12
    return p


def body(doc, text):
    p = doc.Paragraphs.Add()
    rng = p.Range
    rng.Text = text + "\r"
    rng.Font.Name = "Times New Roman"
    rng.Font.Size = 11
    rng.Font.Bold = False
    rng.Font.Italic = False
    rng.ParagraphFormat.Alignment = WD_ALIGN_LEFT
    rng.ParagraphFormat.SpaceAfter = 8
    return p


def page_break(doc):
    doc.Paragraphs.Add().Range.InsertBreak(WD_BREAK_PAGE)


def place_canvas(doc, width_pt, height_pt):
    """Sisip canvas di posisi selection; wrap top-bottom agar tidak menabrak teks."""
    # sisip paragraf kosong sebagai jangkar
    p = doc.Paragraphs.Add()
    p.Range.Select()
    sel = doc.Application.Selection
    # posisi relatif halaman
    try:
        left = float(sel.Information(5))
        top = float(sel.Information(6))
    except Exception:
        left, top = 72.0, 120.0
    if left < 50:
        left = 70.0
    if top < 50:
        top = 120.0
    # margin kanan A4 ~ 595pt lebar; konten ~ left 4cm
    max_w = 500.0
    if width_pt > max_w:
        width_pt = max_w
    canvas = doc.Shapes.AddCanvas(left, top + 6, width_pt, height_pt)
    try:
        canvas.WrapFormat.Type = 4  # wdWrapTopBottom
        canvas.WrapFormat.AllowOverlap = False
    except Exception:
        pass
    # Penahan ruang: cukup 1–2 paragraf, jangan terlalu banyak (cegah halaman kosong)
    spacer = doc.Paragraphs.Add()
    lines = max(2, min(8, int(height_pt / 80) + 1))
    spacer.Range.Text = ("\r" * lines)
    return canvas


def build_flow_konsep(doc):
    heading(doc, "Gambar 2 — Alur konseptual dari sinyal sensor menuju skor anomali")
    body(
        doc,
        "Alur konseptual conditional monitoring. Editable: klik kotak → Shape Format.",
    )
    labels = [
        "Sinyal\ngetaran / suhu / arus",
        "Jendela\nwaktu",
        "Fitur RMS, kurtosis,\nsuhu, arus",
        "Skor / keputusan\nanomali",
    ]
    n = len(labels)
    box_w, box_h, gap, arr_w = 105.0, 58.0, 22.0, 16.0
    canvas_w = 20 + n * box_w + (n - 1) * gap
    canvas_h = 100.0
    canvas = place_canvas(doc, canvas_w, canvas_h)
    y = 18.0
    x = 12.0
    for i, lab in enumerate(labels):
        add_box(canvas, x, y, box_w, box_h, lab, rounded=True, size=9, bold=True)
        if i < n - 1:
            add_arrow(canvas, x + box_w + (gap - arr_w) / 2, y + (box_h - 11) / 2, arr_w, 11)
        x += box_w + gap
    note(doc, "Catatan: bukan objek perancangan IoT/Android.")


def build_flow_sensor(doc):
    heading(doc, "Gambar 4 — Alur pemrosesan data sensor menuju skor anomali")
    body(doc, "Alur teknis perekaman hingga skor anomali. Editable lewat Shape Format.")
    labels = ["Sensor", "CSV\nmicroSD", "Jendela", "Fitur X", "Model AD", "Skor\nanomali"]
    n = len(labels)
    box_w, box_h, gap, arr_w = 72.0, 50.0, 18.0, 14.0
    canvas_w = 16 + n * box_w + (n - 1) * gap
    canvas_h = 90.0
    canvas = place_canvas(doc, min(canvas_w, 500), canvas_h)
    y = 16.0
    x = 10.0
    for i, lab in enumerate(labels):
        add_box(canvas, x, y, box_w, box_h, lab, rounded=False, size=9, bold=True)
        if i < n - 1:
            add_arrow(canvas, x + box_w + (gap - arr_w) / 2, y + (box_h - 10) / 2, arr_w, 10)
        x += box_w + gap
    note(doc, "Alur sensor menuju skor anomali.")


def build_flow_penelitian(doc):
    heading(doc, "Gambar 3 — Diagram alir tahapan penelitian")
    body(
        doc,
        "Diagram hierarki metodologi deteksi anomali (gaya cabang paralel). "
        "Editable: klik canvas atau kotak → Shape Format.",
    )
    # Canvas kompak agar muat ~1 halaman konten
    W, H = 500.0, 540.0
    canvas = place_canvas(doc, W, H)

    # Row 1 — 3 sumber data
    w1, h1, g1 = 152.0, 78.0, 10.0
    x0 = 12.0
    y1 = 8.0
    data = [
        "Data empiris meja uji\r• Gearbox 60 W (RIG01)\r• Getaran, suhu, V/I/P\r• Normal + induksi\r• CSV berstempel waktu",
        "Data publik pendukung\r• FEMTO-PRONOSTIA\r• Getaran bearing RTF\r• Awal = normal\r• Akhir = anomali",
        "Log kerusakan (opsional)\r• Event anonim\r• Contoh weak label\r• Tidak merge mentah\r  ke CSV sensor",
    ]
    row1 = []
    for i, txt in enumerate(data):
        x = x0 + i * (w1 + g1)
        sh = add_box(canvas, x, y1, w1, h1, txt, rounded=False, size=7.5, bold=False)
        row1.append((x + w1 / 2, y1 + h1, sh))

    # Row 2 — penyiapan
    y2 = y1 + h1 + 28
    w2 = 3 * w1 + 2 * g1
    prep = (
        "Penyiapan data, protokol, dan fitur multimodal\r"
        "• Sinkronisasi waktu; jendela sinyal; cek kelengkapan\r"
        "• Fitur RMS, kurtosis, suhu, V/I/P, setpoint (X terpisah dari Y)\r"
        "• Split kronologis; skala hanya dari data latih\r"
        "• Protokol normal vs induksi anomali"
    )
    add_box(canvas, x0, y2, w2, 82, prep, rounded=False, size=7.5, bold=False)
    for cx, bottom, _ in row1:
        add_line(canvas, cx, bottom, cx, y2)
        add_line(canvas, cx, y2, x0 + w2 / 2, y2)

    # Row 3 — 5 lengan
    y3 = y2 + 82 + 32
    w3, h3, g3 = 90.0, 98.0, 8.0
    arms = [
        "Lengan 1 — Baseline\r• Ambang RMS–kurtosis\r• Rule / unsupervised\r• Interpretabel",
        "Lengan 2 — IF/OCSVM\r• Isolation Forest\r• Tabular multimodal\r• Opsi OCSVM",
        "Lengan 3 — AE/LSTM-AE\r• Latih data sehat\r• Galat rekonstruksi\r• Jendela sekuens",
        "Lengan 4 — XGBoost/RF\r• Supervised (label)\r• Pembanding berlabel\r• Fitur tabular sama",
        "Lengan 5 — Weak label\r• Opsional bimbingan\r• Interval pola log\r• Semi-supervised",
    ]
    total_arms = 5 * w3 + 4 * g3
    xa0 = x0 + (w2 - total_arms) / 2
    arm_cx = []
    y_dist = y2 + 82 + 14
    add_line(canvas, x0 + w2 / 2, y2 + 82, x0 + w2 / 2, y_dist)
    add_line(canvas, xa0 + w3 / 2, y_dist, xa0 + total_arms - w3 / 2, y_dist)
    for i, txt in enumerate(arms):
        x = xa0 + i * (w3 + g3)
        add_box(canvas, x, y3, w3, h3, txt, rounded=False, size=7, bold=False)
        cx = x + w3 / 2
        arm_cx.append(cx)
        add_line(canvas, cx, y_dist, cx, y3)

    # Row 4 — evaluasi
    y4 = y3 + h3 + 28
    ev = (
        "Evaluasi deteksi anomali (fitur, split, metrik sama antar lengan)\r"
        "• ROC-AUC, PR-AUC, precision, recall, F1, FPR\r"
        "• Latensi deteksi pada meja uji\r"
        "• FEMTO pendukung; RMSE/RUL bukan metrik utama"
    )
    add_box(canvas, x0, y4, w2, 70, ev, rounded=False, size=7.5, bold=False)
    y_merge = y3 + h3 + 12
    add_line(canvas, arm_cx[0], y_merge, arm_cx[-1], y_merge)
    for cx in arm_cx:
        add_line(canvas, cx, y3 + h3, cx, y_merge)
    add_line(canvas, x0 + w2 / 2, y_merge, x0 + w2 / 2, y4)

    # Row 5 — gate
    y5 = y4 + 70 + 22
    gate = (
        "Gate bimbingan, analisis banding, dan simpulan\r"
        "• Tabel metrik + bukti CSV kepada pembimbing\r"
        "• Ablation fitur bila relevan; RUL sebagai kerja lanjutan"
    )
    add_box(canvas, x0, y5, w2, 58, gate, rounded=False, size=7.5, bold=False)
    add_line(canvas, x0 + w2 / 2, y4 + 70, x0 + w2 / 2, y5)

    note(doc, "Rincian prosedur: Subbab 3.1–3.7 pada proposal.")


def main() -> int:
    if OUT.exists():
        try:
            OUT.unlink()
        except PermissionError:
            raise SystemExit(f"Tutup dulu file yang terbuka: {OUT}")

    word = win32.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        doc = word.Documents.Add()
        # halaman & margin mirip proposal
        for sec in doc.Sections:
            sec.PageSetup.PageWidth = 595.3  # A4
            sec.PageSetup.PageHeight = 841.9
            sec.PageSetup.LeftMargin = 72    # 1"
            sec.PageSetup.RightMargin = 72
            sec.PageSetup.TopMargin = 72
            sec.PageSetup.BottomMargin = 72

        # Hapus paragraf default kosong berlebih
        heading(doc, "FLOWCHART PROPOSAL — EDITABLE (Microsoft Word Shapes)")
        body(
            doc,
            "File ini memuat seluruh flowchart proposal dalam bentuk Drawing Canvas + Shape. "
            "Cara edit: klik objek → tab Shape Format (warna, garis, teks, ukuran). "
            "Gambar 1 (grafik RMS/arus) tetap berupa plot di file proposal, bukan flowchart.",
        )

        page_break(doc)
        build_flow_konsep(doc)

        page_break(doc)
        build_flow_penelitian(doc)

        page_break(doc)
        build_flow_sensor(doc)

        # pastikan modern docx
        try:
            if int(doc.CompatibilityMode) < 15:
                doc.Convert()
        except Exception:
            pass

        n = int(doc.Shapes.Count)
        doc.SaveAs(str(OUT))
        doc.Close(True)
        print("SAVED", OUT)
        print("canvases/shapes", n)
        return 0
    finally:
        try:
            word.Quit()
        except Exception:
            pass


if __name__ == "__main__":
    raise SystemExit(main())
