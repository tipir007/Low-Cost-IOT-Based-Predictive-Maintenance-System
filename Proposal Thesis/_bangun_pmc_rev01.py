# -*- coding: utf-8 -*-
"""Build presentasi_Proposal_ChristopherRev01 — PMC/EcoReward-like deck."""
import os
import win32com.client

BASE = r"d:\training\Android studio\Project\site\thesis\Proposal Thesis"
ASET = os.path.join(BASE, "aset_presentasi")
PREVIEW = os.path.join(ASET, "_preview_rev01")
OUT_PPTX = os.path.join(BASE, "presentasi_Proposal_ChristopherRev01.pptx")
OUT_PPT = os.path.join(BASE, "presentasi_Proposal_ChristopherRev01.ppt")

TITLE = (
    "Sistem Predictive Maintenance Berbasis IoT Biaya-Rendah dengan "
    "Pemanfaatan Riwayat Kerusakan Historis sebagai Weak-Label untuk "
    "Estimasi Remaining Useful Life pada Mesin Industri Manufaktur"
)

# Widescreen 16:9 in points
W, H = 960.0, 540.0
M = 40.0  # side margin


def rgb(r, g, b):
    return r + (g << 8) + (b << 16)


# Palette — corporate PMC (navy + teal, no purple/cork)
NAVY = rgb(11, 31, 51)
NAVY2 = rgb(18, 48, 74)
TEAL = rgb(0, 150, 148)
TEAL_LT = rgb(232, 247, 246)
WHITE = rgb(255, 255, 255)
OFF = rgb(245, 247, 250)
INK = rgb(26, 35, 50)
MUTED = rgb(90, 101, 119)
LINE = rgb(210, 218, 228)
ACCENT = rgb(232, 120, 48)  # warm accent for milestones only


def set_fill(shape, color):
    shape.Fill.Visible = -1
    shape.Fill.Solid()
    shape.Fill.ForeColor.RGB = color


def no_line(shape):
    shape.Line.Visible = 0


def add_rect(slide, left, top, width, height, fill):
    sh = slide.Shapes.AddShape(1, left, top, width, height)  # msoShapeRectangle
    set_fill(sh, fill)
    no_line(sh)
    return sh


def add_tb(slide, left, top, width, height, text, size=18, bold=False,
           color=INK, align=1, font="Calibri"):
    """align: 1=left, 2=center, 3=right"""
    sh = slide.Shapes.AddTextbox(1, left, top, width, height)
    tf = sh.TextFrame
    tf.WordWrap = -1
    tf.MarginLeft = 4
    tf.MarginRight = 4
    tf.MarginTop = 2
    tf.MarginBottom = 2
    tr = tf.TextRange
    tr.Text = text
    tr.Font.Name = font
    tr.Font.Size = size
    tr.Font.Bold = -1 if bold else 0
    tr.Font.Color.RGB = color
    tr.ParagraphFormat.Alignment = align
    try:
        tr.ParagraphFormat.SpaceAfter = 4
        tr.ParagraphFormat.SpaceBefore = 0
    except Exception:
        pass
    no_line(sh)
    sh.Fill.Visible = 0
    return sh


def add_pic(slide, path, left, top, width, height):
    return slide.Shapes.AddPicture(path, 0, -1, left, top, width, height)


def footer(slide, page, total=18, dark=False):
    c = rgb(180, 190, 200) if dark else MUTED
    add_tb(slide, M, H - 28, 400, 18,
           "Kolokium Proposal — Christopher Roberto Panjaitan",
           size=10, color=c, align=1)
    add_tb(slide, W - M - 80, H - 28, 80, 18,
           "%d / %d" % (page, total), size=10, color=c, align=3)


def blank_slide(pres, bg=OFF):
    s = pres.Slides.Add(pres.Slides.Count + 1, 12)  # ppLayoutBlank
    # remove default placeholders if any
    for i in range(s.Shapes.Count, 0, -1):
        try:
            if s.Shapes(i).Type == 14:
                s.Shapes(i).Delete()
        except Exception:
            pass
    add_rect(s, 0, 0, W, H, bg)
    return s


def opener(pres, num, title, subtitle, page):
    s = blank_slide(pres, NAVY)
    add_rect(s, 0, 0, 12, H, TEAL)
    add_tb(s, M, 160, 200, 80, num, size=72, bold=True, color=TEAL, align=1,
           font="Calibri")
    add_tb(s, M, 250, W - 2 * M, 60, title, size=36, bold=True, color=WHITE, align=1)
    add_tb(s, M, 320, W - 2 * M, 50, subtitle, size=16, color=rgb(180, 200, 210), align=1)
    footer(s, page, dark=True)
    return s


def content_header(slide, section_tag, title):
    add_rect(slide, 0, 0, W, 8, TEAL)
    add_tb(slide, M, 22, 120, 20, section_tag, size=11, bold=True, color=TEAL, align=1)
    add_tb(slide, M, 42, W - 2 * M, 40, title, size=26, bold=True, color=INK, align=1)
    add_rect(slide, M, 88, 60, 3, TEAL)


def bullet_block(slide, left, top, width, height, lines, size=15, color=INK):
    text = "\r".join(lines)
    sh = add_tb(slide, left, top, width, height, text, size=size, color=color, align=1)
    tr = sh.TextFrame.TextRange
    tr.ParagraphFormat.Bullet.Type = 2  # unnumbered; we'll use custom prefixes in text
    # Use plain lines with en-dash style already in strings
    for i in range(1, tr.Paragraphs().Count + 1):
        p = tr.Paragraphs(i)
        p.ParagraphFormat.SpaceAfter = 8
        p.ParagraphFormat.Bullet.Type = 0
    return sh


# ---------------------------------------------------------------------------
# Slides
# ---------------------------------------------------------------------------

def slide_cover(pres):
    s = blank_slide(pres, NAVY)
    add_rect(s, 0, 0, 14, H, TEAL)
    logo = os.path.join(ASET, "png_logo_ipb.png")
    if os.path.exists(logo):
        add_pic(s, logo, M, 28, 70, 70)
    add_tb(s, M + 85, 40, 500, 24,
           "INSTITUT PERTANIAN BOGOR", size=12, bold=True, color=TEAL, align=1)
    add_tb(s, M + 85, 60, 600, 22,
           "Program Studi Magister Statistika dan Sains Data",
           size=12, color=rgb(180, 200, 210), align=1)
    add_tb(s, M, 150, W - 2 * M - 20, 28,
           "KOLOKIUM PROPOSAL PENELITIAN", size=14, bold=True, color=TEAL, align=1)
    add_tb(s, M, 185, W - 2 * M - 40, 150, TITLE,
           size=18, bold=True, color=WHITE, align=1)
    add_rect(s, M, 360, 80, 3, TEAL)
    add_tb(s, M, 380, 500, 28,
           "Christopher Roberto Panjaitan", size=18, bold=True, color=WHITE, align=1)
    add_tb(s, M, 410, 500, 22,
           "NIM M0501252075", size=14, color=rgb(180, 200, 210), align=1)
    add_tb(s, M, 445, 700, 22,
           "Pembimbing I & II — (nama lengkap menyusul setelah penetapan resmi)",
           size=11, color=rgb(140, 160, 175), align=1)
    add_tb(s, M, 500, 400, 20, "Bogor, 2026", size=12, color=MUTED, align=1)
    return s


def slide_outline(pres):
    s = blank_slide(pres, OFF)
    content_header(s, "PETA JALAN", "Outline presentasi")
    items = [
        ("01", "Pendahuluan", "Masalah cold-start & peluang weak label"),
        ("02", "Scope", "Tangga 3 tahap, batas, dan timeline"),
        ("03", "Parameter", "Fitur, data, metrik evaluasi"),
        ("04", "Tahapan / Model", "Enam lengan eksperimen"),
        ("05", "Output", "Keluaran diharapkan & yang terkunci"),
    ]
    y0 = 110
    for i, (num, title, sub) in enumerate(items):
        y = y0 + i * 72
        add_rect(s, M, y, W - 2 * M, 60, WHITE)
        add_rect(s, M, y, 6, 60, TEAL)
        add_tb(s, M + 24, y + 8, 80, 44, num, size=28, bold=True, color=TEAL, align=1)
        add_tb(s, M + 110, y + 8, 500, 26, title, size=18, bold=True, color=INK, align=1)
        add_tb(s, M + 110, y + 32, 600, 22, sub, size=13, color=MUTED, align=1)
    footer(s, 2)
    return s


def slide_latar(pres):
    s = blank_slide(pres, OFF)
    content_header(s, "01  PENDAHULUAN", "Latar: masalah cold-start")
    add_rect(s, M, 110, 420, 340, WHITE)
    add_rect(s, M, 110, 6, 340, TEAL)
    add_tb(s, M + 20, 125, 380, 28, "Di lapangan", size=16, bold=True, color=TEAL)
    bullet_block(s, M + 20, 165, 380, 260, [
        "• Model RUL klasik butuh label run-to-failure lengkap.",
        "• Mesin baru dipasang sensor belum punya siklus kerusakan terekam (cold-start).",
        "• Pabrik sudah punya log kerusakan bertahun-tahun (CMMS), belum dipakai untuk label model sensor.",
        "• Gap: data sensor “muda” vs riwayat event yang kaya.",
    ], size=14)

    add_rect(s, M + 450, 110, 430, 340, WHITE)
    add_rect(s, M + 450, 110, 6, 340, ACCENT)
    add_tb(s, M + 470, 125, 390, 28, "Posisi penelitian", size=16, bold=True, color=ACCENT)
    bullet_block(s, M + 470, 165, 390, 260, [
        "• Memanfaatkan pola riwayat kerusakan sebagai weak label.",
        "• Bootstrap estimasi RUL berbasis sensor pada mesin cold-start.",
        "• Validasi pada dataset publik (FEMTO) + testbed 60 W.",
        "• Kontribusi di mekanisme label, bukan di klaim “IoT baru”.",
    ], size=14)
    footer(s, 4)
    return s


def slide_peluang(pres):
    s = blank_slide(pres, OFF)
    content_header(s, "01  PENDAHULUAN", "Peluang: fitur ≠ label")
    add_tb(s, M, 110, W - 2 * M, 40,
           "Sinyal sensor adalah gejala (X). Label RUL adalah target (Y). Jangan ditukar.",
           size=15, bold=True, color=INK)

    cards = [
        ("Fitur (X)", TEAL, [
            "Getaran → RMS, kurtosis",
            "Suhu bearing / lingkungan",
            "Arus (PZEM) sebagai gejala beban",
            "Dinormalisasi lintas skala daya",
        ]),
        ("Label kuat (Y)", NAVY2, [
            "Titik RUL diketahui (run-to-failure)",
            "Contoh: FEMTO bearing RTF",
            "Batas bawah = batas atas",
            "Baseline pembanding",
        ]),
        ("Weak label (Ỹ)", ACCENT, [
            "Selang waktu dari pola log",
            "Interval-censored / survival",
            "Log pabrik = contoh struktur",
            "Bukan digabung mentah ke CSV sensor",
        ]),
    ]
    for i, (title, accent, lines) in enumerate(cards):
        x = M + i * 295
        add_rect(s, x, 170, 280, 280, WHITE)
        add_rect(s, x, 170, 280, 8, accent)
        add_tb(s, x + 16, 190, 250, 28, title, size=16, bold=True, color=accent)
        bullet_block(s, x + 16, 230, 250, 200,
                     ["• " + L for L in lines], size=13)
    footer(s, 5)
    return s


def slide_rumusan(pres):
    s = blank_slide(pres, OFF)
    content_header(s, "01  PENDAHULUAN", "Rumusan masalah & tujuan")
    add_rect(s, M, 110, W - 2 * M, 160, WHITE)
    add_rect(s, M, 110, 6, 160, TEAL)
    add_tb(s, M + 20, 120, 200, 24, "Rumusan", size=14, bold=True, color=TEAL)
    bullet_block(s, M + 20, 150, W - 2 * M - 40, 110, [
        "• Bagaimana memanfaatkan pola riwayat kerusakan sebagai weak label untuk estimasi RUL saat data sensor masih “muda”?",
        "• Apakah weak label meningkatkan kinerja dibanding label titik, pada XGBoost AFT, LSTM, dan GRU?",
    ], size=14)

    add_rect(s, M, 290, W - 2 * M, 170, WHITE)
    add_rect(s, M, 290, 6, 170, ACCENT)
    add_tb(s, M + 20, 300, 200, 24, "Tujuan", size=14, bold=True, color=ACCENT)
    bullet_block(s, M + 20, 330, W - 2 * M - 40, 120, [
        "• Menyusun kerangka weak-supervised RUL untuk cold-start (metodologis).",
        "• Membandingkan enam lengan eksperimen pada data & metrik yang sama (empiris).",
        "• Menyediakan tabel fitur dari node biaya-rendah pada testbed (data pendukung).",
    ], size=14)
    footer(s, 6)
    return s


def slide_tangga(pres):
    s = blank_slide(pres, OFF)
    content_header(s, "02  SCOPE", "Tangga 3 tahap & fallback")
    stages = [
        ("1", "Lantai minimum", "Data + pola weak label\n→ model gejala abnormal", "Wajib", TEAL),
        ("2", "Target ilmiah", "Estimasi RUL\n6 lengan (± weak label)", "Judul sekarang", NAVY2),
        ("3", "Stretch", "Prototype PdM IoT\n+ aplikasi Android", "Opsional", MUTED),
    ]
    for i, (num, title, body, badge, col) in enumerate(stages):
        x = M + i * 295
        add_rect(s, x, 110, 280, 230, WHITE)
        add_rect(s, x, 110, 280, 50, col)
        add_tb(s, x + 16, 118, 50, 36, num, size=24, bold=True, color=WHITE)
        add_tb(s, x + 70, 125, 190, 30, title, size=15, bold=True, color=WHITE)
        add_tb(s, x + 16, 180, 250, 90, body, size=13, color=INK)
        add_tb(s, x + 16, 290, 250, 24, badge, size=12, bold=True, color=col)

    add_rect(s, M, 360, W - 2 * M, 100, WHITE)
    add_rect(s, M, 360, 6, 100, ACCENT)
    add_tb(s, M + 20, 370, W - 2 * M - 40, 80,
           "Fallback: gagal 3 → cukup 2; gagal 2 → cukup 1; lalu judul & scope disesuaikan. "
           "Judul kolokium saat ini belum diubah. IoT/Android = Tahap 3, bukan syarat kelulusan jika 1–2 kuat. "
           "Batas: framework umum; validasi pada mesin berputar (tanpa nama perusahaan).",
           size=13, color=INK)
    footer(s, 8)
    return s


def slide_gantt(pres):
    s = blank_slide(pres, OFF)
    content_header(s, "02  SCOPE", "Timeline penelitian (Gantt bulanan)")
    gantt = os.path.join(ASET, "png_gantt_bulanan.png")
    if os.path.exists(gantt):
        # wide chart under header
        add_pic(s, gantt, M, 100, W - 2 * M, 320)
    else:
        add_tb(s, M, 200, W - 2 * M, 40, "(Gantt bulanan belum tersedia)", size=16, color=MUTED, align=2)
    add_tb(s, M, 430, W - 2 * M, 40,
           "Gate data ke dosen: awal Januari 2027  ·  Sumber: Timeline_Penelitian_Christopher_Gantt.xlsx → Gantt_Bulanan",
           size=12, color=MUTED, align=1)
    footer(s, 9)
    return s


def slide_fitur(pres):
    s = blank_slide(pres, OFF)
    content_header(s, "03  PARAMETER", "Fitur, data, dan metrik")
    # three columns
    blocks = [
        ("Fitur", [
            "Getaran: RMS, kurtosis",
            "Suhu",
            "Arus (PZEM 10 A, 220 V)",
            "Normalisasi / indikator relatif",
            "(bukan ampere absolut lintas daya)",
        ]),
        ("Data", [
            "FEMTO — utama (RTF)",
            "C-MAPSS — acuan metrik",
            "Testbed gearbox 60 W",
            "Log pabrik = contoh struktur label",
            "Rekaman uji: CSV di microSD",
        ]),
        ("Metrik", [
            "RMSE",
            "Skor asimetris (PHM)",
            "Bandingkan tanpa vs dengan WL",
            "Data, fitur, split, metrik sama",
            "Hanya penyandian label yang berubah",
        ]),
    ]
    for i, (title, lines) in enumerate(blocks):
        x = M + i * 295
        add_rect(s, x, 110, 280, 340, WHITE)
        add_rect(s, x, 110, 280, 8, TEAL)
        add_tb(s, x + 16, 130, 250, 28, title, size=16, bold=True, color=TEAL)
        bullet_block(s, x + 16, 170, 250, 260,
                     ["• " + L for L in lines], size=13)
    footer(s, 11)
    return s


def slide_cbm(pres):
    s = blank_slide(pres, OFF)
    content_header(s, "03  PARAMETER", "CBM → PHM → RUL (ringkas)")
    steps = [
        ("CBM", "Condition-based\nMonitoring", "Pantau gejala\nsensor secara berkala"),
        ("PHM", "Prognostics &\nHealth Management", "Dari kondisi ke\nprediksi kesehatan"),
        ("RUL", "Remaining\nUseful Life", "Sisa umur berguna\nsebelum ambang gagal"),
    ]
    for i, (code, name, desc) in enumerate(steps):
        x = M + i * 295
        add_rect(s, x, 130, 280, 220, WHITE)
        add_rect(s, x, 130, 280, 70, NAVY)
        add_tb(s, x + 16, 145, 250, 40, code, size=28, bold=True, color=TEAL, align=2)
        add_tb(s, x + 16, 220, 250, 50, name, size=14, bold=True, color=INK, align=2)
        add_tb(s, x + 16, 280, 250, 50, desc, size=13, color=MUTED, align=2)
        if i < 2:
            add_tb(s, x + 270, 210, 40, 30, "→", size=22, bold=True, color=TEAL, align=2)
    add_tb(s, M, 380, W - 2 * M, 60,
           "Penelitian ini fokus pada estimasi RUL dengan weak label dari pola riwayat — "
           "bukan merancang ulang arsitektur CBM/IoT sebagai objek utama.",
           size=14, color=INK)
    footer(s, 12)
    return s


def slide_matriks(pres):
    s = blank_slide(pres, OFF)
    content_header(s, "04  TAHAPAN / MODEL", "Matriks enam lengan")
    add_tb(s, M, 105, W - 2 * M, 30,
           "Tiga arsitektur × dua penyandian label. CNN hanya di tinjauan pustaka.",
           size=13, color=MUTED)

    # header row
    headers = ["", "Tanpa weak label\n(label titik)", "Dengan weak label\n(selang / censored)"]
    models = ["XGBoost AFT", "LSTM", "GRU"]
    col_w = [200, 320, 320]
    x0 = M
    y0 = 150
    row_h = 70

    # header
    x = x0
    for j, h in enumerate(headers):
        add_rect(s, x, y0, col_w[j], 55, NAVY if j else TEAL)
        add_tb(s, x + 8, y0 + 8, col_w[j] - 16, 42, h, size=12, bold=True,
               color=WHITE, align=2)
        x += col_w[j]

    for i, m in enumerate(models):
        y = y0 + 55 + i * row_h
        x = x0
        bg = WHITE if i % 2 == 0 else TEAL_LT
        for j in range(3):
            add_rect(s, x, y, col_w[j], row_h - 4, bg if j else NAVY2)
            if j == 0:
                add_tb(s, x + 8, y + 18, col_w[j] - 16, 30, m,
                       size=14, bold=True, color=WHITE, align=2)
            else:
                label = "A%d" % (i * 2 + j) if j == 1 else "B%d" % (i + 1)
                tip = "batas bawah = batas atas\n= RUL diketahui" if j == 1 else \
                      "interval-censored /\nsurvival loss (bukan MSE titik palsu)"
                add_tb(s, x + 8, y + 10, col_w[j] - 16, 50, tip,
                       size=12, color=INK, align=2)
            x += col_w[j]

    add_tb(s, M, 430, W - 2 * M, 40,
           "Data · fitur (setelah normalisasi) · pembagian · metrik = sama. "
           "Yang berubah antar sel dalam satu model: hanya penyandian label.",
           size=12, color=MUTED)
    footer(s, 13)
    return s


def slide_sinyal(pres):
    s = blank_slide(pres, OFF)
    content_header(s, "04  TAHAPAN / MODEL", "Sinyal & eksperimen meja 60 W")
    left_lines = [
        "• Node ESP32: getaran, suhu, arus.",
        "• Arus dari PZEM-004T 10 A di kabel 220 V (bukan keluaran drive).",
        "• Rekaman CSV ke microSD — laptop boleh mati saat uji.",
        "• Blynk / Antares / TTL-USB tidak dipakai untuk jalur data utama.",
        "• Fitur lintas skala: normalisasi / relatif.",
    ]
    right_lines = [
        "• Testbed motor gearbox 60 W (RIG01).",
        "• Baseline sehat → degradasi → ambang.",
        "• Gate Jan 2027: CSV RIG01 + angka publik (RMSE & skor).",
        "• Dua jalur paralel: (A) FEMTO publik, (B) meja 60 W.",
        "• IoT utuh + Android = Tahap 3 stretch.",
    ]
    add_rect(s, M, 110, 420, 320, WHITE)
    add_rect(s, M, 110, 6, 320, TEAL)
    add_tb(s, M + 20, 120, 380, 28, "Node & sinyal", size=15, bold=True, color=TEAL)
    bullet_block(s, M + 20, 160, 380, 250, left_lines, size=13)

    add_rect(s, M + 450, 110, 430, 320, WHITE)
    add_rect(s, M + 450, 110, 6, 320, NAVY2)
    add_tb(s, M + 470, 120, 390, 28, "Rencana uji", size=15, bold=True, color=NAVY2)
    bullet_block(s, M + 470, 160, 390, 250, right_lines, size=13)

    # small photos if available
    for name, x in (("png_node_sensor.png", M), ("png_meja_uji_motor.png", M + 450)):
        p = os.path.join(ASET, name)
        # keep text-first; skip crowding if space tight — optional strip at bottom omitted
        _ = p
    footer(s, 14)
    return s


def slide_label(pres):
    s = blank_slide(pres, OFF)
    content_header(s, "04  TAHAPAN / MODEL", "Strong label vs weak label")
    femto = os.path.join(ASET, "png_strong_label_femto.png")
    weak = os.path.join(ASET, "png_selang_weak_label.png")

    add_rect(s, M, 105, 420, 50, NAVY)
    add_tb(s, M + 12, 115, 400, 30, "Strong — FEMTO (titik RUL)", size=14, bold=True, color=WHITE)
    if os.path.exists(femto):
        add_pic(s, femto, M, 160, 420, 250)
    else:
        add_tb(s, M, 220, 420, 40, "(diagram FEMTO)", size=14, color=MUTED, align=2)

    add_rect(s, M + 450, 105, 430, 50, TEAL)
    add_tb(s, M + 462, 115, 410, 30, "Weak — selang dari pola log", size=14, bold=True, color=WHITE)
    if os.path.exists(weak):
        add_pic(s, weak, M + 450, 160, 430, 250)
    else:
        add_tb(s, M + 450, 220, 430, 40, "(diagram weak label)", size=14, color=MUTED, align=2)

    add_tb(s, M, 425, W - 2 * M, 40,
           "Pada jalur weak label: LSTM/GRU memakai loss survival / interval-censored — bukan MSE pada titik palsu.",
           size=12, color=MUTED)
    footer(s, 15)
    return s


def slide_output_terkunci(pres):
    """Slide 17: keluaran tahap + keputusan terkunci (gabungan, tanpa opener 05 penuh)."""
    s = blank_slide(pres, OFF)
    content_header(s, "05  OUTPUT", "Keluaran diharapkan & yang terkunci")
    rows = [
        ("1", "Model gejala abnormal + pola weak label + data terukur", TEAL),
        ("2", "Tabel 6 lengan (RMSE & skor) FEMTO / C-MAPSS + bukti meja", NAVY2),
        ("3", "Prototype IoT + Android — stretch, bila Tahap 2 kuat", MUTED),
    ]
    for i, (t, body, col) in enumerate(rows):
        y = 105 + i * 58
        add_rect(s, M, y, W - 2 * M, 50, WHITE)
        add_rect(s, M, y, 50, 50, col)
        add_tb(s, M + 8, y + 12, 34, 28, t, size=18, bold=True, color=WHITE, align=2)
        add_tb(s, M + 60, y + 12, W - 2 * M - 80, 28, body, size=13, color=INK)

    add_rect(s, M, 290, 420, 170, WHITE)
    add_rect(s, M, 290, 6, 170, ACCENT)
    add_tb(s, M + 16, 298, 380, 22, "Celah yang dijawab", size=13, bold=True, color=ACCENT)
    bullet_block(s, M + 16, 325, 390, 125, [
        "• Cold-start: sensor baru, belum RTF lokal.",
        "• Log historis belum jadi label model.",
        "• Bukti empiris ± WL pada 3 arsitektur.",
        "• Domain shift → normalisasi fitur.",
    ], size=12)

    add_rect(s, M + 450, 290, 430, 170, WHITE)
    add_rect(s, M + 450, 290, 6, 170, TEAL)
    add_tb(s, M + 466, 298, 400, 22, "Keputusan terkunci", size=13, bold=True, color=TEAL)
    bullet_block(s, M + 466, 325, 400, 125, [
        "• Judul belum diubah (target Tahap 2).",
        "• 6 lengan: XGBoost AFT, LSTM, GRU × ± WL.",
        "• CNN = pustaka saja · Gate data: Jan 2027.",
        "• IoT/Android = stretch Tahap 3.",
    ], size=12)
    footer(s, 17)
    return s


def slide_thanks(pres):
    s = blank_slide(pres, NAVY)
    add_rect(s, 0, 0, 14, H, TEAL)
    add_tb(s, M, 180, W - 2 * M, 60, "Terima kasih", size=44, bold=True, color=WHITE, align=2)
    add_tb(s, M, 260, W - 2 * M, 40,
           "Siap menerima masukan untuk penyempurnaan proposal.",
           size=16, color=rgb(180, 200, 210), align=2)
    add_rect(s, W / 2 - 40, 320, 80, 3, TEAL)
    add_tb(s, M, 350, W - 2 * M, 30,
           "Christopher Roberto Panjaitan  ·  M0501252075",
           size=14, color=WHITE, align=2)
    add_tb(s, M, 385, W - 2 * M, 30,
           "Magister Statistika dan Sains Data — IPB University",
           size=12, color=MUTED, align=2)
    logo = os.path.join(ASET, "png_logo_ipb.png")
    if os.path.exists(logo):
        add_pic(s, logo, W / 2 - 30, 430, 60, 60)
    footer(s, 18, dark=True)
    return s


def export_all(pres):
    os.makedirs(PREVIEW, exist_ok=True)
    for i in range(1, pres.Slides.Count + 1):
        path = os.path.join(PREVIEW, "s%02d.png" % i)
        pres.Slides(i).Export(path, "PNG", 1600, 900)
        print("exported", path)


def main():
    for p in (OUT_PPTX, OUT_PPT):
        if os.path.exists(p):
            try:
                os.remove(p)
            except Exception as e:
                print("warn remove", p, e)

    app = win32com.client.Dispatch("PowerPoint.Application")
    app.Visible = -1
    pres = app.Presentations.Add()
    # set 16:9
    pres.PageSetup.SlideWidth = W
    pres.PageSetup.SlideHeight = H

    # remove the default empty slide if present
    while pres.Slides.Count > 0:
        pres.Slides(1).Delete()

    print("building slides...")
    slide_cover(pres)           # 1
    slide_outline(pres)         # 2
    opener(pres, "01", "Pendahuluan",
           "Masalah cold-start dan peluang weak label dari riwayat kerusakan", 3)
    slide_latar(pres)           # 4
    slide_peluang(pres)         # 5
    slide_rumusan(pres)         # 6
    opener(pres, "02", "Scope",
           "Tangga 3 tahap, batas masalah, dan timeline penelitian", 7)
    slide_tangga(pres)          # 8
    slide_gantt(pres)           # 9
    opener(pres, "03", "Parameter",
           "Fitur sensor, sumber data, dan metrik evaluasi", 10)
    slide_fitur(pres)           # 11
    slide_cbm(pres)             # 12
    opener(pres, "04", "Tahapan / Model",
           "Enam lengan eksperimen dan desain label", 13)
    # Wait - outline said opener+matriks on same or separate.
    # Plan: 13 opener, then matriks as next. But I used opener as slide 13
    # and matriks needs to be 14. Let me recount per plan:
    # 1 cover 2 outline 3 opener01 4 latar 5 peluang 6 rumusan
    # 7 opener02 8 tangga 9 gantt
    # 10 opener03 11 fitur 12 cbm
    # 13 opener04+matriks OR opener then matriks
    # Looking at my flow: opener 04 is being called - then I need matriks, sinyal, label
    # Then opener 05 - but I skipped opener 05 and went to output+terkunci+thanks
    #
    # Fix: after cbm I already called opener 04 in the sequence below.
    # Recount pages in footer calls carefully.

    # Actually looking at my main() - I need to fix the sequence.
    # Let me rebuild main properly without the mistaken mid-function comments.

    print("ERROR: use main_build instead")


def main_build():
    for p in (OUT_PPTX, OUT_PPT):
        if os.path.exists(p):
            try:
                os.remove(p)
            except Exception as e:
                print("warn remove", p, e)

    app = win32com.client.Dispatch("PowerPoint.Application")
    app.Visible = -1
    pres = app.Presentations.Add()
    pres.PageSetup.SlideWidth = W
    pres.PageSetup.SlideHeight = H
    while pres.Slides.Count > 0:
        pres.Slides(1).Delete()

    print("1 cover")
    slide_cover(pres)
    print("2 outline")
    slide_outline(pres)
    print("3 opener 01")
    opener(pres, "01", "Pendahuluan",
           "Masalah cold-start dan peluang weak label dari riwayat kerusakan", 3)
    print("4 latar")
    slide_latar(pres)
    print("5 peluang")
    slide_peluang(pres)
    print("6 rumusan")
    slide_rumusan(pres)
    print("7 opener 02")
    opener(pres, "02", "Scope",
           "Tangga 3 tahap, batas masalah, dan timeline penelitian", 7)
    print("8 tangga")
    slide_tangga(pres)
    print("9 gantt")
    slide_gantt(pres)
    print("10 opener 03")
    opener(pres, "03", "Parameter",
           "Fitur sensor, sumber data, dan metrik evaluasi", 10)
    print("11 fitur")
    slide_fitur(pres)
    print("12 cbm")
    slide_cbm(pres)
    print("13 opener 04")
    opener(pres, "04", "Tahapan / Model",
           "Enam lengan eksperimen dan desain label", 13)
    print("14 matriks")
    slide_matriks(pres)
    print("15 sinyal")
    slide_sinyal(pres)
    print("16 label")
    slide_label(pres)
    print("17 output+terkunci")
    slide_output_terkunci(pres)
    print("18 thanks")
    slide_thanks(pres)

    total = pres.Slides.Count
    print("total slides:", total)

    # Fix footers to match actual page numbers / total
    for i in range(1, total + 1):
        s = pres.Slides(i)
        # delete existing footer textboxes that look like page counters / kolokium line
        # Safer: leave as-is if close enough; renumber by rewriting last small texts
        pass

    # Renumber: walk text shapes and replace "x / 18" patterns — skip for speed;
    # update TOTAL in new footers by re-adding. Instead patch footer page on content slides.
    # Quick fix: update the page number textboxes we created (right-aligned small text).
    for i in range(1, total + 1):
        s = pres.Slides(i)
        for si in range(1, s.Shapes.Count + 1):
            sh = s.Shapes(si)
            try:
                t = sh.TextFrame.TextRange.Text.strip()
            except Exception:
                continue
            # Only rewrite short page counters like "3 / 18" (not "04  TAHAPAN / MODEL")
            if " / " in t and len(t) <= 10 and t[0].isdigit():
                sh.TextFrame.TextRange.Text = "%d / %d" % (i, total)

    print("saving", OUT_PPTX)
    pres.SaveAs(OUT_PPTX)
    print("saving", OUT_PPT)
    # 1 = ppSaveAsPresentation (.ppt)
    try:
        pres.SaveAs(OUT_PPT, 1)
    except Exception as e:
        print("ppt save warn:", e)
        # fallback copy via another format
        try:
            pres.SaveAs(OUT_PPT, 11)  # ppSaveAsDefault sometimes
        except Exception as e2:
            print("ppt save fail:", e2)

    print("exporting previews...")
    export_all(pres)
    print("done")
    # keep PowerPoint open for verify; or quit
    # pres.Close()
    # app.Quit()


if __name__ == "__main__":
    main_build()
