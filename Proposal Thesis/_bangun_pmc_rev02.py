# -*- coding: utf-8 -*-
"""Build presentasi_Proposal_ChristopherRev02 — Bab I + Bab II lengkap, gaya PMC."""
import os
import win32com.client

BASE = r"d:\training\Android studio\Project\site\thesis\Proposal Thesis"
ASET = os.path.join(BASE, "aset_presentasi")
PREVIEW = os.path.join(ASET, "_preview_rev02")
OUT_PPTX = os.path.join(BASE, "presentasi_Proposal_ChristopherRev02.pptx")
OUT_PPT = os.path.join(BASE, "presentasi_Proposal_ChristopherRev02.ppt")

TITLE = (
    "Sistem Predictive Maintenance Berbasis IoT Biaya-Rendah dengan "
    "Pemanfaatan Riwayat Kerusakan Historis sebagai Weak-Label untuk "
    "Estimasi Remaining Useful Life pada Mesin Industri Manufaktur"
)

W, H = 960.0, 540.0
M = 40.0
TOTAL = 30  # updated after build if needed


def rgb(r, g, b):
    return r + (g << 8) + (b << 16)


NAVY = rgb(11, 31, 51)
NAVY2 = rgb(18, 48, 74)
TEAL = rgb(0, 150, 148)
TEAL_LT = rgb(232, 247, 246)
WHITE = rgb(255, 255, 255)
OFF = rgb(245, 247, 250)
INK = rgb(26, 35, 50)
MUTED = rgb(90, 101, 119)
ACCENT = rgb(232, 120, 48)


def set_fill(shape, color):
    shape.Fill.Visible = -1
    shape.Fill.Solid()
    shape.Fill.ForeColor.RGB = color


def no_line(shape):
    shape.Line.Visible = 0


def add_rect(slide, left, top, width, height, fill):
    sh = slide.Shapes.AddShape(1, left, top, width, height)
    set_fill(sh, fill)
    no_line(sh)
    return sh


def add_tb(slide, left, top, width, height, text, size=18, bold=False,
           color=INK, align=1, font="Calibri"):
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
    if not os.path.exists(path):
        add_tb(slide, left, top, width, 30, "(gambar belum ada: %s)" % os.path.basename(path),
               size=11, color=MUTED, align=2)
        return None
    return slide.Shapes.AddPicture(path, 0, -1, left, top, width, height)


def footer(slide, page, total=TOTAL, dark=False):
    c = rgb(180, 190, 200) if dark else MUTED
    add_tb(slide, M, H - 28, 420, 18,
           "Kolokium Proposal — Christopher Roberto Panjaitan",
           size=10, color=c, align=1)
    add_tb(slide, W - M - 90, H - 28, 90, 18,
           "%d / %d" % (page, total), size=10, color=c, align=3)


def blank_slide(pres, bg=OFF):
    s = pres.Slides.Add(pres.Slides.Count + 1, 12)
    for i in range(s.Shapes.Count, 0, -1):
        try:
            if s.Shapes(i).Type == 14:
                s.Shapes(i).Delete()
        except Exception:
            pass
    add_rect(s, 0, 0, W, H, bg)
    return s


def opener(pres, num, title, subtitle, page, total=TOTAL):
    s = blank_slide(pres, NAVY)
    add_rect(s, 0, 0, 12, H, TEAL)
    add_tb(s, M, 160, 220, 80, num, size=64, bold=True, color=TEAL, align=1)
    add_tb(s, M, 245, W - 2 * M, 55, title, size=34, bold=True, color=WHITE, align=1)
    add_tb(s, M, 310, W - 2 * M, 50, subtitle, size=15, color=rgb(180, 200, 210), align=1)
    footer(s, page, total, dark=True)
    return s


def content_header(slide, section_tag, title):
    add_rect(slide, 0, 0, W, 8, TEAL)
    add_tb(slide, M, 22, 200, 20, section_tag, size=11, bold=True, color=TEAL, align=1)
    add_tb(slide, M, 42, W - 2 * M, 40, title, size=24, bold=True, color=INK, align=1)
    add_rect(slide, M, 86, 60, 3, TEAL)


def bullets(slide, left, top, width, height, lines, size=14, color=INK):
    text = "\r".join(lines)
    sh = add_tb(slide, left, top, width, height, text, size=size, color=color, align=1)
    tr = sh.TextFrame.TextRange
    for i in range(1, tr.Paragraphs().Count + 1):
        p = tr.Paragraphs(i)
        p.ParagraphFormat.SpaceAfter = 7
        p.ParagraphFormat.Bullet.Type = 0
    return sh


def card(slide, left, top, width, height, accent):
    add_rect(slide, left, top, width, height, WHITE)
    add_rect(slide, left, top, 6, height, accent)


# ---------------------------------------------------------------------------
# Slides
# ---------------------------------------------------------------------------

def s_cover(pres):
    s = blank_slide(pres, NAVY)
    add_rect(s, 0, 0, 14, H, TEAL)
    logo = os.path.join(ASET, "png_logo_ipb.png")
    if os.path.exists(logo):
        add_pic(s, logo, M, 28, 70, 70)
    add_tb(s, M + 85, 40, 500, 24, "INSTITUT PERTANIAN BOGOR",
           size=12, bold=True, color=TEAL, align=1)
    add_tb(s, M + 85, 60, 620, 22,
           "Program Studi Magister Statistika dan Sains Data",
           size=12, color=rgb(180, 200, 210), align=1)
    add_tb(s, M, 145, W - 2 * M, 24, "KOLOKIUM PROPOSAL PENELITIAN",
           size=14, bold=True, color=TEAL, align=1)
    add_tb(s, M, 175, W - 2 * M - 30, 145, TITLE,
           size=17, bold=True, color=WHITE, align=1)
    add_rect(s, M, 340, 80, 3, TEAL)
    add_tb(s, M, 360, 520, 26, "Christopher Roberto Panjaitan",
           size=18, bold=True, color=WHITE, align=1)
    add_tb(s, M, 390, 520, 22, "NIM M0501252075",
           size=14, color=rgb(180, 200, 210), align=1)
    add_tb(s, M, 425, 860, 40,
           "Pembimbing 1: Septian Rahardiantoro, M.Si., Ph.D\r"
           "Pembimbing 2: Sachnaz Desta Oktarina, M.Agr., Ph.D",
           size=12, color=rgb(180, 200, 210), align=1)
    add_tb(s, M, 500, 300, 20, "Bogor, 2026", size=12, color=MUTED, align=1)
    return s


def s_outline(pres, page=2):
    s = blank_slide(pres, OFF)
    content_header(s, "PETA JALAN", "Outline presentasi")
    items = [
        ("I", "Bab I — Pendahuluan", "Latar, rumusan, tujuan, manfaat, ruang lingkup"),
        ("II", "Bab II — Tinjauan Pustaka", "TPM/CBM/RUL, survival, ML, weak label, celah"),
        ("III", "Metode ringkas", "Data, 6 lengan, label, meja 60 W"),
        ("IV", "Jadwal & output", "Gantt bulanan, keluaran, penutup"),
    ]
    y0 = 115
    for i, (num, title, sub) in enumerate(items):
        y = y0 + i * 85
        add_rect(s, M, y, W - 2 * M, 72, WHITE)
        add_rect(s, M, y, 6, 72, TEAL)
        add_tb(s, M + 24, y + 14, 70, 44, num, size=26, bold=True, color=TEAL, align=1)
        add_tb(s, M + 110, y + 12, 650, 28, title, size=18, bold=True, color=INK, align=1)
        add_tb(s, M + 110, y + 40, 700, 24, sub, size=13, color=MUTED, align=1)
    footer(s, page)
    return s


def s_latar1(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB I  ·  1.1", "Keandalan industri & evolusi perawatan")
    card(s, M, 105, 420, 300, TEAL)
    add_tb(s, M + 18, 115, 380, 24, "Mengapa penting", size=14, bold=True, color=TEAL)
    bullets(s, M + 18, 150, 380, 240, [
        "• Industri manufaktur bergantung pada keandalan mesin.",
        "• Unplanned downtime menekan mutu, biaya, dan keselamatan.",
        "• Strategi perawatan berevolusi: korektif → preventif → prediktif.",
        "• TPM (Nakajima) memperkuat budaya keandalan di lantai produksi.",
        "• PdM menuntut pemantauan kondisi berkelanjutan (Jardine et al.).",
    ], size=13)
    pic = os.path.join(ASET, "png_evolusi_perawatan.png")
    add_pic(s, pic, M + 450, 130, 430, 160)
    add_tb(s, M + 450, 310, 430, 90,
           "Prediktif menggeser keputusan dari kalender ke kondisi aktual mesin — "
           "menuju estimasi Remaining Useful Life (RUL).",
           size=13, color=INK)
    footer(s, page)
    return s


def s_latar2(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB I  ·  1.1", "RUL, sinyal kondisi, dan peluang IoT")
    gap = os.path.join(ASET, "png_latar_gap.png")
    if os.path.exists(gap):
        add_pic(s, gap, M, 105, 430, 300)
    else:
        card(s, M, 105, 430, 300, TEAL)
    card(s, M + 450, 105, 430, 300, ACCENT)
    add_tb(s, M + 468, 115, 390, 24, "Sinyal & peluang", size=14, bold=True, color=ACCENT)
    bullets(s, M + 468, 150, 390, 240, [
        "• RUL = sisa umur berguna sebelum ambang gagal (Lei et al.).",
        "• Getaran, suhu, arus (MCSA) sebagai gejala kondisi.",
        "• IoT biaya-rendah memperluas akses pemantauan.",
        "• Benchmark: FEMTO-PRONOSTIA; C-MAPSS untuk metrik.",
        "• Tantangan: sensor mahal + cold-start pada mesin baru.",
    ], size=13)
    footer(s, page)
    return s


def s_coldstart(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB I  ·  1.1", "Cold-start vs riwayat kerusakan")
    card(s, M, 105, 420, 320, TEAL)
    add_tb(s, M + 18, 115, 380, 24, "Di lapangan", size=14, bold=True, color=TEAL)
    bullets(s, M + 18, 150, 380, 260, [
        "• Model RUL klasik butuh label run-to-failure lengkap.",
        "• Mesin baru dipasang sensor belum punya siklus gagal terekam (cold-start).",
        "• Pabrik punya log CMMS/breakdown bertahun-tahun.",
        "• Gap: data sensor “muda” vs riwayat event yang kaya (Lei 2018).",
    ], size=13)
    card(s, M + 450, 105, 430, 320, ACCENT)
    add_tb(s, M + 468, 115, 390, 24, "Usulan penelitian", size=14, bold=True, color=ACCENT)
    bullets(s, M + 468, 150, 390, 260, [
        "• Pola riwayat kerusakan → weak label (selang waktu).",
        "• Bootstrap estimasi RUL berbasis sensor pada cold-start.",
        "• Validasi: FEMTO (+ metrik C-MAPSS) & testbed 60 W.",
        "• Kontribusi di mekanisme label — bukan klaim “IoT baru”.",
    ], size=13)
    footer(s, page)
    return s


def s_fitur_label(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB I  ·  1.1", "Peluang: fitur ≠ label")
    add_tb(s, M, 100, W - 2 * M, 28,
           "Sinyal sensor adalah gejala (X). Label RUL adalah target (Y). Jangan ditukar.",
           size=14, bold=True, color=INK)
    cards = [
        ("Fitur (X)", TEAL, [
            "Getaran → RMS, kurtosis",
            "Suhu bearing / lingkungan",
            "Arus (PZEM) = gejala beban",
            "Normalisasi lintas skala daya",
        ]),
        ("Label kuat (Y)", NAVY2, [
            "Titik RUL diketahui (RTF)",
            "Contoh: FEMTO bearing",
            "Batas bawah = batas atas",
            "Baseline pembanding",
        ]),
        ("Weak label (Ỹ)", ACCENT, [
            "Selang dari pola log",
            "Interval-censored / survival",
            "Log pabrik = contoh struktur",
            "Bukan digabung ke CSV sensor",
        ]),
    ]
    for i, (title, accent, lines) in enumerate(cards):
        x = M + i * 295
        add_rect(s, x, 150, 280, 280, WHITE)
        add_rect(s, x, 150, 280, 8, accent)
        add_tb(s, x + 14, 170, 250, 26, title, size=15, bold=True, color=accent)
        bullets(s, x + 14, 210, 250, 200, ["• " + L for L in lines], size=13)
    footer(s, page)
    return s


def s_rumusan(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB I  ·  1.2", "Rumusan masalah")
    add_tb(s, M, 105, W - 2 * M, 28,
           "Diselaraskan ke desain 6 lengan (bukan satu model saja).",
           size=13, color=MUTED)
    items = [
        ("1", "Bagaimana membentuk weak label dari riwayat kerusakan historis "
             "agar dipakai dalam pelatihan estimasi RUL?"),
        ("2", "Bagaimana XGBoost AFT, LSTM, dan GRU dirumuskan untuk RUL — "
             "masing-masing tanpa dan dengan weak label — pada data & metrik yang sama?"),
        ("3", "Sejauh mana pelatihan dengan weak label meningkatkan kinerja estimasi RUL "
             "dibanding tanpa weak label pada ketiga arsitektur tersebut?"),
    ]
    for i, (n, t) in enumerate(items):
        y = 145 + i * 100
        add_rect(s, M, y, W - 2 * M, 85, WHITE)
        add_rect(s, M, y, 55, 85, TEAL)
        add_tb(s, M + 10, y + 28, 35, 30, n, size=22, bold=True, color=WHITE, align=2)
        add_tb(s, M + 70, y + 18, W - 2 * M - 90, 55, t, size=14, color=INK)
    footer(s, page)
    return s


def s_tujuan_manfaat(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB I  ·  1.3–1.4", "Tujuan & manfaat")
    card(s, M, 105, 430, 340, TEAL)
    add_tb(s, M + 16, 115, 400, 24, "Tujuan", size=15, bold=True, color=TEAL)
    bullets(s, M + 16, 150, 400, 280, [
        "• Kerangka weak-supervised RUL untuk cold-start (metodologis).",
        "• Bandingkan 6 lengan: XGBoost AFT, LSTM, GRU × tanpa/dengan WL.",
        "• Evaluasi RMSE + skor asimetris pada FEMTO (+ metrik C-MAPSS).",
        "• Tabel fitur dari node biaya-rendah pada testbed 60 W (data pendukung).",
    ], size=13)
    card(s, M + 450, 105, 430, 340, ACCENT)
    add_tb(s, M + 466, 115, 400, 24, "Manfaat", size=15, bold=True, color=ACCENT)
    bullets(s, M + 466, 150, 400, 280, [
        "• Teoretis: kontribusi kerangka weak-label dari pola log untuk RUL.",
        "• Praktis: cara memulai estimasi RUL saat siklus sensor masih sedikit.",
        "• Industri: perencanaan perawatan tidak menunggu RTF lokal lengkap.",
        "• Akademik: bukti empiris ± WL pada tiga arsitektur yang sebanding.",
    ], size=13)
    footer(s, page)
    return s


def s_ruang_lingkup(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB I  ·  1.5", "Ruang lingkup & tangga 3 tahap")
    stages = [
        ("1", "Lantai", "Data + pola WL\n→ gejala abnormal", "Wajib", TEAL),
        ("2", "Target", "RUL · 6 lengan\n± weak label", "Judul sekarang", NAVY2),
        ("3", "Stretch", "PdM IoT +\nAndroid", "Opsional", MUTED),
    ]
    for i, (n, title, body, badge, col) in enumerate(stages):
        x = M + i * 295
        add_rect(s, x, 100, 280, 175, WHITE)
        add_rect(s, x, 100, 280, 42, col)
        add_tb(s, x + 12, 108, 40, 28, n, size=18, bold=True, color=WHITE)
        add_tb(s, x + 55, 112, 210, 26, title, size=14, bold=True, color=WHITE)
        add_tb(s, x + 12, 155, 250, 70, body, size=12, color=INK)
        add_tb(s, x + 12, 235, 250, 22, badge, size=11, bold=True, color=col)

    add_rect(s, M, 295, W - 2 * M, 165, WHITE)
    add_rect(s, M, 295, 6, 165, ACCENT)
    add_tb(s, M + 16, 305, 200, 22, "Batas (1.5)", size=13, bold=True, color=ACCENT)
    bullets(s, M + 16, 335, W - 2 * M - 40, 115, [
        "• Objek: mesin berputar; perangkat fitur = meja gearbox 60 W.",
        "• Fitur: arus, getaran, suhu (dinormalisasi). Log pabrik = contoh selang, dianonimkan, tidak digabung ke CSV sensor.",
        "• Validasi: FEMTO utama; C-MAPSS metrik. Kajian = pemodelan RUL; IoT/Android = Tahap 3 stretch.",
        "• Fallback: gagal 3→2; gagal 2→1; lalu judul disesuaikan. Judul kolokium saat ini belum diubah.",
    ], size=12)
    footer(s, page)
    return s


def s_tpm_cbm(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB II  ·  2.1–2.2", "TPM → CBM & PHM")
    card(s, M, 100, 380, 340, TEAL)
    add_tb(s, M + 16, 110, 350, 24, "TPM & CBM", size=14, bold=True, color=TEAL)
    bullets(s, M + 16, 145, 350, 280, [
        "• TPM: partisipasi & keandalan peralatan (Nakajima).",
        "• CBM: keputusan berbasis kondisi, bukan kalender (Mobley; Jardine).",
        "• PHM: dari diagnosis ke prognosis (prediksi kesehatan).",
        "• Empat proses generik: akuisisi → fitur → kesehatan → RUL.",
    ], size=13)
    phm = os.path.join(ASET, "png_phm_4proses.png")
    add_pic(s, phm, M + 400, 110, 480, 300)
    footer(s, page)
    return s


def s_rul(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB II  ·  2.3", "Remaining Useful Life (RUL)")
    card(s, M, 105, W - 2 * M, 100, TEAL)
    add_tb(s, M + 16, 120, W - 2 * M - 40, 70,
           "RUL(t) = waktu tersisa hingga ambang gagal. Estimasi berbasis data umumnya "
           "membutuhkan jejak degradasi run-to-failure dengan label kuat.",
           size=14, color=INK)
    cols = [
        ("Definisi", ["Sisa umur berguna", "Ambang gagal eksplisit", "Luaran utama PdM/PHM"]),
        ("Syarat data klasik", ["RTF berlabel", "Siklus sehat→gagal", "Cold-start sulit"]),
        ("Benchmark", ["FEMTO-PRONOSTIA (utama)", "C-MAPSS (metrik)", "Nectoux; Saxena et al."]),
    ]
    for i, (t, lines) in enumerate(cols):
        x = M + i * 295
        add_rect(s, x, 230, 280, 210, WHITE)
        add_rect(s, x, 230, 280, 8, NAVY2 if i else TEAL)
        add_tb(s, x + 14, 250, 250, 24, t, size=14, bold=True, color=TEAL)
        bullets(s, x + 14, 285, 250, 140, ["• " + L for L in lines], size=12)
    footer(s, page)
    return s


def s_survival(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB II  ·  2.4", "Keandalan & survival analysis")
    pic = os.path.join(ASET, "png_survival_ke_aft.png")
    add_pic(s, pic, M, 100, W - 2 * M, 200)
    card(s, M, 320, W - 2 * M, 140, ACCENT)
    add_tb(s, M + 16, 330, W - 2 * M - 40, 110,
           "Weibull, Kaplan–Meier, dan Cox memberi kerangka waktu-sampai-gagal dan sensor. "
           "Kerangka itu menjembatani ke objektif Accelerated Failure Time — termasuk "
           "XGBoost AFT — serta loss survival/interval-censored pada LSTM/GRU jalur weak label.",
           size=13, color=INK)
    footer(s, page)
    return s


def s_getaran_mcsa(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB II  ·  2.5", "Getaran & Motor Current Signature Analysis")
    card(s, M, 100, 420, 200, TEAL)
    add_tb(s, M + 16, 110, 390, 24, "Getaran", size=14, bold=True, color=TEAL)
    bullets(s, M + 16, 145, 390, 140, [
        "• Peka terhadap cacat mekanis (Randall & Antoni).",
        "• Fitur: RMS (energi), kurtosis (impuls).",
        "• Dipakai luas pada bearing / gearbox.",
    ], size=13)
    card(s, M + 450, 100, 430, 200, NAVY2)
    add_tb(s, M + 466, 110, 400, 24, "MCSA / arus", size=14, bold=True, color=NAVY2)
    bullets(s, M + 466, 145, 400, 140, [
        "• Arus = gejala beban & anomali listrik/mekanis (Thomson & Fenger).",
        "• Di tesis: fitur (X), bukan label (Y).",
        "• PZEM 10 A pada kabel 220 V (bukan keluaran drive).",
    ], size=13)
    rms = os.path.join(ASET, "png_rumus_rms.png")
    kurt = os.path.join(ASET, "png_rumus_kurtosis.png")
    add_pic(s, rms, M, 320, 420, 130)
    add_pic(s, kurt, M + 450, 320, 430, 130)
    footer(s, page)
    return s


def s_ml_rul(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB II  ·  2.6", "Pembelajaran mesin untuk estimasi RUL")
    rows = [
        ("XGBoost AFT", "Survival AFT / boosting tabular", "Diuji (± WL)", TEAL),
        ("LSTM", "Deret waktu panjang (Hochreiter; Zheng)", "Diuji (± WL)", NAVY2),
        ("GRU", "RNN ringkas; pembanding DL", "Diuji (± WL)", NAVY2),
        ("CNN", "Regresi RUL (Babu et al.)", "Pustaka saja", MUTED),
    ]
    for i, (name, desc, status, col) in enumerate(rows):
        y = 110 + i * 85
        add_rect(s, M, y, W - 2 * M, 75, WHITE)
        add_rect(s, M, y, 160, 75, col)
        add_tb(s, M + 8, y + 24, 144, 30, name, size=13, bold=True, color=WHITE, align=2)
        add_tb(s, M + 180, y + 15, 520, 50, desc, size=13, color=INK)
        add_tb(s, M + 720, y + 24, 140, 30, status, size=12, bold=True, color=col, align=2)
    footer(s, page)
    return s


def s_weak_sup(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB II  ·  2.7", "Weakly supervised learning")
    card(s, M, 100, 400, 330, TEAL)
    add_tb(s, M + 16, 110, 370, 24, "Inti konsep", size=14, bold=True, color=TEAL)
    bullets(s, M + 16, 145, 370, 270, [
        "• Label tidak lengkap / tidak tepat / selang (Zhou 2018).",
        "• Di RUL: selang sisa waktu dari pola log historis.",
        "• Bukan MSE pada “titik palsu”.",
        "• LSTM/GRU: loss survival / interval-censored.",
        "• XGBoost: objektif AFT dengan bound label.",
    ], size=13)
    weak = os.path.join(ASET, "png_selang_weak_label.png")
    add_pic(s, weak, M + 420, 110, 460, 300)
    footer(s, page)
    return s


def s_alur_sensor(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB II  ·  2.8", "Alur data sensor (informasi)")
    alur = os.path.join(ASET, "png_alur_fitur.png")
    add_pic(s, alur, M, 100, W - 2 * M, 280)
    add_tb(s, M, 400, W - 2 * M, 60,
           "Alur sensor → fitur dijelaskan sebagai konteks. Arsitektur IoT/Android utuh "
           "bukan objek utama penelitian (Tahap 3 stretch). Rekaman uji dihitung dari CSV microSD.",
           size=13, color=INK)
    footer(s, page)
    return s


def s_terkait(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB II  ·  2.9", "Penelitian terkait")
    tab = os.path.join(ASET, "png_penelitian_terkait.png")
    add_pic(s, tab, M, 95, W - 2 * M, 360)
    footer(s, page)
    return s


def s_sintesis(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB II  ·  sintesis", "Celah → kontribusi")
    card(s, M, 105, 420, 340, ACCENT)
    add_tb(s, M + 16, 115, 390, 24, "Celah yang diisi", size=14, bold=True, color=ACCENT)
    bullets(s, M + 16, 150, 390, 280, [
        "• RUL klasik bergantung RTF berlabel kuat.",
        "• Cold-start: sensor baru tanpa siklus gagal lokal.",
        "• Log historis ada, belum jadi label model sensor.",
        "• Weak supervision belum diadaptasi ke RUL industri.",
    ], size=13)
    card(s, M + 450, 105, 430, 340, TEAL)
    add_tb(s, M + 466, 115, 400, 24, "Klaim kontribusi", size=14, bold=True, color=TEAL)
    bullets(s, M + 466, 150, 400, 280, [
        "• Metodologis: kerangka weak-supervised RUL (log → selang).",
        "• Empiris: 6 lengan XGBoost AFT / LSTM / GRU × ± WL.",
        "• Data: tabel fitur node biaya-rendah (meja 60 W).",
        "• Validasi publik FEMTO + metrik C-MAPSS.",
    ], size=13)
    footer(s, page)
    return s


def s_data_metrik(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "METODE  ·  data", "Data & metrik evaluasi")
    blocks = [
        ("Data", [
            "FEMTO — utama (RTF)",
            "C-MAPSS — acuan metrik",
            "Testbed gearbox 60 W",
            "Log pabrik = contoh struktur label",
            "CSV uji di microSD",
        ]),
        ("Fitur", [
            "RMS, kurtosis getaran",
            "Suhu",
            "Arus PZEM 10 A / 220 V",
            "Normalisasi / relatif",
            "(bukan ampere absolut lintas daya)",
        ]),
        ("Metrik", [
            "RMSE",
            "Skor asimetris (PHM)",
            "Bandingkan tanpa vs dengan WL",
            "Split & fitur sama",
            "Hanya penyandian label berubah",
        ]),
    ]
    for i, (t, lines) in enumerate(blocks):
        x = M + i * 295
        add_rect(s, x, 105, 280, 250, WHITE)
        add_rect(s, x, 105, 280, 8, TEAL)
        add_tb(s, x + 14, 125, 250, 24, t, size=15, bold=True, color=TEAL)
        bullets(s, x + 14, 160, 250, 180, ["• " + L for L in lines], size=12)
    rmse = os.path.join(ASET, "png_rumus_rmse.png")
    skor = os.path.join(ASET, "png_rumus_skor.png")
    add_pic(s, rmse, M, 370, 420, 90)
    add_pic(s, skor, M + 450, 370, 430, 90)
    footer(s, page)
    return s


def s_matriks(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "METODE  ·  model", "Matriks enam lengan")
    add_tb(s, M, 100, W - 2 * M, 24,
           "Tiga arsitektur × dua penyandian label. CNN hanya di tinjauan pustaka.",
           size=12, color=MUTED)
    headers = ["", "Tanpa weak label\n(label titik)", "Dengan weak label\n(selang / censored)"]
    models = ["XGBoost AFT", "LSTM", "GRU"]
    col_w = [200, 320, 320]
    x0, y0, row_h = M, 135, 68
    x = x0
    for j, h in enumerate(headers):
        add_rect(s, x, y0, col_w[j], 52, NAVY if j else TEAL)
        add_tb(s, x + 6, y0 + 6, col_w[j] - 12, 42, h, size=11, bold=True, color=WHITE, align=2)
        x += col_w[j]
    for i, m in enumerate(models):
        y = y0 + 52 + i * row_h
        x = x0
        bg = WHITE if i % 2 == 0 else TEAL_LT
        for j in range(3):
            add_rect(s, x, y, col_w[j], row_h - 4, bg if j else NAVY2)
            if j == 0:
                add_tb(s, x + 6, y + 18, col_w[j] - 12, 28, m,
                       size=13, bold=True, color=WHITE, align=2)
            else:
                tip = ("batas bawah = batas atas\n= RUL diketahui" if j == 1 else
                       "interval-censored /\nsurvival loss")
                add_tb(s, x + 6, y + 12, col_w[j] - 12, 44, tip, size=11, color=INK, align=2)
            x += col_w[j]
    add_tb(s, M, 420, W - 2 * M, 40,
           "Data · fitur (normalisasi) · pembagian · metrik = sama. "
           "Yang berubah antar sel dalam satu model: hanya penyandian label.",
           size=12, color=MUTED)
    footer(s, page)
    return s


def s_strong_weak(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "METODE  ·  label", "Strong label vs weak label")
    femto = os.path.join(ASET, "png_strong_label_femto.png")
    weak = os.path.join(ASET, "png_selang_weak_label.png")
    add_rect(s, M, 100, 420, 42, NAVY)
    add_tb(s, M + 12, 108, 400, 28, "Strong — FEMTO (titik RUL)", size=13, bold=True, color=WHITE)
    add_pic(s, femto, M, 150, 420, 215)
    add_rect(s, M + 450, 100, 430, 42, TEAL)
    add_tb(s, M + 462, 108, 410, 28, "Weak — selang dari pola log", size=13, bold=True, color=WHITE)
    add_pic(s, weak, M + 450, 150, 430, 215)
    add_tb(s, M, 372, 420, 36,
           "Contoh:  t = 70,  Tf = 100  →  RUL = 30",
           size=13, bold=True, color=NAVY)
    add_tb(s, M + 450, 368, 430, 36,
           "Contoh:  L = 90,  U = 120,  t = 70\r→  RUL = [20, 50]",
           size=13, bold=True, color=TEAL)
    add_tb(s, M + 450, 408, 430, 40,
           "Prediksi di dalam [20, 50] = sah; di luar selang = dihukum\r"
           "(bukan MSE ke titik tengah).",
           size=11, color=MUTED)
    add_tb(s, M, 455, W - 2 * M, 40,
           "Jalur WL: LSTM/GRU memakai loss survival / interval-censored — bukan MSE titik palsu.",
           size=11, color=MUTED)
    footer(s, page)
    return s


def s_meja(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "METODE  ·  eksperimen", "Sinyal & meja uji 60 W")
    card(s, M, 100, 380, 250, TEAL)
    add_tb(s, M + 14, 110, 350, 22, "Node & rencana uji", size=13, bold=True, color=TEAL)
    bullets(s, M + 14, 140, 350, 200, [
        "• ESP32: getaran, suhu, arus (PZEM).",
        "• CSV → microSD; laptop boleh mati.",
        "• Baseline sehat → degradasi → ambang (RIG01).",
        "• Gate Jan 2027: CSV + RMSE/skor publik.",
        "• Paralel: (A) FEMTO · (B) meja 60 W.",
    ], size=12)
    # photos row
    pics = [
        ("png_node_sensor.png", M + 400),
        ("png_meja_uji_motor.png", M + 580),
        ("png_pzem.png", M + 760),
    ]
    for name, x in pics:
        add_pic(s, os.path.join(ASET, name), x, 110, 160, 140)
    add_tb(s, M + 400, 265, 480, 70,
           "IoT utuh + Android = Tahap 3 stretch. Nameplate & sesi tegangan rendah sudah lulus; "
           "microSD/PZEM/rpm poros menyusul.",
           size=12, color=MUTED)
    nm = os.path.join(ASET, "png_nameplate_motor.png")
    add_pic(s, nm, M, 370, 280, 100)
    suhu = os.path.join(ASET, "png_suhu_pembacaan.png")
    add_pic(s, suhu, M + 300, 370, 280, 100)
    footer(s, page)
    return s


def s_gantt(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "JADWAL", "Timeline penelitian (Gantt bulanan)")
    gantt = os.path.join(ASET, "png_gantt_bulanan.png")
    add_pic(s, gantt, M, 95, W - 2 * M, 330)
    add_tb(s, M, 435, W - 2 * M, 30,
           "Gate data ke dosen: awal Januari 2027  ·  Sumber: Timeline_Penelitian_Christopher_Gantt.xlsx → Gantt_Bulanan",
           size=11, color=MUTED)
    footer(s, page)
    return s


def s_output(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "OUTPUT", "Keluaran diharapkan & yang terkunci")
    rows = [
        ("1", "Model gejala abnormal + pola weak label + data terukur", TEAL),
        ("2", "Tabel 6 lengan (RMSE & skor) FEMTO / C-MAPSS + bukti meja", NAVY2),
        ("3", "Prototype IoT + Android — stretch, bila Tahap 2 kuat", MUTED),
    ]
    for i, (n, body, col) in enumerate(rows):
        y = 105 + i * 58
        add_rect(s, M, y, W - 2 * M, 50, WHITE)
        add_rect(s, M, y, 50, 50, col)
        add_tb(s, M + 8, y + 12, 34, 28, n, size=18, bold=True, color=WHITE, align=2)
        add_tb(s, M + 60, y + 12, W - 2 * M - 80, 28, body, size=13, color=INK)
    card(s, M, 295, 420, 160, ACCENT)
    add_tb(s, M + 14, 305, 390, 22, "Celah dijawab", size=13, bold=True, color=ACCENT)
    bullets(s, M + 14, 335, 390, 110, [
        "• Cold-start & log historis belum jadi label.",
        "• Bukti empiris ± WL pada 3 arsitektur.",
        "• Domain shift → normalisasi fitur.",
    ], size=12)
    card(s, M + 450, 295, 430, 160, TEAL)
    add_tb(s, M + 464, 305, 400, 22, "Terkunci", size=13, bold=True, color=TEAL)
    bullets(s, M + 464, 335, 400, 110, [
        "• Judul belum diubah (target Tahap 2).",
        "• 6 lengan; CNN = pustaka saja.",
        "• Gate data: Jan 2027; IoT = stretch.",
    ], size=12)
    footer(s, page)
    return s


def s_thanks(pres, page):
    s = blank_slide(pres, NAVY)
    add_rect(s, 0, 0, 14, H, TEAL)
    add_tb(s, M, 170, W - 2 * M, 55, "Terima kasih", size=42, bold=True, color=WHITE, align=2)
    add_tb(s, M, 240, W - 2 * M, 40,
           "Siap menerima masukan untuk penyempurnaan proposal.",
           size=15, color=rgb(180, 200, 210), align=2)
    add_rect(s, W / 2 - 40, 300, 80, 3, TEAL)
    add_tb(s, M, 330, W - 2 * M, 28,
           "Christopher Roberto Panjaitan  ·  M0501252075",
           size=14, color=WHITE, align=2)
    add_tb(s, M, 365, W - 2 * M, 28,
           "Magister Statistika dan Sains Data — IPB University",
           size=12, color=MUTED, align=2)
    logo = os.path.join(ASET, "png_logo_ipb.png")
    if os.path.exists(logo):
        add_pic(s, logo, W / 2 - 30, 415, 60, 60)
    footer(s, page, dark=True)
    return s


def renumber(pres):
    total = pres.Slides.Count
    for i in range(1, total + 1):
        s = pres.Slides(i)
        for si in range(1, s.Shapes.Count + 1):
            sh = s.Shapes(si)
            try:
                t = sh.TextFrame.TextRange.Text.strip()
            except Exception:
                continue
            if " / " in t and len(t) <= 10 and t[0].isdigit():
                sh.TextFrame.TextRange.Text = "%d / %d" % (i, total)
    return total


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
    # close any previous Rev02 if open
    for i in range(app.Presentations.Count, 0, -1):
        try:
            n = app.Presentations(i).Name
            if "Rev02" in n:
                app.Presentations(i).Close()
        except Exception:
            pass

    pres = app.Presentations.Add()
    pres.PageSetup.SlideWidth = W
    pres.PageSetup.SlideHeight = H
    while pres.Slides.Count > 0:
        pres.Slides(1).Delete()

    builders = [
        ("1 cover", s_cover),
        ("2 outline", lambda p: s_outline(p, 2)),
        ("3 opener Bab I", lambda p: opener(p, "I", "Bab I — Pendahuluan",
            "Latar belakang, rumusan, tujuan, manfaat, dan ruang lingkup", 3)),
        ("4 latar1", lambda p: s_latar1(p, 4)),
        ("5 latar2", lambda p: s_latar2(p, 5)),
        ("6 coldstart", lambda p: s_coldstart(p, 6)),
        ("7 fitur≠label", lambda p: s_fitur_label(p, 7)),
        ("8 rumusan", lambda p: s_rumusan(p, 8)),
        ("9 tujuan+manfaat", lambda p: s_tujuan_manfaat(p, 9)),
        ("10 ruang lingkup", lambda p: s_ruang_lingkup(p, 10)),
        ("11 opener Bab II", lambda p: opener(p, "II", "Bab II — Tinjauan Pustaka",
            "Dari TPM/CBM hingga weak label dan celah penelitian", 11)),
        ("12 tpm-cbm", lambda p: s_tpm_cbm(p, 12)),
        ("13 rul", lambda p: s_rul(p, 13)),
        ("14 survival", lambda p: s_survival(p, 14)),
        ("15 getaran", lambda p: s_getaran_mcsa(p, 15)),
        ("16 ml", lambda p: s_ml_rul(p, 16)),
        ("17 weak", lambda p: s_weak_sup(p, 17)),
        ("18 alur", lambda p: s_alur_sensor(p, 18)),
        ("19 terkait", lambda p: s_terkait(p, 19)),
        ("20 sintesis", lambda p: s_sintesis(p, 20)),
        ("21 opener metode", lambda p: opener(p, "III", "Metode ringkas",
            "Data, enam lengan eksperimen, dan desain label", 21)),
        ("22 data", lambda p: s_data_metrik(p, 22)),
        ("23 matriks", lambda p: s_matriks(p, 23)),
        ("24 strong-weak", lambda p: s_strong_weak(p, 24)),
        ("25 meja", lambda p: s_meja(p, 25)),
        ("26 gantt", lambda p: s_gantt(p, 26)),
        ("27 output", lambda p: s_output(p, 27)),
        ("28 thanks", lambda p: s_thanks(p, 28)),
    ]

    for label, fn in builders:
        print(label)
        fn(pres)

    total = renumber(pres)
    print("total slides:", total)

    print("saving", OUT_PPTX)
    pres.SaveAs(OUT_PPTX)
    try:
        pres.SaveAs(OUT_PPT, 1)
        print("saving", OUT_PPT)
    except Exception as e:
        print("ppt save warn:", e)

    print("exporting previews...")
    export_all(pres)
    print("done")


if __name__ == "__main__":
    main()
