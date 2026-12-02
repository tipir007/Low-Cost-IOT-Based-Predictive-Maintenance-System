# -*- coding: utf-8 -*-
"""Build presentasi_Proposal_ChristopherRev03_Aesthetic — full visual redesign.

Saves a NEW file; does not overwrite Rev02.
"""
import os
import win32com.client

BASE = r"d:\training\Android studio\Project\site\thesis\Proposal Thesis"
ASET = os.path.join(BASE, "aset_presentasi")
PREVIEW = os.path.join(ASET, "_preview_rev03")
OUT_PPTX = os.path.join(BASE, "presentasi_Proposal_ChristopherRev03_Aesthetic.pptx")
OUT_PPT = os.path.join(BASE, "presentasi_Proposal_ChristopherRev03_Aesthetic.ppt")

TITLE = (
    "Sistem Predictive Maintenance Berbasis IoT Biaya-Rendah dengan "
    "Pemanfaatan Riwayat Kerusakan Historis sebagai Weak-Label untuk "
    "Estimasi Remaining Useful Life pada Mesin Industri Manufaktur"
)

W, H = 960.0, 540.0
M = 44.0
TOTAL = 29
FONT = "Segoe UI"
FONT_DISPLAY = "Georgia"


def rgb(r, g, b):
    return r + (g << 8) + (b << 16)


# Editorial industrial palette — navy + teal, copper only for emphasis
INK = rgb(14, 26, 36)
INK2 = rgb(30, 44, 58)
NAVY = rgb(10, 28, 44)
NAVY2 = rgb(18, 46, 68)
TEAL = rgb(13, 148, 136)
TEAL_DK = rgb(8, 110, 102)
TEAL_LT = rgb(230, 244, 242)
OFF = rgb(243, 245, 247)
WHITE = rgb(255, 255, 255)
MUTED = rgb(92, 107, 122)
MIST = rgb(168, 184, 196)
COPPER = rgb(196, 92, 38)
RULE = rgb(214, 222, 230)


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


def add_tb(slide, left, top, width, height, text, size=16, bold=False,
           color=INK, align=1, font=FONT):
    sh = slide.Shapes.AddTextbox(1, left, top, width, height)
    tf = sh.TextFrame
    tf.WordWrap = -1
    tf.MarginLeft = 2
    tf.MarginRight = 2
    tf.MarginTop = 1
    tf.MarginBottom = 1
    tr = tf.TextRange
    tr.Text = text
    tr.Font.Name = font
    tr.Font.Size = size
    tr.Font.Bold = -1 if bold else 0
    tr.Font.Color.RGB = color
    tr.ParagraphFormat.Alignment = align
    try:
        tr.ParagraphFormat.SpaceAfter = 3
        tr.ParagraphFormat.SpaceBefore = 0
    except Exception:
        pass
    no_line(sh)
    sh.Fill.Visible = 0
    return sh


def add_pic(slide, path, left, top, width, height):
    if not os.path.exists(path):
        add_tb(slide, left, top, width, 28, "(gambar: %s)" % os.path.basename(path),
               size=11, color=MUTED, align=2)
        return None
    return slide.Shapes.AddPicture(path, 0, -1, left, top, width, height)


def footer(slide, page, total=TOTAL, dark=False):
    c = MIST if dark else MUTED
    add_rect(slide, M, H - 34, W - 2 * M, 1, RULE if not dark else NAVY2)
    add_tb(slide, M, H - 28, 460, 18,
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


def content_header(slide, section_tag, title):
    add_rect(slide, 0, 0, W, 4, TEAL)
    add_tb(slide, M, 18, W - 2 * M, 18, section_tag,
           size=11, bold=True, color=TEAL, align=1)
    add_tb(slide, M, 38, W - 2 * M, 36, title,
           size=24, bold=True, color=INK, align=1, font=FONT_DISPLAY)
    add_rect(slide, M, 80, 48, 3, TEAL)


def bullets(slide, left, top, width, height, lines, size=13, color=INK):
    text = "\r".join(lines)
    sh = add_tb(slide, left, top, width, height, text, size=size, color=color, align=1)
    tr = sh.TextFrame.TextRange
    for i in range(1, tr.Paragraphs().Count + 1):
        p = tr.Paragraphs(i)
        p.ParagraphFormat.SpaceAfter = 8
        p.ParagraphFormat.Bullet.Type = 0
        try:
            p.ParagraphFormat.SpaceWithin = 1.05
        except Exception:
            pass
    return sh


def surface(slide, left, top, width, height, accent=None, accent_side="top"):
    """White panel with thin accent edge (top by default)."""
    add_rect(slide, left, top, width, height, WHITE)
    if accent is None:
        return
    if accent_side == "top":
        add_rect(slide, left, top, width, 5, accent)
    elif accent_side == "left":
        add_rect(slide, left, top, 5, height, accent)
    elif accent_side == "bottom":
        add_rect(slide, left, top + height - 5, width, 5, accent)


def opener(pres, num, title, subtitle, page, total=TOTAL):
    s = blank_slide(pres, NAVY)
    add_rect(s, 0, 0, W, 4, TEAL)
    add_rect(s, 0, H - 8, W, 8, TEAL_DK)
    add_tb(s, M, 150, 200, 90, num, size=72, bold=True, color=TEAL,
           align=1, font=FONT_DISPLAY)
    add_rect(s, M, 255, 56, 3, COPPER)
    add_tb(s, M, 275, W - 2 * M, 48, title,
           size=32, bold=True, color=WHITE, align=1, font=FONT_DISPLAY)
    add_tb(s, M, 335, W - 2 * M - 40, 50, subtitle,
           size=15, color=MIST, align=1)
    footer(s, page, total, dark=True)
    return s


# ---------------------------------------------------------------------------
# Slides
# ---------------------------------------------------------------------------

def s_cover(pres):
    s = blank_slide(pres, NAVY)
    # right visual plane — photo readable, lightly tinted toward navy
    photo = os.path.join(ASET, "png_node_sensor.png")
    if os.path.exists(photo):
        pic = add_pic(s, photo, 500, 0, 460, H)
        if pic is not None:
            try:
                pic.PictureFormat.Brightness = 0.08
                pic.PictureFormat.Contrast = 1.05
            except Exception:
                pass
        # soft left blend into navy text panel
        blend = add_rect(s, 500, 0, 70, H, NAVY)
        try:
            blend.Fill.Transparency = 0.25
        except Exception:
            pass
        veil = add_rect(s, 500, 0, 460, H, NAVY)
        try:
            veil.Fill.Transparency = 0.55
        except Exception:
            pass
        add_rect(s, 500, 0, 3, H, TEAL)
    else:
        add_rect(s, 500, 0, 460, H, NAVY2)

    add_rect(s, 0, 0, 505, H, NAVY)
    add_rect(s, 0, 0, 8, H, TEAL)

    logo = os.path.join(ASET, "png_logo_ipb.png")
    if os.path.exists(logo):
        add_pic(s, logo, M, 28, 56, 56)
    add_tb(s, M + 70, 34, 380, 20, "INSTITUT PERTANIAN BOGOR",
           size=11, bold=True, color=TEAL, align=1)
    add_tb(s, M + 70, 54, 400, 20,
           "Program Studi Magister Statistika dan Sains Data",
           size=11, color=MIST, align=1)

    add_tb(s, M, 130, 440, 22, "KOLOKIUM PROPOSAL PENELITIAN",
           size=12, bold=True, color=TEAL, align=1)
    add_tb(s, M, 160, 450, 150, TITLE,
           size=15, bold=True, color=WHITE, align=1, font=FONT_DISPLAY)
    add_rect(s, M, 330, 56, 3, COPPER)

    add_tb(s, M, 350, 450, 26, "Christopher Roberto Panjaitan",
           size=16, bold=True, color=WHITE, align=1)
    add_tb(s, M, 378, 450, 20, "NIM M0501252075",
           size=12, color=MIST, align=1)
    add_tb(s, M, 410, 450, 48,
           "Pembimbing 1: Septian Rahardiantoro, M.Si., Ph.D\r"
           "Pembimbing 2: Sachnaz Desta Oktarina, M.Agr., Ph.D",
           size=11, color=MIST, align=1)
    add_tb(s, M, 490, 200, 18, "Bogor, 2026", size=11, color=MUTED, align=1)
    return s


def s_outline(pres, page=2):
    s = blank_slide(pres, OFF)
    content_header(s, "PETA JALAN", "Outline presentasi")
    items = [
        ("I", "Bab I — Pendahuluan",
         "Latar · jembatan model (AFT/LSTM/GRU) · rumusan · tujuan · manfaat · ruang lingkup"),
        ("II", "Bab II — Tinjauan Pustaka",
         "TPM/CBM/RUL, survival, ML, weak label, celah"),
        ("III", "Metode ringkas",
         "Data, 6 lengan, label, meja 60 W"),
        ("IV", "Jadwal & output",
         "Gantt bulanan, keluaran, penutup"),
    ]
    y0 = 105
    for i, (num, title, sub) in enumerate(items):
        y = y0 + i * 88
        surface(s, M, y, W - 2 * M, 76, TEAL if i % 2 == 0 else NAVY2, "left")
        add_tb(s, M + 22, y + 16, 70, 44, num, size=28, bold=True,
               color=TEAL if i % 2 == 0 else NAVY2, align=1, font=FONT_DISPLAY)
        add_tb(s, M + 100, y + 14, 700, 28, title, size=18, bold=True, color=INK, align=1)
        add_tb(s, M + 100, y + 44, 720, 24, sub, size=12, color=MUTED, align=1)
    footer(s, page)
    return s


def s_latar1(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB I  ·  1.1", "Keandalan industri & evolusi perawatan")
    surface(s, M, 100, 410, 330, TEAL, "top")
    add_tb(s, M + 18, 118, 370, 22, "Mengapa penting", size=13, bold=True, color=TEAL)
    bullets(s, M + 18, 150, 370, 260, [
        "• Industri manufaktur bergantung pada keandalan mesin.",
        "• Unplanned downtime menekan mutu, biaya, dan keselamatan.",
        "• Strategi perawatan berevolusi: korektif → preventif → prediktif.",
        "• TPM (Nakajima) memperkuat budaya keandalan di lantai produksi.",
        "• PdM menuntut pemantauan kondisi berkelanjutan (Jardine et al.).",
    ], size=13)
    pic = os.path.join(ASET, "png_evolusi_perawatan.png")
    add_pic(s, pic, M + 440, 110, 430, 165)
    surface(s, M + 440, 295, 430, 135, COPPER, "left")
    add_tb(s, M + 458, 315, 390, 100,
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
        add_pic(s, gap, M, 100, 420, 300)
    else:
        surface(s, M, 100, 420, 300, TEAL, "top")
    surface(s, M + 445, 100, 425, 300, COPPER, "top")
    add_tb(s, M + 463, 118, 390, 22, "Sinyal & peluang", size=13, bold=True, color=COPPER)
    bullets(s, M + 463, 150, 390, 230, [
        "• RUL = sisa umur berguna sebelum ambang gagal (Lei et al.).",
        "• Getaran, suhu, arus (MCSA) sebagai gejala kondisi.",
        "• IoT biaya-rendah memperluas akses pemantauan.",
        "• Benchmark: FEMTO-PRONOSTIA; C-MAPSS untuk metrik.",
        "• Tantangan: sensor mahal + cold-start pada mesin baru.",
    ], size=13)
    add_tb(s, M, 415, W - 2 * M, 28,
           "Tantangan berikutnya: cold-start saat sensor baru dipasang.",
           size=11, color=MUTED)
    footer(s, page)
    return s


def s_coldstart(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB I  ·  1.1", "Cold-start vs riwayat kerusakan")
    surface(s, M, 100, 420, 300, TEAL, "top")
    add_tb(s, M + 18, 118, 380, 22, "Di lapangan", size=13, bold=True, color=TEAL)
    bullets(s, M + 18, 150, 380, 230, [
        "• Model RUL klasik butuh label run-to-failure lengkap.",
        "• Mesin baru dipasang sensor belum punya siklus gagal terekam (cold-start).",
        "• Pabrik punya log CMMS/breakdown bertahun-tahun.",
        "• Gap: data sensor “muda” vs riwayat event yang kaya (Lei 2018).",
    ], size=13)
    surface(s, M + 445, 100, 425, 300, COPPER, "top")
    add_tb(s, M + 463, 118, 390, 22, "Usulan penelitian", size=13, bold=True, color=COPPER)
    bullets(s, M + 463, 150, 390, 230, [
        "• Pola riwayat kerusakan → weak label (selang waktu).",
        "• Bootstrap estimasi RUL berbasis sensor pada cold-start.",
        "• Validasi: FEMTO (+ metrik C-MAPSS) & testbed 60 W.",
        "• Kontribusi di mekanisme label — bukan klaim “IoT baru”.",
    ], size=13)
    add_tb(s, M, 415, W - 2 * M, 28,
           "Berikutnya: memisahkan fitur (X) dari label (Y / weak label).",
           size=11, color=MUTED)
    footer(s, page)
    return s


def s_fitur_label(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB I  ·  1.1", "Peluang: fitur ≠ label")
    add_tb(s, M, 95, W - 2 * M, 26,
           "Sinyal sensor adalah gejala (X). Label RUL adalah target (Y).",
           size=14, bold=True, color=INK2)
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
        ("Weak label (Ỹ)", COPPER, [
            "Selang dari pola log",
            "Interval-censored / survival",
            "Log pabrik = contoh struktur",
            "Bukan digabung ke CSV sensor",
        ]),
    ]
    for i, (title, accent, lines) in enumerate(cards):
        x = M + i * 298
        surface(s, x, 140, 285, 285, accent, "top")
        add_tb(s, x + 16, 162, 250, 26, title, size=15, bold=True, color=accent)
        bullets(s, x + 16, 205, 250, 200, ["• " + L for L in lines], size=13)
    footer(s, page)
    return s


def s_jembatan(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB I  ·  1.1", "Mengapa XGBoost AFT, LSTM, dan GRU")
    add_tb(s, M, 95, W - 2 * M, 36,
           "Tiga arsitektur dipilih agar selisih kinerja bisa dibaca: antar model, "
           "dan tanpa vs dengan weak label.",
           size=13, color=MUTED)
    cards = [
        ("XGBoost AFT", "(Accelerated Failure Time)", TEAL, [
            "Fitur tabular (RMS, kurtosis, suhu, arus).",
            "Objektif survival/AFT cocok label titik dan selang (weak label).",
            "Lengan pohon/boosting utama.",
        ]),
        ("LSTM", "(Long Short-Term Memory)", NAVY2, [
            "Standar deep learning untuk deret waktu RUL.",
            "Pembanding sekuensial terhadap boosting.",
            "Jalur WL: loss survival / interval-censored.",
        ]),
        ("GRU", "(Gated Recurrent Unit)", COPPER, [
            "Pembanding DL yang lebih ringkas dari LSTM.",
            "Diminta bersama LSTM sebagai pembanding.",
            "Skema label sama dengan dua model lain.",
        ]),
    ]
    for i, (title, sub, accent, lines) in enumerate(cards):
        x = M + i * 298
        surface(s, x, 145, 285, 285, accent, "top")
        add_tb(s, x + 16, 165, 250, 24, title, size=15, bold=True, color=accent)
        add_tb(s, x + 16, 192, 250, 22, sub, size=11, color=MUTED)
        bullets(s, x + 16, 225, 250, 180, ["• " + L for L in lines], size=12)
    footer(s, page)
    return s


def s_rumusan(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB I  ·  1.2", "Rumusan masalah")
    add_tb(s, M, 95, W - 2 * M, 24,
           "Setelah justifikasi model — desain 6 lengan (bukan satu model saja).",
           size=12, color=MUTED)
    items = [
        ("1", "Bagaimana membentuk weak label dari riwayat kerusakan historis "
             "agar dipakai dalam pelatihan estimasi RUL?"),
        ("2", "Bagaimana XGBoost AFT, LSTM, dan GRU dirumuskan untuk RUL — "
             "masing-masing tanpa dan dengan weak label — pada data & metrik yang sama?"),
        ("3", "Sejauh mana pelatihan dengan weak label meningkatkan kinerja estimasi RUL "
             "dibanding tanpa weak label pada ketiga arsitektur tersebut?"),
    ]
    for i, (n, t) in enumerate(items):
        y = 135 + i * 100
        surface(s, M, y, W - 2 * M, 88, None)
        add_rect(s, M, y, 58, 88, TEAL if i < 2 else NAVY2)
        add_tb(s, M + 8, y + 28, 42, 32, n, size=22, bold=True,
               color=WHITE, align=2, font=FONT_DISPLAY)
        add_tb(s, M + 74, y + 18, W - 2 * M - 95, 55, t, size=14, color=INK)
    footer(s, page)
    return s


def s_tujuan_manfaat(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB I  ·  1.3–1.4", "Tujuan & manfaat")
    surface(s, M, 100, 430, 340, TEAL, "top")
    add_tb(s, M + 18, 118, 390, 22, "Tujuan", size=14, bold=True, color=TEAL)
    bullets(s, M + 18, 150, 390, 270, [
        "1. Mengembangkan pembentukan weak label (selang) dari pola riwayat kerusakan untuk pelatihan RUL.",
        "2. Merumuskan XGBoost AFT, LSTM, dan GRU — masing-masing tanpa dan dengan weak label — pada data & metrik sama.",
        "3. Mengevaluasi apakah weak label meningkatkan kinerja (RMSE & skor) pada ketiga arsitektur.",
        "4. Menyediakan tabel fitur dari node biaya-rendah pada testbed 60 W (data pendukung).",
    ], size=12)
    surface(s, M + 450, 100, 420, 340, COPPER, "top")
    add_tb(s, M + 468, 118, 380, 22, "Manfaat", size=14, bold=True, color=COPPER)
    bullets(s, M + 468, 150, 380, 270, [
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
        ("1", "Lantai", "Data + pola WL → gejala abnormal", "Wajib", TEAL),
        ("2", "Target", "RUL · 6 lengan ± weak label", "Judul sekarang", NAVY2),
        ("3", "Stretch", "PdM IoT + Android", "Opsional", MUTED),
    ]
    for i, (n, title, body, badge, col) in enumerate(stages):
        x = M + i * 298
        surface(s, x, 95, 285, 155, None)
        add_rect(s, x, 95, 285, 40, col)
        add_tb(s, x + 14, 102, 40, 28, n, size=16, bold=True, color=WHITE, font=FONT_DISPLAY)
        add_tb(s, x + 52, 105, 210, 24, title, size=14, bold=True, color=WHITE)
        add_tb(s, x + 14, 150, 255, 50, body, size=12, color=INK)
        add_tb(s, x + 14, 215, 255, 22, badge, size=11, bold=True, color=col)

    surface(s, M, 275, W - 2 * M, 175, COPPER, "left")
    add_tb(s, M + 18, 288, 200, 22, "Batas (1.5)", size=13, bold=True, color=COPPER)
    bullets(s, M + 18, 318, W - 2 * M - 40, 120, [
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
    surface(s, M, 95, 380, 320, TEAL, "top")
    add_tb(s, M + 16, 112, 350, 22, "TPM, CBM & PHM", size=13, bold=True, color=TEAL)
    bullets(s, M + 16, 145, 350, 250, [
        "• TPM: partisipasi & keandalan peralatan (Nakajima).",
        "• CBM: keputusan berbasis kondisi, bukan kalender (Mobley; Jardine).",
        "• PHM: dari diagnosis ke prognosis (prediksi kesehatan).",
        "• Empat proses generik: akuisisi → fitur → kesehatan → RUL.",
    ], size=13)
    phm = os.path.join(ASET, "png_phm_4proses.png")
    add_pic(s, phm, M + 405, 100, 465, 300)
    add_tb(s, M, 430, W - 2 * M, 28,
           "Memperdalam Bab I: dari evolusi perawatan ke kerangka CBM/PHM menuju RUL.",
           size=11, color=MUTED)
    footer(s, page)
    return s


def s_rul(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB II  ·  2.3", "Remaining Useful Life (RUL)")
    surface(s, M, 95, W - 2 * M, 90, TEAL, "left")
    add_tb(s, M + 18, 112, W - 2 * M - 40, 60,
           "RUL(t) = waktu tersisa hingga ambang gagal. Estimasi berbasis data umumnya "
           "membutuhkan jejak degradasi run-to-failure dengan label kuat.",
           size=14, color=INK)
    cols = [
        ("Definisi", TEAL, ["Sisa umur berguna", "Ambang gagal eksplisit", "Luaran utama PdM/PHM"]),
        ("Syarat data klasik", NAVY2, ["RTF berlabel", "Siklus sehat→gagal", "Cold-start sulit"]),
        ("Benchmark", COPPER, ["FEMTO-PRONOSTIA (utama)", "C-MAPSS (metrik)", "Nectoux; Saxena et al."]),
    ]
    for i, (t, col, lines) in enumerate(cols):
        x = M + i * 298
        surface(s, x, 210, 285, 220, col, "top")
        add_tb(s, x + 16, 230, 250, 24, t, size=14, bold=True, color=col)
        bullets(s, x + 16, 270, 250, 140, ["• " + L for L in lines], size=13)
    footer(s, page)
    return s


def s_survival(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB II  ·  2.4", "Keandalan & survival analysis")
    pic = os.path.join(ASET, "png_survival_ke_aft.png")
    add_pic(s, pic, M, 95, W - 2 * M, 210)
    surface(s, M, 320, W - 2 * M, 130, COPPER, "left")
    add_tb(s, M + 18, 335, W - 2 * M - 40, 100,
           "Weibull, Kaplan–Meier, dan Cox memberi kerangka waktu-sampai-gagal dan sensor. "
           "Kerangka itu menjembatani ke objektif Accelerated Failure Time — termasuk "
           "XGBoost AFT — serta loss survival/interval-censored pada LSTM/GRU jalur weak label.",
           size=13, color=INK)
    footer(s, page)
    return s


def s_getaran_mcsa(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB II  ·  2.5", "Getaran & Motor Current Signature Analysis")
    surface(s, M, 92, 430, 175, TEAL, "top")
    add_tb(s, M + 16, 105, 400, 20, "Getaran", size=13, bold=True, color=TEAL)
    bullets(s, M + 16, 130, 400, 120, [
        "• Peka terhadap cacat mekanis (Randall & Antoni).",
        "• Fitur: RMS / Root Mean Square (energi), kurtosis (impuls).",
        "• Dipakai luas pada bearing / gearbox.",
    ], size=12)
    surface(s, M + 450, 92, 420, 175, NAVY2, "top")
    add_tb(s, M + 466, 105, 390, 20, "MCSA / arus", size=13, bold=True, color=NAVY2)
    bullets(s, M + 466, 130, 390, 120, [
        "• Arus = gejala beban & anomali listrik/mekanis (Thomson & Fenger).",
        "• Di tesis: fitur (X), bukan label (Y).",
        "• PZEM 10 A pada kabel 220 V (bukan keluaran drive).",
    ], size=12)
    rms = os.path.join(ASET, "png_eq_rms_only.png")
    kurt = os.path.join(ASET, "png_eq_kurt_only.png")
    if not os.path.exists(rms):
        rms = os.path.join(ASET, "png_rumus_rms.png")
    if not os.path.exists(kurt):
        kurt = os.path.join(ASET, "png_rumus_kurtosis.png")
    add_pic(s, rms, M, 285, 430, 95)
    add_pic(s, kurt, M + 450, 285, 420, 95)
    add_tb(s, M, 390, 430, 55,
           "xi = sampel getaran · N = panjang jendela · RMS = akar kuadrat rata-rata",
           size=10, color=MUTED)
    add_tb(s, M + 450, 390, 420, 55,
           "K = kurtosis · x̄ = rata-rata · σ = simpangan baku · N = panjang jendela",
           size=10, color=MUTED)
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
        y = 100 + i * 88
        surface(s, M, y, W - 2 * M, 78, None)
        add_rect(s, M, y, 170, 78, col)
        add_tb(s, M + 8, y + 26, 154, 28, name, size=13, bold=True, color=WHITE, align=2)
        add_tb(s, M + 190, y + 26, 500, 28, desc, size=13, color=INK)
        add_tb(s, M + 710, y + 26, 150, 28, status, size=12, bold=True, color=col, align=3)
    add_tb(s, M, 455, W - 2 * M, 24,
           "Fitur dari getaran/MCSA menjadi masukan XGBoost AFT, LSTM, dan GRU (± weak label).",
           size=11, color=MUTED)
    footer(s, page)
    return s


def s_weak_sup(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB II  ·  2.7", "Weakly supervised learning")
    surface(s, M, 95, 400, 330, TEAL, "top")
    add_tb(s, M + 16, 112, 370, 22, "Inti konsep", size=13, bold=True, color=TEAL)
    bullets(s, M + 16, 145, 370, 260, [
        "• Label tidak lengkap / tidak tepat / selang (Zhou 2018).",
        "• Di RUL: selang sisa waktu dari pola log historis.",
        "• Bukan MSE pada “titik palsu”.",
        "• LSTM/GRU: loss survival / interval-censored.",
        "• XGBoost: objektif AFT dengan bound label.",
    ], size=13)
    weak = os.path.join(ASET, "png_selang_weak_label.png")
    add_pic(s, weak, M + 425, 100, 445, 310)
    footer(s, page)
    return s


def s_alur_sensor(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB II  ·  2.8", "Alur data sensor (informasi)")
    alur = os.path.join(ASET, "png_alur_fitur.png")
    add_pic(s, alur, M, 95, W - 2 * M, 270)
    surface(s, M, 385, W - 2 * M, 70, TEAL, "left")
    add_tb(s, M + 16, 398, W - 2 * M - 40, 45,
           "Alur sensor → fitur sebagai konteks. Arsitektur IoT/Android utuh bukan objek "
           "utama (Tahap 3 stretch). Rekaman uji dihitung dari CSV microSD.",
           size=12, color=INK)
    footer(s, page)
    return s


def s_terkait(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB II  ·  2.9", "Penelitian terkait")
    tab = os.path.join(ASET, "png_penelitian_terkait.png")
    add_pic(s, tab, M, 90, W - 2 * M, 360)
    footer(s, page)
    return s


def s_sintesis(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "BAB II  ·  sintesis", "Celah → kontribusi")
    surface(s, M, 100, 430, 340, COPPER, "top")
    add_tb(s, M + 18, 118, 390, 22, "Celah yang diisi", size=14, bold=True, color=COPPER)
    bullets(s, M + 18, 155, 390, 260, [
        "• RUL klasik bergantung RTF berlabel kuat.",
        "• Cold-start: sensor baru tanpa siklus gagal lokal.",
        "• Log historis ada, belum jadi label model sensor.",
        "• Weak supervision belum diadaptasi ke RUL industri.",
    ], size=13)
    surface(s, M + 450, 100, 420, 340, TEAL, "top")
    add_tb(s, M + 468, 118, 380, 22, "Klaim kontribusi", size=14, bold=True, color=TEAL)
    bullets(s, M + 468, 155, 380, 260, [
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
        ("Data", TEAL, [
            "FEMTO — utama (RTF)",
            "C-MAPSS — acuan metrik",
            "Testbed gearbox 60 W",
            "Log pabrik = contoh struktur label",
            "CSV uji di microSD",
        ]),
        ("Fitur", NAVY2, [
            "RMS, kurtosis getaran",
            "Suhu",
            "Arus PZEM 10 A / 220 V",
            "Normalisasi / relatif",
            "(bukan ampere absolut lintas daya)",
        ]),
        ("Metrik", COPPER, [
            "RMSE",
            "Skor asimetris (PHM)",
            "Bandingkan tanpa vs dengan WL",
            "Split & fitur sama",
            "Hanya penyandian label berubah",
        ]),
    ]
    for i, (t, col, lines) in enumerate(blocks):
        x = M + i * 298
        surface(s, x, 95, 285, 235, col, "top")
        add_tb(s, x + 14, 112, 255, 22, t, size=14, bold=True, color=col)
        bullets(s, x + 14, 145, 255, 170, ["• " + L for L in lines], size=12)
    rmse = os.path.join(ASET, "png_eq_rmse_only.png")
    skor = os.path.join(ASET, "png_eq_skor_only.png")
    if not os.path.exists(rmse):
        rmse = os.path.join(ASET, "png_rumus_rmse.png")
    if not os.path.exists(skor):
        skor = os.path.join(ASET, "png_rumus_skor.png")
    add_pic(s, rmse, M, 350, 430, 95)
    add_pic(s, skor, M + 450, 350, 420, 95)
    footer(s, page)
    return s


def s_matriks(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "METODE  ·  model", "Matriks enam lengan")
    add_tb(s, M, 92, W - 2 * M, 22,
           "Tiga arsitektur × dua penyandian label. CNN hanya di tinjauan pustaka.",
           size=12, color=MUTED)
    headers = ["", "Tanpa weak label\r(label titik)", "Dengan weak label\r(selang / censored)"]
    models = ["XGBoost AFT", "LSTM", "GRU"]
    col_w = [190, 335, 335]
    x0, y0, row_h = M, 125, 72
    x = x0
    for j, h in enumerate(headers):
        add_rect(s, x, y0, col_w[j], 50, NAVY if j else TEAL)
        add_tb(s, x + 6, y0 + 6, col_w[j] - 12, 40, h,
               size=11, bold=True, color=WHITE, align=2)
        x += col_w[j]
    for i, m in enumerate(models):
        y = y0 + 50 + i * row_h
        x = x0
        bg = WHITE if i % 2 == 0 else TEAL_LT
        for j in range(3):
            add_rect(s, x, y, col_w[j], row_h - 4, bg if j else NAVY2)
            if j == 0:
                add_tb(s, x + 6, y + 20, col_w[j] - 12, 28, m,
                       size=13, bold=True, color=WHITE, align=2)
            else:
                tip = ("batas bawah = batas atas\r= RUL diketahui" if j == 1 else
                       "interval-censored /\rsurvival loss")
                add_tb(s, x + 6, y + 14, col_w[j] - 12, 44, tip,
                       size=12, color=INK, align=2)
            x += col_w[j]
    surface(s, M, 400, W - 2 * M, 55, TEAL, "left")
    add_tb(s, M + 16, 412, W - 2 * M - 40, 35,
           "Data · fitur · pembagian · metrik = sama. Yang berubah antar sel: hanya penyandian label.",
           size=12, color=INK)
    footer(s, page)
    return s


def s_strong_weak(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "METODE  ·  label", "Strong label vs weak label")
    femto = os.path.join(ASET, "png_strong_label_femto.png")
    weak = os.path.join(ASET, "png_selang_weak_label.png")
    add_rect(s, M, 92, 430, 36, NAVY)
    add_tb(s, M + 14, 98, 400, 26, "Strong — FEMTO (titik RUL)",
           size=12, bold=True, color=WHITE)
    add_pic(s, femto, M, 136, 430, 200)
    add_rect(s, M + 450, 92, 420, 36, TEAL)
    add_tb(s, M + 464, 98, 390, 26, "Weak — selang dari pola log",
           size=12, bold=True, color=WHITE)
    add_pic(s, weak, M + 450, 136, 420, 200)
    add_tb(s, M, 350, 430, 28,
           "Contoh:  t = 70,  Tf = 100  →  RUL = 30",
           size=13, bold=True, color=NAVY)
    add_tb(s, M + 450, 345, 420, 36,
           "Contoh:  L = 90,  U = 120,  t = 70  →  RUL = [20, 50]",
           size=13, bold=True, color=TEAL)
    add_tb(s, M + 450, 385, 420, 40,
           "Prediksi di dalam [20, 50] = sah; di luar = dihukum (bukan MSE ke titik tengah).",
           size=11, color=MUTED)
    add_tb(s, M, 420, W - 2 * M, 28,
           "Jalur WL: LSTM/GRU memakai loss survival / interval-censored — bukan MSE titik palsu.",
           size=11, color=MUTED)
    footer(s, page)
    return s


def s_meja(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "METODE  ·  eksperimen", "Sinyal & meja uji 60 W")
    surface(s, M, 92, 360, 240, TEAL, "top")
    add_tb(s, M + 14, 108, 330, 20, "Node & rencana uji", size=13, bold=True, color=TEAL)
    bullets(s, M + 14, 138, 330, 180, [
        "• ESP32: getaran, suhu, arus (PZEM).",
        "• CSV → microSD; laptop boleh mati.",
        "• Baseline sehat → degradasi → ambang (RIG01).",
        "• Gate Jan 2027: CSV + RMSE/skor publik.",
        "• Paralel: (A) FEMTO · (B) meja 60 W.",
    ], size=12)
    pics = [
        ("png_node_sensor.png", M + 385),
        ("png_nameplate_motor.png", M + 560),
        ("png_pzem.png", M + 735),
    ]
    for name, x in pics:
        add_pic(s, os.path.join(ASET, name), x, 95, 155, 140)
    surface(s, M + 385, 250, 485, 82, COPPER, "left")
    add_tb(s, M + 400, 262, 455, 60,
           "IoT utuh + Android = Tahap 3 stretch. Nameplate & sesi tegangan rendah sudah lulus; "
           "microSD/PZEM/rpm poros menyusul.",
           size=11, color=INK)
    suhu = os.path.join(ASET, "png_suhu_pembacaan.png")
    add_pic(s, suhu, M, 355, 280, 100)
    meja = os.path.join(ASET, "png_meja_uji_motor.png")
    add_pic(s, meja, M + 300, 355, 280, 100)
    footer(s, page)
    return s


def s_gantt(pres, page):
    s = blank_slide(pres, OFF)
    content_header(s, "JADWAL", "Timeline penelitian (Gantt bulanan)")
    gantt = os.path.join(ASET, "png_gantt_bulanan.png")
    add_pic(s, gantt, M, 90, W - 2 * M, 325)
    add_tb(s, M, 425, W - 2 * M, 28,
           "Gate data ke dosen: awal Januari 2027  ·  Sumber: Timeline_Penelitian_Christopher_Gantt.xlsx",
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
        y = 95 + i * 58
        surface(s, M, y, W - 2 * M, 50, None)
        add_rect(s, M, y, 48, 50, col)
        add_tb(s, M + 6, y + 12, 36, 28, n, size=18, bold=True,
               color=WHITE, align=2, font=FONT_DISPLAY)
        add_tb(s, M + 60, y + 14, W - 2 * M - 80, 28, body, size=13, color=INK)
    surface(s, M, 285, 430, 165, COPPER, "top")
    add_tb(s, M + 16, 300, 390, 22, "Permasalahan yang perlu ditangani",
           size=12, bold=True, color=COPPER)
    bullets(s, M + 16, 330, 390, 105, [
        "• Cold-start & log historis belum jadi label.",
        "• Bukti empiris ± WL pada 3 arsitektur.",
        "• Domain shift → normalisasi fitur.",
    ], size=12)
    surface(s, M + 450, 285, 420, 165, TEAL, "top")
    add_tb(s, M + 466, 300, 390, 22, "Terkunci", size=12, bold=True, color=TEAL)
    bullets(s, M + 466, 330, 390, 105, [
        "• Judul belum diubah (target Tahap 2).",
        "• 6 lengan; CNN = pustaka saja.",
        "• Gate data: Jan 2027; IoT = stretch.",
    ], size=12)
    footer(s, page)
    return s


def s_thanks(pres, page):
    s = blank_slide(pres, NAVY)
    add_rect(s, 0, 0, 8, H, TEAL)
    add_rect(s, 0, 0, W, 4, TEAL)
    add_tb(s, M, 145, W - 2 * M, 55, "Terima kasih",
           size=44, bold=True, color=WHITE, align=2, font=FONT_DISPLAY)
    add_rect(s, W / 2 - 28, 215, 56, 3, COPPER)
    add_tb(s, M + 80, 240, W - 2 * M - 160, 55,
           "Kegagalan adalah koma, bukan titik.\r"
           "Kegagalan mengarahkan kita untuk terus belajar.",
           size=14, color=MIST, align=2)
    add_tb(s, M, 330, W - 2 * M, 26,
           "Christopher Roberto Panjaitan  ·  M0501252075",
           size=14, bold=True, color=WHITE, align=2)
    add_tb(s, M, 360, W - 2 * M, 24,
           "Magister Statistika dan Sains Data — IPB University",
           size=12, color=MUTED, align=2)
    logo = os.path.join(ASET, "png_logo_ipb.png")
    if os.path.exists(logo):
        add_pic(s, logo, W / 2 - 28, 410, 56, 56)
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
            if " / " in t and len(t) <= 12 and t[0].isdigit():
                sh.TextFrame.TextRange.Text = "%d / %d" % (i, total)
    return total


def export_all(pres):
    os.makedirs(PREVIEW, exist_ok=True)
    for i in range(1, pres.Slides.Count + 1):
        path = os.path.join(PREVIEW, "s%02d.png" % i)
        pres.Slides(i).Export(path, "PNG", 1600, 900)
        print("exported", os.path.basename(path))


def main():
    if os.path.exists(OUT_PPTX):
        try:
            os.remove(OUT_PPTX)
        except Exception as e:
            print("warn remove pptx", e)
    if os.path.exists(OUT_PPT):
        try:
            os.remove(OUT_PPT)
        except Exception as e:
            print("warn remove ppt", e)

    app = win32com.client.Dispatch("PowerPoint.Application")
    app.Visible = -1
    for i in range(app.Presentations.Count, 0, -1):
        try:
            n = app.Presentations(i).FullName
            if "Rev03_Aesthetic" in n:
                app.Presentations(i).Close()
        except Exception:
            pass

    pres = app.Presentations.Add()
    pres.PageSetup.SlideWidth = W
    pres.PageSetup.SlideHeight = H
    while pres.Slides.Count > 0:
        pres.Slides(1).Delete()

    builders = [
        ("01 cover", s_cover),
        ("02 outline", lambda p: s_outline(p, 2)),
        ("03 opener Bab I", lambda p: opener(
            p, "I", "Bab I — Pendahuluan",
            "Latar belakang, justifikasi model, rumusan, tujuan, manfaat, dan ruang lingkup", 3)),
        ("04 latar1", lambda p: s_latar1(p, 4)),
        ("05 latar2", lambda p: s_latar2(p, 5)),
        ("06 coldstart", lambda p: s_coldstart(p, 6)),
        ("07 fitur≠label", lambda p: s_fitur_label(p, 7)),
        ("08 jembatan model", lambda p: s_jembatan(p, 8)),
        ("09 rumusan", lambda p: s_rumusan(p, 9)),
        ("10 tujuan+manfaat", lambda p: s_tujuan_manfaat(p, 10)),
        ("11 ruang lingkup", lambda p: s_ruang_lingkup(p, 11)),
        ("12 opener Bab II", lambda p: opener(
            p, "II", "Bab II — Tinjauan Pustaka",
            "Dari TPM/CBM hingga weak label dan celah penelitian", 12)),
        ("13 tpm-cbm", lambda p: s_tpm_cbm(p, 13)),
        ("14 rul", lambda p: s_rul(p, 14)),
        ("15 survival", lambda p: s_survival(p, 15)),
        ("16 getaran", lambda p: s_getaran_mcsa(p, 16)),
        ("17 ml", lambda p: s_ml_rul(p, 17)),
        ("18 weak", lambda p: s_weak_sup(p, 18)),
        ("19 alur", lambda p: s_alur_sensor(p, 19)),
        ("20 terkait", lambda p: s_terkait(p, 20)),
        ("21 sintesis", lambda p: s_sintesis(p, 21)),
        ("22 opener metode", lambda p: opener(
            p, "III", "Metode ringkas",
            "Data, enam lengan eksperimen, dan desain label", 22)),
        ("23 data", lambda p: s_data_metrik(p, 23)),
        ("24 matriks", lambda p: s_matriks(p, 24)),
        ("25 strong-weak", lambda p: s_strong_weak(p, 25)),
        ("26 meja", lambda p: s_meja(p, 26)),
        ("27 gantt", lambda p: s_gantt(p, 27)),
        ("28 output", lambda p: s_output(p, 28)),
        ("29 thanks", lambda p: s_thanks(p, 29)),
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
    print("done ->", OUT_PPTX)


if __name__ == "__main__":
    main()
