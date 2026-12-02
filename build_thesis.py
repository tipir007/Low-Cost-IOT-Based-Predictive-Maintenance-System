# -*- coding: utf-8 -*-
"""
Pembangun dokumen tesis (Bab 1 Pendahuluan) dengan format IPB.
Output: Thesis_Christopher_Roberto.docx
"""
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os

OUT = os.path.join(os.path.dirname(__file__), "Thesis_Christopher_Roberto.docx")

FONT = "Times New Roman"
SIZE = 12
INDENT = Cm(1.0)

doc = Document()

# ---- Base style ----
normal = doc.styles["Normal"]
normal.font.name = FONT
normal.font.size = Pt(SIZE)
normal.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
pf = normal.paragraph_format
pf.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
pf.space_after = Pt(0)
pf.space_before = Pt(0)

# ---- Page setup (IPB: top 3, bottom 3, left 4, right 3 cm; A4) ----
sec = doc.sections[0]
sec.page_height = Cm(29.7)
sec.page_width = Cm(21.0)
sec.top_margin = Cm(3)
sec.bottom_margin = Cm(3)
sec.left_margin = Cm(4)
sec.right_margin = Cm(3)


def add_page_number(section):
    """Page number at bottom-center."""
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    fld1 = OxmlElement("w:fldChar"); fld1.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = "PAGE"
    fld2 = OxmlElement("w:fldChar"); fld2.set(qn("w:fldCharType"), "end")
    run._r.append(fld1); run._r.append(instr); run._r.append(fld2)
    run.font.name = FONT; run.font.size = Pt(SIZE)


add_page_number(sec)


def chapter_title(text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(12)
    r = p.add_run(text)
    r.bold = True
    r.font.name = FONT; r.font.size = Pt(SIZE)
    return p


def subheading(text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run(text)
    r.bold = True
    r.font.name = FONT; r.font.size = Pt(SIZE)
    return p


def _add_runs(p, text):
    """Tambah run ke paragraf; segmen di antara tanda * dicetak miring.
    Contoh: "estimasi *Remaining Useful Life* (RUL)" -> 'Remaining Useful Life' miring."""
    italic = False
    for part in text.split("*"):
        if part:
            r = p.add_run(part)
            r.font.name = FONT
            r.font.size = Pt(SIZE)
            r.italic = italic
        italic = not italic
    return p


def body(text, indent=True):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if indent:
        p.paragraph_format.first_line_indent = INDENT
    _add_runs(p, text)
    return p


def numbered(text, indent_level=0):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.left_indent = Cm(1.0 + indent_level)
    p.paragraph_format.first_line_indent = Cm(-0.5)
    p.paragraph_format.space_after = Pt(6)
    _add_runs(p, text)
    return p


def table_caption(text):
    """Caption tabel diletakkan DI ATAS tabel (konvensi IPB)."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    p.paragraph_format.keep_with_next = True
    _add_runs(p, text)
    return p


def _set_cell(cell, text, bold=False, size=10):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    italic = False
    for part in text.split("*"):
        if part:
            r = p.add_run(part)
            r.font.name = FONT
            r.font.size = Pt(size)
            r.bold = bold
            r.italic = italic
        italic = not italic


def add_table(headers, rows, size=10):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(headers):
        _set_cell(t.rows[0].cells[i], h, bold=True, size=size)
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            _set_cell(cells[i], val, size=size)
    # Ulang baris header di tiap halaman + cegah satu baris terbelah antar halaman
    hdr_trPr = t.rows[0]._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader"); th.set(qn("w:val"), "true"); hdr_trPr.append(th)
    for row in t.rows:
        cs = OxmlElement("w:cantSplit")
        row._tr.get_or_add_trPr().append(cs)
    return t


def reference(text):
    """Entri Daftar Pustaka: indentasi menggantung (hanging indent), spasi tunggal."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.left_indent = Cm(1.0)
    p.paragraph_format.first_line_indent = Cm(-1.0)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    _add_runs(p, text)
    return p


# ---- Pembangun persamaan (Office Math / OMML) agar rumus tampil standar ----
_MATH = "http://schemas.openxmlformats.org/officeDocument/2006/math"
_XML = "http://www.w3.org/XML/1998/namespace"


def _m(tag):
    from lxml import etree
    return etree.Element("{%s}%s" % (_MATH, tag))


def _mv(el, val):
    el.set("{%s}val" % _MATH, val)


def m_run(text, plain=False):
    """Run matematika. plain=True untuk singkatan (RMS, RMSE) agar tegak, bukan hasil kali variabel."""
    r = _m("r")
    if plain:
        rPr = _m("rPr")
        sty = _m("sty")
        _mv(sty, "p")
        rPr.append(sty)
        r.append(rPr)
    t = _m("t")
    t.set("{%s}space" % _XML, "preserve")
    t.text = text
    r.append(t)
    return r


def m_sub(base, sub):
    el = _m("sSub")
    e = _m("e"); e.append(base); el.append(e)
    s = _m("sub"); s.append(sub); el.append(s)
    return el


def m_sup(base, sup):
    el = _m("sSup")
    e = _m("e"); e.append(base); el.append(e)
    s = _m("sup"); s.append(sup); el.append(s)
    return el


def m_frac(numer, denom):
    el = _m("f")
    num = _m("num")
    den = _m("den")
    for x in numer:
        num.append(x)
    for x in denom:
        den.append(x)
    el.append(num); el.append(den)
    return el


def m_sqrt(items):
    el = _m("rad")
    pr = _m("radPr")
    hide = _m("degHide"); _mv(hide, "1"); pr.append(hide)
    el.append(pr)
    el.append(_m("deg"))
    e = _m("e")
    for x in items:
        e.append(x)
    el.append(e)
    return el


def m_sum(lower, upper, body):
    el = _m("nary")
    pr = _m("naryPr")
    ch = _m("chr"); _mv(ch, "\u2211"); pr.append(ch)
    lim = _m("limLoc"); _mv(lim, "undOvr"); pr.append(lim)
    el.append(pr)
    sub = _m("sub")
    for x in lower:
        sub.append(x)
    sup = _m("sup")
    for x in upper:
        sup.append(x)
    e = _m("e")
    for x in body:
        e.append(x)
    el.append(sub); el.append(sup); el.append(e)
    return el


def m_paren(items, beg="(", end=")"):
    el = _m("d")
    pr = _m("dPr")
    b = _m("begChr"); _mv(b, beg); pr.append(b)
    en = _m("endChr"); _mv(en, end); pr.append(en)
    g = _m("grow"); _mv(g, "1"); pr.append(g)
    el.append(pr)
    e = _m("e")
    for x in items:
        e.append(x)
    el.append(e)
    return el


def m_hat(base):
    el = _m("acc")
    pr = _m("accPr")
    ch = _m("chr"); _mv(ch, "\u0302"); pr.append(ch)
    el.append(pr)
    e = _m("e"); e.append(base); el.append(e)
    return el


def m_bar(base):
    el = _m("bar")
    pr = _m("barPr")
    pos = _m("pos"); _mv(pos, "top"); pr.append(pos)
    el.append(pr)
    e = _m("e"); e.append(base); el.append(e)
    return el


def m_cases(rows):
    """Fungsi bertingkat: kurung kurawal kiri + matriks dua kolom (rumus, syarat)."""
    brace = _m("d")
    pr = _m("dPr")
    b = _m("begChr"); _mv(b, "{"); pr.append(b)
    en = _m("endChr"); _mv(en, ""); pr.append(en)
    g = _m("grow"); _mv(g, "1"); pr.append(g)
    brace.append(pr)
    outer = _m("e")
    mat = _m("m")
    mPr = _m("mPr")
    mcs = _m("mcs")
    for _ in range(2):
        mc = _m("mc")
        mcPr = _m("mcPr")
        count = _m("count"); _mv(count, "1"); mcPr.append(count)
        jc = _m("mcJc"); _mv(jc, "left"); mcPr.append(jc)
        mc.append(mcPr)
        mcs.append(mc)
    mPr.append(mcs)
    mat.append(mPr)
    for row in rows:
        mr = _m("mr")
        for cell in row:
            ce = _m("e")
            for item in cell:
                ce.append(item)
            mr.append(ce)
        mat.append(mr)
    outer.append(mat)
    brace.append(outer)
    return brace


def _omath(parts):
    om = _m("oMath")
    for part in parts:
        om.append(part)
    return om


def equation(parts, number):
    """Persamaan OMML di tengah, nomor rata kanan."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    tabs = p.paragraph_format.tab_stops
    tabs.add_tab_stop(Cm(7.0), WD_TAB_ALIGNMENT.CENTER)
    tabs.add_tab_stop(Cm(14.0), WD_TAB_ALIGNMENT.RIGHT)
    tab = p.add_run("\t")
    tab.font.name = FONT
    tab.font.size = Pt(SIZE)
    p._p.append(_omath(parts))
    num = p.add_run("\t(" + str(number) + ")")
    num.font.name = FONT
    num.font.size = Pt(SIZE)
    return p


def _add_piece(p, piece):
    """piece: string teks biasa, atau list elemen matematika (disisipkan sebagai oMath)."""
    if isinstance(piece, str):
        r = p.add_run(piece)
        r.font.name = FONT
        r.font.size = Pt(SIZE)
    else:
        p._p.append(_omath(piece))


def keterangan(pairs):
    """Blok 'Keterangan:'. Simbol berupa list elemen matematika; definisi string atau campuran."""
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run("Keterangan:")
    r.font.name = FONT
    r.font.size = Pt(SIZE)
    for sym, definition in pairs:
        pp = doc.add_paragraph()
        pp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
        pp.paragraph_format.left_indent = Cm(1.25)
        pp.paragraph_format.first_line_indent = Cm(-0.75)
        pp.paragraph_format.space_after = Pt(0)
        _add_piece(pp, sym)
        _add_piece(pp, " : ")
        if isinstance(definition, list):
            for piece in definition:
                _add_piece(pp, piece)
        else:
            _add_piece(pp, definition)


def figure(img_path, caption, width_cm=13.0):
    """Sisip gambar (tengah) + caption DI BAWAH (konvensi IPB)."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.add_run().add_picture(img_path, width=Cm(width_cm))
    c = doc.add_paragraph()
    c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    c.paragraph_format.space_after = Pt(12)
    c.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    _add_runs(c, caption)


_TEMP_FIGS = []


def make_flow(steps, path, width=6.0, box_h=1.05, gap=0.5, fc="#eaf2fb", ec="#2c5f9e"):
    """Buat diagram alir vertikal (kotak + panah) via matplotlib, simpan ke path."""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import FancyBboxPatch
    n = len(steps)
    fig_h = n * box_h + (n - 1) * gap + 0.3
    fig, ax = plt.subplots(figsize=(width, fig_h))
    ax.set_xlim(0, 10); ax.set_ylim(0, fig_h); ax.axis("off")
    bw = 9.0; bx = (10 - bw) / 2.0
    y = fig_h - 0.15 - box_h
    bottoms, tops = [], []
    for s in steps:
        ax.add_patch(FancyBboxPatch((bx, y), bw, box_h,
                     boxstyle="round,pad=0.02,rounding_size=0.10",
                     fc=fc, ec=ec, lw=1.4))
        ax.text(5, y + box_h / 2.0, s, ha="center", va="center", fontsize=8.6)
        bottoms.append(y); tops.append(y + box_h)
        y -= (box_h + gap)
    for i in range(n - 1):
        ax.annotate("", xy=(5, tops[i + 1]), xytext=(5, bottoms[i]),
                    arrowprops=dict(arrowstyle="-|>", color=ec, lw=1.5))
    fig.savefig(path, dpi=200, bbox_inches="tight")
    plt.close(fig)
    _TEMP_FIGS.append(path)
    return path


# ==================== I PENDAHULUAN ====================
chapter_title("I PENDAHULUAN")

# ---------- 1.1 Latar Belakang ----------
subheading("1.1 Latar Belakang")

body(
    "Industri manufaktur modern sangat bergantung pada keandalan mesin produksi untuk "
    "menjaga kontinuitas operasi, mutu produk, dan efisiensi biaya. Kerusakan mesin yang "
    "tidak terencana (*unplanned downtime*) tidak hanya menghentikan proses produksi, tetapi "
    "juga menimbulkan kerugian finansial yang besar melalui kehilangan output, kerusakan "
    "komponen lanjutan, pemborosan energi, serta risiko keselamatan kerja. Oleh karena itu, "
    "strategi perawatan mesin yang efektif menjadi salah satu faktor penentu daya saing "
    "sebuah industri manufaktur."
)

body(
    "Strategi perawatan telah berevolusi dari perawatan korektif (*corrective maintenance*) "
    "yang bersifat reaktif, menuju perawatan preventif (*preventive maintenance*) yang "
    "terjadwal, hingga perawatan prediktif (*predictive maintenance*) yang berbasis kondisi "
    "aktual mesin. Dalam kerangka *Total Productive Maintenance* (TPM), tujuan akhir yang "
    "ingin dicapai adalah kondisi *zero breakdown* melalui deteksi dini terhadap gejala "
    "kerusakan (Nakajima 1988). Perawatan prediktif dinilai paling efisien karena tindakan "
    "perawatan hanya dilakukan ketika benar-benar diperlukan, sehingga dapat menekan biaya "
    "perawatan sekaligus meminimalkan downtime (Mobley 2002)."
)

body(
    "Inti dari perawatan prediktif adalah kemampuan untuk memantau kondisi mesin secara "
    "berkelanjutan dan memprediksi kapan sebuah komponen akan mengalami kegagalan. Salah satu "
    "luaran terpenting dalam perawatan prediktif adalah estimasi sisa umur pakai atau "
    "*Remaining Useful Life* (RUL), yaitu perkiraan rentang waktu operasi yang masih tersisa "
    "sebelum suatu komponen tidak lagi mampu menjalankan fungsinya (Jardine *et al.* 2006). "
    "Estimasi RUL yang akurat memungkinkan perencanaan perawatan yang optimal, pengelolaan "
    "suku cadang yang lebih baik, serta pengambilan keputusan operasional yang lebih percaya "
    "diri (Lei *et al.* 2018)."
)

body(
    "Data kondisi yang dipakai untuk estimasi RUL berupa deret waktu getaran, suhu, dan arus "
    "motor. Getaran peka terhadap kerusakan mekanis, suhu mencerminkan kondisi termal, dan "
    "sinyal arus dapat dianalisis untuk menangkap gejala mekanis maupun kelistrikan. Deret "
    "waktu itulah yang menjadi masukan model. Alur dari sinyal sensor sampai fitur diuraikan "
    "kemudian hanya sebagai informasi asal data."
)

body(
    "Penelitian ini berada pada ranah pemodelan estimasi RUL. Model berbasis data umumnya "
    "membutuhkan data degradasi lengkap dari kondisi sehat hingga rusak (*run-to-failure*) "
    "yang disertai label kegagalan. Ketersediaan data semacam ini menjadi asumsi utama pada "
    "dataset acuan seperti C-MAPSS (Saxena *et al.* 2008) dan PRONOSTIA (Nectoux *et al.* 2012)."
)

body(
    "Pada praktiknya, mesin yang baru saja dilengkapi sensor belum memiliki satu pun siklus "
    "kegagalan yang terekam oleh sensor, sehingga model tidak dapat dilatih pada tahap awal. "
    "Kondisi ini dikenal sebagai persoalan awal-dingin (*cold-start problem*) dalam perawatan "
    "prediktif."
)

body(
    "Di sisi lain, sebagian besar pabrik sesungguhnya telah memiliki riwayat kerusakan mesin "
    "yang terdokumentasi selama bertahun-tahun, baik melalui sistem manajemen perawatan "
    "terkomputerisasi (*Computerized Maintenance Management System*/CMMS) maupun catatan "
    "*breakdown* dan *minor stop*. Riwayat kerusakan ini memuat informasi berharga mengenai "
    "kapan, di mana, dan jenis kegagalan apa yang terjadi, namun selama ini belum "
    "dimanfaatkan secara optimal untuk membangun model berbasis sensor karena tidak memuat "
    "data kondisi mesin secara langsung. Informasi yang tidak presisi namun tersedia dalam "
    "jumlah besar seperti ini berpotensi digunakan sebagai label lemah (*weak label*) dalam "
    "kerangka pembelajaran dengan supervisi lemah (*weakly supervised learning*) (Zhou 2018)."
)

body(
    "Berdasarkan uraian tersebut, penelitian ini berada pada sistem perawatan prediktif "
    "berbasis *Internet of Things* (IoT) biaya-rendah untuk mesin industri manufaktur. "
    "Riwayat kerusakan historis, yang memuat waktu kejadian tetapi tidak memuat sinyal, "
    "dipakai sebagai *weak label* bagi data sensor yang memuat sinyal tetapi belum memuat "
    "label kegagalan. Model estimasi RUL yang dikaji adalah *extreme gradient boosting* "
    "(XGBoost) (Chen dan Guestrin 2016), dengan fungsi tujuan waktu-hingga-kegagalan "
    "(Barnwal *et al.* 2022). Model yang sama dilatih tanpa *weak label* dan dengan *weak "
    "label*. Fitur dan pengaturan model dikunci sama, sehingga yang dibandingkan hanyalah "
    "pemakaian *weak label*."
)

body(
    "Dengan pendekatan ini, estimasi RUL dapat diuji sejak label sensor masih terbatas, "
    "dengan memanfaatkan catatan kerusakan yang sudah dimiliki. Kerangka pemodelan bersifat "
    "umum untuk mesin berputar di industri manufaktur, dan divalidasi pada dataset publik "
    "*run-to-failure* serta studi kasus mesin industri."
)

# ---------- 1.2 Rumusan Masalah ----------
subheading("1.2 Perumusan Masalah")
body(
    "Berdasarkan latar belakang di atas, permasalahan yang dirumuskan dalam penelitian ini "
    "adalah sebagai berikut:", indent=False
)
numbered(
    "1. Bagaimana membentuk *weak label* dari riwayat kerusakan historis agar dapat dipakai "
    "dalam pelatihan estimasi *Remaining Useful Life*?"
)
numbered(
    "2. Bagaimana model XGBoost untuk estimasi RUL dirumuskan, termasuk cara *weak label* "
    "masuk ke dalam pelatihan model tersebut?"
)
numbered(
    "3. Sejauh mana pelatihan dengan *weak label* meningkatkan kinerja estimasi RUL pada "
    "model XGBoost yang sama dibandingkan pelatihan tanpa *weak label*?"
)

# ---------- 1.3 Tujuan ----------
subheading("1.3 Tujuan Penelitian")
body(
    "Tujuan umum penelitian ini adalah mengkaji sistem perawatan prediktif berbasis IoT "
    "biaya-rendah yang memanfaatkan riwayat kerusakan historis sebagai *weak label* untuk "
    "estimasi *Remaining Useful Life* pada mesin industri manufaktur. Estimasi dilakukan "
    "dengan model XGBoost, dibandingkan pada pelatihan tanpa *weak label* dan pelatihan "
    "dengan *weak label*. Secara khusus, penelitian ini bertujuan untuk:", indent=False
)
numbered(
    "1. Mengembangkan cara pembentukan *weak label* dari riwayat kerusakan historis untuk "
    "pelatihan estimasi RUL."
)
numbered(
    "2. Merumuskan model XGBoost untuk estimasi RUL dan cara memasukkan *weak label* ke dalam "
    "pelatihannya, dengan pengaturan model yang sama pada kedua skema."
)
numbered(
    "3. Mengevaluasi kinerja model XGBoost tanpa *weak label* dan dengan *weak label* "
    "menggunakan RMSE dan fungsi skor asimetris."
)

# ---------- 1.4 Manfaat ----------
subheading("1.4 Manfaat Penelitian")
body(
    "Penelitian ini diharapkan memberikan manfaat sebagai berikut:", indent=False
)
numbered(
    "1. Manfaat teoretis, yaitu memberikan kontribusi metodologis berupa kerangka weak-"
    "supervised untuk estimasi RUL yang memanfaatkan riwayat kerusakan historis sebagai "
    "sumber label lemah dalam mengatasi persoalan cold-start."
)
numbered(
    "2. Manfaat praktis, yaitu menunjukkan bahwa catatan kerusakan yang sudah tersimpan di "
    "pabrik dapat dipakai untuk memulai estimasi RUL ketika data sensor belum memiliki banyak "
    "siklus kegagalan, sehingga perencanaan perawatan tidak harus menunggu label yang lengkap."
)

# ---------- 1.5 Ruang Lingkup ----------
subheading("1.5 Ruang Lingkup Penelitian")
body(
    "Agar penelitian lebih terarah, ditetapkan ruang lingkup dan batasan sebagai berikut:",
    indent=False
)
numbered(
    "1. Objek penelitian difokuskan pada mesin berputar (*rotating machinery*) di industri "
    "manufaktur, seperti motor penggerak beserta komponennya."
)
numbered(
    "2. Parameter kondisi yang digunakan dibatasi pada arus motor, getaran, dan suhu."
)
numbered(
    "3. Riwayat kerusakan historis yang digunakan bersumber dari catatan breakdown/minor stop "
    "dan telah dianonimkan untuk menjaga kerahasiaan perusahaan."
)
numbered(
    "4. Validasi metode dilakukan menggunakan dataset publik *run-to-failure* dan studi kasus "
    "pada mesin industri; kerangka yang dihasilkan bersifat umum dan tidak terbatas pada satu "
    "jenis industri tertentu."
)
numbered(
    "5. Kajian dibatasi pada pemodelan estimasi RUL. Alur pemrosesan data dari sensor sampai "
    "fitur masukan model diuraikan sebagai informasi."
)
numbered(
    "6. Model yang dikaji hanya XGBoost. Kedua skema memakai pengaturan model yang sama; yang "
    "dibedakan adalah ada atau tidaknya *weak label*."
)

# ==================== II TINJAUAN PUSTAKA ====================
doc.add_page_break()
chapter_title("II TINJAUAN PUSTAKA")

# ---------- 2.1 Konsep Perawatan dan TPM ----------
subheading("2.1 Konsep Perawatan dan Total Productive Maintenance")
body(
    "Perawatan (*maintenance*) didefinisikan sebagai keseluruhan aktivitas yang dilakukan "
    "untuk mempertahankan atau mengembalikan suatu aset pada kondisi yang mampu menjalankan "
    "fungsi yang diharapkan. Secara umum, strategi perawatan dapat dikelompokkan menjadi tiga "
    "paradigma utama, yaitu perawatan korektif (*corrective maintenance*) yang dilakukan "
    "setelah terjadi kegagalan, perawatan preventif (*preventive maintenance*) yang dilakukan "
    "secara terjadwal berdasarkan waktu atau pemakaian, serta perawatan prediktif "
    "(*predictive maintenance*) yang dilakukan berdasarkan kondisi aktual mesin. Perawatan "
    "korektif berisiko menimbulkan *downtime* tak terencana, sedangkan perawatan preventif "
    "berpotensi menimbulkan perawatan berlebih (*over-maintenance*) karena komponen diganti "
    "meskipun masih layak pakai."
)
body(
    "Konsep *Total Productive Maintenance* (TPM) yang diperkenalkan oleh Nakajima (1988) "
    "menempatkan perawatan sebagai tanggung jawab bersama seluruh elemen organisasi dengan "
    "tujuan akhir mencapai kondisi tanpa kerusakan (*zero breakdown*), tanpa cacat, dan tanpa "
    "kecelakaan. TPM menekankan pentingnya deteksi dini terhadap gejala kerusakan agar "
    "tindakan dapat diambil sebelum kegagalan benar-benar terjadi. Dalam kerangka ini, "
    "kemampuan memprediksi kerusakan menjadi prasyarat untuk menekan salah satu kerugian "
    "utama (*six big losses*), yaitu kerugian akibat kerusakan peralatan."
)
body(
    "Perawatan prediktif dinilai paling efisien secara biaya karena tindakan perawatan hanya "
    "dilakukan ketika indikator kondisi menunjukkan kebutuhan nyata (Mobley 2002). Pendekatan "
    "ini menuntut pemantauan kondisi mesin secara berkelanjutan serta metode analisis yang "
    "mampu menerjemahkan data pemantauan menjadi informasi kesehatan mesin yang dapat "
    "ditindaklanjuti."
)

# ---------- 2.2 CBM & Prognostics ----------
subheading("2.2 Condition-Based Maintenance dan Prognostics and Health Management")
body(
    "Perawatan berbasis kondisi (*Condition-Based Maintenance*/CBM) merupakan implementasi "
    "perawatan prediktif yang keputusan perawatannya didasarkan pada informasi kondisi mesin "
    "yang diperoleh melalui pemantauan. Jardine *et al.* (2006) membagi CBM menjadi tiga "
    "tahapan utama, yaitu akuisisi data, pemrosesan data, serta pengambilan keputusan "
    "perawatan yang mencakup diagnostik (identifikasi kerusakan yang telah terjadi) dan "
    "prognostik (prediksi kerusakan yang akan terjadi)."
)
body(
    "Seiring perkembangannya, CBM berkembang menjadi kerangka *Prognostics and Health "
    "Management* (PHM) yang menekankan aspek prognostik. Lei *et al.* (2018) menyusun program "
    "prognostik mesin menjadi empat proses teknis yang berurutan, yaitu akuisisi data "
    "(*data acquisition*), konstruksi indikator kesehatan (*health indicator construction*), "
    "pembagian tahap kesehatan (*health stage division*), dan prediksi sisa umur pakai "
    "(*RUL prediction*). Keempat proses ini menjadi acuan metodologis yang banyak digunakan "
    "dalam penelitian prognostik mesin."
)

# ---------- 2.3 RUL ----------
subheading("2.3 Remaining Useful Life (RUL)")
body(
    "*Remaining Useful Life* (RUL) adalah perkiraan rentang waktu operasi yang masih tersisa "
    "sebelum suatu komponen atau sistem tidak lagi mampu menjalankan fungsinya sesuai batas "
    "ambang kegagalan (*failure threshold*) yang ditetapkan. Estimasi RUL merupakan luaran "
    "inti dari prognostik dan menjadi dasar bagi perencanaan perawatan yang optimal."
)
body(
    "Pendekatan estimasi RUL secara umum dibagi menjadi tiga kelompok, yaitu pendekatan "
    "berbasis model fisis (*model-based*) yang memodelkan mekanisme degradasi secara "
    "matematis, pendekatan berbasis data (*data-driven*) yang mempelajari pola degradasi dari "
    "data historis, serta pendekatan hibrida yang menggabungkan keduanya (Si *et al.* 2011). "
    "Pendekatan berbasis data semakin populer karena tidak memerlukan pengetahuan fisis yang "
    "mendalam, namun sangat bergantung pada ketersediaan data degradasi berlabel."
)
body(
    "Kinerja estimasi RUL umumnya diukur menggunakan galat prediksi seperti *Root Mean "
    "Square Error* (RMSE) serta fungsi skor asimetris (*scoring function*) yang memberikan "
    "penalti lebih besar pada prediksi yang terlambat (Saxena *et al.* 2008). Untuk menguji "
    "metode secara objektif, komunitas riset banyak memanfaatkan dataset publik "
    "*run-to-failure*, antara lain C-MAPSS untuk mesin turbofan (Saxena *et al.* 2008) dan "
    "PRONOSTIA/FEMTO untuk bantalan (*bearing*) (Nectoux *et al.* 2012)."
)

# ---------- 2.4 Reliability & Survival Analysis ----------
subheading("2.4 Analisis Keandalan dan Survival Analysis")
body(
    "Keandalan (*reliability*) didefinisikan sebagai probabilitas suatu komponen menjalankan "
    "fungsinya tanpa kegagalan selama periode tertentu pada kondisi operasi tertentu. Salah "
    "satu metrik keandalan yang umum digunakan adalah *Mean Time Between Failures* (MTBF) yang "
    "menggambarkan rata-rata selang waktu antar kegagalan. Pola laju kegagalan sepanjang umur "
    "komponen sering digambarkan melalui kurva bak mandi (*bathtub curve*) yang mencakup fase "
    "kegagalan dini, fase umur guna, dan fase aus."
)
body(
    "Distribusi Weibull (Weibull 1951) banyak dipakai untuk memodelkan waktu hingga kegagalan "
    "karena fleksibilitasnya dalam merepresentasikan berbagai bentuk laju kegagalan melalui "
    "parameter bentuk dan skala. Dalam konteks data kegagalan yang tidak lengkap, analisis "
    "survival (*survival analysis*) menyediakan kerangka statistik untuk menangani data "
    "tersensor (*censored data*), yaitu ketika kejadian kegagalan belum teramati hingga akhir "
    "pengamatan."
)
body(
    "Metode penduga Kaplan-Meier (Kaplan dan Meier 1958) digunakan untuk mengestimasi fungsi "
    "survival secara nonparametrik, sedangkan model hazard proporsional Cox (Cox 1972) "
    "memungkinkan analisis pengaruh sejumlah peubah penjelas terhadap risiko kegagalan. "
    "Kerangka survival ini relevan dengan penelitian ini karena riwayat kerusakan historis "
    "pada praktiknya merupakan data waktu-ke-kegagalan yang sering kali tersensor dan tidak "
    "presisi."
)

# ---------- 2.5 Vibrasi & MCSA ----------
subheading("2.5 Analisis Getaran dan Motor Current Signature Analysis")
body(
    "Analisis getaran merupakan teknik pemantauan kondisi yang paling banyak digunakan pada "
    "mesin berputar karena sensitif terhadap kerusakan mekanis seperti ketidakseimbangan "
    "(*unbalance*), ketidaklurusan (*misalignment*), dan kerusakan bantalan. Ciri kesehatan "
    "mesin dapat diekstraksi baik dari ranah waktu, seperti nilai *Root Mean Square* (RMS) dan "
    "kurtosis, maupun dari ranah frekuensi melalui transformasi Fourier (*Fast Fourier "
    "Transform*/FFT) dan analisis selubung (*envelope analysis*) (Randall dan Antoni 2011)."
)
body(
    "Sebagai pelengkap getaran, *Motor Current Signature Analysis* (MCSA) memanfaatkan sinyal "
    "arus motor untuk mendeteksi beragam kerusakan mekanis maupun kelistrikan (Thomson dan "
    "Fenger 2001). Arus diukur dari sisi kelistrikan motor. Dalam penelitian ini, arus dipakai "
    "bersama getaran dan suhu sebagai fitur kondisi pada model estimasi RUL."
)

# ---------- 2.6 ML untuk RUL ----------
subheading("2.6 Pembelajaran Mesin untuk Estimasi RUL")
body(
    "Pendekatan berbasis data untuk estimasi RUL banyak memanfaatkan algoritma pembelajaran "
    "mesin (*machine learning*) dan pembelajaran mendalam (*deep learning*). Metode klasik "
    "seperti *random forest* (Breiman 2001) mampu memetakan ciri-ciri sinyal menjadi estimasi "
    "RUL dengan interpretasi yang relatif baik. Perkembangan berikutnya memanfaatkan jaringan "
    "saraf tiruan untuk menangkap pola degradasi yang kompleks dan nonlinier."
)
body(
    "Jaringan *Long Short-Term Memory* (LSTM) (Hochreiter dan Schmidhuber 1997) banyak "
    "digunakan karena mampu memodelkan ketergantungan temporal pada data deret waktu "
    "degradasi; Zheng *et al.* (2017) menunjukkan keunggulannya untuk estimasi RUL pada "
    "dataset C-MAPSS. Pendekatan berbasis *Convolutional Neural Network* (CNN) juga terbukti "
    "efektif untuk ekstraksi ciri secara otomatis dari sinyal degradasi (Babu *et al.* 2016). "
    "Kelemahan utama metode-metode ini adalah kebutuhannya terhadap data berlabel kuat "
    "(*strong label*), yaitu nilai RUL yang diketahui, sehingga sulit diterapkan pada mesin "
    "yang belum memiliki riwayat degradasi lengkap berbasis sensor."
)
body(
    "*Extreme gradient boosting* (XGBoost) menyusun pohon keputusan secara berurutan untuk "
    "memetakan fitur menjadi prediksi (Chen dan Guestrin 2016). Untuk waktu hingga kegagalan "
    "yang tersensor atau hanya diketahui sebagai selang, Barnwal *et al.* (2022) menyediakan "
    "fungsi tujuan *accelerated failure time* pada XGBoost. Penelitian ini menetapkan XGBoost "
    "dengan fungsi tujuan tersebut sebagai model yang dikaji, lalu model yang sama dilatih "
    "tanpa *weak label* dan dengan *weak label*."
)

# ---------- 2.7 Weakly Supervised Learning ----------
subheading("2.7 Weakly Supervised Learning")
body(
    "*Weakly supervised learning* merupakan paradigma pembelajaran yang dirancang untuk "
    "situasi ketika label yang tersedia tidak ideal. Zhou (2018) mengidentifikasi tiga jenis "
    "supervisi lemah, yaitu supervisi tidak lengkap (*incomplete supervision*) ketika hanya "
    "sebagian data yang berlabel, supervisi tidak persis (*inexact supervision*) ketika label "
    "hanya tersedia pada tingkat granularitas yang kasar, serta supervisi tidak akurat "
    "(*inaccurate supervision*) ketika label mengandung derau atau kesalahan."
)
body(
    "Riwayat kerusakan historis memiliki karakteristik yang selaras dengan ketiga jenis "
    "supervisi lemah tersebut: catatan kerusakan tidak tersedia untuk setiap titik waktu "
    "(tidak lengkap), hanya menunjukkan kapan kerusakan terjadi tanpa memerinci tingkat "
    "degradasi (tidak persis), serta kerap mengandung kesalahan pencatatan (tidak akurat). "
    "Oleh karena itu, kerangka *weakly supervised learning* berpotensi dimanfaatkan untuk "
    "mengubah riwayat kerusakan menjadi label lemah (*weak label*) bagi pelatihan model "
    "estimasi RUL, khususnya untuk mengatasi persoalan awal-dingin (*cold-start*)."
)

# ---------- 2.8 Alur data sensor (informasi) ----------
subheading("2.8 Alur Data Sensor untuk Estimasi RUL")
body(
    "Data masukan model berupa deret waktu kondisi mesin. Tiga sinyal yang dipakai adalah "
    "getaran, suhu, dan arus motor. Getaran dan arus peka terhadap gejala mekanis, sedangkan "
    "suhu mencerminkan kondisi termal. Sinyal ini dapat direkam oleh sensor pada perangkat "
    "*Internet of Things* maupun oleh perangkat pemantau lain. Uraian pada subbab ini "
    "terbatas pada asal data yang masuk ke model."
)
body(
    "Sebelum masuk ke model, sinyal diproses dalam empat langkah, sebagaimana dirinci pada "
    "Subbab 3.3. Pertama, sinyal direkam bersama stempel waktu. Kedua, rekaman dipotong "
    "menjadi jendela waktu yang sama panjang. Ketiga, setiap jendela diringkas menjadi fitur, "
    "terutama RMS dan kurtosis untuk getaran serta nilai suhu dan arus. Keempat, tabel fitur "
    "itu menjadi masukan model XGBoost."
)

# ---------- 2.9 Penelitian Terkait ----------
subheading("2.9 Penelitian Terkait")
body(
    "Sejumlah penelitian terdahulu telah mengembangkan metode estimasi RUL maupun kerangka "
    "pemantauan kondisi. Ringkasan penelitian terkait beserta celah yang diisi oleh penelitian "
    "ini disajikan pada Tabel 1.", indent=False
)
table_caption("Tabel 1 Ringkasan penelitian terkait")
add_table(
    ["No", "Penulis (Tahun)", "Metode/Pendekatan", "Data", "Celah"],
    [
        ["1", "Saxena et al. (2008)", "Pemodelan degradasi & metrik evaluasi RUL (C-MAPSS)",
         "Simulasi turbofan run-to-failure", "Mengandalkan data run-to-failure lengkap; cold-start tidak dibahas"],
        ["2", "Nectoux et al. (2012)", "Platform PRONOSTIA/FEMTO untuk RUL bearing",
         "Getaran & suhu run-to-failure (lab)", "Label diperoleh dari eksperimen laboratorium, bukan log lapangan"],
        ["3", "Babu et al. (2016)", "CNN regresi untuk estimasi RUL",
         "C-MAPSS, PHM08", "Membutuhkan label RUL penuh (strong label)"],
        ["4", "Zheng et al. (2017)", "LSTM untuk estimasi RUL",
         "C-MAPSS", "LSTM untuk RUL hanya dengan label kuat; weak label dari log historis belum dikaji"],
        ["5", "Lei et al. (2018)", "Tinjauan sistematis prognostik (akuisisi s.d. RUL)",
         "Beragam dataset", "Mengidentifikasi tantangan data; weak-label dari log belum dibahas"],
        ["6", "Zhou (2018)", "Kerangka weakly supervised learning",
         "Konseptual", "Belum diterapkan pada estimasi RUL/perawatan prediktif"],
    ],
)
body(
    "Berdasarkan Tabel 1, sebagian besar penelitian estimasi RUL berbasis data masih "
    "bergantung pada ketersediaan data *run-to-failure* berlabel kuat dan belum memanfaatkan "
    "riwayat kerusakan historis yang umum dimiliki industri. Di sisi lain, kerangka "
    "*weakly supervised learning* belum banyak diterapkan pada ranah perawatan prediktif. "
    "Penelitian ini mengisi celah tersebut dengan menetapkan XGBoost sebagai model estimasi "
    "RUL, lalu mengkaji model yang sama tanpa *weak label* dan dengan *weak label* dari "
    "riwayat kerusakan historis."
)

# ==================== III METODE ====================
doc.add_page_break()
chapter_title("III METODE")

FIG_TAHAPAN = os.path.join(os.path.dirname(__file__), "_fig_tahapan.png")
FIG_ARS = os.path.join(os.path.dirname(__file__), "_fig_arsitektur.png")

# ---------- 3.1 Data Penelitian ----------
subheading("3.1 Data Penelitian")
body(
    "Penelitian ini memanfaatkan tiga sumber data yang saling melengkapi, yaitu riwayat "
    "kerusakan historis, data sensor kondisi mesin, dan dataset publik *run-to-failure*. "
    "Ketiga sumber tersebut diringkas pada Tabel 2."
)
table_caption("Tabel 2 Sumber data penelitian")
add_table(
    ["Sumber Data", "Jenis", "Peubah/Atribut Utama", "Peran"],
    [
        ["Riwayat kerusakan historis (log breakdown/CMMS)", "Event-log (anonim)",
         "tanggal, mesin, failure mode, durasi", "Sumber weak-label"],
        ["Data sensor kondisi mesin", "Deret waktu kontinu",
         "getaran (RMS/FFT), suhu, arus (MCSA)", "Masukan fitur model XGBoost"],
        ["Dataset publik run-to-failure", "Benchmark berlabel",
         "C-MAPSS, FEMTO-PRONOSTIA", "Validasi & kalibrasi metode"],
    ],
)
body(
    "Riwayat kerusakan historis diperoleh dari catatan *breakdown* dan *minor stop* yang "
    "selama ini terdokumentasi di pabrik. Data sensor berupa deret waktu getaran, suhu, dan "
    "arus; alur pengolahannya dijelaskan pada Subbab 3.3 sebagai informasi asal fitur. "
    "Dataset publik digunakan untuk membangun dan memvalidasi model sebelum diterapkan pada "
    "studi kasus industri."
)
body(
    "Untuk menjaga kerahasiaan perusahaan, seluruh data internal dianonimkan sebelum "
    "digunakan: identitas dan nama mesin disamarkan menjadi kode generik, nilai-nilai "
    "sensitif diskalakan (*scaling*), stempel waktu digeser secara konsisten (*date "
    "shifting*), dan seluruh keterangan teks bebas yang berpotensi mengidentifikasi "
    "perusahaan dihapus. Anonimisasi dilakukan sedemikian rupa sehingga tidak mengubah pola "
    "temporal dan relasi antar-peubah yang diperlukan untuk pemodelan."
)

# ---------- 3.2 Tahapan Penelitian ----------
subheading("3.2 Tahapan Penelitian")
body(
    "Tahapan penelitian dirancang secara sistematis mulai dari studi literatur hingga "
    "penarikan simpulan, sebagaimana ditunjukkan pada Gambar 1. Secara garis besar, "
    "penelitian diawali dengan perumusan masalah, dilanjutkan pengumpulan dan praproses "
    "data, pembentukan weak-label, ekstraksi fitur, pemodelan XGBoost tanpa weak label dan "
    "dengan weak label, hingga evaluasi dan perbandingan kinerja model yang sama."
)
make_flow(
    [
        "Studi Literatur &\nPerumusan Masalah",
        "Pengumpulan Data:\nDataset Publik, Riwayat Kerusakan Historis, Data Sensor",
        "Praproses &\nAnonimisasi Data",
        "Pembentukan Weak-Label\ndari Riwayat Kerusakan",
        "Ekstraksi Fitur\n(Waktu, Frekuensi, Arus)",
        "Model XGBoost:\ntanpa vs dengan weak label",
        "Evaluasi & Perbandingan\n(RMSE, Scoring Function)",
        "Simpulan & Saran",
    ],
    FIG_TAHAPAN, width=6.0, box_h=1.05, gap=0.5,
)
figure(FIG_TAHAPAN, "Gambar 1 Diagram alir tahapan penelitian", width_cm=10.5)

# ---------- 3.3 Alur pemrosesan data sensor (informasi) ----------
subheading("3.3 Alur Pemrosesan Data Sensor")
body(
    "Alur pada Gambar 2 disajikan sebagai informasi asal data. Sinyal yang dipakai adalah "
    "getaran, suhu, dan arus motor, baik yang berasal dari sensor pada perangkat *Internet "
    "of Things* maupun dari perekam lain. Sinyal tersebut dipotong menjadi jendela waktu, "
    "lalu diubah menjadi fitur pada Subbab 3.5. Tabel fitur beserta stempel waktunya menjadi "
    "masukan model XGBoost."
)
make_flow(
    [
        "Sinyal sensor\ngetaran, suhu, dan arus",
        "Pemotongan\njendela waktu",
        "Ekstraksi fitur\nRMS, kurtosis, suhu, arus",
        "Masukan model XGBoost\nestimasi RUL",
    ],
    FIG_ARS, width=6.2, box_h=1.15, gap=0.45,
)
figure(FIG_ARS, "Gambar 2 Alur pemrosesan data sensor", width_cm=11.0)
body(
    "Yang masuk ke model adalah deret fitur yang tertata menurut waktu dan dapat dihubungkan "
    "ke catatan kerusakan pada mesin yang sama. Kekosongan rekaman, bila ada, ditandai pada "
    "praproses dan dibiarkan kosong."
)

# ---------- 3.4 Pembentukan Weak-Label ----------
subheading("3.4 Pembentukan Weak-Label dari Riwayat Kerusakan")
body(
    "Komponen inti dari penelitian ini adalah pembentukan *weak label* dari riwayat "
    "kerusakan historis untuk mengatasi persoalan *cold-start*. Setiap kejadian kerusakan "
    "pada log dipetakan ke mesin yang sama. Karena catatan sering hanya memuat tanggal atau "
    "giliran kerja, waktu gagal dinyatakan sebagai selang [L, U]. "
    "Pada titik pengamatan t, *weak label* RUL adalah selang [L − t, U − t] selama t tidak "
    "melewati U."
)
body(
    "Label yang dihasilkan bersifat lemah karena tiga alasan: (1) tidak tersedia pada setiap "
    "titik waktu sehingga bersifat tidak lengkap, (2) hanya menunjukkan waktu kejadian tanpa "
    "merinci tingkat degradasi sehingga bersifat tidak persis, dan (3) berpotensi mengandung "
    "kesalahan pencatatan sehingga bersifat tidak akurat. Jika sampai akhir pengamatan belum "
    "ada kerusakan, pengamatan ditandai tersensor kanan pada waktu sensor C, dan model hanya "
    "diberi informasi bahwa RUL lebih besar daripada C − t. Bentuk label ini menjadi target "
    "pelatihan XGBoost pada skema dengan *weak label* (Subbab 3.6)."
)

# ---------- 3.5 Ekstraksi Fitur ----------
subheading("3.5 Ekstraksi Fitur")
body(
    "Fitur kondisi mesin diekstraksi dari sinyal sensor pada ranah waktu, ranah frekuensi, "
    "dan sinyal arus. Pada ranah waktu, dua fitur utama yang digunakan adalah nilai "
    "*Root Mean Square* (RMS) yang merepresentasikan tingkat energi sinyal, dan kurtosis "
    "yang sensitif terhadap kemunculan impuls akibat kerusakan lokal. RMS dihitung dengan "
    "Persamaan (1) dan kurtosis dengan Persamaan (2)."
)
equation([
    m_run("RMS", plain=True),
    m_run(" = "),
    m_sqrt([
        m_frac([m_run("1")], [m_run("N")]),
        m_sum([m_run("i = 1")], [m_run("N")], [
            m_sup(m_sub(m_run("x"), m_run("i")), m_run("2")),
        ]),
    ]),
], 1)
keterangan([
    ([m_sub(m_run("x"), m_run("i"))], "nilai amplitudo sinyal pada sampel ke-i"),
    ([m_run("N")], "jumlah sampel dalam satu jendela pengamatan"),
])
equation([
    m_run("K"),
    m_run(" = "),
    m_frac([
        m_frac([m_run("1")], [m_run("N")]),
        m_sum([m_run("i = 1")], [m_run("N")], [
            m_sup(m_paren([
                m_sub(m_run("x"), m_run("i")),
                m_run(" \u2212 "),
                m_bar(m_run("x")),
            ]), m_run("4")),
        ]),
    ], [
        m_sup(m_run("\u03c3"), m_run("4")),
    ]),
], 2)
keterangan([
    ([m_bar(m_run("x"))], "rata-rata amplitudo sinyal"),
    ([m_run("\u03c3")], "simpangan baku sinyal"),
])
body(
    "Pada ranah frekuensi, sinyal ditransformasikan menggunakan *Fast Fourier Transform* "
    "(FFT) dan dianalisis melalui spektrum selubung (*envelope spectrum*) untuk menonjolkan "
    "frekuensi karakteristik kerusakan bantalan. Pada sinyal arus, fitur diekstraksi melalui "
    "*Motor Current Signature Analysis* (MCSA) dengan memperhatikan komponen pita sisi "
    "(*sideband*) di sekitar frekuensi suplai yang berkaitan dengan kerusakan mekanis. "
    "Selain fitur satu jendela, ditambahkan umur sejak kondisi sehat, median RMS pada "
    "beberapa jendela terakhir, dan kemiringan RMS pada jendela-jendela itu. Fitur tren ini "
    "dipakai agar prediksi mengikuti degradasi yang menetap.", 
)

# ---------- 3.6 Model XGBoost ----------
subheading("3.6 Model XGBoost untuk Estimasi RUL")
body(
    "Model estimasi RUL dalam penelitian ini ditetapkan secara spesifik, yaitu XGBoost "
    "dengan fungsi tujuan *accelerated failure time* (Chen dan Guestrin 2016; Barnwal "
    "*et al.* 2022). Masukan model adalah tabel fitur pada Subbab 3.5, yaitu RMS, kurtosis, "
    "suhu, ciri arus, umur sejak kondisi sehat, median RMS beberapa jendela terakhir, dan "
    "kemiringan RMS. Keluaran model adalah prediksi RUL. Kedalaman pohon, laju pembelajaran, "
    "dan penalti cabang dipilih pada data latih, lalu dikunci sama pada kedua skema. "
    "Kenaikan RMS dan kurtosis diikat agar tidak memperbesar prediksi RUL, sehingga lonjakan "
    "singkat tidak serta-merta memendekkan sisa umur. Satu-satunya faktor yang berbeda "
    "adalah cara label ditulis."
)
body(
    "Skema tanpa *weak label* menjadi pembanding. Pada unit yang siklus "
    "*run-to-failure*-nya diketahui, batas bawah dan batas atas label sama dengan sisa waktu "
    "hingga kegagalan. Untuk menirukan kondisi *cold-start*, label kuat pada unit sasaran "
    "disembunyikan, sehingga skema ini hanya belajar dari unit lain yang memiliki label "
    "penuh."
)
body(
    "Skema dengan *weak label* memakai fitur, himpunan unit, dan pengaturan pohon yang sama. "
    "Label kuat unit sasaran tetap disembunyikan. Supervisi diganti oleh selang pada Subbab "
    "3.4, yaitu batas bawah L − t dan batas atas U − t. Pengamatan yang belum rusak sampai "
    "waktu sensor C ditulis tersensor kanan, dengan batas bawah C − t dan batas atas tidak "
    "terhingga. Nilai RUL kuat tetap disimpan sebagai kebenaran evaluasi, tetapi tidak "
    "diperlihatkan kepada model pada skema ini."
)
body(
    "Dengan demikian, kedua skema mengkaji model XGBoost yang sama. Perbedaan kinerja, bila "
    "ada, dapat dikaitkan dengan pemakaian *weak label*."
)

# ---------- 3.7 Rancangan Eksperimen & Evaluasi ----------
subheading("3.7 Rancangan Eksperimen dan Evaluasi")
body(
    "Untuk menguji kontribusi *weak label*, dirancang dua skenario pada model XGBoost yang "
    "sama, yaitu skenario tanpa *weak label* dan skenario dengan *weak label*. Fitur, "
    "pembagian data, dan pengaturan pohon dibuat sama. Pembagian data latih dan uji "
    "dilakukan secara berbasis waktu (*time-based split*) agar informasi dari masa depan "
    "tidak masuk ke data latih."
)
body(
    "Kinerja estimasi RUL diukur menggunakan *Root Mean Square Error* (RMSE) pada "
    "Persamaan (3) dan fungsi skor asimetris (*scoring function*) pada Persamaan (4). Fungsi "
    "skor memberikan penalti lebih besar terhadap prediksi yang terlambat (lebih besar dari "
    "nilai aktual) dibandingkan prediksi yang terlalu dini, sesuai konsekuensi praktisnya "
    "pada perawatan."
)
equation([
    m_run("RMSE", plain=True),
    m_run(" = "),
    m_sqrt([
        m_frac([m_run("1")], [m_run("m")]),
        m_sum([m_run("i = 1")], [m_run("m")], [
            m_sup(m_paren([
                m_sub(m_run("y"), m_run("i")),
                m_run(" \u2212 "),
                m_sub(m_hat(m_run("y")), m_run("i")),
            ]), m_run("2")),
        ]),
    ]),
], 3)
keterangan([
    ([m_sub(m_run("y"), m_run("i"))], "nilai RUL aktual pada sampel uji ke-i"),
    ([m_sub(m_hat(m_run("y")), m_run("i"))], "nilai RUL hasil prediksi pada sampel uji ke-i"),
    ([m_run("m")], "jumlah sampel uji"),
])
equation([
    m_sub(m_run("s"), m_run("i")),
    m_run(" = "),
    m_cases([
        [
            [
                m_sup(m_run("e"), m_frac(
                    [m_run("\u2212"), m_sub(m_run("d"), m_run("i"))],
                    [m_run("13")],
                )),
                m_run(" \u2212 1,"),
            ],
            [m_sub(m_run("d"), m_run("i")), m_run(" < 0")],
        ],
        [
            [
                m_sup(m_run("e"), m_frac(
                    [m_sub(m_run("d"), m_run("i"))],
                    [m_run("10")],
                )),
                m_run(" \u2212 1,"),
            ],
            [m_sub(m_run("d"), m_run("i")), m_run(" \u2265 0")],
        ],
    ]),
], 4)
keterangan([
    ([m_sub(m_run("d"), m_run("i"))], [
        "selisih prediksi dan aktual, ",
        [
            m_sub(m_run("d"), m_run("i")),
            m_run(" = "),
            m_sub(m_hat(m_run("y")), m_run("i")),
            m_run(" \u2212 "),
            m_sub(m_run("y"), m_run("i")),
        ],
    ]),
    ([m_sub(m_run("s"), m_run("i"))], [
        "skor sampel ke-i; skor total ",
        [
            m_run("S"),
            m_run(" = "),
            m_sum([m_run("i = 1")], [m_run("m")], [
                m_sub(m_run("s"), m_run("i")),
            ]),
        ],
    ]),
])
body(
    "Peningkatan skenario dengan *weak label* terhadap skenario tanpa *weak label* dinilai "
    "dari penurunan RMSE dan skor pada model XGBoost yang sama. Rancangan ini menguji hipotesis "
    "bahwa *weak label* dari riwayat kerusakan historis meningkatkan ketepatan estimasi RUL."
)

# ==================== DAFTAR PUSTAKA ====================
# (Selalu diletakkan paling akhir; sisipkan Bab III/IV/V sebelum blok ini.)
doc.add_page_break()
chapter_title("DAFTAR PUSTAKA")

reference(
    "Babu GS, Zhao P, Li XL. 2016. Deep convolutional neural network based regression "
    "approach for estimation of remaining useful life. Di dalam: Database Systems for "
    "Advanced Applications (DASFAA 2016). Lecture Notes in Computer Science vol 9642. Cham: "
    "Springer. hlm 214\u2013228. doi:10.1007/978-3-319-32025-0_14."
)
reference(
    "Barnwal A, Cho H, Hocking T. 2022. Survival regression with accelerated failure time "
    "model in XGBoost. Journal of Computational and Graphical Statistics. 31(4):1292\u20131302. "
    "doi:10.1080/10618600.2022.2067548."
)
reference(
    "Breiman L. 2001. Random forests. Machine Learning. 45(1):5\u201332. "
    "doi:10.1023/A:1010933404324."
)
reference(
    "Chen T, Guestrin C. 2016. XGBoost: a scalable tree boosting system. Di dalam: "
    "Proceedings of the 22nd ACM SIGKDD International Conference on Knowledge Discovery and "
    "Data Mining (KDD 2016). hlm 785\u2013794. doi:10.1145/2939672.2939785."
)
reference(
    "Cox DR. 1972. Regression models and life-tables. Journal of the Royal Statistical "
    "Society: Series B (Methodological). 34(2):187\u2013220. "
    "doi:10.1111/j.2517-6161.1972.tb00899.x."
)
reference(
    "Hochreiter S, Schmidhuber J. 1997. Long short-term memory. Neural Computation. "
    "9(8):1735\u20131780. doi:10.1162/neco.1997.9.8.1735."
)
reference(
    "Jardine AKS, Lin D, Banjevic D. 2006. A review on machinery diagnostics and prognostics "
    "implementing condition-based maintenance. Mechanical Systems and Signal Processing. "
    "20(7):1483\u20131510. doi:10.1016/j.ymssp.2005.09.012."
)
reference(
    "Kaplan EL, Meier P. 1958. Nonparametric estimation from incomplete observations. "
    "Journal of the American Statistical Association. 53(282):457\u2013481. "
    "doi:10.1080/01621459.1958.10501452."
)
reference(
    "Lei Y, Li N, Guo L, Li N, Yan T, Lin J. 2018. Machinery health prognostics: a systematic "
    "review from data acquisition to RUL prediction. Mechanical Systems and Signal "
    "Processing. 104:799\u2013834. doi:10.1016/j.ymssp.2017.11.016."
)
reference(
    "Mobley RK. 2002. An Introduction to Predictive Maintenance. Ed ke-2. Amsterdam: "
    "Butterworth-Heinemann. doi:10.1016/B978-0-7506-7531-4.X5000-3."
)
reference(
    "Nakajima S. 1988. Introduction to TPM: Total Productive Maintenance. Cambridge (US): "
    "Productivity Press."
)
reference(
    "Nectoux P, Gouriveau R, Medjaher K, Ramasso E, Chebel-Morello B, Zerhouni N, Varnier C. "
    "2012. PRONOSTIA: An experimental platform for bearings accelerated degradation tests. "
    "Di dalam: IEEE International Conference on Prognostics and Health Management (PHM\u201912). "
    "hlm 1\u20138."
)
reference(
    "Randall RB, Antoni J. 2011. Rolling element bearing diagnostics\u2014A tutorial. Mechanical "
    "Systems and Signal Processing. 25(2):485\u2013520. doi:10.1016/j.ymssp.2010.07.017."
)
reference(
    "Saxena A, Goebel K, Simon D, Eklund N. 2008. Damage propagation modeling for aircraft "
    "engine run-to-failure simulation. Di dalam: International Conference on Prognostics and "
    "Health Management (PHM 2008). hlm 1\u20139. doi:10.1109/PHM.2008.4711414."
)
reference(
    "Si XS, Wang W, Hu CH, Zhou DH. 2011. Remaining useful life estimation \u2013 A review on the "
    "statistical data driven approaches. European Journal of Operational Research. "
    "213(1):1\u201314. doi:10.1016/j.ejor.2010.11.018."
)
reference(
    "Thomson WT, Fenger M. 2001. Current signature analysis to detect induction motor faults. "
    "IEEE Industry Applications Magazine. 7(4):26\u201334. doi:10.1109/2943.930988."
)
reference(
    "Weibull W. 1951. A statistical distribution function of wide applicability. Journal of "
    "Applied Mechanics. 18(3):293\u2013297. doi:10.1115/1.4010337."
)
reference(
    "Zheng S, Ristovski K, Farahat A, Gupta C. 2017. Long short-term memory network for "
    "remaining useful life estimation. Di dalam: 2017 IEEE International Conference on "
    "Prognostics and Health Management (ICPHM). hlm 88\u201395. doi:10.1109/ICPHM.2017.7998311."
)
reference(
    "Zhou ZH. 2018. A brief introduction to weakly supervised learning. National Science "
    "Review. 5(1):44\u201353. doi:10.1093/nsr/nwx106."
)

doc.save(OUT)

# Bersihkan file gambar sementara (sudah tertanam dalam docx)
for _f in _TEMP_FIGS:
    try:
        os.remove(_f)
    except OSError:
        pass

print("SAVED:", OUT)
print("Total paragraphs:", len(doc.paragraphs))
