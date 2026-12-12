# -*- coding: utf-8 -*-
"""Bangun Proposal_Christopher_M0501252075_Rev01.docx (AD) — diselaraskan ke contoh Lilik + proposal lama."""
from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from lxml import etree

# Hitam polos (bukan warna tema Word / hyperlink biru)
FONT_BLACK = RGBColor(0x00, 0x00, 0x00)
FONT_NAME = "Times New Roman"

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "Proposal_Christopher_M0501252075_Rev01.docx"
ASSET = ROOT / "aset_proposal_ad"
LOGO = ASSET / "logo_ipb.png"

_MATH = "http://schemas.openxmlformats.org/officeDocument/2006/math"
_XML = "http://www.w3.org/XML/1998/namespace"


def _m(tag):
    return etree.Element("{%s}%s" % (_MATH, tag))


def _mv(el, val):
    el.set("{%s}val" % _MATH, val)


def m_run(text, plain=False):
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
    e = _m("e")
    e.append(base)
    el.append(e)
    s = _m("sub")
    s.append(sub)
    el.append(s)
    return el


def m_sup(base, sup):
    el = _m("sSup")
    e = _m("e")
    e.append(base)
    el.append(e)
    s = _m("sup")
    s.append(sup)
    el.append(s)
    return el


def m_frac(numer, denom):
    el = _m("f")
    num = _m("num")
    den = _m("den")
    for x in numer:
        num.append(x)
    for x in denom:
        den.append(x)
    el.append(num)
    el.append(den)
    return el


def m_sqrt(items):
    el = _m("rad")
    pr = _m("radPr")
    hide = _m("degHide")
    _mv(hide, "1")
    pr.append(hide)
    el.append(pr)
    el.append(_m("deg"))
    e = _m("e")
    for x in items:
        e.append(x)
    el.append(e)
    return el


def m_sum(lower, upper, body_items):
    el = _m("nary")
    pr = _m("naryPr")
    ch = _m("chr")
    _mv(ch, "\u2211")
    pr.append(ch)
    lim = _m("limLoc")
    _mv(lim, "undOvr")
    pr.append(lim)
    el.append(pr)
    sub = _m("sub")
    for x in lower:
        sub.append(x)
    sup = _m("sup")
    for x in upper:
        sup.append(x)
    e = _m("e")
    for x in body_items:
        e.append(x)
    el.append(sub)
    el.append(sup)
    el.append(e)
    return el


def m_paren(items, beg="(", end=")"):
    el = _m("d")
    pr = _m("dPr")
    b = _m("begChr")
    _mv(b, beg)
    pr.append(b)
    en = _m("endChr")
    _mv(en, end)
    pr.append(en)
    g = _m("grow")
    _mv(g, "1")
    pr.append(g)
    el.append(pr)
    e = _m("e")
    for x in items:
        e.append(x)
    el.append(e)
    return el


def m_bar(base):
    el = _m("bar")
    pr = _m("barPr")
    pos = _m("pos")
    _mv(pos, "top")
    pr.append(pos)
    el.append(pr)
    e = _m("e")
    e.append(base)
    el.append(e)
    return el


def _omath(parts):
    om = _m("oMath")
    for part in parts:
        om.append(part)
    return om


def equation(doc, parts, number):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    tabs = p.paragraph_format.tab_stops
    tabs.add_tab_stop(Cm(7.0), WD_TAB_ALIGNMENT.CENTER)
    tabs.add_tab_stop(Cm(14.0), WD_TAB_ALIGNMENT.RIGHT)
    tab = p.add_run("\t")
    set_run_font(tab, size=12)
    p._p.append(_omath(parts))
    num = p.add_run("\t(" + str(number) + ")")
    set_run_font(num, size=12)
    return p


def _add_piece(p, piece):
    if isinstance(piece, str):
        add_run(p, piece, size=12)
    else:
        p._p.append(_omath(piece))


def keterangan(doc, pairs):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(0)
    add_run(p, "Keterangan:", size=12)
    for sym, definition in pairs:
        pp = doc.add_paragraph()
        pp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
        pp.paragraph_format.left_indent = Cm(1.25)
        pp.paragraph_format.first_line_indent = Cm(-0.75)
        pp.paragraph_format.space_after = Pt(0)
        _add_piece(pp, sym)
        _add_piece(pp, " : ")
        _add_piece(pp, definition)

# Judul ≤15 kata isi (aturan sampul IPB); multimodal tetap di isi Bab, bukan di judul.
TITLE_ID = (
    "Sistem Predictive Maintenance Berbasis IoT Biaya-Rendah untuk "
    "Deteksi Anomali pada Conditional Monitoring Mesin Industri Manufaktur"
)
TITLE_EN = (
    "Low-Cost IoT-Based Predictive Maintenance System for Anomaly Detection "
    "in Conditional Monitoring of Manufacturing Machinery"
)
TITLE_COVER = [
    "SISTEM PREDICTIVE MAINTENANCE BERBASIS IOT",
    "BIAYA-RENDAH",
    "UNTUK DETEKSI ANOMALI PADA CONDITIONAL",
    "MONITORING MESIN INDUSTRI MANUFAKTUR",
]
NAMA = "Christopher Roberto Panjaitan"
NIM = "M0501252075"
PEM1 = "Septian Rahardiantoro, M.Si., Ph.D"
PEM2 = "Sachnaz Desta Oktarina, M.Agr., Ph.D"
KAPRODI = "Dr. Agus Mohamad Soleh, S.Si., M.T."
KAPRODI_NIP = "197503151999031004"
WADEK = "Prof. Dr. Anang Kurnia, S.Si., M.Si."
WADEK_NIP = "197308241997021001"


def set_run_font(run, *, size=12, bold=False, italic=False, name=FONT_NAME):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = FONT_BLACK


def _force_style_font(style, *, size, bold=False, color=FONT_BLACK, name=FONT_NAME):
    style.font.name = name
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.italic = False
    style.font.color.rgb = color
    # Pastikan eastAsia ikut TNR
    try:
        rPr = style.element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = etree.SubElement(rPr, qn("w:rFonts"))
        rFonts.set(qn("w:ascii"), name)
        rFonts.set(qn("w:hAnsi"), name)
        rFonts.set(qn("w:eastAsia"), name)
    except Exception:
        pass


def configure_document_styles(doc):
    """Selaraskan gaya dasar ke template IPB / contoh Lilik: TNR hitam, tanpa biru tema."""
    styles = doc.styles
    try:
        normal = styles["Normal"]
        _force_style_font(normal, size=12, bold=False)
        pf = normal.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(6)
        pf.line_spacing = 1.15
        pf.first_line_indent = Cm(1.0)
    except KeyError:
        pass
    try:
        h1 = styles["Heading 1"]
        _force_style_font(h1, size=14, bold=True)
        h1.paragraph_format.space_before = Pt(0)
        h1.paragraph_format.space_after = Pt(12)
        h1.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    except KeyError:
        pass
    try:
        h2 = styles["Heading 2"]
        _force_style_font(h2, size=12, bold=True)
        h2.paragraph_format.space_before = Pt(10)
        h2.paragraph_format.space_after = Pt(6)
        h2.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    except KeyError:
        pass
    try:
        cap = styles["Caption"]
        _force_style_font(cap, size=12, bold=False)
        cap.paragraph_format.space_before = Pt(6)
        cap.paragraph_format.space_after = Pt(10)
        cap.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cap.paragraph_format.first_line_indent = Cm(0)
    except KeyError:
        pass


def fmt(p, *, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=6, line=1.15, first=None, left=None):
    pf = p.paragraph_format
    pf.alignment = align
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    if first is not None:
        pf.first_line_indent = Cm(first)
    if left is not None:
        pf.left_indent = Cm(left)


def add_run(p, text, *, size=12, bold=False, italic=False):
    r = p.add_run(text)
    set_run_font(r, size=size, bold=bold, italic=italic)
    return r


def P(doc, text="", *, align=WD_ALIGN_PARAGRAPH.JUSTIFY, size=12, bold=False, italic=False,
      before=0, after=6, line=1.15, first=None, left=None):
    p = doc.add_paragraph()
    fmt(p, align=align, before=before, after=after, line=line, first=first, left=left)
    if text:
        add_run(p, text, size=size, bold=bold, italic=italic)
    return p


def page_break(doc):
    doc.add_page_break()


def body(doc, text):
    return P(doc, text, first=1.0, after=6, line=1.15)


def bullet(doc, text):
    return P(doc, text, first=0, left=0.75, after=3, line=1.15)


def _apply_heading_style(p, style_name: str):
    """Gaya Heading agar References → Table of Contents / Update Table bisa memuat tautan halaman."""
    try:
        p.style = style_name
    except KeyError:
        pass
    # Hilangkan numbering otomatis gaya bawaan Word bila ada
    pPr = p._p.get_or_add_pPr()
    for child in list(pPr):
        if child.tag == qn("w:numPr"):
            pPr.remove(child)
    # Paksa ulang font hitam TNR setelah style (style bawaan Word sering biru tema)
    for run in p.runs:
        run.font.name = FONT_NAME
        run.font.color.rgb = FONT_BLACK
        try:
            run._element.rPr.rFonts.set(qn("w:eastAsia"), FONT_NAME)
        except Exception:
            pass


def h_front(doc, text, *, size=14):
    """Judul bagian depan — Heading 1.
    Lilik: RINGKASAN/SUMMARY/PRAKATA = 12 pt; DAFTAR* = 14 pt; semua bold hitam.
    """
    p = P(doc, text, align=WD_ALIGN_PARAGRAPH.CENTER, size=size, bold=True, after=12, line=1.0)
    _apply_heading_style(p, "Heading 1")
    for run in p.runs:
        run.font.size = Pt(size)
        run.bold = True
        run.font.color.rgb = FONT_BLACK
    return p


def h_bab(doc, text):
    p = P(doc, text, align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True, after=12, line=1.0)
    _apply_heading_style(p, "Heading 1")
    for run in p.runs:
        run.font.size = Pt(14)
        run.bold = True
        run.font.color.rgb = FONT_BLACK
    return p


def h_sub(doc, text):
    p = P(doc, text, align=WD_ALIGN_PARAGRAPH.LEFT, size=12, bold=True, before=10, after=6, line=1.15)
    _apply_heading_style(p, "Heading 2")
    for run in p.runs:
        run.font.size = Pt(12)
        run.bold = True
        run.font.color.rgb = FONT_BLACK
    return p


def caption(doc, text):
    """Teks caption sementara; diganti Insert Caption (References) pada pasca-proses."""
    p = P(doc, text, align=WD_ALIGN_PARAGRAPH.CENTER, size=12, bold=False, before=6, after=8, line=1.0, first=0)
    try:
        p.style = "Caption"
    except KeyError:
        pass
    for run in p.runs:
        run.font.name = FONT_NAME
        run.font.size = Pt(12)
        run.bold = False
        run.font.color.rgb = FONT_BLACK
    return p


def field_placeholder(doc, marker: str):
    """Penanda yang diganti field TOC / TOF / BIBLIOGRAPHY oleh Word COM."""
    return P(doc, marker, align=WD_ALIGN_PARAGRAPH.LEFT, size=12, after=6, line=1.15)


def add_table(doc, headers, rows, col_widths=None):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = table.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = ""
        p = hdr[i].paragraphs[0]
        fmt(p, align=WD_ALIGN_PARAGRAPH.CENTER, after=2, line=1.0)
        add_run(p, h, size=10, bold=True)
    for r_i, row in enumerate(rows):
        cells = table.rows[r_i + 1].cells
        for c_i, val in enumerate(row):
            cells[c_i].text = ""
            p = cells[c_i].paragraphs[0]
            fmt(p, align=WD_ALIGN_PARAGRAPH.LEFT, after=1, line=1.0)
            add_run(p, val, size=10)
    if col_widths:
        for row in table.rows:
            for i, w in enumerate(col_widths):
                row.cells[i].width = Cm(w)
    P(doc, "", after=6)
    return table


def add_picture(doc, path: Path, width_cm=14.0):
    p = doc.add_paragraph()
    fmt(p, align=WD_ALIGN_PARAGRAPH.CENTER, after=3, line=1.0)
    run = p.add_run()
    run.add_picture(str(path), width=Cm(width_cm))
    return p


def toc_line(doc, title, page):
    p = doc.add_paragraph()
    fmt(p, align=WD_ALIGN_PARAGRAPH.LEFT, after=2, line=1.15, first=0)
    tab_stops = p.paragraph_format.tab_stops
    tab_stops.add_tab_stop(Cm(14.0), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    add_run(p, title, size=12)
    add_run(p, "\t" + str(page), size=12)
    return p


def set_section_margins(section):
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(4.0)
    section.right_margin = Cm(3.0)
    section.top_margin = Cm(3.0)
    section.bottom_margin = Cm(3.0)


def build():
    doc = Document()
    set_section_margins(doc.sections[0])
    configure_document_styles(doc)

    # ========== SAMPUL (logo IPB di atas; format Lilik: seluruh teks cover 14 pt bold hitam) ==========
    p_logo = doc.add_paragraph()
    fmt(p_logo, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=6, line=1.0, first=0)
    run_logo = p_logo.add_run()
    run_logo.add_picture(str(LOGO), width=Cm(2.8))
    P(doc, "INSTITUT PERTANIAN BOGOR", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True, after=18, line=1.0, first=0)
    for line in TITLE_COVER:
        P(doc, line, align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True, after=0, line=1.15, first=0)
    P(doc, "", after=18, first=0)
    P(doc, "PROPOSAL PENELITIAN", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True, after=36, line=1.0, first=0)
    P(doc, NAMA.upper(), align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True, after=0, first=0)
    P(doc, NIM, align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True, after=36, first=0)
    P(doc, "SEKOLAH SAINS DATA, MATEMATIKA, DAN INFORMATIKA", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True, after=0, first=0)
    P(doc, "PROGRAM STUDI MAGISTER STATISTIKA DAN SAINS DATA", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True, after=12, first=0)
    P(doc, "BOGOR", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True, after=0, first=0)
    P(doc, "2026", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True, after=0, first=0)

    # ========== PERNYATAAN ==========
    page_break(doc)
    P(doc, "PERNYATAAN MENGENAI TESIS,", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True, after=0, first=0)
    P(doc, "SUMBER INFORMASI, PENGGUNAAN AI, DAN PELIMPAHAN", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True, after=0, first=0)
    P(doc, "HAK CIPTA", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True, after=12, first=0)
    body(
        doc,
        f'Dengan ini saya menyatakan bahwa proposal penelitian dengan judul “{TITLE_ID}” '
        "merupakan salah satu syarat untuk memperoleh gelar magister sains. Karya ini adalah karya saya "
        "dengan arahan dari dosen pembimbing dan belum diajukan dalam bentuk apa pun kepada perguruan tinggi "
        "mana pun. Sumber informasi yang berasal atau dikutip dari karya yang diterbitkan maupun tidak "
        "diterbitkan dari penulis lain telah disebutkan dalam teks dan dicantumkan dalam Daftar Pustaka di "
        "bagian akhir proposal ini.",
    )
    body(
        doc,
        "Dalam penyusunan karya ini, saya menggunakan bantuan kecerdasan buatan OpenAI Codex di Visual Studio "
        "Code untuk membantu penataan naskah, penyuntingan bahasa, dan perapian struktur. Setelah menggunakan "
        "alat tersebut, saya meninjau dan menyunting konten sesuai kebutuhan serta bertanggung jawab penuh "
        "atas isi karya ini.",
    )
    body(doc, "Dengan ini saya melimpahkan hak cipta dari karya tulis saya kepada Institut Pertanian Bogor.")
    P(doc, "", after=18, first=0)
    P(doc, "Bogor, Desember 2026", align=WD_ALIGN_PARAGRAPH.LEFT, left=8.0, after=36, first=0)
    P(doc, NAMA, align=WD_ALIGN_PARAGRAPH.LEFT, left=8.0, after=0, first=0)
    P(doc, NIM, align=WD_ALIGN_PARAGRAPH.LEFT, left=8.0, after=0, first=0)

    # ========== HAK CIPTA ==========
    page_break(doc)
    P(doc, "© Hak Cipta milik IPB, 2026", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=False, after=12, first=0)
    P(doc, "Hak Cipta dilindungi Undang-Undang", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=False, after=12, first=0)
    body(
        doc,
        "Dilarang mengutip sebagian atau seluruh karya tulis ini tanpa mencantumkan atau menyebutkan sumbernya. "
        "Pengutipan hanya untuk kepentingan pendidikan, penelitian, penulisan karya ilmiah, penyusunan laporan, "
        "penulisan kritik, atau tinjauan suatu masalah; dan pengutipan tersebut tidak merugikan kepentingan IPB.",
    )
    body(
        doc,
        "Dilarang mengumumkan dan memperbanyak sebagian atau seluruh karya tulis ini dalam bentuk apa pun tanpa izin IPB.",
    )

    # ========== RINGKASAN ==========
    page_break(doc)
    h_front(doc, "RINGKASAN", size=12)
    body(doc, f"{NAMA.upper()}. {TITLE_ID}. Dibimbing oleh {PEM1} dan {PEM2}.")
    body(
        doc,
        "Perawatan prediktif pada mesin industri manufaktur membutuhkan pemantauan kondisi yang mampu memberi "
        "peringatan dini sebelum gangguan membesar. Estimasi Remaining Useful Life (RUL) sering menjadi sasaran "
        "jangka panjang, tetapi pada tahap awal instrumentasi data run-to-failure lokal masih jarang. Oleh karena "
        "itu deteksi anomali multimodal lebih realistis sebagai fondasi conditional monitoring. Penelitian ini "
        "berada pada payung predictive maintenance berbasis IoT biaya-rendah, dengan luaran ilmiah utama berupa "
        "deteksi anomali pada fitur getaran, suhu, dan arus.",
    )
    body(
        doc,
        "Fitur diambil dari node ESP32 pada meja uji motor gearbox 60 W, meliputi RMS dan kurtosis getaran, suhu, "
        "serta arus dan daya dari PZEM-004T. Dataset publik FEMTO-PRONOSTIA dipakai sebagai pendukung untuk "
        "membedakan segmen normal dan degradasi berat. Catatan kerusakan pabrik, bila dipakai, hanya sebagai "
        "contoh struktur weak label periode dan tidak digabung mentah ke berkas sensor. Beberapa pendekatan "
        "dibandingkan pada protokol yang sama, yaitu baseline statistik, Isolation Forest atau setara, "
        "autoencoder atau LSTM-autoencoder, serta pengklasifikasi berlabel bila induksi anomali tersedia.",
    )
    body(
        doc,
        "Kinerja dinilai dengan ROC-AUC, PR-AUC, F1, dan false positive rate, dilengkapi waktu deteksi pada uji "
        "meja. Prototype IoT atau aplikasi Android utuh bukan objek utama; arsitektur sensor dijelaskan sebagai "
        "informasi sumber fitur. Hasil yang diharapkan adalah kerangka deteksi dini yang dapat diperluas ke "
        "prognosis RUL sebagai kerja lanjutan.",
    )
    P(
        doc,
        "Kata kunci: anomaly detection, conditional monitoring, IoT biaya-rendah, multimodal, predictive maintenance",
        first=0,
        after=6,
    )

    # ========== SUMMARY ==========
    page_break(doc)
    h_front(doc, "SUMMARY", size=12)
    body(doc, f"{NAMA.upper()}. {TITLE_EN}. Supervised by {PEM1} and {PEM2}.")
    body(
        doc,
        "Predictive maintenance for manufacturing machinery requires condition monitoring that can provide early "
        "warning before faults escalate. Remaining useful life estimation is a longer-term goal, yet at the start "
        "of instrumentation local run-to-failure data are scarce. Multimodal anomaly detection is therefore a more "
        "realistic foundation for conditional monitoring. This study is framed as low-cost IoT-based predictive "
        "maintenance, with multimodal anomaly detection on vibration, temperature, and current features as the "
        "primary scientific outcome.",
    )
    body(
        doc,
        "Features are obtained from an ESP32 node on a 60 W gearbox testbed, including vibration RMS and kurtosis, "
        "temperature, and PZEM-004T current and power. FEMTO-PRONOSTIA supports evaluation of normal versus severe "
        "degradation segments. Factory breakdown logs, if used, serve only as a structural example of weak period "
        "labels and are not merged raw into sensor files. Statistical baselines, Isolation Forest or equivalent, "
        "an autoencoder or LSTM-autoencoder, and a supervised classifier when induced labels exist are compared "
        "under a fixed protocol.",
    )
    body(
        doc,
        "Performance is reported with ROC-AUC, PR-AUC, F1, and false positive rate, plus detection latency on the "
        "testbed. A full IoT or Android prototype is not the main research object. The expected result is an "
        "early-warning framework that can later extend to RUL prognosis.",
    )
    P(
        doc,
        "Keywords: anomaly detection, conditional monitoring, low-cost IoT, multimodal, predictive maintenance",
        first=0,
    )

    # ========== HALAMAN JUDUL DALAM (Lilik: judul/nama/sekolah 14 bold; subtitle 12) ==========
    page_break(doc)
    for _ in range(2):
        P(doc, "", after=0, first=0)
    for line in TITLE_COVER:
        P(doc, line, align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True, after=0, line=1.15, first=0)
    P(doc, "", after=24, first=0)
    P(doc, NAMA.upper(), align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True, after=24, first=0)
    P(doc, "Proposal Tesis", align=WD_ALIGN_PARAGRAPH.CENTER, size=12, after=0, first=0)
    P(doc, "sebagai salah satu syarat untuk memperoleh gelar", align=WD_ALIGN_PARAGRAPH.CENTER, size=12, after=0, first=0)
    P(doc, "Magister Sains pada", align=WD_ALIGN_PARAGRAPH.CENTER, size=12, after=0, first=0)
    P(doc, "Program Studi Statistika dan Sains Data", align=WD_ALIGN_PARAGRAPH.CENTER, size=12, after=36, first=0)
    P(doc, "SEKOLAH SAINS DATA, MATEMATIKA, DAN INFORMATIKA", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True, after=0, first=0)
    P(doc, "PROGRAM STUDI MAGISTER STATISTIKA DAN SAINS DATA", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True, after=0, first=0)
    P(doc, "BOGOR", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True, after=0, first=0)
    P(doc, "2026", align=WD_ALIGN_PARAGRAPH.CENTER, size=14, bold=True, after=0, first=0)

    # ========== PENGESAHAN ==========
    page_break(doc)
    P(doc, f"Judul Proposal : {TITLE_ID}", first=0, after=6, line=1.15)
    P(doc, f"Nama : {NAMA}", first=0, after=3)
    P(doc, f"NIM : {NIM}", first=0, after=18)
    P(doc, "Disetujui oleh", align=WD_ALIGN_PARAGRAPH.CENTER, after=12, first=0)
    P(doc, "Pembimbing 1:", first=0, after=0)
    P(doc, PEM1, first=0, bold=True, after=0)
    P(doc, "__________________", first=0, after=18)
    P(doc, "Pembimbing 2:", first=0, after=0)
    P(doc, PEM2, first=0, bold=True, after=0)
    P(doc, "__________________", first=0, after=18)
    P(doc, "Diketahui oleh", align=WD_ALIGN_PARAGRAPH.CENTER, after=12, first=0)
    P(doc, "Ketua Program Studi:", first=0, after=0)
    P(doc, f"{KAPRODI}", first=0, bold=True, after=0)
    P(doc, f"NIP {KAPRODI_NIP}", first=0, after=0)
    P(doc, "__________________", first=0, after=12)
    P(doc, "A.n. Dekan Sekolah Sains Data, Matematika dan Informatika", first=0, after=0)
    P(doc, "Wakil Dekan Bidang Akademik, Kemahasiswaan, dan Alumni", first=0, after=0)
    P(doc, WADEK, first=0, bold=True, after=0)
    P(doc, f"NIP. {WADEK_NIP}", first=0, after=0)
    P(doc, "__________________", first=0, after=18)
    P(
        doc,
        "Tanggal Kolokium: ____________________     Tanggal Pengesahan: ____________________",
        size=10,
        first=0,
        after=0,
    )

    # ========== PRAKATA ==========
    page_break(doc)
    h_front(doc, "PRAKATA", size=12)
    body(
        doc,
        f"Puji dan syukur penulis panjatkan kepada Tuhan Yang Maha Esa atas segala kasih dan karunia-Nya "
        f"sehingga proposal tesis berjudul “{TITLE_ID}” dapat disusun. Proposal ini memuat rancangan penelitian "
        "untuk penyusunan tesis pada Program Studi Magister Statistika dan Sains Data, Institut Pertanian Bogor.",
    )
    body(
        doc,
        "Penyusunan proposal ini tidak terlepas dari arahan dan dukungan berbagai pihak. Penulis menyampaikan "
        "terima kasih kepada:",
    )
    bullet(doc, f"1. {PEM1} dan {PEM2} selaku dosen pembimbing atas arahan metodologis, khususnya penegasan fokus deteksi anomali sebagai fondasi conditional monitoring.")
    bullet(doc, "2. Pihak yang membantu penyiapan meja uji gearbox 60 W dan perekaman data sensor.")
    bullet(doc, "3. Keluarga dan kolega atas dukungan selama penyusunan proposal.")
    body(
        doc,
        "Penulis menyadari bahwa proposal ini masih memerlukan masukan pada bimbingan dan kolokium. Semoga "
        "proposal ini bermanfaat bagi kajian predictive maintenance berbasis deteksi anomali multimodal.",
    )
    P(doc, "Bogor, Desember 2026", align=WD_ALIGN_PARAGRAPH.RIGHT, after=24)
    P(doc, NAMA, align=WD_ALIGN_PARAGRAPH.RIGHT, after=0)

    # ========== DAFTAR ISI / TABEL / GAMBAR (field References; page break via PageBreakBefore di COM) ==========
    page_break(doc)
    h_front(doc, "DAFTAR ISI")
    field_placeholder(doc, "<<TOC>>")

    h_front(doc, "DAFTAR TABEL")
    field_placeholder(doc, "<<TOF_TABEL>>")

    h_front(doc, "DAFTAR GAMBAR")
    field_placeholder(doc, "<<TOF_GAMBAR>>")

    # ========== BAB I ==========
    h_bab(doc, "I PENDAHULUAN")
    h_sub(doc, "1.1 Latar Belakang")
    body(
        doc,
        "Industri manufaktur modern sangat bergantung pada keandalan mesin produksi untuk menjaga keberlanjutan "
        "operasi, mutu produk, dan efisiensi biaya. Kerusakan mesin yang tidak terencana menekan produktivitas, "
        "memperbesar biaya perbaikan, serta meningkatkan risiko keselamatan kerja. Oleh karena itu, strategi "
        "perawatan menjadi bagian penting dari pengelolaan aset produksi.",
    )
    body(
        doc,
        "Strategi perawatan telah berevolusi dari perawatan korektif yang bersifat reaktif, menuju perawatan "
        "preventif berbasis jadwal, kemudian predictive maintenance yang menempatkan keputusan pada kondisi "
        "aktual mesin. Total Productive Maintenance memperkuat budaya keandalan di lantai produksi (Nakajima "
        "1988), sedangkan condition-based maintenance menekankan pemantauan kondisi berkelanjutan (Mobley 2002; "
        "Jardine et al. 2006).",
    )
    body(
        doc,
        "Conditional monitoring membutuhkan sinyal yang merepresentasikan keadaan mesin. Getaran peka terhadap "
        "cacat mekanis, suhu mencerminkan beban termal, dan arus motor memberi indikasi beban serta anomali "
        "terkait torsi (Thomson dan Fenger 2001). IoT biaya-rendah memperluas akses pemantauan, tetapi ketersediaan "
        "sensor saja tidak otomatis menghasilkan peringatan dini yang andal tanpa kerangka deteksi yang jelas.",
    )
    body(
        doc,
        "Estimasi Remaining Useful Life (RUL) merupakan sasaran prognosis yang kuat dalam PHM. Namun model RUL "
        "berbasis data umumnya membutuhkan jejak degradasi run-to-failure berlabel. Pada mesin yang baru "
        "diinstrumentasi, siklus gagal lokal sering belum tersedia sehingga muncul persoalan cold-start. Dalam "
        "kondisi itu, deteksi anomali multimodal—menilai apakah jendela sinyal menyimpang dari operasi normal—"
        "menjadi fondasi yang lebih realistis untuk early warning sebelum prognosis RUL dijalankan sebagai "
        "kerja lanjutan.",
    )
    body(
        doc,
        "Berdasarkan uraian tersebut, penelitian ini berada pada payung predictive maintenance berbasis IoT "
        "biaya-rendah dengan objek ilmiah utama deteksi anomali multimodal pada mesin berputar. Perangkat yang "
        "dirakit adalah meja uji gearbox 60 W dengan node ESP32 sebagai sumber fitur. Identitas organisasi pada "
        "contoh log, bila dipakai, disamarkan. Arsitektur IoT atau aplikasi Android utuh bukan objek penelitian utama.",
    )

    h_sub(doc, "1.2 Rumusan Masalah")
    body(doc, "Berdasarkan latar belakang di atas, permasalahan yang dirumuskan dalam penelitian ini adalah sebagai berikut:")
    bullet(doc, "1. Bagaimana membentuk representasi fitur multimodal (getaran, suhu, arus) dari node IoT biaya-rendah agar layak untuk deteksi anomali?")
    bullet(doc, "2. Bagaimana membandingkan pendekatan unsupervised, supervised, dan semi-supervised atau weak label (bila digunakan) pada data serta protokol evaluasi yang sama?")
    bullet(doc, "3. Sejauh mana kerangka deteksi anomali multimodal meningkatkan kemampuan peringatan dini pada uji meja dan/atau data publik dibanding baseline sederhana?")

    h_sub(doc, "1.3 Tujuan")
    body(
        doc,
        "Tujuan umum penelitian ini adalah mengkaji deteksi anomali multimodal sebagai fondasi conditional "
        "monitoring dalam kerangka predictive maintenance berbasis IoT biaya-rendah. Tujuan khusus adalah:",
    )
    bullet(doc, "1. Membangun pipeline fitur multimodal dan dataset uji dari meja gearbox 60 W serta data publik pendukung.")
    bullet(doc, "2. Merumuskan dan membandingkan matriks model deteksi anomali pada protokol fitur, pembagian data, dan metrik yang sama.")
    bullet(doc, "3. Mengevaluasi kinerja deteksi menggunakan ROC-AUC, PR-AUC, F1, dan false positive rate, dilengkapi waktu deteksi pada uji meja.")
    bullet(doc, "4. Menyusun kerangka yang memisahkan fitur sensor dari label atau skor anomali; integrasi sistem IoT utuh bersifat stretch.")

    h_sub(doc, "1.4 Manfaat")
    body(doc, "Penelitian ini diharapkan memberikan manfaat sebagai berikut:")
    bullet(doc, "1. Manfaat teoretis, yaitu kontribusi kerangka deteksi anomali multimodal pada node biaya-rendah, dengan opsi weak label dari pola log.")
    bullet(doc, "2. Manfaat praktis, yaitu cara memulai conditional monitoring dan peringatan dini tanpa menunggu siklus run-to-failure lokal lengkap.")
    bullet(doc, "3. Manfaat akademik, yaitu bukti empiris perbandingan model pada protokol tetap.")
    bullet(doc, "4. Manfaat industri, yaitu dukungan perencanaan perawatan berbasis kondisi dengan identitas organisasi yang disamarkan.")

    h_sub(doc, "1.5 Ruang Lingkup")
    body(doc, "Agar penelitian lebih terarah, ditetapkan ruang lingkup dan batasan sebagai berikut:")
    bullet(doc, "1. Objek pemodelan adalah mesin berputar. Perangkat yang dirakit untuk membaca fitur adalah meja uji motor gearbox 60 W dengan node ESP32.")
    bullet(doc, "2. Parameter kondisi dibatasi pada getaran (RMS dan kurtosis), suhu, serta arus atau daya; normalisasi antar setpoint digunakan bila diperlukan.")
    bullet(doc, "3. Tingkat keputusan utama adalah deteksi anomali (skor atau binary). Diagnosis jenis cacat detail dan estimasi RUL akurat bukan syarat kelulusan.")
    bullet(doc, "4. FEMTO-PRONOSTIA dipakai sebagai data publik pendukung. Catatan kerusakan pabrik hanya contoh struktur label, dianonimkan, dan tidak digabung mentah ke CSV sensor.")
    bullet(doc, "5. Kajian dibatasi pada pemodelan deteksi anomali. Alur sensor sampai fitur diuraikan sebagai informasi. Prototype IoT atau Android utuh adalah stretch.")
    bullet(doc, "6. Estimasi RUL disebut sebagai kerja lanjutan setelah fondasi deteksi stabil.")

    # ========== BAB II (diselaraskan ke kerangka 2.1–2.9 tesis, isi diarahkan ke AD) ==========
    page_break(doc)
    h_bab(doc, "II TINJAUAN PUSTAKA")

    h_sub(doc, "2.1 Konsep Perawatan dan Total Productive Maintenance")
    body(
        doc,
        "Perawatan (maintenance) mencakup keseluruhan aktivitas untuk mempertahankan atau mengembalikan aset "
        "pada kondisi yang mampu menjalankan fungsi yang disyaratkan. Strategi perawatan umumnya digolongkan "
        "menjadi korektif, preventif, dan prediktif. Perawatan korektif menunggu gagal; preventif mengikuti "
        "jadwal; prediktif menempatkan keputusan pada indikator kondisi.",
    )
    body(
        doc,
        "Konsep Total Productive Maintenance (TPM) yang diperkenalkan Nakajima (1988) menempatkan perawatan "
        "sebagai tanggung jawab bersama di lantai produksi dan menekankan keandalan peralatan. Perawatan "
        "prediktif dinilai efisien secara biaya karena tindakan dilakukan ketika indikator kondisi menunjukkan "
        "kebutuhan nyata (Mobley 2002). Penelitian ini memakai payung predictive maintenance, dengan fokus "
        "ilmiah pada deteksi anomali sebagai fondasi conditional monitoring.",
    )

    h_sub(doc, "2.2 Condition-Based Maintenance dan Prognostics and Health Management")
    body(
        doc,
        "Condition-Based Maintenance (CBM) merupakan implementasi perawatan prediktif yang keputusan perawatannya "
        "didasarkan pada informasi kondisi terukur, bukan semata kalender (Jardine et al. 2006). Seiring "
        "perkembangannya, CBM berkembang menjadi kerangka Prognostics and Health Management (PHM) yang menekankan "
        "aspek prognostik. Lei et al. (2018) merangkum proses generik PHM mulai akuisisi data, ekstraksi fitur, "
        "penilaian kesehatan, hingga prognosis.",
    )
    body(
        doc,
        "Dalam kerangka itu, conditional monitoring menyediakan aliran sinyal kondisi. Deteksi anomali berperan "
        "sebagai early warning pada tahap penilaian kesehatan, sebelum estimasi Remaining Useful Life dijalankan "
        "sebagai prognosis. Pembedaan ini penting agar ruang lingkup penelitian tidak mencampur tujuan deteksi "
        "dengan tujuan estimasi sisa umur.",
    )

    h_sub(doc, "2.3 Remaining Useful Life (RUL) dan Posisinya terhadap Deteksi Anomali")
    body(
        doc,
        "Remaining Useful Life (RUL) adalah perkiraan rentang waktu operasi yang tersisa sebelum komponen atau "
        "sistem tidak lagi mampu menjalankan fungsinya sesuai ambang yang ditetapkan. Pendekatan estimasi RUL "
        "umumnya dibagi menjadi berbasis model fisis, berbasis data, dan hibrida. Kinerja estimasi RUL sering "
        "diukur dengan RMSE dan fungsi skor asimetris pada benchmark publik.",
    )
    body(
        doc,
        "Estimasi RUL berbasis data biasanya membutuhkan jejak run-to-failure berlabel. Pada mesin yang baru "
        "diinstrumentasi, jejak itu sering belum tersedia (cold-start). Oleh karena itu penelitian ini menempatkan "
        "RUL sebagai kerja lanjutan, sedangkan luaran utama adalah deteksi anomali pada fitur multimodal. "
        "Dataset seperti C-MAPSS tetap relevan sebagai acuan pustaka prognostik, tetapi bukan metrik utama "
        "evaluasi deteksi.",
    )

    h_sub(doc, "2.4 Analisis Keandalan dan Survival Analysis")
    body(
        doc,
        "Keandalan (reliability) adalah probabilitas komponen menjalankan fungsinya tanpa kegagalan selama "
        "periode tertentu pada kondisi operasi tertentu. Distribusi Weibull (Weibull 1951) banyak dipakai untuk "
        "memodelkan waktu hingga gagal. Penduga Kaplan–Meier (Kaplan dan Meier 1958) mengestimasi fungsi survival "
        "secara nonparametrik, sedangkan model hazard proporsional Cox dipakai untuk mengaitkan kovariat dengan "
        "risiko gagal.",
    )
    body(
        doc,
        "Kerangka survival berguna sebagai jembatan konseptual ketika label peristiwa bersifat tidak lengkap "
        "atau berbentuk selang waktu. Pada jalur deteksi anomali, gagasan censoring dan weak label dapat "
        "dipakai untuk menandai periode yang dicurigai tanpa memaksa setiap titik memiliki label gagal yang "
        "tepat. Dengan demikian survival analysis mendukung opsi semi-supervised, bukan menggantikan metrik "
        "deteksi seperti ROC-AUC atau F1.",
    )

    h_sub(doc, "2.5 Analisis Getaran dan Motor Current Signature Analysis")
    body(
        doc,
        "Analisis getaran merupakan teknik pemantauan kondisi yang paling banyak digunakan pada mesin berputar "
        "karena peka terhadap kerusakan mekanis seperti ketidakseimbangan, misalignment, dan cacat bearing "
        "(Randall dan Antoni 2011). Fitur ranah waktu yang umum adalah Root Mean Square (RMS) sebagai ukuran "
        "energi sinyal dan kurtosis sebagai penanda impuls. Suhu memberi konteks termal yang berubah lebih lambat "
        "dan berguna untuk memperkuat keputusan multimodal. Definisi formal RMS dan kurtosis serta prosedurnya "
        "disajikan pada Bab III.",
    )
    body(
        doc,
        "Sebagai pelengkap getaran, Motor Current Signature Analysis (MCSA) memanfaatkan sinyal arus motor untuk "
        "mendeteksi kerusakan mekanis maupun kelistrikan (Thomson dan Fenger 2001). Dalam penelitian ini arus dan "
        "daya dibaca pada jalur suplai 220 V oleh PZEM-004T. Arus diperlakukan sebagai fitur (X), bukan label (Y), "
        "agar tidak terjadi kekeliruan konsep antara gejala beban dan target deteksi.",
    )
    body(
        doc,
        "Ilustrasi pada Gambar 1 memperjelas konsep tersebut: panel (a) tren RMS yang relatif stabil lalu "
        "meningkat sebagai gagasan peringatan dini berbasis energi getaran, dan panel (b) perbandingan skematik "
        "sinyal arus pada kondisi normal versus kondisi yang mengandung gejala gangguan. Gambar bersifat "
        "ilustratif untuk memperjelas tinjauan pustaka, bukan hasil eksperimen meja pada proposal ini.",
    )
    add_picture(doc, ASSET / "gambar_bab2_getaran_arus.png", width_cm=15.0)
    caption(doc, "Gambar 1 Ilustrasi tren RMS getaran dan sinyal arus motor")

    h_sub(doc, "2.6 Pembelajaran Mesin untuk Deteksi Anomali")
    body(
        doc,
        "Anomaly detection mengidentifikasi pola yang menyimpang dari perilaku normal (Chandola et al. 2009). "
        "Pada mesin, anomali dapat berupa perubahan statistik getaran, kenaikan suhu, atau pergeseran arus pada "
        "setpoint yang sama. Pendekatan meliputi unsupervised yang dilatih terutama dari data sehat, supervised "
        "ketika label normal atau anomali tersedia, serta semi-supervised atau weakly supervised ketika label "
        "hanya sebagian.",
    )
    body(
        doc,
        "Baseline statistik memberi acuan interpretabel melalui ambang RMS, kurtosis, atau skor gabungan. "
        "Isolation Forest memisahkan titik jarang pada ruang fitur tabular (Liu et al. 2008). One-Class SVM "
        "mempelajari batas data sehat. Autoencoder atau LSTM-autoencoder memakai galat rekonstruksi sebagai skor "
        "anomali pada jendela sekuens (Hochreiter dan Schmidhuber 1997) sebagai dasar LSTM. Bila label induksi "
        "tersedia, pengklasifikasi seperti XGBoost dapat dipakai sebagai lengan supervised (Chen dan Guestrin 2016). "
        "CNN disebut dalam pustaka prognostik, tetapi tidak menjadi fokus pengujian utama pada proposal ini.",
    )

    h_sub(doc, "2.7 Weakly Supervised Learning")
    body(
        doc,
        "Weakly supervised learning dirancang untuk situasi ketika label yang tersedia tidak ideal. Zhou (2018) "
        "menguraikan bentuk supervisi lemah, antara lain label tidak lengkap, tidak tepat, atau berbentuk selang. "
        "Riwayat kerusakan historis memiliki karakteristik yang selaras dengan gagasan itu: peristiwa tidak "
        "tersedia pada setiap titik waktu, waktu mulai gangguan sering kabur, dan pencatatan lapangan dapat noisy.",
    )
    body(
        doc,
        "Pada konteks deteksi anomali, pola log dapat menandai selang waktu yang dicurigai sebagai weak label "
        "periode, tanpa menggabungkan berkas log mentah ke CSV sensor. Lengan ini bersifat opsional dan "
        "dibandingkan terhadap baseline tanpa weak label bila disepakati dalam bimbingan. Tujuan pemakaiannya "
        "adalah memperkuat deteksi pada cold-start, bukan mengklaim estimasi RUL penuh dari log saja.",
    )

    h_sub(doc, "2.8 Alur Data Sensor untuk Conditional Monitoring")
    body(
        doc,
        "Data masukan model berupa deret waktu kondisi mesin. Tiga sinyal yang dipakai adalah getaran, suhu, "
        "dan arus motor. Getaran dan arus peka terhadap gejala mekanis; suhu memberi konteks termal. Pada meja "
        "uji, sinyal direkam oleh node ESP32 ke microSD bersama stempel waktu RTC sehingga laptop boleh mati "
        "selama perekaman.",
    )
    body(
        doc,
        "Sebelum masuk ke model, sinyal diproses dalam langkah yang konsisten: perekaman berstempel waktu, "
        "pemotongan jendela, ekstraksi fitur multimodal, lalu penskoran anomali. Fitur (X) dipisahkan secara "
        "tegas dari label atau skor anomali (Y atau Ỹ). Ringkasan konseptual alur tersebut ditunjukkan pada "
        "Gambar 2. Rincian teknis langkah, protokol meja, dan matriks eksperimen diuraikan pada Bab III. "
        "Alur ini dijelaskan sebagai informasi sumber data, bukan sebagai objek perancangan arsitektur IoT "
        "atau aplikasi Android yang diuji.",
    )
    add_picture(doc, ASSET / "gambar_bab2_alur_sinyal.png", width_cm=15.0)
    caption(doc, "Gambar 2 Alur konseptual dari sinyal sensor menuju skor anomali")

    h_sub(doc, "2.9 Penelitian Terkait")
    body(
        doc,
        "Sejumlah penelitian terdahulu mengembangkan estimasi RUL, pemantauan kondisi, maupun deteksi anomali. "
        "Ringkasan dan celah yang relevan bagi penelitian ini disajikan pada Tabel 1. Sebagian besar studi RUL "
        "bergantung pada run-to-failure berlabel kuat, sedangkan pustaka anomaly detection jarang mengunci "
        "protokol node IoT biaya-rendah dengan fitur getaran–suhu–arus pada meja terkontrol.",
    )
    caption(doc, "Tabel 1 Ringkasan penelitian terkait")
    add_table(
        doc,
        ["No", "Penulis (Tahun)", "Metode/Pendekatan", "Data", "Celah bagi penelitian ini"],
        [
            ["1", "Saxena et al. (2008)", "Metrik & degradasi RUL (C-MAPSS)", "Simulasi turbofan RTF", "Cold-start & AD multimodal low-cost belum menjadi fokus"],
            ["2", "Nectoux et al. (2012)", "Platform FEMTO/PRONOSTIA", "Getaran & suhu RTF lab", "Label dari eksperimen lab; protokol meja IoT multimodal belum"],
            ["3", "Babu et al. (2016)", "CNN regresi RUL", "C-MAPSS, PHM08", "Membutuhkan strong label RUL; bukan deteksi anomali meja"],
            ["4", "Zheng et al. (2017)", "LSTM untuk RUL", "C-MAPSS", "LSTM RUL berlabel kuat; AD unsupervised/semi-supervised berbeda tujuan"],
            ["5", "Lei et al. (2018)", "Tinjauan PHM/prognostik", "Beragam dataset", "Tantangan data diidentifikasi; kerangka AD low-cost belum dirinci"],
            ["6", "Chandola et al. (2009)", "Survei anomaly detection", "Literatur", "Umum; belum mengikat node getaran–suhu–arus industri"],
            ["7", "Liu et al. (2008)", "Isolation Forest", "Tabular umum", "Kandidat model; perlu diuji pada fitur mesin multimodal"],
            ["8", "Zhou (2018)", "Weakly supervised learning", "Konseptual", "Belum diterapkan sebagai weak label periode pada AD PdM"],
        ],
        col_widths=[1.0, 3.2, 3.5, 3.0, 4.0],
    )
    body(
        doc,
        "Berdasarkan Tabel 1, celah yang diisi penelitian ini adalah kerangka deteksi anomali multimodal pada "
        "payung predictive maintenance berbasis IoT biaya-rendah, dengan evaluasi metrik deteksi yang eksplisit, "
        "dukungan data meja gearbox 60 W serta FEMTO sebagai proksi, dan opsi weak label dari pola log tanpa "
        "over-claim membangun produk IoT atau Android utuh. Estimasi RUL tetap ditempatkan sebagai kerja lanjutan.",
    )

    # ========== BAB III ==========
    page_break(doc)
    h_bab(doc, "III METODOLOGI PENELITIAN")
    body(
        doc,
        "Bab ini menguraikan rancangan pelaksanaan penelitian deteksi anomali multimodal pada payung "
        "predictive maintenance. Urutan penyajian mengikuti alur kerja conditional monitoring: penetapan "
        "sumber data, tahapan penelitian, pemrosesan sinyal, protokol normal–anomali, ekstraksi fitur, "
        "matriks model, evaluasi, timeline pelaksanaan, serta gambaran alat akuisisi (Jardine et al. 2006; "
        "Lei et al. 2018). Setiap subbab merinci prosedur agar dapat diulang pada bimbingan dan kolokium.",
    )

    h_sub(doc, "3.1 Data Penelitian")
    body(
        doc,
        "Penelitian ini memakai tiga jenis sumber data yang saling melengkapi. Data empiris utama berasal dari "
        "meja uji motor gearbox 60 W (RIG01) yang diinstrumentasi node IoT biaya-rendah. Data publik "
        "FEMTO-PRONOSTIA dipakai sebagai proksi getaran bearing run-to-failure untuk membedakan segmen "
        "normal dan degradasi berat (Nectoux et al. 2012). Catatan kerusakan pabrik, bila tersedia, hanya "
        "dianonimkan dan dipakai sebagai contoh struktur weak label periode, bukan digabung mentah ke CSV "
        "sensor (Zhou 2018). Peran masing-masing sumber diringkas pada Tabel 2.",
    )
    caption(doc, "Tabel 2 Sumber data penelitian")
    add_table(
        doc,
        ["Sumber data", "Jenis", "Atribut utama", "Peran"],
        [
            ["Meja gearbox 60 W", "Deret waktu sensor", "RMS, kurtosis, suhu, V/I/P, setpoint", "Empiris utama"],
            ["FEMTO-PRONOSTIA", "Benchmark getaran", "Sinyal bearing RTF", "Proksi normal vs degradasi"],
            ["Log kerusakan pabrik", "Event (anonim)", "Waktu, mode, durasi", "Contoh struktur weak label"],
        ],
        col_widths=[3.8, 3.2, 4.5, 3.0],
    )
    body(
        doc,
        "Pada meja uji, setiap rekaman menyertakan stempel waktu agar pasangan fitur dan label induksi dapat "
        "diselaraskan. Identitas organisasi pada log lapangan disamarkan. FEMTO tidak menggantikan peran meja "
        "sebagai bukti empiris utama; keduanya dievaluasi dengan metrik deteksi yang sama agar perbandingan "
        "tetap konsisten (Chandola et al. 2009).",
    )

    h_sub(doc, "3.2 Tahapan Penelitian")
    body(
        doc,
        "Tahapan penelitian disusun agar keputusan metodologis dapat dilacak dari sumber data hingga "
        "penarikan simpulan. Prosedur yang sama diterapkan pada data meja dan, dengan penyesuaian label "
        "segmen, pada FEMTO. Diagram alir pada Gambar 3 menempatkan tiga sumber data di awal, dilanjutkan "
        "penyiapan fitur multimodal, lalu perbandingan beberapa lengan model secara paralel sebelum "
        "dievaluasi dengan metrik deteksi yang sama. Pola cabang paralel tersebut mengikuti gaya penyajian "
        "metodologi pada proposal sejenis di program studi, dengan isi yang disesuaikan pada deteksi anomali.",
    )
    bullet(doc, "1. Penyiapan sumber data: meja RIG01, FEMTO sebagai pendukung, dan log anonim sebagai contoh weak label.")
    bullet(doc, "2. Penyiapan node/protokol, jendela sinyal, ekstraksi fitur multimodal, dan split kronologis.")
    bullet(doc, "3. Pelatihan serta penskoran pada lima lengan model (baseline, Isolation Forest/OCSVM, AE/LSTM-AE, XGBoost/RF, serta weak label opsional).")
    bullet(doc, "4. Evaluasi ROC-AUC, PR-AUC, F1, FPR, dan latensi deteksi pada meja; gate kuantitatif bimbingan.")
    bullet(doc, "5. Analisis banding antar lengan, ablation bila relevan, dan simpulan; RUL sebagai kerja lanjutan.")
    body(
        doc,
        "Tahapan ini selaras dengan rantai akuisisi–fitur–keputusan pada kerangka PHM/CBM, tanpa menuntut "
        "estimasi RUL sebagai keluaran utama (Lei et al. 2018).",
    )
    add_picture(doc, ASSET / "gambar1_alir.png", width_cm=15.2)
    caption(doc, "Gambar 3 Diagram alir tahapan penelitian")

    h_sub(doc, "3.3 Alur Pemrosesan Data Sensor")
    body(
        doc,
        "Alur pemrosesan memisahkan secara tegas sinyal mentah, fitur (X), dan skor atau label anomali "
        "(Y atau Ỹ) agar tidak terjadi kebocoran label ke ruang fitur. Sinyal getaran dibaca dari MPU6050, "
        "suhu dari DS18B20, serta tegangan, arus, dan daya dari PZEM-004T pada jalur suplai. Ketiga jalur "
        "dicatat ke microSD bersama stempel waktu RTC sehingga laptop boleh mati selama perekaman. Arus "
        "diperlakukan sebagai peubah masukan (bukan target), konsisten dengan gagasan Motor Current "
        "Signature Analysis sebagai pelengkap getaran (Thomson dan Fenger 2001).",
    )
    body(
        doc,
        "Setelah perekaman, deret dipotong menjadi jendela waktu tetap. Pada setiap jendela dihitung vektor "
        "fitur multimodal, kemudian model menghasilkan skor anomali atau keputusan biner. Ambang operasi "
        "dipilih pada data validasi bila tersedia, atau ditetapkan secara pra-spesifikasi untuk baseline "
        "statistik. Alur implementasi ditunjukkan pada Gambar 4.",
    )
    add_picture(doc, ASSET / "gambar2_sensor.png", width_cm=15.0)
    caption(doc, "Gambar 4 Alur pemrosesan data sensor menuju skor anomali")
    body(
        doc,
        "Gambar 4 merinci implementasi teknis dari kerangka konseptual pada Gambar 2. Langkah pemrosesan "
        "dirinci sebagai berikut.",
    )
    bullet(doc, "1. Sinkronisasi stempel waktu antar kanal dan pemeriksaan kekosongan sampel.")
    bullet(doc, "2. Pemotongan jendela dengan panjang dan overlap yang ditetapkan sebelum pelatihan.")
    bullet(doc, "3. Ekstraksi fitur getaran, suhu, dan listrik; pelekatan setpoint sebagai konteks operasi.")
    bullet(doc, "4. Penskoran anomali oleh masing-masing lengan model tanpa mengubah definisi fitur.")

    h_sub(doc, "3.4 Protokol Normal dan Anomali pada Meja Uji")
    body(
        doc,
        "Protokol meja membedakan kondisi normal dan anomali agar label evaluasi dapat ditelusuri. Kondisi "
        "normal mencakup motor diam dan motor beroperasi pada satu atau dua setpoint yang dibaca dari "
        "tampilan pengendali. Setiap setpoint dicatat dalam berkas metadata agar pergeseran arus akibat "
        "beban tidak dikira anomali secara keliru.",
    )
    body(
        doc,
        "Kondisi anomali diinduksi secara terkontrol dan aman, misalnya massa tak seimbang ringan pada "
        "poros atau mounting yang dilonggarkan dalam batas yang tidak merusak peralatan. Setiap sesi induksi "
        "mempunyai berkas CSV terpisah serta catatan waktu mulai–selesai. Pembagian latih–validasi–uji "
        "mengikuti urutan waktu agar informasi masa depan tidak bocor ke pelatihan, sesuai praktik evaluasi "
        "pada data kondisi mesin (Jardine et al. 2006).",
    )
    body(
        doc,
        "Pada FEMTO-PRONOSTIA, segmen awal run diperlakukan sebagai normal dan segmen mendekati gagal "
        "sebagai anomali untuk evaluasi pendukung (Nectoux et al. 2012). Proksi ini tidak menggantikan "
        "bukti meja, melainkan menguji apakah skor model memisahkan kondisi sehat dan degradasi berat pada "
        "sinyal getaran publik.",
    )

    h_sub(doc, "3.5 Ekstraksi Fitur Multimodal")
    body(
        doc,
        "Fitur getaran dipilih karena peka terhadap gejala mekanis pada mesin berputar. Pada setiap jendela "
        "berisi N sampel, dihitung Root Mean Square (RMS) sebagai ukuran energi sinyal dan kurtosis sebagai "
        "penanda impuls, mengikuti praktik diagnostik bearing dan getaran (Randall dan Antoni 2011). RMS "
        "didefinisikan pada persamaan (1).",
    )
    equation(
        doc,
        [
            m_run("RMS", plain=True),
            m_run(" = "),
            m_sqrt([
                m_frac([m_run("1")], [m_run("N")]),
                m_sum(
                    [m_run("i = 1")],
                    [m_run("N")],
                    [m_sup(m_sub(m_run("x"), m_run("i")), m_run("2"))],
                ),
            ]),
        ],
        1,
    )
    keterangan(
        doc,
        [
            ([m_sub(m_run("x"), m_run("i"))], "nilai amplitudo sinyal pada sampel ke-i"),
            ([m_run("N")], "jumlah sampel dalam satu jendela pengamatan"),
        ],
    )
    body(
        doc,
        "Kurtosis Pearson pada sinyal getaran didefinisikan pada persamaan (2). Nilai yang meningkat sering "
        "mengindikasikan impuls lokal yang relevan bagi cacat awal (Randall dan Antoni 2011).",
    )
    equation(
        doc,
        [
            m_run("K"),
            m_run(" = "),
            m_frac(
                [
                    m_frac([m_run("1")], [m_run("N")]),
                    m_sum(
                        [m_run("i = 1")],
                        [m_run("N")],
                        [
                            m_sup(
                                m_paren(
                                    [
                                        m_sub(m_run("x"), m_run("i")),
                                        m_run(" \u2212 "),
                                        m_bar(m_run("x")),
                                    ]
                                ),
                                m_run("4"),
                            )
                        ],
                    ),
                ],
                [m_sup(m_run("\u03c3"), m_run("4"))],
            ),
        ],
        2,
    )
    keterangan(
        doc,
        [
            ([m_bar(m_run("x"))], "rata-rata amplitudo sinyal"),
            ([m_run("\u03c3")], "simpangan baku sinyal"),
        ],
    )
    body(
        doc,
        "Selain getaran, vektor fitur dilengkapi suhu, tegangan, arus, daya, dan setpoint. Ablation study "
        "membandingkan getaran saja versus kombinasi dengan suhu dan arus untuk menilai kontribusi tiap "
        "modalitas. Standarisasi atau penskalaan, bila dipakai, diestimasi hanya dari data latih lalu "
        "diterapkan ke validasi dan uji agar tidak memanfaatkan informasi masa depan.",
    )

    h_sub(doc, "3.6 Model dan Matriks Eksperimen")
    body(
        doc,
        "Beberapa lengan model dibandingkan pada fitur, pembagian data, dan metrik yang sama. Perbedaan "
        "antarlengan terletak pada asumsi label dan bentuk skor anomali. Kerangka perbandingan ini mengikuti "
        "pemetaan pendekatan unsupervised, supervised, dan weakly supervised dalam pustaka anomaly "
        "detection (Chandola et al. 2009; Zhou 2018).",
    )
    body(
        doc,
        "Lengan 1 memakai baseline statistik dengan ambang RMS–kurtosis agar hasil mudah ditafsirkan di "
        "lantai produksi. Lengan 2 memakai Isolation Forest pada ruang fitur tabular untuk memisahkan titik "
        "yang jarang (Liu et al. 2008); One-Class SVM dapat dipakai sebagai alternatif batas data sehat. "
        "Lengan 3 memakai autoencoder atau LSTM-autoencoder yang dilatih terutama pada data sehat; skor "
        "berupa galat rekonstruksi pada jendela sekuens (Hochreiter dan Schmidhuber 1997). Lengan 4 memakai "
        "pengklasifikasi berlabel seperti XGBoost bila label induksi tersedia (Chen dan Guestrin 2016). "
        "Lengan 5 bersifat opsional: menambahkan weak label periode dari pola log tanpa menggabungkan berkas "
        "log mentah ke CSV sensor (Zhou 2018).",
    )
    body(
        doc,
        "Matriks eksperimen diringkas pada Tabel 3. Semua lengan memakai protokol evaluasi pada Subbab 3.7.",
    )
    caption(doc, "Tabel 3 Matriks eksperimen deteksi anomali")
    add_table(
        doc,
        ["Lengan", "Model", "Skema", "Catatan"],
        [
            ["1", "Baseline statistik / ambang RMS–kurtosis", "Rule / unsupervised", "Interpretabel"],
            ["2", "Isolation Forest (atau OCSVM)", "Unsupervised", "Tabular multimodal"],
            ["3", "Autoencoder / LSTM-AE", "Unsupervised (latih sehat)", "Skor rekonstruksi"],
            ["4", "XGBoost / RF classifier", "Supervised bila label induksi ada", "Pembanding berlabel"],
            ["5", "Model tabular + weak interval log", "Opsional weak / semi-supervised", "Jika disepakati bimbingan"],
        ],
        col_widths=[1.5, 5.0, 4.0, 4.0],
    )

    h_sub(doc, "3.7 Evaluasi dan Metrik")
    body(
        doc,
        "Evaluasi menitikberatkan kemampuan memisahkan kondisi normal dan anomali, bukan ketepatan estimasi "
        "sisa umur. Oleh karena itu RMSE atau skor asimetris RUL tidak dipakai sebagai metrik utama. "
        "Ringkasan kinerja deteksi mengikuti ukuran baku klasifikasi biner dan kurva ranking (Fawcett 2006; "
        "Chandola et al. 2009).",
    )
    body(
        doc,
        "Misalkan TP, FP, TN, dan FN menyatakan banyaknya true positive, false positive, true negative, dan "
        "false negative pada ambang operasi yang dipilih. Precision, recall (sensitivitas), skor F1, dan "
        "false positive rate (FPR) didefinisikan pada persamaan (3)–(6).",
    )
    equation(
        doc,
        [
            m_run("Precision", plain=True),
            m_run(" = "),
            m_frac([m_run("TP")], [m_run("TP + FP")]),
        ],
        3,
    )
    equation(
        doc,
        [
            m_run("Recall", plain=True),
            m_run(" = "),
            m_frac([m_run("TP")], [m_run("TP + FN")]),
        ],
        4,
    )
    equation(
        doc,
        [
            m_run("F1", plain=True),
            m_run(" = "),
            m_frac(
                [m_run("2"), m_run(" \u00b7 "), m_run("Precision", plain=True), m_run(" \u00b7 "), m_run("Recall", plain=True)],
                [m_run("Precision", plain=True), m_run(" + "), m_run("Recall", plain=True)],
            ),
        ],
        5,
    )
    equation(
        doc,
        [
            m_run("FPR", plain=True),
            m_run(" = "),
            m_frac([m_run("FP")], [m_run("FP + TN")]),
        ],
        6,
    )
    keterangan(
        doc,
        [
            ([m_run("TP")], "anomali yang terdeteksi benar"),
            ([m_run("FP")], "normal yang salah digolongkan anomali"),
            ([m_run("TN")], "normal yang digolongkan benar"),
            ([m_run("FN")], "anomali yang luput terdeteksi"),
        ],
    )
    body(
        doc,
        "ROC-AUC menilai pemisahan skor terhadap seluruh ambang, sedangkan PR-AUC lebih menekankan kinerja "
        "pada kelas anomali yang biasanya jarang (Fawcett 2006). Ambang operasi dipilih dengan "
        "mempertimbangkan keseimbangan F1 dan FPR agar alarm palsu tidak berlebihan di aplikasi perawatan. "
        "Pada meja uji dilaporkan pula latensi deteksi, yaitu selang waktu sejak induksi anomali hingga skor "
        "melewati ambang. Gate kuantitatif kepada pembimbing disusun dari tabel metrik tersebut beserta "
        "bukti CSV rekaman meja.",
    )

    h_sub(doc, "3.8 Timeline Penelitian")
    body(
        doc,
        "Timeline penelitian disusun agar setiap tahapan memiliki batas waktu, status, dan keluaran yang "
        "dapat diperiksa pada bimbingan. Jadwal mengacu pada berkas perencanaan Gantt peneliti "
        "(Timeline_Penelitian_Christopher_Gantt.xlsx) dan diselaraskan dengan fokus deteksi anomali pada "
        "proposal ini. Titik gerbang utama adalah penyampaian bukti data kuantitatif kepada pembimbing pada "
        "awal Januari 2027 (gate data). Ringkasan aktivitas disajikan pada Tabel 4, sedangkan visualisasi "
        "Gantt bulanan ditunjukkan pada Gambar 5.",
    )
    caption(doc, "Tabel 4 Ringkasan timeline penelitian")
    add_table(
        doc,
        ["ID", "Bagian", "Aktivitas utama", "Mulai", "Selesai", "Status"],
        [
            ["A1", "Fondasi", "Proposal, set 60 W, node, sesi awal, FEMTO", "Okt 2026", "Nov 2026", "Selesai"],
            ["B1", "Kolokium", "PPT proposal dan kolokium", "Nov 2026", "Des 2026", "Berjalan"],
            ["C1–C2", "Tahap 1", "microSD, PZEM, uji kontinu; baseline + deteksi abnormal", "Nov 2026", "Des 2026", "Direncanakan"],
            ["D1–D2", "Tahap 2", "Matriks model pada FEMTO; lintasan RIG01", "Nov 2026", "Jan 2027", "Direncanakan"],
            ["M1", "Gerbang", "Gate data ke dosen (CSV + angka)", "Jan 2027", "Jan 2027", "Milestone"],
            ["D3", "Tahap 2", "Analisis metrik dan penyusunan Bab IV", "Jan 2027", "Mar 2027", "Direncanakan"],
            ["E1", "Tahap 3", "Prototype PdM IoT + Android (opsional/stretch)", "Mar 2027", "Mei 2027", "Opsional"],
            ["F1", "Naskah", "Bab IV–V, revisi, persiapan sidang", "Jan 2027", "Jun 2027", "Direncanakan"],
        ],
        col_widths=[1.4, 2.0, 5.2, 2.0, 2.0, 2.4],
    )
    body(
        doc,
        "Dua jalur paralel dijalankan menuju gate Januari 2027. Jalur A menyiapkan pipeline fitur dan "
        "pelatihan lengan model pada FEMTO agar minimal satu set metrik deteksi dapat ditunjukkan. Jalur B "
        "menyelesaikan rantai meja uji 60 W: perekaman microSD, integrasi PZEM, uji kontinu, lalu CSV "
        "RIG01 untuk baseline sehat dan gejala abnormal. Keputusan fallback ditetapkan secara bertahap: "
        "jika pada akhir Desember 2026 deteksi abnormal dan data sehat sudah tersedia sementara estimasi "
        "RUL belum siap, Tahap 1 dikunci sebagai bukti utama; prototype IoT/Android tetap bersifat "
        "opsional dan tidak menjadi syarat kelulusan metodologi deteksi anomali.",
    )
    add_picture(doc, ASSET / "gambar_bab3_timeline_gantt.png", width_cm=15.2)
    caption(doc, "Gambar 5 Timeline penelitian (Gantt)")
    body(
        doc,
        "Gambar 5 memetakan rentang waktu tiap aktivitas beserta penanda gate data. Status pada Tabel 4 "
        "akan diperbarui mengikuti kemajuan aktual tanpa mengubah struktur tahapan pada Subbab 3.2.",
    )

    h_sub(doc, "3.9 Gambaran Alat")
    body(
        doc,
        "Gambaran alat menjelaskan konfigurasi meja uji yang dipakai untuk akuisisi data empiris. "
        "Perangkat keras terdiri atas motor–gearbox 60 W dengan pengendali kecepatan digital, node "
        "mikrokontroler ESP32 pada breadboard, sensor getaran dan suhu, modul PZEM untuk parameter "
        "listrik (tegangan, arus, daya), serta media microSD untuk pencatatan CSV berstempel waktu. "
        "Susunan fisik tahap perakitan ditunjukkan pada Gambar 6.",
    )
    add_picture(doc, ASSET / "gambar_alat_perancangan.jpeg", width_cm=13.5)
    caption(doc, "Gambar 6 Konfigurasi meja uji motor gearbox 60 W dan node akuisisi")
    body(
        doc,
        "Pengendali kecepatan menampilkan putaran operasi (contoh 1445 RPM pada sesi dokumentasi) sehingga "
        "setpoint dapat dicatat sebagai konteks pada berkas metadata. Sensor dipasang pada sisi rumah "
        "motor/gearbox, sedangkan modul PZEM diposisikan pada jalur pengukuran daya. LED indikator pada "
        "node dan modul menandai bahwa rangkaian dalam keadaan aktif saat perekaman.",
    )
    body(
        doc,
        "Firmware dikembangkan dengan PlatformIO pada papan ESP32. Lingkungan kerja memisahkan tugas "
        "logging (getaran, suhu, PZEM) agar pengujian dapat dilakukan bertahap. Cuplikan monitor serial "
        "pada Gambar 7 memperlihatkan baris status yang memuat stempel waktu, nilai RMS tiga sumbu, suhu "
        "(T), serta tegangan (V), arus (I), dan daya (P). Nilai listrik nol pada cuplikan tertentu "
        "menandakan sesi kalibrasi atau kondisi beban belum tersambung penuh, bukan kegagalan format log.",
    )
    add_picture(doc, ASSET / "gambar_alat_capture_pzem.png", width_cm=14.5)
    caption(doc, "Gambar 7 Cuplikan monitor serial akuisisi PZEM dan sensor pada ESP32")
    body(
        doc,
        "Keluaran perekaman disimpan sebagai CSV agar siap diolah pada tahap ekstraksi fitur. Contoh "
        "berkas RIG01 pada Gambar 8 memuat kolom timestamp, identitas mesin, setpoint, RMS dan kurtosis "
        "per sumbu, suhu, serta kolom listrik. Format ini selaras dengan alur pada Subbab 3.3: dari sensor "
        "ke CSV, lalu ke jendela dan vektor fitur multimodal sebelum penskoran anomali.",
    )
    add_picture(doc, ASSET / "gambar_alat_capture_csv.png", width_cm=14.5)
    caption(doc, "Gambar 8 Contoh berkas CSV hasil perekaman meja uji (RIG01)")
    body(
        doc,
        "Dokumentasi pada Subbab ini bersifat bukti konfigurasi dan jalur data, bukan klaim produk IoT "
        "atau aplikasi Android utuh. Fokus metodologis tetap pada kualitas sinyal, kelengkapan CSV, dan "
        "kesiapan data untuk evaluasi deteksi anomali pada Subbab 3.7.",
    )

    # ========== DAFTAR PUSTAKA (Bibliography field dipasang pasca-proses References) ==========
    page_break(doc)
    h_front(doc, "DAFTAR PUSTAKA")
    field_placeholder(doc, "<<BIBLIOGRAPHY>>")

    doc.save(OUT)
    print("SAVED", OUT)
    return OUT


if __name__ == "__main__":
    build()
