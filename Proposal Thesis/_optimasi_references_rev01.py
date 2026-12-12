# -*- coding: utf-8 -*-
"""Pasang field References Word pada Proposal Rev01:
- Table of Contents (DAFTAR ISI) dengan tautan halaman
- Table of Figures untuk Tabel & Gambar
- Caption otomatis (Insert Caption)
- Sources + sitasi CITATION + BIBLIOGRAPHY (IPB Nama-Tahun)
"""
from __future__ import annotations

import re
import shutil
import time
import uuid
from pathlib import Path

import win32com.client as win32
from lxml import etree

DOC = Path(__file__).resolve().parent / "Proposal_Christopher_M0501252075_Rev01.docx"
WORK = Path(r"C:\temp\prop_rev01_work.docx")
NS = "http://schemas.openxmlformats.org/officeDocument/2006/bibliography"
WD_FIND_STOP = 0
WD_COLLAPSE_END = 0
WD_FIELD_EMPTY = -1
WD_CAPTION_POSITION_ABOVE = 0
WD_HEADER_FOOTER_PRIMARY = 1

# Sumber pustaka (Current List → Bibliography)
SOURCES = [
    {
        "tag": "Babu2016",
        "kind": "ConferenceProceedings",
        "authors": [("Babu", "GS"), ("Zhao", "P"), ("Li", "XL")],
        "title": "Deep convolutional neural network based regression approach for estimation of remaining useful life",
        "year": "2016",
        "conference": "International Conference on Database Systems for Advanced Applications",
        "pages": "214–228",
    },
    {
        "tag": "Chandola2009",
        "kind": "JournalArticle",
        "authors": [("Chandola", "V"), ("Banerjee", "A"), ("Kumar", "V")],
        "title": "Anomaly detection: A survey",
        "year": "2009",
        "journal": "ACM Comput Surv",
        "volume": "41",
        "issue": "3",
        "pages": "1–58",
    },
    {
        "tag": "Chen2016",
        "kind": "ConferenceProceedings",
        "authors": [("Chen", "T"), ("Guestrin", "C")],
        "title": "XGBoost: A scalable tree boosting system",
        "year": "2016",
        "conference": "Proceedings of the 22nd ACM SIGKDD International Conference on Knowledge Discovery and Data Mining",
        "pages": "785–794",
    },
    {
        "tag": "Cox1972",
        "kind": "JournalArticle",
        "authors": [("Cox", "DR")],
        "title": "Regression models and life-tables",
        "year": "1972",
        "journal": "J R Stat Soc Series B Stat Methodol",
        "volume": "34",
        "issue": "2",
        "pages": "187–202",
    },
    {
        "tag": "Fawcett2006",
        "kind": "JournalArticle",
        "authors": [("Fawcett", "T")],
        "title": "An introduction to ROC analysis",
        "year": "2006",
        "journal": "Pattern Recognit Lett",
        "volume": "27",
        "issue": "8",
        "pages": "861–874",
    },
    {
        "tag": "Hochreiter1997",
        "kind": "JournalArticle",
        "authors": [("Hochreiter", "S"), ("Schmidhuber", "J")],
        "title": "Long short-term memory",
        "year": "1997",
        "journal": "Neural Comput",
        "volume": "9",
        "issue": "8",
        "pages": "1735–1780",
    },
    {
        "tag": "Jardine2006",
        "kind": "JournalArticle",
        "authors": [("Jardine", "AKS"), ("Lin", "D"), ("Banjevic", "D")],
        "title": "A review on machinery diagnostics and prognostics implementing condition-based maintenance",
        "year": "2006",
        "journal": "Mech Syst Signal Process",
        "volume": "20",
        "issue": "7",
        "pages": "1483–1510",
    },
    {
        "tag": "Kaplan1958",
        "kind": "JournalArticle",
        "authors": [("Kaplan", "EL"), ("Meier", "P")],
        "title": "Nonparametric estimation from incomplete observations",
        "year": "1958",
        "journal": "J Am Stat Assoc",
        "volume": "53",
        "issue": "282",
        "pages": "457–481",
    },
    {
        "tag": "Lei2018",
        "kind": "JournalArticle",
        "authors": [("Lei", "Y"), ("Li", "N"), ("Guo", "L"), ("Li", "N"), ("Yan", "T"), ("Lin", "J")],
        "title": "Machinery health prognostics: A systematic review from data acquisition to RUL prediction",
        "year": "2018",
        "journal": "Mech Syst Signal Process",
        "volume": "104",
        "pages": "799–834",
    },
    {
        "tag": "Liu2008",
        "kind": "ConferenceProceedings",
        "authors": [("Liu", "FT"), ("Ting", "KM"), ("Zhou", "ZH")],
        "title": "Isolation forest",
        "year": "2008",
        "conference": "2008 Eighth IEEE International Conference on Data Mining",
        "pages": "413–422",
    },
    {
        "tag": "Mobley2002",
        "kind": "Book",
        "authors": [("Mobley", "RK")],
        "title": "An Introduction to Predictive Maintenance",
        "year": "2002",
        "edition": "ke-2",
        "city": "Amsterdam",
        "publisher": "Butterworth-Heinemann",
    },
    {
        "tag": "Nakajima1988",
        "kind": "Book",
        "authors": [("Nakajima", "S")],
        "title": "Introduction to TPM: Total Productive Maintenance",
        "year": "1988",
        "city": "Cambridge (MA)",
        "publisher": "Productivity Press",
    },
    {
        "tag": "Nectoux2012",
        "kind": "ConferenceProceedings",
        "authors": [
            ("Nectoux", "P"),
            ("Gouriveau", "R"),
            ("Medjaher", "K"),
            ("Ramasso", "E"),
            ("Chebel-Morello", "B"),
            ("Zerhouni", "N"),
            ("Varnier", "C"),
        ],
        "title": "PRONOSTIA: An experimental platform for bearings accelerated degradation tests",
        "year": "2012",
        "conference": "IEEE International Conference on Prognostics and Health Management",
        "pages": "1–8",
    },
    {
        "tag": "Randall2011",
        "kind": "JournalArticle",
        "authors": [("Randall", "RB"), ("Antoni", "J")],
        "title": "Rolling element bearing diagnostics—A tutorial",
        "year": "2011",
        "journal": "Mech Syst Signal Process",
        "volume": "25",
        "issue": "2",
        "pages": "485–520",
    },
    {
        "tag": "Saxena2008",
        "kind": "ConferenceProceedings",
        "authors": [("Saxena", "A"), ("Goebel", "K"), ("Simon", "D"), ("Eklund", "N")],
        "title": "Damage propagation modeling for aircraft engine run-to-failure simulation",
        "year": "2008",
        "conference": "2008 International Conference on Prognostics and Health Management",
        "pages": "1–9",
    },
    {
        "tag": "Thomson2001",
        "kind": "JournalArticle",
        "authors": [("Thomson", "WT"), ("Fenger", "M")],
        "title": "Current signature analysis to detect induction motor faults",
        "year": "2001",
        "journal": "IEEE Ind Appl Mag",
        "volume": "7",
        "issue": "4",
        "pages": "26–34",
    },
    {
        "tag": "Weibull1951",
        "kind": "JournalArticle",
        "authors": [("Weibull", "W")],
        "title": "A statistical distribution function of wide applicability",
        "year": "1951",
        "journal": "J Appl Mech",
        "volume": "18",
        "issue": "3",
        "pages": "293–297",
    },
    {
        "tag": "Zheng2017",
        "kind": "ConferenceProceedings",
        "authors": [("Zheng", "S"), ("Ristovski", "K"), ("Farahat", "A"), ("Gupta", "C")],
        "title": "Long short-term memory network for remaining useful life estimation",
        "year": "2017",
        "conference": "2017 IEEE International Conference on Prognostics and Health Management",
        "pages": "88–95",
    },
    {
        "tag": "Zhou2018",
        "kind": "JournalArticle",
        "authors": [("Zhou", "ZH")],
        "title": "A brief introduction to weakly supervised learning",
        "year": "2018",
        "journal": "Natl Sci Rev",
        "volume": "5",
        "issue": "1",
        "pages": "44–53",
    },
]

# Sitasi dalam teks → field CITATION (urutan penting: frasa panjang dulu)
PAREN_CITATIONS = [
    ("(Jardine et al. 2006; Lei et al. 2018)", " CITATION Jardine2006 \\l 1033 \\m Lei2018 "),
    ("(Mobley 2002; Jardine et al. 2006)", " CITATION Mobley2002 \\l 1033 \\m Jardine2006 "),
    ("(Fawcett 2006; Chandola et al. 2009)", " CITATION Fawcett2006 \\l 1033 \\m Chandola2009 "),
    ("(Chandola et al. 2009; Zhou 2018)", " CITATION Chandola2009 \\l 1033 \\m Zhou2018 "),
    ("(Hochreiter dan Schmidhuber 1997)", " CITATION Hochreiter1997 \\l 1033 "),
    ("(Nakajima 1988)", " CITATION Nakajima1988 \\l 1033 "),
    ("(Mobley 2002)", " CITATION Mobley2002 \\l 1033 "),
    ("(Jardine et al. 2006)", " CITATION Jardine2006 \\l 1033 "),
    ("(Lei et al. 2018)", " CITATION Lei2018 \\l 1033 "),
    ("(Nectoux et al. 2012)", " CITATION Nectoux2012 \\l 1033 "),
    ("(Thomson dan Fenger 2001)", " CITATION Thomson2001 \\l 1033 "),
    ("(Weibull 1951)", " CITATION Weibull1951 \\l 1033 "),
    ("(Kaplan dan Meier 1958)", " CITATION Kaplan1958 \\l 1033 "),
    ("(Randall dan Antoni 2011)", " CITATION Randall2011 \\l 1033 "),
    ("(Chandola et al. 2009)", " CITATION Chandola2009 \\l 1033 "),
    ("(Liu et al. 2008)", " CITATION Liu2008 \\l 1033 "),
    ("(Chen dan Guestrin 2016)", " CITATION Chen2016 \\l 1033 "),
    ("(Zhou 2018)", " CITATION Zhou2018 \\l 1033 "),
    ("(Fawcett 2006)", " CITATION Fawcett2006 \\l 1033 "),
]

NARR_CITATIONS = [
    # ganti bagian tahun "(1988)" saja; sisakan nama penulis
    ("Nakajima (1988)", 6, " CITATION Nakajima1988 \\l 1033 \\n "),
    ("Lei et al. (2018)", 6, " CITATION Lei2018 \\l 1033 \\n "),
    ("Zhou (2018)", 6, " CITATION Zhou2018 \\l 1033 \\n "),
]


def q(tag: str) -> str:
    return "{%s}%s" % (NS, tag)


def add_text(parent, tag: str, value: str | None) -> None:
    if value:
        etree.SubElement(parent, q(tag)).text = value


def source_xml(src: dict) -> str:
    node = etree.Element(q("Source"), nsmap={"b": NS})
    add_text(node, "Tag", src["tag"])
    add_text(node, "SourceType", src["kind"])
    add_text(node, "Guid", "{%s}" % str(uuid.uuid4()).upper())
    add_text(node, "LCID", "1033")
    author = etree.SubElement(node, q("Author"))
    inner = etree.SubElement(author, q("Author"))
    names = etree.SubElement(inner, q("NameList"))
    for last, first in src["authors"]:
        person = etree.SubElement(names, q("Person"))
        add_text(person, "Last", last)
        add_text(person, "First", first)
    add_text(node, "Title", src["title"])
    add_text(node, "Year", src["year"])
    if src["kind"] == "JournalArticle":
        add_text(node, "JournalName", src.get("journal", ""))
        add_text(node, "Volume", src.get("volume", ""))
        add_text(node, "Issue", src.get("issue", ""))
        add_text(node, "Pages", src.get("pages", ""))
    elif src["kind"] == "ConferenceProceedings":
        add_text(node, "ConferenceName", src.get("conference", ""))
        add_text(node, "Pages", src.get("pages", ""))
    else:
        add_text(node, "Edition", src.get("edition", ""))
        add_text(node, "City", src.get("city", ""))
        add_text(node, "Publisher", src.get("publisher", ""))
    return etree.tostring(node, encoding=str)


def find_range(doc, text: str, start: int | None = None):
    """Cari teks; kembalikan Range hasil (Find menggeser Range), atau None."""
    if start is None:
        rng = doc.Content
    else:
        rng = doc.Range(start, doc.Content.End)
    finder = rng.Find
    finder.ClearFormatting()
    finder.Text = text
    finder.Forward = True
    finder.Wrap = WD_FIND_STOP
    finder.MatchCase = True
    finder.MatchWholeWord = False
    finder.MatchWildcards = False
    if finder.Execute():
        return rng
    return None


def find_text(doc, text: str) -> bool:
    return find_range(doc, text) is not None


def ensure_caption_label(app, name: str) -> None:
    try:
        _ = app.CaptionLabels(name)
    except Exception:
        app.CaptionLabels.Add(name)


def convert_captions(doc, app) -> tuple[int, int]:
    """Ubah paragraf Caption 'Tabel N …' / 'Gambar N …' menjadi Caption + SEQ.

    Hanya paragraf bergaya Caption (atau sangat pendek) yang diubah, agar kalimat
    tubuh seperti 'Gambar 1 menampilkan…' tidak ikut tersedot sebagai caption.
    """
    ensure_caption_label(app, "Tabel")
    ensure_caption_label(app, "Gambar")
    n_t = n_g = 0
    jobs = []
    for i in range(1, doc.Paragraphs.Count + 1):
        para = doc.Paragraphs(i)
        text = para.Range.Text.replace("\r", "").replace("\x07", "").strip()
        m = re.match(r"^(Tabel|Gambar)\s+(\d+)\s+(.+)$", text)
        if not m:
            continue
        style = str(para.Style.NameLocal)
        title = m.group(3)
        # Tolak kalimat tubuh: judul caption biasanya pendek dan bukan diawali kata kerja naratif
        if len(title) > 90:
            continue
        if title.lower().startswith(("menampilkan", "merinci", "menunjukkan", "adalah", "pada")):
            continue
        if "Caption" not in style and len(title) > 70:
            continue
        jobs.append((i, m.group(1), title))

    for idx, label, title in reversed(jobs):
        para = doc.Paragraphs(idx)
        rng = para.Range
        # Biarkan tanda paragraf; kosongkan isi
        if rng.End > rng.Start:
            content = doc.Range(rng.Start, rng.End - 1)
            content.Text = ""
            ins = doc.Range(rng.Start, rng.Start)
        else:
            ins = rng
        ins.Text = f"{label} "
        ins.Collapse(WD_COLLAPSE_END)
        doc.Fields.Add(ins, WD_FIELD_EMPTY, f" SEQ {label} \\* ARABIC ", True)
        ins.Collapse(WD_COLLAPSE_END)
        # setelah field, selection/range bisa bergeser — ambil akhir paragraf
        para2 = doc.Paragraphs(idx)
        end_ins = doc.Range(para2.Range.End - 1, para2.Range.End - 1)
        end_ins.Text = f" {title}"
        try:
            para2.Style = "Caption"
        except Exception:
            pass
        _force_black_tnr(para2.Range.Font, size=12, bold=False)
        para2.Alignment = 1  # center seperti Lilik/template
        para2.Alignment = 1
        if label == "Tabel":
            n_t += 1
        else:
            n_g += 1
    return n_t, n_g


# Judul depan ukuran 12 pt (contoh Lilik); sisanya Heading 1 = 14 pt
_H1_SIZE_12 = {"RINGKASAN", "SUMMARY", "PRAKATA"}


def _force_black_tnr(font, *, size=None, bold=None):
    """Paksa Times New Roman hitam — hilangkan warna tema Word (biru Heading)."""
    font.Name = "Times New Roman"
    # Cukup Color=0; akses TextColor/ObjectThemeColor sering lambat/hang di COM
    try:
        font.Color = 0  # wdColorBlack
    except Exception:
        pass
    if size is not None:
        font.Size = size
    if bold is not None:
        font.Bold = bold


def configure_base_styles(doc) -> None:
    """Samakan gaya dasar ke template IPB: TNR hitam."""
    specs = {
        "Normal": (12, False),
        "Heading 1": (14, True),
        "Heading 2": (12, True),
        "Caption": (12, False),
        "Body Text": (12, False),
    }
    for name, (size, bold) in specs.items():
        try:
            st = doc.Styles(name)
            _force_black_tnr(st.Font, size=size, bold=bold)
            if name == "Heading 1":
                st.ParagraphFormat.Alignment = 1  # center
                st.ParagraphFormat.SpaceAfter = 12
            elif name == "Heading 2":
                st.ParagraphFormat.Alignment = 0
                st.ParagraphFormat.SpaceBefore = 10
                st.ParagraphFormat.SpaceAfter = 6
            elif name == "Caption":
                st.ParagraphFormat.Alignment = 1
                st.ParagraphFormat.SpaceBefore = 6
                st.ParagraphFormat.SpaceAfter = 10
        except Exception:
            pass


def style_headings(doc) -> int:
    """Pastikan judul bab/bagian Heading 1/2: TNR hitam, tanpa numbering, ukuran sesuai Lilik."""
    n = 0
    for i in range(1, doc.Paragraphs.Count + 1):
        para = doc.Paragraphs(i)
        if para.Range.Characters.Count > 180:
            continue
        style = str(para.Style.NameLocal)
        if not style.startswith("Heading"):
            continue
        try:
            para.Range.ListFormat.RemoveNumbers()
        except Exception:
            pass
        try:
            para.Format.PageBreakBefore = False
            para.Format.KeepWithNext = False
            para.Format.KeepTogether = False
        except Exception:
            pass
        text = para.Range.Text.replace("\r", "").replace("\x07", "").strip()
        if "1" in style:
            size = 12 if text in _H1_SIZE_12 else 14
            _force_black_tnr(para.Range.Font, size=size, bold=True)
            para.Alignment = 1
        else:
            _force_black_tnr(para.Range.Font, size=12, bold=True)
            para.Alignment = 0
        n += 1
    return n


def clear_heading_page_break_before(doc) -> None:
    """Heading 1 bawaan Word: PageBreakBefore / KeepWithNext sering buat halaman orphan."""
    for name in ("Heading 1", "Heading 2"):
        try:
            st = doc.Styles(name)
            st.ParagraphFormat.PageBreakBefore = False
            st.ParagraphFormat.KeepWithNext = False
            st.ParagraphFormat.KeepTogether = False
            _force_black_tnr(st.Font)
        except Exception:
            pass


def force_toc_tof_black(doc) -> None:
    """TOC/TOF Word sering biru hyperlink — paksa hitam lewat gaya (hindari toc.Range yang sering hang)."""
    for name in ("TOC 1", "TOC 2", "Table of Figures", "Bibliography", "Normal"):
        try:
            _force_black_tnr(doc.Styles(name).Font, size=12, bold=False)
        except Exception:
            pass


def add_sources(doc) -> int:
    try:
        doc.Bibliography.BibliographyStyle = "IPB Nama-Tahun"
    except Exception:
        doc.Bibliography.BibliographyStyle = "APA"
    # Bersihkan sumber lama bila ada
    while doc.Bibliography.Sources.Count > 0:
        doc.Bibliography.Sources(1).Delete()
    for src in SOURCES:
        doc.Bibliography.Sources.Add(source_xml(src))
    return doc.Bibliography.Sources.Count


def replace_all_plain(doc, text: str, replacement: str) -> int:
    count = 0
    pos = 0
    while True:
        rng = find_range(doc, text, start=pos)
        if rng is None:
            break
        rng.Text = replacement
        count += 1
        pos = rng.End
        if count > 50:
            raise RuntimeError(f"replace loop berlebih untuk: {text}")
    return count


def replace_narr_year(doc, full: str, tail_len: int, replacement: str) -> int:
    count = 0
    pos = 0
    while True:
        rng = find_range(doc, full, start=pos)
        if rng is None:
            break
        year_rng = doc.Range(rng.End - tail_len, rng.End)
        year_rng.Text = replacement
        count += 1
        pos = year_rng.End
        if count > 50:
            raise RuntimeError(f"narr replace loop berlebih untuk: {full}")
    return count


def install_citations(doc) -> int:
    marks = []
    total = 0
    for text, code in PAREN_CITATIONS:
        mark = "[[CITE:%s]]" % code.strip().replace(" ", "_")
        n = replace_all_plain(doc, text, mark)
        print(f"  paren {n}: {text}", flush=True)
        if n:
            marks.append((mark, code))
            total += n
    for text, tail_len, code in NARR_CITATIONS:
        mark = "[[YEAR:%s]]" % code.strip().replace(" ", "_")
        n = replace_narr_year(doc, text, tail_len, mark)
        print(f"  narr {n}: {text}", flush=True)
        if n:
            marks.append((mark, code))
            total += n
    for mark, code in marks:
        pos = 0
        while True:
            rng = find_range(doc, mark, start=pos)
            if rng is None:
                break
            rng.Text = ""
            field = doc.Fields.Add(rng, WD_FIELD_EMPTY, code, True)
            pos = field.Result.End
    return total


def force_page_before_heading(doc, heading: str) -> bool:
    """Page break via properti paragraf (hindari ^m setelah field TOC yang bikin halaman orphan)."""
    para = find_heading_para(doc, heading)
    if para is None:
        return False
    para.Format.PageBreakBefore = True
    para.Format.KeepWithNext = False
    para.Format.KeepTogether = False
    return True


def insert_toc_tof_bib(doc) -> None:
    # TOC
    rng = find_range(doc, "<<TOC>>")
    if rng is None:
        raise RuntimeError("<<TOC>> tidak ada")
    rng.Text = ""
    toc = doc.TablesOfContents.Add(
        Range=rng,
        UseHeadingStyles=True,
        UpperHeadingLevel=1,
        LowerHeadingLevel=2,
        UseFields=False,
        RightAlignPageNumbers=True,
        IncludePageNumbers=True,
        UseHyperlinks=True,
        HidePageNumbersInWeb=False,
        UseOutlineLevels=True,
    )
    toc.Update()
    print("TOC entries", toc.Range.Paragraphs.Count, flush=True)

    # TOF Tabel
    rng = find_range(doc, "<<TOF_TABEL>>")
    if rng is None:
        raise RuntimeError("<<TOF_TABEL>> tidak ada")
    rng.Text = ""
    tof_t = doc.TablesOfFigures.Add(
        Range=rng,
        Caption="Tabel",
        IncludeLabel=True,
        UseHeadingStyles=False,
        UpperHeadingLevel=1,
        LowerHeadingLevel=1,
        UseFields=True,
        TableID="",
        RightAlignPageNumbers=True,
        IncludePageNumbers=True,
        AddedStyles="",
        UseHyperlinks=True,
        HidePageNumbersInWeb=False,
    )
    tof_t.Update()
    print("TOF Tabel paras", tof_t.Range.Paragraphs.Count, flush=True)

    # TOF Gambar
    rng = find_range(doc, "<<TOF_GAMBAR>>")
    if rng is None:
        raise RuntimeError("<<TOF_GAMBAR>> tidak ada")
    rng.Text = ""
    tof_g = doc.TablesOfFigures.Add(
        Range=rng,
        Caption="Gambar",
        IncludeLabel=True,
        UseHeadingStyles=False,
        UpperHeadingLevel=1,
        LowerHeadingLevel=1,
        UseFields=True,
        TableID="",
        RightAlignPageNumbers=True,
        IncludePageNumbers=True,
        AddedStyles="",
        UseHyperlinks=True,
        HidePageNumbersInWeb=False,
    )
    tof_g.Update()
    print("TOF Gambar paras", tof_g.Range.Paragraphs.Count, flush=True)

    # Bibliography
    rng = find_range(doc, "<<BIBLIOGRAPHY>>")
    if rng is None:
        raise RuntimeError("<<BIBLIOGRAPHY>> tidak ada")
    rng.Text = ""
    bib = doc.Fields.Add(rng, WD_FIELD_EMPTY, " BIBLIOGRAPHY ", True)
    print("BIB field", bib.Code.Text.strip(), flush=True)

    for title in ("DAFTAR TABEL", "DAFTAR GAMBAR", "I PENDAHULUAN", "DAFTAR PUSTAKA"):
        ok = force_page_before_heading(doc, title)
        print(f"   page-before {title}: {ok}", flush=True)


def format_toc_styles(doc) -> None:
    for name in ("TOC 1", "TOC 2", "Table of Figures", "Bibliography"):
        try:
            st = doc.Styles(name)
            _force_black_tnr(st.Font, size=12, bold=False)
            # Rapikan agar seluruh TOC muat 1 halaman (hindari orphan dari ekor field)
            st.ParagraphFormat.SpaceBefore = 0
            st.ParagraphFormat.SpaceAfter = 0
            st.ParagraphFormat.LineSpacing = 12  # single ~12pt
            st.ParagraphFormat.LineSpacingRule = 0  # wdLineSpaceSingle
        except Exception:
            pass


def find_heading_para(doc, heading: str):
    """Cari paragraf Heading tepat (bukan entri TOC)."""
    for i in range(1, doc.Paragraphs.Count + 1):
        para = doc.Paragraphs(i)
        text = para.Range.Text.replace("\r", "").replace("\x07", "").strip()
        if text != heading:
            continue
        style = str(para.Style.NameLocal)
        if style.startswith("Heading"):
            return para
    return None


def collapse_empty_before_heading(doc, heading: str) -> int:
    """Hapus paragraf kosong tepat sebelum page-break yang mendahului judul Heading.

    Pola orphan: [akhir TOC][paragraf kosong][page break][Heading]
    Paragraf kosong terdorong ke halaman sendiri → halaman kosong.
    """
    target = find_heading_para(doc, heading)
    if target is None:
        return 0
    removed = 0
    para = target.Previous()
    # Lewati page-break; hapus kosong di belakangnya
    if para is not None and "\x0c" in para.Range.Text:
        para = para.Previous()
    while para is not None:
        raw = para.Range.Text
        text = raw.replace("\r", "").replace("\x07", "").replace("\x0c", "").strip()
        style = str(para.Style.NameLocal)
        if "\x0c" in raw:
            break
        if text or style.startswith("TOC") or style.startswith("Heading") or "Table of Figures" in style:
            break
        victim = para
        para = para.Previous()
        victim.Range.Delete()
        removed += 1
        if removed > 10:
            break
    return removed


def collapse_double_manual_breaks(doc) -> int:
    """Ganti dua manual page-break berurutan menjadi satu (^m^m → ^m)."""
    n = 0
    while True:
        rng = doc.Content
        finder = rng.Find
        finder.ClearFormatting()
        finder.Text = "^m^m"
        finder.Forward = True
        finder.Wrap = WD_FIND_STOP
        if not finder.Execute():
            break
        rng.Text = "\x0c"  # satu page break
        n += 1
        if n > 20:
            break
    return n


def update_all(doc) -> None:
    doc.Fields.Update()
    for i in range(1, doc.TablesOfContents.Count + 1):
        doc.TablesOfContents(i).Update()
    for i in range(1, doc.TablesOfFigures.Count + 1):
        doc.TablesOfFigures(i).Update()
    doc.Repaginate()
    # update lagi setelah repaginasi
    doc.Fields.Update()
    for i in range(1, doc.TablesOfContents.Count + 1):
        doc.TablesOfContents(i).Update()
    for i in range(1, doc.TablesOfFigures.Count + 1):
        doc.TablesOfFigures(i).Update()


def open_doc(word, path: Path, retries: int = 6):
    last = None
    for i in range(retries):
        try:
            return word.Documents.Open(str(path), False, False, False)
        except Exception as exc:
            last = exc
            print(f"open retry {i+1}: {exc}", flush=True)
            time.sleep(1.5)
    raise RuntimeError(f"Gagal membuka {path}: {last}")


def main() -> int:
    if not DOC.exists():
        raise SystemExit(f"Dokumen belum ada: {DOC}")

    WORK.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(DOC, WORK)
    print("open", WORK, flush=True)
    word = win32.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        doc = open_doc(word, WORK)
        print("opened pages≈", doc.ComputeStatistics(2), flush=True)
        clear_heading_page_break_before(doc)

        print("1) style headings…", flush=True)
        print("   headings", style_headings(doc), flush=True)

        print("1b) configure base styles (TNR hitam)…", flush=True)
        configure_base_styles(doc)

        print("2) convert captions…", flush=True)
        nt, ng = convert_captions(doc, word)
        print(f"   tabel={nt} gambar={ng}", flush=True)

        print("3) add bibliography sources…", flush=True)
        print("   sources", add_sources(doc), flush=True)
        print("   style", doc.Bibliography.BibliographyStyle, flush=True)

        print("4) install citation fields…", flush=True)
        print("   citations", install_citations(doc), flush=True)

        print("5) insert TOC / TOF / BIBLIOGRAPHY…", flush=True)
        insert_toc_tof_bib(doc)
        format_toc_styles(doc)
        # Jangan hapus paragraf di dalam field TOC (Cannot edit Range).
        # PageBreakBefore pada heading sudah mencegah orphan.
        print("6) update fields + paginate…", flush=True)
        update_all(doc)
        for title in ("DAFTAR TABEL", "DAFTAR GAMBAR", "I PENDAHULUAN", "DAFTAR PUSTAKA"):
            force_page_before_heading(doc, title)
        update_all(doc)
        # Rapikan ulang format setelah field (hindari iterasi seluruh paragraf — lambat/hang)
        print("7) force black fonts on headings/TOC/TOF…", flush=True)
        configure_base_styles(doc)
        for title in (
            "RINGKASAN", "SUMMARY", "PRAKATA",
            "DAFTAR ISI", "DAFTAR TABEL", "DAFTAR GAMBAR", "DAFTAR PUSTAKA",
            "I PENDAHULUAN", "II TINJAUAN PUSTAKA", "III METODOLOGI PENELITIAN",
        ):
            para = find_heading_para(doc, title)
            if para is None:
                continue
            size = 12 if title in _H1_SIZE_12 else 14
            _force_black_tnr(para.Range.Font, size=size, bold=True)
        # Subbab kunci (Heading 2)
        for title in (
            "1.1 Latar Belakang", "3.8 Timeline Penelitian", "3.9 Gambaran Alat",
        ):
            para = find_heading_para(doc, title)
            if para is not None:
                _force_black_tnr(para.Range.Font, size=12, bold=True)
        force_toc_tof_black(doc)
        format_toc_styles(doc)
        print("   black fonts applied", flush=True)

        # Sanity
        print("TOC count", doc.TablesOfContents.Count)
        print("TOF count", doc.TablesOfFigures.Count)
        n_cite = n_bib = n_pageref = n_hyper = 0
        for f in doc.Fields:
            code = f.Code.Text.upper()
            if "CITATION" in code:
                n_cite += 1
            if "BIBLIOGRAPHY" in code:
                n_bib += 1
            if "PAGEREF" in code:
                n_pageref += 1
            if "HYPERLINK" in code:
                n_hyper += 1
        print(f"fields cite={n_cite} bib={n_bib} pageref={n_pageref} hyperlink={n_hyper}")
        print("pages", doc.ComputeStatistics(2))

        leftover = []
        for marker in ("<<TOC>>", "<<TOF_TABEL>>", "<<TOF_GAMBAR>>", "<<BIBLIOGRAPHY>>"):
            if marker in doc.Content.Text:
                leftover.append(marker)
        if leftover:
            raise RuntimeError(f"Marker tersisa: {leftover}")

        doc.Save()
        doc.Close(True)
        shutil.copy2(WORK, DOC)
        print("OK", DOC, flush=True)
        return 0
    finally:
        try:
            word.Quit()
        except Exception:
            pass


if __name__ == "__main__":
    raise SystemExit(main())
