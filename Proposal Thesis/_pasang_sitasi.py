# -*- coding: utf-8 -*-
"""Replace plain citations with Word citation fields and the daftar pustaka with a bibliography field."""
import shutil
import uuid
import win32com.client
from lxml import etree
from importlib.machinery import SourceFileLoader

uji = SourceFileLoader(
    "uji_sumber",
    r"d:\training\Android studio\Project\site\thesis\Proposal Thesis\_uji_sumber.py",
).load_module()

DOCX = r"d:\training\Android studio\Project\site\thesis\Proposal Thesis\Proposal_Christopher_M0501252075.docx"
BAK = r"d:\training\Android studio\Project\site\thesis\Proposal Thesis\_sebelum_sitasi.docx"
NS = "http://schemas.openxmlformats.org/officeDocument/2006/bibliography"

PAREN = [
    ("(Chen dan Guestrin 2016; Barnwal et al. 2022)", " CITATION Chen2016 \\l 1033 \\m Barnwal2022 ", 1),
    ("(Hochreiter dan Schmidhuber 1997)", " CITATION Hochreiter1997 \\l 1033 ", 1),
    ("(Kaplan dan Meier 1958)", " CITATION Kaplan1958 \\l 1033 ", 1),
    ("(Thomson dan Fenger 2001)", " CITATION Thomson2001 \\l 1033 ", 1),
    ("(Randall dan Antoni 2011)", " CITATION Randall2011 \\l 1033 ", 1),
    ("(Chen dan Guestrin 2016)", " CITATION Chen2016 \\l 1033 ", 2),
    ("(Barnwal et al. 2022)", " CITATION Barnwal2022 \\l 1033 ", 1),
    ("(Jardine et al. 2006)", " CITATION Jardine2006 \\l 1033 ", 1),
    ("(Saxena et al. 2008)", " CITATION Saxena2008 \\l 1033 ", 3),
    ("(Nectoux et al. 2012)", " CITATION Nectoux2012 \\l 1033 ", 2),
    ("(Nakajima 1988)", " CITATION Nakajima1988 \\l 1033 ", 1),
    ("(Mobley 2002)", " CITATION Mobley2002 \\l 1033 ", 2),
    ("(Lei et al. 2018)", " CITATION Lei2018 \\l 1033 ", 1),
    ("(Zhou 2018)", " CITATION Zhou2018 \\l 1033 ", 1),
    ("(Si et al. 2011)", " CITATION Si2011 \\l 1033 ", 1),
    ("(Weibull 1951)", " CITATION Weibull1951 \\l 1033 ", 1),
    ("(Cox 1972)", " CITATION Cox1972 \\l 1033 ", 1),
    ("(Breiman 2001)", " CITATION Breiman2001 \\l 1033 ", 1),
    ("(Babu et al. 2016)", " CITATION Babu2016 \\l 1033 ", 1),
]
NARR = [
    ("Nakajima (1988)", " CITATION Nakajima1988 \\l 1033 \\n ", 1),
    ("Jardine et al. (2006)", " CITATION Jardine2006 \\l 1033 \\n ", 1),
    ("Lei et al. (2018)", " CITATION Lei2018 \\l 1033 \\n ", 2),
    ("Zheng et al. (2017)", " CITATION Zheng2017 \\l 1033 \\n ", 2),
    ("Barnwal et al. (2022)", " CITATION Barnwal2022 \\l 1033 \\n ", 1),
    ("Babu et al. (2016)", " CITATION Babu2016 \\l 1033 \\n ", 1),
    ("Saxena et al. (2008)", " CITATION Saxena2008 \\l 1033 \\n ", 1),
    ("Nectoux et al. (2012)", " CITATION Nectoux2012 \\l 1033 \\n ", 1),
    ("Zhou (2018)", " CITATION Zhou2018 \\l 1033 \\n ", 2),
]


def q(tag):
    return "{%s}%s" % (NS, tag)


def add_text(parent, tag, value):
    if value:
        etree.SubElement(parent, q(tag)).text = value


def source_xml(src):
    tag = src["authors"][0][0] + src["year"]
    node = etree.Element(q("Source"), nsmap={"b": NS})
    add_text(node, "Tag", tag)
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
        add_text(node, "JournalName", src["journal"])
        add_text(node, "Volume", src["volume"])
        add_text(node, "Issue", src["issue"])
        add_text(node, "Pages", src["pages"])
    elif src["kind"] == "ConferenceProceedings":
        add_text(node, "ConferenceName", src["conference"])
        add_text(node, "Comments", src["comments"])
        add_text(node, "City", src["city"])
        add_text(node, "Publisher", src["publisher"])
        add_text(node, "Pages", src["pages"])
    else:
        add_text(node, "Edition", src["edition"])
        add_text(node, "City", src["city"])
        add_text(node, "Publisher", src["publisher"])
    add_text(node, "StandardNumber", src["doi"])
    return tag, etree.tostring(node, encoding=str)


def find_once(container, text):
    finder = container.Find
    finder.ClearFormatting()
    finder.Text = text
    finder.Forward = True
    finder.Wrap = 0
    finder.MatchCase = True
    finder.MatchWholeWord = False
    finder.MatchWildcards = False
    return finder.Execute()


def replace_all(doc, text, replacement):
    count = 0
    rng = doc.Content
    while find_once(rng, text):
        rng.Text = replacement
        count += 1
        rng.Collapse(0)
        rng.End = doc.Content.End
    return count


def replace_tail(doc, full, tail_len, replacement):
    count = 0
    rng = doc.Content
    while find_once(rng, full):
        rng.Start = rng.End - tail_len
        rng.Text = replacement
        count += 1
        rng.Collapse(0)
        rng.End = doc.Content.End
    return count


def placeholder_for(code):
    tags = []
    parts = code.split()
    for i, part in enumerate(parts):
        if part == "CITATION" and i + 1 < len(parts):
            tags.append(parts[i + 1])
        elif part == "\\m" and i + 1 < len(parts):
            tags.append(parts[i + 1])
    kind = "YEAR" if "\\n" in code else "CITE"
    return "[[%s:%s]]" % (kind, "+".join(tags))


def main():
    originals = uji.bibliography_lines()
    sources = [uji.parse(line) for line in originals]
    shutil.copyfile(DOCX, BAK)
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    doc = word.Documents.Open(DOCX, False, False, False)
    try:
        doc.Bibliography.BibliographyStyle = "IPB Nama-Tahun"
        for src in sources:
            tag, xml = source_xml(src)
            doc.Bibliography.Sources.Add(xml)
            print("source", tag)
        print("source-count", doc.Bibliography.Sources.Count)

        for text, code, expected in PAREN:
            mark = placeholder_for(code)
            found = replace_all(doc, text, mark)
            print("paren", found, text)
            if found != expected:
                raise SystemExit("jumlah sitasi tidak sesuai: %s" % text)
        for text, code, expected in NARR:
            mark = placeholder_for(code)
            found = replace_tail(doc, text, 6, mark)
            print("narr", found, text)
            if found != expected:
                raise SystemExit("jumlah sitasi naratif tidak sesuai: %s" % text)

        jobs = [(placeholder_for(code), code) for _, code, _ in PAREN + NARR]
        for mark, code in jobs:
            rng = doc.Content
            while find_once(rng, mark):
                rng.Text = ""
                doc.Fields.Add(rng, -1, code, False)
                rng.Collapse(0)
                rng.End = doc.Content.End

        heading = None
        for para in doc.Paragraphs:
            text = para.Range.Text.replace("\r", "").replace("\x07", "").strip()
            style = str(para.Style.NameLocal)
            if text == "DAFTAR PUSTAKA" and "TOC" not in style:
                heading = para
        if heading is None:
            raise SystemExit("judul daftar pustaka tidak ketemu")
        nxt = heading.Next()
        removed = 0
        while nxt is not None and str(nxt.Style.NameLocal) == "Daftar Pustaka":
            victim = nxt
            nxt = nxt.Next()
            victim.Range.Delete()
            removed += 1
        print("removed-entries", removed)
        heading.Range.InsertParagraphAfter()
        new_para = heading.Next()
        new_para.Style = "Bibliography"
        doc.Fields.Add(new_para.Range, -1, " BIBLIOGRAPHY ", False)

        daftar = doc.Styles("Daftar Pustaka")
        bib = doc.Styles("Bibliography")
        bib.Font.Name = "Times New Roman"
        bib.Font.Size = daftar.Font.Size or 12
        bib.ParagraphFormat.LeftIndent = daftar.ParagraphFormat.LeftIndent
        bib.ParagraphFormat.FirstLineIndent = daftar.ParagraphFormat.FirstLineIndent
        bib.ParagraphFormat.SpaceBefore = daftar.ParagraphFormat.SpaceBefore
        bib.ParagraphFormat.SpaceAfter = daftar.ParagraphFormat.SpaceAfter
        bib.ParagraphFormat.LineSpacingRule = daftar.ParagraphFormat.LineSpacingRule
        bib.ParagraphFormat.LineSpacing = daftar.ParagraphFormat.LineSpacing

        doc.Fields.Update()
        for toc in doc.TablesOfContents:
            toc.Update()
        doc.Repaginate()

        for field in doc.Fields:
            code = field.Code.Text
            if "CITATION" not in code:
                continue
            result = field.Result.Text
            if result.startswith(" "):
                before = doc.Range(field.Result.Start - 1, field.Result.Start)
                if before.Text == " ":
                    before.Delete()

        leftover = doc.Content.Text
        if "[[CITE:" in leftover or "[[YEAR:" in leftover:
            raise SystemExit("masih ada penanda sitasi yang belum menjadi bidang")
        doc.Save()
        print("saved", doc.ComputeStatistics(2))
        doc.Close(False)
    finally:
        if word.Documents.Count:
            word.ActiveDocument.Close(False)
        word.Quit()


if __name__ == "__main__":
    main()
