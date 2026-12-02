# -*- coding: utf-8 -*-
"""Prove Word can format one IPB source before the proposal is changed."""
import os
import uuid
import win32com.client

NS = "http://schemas.openxmlformats.org/officeDocument/2006/bibliography"
OUT = r"d:\training\Android studio\Project\site\thesis\Proposal Thesis\_uji_word.docx"

source = """<b:Source xmlns:b="%s"><b:Tag>Breiman2001</b:Tag><b:SourceType>JournalArticle</b:SourceType><b:Guid>{%s}</b:Guid><b:LCID>1033</b:LCID><b:Author><b:Author><b:NameList><b:Person><b:Last>Breiman</b:Last><b:First>L</b:First></b:Person></b:NameList></b:Author></b:Author><b:Title>Random forests</b:Title><b:Year>2001</b:Year><b:JournalName>Machine Learning</b:JournalName><b:Volume>45</b:Volume><b:Issue>1</b:Issue><b:Pages>5–32</b:Pages><b:StandardNumber>10.1023/A:1010933404324</b:StandardNumber></b:Source>""" % (
    NS,
    str(uuid.uuid4()).upper(),
)

word = win32com.client.DispatchEx("Word.Application")
word.Visible = False
word.DisplayAlerts = 0
doc = word.Documents.Add()
try:
    print("style-before", doc.Bibliography.BibliographyStyle)
    doc.Bibliography.Sources.Add(source)
    print("sources", doc.Bibliography.Sources.Count)
    try:
        doc.Bibliography.BibliographyStyle = "IPB Nama-Tahun"
        print("style-after", doc.Bibliography.BibliographyStyle)
    except Exception as exc:
        print("STYLE FAIL", exc)
    sel = word.Selection
    sel.TypeText("Kalimat ")
    cite = doc.Fields.Add(sel.Range, -1, " CITATION Breiman2001 \\l 1033 ", False)
    print("cite-code", cite.Code.Text)
    print("cite-result", cite.Result.Text)
    sel.TypeParagraph()
    sel.TypeText("DAFTAR")
    sel.TypeParagraph()
    bib = doc.Fields.Add(sel.Range, -1, " BIBLIOGRAPHY ", False)
    print("bib-code", bib.Code.Text)
    doc.Fields.Update()
    print("cite-result-2", cite.Result.Text)
    print("bib-result", bib.Result.Text)
    print("---TEXT---")
    print(doc.Content.Text)
    if os.path.exists(OUT):
        os.remove(OUT)
    doc.SaveAs(OUT)
finally:
    doc.Close(False)
    word.Quit()
