# -*- coding: utf-8 -*-
import win32com.client

DOCX = r"d:\training\Android studio\Project\site\thesis\Proposal Thesis\Proposal_Christopher_M0501252075.docx"
PDF = r"d:\training\Android studio\Project\site\thesis\Proposal Thesis\_cek_pustaka.pdf"

word = win32com.client.DispatchEx("Word.Application")
word.Visible = False
word.DisplayAlerts = 0
doc = word.Documents.Open(DOCX, False, False, False)
try:
    doc.Fields.Update()
    for toc in doc.TablesOfContents:
        toc.Update()
    text = doc.Content.Text
    print("double", text.count("  ("))
    print("pages", doc.ComputeStatistics(2))
    print("style", doc.Bibliography.BibliographyStyle)
    print("sources", doc.Bibliography.Sources.Count)
    bad = 0
    cite = 0
    for field in doc.Fields:
        code = field.Code.Text
        if "CITATION" not in code:
            continue
        cite += 1
        shown = " ".join(field.Result.Text.split())
        if not (shown.startswith("(") and shown.endswith(")")):
            bad += 1
            print("BAD", shown, code)
    print("citations", cite, "bad", bad)
    doc.Save()
    doc.ExportAsFixedFormat(PDF, 17)
    print("exported")
finally:
    doc.Close(False)
    word.Quit()
