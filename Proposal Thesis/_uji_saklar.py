# -*- coding: utf-8 -*-
"""See which citation field switches Word's IPB style understands."""
import uuid
import win32com.client

NS = "http://schemas.openxmlformats.org/officeDocument/2006/bibliography"

def source(tag, last, first, year):
    return (
        '<b:Source xmlns:b="%s"><b:Tag>%s</b:Tag><b:SourceType>Book</b:SourceType>'
        "<b:Guid>{%s}</b:Guid><b:LCID>1033</b:LCID><b:Author><b:Author><b:NameList>"
        "<b:Person><b:Last>%s</b:Last><b:First>%s</b:First></b:Person></b:NameList></b:Author></b:Author>"
        "<b:Title>Judul</b:Title><b:Year>%s</b:Year><b:City>Kota</b:City><b:Publisher>Penerbit</b:Publisher>"
        "</b:Source>"
    ) % (NS, tag, str(uuid.uuid4()).upper(), last, first, year)

word = win32com.client.DispatchEx("Word.Application")
word.Visible = False
word.DisplayAlerts = 0
doc = word.Documents.Add()
try:
    doc.Bibliography.Sources.Add(source("Chen2016", "Chen", "T", "2016"))
    # second author on the same source is not needed for the switch test
    doc.Bibliography.Sources.Add(source("Barnwal2022", "Barnwal", "A", "2022"))
    doc.Bibliography.BibliographyStyle = "IPB Nama-Tahun"
    codes = [
        " CITATION Chen2016 \\l 1033 ",
        " CITATION Chen2016 \\l 1033 \\n ",
        " CITATION Chen2016 \\l 1033 \\m Barnwal2022 ",
    ]
    for code in codes:
        field = doc.Fields.Add(word.Selection.Range, -1, code, False)
        field.Update()
        print(repr(code), "=>", repr(field.Result.Text))
        word.Selection.TypeParagraph()
finally:
    doc.Close(False)
    word.Quit()
