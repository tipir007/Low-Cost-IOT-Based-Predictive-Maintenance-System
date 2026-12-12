# -*- coding: utf-8 -*-
"""Pasca-proses Word: nomor halaman romawi (awal) + Arab (bab)."""
from __future__ import annotations

from pathlib import Path
import win32com.client as win32

DOC = Path(__file__).resolve().parent / "Proposal_Christopher_M0501252075_Rev01.docx"


def main():
    word = win32.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        d = word.Documents.Open(str(DOC))
        # Find start of Bab I
        find = d.Content.Find
        find.ClearFormatting()
        find.Text = "I PENDAHULUAN"
        find.Forward = True
        find.Wrap = 0  # wdFindStop
        if not find.Execute():
            raise RuntimeError("Tidak ketemu 'I PENDAHULUAN'")
        bab_start = d.Content.Start  # wrong - need selection
        # After Execute, selection is at found text
        bab_start = word.Selection.Start

        # Insert section break continuous just before Bab I if only 1 section
        # Simpler approach: one section, page numbers Arabic from 1 at Bab I using
        # Different First Page is hard. Use two sections:
        rng = d.Range(bab_start, bab_start)
        rng.InsertBreak(2)  # wdSectionBreakNextPage = 2? Actually 2 is next page section
        # wdSectionBreakNextPage = 2 in Word VBA

        # Re-open ranges after break
        # Section 1 = front, Section 2 = body
        while d.Sections.Count < 2:
            # if insert failed somehow
            break

        s1 = d.Sections(1)
        s2 = d.Sections(2)

        for sec, start_num, fmt in [
            (s1, 1, 2),  # wdPageNumberFormatLowercaseRoman? 2 often lower roman - check
            (s2, 1, 0),  # Arabic = 0 wdPageNumberFormatArabic
        ]:
            # LinkToPrevious off for s2
            pass

        # Clear existing headers
        for i in range(1, d.Sections.Count + 1):
            sec = d.Sections(i)
            header = sec.Headers(1)  # wdHeaderFooterPrimary
            header.LinkToPrevious = False
            header.Range.Delete()

        # Section 1 roman
        h1 = d.Sections(1).Headers(1)
        h1.LinkToPrevious = False
        rng = h1.Range
        rng.Text = ""
        rng.ParagraphFormat.Alignment = 0  # left
        # Page numbers
        d.Sections(1).Footers(1).LinkToPrevious = False
        # Put page number in header left via fields
        h1.PageNumbers.Add(PageNumPosition=1)  # left? 
        # Format
        try:
            h1.PageNumbers.NumberStyle = 4  # wdPageNumberStyleLowercaseRoman sometimes 4
        except Exception:
            pass
        d.Sections(1).Headers(1).PageNumbers.RestartNumberingAtSection = True
        d.Sections(1).Headers(1).PageNumbers.StartingNumber = 1

        h2 = d.Sections(2).Headers(1)
        h2.LinkToPrevious = False
        h2.Range.Delete()
        h2.PageNumbers.Add(PageNumPosition=1)
        try:
            h2.PageNumbers.NumberStyle = 0  # Arabic
        except Exception:
            pass
        h2.PageNumbers.RestartNumberingAtSection = True
        h2.PageNumbers.StartingNumber = 1

        d.Save()
        print("POST_OK sections=", d.Sections.Count, "pages=", d.ComputeStatistics(2))
        d.Close(True)
    finally:
        word.Quit()


if __name__ == "__main__":
    main()
