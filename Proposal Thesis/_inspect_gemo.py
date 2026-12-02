# -*- coding: utf-8 -*-
import win32com.client
import os

BASE = r"d:\training\Android studio\Project\site\thesis\Proposal Thesis"
PPTX = os.path.join(BASE, "Presentasi_Proposal_Christopher.pptx")
ppt = win32com.client.DispatchEx("PowerPoint.Application")
ppt.Visible = 1
pres = ppt.Presentations.Open(PPTX, WithWindow=True)


def walk(sh, acc):
    try:
        if sh.Type == 6:
            for i in range(1, sh.GroupItems.Count + 1):
                walk(sh.GroupItems(i), acc)
            return
    except Exception:
        pass
    try:
        txt = sh.TextFrame.TextRange.Text.replace("\r", " / ").strip()
    except Exception:
        txt = None
    acc.append(
        (
            sh.Type,
            round(sh.Left),
            round(sh.Top),
            round(sh.Width),
            round(sh.Height),
            txt,
            sh.Name,
        )
    )


for idx in [1, 2, 3, 8, 11, 9, 5, 7, 12, 10, 13, 14]:
    s = pres.Slides(idx)
    acc = []
    for i in range(1, s.Shapes.Count + 1):
        walk(s.Shapes(i), acc)
    print("==== SLIDE", idx, "shapes", s.Shapes.Count)
    for typ, left, top, width, height, txt, name in acc:
        if typ in (13, 14) or (txt is not None and txt != ""):
            shown = (txt or "")[:70]
            print(
                "  typ%s L%s T%s W%s H%s | %s | %s"
                % (typ, left, top, width, height, name, shown)
            )

pres.Close()
ppt.Quit()
