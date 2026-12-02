# -*- coding: utf-8 -*-
"""Build Kurtosis equation programmatically via Word OMath Functions API."""
import os
import time
import win32com.client
from PIL import Image
import numpy as np

ASET = r"d:\training\Android studio\Project\site\thesis\Proposal Thesis\aset_presentasi"
WHITE = 255 + (255 << 8) + (255 << 16)

wdOMathFunctionFrac = 3
wdOMathFunctionNary = 18
wdOMathFunctionSup = 22
wdOMathFunctionSubSup = 24
wdOMathFunctionDelim = 7


def crop_nonwhite(path, pad=20):
    im = Image.open(path).convert("RGBA")
    arr = np.array(im)
    mask = np.any(arr[:, :, :3] < 248, axis=2)
    rows = np.where(mask.any(1))[0]
    cols = np.where(mask.any(0))[0]
    r0, r1 = max(0, rows[0] - pad), min(arr.shape[0], rows[-1] + 1 + pad)
    c0, c1 = max(0, cols[0] - pad), min(arr.shape[1], cols[-1] + 1 + pad)
    cropped = im.crop((c0, r0, c1, r1))
    out = Image.new("RGB", cropped.size, (255, 255, 255))
    out.paste(cropped, mask=cropped.split()[3])
    out.save(path)
    print("cropped", out.size)


def main():
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = True  # needed for some OMath ops
    word.DisplayAlerts = 0
    app = win32com.client.Dispatch("PowerPoint.Application")
    app.Visible = -1

    doc = word.Documents.Add()
    # Insert placeholder and convert
    # Strategy: write K= then use Functions.Add for fraction
    sel = word.Selection
    sel.EndKey(6)  # story
    # Clear
    doc.Content.Delete()

    # Insert equation via InsertEquation command if available
    try:
        word.Selection.OMaths.Add(word.Selection.Range)
    except Exception as e:
        print("add fail", e)
        word.Selection.InsertAfter(" ")
        word.Selection.OMaths.Add(word.Selection.Range)

    om = doc.OMaths(1)
    # Clear and set K=
    om.Range.Text = "K="

    # Collapse to end of omath to add fraction
    r = om.Range.Duplicate
    r.Collapse(0)  # wdCollapseEnd

    try:
        fn = om.Functions.Add(r, wdOMathFunctionFrac)
        print("frac added", fn.Type)
        frac = fn.Frac
        # Numerator text with sum — then BuildUp the num range
        frac.Num.Range.Text = "(1/N)\u2211_(i=1)^N (x_i-x\u0305)^4"
        frac.Den.Range.Text = "\u03c3^4"
        print("num", repr(frac.Num.Range.Text[:60]))
        print("den", repr(frac.Den.Range.Text[:40]))
        # BuildUp whole
        om.BuildUp()
        # BuildUp all omaths in doc
        for i in range(1, doc.OMaths.Count + 1):
            try:
                doc.OMaths(i).BuildUp()
            except Exception as e:
                print("bu", i, e)
        print("result", repr(doc.OMaths(1).Range.Text.replace(chr(13), "|")[:140]))
    except Exception as e:
        print("Functions.Add failed", e)
        # Fallback: full string known to partially work + force den
        om.Range.Text = "K=((1/N)\u2211_(i=1)^N (x_i-x\u0305)^4)/\u03c3^4"
        om.BuildUp()
        print("fallback", repr(om.Range.Text.replace(chr(13), "|")[:140]))

    # Select and copy
    doc.OMaths(1).Range.Select()
    word.Selection.Font.Name = "Cambria Math"
    word.Selection.Font.Size = 88
    word.Selection.CopyAsPicture()
    time.sleep(0.5)

    tmp = app.Presentations.Add()
    tmp.PageSetup.SlideWidth = 960
    tmp.PageSetup.SlideHeight = 540
    while tmp.Slides.Count > 0:
        tmp.Slides(1).Delete()
    s = tmp.Slides.Add(1, 12)
    for i in range(s.Shapes.Count, 0, -1):
        try:
            if s.Shapes(i).Type == 14:
                s.Shapes(i).Delete()
        except Exception:
            pass
    bg = s.Shapes.AddShape(1, 0, 0, 960, 540)
    bg.Fill.Solid()
    bg.Fill.ForeColor.RGB = WHITE
    bg.Line.Visible = 0
    s.Shapes.Paste()
    pic = s.Shapes(s.Shapes.Count)
    pic.LockAspectRatio = -1
    if pic.Width > 900:
        pic.Width = 900
    pic.Left = (960 - pic.Width) / 2
    pic.Top = (540 - pic.Height) / 2
    out = os.path.join(ASET, "png_eq_kurt_only.png")
    s.Export(out, "PNG", 2200, 1200)
    crop_nonwhite(out)

    doc.Close(False)
    try:
        tmp.Saved = True
        tmp.Close()
    except Exception:
        pass
    try:
        word.Quit()
    except Exception:
        pass
    print("wrote", out)


if __name__ == "__main__":
    main()
