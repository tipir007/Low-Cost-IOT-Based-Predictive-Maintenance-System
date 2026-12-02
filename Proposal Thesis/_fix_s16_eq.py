# -*- coding: utf-8 -*-
"""Enlarge slide-16 equations + variable legends; build Kurtosis via OMath API."""
import os
import time
import shutil
import win32com.client
from PIL import Image
import numpy as np

BASE = r"d:\training\Android studio\Project\site\thesis\Proposal Thesis"
ASET = os.path.join(BASE, "aset_presentasi")
PREVIEW = os.path.join(ASET, "_preview_rev02")
PPTX = os.path.join(BASE, "presentasi_Proposal_ChristopherRev02.pptx")
PPT = os.path.join(BASE, "presentasi_Proposal_ChristopherRev02.ppt")
ALT = os.path.join(BASE, "_rev02_save.pptx")

WHITE = 255 + (255 << 8) + (255 << 16)
TEAL = 0 + (150 << 8) + (148 << 16)
NAVY = 11 + (31 << 8) + (51 << 16)
INK = 26 + (35 << 8) + (50 << 16)

# Word OMath function constants
wdOMathFunctionFrac = 3
wdOMathFunctionNary = 18
wdOMathFunctionSup = 22  # superscript  (sSup)
wdOMathFunctionSub = 23  # subscript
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
    print("cropped", os.path.basename(path), out.size)


def paste_to_png(word, tmp, fname, fontsize=88):
    word.Selection.Font.Name = "Cambria Math"
    word.Selection.Font.Size = fontsize
    word.Selection.CopyAsPicture()
    time.sleep(0.4)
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
    out = os.path.join(ASET, fname)
    s.Export(out, "PNG", 2200, 1200)
    crop_nonwhite(out)
    return out


def render_rms(word, tmp):
    doc = word.Documents.Add()
    end = doc.Content
    end.Collapse(1)
    end.InsertAfter("RMS=√((1/N)∑_(i=1)^N x_i^2)")
    rng = doc.Range(0, doc.Characters.Count - 1)
    doc.OMaths.Add(rng)
    doc.OMaths(1).BuildUp()
    print("RMS", repr(doc.OMaths(1).Range.Text.replace(chr(13), "|")[:80]))
    doc.OMaths(1).Range.Select()
    paste_to_png(word, tmp, "png_eq_rms_only.png", 96)
    doc.Close(False)


def render_kurtosis(word, tmp):
    """K = [ (1/N) Σ (x_i - x̄)^4 ] / σ^4  built with OMath Functions."""
    doc = word.Documents.Add()
    # Start with K=
    rng = doc.Range(0, 0)
    rng.Text = "K="
    omath = doc.OMaths.Add(doc.Range(0, doc.Characters.Count - 1)).OMaths(1)

    # Move to end after K= and insert fraction
    # Simpler: put full linear then BuildUp with proven form that keeps σ^4:
    # Use: K = (1/Nσ^4) * sum — write σ as s and replace, OR use Unicode σ^④
    doc.Close(False)

    # Approach: UnicodeMath with N*σ^4 in denom using * and paren
    forms = [
        "K=((1/N)*∑_(i=1)^N (x_i-x̄)^4)/σ^4",
        "K=(∑_(i=1)^N (x_i-x̄)^4)/(N*σ^4)",
        "K=(∑_(i=1)^N (x_i-x̄)^4)/(N σ^4)",
    ]
    chosen = None
    for form in forms:
        doc = word.Documents.Add()
        end = doc.Content
        end.Collapse(1)
        end.InsertAfter(form)
        rng = doc.Range(0, doc.Characters.Count - 1)
        doc.OMaths.Add(rng)
        doc.OMaths(1).BuildUp()
        sample = doc.OMaths(1).Range.Text
        s = sample.replace(chr(13), "|")
        n4 = s.count("4")
        print("try", form)
        print(" ->", repr(s[:100]), "n4=", n4)
        # Prefer form with two 4's visible in linear dump
        if n4 >= 2:
            chosen = (doc, form)
            break
        doc.Close(False)

    if chosen is None:
        # Programmatic fraction build
        doc = word.Documents.Add()
        rng = doc.Content
        rng.Text = ""
        o = doc.OMaths.Add(doc.Range(0, 0))
        om = doc.OMaths(1)
        # Type K= then add fraction function at end
        om.Range.Text = "K="
        # Insert fraction after =
        # Get range just after =
        r = om.Range
        r.Collapse(0)  # end
        frac_fn = om.Functions.Add(r, wdOMathFunctionFrac)
        frac = frac_fn.Frac
        # Numerator: (1/N) sum ...
        frac.Num.Range.Text = "(1/N)∑_(i=1)^N (x_i-x̄)^4"
        # Denominator: σ^4
        frac.Den.Range.Text = "σ^4"
        try:
            om.BuildUp()
        except Exception as e:
            print("prog BuildUp", e)
        # Also BuildUp nested pieces
        for i in range(1, doc.OMaths.Count + 1):
            try:
                doc.OMaths(i).BuildUp()
            except Exception:
                pass
        print("prog", repr(doc.OMaths(1).Range.Text.replace(chr(13), "|")[:120]))
        chosen = (doc, "programmatic")

    doc = chosen[0]
    doc.OMaths(1).Range.Select()
    paste_to_png(word, tmp, "png_eq_kurt_only.png", 88)
    doc.Close(False)


def patch_slide(app):
    for i in range(app.Presentations.Count, 0, -1):
        if "Rev02" in app.Presentations(i).Name:
            try:
                app.Presentations(i).Close()
            except Exception:
                pass
    time.sleep(0.3)
    pres = app.Presentations.Open(PPTX, WithWindow=True)
    s = pres.Slides(16)

    for j in range(s.Shapes.Count, 0, -1):
        sh = s.Shapes(j)
        try:
            t = sh.TextFrame.TextRange.Text
        except Exception:
            t = ""
        if sh.Top > 210 and sh.Top < 515:
            if "Fitur X di atas" in t:
                continue
            sh.Delete()

    def frame(left):
        box = s.Shapes.AddShape(1, left, 218, 455, 262)
        box.Fill.Solid()
        box.Fill.ForeColor.RGB = WHITE
        box.Line.ForeColor.RGB = TEAL
        box.Line.Weight = 1.75

    frame(18)
    frame(487)

    def title(left, text):
        tb = s.Shapes.AddTextbox(1, left + 10, 222, 435, 24)
        tr = tb.TextFrame.TextRange
        tr.Text = text
        tr.Font.Name = "Calibri"
        tr.Font.Size = 14
        tr.Font.Bold = -1
        tr.Font.Color.RGB = NAVY
        tb.Line.Visible = 0
        tb.Fill.Visible = 0

    title(18, "Persamaan (1) Root Mean Square")
    title(487, "Persamaan (2) Kurtosis")

    for path, left in (
        (os.path.join(ASET, "png_eq_rms_only.png"), 18),
        (os.path.join(ASET, "png_eq_kurt_only.png"), 487),
    ):
        im = Image.open(path)
        w, h = im.size
        max_w, max_h = 435.0, 160.0
        scale = min(max_w / w, max_h / h)
        nw, nh = w * scale, h * scale
        # Prefer readable size: if height < 100, scale up to max_h
        if nh < 100:
            scale = max_h / h
            nw, nh = min(max_w, w * scale), max_h
            if nw > max_w:
                scale = max_w / w
                nw, nh = max_w, h * scale
        x = left + 10 + (435 - nw) / 2
        y = 250 + (160 - nh) / 2
        s.Shapes.AddPicture(path, 0, -1, x, y, nw, nh)
        print("placed", os.path.basename(path), round(nw), round(nh), "src", im.size)

    leg_l = (
        "Keterangan variabel:\r"
        "•  xi  = sampel sinyal getaran\r"
        "•  N   = panjang jendela\r"
        "•  RMS = akar kuadrat rata-rata"
    )
    leg_r = (
        "Keterangan variabel:\r"
        "•  K   = kurtosis;   xi = sampel\r"
        "•  x̄  = rata-rata;  σ = simpangan baku\r"
        "•  N   = panjang jendela"
    )

    def legend(left, text):
        tb = s.Shapes.AddTextbox(1, left + 10, 415, 435, 62)
        tb.TextFrame.WordWrap = -1
        tr = tb.TextFrame.TextRange
        tr.Text = text
        tr.Font.Name = "Calibri"
        tr.Font.Size = 13
        tr.Font.Color.RGB = INK
        try:
            tr.Characters(1, 21).Font.Bold = -1
        except Exception:
            pass
        tb.Line.Visible = 0
        tb.Fill.Visible = 0

    legend(18, leg_l)
    legend(487, leg_r)

    for j in range(1, s.Shapes.Count + 1):
        sh = s.Shapes(j)
        try:
            if "Fitur X di atas" in sh.TextFrame.TextRange.Text:
                sh.Top = 488
                sh.TextFrame.TextRange.Font.Size = 12
        except Exception:
            pass

    if os.path.exists(ALT):
        try:
            os.remove(ALT)
        except Exception:
            pass
    pres.SaveAs(ALT, 24)
    pres.Close()
    time.sleep(0.4)
    shutil.copy2(ALT, PPTX)

    pres = app.Presentations.Open(PPTX, WithWindow=True)
    try:
        for i in range(app.Presentations.Count, 0, -1):
            if app.Presentations(i).Name.endswith(".ppt") and "Rev02" in app.Presentations(i).Name:
                app.Presentations(i).Close()
        if os.path.exists(PPT):
            try:
                os.remove(PPT)
            except Exception:
                pass
        pres.SaveAs(PPT, 1)
    except Exception as e:
        print("ppt", e)

    os.makedirs(PREVIEW, exist_ok=True)
    pres.Slides(16).Export(os.path.join(PREVIEW, "s16.png"), "PNG", 1600, 900)
    print("DONE")


def main():
    app = win32com.client.Dispatch("PowerPoint.Application")
    app.Visible = -1
    for i in range(app.Presentations.Count, 0, -1):
        n = app.Presentations(i).Name
        if n.startswith("Presentation") or "Untitled" in n:
            try:
                app.Presentations(i).Close()
            except Exception:
                pass

    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0

    tmp = app.Presentations.Add()
    tmp.PageSetup.SlideWidth = 960
    tmp.PageSetup.SlideHeight = 540

    render_rms(word, tmp)
    render_kurtosis(word, tmp)

    try:
        tmp.Saved = True
        tmp.Close()
    except Exception:
        pass
    try:
        word.Quit()
    except Exception:
        pass

    patch_slide(app)


if __name__ == "__main__":
    main()
