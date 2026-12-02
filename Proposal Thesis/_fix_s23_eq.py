# -*- coding: utf-8 -*-
"""Slide 23: enlarge RMSE & PHM-score equations to match slide-16 style."""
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
    time.sleep(0.45)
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


def render_umath(word, tmp, fname, umath, fontsize=88):
    doc = word.Documents.Add()
    end = doc.Content
    end.Collapse(1)
    end.InsertAfter(umath)
    rng = doc.Range(0, doc.Characters.Count - 1)
    doc.OMaths.Add(rng)
    try:
        doc.OMaths(1).BuildUp()
    except Exception as e:
        print(fname, "BuildUp", e)
    sample = doc.OMaths(1).Range.Text.replace(chr(13), "|")
    print(fname, repr(sample[:100]))
    doc.OMaths(1).Range.Select()
    paste_to_png(word, tmp, fname, fontsize)
    doc.Close(False)


def render_equations(app):
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    tmp = app.Presentations.Add()
    tmp.PageSetup.SlideWidth = 960
    tmp.PageSetup.SlideHeight = 540

    render_umath(
        word,
        tmp,
        "png_eq_rmse_only.png",
        "RMSE=√((1/n)∑_(i=1)^n (ŷ_i-y_i)^2)",
        96,
    )

    # PHM asymmetric score — cases brace (Microsoft UnicodeMath)
    # Late/optimistic (d≥0): /10 ; early (d<0): /13
    skor_forms = [
        "s={█(e^(d/10)-1  jika d≥0@e^(-d/13)-1  jika d<0)┤}",
        "s=■(e^(d/10)-1  jika d≥0@e^(-d/13)-1  jika d<0)",
    ]
    ok = False
    for form in skor_forms:
        doc = word.Documents.Add()
        end = doc.Content
        end.Collapse(1)
        end.InsertAfter(form)
        rng = doc.Range(0, doc.Characters.Count - 1)
        doc.OMaths.Add(rng)
        try:
            doc.OMaths(1).BuildUp()
        except Exception as e:
            print("skor BuildUp", e)
        sample = doc.OMaths(1).Range.Text.replace(chr(13), "|")
        print("skor try", repr(sample[:90]))
        # Prefer built (not raw linear with {█)
        if "{█" not in sample and "■(" not in sample:
            doc.OMaths(1).Range.Select()
            paste_to_png(word, tmp, "png_eq_skor_only.png", 72)
            doc.Close(False)
            ok = True
            break
        doc.Close(False)

    if not ok:
        # Two-line plain form that still BuildUp
        render_umath(
            word,
            tmp,
            "png_eq_skor_only.png",
            "s={█(e^(d/10)-1,@d≥0@e^(-d/13)-1,@d<0)┤}",
            72,
        )

    try:
        tmp.Saved = True
        tmp.Close()
    except Exception:
        pass
    try:
        word.Quit()
    except Exception:
        pass


def patch_slide23(app):
    for i in range(app.Presentations.Count, 0, -1):
        if "Rev02" in app.Presentations(i).Name:
            try:
                app.Presentations(i).Close()
            except Exception:
                pass
    time.sleep(0.35)
    pres = app.Presentations.Open(PPTX, WithWindow=True)
    s = pres.Slides(23)

    # Shorten top three cards so equation band has room (like s16)
    for j in range(1, s.Shapes.Count + 1):
        sh = s.Shapes(j)
        # column cards: type 1, Top~105, Width~280, Height~250
        if sh.Type == 1 and abs(sh.Top - 105) < 5 and abs(sh.Width - 280) < 5:
            if sh.Height > 20:  # not the teal header bar (H=8)
                sh.Height = 195
                print("shortened card", round(sh.Left))

    # Remove old eq pics + keterangan (+ any leftover frames below y=300)
    for j in range(s.Shapes.Count, 0, -1):
        sh = s.Shapes(j)
        try:
            t = sh.TextFrame.TextRange.Text
        except Exception:
            t = ""
        if sh.Top >= 300 and sh.Top < 510:
            if "Kolokium" in t or "/ 29" in t or "23 /" in t:
                continue
            sh.Delete()

    def frame(left):
        box = s.Shapes.AddShape(1, left, 308, 455, 190)
        box.Fill.Solid()
        box.Fill.ForeColor.RGB = WHITE
        box.Line.ForeColor.RGB = TEAL
        box.Line.Weight = 1.75

    frame(18)
    frame(487)

    def title(left, text):
        tb = s.Shapes.AddTextbox(1, left + 10, 312, 435, 22)
        tr = tb.TextFrame.TextRange
        tr.Text = text
        tr.Font.Name = "Calibri"
        tr.Font.Size = 13
        tr.Font.Bold = -1
        tr.Font.Color.RGB = NAVY
        tb.Line.Visible = 0
        tb.Fill.Visible = 0

    title(18, "Persamaan (3) RMSE")
    title(487, "Persamaan (4) Skor asimetris (PHM)")

    for path, left in (
        (os.path.join(ASET, "png_eq_rmse_only.png"), 18),
        (os.path.join(ASET, "png_eq_skor_only.png"), 487),
    ):
        im = Image.open(path)
        w, h = im.size
        max_w, max_h = 435.0, 100.0
        scale = min(max_w / w, max_h / h)
        nw, nh = w * scale, h * scale
        if nh < 70:
            scale = min(max_w / w, max_h / h * 1.2)
            nw, nh = min(max_w, w * scale), min(max_h, h * scale)
        x = left + 10 + (435 - nw) / 2
        y = 338 + (100 - nh) / 2
        s.Shapes.AddPicture(path, 0, -1, x, y, nw, nh)
        print("placed", os.path.basename(path), round(nw), round(nh), "src", im.size)

    leg_l = (
        "Keterangan variabel:\r"
        "•  ŷi = estimasi RUL\r"
        "•  yi  = RUL sebenarnya\r"
        "•  n   = jumlah sampel uji"
    )
    leg_r = (
        "Keterangan variabel:\r"
        "•  s = skor;  d = ŷ − y\r"
        "•  d ≥ 0 → penalti /10 (terlalu optimis)\r"
        "•  d < 0 → penalti /13 (terlalu pesimis)"
    )

    def legend(left, text):
        tb = s.Shapes.AddTextbox(1, left + 10, 442, 435, 52)
        tb.TextFrame.WordWrap = -1
        tr = tb.TextFrame.TextRange
        tr.Text = text
        tr.Font.Name = "Calibri"
        tr.Font.Size = 12
        tr.Font.Color.RGB = INK
        try:
            tr.Characters(1, 21).Font.Bold = -1
        except Exception:
            pass
        tb.Line.Visible = 0
        tb.Fill.Visible = 0

    legend(18, leg_l)
    legend(487, leg_r)

    if os.path.exists(ALT):
        try:
            os.remove(ALT)
        except Exception:
            pass
    pres.SaveAs(ALT, 24)
    pred_size = os.path.getsize(ALT)
    print("ALT", pred_size)
    pres.Close()
    time.sleep(0.4)
    shutil.copy2(ALT, PPTX)

    # sync ppt + preview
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
    # also refresh rumus assets used elsewhere
    for src, dst in (
        ("png_eq_rmse_only.png", "png_rumus_rmse.png"),
        ("png_eq_skor_only.png", "png_rumus_skor.png"),
    ):
        try:
            shutil.copy2(os.path.join(ASET, src), os.path.join(ASET, dst))
        except Exception as e:
            print("copy asset", e)

    pres.Slides(23).Export(os.path.join(PREVIEW, "s23.png"), "PNG", 1600, 900)
    print("DONE s23")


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

    print("=== render ===")
    render_equations(app)
    print("=== patch ===")
    patch_slide23(app)


if __name__ == "__main__":
    main()
