# -*- coding: utf-8 -*-
"""Render Microsoft Equation (Word OMath) cards and patch Rev02 slides 13/16/23."""
import os
import time
import shutil
import win32com.client

BASE = r"d:\training\Android studio\Project\site\thesis\Proposal Thesis"
ASET = os.path.join(BASE, "aset_presentasi")
PREVIEW = os.path.join(ASET, "_preview_rev02")
PPT = os.path.join(BASE, "presentasi_Proposal_ChristopherRev02.ppt")
PPTX = os.path.join(BASE, "presentasi_Proposal_ChristopherRev02.pptx")
ALT = os.path.join(BASE, "presentasi_Proposal_ChristopherRev02_eq.pptx")

TEAL = 0 + (150 << 8) + (148 << 16)
NAVY = 11 + (31 << 8) + (51 << 16)
MUTED = 90 + (101 << 8) + (119 << 16)
WHITE = 255 + (255 << 8) + (255 << 16)

# UnicodeMath (Microsoft Equation linear format) — use Unicode ops, not LaTeX backslash
EQS = [
    (
        "png_rumus_rms.png",
        "Persamaan (1) Root Mean Square",
        "x_i = sampel sinyal; N = panjang jendela",
        "RMS=√((1/N)∑_(i=1)^N x_i^2)",
    ),
    (
        "png_rumus_kurtosis.png",
        "Persamaan (2) Kurtosis",
        "Menyoroti lonjakan/impuls pada getaran",
        "K=((1/N)∑_(i=1)^N (x_i-x̄)^4)/σ^4",
    ),
    (
        "png_rumus_rmse.png",
        "Persamaan (3) RMSE",
        "ŷ_i = estimasi RUL; y_i = RUL sebenarnya; n = jumlah sampel",
        "RMSE=√((1/n)∑_(i=1)^n (ŷ_i-y_i)^2)",
    ),
    (
        "png_rumus_skor.png",
        "Persamaan (4) Skor asimetris (PHM)",
        "d = ŷ − y; penalti lebih besar jika prediksi terlalu optimis",
        "s={█(e^(d/10)-1  jika d≥0@e^(-d/13)-1  jika d<0)┤}",
    ),
]


def render_cards(app):
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0

    tmp = app.Presentations.Add()
    tmp.PageSetup.SlideWidth = 960
    tmp.PageSetup.SlideHeight = 540

    for fname, title, caption, umath in EQS:
        doc = word.Documents.Add()
        # Insert text then convert to OMath
        end = doc.Content
        end.Collapse(1)  # wdCollapseStart=1
        end.InsertAfter(umath)
        rng = doc.Range(0, doc.Characters.Count - 1)
        doc.OMaths.Add(rng)
        try:
            doc.OMaths(1).BuildUp()
            sample = doc.OMaths(1).Range.Text
            print(fname, "OK sample:", repr(sample[:50]))
            if "\\" in sample and "sqrt" in sample.lower():
                print("  WARN still has latex-like text")
        except Exception as e:
            print(fname, "BuildUp FAIL", e)

        doc.OMaths(1).Range.Select()
        try:
            word.Selection.Font.Name = "Cambria Math"
            word.Selection.Font.Size = 32
        except Exception:
            pass
        word.Selection.CopyAsPicture()
        time.sleep(0.35)

        while tmp.Slides.Count > 0:
            tmp.Slides(1).Delete()
        s = tmp.Slides.Add(1, 12)
        for i in range(s.Shapes.Count, 0, -1):
            try:
                if s.Shapes(i).Type == 14:
                    s.Shapes(i).Delete()
            except Exception:
                pass

        bg = s.Shapes.AddShape(1, 30, 70, 900, 340)
        bg.Fill.Solid()
        bg.Fill.ForeColor.RGB = WHITE
        bg.Line.ForeColor.RGB = TEAL
        bg.Line.Weight = 1.75

        tb = s.Shapes.AddTextbox(1, 50, 85, 860, 40)
        tr = tb.TextFrame.TextRange
        tr.Text = title
        tr.Font.Name = "Calibri"
        tr.Font.Size = 20
        tr.Font.Bold = -1
        tr.Font.Color.RGB = NAVY

        s.Shapes.Paste()
        pic = s.Shapes(s.Shapes.Count)
        pic.LockAspectRatio = -1
        if pic.Width > 800:
            pic.Width = 800
        if pic.Height > 180:
            pic.Height = 180
        pic.Left = 30 + (900 - pic.Width) / 2.0
        pic.Top = 160

        cb = s.Shapes.AddTextbox(1, 50, 360, 860, 40)
        ctr = cb.TextFrame.TextRange
        ctr.Text = caption
        ctr.Font.Name = "Calibri"
        ctr.Font.Size = 15
        ctr.Font.Color.RGB = MUTED

        out = os.path.join(ASET, fname)
        s.Export(out, "PNG", 1600, 580)
        print("wrote", out)
        doc.Close(False)

    tmp.Close()
    try:
        word.Quit()
    except Exception:
        pass


def patch_pres(app):
    for i in range(app.Presentations.Count, 0, -1):
        if "Rev02" in app.Presentations(i).Name:
            try:
                app.Presentations(i).Close()
            except Exception:
                pass
    time.sleep(0.4)
    if not os.path.exists(PPT):
        raise SystemExit("missing " + PPT)
    pres = app.Presentations.Open(PPT, WithWindow=True)

    # Slide 13 title long form under short title
    s13 = pres.Slides(13)
    for j in range(1, s13.Shapes.Count + 1):
        sh = s13.Shapes(j)
        try:
            t = sh.TextFrame.TextRange.Text.strip()
        except Exception:
            continue
        if "TPM" in t and "CBM" in t and ("→" in t or "->" in t) and "Memperdalam" not in t and "BAB" not in t:
            if "Total Productive" not in t:
                sh.TextFrame.TextRange.Text = (
                    "TPM → CBM & PHM\r"
                    "(Total Productive Maintenance → Condition-Based Maintenance\r"
                    "& Prognostics and Health Management)"
                )
                sh.TextFrame.TextRange.Font.Size = 17
                sh.TextFrame.TextRange.Font.Bold = -1
                print("s13 title long-form added")

    # Replace equation pictures
    for si, files, top, h in (
        (16, ["png_rumus_rms.png", "png_rumus_kurtosis.png"], 290, 155),
        (23, ["png_rumus_rmse.png", "png_rumus_skor.png"], 355, 115),
    ):
        s = pres.Slides(si)
        for j in range(s.Shapes.Count, 0, -1):
            sh = s.Shapes(j)
            if sh.Type == 13 and sh.Top > 260:
                sh.Delete()
        for k, f in enumerate(files):
            path = os.path.join(ASET, f)
            s.Shapes.AddPicture(path, 0, -1, 40 + k * 450, top, 430, h)
        print("eq pics on", si)

    s16 = pres.Slides(16)
    for j in range(1, s16.Shapes.Count + 1):
        sh = s16.Shapes(j)
        try:
            t = sh.TextFrame.TextRange.Text
        except Exception:
            continue
        if "Fitur X di atas" in t:
            sh.Top = 458
            sh.TextFrame.TextRange.Font.Size = 14

    pres.Save()
    if os.path.exists(ALT):
        try:
            os.remove(ALT)
        except Exception:
            pass
    pres.SaveAs(ALT, 24)
    print("ALT written", os.path.getsize(ALT))
    pres.Close()
    time.sleep(0.5)

    for attempt in range(8):
        try:
            shutil.copy2(ALT, PPTX)
            print("PPTX synced")
            break
        except Exception as e:
            print("copy try", attempt, e)
            time.sleep(1)

    # reopen and export key slides + all
    pres = app.Presentations.Open(PPTX if os.path.exists(PPTX) else ALT, WithWindow=True)
    # also refresh ppt from this
    try:
        if os.path.exists(PPT):
            try:
                os.remove(PPT)
            except Exception:
                pass
        for i in range(app.Presentations.Count, 0, -1):
            if app.Presentations(i).Name.endswith(".ppt") and "Rev02" in app.Presentations(i).Name:
                app.Presentations(i).Close()
        pres.SaveAs(PPT, 1)
        print("PPT synced")
    except Exception as e:
        print("ppt sync", e)

    os.makedirs(PREVIEW, exist_ok=True)
    for i in range(1, pres.Slides.Count + 1):
        pres.Slides(i).Export(os.path.join(PREVIEW, "s%02d.png" % i), "PNG", 1600, 900)
    print("exported all", pres.Slides.Count)


def main():
    app = win32com.client.Dispatch("PowerPoint.Application")
    app.Visible = -1
    print("=== render equations ===")
    render_cards(app)
    print("=== patch presentation ===")
    patch_pres(app)
    print("done")


if __name__ == "__main__":
    main()
