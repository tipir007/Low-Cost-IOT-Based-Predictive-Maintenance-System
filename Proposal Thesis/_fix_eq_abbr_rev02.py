# -*- coding: utf-8 -*-
"""Expand TPM/CBM/PHM on slide 13; rebuild equations via Word OMath (Microsoft Equation)."""
import os
import time
import win32com.client

BASE = r"d:\training\Android studio\Project\site\thesis\Proposal Thesis"
ASET = os.path.join(BASE, "aset_presentasi")
PREVIEW = os.path.join(ASET, "_preview_rev02")
PPTX = os.path.join(BASE, "presentasi_Proposal_ChristopherRev02.pptx")
PPT = os.path.join(BASE, "presentasi_Proposal_ChristopherRev02.ppt")

# UnicodeMath (Word Equation / Microsoft Equation linear format)
EQS = [
    {
        "file": "png_rumus_rms.png",
        "title": "Persamaan (1) Root Mean Square",
        "caption": "x_i = sampel sinyal; N = panjang jendela",
        "umath": r"RMS=\sqrt((1/N)\sum_(i=1)^N x_i^2)",
    },
    {
        "file": "png_rumus_kurtosis.png",
        "title": "Persamaan (2) Kurtosis",
        "caption": "Menyoroti lonjakan/impuls pada getaran",
        "umath": r"K=((1/N)\sum_(i=1)^N (x_i-x̄)^4)/σ^4",
    },
    {
        "file": "png_rumus_rmse.png",
        "title": "Persamaan (3) RMSE",
        "caption": "ŷ_i = estimasi RUL; y_i = RUL sebenarnya; n = jumlah sampel",
        "umath": r"RMSE=\sqrt((1/n)\sum_(i=1)^n (ŷ_i-y_i)^2)",
    },
    {
        "file": "png_rumus_skor.png",
        "title": "Persamaan (4) Skor asimetris (PHM)",
        "caption": "d = ŷ − y; penalti lebih besar jika prediksi terlalu optimis",
        "umath": r"s={\e^(d/10)-1  if d≥0  @  \e^(-d/13)-1  if d<0}",
    },
]


def rgb(r, g, b):
    return r + (g << 8) + (b << 16)


TEAL = rgb(0, 150, 148)
INK = rgb(26, 35, 50)
MUTED = rgb(90, 101, 119)
NAVY = rgb(11, 31, 51)
WHITE = rgb(255, 255, 255)
OFF = rgb(245, 247, 250)


def get_pres(app):
    for i in range(app.Presentations.Count, 0, -1):
        if "Rev02" in app.Presentations(i).Name and app.Presentations(i).Name.endswith(".ppt"):
            try:
                app.Presentations(i).Close()
            except Exception:
                pass
    for i in range(1, app.Presentations.Count + 1):
        if "Rev02" in app.Presentations(i).Name and app.Presentations(i).Name.endswith(".pptx"):
            return app.Presentations(i)
    return app.Presentations.Open(PPTX, WithWindow=True)


def render_equations_via_word(app_ppt):
    """Build each equation with Word OMath, paste as picture into temp PPT, export PNG card."""
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0

    tmp = app_ppt.Presentations.Add()
    tmp.PageSetup.SlideWidth = 960
    tmp.PageSetup.SlideHeight = 540

    for eq in EQS:
        # --- Word equation (Microsoft Equation / OMath UnicodeMath) ---
        doc = word.Documents.Add()
        rng = doc.Content
        rng.Text = eq["umath"]
        # Re-get range covering inserted text
        rng = doc.Range(0, doc.Content.End - 1)
        doc.OMaths.Add(rng)
        try:
            doc.OMaths(1).BuildUp()
        except Exception as e:
            print("BuildUp warn", eq["file"], e)
        # Select the equation and copy as enhanced metafile picture
        doc.OMaths(1).Range.Select()
        word.Selection.CopyAsPicture()
        time.sleep(0.3)

        # --- paste onto temp slide ---
        while tmp.Slides.Count > 0:
            tmp.Slides(1).Delete()
        s = tmp.Slides.Add(1, 12)  # blank
        for i in range(s.Shapes.Count, 0, -1):
            try:
                if s.Shapes(i).Type == 14:
                    s.Shapes(i).Delete()
            except Exception:
                pass
        # card background
        bg = s.Shapes.AddShape(1, 40, 80, 880, 320)
        bg.Fill.Solid()
        bg.Fill.ForeColor.RGB = WHITE
        bg.Line.ForeColor.RGB = TEAL
        bg.Line.Weight = 1.5

        title = s.Shapes.AddTextbox(1, 60, 95, 840, 36)
        tr = title.TextFrame.TextRange
        tr.Text = eq["title"]
        tr.Font.Name = "Calibri"
        tr.Font.Size = 18
        tr.Font.Bold = -1
        tr.Font.Color.RGB = NAVY

        s.Shapes.Paste()
        pic = s.Shapes(s.Shapes.Count)
        # center equation picture
        pic.LockAspectRatio = -1
        max_w, max_h = 780.0, 160.0
        if pic.Width > max_w:
            pic.Width = max_w
        if pic.Height > max_h:
            pic.Height = max_h
        pic.Left = 40 + (880 - pic.Width) / 2
        pic.Top = 150

        cap = s.Shapes.AddTextbox(1, 60, 340, 840, 40)
        ctr = cap.TextFrame.TextRange
        ctr.Text = eq["caption"]
        ctr.Font.Name = "Calibri"
        ctr.Font.Size = 14
        ctr.Font.Color.RGB = MUTED

        out = os.path.join(ASET, eq["file"])
        s.Export(out, "PNG", 1400, 520)
        print("wrote equation card", out)
        doc.Close(False)

    tmp.Close()
    # keep word for possible reuse
    try:
        word.Quit()
    except Exception:
        pass


def fix_slide13(pres):
    s = pres.Slides(13)
    for i in range(1, s.Shapes.Count + 1):
        sh = s.Shapes(i)
        try:
            t = sh.TextFrame.TextRange.Text
        except Exception:
            continue
        if "TPM: partisipasi" in t or t.strip().startswith("• TPM:"):
            new = (
                "• TPM (Total Productive Maintenance): partisipasi & keandalan peralatan (Nakajima).\r"
                "• CBM (Condition-Based Maintenance): keputusan berbasis kondisi, bukan kalender (Mobley; Jardine).\r"
                "• PHM (Prognostics and Health Management): dari diagnosis ke prognosis (prediksi kesehatan).\r"
                "• Empat proses generik: akuisisi → fitur → kesehatan → RUL (Remaining Useful Life)."
            )
            tr = sh.TextFrame.TextRange
            tr.Text = new
            tr.Font.Name = "Calibri"
            tr.Font.Size = 13
            tr.Font.Color.RGB = INK
            try:
                for p in range(1, tr.Paragraphs().Count + 1):
                    tr.Paragraphs(p).ParagraphFormat.SpaceAfter = 8
            except Exception:
                pass
            print("s13 abbreviations expanded")
        if t.strip() == "TPM & CBM":
            sh.TextFrame.TextRange.Text = "TPM, CBM & PHM"
            sh.TextFrame.TextRange.Font.Size = 15
            sh.TextFrame.TextRange.Font.Bold = -1
            sh.TextFrame.TextRange.Font.Color.RGB = TEAL


def replace_eq_pics_on_slide(slide, mapping):
    """mapping: list of (filename, prefer_left_to_right order by Left)."""
    pics = []
    for i in range(1, slide.Shapes.Count + 1):
        sh = slide.Shapes(i)
        if sh.Type == 13:
            pics.append(sh)
    pics.sort(key=lambda p: (round(p.Top), round(p.Left)))
    # Also replace by approximate position for slide 16: two formula cards at bottom
    replaced = 0
    for sh in pics:
        path_guess = None
        # identify by size/position heuristics later
        _ = path_guess
    return pics


def fix_slide16(pres):
    s = pres.Slides(16)
    rms = os.path.join(ASET, "png_rumus_rms.png")
    kurt = os.path.join(ASET, "png_rumus_kurtosis.png")

    # Expand MCSA once in right column header / bullets
    for i in range(1, s.Shapes.Count + 1):
        sh = s.Shapes(i)
        try:
            t = sh.TextFrame.TextRange.Text
        except Exception:
            continue
        if t.strip() in ("MCSA / arus", "MCSA / arus"):
            sh.TextFrame.TextRange.Text = "MCSA (Motor Current Signature Analysis) / arus"
            sh.TextFrame.TextRange.Font.Size = 14
            sh.TextFrame.TextRange.Font.Bold = -1
            print("s16 MCSA expanded in header")
        if "Persamaan (1)" in t or "sqrt" in t.lower() or "RMS = " in t:
            # old plain-text equation textboxes — clear or leave; images replace visuals
            pass

    # Delete existing formula pictures (bottom area) and plain equation textboxes that look like old cards
    to_delete = []
    for i in range(1, s.Shapes.Count + 1):
        sh = s.Shapes(i)
        if sh.Type == 13 and sh.Top > 280:
            to_delete.append(sh)
        try:
            t = sh.TextFrame.TextRange.Text
            if "Persamaan (1)" in t or "Persamaan (2)" in t or "RMS = " in t or t.strip().startswith("K = "):
                to_delete.append(sh)
        except Exception:
            pass
    for sh in to_delete:
        try:
            sh.Delete()
        except Exception:
            pass

    # Add new equation cards
    s.Shapes.AddPicture(rms, 0, -1, 40, 300, 430, 145)
    s.Shapes.AddPicture(kurt, 0, -1, 490, 300, 430, 145)
    print("s16 equation cards replaced")

    # Ensure bridge still visible above footer
    for i in range(1, s.Shapes.Count + 1):
        sh = s.Shapes(i)
        try:
            t = sh.TextFrame.TextRange.Text
        except Exception:
            continue
        if "Fitur X di atas" in t:
            sh.Top = 455
            sh.TextFrame.TextRange.Font.Size = 14


def fix_slide23_eq(pres):
    s = pres.Slides(23)
    rmse = os.path.join(ASET, "png_rumus_rmse.png")
    skor = os.path.join(ASET, "png_rumus_skor.png")
    to_delete = []
    for i in range(1, s.Shapes.Count + 1):
        sh = s.Shapes(i)
        if sh.Type == 13 and sh.Top > 340:
            to_delete.append(sh)
    for sh in to_delete:
        try:
            sh.Delete()
        except Exception:
            pass
    s.Shapes.AddPicture(rmse, 0, -1, 40, 365, 430, 100)
    s.Shapes.AddPicture(skor, 0, -1, 490, 365, 430, 100)
    print("s23 equation cards replaced")


def bump_fonts(slide, min_size=13):
    for i in range(1, slide.Shapes.Count + 1):
        sh = slide.Shapes(i)
        try:
            tr = sh.TextFrame.TextRange
            t = tr.Text.strip()
            sz = float(tr.Font.Size)
        except Exception:
            continue
        if " / " in t and len(t) <= 10:
            if sz < 11:
                tr.Font.Size = 11
            continue
        if t.startswith("Kolokium"):
            continue
        if 9 <= sz < min_size and len(t) > 12:
            tr.Font.Size = min_size


def save_both(pres):
    try:
        pres.Save()
    except Exception as e:
        print("Save", e)
    app = pres.Application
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
        print("saved ppt")
    except Exception as e:
        print("ppt", e)
    try:
        if not pres.FullName.lower().endswith(".pptx"):
            if os.path.exists(PPTX):
                try:
                    os.remove(PPTX)
                except Exception:
                    pass
            pres.SaveAs(PPTX, 24)
        else:
            pres.SaveAs(PPTX)
        print("saved pptx")
    except Exception as e:
        print("pptx", e)


def export_all(pres):
    os.makedirs(PREVIEW, exist_ok=True)
    for i in range(1, pres.Slides.Count + 1):
        pres.Slides(i).Export(os.path.join(PREVIEW, "s%02d.png" % i), "PNG", 1600, 900)
        print("exported", i)


def main():
    app = win32com.client.Dispatch("PowerPoint.Application")
    app.Visible = -1
    print("=== render Microsoft Equations via Word OMath ===")
    render_equations_via_word(app)

    pres = get_pres(app)
    print("editing", pres.FullName)

    print("=== slide 13 ===")
    fix_slide13(pres)
    bump_fonts(pres.Slides(13))

    print("=== slide 16 ===")
    fix_slide16(pres)
    bump_fonts(pres.Slides(16))

    print("=== slide 23 eqs ===")
    fix_slide23_eq(pres)

    # light font bump pass all
    for i in range(1, pres.Slides.Count + 1):
        bump_fonts(pres.Slides(i))

    save_both(pres)
    export_all(pres)
    print("done")


if __name__ == "__main__":
    main()
