# -*- coding: utf-8 -*-
import os
import time
import win32com.client

BASE = r"d:\training\Android studio\Project\site\thesis\Proposal Thesis"
PPTX = os.path.join(BASE, "presentasi_Proposal_ChristopherRev02.pptx")
PPT = os.path.join(BASE, "presentasi_Proposal_ChristopherRev02.ppt")
TMP = os.path.join(BASE, "presentasi_Proposal_ChristopherRev02_fixed.pptx")
PREVIEW = os.path.join(BASE, "aset_presentasi", "_preview_rev02")
ASET = os.path.join(BASE, "aset_presentasi")


def main():
    app = win32com.client.Dispatch("PowerPoint.Application")
    app.Visible = -1

    # close existing Rev02
    for i in range(app.Presentations.Count, 0, -1):
        if "Rev02" in app.Presentations(i).Name:
            try:
                app.Presentations(i).Close()
            except Exception:
                pass
    time.sleep(0.5)

    src = PPTX if os.path.exists(PPTX) else PPT
    # Prefer fixed if newer
    if os.path.exists(TMP):
        src = TMP
    pres = app.Presentations.Open(src, WithWindow=True)
    print("opened", pres.FullName, "slides", pres.Slides.Count)

    def has(si, needle):
        s = pres.Slides(si)
        for j in range(1, s.Shapes.Count + 1):
            try:
                if needle in s.Shapes(j).TextFrame.TextRange.Text:
                    return True
            except Exception:
                pass
        return False

    def add_bridge(si, needle, text, top=455):
        if has(si, needle):
            return
        sh = pres.Slides(si).Shapes.AddTextbox(1, 40, top, 880, 36)
        tr = sh.TextFrame.TextRange
        tr.Text = text
        tr.Font.Name = "Calibri"
        tr.Font.Size = 14
        tr.Font.Color.RGB = 90 + (101 << 8) + (119 << 16)
        sh.Line.Visible = 0
        sh.Fill.Visible = 0
        print("added", si, needle)

    add_bridge(
        5,
        "Tantangan berikutnya",
        "Tantangan berikutnya: cold-start saat sensor baru dipasang (slide berikutnya).",
    )

    # refresh alur picture
    path = os.path.join(ASET, "png_alur_fitur.png")
    s19 = pres.Slides(19)
    for j in range(s19.Shapes.Count, 0, -1):
        sh = s19.Shapes(j)
        if sh.Type == 13 and sh.Width > 400:
            L, T, W, H = sh.Left, sh.Top, sh.Width, sh.Height
            sh.Delete()
            s19.Shapes.AddPicture(path, 0, -1, L, max(T, 140), W, H)
            print("alur pic refreshed")
            break

    checks = {
        2: "jembatan model",
        5: "Tantangan berikutnya",
        6: "Diperjelas di slide berikutnya",
        10: "1. Mengembangkan",
        13: "Memperdalam Bab I",
        15: "landasan XGBoost AFT",
        16: "Fitur X di atas",
        17: "Fitur dari getaran",
        19: "Setelah membahas label",
        24: "Menjawab rumusan",
        28: "Mengacu tangga",
    }
    for si, needle in checks.items():
        print("check s%02d" % si, "OK" if has(si, needle) else "MISSING", "-", needle)

    # SaveAs TMP then replace main
    if os.path.exists(TMP):
        try:
            os.remove(TMP)
        except Exception:
            pass
    pres.SaveAs(TMP, 24)
    print("wrote", TMP, os.path.getsize(TMP))
    try:
        pres.SaveAs(PPT, 1)
        print("wrote ppt")
    except Exception as e:
        print("ppt warn", e)
    pres.Close()
    time.sleep(0.5)

    try:
        if os.path.exists(PPTX):
            os.remove(PPTX)
        os.replace(TMP, PPTX)
        print("replaced main pptx")
    except Exception as e:
        print("replace failed, keep TMP:", e)

    # reopen final and export
    final = PPTX if os.path.exists(PPTX) else TMP
    pres = app.Presentations.Open(final, WithWindow=True)
    os.makedirs(PREVIEW, exist_ok=True)
    for idx in range(1, pres.Slides.Count + 1):
        pres.Slides(idx).Export(os.path.join(PREVIEW, "s%02d.png" % idx), "PNG", 1600, 900)
    print("exported all", pres.Slides.Count)
    # ensure ppt exists from this copy too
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
        print("ppt synced")
    except Exception as e:
        print("ppt sync warn", e)
    print("done", pres.FullName)


if __name__ == "__main__":
    main()
