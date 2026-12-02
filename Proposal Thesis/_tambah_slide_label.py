# -*- coding: utf-8 -*-
"""Tambah 2 slide GEMO: contoh strong label FEMTO + contoh weak label."""
import os
import shutil

import win32com.client

BASE = r"d:\training\Android studio\Project\site\thesis\Proposal Thesis"
PPTX = os.path.join(BASE, "Presentasi_Proposal_Christopher.pptx")
PPT = os.path.join(BASE, "Presentasi_Proposal_Christopher.ppt")
TPL = os.path.join(BASE, "Journal Style Powerpoint Template by GEMO EDITS.pptx")
ASET = os.path.join(BASE, "aset_presentasi")
PREV = os.path.join(ASET, "_preview_rapi")
os.makedirs(PREV, exist_ok=True)

CR = chr(13)


def walk_shapes(slide):
    acc = []

    def walk(sh):
        try:
            if sh.Type == 6:
                for i in range(1, sh.GroupItems.Count + 1):
                    walk(sh.GroupItems(i))
                return
        except Exception:
            pass
        acc.append(sh)

    for i in range(1, slide.Shapes.Count + 1):
        walk(slide.Shapes(i))
    return acc


def set_text(sh, text, size=None, bold=None, color=None):
    tr = sh.TextFrame.TextRange
    tr.Text = text
    if size is not None:
        tr.Font.Size = size
    if bold is not None:
        tr.Font.Bold = bold
    if color is not None:
        tr.Font.Color.RGB = color


def find_text(shapes, pred):
    for sh in shapes:
        try:
            t = sh.TextFrame.TextRange.Text
        except Exception:
            continue
        if pred(t):
            return sh
    return None


def fill_strong(slide):
    """Layout TOPIC FIVE (template 8): left image+note, right 01-04."""
    shapes = walk_shapes(slide)
    # clear wide placeholders that span gutter
    for i in range(slide.Shapes.Count, 0, -1):
        sh = slide.Shapes(i)
        if sh.Type == 14 and sh.Width > 280:
            L, T, W, H = sh.Left, sh.Top, min(sh.Width, 320), min(sh.Height, 170)
            if sh.Left > 450:
                sh.Delete()
                continue
            sh.Delete()
            img = os.path.join(ASET, "png_strong_label_femto.png")
            slide.Shapes.AddPicture(img, False, True, 70, 130, 310, 155)

    title = find_text(shapes, lambda t: "TOPIC" in t.upper() or len(t.strip()) < 40)
    # re-walk after deletes
    shapes = walk_shapes(slide)
    for sh in shapes:
        try:
            t = sh.TextFrame.TextRange.Text.strip()
        except Exception:
            continue
        if sh.Left < 450 and sh.Top < 120 and sh.Width > 200:
            set_text(sh, "CONTOH STRONG LABEL", size=22, bold=True)
        elif sh.Left < 450 and sh.Top > 280 and sh.Width > 200:
            set_text(
                sh,
                "FEMTO-PRONOSTIA: bearing dijalankan sampai gagal."
                + CR
                + "Waktu gagal Tf diketahui pasti."
                + CR
                + "Di tiap t: RUL(t) = Tf − t (satu angka)."
                + CR
                + "Fitur dari sinyal getaran run-to-failure.",
                size=12,
            )
        elif t in ("01", "1") or (sh.Left > 500 and sh.Width < 100 and "01" in t):
            pass

    # numbered items on right
    rights = []
    for sh in walk_shapes(slide):
        try:
            t = sh.TextFrame.TextRange.Text.strip()
        except Exception:
            continue
        if sh.Left > 580 and sh.Width > 150 and sh.Height > 40:
            rights.append(sh)
    rights.sort(key=lambda x: x.Top)
    texts = [
        "Unit bearing FEMTO dijalankan sampai gagal; catat Tf.",
        "Di waktu t, strong label = Tf − t (angka pasti).",
        "Setiap baris fitur punya satu nilai RUL target.",
        "Jadi acuan pelatihan strong-label / tanpa weak label.",
    ]
    for sh, txt in zip(rights[:4], texts):
        set_text(sh, txt, size=12)

    # page tabs
    for sh in walk_shapes(slide):
        try:
            t = sh.TextFrame.TextRange.Text.strip().upper()
        except Exception:
            continue
        if t.startswith("PAGE") and sh.Left < 200:
            set_text(sh, "PAGE 16", size=11, bold=True, color=0xFFFFFF)
        elif t.startswith("PAGE") and sh.Left > 700:
            set_text(sh, "PAGE 17", size=11, bold=True, color=0xFFFFFF)


def fill_weak(slide):
    """Layout SUMMARY/OBSERVATION (template 12)."""
    # replace Change Picture remnants
    for i in range(slide.Shapes.Count, 0, -1):
        sh = slide.Shapes(i)
        if sh.Type in (13, 14) and 50 < sh.Left < 450 and sh.Width > 80:
            L, T, W, H = sh.Left, sh.Top, sh.Width, sh.Height
            sh.Delete()
            # top: selang diagram; bottom: keep one diagram only on higher slot
            img = os.path.join(ASET, "png_selang_weak_label.png")
            if T < 250:
                slide.Shapes.AddPicture(img, False, True, L, T, W, H)
            else:
                # second slot: reuse strong contrast — show features note via no image;
                # fill with suhu/node photo as feature reminder
                feat = os.path.join(ASET, "png_node_sensor.png")
                if os.path.exists(feat):
                    slide.Shapes.AddPicture(feat, False, True, L, T, W, H)

    for sh in walk_shapes(slide):
        try:
            t = sh.TextFrame.TextRange.Text.strip()
        except Exception:
            continue
        up = t.upper()
        if sh.Left < 450 and sh.Top < 100 and sh.Width > 200:
            set_text(sh, "CONTOH WEAK LABEL", size=22, bold=True)
        elif sh.Left > 480 and sh.Top < 100 and sh.Width > 200:
            set_text(sh, "YANG AKAN DIBUAT", size=22, bold=True)
        elif sh.Left < 250 and 140 < sh.Top < 280 and sh.Width < 230:
            set_text(
                sh,
                "Pola dari riwayat kerusakan historis:"
                + CR
                + "kejadian dalam selang [L, U]."
                + CR
                + "Bukan baris sensor pabrik.",
                size=12,
            )
        elif 200 < sh.Left < 450 and sh.Top > 280 and sh.Width < 230:
            set_text(
                sh,
                "Fitur tetap: arus, vibrasi, suhu"
                + CR
                + "(data publik / meja uji)."
                + CR
                + "Target = selang RUL, bukan titik.",
                size=12,
            )
        elif sh.Left > 580 and 120 < sh.Top < 420 and sh.Width > 200:
            # filled below by ordered list
            pass
        elif up.startswith("PAGE") and sh.Left < 200:
            set_text(sh, "PAGE 18", size=11, bold=True, color=0xFFFFFF)
        elif up.startswith("PAGE") and sh.Left > 700:
            set_text(sh, "PAGE 19", size=11, bold=True, color=0xFFFFFF)

    rights = []
    for sh in walk_shapes(slide):
        try:
            t = sh.TextFrame.TextRange.Text.strip()
        except Exception:
            continue
        if sh.Left > 580 and sh.Width > 200 and 120 < sh.Top < 420:
            rights.append(sh)
    rights.sort(key=lambda x: x.Top)
    wtexts = [
        "Ambil pola waktu kejadian → batas L dan U (atau C).",
        "Di t: weak RUL = [L−t, U−t]; tersensor: [C−t, ∞).",
        "Pasangkan dengan fitur arus, vibrasi, suhu.",
        "Masukkan selang ke pelatihan XGBoost AFT.",
        "Log pabrik hanya meniru bentuk selang.",
    ]
    for sh, txt in zip(rights[:5], wtexts):
        set_text(sh, txt, size=12)


def update_toc(slide):
    body = None
    for sh in walk_shapes(slide):
        try:
            t = sh.TextFrame.TextRange.Text
        except Exception:
            continue
        if "DAFTAR ISI" in t.upper() and len(t) < 30:
            continue
        if "Sampul" in t or "LATAR" in t.upper() or "Latar" in t or "……" in t or "...." in t:
            body = sh
            break
        if "DAFTAR" not in t.upper() and ("1" in t or "Sampul" in t) and sh.Width > 200:
            body = sh
    toc = (
        "Sampul ................................... 1"
        + CR
        + "Latar belakang ........................ 3"
        + CR
        + "Rumusan dan tujuan ........... 5"
        + CR
        + "Ruang lingkup ........................ 7"
        + CR
        + "Perawatan, CBM, PHM ...... 9"
        + CR
        + "RUL dan survival ................... 11"
        + CR
        + "Sinyal dan model ................... 13"
        + CR
        + "Supervisi lemah ..................... 15"
        + CR
        + "Contoh strong & weak label ... 17"
        + CR
        + "Celah penelitian ..................... 21"
        + CR
        + "Yang terkunci & rujukan ... 23"
    )
    if body:
        set_text(body, toc, size=14)
    else:
        # fallback: largest text frame on right
        cands = []
        for sh in walk_shapes(slide):
            try:
                _ = sh.TextFrame.TextRange.Text
                if sh.Left > 400 and sh.Width > 250 and sh.Height > 150:
                    cands.append(sh)
            except Exception:
                pass
        if cands:
            cands.sort(key=lambda x: -x.Height)
            set_text(cands[0], "DAFTAR ISI" + CR + toc, size=13)


def renumber_pages(pres):
    """Journal page numbers: slide i -> PAGE 2i-2 and 2i-1 for dual pages; cover special."""
    # Keep existing cover; TOC stays PAGE 1 on right.
    # After insert, slides 10-11 are new; shift later content pages.
    mapping = {
        # slide_index: (left_page, right_page) or single
        3: ("PAGE 2", "PAGE 3"),
        4: ("PAGE 4", "PAGE 5"),
        5: ("PAGE 6", "PAGE 7"),
        6: ("PAGE 8", "PAGE 9"),
        7: ("PAGE 10", "PAGE 11"),
        8: ("PAGE 12", "PAGE 13"),
        9: ("PAGE 14", "PAGE 15"),
        10: ("PAGE 16", "PAGE 17"),  # strong
        11: ("PAGE 18", "PAGE 19"),  # weak
        12: ("PAGE 20", "PAGE 21"),  # celah was 16/17
        13: ("PAGE 22", "PAGE 23"),  # terkunci
    }
    for si, (pl, pr) in mapping.items():
        lefts, rights = [], []
        for sh in walk_shapes(pres.Slides(si)):
            try:
                t = sh.TextFrame.TextRange.Text.strip().upper()
            except Exception:
                continue
            if not t.startswith("PAGE"):
                continue
            if sh.Left < 200:
                lefts.append(sh)
            elif sh.Left > 700:
                rights.append(sh)
        for sh in lefts:
            set_text(sh, pl, size=11, bold=True, color=0xFFFFFF)
        for sh in rights:
            set_text(sh, pr, size=11, bold=True, color=0xFFFFFF)


def main():
    ppt = win32com.client.DispatchEx("PowerPoint.Application")
    ppt.Visible = 1
    pres = ppt.Presentations.Open(PPTX, WithWindow=True)
    tpl = ppt.Presentations.Open(TPL, WithWindow=False)

    # If already 14 slides from a prior run, don't duplicate
    if pres.Slides.Count == 12:
        # Copy template slide 8 (TOPIC FIVE) after slide 9 -> becomes slide 10
        tpl.Slides(8).Copy()
        pres.Slides.Paste(10)
        # Copy template slide 12 (SUMMARY) after new slide -> becomes slide 11
        tpl.Slides(12).Copy()
        pres.Slides.Paste(11)
    elif pres.Slides.Count == 14:
        print("already 14 slides; refilling 10-11")
    else:
        print("unexpected slide count", pres.Slides.Count)

    tpl.Close()

    fill_strong(pres.Slides(10))
    fill_weak(pres.Slides(11))
    update_toc(pres.Slides(2))
    renumber_pages(pres)

    # purge leftover Change Picture text
    leftovers = []
    for si in range(1, pres.Slides.Count + 1):
        for sh in walk_shapes(pres.Slides(si)):
            try:
                t = sh.TextFrame.TextRange.Text
            except Exception:
                continue
            if "change picture" in t.lower() or "click to edit" in t.lower():
                leftovers.append((si, t[:40]))
                try:
                    sh.TextFrame.TextRange.Text = ""
                except Exception:
                    pass
    print("leftovers_cleared", leftovers)

    for idx in range(1, pres.Slides.Count + 1):
        pres.Slides(idx).Export(
            os.path.join(PREV, "s%02d.png" % idx), "PNG", 1680, 945
        )

    # inspect titles
    for i in range(1, pres.Slides.Count + 1):
        titles = []
        for sh in walk_shapes(pres.Slides(i)):
            try:
                t = sh.TextFrame.TextRange.Text.strip().replace(CR, " ")[:40]
            except Exception:
                continue
            if t and sh.Top < 100 and sh.Width > 150:
                titles.append(t)
        print(i, titles[:2])

    pres.Save()
    try:
        if os.path.exists(PPT):
            os.remove(PPT)
        pres.SaveAs(PPT, 1)
    except Exception as e:
        print("ppt save", e)
    print("slides", pres.Slides.Count)
    pres.Close()
    ppt.Quit()


if __name__ == "__main__":
    main()
