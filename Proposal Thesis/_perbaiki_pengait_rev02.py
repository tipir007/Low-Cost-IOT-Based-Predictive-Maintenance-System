# -*- coding: utf-8 -*-
"""Patch Rev02: pengait antar-slide + font readability + verifikasi export."""
import os
import win32com.client

BASE = r"d:\training\Android studio\Project\site\thesis\Proposal Thesis"
PPTX = os.path.join(BASE, "presentasi_Proposal_ChristopherRev02.pptx")
PPT = os.path.join(BASE, "presentasi_Proposal_ChristopherRev02.ppt")
PREVIEW = os.path.join(BASE, "aset_presentasi", "_preview_rev02")
ASET = os.path.join(BASE, "aset_presentasi")

W, H = 960.0, 540.0
M = 40.0


def rgb(r, g, b):
    return r + (g << 8) + (b << 16)


TEAL = rgb(0, 150, 148)
INK = rgb(26, 35, 50)
MUTED = rgb(90, 101, 119)
WHITE = rgb(255, 255, 255)
ACCENT = rgb(232, 120, 48)


def get_pres(app):
    for i in range(app.Presentations.Count, 0, -1):
        if "Rev02" in app.Presentations(i).Name:
            # prefer pptx
            pass
    pres = None
    ppt_obj = None
    for i in range(1, app.Presentations.Count + 1):
        p = app.Presentations(i)
        if "Rev02" not in p.Name:
            continue
        if p.Name.endswith(".pptx"):
            pres = p
        elif p.Name.endswith(".ppt"):
            ppt_obj = p
    if ppt_obj and ppt_obj is not pres:
        try:
            ppt_obj.Close()
        except Exception:
            pass
    if pres is None:
        if os.path.exists(PPTX):
            pres = app.Presentations.Open(PPTX, WithWindow=True)
        else:
            pres = app.Presentations.Open(PPT, WithWindow=True)
    return pres


def shapes_text(slide):
    out = []
    for i in range(1, slide.Shapes.Count + 1):
        sh = slide.Shapes(i)
        try:
            t = sh.TextFrame.TextRange.Text
            out.append((i, sh, t))
        except Exception:
            pass
    return out


def find_contains(slide, needle):
    for i, sh, t in shapes_text(slide):
        if needle in t:
            return sh
    return None


def set_text(sh, text, size=None, bold=None, color=None):
    tr = sh.TextFrame.TextRange
    tr.Text = text
    if size is not None:
        tr.Font.Size = size
    if bold is not None:
        tr.Font.Bold = -1 if bold else 0
    if color is not None:
        tr.Font.Color.RGB = color


def add_tb(slide, left, top, width, height, text, size=13, bold=False, color=INK, align=1):
    sh = slide.Shapes.AddTextbox(1, left, top, width, height)
    tf = sh.TextFrame
    tf.WordWrap = -1
    tf.MarginLeft = 4
    tf.MarginRight = 4
    tr = tf.TextRange
    tr.Text = text
    tr.Font.Name = "Calibri"
    tr.Font.Size = size
    tr.Font.Bold = -1 if bold else 0
    tr.Font.Color.RGB = color
    tr.ParagraphFormat.Alignment = align
    sh.Line.Visible = 0
    sh.Fill.Visible = 0
    return sh


def bump_small_fonts(slide, min_body=13, min_footer=11):
    """Raise body fonts that are too small; keep huge titles."""
    for i, sh, t in shapes_text(slide):
        tr = sh.TextFrame.TextRange
        try:
            sz = float(tr.Font.Size)
        except Exception:
            continue
        ts = t.strip()
        if " / " in ts and len(ts) <= 10 and ts[0].isdigit():
            if sz < min_footer:
                tr.Font.Size = min_footer
            continue
        if ts.startswith("Kolokium Proposal"):
            if sz < min_footer:
                tr.Font.Size = min_footer
            continue
        # section tags like BAB I
        if sz < min_body and sz >= 9 and len(ts) > 8:
            # don't blow up intentionally tiny labels under 10 that are accents
            if sz <= 11:
                tr.Font.Size = min_body


def fix_outline(pres):
    s = pres.Slides(2)
    sh = find_contains(s, "Latar, rumusan")
    if sh:
        set_text(sh,
                 "Latar · jembatan model (AFT/LSTM/GRU) · rumusan · tujuan · manfaat · ruang lingkup",
                 size=13, color=MUTED)
        print("s02 outline Bab I updated")
    # bump other outline subs
    for needle in ("TPM/CBM/RUL", "Data, 6 lengan", "Gantt bulanan"):
        sh = find_contains(s, needle)
        if sh:
            sh.TextFrame.TextRange.Font.Size = 13
    bump_small_fonts(s)


def fix_opener_bab1(pres):
    s = pres.Slides(3)
    sh = find_contains(s, "Latar belakang, rumusan")
    if sh:
        set_text(sh,
                 "Latar belakang, justifikasi model, rumusan, tujuan, manfaat, dan ruang lingkup",
                 size=16, color=rgb(180, 200, 210))
        print("s03 opener subtitle updated")


def fix_tpm_deepen(pres):
    s = pres.Slides(13)
    # add bridge under title if not present
    if find_contains(s, "Memperdalam Bab I") is None:
        add_tb(s, M, 95, W - 2 * M, 28,
               "Memperdalam Bab I: dari evolusi perawatan ke kerangka CBM/PHM yang menuju RUL.",
               size=13, bold=False, color=MUTED)
        print("s13 deepen bridge added")
    # shift content down slightly if overlapping - check TPM card top
    for i, sh, t in shapes_text(s):
        if t.strip() == "TPM & CBM":
            # move card block if too high
            pass
    bump_small_fonts(s)


def fix_survival_recall(pres):
    s = pres.Slides(15)
    if find_contains(s, "landasan XGBoost AFT") is None:
        # find the long paragraph about Weibull
        sh = find_contains(s, "Weibull")
        if sh:
            old = sh.TextFrame.TextRange.Text.strip()
            extra = (
                " Ini landasan XGBoost AFT yang sudah dijustifikasi di slide jembatan model "
                "dan masuk rumusan masalah."
            )
            if "landasan XGBoost AFT" not in old:
                set_text(sh, old + extra, size=14, color=INK)
                print("s15 AFT recall appended")
        else:
            add_tb(s, M, 430, W - 2 * M, 40,
                   "Ini landasan XGBoost AFT pada slide jembatan model dan rumusan masalah.",
                   size=13, bold=True, color=ACCENT)
            print("s15 AFT recall box added")
    bump_small_fonts(s)


def fix_mcsa_to_ml(pres):
    # slide 16: add outbound bridge
    s16 = pres.Slides(16)
    if find_contains(s16, "masuk ke ketiga arsitektur") is None:
        add_tb(s16, M, 455, W - 2 * M, 28,
               "Fitur X di atas (getaran & arus) masuk ke ketiga arsitektur pada slide berikutnya.",
               size=13, bold=True, color=TEAL)
        print("s16 outbound bridge added")
    bump_small_fonts(s16)

    # slide 17: add inbound bridge under title
    s17 = pres.Slides(17)
    if find_contains(s17, "Fitur dari getaran") is None:
        add_tb(s17, M, 95, W - 2 * M, 28,
               "Fitur dari getaran/MCSA (slide sebelumnya) menjadi masukan XGBoost AFT, LSTM, dan GRU (± weak label).",
               size=13, bold=False, color=MUTED)
        print("s17 inbound bridge added")
    bump_small_fonts(s17)


def fix_sensor_bridge(pres):
    s = pres.Slides(19)
    if find_contains(s, "Setelah membahas label") is None:
        add_tb(s, M, 95, W - 2 * M, 36,
               "Setelah membahas label (weak supervision): bagaimana sinyal sampai menjadi fitur — "
               "dijelaskan sebagai konteks, bukan objek utama penelitian.",
               size=13, bold=False, color=MUTED)
        print("s19 sensor bridge added")
    bump_small_fonts(s)


def fix_tujuan_numbered(pres):
    s = pres.Slides(10)
    sh = find_contains(s, "Kerangka weak-supervised")
    if sh and "1." not in sh.TextFrame.TextRange.Text[:5] and "1)" not in sh.TextFrame.TextRange.Text[:5]:
        # rewrite tujuan bullets numbered to mirror rumusan
        text = (
            "1. Mengembangkan pembentukan weak label (selang) dari pola riwayat kerusakan untuk pelatihan RUL.\r"
            "2. Merumuskan XGBoost AFT, LSTM, dan GRU — masing-masing tanpa dan dengan weak label — pada data & metrik sama.\r"
            "3. Mengevaluasi apakah weak label meningkatkan kinerja (RMSE & skor) pada ketiga arsitektur.\r"
            "4. Menyediakan tabel fitur dari node biaya-rendah pada testbed 60 W (data pendukung)."
        )
        set_text(sh, text, size=13, color=INK)
        # space after
        try:
            for i in range(1, sh.TextFrame.TextRange.Paragraphs().Count + 1):
                sh.TextFrame.TextRange.Paragraphs(i).ParagraphFormat.SpaceAfter = 8
        except Exception:
            pass
        print("s10 tujuan numbered")
    # manfaat keep but bump font
    sh2 = find_contains(s, "Teoretis")
    if sh2:
        sh2.TextFrame.TextRange.Font.Size = 13
    bump_small_fonts(s)


def enrich_latar_caption(pres):
    """Ensure slide 4-7 have clear forward links where thin."""
    s5 = pres.Slides(5)
    if find_contains(s5, "Tantangan berikutnya") is None:
        # soft forward link if space
        if find_contains(s5, "cold-start") is None:
            add_tb(s5, M, 455, W - 2 * M, 28,
                   "Tantangan berikutnya: cold-start saat sensor baru dipasang (slide berikutnya).",
                   size=13, bold=False, color=MUTED)
            print("s05 forward link added")
    s6 = pres.Slides(6)
    if find_contains(s6, "Diperjelas di slide berikutnya") is None:
        add_tb(s6, M, 455, W - 2 * M, 28,
               "Diperjelas di slide berikutnya: memisahkan fitur (X) dari label (Y / weak label).",
               size=13, bold=False, color=MUTED)
        print("s06 forward link added")
    bump_small_fonts(pres.Slides(4))
    bump_small_fonts(s5)
    bump_small_fonts(s6)
    bump_small_fonts(pres.Slides(7))
    bump_small_fonts(pres.Slides(8))
    bump_small_fonts(pres.Slides(9))


def enrich_metode_links(pres):
    s23 = find_contains(pres.Slides(23), "Hanya penyandian")
    s24 = pres.Slides(24)
    if find_contains(s24, "Menjawab rumusan") is None:
        add_tb(s24, M, 455, W - 2 * M, 28,
               "Menjawab rumusan 2–3: enam sel eksperimen pada data/metrik yang sama.",
               size=13, bold=True, color=TEAL)
        print("s24 link to rumusan added")
    s28 = pres.Slides(28)
    if find_contains(s28, "Mengacu tangga") is None:
        add_tb(s28, M, 455, W - 2 * M, 28,
               "Mengacu tangga 3 tahap (Bab I) dan gate data Januari 2027 pada Gantt.",
               size=13, bold=False, color=MUTED)
        print("s28 link to tangga/gantt added")
    for i in range(22, 30):
        bump_small_fonts(pres.Slides(i))


def bump_all(pres):
    for i in range(1, pres.Slides.Count + 1):
        bump_small_fonts(pres.Slides(i))


def renumber(pres):
    total = pres.Slides.Count
    for i in range(1, total + 1):
        s = pres.Slides(i)
        for _, sh, t in shapes_text(s):
            ts = t.strip()
            if " / " in ts and len(ts) <= 10 and ts[0].isdigit():
                set_text(sh, "%d / %d" % (i, total), size=11, color=MUTED)
    return total


def export_range(pres, a, b):
    os.makedirs(PREVIEW, exist_ok=True)
    for i in range(a, b + 1):
        path = os.path.join(PREVIEW, "s%02d.png" % i)
        pres.Slides(i).Export(path, "PNG", 1600, 900)
        print("exported", i)


def save_both(pres):
    # save current
    try:
        pres.Save()
    except Exception as e:
        print("Save warn", e)
    # ensure pptx
    try:
        if not pres.FullName.lower().endswith(".pptx"):
            # close locking pptx copies
            pass
        # write pptx
        app = pres.Application
        for i in range(app.Presentations.Count, 0, -1):
            n = app.Presentations(i).Name
            if n == os.path.basename(PPT):
                try:
                    app.Presentations(i).Close()
                except Exception:
                    pass
        if os.path.exists(PPT):
            try:
                os.remove(PPT)
            except Exception:
                pass
        # If we are on pptx, SaveAs ppt
        if pres.FullName.lower().endswith(".pptx"):
            pres.SaveAs(PPTX)  # refresh
            try:
                pres.SaveAs(PPT, 1)
                print("saved ppt")
            except Exception as e:
                print("ppt save fail", e)
        else:
            if os.path.exists(PPTX):
                try:
                    os.remove(PPTX)
                except Exception as e:
                    print("rm pptx", e)
            pres.SaveAs(PPTX, 24)
            print("saved pptx")
    except Exception as e:
        print("save_both", e)


def main():
    app = win32com.client.Dispatch("PowerPoint.Application")
    app.Visible = -1
    pres = get_pres(app)
    print("editing", pres.FullName, "n=", pres.Slides.Count)

    print("--- slide 2 outline ---")
    fix_outline(pres)
    print("--- slide 3 opener ---")
    fix_opener_bab1(pres)
    print("--- slides 4-9 enrich ---")
    enrich_latar_caption(pres)
    print("--- slide 10 tujuan ---")
    fix_tujuan_numbered(pres)
    print("--- slide 11 bump ---")
    bump_small_fonts(pres.Slides(11))
    print("--- slide 13 TPM ---")
    fix_tpm_deepen(pres)
    print("--- slide 15 survival ---")
    fix_survival_recall(pres)
    print("--- slides 16-17 ---")
    fix_mcsa_to_ml(pres)
    print("--- slide 19 sensor ---")
    fix_sensor_bridge(pres)
    print("--- metode links ---")
    enrich_metode_links(pres)
    print("--- bump all fonts ---")
    bump_all(pres)
    print("--- renumber ---")
    n = renumber(pres)
    print("total", n)

    # Fix potential overlap on s13: if bridge at y=95 overlaps header line at 86 - ok
    # On s17 bridge at 95 may overlap first row - check and nudge matrix down if needed
    s17 = pres.Slides(17)
    # if rows start around 110, bridge at 95 is fine with 28px height ending ~123
    # nudge model rows if first navy bar top < 125
    for i in range(1, s17.Shapes.Count + 1):
        sh = s17.Shapes(i)
        try:
            t = sh.TextFrame.TextRange.Text.strip()
        except Exception:
            continue
        if t == "XGBoost AFT" and sh.Top < 130:
            # move all content below bridge - skip complex; instead shorten bridge top
            pass

    # s13: move "TPM & CBM" content if bridge overlaps
    s13 = pres.Slides(13)
    bridge = find_contains(s13, "Memperdalam Bab I")
    for i, sh, t in shapes_text(s13):
        if t.strip() in ("TPM & CBM",) or t.startswith("• TPM:"):
            if bridge and sh.Top < 130:
                sh.Top = sh.Top + 25
    # also move picture if any
    for i in range(1, s13.Shapes.Count + 1):
        sh = s13.Shapes(i)
        if sh.Type == 13 and sh.Top < 140:
            sh.Top = sh.Top + 25

    # s19: nudge picture if bridge overlaps
    s19 = pres.Slides(19)
    for i in range(1, s19.Shapes.Count + 1):
        sh = s19.Shapes(i)
        if sh.Type == 13 and sh.Top < 140:
            sh.Top = max(sh.Top, 140)

    # s16: footer conflict with bridge at 455 - ok above footer 512

    save_both(pres)
    print("--- export all ---")
    export_range(pres, 1, pres.Slides.Count)
    print("done")


if __name__ == "__main__":
    main()
