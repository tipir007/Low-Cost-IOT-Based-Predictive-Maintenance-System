# -*- coding: utf-8 -*-
"""Build Presentasi_Proposal_Christopher.ppt from the GEMO template."""
import os
import shutil
import win32com.client

BASE = r"d:\training\Android studio\Project\site\thesis\Proposal Thesis"
SRC = os.path.join(BASE, "Journal Style Powerpoint Template by GEMO EDITS.pptx")
PPTX = os.path.join(BASE, "Presentasi_Proposal_Christopher.pptx")
PPT = os.path.join(BASE, "Presentasi_Proposal_Christopher.ppt")
ASET = os.path.join(BASE, "aset_presentasi")
PREVIEW = os.path.join(ASET, "_preview")

TITLE = (
    "Sistem Predictive Maintenance Berbasis IoT Biaya-Rendah dengan "
    "Pemanfaatan Riwayat Kerusakan Historis sebagai Weak-Label untuk "
    "Estimasi Remaining Useful Life pada Mesin Industri Manufaktur"
)


def collect_text_shapes(shape, acc):
    try:
        if shape.Type == 6:
            for i in range(1, shape.GroupItems.Count + 1):
                collect_text_shapes(shape.GroupItems(i), acc)
            return
    except Exception:
        pass
    try:
        _ = shape.TextFrame.TextRange.Text
        acc.append(shape)
    except Exception:
        pass


def slide_texts(slide):
    acc = []
    for i in range(1, slide.Shapes.Count + 1):
        collect_text_shapes(slide.Shapes(i), acc)
    return acc


def set_text(shape, text, size=None, bold=None):
    tr = shape.TextFrame.TextRange
    tr.Text = text
    if size is not None:
        tr.Font.Size = size
    if bold is not None:
        tr.Font.Bold = -1 if bold else 0


def dump(slide, label):
    print("====", label)
    for i, sh in enumerate(slide_texts(slide), 1):
        t = sh.TextFrame.TextRange.Text.replace("\r", " | ")
        print(i, repr(t[:120]))


def clear_filler(slide):
    keys = (
        "quick brown fox",
        "Insert your",
        "Insert short",
        "Insert source",
        "Insert interpretation",
        "They need to analyze",
        "Modern data pipelines",
        "Handling the data",
        "We need a modern",
        "We will combine",
        "The Government want",
        "What we will handling",
        "Particulate Matter",
        "Nitrogen Dioxide",
        "with a diameter",
        ", a toxic gas",
    )
    for sh in slide_texts(slide):
        t = sh.TextFrame.TextRange.Text
        low = t.lower()
        if any(k.lower() in low for k in keys) or t.strip() in {"PM 2.5", "NO2", "Temp", "Humidity", "Precipitation", "Wind Speed", "."}:
            sh.TextFrame.TextRange.Text = ""


def export(pres, idx, name):
    os.makedirs(PREVIEW, exist_ok=True)
    path = os.path.join(PREVIEW, name)
    pres.Slides(idx).Export(path, "PNG", 1680, 945)
    return path


def add_pic(slide, path, left, top, width, height):
    return slide.Shapes.AddPicture(path, 0, -1, left, top, width, height)


def find_by_contains(slide, needle):
    for sh in slide_texts(slide):
        if needle in sh.TextFrame.TextRange.Text:
            return sh
    return None


def set_page_labels(slide, left_no, right_no):
    for sh in slide_texts(slide):
        t = sh.TextFrame.TextRange.Text.strip()
        if t.startswith("PAGE ") and len(t) <= 10:
            # assign left/right by position
            pass
    pages = []
    for sh in slide_texts(slide):
        t = sh.TextFrame.TextRange.Text.strip()
        if t.startswith("PAGE"):
            pages.append(sh)
    pages.sort(key=lambda s: s.Left)
    if len(pages) >= 1:
        set_text(pages[0], "PAGE %s" % left_no, size=12)
    if len(pages) >= 2:
        set_text(pages[1], "PAGE %s" % right_no, size=12)


def prepare_file():
    for p in (PPTX, PPT):
        if os.path.exists(p):
            os.remove(p)
    shutil.copyfile(SRC, PPTX)


def reorder(pres):
    for idx in (15, 9, 4):
        pres.Slides(idx).Delete()
    labels = ["c1", "c2", "c3", "c5", "c6", "c7", "c8", "c10", "c11", "c12", "c13", "c14"]
    for i, lab in enumerate(labels, 1):
        try:
            pres.Slides(i).Tags.Delete("KEEP")
        except Exception:
            pass
        pres.Slides(i).Tags.Add("KEEP", lab)
    desired = ["c1", "c2", "c3", "c8", "c11", "c6", "c5", "c7", "c12", "c10", "c13", "c14"]
    for target_pos, lab in enumerate(desired, start=1):
        cur = None
        for i in range(1, pres.Slides.Count + 1):
            if pres.Slides(i).Tags("KEEP") == lab:
                cur = i
                break
        if cur != target_pos:
            pres.Slides(cur).MoveTo(target_pos)


def fill_slide1(pres):
    s = pres.Slides(1)
    dump(s, "s1 before")
    mapping = {
        "MILESTONE 3": "KOLOKIUM PROPOSAL",
        "URBAN AIR QUALITY & CLIMATE": TITLE,
        "Christopher Roberto": "Christopher Roberto Panjaitan\rNIM M0501252075",
        "CODA RMT - 10": (
            "Magister Statistika dan Sains Data — IPB University\r"
            "Pembimbing 1: Septian Rahardiantoro, M.Si., Ph.D.\r"
            "Pembimbing 2: Sachnaz Desta Oktarina, M.Agr., Ph.D."
        ),
    }
    for sh in slide_texts(s):
        t = sh.TextFrame.TextRange.Text.strip()
        if t in mapping:
            size = 15 if t.startswith("URBAN") else (18 if t.startswith("Christopher") else 14)
            if t == "MILESTONE 3":
                size = 20
            set_text(sh, mapping[t], size=size, bold=True)
    # remove previous logo if any extras
    add_pic(s, os.path.join(ASET, "png_logo_ipb.png"), 18, 18, 72, 72)
    export(pres, 1, "slide01.png")
    dump(s, "s1 after")


def fill_slide2(pres):
    s = pres.Slides(2)
    clear_filler(s)
    dump(s, "s2 before")
    # Replace CONTENT and list
    toc_lines = [
        "Sampul …………………………………… 1",
        "Latar belakang ………………………… 3",
        "Rumusan dan tujuan ………………… 5",
        "Ruang lingkup ………………………… 7",
        "Perawatan, CBM, dan PHM ………… 9",
        "RUL dan survival ……………………… 11",
        "Sinyal dan pustaka model …………… 13",
        "Supervisi lemah ………………………… 15",
        "Celah penelitian ………………………… 17",
        "Yang terkunci & rujukan ……………… 19",
    ]
    # Find largest text block / list items
    texts = slide_texts(s)
    # Replace title CONTENT
    for sh in texts:
        if sh.TextFrame.TextRange.Text.strip() == "CONTENT":
            set_text(sh, "DAFTAR ISI", size=36, bold=True)
        if sh.TextFrame.TextRange.Text.strip().startswith("PAGE"):
            set_text(sh, "PAGE 1", size=12)
    # Collect lines that look like TOC entries and rewrite sequentially
    entries = []
    for sh in texts:
        t = sh.TextFrame.TextRange.Text.strip()
        if "…" in t or "..." in t or "Topic" in t or t.startswith("Background") or t.startswith("ETL") or t.startswith("Introduction") or t.startswith("Process") or t.startswith("Steps") or t.startswith("Charts") or t.startswith("Interpretation") or t.startswith("Points") or t.startswith("Summary") or t.startswith("Observation") or t.startswith("Conclusion") or t.startswith("References"):
            entries.append(sh)
    entries.sort(key=lambda x: (round(x.Top), round(x.Left)))
    for i, sh in enumerate(entries):
        if i < len(toc_lines):
            set_text(sh, toc_lines[i], size=14, bold=False)
        else:
            set_text(sh, "")
    export(pres, 2, "slide02.png")


def fill_slide3(pres):
    s = pres.Slides(3)
    clear_filler(s)
    dump(s, "s3 before")
    for sh in slide_texts(s):
        t = sh.TextFrame.TextRange.Text.strip()
        if t == "BACKGROUND":
            set_text(sh, "LATAR BELAKANG", size=28, bold=True)
        elif t == "SOLUTIONS":
            set_text(sh, "PELUANG LABEL", size=28, bold=True)
    # Fill empty-ish body boxes with our bullets by finding shapes with little text left
    bodies = [sh for sh in slide_texts(s) if len(sh.TextFrame.TextRange.Text.strip()) < 5 and sh.Width > 150 and sh.Height > 40]
    bodies.sort(key=lambda x: (round(x.Top), round(x.Left)))
    left_text = (
        "Perawatan prediktif menuntut estimasi Remaining Useful Life (RUL).\r"
        "Model berbasis data biasanya butuh run-to-failure berlabel kuat.\r"
        "Pada mesin industri, siklus penuh sering belum tersedia (cold-start)."
    )
    right_text = (
        "Pabrik punya riwayat kerusakan historis (waktu kejadian).\r"
        "Log itu tidak memuat sinyal sensor dan tidak digabung ke berkas sensor.\r"
        "Bentuk selang waktunya dipakai sebagai pola weak label."
    )
    # Heuristic: place into two largest empty text boxes
    bodies = [sh for sh in slide_texts(s) if sh.Width > 180]
    bodies.sort(key=lambda x: (-x.Width * x.Height, x.Left))
    filled = 0
    for sh in slide_texts(s):
        t = sh.TextFrame.TextRange.Text.strip()
        if t == "" and sh.Height > 60 and sh.Width > 150:
            if filled == 0 and sh.Left < 400:
                set_text(sh, left_text, size=13)
                filled = 1
            elif filled == 1 and sh.Left >= 400:
                set_text(sh, right_text, size=13)
                filled = 2
                break
    if filled < 2:
        # add textboxes
        if filled == 0:
            box = s.Shapes.AddTextbox(1, 40, 120, 300, 200)
            set_text(box, left_text, size=13)
        box = s.Shapes.AddTextbox(1, 520, 120, 300, 200)
        set_text(box, right_text, size=13)
    add_pic(s, os.path.join(ASET, "png_latar_gap.png"), 80, 340, 520, 260)
    set_page_labels(s, "2", "3")
    export(pres, 3, "slide03.png")


def fill_remaining(pres):
    # Slide 4 rumusan/tujuan
    s = pres.Slides(4)
    clear_filler(s)
    for sh in slide_texts(s):
        t = sh.TextFrame.TextRange.Text.strip()
        if t == "TOPIC FIVE" or t.startswith("TOPIC"):
            set_text(sh, "RUMUSAN & TUJUAN", size=28, bold=True)
    # numbered boxes 01-04
    nums = []
    for sh in slide_texts(s):
        t = sh.TextFrame.TextRange.Text.strip()
        if t in {"01", "02", "03", "04"}:
            nums.append(sh)
    contents = {
        "01": "Bagaimana membentuk weak label dari riwayat kerusakan historis untuk pelatihan estimasi RUL?",
        "02": "Bagaimana XGBoost diformulasikan agar weak label masuk ke pelatihan?",
        "03": "Sejauh mana pelatihan dengan weak label meningkatkan kinerja dibanding tanpa weak label pada model yang sama?",
        "04": "Tujuan: bentuk selang label, rumuskan XGBoost AFT, evaluasi RMSE & skor asimetris.",
    }
    # pair each number with nearest text to the right
    for sh in slide_texts(s):
        t = sh.TextFrame.TextRange.Text.strip()
        if t in contents:
            # find sibling text near it
            pass
    for num_sh in slide_texts(s):
        key = num_sh.TextFrame.TextRange.Text.strip()
        if key not in contents:
            continue
        # nearest empty/filler text with similar Top
        candidates = []
        for sh in slide_texts(s):
            if sh == num_sh:
                continue
            if abs(sh.Top - num_sh.Top) < 40 and sh.Left > num_sh.Left:
                candidates.append(sh)
        if candidates:
            candidates.sort(key=lambda x: x.Left)
            set_text(candidates[0], contents[key], size=12)
    set_page_labels(s, "4", "5")
    export(pres, 4, "slide04.png")

    # Slide 5 ruang lingkup
    s = pres.Slides(5)
    clear_filler(s)
    for sh in slide_texts(s):
        t = sh.TextFrame.TextRange.Text.strip()
        if "POINTS" in t or t == "KEYPOINTS":
            set_text(sh, "RUANG LINGKUP", size=28, bold=True)
        if t == "POINTS TO REMEMBER":
            set_text(sh, "BATAS PENELITIAN (Bab 1.5)", size=22, bold=True)
    bullets = [
        "Objek: mesin berputar; perangkat fitur = meja uji motor gearbox 60 W.",
        "Parameter: arus, getaran, suhu.",
        "Log pabrik hanya contoh bentuk selang; dianonimkan; tidak digabung ke sensor.",
        "Validasi: FEMTO-PRONOSTIA (utama), C-MAPSS (metrik).",
        "Studi terbatas pada pemodelan; alur sensor hanya informasi asal fitur.",
        "Model dikunci: XGBoost; yang dibedakan hanya ada/tidaknya weak label.",
    ]
    empties = [sh for sh in slide_texts(s) if sh.TextFrame.TextRange.Text.strip() in {"", "01", "02", "03"} or sh.TextFrame.TextRange.Text.strip().startswith("Insert")]
    # rewrite short caption boxes
    caps = [sh for sh in slide_texts(s) if sh.Width > 100 and sh.Height < 80]
    caps.sort(key=lambda x: (round(x.Top), round(x.Left)))
    bi = 0
    for sh in slide_texts(s):
        t = sh.TextFrame.TextRange.Text.strip()
        if t.startswith("Insert") or (t == "" and sh.Height > 30 and sh.Width > 120):
            if bi < len(bullets):
                set_text(sh, bullets[bi], size=11)
                bi += 1
    add_pic(s, os.path.join(ASET, "png_meja_uji_motor.png"), 720, 120, 90, 200)
    add_pic(s, os.path.join(ASET, "png_nameplate_motor.png"), 820, 140, 160, 120)
    set_page_labels(s, "6", "7")
    export(pres, 5, "slide05.png")

    # Slide 6 PHM
    s = pres.Slides(6)
    clear_filler(s)
    for sh in slide_texts(s):
        t = sh.TextFrame.TextRange.Text.strip()
        if t in {"PROCESS", "TOPIC THREE", "STEPS"} or t.startswith("TOPIC"):
            if "STEP" in t:
                set_text(sh, "CBM → PHM", size=24, bold=True)
            else:
                set_text(sh, "PERAWATAN & PHM", size=24, bold=True)
    box = s.Shapes.AddTextbox(1, 40, 80, 420, 160)
    set_text(
        box,
        "Nakajima (1988): TPM dan zero breakdown.\r"
        "Mobley (2002): perawatan prediktif berbasis kebutuhan nyata.\r"
        "Jardine et al. (2006): CBM = akuisisi, pemrosesan, keputusan.",
        size=13,
    )
    add_pic(s, os.path.join(ASET, "png_phm_4proses.png"), 40, 280, 880, 240)
    set_page_labels(s, "8", "9")
    export(pres, 6, "slide06.png")

    # Slide 7 RUL survival
    s = pres.Slides(7)
    clear_filler(s)
    for sh in slide_texts(s):
        t = sh.TextFrame.TextRange.Text.strip()
        if t.startswith("TOPIC") or t == "TOPIC TWO":
            set_text(sh, "RUL & SURVIVAL", size=28, bold=True)
    box = s.Shapes.AddTextbox(1, 40, 70, 450, 120)
    set_text(
        box,
        "RUL: sisa waktu operasi sebelum fungsi gagal.\r"
        "Metrik tinjauan: RMSE dan skor asimetris (Saxena et al. 2008).\r"
        "Survival: Weibull; Kaplan–Meier; Cox — relevan untuk label berbentuk selang/tersensor.",
        size=13,
    )
    add_pic(s, os.path.join(ASET, "png_rumus_rmse.png"), 40, 220, 420, 120)
    add_pic(s, os.path.join(ASET, "png_rumus_skor.png"), 480, 220, 420, 120)
    set_page_labels(s, "10", "11")
    export(pres, 7, "slide07.png")

    # Slide 8 sinyal
    s = pres.Slides(8)
    clear_filler(s)
    for sh in slide_texts(s):
        t = sh.TextFrame.TextRange.Text.strip()
        if "TOPIC" in t or t == "TOPIC FOUR":
            set_text(sh, "SINYAL & MODEL", size=26, bold=True)
    box = s.Shapes.AddTextbox(1, 30, 60, 400, 110)
    set_text(
        box,
        "Fitur: RMS, kurtosis, suhu, arus/MCSA.\r"
        "Pustaka: random forest, LSTM, CNN (label kuat).\r"
        "Model dikaji: XGBoost + accelerated failure time (Chen & Guestrin 2016; Barnwal et al. 2022).",
        size=12,
    )
    add_pic(s, os.path.join(ASET, "png_alur_fitur.png"), 30, 180, 500, 130)
    add_pic(s, os.path.join(ASET, "png_rumus_rms.png"), 30, 320, 300, 90)
    add_pic(s, os.path.join(ASET, "png_rumus_kurtosis.png"), 340, 320, 300, 90)
    add_pic(s, os.path.join(ASET, "png_node_sensor.png"), 650, 60, 220, 165)
    add_pic(s, os.path.join(ASET, "png_suhu_pembacaan.png"), 650, 240, 220, 105)
    add_pic(s, os.path.join(ASET, "png_pzem.png"), 880, 60, 100, 130)
    cap = s.Shapes.AddTextbox(1, 650, 360, 300, 50)
    set_text(cap, "Sesi 1 (13 Nov 2026): I2C 0x68/0x69; suhu 28,1 °C. Steker 220 V dicabut.", size=10)
    set_page_labels(s, "12", "13")
    export(pres, 8, "slide08.png")

    # Slide 9 weakly
    s = pres.Slides(9)
    clear_filler(s)
    for sh in slide_texts(s):
        t = sh.TextFrame.TextRange.Text.strip()
        if t in {"SUMMARY", "OBSERVATION"}:
            set_text(sh, "SUPERVISI LEMAH" if t == "SUMMARY" else "TIGA JENIS (Zhou 2018)", size=24, bold=True)
    box = s.Shapes.AddTextbox(1, 40, 90, 400, 160)
    set_text(
        box,
        "1. Tidak lengkap — label tidak di setiap titik waktu.\r"
        "2. Tidak persis — granularitas kasar (kejadian, bukan tingkat degradasi).\r"
        "3. Tidak akurat — kemungkinan kesalahan pencatatan.\r"
        "Riwayat kerusakan historis masuk ke ketiga jenis itu.",
        size=13,
    )
    add_pic(s, os.path.join(ASET, "png_selang_weak_label.png"), 40, 280, 700, 250)
    set_page_labels(s, "14", "15")
    export(pres, 9, "slide09.png")

    # Slide 10 gap table
    s = pres.Slides(10)
    clear_filler(s)
    for sh in slide_texts(s):
        t = sh.TextFrame.TextRange.Text.strip()
        if "CHART" in t or "INTERPRETATION" in t or t.startswith("TOPIC"):
            set_text(sh, "CELAH PENELITIAN" if "CHART" in t or "TOPIC" in t else "RINGKASAN TABEL 1", size=24, bold=True)
    # native table
    rows = [
        ("Penulis", "Celah utama"),
        ("Saxena et al. 2008", "Mengandalkan run-to-failure lengkap"),
        ("Nectoux et al. 2012", "Label lab, bukan log lapangan"),
        ("Babu / Zheng", "LSTM/CNN butuh strong label"),
        ("Lei et al. 2018", "Weak-label dari log belum dibahas"),
        ("Zhou 2018", "Kerangka lemah belum ke RUL PdM"),
    ]
    tbl_shape = s.Shapes.AddTable(len(rows), 2, 40, 100, 600, 280)
    table = tbl_shape.Table
    for r, (a, b) in enumerate(rows, start=1):
        table.Cell(r, 1).Shape.TextFrame.TextRange.Text = a
        table.Cell(r, 2).Shape.TextFrame.TextRange.Text = b
        table.Cell(r, 1).Shape.TextFrame.TextRange.Font.Size = 11
        table.Cell(r, 2).Shape.TextFrame.TextRange.Font.Size = 11
    note = s.Shapes.AddTextbox(1, 40, 400, 600, 60)
    set_text(note, "Celah yang diisi: satu model XGBoost, dibandingkan tanpa dan dengan weak label dari pola log historis.", size=12)
    set_page_labels(s, "16", "17")
    export(pres, 10, "slide10.png")

    # Slide 11 locked
    s = pres.Slides(11)
    clear_filler(s)
    for sh in slide_texts(s):
        t = sh.TextFrame.TextRange.Text.strip()
        if t in {"CONCLUSION", "REFERENCES"}:
            set_text(sh, "YANG TERKUNCI" if t == "CONCLUSION" else "RUJUKAN KUNCI", size=24, bold=True)
    box = s.Shapes.AddTextbox(1, 40, 80, 420, 140)
    set_text(
        box,
        "Satu model XGBoost AFT.\r"
        "Fitur, split, dan pengaturan pohon sama.\r"
        "Yang berubah: penyandian label (tanpa vs dengan weak label).\r"
        "FEMTO-PRONOSTIA utama; C-MAPSS metrik; meja uji 60 W = fitur.",
        size=13,
    )
    rows = [
        ("Sumber", "Peran"),
        ("Data publik run-to-failure", "Latih & uji model"),
        ("Meja uji gearbox 60 W", "Sumber fitur perangkat"),
        ("Catatan kerusakan pabrik", "Contoh selang; tidak digabung"),
    ]
    tbl_shape = s.Shapes.AddTable(len(rows), 2, 40, 240, 500, 160)
    table = tbl_shape.Table
    for r, (a, b) in enumerate(rows, start=1):
        table.Cell(r, 1).Shape.TextFrame.TextRange.Text = a
        table.Cell(r, 2).Shape.TextFrame.TextRange.Text = b
        table.Cell(r, 1).Shape.TextFrame.TextRange.Font.Size = 11
        table.Cell(r, 2).Shape.TextFrame.TextRange.Font.Size = 11
    refs = s.Shapes.AddTextbox(1, 560, 80, 360, 320)
    set_text(
        refs,
        "Chen & Guestrin 2016\r"
        "Barnwal et al. 2022\r"
        "Zhou 2018\r"
        "Lei et al. 2018\r"
        "Saxena et al. 2008\r"
        "Nectoux et al. 2012\r"
        "Jardine et al. 2006\r"
        "Si et al. 2011",
        size=13,
    )
    add_pic(s, os.path.join(ASET, "png_meja_uji_motor.png"), 860, 300, 70, 150)
    set_page_labels(s, "18", "19")
    export(pres, 11, "slide11.png")

    # Slide 12 thanks
    s = pres.Slides(12)
    for sh in slide_texts(s):
        t = sh.TextFrame.TextRange.Text.strip()
        if "THANK" in t:
            set_text(sh, "TERIMA KASIH", size=40, bold=True)
        elif "LISTENING" in t:
            set_text(sh, "Diskusi dan masukan kolokium sangat diharapkan.", size=16)
        elif "GROUP" in t:
            set_text(sh, "Christopher Roberto Panjaitan\rM0501252075", size=16, bold=True)
        elif "Subject" in t or "Insert Subject" in t:
            set_text(
                sh,
                "Pembimbing 1: Septian Rahardiantoro, M.Si., Ph.D.\r"
                "Pembimbing 2: Sachnaz Desta Oktarina, M.Agr., Ph.D.\r"
                "Magister Statistika dan Sains Data — IPB University",
                size=13,
            )
    add_pic(s, os.path.join(ASET, "png_logo_ipb.png"), 40, 40, 70, 70)
    export(pres, 12, "slide12.png")


def main():
    prepare_file()
    ppt = win32com.client.DispatchEx("PowerPoint.Application")
    ppt.Visible = 1
    pres = ppt.Presentations.Open(PPTX, WithWindow=True)
    try:
        reorder(pres)
        print("slides", pres.Slides.Count)
        fill_slide1(pres)
        fill_slide2(pres)
        fill_slide3(pres)
        fill_remaining(pres)
        # verify no leftover fox
        for i in range(1, pres.Slides.Count + 1):
            for sh in slide_texts(pres.Slides(i)):
                t = sh.TextFrame.TextRange.Text
                if "quick brown" in t.lower() or "URBAN AIR" in t or "MILESTONE 3" in t:
                    print("LEFTOVER", i, t[:60])
        pres.Save()
        if os.path.exists(PPT):
            try:
                os.remove(PPT)
            except Exception:
                pass
        # Save as legacy ppt as requested
        try:
            pres.SaveAs(PPT, 1)
            print("saved-ppt", PPT)
        except Exception as exc:
            print("ppt-save-failed", exc)
            alt = os.path.join(BASE, "Presentasi_Proposal_Christopher.ppt")
            print("pptx kept at", PPTX)
        print("saved-pptx", PPTX)
    finally:
        pres.Close()
        ppt.Quit()


if __name__ == "__main__":
    main()
