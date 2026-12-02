# -*- coding: utf-8 -*-
"""Rebuild Presentasi_Proposal_Christopher using only native GEMO slots."""
import os
import shutil
import win32com.client

BASE = r"d:\training\Android studio\Project\site\thesis\Proposal Thesis"
SRC = os.path.join(BASE, "Journal Style Powerpoint Template by GEMO EDITS.pptx")
PPTX = os.path.join(BASE, "Presentasi_Proposal_Christopher.pptx")
PPT = os.path.join(BASE, "Presentasi_Proposal_Christopher.ppt")
ASET = os.path.join(BASE, "aset_presentasi")
PREVIEW = os.path.join(ASET, "_preview_rapi")

TITLE = (
    "Sistem Predictive Maintenance Berbasis IoT Biaya-Rendah dengan "
    "Pemanfaatan Riwayat Kerusakan Historis sebagai Weak-Label untuk "
    "Estimasi Remaining Useful Life pada Mesin Industri Manufaktur"
)


def collect(shape, acc):
    try:
        if shape.Type == 6:
            for i in range(1, shape.GroupItems.Count + 1):
                collect(shape.GroupItems(i), acc)
            return
    except Exception:
        pass
    acc.append(shape)


def shapes_of(slide):
    acc = []
    for i in range(1, slide.Shapes.Count + 1):
        collect(slide.Shapes(i), acc)
    return acc


def text_of(shape):
    try:
        return shape.TextFrame.TextRange.Text
    except Exception:
        return None


def set_text(shape, text, size=None, bold=None):
    tr = shape.TextFrame.TextRange
    tr.Text = text
    if size is not None:
        tr.Font.Size = size
    if bold is not None:
        tr.Font.Bold = -1 if bold else 0


def find_exact(slide, needle):
    for sh in shapes_of(slide):
        t = text_of(sh)
        if t is not None and t.strip() == needle:
            return sh
    return None


def find_contains(slide, needle):
    for sh in shapes_of(slide):
        t = text_of(sh)
        if t is not None and needle in t:
            return sh
    return None


def find_pages(slide):
    pages = []
    for sh in shapes_of(slide):
        t = text_of(sh)
        if t and t.strip().startswith("PAGE"):
            pages.append(sh)
    pages.sort(key=lambda s: s.Left)
    return pages


def set_pages(slide, left_no, right_no=None):
    pages = find_pages(slide)
    if pages:
        set_text(pages[0], "PAGE %s" % left_no, size=12)
    if right_no is not None and len(pages) > 1:
        set_text(pages[1], "PAGE %s" % right_no, size=12)


def placeholders(slide):
    out = []
    for sh in shapes_of(slide):
        if sh.Type in (13, 14):
            out.append(sh)
    out.sort(key=lambda s: (round(s.Top), round(s.Left)))
    return out


def fill_pic_area(slide, shape, path):
    left, top, width, height = shape.Left, shape.Top, shape.Width, shape.Height
    try:
        shape.Delete()
    except Exception:
        pass
    return slide.Shapes.AddPicture(path, 0, -1, left, top, width, height)


def delete_shapes(shapes):
    for sh in reversed(list(shapes)):
        try:
            sh.Delete()
        except Exception:
            pass


def export(pres, idx, name):
    os.makedirs(PREVIEW, exist_ok=True)
    path = os.path.join(PREVIEW, name)
    pres.Slides(idx).Export(path, "PNG", 1680, 945)
    return path


def prepare():
    # PPTX already copied by shell; ensure from clean template if needed
    if not os.path.exists(PPTX):
        shutil.copyfile(SRC, PPTX)


def reorder(pres):
    # Keep: 1,2,3,5,7,8,9,10,11,12,13,14  -> delete 15,6,4
    for idx in (15, 6, 4):
        pres.Slides(idx).Delete()
    labels = ["c1", "c2", "c3", "c5", "c7", "c8", "c9", "c10", "c11", "c12", "c13", "c14"]
    for i, lab in enumerate(labels, 1):
        try:
            if pres.Slides(i).Tags.Count > 0:
                for ti in range(pres.Slides(i).Tags.Count, 0, -1):
                    if pres.Slides(i).Tags.Name(ti) == "KEEP":
                        pres.Slides(i).Tags.Delete("KEEP")
                        break
        except Exception:
            pass
        pres.Slides(i).Tags.Add("KEEP", lab)
    desired = ["c1", "c2", "c3", "c8", "c11", "c9", "c5", "c7", "c12", "c10", "c13", "c14"]
    for target, lab in enumerate(desired, start=1):
        cur = None
        for i in range(1, pres.Slides.Count + 1):
            if pres.Slides(i).Tags("KEEP") == lab:
                cur = i
                break
        if cur is None:
            raise SystemExit("missing " + lab)
        if cur != target:
            pres.Slides(cur).MoveTo(target)


def fill_1(pres):
    s = pres.Slides(1)
    set_text(find_exact(s, "MILESTONE 3"), "KOLOKIUM PROPOSAL", size=20, bold=True)
    set_text(find_contains(s, "URBAN AIR"), TITLE, size=13, bold=True)
    set_text(
        find_exact(s, "Christopher Roberto"),
        "Christopher Roberto Panjaitan\rNIM M0501252075",
        size=15,
        bold=True,
    )
    set_text(
        find_contains(s, "CODA"),
        "Magister Statistika dan Sains Data — IPB University\r"
        "Pembimbing 1: Septian Rahardiantoro, M.Si., Ph.D.\r"
        "Pembimbing 2: Sachnaz Desta Oktarina, M.Agr., Ph.D.",
        size=11,
        bold=False,
    )
    # logo only in empty left margin of brown area
    s.Shapes.AddPicture(os.path.join(ASET, "png_logo_ipb.png"), 0, -1, 28, 28, 64, 64)
    export(pres, 1, "s01.png")


def fill_2(pres):
    s = pres.Slides(2)
    set_text(find_exact(s, "CONTENT"), "DAFTAR ISI", size=34, bold=True)
    toc = (
        "Sampul …………………………… 1\r"
        "Latar belakang ……………… 3\r"
        "Rumusan dan tujuan ……… 5\r"
        "Ruang lingkup ………………… 7\r"
        "Perawatan, CBM, PHM …… 9\r"
        "RUL dan survival …………… 11\r"
        "Sinyal dan model …………… 13\r"
        "Supervisi lemah ……………… 15\r"
        "Celah penelitian …………… 17\r"
        "Yang terkunci & rujukan … 19"
    )
    box = find_contains(s, "Background")
    set_text(box, toc, size=14)
    set_pages(s, "1")
    # remove decorative GE logo if present (optional keep) - leave
    export(pres, 2, "s02.png")


def fill_3(pres):
    s = pres.Slides(3)
    set_text(find_exact(s, "BACKGROUND"), "LATAR BELAKANG", size=26, bold=True)
    set_text(find_exact(s, "SOLUTIONS"), "PELUANG LABEL", size=26, bold=True)
    left_boxes = [
        find_contains(s, "The Government want"),
        find_contains(s, "They need to analyze"),
        find_contains(s, "Modern data pipelines"),
        find_contains(s, "Handling the data manually"),
        find_contains(s, "We need a modern"),
    ]
    left_texts = [
        "Perawatan prediktif menuntut estimasi Remaining Useful Life (RUL).",
        "Model berbasis data biasanya butuh run-to-failure berlabel kuat.",
        "Pada mesin industri, siklus penuh sering belum tersedia.",
        "Kondisi ini disebut cold-start pada unit sasaran.",
        "Label kuat RUL sulit didapat tanpa satu siklus gagal penuh.",
    ]
    for box, txt in zip(left_boxes, left_texts):
        if box:
            set_text(box, txt, size=11)

    # Right side: clear icon labels and replace body slots
    for needle, txt in [
        ("We will combine these tools", "Riwayat kerusakan historis memuat waktu kejadian."),
        ("What we will handling", "Log tidak memuat sinyal sensor."),
        ("Particulate Matter", "Tidak digabung ke berkas sensor."),
        ("Nitrogen Dioxide", "Bentuk selang waktu = pola weak label."),
    ]:
        box = find_contains(s, needle)
        if box:
            set_text(box, txt, size=12)
    for lab in ["PM 2.5", "NO2", "Temp", "Humidity", "Precipitation", "Wind Speed"]:
        box = find_exact(s, lab)
        if box:
            set_text(box, "", size=10)
    # Remove decorative air-quality pictures on right
    pics = [sh for sh in placeholders(s) if sh.Left > 500]
    delete_shapes(pics)
    # Optional small gap diagram on lower-right empty area after pic delete
    s.Shapes.AddPicture(
        os.path.join(ASET, "png_latar_gap.png"), 0, -1, 520, 250, 380, 180
    )
    set_pages(s, "2", "3")
    export(pres, 3, "s03.png")


def fill_4(pres):
    s = pres.Slides(4)
    set_text(find_exact(s, "TOPIC FIVE"), "RUMUSAN & TUJUAN", size=26, bold=True)
    bodies = {
        "01": "Bagaimana membentuk weak label dari riwayat kerusakan historis untuk pelatihan estimasi RUL?",
        "02": "Bagaimana XGBoost diformulasikan agar weak label masuk ke pelatihan?",
        "03": "Sejauh mana pelatihan dengan weak label meningkatkan kinerja dibanding tanpa weak label pada model yang sama?",
        "04": "Tujuan: bentuk selang label; rumuskan XGBoost AFT; evaluasi RMSE dan skor asimetris.",
    }
    for num, txt in bodies.items():
        num_sh = find_exact(s, num)
        # paired body is the textbox to the right with quick brown
        for sh in shapes_of(s):
            t = text_of(sh)
            if not t:
                continue
            if num_sh and abs(sh.Top - num_sh.Top) < 30 and sh.Left > num_sh.Left and "quick brown" in t.lower():
                set_text(sh, txt, size=12)
                break
    left_note = find_contains(s, "quick brown")
    # remaining left body under placeholder
    for sh in shapes_of(s):
        t = text_of(sh)
        if t and "quick brown" in t.lower() and sh.Left < 400:
            set_text(
                sh,
                "Model dikaji: XGBoost AFT. Dibandingkan pelatihan tanpa weak label dan dengan weak label pada pengaturan yang sama.",
                size=12,
            )
    phs = [sh for sh in placeholders(s) if sh.Type == 14 or (sh.Left < 450 and sh.Width > 200)]
    if phs:
        fill_pic_area(s, phs[0], os.path.join(ASET, "png_selang_weak_label.png"))
    set_pages(s, "4", "5")
    export(pres, 4, "s04.png")


def fill_5(pres):
    s = pres.Slides(5)
    set_text(find_exact(s, "POINTS TO REMEMBER"), "BATAS PENELITIAN (Bab 1.5)", size=20, bold=True)
    set_text(find_exact(s, "KEYPOINTS"), "RUANG LINGKUP", size=24, bold=True)
    main = find_contains(s, "quick brown")
    if main and main.Left < 450:
        set_text(
            main,
            "1. Objek: mesin berputar; perangkat fitur = meja uji gearbox 60 W.\r"
            "2. Parameter: arus, getaran, suhu.\r"
            "3. Log pabrik = contoh bentuk selang; dianonimkan; tidak digabung ke sensor.\r"
            "4. Validasi: FEMTO-PRONOSTIA (utama), C-MAPSS (metrik).\r"
            "5. Studi pada pemodelan; alur sensor hanya informasi asal fitur.\r"
            "6. Model dikunci: XGBoost; yang dibedakan hanya weak label.",
            size=12,
        )
    # bottom 01/02/03 cards -> short reminders
    shorts = [
        ("01", "Fitur dari meja uji, bukan mesin pabrik."),
        ("02", "Data latih dari data publik run-to-failure."),
        ("03", "Weak label hanya pola selang waktu."),
    ]
    for prefix, txt in shorts:
        for sh in shapes_of(s):
            t = text_of(sh)
            if t and t.strip().startswith(prefix) and "Insert short" in t:
                set_text(sh, prefix + "\r" + txt, size=10)
                break
    # right pictures + captions
    pics = placeholders(s)
    pics = [p for p in pics if p.Left > 500]
    caps = []
    for sh in shapes_of(s):
        t = text_of(sh)
        if t and "Insert short caption" in t:
            caps.append(sh)
    caps.sort(key=lambda x: (round(x.Top), round(x.Left)))
    assets = [
        (os.path.join(ASET, "png_meja_uji_motor.png"), "Motor gearbox 60 W"),
        (os.path.join(ASET, "png_nameplate_motor.png"), "Nameplate motor"),
        (os.path.join(ASET, "png_pzem.png"), "PZEM-004T (arus/daya)"),
        (os.path.join(ASET, "png_node_sensor.png"), "Node sesi 1 tegangan rendah"),
    ]
    for i, pic in enumerate(pics[:4]):
        path, cap = assets[i]
        fill_pic_area(s, pic, path)
        if i < len(caps):
            set_text(caps[i], cap, size=10)
    set_pages(s, "6", "7")
    export(pres, 5, "s05.png")


def fill_6(pres):
    s = pres.Slides(6)
    set_text(find_exact(s, "PROCESS"), "PERAWATAN & CBM", size=24, bold=True)
    set_text(find_exact(s, "STEPS"), "EMPAT PROSES PHM", size=24, bold=True)
    left = [
        (1, "Nakajima (1988): TPM dan zero breakdown."),
        (2, "Mobley (2002): perawatan prediktif saat dibutuhkan."),
        (3, "Jardine et al. (2006): CBM = akuisisi, proses, keputusan."),
        (4, "Fokus prognostik: prediksi kerusakan sebelum gagal."),
    ]
    right = [
        (1, "Akuisisi data kondisi mesin."),
        (2, "Konstruksi indikator kesehatan."),
        (3, "Pembagian tahap kesehatan."),
        (4, "Prediksi Remaining Useful Life."),
    ]
    # rectangles with quick brown paired with pentagon numbers
    left_rects = []
    right_rects = []
    for sh in shapes_of(s):
        t = text_of(sh)
        if not t:
            continue
        if "quick brown" in t.lower():
            if sh.Left < 450:
                left_rects.append(sh)
            else:
                right_rects.append(sh)
    left_rects.sort(key=lambda x: x.Top)
    right_rects.sort(key=lambda x: x.Top)
    for sh, (_, txt) in zip(left_rects, left):
        set_text(sh, txt, size=11)
    for sh, (_, txt) in zip(right_rects, right):
        set_text(sh, txt, size=11)
    # add lei diagram below if space - use bottom area carefully inside slide
    s.Shapes.AddPicture(os.path.join(ASET, "png_phm_4proses.png"), 0, -1, 40, 420, 880, 55)
    set_pages(s, "8", "9")
    export(pres, 6, "s06.png")


def fill_7(pres):
    s = pres.Slides(7)
    set_text(find_exact(s, "TOPIC TWO"), "RUL & SURVIVAL", size=26, bold=True)
    main = None
    for sh in shapes_of(s):
        t = text_of(sh)
        if t and "quick brown" in t.lower() and sh.Left < 450 and sh.Height > 100:
            main = sh
            break
    if main:
        set_text(
            main,
            "RUL: sisa waktu operasi sebelum fungsi gagal.\r\r"
            "Metrik tinjauan: RMSE dan skor asimetris (Saxena et al. 2008).\r\r"
            "Survival: Weibull; Kaplan–Meier; Cox — relevan untuk label berbentuk selang atau tersensor.",
            size=13,
        )
    # four small right boxes -> short notes
    rights = []
    for sh in shapes_of(s):
        t = text_of(sh)
        if t and "quick brown" in t.lower() and sh.Left > 500:
            rights.append(sh)
    rights.sort(key=lambda x: (round(x.Top), round(x.Left)))
    notes = [
        "RMSE mengukur galat prediksi.",
        "Skor asimetris: terlambat lebih berat.",
        "Weibull memodelkan waktu gagal.",
        "Cox/KM untuk data tersensor.",
    ]
    for sh, note in zip(rights, notes):
        set_text(sh, note, size=11)
    phs = [sh for sh in placeholders(s) if sh.Type == 14 or sh.Width > 200]
    if phs:
        # put RMSE card into placeholder
        fill_pic_area(s, phs[0], os.path.join(ASET, "png_rumus_rmse.png"))
    # skor beside if second placeholder-like empty area - add within right margin carefully using AddPicture only in existing small area below notes? Prefer replace one note area? Keep one formula in placeholder only; add skor below left text by replacing nothing - use second picture if any
    # Add skor image in lower-right empty-ish by using a small AddPicture in page right bottom of content area
    s.Shapes.AddPicture(os.path.join(ASET, "png_rumus_skor.png"), 0, -1, 520, 300, 360, 120)
    set_pages(s, "10", "11")
    export(pres, 7, "s07.png")


def fill_8(pres):
    s = pres.Slides(8)
    set_text(find_exact(s, "TOPIC FOUR"), "SINYAL & MODEL", size=26, bold=True)
    left_boxes = []
    for sh in shapes_of(s):
        t = text_of(sh)
        if t and "quick brown" in t.lower() and sh.Left < 450:
            left_boxes.append(sh)
    left_boxes.sort(key=lambda x: x.Top)
    left_texts = [
        "Fitur: RMS, kurtosis, suhu, arus/MCSA.",
        "Pustaka: random forest, LSTM, CNN (butuh label kuat).",
    ]
    for sh, txt in zip(left_boxes, left_texts):
        set_text(sh, txt, size=12)
    right_lines = [
        "Model dikaji: XGBoost + AFT.",
        "Chen dan Guestrin (2016).",
        "Barnwal et al. (2022).",
        "Sesi 1: I2C 0x68 / 0x69.",
        "Suhu terbaca 28,1 °C.",
        "Steker 220 V dicabut.",
    ]
    rights = []
    for sh in shapes_of(s):
        t = text_of(sh)
        if t and "Insert your text here" in t:
            rights.append(sh)
    rights.sort(key=lambda x: x.Top)
    for sh, txt in zip(rights, right_lines):
        set_text(sh, txt, size=12)
    # picture placeholders left side
    phs = placeholders(s)
    phs.sort(key=lambda x: (round(x.Top), round(x.Left)))
    asset_cycle = [
        os.path.join(ASET, "png_alur_fitur.png"),
        os.path.join(ASET, "png_node_sensor.png"),
        os.path.join(ASET, "png_suhu_pembacaan.png"),
        os.path.join(ASET, "png_rumus_rms.png"),
        os.path.join(ASET, "png_pzem.png"),
    ]
    # Prefer filling existing type 13/14 placeholders only
    usable = [p for p in phs if p.Width >= 90]
    for i, ph in enumerate(usable[:5]):
        fill_pic_area(s, ph, asset_cycle[i])
    set_pages(s, "12", "13")
    export(pres, 8, "s08.png")


def fill_9(pres):
    s = pres.Slides(9)
    set_text(find_exact(s, "SUMMARY"), "SUPERVISI LEMAH", size=24, bold=True)
    set_text(find_exact(s, "OBSERVATION"), "TIGA JENIS (Zhou 2018)", size=22, bold=True)
    lefts = []
    for sh in shapes_of(s):
        t = text_of(sh)
        if t and "quick brown" in t.lower() and sh.Left < 450:
            lefts.append(sh)
    lefts.sort(key=lambda x: x.Top)
    left_txt = [
        "Tidak lengkap — label tidak di setiap titik waktu.",
        "Tidak persis — granularitas kasar (kejadian, bukan tingkat degradasi).",
    ]
    for sh, txt in zip(lefts, left_txt):
        set_text(sh, txt, size=12)
    obs = []
    for sh in shapes_of(s):
        t = text_of(sh)
        if t and "Insert your" in t and "observation" in t:
            obs.append(sh)
    obs.sort(key=lambda x: x.Top)
    obs_txt = [
        "Tidak akurat — kemungkinan salah catat.",
        "Riwayat kerusakan masuk ketiga jenis itu.",
        "Dipakai sebagai pola weak label.",
        "Bukan baris latih sensor.",
        "Bukan digabung ke berkas sensor.",
    ]
    for sh, txt in zip(obs, obs_txt):
        set_text(sh, txt, size=12)
    # replace large decorative pics on left with diagram / keep small checks
    big = [sh for sh in placeholders(s) if sh.Width > 100 and sh.Left < 450]
    if big:
        fill_pic_area(s, big[0], os.path.join(ASET, "png_selang_weak_label.png"))
    set_pages(s, "14", "15")
    export(pres, 9, "s09.png")


def fill_10(pres):
    s = pres.Slides(10)
    set_text(find_exact(s, "CHART"), "CELAH PENELITIAN", size=24, bold=True)
    set_text(find_exact(s, "INTERPRETATION"), "RINGKASAN TABEL 1", size=22, bold=True)
    # left chart area often empty graphic - put table via AddTable in left content bounds
    # Clear right interpretation boxes
    rights = []
    for sh in shapes_of(s):
        t = text_of(sh)
        if not t:
            continue
        if "Insert interpretation" in t or ("quick brown" in t.lower() and sh.Left > 500):
            rights.append(sh)
    rights.sort(key=lambda x: x.Top)
    texts = [
        "Saxena 2008: butuh run-to-failure lengkap.",
        "Nectoux 2012: label lab, bukan log lapangan.",
        "Babu/Zheng: LSTM/CNN butuh strong label.",
        "Celah diisi: satu XGBoost tanpa vs dengan weak label dari pola log historis.",
    ]
    for sh, txt in zip(rights, texts):
        set_text(sh, txt, size=12)
    # native table on left page area
    rows = [
        ("Penulis", "Celah"),
        ("Saxena et al. 2008", "Run-to-failure lengkap"),
        ("Nectoux et al. 2012", "Label lab, bukan log"),
        ("Babu / Zheng", "Butuh strong label"),
        ("Lei et al. 2018", "Weak-label log belum dibahas"),
        ("Zhou 2018", "Belum ke RUL PdM"),
    ]
    tbl = s.Shapes.AddTable(len(rows), 2, 45, 120, 390, 260).Table
    for r, (a, b) in enumerate(rows, start=1):
        tbl.Cell(r, 1).Shape.TextFrame.TextRange.Text = a
        tbl.Cell(r, 2).Shape.TextFrame.TextRange.Text = b
        tbl.Cell(r, 1).Shape.TextFrame.TextRange.Font.Size = 11
        tbl.Cell(r, 2).Shape.TextFrame.TextRange.Font.Size = 11
    set_pages(s, "16", "17")
    export(pres, 10, "s10.png")


def fill_11(pres):
    s = pres.Slides(11)
    set_text(find_exact(s, "CONCLUSION"), "YANG TERKUNCI", size=24, bold=True)
    set_text(find_exact(s, "REFERENCES"), "RUJUKAN KUNCI", size=24, bold=True)
    left = find_contains(s, "quick brown")
    if left and left.Left < 450:
        set_text(
            left,
            "Satu model XGBoost AFT.\r"
            "Fitur, split, dan pengaturan pohon sama.\r"
            "Yang berubah: penyandian label (tanpa vs dengan weak label).\r"
            "FEMTO-PRONOSTIA utama; C-MAPSS metrik; meja uji 60 W = fitur.",
            size=12,
        )
    refs = find_contains(s, "Insert source")
    if refs:
        set_text(
            refs,
            "Chen dan Guestrin 2016\r"
            "Barnwal et al. 2022\r"
            "Zhou 2018\r"
            "Lei et al. 2018\r"
            "Saxena et al. 2008\r"
            "Nectoux et al. 2012\r"
            "Jardine et al. 2006\r"
            "Si et al. 2011",
            size=12,
        )
    # left pictures -> table substitute: replace pics with motor small + nothing
    pics = [sh for sh in placeholders(s) if sh.Left < 450]
    if pics:
        fill_pic_area(s, pics[0], os.path.join(ASET, "png_meja_uji_motor.png"))
    if len(pics) > 1:
        # second pic area: use nameplate
        # re-query after first delete
        pics2 = [sh for sh in placeholders(s) if sh.Left < 450]
        if pics2:
            fill_pic_area(s, pics2[0], os.path.join(ASET, "png_nameplate_motor.png"))
    # compact table for sumber
    rows = [
        ("Sumber", "Peran"),
        ("Data publik RTF", "Latih & uji"),
        ("Meja uji 60 W", "Sumber fitur"),
        ("Log pabrik", "Contoh selang"),
    ]
    tbl = s.Shapes.AddTable(len(rows), 2, 300, 150, 170, 140).Table
    for r, (a, b) in enumerate(rows, start=1):
        tbl.Cell(r, 1).Shape.TextFrame.TextRange.Text = a
        tbl.Cell(r, 2).Shape.TextFrame.TextRange.Text = b
        tbl.Cell(r, 1).Shape.TextFrame.TextRange.Font.Size = 10
        tbl.Cell(r, 2).Shape.TextFrame.TextRange.Font.Size = 10
    set_pages(s, "18", "19")
    export(pres, 11, "s11.png")


def fill_12(pres):
    s = pres.Slides(12)
    set_text(find_exact(s, "THANK YOU!"), "TERIMA KASIH", size=32, bold=True)
    set_text(
        find_exact(s, "FOR LISTENING."),
        "Diskusi dan masukan kolokium sangat diharapkan.",
        size=13,
    )
    set_text(
        find_exact(s, "GROUP NAME"),
        "Christopher Roberto Panjaitan\rNIM M0501252075",
        size=14,
        bold=True,
    )
    set_text(
        find_contains(s, "Insert Subject"),
        "Pembimbing 1: Septian Rahardiantoro, M.Si., Ph.D.\r"
        "Pembimbing 2: Sachnaz Desta Oktarina, M.Agr., Ph.D.\r"
        "Magister Statistika dan Sains Data — IPB University",
        size=11,
    )
    s.Shapes.AddPicture(os.path.join(ASET, "png_logo_ipb.png"), 0, -1, 40, 40, 64, 64)
    export(pres, 12, "s12.png")


def leftover_scan(pres):
    bad_keys = [
        "quick brown",
        "URBAN AIR",
        "MILESTONE 3",
        "Change Picture",
        "Insert your",
        "Insert short",
        "Insert source",
        "Insert interpretation",
        "PM 2.5",
        "PySpark",
        "CODA RMT",
    ]
    found = []
    for si in range(1, pres.Slides.Count + 1):
        blob = ""
        for sh in shapes_of(pres.Slides(si)):
            t = text_of(sh)
            if t:
                blob += t + "\n"
        for key in bad_keys:
            if key.lower() in blob.lower():
                found.append((si, key))
    return found


def main():
    ppt = win32com.client.DispatchEx("PowerPoint.Application")
    ppt.Visible = 1
    # refresh from template to be safe
    if os.path.exists(PPTX):
        # already copied; reopen
        pass
    else:
        shutil.copyfile(SRC, PPTX)
    pres = ppt.Presentations.Open(PPTX, WithWindow=True)
    try:
        reorder(pres)
        print("slides", pres.Slides.Count)
        fill_1(pres)
        print("filled 1")
        fill_2(pres)
        print("filled 2")
        fill_3(pres)
        print("filled 3")
        fill_4(pres)
        print("filled 4")
        fill_5(pres)
        print("filled 5")
        fill_6(pres)
        print("filled 6")
        fill_7(pres)
        print("filled 7")
        fill_8(pres)
        print("filled 8")
        fill_9(pres)
        print("filled 9")
        fill_10(pres)
        print("filled 10")
        fill_11(pres)
        print("filled 11")
        fill_12(pres)
        print("filled 12")
        bad = leftover_scan(pres)
        print("leftovers", bad)
        pres.Save()
        if os.path.exists(PPT):
            try:
                os.remove(PPT)
            except Exception:
                pass
        try:
            pres.SaveAs(PPT, 1)
            print("saved", PPT)
        except Exception as exc:
            print("ppt-save-failed", exc)
        print("saved", PPTX)
    finally:
        pres.Close()
        ppt.Quit()


if __name__ == "__main__":
    main()
