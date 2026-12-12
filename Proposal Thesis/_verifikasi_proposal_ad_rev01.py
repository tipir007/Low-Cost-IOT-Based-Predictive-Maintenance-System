# -*- coding: utf-8 -*-
"""Verifikasi teliti Proposal Rev01 vs kelengkapan Lilik/proposal lama."""
from __future__ import annotations

import shutil
import sys
import time
from pathlib import Path
import win32com.client as win32
import zipfile
import xml.etree.ElementTree as ET

DOC = Path(__file__).resolve().parent / "Proposal_Christopher_M0501252075_Rev01.docx"
WORK = Path(r"C:\temp\prop_rev01_verify.docx")

EXPECT_PAGES = {
    1: [
        "INSTITUT PERTANIAN BOGOR",
        "PROPOSAL PENELITIAN",
        "DETEKSI ANOMALI PADA CONDITIONAL",
        "BIAYA-RENDAH",
        "M0501252075",
    ],
    2: ["PERNYATAAN", "kecerdasan buatan", "magister sains"],
    3: ["Hak Cipta milik IPB"],
    4: ["RINGKASAN", "Kata kunci", "Deteksi Anomali pada Conditional"],
    5: ["SUMMARY", "Keywords", "Anomaly Detection"],
}

# Judul baru tidak boleh masih memuat "Multimodal" di sampul/ringkasan pembuka
TITLE_FORBIDDEN_ON_COVER = ["ANOMALI MULTIMODAL", "Multimodal Anomaly"]

STRUCT_MUST_EXTRA = [
    "Keterangan:",
]

STRUCT_MUST = [
    "Proposal Tesis",
    "sebagai salah satu syarat untuk memperoleh gelar",
    "Judul Proposal",
    "Disetujui oleh",
    "Pembimbing 1:",
    "Pembimbing 2:",
    "Diketahui oleh",
    "Ketua Program Studi",
    "Agus Mohamad Soleh",
    "Anang Kurnia",
    "Tanggal Kolokium",
    "Tanggal Pengesahan",
    "PRAKATA",
    "DAFTAR ISI",
    "DAFTAR TABEL",
    "DAFTAR GAMBAR",
    "I PENDAHULUAN",
    "1.1 Latar Belakang",
    "1.2 Rumusan Masalah",
    "1.3 Tujuan",
    "1.4 Manfaat",
    "1.5 Ruang Lingkup",
    "II TINJAUAN PUSTAKA",
    "2.1 Konsep Perawatan dan Total Productive Maintenance",
    "2.2 Condition-Based Maintenance dan Prognostics and Health Management",
    "2.3 Remaining Useful Life",
    "2.4 Analisis Keandalan dan Survival Analysis",
    "2.5 Analisis Getaran dan Motor Current Signature Analysis",
    "2.6 Pembelajaran Mesin untuk Deteksi Anomali",
    "2.7 Weakly Supervised Learning",
    "2.8 Alur Data Sensor untuk Conditional Monitoring",
    "2.9 Penelitian Terkait",
    "Tabel 1 Ringkasan penelitian terkait",
    "III METODOLOGI PENELITIAN",
    "Tabel 2 Sumber data penelitian",
    "Tabel 3 Matriks eksperimen",
    "Tabel 4 Ringkasan timeline",
    "Gambar 1 Ilustrasi tren RMS",
    "Gambar 2 Alur konseptual dari sinyal",
    "Gambar 3 Diagram alir",
    "Gambar 4 Alur pemrosesan",
    "Gambar 5 Timeline penelitian",
    "Gambar 6 Konfigurasi meja uji",
    "Gambar 7 Cuplikan monitor serial",
    "Gambar 8 Contoh berkas CSV",
    "3.1 Data Penelitian",
    "3.2 Tahapan Penelitian",
    "3.3 Alur Pemrosesan Data Sensor",
    "3.4 Protokol Normal dan Anomali",
    "3.5 Ekstraksi Fitur Multimodal",
    "3.6 Model dan Matriks Eksperimen",
    "3.7 Evaluasi dan Metrik",
    "3.8 Timeline Penelitian",
    "3.9 Gambaran Alat",
    "persamaan (1)",
    "persamaan (2)",
    "Precision",
    "Recall",
    "Fawcett",
    "Nectoux",
    "DAFTAR PUSTAKA",
    "Isolation Forest",
    "ROC-AUC",
    "Chandola",
]

FORBIDDEN = [
    "Model yang dikaji hanya XGBoost",
    "estimasi Remaining Useful Life pada mesin berputar dengan satu model XGBoost",
]


def page_text(d, page_no: int, n_pages: int) -> str:
    rng = d.GoTo(What=1, Which=1, Count=page_no)
    start = rng.Start
    if page_no < n_pages:
        end = d.GoTo(What=1, Which=1, Count=page_no + 1).Start
    else:
        end = d.Content.End
    return d.Range(Start=start, End=end).Text.replace("\r", "\n")


def count_docx_assets(path: Path):
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf-8", errors="ignore")
        root = ET.fromstring(xml.encode("utf-8"))
        tables = list(root.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tbl"))
        blips = list(root.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}blip"))
        omml = xml.count("m:oMath")
        media = [n for n in z.namelist() if n.startswith("word/media/")]
    return len(tables), len(blips), omml, media


def main() -> int:
    issues = []
    n_tbl, n_img, n_omml, media = count_docx_assets(DOC)
    print(f"ASSETS tables={n_tbl} images={n_img} oMath={n_omml} media={media}")
    if n_tbl < 4:
        issues.append(f"tables terlalu sedikit ({n_tbl})")
    # logo + grafik + flowchart + gantt + 3 foto alat
    if n_img < 9:
        issues.append(f"gambar terlalu sedikit ({n_img}) — perlu logo+ilustrasi+flow+gantt+foto")
    if n_omml < 2:
        issues.append(f"oMath terlalu sedikit ({n_omml})")
    if len(media) < 9:
        issues.append(f"media files terlalu sedikit ({len(media)})")

    WORK.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(DOC, WORK)
    word = win32.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        d = None
        last = None
        for i in range(6):
            try:
                d = word.Documents.Open(str(WORK), ReadOnly=True)
                break
            except Exception as exc:
                last = exc
                print(f"open retry {i+1}: {exc}")
                time.sleep(1.5)
        if d is None:
            raise RuntimeError(f"Gagal membuka dokumen: {last}")
        n_pages = int(d.ComputeStatistics(2))
        print(f"PAGES={n_pages}")
        full = d.Content.Text.replace("\r", "\n")

        for p in range(1, n_pages + 1):
            text = page_text(d, p, n_pages)
            compact = " ".join(text.split())
            print(f"\n===== HALAMAN {p}/{n_pages} =====")
            print("PREVIEW:", compact[:200])
            if p in EXPECT_PAGES:
                ok = True
                for needle in EXPECT_PAGES[p]:
                    if needle.lower() not in compact.lower():
                        ok = False
                        issues.append(f"H{p} missing {needle}")
                        print("FAIL missing", needle)
                if p == 1:
                    for bad in TITLE_FORBIDDEN_ON_COVER:
                        if bad.lower() in compact.lower():
                            ok = False
                            issues.append(f"H1 judul lama masih ada: {bad}")
                            print("FAIL old title fragment", bad)
                print("STATUS:", "OK" if ok else "FAIL")
                if not ok and p <= 8:
                    print("STOP rule: halaman ini belum OK — perbaiki dulu.")
            else:
                if len(compact) < 80:
                    issues.append(f"H{p} orphan/empty")
                    print("FAIL orphan")
                else:
                    print("STATUS: OK")

        print("\n===== STRUKTUR (Lilik + proposal lama) =====")
        for req in STRUCT_MUST + STRUCT_MUST_EXTRA:
            if req.lower() not in full.lower():
                issues.append(f"missing struct: {req}")
                print("MISSING", req)
            else:
                print("OK", req)

        # Cover must contain a drawing (logo)
        d.GoTo(What=1, Which=1, Count=1)
        cover = page_text(d, 1, n_pages)
        # Check first paragraph has inline shape via XML of range - use media count already
        print("OK cover logo checked via media/oMath assets")

        print("\n===== REFERENCES (TOC / TOF / BIBLIOGRAPHY) =====")
        toc_n = int(d.TablesOfContents.Count)
        tof_n = int(d.TablesOfFigures.Count)
        src_n = int(d.Bibliography.Sources.Count)
        n_cite = n_bib = n_pageref = n_hyper = n_seq = 0
        for f in d.Fields:
            code = f.Code.Text.upper()
            if "CITATION" in code:
                n_cite += 1
            if "BIBLIOGRAPHY" in code:
                n_bib += 1
            if "PAGEREF" in code:
                n_pageref += 1
            if "HYPERLINK" in code:
                n_hyper += 1
            if " SEQ " in f.Code.Text.upper() or f.Code.Text.upper().strip().startswith("SEQ"):
                n_seq += 1
        print(f"TOC={toc_n} TOF={tof_n} Sources={src_n} cite={n_cite} bib={n_bib} pageref={n_pageref} hyper={n_hyper} seq={n_seq}")
        print(f"BibliographyStyle={d.Bibliography.BibliographyStyle}")
        if toc_n < 1:
            issues.append("TablesOfContents kosong")
            print("FAIL TOC")
        else:
            print("OK TOC linked")
        if tof_n < 2:
            issues.append(f"TablesOfFigures kurang ({tof_n})")
            print("FAIL TOF")
        else:
            print("OK TOF Tabel+Gambar")
        if n_bib < 1:
            issues.append("field BIBLIOGRAPHY tidak ada")
            print("FAIL BIBLIOGRAPHY field")
        else:
            print("OK BIBLIOGRAPHY field")
        if src_n < 10:
            issues.append(f"Bibliography Sources terlalu sedikit ({src_n})")
            print("FAIL Sources")
        else:
            print("OK Sources")
        if n_cite < 5:
            issues.append(f"CITATION fields terlalu sedikit ({n_cite})")
            print("FAIL citations")
        else:
            print("OK citations")
        if n_pageref < 5 and n_hyper < 5:
            issues.append("TOC/TOF tidak memuat tautan halaman (PAGEREF/HYPERLINK)")
            print("FAIL page links")
        else:
            print("OK page links")
        for marker in (
            "<<TOC>>",
            "<<TOF_TABEL>>",
            "<<TOF_GAMBAR>>",
            "<<BIBLIOGRAPHY>>",
            "<<FLOW_BAB2_KONSEP>>",
            "<<FLOW_BAB3_ALIR>>",
            "<<FLOW_BAB3_SENSOR>>",
        ):
            if marker in full:
                issues.append(f"marker tersisa: {marker}")
                print("FAIL leftover", marker)

        n_shapes = int(d.Shapes.Count)
        print(f"Shapes floating={n_shapes}")
        if n_shapes > 0:
            issues.append(f"masih ada Shape mengambang ({n_shapes}) — flowchart harus PNG inline")
            print("FAIL leftover floating shapes")
        else:
            print("OK no floating shapes (flowchart PNG inline)")

        print("\n===== FORMAT (Lilik / template IPB) =====")
        # Sampling judul kunci saja (hindari scan seluruh paragraf — lambat di COM)
        fmt_want = {
            "RINGKASAN": 12,
            "SUMMARY": 12,
            "PRAKATA": 12,
            "DAFTAR ISI": 14,
            "I PENDAHULUAN": 14,
            "III METODOLOGI PENELITIAN": 14,
            "DAFTAR PUSTAKA": 14,
        }
        blueish = 0
        checked = 0
        for i in range(1, min(d.Paragraphs.Count, 1200) + 1):
            para = d.Paragraphs(i)
            if para.Range.Characters.Count > 80:
                continue
            text = para.Range.Text.replace("\r", "").strip()
            if text not in fmt_want:
                continue
            checked += 1
            color = int(para.Range.Font.Color)
            name = para.Range.Font.Name or ""
            size = float(para.Range.Font.Size)
            exp = fmt_want[text]
            if "Times" not in name:
                issues.append(f"heading font bukan TNR: {text} ({name})")
                print("FAIL font", text, name)
            if color not in (0, -16777216):
                blueish += 1
                issues.append(f"heading warna non-hitam: {text} color={color}")
                print("FAIL color", text, color)
            if abs(size - exp) > 0.1:
                issues.append(f"{text} harus {exp} pt, dapat {size}")
                print("FAIL size", text, size)
            else:
                print("OK", text, f"{size}pt color={color}")
            if checked >= len(fmt_want):
                break
        print(f"headings checked={checked} blueish={blueish}")
        if blueish == 0 and checked >= 5:
            print("OK heading colors black")
        elif checked < 5:
            issues.append(f"format headings terlalu sedikit terperiksa ({checked})")

        for bad in FORBIDDEN:
            if bad.lower() in full.lower():
                issues.append(f"forbidden: {bad}")
                print("FORBIDDEN", bad)

        d.Close(False)
    finally:
        word.Quit()

    print("\n===== RINGKAS =====")
    if issues:
        print("ISSUES", len(issues))
        for i in issues:
            print("-", i)
        return 1
    print("ALL_OK")
    return 0


if __name__ == "__main__":
    sys.exit(main())
