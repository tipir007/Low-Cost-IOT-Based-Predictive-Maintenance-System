# Rencana Pivot Tesis → Anomaly Detection

> Disusun: **5 Desember 2026**  
> Pemicu: arahan dosen mengarahkan topik ke **anomaly detection** (deteksi anomali / gejala abnormal).  
> Dokumen kunci lama (RUL / weak-label / 6 lengan): `review_thesis.md` — **jangan dihapus**; ini rencana jalur baru.  
> PPT yang sudah dipresentasikan: `Proposal Thesis/presentasi_Proposal_ChristopherRev02_fixed.pptx` (snapshot RUL; arsip).  
> Proposal lama ditinjau: `Proposal Thesis/Proposal_Christopher_M0501252075.docx` → lihat **§12–§13** (rencana naskah AD).  
> Format acuan: `review_format_thesis.md` + contoh proposal prodi.

---

## 0. Ringkas eksekutif

| Pertanyaan | Jawaban singkat |
|---|---|
| Apakah ini masuk akal? | **Ya.** Sudah ada di tangga §1b sebagai **Tahap 1 (lantai)**: deteksi abnormality. Pivot = **menaikkan lantai jadi target ilmiah utama**, bukan memulai dari nol. |
| Apa yang berubah? | Target utama: **klasifikasi / skor anomali**, bukan estimasi RUL. Matriks 6 lengan AFT/LSTM/GRU × ± WL diganti desain eksperimen AD. Judul & proposal perlu disesuaikan setelah konfirmasi resmi pembimbing. |
| Apa yang tetap? | Meja 60 W (ESP32, MPU, DS18B20, PZEM, microSD); fokus pemodelan (bukan bangun IoT/Android sebagai objek utama); domain maintenance/manufaktur; data publik sebagai pendukung; identitas pabrik disamarkan. |
| Risiko utama | Scope AD terlalu generik tanpa kebaruan; label anomali di meja sulit; overlap dengan monitoring klasik. Mitigasi: kunci **satu celah** (mis. AD multimodal biaya-rendah + label lemah dari pola log / semi-supervised). |

**Status dokumen ini:** rencana kerja & analisis — **belum** mengganti kunci §1a di `review_thesis.md` sampai pembimbing mengunci judul baru secara resmi.

---

## 1. Review dari semula (apa yang sudah ada)

### 1.1 Arah lama (kolokium)

- Judul & PPT: **PdM IoT + weak label dari log historis → estimasi RUL**.
- Desain ilmiah: **6 lengan** (XGBoost AFT, LSTM, GRU × tanpa/dengan weak label).
- Validasi: FEMTO (utama) + metrik C-MAPSS; testbed gearbox **60 W** sebagai tabel fitur.
- IoT/Android = **Tahap 3 stretch** (masukan Pak Toro: tetap di pemodelan).
- Tangga fallback sudah tertulis: gagal RUL (Tahap 2) → cukup **Tahap 1 anomaly / gejala abnormal**, lalu judul disesuaikan.

### 1.2 Aset yang sudah jalan (meja & repo)

| Aset | Status (per Des 2026) | Relevansi ke AD |
|---|---|---|
| ESP32 + DS3231 + DS18B20 + microSD | Lulus | Fitur waktu, suhu, logging |
| MPU6050 → RMS / kurtosis → CSV | Lulus (SDA sempat putus, sudah diperbaiki) | Fitur getaran inti untuk AD |
| Firmware `esp32-log-pzem` | TTL OK; **AC 220 V belum lulus** | Fitur arus/daya untuk AD multimodal |
| Kontrak CSV `KONTRAK.md` | Ada | Bisa dipakai / sedikit diubah (tambah kolom `label` / `score` nanti) |
| FEMTO / C-MAPSS di disk | Ada (di-ignore git) | FEMTO: sehat vs degradasi/akhir-siklus sebagai proksi anomali; C-MAPSS kurang sentral untuk AD murni |
| PPT `_fixed` | Sudah dipresentasikan | Arsip; tidak di-overwrite |

### 1.3 Celah arah RUL yang membuat AD lebih realistis sekarang

1. **Gate angka RUL** (RMSE / skor PHM 6 lengan) berat untuk Jan 2027 jika data RTF lokal belum ada.
2. Meja 60 W **belum** punya lintasan run-to-failure penuh → lebih cocok untuk **normal vs abnormal** daripada RUL kontinu.
3. Dosen mengarahkan ke AD → selaras fallback yang sudah disiapkan, mengurangi friksi politik-akademik.

### 1.4 Yang tidak boleh hilang saat pivot

- Disiplin **fitur (X) ≠ label (Y)**.
- Klaim kontribusi di **metode / desain label atau deteksi**, bukan “IoT baru”.
- Node biaya-rendah sebagai **sumber fitur**, bukan objek utama riset sistem.
- Normalisasi fitur lintas kondisi (setpoint rpm, beban).

---

## 2. Analisa pivot → Anomaly Detection

### 2.1 Definisi kerja (usulan dikunci dengan dosen)

**Anomaly detection (tesis ini):** sistem/model yang memberi **skor atau keputusan** apakah jendela sinyal mesin (getaran, suhu, arus, …) **menyimpang dari kondisi normal/operasi sehat**, untuk mendukung CBM / early warning — **bukan** mengestimasi sisa umur (RUL) sebagai luaran utama.

Tingkat keputusan (pilih satu sebagai wajib; lainnya opsional):

| Tingkat | Luaran | Cocok meja 60 W? |
|---|---|---|
| **A. Deteksi** (binary / skor) | normal vs anomali | **Ya — target utama usulan** |
| B. Diagnosis | jenis cacat (unbalance, bearing, …) | Sulit tanpa skenario cacat terkontrol |
| C. Prognosis / RUL | sisa waktu | Stretch / jalur lama; bukan wajib |

### 2.2 Opsi posisi ilmiah (pilih bersama dosen)

| Opsi | Inti kebaruan | Plus | Minus |
|---|---|---|---|
| **P1 — Semi-supervised / unsupervised AD pada node biaya-rendah** | Deteksi dari data sehat + sedikit anomali; multimodal (RMS, kurt, T, I) | Cocok meja; sedikit label | Kebaruan harus digarisbawahi (bukan IsolationForest “polos”) |
| **P2 — Weak / noisy label dari pola log historis untuk AD** | Log breakdown → periode “curiga” sebagai weak label; latih detektor | Menyambung narasi kolokium lama | Butuh desain label hati-hati; log tidak digabung mentah ke CSV |
| **P3 — Domain adaptation / normalisasi** sehat pabrik↔meja↔publik | Transfer pola normal | Kuat secara ML | Lebih berat metodologi |
| **P4 — AD + RUL sebagai dua tahap** | AD dulu, RUL stretch | Aman politis | Scope bisa melebar lagi |

**Rekomendasi awal:** **P1 + elemen P2** (utama deteksi multimodal di meja + publik; weak label dari pola log sebagai **pendukung**, bukan 6 lengan RUL). RUL turun ke **opsional / kerja lanjutan**.

### 2.3 Perubahan matriks eksperimen (dari 6 lengan RUL)

**Lama (RUL):** 3 arsitektur × ± weak label → RMSE & skor PHM.

**Baru (AD) — usulan matriks:**

| Lengan | Model | Mode label | Metrik utama |
|---|---|---|---|
| 1 | Baseline statistik (z-score / Hotelling / threshold RMS+kurt) | Unsupervised / rule | FPR, TPR, F1 |
| 2 | Isolation Forest / One-Class SVM (tabular) | Unsupervised | ROC-AUC, PR-AUC, F1 |
| 3 | Autoencoder / LSTM-AE (sekuens singkat) | Unsupervised (latih sehat) | skor rekonstruksi; AUC |
| 4 | Supervised (XGBoost / RF classifier) | Label kuat (jika ada) atau weak | F1, balanced acc |
| 5 | (Opsional) Semi-supervised / PU learning memakai weak interval dari log | Weak | Bandingkan vs lengan 2–4 |

Jumlah lengan final **3–5** (bukan memaksa 6). Yang diikat sama: **fitur, split temporal, setpoint**, hanya model/skema label yang berubah.

### 2.4 Data

| Sumber | Peran di jalur AD |
|---|---|
| **Meja RIG01 60 W** | Sumber utama empiris: baseline sehat (diam + beberapa rpm) → kondisi “anomali terinduksi” (massa tak seimbang kecil, longgar mounting, overload ringan — **aman & terdokumentasi**) |
| **FEMTO-PRONOSTIA** | Segmen awal = normal; mendekati gagal = anomali/degradasi berat; evaluasi deteksi dini vs akhir siklus |
| **C-MAPSS** | Opsional / pustaka; bukan inti jika luaran bukan RUL |
| **Log pabrik** | Contoh struktur peristiwa untuk weak label periode; dianonimkan; tidak merge mentah ke CSV sensor |

### 2.5 Fitur (tetap relevan)

- Getaran: RMSₓᵧᵤ, kurtosisₓᵧᵤ (jendela tetap, mis. 400 sampel @ 200 Hz seperti firmware sekarang).
- Suhu: `temp_c`.
- Listrik: `voltage_v`, `current_a`, `power_w` (setelah PZEM AC lulus).
- Konteks: `setpoint_rpm` (atau proxy display UX-52).
- Turunan opsional: rasio RMS antar sumbu, ΔT, faktor daya kasar P/(VI).

### 2.6 Metrik (ganti RMSE RUL)

Utama: **ROC-AUC, PR-AUC, F1, precision, recall, false positive rate** pada operating point yang dipilih.  
Lapor juga **waktu deteksi** (berapa lama setelah induksi anomali skor melewati ambang) di meja.  
Skor PHM asimetris RUL = **tidak wajib**.

### 2.7 Judul terpilih (sementara — menunggu ratifikasi dosen)

**ID:** Sistem Predictive Maintenance Berbasis IoT Biaya-Rendah untuk Deteksi Anomali pada Conditional Monitoring Mesin Industri Manufaktur

**EN:** Low-Cost IoT-Based Predictive Maintenance System for Anomaly Detection in Conditional Monitoring of Manufacturing Machinery

| Catatan | Isi |
|---|---|
| Payung | **Predictive Maintenance** (CBM / early warning), bukan estimasi RUL sebagai luaran utama |
| Inti ilmiah | **Deteksi anomali** (fitur multimodal getaran–suhu–arus tetap di metode, tidak dipaksa di judul) |
| Konteks alat | IoT biaya-rendah / node meja 60 W |
| Batas kata | Disesuaikan aturan sampul **≤15 kata isi** (7 Des 2026) |
| Diganti dari | Judul RUL + weak label; lalu versi “Multimodal” di judul dipendekkan |
| Status | **Judul sampul dikunci penulis 7 Des 2026**; ratifikasi dosen tetap diperlukan |

---

## 3. Rumusan masalah & tujuan (draft)

### 3.1 Rumusan

1. Bagaimana membentuk representasi fitur multimodal (getaran, suhu, arus) dari node biaya-rendah agar layak untuk deteksi anomali?
2. Bagaimana membandingkan pendekatan unsupervised / semi-supervised / supervised (jika label ada) pada data & protokol evaluasi yang sama?
3. Sejauh mana weak label dari pola riwayat kerusakan (bila dipakai) memperbaiki deteksi dibanding baseline tanpa weak label?
4. (Opsional stretch) Bagaimana luaran skor anomali diintegrasikan ke alur PdM / logging offline (tanpa menjadikan Android objek utama)?

### 3.2 Tujuan

1. Membangun pipeline fitur + dataset uji (meja ± publik) untuk AD.
2. Mengevaluasi matriks model AD (baseline + ML) dengan metrik deteksi yang disepakati.
3. Menyediakan bukti empiris di testbed 60 W (normal vs anomali terinduksi) dan/atau FEMTO.
4. Menulis kerangka yang memisahkan fitur sensor dari label/skor anomali; IoT utuh = stretch.

### 3.3 Manfaat

- Praktis: early warning tanpa menunggu RTF lokal.  
- Metodologis: AD multimodal low-cost (± weak label).  
- Akademik: tabel banding model pada protokol tetap.  
- Industri: selaras CBM; identitas perusahaan tetap disamarkan.

---

## 4. Ruang lingkup & yang tidak diklaim

**Masuk:** mesin berputar; meja gearbox 60 W; AD tingkat deteksi; FEMTO sebagai pendukung; logging CSV.

**Keluar / tidak diklaim:** diagnosis cacat detail tanpa eksperimen terkontrol; RUL akurat sebagai syarat kelulusan; produk IoT/Android penuh; klaim “semua industri”.

**Hubungan ke RUL:** disebut sebagai **kerja lanjutan** setelah AD stabil — selaras tangga lama, urutan dibalik (AD dulu = utama).

---

## 5. Rencana kerja (fase)

### Fase A — Kunci arah dengan dosen (1–2 minggu)

- [ ] Konfirmasi tertulis: AD = **target utama** (bukan hanya fallback lisan).
- [ ] Pilih opsi P1/P2/P3/P4 dan draft judul.
- [ ] Sepakati metrik & dataset wajib (meja saja vs meja+FEMTO).
- [ ] Catat di `Progress Thesis/PROGRESS.md` + nanti update §1a `review_thesis.md` setelah resmi.

### Fase B — Selesaikan meja fitur (paralel, segera)

- [ ] Selesaikan wiring **PZEM 220 V** (steker dicabut saat pasang) → `V≈220`, lalu motor ON → `I/P` naik.
- [ ] Baseline sehat: diam + 1–2 setpoint (catat display UX-52 / rpm).
- [ ] Protokol **anomali terinduksi** (satu jenis dulu, mis. massa kecil / mounting longgar) + video + CSV terpisah.
- [ ] Rapikan RTC & I2C (hindari `Error -1`); file `/RIG01_log.csv` bersih.

### Fase C — Pipeline data & baseline AD

- [ ] Skrip Python: baca CSV → jendela fitur → label `0/1` (meja) / proksi FEMTO.
- [ ] Baseline threshold + Isolation Forest.
- [ ] Laporan metrik + confusion / PR curve.

### Fase D — Model banding + (opsional) weak label

- [ ] AE / LSTM-AE atau XGBoost supervised sesuai ketersediaan label.
- [ ] Jika P2: petakan pola log → interval weak; bandingkan ± WL pada **satu** model tabular.
- [ ] Ablation: getaran saja vs +suhu vs +arus.

### Fase E — Dokumen

- [ ] Revisi proposal/Bab I–III ke narasi AD (setelah judul dikunci).
- [ ] PPT revisi **baru** (jangan timpa `_fixed.pptx`); simpan sebagai `…_AD_Rev01`.
- [ ] Gate angka ke dosen: sesuaikan dari “RMSE 6 lengan” → **tabel AUC/F1 + bukti meja**.

### Fase F — Stretch (bukan syarat)

- [ ] Skor anomali ke buffer / flag di CSV (`sent`, `alarm`).
- [ ] Prototype Android/IoT ringan.
- [ ] Explorasi RUL terbatas jika AD sudah kuat.

---

## 6. Timeline indikatif (menyesuaikan gate Jan 2027)

| Waktu | Fokus AD |
|---|---|
| Des 2026 | Kunci judul dengan dosen; PZEM AC; baseline CSV sehat; draft protokol induksi anomali |
| Awal Jan 2027 | **Gate:** tabel metrik baseline AD (meja dan/atau FEMTO) + CSV terukur — ganti target “RMSE RUL” |
| Jan–Feb 2027 | Lengan model tambahan; ablation fitur; weak label jika disepakati |
| Mar+ 2027 | Penulisan hasil; PPT AD; stretch IoT jika sempat |

*(Sesuaikan Excel Gantt setelah judul resmi — sheet baru `Gantt_AD` disarankan, jangan hapus Gantt RUL lama.)*

---

## 7. Dampak ke artefak yang ada

| Artefak | Tindakan |
|---|---|
| `review_thesis.md` | Tetap arsip keputusan RUL; tambah pointer ke file ini; update §1a **setelah** dosen kunci |
| `presentasi_…_fixed.pptx` | **Jangan diubah**; arsip kolokium |
| Proposal `.docx` | Revisi besar ke AD setelah judul resmi |
| `rig/` firmware & `KONTRAK.md` | Pertahankan; opsional tambah field `anomaly_score` / `label` nanti |
| Repo GitHub | Push progress meja + dokumen rencana ini saat diminta |
| FEMTO scripts (jika ada untuk RUL) | Arahkan ulang ke labeling segmen normal/anomali |

---

## 8. Risiko & mitigasi

| Risiko | Mitigasi |
|---|---|
| AD dianggap “sudah biasa” | Kunci kebaruan: multimodal low-cost + protokol meja + (opsional) weak label log; bandingkan ≥3 metode |
| Tidak ada anomali nyata di meja | Induksi terkontrol + FEMTO sebagai bukti kedua |
| Label bocor / setpoint beda dianggap anomali | Latih per setpoint atau masukkan rpm sebagai fitur/kondisi |
| Scope melebar lagi ke RUL+IoT | Tangga ketat: AD wajib; RUL/IoT stretch |
| Konflik dengan PPT yang sudah dipresentasikan | Jelaskan ke dosen: kolokium = usulan RUL; revisi mengikuti arahan → AD |

---

## 9. Pertanyaan untuk dikunci dengan dosen (checklist wawancara)

1. Apakah **judul diganti sekarang** ke anomaly detection, atau AD sebagai isi utama dengan judul PdM generik?
2. Apakah **weak label dari log** masih diinginkan, atau cukup unsupervised + label meja?
3. Dataset wajib: **hanya meja**, atau **meja + FEMTO**?
4. Apakah diagnosis jenis kerusakan diminta, atau cukup **deteksi binary/skor**?
5. Target gate Jan 2027 yang diharapkan secara konkret (bentuk tabel/metrik)?
6. Apakah RUL tetap muncul sebagai bab/babak lanjutan atau dihapus dari tujuan?

---

## 10. Keputusan sementara (penulis rencana — menunggu ratifikasi dosen)

| Item | Usulan sementara |
|---|---|
| Judul (sampul ≤15 kata) | **Sistem Predictive Maintenance Berbasis IoT Biaya-Rendah untuk Deteksi Anomali pada Conditional Monitoring Mesin Industri Manufaktur** |
| Target ilmiah utama | **Anomaly detection (tingkat deteksi)** di bawah payung PdM |
| Kebaruan | Multimodal low-cost (getaran–suhu–arus) ± weak label pola log |
| Model inti | Baseline statistik + Isolation Forest + 1 deep/AE atau supervised XGBoost |
| Data wajib | Meja 60 W + FEMTO pendukung |
| Metrik | ROC-AUC, PR-AUC, F1, FPR; waktu deteksi di meja |
| RUL / 6 lengan AFT | **Ditangguhkan** → kerja lanjutan |
| IoT/Android | Tetap stretch |
| File kunci PPT lama | Arsip |

---

## 11. Langkah Anda minggu ini

1. Diskusikan §9 dengan dosen; catat jawaban mentah.  
2. Selesaikan **PZEM AC** (aman) agar fitur arus siap untuk AD multimodal.  
3. Rekam 1 sesi **sehat** CSV bersih (RTC OK).  
4. Setelah dosen jawab: ratifikasi judul → update `review_thesis.md` §1a + Gantt.  
5. Jangan rewrite PPT `_fixed` sebelum judul resmi.  
6. Mulai kerangka proposal AD (§13) **setelah** judul dikunci (atau parallel draft di file baru).

---

## 12. Review proposal lama vs format & vs arah AD

**Berkas ditinjau:** `Proposal Thesis/Proposal_Christopher_M0501252075.docx`  
**Acuan bentuk proposal:** contoh prodi (`Proposal Tesis-Lilik…-signed.pdf`) + catatan `review_thesis.md` §13a  
**Acuan format naskah akhir:** `review_format_thesis.md` (template IPB 2026) — dipakai sebagai **disiplin gaya**; proposal kolokium **tidak wajib** menyalin semua halaman tesis (sorotan/ringkasan visual), kecuali prodi meminta.

### 12.1 Apa isi proposal sekarang (fakta)

| Bagian | Isi terkunci di docx |
|---|---|
| Judul | PdM IoT + weak label historis → **estimasi RUL** (panjang; di sampul sering terpotong/rapat) |
| Ringkasan / Summary | Cold-start; FEMTO utama; C-MAPSS metrik; meja 60 W; **XGBoost ± weak label**; RMSE & skor |
| Kata kunci | PdM, RUL, Survival, Weak Label, **XGBoost** (5 frasa) |
| Bab I | Latar RUL/cold-start; rumusan **3 butir XGBoost-only**; tujuan/manfaat/ruang lingkup RUL |
| Bab II | TPM→CBM/PHM; RUL; survival; getaran/MCSA; ML untuk RUL; weak supervision; alur sensor; terkait |
| Bab III | Data; tahapan; alur sensor; **pembentukan weak label**; fitur (RMS/kurtosis + FFT); **model XGBoost AFT**; evaluasi RMSE + skor asimetris |
| Model | **Hanya XGBoost** (eksplisit di ruang lingkup poin 6) — **belum** 6 lengan PPT |

### 12.2 Selaras / tidak selaras

| Acuan | Status proposal docx |
|---|---|
| PPT `_fixed` (6 lengan AFT/LSTM/GRU) | ❌ **Tidak selaras** — docx masih XGBoost-only |
| Arahan dosen → **anomaly detection** | ❌ **Tidak selaras** — seluruh narasi RUL |
| Meja 60 W + fitur getaran/suhu/arus | ✅ Bisa diwariskan ke AD |
| Log pabrik = contoh struktur, tidak digabung CSV | ✅ Tetap relevan jika P2 (weak label untuk AD) |
| IoT sebagai informasi, bukan objek utama | ✅ Pertahankan |
| `review_format_thesis.md` judul ≤15 kata isi | ⚠️ Judul lama terlalu panjang; judul AD baru harus dihitung ulang |
| Template: tujuan tanpa “mengetahui/memahami” | ✅ Sudah memakai mengkaji/mengembangkan/merumuskan/mengevaluasi |
| Template: persamaan + Keterangan | ✅ Ada (1)–(4) RMS/kurtosis/RMSE/skor — **skor/RMSE diganti** metrik AD di proposal baru |
| Sitasi nama-tahun | ✅ Pola ada; daftar pustaka perlu ditambah rujukan AD |
| Bagian depan (pernyataan AI, ringkasan, prakata) | ✅ Ada kerangka proposal; tanggal kolokium/pengesahan masih kosong |

### 12.3 Verdict review proposal

1. **Secara kolokium RUL (versi docx):** koheren internal sebagai tesis **XGBoost ± WL**, tetapi **ketinggalan** vs PPT 6 lengan.  
2. **Untuk jalur AD:** docx ini adalah **bahan baku**, bukan naskah final — Bab I–III harus ditulis ulang pada level tujuan/metrik/model; banyak paragraf latar (TPM, getaran, MCSA, meja) **bisa diadaptasi**, bukan dibuang.  
3. **Jangan menimpa** `Proposal_Christopher_M0501252075.docx` tanpa salinan arsip bertanggal.

### 12.4 Yang bisa di-reuse vs diganti total

| Reuse (adaptasi) | Ganti / tulis baru |
|---|---|
| Kerangka bagian depan (pernyataan, hak cipta, ringkasan bilingual) | Judul, kata kunci, ringkasan isi |
| Latar industri → TPM/CBM (dipendekkan, ujungnya ke **deteksi dini/anomali**) | Rumusan, tujuan, manfaat, ruang lingkup |
| Getaran, suhu, arus, meja 60 W, normalisasi | Seluruh narasi RUL / AFT / skor PHM sebagai inti |
| Persamaan RMS & kurtosis | Metrik: AUC, F1, FPR, (waktu deteksi) |
| Anonimisasi log pabrik | Bab model: Isolation Forest / AE / supervised — bukan XGBoost AFT RUL |
| Gaya sitasi & daftar pustaka dasar | Tambah pustaka AD (Chandola; Isolation Forest; AE industri; dll.) |

---

## 13. Rencana menyusun proposal baru (Anomaly Detection)

### 13.1 Prinsip kerja

1. **File proposal AD:** `Proposal Thesis/Proposal_Christopher_M0501252075_Rev01.docx`  
   Perbaikan vs Lilik + proposal lama (5 Des 2026 malam): halaman judul dalam, pengesahan lengkap (Kaprodi/Wadek+NIP), tabel Word ×3, gambar alir ×2, Tabel penelitian terkait, prakata bernomor, TOC bertitik, pustaka diperluas.  
   Verifikasi Word: **20 hlm, tables=3 images=2, ALL_OK** (`_verifikasi_proposal_ad_rev01.py`).
2. Arsip RUL: `Proposal Thesis/Proposal_Christopher_M0501252075_RUL_XGBoost_arsip_20261205.docx`.

**Masih opsional (bukan blocker):** nomor halaman otomatis romawi/Arab di header Word; persamaan OMML asli (bukan teks); diagram alir diganti gambar Visio/Draw.io yang lebih rapi; pemadatan TOC setelah pagination final.
3. Isi ilmiah mengikuti §2–§4 file ini; bentuk mengikuti contoh proposal prodi + disiplin `review_format_thesis.md` (margin, Times, spasi sesuai aturan proposal yang dipakai prodi — bila beda dengan template tesis 2026, **contoh proposal yang disahkan menang untuk kolokium**).
4. PPT AD = proyek terpisah nanti (`…_AD_Rev01.pptx`); `_fixed.pptx` tetap arsip.

### 13.2 Urutan penulisan (disarankan)

| Langkah | Deliverable | Ketergantungan |
|---:|---|---|
| 0 | Jawaban dosen §9 + judul AD terpilih (hitung ≤15 kata isi bila akan ke sampul template) | Wawancara |
| 1 | Outline Bab I–III AD (1 halaman) disetujui sendiri / pembimbing | Judul |
| 2 | Bab I penuh (latar→ruang lingkup) | Outline |
| 3 | Bab II (pustaka AD + CBM + fitur + terkait; RUL cukup 1 subbab “kerja terkait/lanjutan”) | Bab I |
| 4 | Bab III (data, protokol meja normal/anomali, fitur, matriks model, metrik) | Bab I–II + status meja |
| 5 | Ringkasan + Summary + kata kunci | Bab I–III stabil |
| 6 | Gambar alir + tabel sumber data + (opsional) matriks eksperimen | Bab III |
| 7 | Daftar pustaka dilengkapi | Sitasi terkunci |
| 8 | Lembar pengesahan / tanggal (kosongkan jika belum) | Prodi |
| 9 | Baca silang vs PPT AD draft & vs meja nyata | Sebelum serah |

### 13.3 Kerangka isi proposal AD (template outline)

```
SAMPUL — judul AD (pendek, jelas)
PERNYATAAN (+ AI) · HAK CIPTA
RINGKASAN / SUMMARY (+ kata kunci AD)
LEMBAR PENGESAHAN · PRAKATA · DAFTAR ISI/TABEL/GAMBAR

I PENDAHULUAN
  1.1 Latar — downtime; CBM; early warning; celah monitoring vs AD multimodal low-cost
  1.2 Rumusan — (sesuai §3.1; 3 butir)
  1.3 Tujuan — (sesuai §3.2; kata kerja terukur)
  1.4 Manfaat
  1.5 Ruang lingkup — deteksi (bukan diagnosis wajib); meja 60 W; FEMTO pendukung;
                      RUL/IoT = luar / stretch; identitas pabrik disamarkan

II TINJAUAN PUSTAKA
  2.1 TPM / CBM / PHM (ringkas; fokus deteksi dini)
  2.2 Anomaly detection (supervised / unsupervised / semi-supervised)
  2.3 Fitur getaran, suhu, MCSA/arus
  2.4 Model kandidat (IF, OCSVM, AE/LSTM-AE, boosting klasifikasi)
  2.5 (Opsional) Weak / noisy label dari log peristiwa
  2.6 Dataset publik relevan (FEMTO sebagai proksi degradasi/anomali)
  2.7 Penelitian terkait + celah
  2.8 (Opsional singkat) RUL sebagai tahap lanjutan — agar jejak kolokium lama jelas

III METODOLOGI
  3.1 Data — meja RIG01; FEMTO; log = contoh struktur (jika P2)
  3.2 Protokol — baseline sehat; induksi anomali terkontrol; split temporal
  3.3 Alur sensor → fitur (warisi Gambar 2 lama, ganti caption ke AD)
  3.4 Ekstraksi fitur — RMS, kurtosis (+ suhu, arus); persamaan (1)(2) dipertahankan
  3.5 Model & matriks lengan AD (§2.3)
  3.6 Evaluasi — ROC-AUC, PR-AUC, F1, FPR; waktu deteksi; (hapus RMSE RUL sebagai utama)
  3.7 Jadwal ringkas / gate Jan 2027 (metrik AD)

DAFTAR PUSTAKA
```

### 13.4 Checklist kualitas proposal AD (sebelum kirim dosen)

**Isi**
- [ ] Judul & seluruh Bab I bilang **deteksi anomali**, bukan estimasi RUL sebagai tujuan utama  
- [ ] Tidak ada sisa “hanya XGBoost AFT untuk RUL” di ruang lingkup  
- [ ] Metrik = deteksi; RMSE/skor PHM hanya jika disebut sebagai kerja lanjutan  
- [ ] Meja 60 W + (opsional) FEMTO dijelaskan peran masing-masing  
- [ ] Fitur ≠ label tetap eksplisit  
- [ ] Selaras jawaban dosen §9  

**Bentuk**
- [ ] Judul sampul terbaca utuh (hindari potong kata seperti “IOTBIAYA” di ekstraksi lama)  
- [ ] Ringkasan ≤ aturan prodi; kata kunci ≤5, abjad  
- [ ] Tabel/gambar berjudul; persamaan + Keterangan  
- [ ] Sitasi nama-tahun; pustaka AD ditambah  
- [ ] File arsip RUL tersimpan terpisah  

**Operasional**
- [ ] Pointer di `Progress Thesis/PROGRESS.md`  
- [ ] Setelah resmi: update `review_thesis.md` §1a  
- [ ] Gate angka Jan 2027 diganti ke tabel AUC/F1 di Gantt  

### 13.5 Estimasi effort

| Blok | Estimasi kasar |
|---|---|
| Outline + Bab I | 2–4 hari fokus |
| Bab II | 3–5 hari (banyak reuse + pustaka AD baru) |
| Bab III | 3–5 hari (tergantung protokol meja & gambar) |
| Ringkasan + poles format | 1–2 hari |
| **Total draft layak baca dosen** | **~2–3 minggu** kalender (paralel dengan PZEM/meja) |

### 13.6 Definition of done (proposal AD draft)

1. File `…_AD_Draft.docx` lengkap Bab I–III + ringkasan bilingual.  
2. Satu halaman ringkas “perubahan dari proposal RUL → AD” untuk pembimbing.  
3. Tidak menimpa arsip RUL / PPT `_fixed`.  
4. Siap dibahas di bimbingan berikutnya tanpa harus menjelaskan ulang seluruh meja.

---

*Dokumen ini hidup. §12–§13 ditambahkan 5 Desember 2026 (review proposal + rencana naskah AD).*
