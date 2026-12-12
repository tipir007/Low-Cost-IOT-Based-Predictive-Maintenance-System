# Review & Rencana Tesis — Predictive Maintenance Berbasis IoT

> Ringkasan hasil diskusi perencanaan tesis Christopher Roberto Panjaitan
> Program: Master of Statistics & Data Science — IPB University
> Terakhir diperbarui: **5 Desember 2026** (arahan dosen → anomaly detection: lihat rencana baru)  
> **Log progress operasional:** `Progress Thesis/PROGRESS.md`  
> **PPT yang dipresentasikan:** `Proposal Thesis/presentasi_Proposal_ChristopherRev02_fixed.pptx` (29 slide)  
> **Rencana pivot AD (belum mengganti kunci §1a sampai dosen ratifikasi):** `plan_anomalydetection_thesis.md`

---

## 1. Konteks & Profil

- **Latar belakang:** Engineering Physics (ITS), 6+ tahun di maintenance/reliability industri, PMP, sertifikasi IoT & K3, saat ini Assistant Manager Engineering di PT. Goodyear Indonesia Tbk.
- **Keunggulan unik untuk tesis:** akses ke masalah industri nyata + data manufaktur nyata + domain reliability/maintenance + skill Python/PLC/IoT/Data Science.
- **Arah tesis:** menggabungkan keahlian teknik + metode statistik/ML (bukan topik data science generik).

---

## 1a. Judul Terpilih & Analisis Kebaruan

### Judul final (terpilih)
> **"Sistem Predictive Maintenance Berbasis IoT Biaya-Rendah dengan Pemanfaatan Riwayat Kerusakan Historis sebagai Weak-Label untuk Estimasi Remaining Useful Life pada Mesin Industri Manufaktur"**

*EN: Low-Cost IoT-Based Predictive Maintenance Leveraging Historical Breakdown Logs as Weak Labels for Remaining Useful Life Estimation of Manufacturing Machinery.*

### Keputusan terkunci (diperbarui 20 November 2026)

- **Judul:** tetap seperti di atas untuk kolokium. **Belum diubah.** Retitle hanya jika fallback resmi ke tahap yang lebih rendah (§1b).
- **Model yang dikaji (6 lengan):** tiga arsitektur — **XGBoost** dengan objektif *survival accelerated failure time* (Chen dan Guestrin 2016; Barnwal, Cho, dan Hocking 2022), **LSTM**, dan **GRU**. Masing-masing dilatih **tanpa *weak label*** (batas bawah = batas atas = sisa waktu yang diketahui / label titik) **dan dengan *weak label*** (selang waktu dari pola log). Data, fitur (setelah normalisasi), pembagian, dan metrik sama. Yang diubah antar sel dalam satu model: hanya penyandian label. LSTM/GRU pada jalur *weak label* memakai loss survival / interval-censored (bukan MSE pada titik palsu). **CNN** hanya di tinjauan pustaka (satu–dua kalimat); tidak diuji dan tidak masuk tabel hasil.
- **Arsitektur IoT / aplikasi Android bukan objek penelitian utama.** Masukan dosen (Pak Toro): tetap di pemodelan. Alur sensor (getaran, suhu, arus, kartu SD) dijelaskan sebagai informasi. Prototype PdM IoT + Android = **Tahap 3 (stretch / penerapan)**, bukan syarat kelulusan jika Tahap 1–2 sudah kuat (§1b).
- **Data latih:** dataset publik *run-to-failure* (FEMTO utama, C-MAPSS untuk metrik) dan testbed motor gearbox 60 W. Log pabrik hanya contoh struktur label, tidak digabung ke CSV sensor. Fitur lintas skala memakai normalisasi / indikator relatif (bukan ampere absolut antar kelas daya).
- **Rekaman uji:** CSV di microSD. Laptop boleh mati selama uji. Layar, TTL-USB, Blynk, dan Antares tidak dipakai. Delapan belas komponen node di `Beli alat dan sensor/list_tools&komponen.xls` ditandai sudah ada pada 10 November 2026 (total rencana Rp703.172 termasuk cadangan 10%). Sesi 1–4 (13 & 22 Nov): I2C+suhu; microSD; RTC+suhu CSV; **getaran MPU baseline diam** (`RIG01_vib.csv`, rms≈0,002 g, kurt≈3). Berikutnya: motor hidup satu setpoint, lalu PZEM. Rpm poros belum diukur.

- **Versi ringkas:** "Predictive Maintenance Berbasis IoT dengan Weak-Label dari Riwayat Kerusakan untuk Estimasi Remaining Useful Life Mesin Industri Manufaktur."
- **Catatan cakupan:** objek dibuat **umum** ("mesin industri manufaktur") agar framework *generalizable* dan **menyamarkan identitas perusahaan**. Hindari menulis "semua jenis industri" (over-claim). Di batasan masalah: *framework umum, divalidasi lewat studi kasus mesin berputar di industri manufaktur (tanpa nama perusahaan)*.

### 1b. Tangga tahap & fallback (20 November 2026)

Karena target akhir (model RUL + sistem utuh) berat, ruang lingkup dibagi tiga tahap. Judul saat ini mengunci arah **Tahap 2**; lantai dan stretch ditulis eksplisit di batasan masalah.

| Tahap | Isi | Status dalam tesis |
|---|---|---|
| **1 — lantai minimum** | Pengambilan data; acuan pola *weak label*; deteksi abnormality → model gejala abnormal | Wajib tercapai |
| **2 — target ilmiah utama** | Data lanjut bila sempat; model estimasi RUL (XGBoost AFT, LSTM, GRU × tanpa/dengan *weak label*) | Target yang dibela di judul sekarang |
| **3 — stretch / penerapan** | Merancang prototype utuh: sistem PdM estimasi RUL berbasis IoT + aplikasi Android | Bukan syarat kelulusan jika 1–2 kuat |

**Aturan fallback:** gagal Tahap 3 → cukup Tahap 2; gagal Tahap 2 → cukup Tahap 1; kemudian **judul dan scope disesuaikan** mengikuti tahap yang benar-benar tercapai. Judul cadangan untuk lantai Tahap 1 disiapkan di catatan internal (deteksi abnormal / kondisi + pola riwayat), **belum** dipasang di cover.

### 1c. Presentasi kolokium — rencana B: gaya PMC / EcoReward (dikunci 20 November 2026)

#### Review ringkas (sebelum rebuild)

| Aspek | Status terkunci | Catatan |
|---|---|---|
| Judul | Tetap (§1a) | Belum diubah; retitle hanya jika fallback |
| Tangga 3 tahap | §1b | 1 abnormal → 2 RUL → 3 IoT/Android stretch |
| Model | 6 lengan | XGBoost AFT, LSTM, GRU × tanpa/dengan *weak label*; CNN pustaka saja |
| Timeline | Excel Gantt ada | Sheet `Gantt_Bulanan` → slide Timeline |
| PPT GEMO (versi lama) | Digunakan sebagai **arsip** | Banyak slide pemisah kanan kosong; kurang memuaskan → diganti pendekatan |
| PPT baru | **Rencana B** | Visual + struktur meniru EcoReward/PMC; isi tetap kunci tesis |

Acuan: `FIX - PMC - Sigma Data Automation - EcoReward.pdf` — ditiru **cara menjelaskan** (outline, section opener, tipografi, ruang napas), **bukan** isi WBS/cost/stakeholder/risk EcoReward.

| Keputusan | Isi |
|---|---|
| **Jalur visual** | **B — PMC/EcoReward-like:** kanvas bersih, section opener penuh, kontras tinggi. **GEMO bukan template utama.** |
| **Berkas yang dipresentasikan (kunci 5 Des 2026)** | `Proposal Thesis/presentasi_Proposal_ChristopherRev02_fixed.pptx` — **29 slide**; review detail §1c-bis. |
| **Arsip / draft** | Rev02 tanpa `_fixed`; Rev01; Rev03 Aesthetic; GEMO backup `…_GEMO_backup_20261120_1957`; template GEMO. |
| **Berkas Gantt** | `Proposal Thesis/Timeline_Penelitian_Christopher_Gantt.xlsx` → sheet **`Gantt_Bulanan`** → `aset_presentasi/png_gantt_bulanan.png`. |
| **Yang ditiru** | Cover bersih; outline bernomor; opener per bab; 1 ide/slide; gambar/diagram; Gantt; penutup. |
| **Yang tidak ditiru** | WBS, anggaran, stakeholder matrix, risk register sebagai kerangka kolokium. |
| **Pembimbing di cover** | Septian Rahardiantoro, M.Si., Ph.D · Sachnaz Desta Oktarina, M.Agr., Ph.D (dari lembar persetujuan proposal). |

**Struktur narasi Rev02 (Bab I–II wajib utuh):**

| Blok | Fungsi | Isi kunci |
|---|---|---|
| Bab I | Pendahuluan 1.1–1.5 | Evolusi perawatan/TPM; RUL & sinyal; cold-start; fitur≠label; **jembatan mengapa XGBoost AFT/LSTM/GRU**; rumusan 6 lengan; tujuan+manfaat; ruang lingkup+tangga |
| Bab II | Tinjauan 2.1–2.9 | TPM/CBM/PHM; RUL; survival→AFT; getaran/MCSA; ML (±CNN pustaka); weak supervision; alur sensor; Tabel terkait; sintesis celah |
| Metode ringkas | Penunjang | Data/metrik; matriks 6 lengan; strong vs weak; meja 60 W + foto |
| Jadwal & output | Penutup | Gantt bulanan; keluaran tahap; terima kasih |

**Outline Rev02 (29 slide):** cover → outline → opener Bab I + 1.1 (latar/cold-start/fitur≠label) → **jembatan 3 model** → rumusan → tujuan/manfaat → ruang lingkup → opener Bab II + 2.1–2.9 + sintesis → metode ringkas → Gantt → output → terima kasih.

**Checklist eksekusi PPT:**

| # | Item | Status |
|---|---|---|
| 1 | Update §1c keputusan B (dokumen ini) | ✅ |
| 2 | Backup PPT GEMO terakhir | ✅ |
| 3 | Rev01 gaya PMC (~18 slide) | ✅ arsip |
| 4 | Rev02: Bab I + Bab II + gambar | ✅ lalu diperluas jembatan model |
| 5 | Embed Gantt + konsistensi 6 lengan / tangga 3 tahap | ✅ |
| 6 | Verifikasi berurutan 1→akhir | ✅ preview `_preview_rev02/` |
| 7 | Slide jembatan sebelum rumusan (mengapa 3 model); total 29 | ✅ |
| 8 | Pengait antar-slide + verifikasi 1→29 + font terbaca | ✅ (20 Nov 2026) |
| 9 | Ekspansi TPM/CBM/PHM (slide 13) + persamaan Word OMath (16/23) | ✅ |
| 10 | Presentasi kolokium memakai `_fixed.pptx` | ✅ (terekam 5 Des 2026) |

### 1c-bis. Review detail PPT yang dipresentasikan (5 Desember 2026)

**Berkas:** `Proposal Thesis/presentasi_Proposal_ChristopherRev02_fixed.pptx`  
**Metode review:** ekstraksi teks seluruh slide + hitung aset gambar; dicek terhadap keputusan terkunci §1a–§1c (6 lengan, tangga 3 tahap, FEMTO/C-MAPSS, meja 60 W, IoT = stretch).

#### Verdict

| Aspek | Nilai | Catatan |
|---|---|---|
| Keselarasan isi vs kunci tesis | **Kuat** | Judul, 6 lengan, ±≠label, WL, tangga 3 tahap, gate Jan 2027 konsisten |
| Alur narasi kolokium | **Kuat** | Bab I → Bab II → metode → Gantt → output; jembatan model sebelum rumusan |
| Visual / PMC | **Cukup–baik** | Opener bab, matriks 6 lengan, gambar persamaan s16/s23/s25, Gantt; s20 terutama gambar tabel |
| Risiko Q&A | **Sedang** | Naskah proposal docx masih bisa tertinggal (XGBoost-only) vs PPT 6 lengan; meja PZEM/AC belum lulus saat PPT dikunci |
| Perlu rebuild sebelum sidang? | **Tidak wajib** | Cukup catatan revisi minor jika pembimbing minta; jangan ganti file kunci tanpa alasan |

#### Inventaris slide (29)

| # | Peran | Isi inti (ringkas) | Aset | Selaras kunci? |
|---:|---|---|---:|---|
| 1 | Cover | IPB; judul penuh; Christopher M0501252075; pembimbing Septian & Sachnaz; Bogor 2026 | 1 img | ✅ |
| 2 | Outline | I Pendahuluan · II Pustaka · III Metode · IV Jadwal/output | — | ✅ |
| 3 | Opener Bab I | Pendahuluan | — | ✅ |
| 4 | 1.1 | Keandalan; evolusi korektif→preventif→prediktif; TPM; PdM → RUL | 1 | ✅ |
| 5 | 1.1 | RUL; getaran/suhu/arus; IoT murah; FEMTO + C-MAPSS metrik; cold-start | 1 | ✅ |
| 6 | 1.1 | Cold-start vs log CMMS; usulan WL; validasi FEMTO & meja 60 W; kontribusi di **mekanisme label** | — | ✅ |
| 7 | 1.1 | **Fitur ≠ label**: X (RMS/kurt/suhu/arus) · Y kuat · Ỹ weak (selang; tidak digabung CSV) | — | ✅ penting |
| 8 | Jembatan model | Mengapa XGBoost AFT, LSTM, GRU (selisih antar model & ± WL) | — | ✅ |
| 9 | 1.2 Rumusan | (1) bentuk WL (2) rumuskan 3 model ± WL (3) sejauh mana WL meningkatkan kinerja | — | ✅ |
| 10 | 1.3–1.4 | Tujuan 1–4 (termasuk tabel fitur meja 60 W) + manfaat teoretis/praktis/industri/akademik | — | ✅ |
| 11 | 1.5 | Tangga 1 lantai / 2 target RUL / 3 stretch IoT+Android; batas objek & fallback | — | ✅ |
| 12 | Opener Bab II | Tinjauan pustaka | — | ✅ |
| 13 | 2.1–2.2 | TPM → CBM → PHM; 4 proses generik → RUL | 1 | ✅ |
| 14 | 2.3 | Definisi RUL; syarat RTF; benchmark FEMTO utama / C-MAPSS metrik | — | ✅ |
| 15 | 2.4 | Survival → jembatan AFT & loss interval-censored LSTM/GRU | 1 | ✅ |
| 16 | 2.5 | Getaran (RMS, kurtosis) + MCSA/arus; PZEM 10 A di 220 V; persamaan (gambar) | 2 | ✅ |
| 17 | 2.6 | XGBoost AFT / LSTM / GRU diuji ± WL; **CNN pustaka saja** | — | ✅ |
| 18 | 2.7 | Weak supervision; bukan MSE titik palsu; AFT bounds / survival loss | 1 | ✅ |
| 19 | 2.8 | Alur sensor→fitur sebagai konteks; IoT/Android bukan objek utama | 1 | ✅ |
| 20 | 2.9 | Penelitian terkait (konten utama di gambar tabel) | 1 | ⚠️ teks jarang terekstrak — pastikan sitasi terbaca di proyektor |
| 21 | Sintesis | Celah cold-start/log; klaim metodologis + empiris 6 lengan + data meja + FEMTO | — | ✅ |
| 22 | Opener metode | Data, 6 lengan, label | — | ✅ |
| 23 | Data & metrik | FEMTO / C-MAPSS metrik / meja 60 W; fitur; RMSE + skor PHM; persamaan (gambar) | 2 | ✅ |
| 24 | Matriks 6 lengan | 3 model × tanpa/dengan WL; data/fitur/split/metrik sama | — | ✅ inti eksperimen |
| 25 | Strong vs weak | Contoh angka + jalur survival/interval-censored (gambar) | 2 | ✅ |
| 26 | Meja 60 W | ESP32; CSV microSD; baseline→degradasi; gate Jan 2027; paralel A/B | 5 | ✅; status alat di lapangan menyusul |
| 27 | Gantt | Timeline bulanan; gate data awal Jan 2027 | 1 | ✅ |
| 28 | Output | Keluaran 1–3; celah dijawab; terkunci: judul, 6 lengan, IoT stretch | — | ✅ |
| 29 | Terima kasih | Siap masukan | 1 | ✅ |

#### Kekuatan

1. **Kontribusi diposisikan benar** (s6, s21, s28): mekanisme *weak label* / cold-start — bukan klaim “IoT baru”.
2. **Disiplin fitur vs label** (s7, s16, s18, s25) mengurangi risiko salah paham MCSA/arus sebagai label.
3. **Desain 6 lengan eksplisit** (s8–s10, s17, s24) dengan kontrol: hanya penyandian label yang berubah.
4. **Tangga 3 tahap + fallback** (s11, s28) selaras §1b; IoT/Android jelas stretch.
5. **Persamaan & contoh** pada s16 / s23 / s25 memakai gambar (Word OMath) — cocok untuk proyektor.
6. **Cover & pembimbing** sesuai lembar persetujuan.

#### Celah / risiko (bukan wajib ubah file kunci)

| # | Temuan | Saran |
|---|---|---|
| 1 | Slide **20** hampir seluruhnya gambar — sulit di-grep; risiko font kecil di layar | Saat Q&A, siapkan 2–3 baris “penelitian terkait” lisan; jika revisi, naikkan kontras/ukuran |
| 2 | **Proposal `.docx`** di §13 masih dicatat XGBoost-only vs PPT 6 lengan | Selaraskan naskah ke matriks s24 sebelum/sesudah masukan kolokium |
| 3 | s26 menyebut microSD/PZEM/rpm “menyusul” — meja nyata (Des 2026) sudah lebih maju di getaran; PZEM AC belum lulus | Update status alat di naskah/Bab IV nanti; PPT kolokium boleh dibiarkan sebagai snapshot |
| 4 | Timestamp cover “Bogor, 2026” tanpa tanggal hari | Normal untuk proposal; isi tanggal resmi jika diminta prodi |
| 5 | Tidak ada slide angka RMSE empiris (memang belum gate Jan 2027) | Tetap jujur: hasil = rencana; gate data di s27 |

#### Cek konsistensi vs kunci §1a

| Kunci | Di PPT `_fixed`? |
|---|---|
| Judul panjang tidak diubah | ✅ s1 |
| XGBoost AFT + LSTM + GRU × ± WL (6) | ✅ s8, s17, s24 |
| CNN hanya pustaka | ✅ s17 |
| FEMTO utama; C-MAPSS metrik | ✅ s5, s14, s23 |
| Log pabrik = struktur label, tidak digabung CSV | ✅ s7, s11, s23 |
| Meja gearbox 60 W / fitur node | ✅ s10, s23, s26 |
| IoT + Android = Tahap 3 stretch | ✅ s11, s19, s28 |
| Gate data dosen awal Jan 2027 | ✅ s26, s27, s28 |

#### Rekomendasi tindak lanjut (pasca presentasi)

1. Simpan `_fixed.pptx` sebagai **versi presentasi resmi**; jangan overwrite tanpa salinan bertanggal.
2. Tangkap masukan pembimbing/penguji ke log singkat di `Progress Thesis/PROGRESS.md`.
3. Selaraskan `Proposal_Christopher_*.docx` ke 6 lengan jika belum.
4. Lanjutkan meja: **PZEM sisi 220 V** → CSV `V/I/P` → setpoint → arah uji panjang (sejajar FEMTO).

### 1d. Timeline penelitian (disusun 20 November 2026)

Acuan keras yang sudah ada: **data kuantitatif untuk dosen = awal Januari 2027** (§14.7). Tanggal kolokium dan sidang **belum** ditetapkan — slot kolokium disisipkan segera setelah tanggal resmi keluar. Timeline di bawah mengikuti tangga §1b.

**Berkas Gantt (Excel):** [`Proposal Thesis/Timeline_Penelitian_Christopher_Gantt.xlsx`](Proposal Thesis/Timeline_Penelitian_Christopher_Gantt.xlsx) — sheet `Data_Timeline`, `Gantt_Bulanan` (**sumber slide PPT**), `Gantt_Mingguan_Gate`, `Jalur_Paralel`. Ekspor ke PPT memakai **Gantt bulanan**, bukan gantt mingguan.

```mermaid
gantt
  title Timeline_tesis_Christopher
  dateFormat YYYY-MM-DD
  axisFormat %b_%Y
  section Selesai
  Proposal_alat_node_sesi1           :done, a1, 2026-10-01, 2026-11-15
  section Kolokium_dan_fondasi
  PPT_PMC_EcoReward_dan_kolokium     :active, b1, 2026-11-20, 2026-12-15
  section Tahap1_data_abnormal
  microSD_PZEM_uji24jam              :c1, 2026-11-20, 2026-12-05
  Baseline_sehat_dan_deteksi_abnormal :c2, 2026-12-01, 2026-12-20
  section Tahap2_RUL
  Skrip_6_lengan_FEMTO               :d1, 2026-11-20, 2027-01-05
  Lintasan_RIG01_degradasi           :d2, 2026-12-05, 2026-12-31
  Gate_data_dosen                    :milestone, m1, 2027-01-05, 1d
  Analisis_BabIV_metrik              :d3, 2027-01-05, 2027-03-15
  section Tahap3_stretch
  Prototype_IoT_Android              :e1, 2027-03-01, 2027-05-31
  section Naskah
  BabIV_V_dan_revisi                 :f1, 2027-01-15, 2027-06-30
```

| Periode | Fokus | Keluaran yang ditunggu | Tahap |
|---|---|---|---|
| **Okt – mid Nov 2026** (selesai) | Proposal diselaraskan; set 60 W; node; sesi tegangan rendah; FEMTO/C-MAPSS diunduh | Berkas proposal; nameplate; I2C/suhu lulus | Fondasi |
| **20 Nov – mid Des 2026** | Kolokium (PPT **gaya PMC/EcoReward**, rencana B); microSD + PZEM + uji 24 jam; mulai skrip 6 lengan di FEMTO | Presentasi siap; CSV sehat; angka RMSE/skor awal (minimal XGBoost) | Kolokium + Tahap 1 mulai + Tahap 2 mulai |
| **Des 2026** | Baseline sehat; deteksi abnormal; **satu lintasan degradasi `RIG01`** | Model gejala abnormal; `t_akhir`; label kuat & pola lemah di lintasan | Tahap 1 → masuk Tahap 2 |
| **Awal Jan 2027** | **Gate data ke dosen** | CSV `RIG01` + angka publik (RMSE & skor), bukan perkiraan | Gerbang §14.7 |
| **Jan – Mar 2027** | Selesaikan 6 lengan (XGBoost AFT, LSTM, GRU × ± WL); Bab IV | Tabel perbandingan lengkap; pembahasan | Tahap 2 |
| **Mar – Mei 2027** (stretch) | Prototype PdM IoT + Android bila Tahap 2 sudah kuat | Demo baca estimasi dari API/CSV | Tahap 3 |
| **Apr – Jun 2027** (perkiraan) | Bab V, revisi, sidang (tanggal mengikuti prodi) | Naskah final | Penutup |

**Paralel wajib (dua jalur §14.7):**

| Jalur | Nov–Des 2026 | Gate Jan 2027 |
|---|---|---|
| **A. Publik** | Pipeline fitur + latih 6 lengan di FEMTO (boleh bertahap: XGBoost dulu, LSTM/GRU menyusul) | Minimal satu set RMSE & skor yang bisa ditunjukkan |
| **B. Meja 60 W** | microSD → 24 jam → PZEM → lintasan degradasi | CSV `RIG01` sehat→degradasi→ambang |

**Titik keputusan fallback (evaluasi singkat tiap akhir bulan):**

- Akhir Des 2026: jika lintasan RUL belum siap tetapi deteksi abnormal + data sehat ada → Tahap 1 terkunci sebagai lantai.
- Akhir Feb 2027: jika 6 lengan belum lengkap tetapi XGBoost ± WL + satu pembanding DL ada → pertahankan judul RUL; DL kedua boleh menyusul.
- Akhir Mar 2027: jika model RUL sudah ada → Tahap 3 opsional; jika RUL gagal → retitle ke lantai Tahap 1 (§1b).

### Letak kebaruan (bedah per komponen)
| Komponen judul | Novel? | Keterangan |
|---|---|---|
| "Predictive Maintenance Berbasis IoT" | ❌ | Sudah umum |
| "Estimasi Remaining Useful Life" | ❌ | Topik mapan (C-MAPSS, FEMTO) |
| "Mesin Industri Manufaktur" | ❌ | Objek generik |
| "Biaya-Rendah" (node ESP32 di testbed 60 W) | 🟡 | Konteks data. Arsitektur IoT tidak dikaji sebagai hasil penelitian |
| **"Riwayat Kerusakan Historis sebagai Weak-Label"** | ✅ | **Inti kebaruan** |

### Inti kebaruan — *bridging the cold-start problem* ⭐
- **Gap riset:** model RUL umumnya mengasumsikan data sensor + label run-to-failure lengkap. Di lapangan, mesin yang **baru dipasang sensor** belum punya siklus kerusakan terekam (**cold-start**), sementara pabrik **sudah punya histori kerusakan bertahun-tahun (CMMS/breakdown log)** yang belum dimanfaatkan untuk pemodelan sensor.
- **Kontribusi:** memakai **log kerusakan historis sebagai *weak label*** untuk mem-bootstrap model RUL berbasis sensor pada mesin dengan data "muda". Berlaku lintas-industri.

### Kebaruan pendukung
- Node biaya-rendah di meja uji memasok tabel fitur (RMS, kurtosis, suhu, arus) tanpa bergantung pada kuota pesan cloud. Arus dibaca PZEM-004T varian 10 A di kabel 220 V, bukan dari keluaran drive.
- Tiga model (XGBoost AFT, LSTM, GRU) masing-masing dijalankan dua kali pada penyandian label yang sama, sehingga selisih dalam satu arsitektur berasal dari ada atau tidaknya *weak label*, dan selisih antar arsitektur menjadi pembanding yang diminta pembimbing.

### Risiko kritik penguji & mitigasi
1. "IoT PdM & RUL sudah banyak" → tegaskan kontribusi di **mekanisme weak-label untuk cold-start**, bukan IoT/RUL-nya; Android/IoT utuh = Tahap 3 stretch.
2. "Weak supervision sudah ada di bidang lain" → posisikan sebagai **adaptasi spesifik** untuk RUL industri dengan label dari event-log CMMS.
3. "Buktikan berdampak" → **enam lengan**: tiga model × (tanpa vs dengan weak-label); metrik RMSE dan skor asimetris pada FEMTO (+ C-MAPSS metrik).
4. "Kenapa tidak CNN?" → CNN tetap di pustaka; pembanding DL yang diuji = LSTM dan GRU (permintaan pembimbing).

### Klaim kontribusi (siap pakai di proposal)
1. **Metodologis:** kerangka *weak-supervised RUL* yang memanfaatkan riwayat kerusakan historis (event-log) untuk mengatasi *cold-start* pada mesin baru diinstrumentasi, diuji pada XGBoost AFT serta pembanding LSTM dan GRU.
2. **Data:** tabel fitur dari node biaya-rendah (getaran, suhu, arus) pada testbed mesin berputar, dengan salinan rekaman di kartu microSD. Alur sensor dijelaskan sebagai informasi, bukan sebagai rancangan arsitektur yang diuji.
3. **Empiris:** bukti apakah *weak label* dari pola log historis **meningkatkan kinerja estimasi RUL** dibanding baseline label titik, pada ketiga arsitektur (divalidasi pada studi kasus + dataset publik).

> **Status novelty:** cukup & defensibel untuk tesis S2 (asalkan framing ditekankan pada weak-label/cold-start). Untuk level jurnal: incremental-tapi-nyata — perkuat dengan baseline comparison + positioning literatur weak-supervision/transfer-learning di PdM.

---

## 2. Rekomendasi Topik Tesis

| # | Topik | Metode statistik/DS | Kecocokan |
|---|---|---|---|
| 1 | **Predictive Maintenance — Prediksi Remaining Useful Life (RUL)** ⭐ | Survival analysis (Weibull, Cox), time-series + ML (XGBoost, LSTM) | Paling pas — sesuai pekerjaan harian |
| 2 | Forecasting & optimisasi konsumsi energi | SARIMA, Prophet, LSTM, regresi, optimisasi | Sejalan rekam jejak hemat energi |
| 3 | Deteksi anomali dini data sensor IoT | Isolation Forest, Autoencoder, SPC, change-point | Sejalan sertifikasi IoT |
| 4 | Peramalan permintaan & optimisasi inventori spare part | Croston/SBA, time-series, inventory optimization | Sejalan program spare-part localization |

**Rekomendasi utama: Topik #1 (RUL)** — bobot statistik tinggi, sesuai domain, dampak bisnis jelas.

---

## 3. Analisis Data Breakdown (`Breakdown_2023-2026.xlsx`)

### Temuan
- **Jenis:** log kejadian breakdown/downtime (BUKAN data sensor).
- **Ukuran:** 3.586 baris, rentang 2023–2026 (4 tahun).
- **Mesin:** BB1 (1.524), BB4 (1.223), BB3 (827), BB2 (12) — kemungkinan Banbury Mixer.
- **Tipe Loss:** Downtime (DT_T: 2.427), Minor Stop (MS_T: 1.156).
- **Failure mode:** 48 kategori. Top: Carbon (635), Gate (298), Intralock (283), Rack conveyor (242), Promolik (210), Process Oil (143), Mill (139), Mixer (135).
- **Pareto:** *Promolik pump clogged* ≈ 34,5% total downtime (failure mode dominan).
- **Kolom:** Tanggal, Shift, Jam DT, Jam Finish, Duration, Machine, Tipe Loss, Detail Loss, Deskripsi Loss.
- **Sheet turunan:** Pareto Failure Mode, Monthly Trend, analisis Promolik & Sticky Compound.

### Kecocokan
- ✅ **Cocok untuk:** reliability analysis (MTBF, Weibull/survival), downtime forecasting, failure-mode classification, framing "Zero Failure".
- ❌ **Tidak cukup sendiri untuk:** RUL berbasis sensor (tidak ada data condition monitoring).

### Catatan kualitas data (perlu cleaning)
- Duration ada **nilai negatif** (min −23,8 jam) & maks 24,75 jam → error hitung lintas tengah malam.
- Kolom `Jam DT` bertipe campuran (datetime & time) → perlu normalisasi.
- BB2 hanya 12 baris → pertimbangkan dikecualikan.
- 3 baris deskripsi kosong (minor).

---

## 4. Kebutuhan Data untuk Predictive Maintenance / RUL

Tiga pilar data (di-join via `machine_id` + `timestamp`):

1. **Data kondisi mesin (sensor):** vibrasi (RMS, FFT), temperatur, arus/daya, RPM/beban, parameter proses. *Paling penting.*
2. **Riwayat perawatan & kerusakan:** work order (PM/CM), catatan breakdown, penggantian komponen → sumber **label** (dari SAP PM / dashboard breakdown). *Wajib.*
3. **Master aset:** spesifikasi (tipe, HP, merk, tahun), lokasi/lini, kekritisan, pola operasi.

### Bentuk akhir dataset
```
machine_id | timestamp | vibrasi | suhu | arus | rpm | ...fitur | jam_operasi | event_failure(0/1) | RUL
```
- `event_failure` → untuk survival analysis & klasifikasi.
- `RUL` → untuk regresi.
- **Rule of thumb:** butuh puluhan kejadian run-to-failure per kelas aset agar valid.

### Alternatif dataset publik (untuk membangun & validasi metode)
- **NASA C-MAPSS** (turbofan) — standar RUL.
- **NASA IMS Bearing** / **FEMTO-PRONOSTIA** — vibrasi bearing run-to-failure (vibrasi-only).
- **Microsoft Azure Predictive Maintenance** / **AI4I 2020** (Kaggle/UCI).

### Isu akses & kerahasiaan
- Izin resmi pemakaian akademik + **anonimisasi** (nama mesin/angka sensitif).
- Strategi aman: kembangkan metode di dataset publik → demonstrasikan di data Goodyear (anonim) sebagai studi kasus.

---

## 5. RUL Berbasis Sensor: Vibrasi vs Suhu vs Arus

| Aspek | Vibrasi 🟢 | Suhu 🟡 | Arus (MCSA) |
|---|---|---|---|
| Kekuatan | Indikator paling dini untuk kerusakan mekanis (bearing, misalignment, imbalance) | Masalah termal/pelumasan/pendinginan | Deteksi via pola arus (rotor bar, bearing, unbalance) |
| Lead time | Panjang (dini) | Pendek (lagging) | Sedang–baik |
| Cocok RUL? | Sangat cocok | Lebih ke anomali/RUL horizon pendek | Fitur utama/pelengkap kuat |

**Kesimpulan:** vibrasi saja sudah cukup untuk RUL (gold standard mesin berputar). Suhu saja lebih cocok untuk anomaly detection. Arus (MCSA) adalah fitur berharga, bukan sekadar pelengkap.

**Syarat wajib RUL:** data **degradasi dari waktu ke waktu sampai rusak (run-to-failure)**, bukan spot-check; beberapa kejadian kegagalan; bisa di-link ke tanggal breakdown (label).

> Jika vibrasi hanya spot-check (bukan tren kontinu sampai rusak) → pivot ke **klasifikasi kondisi (sehat/waspada/bahaya)** atau **deteksi anomali**.

---

## 6. Feasibility Data Mulai Desember 2026

> **Diperbarui:** pemasangan sensor **tidak lagi menunggu Desember 2026 dan tidak memakai vacuum hoist**. Objek RUL berbasis IoT adalah motor gearbox **60 W, keluaran 100 rpm** di meja uji (§10 dan §14). Bagian di bawah ini tetap berlaku hanya bila nanti ada sensor di mesin pabrik.

- RUL butuh siklus run-to-failure sebelum deadline → tergantung (a) deadline sidang & (b) frekuensi kegagalan komponen.
- **Kabar baik:** beberapa failure mode sering terjadi (Carbon 635, Intralock 283, Promolik ~75) → siklus run-to-failure bisa terkumpul cepat untuk komponen yang sering gagal.
- **Keuntungan data prospektif:** bisa dirancang benar sejak awal (frekuensi konsisten, link machine_id, catat tanggal & jenis kegagalan sebagai label).

### Strategi hybrid (de-risk timeline) ⭐
1. **Sekarang:** bangun & validasi metodologi RUL pakai dataset publik (FEMTO/NASA).
2. **Sekarang, di meja uji:** kumpulkan getaran, suhu, dan arus pada motor gearbox 60 W (100 rpm) dengan degradasi terencana (§14).
3. **Log Goodyear** hanya sebagai contoh struktur label lemah yang dianonimkan, bukan tempat sensor dipasang.
- **Rencana cadangan:** jika waktu mepet → geser tujuan ke klasifikasi kondisi / deteksi anomali (butuh lebih sedikit data).

---

## 7. Aplikasi IoT Predictive Maintenance

> **Bukan objek penelitian utama (Tahap 3 = stretch).** Diagram di bawah adalah konteks aliran data / visi penerapan. Yang dikaji di Tahap 2 adalah model RUL (XGBoost AFT, LSTM, GRU ± *weak label*) pada tabel fitur. Dasbor, Telegram, broker cloud, dan aplikasi Android tidak menjadi syarat Bab IV. Rekaman uji yang dihitung adalah CSV di kartu SD.

### Arsitektur end-to-end (informasi)
```
[Sensor IoT]      [Ingestion]        [Storage]         [ML / RUL]        [Aplikasi]
ESP32 +      →    MQTT broker   →    Time-series   →   Feature       →   Dashboard web
- Vibrasi         (Mosquitto/        DB (Postgres/     extract (RMS,     - Live monitoring
  (MPU6050)        HiveMQ)           TimescaleDB)      kurtosis, FFT)    - Health indicator
- Suhu                                                 + Model RUL       - Prediksi RUL
  (DS18B20)                                            (FastAPI)         - Alert WA/Telegram
- Arus (drive)
```

### Tech stack (memanfaatkan skill yang sudah ada)
| Lapisan | Pilihan | Alasan |
|---|---|---|
| Hardware | ESP32 + MPU6050 + DS18B20/MLX90614 | Murah, umum untuk riset |
| Protokol | MQTT (Mosquitto/HiveMQ Cloud gratis) | Standar IoT |
| Backend/API | Python FastAPI | Sudah Python; mudah serve ML |
| Database | PostgreSQL/TimescaleDB (Neon) | Sudah dipakai di proyek Maven Coffee |
| ML/RUL | XGBoost AFT, LSTM, GRU (± weak label) | Enam lengan yang dikunci. CNN hanya pustaka |
| Dashboard | Next.js (portfolio) atau Streamlit (cepat) | Next.js = demo portfolio |
| Alert | Telegram/WhatsApp | Notifikasi dini |

### Roadmap bertahap (selaras §1b)
- **Fase 0 (sekarang):** pipeline data + dataset publik; acuan pola *weak label*.
- **Tahap 1:** pengambilan data meja; deteksi abnormality / model gejala abnormal.
- **Tahap 2:** latih **XGBoost AFT, LSTM, dan GRU** masing-masing dua kali pada FEMTO (tanpa dan dengan *weak label*), catat RMSE dan skor; ulangi protokol label pada CSV `RIG01` bila lintasan siap.
- **Tahap 3 (stretch):** prototype sistem PdM IoT + aplikasi Android setelah model terpilih.

---

## 8. Koneksi Baca Arus dari Drive

> **Tidak dipakai untuk objek IoT tesis ini.** Vacuum hoist (PowerFlex 525) dikeluarkan. Motor pabrik (PowerFlex 700S) juga bukan tempat sensor dipasang. Catatan di bawah disimpan sebagai arsip opsi pabrik. Untuk motor gearbox 60 W, arus dibaca di jalur suplai 220 V dengan PZEM-004T (§14.2).

### Motor besar (250–1500 HP) — PowerFlex 700S
Opsi membaca arus, dari paling praktis:
1. **Analog Output drive → ESP32** ⭐ — set AO = Output Current (4–20 mA / 0–10 V), baca via ADS1115 (+ resistor/pembagi tegangan). Akurat, murah, cepat. Syarat: ada AO bebas.
2. **EtherNet/IP via gateway** — pasang 20-COMM-E, baca parameter via Raspberry Pi + `pycomm3` → MQTT (data lengkap). ESP32 langsung CIP = sulit.
3. **Baca dari PLC/SCADA** — paling aman di produksi (via OPC UA/MQTT gateway).
4. **CT clamp eksternal** — CT ber-rating sesuai (ratusan A) → transducer 4–20 mA → ESP32. Independen & terisolasi.

**Wiring Opsi 1 (ringkas):** ESP32 **hanya** ke terminal **SINYAL** analog output (tegangan rendah), BUKAN ke daya motor. 4–20 mA → resistor ±150 Ω → 0,6–3,0 V → ADS1115 → ESP32 (I2C). **Gunakan isolator sinyal/I2C** untuk hindari ground loop.

### Motor kecil (5,5 kW, vacuum hoist) — PowerFlex 525 — tidak dipakai

Status: dikeluarkan dari objek penelitian pada 24 Oktober 2026.
- Lebih mudah: **Modbus RTU via RS-485** (ESP32 + MAX485 baca register arus langsung) ⭐, atau EtherNet/IP embedded (525), atau Analog Output.
- Arus full-load ~11 A → kalau pakai CT eksternal cukup CT kecil (SCT-013-020).
- **⚠️ Catatan metodologis:** kegagalan vacuum hoist **jarang tercatat** → RUL supervised sulit. **Pivot ke Anomaly Detection / Condition Monitoring (unsupervised)** — tidak butuh label; pelajari pola normal siklus angkat, tandai penyimpangan. Sekaligus mulai log kegagalan prospektif.

> ⚠️ Safety: pekerjaan kelistrikan ikut prosedur K3; pengukuran selalu di sisi sinyal (4–20 mA/CT secondary), bukan menyadap daya.

---

## 9. Penyimpanan Data ESP32 Saat Offline

- ESP32 adalah mikrokontroler mandiri → tetap mengukur & menyimpan walau laptop offline, **asalkan punya daya sendiri** (adaptor terpisah, bukan USB laptop).
- **Media simpan:** MicroSD (utama, GB, CSV) 🟢; LittleFS/SPIFFS (buffer kecil); RAM/PSRAM (hilang saat mati daya).
- **Komponen pendukung:**
  - **RTC DS3231** — timestamp akurat saat offline (baterai koin).
  - **Pola Store-and-Forward** — online: kirim MQTT + simpan SD; offline: simpan SD; saat koneksi balik: upload backlog → tidak ada data hilang.
- **Selama uji berjalan, laptop boleh mati.** ESP32 hidup dari adaptor 5 V, jam dari DS3231, baris fitur masuk microSD. Kabel USB laptop dicabut supaya tidur laptop tidak memutus daya node.
- **Kuota pesan cloud tidak membatasi uji.** Blynk gratis sekitar 100.000 pesan per bulan dan riwayatnya seminggu. Antares yang dipakai di kampus pernah dibatasi 10.000 hit per hari. Keduanya habis dalam hitungan jam sampai hari bila satu baris dikirim tiap beberapa detik. Supabase tidak memotong per pesan, tetapi batas gratisnya kapasitas database (500 MB) dan proyek gratis dapat tertidur. Salinan yang dipakai model tetap CSV di kartu.
- Layar OLED atau monitor tambahan tidak dipasang. Angka saat mengisi program dibaca di Serial Monitor laptop.
- **Arsitektur andal untuk eksperimen lama:** ESP32 (+SD +DS3231 + adaptor sendiri). MQTT lokal di laptop bersifat salinan. Raspberry Pi dan dasbor tidak menjadi syarat data Januari 2027.

---

## 10. Strategi Gabungan (Objek yang Dipakai) ⭐

**Keputusan 24 Oktober 2026, dikunci:** objek RUL berbasis IoT = **motor gearbox AC 60 W**, dijalankan di setpoint sekitar **100 rpm**, plus speed controller. Varian 15 W dan 90 W tidak diambil. Vacuum hoist tidak dipakai.

**Dipesan 26 Oktober 2026.** Set CHBNS 60 W, 220 V, 1 fasa, driver, rasio **1:5** menurut struk. Harga barang Rp1.380.000, total tagihan Rp1.211.400. Struk ada di `Beli alat dan sensor/Order receipt.jpeg`. Nameplate dicek 2 November 2026 dan cocok dengan struk: motor `5GU-60W-C`, gearbox `5GU-5K`, arus nameplate 0,5 A, putaran motor 1250 rpm (§14.1). Uji jalan singkat pada hari yang sama lulus. Setpoint uji tetap diusahakan sekitar 100 rpm pada poros keluaran.

Motor dan controller **tidak diganti** oleh perangkat IoT. Node dipasang di luar: getaran dan suhu di rumah gearbox, arus di kabel suplai, ESP32 yang menyimpan dan mengirim data (§14.2).

| Sumber | Peran |
|---|---|
| **Motor gearbox 60 W, setpoint sekitar 100 rpm** | Testbed sensor: getaran, suhu, arus. Torsi cukup untuk degradasi terencana tanpa mudah macet. Label kuat tersedia |
| **Log breakdown anonim** | Contoh struktur label lemah seperti di pabrik (waktu kejadian, bukan sinyal). Tidak dipasangi sensor |
| **FEMTO / C-MAPSS** | Pembanding metode pada data *run-to-failure* publik |

Label lemah **diuji di testbed**, bukan dengan menunggu mesin pabrik rusak: RUL utuh disimpan sebagai kebenaran, lalu disembunyikan sehingga model hanya melihat waktu kejadian rusak (meniru satu baris log CMMS). Keduanya dibandingkan (RMSE dan skor).

Motor 60 W ini adalah mesin berputar di laboratorium, bukan mesin produksi. Di naskah disebut testbed mesin berputar. Log pabrik tetap dianonimkan dan tidak diunggah.

---

## 11. Langkah Selanjutnya (Action Items)

- [ ] Deadline **data** untuk dosen: **awal Januari 2027** (§14.7). Tanggal sidang belum ditentukan.
- [ ] Konfirmasi akses data sensor (vibrasi/arus) & izin + anonimisasi.
- [ ] Bersihkan data breakdown (perbaiki Duration, normalisasi Jam DT).
- [ ] Analisis awal: MTBF, Pareto failure mode, kurva Weibull per mesin.
- [ ] Bangun prototype IoT sesuai **§15**: simulasi Wokwi dulu, lalu web, Android belakangan. Satu API untuk keduanya.
- [x] Pesan set **60 W + driver, varian 1:5** (struk 26 Oktober 2026, total tagihan Rp1.211.400). Nameplate dicek 2 November 2026 dan cocok (§14.1). Uji jalan singkat lulus.
- [x] Susun daftar belanja node: `Beli alat dan sensor/list_tools&komponen.xls` (1 November 2026, total Rp703.172 termasuk cadangan 10%). PZEM varian **10 A** tanpa kabel TTL-USB. Sekring kaca 2 buah, dudukan 1 buah. Lakban isolasi boleh Nitto atau 3M Scotch/Temflex.
- [x] Node lengkap ditandai sudah ada pada 10 November 2026 (18 baris di `list_tools&komponen.xls`, kolom Status). PowerFlex 525/700S tidak dipakai.
- [x] (Opsional) Tambahkan "Current Research" ke situs portfolio. *(sudah: section Research & Publications di portfolio)*

### Penulisan dokumen (lihat §13 untuk detail)
- [x] Review format 2 contoh tesis S2 → `review_format_thesis.md`.
- [x] Tetapkan judul final + analisis kebaruan (§1a).
- [x] Tulis **Bab I PENDAHULUAN** (docx, terverifikasi).
- [x] Tulis **Bab II TINJAUAN PUSTAKA** (docx, terverifikasi).
- [x] Verifikasi link/DOI 7 rujukan Bab I.
- [x] Verifikasi link/DOI rujukan baru Bab II (11 rujukan).
- [x] Susun **DAFTAR PUSTAKA** (gabungan Bab I + II, 18 entri) ke docx.
- [x] Tulis **Bab III METODE** (3.1–3.7 + 2 gambar + Tabel 2 + 4 persamaan).
- [ ] Kerjakan **§14** (perancangan alat + pengumpulan data) sebelum menulis Bab IV.
- [ ] Tulis **Bab IV HASIL DAN PEMBAHASAN** — baru setelah gerbang di §14.6 terpenuhi.
- [ ] Tulis **Bab V SIMPULAN DAN SARAN**.

---

## 12. Dataset & Referensi

- Data internal: `d:\analisa\Zero_failure\Gabungan\Breakdown_2023-2026.xlsx`
- Dataset publik RUL: NASA C-MAPSS, NASA IMS Bearing, FEMTO-PRONOSTIA, Azure Predictive Maintenance, AI4I 2020.
- Teknik: Survival Analysis (Weibull/Cox), XGBoost survival AFT (Chen dan Guestrin 2016; Barnwal et al. 2022), LSTM dan GRU sebagai pembanding (tanpa/dengan *weak label*), CNN hanya pustaka, Anomaly Detection (Isolation Forest/Autoencoder/SPC) untuk Tahap 1, MCSA (Motor Current Signature Analysis).

---

## 13. Status & Progres Penulisan Dokumen Tesis (per 2 Nov 2026)

### Berkas di folder `thesis/`
| Berkas | Isi | Status |
|---|---|---|
| `review_thesis.md` | Perencanaan tesis (dokumen ini) | Hidup/diperbarui |
| `review_format_thesis.md` | Panduan format penulisan dari 2 contoh tesis S2 IPB | ✅ Selesai |
| `build_thesis.py` | Skrip Python (python-docx) pembangun dokumen tesis | Aktif |
| `Thesis_Christopher_M0501252075.docx` / `.pdf` | Naskah resmi yang dibaca dosen. Judul asli dikembalikan. Model: XGBoost AFT + LSTM + GRU (± WL) perlu diselaraskan ke naskah setelah `review_thesis.md` | **review dikunci 20 Nov 2026; naskah belum ikut** |
| `Thesis_Christopher_Roberto.docx` | Naskah generator `build_thesis.py` (Bab I–III + Daftar Pustaka, tanpa sampul) | Diselaraskan dengan naskah resmi |
| `Thesis_Christopher_Roberto.pdf` | Hasil konversi (untuk verifikasi visual) | Byproduct |
| `Proposal Thesis/Proposal_Christopher_M0501252075.docx` | Proposal kolokium jalur RUL (XGBoost ± WL) | Arsip aktif lama; salinan `…_RUL_XGBoost_arsip_20261205.docx` |
| `Proposal Thesis/Proposal_Christopher_M0501252075_Rev01.docx` | **Proposal AD** (payung PdM + deteksi anomali multimodal); Bab I–III + ringkasan; verifikasi 17 hlm ALL_OK | ✅ Draft 5 Des 2026; judul menunggu ratifikasi dosen |
| `Proposal Thesis/presentasi_Proposal_ChristopherRev02_fixed.pptx` | **PPT yang dipresentasikan** (kunci 5 Des 2026) — 29 slide; review detail §1c-bis | ✅ Dipresentasikan |
| `Proposal Thesis/presentasi_Proposal_ChristopherRev02.ppt` / `.pptx` | Draft Rev02 sebelum `_fixed` | Arsip |
| `Proposal Thesis/presentasi_Proposal_ChristopherRev01.ppt` / `.pptx` | Arsip Rev01 (18 slide, sebelum pelengkapan Bab I–II) | Arsip |
| `Proposal Thesis/Timeline_Penelitian_Christopher_Gantt.xlsx` | Gantt penelitian: Data, **Gantt_Bulanan** (untuk PPT), Mingguan_Gate, Jalur_Paralel | ✅ Ada (20 Nov 2026) |
| `Proposal Thesis/Journal Style Powerpoint Template by GEMO EDITS.pptx` | Template jurnal GEMO (versi lama) | **Arsip / referensi** — bukan template utama lagi |
| `contoh tesis S2/Proposal Tesis-Lilik Avitadia P-M0501251031 101126-signed.pdf` | Proposal prodi yang sama, kolokium 22 Oktober 2026, sudah ditandatangani | Acuan bentuk proposal |
| `contoh tesis S2/TEMPLATE TESIS IPB 2026.dotx` | Templat tugas akhir 13 Agustus 2026 | Acuan naskah akhir, bukan bentuk proposal kolokium |
| `contoh tesis S2/` | Contoh tesis dan templat | Referensi |
| `Referensi/` | PDF sumber (Nakajima, Mobley, Jardine, Nectoux, Saxena, Zhou) | Referensi |

### Format dokumen (sesuai IPB, lihat `review_format_thesis.md`)
- Times New Roman 12 pt · A4 · margin **atas 3 / bawah 3 / kiri 4 / kanan 3 cm** · spasi **1,5** · teks rata kiri-kanan (*justify*) dengan indentasi baris pertama 1 cm.
- Nomor halaman **bawah-tengah** (field PAGE).
- Heading bab: `I PENDAHULUAN`, `II TINJAUAN PUSTAKA` (tanpa titik, konsisten).
- Istilah asing **miring** pada penggunaan pertama; sitasi *name-year* dengan `et al.` miring (tanpa koma sebelum tahun).
- Tabel: caption **di atas**, header berulang antar-halaman, baris tidak terbelah.
- Skrip mendukung teks miring via penanda `*...*` di `body()`/`numbered()`; tabel via `add_table()`.

### Bab I — PENDAHULUAN ✅ (hal. 1–5)
- 1.1 Latar Belakang (9 paragraf) · 1.2 Perumusan Masalah (3) · 1.3 Tujuan Penelitian (3) · 1.4 Manfaat Penelitian (2) · 1.5 Ruang Lingkup Penelitian (4).
- Alur: pentingnya keandalan → evolusi strategi perawatan/TPM → RUL → peluang IoT & MCSA → kendala (biaya tinggi; *cold-start*) → peluang log historis sebagai *weak label* → usulan sistem.

### Bab II — TINJAUAN PUSTAKA ✅ (hal. 6–11)
- 2.1 Konsep Perawatan & TPM · 2.2 CBM & PHM · 2.3 Remaining Useful Life · 2.4 Keandalan & Survival Analysis · 2.5 Getaran & MCSA · 2.6 Pembelajaran Mesin untuk RUL · 2.7 *Weakly Supervised Learning* · 2.8 IoT & Edge Computing · 2.9 Penelitian Terkait (**Tabel 1** + narasi celah).
- Alur argumen mengerucut ke novelty: ketergantungan pada data *run-to-failure* berlabel kuat (2.3/2.6) → dasar statistik log kerusakan (2.4) → justifikasi *weak label* (2.7) → celah yang diisi (2.9).

### Bab III — METODE ✅ (hal. 12–17)
- 3.1 Data Penelitian (+**Tabel 2** sumber data; strategi anonimisasi) · 3.2 Tahapan Penelitian (**Gambar 1** diagram alir) · 3.3 Arsitektur Sistem IoT (**Gambar 2** arsitektur berlapis) · 3.4 Pembentukan Weak-Label · 3.5 Ekstraksi Fitur (**Persamaan 1** RMS, **2** kurtosis) · 3.6 Model RUL & Skema Weak-Supervised · 3.7 Rancangan Eksperimen & Evaluasi (**Persamaan 3** RMSE, **4** scoring function; time-based split).
- Diagram dibuat otomatis via matplotlib (helper `make_flow`), persamaan via helper `equation`/`keterangan`, gambar via `figure` (caption di bawah).

### Status referensi
- **Bab I (7 rujukan) — link/DOI terverifikasi:** Nakajima 1988, Mobley 2002 (doi:10.1016/B978-0-7506-7531-4.X5000-3), Jardine et al. 2006 (doi:10.1016/j.ymssp.2005.09.012), Lei et al. 2018 (doi:10.1016/j.ymssp.2017.11.016), Saxena et al. 2008 (doi:10.1109/PHM.2008.4711414 · PDF gratis NASA NTRS), Nectoux et al. 2012 (PDF gratis HAL), Zhou 2018 (doi:10.1093/nsr/nwx106 · PDF gratis Oxford).
  - ⚠️ **Lei et al. 2018:** IPB **tidak berlangganan** di ScienceDirect. Rute legal: *Request full-text* di ResearchGate / email penulis (Yaguo Lei). Untuk Bab I cukup abstrak+highlights; PDF penuh dibutuhkan saat pendalaman.
- **Bab II (11 rujukan baru) — ✅ terverifikasi DOI/link:**
  - Si et al. 2011 — doi:10.1016/j.ejor.2010.11.018 · Weibull 1951 — doi:10.1115/1.4010337 · Kaplan & Meier 1958 — doi:10.1080/01621459.1958.10501452 · Cox 1972 — doi:10.1111/j.2517-6161.1972.tb00899.x · Randall & Antoni 2011 — doi:10.1016/j.ymssp.2010.07.017 · Thomson & Fenger 2001 — doi:10.1109/2943.930988 · Breiman 2001 — doi:10.1023/A:1010933404324 · Hochreiter & Schmidhuber 1997 — doi:10.1162/neco.1997.9.8.1735 · Zheng et al. 2017 — doi:10.1109/ICPHM.2017.7998311 · Babu et al. 2016 — doi:10.1007/978-3-319-32025-0_14 · Banks & Gupta 2014 — MQTT v3.1.1 OASIS Standard.

### DAFTAR PUSTAKA ✅ (hal. 12–13)
- **18 entri** (7 Bab I + 11 Bab II), terurut alfabetis (Babu → Zhou), gaya *name-year* CSE/IPB dengan indentasi menggantung & DOI/URL.
- Blok ini diletakkan paling akhir di `build_thesis.py` → saat Bab III–V ditambah, sisipkan **sebelum** blok DAFTAR PUSTAKA.

### Alur kerja verifikasi (diterapkan)
1. Tulis per halaman → 2. Konversi docx→PDF (Word COM) → 3. Render PNG (PyMuPDF) → 4. Periksa visual → 5. Perbaiki bila perlu → 6. Lanjut. (File PNG sementara dibersihkan setelah cek.)

### Langkah berikutnya
1. **Tahap yang dikerjakan sekarang (arah Tahap 2):** latih XGBoost AFT, LSTM, dan GRU pada FEMTO — masing-masing tanpa *weak label* dan dengan selang yang meniru pola log. Fitur/split/metrik sama. Catat RMSE dan skor. Angka pertama bisa ditunjukkan sebelum node selesai dirakit (§14.7 jalur A). Paralel: fondasi Tahap 1 (data meja + deteksi abnormal) tetap jalan.
2. **Bersamaan, di meja:** nameplate cocok; Sesi 1 (13 Nov 2026) I2C/`0x68`/`0x69`/suhu 28,1 °C; **Sesi 2 (22 Nov 2026) microSD SPI lulus** (`test.csv` di PC). Berikutnya logging RTC + suhu ke CSV, masih tanpa 220 V. Rpm poros ~100 rpm belum diukur. PZEM menyusul saat steker dicabut.
3. **§15** MQTT dan web menyusul setelah ada baris CSV dari sensor sungguhan. JSON serial Wokwi sudah lulus.
4. **Bab IV** setelah gerbang §14.6. Angka kenop tidak masuk naskah.
5. **Proposal:** bagian depan dan peran data sudah diselaraskan pada 15 November 2026 (§13a). Yang masih kosong ialah nama lengkap pembimbing dan tanggal kolokium.

---

## 13a. Contoh proposal yang sudah disahkan (15 November 2026)

Berkas: `contoh tesis S2/Proposal Tesis-Lilik Avitadia P-M0501251031 101126-signed.pdf`. Penulis satu angkatan (NIM M050125), Program Studi Magister Statistika dan Sains Data. Kolokium 22 Oktober 2026. Naskah 34 halaman PDF, isi sampai daftar pustaka di halaman 22. Ini bentuk proposal kolokium, bukan naskah tesis akhir.

Templat `TEMPLATE TESIS IPB 2026.dotx` tetap acuan naskah akhir. Proposal Lilik tidak memuat sorotan, highlights, ringkasan visual, dan graphical summary. Halaman itu baru diisi ketika tesis selesai, karena isinya memuat temuan.

### Bagian yang ada pada proposal yang disahkan

1. Sampul: Institut Pertanian Bogor, judul sekitar tiga baris, garis **PROPOSAL PENELITIAN**, nama, NIM, Sekolah Sains Data, Matematika, dan Informatika, **Program Studi Magister Statistika dan Sains Data**, Bogor, 2026.
2. Pernyataan mengenai tesis, sumber informasi, penggunaan AI, dan pelimpahan hak cipta. Kalimat AI sudah diisi (alat dan kegunaannya disebut), tanggal **Bogor, Oktober 2026**. Gelar ditulis **magister sains**.
3. Hak cipta IPB 2026.
4. Ringkasan utuh: latar, tujuan, data, metode, dan hasil yang diharapkan. Kata kunci bahasa Indonesia, urut abjad, paling banyak lima.
5. Summary bahasa Inggris dengan pola yang sama. Keywords urut abjad.
6. Halaman dalam: **Proposal Tesis** sebagai syarat gelar **Magister Sains** pada Program Studi Statistika dan Sains Data.
7. Lembar persetujuan: judul proposal, nama, NIM, dua pembimbing beserta tanda tangan, Ketua Program Studi **Dr. Agus Mohamad Soleh, S.Si., M.T.** (NIP 197503151999031004), dan a.n. Dekan, Wakil Dekan Bidang Akademik, Kemahasiswaan, dan Alumni **Prof. Dr. Anang Kurnia, S.Si., M.Si.** (NIP 197308241997021001). Ada **Tanggal Kolokium**. Tanggal pengesahan masih kosong pada salinan ini. Tidak ada daftar tim penguji ujian tesis.
8. Prakata terisi, bertanggal Bogor, Oktober 2026.
9. Daftar isi, daftar tabel, dan daftar gambar. Nomor halaman bagian depan romawi kecil.
10. Bab I–III lalu daftar pustaka. Tidak ada Bab IV, Bab V, lampiran, atau riwayat hidup.

Bab I pada contoh berhenti di 1.4 Manfaat. Bab III berjudul **Metodologi Penelitian**, dengan 3.1 Data dan 3.2 Prosedur Analisis Data. Sitasi nama-tahun, `et al.` tanpa koma sebelum tahun, DOI di ujung entri.

### Penyesuaian proposal Christopher (15 November 2026)

Berkas `Proposal Thesis/Proposal_Christopher_M0501252075.docx` sudah mengikuti bentuk proposal yang disahkan. Sorotan, highlights, ringkasan visual, graphical summary, Bab IV, Bab V, lampiran, dan riwayat hidup dikeluarkan. Ringkasan, summary, kata kunci, pernyataan AI, prakata, dan halaman dalam sudah terisi. Tanggal penulisan ialah Bogor, November 2026. Gelar pada pernyataan ialah magister sains. Sampul memakai Program Studi Magister Statistika dan Sains Data. Bab III berjudul Metodologi Penelitian. Subbab 1.5 Ruang Lingkup tetap, karena memuat batas pemodelan dari pembimbing. Judul panjang tetap, dengan WEAK-LABEL dan REMAINING USEFUL LIFE utuh pada barisnya.

Lembar persetujuan memakai Ketua Program Studi Dr. Agus Mohamad Soleh, S.Si., M.T. dan Wakil Dekan Prof. Dr. Anang Kurnia, S.Si., M.Si., beserta NIP pada contoh prodi. Tidak ada tim penguji. Dua baris tanda tangan pembimbing masih “Nama lengkap dan gelar”, karena nama lengkap dan gelar pembimbing belum tercatat di berkas. Tanggal kolokium dan tanggal pengesahan masih kosong.

Peran data di Bab I dan Subbab 3.1 diselaraskan dengan kunci yang sudah dipakai. Data latih dan uji ialah FEMTO-PRONOSTIA, dengan C-MAPSS untuk metrik yang sama. Meja uji motor gearbox 60 W memasok fitur. Catatan kerusakan pabrik hanya contoh bentuk selang waktu, tidak digabung ke berkas sensor, dan sensor tidak dipasang pada mesin pabrik. Persamaan (1) sampai (4) tetap ada.

---

## 14. Rencana Perancangan Alat & Pengumpulan Data (pra-Bab IV)

> Objek alat: **motor gearbox AC 60 W**, setpoint uji sekitar **100 rpm**. Bab IV tetap menunggu hasil nyata (uji node + minimal satu jejak degradasi, atau hasil dataset publik). Angka tidak diisi perkiraan. Vacuum hoist dan pemasangan di pabrik pada Desember 2026 **bukan** jalur ini.

### 14.1 Pilihan daya: 15 W vs 60 W vs 90 W

Foto di `thesis/Beli alat dan sensor/`. Listing 60 W dan 90 W adalah **satu halaman varian** (harga contoh Rp1.620.000 untuk 60 W / 100 rpm). Tombol 90 W ada di halaman yang sama. Controller di foto adalah **kenop analog**. Ada opsi **Tambah Digital**.

| Opsi | Untuk uji ini | Putusan |
|---|---|---|
| **15 W** | Torsi kecil. Massa tak-seimbang atau beban mudah membuat motor macet, bukan degradasi yang terukur. Arus di bawah ~0,3 A, perubahan di PZEM-004T sulit dibaca. Listing-nya juga tidak mengunci RPM | Tidak diambil |
| **60 W, setpoint sekitar 100 rpm** | Torsi poros kira-kira 5–6 N·m pada 100 rpm, cukup untuk massa uji atau beban ringan sambil setpoint tetap. Arus nameplate 0,5 A, masih aman untuk PZEM varian 10 A. Sekitar 100 rpm (1,7 Hz) nyaman untuk MPU6050 | **Sudah datang, nameplate cocok, uji jalan singkat lulus.** Rpm keluaran maksimum sekitar 250 rpm |
| **90 W** | Torsi dan arus lebih besar, tetapi RMS, kurtosis, dan suhu tidak menjadi lebih informatif. Listrik untuk uji jalan berhari-hari lebih boros, panas dan risiko mekanis lebih tinggi | Tidak diambil |

**Struk (26 Oktober 2026)**

Berkas: `Order receipt.jpeg`. Foto iklan: `Gear motor buat tesis (1).jpeg` sampai `(3).jpeg`. Penjual: CV Lautan Sukses Makmur. Nomor pesanan `586804294069552948`. Perkiraan tiba 27–28 Oktober 2026.

Baris barang di struk: **Speed Control Motor Gearbox 60W 220V 1 Phase + Driver CHBNS - 1:5**, 1 unit, berat 5 kg. Rasio yang dibayar adalah **1:5**, bukan 1:10, 1:40, atau 1:60 yang hanya tertulis di deskripsi iklan.

| Di struk | Angka |
|---|---|
| Harga barang | Rp1.380.000 |
| Diskon penjual | Rp60.000 |
| Voucher platform | Rp79.800 |
| Ongkir setelah voucher | Rp0 (ongkir Rp39.500, voucher ongkir Rp39.500) |
| Asuransi | Rp8.200 |
| Biaya aplikasi dan layanan | Rp2.000 |
| **Total tagihan** | **Rp1.211.400** |
| Pembayaran | BCA Virtual Account |

| Yang dipakai untuk uji | Arti |
|---|---|
| 60 W, 220 V, 1 fasa, driver ikut | Sesuai keputusan daya. Arus tetap lewat PZEM-004T. Node IoT di luar driver |
| Rasio nameplate **1:5** (`5GU-5K`) | Putaran motor di nameplate **1250 rpm**. Keluaran maksimum kira-kira 1250/5 = **250 rpm** |
| Poros (dari iklan, belum diukur ulang) | Cukup untuk penjepit massa. MPU6050 di rumah gearbox |

**Nameplate, dicek 2 November 2026**

Foto: `Beli alat dan sensor/nameplate/nameplate motor.jpeg`, `nameplate dan wiring.jpeg`, dan `nameplate speed control.jpeg`. Uji jalan singkat pada hari yang sama lulus: set berputar lewat speed controller bawaan. Rpm keluaran pada posisi kenop belum diukur dengan takometer.

| Yang terbaca | Angka |
|---|---|
| Merek | CHBNS, Chbns Precision Machine Co., Ltd |
| Model motor | `5GU-60W-C` |
| Model gearbox | `5GU-5K` (rasio 1:5, sama dengan struk) |
| Tanggal pada pelat | 2026.03 |
| Daya | 60 W |
| Tegangan | 220 V, 1 fasa |
| Frekuensi | 50 Hz |
| Kutub | 4 |
| Putaran motor | 1250 rpm (sebelum gigi) |
| Arus nameplate | 0,5 A |
| Kelas isolasi | B |
| Keluaran maksimum | kira-kira 250 rpm |

`5GU` pada pelat motor adalah keluarga rumah 60 W. Rasionya ada di pelat gearbox, `5GU-5K`, bukan `5GU-300K`.

Speed controller adalah kotak terpisah, bertuliskan 60 W, disegel (segel putus membatalkan garansi). Terminal yang terbaca: COM (titik bersama), CW (putar maju), CCW (putar balik), AC (N), AC (L), dan FG. Kabel warna-warni masuk ke soket putih pada motor. Controller tidak dibuka. Node sensor tetap di luar kotak ini.

Setpoint uji tetap dikunci di sekitar **100 rpm** pada poros keluaran, yaitu sekitar 40% dari 250 rpm. Pada keluaran 250 rpm, gaya massa tak-seimbang yang sama menjadi kira-kira enam kali lebih besar, jadi langkah degradasi meloncat. Posisi kenop ditandai, dan rpm diukur setiap sesi. Bila 100 rpm tidak stabil atau motor cepat panas, naikkan ke setpoint stabil terdekat dan isi angka itu di `setpoint_rpm`. Arus nameplate 0,5 A masih di dalam jangkauan PZEM varian 10 A.

### 14.2 Perancangan node pada motor 60 W

**Bisa digabungkan.** Controller bawaan tetap mengatur kecepatan. Node IoT tidak masuk ke dalam controller dan tidak memakai keluaran analog drive.

| Yang tetap | Yang ditambahkan |
|---|---|
| Motor gearbox 60 W, 100 rpm | MPU6050 di rumah gearbox (getaran) |
| Speed controller (kenop atau digital) | DS18B20 di rumah motor/gearbox (suhu) |
| Suplai AC 220 V | PZEM-004T varian **10 A** di kabel suplai (tegangan, arus, daya). Tanpa kabel TTL-USB |
| | ESP32 + RTC DS3231 + MicroSD + MQTT lokal |

Arus nameplate motor 0,5 A. ADS1115, Modbus drive, dan CT industri tidak dipakai. Controller ini bukan PowerFlex dan bukan sumber sinyal 4–20 mA. PZEM dipasang pada kabel AC (L) menuju controller, saat steker dicabut.

| Blok | Komponen | Fungsi |
|---|---|---|
| Objek uji | Motor gearbox AC 60 W, 100 rpm | Mesin berputar yang dijalankan sampai ambang rusak |
| Pengolah | ESP32 + adaptor sendiri | Baca sensor, hitung fitur, simpan, kirim |
| Getaran | MPU6050, baut/lem di **rumah gearbox** | RMS dan kurtosis 3 sumbu. Bukan di kotak controller |
| Suhu | DS18B20 di rumah motor atau gearbox | Bukan di dalam lilitan |
| Arus/daya | **PZEM-004T varian 10 A** di jalur suplai 220 V | Tegangan, arus, daya, UART langsung ke ESP32. Varian 100 A CT dan kabel TTL-USB tidak dipakai |
| Waktu | RTC DS3231 + baterai koin | Stempel waktu saat Wi-Fi putus |
| Simpan | MicroSD | CSV fitur + burst pendek |
| Kirim | Wi-Fi → MQTT broker lokal | Store-and-forward. Data rig ini tidak wajib ke cloud |

**Listrik:** 220 V hanya pada jalur motor dan PZEM. ESP32, MPU6050, dan DS18B20 tetap di tegangan rendah. PZEM dipasang saat steker dicabut. Controller tidak dibuka dalam keadaan bertegangan. Satu dudukan sekring inline 5×20 mm pada jalur suplai, isi sekring kaca T2A; sekring kedua disimpan sebagai cadangan. Sambungan ditutup lakban isolasi PVC (Nitto atau 3M Scotch/Temflex).

**Barang node (ditandai 10 November 2026):** kedelapan belas baris di `Beli alat dan sensor/list_tools&komponen.xls` berstatus sudah ada. Isinya ESP32 DevKit V1, MPU6050, probe DS18B20, PZEM-004T varian 10 A, modul dan kartu microSD, DS3231, baterai CR2032, adaptor 5 V, kabel USB micro, sekring kaca 2 A (2 buah) beserta satu dudukan, resistor 4,7 kilo-ohm, kabel jumper, pin header, breadboard, double tape, dan lakban isolasi. Modul sensor sudah terkalibrasi pabrik. Layar tidak masuk daftar. MPU6050 dan DS3231 sama-sama bawaan alamat I2C 0x68; pin AD0 pada MPU6050 diikat ke 3,3 V supaya alamatnya menjadi 0x69.

**Sesi 1, meja tegangan rendah, 13 November 2026 — lulus.** Steker 220 V dicabut. Yang terpasang di breadboard: ESP32 DOIT DevKit V1 (CP2102, COM8, 115200 baud), MPU6050, DS3231, dan DS18B20. Sketsa yang diunggah adalah `rig/firmware/src/scan.cpp` pada lingkungan `esp32-scan`. I2C memakai SDA GPIO21 dan SCL GPIO22. Alamat yang terbaca: `0x57` (EEPROM pada papan jam), `0x5F` (tambahan pada papan jam, dibiarkan), `0x68` (DS3231), dan `0x69` (MPU6050, AD0 ke 3,3 V). DS18B20: data pada GPIO4, resistor 4,7 kΩ ke 3,3 V, merah ke 3,3 V, hitam ke GND. Suhu terbaca 28,1 °C. Pembacaan −127 °C terjadi sebelum resistor penarik terpasang dan sebelum kabel data ada di GPIO4. Kartu microSD, PZEM, sekring jalur 220 V, dan pengukuran rpm poros belum masuk sesi ini.

**Sesi 2, microSD SPI, 22 November 2026 — lulus (mount + tulis).** Steker 220 V tetap dicabut. Kartu SanDisk Ultra 16 GB diformat FAT32 di PC, lalu dipasang ke modul microSD. Wiring SPI ke ESP32 DevKit V1: **CS=GPIO5, SCK=GPIO18, MISO=GPIO19, MOSI=GPIO23, VCC=VIN/5V, GND=GND** (I2C 21/22 dan DS18B20 GPIO4 tidak diganggu). Firmware: `rig/firmware/src/sd_test.cpp`, env PlatformIO **`esp32-sd`**, upload COM8 115200. Serial: `SD OK`, tipe SDHC, `Tulis /test.csv OK`. File di PC: `test.csv` berisi `2026-11-22T00:00:00Z,RIG01,sd_ok` — **timestamp hardcode uji**, belum dari DS3231. Belum: logging RTC+suhu berkala, getaran ke SD, PZEM, rpm poros, uji 24 jam.

**Firmware, urutan bangun**
1. ~~Mount/tulis microSD~~ (**Sesi 2, 22 Nov 2026**). Berikutnya: jam RTC benar di CSV; file aman bila daya putus.
2. Getaran dan suhu menulis ke SD saat motor **mati**, lalu saat motor hidup pada satu setpoint digital.
3. PZEM: arus dan daya naik saat setpoint dinaikkan.
4. Fitur per jendela: RMS, kurtosis, suhu, arus, daya.
5. MQTT lokal; gagal kirim tidak menghapus baris di SD.
6. Uji 24 jam jalan kontinu pada setpoint tetap.

**Simpan:** fitur rutin; burst mentah ~2 detik hanya berkala atau saat RMS/kurtosis melewati ambang sehat. MPU6050 untuk tren, bukan analisis selubung bantalan frekuensi tinggi.

**Uji sebelum degradasi dimulai**

| Uji | Lulus jika |
|---|---|
| Setpoint | Angka di controller digital sama setiap kali uji diulang |
| Stempel waktu | Selisih RTC vs referensi < 2 detik setelah 24 jam |
| Getaran | RMS naik bila poros diberi massa kecil, kanal tidak tertukar |
| Suhu | Mendekati termometer di rumah gearbox (selisih orde 1 °C) |
| Arus/daya | PZEM naik saat setpoint atau beban naik; orde di bawah 1 A |
| Offline | Wi-Fi dicabut 1 jam → CSV lengkap → terkirim setelah nyambung |
| Daya node | Padam mendadak tidak merusak file terakhir |

**Protokol degradasi (wajib, karena motor baru tidak rusak sendiri sebelum sidang)**
1. Beberapa jam **sehat** pada setpoint tetap → ini baseline RMS, kurtosis, suhu, daya.
2. Degradasi dipercepat dan **dijadwalkan**, misalnya massa tak-seimbang ditambah bertahap, atau kaki mount dikendurkan bertahap. Catat waktu setiap langkah.
3. **Akhir umur** didefinisikan di muka, misalnya RMS resultan > 3× median baseline selama 10 jendela berturut-turut, atau motor tidak lagi menahan setpoint. Jangan menunggu gearbox hancur.
4. Label kuat: \(RUL = t_{akhir} - t\). Label lemah: hanya waktu akhir (seperti satu baris log), RUL kontinu disembunyikan dari model pembanding.
5. Minimal satu lintasan lengkap sebelum klaim di Bab IV. Ulangan kedua memperkuat, bukan syarat mulai menulis 4.1.

Foto rakitan, skema, dan tabel uji menjadi Subbab 4.1. BOM dan cuplikan firmware masuk lampiran.

### 14.3 Data yang dikumpulkan

Tiga sumber, satu kunci penggabung: `machine_id` + stempel waktu. Identitas pabrik tidak masuk file analisis.

**1) Log kerusakan historis — sekarang**
- Sumber: `Breakdown_2023-2026.xlsx` (3.586 baris).
- Bersihkan dulu: durasi negatif (lintas tengah malam), `Jam DT` campuran datetime/time, putuskan nasib BB2 (hanya 12 baris).
- Kolom analisis: `machine_id`, `start_ts`, `end_ts`, `duration_h`, `loss_type` (DT/MS), `failure_mode`.
- Anonimkan sebelum disalin ke folder tesis: kode mesin generik, geser tanggal tetap, skala durasi bila perlu, hapus teks bebas.
- Weak-label pada waktu sensor \(t\): selisih ke kerusakan berikutnya pada mesin yang sama. Jika belum ada kerusakan sampai akhir data, tandai tersensor.

**2) Dataset publik — sekarang, untuk menguji metode**
- Utama: **FEMTO-PRONOSTIA** (getaran *run-to-failure*, paling dekat dengan alat).
- Pembanding metrik: **NASA C-MAPSS** (RMSE dan fungsi skor Persamaan 3–4).
- Simpan di folder tesis terpisah dari data pabrik. Jangan dicampur dalam satu berkas.

**3) Testbed motor gearbox 60 W — barang sudah ada; sesi tegangan rendah lulus 13 November 2026**
- Sensor hanya di motor ini. Vacuum hoist dan mesin pabrik tidak dipasangi.
- Catat di jurnal uji: setpoint, waktu mulai sehat, waktu setiap penambahan degradasi, waktu ambang rusak tercapai. Jam jurnal = jam RTC.
- Satu `machine_id` tetap, misalnya `RIG01`. Jangan dicampur dengan kode mesin di file log pabrik.

**Isi satu baris fitur (CSV)**

`timestamp, machine_id, setpoint_rpm, rms_x, rms_y, rms_z, kurt_x, kurt_y, kurt_z, temp_c, voltage_v, current_a, power_w, burst_file, sent`

Nama kolom ini sama dengan kontrak MQTT di `thesis/rig/KONTRAK.md`. `burst_file` dan `sent` hanya ada di CSV.

Burst mentah (bila ada) berkas terpisah: `ts_ms, ax, ay, az`.

**Kerapatan yang dipakai saat desain firmware**

| Sinyal | Kerapatan | Disimpan |
|---|---|---|
| Getaran | Jendela ~2 detik, orde 500 Hz–1 kHz, setiap 5–10 menit | RMS + kurtosis; mentah hanya burst |
| Suhu | 1 Hz, diagregasi per jendela getaran | Nilai jendela |
| Arus dan daya | PZEM-004T, dibaca tiap jendela getaran | Tegangan, arus, daya |
| Status kirim | Tiap baris | Bendera `sent` agar backlog tidak dobel |

Angka kerapatan ini boleh disetel setelah uji meja, lalu dikunci sebelum pemasangan. Bab III memakai definisi fitur yang sama (Persamaan 1–2).

**Volume minimum sebelum klaim di Bab IV**

| Klaim | Syarat data |
|---|---|
| Alat berfungsi | Lulus uji meja §14.2 |
| Weak-label dari log | Log bersih, tanpa durasi negatif, mesin tersambung ke kode anonim |
| Metode RUL | Satu dataset publik lengkap, baseline vs model, RMSE dan skor |
| Testbed 60 W | Minimal satu lintasan: baseline sehat → degradasi terjadwal → ambang rusak, dengan label kuat dan salinan label lemah |

### 14.4 Urutan kerja

Urutan di bawah berjalan bersamaan. Pemodelan FEMTO tidak menunggu solderan selesai.

1. **Set 60 W sudah datang dan nameplate cocok** (§14.1): 60 W, 220 V, 0,5 A, gearbox `5GU-5K`. Uji jalan singkat 2 November 2026 lulus. Setpoint sekitar 100 rpm belum diukur dengan takometer.
2. **Komponen node sudah ada** (10 November 2026). Sesi 1 lulus 13 November 2026: I2C `0x68`/`0x69`, DS18B20 28,1 °C. **Sesi 2 lulus 22 November 2026:** microSD SPI + `test.csv` di PC (§14.2). Berikutnya logging DS3231 + suhu ke CSV (tegangan rendah yang sama).
3. **Firmware rekam** sampai uji 24 jam dan cek massa-kecil lulus, motor masih dalam kondisi sehat. PZEM dipasang saat steker dicabut.
4. **Jalankan satu lintasan degradasi** sesuai protokol §14.2. Simpan label kuat dan label lemah.
5. **Bersihkan log pabrik** (anonim) sebagai contoh struktur label, terpisah dari file `RIG01`.
6. **FEMTO dan C-MAPSS sudah diunduh** pada 15 November 2026 ke `data/public` (sekitar 6,3 GB). Berikutnya latih XGBoost AFT, LSTM, dan GRU — masing-masing tanpa dan dengan *weak label* — pada FEMTO; catat RMSE dan skor.
7. **Tulis Bab IV** setelah gerbang §14.6. Jangan menunggu mesin pabrik.

### 14.5 Bentuk Bab IV nanti

1. **4.1** Hasil perancangan dan uji fungsi alat (foto, skema, tabel lulus uji).
2. **4.2** Praproses log dan pembentukan weak-label.
3. **4.3** Validasi pada dataset publik (XGBoost AFT, LSTM, GRU × tanpa/dengan *weak label*; RMSE dan skor).
4. **4.4** Lintasan testbed 60 W (sehat, degradasi terjadwal, ambang rusak); bila perlu, hasil Tahap 1 (deteksi abnormal) dilaporkan di sini atau subbab terpisah.
5. **4.5** Perbandingan label kuat vs label lemah pada ketiga arsitektur (lintasan + dataset publik).
6. **4.6** Pembahasan: apa yang terbukti di testbed, batas MPU6050, dan bahwa log pabrik hanya ilustrasi struktur label — bukan klaim sensor di mesin produksi.

Subbab 4.4 boleh menyusul bila lintasan belum selesai. Subbab 4.1 bisa ditulis begitu uji 24 jam lulus.

### 14.6 Gerbang sebelum Bab IV ditulis

- [x] Objek IoT dikunci: motor gearbox AC **60 W, 100 rpm**. Varian 15 W, 90 W, vacuum hoist, dan PowerFlex tidak dipakai.
- [x] Set **60 W, varian 1:5** sudah dibayar (struk 26 Oktober 2026, Rp1.211.400). Nameplate dicek 2 November 2026: motor `5GU-60W-C`, gearbox `5GU-5K`, 1250 rpm, 0,5 A. Uji jalan singkat lulus. Rpm keluaran pada kenop belum diukur.
- [x] Delapan belas komponen node ditandai sudah ada (10 November 2026).
- [x] Sesi 1 meja tegangan rendah lulus (13 November 2026): ESP32, MPU6050 di `0x69`, DS3231 di `0x68`, DS18B20 28,1 °C. Steker 220 V tercabut.
- [x] Sesi 2 microSD lulus (22 November 2026): SPI CS=5/SCK=18/MISO=19/MOSI=23; `sd_test.cpp` / env `esp32-sd`; `test.csv` terverifikasi di PC. Timestamp masih hardcode.
- [ ] Node lulus uji §14.2 lengkap (logging RTC+suhu+getaran, 24 jam, PZEM, massa kecil, offline). Jalur 220 V / PZEM belum dipasang.
- [ ] Satu lintasan degradasi selesai, dengan waktu ambang rusak tercatat.
- [x] Skema CSV §14.3 dikunci (nama kolom sama dengan `thesis/rig/KONTRAK.md`).
- [ ] Log pabrik, file `RIG01`, dan dataset publik tidak dicampur.
- [ ] Minimal satu hasil kuantitatif (lintasan rig **atau** dataset publik): RMSE dan skor, bukan angka perkiraan. Target tunjuk ke dosen: **awal Januari 2027** (§14.7).

### 14.7 Tenggat data: awal Januari 2027

Dosen meminta data sudah ada pada awal Januari 2027. Yang dihitung adalah pengukuran sungguhan. Keluaran kenop Wokwi tidak masuk.

Dua jalur dikerjakan bersamaan. Pada 10 November 2026 tersisa sekitar tujuh minggu.

| Jalur | Hasil yang dibawa | Kapan |
|---|---|---|
| **A. Dataset publik** | RMSE dan skor (Persamaan 3–4) pada FEMTO-PRONOSTIA, dengan C-MAPSS sebagai pembanding metrik | Mulai sekarang, bersamaan dengan perakitan |
| **B. Testbed 60 W** | CSV satu lintasan `RIG01`: sehat → degradasi terjadwal → ambang rusak, plus label kuat dan label lemah | Nameplate cocok (2 November). Komponen ada (10 November). Sesi tegangan rendah lulus (13 November). Berikutnya kartu SD, lalu 220 V |

**Sekarang (15 November)**
- Nameplate sudah dicatat (§14.1) dan uji jalan singkat lulus pada 2 November 2026.
- Delapan belas komponen node sudah ada sejak 10 November 2026.
- Sesi 1 di breadboard lulus pada 13 November 2026: `0x68`, `0x69`, dan suhu 28,1 °C. Steker 220 V tetap tercabut.
- Berikutnya di meja: modul microSD pada rangkaian tegangan rendah yang sama, lalu ukur rpm poros keluaran pada posisi kenop yang ditandai, target sekitar 100 rpm.
- PZEM varian 10 A dipasang pada kabel suplai saat steker dicabut. Arus nameplate 0,5 A masuk jangkauan modul itu.
- FEMTO dan C-MAPSS sudah berada di `data/public`. Skrip XGBoost AFT / LSTM / GRU (± *weak label*) belum dijalankan.

**Sisa November.** Firmware sampai CSV di kartu SD berisi RMS, kurtosis, suhu, arus, dan waktu. Luluskan uji 24 jam dan uji massa kecil selagi motor masih sehat. Laptop tidak perlu menyala selama uji 24 jam.

**Desember.** Satu lintasan. Beberapa jam sehat, massa tak-seimbang ditambah bertahap, berhenti saat RMS resultan melewati 3 kali median baseline selama 10 jendela. Simpan `t_akhir`.

**Awal Januari.** Tunjukkan CSV lintasan itu dan angka dataset publik. Log pabrik yang sudah dianonimkan hanya contoh struktur label, terpisah dari `RIG01`.

Web dan Android menyusul setelah CSV ada. Keduanya tidak menggantikan data di atas.

---

## 15. Simulasi, Web, dan Android (dari pola EcoReward)

> Dipelajari 25 Oktober 2026 dari presentasi PMC (`FIX - PMC - Sigma Data Automation - EcoReward.pdf`) dan kode `D:\training\Android studio\Ecoreward`. Simulasi perangkat lunak dimulai **sebelum** motor datang. Angka Bab IV tetap dari uji nyata, bukan dari potensiometer.
>
> **Bukan tahap yang dikerjakan sekarang.** JSON serial Wokwi sudah lulus. MQTT, web, dan Android menunggu CSV sungguhan. Kekhawatiran kuota pesan (Blynk dan Antares) dijawab oleh kartu SD, bukan oleh dasbor.

### 15.1 Apa yang dipakai dari EcoReward

Selain pola perangkat lunak di bawah, **struktur dan visual slide PMC/EcoReward** dipakai untuk presentasi kolokium (**rencana B**, §1c). GEMO diarsipkan. Isi WBS/cost/stakeholder EcoReward tidak disalin.

EcoReward memisahkan tiga lapis, dan aplikasi tidak berbicara langsung ke ESP32.

```
ESP32 → MQTT (JSON berkunci) → Node-RED → Supabase → Android
```

| Yang ditiru | Di EcoReward | Untuk tesis |
|---|---|---|
| Simulasi dulu | Wokwi + flag `WOKWI_SIMULATION`. Dua potensiometer (GPIO 34 dan 35) menggantikan HX711 dan HC-SR04 | Empat potensiometer menggantikan RMS, suhu, arus, dan setpoint |
| Kontrak data | `schema_version`, `bin_id`, angka, `status`, `timestamp`. Dikunci di `PHASE1.md` sebelum UI | Payload `RIG01` dikunci di `thesis/rig/KONTRAK.md` |
| Firmware | PlatformIO, board `esp32doit-devkit-v1`, PubSubClient, JSON tiap ~2 detik (`EcoReward_ESP/src/main.cpp`) | Proyek baru, bukan di dalam repo EcoReward |
| Aplikasi | Android React Native membaca **database**, bukan MQTT. Layar: Home, Map, Scan, Riwayat, Profil | Web dulu, Android kemudian, keduanya membaca API yang sama |
| Jembatan | Node-RED menulis ke Supabase (`integration/BRIDGE.md`) | Skrip Python menulis SQLite/CSV dan menyajikan API |

### 15.2 Yang tidak disalin

- Slide PMC menyebut Firebase. Kode yang jalan memakai **Supabase + HiveMQ + Node-RED**. Tesis mengikuti kode, bukan slide.
- Poin, peta, klasifikasi sampah, dan optimasi rute truk tidak masuk.
- `reconnect()` di firmware EcoReward **memblokir** loop selama MQTT putus, dan tidak ada MicroSD. Untuk simulasi itu cukup. Pada motor sungguhan, simpan-lalu-kirim (§9) tetap wajib.
- Broker cloud publik tidak dipakai untuk log pabrik. Data `RIG01` boleh lewat MQTT **lokal**. Log breakdown tetap file terpisah dan dianonimkan.

### 15.3 Payload yang dikunci

```json
{
  "schema_version": 1,
  "machine_id": "RIG01",
  "setpoint_rpm": 100,
  "rms_x": 0.12, "rms_y": 0.11, "rms_z": 0.18,
  "kurt_x": 3.1, "kurt_y": 3.0, "kurt_z": 3.4,
  "temp_c": 42.5,
  "voltage_v": 220.0, "current_a": 0.55, "power_w": 60.0,
  "timestamp": "2026-10-25T12:00:00Z"
}
```

`setpoint_rpm` 100 atau 173 sama-sama muat di field ini. Ganti motor tidak mengganti kontrak. Simulasi mengisi angka dari potensiometer. Perangkat sungguhan mengisi angka dari MPU6050, DS18B20, dan PZEM-004T.

Kontrak tertulis: `thesis/rig/KONTRAK.md` dan `thesis/rig/payload.example.json`. Topic MQTT lokal: `rig/RIG01/data`. Kurtosis di simulasi tetap `3.0` (kenop tidak menirukannya). `voltage_v` simulasi tetap `220`. `power_w` simulasi = arus × tegangan. Angka 60 W di contoh hanya ilustrasi nameplate; 0,55 A × 220 V = 121 VA.

### 15.4 Urutan kerja

1. **Kontrak.** ✅ `thesis/rig/KONTRAK.md` + `payload.example.json`. Jangan mulai UI sebelum field ini tetap.
2. **Wokwi.** ✅ `thesis/rig/firmware`. JSON serial dicek 26 Oktober 2026 dan sesuai kontrak. MQTT lokal adalah langkah berikutnya.
3. **Bridge Python.** Pelanggan MQTT lokal menulis SQLite dan CSV, plus API kecil (FastAPI) untuk pembacaan terakhir dan deret waktu. CSV inilah yang nanti dianalisis.
4. **Web.** Satu halaman Next.js: angka terakhir, grafik RMS/suhu/arus, dan tanda jika RMS melewati ambang. Sumber datanya hanya API langkah 3.
5. **Android.** Setelah web stabil. React Native seperti EcoReward, tiga layar: langsung, riwayat, peringatan. Tidak ada MQTT di dalam aplikasi.
6. **Perangkat sungguhan.** Saat motor dan sensor datang, matikan flag simulasi. Payload dan kedua aplikasi tidak ditulis ulang.

Web didahulukan karena cepat jadi bukti di Bab IV (tangkapan layar uji). Android memakai API yang sudah terbukti, sehingga tidak ada dua backend. Node-RED boleh dipakai sebagai dasbor sementara di meja, tetapi aplikasi yang ditulis di naskah adalah web Next.js dan Android yang membaca API Python.

### 15.5 Cek serial Wokwi (26 Oktober 2026)

Simulasi dijalankan dari `thesis/rig/firmware/diagram.json`. Baris pertama adalah catatan kenop (`# RIG01 sim ...`). Sesudah itu setiap pesan adalah satu objek JSON, selang 2 detik.

Contoh saat kenop RMS berhenti di tengah, tiga kenop lain di ujung bawah:

```json
{"schema_version":1,"machine_id":"RIG01","setpoint_rpm":50,"rms_x":0.38,"rms_y":0.35,"rms_z":0.57,"kurt_x":3.0,"kurt_y":3.0,"kurt_z":3.0,"temp_c":25.0,"voltage_v":220.0,"current_a":0.00,"power_w":0.00,"timestamp":"2026-10-25T12:01:18Z"}
```

| Cek | Hasil |
|---|---|
| Field dan nama | Lengkap, sama dengan `KONTRAK.md`. Tidak ada field tambahan |
| Jam | Mulai `2026-10-25T12:00:00Z`, naik tepat 2 detik (`12:00:00` … `12:01:20`) |
| Kenop RMS | Bergerak: `rms_x` 0,05 → 0,25 → 0,86 → 0,38. `rms_y` ≈ 0,92× dan `rms_z` ≈ 1,50× (selisih 0,01 karena pembulatan dua desimal) |
| Kurtosis dan tegangan | Tetap 3,0 dan 220,0 |
| Suhu, arus, setpoint | Tetap di batas bawah: 25,0 °C, 0,00 A, daya 0,00 W, 50 rpm. Posisi itu benar; ketiga kenop ini belum digeser pada log ini |

Angka di atas adalah keluaran kenop, bukan pengukuran motor. Bab IV tidak memakai baris ini.
