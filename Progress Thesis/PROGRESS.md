# Progress Thesis — Christopher Roberto Panjaitan

> Folder ini untuk **dokumentasi progress operasional** (alat, firmware, PPT, checklist).  
> Keputusan ilmiah & desain terkunci tetap di `review_thesis.md`.  
> Terakhir diperbarui: **13 Desember 2026** (PZEM AC V/I/P lulus)  
> Remote: https://github.com/tipir007/Low-Cost-IOT-Based-Predictive-Maintenance-System

---

## Ringkas status sekarang

| Jalur | Status | Catatan |
|--------|--------|---------|
| PPT kolokium (RUL) | ✅ **Sudah dipresentasikan** | `presentasi_Proposal_ChristopherRev02_fixed.pptx` (arsip) |
| Arah ilmiah | ⏳ **Pivot AD** | Judul sementara §2.7 — menunggu ratifikasi dosen |
| Proposal AD Rev01 | ✅ Judul ≤15 kata + verifikasi | `Proposal_Christopher_M0501252075_Rev01.docx` (judul tanpa “Multimodal”; logo; OMML; Bab III timeline+alat) |
| Meja Sesi 1 (I2C + suhu) | ✅ Lulus 13 Nov 2026 | `0x68` DS3231, `0x69` MPU, suhu 28,1 °C |
| Meja Sesi 2 (microSD) | ✅ Lulus 22 Nov 2026 | Mount + tulis `test.csv` (terverifikasi di PC) |
| Logging RTC + suhu → CSV | ✅ Lulus 22 Nov 2026 | `/RIG01_temp.csv` terverifikasi di PC |
| Getaran MPU → CSV | ✅ Lulus (ulang 3 Des 2026) | Perbaiki SDA→21; `esp32-log-vib` OK |
| PZEM-004T (V/I/P AC) | ✅ **Lulus 12–13 Des 2026** | Serial `V≈234`, `I≈0,43 A`, `P≈32–39 W` (motor RUN); env `esp32-log-pzem` → `/RIG01_log.csv` |
| Rpm poros / uji 24 jam | ⏳ Belum | Berikutnya setelah CSV sehat diam+RUN tersimpan |
| FEMTO 6 lengan (angka) | ⏳ Paralel | Gate data dosen: awal Jan 2027 |

---

## Log progress

### 12–13 Desember 2026 — Sesi 5 (PZEM AC) — **lulus**

**Tujuan:** verifikasi pembacaan tegangan, arus, daya dari PZEM-004T 10 A pada jalur suplai 220 V ke UX-52 + motor.

**Wiring (terverifikasi continuity 1–12 OK sebelum ON)**
- UART: ESP **GPIO16=RX** ← PZEM TX · **GPIO17=TX** → PZEM RX · VCC→**VIN/5V** · GND bersama
- AC: steker → saklar ON/OFF → **fuse T2A di L** → PZEM **LIN/NIN** → **LOUT/NOUT** → UX **AC(L)/AC(N)**
- Diagram: `Foto dokumentasi/Tahap 1/PZEM_wiring.png`
- Foto cek: `Foto dokumentasi/Tahap 1/cek koneksi pzem1/`

**Firmware:** `log_pzem.cpp` / env **`esp32-log-pzem`** · Serial 115200 → `/RIG01_log.csv`

**Hasil Serial (motor RUN, contoh 12/13 Des 2026)**
- Status `OK` · getaran & suhu ikut terbaca (`T≈29 °C`)
- **`V≈233,6–233,9`** · **`I≈0,431–0,440 A`** · **`P≈32–39 W`**
- Angka wajar untuk motor gearbox 60 W beroperasi (arus nameplate ~0,5 A)

**Keputusan:** Sesi PZEM AC **lulus**. Arus yang diukur = arus **suplai** controller+motor (bukan gulungan internal).

**Lanjut**
1. Simpan screenshot Serial + salin `RIG01_log.csv` ke PC (arsip diam + RUN)
2. Catat RPM display UX saat sesi
3. Baseline CSV sehat (diam + 1–2 setpoint) → uji kontinu / menuju 24 jam
4. Paralel: pipeline FEMTO

---

### 5 Desember 2026 — PPT kolokium (versi presentasi)

**Berkas yang dipresentasikan (kunci):**  
`Proposal Thesis/presentasi_Proposal_ChristopherRev02_fixed.pptx`

Rev02 / Rev03 lain di folder yang sama = arsip / draft, bukan versi presentasi.

**Review detail** (inventaris 29 slide, kekuatan, celah, cek kunci §1a):  
`review_thesis.md` → **§1c-bis**.

---

### 3 Desember 2026 — Sesi 5 (PZEM) — wiring + firmware siap (pra-uji AC)

**Status:** Persiapan selesai 3 Des; **uji AC 220 V lulus 12–13 Des 2026** (lihat entri di atas).

**Firmware:** `log_pzem.cpp` / env **`esp32-log-pzem`** → `/RIG01_log.csv`  
**UART:** ESP **GPIO16=RX** ← PZEM TX · ESP **GPIO17=TX** → PZEM RX · PZEM VCC→**VIN/5V** · GND bersama.

**AC:** L → sekring T2A → PZEM LIN → LOUT → UX-52; N → NIN → NOUT → UX.

---

### 22 November 2026 — Sesi 4 (getaran MPU → CSV) — lulus

**Tujuan:** RMS & kurtosis 3 sumbu + suhu + RTC ke microSD (motor **mati** = baseline diam).

**Firmware:** `log_vib.cpp` / `esp32-log-vib` — baca MPU register I2C (klon WHO_AM_I=`0x70`), demean gravitasi, skala ±2g.

**Hasil Serial (motor mati)**
- `MPU OK @0x69` · sampel gravitasi `ax≈1.00 g`
- `SD OK` · menulis `/RIG01_vib.csv`
- Contoh: `rms=0.002/0.002/0.003` · `kurt=3.45/3.20/2.62` · `T≈28.3` — **wajar untuk diam**

**Verifikasi PC:** ✅ `RIG01_vib.csv` baru (≈5 KB) — `rms≈0,002`, `kurt≈2,5–3,6`, `temp≈28,4`. Arsip lama: `RIG01_vib_old.csv`.

**Lanjut / update motor hidup (22 Nov malam):** Serial `OK` — contoh `rms≈0.12–0.55` · `kurt≈10–20` · `T≈29.4` (jauh di atas diam). Video: `Foto dokumentasi/Tahap 1/capture vibrasi sambil motor jalan.mp4`. Catat angka display UX-52 (target keluar ~100 rpm ≈ display ~500). Lanjut: simpan CSV motor-on terpisah, lalu PZEM.

---

### 22 November 2026 — Getaran motor hidup (lanjutan Sesi 4)

**Hasil:** MPU di rumah gearbox (double tape); motor RUN. RMS naik jelas vs baseline diam; kurtosis naik (impuls/noise mekanis). I2C kadang Error 263 jika kabel goyang — rapikan strain relief.

**Bukti:** Serial Monitor + video `Foto dokumentasi/Tahap 1/capture vibrasi sambil motor jalan.mp4`.

---

### 22 November 2026 — Sesi 3 (RTC + suhu → CSV) — lulus

**Tujuan:** waktu dari DS3231 + suhu DS18B20 ditulis berkala ke microSD (motor mati).

**Firmware**
- `rig/firmware/src/log_temp.cpp` · env **`esp32-log-temp`**
- File: `/RIG01_temp.csv` · interval 5 detik
- Kolom mengikuti `KONTRAK.md`; getaran/arus sementara 0

**Hasil (Serial Monitor)**
- `RTC sekarang: 2026-11-22T18:10:09Z` (bukan hardcode uji SD)
- `SD OK` · menulis tiap 5 detik
- Contoh: `OK 2026-11-22T18:10:10Z temp=28.94 C` → `…15Z` → `…21Z` (timestamp naik)

**Verifikasi PC:** cabut kartu → buka `RIG01_temp.csv` (beberapa baris, `temp_c` terisi).

**Lanjut:** (opsional) biarkan 10–15 menit lalu cek file; berikutnya getaran MPU → CSV (masih motor mati), baru motor satu setpoint.

---

### 22 November 2026 — Sesi 2 microSD

**Tujuan:** buktikan kartu + modul SPI bisa ditulis ESP32 (tegangan rendah).

**Hardware**
- Kartu SanDisk Ultra 16 GB → format FAT32 di PC → masuk modul microSD
- Wiring SPI ke ESP32 DevKit V1 (DOIT, COM8):

| Modul microSD | ESP32 |
|---------------|--------|
| CS | GPIO5 |
| SCK | GPIO18 |
| MISO | GPIO19 |
| MOSI | GPIO23 |
| VCC | VIN / 5V |
| GND | GND |

- I2C (21/22) dan DS18B20 (GPIO4) **tidak diganggu**
- Steker 220 V **dicabut**

**Firmware**
- File: `rig/firmware/src/sd_test.cpp`
- Env PlatformIO: `esp32-sd` (`platformio.ini`)
- Upload + monitor: COM8, 115200

**Hasil**
- Serial: `SD OK` · tipe SDHC · `Tulis /test.csv OK`
- Di PC: file `test.csv` terbaca, contoh baris:
  `2026-11-22T00:00:00Z,RIG01,sd_ok`
- **Catatan:** timestamp di uji ini **hardcode**, belum dari DS3231

**Lanjut setelah ini**
1. Sketsa logging: DS3231 (waktu asli) + DS18B20 → append CSV berkala  
2. Baru kemudian: motor menyala satu setpoint + getaran ke SD  
3. PZEM (wiring saat steker dicabut) → uji 24 jam

---

### 20–22 November 2026 — PPT Rev02 (sentuhan slide)

Berkas aktif:
- `Proposal Thesis/presentasi_Proposal_ChristopherRev02.ppt`
- `Proposal Thesis/presentasi_Proposal_ChristopherRev02.pptx`

| Slide | Perbaikan |
|------:|-----------|
| 16 | Persamaan RMS & Kurtosis diperbesar (Word OMath → PNG); keterangan variabel |
| 23 | Persamaan RMSE & skor PHM diperbesar; keterangan variabel; suhu tetap di kolom Fitur |
| 25 | Contoh angka strong `RUL=30` / weak `RUL=[20,50]`; baris “di dalam selang = sah…” |

Skrip terkait (arsip kerja): `_fix_s16_eq.py`, `_fix_s23_eq.py`, `_bangun_pmc_rev02.py`, dll. di `Proposal Thesis/`.

---

### 13 November 2026 — Sesi 1 tegangan rendah

- ESP32 + MPU6050 (`0x69`) + DS3231 (`0x68`) + DS18B20
- Sketsa: `rig/firmware/src/scan.cpp` · env `esp32-scan`
- Suhu 28,1 °C; steker 220 V dicabut  
- Detail lengkap: `review_thesis.md` §14.2

---

### 2 / 10 November 2026 — Fondasi alat

- Nameplate 60 W cocok; uji jalan singkat lulus (2 Nov)
- 18 komponen node ditandai ada (10 Nov) — lihat `Beli alat dan sensor/list_tools&komponen.xls`

---

## Pin map terkunci (node RIG01)

| Fungsi | Pin / bus |
|--------|-----------|
| I2C SDA / SCL | GPIO21 / GPIO22 |
| MPU6050 | I2C `0x69` (AD0 → 3,3 V) |
| DS3231 | I2C `0x68` |
| DS18B20 data | GPIO4 (+ pull-up 4,7 kΩ ke 3,3 V) |
| microSD SPI | CS5 · SCK18 · MISO19 · MOSI23 · VCC=VIN · GND |
| PZEM-004T UART | RX=GPIO16 · TX=GPIO17 · VCC=VIN/5V · GND |

---

## Checklist meja (ikut §14.2 / §14.6)

- [x] Set 60 W + nameplate
- [x] Komponen node ada
- [x] Sesi 1 I2C + suhu
- [x] Sesi 2 microSD mount + tulis CSV uji
- [x] CSV berkala berisi **waktu RTC sungguhan** + suhu (Sesi 3, 22 Nov 2026)
- [x] Getaran (RMS/kurtosis) ke SD — motor mati (Sesi 4, 22 Nov 2026)
- [x] Getaran ke SD — motor hidup (22 Nov; video + Serial RMS naik) — kunci display ~500 bila target keluar 100 rpm
- [x] PZEM di jalur 220 V — V/I/P terbaca Serial (12–13 Des 2026; motor RUN ≈234 V / 0,43 A / 32–39 W)
- [ ] Arsip CSV diam + RUN ke PC + catat RPM display
- [ ] Ukur rpm poros ~100 rpm
- [ ] Uji 24 jam / rekaman kontinu sehat
- [ ] Satu lintasan degradasi RIG01

---

## File penting

| Path | Isi |
|------|-----|
| `review_thesis.md` | Keputusan desain & tinjauan lengkap |
| `rig/KONTRAK.md` | Skema field JSON/CSV RIG01 |
| `rig/firmware/` | Firmware PlatformIO |
| `Proposal Thesis/` | PPT + aset + skrip bangun |
| `Progress Thesis/` | **Folder ini** — log progress |

---

## Cara menambah entri baru

Salin blok tanggal di bawah, isi singkat (tujuan → tindakan → hasil → lanjut):

```markdown
### YYYY-MM-DD — judul singkat
**Tujuan:** …
**Tindakan:** …
**Hasil:** …
**Lanjut:** …
```
