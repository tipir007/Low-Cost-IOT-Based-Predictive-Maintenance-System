# Kontrak data RIG01 (versi 1)

Dikunci 25 Oktober 2026. Simulasi Wokwi, bridge, web, dan Android memakai field ini. Jangan menambah atau mengganti nama field tanpa menaikkan `schema_version`.

Contoh lengkap: `payload.example.json`.

## MQTT

- Broker: lokal (bukan cloud publik).
- Topic: `rig/RIG01/data`
- Isi: satu objek JSON, UTF-8, tanpa pembungkus lain.
- Irama simulasi: tiap 2 detik.

## Field

| Field | Tipe | Wajib | Satuan | Arti |
|---|---|---|---|---|
| `schema_version` | number | ya | — | Selalu `1` sampai kontrak ini diganti |
| `machine_id` | string | ya | — | Selalu `RIG01` untuk testbed ini |
| `setpoint_rpm` | number | ya | rpm | Putaran yang diatur di speed controller. Boleh 100 atau 173 |
| `rms_x`, `rms_y`, `rms_z` | number | ya | g | RMS percepatan tiap sumbu |
| `kurt_x`, `kurt_y`, `kurt_z` | number | ya | — | Kurtosis tiap sumbu. Sehat berada di sekitar 3 |
| `temp_c` | number | ya | °C | Suhu rumah gearbox |
| `voltage_v` | number | ya | V | Tegangan suplai |
| `current_a` | number | ya | A | Arus suplai |
| `power_w` | number | ya | W | Daya. Simulasi: `current_a × voltage_v`. Alat sungguhan: bacaan PZEM, boleh lebih kecil dari tegangan × arus |
| `timestamp` | string | ya | UTC | ISO-8601, akhiran `Z`, contoh `2026-10-25T12:00:00Z` |

Angka memakai titik desimal. Tidak ada field poin, status tong, atau identitas pabrik.

## Dari mana angkanya

| Field | Simulasi (4 kenop) | Perangkat sungguhan |
|---|---|---|
| `rms_*` | Kenop 1 menggeser ketiga sumbu bersama | MPU6050 di rumah gearbox |
| `kurt_*` | Tetap `3.0` selama belum ada sampel mentah | Dihitung dari jendela getaran |
| `temp_c` | Kenop 2 | DS18B20 |
| `current_a` | Kenop 3 | PZEM-004T |
| `voltage_v` | Tetap `220` | PZEM-004T |
| `power_w` | `current_a × voltage_v` | PZEM-004T |
| `setpoint_rpm` | Kenop 4 | Angka yang diatur di controller |

Proyek simulasi: `thesis/rig/firmware`. Belum ada MQTT.

| Kenop | GPIO | Saat 0 | Saat penuh |
|---|---|---|---|
| 1 RMS | 34 | 0,05 g | 1,50 g pada `rms_x`. `rms_y` = 0,92×, `rms_z` = 1,50× |
| 2 suhu | 35 | 25 °C | 80 °C |
| 3 arus | 32 | 0 A | 1 A. `power_w` = arus × 220 |
| 4 setpoint | 33 | 50 rpm | 200 rpm |

Kurtosis ketiga sumbu selalu `3.0`. `voltage_v` selalu `220.0`. Jam simulasi mulai `2026-10-25T12:00:00Z` lalu berjalan. Baris serial yang diawali `#` bukan payload.

## CSV penyimpanan

Satu baris per pesan. Nama kolom sama dengan field JSON, ditambah dua kolom yang **tidak** dikirim MQTT:

`timestamp, machine_id, setpoint_rpm, rms_x, rms_y, rms_z, kurt_x, kurt_y, kurt_z, temp_c, voltage_v, current_a, power_w, burst_file, sent`

- `burst_file`: nama berkas sampel mentah, kosong bila tidak ada.
- `sent`: `1` setelah pesan berhasil terkirim, `0` bila masih antrean.

Angka di `payload.example.json` meniru besaran motor (daya 60 W pada arus 0,55 A). Tegangan kali arus pada angka itu 121 VA, bukan 60 W. Contoh itu mengunci nama field, bukan rumus. Saat simulasi, `power_w` dihitung `current_a × voltage_v`, dan kurtosis ketiga sumbu dikirim `3.0`.
