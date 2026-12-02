# Low-Cost IoT-Based Predictive Maintenance System

Thesis / kolokium workspace — **Christopher Roberto Panjaitan** (M0501252075)  
Master of Statistics & Data Science — IPB University

Predictive maintenance with a **low-cost sensor node** (ESP32) and **weak labels** from historical breakdown patterns for RUL estimation. Models under study: **XGBoost AFT, LSTM, GRU** × with/without weak label (6 arms). Validation: **FEMTO** (primary) + **C-MAPSS** metrics + **60 W gearbox testbed**.

## Repo map

| Path | Contents |
|------|----------|
| `review_thesis.md` | Locked research decisions & design notes |
| `Progress Thesis/` | Operational progress log (bench sessions) |
| `rig/` | Firmware (PlatformIO), data contract `KONTRAK.md` |
| `Proposal Thesis/` | Colloquium PPT (Rev02/Rev03), build scripts, assets |
| `Foto dokumentasi/` | Bench photos / short videos |
| `Beli alat dan sensor/` | BOM / nameplate references |
| `Thesis_Christopher_*.docx` / `.pdf` | Draft manuscript |

Public run-to-failure datasets under `data/` are **not** pushed (too large). Download FEMTO / C-MAPSS locally as noted in `review_thesis.md`.

## Bench node (RIG01) — status snapshot

- ESP32 DevKit V1 + MPU6050 (`0x69`) + DS18B20 + DS3231 + microSD  
- SPI SD: CS=5, SCK=18, MISO=19, MOSI=23  
- Firmware envs: `esp32-scan`, `esp32-sd`, `esp32-log-temp`, `esp32-log-vib`  
- Proven: SD CSV, RTC+temp logging, vibration idle vs motor-on (RMS rises with RPM)  
- Next: PZEM-004T (10 A) on 220 V supply (wire with plug unplugged)

## Firmware quick start

```bash
cd rig/firmware
pio run -e esp32-log-vib -t upload
pio device monitor -e esp32-log-vib
```

## License / privacy

Factory logs and company identity stay anonymized / out of scope for public claims. This repo is academic work-in-progress.
