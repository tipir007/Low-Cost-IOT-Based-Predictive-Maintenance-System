#include <Arduino.h>
#include <Wire.h>
#include <SPI.h>
#include <SD.h>
#include <OneWire.h>
#include <DallasTemperature.h>
#include <RTClib.h>

// Sesi logging: DS3231 + DS18B20 → CSV di microSD (motor mati, tanpa 220 V).
// Pin: I2C 21/22 · DS18B20 GPIO4 · SD CS=5 SCK=18 MISO=19 MOSI=23

static const int PIN_CS = 5;
static const int PIN_ONEWIRE = 4;
static const char *MACHINE_ID = "RIG01";
static const char *CSV_PATH = "/RIG01_temp.csv";
static const uint32_t INTERVAL_MS = 5000;

OneWire ow(PIN_ONEWIRE);
DallasTemperature ds(&ow);
RTC_DS3231 rtc;

static bool sdOk = false;

static void isoUtc(const DateTime &t, char *buf, size_t n) {
  snprintf(buf, n, "%04d-%02d-%02dT%02d:%02d:%02dZ",
           t.year(), t.month(), t.day(), t.hour(), t.minute(), t.second());
}

static void ensureHeader() {
  if (SD.exists(CSV_PATH)) {
    return;
  }
  File f = SD.open(CSV_PATH, FILE_WRITE);
  if (!f) {
    Serial.println("Gagal buat header CSV");
    return;
  }
  f.println(
      "timestamp,machine_id,setpoint_rpm,rms_x,rms_y,rms_z,"
      "kurt_x,kurt_y,kurt_z,temp_c,voltage_v,current_a,power_w,burst_file,sent");
  f.close();
  Serial.println("Header CSV dibuat");
}

static bool appendRow(float tempC) {
  DateTime now = rtc.now();
  char ts[25];
  isoUtc(now, ts, sizeof(ts));

  File f = SD.open(CSV_PATH, FILE_APPEND);
  if (!f) {
    Serial.println("Gagal append CSV");
    return false;
  }
  // Placeholder getaran/arus: 0 — diisi sesi berikutnya
  f.printf(
      "%s,%s,0,0,0,0,0,0,0,%.2f,0,0,0,,0\n",
      ts, MACHINE_ID, tempC);
  f.close();

  Serial.printf("OK %s  temp=%.2f C\n", ts, tempC);
  return true;
}

void setup() {
  Serial.begin(115200);
  delay(800);
  Serial.println();
  Serial.println("# RIG01 log suhu + RTC → microSD");
  Serial.println("# Motor mati · steker 220 V dicabut");

  Wire.begin(21, 22);
  ds.begin();

  if (!rtc.begin()) {
    Serial.println("DS3231 GAGAL");
    return;
  }
  if (rtc.lostPower() || rtc.now().year() < 2024) {
    // Isi jam sekali dari waktu compile (perkiraan lokal PC saat build)
    rtc.adjust(DateTime(F(__DATE__), F(__TIME__)));
    Serial.println("RTC diset dari waktu compile firmware");
  }

  DateTime now = rtc.now();
  char ts[25];
  isoUtc(now, ts, sizeof(ts));
  Serial.printf("RTC sekarang: %s\n", ts);

  SPI.begin(18, 19, 23, PIN_CS);
  if (!SD.begin(PIN_CS)) {
    Serial.println("SD GAGAL mount — masukkan kartu, cek wiring");
    return;
  }
  sdOk = true;
  Serial.println("SD OK");
  ensureHeader();
  Serial.printf("Menulis ke %s tiap %lu detik\n", CSV_PATH, INTERVAL_MS / 1000UL);
}

void loop() {
  if (!sdOk) {
    delay(2000);
    return;
  }

  ds.requestTemperatures();
  float t = ds.getTempCByIndex(0);
  if (t <= -100.0f || t == DEVICE_DISCONNECTED_C) {
    Serial.println("Suhu tidak valid (cek DS18B20 / pull-up)");
  } else {
    appendRow(t);
  }
  delay(INTERVAL_MS);
}
