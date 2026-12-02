#include <Arduino.h>
#include <sys/time.h>
#include <time.h>

// Urutan 2: cetak JSON kontrak RIG01 ke serial. MQTT menyusul setelah JSON ini benar.
// Skala kenop: thesis/rig/KONTRAK.md

static const int PIN_RMS = 34;
static const int PIN_TEMP = 35;
static const int PIN_CURRENT = 32;
static const int PIN_RPM = 33;

// 2026-10-25T12:00:00Z. Wokwi tidak memakai NTP pada langkah ini.
static const time_t SIM_EPOCH = 1792929600;

static float mapf(int raw, float lo, float hi) {
  if (raw < 0) raw = 0;
  if (raw > 4095) raw = 4095;
  return lo + (raw / 4095.0f) * (hi - lo);
}

static int readAdc(int pin) {
  long sum = 0;
  for (int i = 0; i < 8; i++) {
    sum += analogRead(pin);
  }
  return (int)(sum / 8);
}

static void setupClock() {
  timeval tv = {};
  tv.tv_sec = SIM_EPOCH;
  tv.tv_usec = 0;
  settimeofday(&tv, nullptr);
}

static void isoNow(char *buf, size_t n) {
  time_t now = time(nullptr);
  if (now < 1600000000) {
    now = SIM_EPOCH;
  }
  struct tm ti;
  gmtime_r(&now, &ti);
  strftime(buf, n, "%Y-%m-%dT%H:%M:%SZ", &ti);
}

void setup() {
  Serial.begin(115200);
  analogReadResolution(12);
  analogSetPinAttenuation(PIN_RMS, ADC_11db);
  analogSetPinAttenuation(PIN_TEMP, ADC_11db);
  analogSetPinAttenuation(PIN_CURRENT, ADC_11db);
  analogSetPinAttenuation(PIN_RPM, ADC_11db);
  setupClock();
  Serial.println("# RIG01 sim GPIO34=RMS GPIO35=suhu GPIO32=arus GPIO33=setpoint");
}

void loop() {
  float base = mapf(readAdc(PIN_RMS), 0.05f, 1.50f);
  float rmsX = base;
  float rmsY = base * 0.92f;
  float rmsZ = base * 1.50f;
  float tempC = mapf(readAdc(PIN_TEMP), 25.0f, 80.0f);
  float current = mapf(readAdc(PIN_CURRENT), 0.0f, 1.0f);
  float power = current * 220.0f;
  int rpm = (int)(mapf(readAdc(PIN_RPM), 50.0f, 200.0f) + 0.5f);

  char ts[24];
  isoNow(ts, sizeof(ts));

  char line[384];
  snprintf(
      line, sizeof(line),
      "{\"schema_version\":1,\"machine_id\":\"RIG01\",\"setpoint_rpm\":%d,"
      "\"rms_x\":%.2f,\"rms_y\":%.2f,\"rms_z\":%.2f,"
      "\"kurt_x\":3.0,\"kurt_y\":3.0,\"kurt_z\":3.0,"
      "\"temp_c\":%.1f,\"voltage_v\":220.0,\"current_a\":%.2f,\"power_w\":%.2f,"
      "\"timestamp\":\"%s\"}",
      rpm, rmsX, rmsY, rmsZ, tempC, current, power, ts);
  Serial.println(line);
  delay(2000);
}
