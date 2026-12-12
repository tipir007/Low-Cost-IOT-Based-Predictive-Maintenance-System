#include <Arduino.h>
#include <Wire.h>
#include <SPI.h>
#include <SD.h>
#include <math.h>
#include <OneWire.h>
#include <DallasTemperature.h>
#include <RTClib.h>

// Sesi 4: getaran MPU6050 (RMS + kurtosis) + suhu + RTC → CSV
// Baca MPU lewat register I2C (tanpa Adafruit) — aman untuk modul GY-521 klon.
// Motor mati, steker 220 V dicabut.
// I2C 21/22 · MPU biasanya 0x69 (AD0→3V3) · DS3231 0x68 · DS18B20 GPIO4
// SD CS=5 SCK=18 MISO=19 MOSI=23

static const int PIN_CS = 5;
static const int PIN_ONEWIRE = 4;
static const char *MACHINE_ID = "RIG01";
static const char *CSV_PATH = "/RIG01_vib.csv";
static const int N_SAMP = 400;
static const uint32_t SAMPLE_US = 5000; // 200 Hz
static const uint32_t PAUSE_MS = 3000;

static const uint8_t REG_WHO_AM_I = 0x75;
static const uint8_t REG_PWR_MGMT_1 = 0x6B;
static const uint8_t REG_ACCEL_CONFIG = 0x1C;
static const uint8_t REG_ACCEL_XOUT_H = 0x3B;

OneWire ow(PIN_ONEWIRE);
DallasTemperature ds(&ow);
RTC_DS3231 rtc;

static bool ready = false;
static bool rtcOk = false;
static uint8_t mpuAddr = 0;
static float axBuf[N_SAMP];
static float ayBuf[N_SAMP];
static float azBuf[N_SAMP];

static void isoUtc(const DateTime &t, char *buf, size_t n) {
  snprintf(buf, n, "%04d-%02d-%02dT%02d:%02d:%02dZ",
           t.year(), t.month(), t.day(), t.hour(), t.minute(), t.second());
}

static void fillTimestamp(char *buf, size_t n) {
  if (rtcOk) {
    isoUtc(rtc.now(), buf, n);
  } else {
    // Tanpa RTC (uji isolasi): stempel millis
    snprintf(buf, n, "ms-%lu", (unsigned long)millis());
  }
}

static bool i2cWrite8(uint8_t addr, uint8_t reg, uint8_t val) {
  Wire.beginTransmission(addr);
  Wire.write(reg);
  Wire.write(val);
  return Wire.endTransmission() == 0;
}

static bool i2cRead(uint8_t addr, uint8_t reg, uint8_t *buf, size_t n) {
  Wire.beginTransmission(addr);
  Wire.write(reg);
  if (Wire.endTransmission(false) != 0) return false;
  size_t got = Wire.requestFrom((int)addr, (int)n);
  if (got != n) return false;
  for (size_t i = 0; i < n; i++) buf[i] = Wire.read();
  return true;
}

static bool i2cPresent(uint8_t addr) {
  Wire.beginTransmission(addr);
  return Wire.endTransmission() == 0;
}

static bool mpuWake(uint8_t addr) {
  // Bangunkan; biarkan ±2g default (16384 LSB/g) — paling stabil di banyak GY-521
  if (!i2cWrite8(addr, REG_PWR_MGMT_1, 0x00)) return false;
  delay(50);
  if (!i2cWrite8(addr, REG_ACCEL_CONFIG, 0x00)) return false; // ±2g
  uint8_t who = 0;
  if (!i2cRead(addr, REG_WHO_AM_I, &who, 1)) return false;
  Serial.printf("MPU WHO_AM_I @0x%02X = 0x%02X (±2g)\n", addr, who);
  // Tolak 0x00 / respons palsu (sering terjadi jika alamat = DS3231 @0x68)
  // MPU asli 0x68; banyak klon 0x70 / 0x98 / 0x72 / 0x71
  if (who == 0x00 || who == 0xFF) return false;
  if (!(who == 0x68 || who == 0x70 || who == 0x71 || who == 0x72 || who == 0x98)) {
    Serial.println("WHO_AM_I tidak dikenal sebagai MPU — lewati alamat ini");
    return false;
  }
  return true;
}

static bool mpuReadAccelG(float *ax, float *ay, float *az) {
  uint8_t raw[6];
  if (!i2cRead(mpuAddr, REG_ACCEL_XOUT_H, raw, 6)) return false;
  int16_t xi = (int16_t)((raw[0] << 8) | raw[1]);
  int16_t yi = (int16_t)((raw[2] << 8) | raw[3]);
  int16_t zi = (int16_t)((raw[4] << 8) | raw[5]);
  // ±2g → 16384 LSB/g
  const float sens = 16384.0f;
  *ax = xi / sens;
  *ay = yi / sens;
  *az = zi / sens;
  return true;
}

// Baca WHO_AM_I (reg 0x75). Return true jika nilai khas MPU / klon GY-521.
static bool whoLooksLikeMpu(uint8_t addr, uint8_t *whoOut) {
  uint8_t who = 0;
  if (!i2cRead(addr, REG_WHO_AM_I, &who, 1)) {
    if (whoOut) *whoOut = 0xFF;
    return false;
  }
  if (whoOut) *whoOut = who;
  return (who == 0x68 || who == 0x70 || who == 0x71 || who == 0x72 || who == 0x98);
}

static void dumpI2cWho() {
  Serial.println("Diagnosa I2C (alamat + WHO@0x75):");
  for (uint8_t a = 1; a < 127; a++) {
    if (!i2cPresent(a)) continue;
    uint8_t who = 0;
    bool mpu = whoLooksLikeMpu(a, &who);
    if (a == 0x68) {
      Serial.printf("  0x%02X  WHO=0x%02X  %s\n", a, who,
                    mpu ? "→ MPU (AD0 masih LOW — pindah AD0 ke 3V3!)"
                        : "→ biasanya DS3231 RTC (bukan MPU)");
    } else if (a == 0x69) {
      Serial.printf("  0x%02X  WHO=0x%02X  %s\n", a, who,
                    mpu ? "→ MPU OK (AD0 HIGH)" : "→ ada device, tapi bukan MPU");
    } else if (a == 0x57) {
      Serial.printf("  0x%02X  WHO=0x%02X  → EEPROM modul RTC\n", a, who);
    } else {
      Serial.printf("  0x%02X  WHO=0x%02X  %s\n", a, who,
                    mpu ? "→ mirip MPU" : "→ device lain");
    }
  }
}

static bool tryMpuAt(uint8_t addr) {
  uint8_t who = 0;
  if (!i2cPresent(addr)) return false;
  if (!whoLooksLikeMpu(addr, &who)) return false;
  if (!mpuWake(addr)) return false;
  mpuAddr = addr;
  float ax, ay, az;
  if (!mpuReadAccelG(&ax, &ay, &az)) {
    mpuAddr = 0;
    return false;
  }
  float mag = fabsf(ax) + fabsf(ay) + fabsf(az);
  if (mag < 0.2f) {
    Serial.println("Sampel accel terlalu kecil — kemungkinan bukan MPU");
    mpuAddr = 0;
    return false;
  }
  Serial.printf("MPU OK @0x%02X  WHO=0x%02X  ax=%.3f ay=%.3f az=%.3f g\n",
                addr, who, ax, ay, az);
  return true;
}

static bool initMpu() {
  // MPU harus di 0x69 (AD0→VCC/3V3) supaya tidak bentrok DS3231 @0x68.
  if (tryMpuAt(0x69)) return true;

  Serial.println("MPU tidak terlihat di bus.");
  Serial.println("Langkah uji:");
  Serial.println("  1) Cabut SDA+SCL modul DS3231 (VCC/GND boleh tetap).");
  Serial.println("  2) Jumper PENDEK AD0→VCC langsung di header MPU.");
  Serial.println("  3) Ukur kontinyuitas: SDA MPU→GPIO21, SCL MPU→GPIO22.");
  dumpI2cWho();
  return false;
}

static float meanOf(const float *v, int n) {
  double s = 0;
  for (int i = 0; i < n; i++) s += v[i];
  return (float)(s / n);
}

static float rmsOf(const float *v, int n) {
  double s = 0;
  for (int i = 0; i < n; i++) s += (double)v[i] * v[i];
  return (float)sqrt(s / n);
}

static float kurtOf(const float *v, int n) {
  // v diasumsikan sudah demean; kurtosis Pearson (sehat ~3)
  double m2 = 0, m4 = 0;
  for (int i = 0; i < n; i++) {
    double d = v[i];
    double d2 = d * d;
    m2 += d2;
    m4 += d2 * d2;
  }
  m2 /= n;
  m4 /= n;
  if (m2 < 1e-10) return 3.0f; // hampir diam: anggap Gaussian
  return (float)(m4 / (m2 * m2));
}

// Kurangi rata-rata (gravitasi/DC) sebelum RMS & kurtosis getaran
static void demean(float *v, int n) {
  float mu = meanOf(v, n);
  for (int i = 0; i < n; i++) v[i] -= mu;
}

static void ensureHeader() {
  if (SD.exists(CSV_PATH)) return;
  File f = SD.open(CSV_PATH, FILE_WRITE);
  if (!f) {
    Serial.println("Gagal buat header");
    return;
  }
  f.println(
      "timestamp,machine_id,setpoint_rpm,rms_x,rms_y,rms_z,"
      "kurt_x,kurt_y,kurt_z,temp_c,voltage_v,current_a,power_w,burst_file,sent");
  f.close();
  Serial.println("Header CSV dibuat");
}

static bool appendRow(float rmsX, float rmsY, float rmsZ,
                      float kX, float kY, float kZ, float tempC) {
  char ts[32];
  fillTimestamp(ts, sizeof(ts));

  File f = SD.open(CSV_PATH, FILE_APPEND);
  if (!f) {
    Serial.println("Gagal append CSV");
    return false;
  }
  f.printf("%s,%s,0,%.4f,%.4f,%.4f,%.3f,%.3f,%.3f,%.2f,0,0,0,,0\n",
           ts, MACHINE_ID, rmsX, rmsY, rmsZ, kX, kY, kZ, tempC);
  f.close();

  Serial.printf("OK %s  rms=%.3f/%.3f/%.3f  kurt=%.2f/%.2f/%.2f  T=%.2f\n",
                ts, rmsX, rmsY, rmsZ, kX, kY, kZ, tempC);
  return true;
}

static void captureWindow() {
  for (int i = 0; i < N_SAMP; i++) {
    float ax = 0, ay = 0, az = 0;
    if (!mpuReadAccelG(&ax, &ay, &az)) {
      axBuf[i] = ayBuf[i] = azBuf[i] = 0;
    } else {
      axBuf[i] = ax;
      ayBuf[i] = ay;
      azBuf[i] = az;
    }
    delayMicroseconds(SAMPLE_US);
  }
}

void setup() {
  Serial.begin(115200);
  delay(800);
  Serial.println();
  Serial.println("# RIG01 log getaran + suhu + RTC → microSD");
  Serial.println("# Motor mati · steker 220 V dicabut");
  Serial.printf("# Jendela %d sampel @ %lu Hz\n", N_SAMP, 1000000UL / SAMPLE_US);

  Wire.begin(21, 22);
  Wire.setClock(100000);
  delay(100);
  ds.begin();

  Serial.println("I2C scan:");
  bool any = false;
  for (uint8_t a = 1; a < 127; a++) {
    if (i2cPresent(a)) {
      Serial.printf("  ketemu 0x%02X\n", a);
      any = true;
    }
  }
  if (!any) Serial.println("  (kosong — tidak ada device di SDA21/SCL22)");

  rtcOk = rtc.begin();
  if (!rtcOk) {
    Serial.println("DS3231 GAGAL — lanjut uji MPU tanpa RTC");
  } else if (rtc.lostPower() || rtc.now().year() < 2024) {
    rtc.adjust(DateTime(F(__DATE__), F(__TIME__)));
    Serial.println("RTC diset dari waktu compile");
  }

  if (!initMpu()) {
    Serial.println("MPU6050 GAGAL inisialisasi");
    return;
  }

  SPI.begin(18, 19, 23, PIN_CS);
  if (!SD.begin(PIN_CS)) {
    Serial.println("SD GAGAL mount");
    return;
  }
  Serial.println("SD OK");
  ensureHeader();
  ready = true;
  Serial.printf("Menulis ke %s\n", CSV_PATH);
}

void loop() {
  if (!ready) {
    delay(2000);
    return;
  }

  captureWindow();
  demean(axBuf, N_SAMP);
  demean(ayBuf, N_SAMP);
  demean(azBuf, N_SAMP);

  float rmsX = rmsOf(axBuf, N_SAMP);
  float rmsY = rmsOf(ayBuf, N_SAMP);
  float rmsZ = rmsOf(azBuf, N_SAMP);
  float kX = kurtOf(axBuf, N_SAMP);
  float kY = kurtOf(ayBuf, N_SAMP);
  float kZ = kurtOf(azBuf, N_SAMP);

  ds.requestTemperatures();
  float tC = ds.getTempCByIndex(0);
  if (tC <= -100.0f) tC = NAN;

  appendRow(rmsX, rmsY, rmsZ, kX, kY, kZ, tC);
  delay(PAUSE_MS);
}
