#include <Arduino.h>
#include <SPI.h>
#include <SD.h>

// Uji microSD SPI. Pin: CS=5, SCK=18, MISO=19, MOSI=23.
// Steker 220 V tetap dicabut.

static const int PIN_CS = 5;

void setup() {
  Serial.begin(115200);
  delay(800);
  Serial.println();
  Serial.println("# RIG01 uji microSD");
  Serial.println("# CS=5 SCK=18 MISO=19 MOSI=23");

  SPI.begin(18, 19, 23, PIN_CS);

  if (!SD.begin(PIN_CS)) {
    Serial.println("SD GAGAL mount");
    Serial.println("Cek: kartu FAT32, CS=GPIO5, VCC/GND, kontak soket");
    return;
  }
  Serial.println("SD OK");

  uint8_t cardType = SD.cardType();
  if (cardType == CARD_NONE) {
    Serial.println("Kartu tidak terdeteksi");
    return;
  }
  Serial.printf("Tipe kartu: %s\n",
                cardType == CARD_MMC ? "MMC" :
                cardType == CARD_SD ? "SDSC" :
                cardType == CARD_SDHC ? "SDHC" : "UNKNOWN");
  Serial.printf("Ukuran: %llu MB\n", SD.cardSize() / (1024ULL * 1024ULL));

  File f = SD.open("/test.csv", FILE_WRITE);
  if (!f) {
    Serial.println("Gagal buka /test.csv untuk tulis");
    return;
  }
  if (f.size() == 0) {
    f.println("timestamp,machine_id,note");
  }
  f.println("2026-11-22T00:00:00Z,RIG01,sd_ok");
  f.close();
  Serial.println("Tulis /test.csv OK");

  f = SD.open("/test.csv", FILE_READ);
  if (!f) {
    Serial.println("Gagal baca /test.csv");
    return;
  }
  Serial.println("--- isi test.csv ---");
  while (f.available()) {
    Serial.write(f.read());
  }
  f.close();
  Serial.println("--- selesai: cabut kartu, cek di PC ---");
}

void loop() {
  delay(5000);
}
