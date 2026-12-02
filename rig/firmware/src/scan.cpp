#include <Arduino.h>
#include <Wire.h>
#include <OneWire.h>
#include <DallasTemperature.h>

// Pindai I2C dan suhu DS18B20. GPIO21 = SDA, GPIO22 = SCL, GPIO4 = data.

OneWire ow(4);
DallasTemperature ds(&ow);

void setup() {
  Serial.begin(115200);
  Wire.begin(21, 22);
  ds.begin();
}

void loop() {
  Serial.println("I2C:");
  for (byte a = 1; a < 127; a++) {
    Wire.beginTransmission(a);
    if (Wire.endTransmission() == 0) {
      Serial.printf("  0x%02X\n", a);
    }
  }
  ds.requestTemperatures();
  Serial.printf("Suhu %.1f C\n", ds.getTempCByIndex(0));
  delay(2000);
}
