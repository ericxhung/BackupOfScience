#include <SimpleDHT.h>

const int a0 = A0;  // Analog input pin that the potentiometer is attached to
int pinDHT11 = 2;
SimpleDHT11 dht11(pinDHT11);
static int countTem = 3;

int s0 = 0;        // value read from the pot

void setup() 
{
  Serial.begin(9600);
  Serial.println("LABEL,Date,Time,Timer,A0,T,H,Error Code");
}


void loop() {
  float temperature = 0;
  float humidity = 0;
  s0 = analogRead(a0);
  Serial.print("DATA,DATE,TIME,TIMER,");
  Serial.print(s0);
  Serial.print(",");
  if (countTem <= 0)
  {
    int err = SimpleDHTErrSuccess;
    if ((err = dht11.read2(&temperature, &humidity, NULL)) != SimpleDHTErrSuccess) {
      Serial.print("Error,Error,"); 
      Serial.println(err);
    }
    else
    {
      Serial.print(temperature);
      Serial.print(" C,");
      Serial.print(humidity);
      Serial.println("%,NULL");
      countTem = 4;
    }
  }
  else
  {
    Serial.println("None,None,None");
    countTem -= 1;
  }
  delay(100);
}
