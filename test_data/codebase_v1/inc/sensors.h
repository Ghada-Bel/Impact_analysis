#ifndef SENSORS_H
#define SENSORS_H

#include <stdint.h>
#include <stdbool.h>

#define SENSOR_COUNT 3
#define SENSOR_TIMEOUT_MS 50

typedef struct SensorFrame
{
    int16_t pitch_deg_x10;
    int16_t roll_deg_x10;
    int16_t yaw_deg_x10;
    uint32_t timestamp_ms;
} SensorFrame;

bool Sensors_Init(void);
bool Sensors_ReadFrame(SensorFrame* frame);
bool Sensors_IsHealthy(void);

#endif