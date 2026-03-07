#include "sensors.h"

static bool g_sensor_initialized = false;
static uint32_t g_last_timestamp = 0;

bool Sensors_Init(void)
{
    g_sensor_initialized = true;
    g_last_timestamp = 0;
    return true;
}

bool Sensors_ReadFrame(SensorFrame* frame)
{
    if ((frame == 0) || (!g_sensor_initialized))
    {
        return false;
    }

    frame->pitch_deg_x10 = 12;
    frame->roll_deg_x10 = -4;
    frame->yaw_deg_x10 = 1;
    frame->timestamp_ms = g_last_timestamp + 10;

    g_last_timestamp = frame->timestamp_ms;
    return true;
}

bool Sensors_IsHealthy(void)
{
    return g_sensor_initialized;
}