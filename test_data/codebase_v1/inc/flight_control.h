#ifndef FLIGHT_CONTROL_H
#define FLIGHT_CONTROL_H

#include <stdint.h>
#include <stdbool.h>

#define FC_SAMPLE_PERIOD_MS 10
#define FC_MAX_SURFACE_CMD  1000
#define FC_MIN_SURFACE_CMD -1000
#define FC_DEFAULT_GAIN_P   12
#define FC_DEFAULT_GAIN_I   2

typedef enum FC_Mode
{
    FC_MODE_INIT = 0,
    FC_MODE_STANDBY = 1,
    FC_MODE_ACTIVE = 2
} FC_Mode;

typedef struct FC_Command
{
    int16_t elevator_cmd;
    int16_t aileron_cmd;
    int16_t rudder_cmd;
} FC_Command;

typedef struct FC_State
{
    FC_Mode mode;
    int32_t pitch_error_accum;
    int32_t roll_error_accum;
    bool sensors_valid;
} FC_State;

extern FC_State g_fc_state;

void FC_Init(void);
void FC_SetMode(FC_Mode mode);
FC_Command FC_ComputeCommand(int16_t pitch_error, int16_t roll_error, int16_t yaw_error);

#endif