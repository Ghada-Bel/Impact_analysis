#include "flight_control.h"
#include "sensors.h"
#include "comms.h"

FC_State g_fc_state = {
    FC_MODE_INIT,
    0,
    0,
    0,
    false,
    0
};

static int16_t clamp_cmd(int32_t value)
{
    if (value > FC_MAX_SURFACE_CMD)
    {
        return FC_MAX_SURFACE_CMD;
    }
    if (value < FC_MIN_SURFACE_CMD)
    {
        return FC_MIN_SURFACE_CMD;
    }
    return (int16_t)value;
}

void FC_Init(void)
{
    g_fc_state.mode = FC_MODE_STANDBY;
    g_fc_state.pitch_error_accum = 0;
    g_fc_state.roll_error_accum = 0;
    g_fc_state.yaw_error_accum = 0;
    g_fc_state.control_cycle_count = 0;
    g_fc_state.sensors_valid = Sensors_IsHealthy();
}

void FC_SetMode(FC_Mode mode)
{
    g_fc_state.mode = mode;
}

void FC_ResetIntegrators(void)
{
    g_fc_state.pitch_error_accum = 0;
    g_fc_state.roll_error_accum = 0;
    g_fc_state.yaw_error_accum = 0;
}

FC_Command FC_ComputeCommand(int16_t pitch_error, int16_t roll_error, int16_t yaw_error)
{
    FC_Command cmd;
    int32_t p_term_pitch;
    int32_t i_term_pitch;
    int32_t p_term_roll;
    int32_t i_term_roll;
    int32_t yaw_term;

    if (!g_fc_state.sensors_valid)
    {
        cmd.elevator_cmd = 0;
        cmd.aileron_cmd = 0;
        cmd.rudder_cmd = 0;
        return cmd;
    }

    if (g_fc_state.mode == FC_MODE_FAILSAFE)
    {
        cmd.elevator_cmd = 0;
        cmd.aileron_cmd = 0;
        cmd.rudder_cmd = 0;
        return cmd;
    }

    if (g_fc_state.mode != FC_MODE_ACTIVE)
    {
        cmd.elevator_cmd = 0;
        cmd.aileron_cmd = 0;
        cmd.rudder_cmd = 0;
        return cmd;
    }

    g_fc_state.pitch_error_accum += pitch_error;
    g_fc_state.roll_error_accum += roll_error;
    g_fc_state.yaw_error_accum += yaw_error;
    g_fc_state.control_cycle_count++;

    p_term_pitch = pitch_error * FC_DEFAULT_GAIN_P;
    i_term_pitch = g_fc_state.pitch_error_accum * FC_DEFAULT_GAIN_I;

    p_term_roll = roll_error * FC_DEFAULT_GAIN_P;
    i_term_roll = g_fc_state.roll_error_accum * FC_DEFAULT_GAIN_I;

    yaw_term = g_fc_state.yaw_error_accum * FC_DEFAULT_GAIN_YAW;

    cmd.elevator_cmd = clamp_cmd(p_term_pitch + i_term_pitch);
    cmd.aileron_cmd = clamp_cmd(p_term_roll + i_term_roll);
    cmd.rudder_cmd = clamp_cmd(yaw_term);

    (void)Comms_SendHealth((uint8_t)g_fc_state.mode, (uint8_t)g_fc_state.sensors_valid);

    return cmd;
}