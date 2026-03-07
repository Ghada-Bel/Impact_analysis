#include "diag.h"

static uint16_t g_diag_events[DIAG_EVENT_BUFFER_SIZE];
static uint16_t g_diag_index = 0;

void Diag_Init(void)
{
    uint16_t i;
    for (i = 0; i < DIAG_EVENT_BUFFER_SIZE; ++i)
    {
        g_diag_events[i] = 0U;
    }
    g_diag_index = 0U;
}

void Diag_LogEvent(uint16_t event_id)
{
    g_diag_events[g_diag_index] = event_id;
    g_diag_index++;
    if (g_diag_index >= DIAG_EVENT_BUFFER_SIZE)
    {
        g_diag_index = 0U;
    }
}