#include "comms.h"

static uint8_t g_tx_counter = 0U;

bool Comms_Init(void)
{
    g_tx_counter = 0U;
    return true;
}

CommsStatus Comms_SendHealth(uint8_t mode, uint8_t healthy)
{
    (void)mode;
    (void)healthy;
    g_tx_counter++;
    return COMMS_STATUS_OK;
}