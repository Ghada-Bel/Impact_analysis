#ifndef COMMS_H
#define COMMS_H

#include <stdint.h>
#include <stdbool.h>

#define COMMS_MAX_PAYLOAD 32U

typedef enum CommsStatus
{
    COMMS_STATUS_OK = 0,
    COMMS_STATUS_ERROR = 1
} CommsStatus;

bool Comms_Init(void);
CommsStatus Comms_SendHealth(uint8_t mode, uint8_t healthy);

#endif