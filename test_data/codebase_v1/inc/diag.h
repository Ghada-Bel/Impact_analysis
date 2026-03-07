#ifndef DIAG_H
#define DIAG_H

#include <stdint.h>

#define DIAG_EVENT_BUFFER_SIZE 16

void Diag_Init(void);
void Diag_LogEvent(uint16_t event_id);

#endif