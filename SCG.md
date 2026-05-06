# SCG Failure with Cause randomAccessProblem

## Spec Reference
- TS 38.331 (NR) - Clause 5.7.3 SCG failure information
- TS 38.331 (NR) - Clause 5.3.10.3 Detection of radio link failure
- TS 38.321 (NR) - Clause 5.1 Random Access procedure
- TS 36.331 (LTE) - Clause 5.6.13a NR SCG failure information (for EN-DC)

## Definition
SCG (Secondary Cell Group) Failure with cause **randomAccessProblem** occurs when the MAC entity of the SCG indicates a random access problem to upper layers after the maximum number of preamble transmissions (preambleTransMax) has been reached on the PSCell (Primary SCG Cell).

## Purpose
- Report SCG radio link failure to MCG (Master Cell Group)
- Trigger SCG release or reconfiguration by network
- Maintain connectivity through MCG while SCG is failed

## Message Sequence (UE ↔ Network)
1. UE MAC (SCG): Random Access procedure on PSCell fails after preambleTransMax
2. UE MAC (SCG) → UE RRC: Indicate random access problem
3. UE RRC: Detect SCG failure, set failureType = randomAccessProblem
4. UE → Network (MCG): SCGFailureInformation message
5. Network: Release or reconfigure SCG

## UE Internal Procedure (CRITICAL - From Spec)

### UE Behavior on Random Access Problem (SCG)
Per 3GPP TS 38.331 Clause 5.3.10.3 and TS 38.321 Clause 5.1.4:

1. **Step 1: MAC detects Random Access failure**
   - Spec: "If PREAMBLE_TRANSMISSION_COUNTER = preambleTransMax + 1"
   - Action: "indicate a Random Access problem to upper layers"
   - Code: `MacRa_ProcessRaFailure()`

2. **Step 2: RRC receives indication from SCG MAC**
   - Spec: "upon random access problem indication from SCG MAC"
   - Action: Consider SCG radio link failure detected
   - Code: `RrcNr_ProcessScgRlf()`

3. **Step 3: Determine failure type**
   - Spec: "set the failureType as randomAccessProblem"
   - Condition: Random access problem indication from SCG MAC
   - Code: `RrcNr_SetFailureType(RRC_FAILURE_RANDOM_ACCESS)`

4. **Step 4: Initiate SCG failure information procedure**
   - Spec: "initiate the SCG failure information procedure"
   - Action: Generate SCGFailureInformation message
   - Code: `RrcNr_SendScgFailureInfo()`

5. **Step 5: Include measurement results**
   - Spec: "include and set MeasResultSCG-Failure"
   - Action: Add available measurement results
   - Code: `RrcNr_BuildMeasResultScg()`

6. **Step 6: Suspend SCG transmission**
   - Spec: "SCG transmission is suspended"
   - Action: Stop SCG data transmission
   - Code: `RrcNr_SuspendScg()`

### UE Behavior on T310 Expiry (Alternative Trigger)
Per 3GPP TS 38.331 Clause 5.3.10.3:

1. **Step 1: T310 timer expires in PSCell**
   - Spec: "upon T310 expiry in PSCell"
   - Action: Consider SCG RLF detected
   - Code: `RrcNr_T310ExpiryHandler()`

## SCG Failure Types
| Failure Type | Enum Value | Trigger | Spec Reference |
|--------------|------------|---------|----------------|
| T310 Expiry | t310-Expiry | T310 expires in PSCell | TS 38.331 5.3.10.3 |
| Random Access Problem | randomAccessProblem | SCG MAC RA failure | TS 38.331 5.7.3.3 |
| RLC Max Retx | rlc-MaxNumRetx | SCG RLC max retransmissions | TS 38.331 5.7.3.3 |
| Synch Reconfig Failure | synchReconfigFailureSCG | SCG reconfiguration with sync failure | TS 38.331 5.7.3.3 |
| SCG Reconfig Failure | scg-ReconfigFailure | NR RRC reconfiguration failure | TS 38.331 5.7.3.3 |
| SRB3 Integrity Failure | srb3-IntegrityFailure | SRB3 integrity check failure | TS 38.331 5.7.3.3 |

## Key Messages
| Message | Direction | Channel | Key IEs |
|---------|-----------|---------|---------|
| SCGFailureInformation | UL | DCCH (MCG) | failureReportSCG (failureType, measResultSCG-Failure) |

## Timers
| Timer | Default Value | Start Condition | Stop Condition | Expiry Action |
|-------|---------------|-----------------|---------------|---------------|
| T310 | Variable | N310 consecutive OOS | N311 consecutive IS | SCG RLF detection |

## Parameters
| Parameter | Description | Values |
|-----------|-------------|--------|
| preambleTransMax | Maximum preamble transmissions | n2, n4, n6, n8, n10, n12, n14, n16, n20, n50, n100, n200 |
| PREAMBLE_TRANSMISSION_COUNTER | Counter for transmitted preambles | Incremented on each preamble |
| N310 | Maximum consecutive out-of-sync indications | n1, n2, n3, n4, n6, n8, n10, n20 |
| N311 | Maximum consecutive in-sync indications | n1, n2, n3, n4, n5, n6, n8, n10 |

## State Machine
### States
- SCG_Active: SCG is operational
- SCG_Suspended: SCG transmission suspended
- SCG_Released: SCG is released

### Transitions
- SCG_Active → SCG_Suspended: SCG failure detected
- SCG_Suspended → SCG_Active: SCG reconfiguration successful
- SCG_Suspended → SCG_Released: Network releases SCG

## Success/Failure Conditions
### Success Conditions
- Random Access procedure completes successfully on PSCell
- SCG reconfiguration with sync successful
- T310 stopped before expiry

### Failure Conditions
- PREAMBLE_TRANSMISSION_COUNTER > preambleTransMax
- T310 expires in PSCell
- RLC max retransmissions reached on SCG

---
## Code Implementation

### Layer Architecture Overview

```
┌─────────────────────────────────────────────────────────┐
│                    RRC Layer (MCG)                       │
│  - Receives SCGFailureInformation from RRC SCG           │
│  - Forwards to network via MCG SRB1                     │
└─────────────────────┬───────────────────────────────────┘
                      │ SCGFailureInformation
                      ▼
┌─────────────────────────────────────────────────────────┐
│                    RRC Layer (SCG)                       │
│  RrcNr_ProcessScgRlf()                                  │
│  - Receives failure indication from MAC/RLC              │
│  - Determines failure type                              │
│  - Builds SCGFailureInformation message                 │
└─────────────────────┬───────────────────────────────────┘
                      │ Random Access Problem Indication
                      ▼
┌─────────────────────────────────────────────────────────┐
│                    MAC Layer (SCG)                        │
│  MacRa_ProcessRaFailure()                               │
│  - Detects RA failure (preambleTransMax reached)        │
│  - Indicates to RRC                                     │
└─────────────────────┬───────────────────────────────────┘
                      │ PRACH Transmission
                      ▼
┌─────────────────────────────────────────────────────────┐
│                    PHY Layer (SCG)                       │
│  - Transmits PRACH preambles                            │
│  - Reports transmission status                          │
└─────────────────────────────────────────────────────────┘
```

### Sequence Diagram (Mermaid)


![diagram_0](diagrams/diagram_0.svg)


### Layer Functions Table
| Layer | Module | Key Functions | File Path |
|-------|--------|---------------|-----------|
| RRC (MCG) | LteRrc | RRC_SCG_FAILURE_INFO_IND_Hdlr | LTESAE/LteL3/LteRrc/ |
| RRC (SCG) | RrcNr | RrcNr_ProcessScgRlf | SMPF/Protocol/ControlPlane/RRC/RRC_NR/ |
| MAC (SCG) | MacNr | MacRa_ProcessRaFailure | LTESAE/LteL2/LteMac/ |
| PHY (SCG) | PhyNr | Phy_ProcessPrach | LTESAE/LteL1/LtePhy/ |

### RRC Layer Functions (SCG)
| Function | File | Description |
|----------|------|-------------|
| `RrcNr_ProcessScgRlf()` | cp_RrcNrScgFailure.cpp | Process SCG radio link failure |
| `RrcNr_SetFailureType()` | cp_RrcNrScgFailure.cpp | Set failure type based on trigger |
| `RrcNr_SendScgFailureInfo()` | cp_RrcNrScgFailure.cpp | Send SCGFailureInformation to MCG |
| `RrcNr_BuildMeasResultScg()` | cp_RrcNrScgFailure.cpp | Build measurement results |
| `RrcNr_SuspendScg()` | cp_RrcNrScgFailure.cpp | Suspend SCG transmission |

### MAC Layer Functions (SCG)
| Function | File | Description |
|----------|------|-------------|
| `MacRa_ProcessRaFailure()` | MacRa_Process.c | Process random access failure |
| `MacRa_CheckPreambleTransMax()` | MacRa_Process.c | Check if preambleTransMax reached |
| `MacRa_IndicateRaProblemToRrc()` | MacRa_Process.c | Indicate RA problem to RRC |

### State Machine (SCG RRC)
| State | Code Enum | Description | Next State |
|-------|-----------|-------------|------------|
| SCG_ACTIVE | RRC_SCG_STATE_ACTIVE | SCG operational | SCG_SUSPENDED |
| SCG_SUSPENDED | RRC_SCG_STATE_SUSPENDED | SCG suspended | SCG_ACTIVE/RELEASED |
| SCG_RELEASED | RRC_SCG_STATE_RELEASED | SCG released | - |

### Key Code Snippets

**MAC Layer - Random Access Failure Detection:**
```c
// File: LTESAE/LteL2/LteMac/MacRa_Process.c
void MacRa_ProcessRaFailure(MacEntityId_e EntityId)
{
    // Check if preambleTransMax reached
    if (MacRa_GetPreambleTransCounter(EntityId) > MacRa_GetPreambleTransMax(EntityId))
    {
        // Indicate random access problem to upper layers
        MacRa_IndicateRaProblemToRrc(EntityId, MAC_RA_PROBLEM_PREAMBLE_TRANS_MAX);
    }
}
```

**RRC Layer - SCG Failure Processing:**
```c
// File: SMPF/Protocol/ControlPlane/RRC/RRC_NR/PRCD/NR/cp_RrcNrScgFailure.cpp
void RrcNr_ProcessScgRlf(RrcNr_FailureType_e FailureType)
{
    // 1. Set failure type
    RrcNr_SetFailureType(FailureType);
    
    // 2. Build measurement results
    RrcNr_BuildMeasResultScg();
    
    // 3. Send SCGFailureInformation to MCG
    RrcNr_SendScgFailureInfo();
    
    // 4. Suspend SCG
    RrcNr_SuspendScg();
}
```

### Log Messages by Layer
| Layer | Log String | Level | Meaning |
|-------|------------|-------|---------|
| MAC | "RA failure detected, preambleTransMax reached" | ERROR | RA failed on SCG |
| MAC | "Indicating RA problem to RRC" | INFO | MAC→RRC indication |
| RRC | "SCG RLF detected, cause: randomAccessProblem" | ERROR | SCG failure detected |
| RRC | "Sending SCGFailureInformation to MCG" | INFO | Failure report sent |

---
## Summary
- SCG Failure with randomAccessProblem occurs when RA fails on PSCell
- MAC detects failure when PREAMBLE_TRANSMISSION_COUNTER > preambleTransMax
- RRC sends SCGFailureInformation to MCG with failureType = randomAccessProblem
- SCG transmission is suspended while MCG remains active
- Network may release or reconfigure SCG
- Spec: TS 38.331 (Clause 5.7.3, 5.3.10.3) and TS 38.321 (Clause 5.1.4)