# Reinsurance Recoveries

The `Recoveries` function calculates reinsurance recoveries for a programme of contracts applied to loss events. It implements a multi-layer reinsurance programme with full support for:

* Proportional and Excess of Loss (XOL) contracts
* Multi-layer programme structures with cascading recoveries
* Reinstatement premiums and capacity exhaustion tracking
* Counterparty share allocation
* Multiple event groups with horizontal exhaustion

## Quick Start

Recoveries is designed to be used as a User Defined Function (UDF) directly in Excel worksheets. The simplest use requires:

1. Contract terms data with required columns
2. Counterparty share allocation linked to contracts
3. Programme structure matrix defining which contracts apply to which loss structures
4. Loss event data with diversification adjustments


**Basic Excel Formula:**

```excel
=Recoveries(tContracts[#All], tCounterparties[#All], rProgramme, "EQ", tEQLosses[#All])
```

This returns a detailed breakdown of recoveries by contract, event, and counterparty as a dynamic array that spills into adjacent cells.

## Function Signature

```vba
Public Function Recoveries(
    vContract As Variant,
    vCounterparty As Variant,
    vProgramme As Variant,
    ParamArray vNameLoss() As Variant
) As Variant
```

## Parameters

| Parameter | Type | Required | Description |
| --- | --- | --- | --- |
| `vContract` | Variant (Range) | Yes | Contract terms data containing contract definitions and reinsurance terms |
| `vCounterparty` | Variant (Range) | Yes | Counterparty allocation data linking contracts to reinsurers with their respective shares |
| `vProgramme` | Variant (Range) | Yes | Programme structure matrix defining which loss structures use which contract layers |
| `vNameLoss` | ParamArray | Yes | Repeating pattern of event names and loss arrays: EventName1, LossArray1, EventName2, LossArray2, ... |

## Input Data Structure

### Contract Terms Data (`vContract`)

The contract input range must contain the following columns with headers in the first row.

**Column Header Matching:** All column headers are converted to lowercase for comparison, so "CONTRACT_ID", "Contract_Id", and "contract_id" are all valid.

#### Required Columns

| Column Position | Column Name | Type | Description |
| --- | --- | --- | --- |
| 1 | `contract_id` | Text | Unique contract identifier (used to link contracts in programme and counterparty data) |
| 2 | `contract_type` | Text | Contract type: "XOL" (Excess of Loss) or "PROP" (Proportional) |
| 3 | `excess` | Number | Attachment point for XOL contracts (ignored for proportional) |
| 4 | `layer_size` | Number | Layer size/limit for XOL contracts (ignored for proportional) |
| 5 | `max_event` | Number/Null | Maximum event size for the contract (Null or blank = unlimited) |
| 6 | `prop` | Number | Proportion ceded (as decimal, e.g., 0.5 for 50%) |
| 7 | `reinstatement_count` | Integer | Number of reinstatements available (ignored for proportional) |
| 8 | `reinstatement_prem` | Number | Reinstatement premium as proportion of recovery (ignored for proportional) |

**Contract Type Details:**

* **PROP (Proportional):** Shares losses proportionally up to a maximum per event if specified
  * Uses: `prop`, `max_event`
  * Ignores: `excess`, `layer_size`, `reinstatement_count`, `reinstatement_prem`
  
* **XOL (Excess of Loss):** Responds to losses exceeding the excess point up to the layer size
  * Uses: All columns
  * Calculates recoveries after applying excess and within layer limits
  * Tracks cumulative recoveries across events for capacity exhaustion
  * Applies reinstatement premiums when there is a claim

**Important Notes:**
* Blank rows are ignored but should be avoided as they increase runtime

### Counterparty Allocation Data (`vCounterparty`)

The counterparty input range must contain the following columns:

| Column Name | Type | Description |
| --- | --- | --- |
| `contract_id` | Text | Contract identifier (matches `contract_id` in vContract) |
| `counterparty_id` | Text | Unique reinsurer/counterparty identifier |
| `share` | Number | This counterparty's share of the contract (as decimal, e.g., 0.4 for 40%) |

**Share Allocation:**
* Multiple rows can exist for the same `contract_id` if the contract is shared between multiple reinsurers
* The sum of `share` values for a given `contract_id` should sum to 100% if the contarct is fully placed.
* Example: If a contract is 80% placed with two reinsurers:
  * Row 1: contract_id="QS_Motor", counterparty_id="Reinsurer_A", share=0.5
  * Row 2: contract_id="QS_Motor", counterparty_id="Reinsurer_B", share=0.3
  * Total ceded: 0.5 + 0.3 = 0.8 (80%)
  
**Note:** The function calculates each counterparty's proportional share of all recovery components (theoretical recovery, actual recovery, reinstatement premium) based on their `share` value relative to the total ceded amount.

### Programme Structure Matrix (`vProgramme`)

The programme structure defines which loss structures flow through which contract layers. The matrix structure allows for contracts to be shared across different loss structures. The function aggregates the losses across the different structures and then the recoveries are proportionately split across the different loss structures.

**Layout:**
* **First row:** Header with structure names in columns (e.g., "motor", "property", "liability")
* **First column:** Contract IDs in rows (matching `contract_id` from vContract)
* **Cell values:** Layer level indicators (1, 2, 3, ...) or 0/blank for not applicable

**Layer Level Interpretation:**
* **Value = 0 or blank:** This structure does not use this contract
* **Value = 1:** This structure uses this contract as the first layer
* **Value = 2:** This structure uses this contract as the second layer (after layer 1 has responded)
* **Value = 3+:** Higher layers that respond after all prior layers

Each time the layer increases in vlaue the losses are netted down. If contracts are applied at the same 'layer level' then the contarcts are assumed to apply to the same gross loss - even when one contract is below another. The actual vaalue of the layer size is not important - only the increasing layer size value.

**Example Programme Matrix:**

```
              motor  property  liability
contract_id    
QS_All          1        1         1      ← All structures use this as layer 1
XOL_Motor_1     2        0         0      ← Only motor uses this as layer 2  
XOL_Motor_2     2        0         0      ← Only motor uses this as layer 2
XOL_Property    3        3         0      ← Motor and property use this as layers 3 and 2 respectively
XOL_Casualty    0        0         4      ← Only liability uses this as layer 2
```

**Programme Flow:**
1. Gross losses for each structure are presented to the first layer of contracts.
2. Each time the layer increases, net losses are presented to the new layer.
3. This continues through all layers in sequence
4. Within each layer, the contract responds according to its terms (proportional or XOL)

**Important Behavior:**
* When a structure moves from one layer to the next (e.g., layer level changes from 1 to 2), the gross loss for that structure is updated to equal the net loss after the previous layer
* Contracts at the same layer level for a structure are applied to the same gross loss amount
* Different structures can be at different layers simultaneously (horizontal layering)

### Loss Event Data (`vNameLoss` ParamArray)

Loss events are provided as alternating pairs of event names and loss arrays:

**Pattern:** `EventName1, LossArray1, EventName2, LossArray2, ...`

**Event Name (String):**
* Descriptive name for the event group (e.g., "EQ", "Storm", "Flood")
* Used for identification in output results
* The event name must be unique for a function call.

**Loss Array (Range):**
* **First row:** Header row with structure names (must match programme structure columns)
* **Subsequent rows:** Individual loss occurrences (events)
* **Special column `__overall__`:** Optional column containing the diversified total loss across all structures
  * If present, individual structure losses are scaled proportionally to match this total
  * If absent, the sum of individual structure losses is used as the total

**Example Loss Array:**

```
        motor    property  liability  __overall__
Event1  100000   150000    50000     250000     ← Structures sum to 300k but overall is 250k (diversification)
Event2  200000   100000    75000     325000     ← Structures sum to 375k but overall is 325k
Event3  50000    200000    100000    300000     ← Structures sum to 350k but overall is 300k
```

**Diversification Behavior:**
* When `__overall__` is present and differs from the sum of structures, the function scales each structure's loss proportionally
* Example from Event1 above: Scale factor = 250000 / 300000 = 0.8333
  * motor_scaled = 100000 × 0.8333 = 83,333
  * property_scaled = 150000 × 0.8333 = 125,000
  * liability_scaled = 50000 × 0.8333 = 41,667

**Multiple Event Groups:**
* Events within the same event group (same event name) share contract capacity
* Events in different event groups reset contract capacity (vertical events)
* Example:
  ```excel
  =Recoveries(Contracts, Counterparties, Programme, 
              "EQ", EQ_Losses,       ← Three EQ events share capacity
              "Storm", Storm_Losses, ← Storm events reset capacity
              "Flood", Flood_Losses) ← Flood events reset capacity
  ```

## Recovery Calculation Logic

### Calculation Flow

For each loss event, the function:

1. **Applies diversification** (if `__overall__` column present)
2. **Works through programme layers** from top to bottom
3. **For each active contract at each layer:**
   * Presents the (diversified) gross loss for applicable structures
   * Calculates theoretical recovery (before limits)
   * Calculates actual recovery (after capacity/limit checks)
   * Calculates reinstatement premium (for XOL contracts)
   * Calculates net recovery (actual - reinstatement)
   * Allocates all components to counterparties proportionally
   * Nets down the loss for next layer based on the theoretical recovery

### Proportional Contract Calculation

For a proportional contract:

1. **Theoretical Recovery** = Loss × Proportion
2. **Actual Recovery** = Min(Loss, MaxEvent) × Proportion × Ceded
   * MaxEvent is per-event limit (if specified)
   * Ceded is sum of counterparty shares
3. **Reinstatement** = 0 (no reinstatements on proportional)
4. **Net Recovery** = Actual Recovery

### XOL Contract Calculation

For an excess of loss contract:

1. **Theoretical Recovery** = Min(Max(Loss - Excess, 0), LayerSize) × Proportion
2. **Check Capacity Exhaustion:**
   * Total available = LayerSize × (1 + ReinstatementCount)
   * If cumulative recoveries would exceed capacity, reduce actual recovery
3. **Actual Recovery** = Theoretical Recovery (after capacity check) × Ceded
4. **Reinstatement Premium:**
   * Amount = Actual Recovery × ReinstatementPremium
   * Check against reinstatement limit (LayerSize × ReinstatementCount × ReinstatementPremium)
   * If would exceed limit, reduce reinstatement premium charged
5. **Net Recovery** = Actual Recovery - Reinstatement Premium
6. **Update Cumulative Trackers:**
   * CumulativeActualRecovery += Actual Recovery
   * CumulativeReinstatement += Reinstatement Premium

**Capacity Tracking:**
* Cumulative recoveries track across all events in the same event group
* Resets to zero when starting a new event group
* Example: XOL 500 xs 500 with 1 reinstatement
  * Total capacity = 500 × (1 + 1) = 1,000
  * Event 1: Loss = 700, Recovery = 200 (700 - 500, capped at layer size 500... wait, this should be 200)
  * Event 2: Loss = 1,200, Recovery = 500 (1,200 - 500 = 700, but only 500 layer available)
  * Event 3: Loss = 900, Recovery = 300 (900 - 500 = 400, but only 300 capacity remaining: 1,000 - 200 - 500 = 300)

## Function Output

`Recoveries` returns a table with the following column structure:

| Column | Description |
| --- | --- |
| `event_name` | Event group identifier (from vNameLoss parameter) |
| `contract_id` | Contract identifier |
| `structure` | Loss structure name (from programme matrix columns) |
| `loss_presented` | Amount of loss presented to this contract for this structure |
| `theo_recoveries` | Theoretical recovery before any limits (contract section) |
| `actual_recoveries` | Actual recovery after applying limits (contract section) |
| `reinstatement` | Reinstatement premium charged (contract section) |
| `net_recoveries` | Net recovery after reinstatement (contract section) |
| `event` | Event number within the event group (event section) |
| `theo_recoveries` | Theoretical recovery for this event number (event section) |
| `actual_recoveries` | Actual recovery for this event number (event section) |
| `reinstatement` | Reinstatement premium for this event number (event section) |
| `counterparty` | Counterparty identifier (counterparty section) |
| `recovery` | Net recovery allocated to this counterparty (counterparty section) |

### Understanding Output Structure

The output contains three distinct sections per event group:

1. **Contract Section** (columns 2-8):
   * One row per unique combination of (event_name, contract_id, structure)
   * Shows how each contract responded to each structure's losses
   * Contains: contract_id, structure, loss_presented, theo_recoveries, actual_recoveries, reinstatement, net_recoveries

2. **Event Section** (columns 9-12):
   * One row per unique combination of (event_name, event_number)
   * Shows total recoveries aggregated across all structures and contracts for each loss occurrence
   * Contains: event (number), theo_recoveries, actual_recoveries, reinstatement

3. **Counterparty Section** (columns 13-14):
   * One row per unique combination of (event_name, counterparty_id)
   * Shows total net recoveries allocated to each reinsurer across all contracts and structures
   * Contains: counterparty, recovery

### Sample Output

```
event_name | contract_id  | structure | loss_presented | theo_recoveries | actual_recoveries | reinstatement | net_recoveries | event | theo_recoveries | actual_recoveries | reinstatement | counterparty | recovery
-----------|--------------|-----------|----------------|-----------------|-------------------|---------------|----------------|-------|-----------------|-------------------|---------------|--------------|----------
EQ         | QS_Motor     | motor     | 83333          | 41667           | 41667             | 0             | 41667          |       |                 |                   |               |              |
EQ         | QS_Property  | property  | 125000         | 62500           | 62500             | 0             | 62500          |       |                 |                   |               |              |
EQ         | XOL_Motor_1  | motor     | 41667          | 0               | 0                 | 0             | 0              |       |                 |                   |               |              |
EQ         |              |           |                |                 |                   |               |                | 0     | 104167          | 104167            | 0             |              |
EQ         |              |           |                |                 |                   |               |                |       |                 |                   |               | Reinsurer_A  | 62500
EQ         |              |           |                |                 |                   |               |                |       |                 |                   |               | Reinsurer_B  | 41667
```

**Reading the Output:**
* **Rows 1-3:** Contract section showing which contracts responded to which structures
* **Row 4:** Event section showing total recoveries for event 0 (the first event in the EQ group)
* **Rows 5-6:** Counterparty section showing how recoveries are allocated between reinsurers

## Usage Examples

### Example 1: Basic Single Event

**Excel Formula:**

```excel
=Recoveries(
    tContracts[#All],
    tCounterparties[#All],
    rProgramme,
    "EQ", tEQ_Losses[#All]
)
```

**Setup:**
* `tContracts` - Table with contract terms
* `tCounterparties` - Table with counterparty allocations
* `rProgramme` - Named range containing programme structure matrix
* `tEQ_Losses` - Table with earthquake loss scenarios

**Output:** Returns contract-level, event-level, and counterparty-level breakdowns for all earthquake events.

### Example 2: Multiple Event Groups

**Excel Formula:**

```excel
=Recoveries(
    Contracts!$A$1:$H$20,
    Counterparties!$A$1:$C$50,
    Programme!$A$1:$E$15,
    "EQ", Losses!$A$1:$D$4,
    "Storm", Losses!$F$1:$I$2,
    "Flood", Losses!$K$1:$N$2
)
```

**Behavior:**
* Earthquake events (3 occurrences) share contract capacity
* Storm events (2 occurrences) reset capacity and share among themselves
* Flood events (1 occurrence) reset capacity again

### Example 3: Practical Worksheet Layout

**Sheet: setup (Contract and Counterparty Data)**

```
Contracts Table (A1:H20):
contract_id  | contract_type | excess | layer_size | max_event | prop | reinstatement_count | reinstatement_prem
QS_All       | PROP          | 0      | 0          | NULL      | 0.25 | 0                   | 0
XOL_Motor_1  | XOL           | 500000 | 500000     | NULL      | 1.0  | 2                   | 0.1
XOL_Property | XOL           | 250000 | 1000000    | NULL      | 1.0  | 1                   | 0.075

Counterparties Table (A25:C50):
contract_id  | counterparty_id | share
QS_All       | Reinsurer_A     | 0.6
QS_All       | Reinsurer_B     | 0.4
XOL_Motor_1  | Reinsurer_A     | 0.5
XOL_Motor_1  | Reinsurer_C     | 0.5
```

**Sheet: programme (Programme Structure)**

```
Programme Matrix (A1:D10):
               motor    property  liability
contract_id
QS_All         1        1         1
XOL_Motor_1    2        0         0
XOL_Motor_2    3        0         0
XOL_Property   0        2         2
```

**Sheet: losses (Loss Scenarios)**

```
EQ Losses (A1:E4):
        motor    property  liability  __overall__
Event0  500000   750000    250000     1350000
Event1  1200000  600000    450000     2050000
Event2  300000   1100000   600000     1800000

Storm Losses (A10:D12):
        motor    property  liability
Event0  250000   400000    150000
Event1  600000   500000    200000
```

**Sheet: results (Recovery Calculation)**

```
Cell A1: =Recoveries(setup!$A$1:$H$20, setup!$A$25:$C$50, programme!$A$1:$D$10, "EQ", losses!$A$1:$E$4, "Storm", losses!$A$10:$D$12)
```

The result automatically spills into adjacent cells creating a comprehensive recovery analysis.

### Example 4: Filtering Results in Excel

Extract specific sections using FILTER and CHOOSECOLS:

**Get only contract-level results for a specific event:**

```excel
=LET(
    recoveries, Recoveries(tContracts[#All], tCounterparties[#All], rProgramme, "EQ", tLosses[#All]),
    FILTER(recoveries, 
        (CHOOSECOLS(recoveries,1)="EQ") *
        (CHOOSECOLS(recoveries,2)<>""))
)
```

**Get counterparty exposure summary:**

```excel
=LET(
    recoveries, Recoveries(tContracts[#All], tCounterparties[#All], rProgramme, "EQ", tLosses[#All]),
    FILTER(recoveries, CHOOSECOLS(recoveries,13)<>"")
)
```

**Summarize total recoveries by contract:**

```excel
=PIVOTBY(
    FILTER(Recoveries(...), CHOOSECOLS(...,2)<>""),
    [2],  ← Group by contract_id
    [8],  ← Sum net_recoveries
    SUM
)
```

### Example 5: VBA Usage (Advanced)

While Recoveries is primarily designed as a UDF, it can be called from VBA:

```vba
Sub CalculateRecoveries()
    Dim wsSetup As Worksheet
    Dim wsProgramme As Worksheet
    Dim wsLosses As Worksheet
    Dim wsResults As Worksheet
    Dim result As Variant
    
    Set wsSetup = ThisWorkbook.Sheets("setup")
    Set wsProgramme = ThisWorkbook.Sheets("programme")
    Set wsLosses = ThisWorkbook.Sheets("losses")
    Set wsResults = ThisWorkbook.Sheets("results")
    
    ' Call function with multiple event groups
    result = Recoveries( _
        wsSetup.Range("A1:H20"), _
        wsSetup.Range("A25:C50"), _
        wsProgramme.Range("A1:D10"), _
        "EQ", wsLosses.Range("A1:E4"), _
        "Storm", wsLosses.Range("A10:D12") _
    )
    
    ' Output results
    If Not IsError(result) Then
        wsResults.Range("A1").Resize(UBound(result, 1) + 1, UBound(result, 2)).Value = result
    Else
        MsgBox "Error in Recoveries calculation", vbCritical
    End If
End Sub
```

## Error Handling

The function returns `CVErr(xlErrValue)` if it encounters an error. Common error scenarios include:

* **Missing Required Columns:** Input ranges missing required columns (e.g., contract_id, contract_type)
* **Invalid Contract Type:** Contract type not "XOL" or "PROP"
* **Mismatched IDs:** contract_id in programme or counterparty tables not found in contract table
* **Mismatched Structures:** Structure names in programme matrix don't match loss array column headers
* **Invalid ParamArray:** Odd number of parameters in vNameLoss (must be pairs of name and loss array)
* **Data Type Errors:** Non-numeric values in numeric columns
* **Invalid Layer Levels:** Non-integer or negative values in programme matrix

### Error Logging

Errors are logged to an internal error log. When an error occurs:

1. Check that all required columns are present in the correct order
2. Verify column headers match expected names (case-insensitive)
3. Confirm contract_id values are consistent across all input ranges
4. Ensure structure names in programme matrix match loss array headers
5. Validate that contract_type values are "XOL" or "PROP"
6. Verify vNameLoss has an even number of parameters (name/array pairs)

## Performance Considerations

* **Large Programmes:** Many contracts and structures increase calculation time
* **Multiple Events:** More events per event group increases complexity (capacity tracking)
* **Counterparty Count:** More counterparties per contract increases allocation overhead
* **Event Groups:** Each additional event group requires resetting cumulative trackers
* **Dynamic Arrays:** The function returns a dynamic array in Excel - ensure sufficient empty cells are available

**Optimization Tips:**
* Remove blank rows from input tables
* Use named ranges or table references for maintainability
* Consider splitting very large analyses into multiple workbooks
* Use Excel's calculation mode = Manual when making multiple input changes

## Known Limitations

1. **No Aggregate Deductibles:** The function does not support aggregate deductibles that span multiple events
2. **Simple Reinstatement Logic:** Reinstatement premium calculation uses a fixed proportion - does not support sliding scale or pro-rata reinstatements
3. **No Loss Occurrence Deductibles:** Individual loss events cannot have their own deductibles separate from contract excess points
4. **Fixed Programme Structure:** The programme matrix must be defined upfront - cannot dynamically change based on loss amounts
5. **Linear Layering:** Contracts must form clear layers - complex arrangements with multiple simultaneous layers responding to portions of losses are not supported

## Technical Notes

### Architecture

The refactored implementation uses an event-first architecture:

* **clsLossEvent:** Represents each loss presentation to a contract
  * Stores all recovery statistics (loss, theoretical, actual, reinstatement, net)
  * Contains counterparty breakdown collection
  * Immediate allocation eliminates separate recovery phase
  
* **clsCounterpartyRecovery:** Lightweight storage for counterparty portions
  * Stores one counterparty's portion of a loss event
  * All statistics pre-allocated from parent clsLossEvent

* **clsContract:** Simplified to calculation logic only
  * No redundant total tracking
  * Minimal cumulative tracking for capacity exhaustion
  * Clean separation of concerns

This architecture provides:
* Single source of truth (clsLossEvent)
* One-pass allocation (no separate step)
* Direct access to any dimension
* Natural audit trail from loss to recovery

## Version History

| Version | Date | Changes |
| --- | --- | --- |
| 0.1.0 | 24 January 2026 | Initial refactored release with event-first architecture, improved performance (O(N+M) contract loading), and enhanced output structure |

## Contributing

Please see the main [Magnus repository](https://github.com/clive-africa/magnus) for contribution guidelines.

For detailed technical documentation, see the implementation files:
* `clsLossEvent.cls` - Loss event class
* `clsCounterpartyRecovery.cls` - Counterparty allocation class
* `clsContract_refactored.cls` - Contract calculation logic
* `mReinsurance_refactored.bas` - Main calculation module

## Copyright

Copyright 2025 Clive Hogarth

Licensed under the Apache License, Version 2.0 (the "License");
you may not use this file except in compliance with the License.
You may obtain a copy of the License at

```
http://www.apache.org/licenses/LICENSE-2.0
```

Unless required by applicable law or agreed to in writing, software
distributed under the License is distributed on an "AS IS" BASIS,
WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
See the License for the specific language governing permissions and
limitations under the License.
