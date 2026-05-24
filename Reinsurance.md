# Reinsurance Recoveries

The `Recoveries` function calculates reinsurance recoveries for a programme of contracts applied to loss events. It implements a multi-layer reinsurance programme with full support for:

* Proportional and Excess of Loss (XOL) contracts
* Multi-layer programme structures with cascading recoveries
* Reinstatement premiums and capacity exhaustion tracking
* Counterparty share allocation
* Multiple event groups with horizontal exhaustion
* Event limits

## Quick Start

Recoveries is designed to be used as a User Defined Function (UDF) directly in Excel worksheets. The simplest use requires:

1. **Contracts:** A table of every reinsurance contract with the various contract details
2. **Counterparties:** A table linking each contract to its reinsurers and their respective shares.
3. **Programme Matrix:** A two-dimensional matrix mapping each contract to each loss structure, with values that define the sequence of application.
4. **Loss Events:** One or more named event groups, each containing a table of losses by structure.


**Basic Excel Formula:**

```excel
=Recoveries(tContracts[#All], tCounterparties[#All], tProgramme[#All], "EQ", tEarthquake[#All])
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

**Column Header Matching:** All column headers are converted to lowercase for comparison, so "CONTRACT_ID", "Contract_Id", and "contract_id" are all valid. The exact order doesn't matter either.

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

### Counterparty Allocation Data (`vCounterparty`)

The counterparty input range must contain the following columns:

| Column Name | Type | Description |
| --- | --- | --- |
| `contract_id` | Text | Contract identifier (matches `contract_id` in vContract) |
| `counterparty_id` | Text | Unique reinsurer/counterparty identifier |
| `share` | Number | This counterparty's share of the contract (as decimal, e.g., 0.4 for 40%) |

**Share Allocation:**
* Multiple rows can exist for the same `contract_id` if the contract is shared between multiple reinsurers
* The sum of `share` values for a given `contract_id` should sum to 100% if the contract is fully placed.
* Example: If an 80% proportional quota share contract is fully placed, the cessions shoudl still add to 100%.
  
### Programme Structure Matrix (`vProgramme`)

The programme structure defines which loss structures flow through which contract layers. The matrix structure allows for contracts to be shared across different loss structures. The function aggregates the losses across the different structures and then the recoveries are proportionately split across the different loss structures.

**Layout:**
* **First row:** Header with structure names in columns (e.g., "motor", "property", "liability")
* **First column:** Contract IDs in rows (matching `contract_id` from vContract)
* **Cell values:** Layer level indicators (1, 2, 3, ...) or 0/blank for not applicable

**Layer Level Interpretation:**
* **Value <= 0 or blank:** This structure does not use this contract
* **Value = 1:** This structure uses this contract as the first layer
* **Value = 2:** This structure uses this contract as the second layer (after layer 1 has responded)
* **Value = 3+:** Higher layers that respond after all prior layers

Each time the layer increases in value the losses are netted down. If contracts are applied at the same 'layer level' then the contarcts are assumed to apply to the same gross loss - even when one contract is below another. The actual vaalue of the layer size is not important - only the increasing layer size value.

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
* The only exception is when an event limit is used. This immediately reduces all losses at that point.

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
  * If absent, the sum of individual structure losses is used as the total.
* If a particular structure doesn't have any reinsurance the name '__blank__' should be used.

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

1. **Theoretical Recovery** = Min(Loss, MaxEvent) × Proportion
   * MaxEvent is per-event limit (if specified)
2. **Actual Recovery** = Min(Loss, MaxEvent) × Proportion × Ceded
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
  * Event 1: Loss = 700, Recovery = 200 (700 - 500)
  * Event 2: Loss = 1,200, Recovery = 500 (Min(1,200 - 500,500) = 500)
  * Event 3: Loss = 900, Recovery = 300 ((Min(900 - 500,500) = 400 but reduced by 100 as we exceeded capacity)

**Important:** The function assumes partial reinstatements are allowed.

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
event_name | contract_id | structure | loss_presented | theo_recoveries | actual_recoveries | reinstatement | net_recoveries | event | theo_recoveries | actual_recoveries | reinstatement | counterparty | recovery
-----------|-------------|-----------|---------------:|----------------:|------------------:|--------------:|---------------:|------:|----------------:|------------------:|--------------:|--------------|--------:
f_flood    | prop        | property  |      6,613,304 |       3,306,652 |         3,141,320 |             - |      3,141,320 |     1 |       9,218,958 |         8,653,625 |     1,036,489 |              |
f_flood    | xol_1       | motor     |      3,258,235 |         992,625 |           794,100 |       238,230 |        555,870 |       |                 |                   |               |              |
f_flood    | xol_1       | property  |      3,306,652 |       1,007,375 |           805,900 |       241,770 |        564,130 |       |                 |                   |               |              |
f_flood    | xol_2       | motor     |      3,258,235 |         992,625 |           992,625 |       198,525 |        794,100 |       |                 |                   |               |              |
f_flood    | xol_2       | property  |      3,306,652 |       1,007,375 |         1,007,375 |       201,475 |        805,900 |       |                 |                   |               |              |
f_flood    | xol_3       | motor     |      3,258,235 |         776,673 |           776,673 |        77,667 |        699,005 |       |                 |                   |               |              |
f_flood    | xol_3       | property  |      3,306,652 |         788,214 |           788,214 |        78,821 |        709,393 |       |                 |                   |               |              |
f_flood    | later_prop  | motor     |        496,312 |         347,419 |           347,419 |             - |        347,419 |       |                 |                   |               |              |
f_flood    |             |           |                |                 |                   |               |                |       |                 |                   |               | G            |  280,000
f_flood    |             |           |                |                 |                   |               |                |       |                 |                   |               | C            |1,060,000
f_flood    |             |           |                |                 |                   |               |                |       |                 |                   |               | H            |  480,000
f_flood    |             |           |                |                 |                   |               |                |       |                 |                   |               | B            |  701,680
f_flood    |             |           |                |                 |                   |               |                |       |                 |                   |               | D            |  704,199
f_flood    |             |           |                |                 |                   |               |                |       |                 |                   |               | I            |  422,519
f_flood    |             |           |                |                 |                   |               |                |       |                 |                   |               | A            |3,968,738

```
**Reading the Output:**
* **Rows 1-8:** Contract section showing which contracts responded to which structures
* **Row 9-12:** Event section showing total recoveries for event 0 (the first event in the EQ group)
* **Rows 13-14:** Counterparty section showing how recoveries are allocated between reinsurers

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
* `tContracts` - Table with contract detail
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
    "Horizontal", Losses!$A$1:$D$5,
    "Storm", Losses!$F$1:$I$2,
    "Flood", Losses!$K$1:$N$2
)
```

**Behavior:**
* Horizontal events (4 occurrences) share contract capacity
* Storm events (1 occurrences) reset capacity and share among themselves
* Flood events (1 occurrence) reset capacity again

### Example 3: Practical Worksheet Layout

**Sheet: reinsurance_setup (Contract, Counterparty and Programme Data)**

**Contracts Table (B7:I15):**
```
contract_id  | contract_type | excess     | layer_size  | max_event   | prop | reinstatement_count | reinstatement_prem
-------------|---------------|------------|-------------|-------------|------|---------------------|-------------------
prop         | PROP          |            |             | 500,000,000 | 50%  |                     |
xol_1        | XOL           | 1,000,000  | 2,000,000   | 30,000,000  | 100% | 5                   | 30%
xol_2        | XOL           | 3,000,000  | 2,000,000   |             | 100% | 3                   | 20%
xol_3        | XOL           | 5,000,000  | 5,000,000   |             | 100% | 3                   | 10%
xol_4        | XOL           | 10,000,000 | 10,000,000  |             | 100% | 1                   | 5%
xol_5        | XOL           | 20,000,000 | 10,000,000  |             | 100% | 1                   | 1%
later_prop   | PROP          |            |             | 5,000,000   | 70%  |                     |
xol_6        | XOL           | 99,000     | 1,000       |             | 100% | 0                   | 0%
```

**Counterparty Table (K7:M27):**
```
contract_id  | counterparty_id | share
-------------|-----------------|------
later_prop   | A               | 100%
prop         | A               | 95%
xol_1        | B               | 30%
xol_1        | C               | 30%
xol_1        | G               | 20%
xol_2        | A               | 30%
xol_2        | C               | 40%
xol_2        | H               | 30%
xol_3        | B               | 20%
xol_3        | D               | 50%
xol_3        | I               | 30%
xol_4        | A               | 10%
xol_4        | C               | 20%
xol_4        | E               | 70%
xol_5        | B               | 25%
xol_5        | F               | 40%
xol_5        | A               | 35%
xol_6        | A               | 33.3%
xol_6        | B               | 33.3%
xol_6        | C               | 33.3%
```

**Programme Matrix (O7:S15):**
```
contract_id  | motor | property | liability | misc
-------------|-------|----------|-----------|-----
prop         |       | 1        |           |
xol_1        | 2     | 2        | 2         | 1
xol_2        | 2     | 2        | 2         | 1
xol_3        | 2     | 2        | 2         | 1
xol_4        | 2     | 2        | 2         | 1
xol_5        | 2     | 2        |           | 1
later_prop   | 3     |          |           |
xol_6        |       |          |           |

```

**Sheet: reinsurance (Losses)**


**EQ Losses (B7:E8):**
```

event_name | __overall__  | motor      | property
-----------|--------------|------------|----------
eq         | 48,263,134   | 22,629,264 | 25,633,871

```
**Flood Losses (B10:E11):**
```

event_name | __overall__  | motor      | property
-----------|--------------|------------|----------
f_flood    | 9,871,539    | 3,258,235  | 6,613,304
```

**Horizontal Losses (B13:E17):**
```
event_name | __overall__  | motor      | property
-----------|--------------|------------|----------
horizontal | 48,263,134   | 22,629,264 | 25,633,871
           | 4,935,770    | 1,629,117  | 3,306,652
           | 74,036,544   | 24,436,760 | 49,599,784
           | 4,935,770    | 1,629,117  | 3,306,652
```

**Sheet: reinsurance (Recovery Calculation)**

```
Cell G7: =recoveries(tContract[#All],tCounterparty[#All],tProgramme[#All],B8,tEarthquake[#All],B11,C10:E11,B14,C13:E17)
```

The result automatically spills into adjacent cells creating a comprehensive recovery analysis.

### Example 4: Filtering Results in Excel

Extract specific sections using FILTER and CHOOSECOLS:

**Get only contract-level results for a specific event:**

```excel
=LET(
    recoveries, G7#,
    headings,INDEX(recoveries,1,0),
    data,
    FILTER(recoveries,
        (CHOOSECOLS(recoveries,1)="EQ") *
        (CHOOSECOLS(recoveries,2)<>"")),
    VSTACK(headings,data)
)
```
**Summarize total recoveries by counterparty:**

```excel
=PIVOTBY(
    FILTER(CHOOSECOLS(G7#,13), CHOOSECOLS(G7#,13)<>""),
    ,
    FILTER(CHOOSECOLS(G7#,14), CHOOSECOLS(G7#,13)<>""),
    SUM
)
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

Errors are logged to an internal error log but that i still being developed.

Some common fixes when an error occurs:

1. Check that all required columns are present in the correct order
2. Verify column headers match expected names (case-insensitive)
3. Confirm contract_id values are consistent across all input ranges
4. Ensure structure names in programme matrix match loss array headers
5. Validate that contract_type values are "XOL" or "PROP"
6. Verify vNameLoss has an even number of parameters (name/array pairs)

## Optimization Tips
* Remove blank rows from input tables
* Use named ranges or table references for maintainability

## Warnings and Known Limitations

### Data Quality Warnings

#### Mismatched Structure Names Produce Silent Zeros
If a structure name in the programme matrix does not exactly match a column header
in the loss array, the function will not raise an error. That structure will simply
return zero recoveries. This is the most common source of unexpected results.

**Example:** Programme matrix has column `"motor_tpwbi"` but loss array header is
`"motor"` — the contract layer will silently be skipped.

Always verify structure names match exactly, including case, spacing, and underscores.

#### Contracts Without Programme Entries Are Silently Ignored
A contract defined in `vContract` but with no entries (or only zeros) in the
programme matrix will never be triggered. No error or warning is raised. In the
example data above, `xol_6` has no programme assignments and will never produce
a recovery.

#### Partly Placed Contracts and Tower Netting
When a contract is not fully placed (i.e., the sum of counterparty shares is less
than 100%), netting down to the next layer uses the **theoretical** (pre-placement)
recovery, not the **actual placed** recovery. This means the layer above sees a
net position as if the contract was fully placed, even when it is not.

**Example:** A 50 xs 50 XOL that is only 80% placed responds to a loss of 120:
- Theoretical recovery: 50 (the full layer)
- Actual recovery: 40 (80% placed)
- The next layer receives a net loss of 70 (120 - 50), not 80 (120 - 40)

This is consistent with how reinsurance towers are typically modelled (the risk
is ceded regardless of placement), but it may not match every user's expectation.
The `prop` contract in the example data is only 95% placed and exhibits this
behaviour.

### Structural Limitations

#### No Aggregate Deductibles or Stop Losses
Aggregate deductibles, aggregate limits, or stop loss structures are not supported.

#### Reinstatement Premiums Are Always Proportional
Reinstatement premium is calculated as a fixed proportion of each recovery. The function does not support sliding scale, pro-rata, ect reinstatements.

#### Linear Layering Only
The programme matrix assumes contracts form clear sequential layers. Structures
where multiple contracts respond simultaneously to different portions of the same
loss cannot always represented accurately.

### Usage Warnings

#### Event Names Must Be Unique Across the Entire Function Call
All event group names passed in the `ParamArray` must be unique within a single
`Recoveries` call. A duplicated name will raise an error. If you need to model
the same peril twice with different assumptions, use distinct names
(e.g., `"EQ_base"` and `"EQ_stress"`).

#### The `¦` Character and Reserved Words Cannot Appear in Input Data
The pipe character `¦` is used as an internal delimiter and will cause an error
if it appears in any input field. The strings `__overall__` and `__blank__` are
reserved structure names and will be silently skipped if used as actual structure
names in the programme matrix.

#### Output Row Structure Can Be Unintuitive to Parse Programmatically
The three output sections (contract, event, counterparty) share the same row
space per event group and are interleaved — they are not presented as sequential
blocks. The number of output rows per event group equals the *maximum* of the
three section sizes, not their sum. Rows in the shorter sections will have blank
cells in the columns belonging to the other sections.

When filtering results in Excel, always filter by a non-blank value in the
relevant column rather than by row position.


## Module and Class Responsibilities

**`mReinsurance`** — Orchestration only
- Converts Range inputs to arrays and manages the ParamArray interface
- Drives the event group loop and resets contract state between groups
- Applies diversification scaling before presenting losses to the programme
- Applies the MaxEvent cap at the aggregate level across structures before
  calling contract calculation
- Assembles output by grouping events, aggregating into three sections, and
  writing to the output array

**`clsContract`** — Contract terms and calculation logic only
- Stores contract terms: type, excess, layer size, proportion, reinstatements,
  and counterparty placements
- `PopulateAll` uses a two-pass approach (contracts then counterparties) to
  avoid O(contracts × counterparties) nested iteration
- `CalcRecovery` routes to proportional or XOL logic and exposes four result
  properties: `TheoreticalRecovery`, `ActualRecovery`, `Reinstatement`,
  `NetRecovery`
- Maintains cumulative XOL capacity tracking (`CumulativeActualRecovery`,
  `CumulativeReinstatement`) across occurrences within an event group;
  `ResetCumulative` is called by `mReinsurance` between event groups
- Does **not** store per-event history; `clsLossEvent` owns that responsibility

**`clsLossEvent`** — Per-occurrence recovery record
- Created once per structure per active contract layer per occurrence
- Stores the full recovery breakdown: loss presented, theoretical, actual,
  reinstatement, and net recovery, all attributed to the specific structure
- Holds a reference to the parent `clsContract` (for contract ID and terms)
- `AllocateToCounterparties` is called immediately on creation, populating
  `CounterpartyRecoveries` in the same step — no separate allocation pass
  is required

**`clsCounterpartyRecovery`** — Counterparty net recovery record
- Lightweight object storing one counterparty's net recovery for one event
- Only net recovery is stored at this level; theoretical and actual are
  contract-level concepts not meaningful per counterparty

**`clsPos`** — General-purpose structure holder (internal)
- Used within `mReinsurance` to hold loss structure values during programme
  application (`Key` = structure name, `Value` = loss amount, `Include` =
  flag for whether the structure is active at the current layer)
- `Include` is reset at the start of each programme layer row to prevent
  stale flags from prior layers persisting

**`clsValue`** — Named share holder (internal to `clsContract`)
- Stores one counterparty's share within a contract
- Used to calculate each counterparty's proportion of total placement for
  recovery attribution and `GetCounterpartyShare` lookups

For detailed technical documentation, see the implementation files.

## Version History

| Version | Date | Changes |
| --- | --- | --- |
| 0.2.0 | 20 January 2026 | Initial refactored release.|
| 0.2.1 | 22 May 2026 | Reworked some of the code, bug fixes, improved the documentation in VBA.|


## Contributing

Please see the main [Magnus repository](https://github.com/clive-africa/magnus) for contribution guidelines.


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
