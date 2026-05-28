# Natural Catastrophe Risk

The `NatCatRisk` function calculates the SAM standard formula natural catastrophe
risk capital charge for South African non-life insurers. It covers earthquake, hail,
and horizontal (multi-event) perils based on sum insured exposures assigned to
geographic zones.

**Gross vs Net:**
Without the optional reinsurance arguments (`vContract`, `vCounterparty`,
`vProgramme`) the function returns **gross capital charges only**. When those
arguments are supplied it returns both **gross and net charges**, together with
the recovery attributed to each reinsurance structure and each counterparty.
This makes it straightforward to calculate the reinsurance benefit for the
NatCat module in a single call.

## Quick Start

`NatCatRisk` is designed to be used as a User Defined Function (UDF) directly
in Excel worksheets.

**Gross only (no reinsurance):**

```
=NatCatRisk(tExposure[#All], 2)
```

**Gross and net (with reinsurance):**

```
=NatCatRisk(tExposure[#All], 2, 7, 1,
            tContracts[#All], tCounterparties[#All], rProgramme)
```

Both formulas return a dynamic array that spills into adjacent cells. Each row
in the output represents one peril/level/structure combination.

## Function Signature

```vb
Public Function NatCatRisk(
    vData              As Variant,
    Optional LevelCount             As Long = 0,
    Optional lDefaultHailZone       As Long = 7,
    Optional lDefaultEarthquakeZone As Long = 1,
    Optional vContract     As Variant = Null,
    Optional vCounterparty As Variant = Null,
    Optional vProgramme    As Variant = Null
) As Variant
```

## Parameters

|Parameter               |Type           |Required      |Description                                                                                                   |
|------------------------|---------------|--------------|--------------------------------------------------------------------------------------------------------------|
|`vData`                 |Variant (Range)|Yes           |Exposure data. One row per policy or aggregation cell. See [Input Data Structure](#input-data-structure).     |
|`LevelCount`            |Long           |No (default 0)|Number of `level_` grouping columns to include in the output. 0 returns only the `__overall__` view.          |
|`lDefaultHailZone`      |Long           |No (default 7)|Zone applied when a postal code cannot be mapped to a zone. Zone 7 is the highest-charge hail zone.           |
|`lDefaultEarthquakeZone`|Long           |No (default 1)|Zone applied when a postal code cannot be mapped to a zone. Zone 1 is the lowest-charge EQ zone.              |
|`vContract`             |Variant (Range)|No            |Contract terms. Required to produce net results. See the <Reinsurance> page for the full column specification.|
|`vCounterparty`         |Variant (Range)|No            |Counterparty share data. Required alongside `vContract`.                                                      |
|`vProgramme`            |Variant (Range)|No            |Programme structure matrix. Required alongside `vContract`.                                                   |


> **Gross vs Net:** All three reinsurance arguments must be supplied together.
> If any one is omitted the function produces gross results only and the
> reinsurance arguments are ignored.

## Input Data Structure (`vData`)

The exposure range must contain a header row followed by one data row per
exposure record. All column headers are matched case-insensitively.

### Required Columns

|Column Name     |Type   |Description                                                                                                                                                        |
|----------------|-------|-------------------------------------------------------------------------------------------------------------------------------------------------------------------|
|`postal_code`   |Integer|South African postal code used to assign an earthquake and hail zone. Records with unrecognised codes fall back to `lDefaultHailZone` and `lDefaultEarthquakeZone`.|
|`ri_structure`  |Text   |Identifies which reinsurance structure this record belongs to (e.g. `"motor"`, `"property"`). Blank values are converted to `"__blank__"` internally.              |
|`res_buildings` |Number |Residential buildings sum insured.                                                                                                                                 |
|`comm_buildings`|Number |Commercial buildings sum insured.                                                                                                                                  |
|`contents`      |Number |Contents sum insured.                                                                                                                                              |
|`engineering`   |Number |Engineering sum insured.                                                                                                                                           |
|`motor`         |Number |Motor sum insured.                                                                                                                                                 |

### Optional Grouping Columns

|Column Name|Type|Description                                                                                          |
|-----------|----|-----------------------------------------------------------------------------------------------------|
|`level_1`  |Text|First grouping dimension (e.g. distribution channel, business unit). Required when `LevelCount >= 1`.|
|`level_2`  |Text|Second grouping dimension. Required when `LevelCount >= 2`.                                          |
|`level_N`  |Text|Additional grouping levels up to `LevelCount`.                                                       |

## Calculation Overview

`NatCatRisk` implements the natural catastrophe risk capital calculation as
specified in the SAM standard formula. The methodology, charge factors,
correlation matrices, and zone definitions are set out in:

> **Prudential Standard FSI 3.3 — Natural Catastrophe Risk**
> Financial Sector Conduct Authority / Prudential Authority, South Africa
> <https://www.fsca.co.za/Regulatory%20Frameworks/Pages/SAM.aspx>

Readers who need to understand or audit the underlying mathematics — including
zone charge factors, the earthquake and hail correlation structures, and the
horizontal event return periods — should consult that document directly.

At a high level the function:

1. Aggregates sum insured exposures into zone and cover type buckets for each
   RI structure and level grouping.
1. Applies the FSI 3.3 earthquake and hail charge factors and correlation
   matrices to produce gross peril charges.
1. Calculates four horizontal event charges using the flat FSI 3.3 factors
   applied to total sum insured.
1. Pro-rates each peril charge across RI structures in proportion to their
   share of exposure, so that individual structure charges sum to the
   portfolio total.
1. If reinsurance data is supplied, passes the gross charges to
   `VBARecoveries` and derives net charges and counterparty recoveries
   (see the <Reinsurance> page).

## Function Output

`NatCatRisk` returns a normalised long-format table. Each row represents one
data point; rows with a zero value are suppressed.

### Output Columns

|Column|Name         |Description                                                                                      |
|------|-------------|-------------------------------------------------------------------------------------------------|
|1     |`level`      |Grouping dimension name (e.g. `"level_1"`) or `"__overall__"` for the portfolio total.           |
|2     |`level value`|The value within that grouping dimension (e.g. `"direct"`, `"intermediated"`) or `"__overall__"`.|
|3     |`peril`      |One of the seven peril labels — see [Perils](#perils) below.                                     |
|4     |`value group`|Category of the value — see [Value Groups](#value-groups) below.                                 |
|5     |`value type` |Specific label within the value group (e.g. counterparty name or structure name).                |
|6     |`value`      |The capital charge or recovery amount in the currency of the sum insured inputs.                 |

### Perils

|Value                |Description                                           |
|---------------------|------------------------------------------------------|
|`nc_earthquake`      |Earthquake capital charge                             |
|`nc_hail`            |Hail capital charge                                   |
|`nc_horizontal_10_1` |First 1-in-10 horizontal event charge                 |
|`nc_horizontal_10_2` |Second 1-in-10 horizontal event charge                |
|`nc_horizontal_10_3` |Third 1-in-10 horizontal event charge                 |
|`nc_horizontal_20`   |1-in-20 horizontal event charge                       |
|`nc_horizontal_total`|Total horizontal charge (sum of the four events above)|

### Value Groups

|`value group`      |`value type`     |Condition                     |Description                                     |
|-------------------|-----------------|------------------------------|------------------------------------------------|
|`gross charge`     |`"gross charge"` |Always present                |Gross capital charge before reinsurance.        |
|`net charge`       |`"net charge"`   |Only when `vContract` supplied|Net capital charge after reinsurance recoveries.|
|`reinsurance gross`|RI structure name|Only when `vContract` supplied|Gross charge attributable to this RI structure. |
|`reinsurance net`  |RI structure name|Only when `vContract` supplied|Net charge attributable to this RI structure.   |
|`counterparty`     |Counterparty ID  |Only when `vContract` supplied|Recovery allocated to this counterparty.        |

### Sample Output — Gross Only

```
level        level value   peril              value group   value type    value
__overall__  __overall__   nc_earthquake      gross charge  gross charge  60 092 006
__overall__  __overall__   nc_hail            gross charge  gross charge  29 292 574
__overall__  __overall__   nc_horizontal_10_1 gross charge  gross charge   1 218 991
level_1      direct        nc_earthquake      gross charge  gross charge  18 450 000
level_1      direct        nc_hail            gross charge  gross charge   9 130 000
level_1      intermediated nc_earthquake      gross charge  gross charge  20 494 652
```

### Sample Output — Gross and Net (with reinsurance)

```
level        level value   peril         value group        value type    value
__overall__  __overall__   nc_earthquake gross charge       gross charge  60 092 006
__overall__  __overall__   nc_earthquake net charge         net charge    15 492 006
level_1      intermediated nc_earthquake gross charge       gross charge  20 494 652
level_1      intermediated nc_earthquake net charge         net charge     8 130 597
level_1      intermediated nc_earthquake reinsurance gross  direct         4 369 214
level_1      intermediated nc_earthquake reinsurance net    direct            91 836
level_1      intermediated nc_earthquake counterparty       A             33 166 203
level_1      intermediated nc_earthquake counterparty       B             11 194 055
```

## Usage Examples

### Example 1 — Gross Charges, Portfolio Total Only

```
=NatCatRisk(tExposure[#All])
```

Returns seven rows (one per peril) showing the portfolio-level gross charge.
No level breakdown.

### Example 2 — Gross Charges with Level Breakdown

```
=NatCatRisk(tExposure[#All], 2)
```

Returns gross charges broken down by `__overall__`, each `level_1` value,
and each `level_2` value within each `level_1`. The `level_1` and `level_2`
columns must be present in `vData`.

### Example 3 — Gross and Net with Reinsurance

```
=NatCatRisk(
    tExposure[#All],
    2,
    7,
    1,
    tContracts[#All],
    tCounterparties[#All],
    rProgramme
)
```

Returns gross charges, net charges, RI structure breakdowns, and counterparty
allocations for each level × peril combination.

### Example 4 — Custom Default Zones

```
=NatCatRisk(tExposure[#All], 1, 5, 3)
```

Uses hail zone 5 and earthquake zone 3 for records with unrecognised postal
codes. Useful when the portfolio is concentrated in a known region.

### Example 5 — Filtering Results in Excel

**Gross charge summary by peril:**

```
=LET(
    res, NatCatRisk(tExposure[#All], 2),
    FILTER(res,
        (CHOOSECOLS(res,1)="__overall__") *
        (CHOOSECOLS(res,4)="gross charge"))
)
```

**Net counterparty recoveries only:**

```
=LET(
    res, NatCatRisk(tExposure[#All], 2, 7, 1,
                    tContracts[#All], tCounterparties[#All], rProgramme),
    FILTER(res, CHOOSECOLS(res,4)="counterparty")
)
```

**Pivot net charges by peril:**

```
=LET(
    res, NatCatRisk(tExposure[#All], 2, 7, 1,
                    tContracts[#All], tCounterparties[#All], rProgramme),
    net, FILTER(res, CHOOSECOLS(res,4)="net charge"),
    PIVOTBY(CHOOSECOLS(net,1,2), CHOOSECOLS(net,3), CHOOSECOLS(net,6), SUM)
)
```

## Zone Reference

Zones are assigned by `mData.GetZone` using the policy postal code. There are
19 zones in total. When a postal code is not found:

- **Hail:** the zone defaults to `lDefaultHailZone` (default 7, highest charge).
- **Earthquake:** the zone defaults to `lDefaultEarthquakeZone` (default 1,
  lowest charge).

Choose defaults that represent a conservative assumption for your portfolio. If
most unmatched records are rural low-risk properties, zone 1 for EQ and zone 1
or 2 for hail may be more appropriate than the function defaults.

## Error Handling

The function returns `CVErr(xlErrValue)` on failure. Common causes:

|Cause                           |Check                                                                                                                         |
|--------------------------------|------------------------------------------------------------------------------------------------------------------------------|
|Missing required column         |Verify `postal_code`, `ri_structure`, and the five sum insured columns are present with matching headers.                     |
|Missing level column            |If `LevelCount = 2`, both `level_1` and `level_2` must exist in `vData`.                                                      |
|Incomplete reinsurance arguments|All three of `vContract`, `vCounterparty`, `vProgramme` must be supplied together.                                            |
|`Setup()` failure               |The workbook configuration data (zone charges, correlation matrices) could not be loaded. Verify the `config` sheet is intact.|
|Reinsurance errors              |See the <Reinsurance> page for contract and programme validation requirements.                                                |

## Known Limitations

1. **Fixed charge factors:** The horizontal event factors and the EQ/hail scalar
   multipliers are hardcoded to the SAM standard formula parameterisation and
   cannot be overridden by the caller.
1. **19 zones only:** The zone lookup table covers 19 zones. Exposures in
   unmapped postal codes fall back to the default zones.
1. **No partial placement warning:** If the reinsurance programme is not fully
   placed, the function silently uses the placed proportion without raising a
   warning.
1. **Horizontal event capacity:** Horizontal events are passed as occurrences
   within a single event group, so they share contract capacity. This matches
   the SAM intent but means a contract that exhausts on the first horizontal
   event will show zero recovery on subsequent ones.

## Technical Notes

### Relationship to the Reinsurance Module

When `vContract` is supplied, `NatCatRisk` calls `VBARecoveries` from
`mReinsurance` with the gross charges cast as loss inputs. The three event
group names used internally are `"Earthquake"`, `"Hail"`, and `"Horizontal"`.
The `__overall__` column of each loss array receives the portfolio-level charge;
individual RI structure columns receive the pro-rated structure charge.

`GetRecovery` is then used to retrieve filtered totals from the resulting
`colAllEvents` collection. See the <Reinsurance> page for full
details of how recoveries, reinstatements, and counterparty allocations are
computed.

### Configuration Data

Zone charges and correlation matrices are loaded from the workbook by `Setup()`
into a `colMeta` collection. The relevant keys are:

|Key                  |Used for                                          |
|---------------------|--------------------------------------------------|
|`EQZoneCoverCharge`  |Per-zone, per-cover-type earthquake charge factors|
|`EQZoneCorr`         |Earthquake zone correlation matrix                |
|`EQCoverCharge`      |Per-cover-type earthquake charge scalar           |
|`EQCoverCorr`        |Earthquake cover type correlation matrix          |
|`HailZoneCoverCharge`|Per-zone, per-cover-type hail charge factors      |
|`HCoverCorr`         |Hail cover type correlation matrix                |

## Version History

|Version|Date         |Changes         |
|-------|-------------|----------------|
|0.1.0  |November 2025|Initial release.|

## Contributing

Please see the main [Magnus repository](https://github.com/clive-africa/magnus)
for contribution guidelines.

Relevant implementation files:

- `mNatCat.bas` — Main calculation module (`NatCatRisk`, `CalcNetEvents`,
  `CreatePivotMatrix`, `MergeOutput`)
- `mReinsurance.bas` — Reinsurance recovery functions called by `CalcNetEvents`
- `mData.bas` — Zone lookup (`GetZone`)
- `mSetup.bas` — Configuration loader (`Setup`)

## Copyright

Copyright 2025 Clive Hogarth

Licensed under the Apache License, Version 2.0 (the “License”);
you may not use this file except in compliance with the License.
You may obtain a copy of the License at

```
http://www.apache.org/licenses/LICENSE-2.0
```

Unless required by applicable law or agreed to in writing, software
distributed under the License is distributed on an “AS IS” BASIS,
WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
See the License for the specific language governing permissions and
limitations under the License.
