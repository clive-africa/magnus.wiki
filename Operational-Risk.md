# Operational Risk

The `OpRisk` function calculates the operational risk capital charge under the SAM standard formula. It is designed to be used as a User Defined Function (UDF) directly in Excel worksheets and returns a dynamic array of results.

> **Regulatory reference:** The operational risk charge is calculated using the factors and methodology set out in the relevant FSI published by the Prudential Authority. This wiki does not reproduce those factors. Users should refer to the FSI for the current factor tables and the definition of the premium and provision bases to which they apply.

-----

## Quick Start

`OpRisk` requires only the premium and reserve risk input table:

```
=OpRisk(rPremRes)
```

The function returns a dynamic array that spills into adjacent cells.

-----

## Function Signature

```vba
Public Function OpRisk(
    vData As Variant,
    Optional vLevels As Variant,
    Optional bNormalised As Variant
) As Variant
```

-----

## Parameters

|Parameter    |Type           |Required|Description                                                                                |
|-------------|---------------|--------|-------------------------------------------------------------------------------------------|
|`vData`      |Variant (Range)|Yes     |The premium and reserve risk input data. See [Input Data Structure](#input-data-structure).|
|`vLevels`    |Variant        |No      |The number of hierarchy levels to include in the output. Defaults to all levels.           |
|`bNormalised`|Variant        |No      |If `TRUE`, returns output in a normalised (long) format. Defaults to `FALSE`.              |

Unlike the catastrophe risk functions, `OpRisk` does not accept reinsurance parameters. Under the SAM standard formula, the operational risk charge is not reduced by reinsurance.

-----

## Input Data Structure

`OpRisk` uses the same input table as `PremRes`, `FactorNatCat`, and `FactorNPCat`. All rows in the table are included in the operational risk calculation — there is no row-level inclusion flag specific to this function.

### Required Columns

|Column Name        |Type  |Description                                                                                                               |
|-------------------|------|--------------------------------------------------------------------------------------------------------------------------|
|`level_1`          |Text  |First hierarchy level (e.g. distribution channel: direct, intermediated, specialised).                                    |
|`level_2`          |Text  |Second hierarchy level (e.g. geographic region or province).                                                              |
|`lob_type`         |Text  |Line of business type code (e.g. `D` for direct, `P` for proportional assumed). Used to determine which FSI factors apply.|
|`lob`              |Text  |Line of business code (e.g. `1a`, `2b`). Determines the factor applicable under the FSI.                                  |
|`gross_p`          |Number|Gross written premium for the current year.                                                                               |
|`gross_p_last`     |Number|Gross written premium for the prior year.                                                                                 |
|`gross_p_last_24`  |Number|Gross written premium for the 24 months prior.                                                                            |
|`gross_fp_existing`|Number|Gross future premium on existing contracts.                                                                               |
|`gross_fp_future`  |Number|Gross future premium on future contracts.                                                                                 |
|`gross_claim`      |Number|Gross claims provision.                                                                                                   |
|`gross_other`      |Number|Gross other technical provisions.                                                                                         |
|`net_p`            |Number|Net written premium for the current year.                                                                                 |
|`net_p_last`       |Number|Net written premium for the prior year.                                                                                   |
|`net_p_last_24`    |Number|Net written premium for the 24 months prior.                                                                              |
|`net_fp_existing`  |Number|Net future premium on existing contracts.                                                                                 |
|`net_fp_future`    |Number|Net future premium on future contracts.                                                                                   |
|`net_claim`        |Number|Net claims provision.                                                                                                     |
|`net_other`        |Number|Net other technical provisions.                                                                                           |

**Notes:**

- All rows are included; unlike `FactorNatCat` and `FactorNPCat`, there is no per-row inclusion flag for operational risk.
- The `lob` and `lob_type` fields drive the selection of FSI factors for both the premium-based and provision-based charges. Refer to the FSI for valid codes and their corresponding factors.
- Blank rows are ignored but should be avoided as they increase runtime.

-----

## Calculation Approach

The SAM operational risk charge is the greater of a premium-based charge and a provision-based charge, each derived by applying FSI factors to the relevant gross premium and technical provision measures. The function calculates both components at each level and returns the higher of the two as the `overall` charge.

For the exact factor tables, basis measures, and any applicable caps or adjustments, refer to the FSI.

-----

## Function Output

`OpRisk` returns a table with one row per combination of level, level value, and charge component.

### Output Columns

|Column       |Description                                                                |
|-------------|---------------------------------------------------------------------------|
|`level`      |The hierarchy level label (e.g. `__overall__`, `level_1`, `level_2`).      |
|`level value`|The value of the hierarchy level (e.g. `__overall__`, `direct`, `gauteng`).|
|`peril`      |Always `"operational risk"` for this function.                             |
|`value group`|Always `"operational risk"` for this function.                             |
|`value type` |The charge component: `premium`, `reserve`, or `overall`.                  |
|`value`      |The numeric result.                                                        |

### Understanding the Output Rows

For each level and level value combination, three rows are returned:

**`premium`** — the premium-based operational risk charge derived by applying the relevant FSI factors to the gross premium measure.

**`reserve`** — the provision-based operational risk charge derived by applying the relevant FSI factors to the gross technical provision measure.

**`overall`** — the operational risk capital charge, equal to the greater of the `premium` and `reserve` values at that level. This is the figure that feeds into the SCR aggregation.

### Hierarchy Levels

Results are produced at each aggregation level:

- `__overall__` — consolidated across all rows.
- `level_1` — grouped by `level_1` value (e.g. distribution channel).
- `level_2` — grouped by `level_2` value (e.g. province).

The `vLevels` parameter controls how many levels are returned.

-----

## Usage Examples

### Example 1: Standard Call

```
=OpRisk(rPremRes)
```

Returns all three charge components (premium, reserve, overall) for each level.

### Example 2: Top-Level Summary Only

```
=OpRisk(rPremRes, 0)
```

Returns only the `__overall__` level results, suppressing the level_1 and level_2 breakdowns.

### Example 3: Extract the Overall Charge

```
=LET(
    results, OpRisk(rPremRes),
    FILTER(results,
        (CHOOSECOLS(results,1)="__overall__") *
        (CHOOSECOLS(results,5)="overall"))
)
```

### Example 4: Level 1 Summary

```
=LET(
    results, OpRisk(rPremRes),
    FILTER(results,
        (CHOOSECOLS(results,1)="level_1") *
        (CHOOSECOLS(results,5)="overall"))
)
```

Returns the operational risk charge broken down by `level_1` value (e.g. by distribution channel).

-----

## Relationship to Other Functions

|Function      |Description                                                                               |
|--------------|------------------------------------------------------------------------------------------|
|`PremRes`     |Uses the same input data table; calculates premium and reserve risk.                      |
|`FactorNatCat`|Uses the same input data table; calculates factor-based natural catastrophe risk.         |
|`FactorNPCat` |Uses the same input data table; calculates factor-based non-proportional catastrophe risk.|

-----

## Error Handling

The function returns `CVErr(xlErrValue)` if it encounters an error. Common causes include:

- Missing required columns in `vData`.
- Invalid or unrecognised `lob` or `lob_type` codes.
- Non-numeric values in numeric columns.

-----

## Known Limitations

1. **No reinsurance offset:** The SAM standard formula does not allow reinsurance to reduce the operational risk charge. The function does not accept reinsurance parameters.
1. **Factor approach only:** The function implements the standard formula factor-based approach. It does not support internal model or partial internal model outputs for operational risk.

-----

## Version History

|Version|Date        |Changes         |
|-------|------------|----------------|
|0.1.0  |January 2026|Initial release.|

-----

## Contributing

Please see the main [Magnus repository](https://github.com/clive-africa/magnus) for contribution guidelines.

-----

## Copyright

Copyright 2025 Clive Hogarth

Licensed under the Apache License, Version 2.0 (the “License”);
you may not use this file except in compliance with the License.
You may obtain a copy of the License at

```
http://www.apache.org/licenses/LICENSE-2.0
```

Unless required by applicable law or agreed to in writing, software distributed under the License is distributed on an “AS IS” BASIS, WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied. See the License for the specific language governing permissions and limitations under the License.