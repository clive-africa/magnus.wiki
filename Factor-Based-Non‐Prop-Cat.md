# Factor Based Non-Proportional Catastrophe Risk

The `FactorNPCat` function calculates the gross (and optionally net) factor-based non-proportional catastrophe capital charge under the SAM standard formula. It is designed to be used as a User Defined Function (UDF) directly in Excel worksheets and returns a dynamic array of results.

> **Regulatory reference:** The factor-based non-proportional catastrophe approach applies the factors and methodology set out in the relevant FSI published by the Prudential Authority. This wiki does not reproduce those factors. Users should refer to the FSI for the current factor tables, peril definitions, and applicable lines of business.

-----

## Quick Start

`FactorNPCat` requires only the premium and reserve risk input table to return a gross capital charge. Reinsurance parameters are optional and, when provided, also return net charges and counterparty-level recoveries.

**Gross only (minimal):**

```
=FactorNPCat(tData[#All])
```

**With reinsurance:**

```
=FactorNPCat(tData[#All], , , tContracts[#All], tCounterparties[#All], rProgramme)
```

The function returns a dynamic array that spills into adjacent cells.

-----

## Function Signature

```vba
Public Function FactorNPCat(
    vData As Variant,
    Optional vLevels As Variant,
    Optional bNormalised As Variant,
    Optional vContract As Variant,
    Optional vCounterparty As Variant,
    Optional vProgramme As Variant
) As Variant
```

-----

## Parameters

|Parameter      |Type           |Required|Description                                                                                |
|---------------|---------------|--------|-------------------------------------------------------------------------------------------|
|`vData`        |Variant (Range)|Yes     |The premium and reserve risk input data. See [Input Data Structure](#input-data-structure).|
|`vLevels`      |Variant        |No      |The number of hierarchy levels to include in the output. Defaults to all levels.           |
|`bNormalised`  |Variant        |No      |If `TRUE`, returns output in a normalised (long) format. Defaults to `FALSE`.              |
|`vContract`    |Variant (Range)|No      |Reinsurance contract terms. See the <Reinsurance> wiki page for full details.              |
|`vCounterparty`|Variant (Range)|No      |Counterparty share allocations. See the <Reinsurance> wiki page for full details.          |
|`vProgramme`   |Variant (Range)|No      |Programme structure matrix. See the <Reinsurance> wiki page for full details.              |

When `vContract`, `vCounterparty`, and `vProgramme` are all provided, the function calculates net charges and allocates recoveries to counterparties using the same reinsurance engine as the [`Recoveries`](Reinsurance) function.

-----

## Input Data Structure

`FactorNPCat` uses the same input table as `PremRes` and `FactorNatCat`. Each row represents a line of business segment. Rows where `include_np_cat` is not `"Y"` are excluded from the non-proportional catastrophe calculation.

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
|`include_np_cat`   |Text  |`"Y"` to include this row in the factor-based non-proportional catastrophe calculation.                                   |
|`reinsurance_id`   |Text  |Identifier linking this row to a reinsurance contract (matches `contract_id` in `vContract`).                             |
|`ri_structure`     |Text  |The reinsurance structure name for this row (must match a column in `vProgramme`).                                        |

**Notes:**

- Rows where `include_np_cat` is blank or not `"Y"` are ignored.
- Note that `include_np_cat` and `include_factor_cat` are separate flags. A row may be included in one calculation but not the other.
- The `lob` and `lob_type` fields drive the selection of FSI factors. Refer to the FSI for valid codes and their corresponding factors.
- Blank rows are ignored but should be avoided as they increase runtime.

-----

## Covered Perils

`FactorNPCat` calculates a capital charge for each of the following perils. The factors for each peril and line of business are defined in the FSI — they are not reproduced here.

|Peril Code   |Description                                                    |
|-------------|---------------------------------------------------------------|
|`np_cctcg`   |Non-proportional catastrophe — casualty, credit, and guarantee.|
|`np_property`|Non-proportional catastrophe — property.                       |

The overall non-proportional catastrophe charge is derived from these individual peril charges using the correlation structure specified in the FSI.

-----

## Function Output

`FactorNPCat` returns a table with results broken out across three sections per peril and level combination. The output structure is identical to that of `FactorNatCat`.

### Output Columns

|Column       |Description                                                                                  |
|-------------|---------------------------------------------------------------------------------------------|
|`level`      |The hierarchy level label (e.g. `__overall__`, `level_1`, `level_2`).                        |
|`level value`|The value of the hierarchy level (e.g. `__overall__`, `direct`, `eastern cape`).             |
|`peril`      |The peril code (e.g. `np_cctcg`, `np_property`).                                             |
|`value group`|The type of result row: `charge`, `reinsurance structure`, or `counterparty`.                |
|`value type` |Further detail within the value group (e.g. `gross`, `net`, structure name, counterparty ID).|
|`value`      |The numeric result.                                                                          |

### Understanding the Output Rows

The output contains three distinct row types for each peril and level:

**Charge rows** (`value group = "charge"`)

These give the gross and net capital charges. A `gross` row is always present. A `net` row is only present when reinsurance parameters are supplied.

**Reinsurance structure rows** (`value group = "reinsurance structure"`)

One row per reinsurance structure showing the gross exposure allocated to that structure. Only present when reinsurance parameters are supplied.

**Counterparty rows** (`value group = "counterparty"`)

One row per reinsurer showing that counterparty’s share of the net recovery. Only present when reinsurance parameters are supplied.

### Hierarchy Levels

Results are produced at each aggregation level:

- `__overall__` — consolidated across all rows.
- `level_1` — grouped by `level_1` value (e.g. distribution channel).
- `level_2` — grouped by `level_2` value (e.g. province).

The `vLevels` parameter controls how many levels are returned.

-----

## Usage Examples

### Example 1: Gross Charge Only

```
=FactorNPCat(tData[#All])
```

Returns the gross factor-based non-proportional catastrophe charge for each peril, broken down by level.

### Example 2: Gross and Net with Reinsurance

```
=FactorNPCat(
    tData[#All],
    ,
    ,
    tContracts[#All],
    tCounterparties[#All],
    rProgramme
)
```

Returns both gross and net charges, along with reinsurance structure allocation and counterparty recoveries.

### Example 3: Top-Level Summary Only

```
=FactorNPCat(tData[#All], 0)
```

Returns only the `__overall__` level results (no level_1 or level_2 breakdown).

### Example 4: Filtering Results

Extract the overall gross charge for non-proportional property:

```
=LET(
    results, FactorNPCat(tData[#All]),
    FILTER(results,
        (CHOOSECOLS(results,1)="__overall__") *
        (CHOOSECOLS(results,3)="np_property") *
        (CHOOSECOLS(results,5)="gross"))
)
```

-----

## Relationship to Other Functions

|Function      |Description                                                                                                      |
|--------------|-----------------------------------------------------------------------------------------------------------------|
|`PremRes`     |Uses the same input data table; calculates premium and reserve risk.                                             |
|`FactorNatCat`|Uses the same input data table; calculates factor-based natural catastrophe risk.                                |
|`NatCatRisk`  |Calculates catastrophe risk using sum insured data and postal code zones.                                        |
|`Recoveries`  |The underlying reinsurance engine used when reinsurance parameters are provided. See the <Reinsurance> wiki page.|

-----

## Error Handling

The function returns `CVErr(xlErrValue)` if it encounters an error. Common causes include:

- Missing required columns in `vData`.
- Invalid or unrecognised `lob` or `lob_type` codes.
- Reinsurance input errors (see the <Reinsurance> wiki page for reinsurance-specific error guidance).

-----

## Known Limitations

1. **Factor approach only:** This function implements the factor-based non-proportional catastrophe approach as defined in the FSI. It does not support bespoke or model-based non-proportional catastrophe calculations.
1. **No intra-peril diversification override:** The correlation structure between perils follows the FSI specification and cannot be overridden.
1. **Reinsurance limitations:** Reinsurance support inherits the limitations of the `Recoveries` function. See the <Reinsurance> wiki page.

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