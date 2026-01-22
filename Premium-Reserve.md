# Premium and Reserve Risk

The `PremRes` function calculates the Premium and Reserve Risk capital charge for short-term insurers. It implements the standard formula approach with full support for:

- Multi-dimensional aggregation (Lines of Business, hierarchical grouping levels)
- Reinsurance treatment (gross, net, calculated net and counterparty impact)
- Premium, reserve and combined premium and reserve risk charges

## Quick Start

PremRes is designed to be used as a User Defined Function (UDF) directly in Excel worksheets. The simplest use requires:
1. Premium and reserve data with required columns in the exact order specified
2. Counterparty reinsurance structure embedded in the same input range
3. A cell formula referencing the function

**Basic Excel Formula:**
```excel
=PremRes(A1:Z100, Y1:AA100, 0)
```

This returns the overall portfolio capital charge across all perils and value groups as a dynamic array that spills into adjacent cells.

## Function Signature

```vba
Public Function PremRes(
    vPremRes As Variant,
    vStructure As Variant,
    Optional lDivisionCount As Integer = 0
) As Variant
```

## Parameters

| Parameter | Type | Required | Description |
|-----------|------|----------|-------------|
| `vPremRes` | Variant (Range) | Yes | Premium and reserve data range containing exposure measures and all required columns |
| `vStructure` | Variant (Range) | Yes | Reinsurance structure data embedded within or referencing the vPremRes range, containing reinsurance_id, counterparty_id, and counterparty_share columns |
| `lDivisionCount` | Integer | No (Default: 0) | Number of hierarchical grouping levels to include in output. If > 0, corresponding level_N columns must exist in vPremRes |

## Input Data Structure

### Premium and Reserve Data (`vPremRes`)

The input range is a generic input used for `PremRes` and other functions that form part of Magnus. The input range must contain the following columns with headers in the first row. 

**Column Header Matching:** All column headers are converted to lowercase for comparison, so "GROSS_P", "Gross_P", and "gross_p" are all valid.

#### Required Columns

| Column Position | Column Name | Type | Description |
|----------------|-------------|------|-------------|
| 1 | `lob_type` | Text | Line of business type (e.g., "NP", "FNP", "O", "FO") |
| 2 | `lob` | Text | Line of business code (remapped for NP/FNP to "18b", O/FO to "18c") |
| 3 | `gross_p` | Number | Gross premium (current year) |
| 4 | `gross_p_last` | Number | Gross premium (prior year) |
| 5 | `gross_fp_existing` | Number | Gross future premium (existing business) |
| 6 | `gross_fp_future` | Number | Gross future premium (new business) |
| 7 | `gross_claim` | Number | Gross outstanding claims reserves |
| 8 | `net_p` | Number | Net premium (current year) |
| 9 | `net_p_last` | Number | Net premium (prior year) |
| 10 | `net_fp_existing` | Number | Net future premium (existing business) |
| 11 | `net_fp_future` | Number | Net future premium (new business) |
| 12 | `net_claim` | Number | Net outstanding claims reserves |
| 13 | `reinsurance_id` | Text | Contract identifier linking to counterparty structure data |

**Note:** Multiple rows can exist for the same lob_type and lob for any reason. Blank rows are handled by the function but should ideally be avoided as they increase runtime.

#### Optional Columns for Hierarchical Grouping

| Column Name | Type | Description |
|-------------|------|-------------|
| `level_1` | Text | First grouping level (e.g., product, channel, region) |
| `level_2` | Text | Second grouping level |
| `level_N` | Text | Nth grouping level (up to the value specified in `lDivisionCount` parameter) |

**Important:** If `lDivisionCount > 0`, the corresponding level columns (level_1, level_2, etc.) **must** exist in the input range. Missing level columns will generate an error.

#### Additional Columns (not used by PremRes)

The input range may contain additional columns that are used by other Magnus functions but are not processed by PremRes. These include:
- `gross_other` - Gross other technical provisions, used by other calculation functions.
- `gross_p_last_24` - Gross earned premium in the prior 24 months, used in the operational risk calculations.
- `net_other` - Net other technical provisions, used by other calculation functions.
- `net_p_last_24` - Net earned premium in the prior 24 months, used in the operational risk calculations.
- `include_factor_cat` - Used by other factor-based catastrophe functions.
- `include_np_cat` - Used by other non-proportional catastrophe functions.
- `ri_structure` - Used by the factor based reinsurance calculation functions

These columns can be present in the input range and will be ignored by PremRes. To enable all of the future Magnus functioanlity they should be included in the input data. This creates a singel source of input for these various functions.

### Reinsurance Structure Data (`vStructure`)

The `vStructure` parameter references an input range that contains reinsurance counterparty information. This range must contain the following columns:

| Column Name | Type | Description |
|-------------|------|-------------|
| `reinsurance_id` | Text | Contract identifier (matches `reinsurance_id` in vPremRes) |
| `counterparty_id` | Text | Reinsurer identifier |
| `counterparty_share` | Number | Share of contract ceded to this counterparty (as proportion, e.g., 0.5 for 50%) |

**Note on Shares:** Multiple rows can exist for the same `reinsurance_id` if the contract is shared between multiple reinsurers. The `counterparty_share` values should sum to the total proportion ceded to reinsurance for that contract (not necessarily 1.0). For example, if 60% of a contract is ceded, the counterparty shares for that reinsurance_id should sum to 0.6.

## LOB Type and LOB Values

The PA has specific lines of business (LOBs) that should be used. Magnus largely copies this approach with a small deviation to ensure that the same input can be used across various factor-based catastrophe charges.

### LOB Type Values

The following LOB types are accepted by Magnus:

| LOB Type | Description |
|----------|-------------|
| D | Direct business |
| P | Proportional Reinsurance |
| NP | Non-Proportional Reinsurance |
| FP | Facultative Proportional Reinsurance |
| FNP | Facultative Non-Proportional Reinsurance |
| O | Other Risk Mitigation |
| FO | Other Risk Mitigation Facultative |

### LOB Values

The LOB values are as per Attachment 3 of FSI 4.3. The line (and sub-line) of business is combined into a single value.

| Key | Description | Key | Description |
|-----|-------------|-----|-------------|
| 1a | Motor - Personal lines | 10i | Liability - Directors and officers |
| 1b | Motor - Commercial lines | 10ii | Liability - Employers liability |
| 2a | Property - Personal lines | 10iii | Liability - Fidelity guarantee |
| 2b | Property - Commercial lines | 10iv | Liability - Product liability |
| 3i | Agriculture - Crop | 10v | Liability - Professional indemnity |
| 3ii | Agriculture - Equipment | 10vi | Liability - Public liability |
| 3iii | Agriculture - Other | 10vii | Liability - Other |
| 4i | Engineering - Liability | 11 | Consumer Credit |
| 4ii | Engineering - Other | 12 | Trade Credit |
| 5i | Marine - Property | 13 | Guarantees |
| 5ii | Marine - Liability | 14 | Accident and Health |
| 6i | Aviation - Property | 15 | Travel |
| 6ii | Aviation - Liability | 16i | Miscellaneous - Warranty |
| 7i | Transport - Property | 16ii | Miscellaneous - Pet insurance |
| 7ii | Transport - Liability | 16iii | Miscellaneous - Other |
| 8i | Rail - Property | 17i | Terrorism - Motor |
| 8ii | Rail - Liability | 17ii | Terrorism - Property |
| 9 | Legal Expense | 17iii | Terrorism - Engineering |
| | | 17iv | Terrorism - Other |
| 18a | Reinsurance - Proportional Treaty | 18d | Reinsurance - Proportional Facultative |
| 18b | Reinsurance - Non-Proportional Treaty | 18e | Reinsurance - Non-Proportional Facultative |
| 18c | Reinsurance - Other insurance risk mitigation Treaty | 18f | Reinsurance - Other insurance risk mitigation Facultative |

**Note:** Magnus will, for the premium and reserve risk calculation, map the LOB to the correct mapping table where the user has selected the LOB Type as being either NP, FNP, O, or FO. That is, the LOB value will be replaced with the respective 18b (18e is combined with 18b) or 18c (18f is combined with 18c). This behaviour is beleived to be consistetn with the requirements with Paragraph 5.5 of of FSI 4.3

**Note:** Each combination of LOB type and line of business is treated as a separate entry in the aggregation. Direct (D), Proportional (P), and Facultative Proportional (FP) versions of the same underlying line (e.g., D1a, P1a, FP1a) are not combined but rather maintained as distinct risk categories throughout the calculation.

## Different Output Values

`PremRes` outputs 4 different types of output values:

### Gross
The gross calculation of premium and reserve risk based on gross exposure figures without any reinsurance adjustment.

### Net
The net calculation of premium and reserve risk based on the net figures provided directly in the input range (net_p, net_claim, etc.).

### Calculated Net
The net calculation of premium and reserve risk based on populated reinsurance arrangements. This is calculated by applying the reinsurance structure defined by reinsurance_id, counterparty_id, and counterparty_share to the gross figures, proportionally reducing them based on the ceded shares to derive the net position.

**Comparison of Net vs Calculated Net:** Net and Calculated Net figures are both provided as the author has found this to be a very useful check to ensure that the populated reinsurance structure results in reasonable results. Very often a reinsurance structure may be omitted or incorrectly specified. Significant differences between "net charge" and "calculated net charge" warrant investigation.

Users of Magnus should be aware of Paragraph 5.16 of FSI 4.3 which states:

_Earned premiums should be net of applicable reinsurance. Applicable reinsurance includes proportional reinsurance (e.g. surplus) and certain non-proportional reinsurance (e.g. risk excess-of-loss), to the extent that they can be allocated to a specific (sub-)line of business._

There are different interpretations of this paragraph that are applied across the industry.

### Counterparty
Counterparty impact rows show how much additional capital charge each reinsurer contributes due to counterparty default risk. For each reinsurer, this is calculated as: total calculated net charge minus the calculated net charge with that reinsurer excluded.

The calculation compares two calculated net positions (rather than using the net charge from inputs) to ensure an apples-to-apples comparison: both values reflect the same reinsurance modeling approach, differing only in whether the specific counterparty is included.

## Function Output

`PremRes` returns a table with the following column structure:

| Column | Description |
|--------|-------------|
| division | Grouping division identifier (values: "level_1", "level_2", ... "level_N", or "__overall__" for overall) |
| division value | Specific value within the grouping division (or "__overall__" for portfolio total) |
| peril | Risk component: "premium", "reserve", or "overall" for the combined premium and reserve risk charge |
| value group | Type of charge: "gross charge", "net charge", "calculated net charge", or "counterparty" |
| value type | Specific counterparty_id (for counterparty rows) or repeats the value group text |
| value | Capital charge amount |

### Understanding Output Structure

The output includes multiple row types:

1. **Overall Portfolio Rows**: Where division and division value is "__overall__"
   - One row each for: gross charge, net charge, calculated net charge
   - One row per counterparty showing incremental impact

2. **Level Breakdown Rows** (if lDivisionCount > 0): Where division shows "level_1", "level_2", etc.
   - For each unique value in each level: gross charge, net charge, calculated net charge
   - For each level value: one row per counterparty showing incremental impact

3. **Peril Breakdown**: Each of the above can be further broken down by peril:
   - "premium" - Premium risk component only
   - "reserve" - Reserve risk component only
   - "overall" - Combined premium and reserve risk (with diversification)

### Sample Output

```
division     | division value | peril   | value group            | value type            | value
-------------|----------------|---------|------------------------|-----------------------|-------------
__overall__  | __overall__    | overall | gross charge           | gross charge          | 29,108,862
__overall__  | __overall__    | overall | net charge             | net charge            | 25,445,596
__overall__  | __overall__    | overall | calculated net charge  | calculated net charge | 25,405,316
__overall__  | __overall__    | overall | counterparty           | company_a             |  1,615,475
__overall__  | __overall__    | overall | counterparty           | company_b             |  1,568,812
__overall__  | __overall__    | overall | counterparty           | company_c             |    503,256
level_1      | direct         | overall | gross charge           | gross charge          | 13,995,317
level_1      | direct         | overall | net charge             | net charge            | 12,416,692
level_1      | direct         | overall | calculated net charge  | calculated net charge | 12,557,139
level_1      | direct         | overall | counterparty           | company_a             |    567,911
level_1      | direct         | premium | gross charge           | gross charge          |  7,512,585
```

## Usage Examples

### Basic Usage (No Hierarchical Grouping)

**Excel Formula:**
```excel
=PremRes(prem_res[#All], counterparty[[reinsurance_id]:[counterparty_share]], 0)
```

Using structured table references (recommended approach):
- `prem_res[#All]` - References the entire table including headers
- `counterparty[[reinsurance_id]:[counterparty_share]]` - References the counterparty data
- `0` - No hierarchical grouping levels

**Alternative with cell ranges:**
```excel
=PremRes(A5:AA48, Y5:AA48, 0)
```

**Output:** Returns a dynamic array containing:
- Overall portfolio view (__overall__)
- Gross, net, calculated net charges
- Counterparty impacts

### With Two Levels of Grouping

**Excel Formula:**
```excel
=PremRes(tPremRes[#All],tReinsurance[#All],2)
```

Assumes your input table has `level_1` and `level_2` columns for product and channel views.

**Output includes:**
- Overall portfolio view (__overall__)
- Product-level view (level_1) - one section per unique level_1 value
- Channel-level view (level_2) - one section per unique level_2 value
- Each with gross, net, calculated net, and counterparty breakdowns

### Practical Worksheet Layout

**Sheet: prem_res (Input Data)**
```
Row 5:  level_1 | level_2 | lob_type | lob | gross_p | ... | reinsurance_id | counterparty_id | counterparty_share
Row 6:  direct  | gauteng | D        | 1a  | 3608361 | ... | QS_Motor       | company_a       | 0.5
Row 7:  direct  | gauteng | D        | 2a  | 2145000 | ... | QS_Property    | company_a       | 0.3
...
```

**Sheet: PremRes_Output (Results)**
```
Cell A1: =PremRes(prem_res!$A$5:$AA$48, prem_res!$Y$5:$AA$48, 2)
```

The result automatically spills into adjacent cells creating a table with all calculation results.

### Filtering Output Results

Since PremRes returns a structured table, you can use Excel's FILTER function to extract specific results:

**Get only gross charges:**
```excel
=LET(prem_res,PremRes(tPremRes[#All],tReinsurance[#All],2),
     FILTER(prem_res,CHOOSECOLS(prem_res,4)="gross charge"))
```

**Get only overall portfolio results:**
```excel
=LET(prem_res,PremRes(tPremRes[#All],tReinsurance[#All],2),
     FILTER(prem_res,CHOOSECOLS(prem_res,2)="__overall__"))
```

### VBA Usage (Advanced)

While PremRes is designed primarily as a UDF, it can also be called from VBA:

```vba
Sub CalculatePremiumReserveRisk()
    Dim wsInput As Worksheet
    Dim wsOutput As Worksheet
    Dim rngData As Range
    Dim rngStructure As Range
    Dim result As Variant
    
    Set wsInput = ThisWorkbook.Sheets("prem_res")
    Set wsOutput = ThisWorkbook.Sheets("PremRes")
    
    ' Define input range (adjust to your data)
    Set rngData = wsInput.Range("A5:AA48")
    
    ' Define structure range (counterparty columns)
    Set rngStructure = wsInput.Range("Y5:AA48")
    
    ' Calculate with 2 hierarchical levels
    result = PremRes(rngData, rngStructure, 2)
    
    ' Output results
    If Not IsError(result) Then
        wsOutput.Range("A7").Resize(UBound(result, 1), UBound(result, 2)).Value = result
    Else
        MsgBox "Error in PremRes calculation. Check error log.", vbCritical
    End If
End Sub
```

## Error Handling

The function returns `CVErr(xlErrValue)` if it encounters an error. Common error scenarios include:

- **Missing Required Columns**: Input range missing required columns (e.g., gross_p, lob_type)
- **Missing Level Columns**: lDivisionCount > 0 but corresponding level_N columns don't exist
- **Invalid LOB Codes**: LOB values not matching the standard FSI 4.3 codes
- **Invalid LOB Type**: LOB type not in the accepted list (D, P, NP, FP, FNP, O, FO)
- **Reinsurance Structure Errors**: Mismatched reinsurance_id between vPremRes and vStructure
- **Data Type Errors**: Non-numeric values in numeric columns

### Error Logging

Errors are logged to the `cErrorLog` class. Future releases will improve error handling functionality to provide more detailed diagnostic information. When an error occurs:

1. Check that all required columns are present and in the correct order
2. Verify column headers match the expected names (case-insensitive)
3. Ensure lDivisionCount doesn't exceed the number of level columns available
4. Validate that LOB and LOB Type codes are correct
5. Confirm reinsurance_id values in vStructure match those in vPremRes

## Performance Considerations

- **Blank Rows**: While the function handles blank rows, they should ideally be avoided as they increase runtime
- **Large Datasets**: For datasets with many rows or high lDivisionCount values, calculation time will increase
- **Counterparty Count**: More counterparties per reinsurance_id increases computational complexity
- **Dynamic Arrays**: When used as a UDF in Excel, the function returns a dynamic array that automatically spills into adjacent cells. Ensure sufficient empty cells are available to accommodate the output

## Known Limitations

1. **Geographical Diversification**: `PremRes` doesn't allow for the geographical diversification benefit permitted under Paragraph 5.19 of FSI 4.3

2. **Error Diagnostics**: Error handling is functional but diagnostics are limited. Future releases will provide more detailed error messages and easier access to error logs


## Version History

| Version | Date | Changes |
|---------|------|---------|
| 0.1.0 | 20 January 2026 | Initial release with support for multi-dimensional aggregation, reinsurance treatment (gross, net, calculated net, counterparty), premium/reserve/combined risk charges, and hierarchical level grouping |
| 0.1.1 | 22 January 2026 | Updated the LOB mapping table to allow for LOB's in accordance with the annual return |

## Contributing

Please see the main [Magnus repository](https://github.com/clive-africa/magnus) for contribution guidelines.

For detailed usage instructions and examples, visit the [Premium and Reserve Risk wiki page](https://github.com/clive-africa/magnus/wiki/Premium-Reserve).

## Copyright

Copyright 2025 Clive Hogarth

Licensed under the Apache License, Version 2.0 (the "License");
you may not use this file except in compliance with the License.
You may obtain a copy of the License at

    http://www.apache.org/licenses/LICENSE-2.0

Unless required by applicable law or agreed to in writing, software
distributed under the License is distributed on an "AS IS" BASIS,
WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
See the License for the specific language governing permissions and
limitations under the License.