# Premium and Reserve Risk Calculation

The `PremRes` function calculates the Premium and Reserve Risk capital charge for short-term insurers. It implements the standard formula approach with full support for:

- Multi-dimensional aggregation (Lines of Business, hierarchical grouping levels)
- Reinsurance treatment (gross, net, calculated net and counterparty impacts)
- Combined premium and reserve risk charges
- Flexible normalisation of outputs

## Function Signature

```vba
Public Function PremRes(
    vPremRes As Variant,
    vCounterparty As Variant,
    Optional LevelCount As Integer = 0,
    Optional bNormalise As Boolean = True
) As Variant
```

## Parameters

| Parameter | Type | Required | Description |
|-----------|------|----------|-------------|
| `vPremRes` | Variant (Range) | Yes | Premium and reserve data range containing exposure measures |
| `vCounterparty` | Variant (Range) | Yes | Reinsurance counterparty data with shares and mapping |
| `LevelCount` | Integer | No (Default: 0) | Number of hierarchical grouping levels to include in output |
| `bNormalise` | Boolean | No (Default: True) | Whether to return normalized (long format) or pivot format output |

## Input Data Structure

### Premium and Reserve Data (`vPremRes`)

The input range is a genric input that is used for `PremRes` and other functions that form part of Magnus. The input range must contain the following columns (headers in first row):

#### Required Columns

| Column Name | Type | Description |
|-------------|------|-------------|
| `lob_type` | Text | Line of business type (e.g., "NP", "FNP", "O", "FO") |
| `lob` | Text | Line of business code (remapped for NP/FNP to "18b", O/FO to "18c") |
| `reinsurance_id` | Text | Contract identifier linking to counterparty data |
| `gross_p` | Number | Gross premium (current year) |
| `gross_p_last` | Number | Gross premium (prior year) |
| `gross_p_last_24` | Number | Gross premium (24 months prior) |
| `gross_fp_existing` | Number | Gross future premium (existing business) |
| `gross_fp_future` | Number | Gross future premium (new business) |
| `gross_claim` | Number | Gross outstanding claims reserves |
| `net_p` | Number | Net premium (current year) |
| `net_p_last` | Number | Net premium (prior year) |
| `net_p_last_24` | Number | Net premium (24 months prior) |
| `net_fp_existing` | Number | Net future premium (existing business) |
| `net_fp_future` | Number | Net future premium (new business) |
| `net_claim` | Number | Net outstanding claims reserves |

**Note:** Multiple rows can exist for the same lob_type and lob for any reason.

#### Optional Columns (for hierarchical grouping)

| Column Name | Type | Description |
|-------------|------|-------------|
| `level_1` | Text | First grouping level (e.g., product, channel) |
| `level_2` | Text | Second grouping level |
| `level_N` | Text | Nth grouping level (specify via `LevelCount` parameter) |

**Note:** Teh number of 'level' columns must at leats be equal to the `LevelCount` parameter.

### Counterparty Data (`vCounterparty`)

The counterparty range must contain:

| Column Name | Type | Description |
|-------------|------|-------------|
| `reinsurance_id` | Text | Contract identifier (matches `vPremRes`) |
| `counterparty_id` | Text | Reinsurer identifier |
| `counterparty_share` | Number | Share of contract ceded to this counterparty (0-1) |

**Note:** Multiple rows can exist for the same `reinsurance_id` if the contract is shared between multiple reinsurers.

## Note on LOB Type and LOB
The FSI has specific lines of busienss (LOBs) that should be used. Magnus largley copies this approach with a small deviation. This deviation is to ensure that the same input can be used across the various other factor based catastrophe charges.

### LOB Type Values
The following LOB types are accepted by Magnus.

| LOB Value |  Description |
|-------------|-------------|
| D | Direct business |
| P | Proportional Reinsurance |
| NP | Non-Proportioanl Reinsurance |
| FP | Facultative Proportional Reinsurance |
| FNP | Facultative Non-Proportioanl Reinsurance |
| O | Other Risk Mitigation |
| FO | Other Risk Mitigation Facultative |

### LOB Values
The LOB values are as per Attachment 3 of FSI 4.3. The line (and sub-line) of business is combine into a single value.

| Key | Description |
|-----|-------------|
| 1a | Motor - Personal lines |
| 1b | Motor - Commercial lines |
| 2a | Property - Personal lines |
| 2b | Property - Commercial lines |
| 3i | Agriculture - Crop |
| 3ii | Agriculture - Equipment |
| 3iii | Agriculture - Other |
| 4i | Engineering - Liability |
| 4ii | Engineering - Other |
| 5i | Marine - Property |
| 5ii | Marine - Liability |
| 6i | Aviation - Property |
| 6ii | Aviation - Liability |
| 7i | Transport - Property |
| 7ii | Transport - Liability |
| 8i | Rail - Property |
| 8ii | Rail - Liability |
| 9 | Legal Expense |
| 10i | Liability - Directors and officers |
| 10ii | Liability - Employers liability |
| 10iii | Liability - Fidelity guarantee |
| 10iv | Liability - Product liability |
| 10v | Liability - Professional indemnity |
| 10vi | Liability - Public liability |
| 10vii | Liability - Other |
| 11 | Consumer Credit |
| 12 | Trade Credit |
| 13 | Guarantees |
| 14 | Accident and Health |
| 15 | Travel |
| 16i | Miscellaneous - Warranty |
| 16ii | Miscellaneous - Pet insurance |
| 16iii | Miscellaneous - Other |
| 17i | Terrorism - Motor |
| 17ii | Terrorism - Property |
| 17iii | Terrorism - Engineering |
| 17iv | Terrorism - Other |
| 18a | Reinsurance - Proportional Treaty |
| 18b | Reinsurance - Non-Proportional Treaty |
| 18c | Reinsurance - Other insurance risk mitigation Treaty |
| 18d | Reinsurance - Proportional Facultative |
| 18e | Reinsurance - Non-Proportional Facultative |
| 18f | Reinsurance - Other insurance risk mitigation Facultative |

**Note:** Magnus will, for the premium and reserve risk calculation, map the LOB to the correct mapping table where the user has selected the LOB Type as being either of NP, FNP, O, FO. That is teh LOB vlaue will be replaced with the respective 18b, 18c, 18e, 18f.

## Different Output Values
`PremRes` outputs 4 different type of output vlaues being:
* **Gross:** The gross clacualtion of premium and reserve risk.
* **Net:** The net clacualtion of premium and reserve risk based on the net figures provided.
* **Calculated Net:** The net clacualtion of premium and reserve risk based on populated reinsurance arrangements.
* **Counteparty:** The impact of the counterparty on the claculated premium adn reserve risk.

Net and Clacualted Net figures are provided as the author has found this to be a very useful check to ensure that the populated reinsurance structure results in reasonanble results. Very often a reisnurance structure may be omitted. Users of Magnus should be aware of the Paragraph 5.16 of FSI 4.3 whcih ctates:

_Earned premiums should be net of applicable reinsurance. Applicable reinsurance includes proportional reinsurance (e.g. surplus) and certain non-proportional reinsurance (e.g. risk excess-of-loss), to the extent that they can be allocated to a specific (sub-)line of business._

There are different interpretatiosn of this formula that are applied across teh industry.

## Output Format

There are two output formats supported by the function. This inlcudes a normalised (long) output and a wide output. Generally the logn output is preferred as it will be used by other functions within Magnus.

### Normalized Format (bNormalise = True)

Returns a 6-column table with headers:

| Column | Description |
|--------|-------------|
| level | Grouping level name (or "__overall__" for total) |
| level value | Specific value within the grouping level |
| peril | Always "overall" (for premium & reserve combined) |
| value group | Type of charge: "gross charge", "net charge", "calculated net charge", or "counterparty" |
| value type | Specific counterparty ID (for counterparty rows) or repeats value group |
| value | Capital charge amount |

**Counterparty Impact:** Rows with `value group = "counterparty"` show the incremental impact of that specific reinsurer (difference from calculated net).

### Pivot Format (bNormalise = False)

Returns a matrix with:
- **Rows:** Hierarchical levels (one "__overall__" row, then individual level values)
- **Columns:** 
  - Columns 0-1: Level identifier and value
  - Column 2: Gross charge
  - Column 3: Net charge  
  - Column 4: Calculated net charge
  - Columns 5+: Individual counterparty impacts (named by counterparty_id)

## Usage Examples

### Basic Usage (No Hierarchical Grouping)

```vba
' Calculate overall premium and reserve risk
PremRes(rPremRes, rShare, 0, True)
```

### With Two Levels of Grouping

```vba
' Calculate with product and channel breakdown for example
PremRes(rPremRes, rShare, 2, True)

' Result includes:
' - Overall portfolio view
' - Product-level view (level_1)
' - Channel-level view (level_2)
```

### Pivot Format Output

```vba
' Get wide format wit 1 levle of reporting
PremRes(rPremRes, rShare, 1, True)
```
## Error Handling

The function returns `CVErr(xlErrValue)` if it incurs an error. This could be as a result of various factors.

## Known Limitations
`PremRes` doesn't allow for the geogrpahical diversification that is allowed under Paragraph 5.19 of FSI 4.3.

## Dependencies

The function relies on several helper functions and custom classes:

**Helper Functions:**
- `PrepareLOB()` - LOB remapping and data prep
- `CalculateNet()` - Net position calculation
- `PrepareRI()` - Reinsurance aggregation
- `PrepareCorrMatrix()` - Correlation/charge matrix setup
- `CreatePivotMatrix()` - Dimensional aggregation
- `EinsumIJLJKKIL()` - Einstein summation for correlation
- `Unique()` - Extract unique values with positioning
- `colPos()` / `RowPos()` - Column/row lookup utilities
- `MaxCollection()` - Find maximum position in collection
- `ExistsInCollection()` - Check collection membership

**Custom Classes:**
- `clsPos` - Position tracking for unique values
- `clsValue` - Value aggregation with sub-collections

## Version History

| Version | Date | Changes |
|---------|------|---------|
| 1.0 | 13 January 2026 | Initial implementation |

## Contributing

Please see the main [Magnus repository](https://github.com/clive-africa/magnus) for contribution guidelines.

## License

This function is part of the Magnus project and is subject to the project's license terms.
