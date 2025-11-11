## Usage

### Basic Workflow

1. **Data Preparation**
   - Prepare your premium and reserve data according to the template format
   - Ensure all required columns are present (see Data Format section)
   - Set inclusion flags for factor-based calculations

2. **Configuration**
   - Select calculation type (Natural Cat or Non-Proportional)
   - Specify organizational levels to analyze
   - Configure reinsurance structures (optional)

3. **Execution**
   ```vba
   ' Example: Calculate Natural Catastrophe capital with 2 organizational levels
   =FactorNatCat(PremiumData, 2)
   
   ' Example: Include reinsurance calculations
   =FactorNatCat(PremiumData, 2, Contracts, Counterparties, Programmes)
   ```

4. **Results**
   - Review capital charges by level, peril, and structure
   - Analyze gross vs. net positions
   - Export results for reporting

### Data Format

Your input data should include the following columns:

| Column | Description | Required |
|--------|-------------|----------|
| level_1 | Primary organizational level | Yes |
| level_2 | Secondary organizational level | Optional |
| lob_type | Line of business type (P/NP/FP/FNP/O/FO) | Yes |
| lob | Specific LOB code (1a, 2b, etc.) | Yes |
| gross_p | Current period gross premium | Yes |
| gross_p_last | Prior period gross premium | Optional |
| ri_structure | Reinsurance structure identifier | Optional |
| include_factor_cat | Include in Nat Cat calculation (Y/N) | Yes |
| include_np_cat | Include in NP Cat calculation (Y/N) | Yes |