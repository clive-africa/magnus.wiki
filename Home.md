# Magnus

Magnus is a comprehensive Excel-based tool designed to streamline Solvency Assessment and Management (SAM) capital calculations for South African short-term insurers. Currently implemented as an Excel workbook with VBA modules, Magnus will be published as an Excel Add-in to provide seamless integration with existing actuarial workflows.

## Purpose

The South African non-life insurance industry needs robust, modern tools for calculating SAM capital requirements. Many insurance companies and actuarial professionals have relied on processes and tools that are not optimal for regular calculation of SAM capital requirements. Magnus aims to address this need by providing:

- **Automated Capital Calculations**: Non-life capital requirement calculations including premium and reserve risk, natural catastrophe risk, factor-based and non-proportional capital requirements
- **Multi-dimensional Analysis**: Support for complex organizational structures and reinsurance arrangements
- **Regulatory Compliance**: Built specifically for SAM requirements applicable to South African insurers
- **Efficiency**: Replaces manual calculation workbooks with automated, auditable functions

## Features
### :bar_chart: Premium and Reserve Risk
 - Support sthe claculation of premium and reserve risk.
 - The calcualtion allows for gross, net, calculated net figures and the impact of counterparties.

### 🏢 Divisional Calculations
- Calcualtiosn can be produced across multiple organizational levels (company, division, branch, etc.)
- Flexible aggregation across any number of levels

## Development Features
Many of these features are currently in draft format and will be released once testing is complete.

### 🌊 Scenario Based Natural Catastrophe Capital (Nat Cat)
- Calculates scenario-based natural catastrophe capital requirements for natural perils (earthquake, hail, horizontal, etc.)
- Applies regulatory-based calculations
- Caters for mapping of postal codes as per regulatory requirements

### 🌊 Factor Based Natural Catastrophe Capital (Factor Nat Cat)
- Calculates factor-based capital requirements for natural perils (earthquake, flood, storm, etc.)
- Applies regulatory factor-based approach
- Handles 19 distinct natural catastrophe perils
- Automatic LOB exclusions per regulatory requirements

### 📊 Non-Proportional Catastrophe Capital (Factor NP Cat)
- Specialized calculations for non-proportional treaties
- Excess of loss cover analysis
- Supports 3 aggregate peril categories
- LOB-specific inclusion rules

### 🔄 Reinsurance Integration
- Net capital calculation after reinsurance recoveries
- Multi-layer treaty handling
- Counterparty allocation and tracking
- Pro-rata recovery distribution

