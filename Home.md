# sentinel - SAM Capital Calculation Tool

## Overview

Sentinel is a comprehensive Excel-based tool designed to streamline Solvency Assessment and Management (SAM) capital calculations for South African short-term insurers. Currently implemented as an Excel workbook with VBA modules, Sentinel will be published as an Excel Add-in to provide seamless integration with existing actuarial workflows.

## Purpose

For far too long the South African non-life industry, actuarial professionals and many insurance companies have "made do" with processes and tools that are not appropriate for the regular calculation of SAM capital requirements. We require proper tools to calculate regulatory capital under the SAM framework. Sentinel aims to partly addresses this need by providing:

- **Automated Capital Calculations**: Non-life capital requirement calculations including premium and reserve risk, natural catastrophe risk, factor based and non-proportional capital requirements
- **Multi-dimensional Analysis**: Support for complex organizational structures and reinsurance arrangements
- **Regulatory Compliance**: Built specifically for SAM requirements applicable to South African insurers
- **Efficiency**: Replaces manual calculation workbooks with automated, auditable functions

## Key Features

### Current Functionality

#### 🌊 Scenario Based Natural Catastrophe Capital (Nat Cat)
- Calculates scenario based natural catastrophe capital requirements for natural perils (earthquake, hail, horizontal.)
- Applies regulatory based calculations
- Caters for mapping of postal codes as per regulatory requirements

#### 🌊 Factor Based Natural Catastrophe Capital (Factor Nat Cat)
- Calculates factor based capital requirements for natural perils (earthquake, flood, storm, etc.)
- Applies regulatory factor-based approach
- Handles 19 distinct natural catastrophe perils
- Automatic LOB exclusions per regulatory requirements

#### 📊 Non-Proportional Catastrophe Capital (Factor NP Cat)
- Specialized calculations for non-proportional treaties
- Excess of loss cover analysis
- Supports 3 aggregate peril categories
- LOB-specific inclusion rules

#### 🔄 Reinsurance Integration
- Net capital calculation after reinsurance recoveries
- Multi-layer treaty handling
- Counterparty allocation and tracking
- Pro-rata recovery distribution

#### 🏢 Organizational Structure Support
- Multiple organizational levels (company, division, branch, etc.)
- Flexible aggregation across any number of levels
- Maintains consistency across all aggregation points

### Technical Capabilities
sentinel uses efficient tensor operations for multi-dimensional calculations. This allows for the calculation of capital requirements at various levels of diversification and aggregation.


## Installation

### Current Version (Excel Workbook)

1. Download the latest release from the [Releases](https://github.com/clive-africa/sentinel/releases) page
2. Open the Excel file in Microsoft Excel (2016 or later recommended)
3. Enable macros when prompted

### Requirements

- Microsoft Excel 2016 or later
- Windows operating system (recommended)
- Macros must be enabled
