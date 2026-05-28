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
