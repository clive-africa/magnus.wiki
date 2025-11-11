The sections below detail some of the detailed technical assumptions and calculations that take place in sentinel.

#Technical Capabilities
sentinel uses efficient tensor operations for multi-dimensional calculations. This allows for the calculation of capital requirements at various levels of diversification and aggregation. These operations, though complex, allow for significant speed improvements when compared to other (looping and similar) calculations.

# Natural Catastrophe Exclusions
The following LOBs are automatically excluded from Nat Cat calculations:
- 3i (Credit)
- 9 (Guarantee)
- 15 (Miscellaneous)
- 17i-17iv (Legal expenses variants)

# Natural Catastrophe Mappings
- Non-Proportional (NP) → 18b (except marine)
- Facultative Non-Prop (FNP) → 18e (except marine)
- Other (O) → 18c
- Facultative Other (FO) → 18f