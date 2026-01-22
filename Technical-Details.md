The sections below detail some of the detailed technical assumptions and calculations that take place in Magnus. When building a 'model' like Magnus there are usually very detailed implicit and explicit assumptions that need to be considered. These assumptions are often not detailed in technical specifications - in these cases some judgement has to be applied.

# Premium and Reserve Risk

## Mapping of Classes and Sub-Classes
There is, in my view, a mis-alignment between FSI 4.3 and the Annual Return. There are various sub-classes which must be populated that are not detailed in the FSI. It is not clear how the different classes should be mapped and/or they should be combined together.

## Mapping on Non-Proportional Arrangements
Similar to the issue above the FSI is not explicitly clear on what should happen with non-optional (and similar) insurance arrangements.

## FP Existing and FP Future
There is no explicit requirement to take ensure that the FP Existing and FP Future premiums are non-negative. It is a very unlikely scenario but Magnus allows for these figures to me negative. There is a cap to ensure that the entire premium figure is non-negative.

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