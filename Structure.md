# Magnus VBA Project Structure

This document provides a comprehensive overview of the VBA code structure within the Magnus workbook. The project is organized into standard modules, class modules, and worksheet/workbook classes.

## Overview

The Magnus VBA project consists of:
- **5 Class Modules** - Custom classes for data structures and error handling
- **9 Standard Modules** - Core calculation logic, utilities, and profiling
- **1 Workbook Classe** - Workbook specific evetn fired on open.

## Standard Modules

Standard modules contain the core functionality of Magnus, including calculation routines, helper functions, and profiling capabilities.

### mPremRes

**Purpose:** Premium and Reserve Risk calculation implementation

**Code Size:** 48,995 characters

| Type | Name | Visibility | Description |
|------|------|------------|-------------|
| Function | PremRes | Public | Main UDF for premium and reserve risk calculation |
| Sub | CheckHeadings | Private | Validates required column headers in input data |
| Function | PrepareLOB | Private | Prepares and validates line of business data |
| Function | PrepareRI | Private | Prepares reinsurance structure data |
| Function | PrepareCorrMatrix | Private | Generates correlation matrix for diversification |
| Function | CreatePivotMatrix | Private | Creates pivot structures for aggregation |
| Sub | TensorMultiplication | Private | Performs tensor multiplication for risk aggregation |

### mHelper

**Purpose:** General utility functions for data manipulation and lookups

**Code Size:** 10,118 characters

| Type | Name | Visibility | Description |
|------|------|------------|-------------|
| Function | Unique | Public | Returns unique values from an array |
| Function | UniqueCombinations | Public | Returns unique combinations of multiple columns |
| Function | ColPos | Public | Finds column position in array |
| Function | AllPos | Public | Returns all positions matching criteria |
| Function | RowPos | Public | Finds row position in array |
| Function | GetPos | Public | Generic position lookup |
| Function | GetKey | Public | Generates key from values |
| Function | ExistsInCollection | Public | Checks if item exists in collection |
| Function | AddMapping | Public | Adds mapping to collection |
| Function | MaxCollection | Public | Returns maximum value from collection |
| Function | Max | Public | Returns maximum of two values |
| Function | Min | Public | Returns minimum of two values |
| Function | LinearInterp | Public | Performs linear interpolation |

### mTimer

**Purpose:** High-resolution timing and performance profiling with statistical aggregation

**Code Size:** 25,759 characters

| Type | Name | Visibility | Description |
|------|------|------------|-------------|
| Sub | TimerStartCollection | Public | Starts collection of timing statistics |
| Sub | TimerEndCollection | Public | Ends collection and aggregates statistics |
| Sub | TimerStart | Public | Starts timing for a function |
| Sub | TimerStep | Public | Records timing for a step within function |
| Sub | TimerEnd | Public | Ends timing for current function |
| Sub | TimerReport | Public | Generates timing report to worksheet |
| Function | TimerGetStatistics | Public | Returns statistical data structure |
| Sub | TimerReset | Public | Resets current timing session |
| Sub | TimerResetStatistics | Public | Resets all accumulated statistics |
| Sub | InitializeFrequency | Private | Initializes high-resolution performance counter |
| Function | CounterToSeconds | Private | Converts counter ticks to seconds |
| Sub | PushFunction | Private | Pushes function onto call stack |
| Sub | PopFunction | Private | Pops function from call stack |
| Function | GetCurrentFunction | Private | Returns current function on stack |
| Sub | AddStep | Private | Adds timing step to current function |
| Function | CalculateFunctionTotal | Private | Calculates total time for function |
| Sub | UpdateStatisticsForFunction | Private | Updates aggregated statistics |
| Sub | UpdateStat | Private | Updates individual statistic |
| Function | GenerateStatisticalReport | Private | Generates statistical report array |
| Function | GenerateSingleRunReport | Private | Generates single run report array |
| Sub | OutputStatisticsToRange | Private | Outputs statistics to worksheet range |
| Sub | OutputSingleRunToRange | Private | Outputs single run to worksheet range |
| Sub | TestWorkbookRecalculation_100Times | Public | Test harness for workbook profiling |
| Function | GetOrCreateSheet | Private | Gets or creates worksheet for output |
| Sub | CreateFunctionSummary | Private | Creates function summary table |
| Sub | CreateComparisonReport | Private | Creates comparison report between runs |

### mProfile

**Purpose:** Workbook-level profiling across all UDF calls

**Code Size:** 17,445 characters

| Type | Name | Visibility | Description |
|------|------|------------|-------------|
| Sub | ProfileWorkbookRecalculations | Public | Profiles complete workbook recalculations |
| Function | CreateProfileReport | Private | Creates formatted profile report |
| Sub | CreateSummarySection | Private | Creates summary section of report |
| Sub | CreateFunctionSummaryTable | Private | Creates function-level summary table |
| Sub | FormatProfileSheet | Private | Applies formatting to profile sheet |
| Sub | ShowProfileSummary | Private | Displays profile summary to user |
| Sub | Test | Public | Test routine for profiling |

### mDivision

**Purpose:** Hierarchical division/level management for aggregation

**Code Size:** 4,075 characters

| Type | Name | Visibility | Description |
|------|------|------------|-------------|
| Function | AddDivision | Public | Adds division level to output structure |
| Function | CorrectPosition | Public | Corrects position indices for division levels |

### mGlobal

**Purpose:** Global setup and metadata initialization

**Code Size:** 6,514 characters

| Type | Name | Visibility | Description |
|------|------|------------|-------------|
| Function | Setup | Public | Initializes all metadata tables and mappings |
| Function | ZoneMapping | Private | Loads geographical zone mapping data |
| Function | NatCatCorr | Private | Loads natural catastrophe correlation data |
| Function | LowerUpper | Private | Converts between lower/upper bounds |

### mClipboard

**Purpose:** Clipboard utility for exporting arrays

**Code Size:** 1,320 characters

| Type | Name | Visibility | Description |
|------|------|------------|-------------|
| Sub | ExportArrayToClipboard | Public | Exports array data to Windows clipboard |

### mVersion

**Purpose:** Version information storage

**Code Size:** 1,752 characters

Contains version constants and metadata (no public functions).

### LICENSE

**Purpose:** Apache License 2.0 full text

**Code Size:** 10,581 characters

Contains the full Apache License 2.0 text as VBA comments (no executable code).

### NOTICE

**Purpose:** Copyright notice

**Code Size:** 793 characters

Contains copyright notice and license reference (no executable code).

## Class Modules

Class modules define custom data structures used throughout the Magnus calculations.

### clsError

**Purpose:** Error logging and tracking

**Code Size:** 3,067 characters

**Public Properties:**
- `ErrorNumber As Long` - Error number code
- `Source As String` - Source module/function name
- `Description As String` - Error description text
- `Caller As String` - Calling procedure name
- `col As Collection` - Collection of error instances

**Public Methods:**

| Type | Name | Visibility | Description |
|------|------|------------|-------------|
| Function | LogError | Public | Logs an error with details |
| Function | StartLog | Public | Initializes error logging |
| Function | GetErrors | Public | Returns collection of logged errors |

### clsPos

**Purpose:** Position mapping for array lookups

**Code Size:** 1,218 characters

**Public Properties:**
- `Key As String` - Lookup key
- `Position As Long` - Position/index value

**Public Methods:** None (data structure only)

### clsValue

**Purpose:** Named value with share for reinsurance structures

**Code Size:** 1,351 characters

**Public Properties:**
- `Name As String` - Value identifier
- `Share As Double` - Proportional share (0-1)
- `col As Collection` - Child collection

**Public Methods:**

| Type | Name | Visibility | Description |
|------|------|------------|-------------|
| Sub | Class_Initialize | Private | Initializes collection on instantiation |

### clsStepStatistics

**Purpose:** Statistical data for timing steps

**Code Size:** 851 characters

**Public Properties:**
- `StepKey As String` - Step identifier key
- `FunctionName As String` - Parent function name
- `StepName As String` - Name of timing step
- `CallCount As Long` - Number of times called
- `TotalTime As Double` - Cumulative time in seconds
- `MinTime As Double` - Minimum execution time
- `MaxTime As Double` - Maximum execution time
- `SumOfSquares As Double` - Sum of squared times (for stddev calculation)
- `NestLevel As Long` - Call stack nesting level

**Public Methods:** None (data structure only)

### clsProfiler

**Purpose:** Profiler instance for performance measurement

**Code Size:** 3,305 characters

**Public Properties:** None visible in code inspection

**Public Methods:** None visible in code inspection

*Note: This class may contain private implementation details not visible through macro extraction.*

## Worksheet/Workbook Classes

Worksheet classes provide sheet-specific functionality and event handling.

### ThisWorkbook

**Purpose:** Workbook-level events and initialization

**Code Size:** 2,036 characters

**Public Methods:**

| Type | Name | Visibility | Description |
|------|------|------------|-------------|
| Sub | Auto_Open | Public | Workbook initialization on open |

## Key Dependencies and Relationships

### Calculation Flow

```
PremRes (mPremRes)
├── CheckHeadings (mPremRes)
├── PrepareLOB (mPremRes)
│   └── Helpers (mHelper): Unique, ColPos, etc.
├── PrepareRI (mPremRes)
│   └── clsValue instances
├── PrepareCorrMatrix (mPremRes)
├── CreatePivotMatrix (mPremRes)
├── TensorMultiplication (mPremRes)
└── AddDivision (mDivision)
```

### Error Handling

```
All Modules
└── cErrorLog (Global instance of clsError)
    └── LogError, GetErrors methods
```

### Performance Profiling

```
Any Function
└── mTimer
    ├── TimerStart/TimerStep/TimerEnd
    └── mProfile
        └── ProfileWorkbookRecalculations
```

### Utility Functions

```
All Calculation Modules
└── mHelper
    ├── Array operations (Unique, UniqueCombinations)
    ├── Position lookups (ColPos, RowPos, AllPos)
    ├── Collection utilities (ExistsInCollection, AddMapping)
    └── Math utilities (Max, Min, LinearInterp)
```

## Global Objects

The following global objects are available throughout the project:

- `cErrorLog As clsError` - Global error logging instance
- `gTimer As mTimer` - Global timer instance for profiling
- `gMetadata As Collection` - Global metadata collections

## Module Dependencies

| Module | Depends On |
|--------|------------|
| mPremRes | mHelper, mDivision, mGlobal, clsError, clsPos, clsValue |
| mProfile | mTimer, clsStepStatistics |
| mTimer | clsStepStatistics |
| mDivision | mHelper |
| mGlobal | Metadata worksheet |
| mHelper | clsPos |

## Code Organization Principles

1. **Separation of Concerns**: Calculation logic (mPremRes) is separate from utilities (mHelper) and profiling (mTimer, mProfile)

2. **Error Handling**: Centralized through clsError class with global cErrorLog instance

3. **Data Structures**: Custom classes (clsPos, clsValue, clsStepStatistics) encapsulate related data

4. **Visibility**: Core algorithms are Private, only main UDFs and utilities are Public

5. **Modularity**: Helper functions are reusable across different calculation modules

6. **Performance**: Dedicated profiling infrastructure (mTimer, mProfile, clsStepStatistics) for optimization

## Version Information

This structure documentation reflects the Magnus Premium and Reserve Risk workbook as of version 0.1.0 (January 20, 2026).

## License

All VBA code in the Magnus project is licensed under the Apache License 2.0. See the LICENSE module for full text.

---

*For detailed documentation on specific functions and their usage, please refer to the individual function documentation pages in the Magnus wiki.*
