# ReliaSoft Warranty Processor V16.01 README

## Purpose

ReliaSoft Warranty Processor V16.01 calculates 2-parameter Weibull beta/eta values from a warranty Excel workbook by using ReliaSoft 2026 and `ReliaSoftAPI26.dll`. It can create URD models from the result workbook and transfer the corresponding life data to the ReliaSoft Data Warehouse (RDW).

V16.01 retains the V16 interface and all V15 recurrence, URD and RDW behavior. It adds a valid-failure combination precheck so a Repair Code x Change Part Code pair with no valid failures anywhere in the source population is omitted from the result workbook and all downstream planning.

## Required Environment

- Windows x64 and .NET Framework 4.8.
- Microsoft Excel installed.
- ReliaSoft 2026 installed and activated with API access.
- Warranty data on sheet 1 and Sales data on sheet 2.

## Source Build

The public repository does not include ReliaSoft, DevExpress or other licensed runtime DLLs. The project resolves `ReliaSoftAPI26.dll` and `ReliaSoftAPI.targets` from the standard local ReliaSoft 2026 installation directory. Restore the `packages.config` NuGet dependency before building, then build `Release | Any CPU` with Visual Studio 2022 or MSBuild. The project target is x64 and requires a licensed ReliaSoft 2026 installation on the build machine.

The installable release package is distributed separately; it is not committed to Git because it contains licensed runtime dependencies and exceeds GitHub's normal source-file size limit.

## User Interface

The window title is `ReliaSoft Warranty Processor`. V16.01 organizes the application into two fixed workflow panels:

- `Analysis`: source workbook, By Month/Overall mode, Min Failures, Mark Count and `Calculate Weibull`.
- `Repository`: repository file, results workbook, `Create URD` and `Transfer to RDW`.

The interface uses Segoe UI, restrained charcoal/teal/blue colors, flat buttons, aligned path fields, compact `...` browse buttons with tooltips, a segmented Calculation Mode control and a bottom status bar. The status bar reports readiness, calculation state, URD state and RDW launch state. RDW continues to run in the background after it is started.

The visual redesign preserves the existing control IDs and event handlers. It does not change workbook filters, Weibull methods, life-data construction, naming, overwrite behavior or repository API calls.

## Source Workbook Layout

Warranty sheet (sheet 1):

- Column 1: `Serial Number`, used to identify repeated failures of the same unit.
- Column 3: `Repair Created Date`, the failure/event date.
- Column 4: source TTF/usage value. V16.01 ignores this column for Weibull fitting because the JMC source uses it for mileage.
- Column 5: Repair Code.
- Column 6: Change Part Code.
- Column 7: `ship date`, the sale/ship date.

Sales sheet (sheet 2):

- Column 1: `Sales Month`, used as the sale date for sales units without a Warranty record.
- Column 2: Sales quantity.

Excel numeric dates, true date cells, and text dates such as `2025/09/23`, `2025-09-23`, `2025.09.23` and `20250923` are supported.

## Life Data Rules

### First Same-Mode Occurrence

For the first occurrence of a Repair Code x Change Part Code failure mode on a nonblank Serial Number:

`TTF days = Repair Created Date (column 3) - ship date (column 7)`

### Recurrent Same-Mode Occurrence

Warranty rows are ordered by `Repair Created Date` within each nonblank Serial Number and exact Repair Code x Change Part Code combination. For the second and every later occurrence of that same failure mode on the same Serial Number:

`Recurrent TTF days = current Repair Created Date - previous Repair Created Date for the same Serial Number and failure mode`

Examples:

- First `S001 / A / PART-1` failure: repair date minus ship date.
- Second `S001 / A / PART-1` failure: second repair date minus first repair date.
- Third `S001 / A / PART-1` failure: third repair date minus second repair date.
- `S001 / B / PART-1` is a different failure mode and starts its own occurrence sequence.

The ordering is based on parsed dates, not worksheet row order. Serial Number comparison ignores letter case and trims surrounding spaces. Repair Code and Change Part Code remain the exact trimmed failure-mode key used by the existing calculations.

Blank Serial Number rows are never grouped together. Each blank-serial row keeps the legacy first-occurrence rule: repair date minus ship date.

Only positive day values are used. A recurrent interval of zero or less is excluded and counted in the log. Column 4 mileage is not sent to Weibull++ or RDW.

- A row matching the selected Repair Code x Change Part Code is a failure at its calculated TTF days.
- A row for another code combination is a suspension at its own calculated TTF days.
- A Warranty row with an invalid date, missing date or nonpositive first/recurrent interval is excluded and counted in `RS Warranty.log`.
- A Warranty row whose ship month has no corresponding Sales month is excluded, keeping the warranty population within the Sales population.

The observation end date is the latest valid `Repair Created Date` in Warranty column 3. For a sold unit with no usable Warranty row:

`Censor days = Observation end date - Sales Month date`

For each sales month, the number of additional suspensions is:

`Sales quantity - valid Warranty rows shipped in that sales month`

Failures and all suspensions therefore use calendar days. A same-mode recurrence contributes an additional failure interval. Consequently, when recurrent events exist, the number of life-data event records can exceed the number of sold units; this is intentional for the requested recurrence-interval method and is logged separately from data-quality excesses.

### Engineering Interpretation

V16.01 sends recurrence intervals to an ordinary Weibull life-data analysis as requested. This assumes the intervals are suitable Weibull observations after repair. ReliaSoft also provides Recurrent Event Data Analysis (RDA) for repairable systems, where failures are modeled as recurring events over system age. Use RDA instead when repair does not restore the unit to a renewal condition or when failure intensity over calendar/system age is the engineering objective.

## Calculation Modes

Choose a mode in the `Calculation Mode` panel before pressing `Calculate Weibull` or `Transfer to RDW`.

### By Month

- The result workbook has one row per Sales month.
- The Warranty population is restricted by ship year and month.
- Each actual Repair Code x Change Part Code pair has one analysis in each month.
- RDW creates one RawDataSet per actual combination and Sales month.
- RDW name: `<RepairCode>_<PartCode>_<yyyymm>`.
- Result file: `WeibullResults_<source workbook name>.xlsx`.

### Overall

- The result workbook has exactly one row named `Overall`.
- Every valid Sales month contributes to one all-period data set for each actual Repair Code x Change Part Code pair.
- Target-combination events are failures across all months.
- Other-combination events are suspensions across all months.
- Every Sales cohort contributes its unobserved quantity as suspensions at `Observation end date - Sales Month date`.
- RDW creates exactly one RawDataSet per actual combination, without a monthly loop.
- RDW name: `<RepairCode>_<PartCode>_Overall`.
- Result file: `WeibullResults_<source workbook name>_Overall.xlsx`.

V16.01 first discovers Repair Code x Change Part Code combinations that actually occur together in the Warranty sheet; it never creates a Cartesian product. Before writing result headers, it scans those candidates and retains only combinations with at least one valid failure.

A failure is valid for this precheck only when:

- Repair Code and Change Part Code match the candidate combination after trimming surrounding spaces.
- Ship date and Repair Created Date can be parsed.
- The ship month exists as a numeric-quantity month in the Sales sheet.
- First-occurrence TTF or same-mode recurrent interval is greater than zero days.

For By Month results, a combination is retained when it has at least one valid failure in any Sales month; an individual month can still contain no failures for that retained combination. For Overall results, the same scan covers the complete Sales population. A combination with zero valid failures across the full population is not written to the result workbook and is not included in RDW name planning.

This precheck is independent from `Min Failures`. A retained combination with one or more valid failures but fewer than `Min Failures` remains visible and produces `NaN`, preserving the existing minimal-failure rule.

## Weibull Method and Quality Rules

For each code combination and selected scope:

- Failure count below `Min Failures`: output `NaN`; fitting and RDW transfer are skipped.
- Failure count from `Min Failures` through `5`: try RRX with median ranking.
- If RRX fails: retry the same data with MLE.
- Failure count of `6` or more: use MLE directly.
- A failed final fit or missing beta/eta produces `NaN` and a log entry.

`Min Failures` defaults to `5`; `Mark Count` defaults to `10`. Numeric result cells and RDW names below `Mark Count` failures are marked red or prefixed with `*`, respectively. `NaN` is not colored.

The values currently shown on the panel are copied into both calculation and RDW transfer before each run.

## Result, URD and RDW Correspondence

For the same Calculation Mode, combination and scope, Weibull calculation and RDW call the same life-data builder with the same:

- Repair Code and Change Part Code.
- Monthly or Overall scope.
- Observation end date.
- Failure and other-mode suspension rules.
- Unobserved Sales suspension rules.
- `Min Failures` threshold.

Example Overall mapping for combination `A-B`:

- Result columns: `A-B Beta` and `A-B Eta`, row `Overall`.
- URD names: `WB_A-B_Overall` and `WB_A-B_OverallURD`.
- RDW name: `A_B_Overall` (or `*A_B_Overall` when below Mark Count).

`Run Create URD` reads the selected result workbook. Select the `_Overall.xlsx` result when creating Overall URDs and the non-suffixed result when creating Monthly URDs.

## RDW Transfer Behavior

`Run Transfer RDW` reads the Calculation Mode radio button at the moment it is pressed. It does not depend on whether `Excute Calculate` was run first.

Both Weibull calculation and RDW transfer use the same cached recurrence index and the same first/recurrent TTF values. An RDW failure row created from a same-mode recurrence therefore has `StateTime` equal to the recurrence interval, not time since ship date.

RDW independently runs the same valid-failure combination precheck, so it remains aligned even when `Calculate Weibull` was not run in the current session. Zero-valid-failure combinations are excluded before duplicate detection and dataset-name planning.

The application checks for an existing starred or unstarred RawDataSet name before saving. The UI transfer command permits overwrite. Deletion is attempted only with a named dataset or a matched dataset object; no parameterless delete operation is used.

RDW processing runs in the background. Review `RS Warranty.log` and the metadata log beside the source workbook for the selected mode, planned names, saved sets and skipped sets.

## Log Checks

`RS Warranty.log` records:

- Calculation/RDW mode and scope count.
- The day-based life rule and observation end date.
- Same-serial/same-mode recurrent interval count, recurrent failure count and invalid recurrent interval count.
- Actual combination count and planned RDW name count.
- Source-combination, retained valid-failure-combination and excluded empty-combination counts.
- Extra unobserved-sales suspensions.
- Invalid/nonpositive lifetime rows.
- Warranty rows outside the Sales-month population.
- Future-sales suspensions skipped.
- RRX/MLE candidates, successes and failures.
- RDW save and skip totals.

## Version Notes

- V09: calculates actual Repair Code x Change Part Code pairs only.
- V10: evaluates each month independently.
- V11: adds text date parsing and RRX-first fitting for small samples.
- V12: adds By Month and Overall calculation modes.
- V13: uses `Repair Created Date - ship date` as day-based life data and day-based censoring.
- V14: applies Calculation Mode to RDW, uses actual combinations for RDW, and aligns Overall result/URD/RDW source data.
- V15: detects repeated same-mode failures by Serial Number and uses the interval since the previous occurrence as the second and subsequent failure time.
- V16: renames the UI to ReliaSoft Warranty Processor and introduces the Qt-style two-panel interface and status bar while preserving V15 core behavior.
- V16.01: excludes Repair Code x Change Part Code combinations with zero valid failures from result headers, Weibull processing and RDW planning while preserving `Min Failures` behavior for nonempty combinations.
