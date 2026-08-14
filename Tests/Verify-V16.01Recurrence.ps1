$ErrorActionPreference = "Stop"

$release = Join-Path (Split-Path -Parent $PSScriptRoot) "bin\Release"
[Environment]::CurrentDirectory = $release
$assemblyPath = Join-Path $release "RS Warranty 2.0.0 V16.01.exe"
$assembly = [Reflection.Assembly]::LoadFrom($assemblyPath)

$loadType = $assembly.GetTypes() | Where-Object Name -eq "LoadExcelData"
$filterType = $assembly.GetTypes() | Where-Object Name -eq "WeibullFilter"
$modeType = $assembly.GetTypes() | Where-Object Name -eq "BatchAnalysisMode"

$warranty = [Array]::CreateInstance([object], [int[]](7, 7), [int[]](1, 1))
1..7 | ForEach-Object { $warranty.SetValue("Header$_", 1, $_) }

# Row order is intentionally not chronological, and the serial number case varies.
$rows = @(
    @("S001", [datetime]"2023-02-11", "A", "P1", [datetime]"2023-01-01"),
    @("s001", [datetime]"2023-02-01", "A", "P1", [datetime]"2023-01-01"),
    @("S001", [datetime]"2023-03-01", "A", "P1", [datetime]"2023-01-01"),
    @("S001", [datetime]"2023-03-05", "B", "P2", [datetime]"2023-01-01"),
    @("", [datetime]"2023-02-20", "A", "P1", [datetime]"2023-01-01"),
    @("S002", [datetime]"2023-02-15", "A", "P1", [datetime]"2023-01-01")
)

for ($index = 0; $index -lt $rows.Count; $index++) {
    $rowIndex = $index + 2
    $warranty.SetValue($rows[$index][0], $rowIndex, 1)
    $warranty.SetValue($rows[$index][1], $rowIndex, 3)
    $warranty.SetValue(0, $rowIndex, 4)
    $warranty.SetValue($rows[$index][2], $rowIndex, 5)
    $warranty.SetValue($rows[$index][3], $rowIndex, 6)
    $warranty.SetValue($rows[$index][4], $rowIndex, 7)
}

$sales = [Array]::CreateInstance([object], [int[]](2, 2), [int[]](1, 1))
$sales.SetValue("Sales Month", 1, 1)
$sales.SetValue("Sales Number", 1, 2)
$sales.SetValue([datetime]"2023-01-01", 2, 1)
$sales.SetValue(10, 2, 2)

$filter = [Activator]::CreateInstance($filterType)
$filterType.GetField("RepairCode").SetValue($filter, "A")
$filterType.GetField("PartCode").SetValue($filter, "P1")
$filterType.GetField("Year").SetValue($filter, 0)
$filterType.GetField("Month").SetValue($filter, 0)
$filterType.GetField("AnalysisMode").SetValue($filter, [Enum]::Parse($modeType, "Overall"))
$filterType.GetField("AnalysisEndDate").SetValue($filter, [datetime]"2023-04-01")

$method = $loadType.GetMethod("BuildWeibullData", [Reflection.BindingFlags]"NonPublic,Static")
$arguments = [object[]]@($filter, $warranty, $sales)
$result = $method.Invoke($null, $arguments)
$resultType = $result.GetType()

$ttfValues = @($resultType.GetField("TTFList").GetValue($result) | Sort-Object)
$actualTtf = $ttfValues -join ","
$expectedTtf = "10,18,31,45,50"
$recurrentIntervals = $resultType.GetField("RecurrentIntervalCount").GetValue($result)
$recurrentFailures = $resultType.GetField("RecurrentFailureCount").GetValue($result)
$invalidRecurrent = $resultType.GetField("InvalidRecurrentIntervalCount").GetValue($result)

if ($actualTtf -ne $expectedTtf) {
    throw "TTF mismatch. Expected $expectedTtf; actual $actualTtf."
}
if ($recurrentIntervals -ne 2 -or $recurrentFailures -ne 2 -or $invalidRecurrent -ne 0) {
    throw "Recurrence counters mismatch: intervals=$recurrentIntervals failures=$recurrentFailures invalid=$invalidRecurrent."
}

[pscustomobject]@{
    Status = "PASS"
    TTFValues = $actualTtf
    RecurrentIntervals = $recurrentIntervals
    RecurrentFailures = $recurrentFailures
    InvalidRecurrentIntervals = $invalidRecurrent
} | Format-List
