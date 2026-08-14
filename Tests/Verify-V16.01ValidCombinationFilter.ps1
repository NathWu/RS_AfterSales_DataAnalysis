$ErrorActionPreference = "Stop"

$release = Join-Path (Split-Path -Parent $PSScriptRoot) "bin\Release"
[Environment]::CurrentDirectory = $release
$assemblyPath = Join-Path $release "RS Warranty 2.0.0 V16.01.exe"
$assembly = [Reflection.Assembly]::LoadFrom($assemblyPath)

$loadType = $assembly.GetTypes() | Where-Object Name -eq "LoadExcelData"
$method = $loadType.GetMethod("GetValidFailureCombinationsFromBuffer", [Reflection.BindingFlags]"Public,Static")
if ($null -eq $method) {
    throw "GetValidFailureCombinationsFromBuffer was not found."
}

$warranty = [Array]::CreateInstance([object], [int[]](6, 7), [int[]](1, 1))
1..7 | ForEach-Object { $warranty.SetValue("Header$_", 1, $_) }

# Only A/P1 is valid. The other candidates cover invalid repair date,
# nonpositive TTF, a ship month absent from Sales, and no source row.
$rows = @(
    @("S001", [datetime]"2023-02-01", "A", "P1", [datetime]"2023-01-01"),
    @("S002", "not-a-date", "B", "P2", [datetime]"2023-01-01"),
    @("S003", [datetime]"2023-01-01", "C", "P3", [datetime]"2023-01-01"),
    @("S004", [datetime]"2023-03-01", "D", "P4", [datetime]"2023-02-01"),
    @("S005", [datetime]"2023-02-10", "", "", [datetime]"2023-01-01")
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

$tupleType = [System.Tuple``2].MakeGenericType([string], [string])
$listType = [System.Collections.Generic.List``1].MakeGenericType($tupleType)
$candidates = [Activator]::CreateInstance($listType)
$candidates.Add([Tuple]::Create([string]"A", [string]"P1"))
$candidates.Add([Tuple]::Create([string]"B", [string]"P2"))
$candidates.Add([Tuple]::Create([string]"C", [string]"P3"))
$candidates.Add([Tuple]::Create([string]"D", [string]"P4"))
$candidates.Add([Tuple]::Create([string]"E", [string]"P5"))

$arguments = [object[]]@($candidates, $warranty, $sales)
$result = $method.Invoke($null, $arguments)
$actual = @($result | ForEach-Object { "$($_.Item1)|$($_.Item2)" }) -join ","
$expected = "A|P1"

if ($actual -ne $expected) {
    throw "Valid-combination filter mismatch. Expected $expected; actual $actual."
}

[pscustomobject]@{
    Status = "PASS"
    SourceCombinations = $candidates.Count
    RetainedCombinations = $result.Count
    RetainedKeys = $actual
} | Format-List
