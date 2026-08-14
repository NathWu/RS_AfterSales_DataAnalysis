param(
    [Parameter(Mandatory = $true)]
    [string]$SourceWorkbook
)

$ErrorActionPreference = "Stop"

if (-not (Test-Path -LiteralPath $SourceWorkbook -PathType Leaf)) {
    throw "Workbook not found: $SourceWorkbook"
}

$release = Join-Path (Split-Path -Parent $PSScriptRoot) "bin\Release"
[Environment]::CurrentDirectory = $release
$assemblyPath = Join-Path $release "RS Warranty 2.0.0 V16.01.exe"
$assembly = [Reflection.Assembly]::LoadFrom($assemblyPath)
$loadType = $assembly.GetTypes() | Where-Object Name -eq "LoadExcelData"

$loadType.GetProperty("SourceFilePath").SetValue($null, $SourceWorkbook)
$parameters = $loadType.GetMethod("GetCalculationParameters").Invoke($null, $null)
$candidateCombinations = $parameters.GetType().GetField("CodeCombinationList").GetValue($parameters)

$dataArguments = [object[]]@($null, $null)
$loadType.GetMethod("LoadAllData").Invoke($null, $dataArguments)
$filterArguments = [object[]]@($candidateCombinations, $dataArguments[0], $dataArguments[1])
$retainedCombinations = $loadType.GetMethod("GetValidFailureCombinationsFromBuffer").Invoke($null, $filterArguments)

[pscustomobject]@{
    Workbook = $SourceWorkbook
    SourceCombinations = $candidateCombinations.Count
    RetainedWithValidFailure = $retainedCombinations.Count
    ExcludedEmpty = $candidateCombinations.Count - $retainedCombinations.Count
    FirstRetained = @($retainedCombinations | Select-Object -First 5 | ForEach-Object {
        "$($_.Item1)|$($_.Item2)"
    }) -join ", "
} | Format-List
