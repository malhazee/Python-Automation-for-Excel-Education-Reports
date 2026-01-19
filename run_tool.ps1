param(
    [string]$InputPath = "sample_input.xlsx",
    [string]$OutputPath = "output.xlsx",
    [int]$Parts = 4,
    [string]$MaxList = "",
    [int]$Max = 5,
    [string]$NameCol = "Name",
    [string]$TotalCol = "Total",
    [int]$Total = -1,
    [int]$Seed = 42
)

# Simple interactive helper to run grades_tool.py
$python = Join-Path $PSScriptRoot ".venv/Scripts/python.exe"
if (-not (Test-Path $python)) {
    Write-Host "Python venv not found at $python. Please create/activate environment." -ForegroundColor Red
    exit 1
}

Write-Host "=== Grades Tool Helper ===" -ForegroundColor Cyan

# Prompt overrides if user wants
$inp = Read-Host "Input file path (default: $InputPath)"
if ($inp) { $InputPath = $inp }
$outp = Read-Host "Output file path (default: $OutputPath)"
if ($outp) { $OutputPath = $outp }
$partsIn = Read-Host "Number of parts (default: $Parts)"
if ($partsIn) { $Parts = [int]$partsIn }

$maxListIn = Read-Host "Max list per part (comma, leave empty to use single max) (current: $MaxList)"
if ($maxListIn -ne "") { $MaxList = $maxListIn }
$maxIn = Read-Host "Single max per part (used if no max list) (default: $Max)"
if ($maxIn) { $Max = [int]$maxIn }

$nameColIn = Read-Host "Name column (default: $NameCol)"
if ($nameColIn) { $NameCol = $nameColIn }
$totalColIn = Read-Host "Total column name (leave empty to use global total; current: $TotalCol)"
if ($totalColIn -ne "") { $TotalCol = $totalColIn }
$totalIn = Read-Host "Global total (used if no total column; -1 to skip) (current: $Total)"
if ($totalIn) { $Total = [int]$totalIn }
$seedIn = Read-Host "Random seed (default: $Seed)"
if ($seedIn) { $Seed = [int]$seedIn }

# Build argument list
$argsList = @("grades_tool.py", $InputPath, "--parts", $Parts, "--output", $OutputPath, "--name-col", $NameCol, "--seed", $Seed)

if ($MaxList -ne "") {
    $argsList += @("--max-list", $MaxList)
} else {
    $argsList += @("--max", $Max)
}

if ($TotalCol -ne "") {
    $argsList += @("--total-col", $TotalCol)
}
if ($Total -ge 0) {
    $argsList += @("--total", $Total)
}

Write-Host "Running: $python $($argsList -join ' ')" -ForegroundColor Yellow
& $python @argsList
