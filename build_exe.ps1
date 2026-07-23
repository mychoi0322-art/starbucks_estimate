$ErrorActionPreference = "Stop"

$ProjectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$Python = "python"
$App = Join-Path $ProjectRoot "src\starbucks_estimate_calculator.py"
$Dist = Join-Path $ProjectRoot "dist"
$Build = Join-Path $ProjectRoot "build\pyinstaller"
$Spec = Join-Path $ProjectRoot "build\spec"

& $Python -m PyInstaller `
  --clean `
  --onefile `
  --windowed `
  --name SampleEstimateCalculator `
  --distpath $Dist `
  --workpath $Build `
  --specpath $Spec `
  --hidden-import _tkinter `
  $App

Write-Host "빌드 완료: $Dist\SampleEstimateCalculator.exe"
