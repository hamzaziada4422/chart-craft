# Silent-install the setup EXE, then run both EXEs' hidden self-test.
param([Parameter(Mandatory)][string]$Dist, [Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Out | Out-Null
$Out = (Resolve-Path $Out).Path
$failed = @()

function Invoke-App($name, $exe, $arguments) {
  $p = Start-Process -FilePath $exe -ArgumentList $arguments -PassThru
  if (-not $p.WaitForExit(180000)) { $p.Kill(); $script:failed += "$name timed out"; return }
  if ($p.ExitCode -ne 0) { $script:failed += "$name exited with $($p.ExitCode)" } else { Write-Host "ok: $name" }
}

function Test-Report($name, $folder) {
  $file = Join-Path $folder 'report.json'
  if (-not (Test-Path $file)) { $script:failed += "$name wrote no report"; return }
  $report = Get-Content $file -Raw
  Write-Host $report
}

$setup = (Get-ChildItem $Dist -Filter '*-setup.exe' | Select-Object -First 1).FullName
$portable = (Get-ChildItem $Dist -Filter '*-portable.exe' | Select-Object -First 1).FullName

Invoke-App 'silent install' $setup @('/S')
$app = Get-ChildItem "$env:LOCALAPPDATA\Programs" -Recurse -Filter 'Chart Craft.exe' -ErrorAction SilentlyContinue | Select-Object -First 1
if (-not $app) { throw 'The installer did not put Chart Craft.exe on the machine.' }

Invoke-App 'installed app self-test' $app.FullName @('--smoke', "`"$Out\installed`"")
Test-Report 'installed app' "$Out\installed"
$deck = (Resolve-Path 'examples/all-charts.chartcraft').Path
Invoke-App 'render to PowerPoint' $app.FullName @('--render', "`"$deck`"", "`"$Out\deck.pptx`"")
if (-not (Test-Path "$Out\deck.pptx")) { $failed += 'render produced no file' }
Invoke-App 'portable self-test' $portable @('--smoke', "`"$Out\portable`"")
Test-Report 'portable app' "$Out\portable"

# add-in certificate and local HTTPS server, without trusting or registering anything
node scripts/windows-addin-check.mjs
if ($LASTEXITCODE -ne 0) { $failed += 'add-in certificate or server check failed' } else { Write-Host 'ok: add-in server' }

if ($failed.Count) { $failed | ForEach-Object { Write-Host "FAILED: $_" }; exit 1 }
Write-Host 'All Windows checks passed.'
