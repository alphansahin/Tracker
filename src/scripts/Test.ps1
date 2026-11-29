param([switch]$InterfaceOnly)
$ErrorActionPreference='Stop'
$repo=Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$exe=Join-Path $repo 'dist\win-x64\Tracker.exe'
if(!(Test-Path -LiteralPath $exe)){throw 'Run src/scripts/Build-Release.ps1 first.'}
$results=Join-Path $repo 'artifacts\tests';New-Item -ItemType Directory -Path $results -Force | Out-Null
$report=Join-Path $results $(if($InterfaceOnly){'interface.txt'}else{'full.txt'})
$arguments=@('--self-test','--samples',('"'+(Join-Path $repo 'example-library')+'"'),'--report',('"'+$report+'"'))
if($InterfaceOnly){$arguments+='--interface-only'}
$process=Start-Process -FilePath $exe -ArgumentList $arguments -WindowStyle Hidden -PassThru
$process.WaitForExit()
if($process.ExitCode -ne 0){if(Test-Path -LiteralPath $report){Get-Content -LiteralPath $report -Tail 20};throw "Tests failed ($($process.ExitCode))"}
Get-Content -LiteralPath $report -Tail 5
