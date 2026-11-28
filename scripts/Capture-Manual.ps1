param([switch]$NoRestore)
$ErrorActionPreference='Stop'
$repo=Split-Path -Parent $PSScriptRoot
$tool=Join-Path $repo 'tools\ManualCapture'
$arguments=@('publish',(Join-Path $tool 'ManualCapture.csproj'),'-c','Release','-r','win-x64','--self-contained','true','-p:PublishSingleFile=true','-p:IncludeNativeLibrariesForSelfExtract=true','-p:DebugType=None','-o',(Join-Path $tool 'publish'))
if($NoRestore){$arguments+='--no-restore'}
& dotnet @arguments
if($LASTEXITCODE -ne 0){throw 'Screenshot harness build failed.'}
$exe=Join-Path $tool 'publish\ManualCapture.exe'
& (Join-Path $repo 'src\Tracker\Stamp-Integrity.ps1') -Executable $exe
$process=Start-Process -FilePath $exe -ArgumentList ('"'+$repo+'"') -WindowStyle Hidden -PassThru
$process.WaitForExit()
if($process.ExitCode -ne 0){throw "Screenshot capture failed. See manual-capture-error.txt ($($process.ExitCode))."}
Write-Output 'Manual screenshots updated using temporary synthetic copies.'
