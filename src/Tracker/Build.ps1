param([ValidateSet('win-x64','win-arm64','win-x86')][string]$Runtime='win-x64')
$ErrorActionPreference='Stop'
$project=Join-Path $PSScriptRoot 'Tracker.csproj'
$output=Join-Path $PSScriptRoot "portable\$Runtime"
& dotnet publish $project -c Release -r $Runtime --self-contained true -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -p:DebugType=None --configfile (Join-Path $PSScriptRoot 'NuGet.Config') -o $output
if($LASTEXITCODE -ne 0){throw "Publish failed ($LASTEXITCODE)"}
Write-Output "Portable application: $output\Tracker.exe"
