$ErrorActionPreference='Stop'
$repo=Split-Path -Parent $PSScriptRoot
$dist=Join-Path $repo 'dist\win-x64'
$release=Join-Path $repo 'release-assets'
if(!(Test-Path -LiteralPath (Join-Path $dist 'Tracker.exe'))){throw 'Build the portable executable first.'}
$manual=Join-Path $repo 'docs\Tracker-V3-User-Manual.pdf'
if(!(Test-Path -LiteralPath $manual)){throw 'Generate the PDF manual before packaging.'}
New-Item -ItemType Directory -Path $release -Force | Out-Null
Copy-Item -LiteralPath $manual -Destination (Join-Path $dist 'Tracker-V3-User-Manual.pdf') -Force
Copy-Item -LiteralPath $manual -Destination (Join-Path $release 'Tracker-V3-User-Manual.pdf') -Force
$portable=Join-Path $release 'win-x64';New-Item -ItemType Directory -Path $portable -Force | Out-Null
$portableNames=@('Tracker.exe','README.txt','LICENSE.txt','NOTICE.txt','THIRD_PARTY_NOTICES.md','Tracker-V3-User-Manual.pdf')
$portableFiles=@(foreach($name in $portableNames){Get-Item -LiteralPath (Join-Path $dist $name)})+@(Get-ChildItem -LiteralPath (Join-Path $dist 'licenses') -File)
foreach($file in $portableFiles){$relative=[IO.Path]::GetRelativePath($dist,$file.FullName);$target=Join-Path $portable $relative;New-Item -ItemType Directory -Path (Split-Path -Parent $target) -Force | Out-Null;Copy-Item -LiteralPath $file.FullName -Destination $target -Force}
Add-Type -AssemblyName System.IO.Compression.FileSystem
function Write-Zip([string]$target,[string]$base,[object[]]$files){
 $temp=$target+'.'+[Guid]::NewGuid().ToString('N')+'.tmp'
 $zip=[IO.Compression.ZipFile]::Open($temp,[IO.Compression.ZipArchiveMode]::Create)
 try{foreach($file in $files){$relative=[IO.Path]::GetRelativePath($base,$file.FullName).Replace('\','/');[IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip,$file.FullName,$relative,[IO.Compression.CompressionLevel]::Optimal)|Out-Null}}finally{$zip.Dispose()}
 for($attempt=0;$attempt -lt 5;$attempt++){try{[IO.File]::Move($temp,$target,$true);break}catch [IO.IOException]{if($attempt -eq 4){throw};Start-Sleep -Milliseconds (200*($attempt+1))}}
}
Write-Zip (Join-Path $release 'Tracker-V3-win-x64.zip') $dist $portableFiles
$download=Join-Path $repo 'downloads';New-Item -ItemType Directory -Path $download -Force | Out-Null
$portableZip=Join-Path $release 'Tracker-V3-win-x64.zip'
if((Get-Item -LiteralPath $portableZip).Length -ge 100MB){throw 'Portable ZIP exceeds the regular GitHub file limit; use Release assets instead.'}
Copy-Item -LiteralPath $portableZip -Destination (Join-Path $download 'Tracker-V3-win-x64.zip') -Force
[IO.File]::WriteAllLines((Join-Path $download 'SHA256SUMS.txt'),[string[]]@((Get-FileHash -LiteralPath $portableZip).Hash+'  Tracker-V3-win-x64.zip'))
$publicRoots=@('src','docs','examples','scripts','tools','.github','downloads')
$sourceFiles=@(Get-ChildItem -LiteralPath $repo -File | Where-Object {$_.Name -ne 'SOURCE-MANIFEST.sha256' -and $_.Name -ne 'manual-capture-error.txt'})
foreach($directory in $publicRoots){$sourceFiles+=@(Get-ChildItem -LiteralPath (Join-Path $repo $directory) -File -Recurse | Where-Object {
 $relative=[IO.Path]::GetRelativePath($repo,$_.FullName).Replace('\','/')
 $relative -notmatch '(^|/)(bin|obj|publish|portable|__pycache__)/' -and $relative -notmatch 'tracker-index\.sqlite|tracker-settings\.json|\.pyc$|\.json\.bak$'
})}
$sourceFiles=@($sourceFiles | Sort-Object FullName -Unique)
$manifest=@($sourceFiles | ForEach-Object {(Get-FileHash -LiteralPath $_.FullName).Hash+'  '+[IO.Path]::GetRelativePath($repo,$_.FullName).Replace('\','/')})
[IO.File]::WriteAllLines((Join-Path $repo 'SOURCE-MANIFEST.sha256'),[string[]]$manifest)
$sourceFiles+=Get-Item -LiteralPath (Join-Path $repo 'SOURCE-MANIFEST.sha256')
Write-Zip (Join-Path $release 'Tracker-V3-source.zip') $repo $sourceFiles
$hashes=@(foreach($name in @('Tracker-V3-win-x64.zip','Tracker-V3-source.zip','Tracker-V3-User-Manual.pdf')){(Get-FileHash -LiteralPath (Join-Path $release $name)).Hash+'  '+$name})
$hashes+=((Get-FileHash -LiteralPath (Join-Path $portable 'Tracker.exe')).Hash+'  win-x64/Tracker.exe')
[IO.File]::WriteAllLines((Join-Path $release 'SHA256SUMS.txt'),[string[]]$hashes)
Write-Output "Release assets: $release"
Get-ChildItem -LiteralPath $release -File | Select-Object Name,Length
