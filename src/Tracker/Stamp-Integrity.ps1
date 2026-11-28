param([Parameter(Mandatory=$true)][string]$Executable)
$ErrorActionPreference='Stop'
$binaryPath=[IO.Path]::GetFullPath($Executable)
$prefix=[Text.Encoding]::ASCII.GetBytes("`r`nTracker-Integrity-SHA256-v1:")
$suffix=[Text.Encoding]::ASCII.GetBytes(":End-Tracker-Integrity`r`n")
$footerLength=$prefix.Length+64+$suffix.Length
$stream=[IO.File]::Open($binaryPath,[IO.FileMode]::Open,[IO.FileAccess]::ReadWrite,[IO.FileShare]::Read)
$digest=[Security.Cryptography.SHA256]::Create()
try {
    $stamped=$false
    if($stream.Length -ge $footerLength) {
        $stream.Position=$stream.Length-$footerLength
        $footer=New-Object byte[] $footerLength
        $read=$stream.Read($footer,0,$footer.Length)
        $stamped=$read -eq $footerLength -and [Text.Encoding]::ASCII.GetString($footer,0,$prefix.Length) -eq [Text.Encoding]::ASCII.GetString($prefix) -and [Text.Encoding]::ASCII.GetString($footer,$prefix.Length+64,$suffix.Length) -eq [Text.Encoding]::ASCII.GetString($suffix)
    }
    if(-not $stamped) {
        $stream.Position=$stream.Length
        $stream.Write($prefix,0,$prefix.Length)
        $zeros=[Text.Encoding]::ASCII.GetBytes(('0'*64));$stream.Write($zeros,0,64)
        $stream.Write($suffix,0,$suffix.Length)
    }
    $referenceOffset=$stream.Length-$footerLength+$prefix.Length
    $buffer=New-Object byte[] 65536
    $stream.Position=0
    $remaining=$referenceOffset
    while($remaining -gt 0) {
        $read=$stream.Read($buffer,0,[int][Math]::Min($remaining,$buffer.Length))
        if($read -eq 0){throw 'Unexpected end of executable'}
        $null=$digest.TransformBlock($buffer,0,$read,$buffer,0);$remaining-=$read
    }
    $stream.Position=$referenceOffset+64
    while(($read=$stream.Read($buffer,0,$buffer.Length)) -gt 0){$null=$digest.TransformBlock($buffer,0,$read,$buffer,0)}
    $null=$digest.TransformFinalBlock((New-Object byte[] 0),0,0)
    $expected=[BitConverter]::ToString($digest.Hash).Replace('-','')
    $encoded=[Text.Encoding]::ASCII.GetBytes($expected);$stream.Position=$referenceOffset;$stream.Write($encoded,0,$encoded.Length);$stream.Flush($true)
    Write-Output "Embedded build integrity reference: $expected"
} finally {$digest.Dispose();$stream.Dispose()}
