param([switch]$SkipRender)
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Drawing
$rendered=Join-Path $PSScriptRoot 'rendered'
[IO.Directory]::CreateDirectory($rendered) | Out-Null
if(!$SkipRender){
    $refs=@(Get-ChildItem (Join-Path $PSHOME 'ref') -Filter '*.dll' | ForEach-Object FullName)
    $refs += [Drawing.Bitmap].Assembly.Location
    $refs += Join-Path $PSHOME 'System.Private.Windows.GdiPlus.dll'
    $refs += Join-Path $PSHOME 'System.Private.Windows.Core.dll'
    Add-Type -Path (Join-Path $PSScriptRoot 'source\TrackerIconScene.cs') -ReferencedAssemblies $refs
    [TrackerIconScene]::Run($rendered)
}
$source=[Drawing.Bitmap]::FromFile((Join-Path $rendered 'Tracker-render.png'))
# Crop transparent canvas only; preserve the selected 3D artwork's proportions.
$data=$source.LockBits((New-Object Drawing.Rectangle 0,0,$source.Width,$source.Height),[Drawing.Imaging.ImageLockMode]::ReadOnly,[Drawing.Imaging.PixelFormat]::Format32bppArgb)
$pixels=New-Object int[] ($source.Width*$source.Height)
[Runtime.InteropServices.Marshal]::Copy($data.Scan0,$pixels,0,$pixels.Length)
$source.UnlockBits($data)
$minX=$source.Width;$minY=$source.Height;$maxX=-1;$maxY=-1
for($y=0;$y -lt $source.Height;$y++){for($x=0;$x -lt $source.Width;$x++){if(($pixels[$y*$source.Width+$x] -band -16777216) -eq 0){continue};$minX=[Math]::Min($minX,$x);$maxX=[Math]::Max($maxX,$x);$minY=[Math]::Min($minY,$y);$maxY=[Math]::Max($maxY,$y)}}
if($maxX -lt 0){throw 'Rendered icon is empty'}
$side=[Math]::Ceiling([Math]::Max($maxX-$minX+1,$maxY-$minY+1)/.88)
$crop=New-Object Drawing.RectangleF ([single](($minX+$maxX+1-$side)/2)),([single](($minY+$maxY+1-$side)/2)),([single]$side),([single]$side)
function Sample-Icon([int]$size){
    $bitmap=New-Object Drawing.Bitmap $size,$size
    $g=[Drawing.Graphics]::FromImage($bitmap);$g.Clear([Drawing.Color]::Transparent)
    $g.InterpolationMode=[Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $g.PixelOffsetMode=[Drawing.Drawing2D.PixelOffsetMode]::HighQuality
    $g.CompositingQuality=[Drawing.Drawing2D.CompositingQuality]::HighQuality
    $g.DrawImage($source,(New-Object Drawing.RectangleF 0,0,$size,$size),$crop,[Drawing.GraphicsUnit]::Pixel)
    $g.Dispose();return ,$bitmap
}
$sizes=@(16,20,24,32,48,64,128,256)
$payloads=New-Object 'Collections.Generic.List[byte[]]'
foreach($size in $sizes){$sample=Sample-Icon $size;$stream=New-Object IO.MemoryStream;$sample.Save($stream,[Drawing.Imaging.ImageFormat]::Png);$payloads.Add($stream.ToArray());$sample.Dispose();$stream.Dispose()}
$icon=New-Object IO.MemoryStream;$writer=New-Object IO.BinaryWriter $icon
$writer.Write([uint16]0);$writer.Write([uint16]1);$writer.Write([uint16]$sizes.Count);$offset=6+16*$sizes.Count
for($i=0;$i -lt $sizes.Count;$i++){$dimension=if($sizes[$i] -eq 256){0}else{$sizes[$i]};$writer.Write([byte]$dimension);$writer.Write([byte]$dimension);$writer.Write([byte]0);$writer.Write([byte]0);$writer.Write([uint16]1);$writer.Write([uint16]32);$writer.Write([uint32]$payloads[$i].Length);$writer.Write([uint32]$offset);$offset+=$payloads[$i].Length}
foreach($payload in $payloads){$writer.Write([byte[]]$payload)};$writer.Flush()
[IO.File]::WriteAllBytes((Join-Path $PSScriptRoot 'Tracker.ico'),$icon.ToArray());$writer.Dispose();$icon.Dispose()
$png=Sample-Icon 512;$png.Save((Join-Path $PSScriptRoot 'Tracker.png'),[Drawing.Imaging.ImageFormat]::Png);$png.Dispose()
$sheet=New-Object Drawing.Bitmap 1000,410;$g=[Drawing.Graphics]::FromImage($sheet);$g.Clear([Drawing.ColorTranslator]::FromHtml('#F3F6F9'))
$title=New-Object Drawing.Font 'Segoe UI',17;$small=New-Object Drawing.Font 'Segoe UI',10;$ink=New-Object Drawing.SolidBrush ([Drawing.ColorTranslator]::FromHtml('#243E61'))
$g.DrawString('Tracker - connected library',$title,$ink,24,18)
$large=Sample-Icon 290;$g.DrawImageUnscaled($large,25,80);$large.Dispose();$x=355
foreach($size in @(16,32,48,64,128)){$sample=Sample-Icon $size;$g.DrawImageUnscaled($sample,$x,125+(128-$size));$sample.Dispose();$g.DrawString("$size px",$small,$ink,$x-2,280);$x+=if($size -ge 64){155}else{105}}
$g.DrawString('Same 3D geometry and camera; the frame reveals connections without refraction.',$small,$ink,25,377)
$sheet.Save((Join-Path $PSScriptRoot 'Tracker-preview.png'),[Drawing.Imaging.ImageFormat]::Png)
foreach($item in @($source,$sheet,$g,$title,$small,$ink)){$item.Dispose()}
$icons=Join-Path (Split-Path $PSScriptRoot -Parent) 'icons'
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'Tracker.ico') -Destination (Join-Path $icons 'Tracker.ico')
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'Tracker.png') -Destination (Join-Path $icons 'Tracker.png')
Write-Output 'Generated Tracker.ico (8 Windows sizes), Tracker.png and Tracker-preview.png.'
