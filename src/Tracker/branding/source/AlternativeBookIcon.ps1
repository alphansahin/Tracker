Add-Type -AssemblyName System.Drawing
$navy=[Drawing.ColorTranslator]::FromHtml('#243E61');$teal=[Drawing.ColorTranslator]::FromHtml('#178C87')
function RoundPath([single]$x,[single]$y,[single]$w,[single]$h,[single]$r){$p=New-Object Drawing.Drawing2D.GraphicsPath;$p.AddArc($x,$y,$r*2,$r*2,180,90);$p.AddArc($x+$w-$r*2,$y,$r*2,$r*2,270,90);$p.AddArc($x+$w-$r*2,$y+$h-$r*2,$r*2,$r*2,0,90);$p.AddArc($x,$y+$h-$r*2,$r*2,$r*2,90,90);$p.CloseFigure();return ,$p}
function RenderBooks([int]$size){
    $bitmap=New-Object Drawing.Bitmap $size,$size;$g=[Drawing.Graphics]::FromImage($bitmap);$g.Clear([Drawing.Color]::Transparent);$g.SmoothingMode=[Drawing.Drawing2D.SmoothingMode]::AntiAlias;$g.ScaleTransform(($size/128.0),($size/128.0))
    $dark=New-Object Drawing.SolidBrush $navy;$green=New-Object Drawing.SolidBrush $teal;$white=New-Object Drawing.SolidBrush ([Drawing.Color]::White)
    foreach($book in @(@(13,29,20,87),@(36,15,21,101),@(60,26,25,90))){$path=RoundPath $book[0] $book[1] $book[2] $book[3] 3;$brush=if($book[0] -eq 36){$green}else{$dark};$g.FillPath($brush,$path);$path.Dispose()}
    foreach($page in @(@(16,105,14,7),@(39,105,15,7),@(63,105,19,7))){$path=RoundPath $page[0] $page[1] $page[2] $page[3] 1.5;$g.FillPath($white,$path);$path.Dispose()}
    $g.FillRectangle($white,18,93,9,2);$g.FillRectangle($white,41,94,10,2)
    $halo=New-Object Drawing.Pen ([Drawing.Color]::White),9;$black=New-Object Drawing.Pen ([Drawing.Color]::Black),6
    foreach($pen in @($halo,$black)){$pen.StartCap=$pen.EndCap=[Drawing.Drawing2D.LineCap]::Round;$g.DrawLine($pen,79,77,96,95);$g.DrawEllipse($pen,43,40,42,42)}
    $glass=New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(85,255,255,255));$g.FillEllipse($glass,47,44,34,34)
    $glint=New-Object Drawing.Pen ([Drawing.Color]::White),2.4;$glint.StartCap=$glint.EndCap=[Drawing.Drawing2D.LineCap]::Round;$g.DrawArc($glint,50,47,28,28,208,36)
    foreach($item in @($dark,$green,$white,$halo,$black,$glass,$glint)){$item.Dispose()};$g.Dispose();return ,$bitmap
}
