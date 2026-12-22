# Render the parcel mark to PNG-compressed Windows icon frames.
Add-Type -AssemblyName System.Drawing
$refs = @('System.Drawing')
if ($PSVersionTable.PSEdition -eq 'Core') { $refs += 'System.Drawing.Primitives','System.Drawing.Common' }
Add-Type -Path (Join-Path $PSScriptRoot "../src/ParcelMark.cs") -ReferencedAssemblies $refs
$sizes = 16,20,24,32,40,48,64,128,256
$offset = 6 + 16*$sizes.Count
$frames = @()
$writer = [IO.BinaryWriter]::new([IO.File]::Create((Join-Path $PSScriptRoot 'LotTrace.ico')))
try {
    $writer.Write([uint16]0)
    $writer.Write([uint16]1)
    $writer.Write([uint16]$sizes.Count)
    foreach($size in $sizes) {
        $image = [Drawing.Bitmap]::new($size,$size)
        $g = [Drawing.Graphics]::FromImage($image)
        $g.SmoothingMode = 'AntiAlias'
        $g.ScaleTransform(($size/128),($size/128))
        $path = [Drawing.Drawing2D.GraphicsPath]::new()
        $path.AddArc(0,0,48,48,180,90)
        $path.AddArc(80,0,48,48,270,90)
        $path.AddArc(80,80,48,48,0,90)
        $path.AddArc(0,80,48,48,90,90)
        $path.CloseFigure()
        $bg = [Drawing.SolidBrush]::new([Drawing.Color]::FromArgb(5,34,54))
        $g.FillPath($bg,$path)
        [ParcelMark]::Draw($g,15,33,98,$true)
        $stream = [IO.MemoryStream]::new()
        $image.Save($stream,[Drawing.Imaging.ImageFormat]::Png)
        if($size -eq 256){$image.Save((Join-Path $PSScriptRoot 'LotTrace.png'),[Drawing.Imaging.ImageFormat]::Png)}
        $frames += ,$stream.ToArray()
        $writer.Write([byte]($size%256))
        $writer.Write([byte]($size%256))
        $writer.Write([uint16]0)
        $writer.Write([uint16]1)
        $writer.Write([uint16]32)
        $writer.Write([int]$stream.Length)
        $writer.Write([int]$offset)
        $offset += $stream.Length
        foreach($resource in $stream,$path,$bg,$g,$image){$resource.Dispose()}
    }
    foreach($frame in $frames){$writer.Write([byte[]]$frame)}
} finally {$writer.Dispose()}
