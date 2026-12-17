# Render the parcel mark to PNG-compressed Windows icon frames.
Add-Type -AssemblyName System.Drawing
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
        $bg = [Drawing.SolidBrush]::new([Drawing.Color]::FromArgb(28,37,48))
        $gold = [Drawing.SolidBrush]::new([Drawing.Color]::FromArgb(255,187,0))
        $pen = [Drawing.Pen]::new([Drawing.Color]::FromArgb(0,166,255),10)
        $g.FillPath($bg,$path)
        $pts = [Drawing.Point[]]@([Drawing.Point]::new(36,36),[Drawing.Point]::new(104,24),[Drawing.Point]::new(90,92),[Drawing.Point]::new(24,104))
        $g.DrawPolygon($pen,$pts)
        foreach($i in 0,1,3){$g.FillRectangle([Drawing.Brushes]::White,($pts[$i].X-9),($pts[$i].Y-9),18,18)}
        $g.FillRectangle($gold,79,81,22,22)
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
        foreach($resource in $stream,$path,$bg,$gold,$pen,$g,$image){$resource.Dispose()}
    }
    foreach($frame in $frames){$writer.Write([byte[]]$frame)}
} finally {$writer.Dispose()}
