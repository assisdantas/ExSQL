<#
.SYNOPSIS
  Converte os ícones de images\icons e images\exsql.svg nos arquivos usados pelo
  ExSQL: src\ui\icons.res, exsql.ico e images\exsql*.png e .ico.
  Entende apenas path, rect e circle, com cores em hexadecimal.
.EXAMPLE
  scripts\icons.ps1
.EXAMPLE
  scripts\icons.ps1 -Preview C:\temp\icones.png
#>
param([string]$Preview)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName PresentationCore, WindowsBase
Add-Type -TypeDefinition @'
using System;
public static class IconPixels {
  // Quanto mais concentrada a tinta, mais os traços coincidem com os pixels.
  public static double[] Measure(byte[] bgra) {
    double sum = 0, squares = 0;
    for (int i = 3; i < bgra.Length; i += 4) { double a = bgra[i] / 255.0; sum += a; squares += a * a; }
    return new double[] { sum, squares };
  }
  public static void Lighten(byte[] bgra, double power) {
    for (int i = 3; i < bgra.Length; i += 4) bgra[i] = (byte)Math.Round(255 * Math.Pow(bgra[i] / 255.0, power));
  }
}
'@
# Sobre fundo escuro, os pixels parciais das bordas parecem mais apagados do que
# são, e o contorno fica serrilhado. A opacidade deles é elevada a esta potência.
$darkEdges = 0.7
$root = Split-Path $PSScriptRoot -Parent
$inv = [Globalization.CultureInfo]::InvariantCulture
$sizes = 16, 20, 24, 32

# Cor de cada ícone no tema escuro.
$dark = @{
  '#44546A' = '#C5CEDA'; '#2563C9' = '#6CA8F7'; '#1E8E4E' = '#55C98A'; '#CF3A3A' = '#F2807C'
  '#C97A00' = '#F5BC4B'; '#7A4FC9' = '#B697F5'; '#0E8088' = '#4CC8CF'
}

function Read-Number($Node, [string]$Name, [double]$Default) {
  $text = $Node.GetAttribute($Name)
  if ($text) { [double]::Parse($text, $inv) } else { $Default }
}

function New-Brush([string]$Color, [double]$Opacity, [bool]$Dark) {
  if (-not $Color -or $Color -eq 'none') { return $null }
  if ($Dark -and $script:dark[$Color]) { $Color = $script:dark[$Color] }
  $brush = New-Object Windows.Media.SolidColorBrush ([Windows.Media.ColorConverter]::ConvertFromString($Color))
  $brush.Opacity = $Opacity
  $brush
}

function Read-Drawing([string]$File, [bool]$Dark) {
  $svg = New-Object Xml.XmlDocument
  $svg.Load($File)
  $group = New-Object Windows.Media.DrawingGroup
  # O quadro inteiro, para o desenho não ser ampliado até as bordas.
  $frame = New-Object Windows.Media.RectangleGeometry (New-Object Windows.Rect 0, 0, 24, 24)
  $group.Children.Add((New-Object Windows.Media.GeometryDrawing ([Windows.Media.Brushes]::Transparent), $null, $frame))
  foreach ($node in $svg.DocumentElement.SelectNodes('*')) {
    switch ($node.LocalName) {
      'path' { $shape = [Windows.Media.Geometry]::Parse($node.GetAttribute('d')) }
      'circle' {
        $radius = Read-Number $node 'r' 0
        $center = New-Object Windows.Point (Read-Number $node 'cx' 0), (Read-Number $node 'cy' 0)
        $shape = New-Object Windows.Media.EllipseGeometry $center, $radius, $radius
      }
      'rect' {
        $rx = Read-Number $node 'rx' 0
        $area = New-Object Windows.Rect (Read-Number $node 'x' 0), (Read-Number $node 'y' 0), (Read-Number $node 'width' 0), (Read-Number $node 'height' 0)
        $shape = New-Object Windows.Media.RectangleGeometry $area, $rx, $rx
      }
      default { throw "Elemento não suportado em ${File}: $($node.LocalName)" }
    }
    $opacity = Read-Number $node 'fill-opacity' 1
    # Desfaz, nos preenchimentos, o clareamento aplicado depois às bordas.
    if ($Dark) { $opacity = [Math]::Pow($opacity, 1 / $darkEdges) }
    $fill = New-Brush $node.GetAttribute('fill') $opacity $Dark
    $pen = $null
    $stroke = New-Brush $node.GetAttribute('stroke') 1 $Dark
    if ($stroke) {
      $pen = New-Object Windows.Media.Pen $stroke, (Read-Number $node 'stroke-width' 1)
      $pen.StartLineCap = $pen.EndLineCap = 'Round'
      $pen.LineJoin = 'Round'
    }
    $group.Children.Add((New-Object Windows.Media.GeometryDrawing $fill, $pen, $shape))
  }
  $group
}

function ConvertTo-Png($Visual, [int]$Width, [int]$Height) {
  $bitmap = New-Object Windows.Media.Imaging.RenderTargetBitmap $Width, $Height, 96, 96, ([Windows.Media.PixelFormats]::Pbgra32)
  $bitmap.Render($Visual)
  $encoder = New-Object Windows.Media.Imaging.PngBitmapEncoder
  $encoder.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bitmap))
  $stream = New-Object IO.MemoryStream
  $encoder.Save($stream)
  , $stream.ToArray()
}

function Export-Icon($Drawing, [int]$Size) {
  $visual = New-Object Windows.Media.DrawingVisual
  $context = $visual.RenderOpen()
  $context.PushTransform((New-Object Windows.Media.ScaleTransform ($Size / 24), ($Size / 24)))
  $context.DrawDrawing($Drawing)
  $context.Close()
  , (ConvertTo-Png $visual $Size $Size)
}

function Get-IconPixels($Drawing, [int]$Size, [double]$X, [double]$Y) {
  $visual = New-Object Windows.Media.DrawingVisual
  $context = $visual.RenderOpen()
  $context.PushTransform((New-Object Windows.Media.MatrixTransform ($Size / 24), 0, 0, ($Size / 24), $X, $Y))
  $context.DrawDrawing($Drawing)
  $context.Close()
  $bitmap = New-Object Windows.Media.Imaging.RenderTargetBitmap $Size, $Size, 96, 96, ([Windows.Media.PixelFormats]::Pbgra32)
  $bitmap.Render($visual)
  $source = New-Object Windows.Media.Imaging.FormatConvertedBitmap $bitmap, ([Windows.Media.PixelFormats]::Bgra32), $null, 0
  $pixels = New-Object byte[] ($Size * $Size * 4)
  $source.CopyPixels($pixels, $Size * 4, 0)
  , $pixels
}

# Desloca o desenho em frações de pixel até a posição mais nítida.
function Export-SharpIcon($Drawing, [int]$Size, [bool]$Dark) {
  $best = $null
  $score = 0
  $ink = [IconPixels]::Measure((Get-IconPixels $Drawing $Size 0 0))[0]
  foreach ($x in 0, -0.17, 0.17, -0.33, 0.33, 0.5) {
    foreach ($y in 0, -0.17, 0.17, -0.33, 0.33, 0.5) {
      $pixels = Get-IconPixels $Drawing $Size $x $y
      $measure = [IconPixels]::Measure($pixels)
      # Menos tinta significa que uma borda foi cortada.
      if ($measure[0] -ge $ink * 0.99 -and $measure[1] -gt $score) { $best = $pixels; $score = $measure[1] }
    }
  }
  if ($Dark) { [IconPixels]::Lighten($best, $darkEdges) }
  $bitmap = [Windows.Media.Imaging.BitmapSource]::Create($Size, $Size, 96, 96, [Windows.Media.PixelFormats]::Bgra32, $null, $best, $Size * 4)
  $encoder = New-Object Windows.Media.Imaging.PngBitmapEncoder
  $encoder.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bitmap))
  $stream = New-Object IO.MemoryStream
  $encoder.Save($stream)
  , $stream.ToArray()
}

# Formato .res: cada entrada tem um cabeçalho e os dados, alinhados em 4 bytes.
function Write-Resource($Writer, [string]$Name, [byte[]]$Data) {
  $title = [Text.Encoding]::Unicode.GetBytes("$Name`0")
  $padding = (4 - $title.Length % 4) % 4
  $Writer.Write([uint32]$Data.Length)
  $Writer.Write([uint32](8 + 4 + $title.Length + $padding + 16))
  $Writer.Write([uint16]0xFFFF); $Writer.Write([uint16]10)   # RCDATA
  $Writer.Write($title); $Writer.Write((New-Object byte[] $padding))
  $Writer.Write([uint32]0); $Writer.Write([uint16]0x1030); $Writer.Write([uint16]0)
  $Writer.Write([uint32]0); $Writer.Write([uint32]0)
  $Writer.Write($Data); $Writer.Write((New-Object byte[] ((4 - $Data.Length % 4) % 4)))
}

$files = Get-ChildItem "$root\images\icons\*.svg" | Sort-Object Name
$output = New-Object IO.MemoryStream
$writer = New-Object IO.BinaryWriter $output
[byte[]]$signature = @(0, 0, 0, 0, 32, 0, 0, 0, 0xFF, 0xFF, 0, 0, 0xFF, 0xFF, 0, 0) + @(0) * 16
$writer.Write($signature)
foreach ($file in $files) {
  $name = $file.BaseName.ToUpperInvariant().Replace('-', '_')
  foreach ($isDark in $false, $true) {
    $drawing = Read-Drawing $file.FullName $isDark
    foreach ($size in $sizes) {
      Write-Resource $writer ('ICO_{0}_{1}{2}' -f $name, $size, $(if ($isDark) { 'D' })) (Export-SharpIcon $drawing $size $isDark)
    }
  }
}
$app = Read-Drawing "$root\images\exsql.svg" $false
# 90 pixels nas escalas de 100% a 300%, para não ser redimensionado na tela.
foreach ($size in 90, 113, 135, 158, 180, 203, 225, 270) { Write-Resource $writer "EXSQL_LOGO_$size" (Export-Icon $app $size) }
$writer.Flush()
[IO.File]::WriteAllBytes("$root\src\ui\icons.res", $output.ToArray())

# O Lazarus 4 só lê PNG dentro de um .ico no tamanho 256; nos demais, exige bitmap.
function ConvertTo-IconBitmap([byte[]]$Png, [int]$Size) {
  $source = [Windows.Media.Imaging.BitmapFrame]::Create((New-Object IO.MemoryStream (, $Png)))
  $source = New-Object Windows.Media.Imaging.FormatConvertedBitmap $source, ([Windows.Media.PixelFormats]::Bgra32), $null, 0
  $pixels = New-Object byte[] ($Size * $Size * 4)
  $source.CopyPixels($pixels, $Size * 4, 0)
  $maskStride = [int][Math]::Ceiling($Size / 32) * 4
  $mask = New-Object byte[] ($maskStride * $Size)
  $result = New-Object IO.MemoryStream
  $bitmap = New-Object IO.BinaryWriter $result
  # A altura inclui a máscara, e as linhas vão de baixo para cima.
  $bitmap.Write([uint32]40); $bitmap.Write([int32]$Size); $bitmap.Write([int32]($Size * 2))
  $bitmap.Write([uint16]1); $bitmap.Write([uint16]32); $bitmap.Write([uint32]0)
  $bitmap.Write([uint32]($pixels.Length + $mask.Length)); $bitmap.Write((New-Object byte[] 16))
  for ($y = $Size - 1; $y -ge 0; $y--) {
    $bitmap.Write($pixels, $y * $Size * 4, $Size * 4)
    for ($x = 0; $x -lt $Size; $x++) {
      if ($pixels[($y * $Size + $x) * 4 + 3] -eq 0) {
        $at = ($Size - 1 - $y) * $maskStride + [int][Math]::Floor($x / 8)
        $mask[$at] = $mask[$at] -bor (128 -shr ($x % 8))
      }
    }
  }
  $bitmap.Write($mask)
  $bitmap.Flush()
  , $result.ToArray()
}

# Ícone do programa.
$images = 16, 20, 24, 32, 40, 48, 64, 128, 256 | ForEach-Object {
  $data = Export-Icon $app $_
  if ($_ -lt 256) { $data = ConvertTo-IconBitmap $data $_ }
  [pscustomobject]@{ Size = $_; Data = $data }
}
$output = New-Object IO.MemoryStream
$writer = New-Object IO.BinaryWriter $output
$writer.Write([uint16]0); $writer.Write([uint16]1); $writer.Write([uint16]$images.Count)
$offset = 6 + 16 * $images.Count
foreach ($image in $images) {
  $side = [byte]($image.Size % 256)
  $writer.Write([byte[]]($side, $side, 0, 0)); $writer.Write([uint16]1); $writer.Write([uint16]32)
  $writer.Write([uint32]$image.Data.Length); $writer.Write([uint32]$offset)
  $offset += $image.Data.Length
}
foreach ($image in $images) { $writer.Write([byte[]]$image.Data) }
$writer.Flush()
[IO.File]::WriteAllBytes("$root\exsql.ico", $output.ToArray())
[IO.File]::WriteAllBytes("$root\images\exsql.ico", $output.ToArray())
[IO.File]::WriteAllBytes("$root\images\exsql500.png", (Export-Icon $app 500))
[IO.File]::WriteAllBytes("$root\images\exsql90.png", (Export-Icon $app 90))

if ($Preview) {
  $columns = 10
  $rows = [Math]::Ceiling($files.Count / $columns)
  $visual = New-Object Windows.Media.DrawingVisual
  $context = $visual.RenderOpen()
  $face = New-Object Windows.Media.Typeface 'Segoe UI'
  foreach ($isDark in 0, 1) {
    $top = $isDark * $rows * 62
    $back = New-Brush $(if ($isDark) { '#202225' } else { '#FFFFFF' }) 1 $false
    $ink = New-Brush $(if ($isDark) { '#DDDDDD' } else { '#222222' }) 1 $false
    $context.DrawRectangle($back, $null, (New-Object Windows.Rect 0, $top, ($columns * 110), ($rows * 62)))
    for ($i = 0; $i -lt $files.Count; $i++) {
      $x = ($i % $columns) * 110 + 8; $y = $top + [Math]::Floor($i / $columns) * 62 + 6
      $drawing = Read-Drawing $files[$i].FullName ([bool]$isDark)
      foreach ($part in @(0, 32), @(42, 16)) {
        $context.PushTransform((New-Object Windows.Media.TranslateTransform ($x + $part[0]), $y))
        $context.PushTransform((New-Object Windows.Media.ScaleTransform ($part[1] / 24), ($part[1] / 24)))
        $context.DrawDrawing($drawing); $context.Pop(); $context.Pop()
      }
      $text = New-Object Windows.Media.FormattedText $files[$i].BaseName, $inv, 'LeftToRight', $face, 11, $ink, 1
      $context.DrawText($text, (New-Object Windows.Point $x, ($y + 36)))
    }
  }
  $context.Close()
  [IO.File]::WriteAllBytes($Preview, (ConvertTo-Png $visual ($columns * 110) ($rows * 124)))
}
Write-Host "$($files.Count) ícones convertidos."
