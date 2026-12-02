# Converts one HEIC/HEIF photo to JPEG with the Windows HEIF codec (WIC).
# Used by app/server.py. The long side is limited to MaxSide pixels.
param(
  [Parameter(Mandatory = $true)][string]$Source,
  [Parameter(Mandatory = $true)][string]$Target,
  [int]$MaxSide = 2400
)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
Add-Type -AssemblyName PresentationCore

$fs = [IO.File]::OpenRead($Source)
try {
  $dec = [Windows.Media.Imaging.BitmapDecoder]::Create($fs, [Windows.Media.Imaging.BitmapCreateOptions]::None, [Windows.Media.Imaging.BitmapCacheOption]::OnLoad)
  $frame = $dec.Frames[0]
  $scale = [Math]::Min(1.0, $MaxSide / [double][Math]::Max($frame.PixelWidth, $frame.PixelHeight))
  $img = $frame
  if ($scale -lt 1) {
    $img = New-Object Windows.Media.Imaging.TransformedBitmap($frame, (New-Object Windows.Media.ScaleTransform($scale, $scale)))
  }
  $enc = New-Object Windows.Media.Imaging.JpegBitmapEncoder
  $enc.QualityLevel = 90
  $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($img))
  $out = [IO.File]::Create($Target)
  try { $enc.Save($out) } finally { $out.Close() }
} finally {
  $fs.Close()
}
