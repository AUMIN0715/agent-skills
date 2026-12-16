param(
    [Parameter(Mandatory = $true)]
    [string]$Pptx,
    [Parameter(Mandatory = $true)]
    [string]$OutDir,
    [int]$Width = 1832,
    [int]$Height = 1032
)

$ErrorActionPreference = "Stop"
$source = (Resolve-Path -LiteralPath $Pptx).Path
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$target = (Resolve-Path -LiteralPath $OutDir).Path

$powerPoint = New-Object -ComObject PowerPoint.Application
try {
    $presentation = $powerPoint.Presentations.Open($source, $true, $false, $false)
    foreach ($slide in $presentation.Slides) {
        $file = Join-Path $target ("slide-{0:00}.png" -f $slide.SlideIndex)
        $slide.Export($file, "PNG", $Width, $Height)
    }
    $presentation.Close()
    Write-Output "EXPORTED $target"
}
finally {
    $powerPoint.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($powerPoint) | Out-Null
}
