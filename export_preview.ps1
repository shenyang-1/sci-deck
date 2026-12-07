param(
    [Parameter(Mandatory = $true)][string]$PptxPath,
    [Parameter(Mandatory = $true)][string]$OutDir,
    [Parameter(Mandatory = $true)][string]$Specs
)

$ErrorActionPreference = "Stop"
$fullPath = (Resolve-Path $PptxPath).Path
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

$hadPpt = @(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
$ppt = New-Object -ComObject PowerPoint.Application
$pres = $null
$openedHere = $false

try {
    foreach ($p in $ppt.Presentations) {
        if ($p.FullName -ieq $fullPath) {
            $pres = $p
            break
        }
    }
    if ($null -eq $pres) {
        # ReadOnly = $true, Untitled = $false, WithWindow = $false
        $pres = $ppt.Presentations.Open($fullPath, $true, $false, $false)
        $openedHere = $true
    }
    foreach ($item in ($Specs -split ",")) {
        if (-not $item.Trim()) { continue }
        $parts = $item -split ":", 2
        $idx = [int]$parts[0]
        $sid = $parts[1]
        $outPng = Join-Path $OutDir ("{0:D2}_{1}.png" -f $idx, $sid)
        $pres.Slides.Item($idx).Export($outPng, "PNG", 1920, 1080)
    }
}
finally {
    if ($openedHere -and $null -ne $pres) { $pres.Close() }
    if (-not $hadPpt) { $ppt.Quit() }
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt) | Out-Null
}
