param(
    [Parameter(Mandatory = $true)][string]$PptxPath,
    [string]$OutDir = "",
    [string]$Specs = "",
    [string]$PdfPath = "",
    [int]$LongEdge = 1920
)

$ErrorActionPreference = "Stop"
$fullPath = (Resolve-Path $PptxPath).Path
if ($OutDir) { New-Item -ItemType Directory -Force -Path $OutDir | Out-Null }
if ($PdfPath) {
    $pdfDir = Split-Path -Parent $PdfPath
    if ($pdfDir) { New-Item -ItemType Directory -Force -Path $pdfDir | Out-Null }
}

$hadPpt = @(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
$ppt = New-Object -ComObject PowerPoint.Application
$pres = $null
$openedHere = $false

try {
    foreach ($p in $ppt.Presentations) {
        if ($p.FullName -ieq $fullPath) {
            if ($p.Saved -eq 0) {
                throw "目标 PPTX 在 PowerPoint 中有未保存修改，请先按 Ctrl+S 保存后再导出：$fullPath"
            }
            $pres = $p
            break
        }
    }
    if ($null -eq $pres) {
        # ReadOnly = msoTrue (-1), Untitled = msoFalse (0), WithWindow = msoFalse (0)
        $pres = $ppt.Presentations.Open($fullPath, -1, 0, 0)
        $openedHere = $true
    }

    if ($PdfPath) {
        # ppSaveAsPDF = 32 (preserves native SVG vectors and embedded fonts)
        $pres.SaveAs($PdfPath, 32)
    }

    if ($OutDir -and $Specs) {
        $sw = [double]$pres.PageSetup.SlideWidth
        $sh = [double]$pres.PageSetup.SlideHeight
        if ($sw -ge $sh) {
            $expW = $LongEdge
            $expH = [int][Math]::Round($LongEdge * ($sh / $sw))
        } else {
            $expH = $LongEdge
            $expW = [int][Math]::Round($LongEdge * ($sw / $sh))
        }
        foreach ($item in ($Specs -split ",")) {
            if (-not $item.Trim()) { continue }
            $parts = $item -split ":", 2
            $idx = [int]$parts[0]
            $sid = $parts[1]
            $outPng = Join-Path $OutDir ("{0:D2}_{1}.png" -f $idx, $sid)
            $pres.Slides.Item($idx).Export($outPng, "PNG", $expW, $expH)
        }
    }
}
finally {
    if ($openedHere -and $null -ne $pres) { $pres.Close() }
    if (-not $hadPpt) { $ppt.Quit() }
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt) | Out-Null
}
