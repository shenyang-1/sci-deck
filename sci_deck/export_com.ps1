param(
    [Parameter(Mandatory = $true)][string]$PptxPath,
    [Parameter(Mandatory = $true)][string]$PdfPath
)

$ErrorActionPreference = "Stop"
$fullPath = (Resolve-Path $PptxPath).Path
$pdfDir = Split-Path -Parent $PdfPath
if ($pdfDir) { New-Item -ItemType Directory -Force -Path $pdfDir | Out-Null }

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

    $pres.SaveAs($PdfPath, 32)
}
finally {
    if ($openedHere -and $null -ne $pres) { $pres.Close() }
    if (-not $hadPpt) { $ppt.Quit() }
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt) | Out-Null
}
