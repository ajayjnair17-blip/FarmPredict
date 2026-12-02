$app = New-Object -ComObject PowerPoint.Application
$pptPath = "c:\Users\Victus\Downloads\website\Lake_Ecosystem_Assessment_Full_Project_Presentation.pptx"
$outDir = "c:\Users\Victus\Downloads\website\full_slide_preview"

if (-not (Test-Path $outDir)) {
    New-Item -ItemType Directory -Force -Path $outDir | Out-Null
}

$pres = $app.Presentations.Open($pptPath, [Microsoft.Office.Core.MsoTriState]::msoFalse, [Microsoft.Office.Core.MsoTriState]::msoFalse, [Microsoft.Office.Core.MsoTriState]::msoFalse)
$pres.Export($outDir, "PNG", 1920, 1080)
$pres.Close()
$app.Quit()
Write-Host "Full presentation exported successfully"
