$powerpoint = New-Object -ComObject PowerPoint.Application
try {
    $pptxPath = "D:\DT013_ABAC_API\report\Bao_cao_cuoi_ky_DT013_Slide.pptx"
    $pdfPath = "D:\DT013_ABAC_API\report\Bao_cao_cuoi_ky_DT013_Slide.pdf"
    $pres = $powerpoint.Presentations.Open($pptxPath, [Microsoft.Office.Core.MsoTriState]::msoFalse, [Microsoft.Office.Core.MsoTriState]::msoFalse, [Microsoft.Office.Core.MsoTriState]::msoFalse)
    $pres.SaveAs($pdfPath, 32) # 32 = ppSaveAsPDF
    $pres.Close()
    Write-Host "Slide PDF export successful: $pdfPath"
} catch {
    Write-Error $_.Exception.Message
} finally {
    $powerpoint.Quit()
}
