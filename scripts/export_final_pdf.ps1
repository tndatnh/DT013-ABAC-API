$word = New-Object -ComObject Word.Application
$word.Visible = $false
try {
    $docPath = "D:\DT013_ABAC_API\report\Bao_cao_cuoi_ky_DT013_ABAC.docx"
    $pdfPath = "D:\DT013_ABAC_API\report\Bao_cao_cuoi_ky_DT013_ABAC.pdf"
    $doc = $word.Documents.Open($docPath)
    $doc.SaveAs([ref]$pdfPath, [ref]17)
    $doc.Close()
    Write-Host "PDF export successful: $pdfPath"
} catch {
    Write-Error $_.Exception.Message
} finally {
    $word.Quit()
}
