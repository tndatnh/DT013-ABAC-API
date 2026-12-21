$src = "C:\Users\dat\Downloads\Bao_cao_giua_ky_DT013_Slide_V2.pptx"
$dst1 = "C:\Users\dat\Downloads\Bao_cao_giua_ky_DT013_Slide_V2.pdf"
$dst2 = "D:\DT013_ABAC_API\report\Bao_cao_giua_ky_DT013_Slide_V2.pdf"

$ppt = New-Object -ComObject PowerPoint.Application
try {
    # 32 = ppSaveAsPDF, msoFalse = 0
    $presentation = $ppt.Presentations.Open($src, 0, 0, 0)
    $presentation.SaveAs($dst1, 32)
    $presentation.SaveAs($dst2, 32)
    $presentation.Close()
    Write-Host "Successfully converted presentation to PDF!"
}
catch {
    Write-Error $_
}
finally {
    $ppt.Quit()
}
