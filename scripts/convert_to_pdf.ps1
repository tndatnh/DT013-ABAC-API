$src = "C:\Users\dat\Downloads\tyag018_Dich_Tieng_Viet.docx"
$dst1 = "C:\Users\dat\Downloads\tyag018_Dich_Tieng_Viet.pdf"
$dst2 = "D:\DT013_ABAC_API\report\tyag018_Dich_Tieng_Viet.pdf"

$word = New-Object -ComObject Word.Application
$word.Visible = $false
try {
    $doc = $word.Documents.Open($src)
    $doc.SaveAs([ref]$dst1, [ref]17)
    $doc.SaveAs([ref]$dst2, [ref]17)
    $doc.Close()
    Write-Host "Conversion completed successfully!"
}
catch {
    Write-Error $_
}
finally {
    $word.Quit()
}
