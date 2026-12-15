$ErrorActionPreference='Stop'
$renderer = Get-Command pdftoppm.exe -CommandType Application | Select-Object -First 1 -ExpandProperty Source
$preview = Join-Path $PSScriptRoot 'assets\readme\preview'
$doc = $null
$word=New-Object -ComObject Word.Application
try {
    $word.Visible=$false
    $word.DisplayAlerts=0
    $doc=$word.Documents.Open("$PSScriptRoot\resume.docx",$false,$true,$false)
    $doc.Repaginate()
    if ($doc.ComputeStatistics(2) -ne 1) { throw 'Expected a one-page resume. Check Word pagination.' }
    $doc.ExportAsFixedFormat("$PSScriptRoot\resume.pdf",17)
}finally{
    if($doc){$doc.Close(0)}
    $word.Quit()
}
& $renderer -r 300 -png -singlefile "$PSScriptRoot\resume.pdf" $preview
if ($LASTEXITCODE -ne 0) { throw 'PDF preview export failed.' }
