$ErrorActionPreference="Stop"
Add-Type -Path "$PSScriptRoot\..\bin\CoolWord.dll"
$w=New-Object -ComObject Word.Application
try {
    $d=$w.Documents.Add()
    $d.Content.Text="A   B,C`rD"
    $d.Range(4,5).Bold=-1
    $h=$d.Sections.Item(1).Headers.Item(1)
    $h.Range.Text="KEEP"
    $d.Range(9,9).InsertBreak(2)
    $o=New-Object CoolWord.Modules.AdminFormat.AdminDocOptions
    for ($i=0; $i -lt 2; $i++) {
        [CoolWord.Modules.AdminFormat.Decree30Formatter]::ApplyDecree30PageNumbering($d,$o)
        [CoolWord.Modules.AdminFormat.Decree30Formatter]::CleanDocumentParagraphGarbage($d)
        if ($h.Range.Text.Trim() -notmatch '^(2\s+)?KEEP$' -or $h.Range.Fields.Count -ne 3) { throw "Unexpected header $($h.Range.Text), fields $($h.Range.Fields.Count)" }
        if ($d.Paragraphs.Item(1).Range.Text.Trim() -ne 'A B, C' -or $d.Range(2,3).Bold -ne -1) { throw 'Text or formatting changed' }
        if ($d.Sections.Count -ne 2 -or $d.Sections.Item(2).PageSetup.DifferentFirstPageHeaderFooter) { throw 'Section layout changed' }
    }
} finally {
    if ($d) { $d.Close(0) }
    $w.Quit()
}

