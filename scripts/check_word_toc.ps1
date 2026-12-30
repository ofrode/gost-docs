# Called with a disposable copy by inspect --lab --check-word.
param([Parameter(Mandatory=$true)][string]$Path)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$word = $null
$doc = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    $doc = $word.Documents.Open($Path, $false, $true, $false)
    if ($null -eq $doc) { throw 'Word did not open the temporary document. Check the Windows profile and Word setup.' }
    if ($doc.TablesOfContents.Count -ne 1) { throw "Expected one automatic TOC, found $($doc.TablesOfContents.Count)." }
    $toc = $doc.TablesOfContents.Item(1)
    foreach ($phase in 'saved','numbers','full') {
        if ($phase -eq 'numbers') { $toc.UpdatePageNumbers() }
        if ($phase -eq 'full') { $toc.Update() }
        $doc.Repaginate()
        if ($phase -eq 'full') { $toc.UpdatePageNumbers() }
        $pages = @(foreach ($link in $toc.Range.Hyperlinks) {
            if ($link.SubAddress -and $doc.Bookmarks.Exists($link.SubAddress)) {
                $doc.Bookmarks.Item($link.SubAddress).Range.Information(3)
            } else { -1 }
        })
        [pscustomobject]@{
            phase=$phase
            lines=@($toc.Range.Text -split "`r" | Where-Object { $_.Trim() })
            targets=$pages
        } | ConvertTo-Json -Compress -Depth 4
    }
} finally {
    try { if ($null -ne $doc) { $doc.Close(0) } }
    finally { if ($null -ne $word) { $word.Quit(0) } }
}
