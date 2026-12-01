# Read-only Word layout inspection and PDF export of the separate v3 document.
param([Parameter(Mandatory=$true)][string]$Document,
      [Parameter(Mandatory=$true)][string]$Report,
      [Parameter(Mandatory=$true)][string]$Pdf)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$tempFile = Join-Path ([IO.Path]::GetTempPath()) ("coursework-v3-check-" + [guid]::NewGuid() + ".docx")
Copy-Item -LiteralPath $Document -Destination $tempFile
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($tempFile, $false, $true)
    $doc.Repaginate()
    $headings = @()
    foreach ($p in $doc.Paragraphs) {
        if ($p.OutlineLevel -le 2) {
            $r = $p.Range.Duplicate
            $r.Collapse(1)
            $headings += @{text=$p.Range.Text.Trim(); page=$r.Information(3)}
        }
    }
    $tables = @()
    foreach ($t in $doc.Tables) {
        $startRange = $t.Range.Duplicate; $startRange.Collapse(1)
        $endRange = $t.Range.Duplicate; $endRange.End--; $endRange.Collapse(0)
        $tables += @{start=$startRange.Information(3); end=$endRange.Information(3); rows=$t.Rows.Count}
    }
    $history = $doc.Content.Duplicate
    $history.Find.ClearFormatting()
    $foundStart = $history.Find.Execute('Развитие исследуемой проблемы.')
    $historyEnd = $doc.Content.Duplicate
    $historyEnd.Find.ClearFormatting()
    $foundEnd = $historyEnd.Find.Execute('Рабочие понятия позволяют сформулировать')
    $historyResult = @{found=$foundStart -and $foundEnd}
    if ($foundStart -and $foundEnd) {
        $historyResult.start = $history.Information(3)
        $historyResult.end = $historyEnd.Information(3)
        $historyResult.characters = $doc.Range($history.Start, $historyEnd.Start).Characters.Count
    }
    $section = $doc.Sections.Item(1)
    $result = @{word=$word.Version; pages=$doc.ComputeStatistics(2); headings=$headings; tables=$tables;
                history=$historyResult; tocCount=$doc.TablesOfContents.Count;
                marginsPoints=@{left=$section.PageSetup.LeftMargin; right=$section.PageSetup.RightMargin;
                top=$section.PageSetup.TopMargin; bottom=$section.PageSetup.BottomMargin};
                note='Read-only pagination, not visual inspection or independent scientific review'}
    $result | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $Report -Encoding UTF8
    $doc.ExportAsFixedFormat($Pdf, 17)
    $doc.Close(0); $doc=$null
} finally {
    if ($doc) { $doc.Close(0) }
    if ($word) { $word.Quit() }
    Remove-Item -LiteralPath $tempFile
}
