param([Parameter(Mandatory=$true)][string]$Document,
      [Parameter(Mandatory=$true)][string]$Report,
      [Parameter(Mandatory=$true)][string]$Pdf,
      [Parameter(Mandatory=$true)][string]$MainText)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$word = $null; $doc = $null
try {
    $word=New-Object -ComObject Word.Application
    $word.Visible=$false; $word.DisplayAlerts=0
    $doc=$word.Documents.Open($Document, $false, $true)
    $doc.Repaginate()
    $headings=@()
    foreach($p in $doc.Paragraphs) {
        if($p.OutlineLevel -le 2) {
            $r=$p.Range.Duplicate; $r.Collapse(1)
            $headings+=@{text=$p.Range.Text.Trim();page=$r.Information(3);start=$p.Range.Start}
        }
    }
    $tables=@()
    foreach($t in $doc.Tables) {
        $a=$t.Range.Duplicate; $a.Collapse(1)
        $b=$t.Range.Duplicate; $b.End--; $b.Collapse(0)
        $tables+=@{start=$a.Information(3);end=$b.Information(3);rows=$t.Rows.Count}
    }
    $intro=$headings | Where-Object {$_.text -eq 'ВВЕДЕНИЕ'} | Select-Object -First 1
    $chapter1=$headings | Where-Object {$_.text -like '1. СЕМЕЙНЫЕ*'} | Select-Object -First 1
    $chapter2=$headings | Where-Object {$_.text -like '2. СРАВНЕНИЕ*'} | Select-Object -First 1
    $conclusion=$headings | Where-Object {$_.text -eq 'ЗАКЛЮЧЕНИЕ'} | Select-Object -First 1
    $bib=$headings | Where-Object {$_.text -eq 'СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ'} | Select-Object -First 1
    $history=$doc.Content.Duplicate; $history.Find.ClearFormatting()
    $hs=$history.Find.Execute('Как менялось изучение семейных отношений.')
    $historyEnd=$doc.Content.Duplicate; $historyEnd.Find.ClearFormatting()
    $he=$historyEnd.Find.Execute('Для этой курсовой удобно различать три стороны объяснения семейных трудностей.')
    $historyResult=@{start_found=$hs;end_found=$he}
    if($hs -and $he){$historyResult.start=$history.Information(3);$historyResult.end=$historyEnd.Information(3)}
    $preface=$doc.Content.Duplicate; $preface.Find.ClearFormatting();$pf=$preface.Find.Execute('Объект исследования')
    $prefaceResult=@{found=$pf}
    if($pf){$prefaceResult.start=$intro.page;$prefaceResult.end=$preface.Information(3);$prefaceResult.characters=$doc.Range($intro.start,$preface.Start).Characters.Count}
    $toc=$doc.TablesOfContents.Item(1).Range
    $ta=$toc.Duplicate;$ta.Collapse(1);$tb=$toc.Duplicate;$tb.Collapse(0)
    $setup=$doc.Sections.Item(1).PageSetup
    $introPages=$chapter1.page-$intro.page
    $conclusionPages=$bib.page-$conclusion.page
    $mainPages=$bib.page-$intro.page
    $analyticalPages=$conclusion.page-$chapter2.page
    $chapterPages=$conclusion.page-$chapter1.page
    $result=@{word_version=$word.Version;pages=$doc.ComputeStatistics(2);headings=$headings;tables=$tables;
        introduction_pages=$introPages;conclusion_pages=$conclusionPages;main_text_pages=$mainPages;
        including_preliminary_pages=$bib.page-1;analytical_pages=$analyticalPages;chapters_pages=$chapterPages;
        analytical_share_main=100*$analyticalPages/$mainPages;analytical_share_chapters=100*$analyticalPages/$chapterPages;
        analytical_share_with_preliminary=100*$analyticalPages/($bib.page-1);
        history=$historyResult;intro_preface=$prefaceResult;toc_start=$ta.Information(3);toc_end=$tb.Information(3);
        page_setup=@{width_pt=$setup.PageWidth;height_pt=$setup.PageHeight;left_pt=$setup.LeftMargin;right_pt=$setup.RightMargin;top_pt=$setup.TopMargin;bottom_pt=$setup.BottomMargin};
        font=$doc.Styles.Item(-1).Font.Name;font_size=$doc.Styles.Item(-1).Font.Size;
        line_spacing_pt=$doc.Styles.Item(-1).ParagraphFormat.LineSpacing;line_spacing_rule=$doc.Styles.Item(-1).ParagraphFormat.LineSpacingRule;
        first_line_indent_pt=$doc.Styles.Item(-1).ParagraphFormat.FirstLineIndent}
    [IO.File]::WriteAllText($Report,($result | ConvertTo-Json -Depth 9),[Text.UTF8Encoding]::new($false))
    $main=$doc.Range($intro.start,$bib.start).Text.Replace([char]7,"`t").Replace("`r","`n")
    [IO.File]::WriteAllText($MainText,$main,[Text.UTF8Encoding]::new($false))
    $doc.ExportAsFixedFormat($Pdf,17)
    $result | ConvertTo-Json -Depth 9
} finally {
    if($doc){$doc.Close(0)}
    if($word){$word.Quit()}
}
