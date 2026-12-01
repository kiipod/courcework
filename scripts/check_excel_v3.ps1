# Recalculate a temporary copy in desktop Excel; preserve the generated source workbook.
param([Parameter(Mandatory=$true)][string]$Workbook,
      [Parameter(Mandatory=$true)][string]$Report)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$tempFile = Join-Path ([IO.Path]::GetTempPath()) ("comparison-v3-" + [guid]::NewGuid() + ".xlsx")
Copy-Item -LiteralPath $Workbook -Destination $tempFile
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $book = $excel.Workbooks.Open($tempFile, 0, $true)
    $excel.CalculateFullRebuild()
    $formulas = @()
    foreach ($sheet in $book.Worksheets) {
        foreach ($cell in $sheet.UsedRange.Cells) {
            if ($cell.HasFormula) {
                $formulas += @{sheet=$sheet.Name; address=$cell.Address($false,$false);
                               formula=$cell.Formula; value=$cell.Value2}
            }
        }
    }
    @{excel=$excel.Version; sheets=$book.Worksheets.Count; formulas=$formulas;
      note='Temporary read-only copy; calculated values, not independent source validation'} |
        ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $Report -Encoding UTF8
    $book.Close($false); $book=$null
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
    Remove-Item -LiteralPath $tempFile
}
