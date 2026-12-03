# Final pagination for simple, rectangular tables. Does not alter listing tables.
function Get-RangePage {
    param($Range)
    $point = $Range.Duplicate
    $point.Collapse(1)
    return $point.Information(3)
}

function Find-TableSplitRow {
    param($Table)
    $firstPage = Get-RangePage $Table.Rows.Item(1).Range
    for ($i = 1; $i -le $Table.Rows.Count; $i++) {
        $row = $Table.Rows.Item($i)
        $startPage = Get-RangePage $row.Range
        $end = $row.Range.Duplicate
        $end.End = $end.End - 1
        $end.Collapse(0)
        if ($startPage -ne $end.Information(3)) {
            throw 'A table row is taller than the available page area; shorten the row before final pagination.'
        }
        if ($startPage -gt $firstPage) { return $i }
    }
    return 0
}

function Format-TableContinuations {
    param($Document)
    $Document.Repaginate()
    # Fail before editing merged or nested data tables.
    foreach ($table in $Document.Tables) {
        if ($table.Style.NameLocal -ne 'Таблица — сетка') { continue }
        if (-not $table.Uniform -or $table.Range.Tables.Count -gt 1) {
            throw 'Final table pagination supports only rectangular tables without merged or nested cells.'
        }
    }
    $splits = 0
    for ($index = 1; $index -le $Document.Tables.Count; $index++) {
        $table = $Document.Tables.Item($index)
        if ($table.Style.NameLocal -ne 'Таблица — сетка') { continue }
        $rowIndex = Find-TableSplitRow $table
        if ($rowIndex -eq 0) { continue }
        $caption = $Document.Range($table.Range.Start - 1, $table.Range.Start - 1).Paragraphs.Item(1)
        if ($caption.Range.Text -notmatch '(?:Таблица|Продолжение таблицы)\s+(\d+)') {
            throw 'A numbered table caption is required immediately before the table.'
        }
        if ($rowIndex -le 2 -and $caption.Range.Text -notmatch "^Продолжение таблицы") {
            throw "Not enough space for the table header and a data row; move the table to a new page."
        }
        $next = $table.Split($rowIndex)
        $separator = $Document.Range($next.Range.Start - 1, $next.Range.Start - 1).Paragraphs.Item(1)
        $captionText = $separator.Range.Duplicate
        $captionText.End = $captionText.End - 1
        $captionText.Text = "Продолжение таблицы "
        $fieldRange = $separator.Range.Duplicate
        $fieldRange.End = $fieldRange.End - 1
        $fieldRange.Collapse(0)
        $Document.Fields.Add($fieldRange, -1, "SEQ MDTable \c \* ARABIC", $false) | Out-Null
        $separator.Range.Style = $Document.Styles.Item('Продолжение таблицы')
        $table.Borders.Item(-3).LineStyle = 0
        foreach ($cell in $table.Rows.Last.Cells) { $cell.Borders.Item(-3).LineStyle = 0 }
        $splits++
        if ($splits -gt 100) { throw 'Table pagination did not converge within 100 splits.' }
        $Document.Repaginate()
        if ((Find-TableSplitRow $table) -ne 0) { throw 'A completed table fragment moved across pages; review table dimensions.' }
    }
    $Document.Repaginate()
    foreach ($table in $Document.Tables) {
        if ($table.Style.NameLocal -eq 'Таблица — сетка' -and (Find-TableSplitRow $table) -ne 0) {
            throw 'Final validation found a table fragment spanning pages.'
        }
    }
    Write-Output "TableContinuations=$splits"
}
