# Final pagination for simple, rectangular tables and for listings.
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

function Find-ListingSplitPosition {
    param($Document, $Table)
    # Position of the line break before the first code line that ends on a later page.
    $cell = $Table.Cell(1, 1)
    $start = $cell.Range.Start
    $firstPage = Get-RangePage $cell.Range
    $lines = $cell.Range.Text.Split([char]11)
    $offset = 0
    for ($i = 0; $i -lt $lines.Count; $i++) {
        # The text ends with the cell mark, which takes one position but two characters.
        $length = $lines[$i].Length - [int]($i -eq $lines.Count - 1)
        $probe = $start + $offset + [Math]::Max($length - 1, 0)
        $point = $Document.Range($probe, $probe + 1)
        if ($i -gt 0 -and $point.Information(3) -gt $firstPage) { return $start + $offset - 1 }
        $offset += $length + 1
    }
    return 0
}

function Format-ListingContinuations {
    param($Document)
    $Document.Repaginate()
    $splits = 0
    $references = @{}
    for ($index = 1; $index -le $Document.Tables.Count; $index++) {
        $table = $Document.Tables.Item($index)
        if ($table.Style.NameLocal -ne 'Листинг — рамка') { continue }
        $split = Find-ListingSplitPosition $Document $table
        if ($split -eq 0) { continue }
        $caption = $Document.Range($table.Range.Start - 1, $table.Range.Start - 1).Paragraphs.Item(1)
        $number = [regex]::Match($caption.Range.Text, '(?:Листинг|Продолжение листинга)\s+((?:\d+|[А-ЯЁA-Z])\.)?(\d+)')
        if (-not $number.Success) {
            throw 'A numbered listing caption is required immediately before the listing.'
        }
        # A listing that starts with a single line at the page bottom moves to the next page.
        $cell = $table.Cell(1, 1)
        $firstBreak = $cell.Range.Start + $cell.Range.Text.IndexOf([char]11)
        if ($caption.Range.Text -notmatch "^Продолжение листинга" -and $split -eq $firstBreak) {
            $caption.PageBreakBefore = -1
            $Document.Repaginate()
            $split = Find-ListingSplitPosition $Document $table
            if ($split -eq 0) { continue }
        }
        # A continued part repeats the whole number of the first caption through a
        # bookmark around that number, as continued tables do.
        $numberText = $number.Groups[1].Value + $number.Groups[2].Value
        if (-not $references.ContainsKey($numberText)) {
            $range = $caption.Range.Duplicate
            $range.Start = $caption.Range.Start + $number.Groups[2].Index - $number.Groups[1].Length
            $range.End = $range.Start + $numberText.Length
            $references[$numberText] = $Document.Bookmarks.Add("_RefMDListing$index", $range).Name
        }
        # Turn the line break into a paragraph mark, move the remaining code into a new row
        # and cut that row off as a separate table.
        $Document.Range($split, $split + 1).Text = "`r"
        $cell = $table.Cell(1, 1)
        $remainder = $Document.Range($split + 1, $cell.Range.End - 1)
        $target = $table.Rows.Add().Cells.Item(1).Range
        $target.End = $target.End - 1
        $target.FormattedText = $remainder.FormattedText
        $Document.Range($split, $cell.Range.End - 1).Text = ""
        if ($cell.Range.Paragraphs.Count -ne 1) {
            throw 'The first part of a listing kept an empty line; review listing dimensions.'
        }
        $next = $table.Split(2)
        $separator = $Document.Range($next.Range.Start - 1, $next.Range.Start - 1).Paragraphs.Item(1)
        $captionText = $separator.Range.Duplicate
        $captionText.End = $captionText.End - 1
        $captionText.Text = "Продолжение листинга "
        $fieldRange = $separator.Range.Duplicate
        $fieldRange.End = $fieldRange.End - 1
        $fieldRange.Collapse(0)
        $Document.Fields.Add($fieldRange, -1, "REF $($references[$numberText]) \h", $false) | Out-Null
        $separator.Range.Style = $Document.Styles.Item('Продолжение листинга')
        $table.Borders.Item(-3).LineStyle = 0
        foreach ($cell in $table.Rows.Last.Cells) { $cell.Borders.Item(-3).LineStyle = 0 }
        $splits++
        if ($splits -gt 100) { throw 'Listing pagination did not converge within 100 splits.' }
        $Document.Repaginate()
        if ((Find-ListingSplitPosition $Document $table) -ne 0) { throw 'A completed listing fragment moved across pages; review listing dimensions.' }
    }
    $Document.Repaginate()
    foreach ($table in $Document.Tables) {
        if ($table.Style.NameLocal -eq 'Листинг — рамка' -and (Find-ListingSplitPosition $Document $table) -ne 0) {
            throw 'Final validation found a listing fragment spanning pages.'
        }
    }
    return $splits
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
    $references = @{}
    for ($index = 1; $index -le $Document.Tables.Count; $index++) {
        $table = $Document.Tables.Item($index)
        if ($table.Style.NameLocal -ne 'Таблица — сетка') { continue }
        $rowIndex = Find-TableSplitRow $table
        if ($rowIndex -eq 0) { continue }
        $caption = $Document.Range($table.Range.Start - 1, $table.Range.Start - 1).Paragraphs.Item(1)
        $number = [regex]::Match($caption.Range.Text, '(?:Таблица|Продолжение таблицы)\s+((?:\d+|[А-ЯЁA-Z])\.)?(\d+)')
        if (-not $number.Success) {
            throw 'A numbered table caption is required immediately before the table.'
        }
        if ($rowIndex -le 2 -and $caption.Range.Text -notmatch "^Продолжение таблицы") {
            throw "Not enough space for the table header and a data row; move the table to a new page."
        }
        # A continued part repeats the whole number of the first caption. A bookmark
        # spans that number: its chapter text is literal and its counter is a SEQ field.
        $numberText = $number.Groups[1].Value + $number.Groups[2].Value
        if (-not $references.ContainsKey($numberText)) {
            $range = $caption.Range.Duplicate
            $range.Start = $caption.Range.Start + $number.Groups[2].Index - $number.Groups[1].Length
            $range.End = $range.Start + $numberText.Length
            $references[$numberText] = $Document.Bookmarks.Add("_RefMDTable$index", $range).Name
        }
        $next = $table.Split($rowIndex)
        $separator = $Document.Range($next.Range.Start - 1, $next.Range.Start - 1).Paragraphs.Item(1)
        $captionText = $separator.Range.Duplicate
        $captionText.End = $captionText.End - 1
        $captionText.Text = "Продолжение таблицы "
        $fieldRange = $separator.Range.Duplicate
        $fieldRange.End = $fieldRange.End - 1
        $fieldRange.Collapse(0)
        $Document.Fields.Add($fieldRange, -1, "REF $($references[$numberText]) \h", $false) | Out-Null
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
    return $splits
}
