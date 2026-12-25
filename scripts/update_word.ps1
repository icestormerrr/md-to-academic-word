param(
    [Parameter(Mandatory = $true)][string]$DocumentPath,
    [string]$PdfPath,
    [switch]$FinalizeTables
)
$ErrorActionPreference = 'Stop'

function Start-HiddenWord {
    $application = New-Object -ComObject Word.Application
    $application.Visible = $false
    $application.DisplayAlerts = 0
    $application.AutomationSecurity = 3
    return $application
}

function Update-DocumentFields {
    param($Document)
    # Built-in TOC styles: use identifiers so localized Word names do not matter.
    foreach ($styleId in @(-20, -21, -22)) {
        $tocStyle = $Document.Styles.Item($styleId)
        $tocStyle.ParagraphFormat.LeftIndent = 0
        $tocStyle.ParagraphFormat.FirstLineIndent = 0
        $tocStyle.ParagraphFormat.RightIndent = 0
        $textWidth = $Document.PageSetup.PageWidth - $Document.PageSetup.LeftMargin - $Document.PageSetup.RightMargin
        $tocStyle.ParagraphFormat.TabStops.ClearAll()
        $tocStyle.ParagraphFormat.TabStops.Add([single]$textWidth, 2, 1) | Out-Null
    }
    $Document.Fields.Update() | Out-Null
    foreach ($contents in $Document.TablesOfContents) {
        foreach ($paragraph in $contents.Range.Paragraphs) {
            $paragraph.Range.ParagraphFormat.Reset()
        }
    }
    $Document.Repaginate()
    foreach ($contents in $Document.TablesOfContents) {
        $contents.UpdatePageNumbers()
    }
    $Document.Save()
}

function Export-DocumentPdf {
    param($Document, [string]$OutputPath)
    $absolutePath = [IO.Path]::GetFullPath($OutputPath)
    $pdfFormat = 17
    $Document.ExportAsFixedFormat($absolutePath, $pdfFormat)
}

$wordApplication = $null
$openedDocument = $null
$discardUnsavedChanges = 0
try {
    $wordApplication = Start-HiddenWord
    $absoluteDocumentPath = [IO.Path]::GetFullPath($DocumentPath)
    $openedDocument = $wordApplication.Documents.Open([ref]$absoluteDocumentPath)
    Update-DocumentFields $openedDocument
    if ($FinalizeTables) {
        . (Join-Path $PSScriptRoot "table_pagination.ps1")
        # Each split shifts the following pages, so repeat both passes until nothing changes.
        $tableSplits = 0
        $listingSplits = 0
        for ($pass = 0; $pass -lt 5; $pass++) {
            $tables = Format-TableContinuations $openedDocument
            $listings = Format-ListingContinuations $openedDocument
            $tableSplits += $tables
            $listingSplits += $listings
            if ($tables + $listings -eq 0) { break }
        }
        if ($tables + $listings -ne 0) { throw 'Final pagination did not converge.' }
        foreach ($contents in $openedDocument.TablesOfContents) { $contents.UpdatePageNumbers() }
        $openedDocument.Save()
    }
    if ($PdfPath) {
        Export-DocumentPdf $openedDocument $PdfPath
    }
    $pageStatistic = 2
    $pageCount = $openedDocument.ComputeStatistics([ref]$pageStatistic)
    if ($FinalizeTables) {
        Write-Output ('TableContinuations=' + $tableSplits + ' ListingContinuations=' + $listingSplits)
    }
    Write-Output ('Pages=' + $pageCount + ' MathObjects=' + $openedDocument.OMaths.Count)
} finally {
    if ($null -ne $openedDocument) {
        $openedDocument.Close([ref]$discardUnsavedChanges)
    }
    if ($null -ne $wordApplication) {
        $wordApplication.Quit([ref]$discardUnsavedChanges)
    }
}
