<#
.SYNOPSIS
    Batch-convert PDF files to DOCX using Microsoft Word.

.DESCRIPTION
    Recursively finds all .pdf files under the given directory and converts
    each to .docx using Microsoft Word's PDF reflow engine. Skips files
    that already have a matching .docx.

.PARAMETER Path
    Root directory to search for PDF files. Defaults to the script's location.

.PARAMETER Force
    If set, re-converts even if a .docx already exists.

.EXAMPLE
    .\batch_convert.ps1                        # convert all PDFs in current folder
    .\batch_convert.ps1 -Path D:\Papers        # convert all PDFs in D:\Papers
    .\batch_convert.ps1 -Force                 # re-convert everything
#>

param(
    [string]$Path = ".",
    [switch]$Force
)

# Resolve to absolute path
$ResolvedPath = Resolve-Path -Path $Path -ErrorAction Stop

# Find all PDF files recursively
$pdfFiles = Get-ChildItem -Path $ResolvedPath -Recurse -Filter "*.pdf" -File
$total = $pdfFiles.Count
$converted = 0
$skipped = 0
$errors = @()

Write-Host "Found $total PDF file(s) to process." -ForegroundColor Cyan
Write-Host ""

# Launch Word
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0  
} catch {
    Write-Host "ERROR: Could not start Microsoft Word. Is it installed?" -ForegroundColor Red
    Write-Host "       $_" -ForegroundColor Red
    exit 1
}

foreach ($pdf in $pdfFiles) {
    $docxPath = [System.IO.Path]::ChangeExtension($pdf.FullName, ".docx")

    # Skip if DOCX already exists (unless -Force)
    if (!$Force -and (Test-Path -Path $docxPath)) {
        Write-Host "  SKIP  $($pdf.Name) → $docxPath (already exists)" -ForegroundColor Yellow
        $skipped++
        continue
    }

    try {
        Write-Host "  CONV  $($pdf.Name)" -NoNewline

        # Open PDF (ConvertTo parameter allows opening PDF without conversion dialog)
        $doc = $word.Documents.Open($pdf.FullName, $false, $true)

        # Save as DOCX  (wdFormatDocumentDefault = 16)
        $doc.SaveAs2([ref] $docxPath, [ref] 16)
        $doc.Close()

        Write-Host " → $([System.IO.Path]::GetFileName($docxPath))" -ForegroundColor Green
        $converted++
    } catch {
        Write-Host " → ERROR" -ForegroundColor Red
        $errors += "$($pdf.FullName): $_"
    } finally {
        if ($doc) {
            try { $doc.Close() } catch {}
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) | Out-Null
        }
    }
}

# Quit Word and clean up
$word.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
[System.GC]::Collect()
[System.GC]::WaitForPendingFinalizers()

# Summary
Write-Host ""
Write-Host "Done. $converted converted, $skipped skipped, $($errors.Count) error(s)." -ForegroundColor Cyan
if ($errors.Count -gt 0) {
    Write-Host "Errors:" -ForegroundColor Red
    foreach ($err in $errors) {
        Write-Host "  $err" -ForegroundColor Red
    }
}
