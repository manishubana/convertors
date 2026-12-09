param([switch]$Export)
$ErrorActionPreference = 'Stop'
$root = Join-Path $PSScriptRoot ('artifacts/open-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($root)
$source = Join-Path $root 'Sample.rtf'
[IO.File]::WriteAllText($source, '{\rtf1\ansi Sample document for PDF export.}')
$module = Import-Module (Join-Path $PSScriptRoot '../src/Converters/WordToPdf.psm1') -Force -PassThru
try {
    if ($Export) {
        Export-Document -Source $source -Destination (Join-Path $root 'Sample.pdf') -OnProgress { param($p, $m) Write-Output "$p $m" }
        $bytes = [IO.File]::ReadAllBytes((Join-Path $root 'Sample.pdf'))
        if ([Text.Encoding]::ASCII.GetString($bytes, 0, 5) -ne '%PDF-') { throw 'Invalid PDF output.' }
    } else {
        # Exercise the production document-opening code without needing to create
        # a document in Word or reach export on machines with licensing issues.
        & $module {
            param($path)
            $word = $null; $documents = $null; $document = $null
            try {
                $word = New-Object -ComObject Word.Application
                $word.Visible = $false
                $word.DisplayAlerts = 0
                $word.AutomationSecurity = 3
                $documents = $word.Documents
                $document = Open-WordDocument -Documents $documents -Source $path
                if (-not $document.ReadOnly) { throw 'Document should open read-only.' }
                if ($document.FullName -ne $path) { throw 'Wrong document opened.' }
            } finally {
                if ($null -ne $document) { $saveChanges = 0; $document.Close([ref]$saveChanges); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($document) }
                if ($null -ne $documents) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($documents) }
                if ($null -ne $word) { $saveChanges = 0; $word.Quit([ref]$saveChanges); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($word) }
            }
        } $source
    }
    Write-Output 'Word COM regression passed: sample opens read-only through the production document-opening code.'
} catch {
    Write-Output $_.Exception.ToString()
    Write-Output $_.ScriptStackTrace
    exit 1
}
