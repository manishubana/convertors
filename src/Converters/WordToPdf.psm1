Set-StrictMode -Version Latest

function Export-Document {
    param([string]$Source, [string]$Destination, [scriptblock]$OnProgress)
    $ErrorActionPreference = 'Stop'
    $word = $null
    $documents = $null
    $document = $null
    $options = $null
    $previousUpdateLinks = $null
    $temporary = Join-Path ([IO.Path]::GetDirectoryName($Destination)) ('.convertors-' + [guid]::NewGuid().ToString('N') + '.pdf')
    try {
        if ([IO.File]::Exists($Destination)) { throw 'PDF already exists. Move or remove it before converting again.' }
        & $OnProgress 5 'Starting Microsoft Word'
        try { $word = New-Object -ComObject Word.Application } catch {
            throw 'Microsoft Word desktop is required. Install and activate Word, then try again.'
        }
        $word.Visible = $false
        $word.DisplayAlerts = 0
        $word.AutomationSecurity = 3 # Disable document macros before opening any input.
        $options = $word.Options
        $previousUpdateLinks = $options.UpdateLinksAtOpen
        $options.UpdateLinksAtOpen = $false
        & $OnProgress 20 'Opening document'
        $documents = $word.Documents
        $missing = [Type]::Missing
        # Read-only, no recent-file entry, empty passwords (fail rather than prompt), no encoding dialog.
        $document = $documents.Open($Source, $false, $true, $false, '', '', $false, '', '', 0, $missing, $false, $missing, $missing, $true, $missing)
        & $OnProgress 45 'Exporting PDF'
        $document.ExportAsFixedFormat($temporary, 17)
        & $OnProgress 90 'Saving PDF beside original'
        if (-not [IO.File]::Exists($temporary) -or ([IO.FileInfo]$temporary).Length -eq 0) {
            throw 'Word did not produce a PDF.'
        }
        # File.Move refuses to overwrite even if another process created the target during export.
        [IO.File]::Move($temporary, $Destination)
        & $OnProgress 100 'Saved'
    } finally {
        if ($null -ne $document) {
            try { $document.Close(0) } catch { }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($document)
        }
        if ($null -ne $documents) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($documents) }
        if ($null -ne $options) {
            try { $options.UpdateLinksAtOpen = $previousUpdateLinks } catch { }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($options)
        }
        if ($null -ne $word) {
            try { $word.Quit(0) } catch { }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($word)
        }
        if ([IO.File]::Exists($temporary)) { [IO.File]::Delete($temporary) }
    }
}
Export-ModuleMember -Function Export-Document
