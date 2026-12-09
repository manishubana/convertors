Set-StrictMode -Version Latest

function Open-WordDocument {
    param($Documents, [string]$Source)
    if ($null -eq $Documents) { throw 'Word did not provide its document collection. Check that Word is activated and ready.' }
    # Pass concrete COM values: Type.Missing triggers a null-reference error in
    # Windows PowerShell's Word interop binder on some Office installations.
    # Read-only, no recent-file entry, empty passwords, no encoding dialog.
    $document = $Documents.Open($Source, $false, $true, $false, '', '', $false, '', '', 0, 0, $false, $false, 0, $true, '')
    if ($null -eq $document) { throw 'Word could not open the document. Check for a password, Protected View, or an activation prompt in Word.' }
    return $document
}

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
        $document = Open-WordDocument -Documents $documents -Source $Source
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
            try { $saveChanges = 0; $document.Close([ref]$saveChanges) } catch { }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($document)
        }
        if ($null -ne $documents) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($documents) }
        if ($null -ne $options) {
            try { $options.UpdateLinksAtOpen = $previousUpdateLinks } catch { }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($options)
        }
        if ($null -ne $word) {
            try { $saveChanges = 0; $word.Quit([ref]$saveChanges) } catch { }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($word)
        }
        if ([IO.File]::Exists($temporary)) { [IO.File]::Delete($temporary) }
    }
}
Export-ModuleMember -Function Export-Document
