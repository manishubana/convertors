$ErrorActionPreference = 'Stop'
$root = Join-Path $PSScriptRoot ('artifacts/word-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($root)
$src = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../src'))
Import-Module (Join-Path $src 'Core.psm1') -Force
$converter = (Import-PowerShellDataFile (Join-Path $src 'Registry.psd1')).Converters[0]
$word = $null
$documents = $null
$document = $null
$selection = $null
$files = @()
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $documents = $word.Documents
    foreach ($format in @(@('doc', 0), @('docx', 16), @('docm', 13), @('dot', 1), @('dotx', 14), @('dotm', 15), @('rtf', 6), @('odt', 23), @('xml', 11))) {
        $document = $documents.Add()
        $selection = $document.Content
        $selection.Text = "Convertors integration test`r`nA sample document with a second paragraph.`r`nFilename and folder must be preserved."
        $path = Join-Path $root ("Sample $($format[0]).$($format[0])")
        $document.SaveAs2($path, [int]$format[1])
        $files += $path
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($selection)
        $selection = $null
        $saveChanges = 0
        $document.Close([ref]$saveChanges)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($document)
        $document = $null
    }
} finally {
    if ($null -ne $selection) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($selection) }
    if ($null -ne $document) { $saveChanges = 0; $document.Close([ref]$saveChanges); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($document) }
    if ($null -ne $documents) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($documents) }
    if ($null -ne $word) { $saveChanges = 0; $word.Quit([ref]$saveChanges); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($word) }
}
$backup = Join-Path $root 'Backup.wbk'
[IO.File]::Copy($files[0], $backup)
$files += $backup
$before = @{}
foreach ($file in $files) { $before[$file] = (Get-FileHash -LiteralPath $file).Hash }
for ($offset = 0; $offset -lt $files.Count; $offset += 5) {
    $subset = @($files[$offset..([Math]::Min($offset + 4, $files.Count - 1))])
    $plan = @(Get-ConversionPlan -Paths $subset -Converter $converter)
    $events = [Collections.Concurrent.ConcurrentQueue[object]]::new()
    $runspace = [RunspaceFactory]::CreateRunspace()
    $runspace.ApartmentState = 'STA'
    $runspace.ThreadOptions = 'ReuseThread'
    $runspace.Open()
    $worker = [PowerShell]::Create()
    $worker.Runspace = $runspace
    try {
        [void]$worker.AddScript({
            param($src, $plan, $converter, $events)
            Import-Module (Join-Path $src 'Core.psm1') -Force
            Invoke-ConversionBatch -Plan $plan -Converter $converter -Root $src -Events $events
        }).AddArgument($src).AddArgument($plan).AddArgument($converter).AddArgument($events)
        [void]$worker.Invoke()
        if ($worker.HadErrors) { throw ($worker.Streams.Error | Out-String) }
        $all = @($events.ToArray())
        $errors = @($all | Where-Object { $_.Kind -eq 'Fatal' -or ($_.Kind -eq 'Result' -and -not $_.Success) })
        if ($errors.Count -gt 0) { throw ($errors | ConvertTo-Json) }
        if (($all | Where-Object Kind -eq 'Done').Failures -ne 0) { throw 'Batch did not finish successfully.' }
    } finally { $worker.Dispose(); $runspace.Dispose() }
}
foreach ($file in $files) {
    $pdf = [IO.Path]::ChangeExtension($file, '.pdf')
    $bytes = [IO.File]::ReadAllBytes($pdf)
    if ([Text.Encoding]::ASCII.GetString($bytes, 0, 5) -ne '%PDF-') { throw "Invalid PDF: $pdf" }
    if ((Get-FileHash -LiteralPath $file).Hash -ne $before[$file]) { throw "Source changed: $file" }
}
$events = [Collections.Concurrent.ConcurrentQueue[object]]::new()
$plan = @(Get-ConversionPlan -Paths @($files[0]) -Converter $converter)
$hash = (Get-FileHash -LiteralPath $plan[0].Destination).Hash
Invoke-ConversionBatch -Plan $plan -Converter $converter -Root $src -Events $events
if (($events.ToArray() | Where-Object Kind -eq 'Done').Failures -ne 1) { throw 'Expected overwrite refusal.' }
if ((Get-FileHash -LiteralPath $plan[0].Destination).Hash -ne $hash) { throw 'Existing PDF was modified.' }
Write-Output "Word integration passed: 10 formats, background batches, PDF signatures, preserved sources, overwrite protection. Artifacts: $root"
