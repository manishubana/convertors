param([switch]$SmokeTest)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
[Windows.Forms.Application]::EnableVisualStyles()
Import-Module (Join-Path $PSScriptRoot 'Core.psm1') -Force
$registry = Import-PowerShellDataFile (Join-Path $PSScriptRoot 'Registry.psd1')
$script:paths = @()
$script:busy = $false
$script:worker = $null
$script:jobFolder = $null
$script:eventsRead = 0

$form = New-Object Windows.Forms.Form
$form.Text = 'Convertors'
$form.ClientSize = New-Object Drawing.Size(720, 510)
$form.MinimumSize = $form.Size
$form.StartPosition = 'CenterScreen'
$form.BackColor = [Drawing.Color]::FromArgb(245, 247, 251)
$form.Font = New-Object Drawing.Font('Segoe UI', 10)

function Add-Label($text, $x, $y, $width, $height) {
    $label = New-Object Windows.Forms.Label
    $label.Text = $text
    $label.SetBounds($x, $y, $width, $height)
    $form.Controls.Add($label)
    return $label
}
$title = Add-Label 'A fresh format. The same file.' 28 24 660 40
$title.Font = New-Object Drawing.Font('Segoe UI Semibold', 20)
$subtitle = Add-Label 'Choose up to 5 files. Converted files stay beside the originals.' 30 72 660 26
$picker = New-Object Windows.Forms.ComboBox
$picker.SetBounds(30, 112, 290, 32)
$picker.DropDownStyle = 'DropDownList'
foreach ($converter in $registry.Converters) { [void]$picker.Items.Add($converter.Name) }
$picker.SelectedIndex = 0
$form.Controls.Add($picker)
$browse = New-Object Windows.Forms.Button
$browse.Text = 'Browse files...'
$browse.SetBounds(500, 108, 190, 38)
$form.Controls.Add($browse)
$list = New-Object Windows.Forms.ListView
$list.SetBounds(30, 165, 660, 195)
$list.View = 'Details'
$list.FullRowSelect = $true
$list.GridLines = $false
$list.ShowItemToolTips = $true
[void]$list.Columns.Add('Document', 260)
[void]$list.Columns.Add('Status', 365)
$form.Controls.Add($list)
$hint = Add-Label 'No files selected. Browse to get started.' 30 368 660 24
$progress = New-Object Windows.Forms.ProgressBar
$progress.SetBounds(30, 403, 590, 15)
$form.Controls.Add($progress)
$percentage = Add-Label '0%' 630 396 60 30
$percentage.TextAlign = 'MiddleRight'
$status = Add-Label 'Ready' 30 443 440 40
$convert = New-Object Windows.Forms.Button
$convert.Text = 'Convert to PDF'
$convert.SetBounds(500, 438, 190, 42)
$convert.BackColor = [Drawing.Color]::FromArgb(43, 89, 221)
$convert.ForeColor = [Drawing.Color]::White
$convert.FlatStyle = 'Flat'
$convert.Enabled = $false
$form.Controls.Add($convert)

$browse.Add_Click({
    $converter = $registry.Converters[$picker.SelectedIndex]
    $dialog = New-Object Windows.Forms.OpenFileDialog
    try {
        $patterns = ($converter.Extensions | ForEach-Object { '*' + $_ }) -join ';'
        $dialog.Title = 'Choose up to 5 documents to convert'
        $dialog.Filter = "$($converter.Name) documents|$patterns"
        $dialog.Multiselect = $true
        if ($dialog.ShowDialog($form) -ne 'OK') { return }
        try { $plan = @(Get-ConversionPlan -Paths $dialog.FileNames -Converter $converter) } catch {
            [void][Windows.Forms.MessageBox]::Show($form, $_.Exception.Message, 'Check your selection', 'OK', 'Warning')
            return
        }
        $script:paths = @($plan.Source)
        $list.Items.Clear()
        foreach ($item in $plan) {
            $row = New-Object Windows.Forms.ListViewItem([IO.Path]::GetFileName($item.Source))
            [void]$row.SubItems.Add('Ready')
            $row.ToolTipText = $item.Source + "`nSaves to: " + $item.Destination
            [void]$list.Items.Add($row)
        }
        $hint.Text = "$($plan.Count) of 5 files selected. Original files remain unchanged."
        $progress.Value = 0
        $percentage.Text = '0%'
        $status.Text = 'Ready to convert'
        $convert.Enabled = $true
    } finally { $dialog.Dispose() }
})
$picker.Add_SelectedIndexChanged({
    $script:paths = @()
    $list.Items.Clear()
    $convert.Enabled = $false
    $hint.Text = 'Browse to select documents for this converter.'
    $convert.Text = 'Convert to ' + $registry.Converters[$picker.SelectedIndex].OutputExtension.TrimStart('.').ToUpperInvariant()
})

$timer = New-Object Windows.Forms.Timer
$timer.Interval = 100
$timer.Add_Tick({
    $finished = $script:worker.HasExited
    $eventsPath = Join-Path $script:jobFolder 'events.jsonl'
    $lines = @()
    if ([IO.File]::Exists($eventsPath)) {
        try {
            $stream = [IO.File]::Open($eventsPath, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
            $reader = New-Object IO.StreamReader($stream)
            try { $contents = $reader.ReadToEnd() } finally { $reader.Dispose() }
            $end = $contents.LastIndexOf("`n")
            if ($end -ge 0) { $lines = @($contents.Substring(0, $end).Split("`n")) }
        } catch [IO.IOException] { return }
    }
    while ($script:eventsRead -lt $lines.Count) {
        try { $event = ConvertFrom-Json -InputObject $lines[$script:eventsRead] } catch { break }
        $script:eventsRead++
        $script:lastUpdate = [DateTime]::UtcNow
        switch ($event.Kind) {
            'Progress' {
                $progress.Value = [Math]::Min(100, [Math]::Max(0, $event.Percent))
                $percentage.Text = "$($progress.Value)%"
                $status.Text = $event.Message
            }
            'Result' {
                $row = $list.Items[$event.Index]
                $row.SubItems[1].Text = $event.Message
                $row.ToolTipText += "`n" + $event.Message
                if (-not $event.Success) { $row.ForeColor = [Drawing.Color]::Firebrick }
                else { $row.ForeColor = [Drawing.Color]::DarkGreen }
            }
            'Fatal' { $status.Text = $event.Message }
            'Done' {
                $script:batchFailures = $event.Failures
                $script:receivedDone = $true
            }
        }
    }
    if (-not $finished -and ([DateTime]::UtcNow - $script:lastUpdate).TotalMinutes -ge 5) {
        $script:worker.Kill()
        $script:worker.WaitForExit()
        $script:timedOut = $true
        $finished = $true
    }
    if ($script:busy -and $finished) {
        $timer.Stop()
        try {
            if ($script:timedOut) { throw 'Word did not respond for 5 minutes. Open Word and check activation or document prompts, then retry. Word may still be open in the background.' }
            if ($script:worker.ExitCode -ne 0 -or -not $script:receivedDone) { throw 'The conversion worker stopped unexpectedly. Open Microsoft Word and check activation and document prompts.' }
            $failed = $script:batchFailures
            $status.Text = if ($failed -eq 0) { 'Done! Converted files are beside the originals.' } else { "Finished with $failed error(s). See file status above." }
        } catch {
            $status.Text = 'Conversion stopped. Please try again.'
            [void][Windows.Forms.MessageBox]::Show($form, $_.Exception.Message, 'Conversion error', 'OK', 'Error')
        } finally {
            $script:worker.Dispose()
            foreach ($name in @('request.xml', 'events.jsonl')) {
                $path = Join-Path $script:jobFolder $name
                if ([IO.File]::Exists($path)) { [IO.File]::Delete($path) }
            }
            [IO.Directory]::Delete($script:jobFolder)
            $script:busy = $false
            $browse.Enabled = $true
            $picker.Enabled = $true
            $convert.Enabled = $true
        }
    }
})
$convert.Add_Click({
    try {
        $converter = $registry.Converters[$picker.SelectedIndex]
        $plan = @(Get-ConversionPlan -Paths $script:paths -Converter $converter)
        $script:jobFolder = Join-Path ([IO.Path]::GetTempPath()) ('convertors-' + [guid]::NewGuid().ToString('N'))
        [void][IO.Directory]::CreateDirectory($script:jobFolder)
        $requestPath = Join-Path $script:jobFolder 'request.xml'
        $eventsPath = Join-Path $script:jobFolder 'events.jsonl'
        @{ Plan = $plan; Converter = $converter } | Export-Clixml -LiteralPath $requestPath
        $script:eventsRead = 0
        $script:batchFailures = 0
        $script:receivedDone = $false
        $script:timedOut = $false
        $script:lastUpdate = [DateTime]::UtcNow
        foreach ($row in $list.Items) { $row.SubItems[1].Text = 'Queued'; $row.ForeColor = [Drawing.Color]::Black }
        $start = New-Object Diagnostics.ProcessStartInfo
        $start.FileName = Join-Path $PSHOME 'powershell.exe'
        $workerPath = Join-Path $PSScriptRoot 'Worker.ps1'
        $start.Arguments = '-NoProfile -STA -ExecutionPolicy Bypass -File "' + $workerPath + '" -RequestPath "' + $requestPath + '" -EventsPath "' + $eventsPath + '"'
        $start.UseShellExecute = $false
        $start.CreateNoWindow = $true
        $script:busy = $true
        $browse.Enabled = $false
        $picker.Enabled = $false
        $convert.Enabled = $false
        $progress.Value = 0
        $percentage.Text = '0%'
        $status.Text = 'Starting conversion...'
        $script:worker = [Diagnostics.Process]::Start($start)
        $timer.Start()
    } catch {
        if ($null -ne $script:worker) { $script:worker.Dispose() }
        $script:busy = $false
        $browse.Enabled = $true
        $picker.Enabled = $true
        $convert.Enabled = $true
        [void][Windows.Forms.MessageBox]::Show($form, $_.Exception.Message, 'Unable to start', 'OK', 'Error')
    }
})
$form.Add_FormClosing({
    param($sender, $eventArgs)
    if ($script:busy) {
        $eventArgs.Cancel = $true
        [void][Windows.Forms.MessageBox]::Show($form, 'Please wait for conversion to finish before closing.', 'Conversion in progress', 'OK', 'Information')
    }
})
try {
    if ($SmokeTest) {
        $form.Show()
        [Windows.Forms.Application]::DoEvents()
        $artifacts = Join-Path $PSScriptRoot '../tests/artifacts'
        [void][IO.Directory]::CreateDirectory($artifacts)
        $bitmap = New-Object Drawing.Bitmap($form.Width, $form.Height)
        try {
            $form.DrawToBitmap($bitmap, (New-Object Drawing.Rectangle(0, 0, $form.Width, $form.Height)))
            $bitmap.Save((Join-Path $artifacts 'app-preview.png'), [Drawing.Imaging.ImageFormat]::Png)
        } finally { $bitmap.Dispose() }
        # Exercise the UI's real button/timer/worker path with a deterministic test plugin.
        $fixture = Join-Path $artifacts 'ui-smoke'
        [void][IO.Directory]::CreateDirectory($fixture)
        $fakePlugin = Join-Path $fixture 'Fake.psm1'
        @'
function Export-Document {
    param($Source, $Destination, $OnProgress)
    & $OnProgress 45 'Test export'
    [IO.File]::WriteAllText($Destination, 'test output')
    & $OnProgress 100 'Saved'
}
Export-ModuleMember -Function Export-Document
'@ | Set-Content -LiteralPath $fakePlugin
        $registry.Converters[0].Module = '../tests/artifacts/ui-smoke/Fake.psm1'
        $testInput = Join-Path $fixture 'UI sample.docx'
        [IO.File]::WriteAllText($testInput, 'test input')
        $script:paths = @([IO.Path]::GetFullPath($testInput))
        $row = New-Object Windows.Forms.ListViewItem('UI sample.docx')
        [void]$row.SubItems.Add('Ready')
        [void]$list.Items.Add($row)
        $convert.Enabled = $true
        $convert.PerformClick()
        $deadline = [DateTime]::UtcNow.AddSeconds(30)
        while ($script:busy -and [DateTime]::UtcNow -lt $deadline) {
            [Windows.Forms.Application]::DoEvents()
            [Threading.Thread]::Sleep(50)
        }
        if ($script:busy) { $script:worker.Kill(); $script:busy = $false; throw 'UI worker test timed out.' }
        if ($progress.Value -ne 100 -or $row.SubItems[1].Text -ne 'Saved') { throw 'UI did not report successful conversion.' }
        $form.Close()
        Write-Output 'UI smoke test passed: render, convert button, child process, timer, percentage and result row (test plugin).'
    } else { [void]$form.ShowDialog() }
} finally { $timer.Dispose(); $form.Dispose() }
