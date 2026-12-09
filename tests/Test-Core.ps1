$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot '../src/Core.psm1') -Force
$converter = (Import-PowerShellDataFile (Join-Path $PSScriptRoot '../src/Registry.psd1')).Converters[0]
$root = Join-Path $PSScriptRoot ('artifacts/core-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($root)
function Assert($condition, $message) { if (-not $condition) { throw $message } }
function Assert-Throws([scriptblock]$action, [string]$pattern) {
    $caught = $null
    try { $null = & $action } catch { $caught = $_.Exception.Message }
    Assert ($null -ne $caught -and $caught -like $pattern) "Expected failure matching '$pattern', received '$caught'"
}
$files = @(1..6 | ForEach-Object {
    $path = Join-Path $root "Report.$_.DOCX"
    [IO.File]::WriteAllText($path, 'test')
    $path
})
$plan = @(Get-ConversionPlan -Paths $files[0..4] -Converter $converter)
Assert ($plan.Count -eq 5) 'Five files should be accepted.'
Assert ($plan[0].Destination -eq (Join-Path $root 'Report.1.pdf')) 'Keep basename and source directory.'
Assert-Throws { Get-ConversionPlan -Paths @() -Converter $converter } '*between 1 and 5*'
Assert-Throws { Get-ConversionPlan -Paths $files -Converter $converter } '*between 1 and 5*'
Assert-Throws { Get-ConversionPlan -Paths @($files[0], $files[0]) -Converter $converter } '*selected twice*'
Assert-Throws { Get-ConversionPlan -Paths @((Join-Path $root 'missing.docx')) -Converter $converter } '*not found*'
$unsupported = Join-Path $root 'image.png'
[IO.File]::WriteAllText($unsupported, 'test')
Assert-Throws { Get-ConversionPlan -Paths @($unsupported) -Converter $converter } '*Unsupported*'
$collision = Join-Path $root 'Report.1.doc'
[IO.File]::WriteAllText($collision, 'test')
Assert-Throws { Get-ConversionPlan -Paths @($files[0], $collision) -Converter $converter } '*same PDF*'

# A fake plugin tests batch error isolation without requiring Word.
$fake = Join-Path $root 'Fake.psm1'
@'
function Export-Document {
    param($Source, $Destination, $OnProgress)
    & $OnProgress 40 'Working'
    if ($Source -like '*Report.2.*') { throw 'Intentional test failure' }
    [IO.File]::WriteAllText($Destination, 'fake PDF')
    & $OnProgress 100 'Saved'
}
Export-ModuleMember -Function Export-Document
'@ | Set-Content -LiteralPath $fake
$fakeConverter = @{ Module = 'Fake.psm1' }
$events = [Collections.Concurrent.ConcurrentQueue[object]]::new()
Invoke-ConversionBatch -Plan $plan -Converter $fakeConverter -Root $root -Events $events
$all = @($events.ToArray())
Assert (@($all | Where-Object Kind -eq 'Result').Count -eq 5) 'Every file should have a result after a failure.'
Assert (($all | Where-Object Kind -eq 'Done').Failures -eq 1) 'Exactly one failure expected.'
$last = 0
foreach ($event in @($all | Where-Object Kind -eq 'Progress')) {
    Assert ($event.Percent -ge $last -and $event.Percent -le 100) 'Progress should be monotonic and bounded.'
    $last = $event.Percent
}
Assert ($last -eq 100) 'Batch must finish at 100%.'

# Exercise the same serialized request / child-process boundary as the desktop UI.
$requestPath = Join-Path $root 'request.xml'
$eventsPath = Join-Path $root 'events.jsonl'
$pluginPath = '../tests/artifacts/' + [IO.Path]::GetFileName($root) + '/Fake.psm1'
@{ Plan = $plan; Converter = @{ Module = $pluginPath } } | Export-Clixml -LiteralPath $requestPath
$workerPath = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../src/Worker.ps1'))
$start = New-Object Diagnostics.ProcessStartInfo
$start.FileName = Join-Path $PSHOME 'powershell.exe'
$start.Arguments = '-NoProfile -STA -File "' + $workerPath + '" -RequestPath "' + $requestPath + '" -EventsPath "' + $eventsPath + '"'
$start.UseShellExecute = $false
$start.CreateNoWindow = $true
$process = [Diagnostics.Process]::Start($start)
try {
    if (-not $process.WaitForExit(30000)) { $process.Kill(); throw 'Worker test timed out.' }
    Assert ($process.ExitCode -eq 0) 'Worker process should exit normally.'
    $workerEvents = @(Get-Content -LiteralPath $eventsPath | ForEach-Object { ConvertFrom-Json $_ })
    Assert (@($workerEvents | Where-Object Kind -eq 'Result').Count -eq 5) 'Worker should process all five inputs.'
    Assert (($workerEvents | Where-Object Kind -eq 'Done').Failures -eq 1) 'Worker must report individual failures across the process boundary.'
} finally { $process.Dispose() }
Write-Output 'Core tests passed: limits, paths, extensions, duplicates, collisions, error isolation, progress.'
Write-Output 'Background worker test passed: serialized request, plugin loading, progress events, completion.'
