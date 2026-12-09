param([Parameter(Mandatory)][string]$RequestPath, [Parameter(Mandatory)][string]$EventsPath)
$ErrorActionPreference = 'Stop'
# Isolate Office COM so a stalled call cannot freeze the UI process.
$sink = [pscustomobject]@{ Path = $EventsPath }
$sink | Add-Member -MemberType ScriptMethod -Name Enqueue -Value {
    param($event)
    $line = ConvertTo-Json -InputObject $event -Compress -Depth 5
    [IO.File]::AppendAllText($this.Path, $line + "`n", [Text.UTF8Encoding]::new($false))
}
try {
    $request = Import-Clixml -LiteralPath $RequestPath
    Import-Module (Join-Path $PSScriptRoot 'Core.psm1') -Force
    Invoke-ConversionBatch -Plan $request.Plan -Converter $request.Converter -Root $PSScriptRoot -Events $sink
} catch {
    $sink.Enqueue(@{ Kind = 'Fatal'; Message = $_.Exception.Message })
    exit 1
}
