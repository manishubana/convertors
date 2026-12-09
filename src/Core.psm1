Set-StrictMode -Version Latest

function Get-ConversionPlan {
    param([string[]]$Paths, [System.Collections.IDictionary]$Converter)
    if ($Paths.Count -lt 1 -or $Paths.Count -gt 5) { throw 'Please select between 1 and 5 files.' }
    $seenSources = @{}
    $seenOutputs = @{}
    foreach ($path in $Paths) {
        $source = [IO.Path]::GetFullPath($path)
        if (-not [IO.File]::Exists($source)) { throw "File not found: $source" }
        if ($Converter.Extensions -notcontains [IO.Path]::GetExtension($source).ToLowerInvariant()) {
            throw "Unsupported file type: $source"
        }
        if ($seenSources.ContainsKey($source)) { throw "File selected twice: $source" }
        $destination = [IO.Path]::ChangeExtension($source, $Converter.OutputExtension)
        if ($seenOutputs.ContainsKey($destination)) {
            throw "Two selected files would create the same PDF: $destination. Convert them separately."
        }
        $seenSources[$source] = $true
        $seenOutputs[$destination] = $true
        [pscustomobject]@{ Source = $source; Destination = $destination }
    }
}

function Invoke-ConversionBatch {
    param([object[]]$Plan, [System.Collections.IDictionary]$Converter, [string]$Root, $Events)
    $ErrorActionPreference = 'Stop'
    $module = $null
    $failures = 0
    try {
        $module = Import-Module (Join-Path $Root $Converter.Module) -Force -PassThru
        for ($index = 0; $index -lt $Plan.Count; $index++) {
            $item = $Plan[$index]
            try {
                $report = {
                    param($percent, $message)
                    $overall = [int][Math]::Floor((100 * $index + $percent) / $Plan.Count)
                    $Events.Enqueue(@{ Kind = 'Progress'; Index = $index; Percent = $overall; Message = $message })
                }
                & $module { param($s, $d, $p) Export-Document -Source $s -Destination $d -OnProgress $p } $item.Source $item.Destination $report
                $Events.Enqueue(@{ Kind = 'Result'; Index = $index; Message = 'Saved'; Success = $true })
            } catch {
                $failures++
                $Events.Enqueue(@{ Kind = 'Result'; Index = $index; Message = $_.Exception.Message; Success = $false })
            }
            $Events.Enqueue(@{ Kind = 'Progress'; Index = $index; Percent = [int](100 * ($index + 1) / $Plan.Count); Message = 'File processed' })
        }
    } catch {
        $failures = $Plan.Count
        $Events.Enqueue(@{ Kind = 'Fatal'; Message = $_.Exception.Message })
    } finally {
        if ($null -ne $module) { Remove-Module $module }
        $Events.Enqueue(@{ Kind = 'Done'; Failures = $failures })
    }
}
Export-ModuleMember -Function Get-ConversionPlan, Invoke-ConversionBatch
