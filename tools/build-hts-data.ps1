# Downloads the current US Harmonized Tariff Schedule from USITC (hts.usitc.gov)
# and writes vendor/hts-data.js, which the app uses to classify HS codes.
#
# Run from anywhere:  powershell -ExecutionPolicy Bypass -File tools\build-hts-data.ps1
# Re-run whenever USITC publishes a new HTS revision.

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$root = Split-Path -Parent $PSScriptRoot
$outFile = Join-Path $root 'vendor\hts-data.js'

function ConvertTo-JsString([string]$s) {
    if ($null -eq $s) { return '""' }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('"')
    foreach ($ch in $s.ToCharArray()) {
        switch ($ch) {
            '"'  { [void]$sb.Append('\"') }
            '\'  { [void]$sb.Append('\\') }
            "`n" { [void]$sb.Append(' ') }
            "`r" { }
            "`t" { [void]$sb.Append(' ') }
            default {
                if ([int]$ch -lt 32) { } else { [void]$sb.Append($ch) }
            }
        }
    }
    [void]$sb.Append('"')
    $sb.ToString()
}

$rows = New-Object System.Collections.Generic.List[string]
$count10 = 0
foreach ($ch in 1..97) {
    if ($ch -eq 77) { continue }   # chapter 77 is reserved
    $cc = '{0:D2}' -f $ch
    $url = "https://hts.usitc.gov/reststop/exportList?from=${cc}01&to=${cc}99&format=JSON&styles=false"
    $attempt = 0
    while ($true) {
        try {
            $resp = Invoke-WebRequest -UseBasicParsing $url -TimeoutSec 120
            break
        } catch {
            $attempt++
            if ($attempt -ge 3) { throw "Chapter ${cc}: $($_.Exception.Message)" }
            Start-Sleep -Seconds 3
        }
    }
    $text = [Text.Encoding]::UTF8.GetString($resp.Content)
    $items = $text | ConvertFrom-Json
    foreach ($it in $items) {
        $code = ($it.htsno -replace '[^0-9]', '')
        $indent = 0
        [void][int]::TryParse([string]$it.indent, [ref]$indent)
        $desc = [string]$it.description
        $desc = ($desc -replace '<[^>]+>', '' -replace '\s+', ' ').Trim()
        if (-not $code -and -not $desc) { continue }
        if ($code.Length -eq 10) { $count10++ }
        $rows.Add("[""$code"",$indent,$(ConvertTo-JsString $desc)]")
    }
    Write-Host "Chapter $cc : $($items.Count) rows"
}

$stamp = (Get-Date).ToString('yyyy-MM-dd')
$header = "/* US Harmonized Tariff Schedule, downloaded from hts.usitc.gov on $stamp by tools/build-hts-data.ps1. Rows: [code digits, indent, description]. */`n"
$body = "window.HTS_DATA = {downloaded: ""$stamp"", rows: [`n" + ($rows -join ",`n") + "`n]};`n"
[IO.File]::WriteAllText($outFile, $header + $body, (New-Object System.Text.UTF8Encoding($false)))
Write-Host "Wrote $outFile : $($rows.Count) rows, $count10 ten-digit statistical lines"
