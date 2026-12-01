# One-time setup: writes the last 30 trading days of price history to price_history.csv.
# Refuses to run if price_history.csv already exists, so it never overwrites data.

$ApiKey = $env:TWELVEDATA_API_KEY
if (-not $ApiKey) {throw 'Environment variable TWELVEDATA_API_KEY is not set'}

$historyPath = Join-Path $PSScriptRoot 'price_history.csv'
if (Test-Path $historyPath) {throw "$historyPath already exists. Delete it first if you want to rebuild it."}

$symbols = Import-Csv -Path (Join-Path $PSScriptRoot 'symbols.csv')
$pulledAt = Get-Date -Format 's'
$out = @()

foreach ($s in $symbols) {
    $sym = $s.Symbol
    try {
        $ts = Invoke-RestMethod -Uri "https://api.twelvedata.com/time_series?symbol=$sym&interval=1day&outputsize=31&apikey=$ApiKey" -Method Get
    } catch {
        throw "History request for $sym failed: $($_.Exception.Message)"
    }
    if ($ts.status -eq 'error') {throw "TwelveData error for ${sym}: $($ts.message)"}

    # Newest first. 31 values give 30 rows, each with a previous close.
    $vals = @($ts.values)
    $count = [Math]::Min($vals.Count - 1, 30)
    for ($i = 0; $i -lt $count; $i++) {
        $close = [double]$vals[$i].close
        $prev = [double]$vals[$i + 1].close
        $out += [PSCustomObject]@{
            Date      = ([string]$vals[$i].datetime -split ' ')[0]
            Symbol    = $sym
            Close     = $close
            PrevClose = $prev
            Change    = $close - $prev
            PctChange = if ($prev -ne 0) {(($close - $prev) / $prev) * 100} else {$null}
            PulledAt  = $pulledAt
        }
    }
}

$out | Sort-Object Date, Symbol | Export-Csv -Path $historyPath -NoTypeInformation
"Wrote $($out.Count) rows to $historyPath"
