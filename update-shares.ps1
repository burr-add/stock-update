function Get-SharesOutstanding([string]$Ticker) {
    $Headers = @{'User-Agent' = $env:SEC_USER_AGENT}
    $tickers = Invoke-RestMethod 'https://www.sec.gov/files/company_tickers.json' -Headers $Headers
    $entry = $tickers.PSObject.Properties.Value | Where-Object { $_.ticker -eq $Ticker } |
        Select-Object -First 1
    if (-not $entry) { return $null }
    $cik = '{0:D10}' -f [int]$entry.cik_str
    $facts = Invoke-RestMethod "https://data.sec.gov/api/xbrl/companyfacts/CIK$cik.json" -Headers $Headers
    $latest = $facts.facts.dei.EntityCommonStockSharesOutstanding.units.shares | Sort-Object end -Descending | Select-Object -First 1
    if ($latest) {
        [double]$latest.val 
    }
    Else { $null }
}


# Fill the Shares column in symbols.csv. Run from the repo folder.
# A ticker with no SEC answer keeps whatever Shares value it already has.
function Update-SharesCsv {
    $csvPath = 'symbols.csv'
    $rows = @(Import-Csv -Path $csvPath)
    $missing = @()
    foreach ($row in $rows) {
        $shares = Get-SharesOutstanding $row.Symbol
        if ($null -ne $shares) {
            $row.Shares = [string][math]::Round($shares)
        } else {
            $missing += $row.Symbol
        }
    }
    # Write to a temp file first so a failed write cannot damage symbols.csv.
    $tmpPath = "$csvPath.tmp"
    $rows | Export-Csv -Path $tmpPath -NoTypeInformation
    Move-Item -Path $tmpPath -Destination $csvPath -Force
    $missingText = if ($missing) { $missing -join ',' } else { 'none' }
    "$(Get-Date -Format 's') SHARES updated=$($rows.Count - $missing.Count) missing=$missingText" | Add-Content -Path 'run-log.txt'
    $rows | Select-Object Symbol, Shares
}
