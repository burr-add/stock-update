Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# --- Run log: one line per run in run-log.txt, so scheduled runs leave a record ---
$logPath = Join-Path $PSScriptRoot 'run-log.txt'
function Write-RunLog([string]$message) {
    "$(Get-Date -Format 's') $message" | Add-Content -Path $logPath
}

$ApiKey = $env:TWELVEDATA_API_KEY
if (-not $ApiKey) {
    Write-RunLog 'ERROR: TWELVEDATA_API_KEY is not set'
    throw 'Environment variable TWELVEDATA_API_KEY is not set'
}

# Error text can echo request URLs, so remove the key before it is shown or logged.
function Hide-ApiKey([string]$text) {
    if ($ApiKey) {$text = $text.Replace($ApiKey, '***')}
    $text
}

# Symbols and company names live in symbols.csv (Symbol,Name,Shares columns)
# Shares is optional; leave it blank to show n/a for Equity Value
$symbols = [ordered]@{}
$shares = @{}
Import-Csv -Path (Join-Path $PSScriptRoot 'symbols.csv') | ForEach-Object {
    $symbols[$_.Symbol] = $_.Name
    $shares[$_.Symbol] = $_.Shares
}

$culture = [System.Globalization.CultureInfo]::GetCultureInfo('en-US')

# --- Equity value = close x shares from symbols.csv (null when shares is blank) ---
function Get-EquityValue([string]$sym, [double]$price) {
    $n = 0.0
    $raw = ([string]$shares[$sym]) -replace ',', ''
    if ([double]::TryParse($raw, [System.Globalization.NumberStyles]::Float, $culture, [ref]$n)) {
        $price * $n
    } else {
        $null
    }
}

# Large values as $1.23B / $456.78M so the column stays narrow
function Format-Compact($v) {
    if ($null -eq $v) { 'n/a' }
    elseif ($v -ge 1e12) { '$' + ($v / 1e12).ToString('0.00', $culture) + 'T' }
    elseif ($v -ge 1e9) { '$' + ($v / 1e9).ToString('0.00', $culture) + 'B' }
    elseif ($v -ge 1e6) { '$' + ($v / 1e6).ToString('0.00', $culture) + 'M' }
    else { Format-Money $v }
}

# --- API call, one batched call for all symbols ---
$symbolList = $symbols.Keys -join ','
$uri = "https://api.twelvedata.com/quote?symbol=$symbolList&apikey=$ApiKey"

try {
    $resp = Invoke-RestMethod -Uri $uri -Method Get
} catch {
    $msg = Hide-ApiKey "API call failed: $($_.Exception.Message)"
    Write-RunLog "ERROR: $msg"
    throw $msg
}

if ($resp.status -eq 'error') {
    $msg = Hide-ApiKey "TwelveData error: $($resp.message)"
    Write-RunLog "ERROR: $msg"
    throw $msg
}

$rows = foreach ($sym in $symbols.Keys) {
    $q = $resp.$sym
    if(-not $q -or $q.status -eq 'error') {
        [PSCustomObject]@{
            Symbol = $sym; Name = $symbols[$sym]; PrevClose = $null; Close = $null
            Change = $null; PctChange = $null; EquityValue = $null; AsOf = "Error: $($q.message)"; MarketOpen = $false 
        }
        continue 
    }
    $open = [double]$q.open
    $close = [double]$q.close
    $prevClose = [double]$q.previous_close
    [PSCustomObject]@{
        Symbol = $sym
        Name = $symbols[$sym]
        PrevClose = $prevClose
        Close = $close
        Change = $close - $prevClose
        PctChange = if ($prevClose -ne 0) {(($close - $prevClose) / $prevClose) * 100} else {$null}
        EquityValue = Get-EquityValue $sym $close
        AsOf = [string]$q.datetime
        MarketOpen = [bool]$q.is_market_open
    }
}

# --- Save closed-session prices to price_history.csv (a rerun replaces that day's row) ---
# Intraday quotes are skipped: their "close" is only the price so far.
$historyPath = Join-Path $PSScriptRoot 'price_history.csv'
if (-not (Test-Path $historyPath)) {
    Write-RunLog 'ERROR: price_history.csv not found'
    throw 'price_history.csv not found. Run backfill-history.ps1 first.'
}
$pulledAt = Get-Date -Format 's'
$history = @{}
Import-Csv -Path $historyPath | ForEach-Object { $history["$($_.Date)|$($_.Symbol)"] = $_ }
$closed = @($rows | Where-Object { $null -ne $_.Close -and -not $_.MarketOpen })
$intradayCount = @($rows | Where-Object { $null -ne $_.Close -and $_.MarketOpen }).Count
foreach ($r in $closed) {
    $date = ([string]$r.AsOf -split ' ')[0]
    $history["$date|$($r.Symbol)"] = [PSCustomObject]@{
        Date = $date; Symbol = $r.Symbol; Close = $r.Close; PrevClose = $r.PrevClose
        Change = $r.Change; PctChange = $r.PctChange; PulledAt = $pulledAt
    }
}
if ($closed.Count -gt 0) {
    # Write to a temp file first so a failed write cannot damage the existing history.
    # The previous version is kept as price_history.csv.bak.
    $tmpPath = "$historyPath.tmp"
    $history.Values | Sort-Object Date, Symbol | Export-Csv -Path $tmpPath -NoTypeInformation
    Copy-Item -Path $historyPath -Destination "$historyPath.bak" -Force
    Move-Item -Path $tmpPath -Destination $historyPath -Force
}

# --- Formatting helpers ---
function Format-Money($v) {
    if($null -eq $v) { 'na'} else {$v.ToString('C2', $culture)}
}

function Format-Pct($v) {
    if ($null -eq $v) {'n/a'} else {$v.ToString('+0.00;-0.00;0.00', $culture) + '%'}
}


# --- Session date from the EMR row, shown in the footer ---
$emrRow = $rows | Where-Object {$_.Symbol -eq 'EMR'} | Select-Object -First 1
$asOf = if ($emrRow) {$emrRow.AsOf} else {'n/a'}

# --- Title date comes from the session date, not today's calendar date ---
$titleDate = Get-Date -Format 'MMM d, yyyy'
if ($emrRow -and $emrRow.AsOf -match '^\d{4}-\d{2}-\d{2}') {
    $titleDate = ([datetime]$matches[0]).ToString('MMM d, yyyy', $culture)
}

# --- Log a summary of this run ---
$failed = @($rows | Where-Object {$null -eq $_.Close} | ForEach-Object {$_.Symbol})
$failedText = if ($failed) {$failed -join ','} else {'none'}
Write-RunLog "OK session=$asOf saved=$($closed.Count) intraday_skipped=$intradayCount failed=$failedText"

# --- Window ---
$form = New-Object System.Windows.Forms.Form
$form.Text = "EMR & Peers - Close $titleDate"
$form.Size = New-Object System.Drawing.Size(900, 330)
$form.StartPosition = 'CenterScreen'
$form.Font = New-Object System.Drawing.Font('Segoe UI', 10)

$grid = New-Object System.Windows.Forms.DataGridView
$grid.Dock = 'Fill'
$grid.ReadOnly = $true
$grid.AllowUserToAddRows = $false
$grid.AllowUserToResizeRows = $false
$grid.RowHeadersVisible = $false
$grid.MultiSelect = $false
$grid.SelectionMode = 'FullRowSelect'
$grid.BackgroundColor = [System.Drawing.Color]::White
$grid.BorderStyle = 'None'
$grid.CellBorderStyle = 'SingleHorizontal'
$grid.GridColor = [System.Drawing.Color]::FromArgb(217, 217, 217)
$grid.AutoSizeColumnsMode = 'Fill'
$grid.RowTemplate.Height = 30
$grid.EnableHeadersVisualStyles = $false

# --- Header styling ---
$grid.ColumnHeadersBorderStyle = 'None'
$grid.ColumnHeadersHeight = 34
$grid.ColumnHeadersDefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(31, 56, 100)
$grid.ColumnHeadersDefaultCellStyle.ForeColor = [System.Drawing.Color]::White
$grid.ColumnHeadersDefaultCellStyle.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$grid.ColumnHeadersDefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleCenter

# --- Body styling ---
$grid.AlternatingRowsDefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(242, 242, 242)
$grid.DefaultCellStyle.Padding = New-Object System.Windows.Forms.Padding(8, 0, 8, 0)
$grid.DefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(33, 33, 33)

# --- Colulmns added manually, no data binding needed
[void]$grid.Columns.Add('Symbol', 'Symbol')
[void]$grid.Columns.Add('Company', 'Company')
[void]$grid.Columns.Add('Prev Close', 'Prev Close')
[void]$grid.Columns.Add('Close', 'Close')
[void]$grid.Columns.Add('$ Change', '$ Change')
[void]$grid.Columns.Add('% Change', '% Change')
[void]$grid.Columns.Add('Equity Value', 'Equity Value')
[void]$grid.Columns.Add('As Of', 'As Of')

$right = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleRight
$center = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleCenter
$left = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleLeft

$grid.Columns[2].DefaultCellStyle.Alignment = $right
$grid.Columns[3].DefaultCellStyle.Alignment = $right
$grid.Columns[4].DefaultCellStyle.Alignment = $right
$grid.Columns[5].DefaultCellStyle.Alignment = $right
$grid.Columns[6].DefaultCellStyle.Alignment = $right
$grid.Columns[7].DefaultCellStyle.Alignment = $center
$grid.Columns[0].DefaultCellStyle.Alignment = $left
$grid.Columns[1].DefaultCellStyle.Alignment = $left

# --- Add rows then color gains / losses and highlight EMR
$green = [System.Drawing.Color]::FromArgb(0, 128, 0)
$red = [System.Drawing.Color]::FromArgb(192, 0, 0)

foreach ($r in $rows) {
    $idx = $grid.Rows.Add(
        $r.Symbol,
        $r.Name,
        (Format-Money $r.PrevClose),
        (Format-Money $r.Close),
        (Format-Money $r.Change),
        (Format-Pct $r.PctChange),
        (Format-Compact $r.EquityValue),
        $r.AsOf
    )
    $row = $grid.Rows[$idx]

    if($null -ne $r.Change) {
        $row.Cells[4].Style.ForeColor = if ($r.Change -ge 0) {$green} else {$red}
        $row.Cells[5].Style.ForeColor = if ($r.PctChange -ge 0) {$green} else {$red}
    }

    if ($r.Symbol -eq 'EMR') {
        $row.DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(255, 242, 205)
        $row.DefaultCellStyle.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
    }
}


# --- Bottom bar: footer text on the left ---
$bottomBar = New-Object System.Windows.Forms.Panel
$bottomBar.Dock = 'Bottom'
$bottomBar.Height = 44

$footer = New-Object System.Windows.Forms.Label
$footer.Dock = 'Fill'
$footer.TextAlign = 'MiddleLeft'
$footer.Padding = New-Object System.Windows.Forms.Padding(10, 0, 0, 0)
$footer.ForeColor = [System.Drawing.Color]::FromArgb(89, 89, 89)
$footer.Font = New-Object System.Drawing.Font('Segoe UI', 9)
$footer.Text = "Session date: $asOf Pulled: $(Get-Date -Format 'h:mm tt')"
if ($intradayCount -gt 0) {$footer.Text += '  |  Market open: prices not saved to history'}

$bottomBar.Controls.Add($footer)

$form.Controls.Add($grid)
$form.Controls.Add($bottomBar)
[void]$form.ShowDialog()

