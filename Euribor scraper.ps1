[CmdletBinding()]
param(
    [int]      $LookbackDays  = 31,
    [datetime] $EarliestDate  = [datetime]'2000-01-01',
    [switch]   $ForceRefresh,
    [switch]   $RebuildWorkbook,
    [string]   $Output        = "C:\Scripts\euribor scraper\euribor_daily_history.xlsx",
    [string]   $SheetName     = "euribor_rates",
    [string]   $Tenors        = "1W,1M,3M,6M,12M"
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

# ------------------------------------------------------------------
# Configuration
# ------------------------------------------------------------------
$BaseUrl     = "https://www.euribor-rates.eu"
$ChartApiUrl = "$BaseUrl/umbraco/api/euriborpageapi/highchartsdata"
$UserAgent   = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"

$TenorConfig = @{
    "1W"  = @{ Url = "$BaseUrl/en/current-euribor-rates/5/euribor-rate-1-week/" }
    "1M"  = @{ Url = "$BaseUrl/en/current-euribor-rates/1/euribor-rate-1-month/" }
    "3M"  = @{ Url = "$BaseUrl/en/current-euribor-rates/2/euribor-rate-3-months/" }
    "6M"  = @{ Url = "$BaseUrl/en/current-euribor-rates/3/euribor-rate-6-months/" }
    "12M" = @{ Url = "$BaseUrl/en/current-euribor-rates/4/euribor-rate-12-months/" }
}

# ------------------------------------------------------------------
# 1. Ensure ImportExcel is available
# ------------------------------------------------------------------
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Write-Host 'Installing ImportExcel module...' -ForegroundColor Yellow
    Install-Module -Name ImportExcel -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
}
Import-Module ImportExcel -ErrorAction Stop

# ------------------------------------------------------------------
# Helper Functions
# ------------------------------------------------------------------
function Get-UnixMs ([datetime]$Date) {
    $utc = [System.DateTime]::SpecifyKind($Date, [System.DateTimeKind]::Utc)
    return [datetimeoffset]::new($utc).ToUnixTimeMilliseconds()
}

function ConvertFrom-UnixMs ([long]$Ms) {
    return [datetimeoffset]::FromUnixTimeMilliseconds($Ms).UtcDateTime.Date
}

function Get-FetchWindows ([datetime]$Start, [datetime]$End) {
    if ($Start -gt $End) { return @() }
    $windows = @()
    $y = $Start.Year
    while ($y -le $End.Year) {
        $ws = if ($Start -gt [datetime]"$y-01-01") { $Start } else { [datetime]"$y-01-01" }
        $we = if ($End   -lt [datetime]"$y-12-31") { $End   } else { [datetime]"$y-12-31" }
        $windows += [pscustomobject]@{ Start = $ws; End = $we }
        $y++
    }
    return $windows
}

# ------------------------------------------------------------------
# Main Execution
# ------------------------------------------------------------------
$targetDir = Split-Path -Parent $Output
if ($targetDir -and -not (Test-Path -LiteralPath $targetDir)) {
    Write-Host "Creating directory: $targetDir" -ForegroundColor Cyan
    New-Item -ItemType Directory -Path $targetDir -Force | Out-Null
}

if ($RebuildWorkbook -and (Test-Path $Output)) {
    Write-Host "Removing existing workbook for rebuild..." -ForegroundColor Cyan
    Remove-Item -Path $Output -Force
}

$isNew        = -not (Test-Path $Output)
$existingDates = @{}

if ($isNew) {
    $StartDate = $EarliestDate
    $EndDate   = (Get-Date).Date
    Write-Host "New workbook. Window: $($StartDate.ToString('dd/MM/yyyy')) to $($EndDate.ToString('dd/MM/yyyy'))" -ForegroundColor Cyan
} else {
    $EndDate   = (Get-Date).Date
    $StartDate = $EndDate.AddDays(-[math]::Max($LookbackDays - 1, 0))
    if ($StartDate -lt $EarliestDate) { $StartDate = $EarliestDate }
    Write-Host "Incremental mode. Window: $($StartDate.ToString('dd/MM/yyyy')) to $($EndDate.ToString('dd/MM/yyyy'))" -ForegroundColor Cyan

    if (-not $ForceRefresh) {
        Write-Host "Loading existing dates for deduplication..." -ForegroundColor Gray
        $existing = Import-Excel -Path $Output -WorksheetName $SheetName -ErrorAction SilentlyContinue
        if ($existing) {
            foreach ($row in $existing) {
                $d = if ($row.date -is [datetime]) { $row.date.ToString('dd/MM/yyyy') } else { $row.date }
                $existingDates[$d] = $true
            }
        }
    }
}

$tenorList = $Tenors -split ',' | ForEach-Object { $_.Trim().ToUpper() } | Where-Object { $TenorConfig.ContainsKey($_) }
if (-not $tenorList) { throw "No valid tenors specified." }

# dateData[date][tenor] = rate  (pivot accumulator)
$dateData = @{}

foreach ($tenor in $tenorList) {
    $pageUrl = $TenorConfig[$tenor].Url
    Write-Host "Fetching $tenor ..." -ForegroundColor Cyan

    $session  = New-Object Microsoft.PowerShell.Commands.WebRequestSession
    $pageResp = Invoke-WebRequest -Uri $pageUrl -WebSession $session -Headers @{ "User-Agent" = $UserAgent }

    $seriesId = $null
    if ($pageResp.Content -match 'data-bind="Highstock"[^>]*data-series=''([^'']+)''') {
        $meta = $matches[1] | ConvertFrom-Json
        if ($meta -and $meta[0].Id) { $seriesId = $meta[0].Id }
    }
    if (-not $seriesId) { Write-Warning "Could not find series ID for $tenor. Skipping."; continue }

    $seenDates = @{}
    foreach ($win in (Get-FetchWindows -Start $StartDate -End $EndDate)) {
        $queryUrl = "{0}?series[0]={1}&minticks={2}&maxticks={3}" -f $ChartApiUrl, $seriesId, (Get-UnixMs $win.Start), (Get-UnixMs $win.End)
        try {
            $apiResp = Invoke-RestMethod -Uri $queryUrl -WebSession $session -Headers @{
                "Referer"        = $pageUrl
                "User-Agent"     = $UserAgent
                "Accept"         = "*/*"
                "Sec-Fetch-Site" = "same-origin"
                "Sec-Fetch-Mode" = "cors"
                "Sec-Fetch-Dest" = "empty"
            }
            if ($apiResp -and $apiResp[0].Data) {
                foreach ($point in $apiResp[0].Data) {
                    if ($point.Length -lt 2) { continue }
                    $d = (ConvertFrom-UnixMs -Ms $point[0]).ToString('dd/MM/yyyy')
                    if (-not $seenDates.ContainsKey($d)) {
                        $seenDates[$d] = $true
                        if (-not $dateData.ContainsKey($d)) { $dateData[$d] = @{} }
                        $dateData[$d][$tenor] = [math]::Round([double]$point[1], 3)
                    }
                }
            }
        } catch {
            Write-Warning "Failed $tenor / $($win.Start.Year): $_"
        }
    }
    Write-Host " -> $($seenDates.Count) dates fetched for $tenor." -ForegroundColor Gray
}

# ------------------------------------------------------------------
# Pivot: build wide-format rows  (date | 1W | 1M | 3M | 6M | 12M)
# ------------------------------------------------------------------
$allNewRows = @()
foreach ($d in ($dateData.Keys | Sort-Object { [datetime]::ParseExact($_, 'dd/MM/yyyy', $null) })) {
    if (-not $ForceRefresh -and $existingDates.ContainsKey($d)) { continue }
    $row = [ordered]@{ date = $d }
    foreach ($t in $tenorList) {
        $row[$t] = if ($dateData[$d].ContainsKey($t)) { $dateData[$d][$t] } else { $null }
    }
    $allNewRows += $row
    $existingDates[$d] = $true
}

# ------------------------------------------------------------------
# Export to Excel
# ------------------------------------------------------------------
if ($allNewRows.Count -gt 0) {
    Write-Host "Saving $($allNewRows.Count) new rows to Excel..." -ForegroundColor Green

    if ($isNew) {
        # Write header row first to enforce column order
        $header = [ordered]@{ date = 'date' }
        foreach ($t in $tenorList) { $header[$t] = $t }
        [pscustomobject]$header | Export-Excel -Path $Output -WorksheetName $SheetName
        $allNewRows | ForEach-Object { [pscustomobject]$_ } | Export-Excel -Path $Output -WorksheetName $SheetName -Append -NoHeader
    } else {
        $allNewRows | ForEach-Object { [pscustomobject]$_ } | Export-Excel -Path $Output -WorksheetName $SheetName -Append
    }

    $package = Open-ExcelPackage -Path $Output
    $worksheet = $package.Workbook.Worksheets[$SheetName]
    if ($worksheet -and $worksheet.Dimension) {
        for ($col = 2; $col -le $worksheet.Dimension.End.Column; $col++) {
            $worksheet.Column($col).Style.Numberformat.Format = '0.000'
        }
    }
    Close-ExcelPackage $package

    Write-Host "Done! Saved to: $Output" -ForegroundColor Green
} else {
    Write-Host "Already up to date. No new rows appended." -ForegroundColor Green
}
