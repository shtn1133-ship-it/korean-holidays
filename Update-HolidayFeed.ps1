# Creates korean_holidays.txt from the official KASI public holiday API.
# Works with Windows PowerShell 5.1 and PowerShell 7. Keep this file ASCII-only.
# The API key is read from the KASI_API_KEY environment variable and is never printed.
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$OutputPath,
    [ValidateRange(2026, 2100)][int]$StartYear = 2026,
    # 0 means three years after the current year in Korea.
    [ValidateRange(0, 2100)][int]$EndYear = 0,
    # Tests only: returns the response text for (year, month) instead of calling the API.
    [scriptblock]$FetchMonth
)

Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'

$seollal = -join [char[]](0xC124, 0xB0A0)
$chuseok = -join [char[]](0xCD94, 0xC11D)
$buddha = -join [char[]](0xBD80, 0xCC98, 0xB2D8, 0xC624, 0xC2E0, 0xB0A0)
$substitute = -join [char[]](0xB300, 0xCCB4)
$fixedDates = '01-01', '03-01', '05-05', '06-06', '08-15', '10-03', '10-09', '12-25'
$baseUrl = 'https://apis.data.go.kr/B090041/openapi/service/SpcdeInfoService/getRestDeInfo'

$stage = 'starting'
$client = $null
$encodedKey = $null
$tempPath = $null

function Get-NamedDateCount([hashtable]$Dates, [string]$Year, [string]$Name) {
    $count = 0
    foreach ($date in $Dates.Keys) {
        if (-not $date.StartsWith("$Year-")) { continue }
        foreach ($item in $Dates[$date]) {
            if ($item.Contains($Name) -and -not $item.Contains($substitute)) { $count++; break }
        }
    }
    return $count
}

# KASI can publish part of a year first, so one known holiday is not enough.
function Test-YearComplete([hashtable]$Dates, [int]$Year) {
    foreach ($day in $fixedDates) {
        if (-not $Dates.ContainsKey("$Year-$day")) { return $false }
    }
    return (Get-NamedDateCount $Dates $Year $seollal) -ge 3 -and
        (Get-NamedDateCount $Dates $Year $chuseok) -ge 3 -and
        (Get-NamedDateCount $Dates $Year $buddha) -ge 1
}

function Get-ApiMonth([int]$Year, [int]$Month) {
    $url = $baseUrl + '?ServiceKey=' + $encodedKey + '&solYear=' + $Year +
        '&solMonth=' + $Month.ToString('00') + '&numOfRows=100'
    for ($attempt = 1; $attempt -le 3; $attempt++) {
        $response = $null
        try {
            $response = $client.GetAsync($url).GetAwaiter().GetResult()
            if ([int]$response.StatusCode -eq 200) {
                return $response.Content.ReadAsStringAsync().GetAwaiter().GetResult()
            }
        } catch {
            # The error can contain the request address and key, so it is not shown.
        } finally {
            if ($response) { $response.Dispose() }
        }
        if ($attempt -lt 3) { Start-Sleep -Seconds (5 * $attempt) }
    }
    throw 'request failed'
}

try {
    $koreaNow = [DateTime]::UtcNow.AddHours(9)
    if ($EndYear -eq 0) { $EndYear = [Math]::Min($koreaNow.Year + 3, 2100) }
    if ($EndYear -lt $StartYear) { throw 'invalid years' }
    $OutputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)

    $stage = 'reading the previous file'
    $previousYears = @()
    if (Test-Path -LiteralPath $OutputPath) {
        $yearLines = @([IO.File]::ReadAllLines($OutputPath) | Where-Object { $_ -match '^years,[\d,]+$' })
        if ($yearLines.Count -ne 1) { throw 'invalid previous file' }
        $previousYears = @($yearLines[0].Substring(6).Split(',') | ForEach-Object { [int]$_ })
    }

    if (-not $FetchMonth) {
        $stage = 'reading the API key'
        $key = "$env:KASI_API_KEY".Trim()
        if (-not $key) { throw 'missing key' }
        # data.go.kr offers an encoded and a decoded key. Both are accepted.
        if ($key.Contains('%')) { $key = [Uri]::UnescapeDataString($key) }
        $encodedKey = [Uri]::EscapeDataString($key)
        $key = $null
        Add-Type -AssemblyName System.Net.Http
        $client = New-Object System.Net.Http.HttpClient
        $client.Timeout = [TimeSpan]::FromSeconds(25)
    }

    $byDate = @{}
    for ($year = $StartYear; $year -le $EndYear; $year++) {
        for ($month = 1; $month -le 12; $month++) {
            $stage = 'downloading {0}-{1:00}' -f $year, $month
            if ($FetchMonth) { $body = & $FetchMonth $year $month } else { $body = Get-ApiMonth $year $month }

            $stage = 'checking {0}-{1:00}' -f $year, $month
            $xml = New-Object System.Xml.XmlDocument
            $xml.XmlResolver = $null
            $xml.LoadXml($body)
            $code = $xml.SelectSingleNode("//*[local-name()='resultCode']")
            if (-not $code -or $code.InnerText.Trim() -ne '00') { throw 'API error' }
            $items = $xml.SelectNodes("//*[local-name()='item']")
            $total = $xml.SelectSingleNode("//*[local-name()='totalCount']")
            if (-not $total -or [int]$total.InnerText -ne $items.Count) { throw 'incomplete response' }

            foreach ($item in $items) {
                $isHoliday = $item.SelectSingleNode("./*[local-name()='isHoliday']")
                if (-not $isHoliday) { throw 'invalid item' }
                if ($isHoliday.InnerText.Trim() -ne 'Y') { continue }
                $dateNode = $item.SelectSingleNode("./*[local-name()='locdate']")
                $nameNode = $item.SelectSingleNode("./*[local-name()='dateName']")
                if (-not $dateNode -or -not $nameNode) { throw 'invalid item' }
                $date = [DateTime]::ParseExact(
                    $dateNode.InnerText.Trim(), 'yyyyMMdd', [Globalization.CultureInfo]::InvariantCulture)
                $name = [regex]::Replace($nameNode.InnerText, '[\s\p{Cc}]+', ' ').Trim()
                if ($date.Year -ne $year -or $date.Month -ne $month -or -not $name) { throw 'invalid item' }
                $iso = $date.ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
                if (-not $byDate.ContainsKey($iso)) { $byDate[$iso] = @() }
                if ($byDate[$iso] -notcontains $name) { $byDate[$iso] += $name }
            }
        }
    }

    $stage = 'checking for complete years'
    $years = @($StartYear..$EndYear | Where-Object { Test-YearComplete $byDate $_ })
    if ($years.Count -eq 0) { throw 'no complete year' }
    if ($koreaNow.Year -ge $StartYear -and $koreaNow.Year -le $EndYear -and $years -notcontains $koreaNow.Year) {
        throw 'current year incomplete'
    }
    foreach ($year in $previousYears) {
        if ($years -notcontains $year) { throw 'published year missing' }
    }

    $stage = 'writing the file'
    $dates = @($byDate.Keys | Where-Object { $years -contains [int]$_.Substring(0, 4) } | Sort-Object)
    $stamp = [DateTime]::UtcNow.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", [Globalization.CultureInfo]::InvariantCulture)
    $lines = @('format,1', "generatedAtUtc,$stamp", "years,$($years -join ',')")
    $lines += @($dates | ForEach-Object { "holiday,$_,$($byDate[$_] -join ' / ')" })
    $lines += "end,$($dates.Count)"
    $tempPath = "$OutputPath.$([Guid]::NewGuid().ToString('N')).tmp"
    [IO.File]::WriteAllText($tempPath, ($lines -join "`n") + "`n", (New-Object Text.UTF8Encoding($false)))
    if (Test-Path -LiteralPath $OutputPath) {
        [IO.File]::Replace($tempPath, $OutputPath, [NullString]::Value)
    } else {
        [IO.File]::Move($tempPath, $OutputPath)
    }
    $tempPath = $null
    Write-Output "Holiday file updated: years=$($years -join ','), dates=$($dates.Count)"
} catch {
    # Only fixed text is printed: the original error could contain the key.
    Write-Output "Holiday update failed while $stage. The previous file was kept."
    exit 1
} finally {
    if ($client) { $client.Dispose() }
    if ($tempPath -and (Test-Path -LiteralPath $tempPath)) { Remove-Item -LiteralPath $tempPath -Force }
    $encodedKey = $null
}
