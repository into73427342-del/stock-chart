# 주식 데이터 수집 스크립트 (전일까지의 일봉)
#
# 데이터 출처
#   1) 공공데이터포털 "금융위원회_주식시세정보" API (기본, 권장)
#      - 같은 폴더의 api-key.txt 파일에 일반 인증키를 한 줄로 넣어두면 사용합니다.
#   2) 네이버 증권 (비공식, 시제품용)
#      - api-key.txt가 없거나 -Source naver 로 실행하면 사용합니다.

param(
    [ValidateSet('auto', 'public', 'naver')]
    [string]$Source = 'auto',
    [int]$TopPerMarket = 100,   # 시장별 시가총액 상위 종목 수
    [int]$Days = 300            # 종목별 일봉 개수 (대략)
)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$headers = @{ 'User-Agent' = 'Mozilla/5.0' }
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$dataDir = Join-Path $root 'data'
$keyFile = Join-Path $root 'api-key.txt'
if (-not (Test-Path $dataDir)) { New-Item -ItemType Directory -Path $dataDir | Out-Null }

# 한국 시간 기준 오늘 (오늘 데이터는 제외하고 전일까지만 사용)
try { $kstNow = [System.TimeZoneInfo]::ConvertTimeBySystemTimeZoneId([DateTime]::UtcNow, 'Korea Standard Time') }
catch { $kstNow = [DateTime]::UtcNow.AddHours(9) }   # 리눅스 등 시간대 이름이 다른 환경 (한국은 서머타임 없음)
$todayStr = $kstNow.ToString('yyyyMMdd')
$today = [int]$todayStr

if ($Source -eq 'auto') { $Source = if (Test-Path $keyFile) { 'public' } else { 'naver' } }

# =====================================================================
# 1) 공공데이터포털 API
# =====================================================================
# 데이터 페이지: https://www.data.go.kr/data/15094808/openapi.do (V2 주소)
$apiUrl = 'https://apis.data.go.kr/1160100/GetStockSecuritiesInfoService_V2/getStockPriceInfo_V2'
$apiKey = $null

function Invoke-PublicApi([hashtable]$params) {
    $q = "serviceKey=$apiKey&resultType=json"
    foreach ($k in $params.Keys) { $q += "&$k=$([Uri]::EscapeDataString([string]$params[$k]))" }
    # 응답이 늦거나 서버 오류가 나면 짧게 기다렸다가 최대 3번 시도
    $res = $null
    for ($try = 1; $try -le 3; $try++) {
        try {
            $res = Invoke-WebRequest -Uri "$apiUrl`?$q" -UseBasicParsing -TimeoutSec 20
            break
        } catch {
            $code = if ($_.Exception.Response) { [int]$_.Exception.Response.StatusCode } else { 0 }
            if ($code -eq 400 -or $code -eq 401 -or $code -eq 403) {
                throw "API 키가 거부되었습니다 (HTTP $code). api-key.txt의 키가 맞는지, 활용신청이 승인됐는지 확인해 주세요. 발급 직후에는 반영까지 1~2시간 걸릴 수 있습니다."
            }
            if ($code -eq 429) { throw "오늘 API 호출 한도를 넘었습니다. 내일 다시 실행해 주세요." }
            if ($try -eq 3) { throw }
            Start-Sleep -Seconds (2 * $try)
        }
    }
    $text = [Text.Encoding]::UTF8.GetString($res.RawContentStream.ToArray())
    if ($text.TrimStart().StartsWith('<')) {
        $msg = ([regex]::Match($text, '<returnAuthMsg>([^<]+)')).Groups[1].Value
        if (-not $msg) { $msg = ([regex]::Match($text, '<resultMsg>([^<]+)')).Groups[1].Value }
        throw "API 오류: $msg (API 키 또는 활용신청 상태를 확인해 주세요)"
    }
    $json = $text | ConvertFrom-Json
    if ($json.response.header.resultCode -ne '00') { throw "API 오류: $($json.response.header.resultMsg)" }
    $body = $json.response.body
    $items = @()
    if ($body.items -and $body.items.item) { $items = @($body.items.item) }
    return [pscustomobject]@{ total = [int]$body.totalCount; items = $items }
}

function Get-PublicTopStocks([int]$count) {
    # 가장 최근 영업일(오늘 제외)의 전 종목 시세를 찾아 시가총액 순으로 정렬
    for ($back = 1; $back -le 14; $back++) {
        $d = $kstNow.AddDays(-$back).ToString('yyyyMMdd')
        $r = Invoke-PublicApi @{ basDt = $d; numOfRows = 5000; pageNo = 1 }
        if ($r.total -gt 0) {
            Write-Host "최근 영업일: $d (전체 $($r.total)종목)"
            $list = @()
            foreach ($m in 'KOSPI', 'KOSDAQ') {
                $list += $r.items | Where-Object { $_.mrktCtg -eq $m } |
                    Sort-Object { [double]$_.mrktTotAmt } -Descending |
                    Select-Object -First $count |
                    ForEach-Object { [pscustomobject]@{ code = $_.srtnCd; isin = $_.isinCd; name = $_.itmsNm; market = $m } }
            }
            return $list
        }
    }
    throw '최근 2주 안에 시세 데이터를 찾지 못했습니다.'
}

function Get-PublicDailyBars($stock, [int]$count) {
    $begin = $kstNow.AddDays(-[int]($count * 1.5)).ToString('yyyyMMdd')
    # endBasDt는 '보다 작은' 조건이라 오늘을 넣으면 전일까지만 받아옵니다.
    $r = Invoke-PublicApi @{ isinCd = $stock.isin; beginBasDt = $begin; endBasDt = $todayStr; numOfRows = 1000; pageNo = 1 }
    $bars = New-Object System.Collections.Generic.List[string]
    foreach ($it in ($r.items | Sort-Object { [int]$_.basDt })) {
        if ([int]$it.basDt -ge $today) { continue }
        if ([double]$it.mkp -eq 0 -or [double]$it.clpr -eq 0) { continue }   # 거래정지일 제외
        $bars.Add("[$($it.basDt),$($it.mkp),$($it.hipr),$($it.lopr),$($it.clpr),$($it.trqu)]")
    }
    return $bars
}

# =====================================================================
# 2) 네이버 증권 (비공식)
# =====================================================================
function Get-NaverTopStocks([int]$count) {
    $list = @()
    foreach ($market in 'KOSPI', 'KOSDAQ') {
        $got = @(); $page = 1
        while ($got.Count -lt $count) {
            $res = Invoke-RestMethod -Uri "https://m.stock.naver.com/api/stocks/marketValue/$market`?page=$page&pageSize=100" -Headers $headers
            if (-not $res.stocks -or $res.stocks.Count -eq 0) { break }
            $got += $res.stocks | Where-Object { $_.stockEndType -eq 'stock' } |
                ForEach-Object { [pscustomobject]@{ code = $_.itemCode; name = $_.stockName; market = $market } }
            $page++
        }
        $list += $got | Select-Object -First $count
    }
    return $list
}

function Get-NaverDailyBars($stock, [int]$count) {
    $res = Invoke-WebRequest -Uri "https://fchart.stock.naver.com/sise.nhn?symbol=$($stock.code)&timeframe=day&count=$count&requestType=0" -Headers $headers -UseBasicParsing
    $bars = New-Object System.Collections.Generic.List[string]
    foreach ($m in [regex]::Matches($res.Content, 'data="([^"]+)"')) {
        $p = $m.Groups[1].Value.Split('|')   # 날짜|시가|고가|저가|종가|거래량
        if ($p.Count -lt 6 -or [int]$p[0] -ge $today -or $p[4] -eq '0') { continue }
        $bars.Add("[$($p[0]),$($p[1]),$($p[2]),$($p[3]),$($p[4]),$($p[5])]")
    }
    return $bars
}

# =====================================================================
# 실행
# =====================================================================
if ($Source -eq 'public') {
    if (-not (Test-Path $keyFile)) { throw "api-key.txt 파일이 없습니다. 공공데이터포털 인증키를 이 파일에 넣어 주세요." }
    $raw = (Get-Content $keyFile -Raw).Trim()
    if (-not $raw) { throw "api-key.txt 파일이 비어 있습니다." }
    # 'Encoding' 키(%가 들어 있음)는 그대로, 'Decoding' 키는 인코딩해서 사용
    $apiKey = if ($raw.Contains('%')) { $raw } else { [Uri]::EscapeDataString($raw) }
    $sourceLabel = '공공데이터포털 (금융위원회 주식시세정보)'
    Write-Host "데이터 출처: $sourceLabel"
    Write-Host '종목 목록 가져오는 중...'
    $stocks = Get-PublicTopStocks $TopPerMarket
} else {
    $sourceLabel = '네이버 증권 (시제품용)'
    Write-Host "데이터 출처: $sourceLabel  ※ api-key.txt를 넣으면 공공데이터로 바뀝니다."
    Write-Host '종목 목록 가져오는 중...'
    $stocks = Get-NaverTopStocks $TopPerMarket
}
Write-Host "대상 종목: $($stocks.Count)개"

$entries = New-Object System.Collections.Generic.List[string]
$lastDate = 0; $i = 0; $fail = 0
foreach ($s in $stocks) {
    $i++
    Write-Progress -Activity '일봉 데이터 수집' -Status "$($s.name) ($i/$($stocks.Count))" -PercentComplete ($i * 100 / $stocks.Count)
    try {
        $bars = if ($Source -eq 'public') { Get-PublicDailyBars $s $Days } else { Get-NaverDailyBars $s $Days }
    } catch {
        $fail++
        Write-Warning "$($s.name) 실패: $($_.Exception.Message)"
        if ($fail -ge 5 -and $entries.Count -eq 0) { throw '연속으로 실패해 중단합니다. 위 오류 메시지를 확인해 주세요.' }
        continue
    }
    if ($bars.Count -lt 30) { continue }
    $last = [int]($bars[$bars.Count - 1].TrimStart('[').Split(',')[0])
    if ($last -gt $lastDate) { $lastDate = $last }
    $name = $s.name.Replace('\', '\\').Replace('"', '\"')
    $entries.Add("{`"code`":`"$($s.code)`",`"name`":`"$name`",`"market`":`"$($s.market)`",`"d`":[$([string]::Join(',', $bars))]}")
    Start-Sleep -Milliseconds 100
}
Write-Progress -Activity '일봉 데이터 수집' -Completed
if ($entries.Count -eq 0) { throw '받아온 데이터가 없습니다. 기존 데이터 파일은 그대로 둡니다.' }

$ld = "$lastDate"
$updated = "$($ld.Substring(0,4))-$($ld.Substring(4,2))-$($ld.Substring(6,2))"
$sb = New-Object System.Text.StringBuilder
[void]$sb.Append("window.STOCK_DATA={`"updated`":`"$updated`",`"source`":`"$sourceLabel`",`"stocks`":[")
[void]$sb.Append([string]::Join(",`n", $entries))
[void]$sb.Append(']};')

$out = Join-Path $dataDir 'stocks.js'
[System.IO.File]::WriteAllText($out, $sb.ToString(), (New-Object System.Text.UTF8Encoding($false)))
Write-Host "완료: $($entries.Count)개 종목, 기준일 $updated, 출처 $sourceLabel"
