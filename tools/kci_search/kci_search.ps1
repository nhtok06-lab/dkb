# KCI 논문 검색 도구 (Windows PowerShell 5.1 이상)
param(
    [string]$ApiUrl = 'https://open.kci.go.kr/po/openapi/openApiSearch.kci',
    [string]$OutDir = $PSScriptRoot,
    [string]$KeyFile = (Join-Path ([Environment]::GetFolderPath('ApplicationData')) 'kci_api_key.txt')
)
$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

function Get-Text([string]$Url) {
    $wc = New-Object Net.WebClient
    $wc.Headers.Add('User-Agent', 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)')
    try { return [Text.Encoding]::UTF8.GetString($wc.DownloadData($Url)) } finally { $wc.Dispose() }
}

function Show-Ip {
    try {
        $ip = (Get-Text 'https://api.ipify.org').Trim()
        Write-Host "`n이 PC의 공인 IP: $ip" -ForegroundColor Green
        Write-Host "KCI 신청서의 '신청 IP'와 '개발자 IP'에 이 숫자를 넣으세요."
    } catch { Write-Host "IP를 확인하지 못했습니다. 네이버에서 '내 IP 주소'를 검색하세요." -ForegroundColor Yellow }
}

function Save-Key {
    $s = Read-Host '발급받은 인증키를 붙여 넣고 Enter (화면에는 *로 표시)' -AsSecureString
    if ($s.Length -eq 0) { Write-Host '입력이 없어 저장하지 않았습니다.'; return }
    $s | ConvertFrom-SecureString | Set-Content -LiteralPath $KeyFile -Encoding ASCII
    Write-Host '인증키를 이 Windows 계정에 암호화해 저장했습니다.' -ForegroundColor Green
}

function Get-Key {
    if (-not (Test-Path -LiteralPath $KeyFile)) { return $null }
    try {
        $s = (Get-Content -LiteralPath $KeyFile -Raw).Trim() | ConvertTo-SecureString
        return (New-Object Net.NetworkCredential('', $s)).Password.Trim()
    } catch { return $null }
}

function Get-Node($Node, [string]$Path) {
    $n = $Node.SelectSingleNode($Path)
    if ($n) { return (($n.InnerText -replace '\s+', ' ').Trim()) }
    return ''
}

function ConvertTo-Row($r) {
    $authors = @($r.SelectNodes('.//author') | ForEach-Object { $_.InnerText.Trim() }) -join '; '
    $pages = @((Get-Node $r './/fpage'), (Get-Node $r './/lpage') | Where-Object { $_ }) -join '-'
    $title = Get-Node $r ".//article-title[@lang='original']"
    if (-not $title) { $title = Get-Node $r './/article-title' }
    $abs = Get-Node $r ".//abstract[@lang='original']"
    if (-not $abs) { $abs = Get-Node $r './/abstract' }
    $info = $r.SelectSingleNode('.//articleInfo'); $id = ''
    if ($info) { $id = [string]$info.GetAttribute('article-id') }
    if (-not $id) { $id = (Get-Node $r './/url') + '|' + $title }
    return [pscustomobject][ordered]@{
        '연도' = Get-Node $r './/pub-year'; '제목' = $title; '저자(소속)' = $authors
        '학술지' = Get-Node $r './/journal-name'; '권' = Get-Node $r './/volume'; '호' = Get-Node $r './/issue'
        '쪽' = $pages; '피인용' = Get-Node $r './/citation-count'; '분야' = Get-Node $r './/article-categories'
        '초록' = $abs; 'DOI' = Get-Node $r './/doi'; 'KCI 링크' = Get-Node $r './/url'
        '논문ID' = $id
    }
}

function Search-Kci {
    $key = Get-Key
    if (-not $key) { Write-Host '먼저 2번에서 인증키를 저장하세요.' -ForegroundColor Yellow; return }
    $q = (Read-Host '제목에 들어갈 검색어 (예: 아파트 브랜드)').Trim()
    if (-not $q) { Write-Host '검색어가 없습니다.'; return }
    $from = (Read-Host '시작 연도 (예: 2015, 전체는 Enter)').Trim()
    $to = (Read-Host '끝 연도 (예: 2026, 전체는 Enter)').Trim()
    foreach ($y in @($from, $to)) {
        if ($y -and $y -notmatch '^\d{4}$') { Write-Host '연도는 네 자리 숫자로 입력하세요.' -ForegroundColor Yellow; return }
    }
    $max = 500; $m = (Read-Host '최대 편수 (Enter = 500)').Trim()
    if ($m -match '^\d{1,5}$' -and [int]$m -gt 0) { $max = [int]$m }

    $base = $ApiUrl + '?apiCode=articleSearch&displayCount=100&key=' + [Uri]::EscapeDataString($key) + '&title=' + [Uri]::EscapeDataString($q)
    if ($from) { $base += '&dateFrom=' + $from + '01' }
    if ($to) { $base += '&dateTo=' + $to + '12' }

    $rows = New-Object Collections.ArrayList; $seen = @{}; $total = 0; $page = 1
    while ($rows.Count -lt $max) {
        try { $text = Get-Text ($base + '&page=' + $page) }
        catch {
            Write-Host '접속하지 못했습니다. 인터넷 연결과 등록한 IP를 확인하세요.' -ForegroundColor Yellow
            Write-Host ($_.Exception.GetBaseException().Message.Replace($key, '***')); break
        }
        try { [xml]$x = $text.TrimStart([char]0xFEFF).Trim() }
        catch { Write-Host 'KCI가 검색 결과가 아닌 안내 화면을 보냈습니다. 키 승인 여부와 IP를 확인하세요.' -ForegroundColor Yellow; break }
        $msg = Get-Node $x '//resultMsg'
        if ($msg) { Write-Host "KCI 안내: $msg" -ForegroundColor Yellow }
        $t = Get-Node $x '//outputData/result/total'
        if ($t -match '^\d+$') { $total = [int]$t }
        $new = 0
        foreach ($r in $x.SelectNodes('//outputData/record')) {
            $row = ConvertTo-Row $r
            if ($rows.Count -lt $max -and -not $seen.ContainsKey($row.'논문ID')) { $seen[$row.'논문ID'] = 1; [void]$rows.Add($row); $new++ }
        }
        if ($new -eq 0) { break }
        Write-Host "  $($rows.Count) / $total 편"
        if ($rows.Count -ge $total) { break }
        $page++; Start-Sleep -Milliseconds 700
    }
    if ($rows.Count -eq 0) { Write-Host '저장할 결과가 없습니다.'; return }
    $want = [Math]::Min($max, $total)
    if ($rows.Count -lt $want) { Write-Host "주의: $want 편 중 $($rows.Count) 편만 받았습니다." -ForegroundColor Yellow }
    $safe = $q -replace '[\\/:*?"<>|\s]+', '_'
    if ($safe.Length -gt 40) { $safe = $safe.Substring(0, 40) }
    $file = Join-Path $OutDir ('KCI_' + $safe + '_' + (Get-Date -Format 'yyyyMMdd_HHmmss') + '.csv')
    $csv = $rows | Sort-Object @{Expression = '연도'; Descending = $true }, '제목' | ConvertTo-Csv -NoTypeInformation -WarningAction SilentlyContinue
    [IO.File]::WriteAllLines($file, [string[]]$csv, (New-Object Text.UTF8Encoding($true)))
    Write-Host "저장했습니다: $file" -ForegroundColor Green
}

while ($true) {
    Write-Host "`n===== KCI 논문 검색 =====" -ForegroundColor Cyan
    Write-Host '1. 내 공인 IP 확인 (신청서 작성용)'
    Write-Host '2. 인증키 저장'
    Write-Host '3. 논문 검색 후 엑셀용 파일 저장'
    Write-Host '4. 저장한 인증키 삭제'
    Write-Host '0. 끝내기'
    switch ((Read-Host '번호').Trim()) {
        '1' { Show-Ip }
        '2' { Save-Key }
        '3' { Search-Kci }
        '4' { if (Test-Path -LiteralPath $KeyFile) { Remove-Item -LiteralPath $KeyFile }; Write-Host '삭제했습니다.' }
        '0' { return }
        default { Write-Host '0부터 4까지 입력하세요.' }
    }
}
