<#
  임원회의 대시보드 - 회귀 테스트 (이번 주 vs 전주)
  1) 이번 주·전주 두 시점으로 추출 → 데이터 무결성 점검
  2) 전주 대비 이상 변동 탐지
  3) 두 시점 모두 HTML 렌더링 → 산출물 점검
  4) 히스토리(지난주 insights)가 있으면 결정 안건 후속 추적 대상 목록화
  결과: %TEMP%\exec-meeting\test\test_report.md  (FAIL 있으면 종료코드 1)
  사용: powershell -NoProfile -ExecutionPolicy Bypass -File test.ps1 [-ReportDate yyyyMMdd]
#>
param([string]$ReportDate = '')
$ErrorActionPreference = 'Stop'
$S = $PSScriptRoot
$T = Join-Path $env:TEMP 'exec-meeting\test'

function Get-NextMonday([datetime]$d) { $n = (8 - [int]$d.DayOfWeek) % 7; if ($n -eq 0) { $n = 7 }; $d.Date.AddDays($n) }
$rd = if ($ReportDate) { [datetime]::ParseExact($ReportDate, 'yyyyMMdd', $null) } else { Get-NextMonday (Get-Date) }
$pd = $rd.AddDays(-7)
$T = Join-Path $T ($rd.ToString('yyyyMMdd') + '_' + $PID)   # 실행마다 별도 폴더(동시 실행 충돌 방지)
New-Item -ItemType Directory -Force $T | Out-Null
$cur = Join-Path $T 'cur.json'; $prv = Join-Path $T 'prev.json'

& powershell -NoProfile -ExecutionPolicy Bypass -File "$S\extract.ps1" -OutJson $cur -ReportDate $rd.ToString('yyyyMMdd') | Out-Null
& powershell -NoProfile -ExecutionPolicy Bypass -File "$S\extract.ps1" -OutJson $prv -ReportDate $pd.ToString('yyyyMMdd') | Out-Null
$C = Get-Content $cur -Raw -Encoding UTF8 | ConvertFrom-Json
$P = Get-Content $prv -Raw -Encoding UTF8 | ConvertFrom-Json

$res = New-Object System.Collections.ArrayList
function Chk([string]$id, [string]$name, [string]$level, [bool]$ok, [string]$detail) {
  [void]$res.Add([pscustomobject]@{ id = $id; name = $name; result = $(if ($ok) { 'PASS' } else { $level }); detail = $detail })
}
function Near($a, $b, $tolPct) { if ($null -eq $a -or $null -eq $b -or $b -eq 0) { return $false }; return [math]::Abs($a - $b) / [math]::Abs($b) * 100 -le $tolPct }
function SubOf($d) { $d.exec.species | Where-Object { $_.name -eq '소계' } | Select-Object -First 1 }

foreach ($pair in @(@('이번주', $C, $rd), @('전주', $P, $pd))) {
  $tag = $pair[0]; $d = $pair[1]; $dt = $pair[2]
  $exp = "$($dt.Month)-$($dt.Day)"
  Chk "D1-$tag" "$tag 회의일 시트 존재($exp)" 'WARN' ($d.exec.sheet -eq $exp) "사용 시트: $($d.exec.sheet)"
  $names = @($d.exec.species | ForEach-Object { $_.name })
  Chk "D2-$tag" "$tag 축종 행(산란·육계·종계·소계)" 'FAIL' ((@('산란', '육계', '종계', '소계') | Where-Object { $names -notcontains $_ }).Count -eq 0) ($names -join ',')
  $sub = SubOf $d; $parts = @($d.exec.species | Where-Object { $_.name -ne '소계' })
  $sv = ($parts | ForEach-Object { $_.volume.forecast } | Measure-Object -Sum).Sum
  $ss = ($parts | ForEach-Object { $_.sales.forecast } | Measure-Object -Sum).Sum
  Chk "D3-$tag" "$tag 소계 물량 = 축종 합" 'FAIL' (Near $sv $sub.volume.forecast 0.1) ("합 {0:N1} / 소계 {1:N1}" -f $sv, $sub.volume.forecast)
  Chk "D4-$tag" "$tag 소계 매출 = 축종 합" 'FAIL' (Near $ss $sub.sales.forecast 0.1) ("합 {0:N0} / 소계 {1:N0}" -f $ss, $sub.sales.forecast)
  $w = $d.exec.weekly
  Chk "D5-$tag" "$tag 주간·누적 실적 값 존재" 'FAIL' ($null -ne $w -and $null -ne $w.weekly_actual -and $null -ne $w.cum_actual) ''
  if ($d.division) {
    $ot = ($d.division.owners | Where-Object { $_.species -eq '합계' } | ForEach-Object { $_.forecast } | Measure-Object -Sum).Sum
    Chk "D6-$tag" "$tag 담당자 합 = 사업부문 합계" 'FAIL' (Near $ot $d.division.total.forecast 1) ("담당자 합 {0:N0} / 합계 {1:N0}" -f $ot, $d.division.total.forecast)
    $at = ($d.division.accounts | ForEach-Object { $_.forecast } | Measure-Object -Sum).Sum
    Chk "D7-$tag" "$tag 거래처 합 ≈ 사업부문 합계(±2%)" 'WARN' (Near $at $d.division.total.forecast 2) ("거래처 합 {0:N0} / 합계 {1:N0}" -f $at, $d.division.total.forecast)
    Chk "D8-$tag" "$tag 거래처·특이사항 추출" 'FAIL' (@($d.division.accounts).Count -ge 20) ("거래처 {0}개, 특이사항 {1}건" -f @($d.division.accounts).Count, @($d.division.accounts | Where-Object { $_.note }).Count)
    Chk "D9-$tag" "$tag 임원회의 vs 사업부문 물량 차이(±0.3%, 임원회의 우선)" 'WARN' (Near $d.division.total.forecast $sub.volume.forecast 0.3) ("{0:N0} vs {1:N0}" -f $sub.volume.forecast, $d.division.total.forecast)
  } else { Chk "D6-$tag" "$tag 사업부문 데이터" 'FAIL' $false '사업부문 주차 시트 없음' }
}

# 전주 대비 이상 변동
$cs = SubOf $C; $ps = SubOf $P
$vc = if ($ps.volume.forecast) { ($cs.volume.forecast - $ps.volume.forecast) / $ps.volume.forecast * 100 } else { $null }
Chk 'W1' '전주 대비 예상물량 변동 ±5% 이내' 'WARN' ($null -ne $vc -and [math]::Abs($vc) -le 5) ("{0:N0} → {1:N0}톤 ({2:+0.0;-0.0}%)" -f $ps.volume.forecast, $cs.volume.forecast, $vc)
Chk 'W2' '전주 대비 판가 변동 ±10원 이내' 'WARN' ([math]::Abs($cs.price.forecast - $ps.price.forecast) -le 10) ("{0:N1} → {1:N1}원" -f $ps.price.forecast, $cs.price.forecast)
Chk 'W3' 'extract의 wow 블록 = 독립 계산' 'FAIL' ($C.wow -and (Near ($C.wow.vol_chg + $ps.volume.forecast) $cs.volume.forecast 0.01)) ("wow.vol_chg={0}" -f $C.wow.vol_chg)
if ($C.division -and $P.division) {
  $po = @($P.division.owners | Where-Object { $_.species -eq '합계' } | ForEach-Object { $_.owner })
  $co = @($C.division.owners | Where-Object { $_.species -eq '합계' } | ForEach-Object { $_.owner })
  Chk 'W4' '담당자 구성 동일' 'WARN' ((Compare-Object $po $co | Measure-Object).Count -eq 0) ("전주 [$($po -join ',')] / 이번주 [$($co -join ',')]")
  $big = @($C.wow.accounts_up + $C.wow.accounts_down | Where-Object { [math]::Abs($_.chg) -ge 100 } | ForEach-Object { "$($_.account) {0:+0;-0}톤" -f $_.chg })
  Chk 'W5' '거래처 예상물량 주간 변동 100톤 미만' 'WARN' ($big.Count -eq 0) ($big -join ', ')
  Chk 'W6' '신규/이탈 거래처' 'INFO' ((@($C.wow.accounts_new).Count + @($C.wow.accounts_gone).Count) -eq 0) ("신규: $(@($C.wow.accounts_new) -join ', ') / 이탈: $(@($C.wow.accounts_gone) -join ', ')")
  # W7: 같은 거래처의 축종이 전주와 다름 → 엑셀 양식의 줄 밀림·입력 오류 의심
  $pm7 = @{}; foreach ($a in $P.division.accounts) { $pm7[$a.owner + '|' + $a.account] = $a.species }
  $sc = @(); foreach ($a in $C.division.accounts) { $k = $a.owner + '|' + $a.account; if ($pm7.ContainsKey($k) -and $pm7[$k] -and $a.species -and $pm7[$k] -ne $a.species) { $sc += "$($a.account) $($pm7[$k])→$($a.species)" } }
  Chk 'W7' '거래처 축종이 전주와 동일(다르면 엑셀 줄 밀림 의심)' 'WARN' ($sc.Count -eq 0) ($sc -join ', ')
  # W8: 계획이 전월 실적과 4배 이상 차이(보정 적용 후 기준) → 계획 값 바뀜 의심
  $pa = @(); foreach ($a in $C.division.accounts) { if ($null -ne $a.plan -and $null -ne $a.prev) { $hi = [math]::Max($a.plan, $a.prev); $lo = [math]::Min($a.plan, $a.prev); if ($hi -ge 100 -and $lo -gt 0 -and $hi / $lo -ge 4) { $pa += "$($a.account) 전월 $($a.prev)→계획 $($a.plan)" } } }
  Chk 'W8' '계획이 전월 실적과 4배 이상 차이 나지 않음(보정 후)' 'WARN' ($pa.Count -eq 0) ($pa -join ', ')}

# 보정 내역
$cl = @($C.corrections | Where-Object { $_ } | ForEach-Object { "$($_.account) $($_.field) $($_.from)→$($_.to)" })
Chk 'C1' '보정.csv 적용 내역' 'INFO' ($cl.Count -eq 0) ($(if ($cl.Count) { $cl -join ', ' } else { '없음' }))

# 렌더링 (두 시점, insights 없이 → 자동 요약 경로까지 검증)
foreach ($pair in @(@('cur', $cur, $rd), @('prev', $prv, $pd))) {
  $o = Join-Path $T $pair[0]; if (Test-Path $o) { Remove-Item -Recurse -Force $o }; New-Item -ItemType Directory -Force $o | Out-Null
  & powershell -NoProfile -ExecutionPolicy Bypass -File "$S\render.ps1" -DataJson $pair[1] -InsightsJson (Join-Path $T 'none.json') -OutDir $o -NoHistory 3>$null | Out-Null
  $html = Get-Item -LiteralPath (Join-Path $o ($pair[2].ToString('yyyyMMdd') + '.html')) -ErrorAction SilentlyContinue
  $ok = $html -and $html.Length -gt 20000 -and -not ((Get-Content $html.FullName -Raw -Encoding UTF8).Contains('__PAYLOAD__'))
  Chk "R1-$($pair[0])" "HTML 렌더링($($pair[0]))" 'FAIL' $ok $(if ($html) { "$($html.Name) $([math]::Round($html.Length/1KB))KB" } else { '파일 없음' })
}

# 히스토리: 지난주 결정 안건 → 이번 주 후속 추적 대상
$hist = Join-Path $S ("..\history\" + $pd.ToString('yyyyMMdd') + "\insights.json")
if (Test-Path $hist) {
  $hi = Get-Content $hist -Raw -Encoding UTF8 | ConvertFrom-Json
  Chk 'H1' '지난주 insights 히스토리' 'INFO' $true ("결정 안건 $(@($hi.decisions).Count)건 → insights.followups 로 후속 상태 작성 필요: " + (@($hi.decisions | ForEach-Object { $_.item }) -join ' / '))
} else { Chk 'H1' '지난주 insights 히스토리' 'INFO' $false "없음($hist) — 첫 주이거나 히스토리 미보관. followups 생략 가능" }

# 리포트
$fail = @($res | Where-Object { $_.result -eq 'FAIL' }).Count; $warnN = @($res | Where-Object { $_.result -eq 'WARN' }).Count
$md = @("# 임원회의 대시보드 회귀 테스트", "", "- 이번 주: $($rd.ToString('yyyy-MM-dd')) / 전주: $($pd.ToString('yyyy-MM-dd'))", "- 결과: FAIL $fail · WARN $warnN · 총 $($res.Count)건", "", "| ID | 항목 | 결과 | 상세 |", "|---|---|---|---|")
$md += $res | ForEach-Object { "| $($_.id) | $($_.name) | $($_.result) | $(($_.detail -replace '\|','/')) |" }
$rep = Join-Path $T 'test_report.md'
[IO.File]::WriteAllText($rep, ($md -join "`r`n"), (New-Object Text.UTF8Encoding $true))
$res | Format-Table id, result, name, detail -AutoSize | Out-String -Width 250
Copy-Item $rep (Join-Path (Split-Path $T -Parent) 'test_report.md') -Force   # 최신 결과는 test\test_report.md 에도
"REPORT -> $rep  (FAIL=$fail, WARN=$warnN)"
if ($fail -gt 0) { exit 1 }
