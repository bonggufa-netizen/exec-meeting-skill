<#
  임원회의 대시보드 - 엑셀 데이터 추출기 (읽기 전용)
  - 끌로드 폴더의 엑셀을 Excel COM 으로 '읽기 전용' 열람 → data.json 생성
  - 셀 주소가 아니라 라벨(예: '소계', '주간목표', '거래처')로 위치를 찾으므로 행이 늘어나도 동작
  사용: powershell -ExecutionPolicy Bypass -File extract.ps1 [-DataDir <폴더>] [-OutJson <경로>] [-ReportDate yyyyMMdd]
#>
param(
  [string]$DataDir = (Join-Path ([Environment]::GetFolderPath('Desktop')) '끌로드'),
  [string]$OutJson = (Join-Path $env:TEMP 'exec-meeting\data.json'),
  [string]$ReportDate = ''
)
$ErrorActionPreference = 'Stop'

# ---------- 공통 유틸 ----------
function Get-NextMonday([datetime]$d) { $n = (8 - [int]$d.DayOfWeek) % 7; if ($n -eq 0) { $n = 7 }; $d.Date.AddDays($n) }
if ($ReportDate) { $rd = [datetime]::ParseExact($ReportDate, 'yyyyMMdd', $null) } else { $rd = Get-NextMonday (Get-Date) }

# 주별 폴더 방식 (2026-12-06): 끌로드\<회의일 yyyyMMdd>\ 에 그 주 엑셀을 넣는다. 폴더가 있으면 그 폴더를 사용하고, 보고서도 그 폴더에 저장된다(render.ps1).
# 전주 폴더(보고일-7일)는 월초 전주 비교(이전 달 사업부문 엑셀)에 사용.
$RootDir = $DataDir
$PrevDir = $null
$wkDir = Join-Path $RootDir $rd.ToString('yyyyMMdd')
$UsedWeekDir = $false
if (Test-Path -LiteralPath $wkDir -PathType Container) { $DataDir = $wkDir; $UsedWeekDir = $true }
$pwDir = Join-Path $RootDir $rd.AddDays(-7).ToString('yyyyMMdd')
if (Test-Path -LiteralPath $pwDir -PathType Container) { $PrevDir = $pwDir } elseif ($DataDir -ne $RootDir) { $PrevDir = $RootDir }

function Clean($x) {
  if ($null -eq $x) { return $null }
  if ($x -is [double] -or $x -is [int]) { if ($x -lt -2000000000) { return $null }; return [double]$x }  # #REF!/#N/A 등 오류값 제거
  $s = "$x".Trim(); if ($s -eq '' -or $s -eq '-') { return $null }; return $s
}
function Num($x) {
  $c = Clean $x
  if ($c -is [double]) { return [math]::Round($c, 3) }
  if ($null -eq $c) { return $null }
  $d = 0.0; if ([double]::TryParse(($c -replace ',', ''), [ref]$d)) { return [math]::Round($d, 3) }; return $null
}
function Txt($x) { $c = Clean $x; if ($null -eq $c) { return '' }; return ("$c" -replace "`r", '').Trim() }
function Norm($s) { return ("$s" -replace '\s', '') }
function Get-Grid($ws) {
  $ur = $ws.UsedRange
  $r = $ur.Row + $ur.Rows.Count - 1; $c = $ur.Column + $ur.Columns.Count - 1
  if ($r -lt 2) { $r = 2 }; if ($c -lt 2) { $c = 2 }
  return , ($ws.Range($ws.Cells(1, 1), $ws.Cells($r, $c)).Value2)
}
function G($v, [int]$i, [int]$j) {
  if ($i -lt 1 -or $j -lt 1 -or $i -gt $v.GetLength(0) -or $j -gt $v.GetLength(1)) { return $null }
  return $v[$i, $j]
}
function Find-Col($v, [int]$row, [string]$text, [int]$from = 1, [switch]$Contains) {
  if ($row -lt 1) { return 0 }
  for ($j = [math]::Max(1, $from); $j -le $v.GetLength(1); $j++) {
    $t = Norm (Txt (G $v $row $j))
    if ($t -and (($Contains -and $t.Contains($text)) -or $t -eq $text)) { return $j }
  }
  return 0
}
function Find-Row($v, [int]$col, [string]$text, [int]$from = 1, [switch]$Contains) {
  for ($i = [math]::Max(1, $from); $i -le $v.GetLength(0); $i++) {
    $cols = if ($col -gt 0) { @($col) } else { 1..($v.GetLength(1)) }
    foreach ($j in $cols) {
      $t = Norm (Txt (G $v $i $j))
      if ($t -and (($Contains -and $t.Contains($text)) -or $t -eq $text)) { return $i }
    }
  }
  return 0
}
function To-DateStr($x) { $n = Num $x; if ($n -and $n -gt 40000 -and $n -lt 60000) { return [DateTime]::FromOADate($n).ToString('yyyy-MM-dd') }; return $null }

# ---------- 임원회의 시트 ('M-D') ----------
function Parse-ExecSheet($ws, [switch]$Full) {
  $v = Get-Grid $ws; $nRows = $v.GetLength(0); $nCols = $v.GetLength(1)
  $o = [ordered]@{ sheet = $ws.Name; title = (Txt (G $v 1 1)); species = @(); weekly = $null; issues = @(); sections = @() }

  $h = Find-Row $v 0 '물량'
  if ($h -gt 0) {
    $groups = [ordered]@{ volume = '물량'; sales = '매출액'; price = '판가' }
    $cols = [ordered]@{}
    foreach ($k in $groups.Keys) {
      $b = Find-Col $v $h $groups[$k]
      if ($b) { $cols[$k] = @{ plan = $b; fc = (Find-Col $v ($h + 1) '예상실적' $b); diff = (Find-Col $v ($h + 1) '차이' $b) } }
    }
    $list = @()
    for ($i = $h + 2; $i -le $nRows; $i++) {
      $lab = Norm (Txt (G $v $i 1)); if (-not $lab) { continue }
      if ($lab -eq '주간목표') { break }
      $row = [ordered]@{ name = $lab }
      foreach ($k in $cols.Keys) {
        $c = $cols[$k]
        $row[$k] = [ordered]@{ plan = (Num (G $v $i $c.plan)); forecast = (Num (G $v $i $c.fc)); diff = (Num (G $v $i $c.diff)) }
      }
      $list += [pscustomobject]$row
      if ($lab -eq '소계') { break }
    }
    $o.species = $list
  }

  $w = Find-Row $v 1 '주간목표'
  if ($w) {
    $wk = [ordered]@{ weekly_target = $null; weekly_actual = $null; weekly_diff = $null; cum_target = $null; cum_actual = $null; cum_diff = $null }
    $seen = 0
    for ($j = 1; $j -le $nCols; $j++) {
      $t = Norm (Txt (G $v $w $j)); if (-not $t) { continue }
      $val = Num (G $v ($w + 1) $j)
      switch ($t) {
        '주간목표' { $wk.weekly_target = $val }
        '주간실적' { $wk.weekly_actual = $val }
        '누적목표' { $wk.cum_target = $val }
        '누적실적' { $wk.cum_actual = $val }
        '차이' { if ($seen -eq 0) { $wk.weekly_diff = $val } else { $wk.cum_diff = $val }; $seen++ }
      }
    }
    $o.weekly = [pscustomobject]$wk
  }

  if ($Full) {
    $s = Find-Row $v 1 '금주특이사항' -Contains
    if ($s) {
      $hdr = Find-Row $v 1 '구분' ($s + 1); if (-not $hdr) { $hdr = $s + 1 }
      $cc = Find-Col $v $hdr '내용'; if (-not $cc) { $cc = 3 }
      $nc = Find-Col $v $hdr '비고'
      $iss = @()
      for ($i = $hdr + 1; $i -le $nRows; $i++) {
        $a = Txt (G $v $i 1)
        if ($a -match '^\s*\d+\.\s') { break }
        $c = Txt (G $v $i $cc)
        if (-not $a -and -not $c) { continue }
        $iss += [pscustomobject][ordered]@{ category = ($a -replace "`n", ' '); content = $c; note = $(if ($nc) { Txt (G $v $i $nc) } else { '' }) }
      }
      $o.issues = $iss
    }
    # 3. 이후 섹션(금월 물량 흐름, 물량증대 활동 등) - 있는 경우만
    $secs = @(); $cur = $null
    for ($i = [math]::Max(1, $s); $i -le $nRows; $i++) {
      $a = Txt (G $v $i 1)
      if ($a -match '^\s*([3-9])\.\s') { if ($cur) { $secs += [pscustomobject]$cur }; $cur = [ordered]@{ title = $a; rows = @() }; continue }
      if ($cur) {
        $cells = @(); for ($j = 1; $j -le $nCols; $j++) { $t = Txt (G $v $i $j); if ($t) { $cells += $t } }
        if ($cells.Count) { $cur.rows += ($cells -join ' | ') }
      }
    }
    if ($cur) { $secs += [pscustomobject]$cur }
    $o.sections = $secs
  }
  return [pscustomobject]$o
}

# ---------- 사업부문 주간단위실적 ('N주차') ----------
function Parse-Division($ws) {
  $v = Get-Grid $ws; $nRows = $v.GetLength(0); $nCols = $v.GetLength(1)
  $o = [ordered]@{ sheet = $ws.Name; title = (Txt (G $v 2 2)); as_of = $null; elapsed_days = $null; prev_label = ''; owners = @(); total = $null; accounts = @(); new_biz = @() }

  # 1. 경영계획대비 실적 (팀/담당자/축종)
  $b1 = Find-Row $v 0 '경영계획대비' -Contains
  $h = Find-Row $v 0 '담당자' $b1; $sub = $h + 1
  for ($j = 1; $j -le $nCols; $j++) { $n = Num (G $v $b1 $j); if ($n -and $n -ge 1 -and $n -le 31) { $o.elapsed_days = $n } }
  $cTeam = Find-Col $v $h '구분'; $cOwner = Find-Col $v $h '담당자'; $cSp = Find-Col $v $h '축종'
  $cBiz = Find-Col $v $sub '경영계획'; $cPlan = Find-Col $v $sub '계획'; $cAct = Find-Col $v $sub '실적'; $cFc = Find-Col $v $sub '예상실적'
  $o.as_of = To-DateStr (G $v $h $cAct)
  $team = ''; $owner = ''; $rows = @(); $end1 = $sub
  for ($i = $sub + 1; $i -le $nRows; $i++) {
    $t = Txt (G $v $i $cTeam); $ow = Txt (G $v $i $cOwner); $sp = Norm (Txt (G $v $i $cSp))
    if ((Norm $t) -eq '합계') {
      $o.total = [pscustomobject][ordered]@{ biz_plan = (Num (G $v $i $cBiz)); plan = (Num (G $v $i $cPlan)); actual = (Num (G $v $i $cAct)); forecast = (Num (G $v $i $cFc)) }
      $end1 = $i; break
    }
    if ($t) { $team = $t }; if ($ow) { $owner = $ow }
    if (-not $sp) { continue }
    $rows += [pscustomobject][ordered]@{ team = $team; owner = $owner; species = $sp; biz_plan = (Num (G $v $i $cBiz)); plan = (Num (G $v $i $cPlan)); actual = (Num (G $v $i $cAct)); forecast = (Num (G $v $i $cFc)) }
  }
  $o.owners = $rows

  # 2. 거래처별 예상물량 + 특이사항
  $h2 = Find-Row $v 0 '거래처' $end1
  if ($h2) {
    $s2 = $h2 + 1
    $cT = Find-Col $v $h2 '구분'; $cO = Find-Col $v $h2 '담당자'; $cA = Find-Col $v $h2 '거래처'; $cN = Find-Col $v $h2 '특이사항'
    $cPrev = Find-Col $v $s2 '실적'; $cP = Find-Col $v $s2 '계획'; $cAc = Find-Col $v $s2 '실적' ($cP + 1); $cF = Find-Col $v $s2 '예상실적'; $cD = Find-Col $v $s2 '차이'
    $o.prev_label = Txt (G $v $h2 $cPrev)
    $team = ''; $owner = ''; $acc = @(); $end2 = $s2
    for ($i = $s2 + 1; $i -le $nRows; $i++) {
      $t = Txt (G $v $i $cT)
      if ((Norm $t).Contains('사업부문')) { $end2 = $i; break }
      $ow = Txt (G $v $i $cO)
      if ($t) { $team = $t }
      if ($ow -and (Norm $ow) -notin @('소계', '팀합계')) { $owner = $ow }
      $a = Txt (G $v $i $cA); if (-not $a) { continue }
      $p = Num (G $v $i $cP); $f = Num (G $v $i $cF); $d = Num (G $v $i $cD)
      if ($null -eq $d -and $null -ne $p -and $null -ne $f) { $d = [math]::Round($f - $p, 3) }
      $acc += [pscustomobject][ordered]@{ team = $team; owner = $owner; species = (Norm (Txt (G $v $i 1))); account = $a; prev = (Num (G $v $i $cPrev)); plan = $p; actual = (Num (G $v $i $cAc)); forecast = $f; diff = $d; note = $(if ($cN) { Txt (G $v $i $cN) } else { '' }) }
    }
    $o.accounts = $acc

    # 3. 금주 신규활동 / 익주 계획
    $h3 = Find-Row $v 0 '금주신규활동' $end2 -Contains
    if ($h3) {
      $s3 = $h3 + 1
      $cO3 = Find-Col $v $h3 '담당자'; $cA3 = Find-Col $v $s3 '거래처명'; $cTg = Find-Col $v $s3 '목표물량'; $cPg = Find-Col $v $s3 '진행사항'
      $cNA = Find-Col $v $s3 '거래처명' ($cA3 + 1); $cNP = Find-Col $v $s3 '활동계획' -Contains
      $owner = ''; $nb = @()
      for ($i = $s3 + 1; $i -le $nRows; $i++) {
        $ow = Txt (G $v $i $cO3); $nO = Norm $ow
        if ($nO -eq '소계' -or (Norm (Txt (G $v $i 2))).Contains('사업부문')) { break }
        if ($ow) { $owner = $ow }
        $a = Txt (G $v $i $cA3); if ((Norm $a) -eq '합계') { continue }
        $pg = Txt (G $v $i $cPg); $na = $(if ($cNA) { Txt (G $v $i $cNA) } else { '' }); $np = $(if ($cNP) { Txt (G $v $i $cNP) } else { '' })
        if (-not ($a -or $pg -or $na -or $np)) { continue }
        $nb += [pscustomobject][ordered]@{ owner = $owner; account = $a; target = (Num (G $v $i $cTg)); progress = $pg; next_account = $na; next_plan = $np }
      }
      $o.new_biz = $nb
    }
  }
  return [pscustomobject]$o
}

# ---------- 보정 파일 (보정.csv) ----------
# 원본 엑셀의 입력 오류를 원본을 건드리지 않고 바로잡는다.
# 위치: 끌로드\보정.csv (상시, '월'로 적용 달 지정) + 끌로드\<회의일>\보정.csv (그 주만)
# 열: 월(yyyy-MM, 비우면 항상) | 담당자(비우면 이름만으로 찾음) | 거래처 | 항목(계획·예상·실적·전월·축종) | 값 | 사유
$CorrFieldMap = @{ '계획' = 'plan'; '예상' = 'forecast'; '실적' = 'actual'; '전월' = 'prev'; '축종' = 'species' }
function Read-Corrections([string[]]$paths) {
  $list = @()
  foreach ($cp in $paths) {
    if (-not $cp -or -not (Test-Path -LiteralPath $cp)) { continue }
    foreach ($r in @(Import-Csv -LiteralPath $cp -Encoding UTF8)) {
      $acc = "$($r.'거래처')".Trim(); if (-not $acc) { continue }
      $list += [pscustomobject]@{ month = "$($r.'월')".Trim(); owner = "$($r.'담당자')".Trim(); account = $acc; field = "$($r.'항목')".Trim(); value = "$($r.'값')".Trim(); reason = "$($r.'사유')".Trim(); file = (Split-Path $cp -Leaf); folder = (Split-Path (Split-Path $cp -Parent) -Leaf) }
    }
  }
  return , $list
}
function Apply-Corrections($div, [string]$month, $corr, [switch]$Quiet) {
  $applied = @()
  if (-not $div -or -not $corr) { return $applied }
  foreach ($c in $corr) {
    if ($c.month -and $c.month -ne $month) { continue }
    $f = $CorrFieldMap[$c.field]
    if (-not $f) { if (-not $Quiet) { [void]$warn.Add("보정.csv: 알 수 없는 항목 '$($c.field)' ($($c.account)) — 계획·예상·실적·전월·축종 중 하나") }; continue }
    $hits = @($div.accounts | Where-Object { (Norm $_.account) -eq (Norm $c.account) -and (-not $c.owner -or (Norm $_.owner) -eq (Norm $c.owner)) })
    if ($hits.Count -ne 1) { if (-not $Quiet) { [void]$warn.Add(("보정.csv: '{0}{1}' 거래처를 {2} — 보정 미적용" -f $(if ($c.owner) { "$($c.owner)/" } else { '' }), $c.account, $(if ($hits.Count) { "$($hits.Count)곳에서 찾음(담당자 지정 필요)" } else { '찾지 못함' }))) }; continue }
    $a = $hits[0]; $old = $a.$f
    if ($f -eq 'species') { $a.species = (Norm $c.value) }
    else {
      $nv = Num $c.value
      if ($null -eq $nv) { if (-not $Quiet) { [void]$warn.Add("보정.csv: '$($c.account)' $($c.field) 값 '$($c.value)'이 숫자가 아님 — 보정 미적용") }; continue }
      $d = $nv - $(if ($null -ne $old) { $old } else { 0 })
      $a.$f = $nv
      if ($f -in @('plan', 'forecast', 'actual')) {
        $o = $div.owners | Where-Object { $_.owner -eq $a.owner -and $_.species -eq '합계' } | Select-Object -First 1
        if ($o) { $o.$f = [math]::Round($(if ($null -ne $o.$f) { $o.$f } else { 0 }) + $d, 3) }
        if ($div.total) { $div.total.$f = [math]::Round($(if ($null -ne $div.total.$f) { $div.total.$f } else { 0 }) + $d, 3) }
      }
      if ($null -ne $a.plan -and $null -ne $a.forecast) { $a.diff = [math]::Round($a.forecast - $a.plan, 3) }
    }
    $cur = @(); if ($a.PSObject.Properties['corrected']) { $cur = @($a.corrected) }
    $a | Add-Member -NotePropertyName corrected -NotePropertyValue @($cur + $f) -Force
    $applied += [pscustomobject][ordered]@{ owner = $a.owner; account = $a.account; field = $c.field; from = $old; to = $c.value; reason = $c.reason; source = "$($c.folder)\$($c.file)" }
  }
  return $applied
}
# ---------- 예상물량 산식 통일 (2026-12-13 사용자 정의) ----------
# 예상 = 거래처 실적(기준일까지) ÷ 경과일 × 그 달 일수(12월 31일). 엑셀 양식은 ×30이므로 추출 후 다시 계산한다.
function Normalize-Forecast($div) {
  if (-not $div -or -not $div.elapsed_days -or -not $div.as_of) { return }
  $dt = [datetime]::ParseExact("$($div.as_of)".Substring(0, 10), 'yyyy-MM-dd', $null)
  $md = [DateTime]::DaysInMonth($dt.Year, $dt.Month); $ed = [double]$div.elapsed_days
  foreach ($a in @($div.accounts)) {
    if ($a.PSObject.Properties['corrected'] -and (@($a.corrected) -contains 'forecast')) { continue }
    if ($null -ne $a.actual) { $a.forecast = [math]::Round($a.actual / $ed * $md, 3); if ($null -ne $a.plan) { $a.diff = [math]::Round($a.forecast - $a.plan, 3) } }
  }
  foreach ($o in @($div.owners)) { if ($null -ne $o.actual) { $o.forecast = [math]::Round($o.actual / $ed * $md, 3) } }
  $tot = @($div.owners | Where-Object { $_.species -eq '합계' })
  if ($div.total -and $tot.Count) { $div.total.forecast = [math]::Round(($tot | Measure-Object forecast -Sum).Sum, 3) }
  $div | Add-Member -NotePropertyName forecast_days -NotePropertyValue $md -Force
}
# ---------- 실행 ----------
$out = [ordered]@{
  generated_at = (Get-Date).ToString('yyyy-MM-dd HH:mm')
  report_date = $rd.ToString('yyyyMMdd')
  report_date_label = $rd.ToString('yyyy-MM-dd') + ' (월)'
  data_dir = $DataDir
  data_root = $RootDir
  week_folder = $(if ($UsedWeekDir) { $rd.ToString('yyyyMMdd') } else { '' })
  prev_folder = $(if ($PrevDir) { $PrevDir } else { '' })
  sources = @(); corrections = @(); exec = $null; trend = @(); division = $null; team_notes = @(); warnings = @()
}
$warn = New-Object System.Collections.ArrayList
if (-not $UsedWeekDir) { [void]$warn.Add(("주별 폴더 '{0}'가 없어 끌로드 폴더 바로 아래 엑셀을 사용했습니다." -f $rd.ToString('yyyyMMdd'))) }

$files = @(Get-ChildItem -LiteralPath $DataDir -Filter *.xlsx | Where-Object { $_.Name -notlike '~$*' })
if (-not $files.Count) { throw ("엑셀 파일이 없습니다. 회의일 폴더 '{0}'를 만들고 그 주 엑셀을 넣어 주세요." -f $wkDir) }
$execFile = $files | Where-Object { $_.Name -like '*임원회의*' } | Sort-Object LastWriteTime -Descending | Select-Object -First 1
$divFile = $files | Where-Object { $_.Name -like '*실적(사업부문)*' } | Sort-Object LastWriteTime -Descending | Select-Object -First 1
$teamFiles = @($files | Where-Object { $_.Name -like '*실적*' -and $_.FullName -ne $divFile.FullName -and $_.FullName -ne $execFile.FullName })

foreach ($f in $files) {
  $role = if ($execFile -and $f.FullName -eq $execFile.FullName) { 'exec' } elseif ($divFile -and $f.FullName -eq $divFile.FullName) { 'division' } elseif ($teamFiles.FullName -contains $f.FullName) { 'team' } else { 'other' }
  $out.sources += [pscustomobject][ordered]@{ name = $f.Name; modified = $f.LastWriteTime.ToString('yyyy-MM-dd HH:mm'); role = $role }
  if (($rd - $f.LastWriteTime).TotalDays -gt 8) { [void]$warn.Add("갱신 지연: '$($f.Name)' 최종수정 $($f.LastWriteTime.ToString('yyyy-MM-dd')) (보고일 기준 8일 초과)") }
}
if (-not $execFile) { [void]$warn.Add("'임원회의' 엑셀을 찾지 못했습니다.") }
if (-not $divFile) { [void]$warn.Add("'주간단위실적(사업부문)' 엑셀을 찾지 못했습니다.") }

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false
try { $xl.AskToUpdateLinks = $false } catch {}
try {
  if ($execFile) {
    $wb = $xl.Workbooks.Open($execFile.FullName, 0, $true)   # UpdateLinks=0, ReadOnly=true
    $target = "$($rd.Month)-$($rd.Day)"
    $sheets = @(); foreach ($s in $wb.Worksheets) { if ($s.Name -match '^\d{1,2}-\d{1,2}$') { $sheets += $s } }
    $latest = $sheets | Where-Object { $_.Name -eq $target } | Select-Object -First 1
    if (-not $latest) { $latest = $sheets[-1]; [void]$warn.Add("임원회의 엑셀에 '$target' 시트가 없어 마지막 시트 '$($latest.Name)'를 사용했습니다.") }
    $out.exec = Parse-ExecSheet $latest -Full
    # 전주(직전 회의) 시트
    $li = [array]::IndexOf(@($sheets | ForEach-Object { $_.Name }), $latest.Name)
    if ($li -gt 0) { $prevExec = Parse-ExecSheet $sheets[$li - 1] -Full } else { $prevExec = $null; [void]$warn.Add("전주 비교 불가: 임원회의 엑셀에 이전 시트가 없습니다.") }
    foreach ($s in $sheets) {
      $p = Parse-ExecSheet $s
      $sub = $p.species | Where-Object { $_.name -eq '소계' } | Select-Object -First 1
      $out.trend += [pscustomobject][ordered]@{
        sheet = $s.Name; title = $p.title
        vol_plan = $sub.volume.plan; vol_fc = $sub.volume.forecast
        sales_plan = $sub.sales.plan; sales_fc = $sub.sales.forecast
        price_plan = $sub.price.plan; price_fc = $sub.price.forecast
        cum_target = $p.weekly.cum_target; cum_actual = $p.weekly.cum_actual
      }
      if ($s.Name -eq $latest.Name) { break }
    }
    $wb.Close($false)
    # 전주 비교 기준 = 지난주 회의에 보고된 원본(전주 폴더의 임원회의 엑셀). 이번 파일의 같은 시트가 사후 수정됐으면 참고로 남긴다.
    if ($prevExec -and $PrevDir) {
      $pef = Get-ChildItem -LiteralPath $PrevDir -Filter *.xlsx | Where-Object { $_.Name -notlike '~$*' -and $_.Name -like '*임원회의*' -and $_.FullName -ne $execFile.FullName } | Sort-Object LastWriteTime -Descending | Select-Object -First 1
      if ($pef) {
        $wb = $xl.Workbooks.Open($pef.FullName, 0, $true)
        $ps0 = $null; foreach ($s in $wb.Worksheets) { if ($s.Name -eq $prevExec.sheet) { $ps0 = $s } }
        if ($ps0) {
          $orig = Parse-ExecSheet $ps0 -Full
          $a0 = ($orig.species | Where-Object { $_.name -eq '소계' } | Select-Object -First 1).volume.forecast
          $b0 = ($prevExec.species | Where-Object { $_.name -eq '소계' } | Select-Object -First 1).volume.forecast
          if ($null -ne $a0 -and $null -ne $b0 -and [math]::Abs($a0 - $b0) -ge 0.5) {
            [void]$warn.Add(("참고: 전주 '{0}' 시트가 이번 파일에서 수정됨(예상물량 {1:N0}→{2:N0}톤). 전주 대비는 지난주 보고본 기준" -f $prevExec.sheet, $a0, $b0))
          }
          $prevExec = $orig
        }
        $wb.Close($false)
      }
    }
  }
  if ($divFile) {
    $wb = $xl.Workbooks.Open($divFile.FullName, 0, $true)
    $wk = @(); foreach ($s in $wb.Worksheets) { if ($s.Name -match '\d+\s*주차') { $wk += $s } }
    # 회의일 직전 토요일이 속한 주차 시트 선택 (예: 11/30 회의 → 11/28 → 4주차)
    $sat = $rd.AddDays(-2); $wn = [math]::Ceiling($sat.Day / 7)
    $idx = -1
    for ($k = 0; $k -lt $wk.Count; $k++) { if ($wk[$k].Name -match "(^|\D)$wn\s*주차") { $idx = $k } }
    if ($wk.Count -and $idx -lt 0) { $idx = $wk.Count - 1; [void]$warn.Add("사업부문 엑셀에 '$wn주차' 시트가 없어 '$($wk[$idx].Name)'를 사용했습니다.") }
    if ($idx -ge 0) {
      $out.division = Parse-Division $wk[$idx]
      if ($idx -gt 0) { $prevDiv = Parse-Division $wk[$idx - 1] } else { $prevDiv = $null }
    } else { [void]$warn.Add("사업부문 엑셀에 'N주차' 시트가 없습니다.") }
    $wb.Close($false)
    # 월초(1주차): 전주 폴더의 이전 달 사업부문 엑셀에서 전주 주차 시트를 찾는다
    if ($out.division -and -not $prevDiv) {
      $pf = $null
      if ($PrevDir) { $pf = Get-ChildItem -LiteralPath $PrevDir -Filter *.xlsx | Where-Object { $_.Name -notlike '~$*' -and $_.Name -like '*실적(사업부문)*' -and $_.FullName -ne $divFile.FullName } | Sort-Object LastWriteTime -Descending | Select-Object -First 1 }
      if ($pf) {
        $wb = $xl.Workbooks.Open($pf.FullName, 0, $true)
        $pw = @(); foreach ($s in $wb.Worksheets) { if ($s.Name -match '\d+\s*주차') { $pw += $s } }
        $psat = $rd.AddDays(-9); $pwn = [math]::Ceiling($psat.Day / 7); $pi = -1
        for ($k = 0; $k -lt $pw.Count; $k++) { if ($pw[$k].Name -match "(^|\D)$pwn\s*주차") { $pi = $k } }
        if ($pi -ge 0) { $prevDiv = Parse-Division $pw[$pi]; $prevDiv.sheet = "$($pf.Name) / $($pw[$pi].Name)" }
        $wb.Close($false)
      }
      if (-not $prevDiv) { [void]$warn.Add("전주 비교 제한: 사업부문 전주 주차 시트를 찾지 못했습니다(월초). 임원회의 전주 시트만 비교합니다.") }
    }
  }
  # ---- 사업부문 통합 파일이 없을 때 (2026-12-13): 담당자 파일 합산 + ERP 실적 파일 보충 ----
  #  · 담당자 파일(주차 시트가 있는 양식): 담당자마다 '자기 실적이 채워진' 파일의 행을 가져온다
  #  · 양식 실적이 없는 담당자: ERP 실적 파일(판매량 kg·농장명·영업그룹)로 실적을 채우고,
  #    실행계획·축종은 지난주 히스토리(history\<회의일-7>\data.json) 기준, 예상 = 실적 ÷ 경과일 × 30
  if (-not $divFile) {
    $sat = $rd.AddDays(-2); $wn = [math]::Ceiling($sat.Day / 7)
    $forms = @(); $erpRows = @()
    foreach ($f in $teamFiles) {
      $wb = $xl.Workbooks.Open($f.FullName, 0, $true)
      $ws = $null; foreach ($s in $wb.Worksheets) { if ($s.Name -match "(^|\D)$wn\s*주차") { $ws = $s } }
      if ($ws) {
        $pp = Parse-Division $ws
        if (@($pp.owners).Count) { $forms += [pscustomobject]@{ file = $f.Name; p = $pp } }
      } else {
        foreach ($s in $wb.Worksheets) {
          $v = Get-Grid $s; $hr = Find-Row $v 0 '판매량'
          if (-not $hr) { continue }
          $cO = Find-Col $v $hr '담당자'; $cG = Find-Col $v $hr '영업그룹'; $cF = Find-Col $v $hr '농장명'; $cQ = Find-Col $v $hr '판매량'; $cS = Find-Col $v $hr '매출액'
          for ($i = $hr + 1; $i -le $v.GetLength(0); $i++) {
            $o = Txt (G $v $i $cO); $fm = Txt (G $v $i $cF)
            if (-not $o -or -not $fm -or $fm -eq '농장명' -or $o -eq '담당자') { continue }
            $q = Num (G $v $i $cQ); if ($null -eq $q) { $q = 0 }
            $erpRows += [pscustomobject]@{ owner = $o; group = (Txt (G $v $i $cG)); farm = $fm; ton = [math]::Round($q / 1000, 3); sales = (Num (G $v $i $cS)); file = $f.Name }
          }
        }
      }
      $wb.Close($false)
    }
    if ($forms.Count) {
      $base = ($forms | Sort-Object { @($_.p.owners | Where-Object { $_.species -eq '합계' }).Count } -Descending | Select-Object -First 1).p
      $ownerNames = @($base.owners | Where-Object { $_.species -eq '합계' } | ForEach-Object { $_.owner })
      $mOwners = @(); $mAcc = @(); $mNb = @(); $noData = @()
      foreach ($on in $ownerNames) {
        $best = $null; $bestA = 0
        foreach ($fx in $forms) {
          $tt = $fx.p.owners | Where-Object { $_.owner -eq $on -and $_.species -eq '합계' } | Select-Object -First 1
          if ($tt -and $null -ne $tt.actual -and $tt.actual -gt $bestA) { $bestA = $tt.actual; $best = $fx }
        }
        $src = $(if ($best) { $best.p } else { $base })
        if (-not $best) { $noData += $on }
        $mOwners += @($src.owners | Where-Object { $_.owner -eq $on })
        $mAcc += @($src.accounts | Where-Object { $_.owner -eq $on })
        $mNb += @($src.new_biz | Where-Object { $_.owner -eq $on })
      }
      # 지난주 히스토리 (계획 참고 + 전주 비교)
      $histDiv = $null
      $hp = Join-Path $PSScriptRoot ("..\history\" + $rd.AddDays(-7).ToString('yyyyMMdd') + "\data.json")
      if (Test-Path -LiteralPath $hp) { $histDiv = (Get-Content -LiteralPath $hp -Raw -Encoding UTF8 | ConvertFrom-Json).division }
      $ed = $base.elapsed_days
      foreach ($on in $noData) {
        $rows = @($erpRows | Where-Object { (Norm $_.owner) -eq (Norm $on) })
        if (-not $rows.Count) { [void]$warn.Add("$on 실적 없음: 담당자 파일·ERP 파일 모두에서 찾지 못함 (실행계획만 표시)"); continue }
        if (-not $histDiv) { [void]$warn.Add("$on 실적은 ERP 파일에 있으나 지난주 히스토리가 없어 거래처 매칭 불가"); continue }
        $pAcc = @($histDiv.accounts | Where-Object { $_.owner -eq $on })
        $sum = @{}; foreach ($a in $pAcc) { $sum[$a.account] = 0.0 }
        $left = @()
        foreach ($x in $rows) {
          $hit = $pAcc | Where-Object { (Norm $_.account) -eq (Norm $x.farm) -or (Norm ($_.account -replace '\(.*$', '')) -eq (Norm ($x.farm -replace '\(.*$', '')) } | Select-Object -First 1
          if ($hit) { $sum[$hit.account] += $x.ton } else { $left += $x }
        }
        $left2 = @()
        foreach ($x in $left) {
          $hit = $pAcc | Where-Object { (Norm $_.account) -eq (Norm $x.group) } | Select-Object -First 1
          if ($hit) { $sum[$hit.account] += $x.ton } else { $left2 += $x }
        }
        $newAcc = @()
        foreach ($a in $pAcc) {
          $act = [math]::Round($sum[$a.account], 3); $fc = $(if ($ed) { [math]::Round($act / $ed * [DateTime]::DaysInMonth($sat.Year, $sat.Month), 3) } else { $null })
          $newAcc += [pscustomobject][ordered]@{ team = $a.team; owner = $on; species = $a.species; account = $a.account; prev = $a.prev; plan = $a.plan; actual = $act; forecast = $fc; diff = $(if ($null -ne $a.plan -and $null -ne $fc) { [math]::Round($fc - $a.plan, 3) } else { $null }); note = '' }
        }
        foreach ($x in ($left2 | Where-Object { $_.ton -gt 0 })) {
          $fc = $(if ($ed) { [math]::Round($x.ton / $ed * [DateTime]::DaysInMonth($sat.Year, $sat.Month), 3) } else { $null })
          $newAcc += [pscustomobject][ordered]@{ team = ''; owner = $on; species = ''; account = $x.farm; prev = $null; plan = $null; actual = $x.ton; forecast = $fc; diff = $null; note = '' }
          [void]$warn.Add(("ERP 농장 '{0}'({1:N1}톤)이 지난주 {2} 거래처와 매칭되지 않아 신규로 표시" -f $x.farm, $x.ton, $on))
        }
        $team0 = ($mOwners | Where-Object { $_.owner -eq $on } | Select-Object -First 1).team
        $newOwn = @()
        foreach ($ho in @($histDiv.owners | Where-Object { $_.owner -eq $on })) {
          $grp = $(if ($ho.species -eq '합계') { $newAcc } else { @($newAcc | Where-Object { (Norm $_.species) -eq (Norm $ho.species) }) })
          $act = [math]::Round(($grp | Measure-Object actual -Sum).Sum + 0, 3); $fc = [math]::Round(($grp | Measure-Object forecast -Sum).Sum + 0, 3)
          $newOwn += [pscustomobject][ordered]@{ team = $team0; owner = $on; species = $ho.species; biz_plan = $ho.biz_plan; plan = $ho.plan; actual = $act; forecast = $fc }
        }
        $mOwners = @($mOwners | Where-Object { $_.owner -ne $on }) + $newOwn
        $mAcc = @($mAcc | Where-Object { $_.owner -ne $on }) + $newAcc
        [void]$warn.Add(("참고: {0} 실적은 ERP 파일({1}, 판매량 {2:N0}톤), 실행계획은 지난주 자료 기준" -f $on, $rows[0].file, (($rows | Measure-Object ton -Sum).Sum)))
      }
      # 담당자 순서 유지
      $ordered = @(); foreach ($on in $ownerNames) { $ordered += @($mOwners | Where-Object { $_.owner -eq $on }) }
      $tot = @($ordered | Where-Object { $_.species -eq '합계' })
      $out.division = [pscustomobject][ordered]@{
        sheet = "$($base.sheet) (담당자 파일 합산)"; title = $base.title; as_of = $base.as_of; elapsed_days = $base.elapsed_days; prev_label = $base.prev_label
        owners = $ordered
        total = [pscustomobject][ordered]@{ biz_plan = [math]::Round(($tot | Measure-Object biz_plan -Sum).Sum, 3); plan = [math]::Round(($tot | Measure-Object plan -Sum).Sum, 3); actual = [math]::Round(($tot | Measure-Object actual -Sum).Sum, 3); forecast = [math]::Round(($tot | Measure-Object forecast -Sum).Sum, 3) }
        accounts = $mAcc; new_biz = $mNb
      }
      $warn.Remove("'주간단위실적(사업부문)' 엑셀을 찾지 못했습니다.")
      [void]$warn.Add(("참고: 사업부문 통합 파일 없음 — 담당자 파일 {0}개 합산" -f $forms.Count))

      # ---- (2026-12-13) 사업부문 ERP 실적 + 12월 계획 파일이 있으면: 실적 = ERP, 계획·축종 = 계획 파일 ----
      #  · ERP 파일: '판매량' 열이 있고 담당자 3명 이상을 담은 파일(사업부문 전체). 판매량 kg → 톤
      #  · 계획 파일: 주차 시트가 있고 실적이 모두 0인 양식(예: '12월_주간단위실적_수정v2') — 담당자·거래처 실행계획이 들어 있음
      #  · 거래처 메모·신규활동: 담당자 본인 양식(위 합산 결과)에서 가져옴
      $erpWide = @($erpRows | Group-Object file | Where-Object { @($_.Group | Select-Object -ExpandProperty owner -Unique).Count -ge 3 } | Sort-Object Count -Descending | Select-Object -First 1)
      $planForm = $forms | Where-Object { (($_.p.owners | Where-Object { $_.species -eq '합계' } | Measure-Object actual -Sum).Sum + 0) -eq 0 } | Sort-Object { @($_.p.accounts).Count } -Descending | Select-Object -First 1
      if ($erpWide.Count -and $planForm) {
        $eRows = @($erpWide[0].Group); $pd = $planForm.p; $ed = $base.elapsed_days
        $acc2 = @(); $usedRow = @{}
        $keyOf = { param($s) Norm ("$s" -replace '\(.*$', '') }
        foreach ($a in @($pd.accounts)) {
          $acc2 += [pscustomobject][ordered]@{ team = $a.team; owner = $a.owner; species = $a.species; account = $a.account; prev = $a.prev; plan = $a.plan; actual = 0.0; forecast = $null; diff = $null; note = '' }
        }
        # 1차: 거래처명 완전 일치 (같은 담당자)
        $exactHit = @{}   # ERP에 같은 이름 행이 있는 거래처 → 괄호 앞 이름으로 다른 농장을 끌어오지 않음
        foreach ($x in $eRows) {
          $hit = $acc2 | Where-Object { $_.owner -eq $x.owner -and (Norm $_.account) -eq (Norm $x.farm) } | Select-Object -First 1
          if ($hit) { $hit.actual = [math]::Round($hit.actual + $x.ton, 3); $usedRow["$($x.owner)|$($x.farm)"] = $true; $exactHit["$($hit.owner)|$($hit.account)"] = $true }
        }
        # 1.5차: 괄호 앞 이름 일치 — 같은 담당자 안에서 그 이름의 거래처가 하나뿐일 때만 (예: 'A농장(B_육성사)' → 'A농장(B)')
        foreach ($x in $eRows) {
          if ($usedRow.ContainsKey("$($x.owner)|$($x.farm)")) { continue }
          $cand = @($acc2 | Where-Object { $_.owner -eq $x.owner -and (& $keyOf $_.account) -eq (& $keyOf $x.farm) -and -not $exactHit.ContainsKey("$($_.owner)|$($_.account)") })
          if ($cand.Count -eq 1) { $cand[0].actual = [math]::Round($cand[0].actual + $x.ton, 3); $usedRow["$($x.owner)|$($x.farm)"] = $true }
        }
        # 2차: 영업그룹 이름 = 거래처 이름 (예: ERP 농장 '가'·'나'의 영업그룹 'X' → 계획 거래처 'X')
        foreach ($x in $eRows) {
          if ($usedRow.ContainsKey("$($x.owner)|$($x.farm)") -or -not $x.group) { continue }
          $hit = $acc2 | Where-Object { $_.owner -eq $x.owner -and (Norm $_.account) -eq (Norm $x.group) -and -not $exactHit.ContainsKey("$($_.owner)|$($_.account)") } | Select-Object -First 1
          if ($hit) { $hit.actual = [math]::Round($hit.actual + $x.ton, 3); $usedRow["$($x.owner)|$($x.farm)"] = $true }
        }
        # 3차: 계획에 없는 ERP 농장(판매량 있음) → 신규로 추가
        foreach ($x in $eRows) {
          if ($usedRow.ContainsKey("$($x.owner)|$($x.farm)") -or $x.ton -le 0) { continue }
          $acc2 += [pscustomobject][ordered]@{ team = ''; owner = $x.owner; species = ''; account = $x.farm; prev = $null; plan = $null; actual = $x.ton; forecast = $null; diff = $null; note = '' }
          [void]$warn.Add(("참고: ERP 농장 '{0}'({1}, {2:N1}톤)이 계획 파일에 없어 계획 없이 표시" -f $x.farm, $x.owner, $x.ton))
        }
        foreach ($a in $acc2) {
          $a.forecast = $(if ($ed) { [math]::Round($a.actual / $ed * [DateTime]::DaysInMonth($sat.Year, $sat.Month), 3) } else { $null })
          $a.diff = $(if ($null -ne $a.plan -and $null -ne $a.forecast) { [math]::Round($a.forecast - $a.plan, 3) } else { $null })
          $m = $mAcc | Where-Object { $_.owner -eq $a.owner -and (Norm $_.account) -eq (Norm $a.account) -and $_.note } | Select-Object -First 1
          if (-not $m) { $m = $mAcc | Where-Object { (& $keyOf $_.account) -eq (& $keyOf $a.account) -and $_.note } | Select-Object -First 1 }
          if ($m) { $a.note = $m.note }
        }
        $own2 = @()
        foreach ($o in @($pd.owners)) {
          $grp = $(if ($o.species -eq '합계') { @($acc2 | Where-Object { $_.owner -eq $o.owner }) } else { @($acc2 | Where-Object { $_.owner -eq $o.owner -and (Norm $_.species) -eq (Norm $o.species) }) })
          $own2 += [pscustomobject][ordered]@{ team = $o.team; owner = $o.owner; species = $o.species; biz_plan = $o.biz_plan; plan = $o.plan; actual = [math]::Round(($grp | Measure-Object actual -Sum).Sum + 0, 3); forecast = [math]::Round(($grp | Measure-Object forecast -Sum).Sum + 0, 3) }
        }
        $tot2 = @($own2 | Where-Object { $_.species -eq '합계' })
        $out.division = [pscustomobject][ordered]@{
          sheet = "$($pd.sheet) (실적 ERP·계획 파일)"; title = $base.title; as_of = $base.as_of; elapsed_days = $ed; prev_label = $pd.prev_label
          owners = $own2
          total = [pscustomobject][ordered]@{ biz_plan = [math]::Round(($tot2 | Measure-Object biz_plan -Sum).Sum, 3); plan = [math]::Round(($tot2 | Measure-Object plan -Sum).Sum, 3); actual = [math]::Round(($tot2 | Measure-Object actual -Sum).Sum, 3); forecast = [math]::Round(($tot2 | Measure-Object forecast -Sum).Sum, 3) }
          accounts = $acc2; new_biz = $mNb
        }
        # 합산 방식 안내는 ERP 방식 안내로 교체
        foreach ($w in @($warn | Where-Object { "$_" -like '참고: 사업부문 통합 파일 없음*' -or "$_" -like '참고: * 실적은 ERP 파일(*' -or "$_" -like 'ERP 농장 *지난주*' -or "$_" -like '* 실적 없음: *' })) { $warn.Remove($w) }
        $eSum = ($eRows | Measure-Object ton -Sum).Sum
        [void]$warn.Add(("참고: 사업부문 실적은 ERP({0}, 판매량 {1:N0}톤), 실행계획은 '{2}' 기준" -f $erpWide[0].Name, $eSum, $planForm.file))
      }
      if ($histDiv) { $prevDiv = $histDiv; $prevDiv | Add-Member -NotePropertyName sheet -NotePropertyValue ("지난주 보고본(history " + $rd.AddDays(-7).ToString('yyyyMMdd') + ")") -Force }
    }
  }
  # 보정 적용 (이번 주 / 전주 각각 해당 달 기준)
  $corrCur = Read-Corrections @((Join-Path $RootDir '보정.csv'), $(if ($UsedWeekDir) { Join-Path $DataDir '보정.csv' } else { $null }))
  $corrPrev = Read-Corrections @((Join-Path $RootDir '보정.csv'), $(if ($PrevDir -and $PrevDir -ne $RootDir) { Join-Path $PrevDir '보정.csv' } else { $null }))
  $out.corrections = @(Apply-Corrections $out.division $rd.AddDays(-2).ToString('yyyy-MM') $corrCur)
  [void](Apply-Corrections $prevDiv $rd.AddDays(-9).ToString('yyyy-MM') $corrPrev -Quiet)   # 전주는 비교용 — 못 찾아도 경고하지 않음(담당자 이관 등)
  Normalize-Forecast $out.division; Normalize-Forecast $prevDiv   # 예상 = 실적 ÷ 경과일 × 그 달 일수 (전주도 같은 산식으로 맞춰 비교)
  if ($out.corrections.Count) { [void]$warn.Add(("참고: 보정 {0}건 적용 ({1})" -f $out.corrections.Count, (($out.corrections | ForEach-Object { "$($_.account) $($_.field) $($_.from)→$($_.to)" }) -join ', '))) }
  foreach ($f in $teamFiles) {
    $wb = $xl.Workbooks.Open($f.FullName, 0, $true)
    foreach ($s in $wb.Worksheets) {
      if ($s.Name -like '*특이*') {
        $v = Get-Grid $s; $texts = @()
        for ($i = 1; $i -le $v.GetLength(0); $i++) { for ($j = 1; $j -le $v.GetLength(1); $j++) { $t = Txt (G $v $i $j); if ($t.Length -ge 15 -and $texts -notcontains $t) { $texts += $t } } }
        if ($texts.Count) { $out.team_notes += [pscustomobject][ordered]@{ file = $f.Name; sheet = $s.Name; texts = $texts } }
      }
    }
    $wb.Close($false)
  }
}
finally {
  $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl); [GC]::Collect()
}

# 교차검증: 사업부문 합계 예상 vs 임원회의 소계 예상
if ($out.exec -and $out.division -and $out.division.total) {
  $sub = $out.exec.species | Where-Object { $_.name -eq '소계' } | Select-Object -First 1
  $a = $sub.volume.forecast; $b = $out.division.total.forecast
  if ($a -and $b -and [math]::Abs($a - $b) / $a -gt 0.003) {
    [void]$warn.Add(("참고: 물량은 임원회의 기준 {0:N0}톤 적용 (사업부문 합계 {1:N0}톤, 차 {2:N0}톤)" -f $a, $b, ($a - $b)))
  }
}

# ---------- 전주 대비 (WoW) ----------
function Sub-Of($e) { if ($e) { $e.species | Where-Object { $_.name -eq '소계' } | Select-Object -First 1 } }
function Dlt($a, $b) { if ($null -ne $a -and $null -ne $b) { return [math]::Round($a - $b, 3) }; return $null }
if ($prevExec) {
  $c = Sub-Of $out.exec; $p = Sub-Of $prevExec
  $sp = @()
  foreach ($r in $out.exec.species) {
    $q = $prevExec.species | Where-Object { $_.name -eq $r.name } | Select-Object -First 1
    $sp += [pscustomobject][ordered]@{ name = $r.name; vol_prev = $q.volume.forecast; vol_chg = (Dlt $r.volume.forecast $q.volume.forecast); sales_chg = (Dlt $r.sales.forecast $q.sales.forecast); price_chg = (Dlt $r.price.forecast $q.price.forecast) }
  }
  $curCats = @($out.exec.issues | ForEach-Object { Norm $_.category }); $preCats = @($prevExec.issues | ForEach-Object { Norm $_.category })
  $wow = [ordered]@{
    prev_exec_sheet = $prevExec.sheet
    vol_prev = $p.volume.forecast; vol_chg = (Dlt $c.volume.forecast $p.volume.forecast)
    sales_prev = $p.sales.forecast; sales_chg = (Dlt $c.sales.forecast $p.sales.forecast)
    price_prev = $p.price.forecast; price_chg = (Dlt $c.price.forecast $p.price.forecast)
    species = $sp
    issues_new = @($out.exec.issues | Where-Object { $preCats -notcontains (Norm $_.category) } | ForEach-Object { $_.category })
    issues_gone = @($prevExec.issues | Where-Object { $curCats -notcontains (Norm $_.category) } | ForEach-Object { $_.category })
    prev_issues = @($prevExec.issues)
    prev_div_sheet = $null; owners = @(); accounts_all = @(); accounts_up = @(); accounts_down = @(); accounts_new = @(); accounts_gone = @()
  }
  if ($prevDiv -and $out.division) {
    $wow.prev_div_sheet = $prevDiv.sheet
    foreach ($o in ($out.division.owners | Where-Object { $_.species -eq '합계' })) {
      $q = $prevDiv.owners | Where-Object { $_.species -eq '합계' -and $_.owner -eq $o.owner } | Select-Object -First 1
      $pp = $(if ($q -and $q.plan) { [math]::Round($q.forecast / $q.plan * 100, 1) } else { $null })
      $wow.owners += [pscustomobject][ordered]@{ owner = $o.owner; fc_prev = $q.forecast; fc_chg = (Dlt $o.forecast $q.forecast); pct_prev = $pp }
    }
    $pm = @{}; foreach ($a in $prevDiv.accounts) { $pm[$a.owner + '|' + $a.account] = $a }
    $cm = @{}; foreach ($a in $out.division.accounts) { $cm[$a.owner + '|' + $a.account] = $a }
    $chg = @()
    foreach ($k in $cm.Keys) {
      $a = $cm[$k]
      if ($pm.ContainsKey($k)) { $d = Dlt $a.forecast $pm[$k].forecast; if ($null -ne $d) { $chg += [pscustomobject][ordered]@{ owner = $a.owner; account = $a.account; fc_prev = $pm[$k].forecast; fc = $a.forecast; chg = $d } } }
      elseif ($a.forecast) { $wow.accounts_new += "$($a.account)($($a.owner))" }
    }
    foreach ($k in $pm.Keys) { if (-not $cm.ContainsKey($k) -and $pm[$k].forecast) { $wow.accounts_gone += "$($pm[$k].account)($($pm[$k].owner))" } }
    $wow.accounts_all = @($chg)
    $wow.accounts_up = @($chg | Sort-Object chg -Descending | Select-Object -First 5)
    $wow.accounts_down = @($chg | Sort-Object chg | Select-Object -First 5)
  }
  $out.wow = [pscustomobject]$wow
}
$out.warnings = @($warn)

$dir = Split-Path $OutJson -Parent; if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Force $dir | Out-Null }
$json = [pscustomobject]$out | ConvertTo-Json -Depth 12
[IO.File]::WriteAllText($OutJson, $json, (New-Object Text.UTF8Encoding $true))
Write-Output "OK data.json -> $OutJson (report_date=$($out.report_date), warnings=$($warn.Count))"
