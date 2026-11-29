<#
  임원회의 대시보드 - HTML 렌더러
  data.json(+ insights.json) 을 template.html 에 주입하여 <OutDir>\yyyyMMdd.html 저장
  같은 이름 파일이 이미 있으면 yyyyMMdd_prev.html 로 백업 후 저장
#>
param(
  [string]$DataJson = (Join-Path $env:TEMP 'exec-meeting\data.json'),
  [string]$InsightsJson = (Join-Path $env:TEMP 'exec-meeting\insights.json'),
  [string]$Template = (Join-Path $PSScriptRoot '..\assets\template.html'),
  [string]$OutDir = '',
  [string]$Suffix = '',
  [switch]$NoHistory
)
$ErrorActionPreference = 'Stop'
$data = Get-Content -LiteralPath $DataJson -Raw -Encoding UTF8 | ConvertFrom-Json
$ins = $null
if (Test-Path -LiteralPath $InsightsJson) { $ins = Get-Content -LiteralPath $InsightsJson -Raw -Encoding UTF8 | ConvertFrom-Json }
else { Write-Warning "insights.json 없음 - 자동 요약(데이터 기반)으로만 렌더링합니다." }
if (-not $OutDir) { $OutDir = $data.data_dir }

$payload = [pscustomobject]@{ data = $data; insights = $ins } | ConvertTo-Json -Depth 14 -Compress
$payload = $payload.Replace('</', '<\/')
$html = (Get-Content -LiteralPath $Template -Raw -Encoding UTF8).Replace('__PAYLOAD__', $payload)

$out = Join-Path $OutDir ($data.report_date + $Suffix + '.html')
if (Test-Path -LiteralPath $out) { Copy-Item -LiteralPath $out -Destination (Join-Path $OutDir ($data.report_date + $Suffix + '_prev.html')) -Force }
[IO.File]::WriteAllText($out, $html, (New-Object Text.UTF8Encoding $false))

# 주간 히스토리 보관 (다음 주 전주 비교·안건 후속 추적용)
if (-not $NoHistory -and -not $Suffix) {
  $h = Join-Path $PSScriptRoot ("..\history\" + $data.report_date)
  New-Item -ItemType Directory -Force $h | Out-Null
  Copy-Item -LiteralPath $DataJson -Destination (Join-Path $h 'data.json') -Force
  if (Test-Path -LiteralPath $InsightsJson) { Copy-Item -LiteralPath $InsightsJson -Destination (Join-Path $h 'insights.json') -Force }
}
Write-Output "OK report -> $out ($([math]::Round((Get-Item -LiteralPath $out).Length/1KB,1)) KB)"
