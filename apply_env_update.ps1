param(
    [Parameter(Mandatory = $true)][string]$Build
)
# 환경설정 저장/불러오기 + 화면 설정 수정본을 build 폴더에 적용한다. (프로그램을 완전히 종료한 상태에서 실행)
$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$files = @('data\env_store.py', 'ui\ui_env_tab.py', 'ui\ui_main.py', 'config\specs.py')

if (-not (Test-Path -LiteralPath $Build)) {
    Write-Host "빌드 폴더를 찾을 수 없습니다: $Build"
    exit 1
}
foreach ($f in $files) {
    $dst = Join-Path $Build $f
    if (-not (Test-Path -LiteralPath $dst)) {
        Write-Host "이 폴더에는 $f 파일이 없습니다. 올바른 빌드 폴더(build-119)인지 확인하세요: $Build"
        exit 1
    }
}
$stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
foreach ($f in $files) {
    $src = Join-Path $here $f
    $dst = Join-Path $Build $f
    Copy-Item -LiteralPath $dst -Destination ($dst + '.before_envfix_' + $stamp)
    Copy-Item -LiteralPath $src -Destination $dst -Force
    Write-Host ('[적용] ' + $f + '  (원본 보관: ' + $f + '.before_envfix_' + $stamp + ')')
}
$check = Select-String -LiteralPath (Join-Path $Build 'data\env_store.py'), (Join-Path $Build 'ui\ui_main.py') -Pattern 'applied_paths', 'take_paths_changed' -Encoding UTF8
if ($check) { Write-Host '확인: 환경설정 새 코드가 들어갔습니다.' } else { Write-Host '경고: 환경설정 새 코드를 찾지 못했습니다. 파일을 다시 확인하세요.' }
$chk2 = Select-String -LiteralPath (Join-Path $Build 'config\specs.py') -Pattern "'통합 출력'", "PIN_KM_T6" -Encoding UTF8
if ($chk2) { Write-Host '확인: specs.py 에 통합 출력 단추와 6단계 항목이 들어갔습니다.' } else { Write-Host '경고: specs.py 를 확인하세요.' }
$pin = Get-ChildItem -LiteralPath $Build -Recurse -Filter ui_pin.py -File | Where-Object { $_.FullName -notmatch '_backup' } | Select-String -Pattern '_KM_LEVEL_COUNT = 6' -Encoding UTF8
if ($pin) { Write-Host '확인: ui_pin.py 가 6단계를 지원합니다.' } else { Write-Host '안내: ui_pin.py 에서 6단계 지원 표시(_KM_LEVEL_COUNT = 6)를 찾지 못했습니다. 5·6단계 색이 구간 조회 창에 안 나오면 ui_pin.py 를 올려 주세요.' }
