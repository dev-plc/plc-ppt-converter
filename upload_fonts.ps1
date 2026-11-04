# 미리보기용 글꼴 업로드 (PowerShell: .\upload_fonts.ps1)
# PC에 설치된 국립박물관문화재단클래식·Noto Sans KR·고운바탕 글꼴을 NAS로 보내
# 텔레그램 비교 이미지도 실제 글꼴로 그리게 합니다.
# 글꼴 파일은 GitHub에 올리지 않고 NAS(data/fonts)에만 저장합니다.
# 글꼴이 PC 기본 위치에 없으면 프로젝트 폴더에 fonts 폴더를 만들고 파일을 넣으세요.

$NAS_USER = "plc_admin"
# NAS 주소: 시놀로지 DDNS (공인 IP가 바뀌어도 따라감). 다른 주소를 쓰려면 $env:NAS_HOST 지정
$NAS_HOST = if ($env:NAS_HOST) { $env:NAS_HOST } else { "plcnas01.synology.me" }
$NAS_DIR  = "/volume1/docker/plc-ppt-bot"
$SSH_KEY  = "$env:USERPROFILE\.ssh\id_ed25519"

function Fail($msg) { Write-Host "실패: $msg" -ForegroundColor Red; exit 1 }
function nas-ssh($cmd) {
    & ssh -i $SSH_KEY -o ConnectTimeout=15 "${NAS_USER}@${NAS_HOST}" $cmd
    if ($LASTEXITCODE -ne 0) { Fail "NAS 명령 실패 (종료 코드 $LASTEXITCODE): $cmd" }
}
function nas-scp($src, $dst) {
    & scp -O -i $SSH_KEY -o ConnectTimeout=15 $src "${NAS_USER}@${NAS_HOST}:$dst"
    if ($LASTEXITCODE -ne 0) { Fail "파일 전송 실패: $src" }
}

# ── 접속 확인 (실패하면 여기서 멈춤) ───────────────────────────────────────────
if (-not (Test-Path $SSH_KEY)) {
    Fail "SSH 키가 없습니다: $SSH_KEY`n      이 PC/계정에서 처음이면 NAS_SETUP.md 3장대로 키를 만들고 NAS에 등록하세요."
}
& ssh -i $SSH_KEY -o ConnectTimeout=15 -o BatchMode=yes "${NAS_USER}@${NAS_HOST}" "echo ok" | Out-Null
if ($LASTEXITCODE -ne 0) {
    Fail "NAS(${NAS_HOST}:22)에 SSH로 접속할 수 없습니다. 네트워크·방화벽·키 등록을 확인하세요."
}

# ── PC에서 글꼴 찾기 ───────────────────────────────────────────────────────────
$dirs = @(
    "$env:LOCALAPPDATA\Microsoft\Windows\Fonts",
    "$env:WINDIR\Fonts",
    (Join-Path $PSScriptRoot "fonts")
)
$patterns = @("국립박물관문화재단클래식*", "NotoSansKR*", "Noto Sans KR*", "GowunBatang*", "Gowun Batang*")
$found = @()
foreach ($d in $dirs) {
    if (-not (Test-Path $d)) { continue }
    foreach ($p in $patterns) {
        $found += Get-ChildItem -Path $d -Filter $p -File -ErrorAction SilentlyContinue |
                  Where-Object { $_.Extension -match '^\.(otf|ttf|ttc)$' }
    }
}
$found = @($found | Sort-Object FullName -Unique)
if ($found.Count -eq 0) {
    Fail "PC에서 글꼴 파일을 찾지 못했습니다. 프로젝트 폴더에 fonts 폴더를 만들고 글꼴 파일(.otf/.ttf)을 넣은 뒤 다시 실행하세요."
}
Write-Host "찾은 글꼴 $($found.Count)개:" -ForegroundColor Cyan
$found | ForEach-Object { Write-Host "  $($_.Name)" }

# ── NAS로 전송 ────────────────────────────────────────────────────────────────
nas-ssh "rm -rf ${NAS_DIR}/data/fonts && mkdir -p ${NAS_DIR}/data/fonts"
$i = 0
foreach ($f in $found) {
    $i++
    # 한글 파일명은 전송 중 깨질 수 있어 ASCII 이름으로 보낸다 (글꼴 이름은 파일 안에 들어 있음)
    $tmp = Join-Path $env:TEMP ("plcfont_{0:D2}{1}" -f $i, $f.Extension.ToLower())
    Copy-Item $f.FullName $tmp -Force
    nas-scp $tmp "${NAS_DIR}/data/fonts/$(Split-Path $tmp -Leaf)"
    Remove-Item $tmp
}

Write-Host "컨테이너 재시작 (글꼴 설치)..." -ForegroundColor Cyan
nas-ssh "sudo /usr/local/bin/docker restart plc-ppt-bot"
Start-Sleep -Seconds 30
nas-ssh "sudo /usr/local/bin/docker logs plc-ppt-bot --tail 40 2>&1 | grep 'extra fonts' | tail -1"
Write-Host "완료! 이제 텔레그램 비교 이미지도 실제 글꼴로 그려집니다." -ForegroundColor Green
