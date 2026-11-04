#!/bin/sh
set -e
# 1단계: 최신 코드를 받은 뒤, 받아 온 새 entrypoint로 다시 시작
# (실행 중인 스크립트는 pull 전 버전이라 새 설치 단계가 빠질 수 있음)
# 컨테이너 안의 코드는 항상 GitHub master와 똑같이 맞춘다 (fetch + reset --hard).
# git pull은 파일 권한 변경 같은 로컬 차이 때문에 멈출 수 있어 쓰지 않는다.
if [ "$1" != "--pulled" ]; then
    echo "[PLC Bot] GitHub에서 최신 코드 받는 중..."
    git config core.fileMode false 2>/dev/null || true
    if git fetch origin master 2>&1; then
        git reset --hard FETCH_HEAD 2>&1 || echo "[PLC Bot] 코드 갱신 실패, 기존 버전으로 실행"
    else
        echo "[PLC Bot] git fetch 실패, 기존 버전으로 실행"
    fi
    exec /bin/sh docker/entrypoint.sh --pulled
fi

# 2단계: 설치·설정 후 봇 실행
pip install -q --no-cache-dir -r requirements.txt 2>&1 || echo "[PLC Bot] 패키지 설치 확인 실패"
cp "표지.png" cover.png 2>/dev/null || true

# 미리보기용 실제 글꼴: upload_fonts.ps1이 NAS data/fonts 에 올린 파일을 설치
if [ -d /app/data/fonts ]; then
    mkdir -p /usr/local/share/fonts/plc
    cp -f /app/data/fonts/* /usr/local/share/fonts/plc/ 2>/dev/null || true
    echo "[PLC Bot] extra fonts: $(ls /usr/local/share/fonts/plc 2>/dev/null | wc -l) files"
fi
if [ -f docker/fonts.conf ]; then
    cp docker/fonts.conf /etc/fonts/local.conf 2>/dev/null || true
fi
fc-cache -f >/dev/null 2>&1 || true

command -v soffice >/dev/null 2>&1 || echo "[PLC Bot] LibreOffice 없음 → 비교 이미지 없이 동작 (deploy_nas.ps1 재실행 필요)"
echo "[PLC Bot] 봇 시작..."
exec python telegram_bot.py
