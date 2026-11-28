#!/usr/bin/env bash
# 코드 올리기 + 기존 웹앱 주소에 새 버전 배포를 한 번에.
# 사용법: 다시 폴더에서  ./deploy.sh   (또는  bash deploy.sh)
set -e
DEPLOY_ID="AKfycbyPTystGY5NtJ3zf8iiDHmhRYHW5jdBD6gO-7SfiSuFvVt9eqp8BUP4PX63by6_b5Xf"
MSG="update $(date '+%Y-%m-%d %H:%M')"

clasp push --force

# clasp 버전에 따라 명령 이름이 달라서 둘 다 시도
if clasp update-deployment --help >/dev/null 2>&1; then
  clasp update-deployment "$DEPLOY_ID" --description "$MSG"
else
  clasp deploy --deploymentId "$DEPLOY_ID" --description "$MSG"
fi

echo "완료: https://script.google.com/macros/s/$DEPLOY_ID/exec"
