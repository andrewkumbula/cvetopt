#!/bin/bash
# Выкладка сайта ЦветОпт: SITE_SSH="-i ключ root@сервер" deploy/site/deploy.sh
# Перед заменой сверяет md5 с прошлой выкладкой и оставляет бэкап /opt/cvetopt.bak-<дата>.
set -euo pipefail
: "${SITE_SSH:?нужен SITE_SSH}"
cd "$(dirname "$0")/../.."
work=$(mktemp -d); trap 'rm -rf "$work"' EXIT
mkdir -p "$work/app/cvetopt/claims"
cp src/cvetopt/__init__.py "$work/app/cvetopt/"
for f in __init__.py __main__.py store.py server.py {home,page}.html; do cp "src/cvetopt/claims/$f" "$work/app/cvetopt/claims/"; done
cp deploy/site/{cvetoptctl,enable-https.sh} "$work/"
uv export --frozen --no-emit-project --no-hashes -q > "$work/constraints.txt"
uv pip install -q --target "$work/lib" --python-version 3.14 --python-platform x86_64-manylinux_2_28 \
  --only-binary :all: -c "$work/constraints.txt" fastapi uvicorn
rm "$work/constraints.txt"
(cd "$work" && find . -type f ! -name MANIFEST.md5 -print0 | sort -z | xargs -0 md5 -r | sed -E 's/^([0-9a-f]{32}) /\1  /' > MANIFEST.md5)
COPYFILE_DISABLE=1 tar czf - --no-xattrs -C "$work" . | ssh $SITE_SSH '
set -e
rm -rf /opt/cvetopt.new; mkdir /opt/cvetopt.new; tar xzf - --no-same-owner -C /opt/cvetopt.new
cd /opt/cvetopt.new; md5sum -c --quiet MANIFEST.md5
chmod -R u=rwX,go=rX /opt/cvetopt.new; chmod 755 cvetoptctl enable-https.sh
python3 -m compileall -q app lib
if [ -d /opt/cvetopt ]; then
  cd /opt/cvetopt
  md5sum -c --quiet MANIFEST.md5 || { echo "На сервере файлы менялись мимо выкладки — остановился"; exit 1; }
  mv /opt/cvetopt "/opt/cvetopt.bak-$(date +%F-%H%M%S)"
fi
mv /opt/cvetopt.new /opt/cvetopt; cd /
if systemctl is-enabled -q cvetopt 2>/dev/null; then
  systemctl restart cvetopt
  for i in $(seq 20); do curl -s -o /dev/null http://127.0.0.1:9462/ && break; sleep 1; done; echo "запуск: $i с"
  curl -s -o /dev/null -w "сайт отвечает %{http_code} (без входа должно быть 401)\n" http://127.0.0.1:9462/
fi'
