#!/bin/bash
# v7.758: автодеплой бекенду CRM через clasp — без буфера й ручного копіювання.
#   1) тести (predeploy.sh, без буфера); 2) clasp push у проєкт CRM; 3) нова версія з описом vX;
#   4) ТОЙ САМИЙ deployment (URL не змінюється): clasp deploy -i <id> -V <версія>; 5) ping ×2 — версія має збігтися, інакше повтор.
# Робоча тека clasp — поза git (~/.mkids-clasp/crm, там .clasp.json зі scriptId). Перший запуск: bash deploy.sh --init <scriptId>
set -e
DIR="$(cd "$(dirname "$0")" && pwd)"; F="$DIR/crm_script.js"
W="$HOME/.mkids-clasp/crm"
DEPLOY_ID="AKfycbyTSUVlaN4-PpXe47zCSmhVs0Qxy1FDXG_XsB4zcKNpqBxdhDtS9ibM4YFGkGjmPQDFWQ"
EXEC="https://script.google.com/macros/s/$DEPLOY_ID/exec"
if [ "$1" = "--init" ]; then
  [ -n "$2" ] || { echo "✗ потрібен scriptId: bash deploy.sh --init <scriptId>"; exit 1; }
  mkdir -p "$W"; cd "$W"; printf '{"scriptId":"%s","rootDir":"."}\n' "$2" > .clasp.json
  clasp pull > /dev/null && echo "✓ проєкт прив'язано: $(ls | tr '\n' ' ')"; exit 0
fi
[ -f "$W/.clasp.json" ] || { echo "✗ проєкт не прив'язано — bash deploy.sh --init <scriptId>"; exit 1; }
NOCOPY=1 bash "$DIR/predeploy.sh" | tail -1
VER=$(grep -m1 -o "pong v[0-9.]*" "$F" | sed 's/pong //')
cd "$W"
clasp pull > /dev/null   # актуальний список файлів і маніфест з проєкту
MAIN=$(grep -l "msg:'pong v" ./*.js ./*.gs 2>/dev/null | head -1)
[ -n "$MAIN" ] || { echo "✗ у проєкті не знайдено головного файлу (з ping)"; exit 1; }
cp "$F" "$MAIN"
clasp push -f > /dev/null && echo "✓ push: $MAIN ($(wc -l < "$MAIN" | tr -d ' ') рядків, md5 $(md5 -q "$MAIN"))"
N=$(clasp version "$VER" 2>&1 | grep -o '[0-9]\+' | tail -1)
[ -n "$N" ] || { echo "✗ версію не створено"; exit 1; }
clasp deploy -i "$DEPLOY_ID" -V "$N" -d "$VER" > /dev/null && echo "✓ deployment $DEPLOY_ID → версія $N ($VER)"
for i in 1 2 3; do
  sleep 4
  P=$(curl -sL --max-time 60 "$EXEC?action=ping" | grep -o '"msg":"pong v[0-9.]*"' | sed 's/.*pong //; s/"//')
  if [ "$P" = "$VER" ]; then
    P2=$(curl -sL --max-time 60 "$EXEC?action=ping" | grep -o '"msg":"pong v[0-9.]*"' | sed 's/.*pong //; s/"//')
    [ "$P2" = "$VER" ] && { echo "✓ ping $P ×2 — версія збігається"; exit 0; }
  fi
  echo "… ping: ${P:-немає відповіді} ≠ $VER — повтор ($i)"
  [ "$i" = "2" ] && clasp deploy -i "$DEPLOY_ID" -V "$N" -d "$VER" > /dev/null
done
echo "✗ після деплою ping ≠ $VER — перевір вручну"; exit 2
