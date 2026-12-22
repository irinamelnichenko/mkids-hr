#!/bin/bash
# v7.758: АВТОДЕПЛОЙ бекенду CRM через clasp (на «деплой» — без буфера й ручного копіювання). Деплой блокується, якщо:
#   1) не пройшли тести (predeploy.sh); 2) агент-рецензент (claude -p) не дав «ВЕРДИКТ: OK» на diff від останнього деплою;
#   3) dry-run сум експортів Payment/Salary нової версії ≠ старої: нова спершу йде на окремий deployment-канарку, і стара (прод)
#      та нова рахують ОДНОЧАСНО на тих самих даних (дані вдень рухаються); розбіжність перевіряється ще двічі. Прод не змінюється.
#   Деплой — завжди в ТОЙ САМИЙ deployment (URL не змінюється), нова версія з описом vX; потім ping ×2 — версія має збігтися.
# Робоча тека clasp — ~/.mkids-clasp/crm (поза git). Перший раз: bash deploy.sh --init <scriptId>. Журнали — ~/mkids/deploy-logs.
set -e
DIR="$(cd "$(dirname "$0")" && pwd)"; REPO="$(cd "$DIR/.." && pwd)"; F="$DIR/crm_script.js"
W="$HOME/.mkids-clasp/crm"; MAIN="diag.js"; LOGD="$HOME/mkids/deploy-logs"; mkdir -p "$LOGD"
DEPLOY_ID="AKfycbyTSUVlaN4-PpXe47zCSmhVs0Qxy1FDXG_XsB4zcKNpqBxdhDtS9ibM4YFGkGjmPQDFWQ"
EXEC="https://script.google.com/macros/s/$DEPLOY_ID/exec"
if [ "$1" = "--init" ]; then
  [ -n "$2" ] || { echo "✗ потрібен scriptId"; exit 1; }
  mkdir -p "$W"; cd "$W"; printf '{"scriptId":"%s","rootDir":"."}\n' "$2" > .clasp.json; clasp pull > /dev/null && ls; exit 0
fi
[ -f "$W/.clasp.json" ] || { echo "✗ проєкт не прив'язано — bash deploy.sh --init <scriptId>"; exit 1; }
VER=$(grep -m1 -o "pong v[0-9.]*" "$F" | sed 's/pong //'); LOG="$LOGD/$VER-$(date +%Y%m%d-%H%M%S)"
ping_ver(){ curl -sL --max-time 90 "$EXEC?action=ping" | grep -o '"msg":"pong v[0-9.]*"' | sed 's/.*pong //; s/"//'; }

echo "① тести"; NOCOPY=1 bash "$DIR/predeploy.sh" | tail -1
[ "${PIPESTATUS[0]}" = "0" ] || { echo "✗ тести не пройшли — деплой заблоковано"; exit 1; }

echo "② агент-рецензент"
BASE=$(cat "$W/.deployed_commit" 2>/dev/null || echo "")
if [ -n "$BASE" ] && git -C "$REPO" cat-file -e "$BASE" 2>/dev/null; then git -C "$REPO" diff "$BASE" -- _backend/crm_script.js > "$LOG-diff.txt"; else git -C "$REPO" diff HEAD~1 -- _backend/crm_script.js > "$LOG-diff.txt"; fi
if [ ! -s "$LOG-diff.txt" ]; then echo "   код не змінився — рецензія не потрібна"; else
  echo "   diff: $(wc -l < "$LOG-diff.txt" | tr -d ' ') рядків від ${BASE:-HEAD~1}"
  head -c 400000 "$LOG-diff.txt" | claude -p "Ти рецензент перед деплоєм продакшн-бекенду Google Apps Script (CRM дитячих садків m.kids). На stdin — git diff файлу crm_script.js від останнього деплою. Шукай лише СЕРЙОЗНЕ, що зламає прод: синтаксис/ReferenceError у глобальному коді, неоголошені функції, запис у таблиці Payment/Salary/CFO замість читання там, де заявлено «лише читання», втрату даних, обхід авторизації (_authGate) для дій із записом, вивід токенів/секретів, нескінченні цикли або тригери. Дрібниці стилю не згадуй. Відповідай українською коротко: до 10 пунктів, і ОСТАННІМ рядком рівно «ВЕРДИКТ: OK» або «ВЕРДИКТ: БЛОК — <причина>»." --disallowedTools "Bash,Edit,Write,NotebookEdit,WebFetch,WebSearch" > "$LOG-review.txt" 2>&1 || true
  sed 's/^/   /' "$LOG-review.txt" | tail -12
  tail -3 "$LOG-review.txt" | grep -q "ВЕРДИКТ: OK" || { echo "✗ рецензент не дав OK — деплой заблоковано ($LOG-review.txt)"; exit 1; }
fi

cd "$W"; clasp pull > /dev/null
[ -f "$MAIN" ] && grep -q "msg:'pong v" "$MAIN" || { echo "✗ у проєкті немає $MAIN з ping"; exit 1; }
PREV=$(clasp list-deployments 2>/dev/null | grep "$DEPLOY_ID" | grep -o '@[0-9]*' | tr -d @)
cp "$F" "$MAIN"
for o in *.js *.gs; do [ -f "$o" ] && [ "$o" != "$MAIN" ] && grep -q "msg:'pong v" "$o" && { echo "   прибираю стару копію бекенду: $o ($(grep -m1 -o "pong v[0-9.]*" "$o"), $(du -k "$o" | cut -f1) КБ) — її функції перекриті $MAIN, лише сповільнює старт"; rm -f "$o"; }; done
clasp push -f > /dev/null && echo "③ push: $MAIN ($(wc -l < "$MAIN" | tr -d ' ') рядків, md5 $(md5 -q "$MAIN")); файли проєкту: $(ls *.js *.gs 2>/dev/null | tr '\n' ' ')"
N=$(clasp version "$VER" 2>&1 | grep -o '[0-9]\+' | tail -1); [ -n "$N" ] || { echo "✗ версію не створено"; exit 1; }
# ④ канарка: окремий deployment з НОВОЮ версією; прод (стара) і канарка рахують dry-run сум одночасно на тих самих даних
CAN=$(cat "$W/.canary_id" 2>/dev/null || echo "")
if [ -z "$CAN" ]; then CAN=$(clasp deploy -V "$N" -d "canary (перевірка перед продом)" 2>&1 | grep -o 'AKfycb[A-Za-z0-9_-]*' | head -1); echo "$CAN" > "$W/.canary_id"
else clasp deploy -i "$CAN" -V "$N" -d "canary $VER" > /dev/null; fi
CURL="https://script.google.com/macros/s/$CAN/exec"; cok=""
for i in 1 2 3 4 5 6; do sleep 4; CP=$(curl -sL --max-time 90 "$CURL?action=ping" | grep -o '"msg":"pong v[0-9.]*"' | sed 's/.*pong //; s/"//'); [ "$CP" = "$VER" ] && { cok=1; break; }; done
[ -n "$cok" ] || { echo "✗ канарка не відповідає $VER — деплой зупинено, прод не змінено"; exit 2; }
echo "④ dry-run сум Payment/Salary: прод ($PREV) і канарка ($VER) одночасно"
set +e; python3 "$DIR/deploy_sums.py" pair "$LOG-sums.json" "$CURL"; RC=$?; set -e
[ "$RC" = "0" ] || { echo "✗ нова версія дає інші суми експортів — деплой заблоковано, прод не змінено. Журнал: $LOG-sums.json"; exit 3; }
clasp deploy -i "$DEPLOY_ID" -V "$N" -d "$VER" > /dev/null && echo "⑤ прод → версія $N ($VER), попередня $PREV"
ok=""; for i in 1 2 3 4; do sleep 5; P=$(ping_ver); if [ "$P" = "$VER" ] && [ "$(ping_ver)" = "$VER" ]; then ok=1; break; fi
  echo "   ping: ${P:-немає відповіді} ≠ $VER — повтор ($i)"; [ "$i" = "2" ] && clasp deploy -i "$DEPLOY_ID" -V "$N" -d "$VER" > /dev/null; done
[ -n "$ok" ] || { echo "✗ ping ≠ $VER — відкат на версію $PREV"; clasp deploy -i "$DEPLOY_ID" -V "$PREV" -d "відкат з $VER" > /dev/null; exit 2; }
echo "⑥ ping $VER ×2 — версія збігається"

git -C "$REPO" rev-parse HEAD > "$W/.deployed_commit"
echo "✓ $VER задеплоєно (версія $N, md5 $(md5 -q "$F")). Журнал: $LOG-*"
