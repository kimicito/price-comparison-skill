# Pricewize: обработка заявок с сайта (довесок к price-comparison-skill)

Этот скилл связывает price-comparison-skill с сайтом pricewize.ru: агент забирает новые заявки, обрабатывает их по формуле 2+1+1 и отправляет результат клиенту.

**Секретный ключ агента (не публиковать):**
```
AGENT_KEY="pw_d24e2c529b99518a83fd5ae97100e3a3028dfade95faff89"
BASE="https://pricewize.ru/api/trpc"
```

> Ключ хранится в /opt/pricewize-app/.env на сервере (переменная AGENT_API_KEY). При смене ключа обновить здесь.

## Команды API

Все вызовы — обычные HTTP. Ответ приходит в обёртке tRPC: данные лежат в `.result.data.json`.

### 1. Список новых заявок

```bash
curl -s "$BASE/agent.list?input=$(python3 -c "import json,urllib.parse;print(urllib.parse.quote(json.dumps({'json':{'key':'$AGENT_KEY','status':'new'}})))")"
```

Вернёт массив заявок: `id`, `fileName`, `userLogin`, `positions` (уже распознанные: description / article / brand), `positionsCount`.

Параметр `status`: `new` (по умолчанию), `done`, `all`.

### 2. Скачать исходный Excel заявки

```bash
curl -s "$BASE/agent.getSource?input=$(python3 -c "import json,urllib.parse;print(urllib.parse.quote(json.dumps({'json':{'key':'$AGENT_KEY','id':ID}})))")" \
  | python3 -c "
import sys, json, base64
d = json.load(sys.stdin)['result']['data']['json']
open('/tmp/input.xlsx','wb').write(base64.b64decode(d['fileData']))
print('saved:', d['fileName'])
"
```

Подставить реальный `ID` заявки. Файл сохранится как `/tmp/input.xlsx`.

### 3. Обработать по основному скиллу

Далее работает **price-comparison-skill v7.8 как обычно**: поиск цен и аналогов, формула 2+1+1, сборка итогового Excel с тремя вкладками, прогон `scripts/eval.py`. Все правила основного скилла (лимиты времени, fallback, email-fallback, антигаллюцинационные проверки) действуют без изменений.

Позиции для обработки — из поля `positions` заявки (уже нормализованы: описание, артикул, бренд отдельно) или из скачанного Excel — как удобнее.

### 4. Отправить результат клиенту

```bash
python3 - <<'EOF'
import json, base64, urllib.request
data = base64.b64encode(open('/tmp/result.xlsx','rb').read()).decode()
body = json.dumps({"json": {"key": AGENT_KEY, "id": ID, "fileName": "result.xlsx", "fileData": data}}).encode()
req = urllib.request.Request(BASE + "/agent.uploadResult", data=body, headers={"Content-Type": "application/json"})
print(urllib.request.urlopen(req).read().decode())
EOF
```

После этого:
- заявка у клиента становится «Готово» с кнопкой скачивания;
- если логин клиента — email, ему уходит письмо с файлом (когда настроен SMTP);
- владельцу приходит подтверждение в Telegram.

## Рабочий цикл целиком

1. `agent.list` — есть ли новые заявки.
2. Для каждой: `agent.getSource` → обработка по price-comparison-skill → `agent.uploadResult`.
3. Если eval по итоговому файлу дал FAIL — не отправлять, исправить и прогнать eval снова.
4. Если позиция не обработалась — честно записать fallback по правилам скилла, результат всё равно отправить: частичный результат лучше, чем тишина.

## Ошибки

- `Неверный ключ агента` — проверить AGENT_KEY.
- `NOT_FOUND` — заявки с таким id нет.
- Отправлять можно и результат для заявки, которая уже `done` — файл заменится.
