# Price Comparison Skill v7.9.1

[![OpenClaw](https://img.shields.io/badge/OpenClaw-Skill-blue)](https://openclaw.ai)
[![Version](https://img.shields.io/badge/version-7.9.1-green)](SKILL.md)

Skill для поиска и сравнения цен на материалы и оборудование. Работает с Excel-таблицами, ищет по B2B-каталогам и маркетплейсам, записывает 2 цены + аналоги.

## ⚠️ Важно: Какие файлы использовать

**Для работы используйте только эти файлы:**

| Файл | Назначение | Обязательный |
|------|-----------|-------------|
| `scripts/runner_v3.py` | Генерация Excel с inline eval | ✅ Да |
| `scripts/eval.py` | Post-factum проверка (25 проверок) | ✅ Да |
| `scripts/inline_eval.py` | Inline проверки во время работы | ✅ Да (вызывается runner_v3.py) |
| `scripts/matrix_builder_v3.py` | Сборка матриц аналогов | ⚪ Опционально |
| `SKILL.md` | Полная документация для агента | 📖 Читать |
| `HARNESS.md` | Архитектура и state machine | 📖 Читать |

**Не используйте** файлы из `archive/v5-v6/` — они устарели.

## Формула 2+1+1

| Тип | Описание | Лимит | Fallback |
|-----|----------|-------|----------|
| **Цена 1** | Оригинал, поставщик 1 | 10 мин | FAIL если не найдена |
| **Цена 2** | Оригинал, поставщик 2 | 10 мин | «Не найдена за 10 мин» |
| **Аналог др. марки** | Другой бренд | 5 мин | «—» (прочерк) |
| **Аналог той же марки** | Тот же бренд | 10 мин | «—» (прочерк) |

## Возможности v7.9.1

- ✅ **Кликабельные цены** — каждая цена = гиперссылка на товар
- ✅ **37 проверок eval** — 15 FAIL + 22 WARN (anti-hallucination + brand verification + email-fallback)
- ✅ **Матрицы аналогов** — секции сравнения спецификаций на отдельных вкладках
- ✅ **Проверка URL** — защита от ссылок на главную/404/поиск
- ✅ **Graceful fallback** — "Цена не указана" вместо блокировки
- ✅ **Email-fallback** — если цены нет, агент ищет email поставщика и добавляет в комментарий
- ✅ **Нормализованный JSON вход** — агент принимает `{"description", "article", "brand", "qty", "unit"}`
- ✅ **Единый формат specs** — `specs` dict с `analog_*` и `alt_*` префиксами для матриц сравнения
- ✅ **Интеграция с pricewize.ru** — приём заявок через agent API, отправка результата через `agent.uploadResult` (docs/pricewize-agent.md)

## Пример JSON с specs (единый формат v7.9.1)

```json
{
  "num": 1,
  "name": "Видеокамера 4Мп уличная...//DS-2CD2643G0-IZS//HIKVISION",
  "price1": 12850, "url1": "https://...", "supplier1": "hikvision.ru",
  "price2": 13200, "url2": "https://...", "supplier2": "citilink.ru",
  "analog_brand": "Dahua DH-IPC-HFW2431TP-ZS",
  "analog_price": 9850, "analog_url": "https://...", "analog_supplier": "dahua.ru",
  "alt_brand": "DS-2CD2643G2-IZS",
  "alt_price": 14500, "alt_url": "https://...", "alt_supplier": "hikvision.ru",
  "specs": {
    "Разрешение": "4 Мп",
    "Тип": "IP-камера цилиндрическая",
    "ИК-подсветка": "до 50 м",
    "analog_Разрешение": "4 Мп",
    "analog_Тип": "IP-камера цилиндрическая",
    "analog_ИК-подсветка": "до 50 м",
    "alt_Разрешение": "4 Мп",
    "alt_Тип": "IP-камера цилиндрическая",
    "alt_Технология": "AcuSense 2.0, WDR 120dB, H.265+"
  },
  "comment": "Согласовать Dahua. Экономия 23%.",
  "date": "2026-09-13"
}
```

**Правила specs:**
- Базовые параметры → оригинал ("Параметр": "Значение")
- `analog_Параметр` → аналог другой марки
- `alt_Параметр` → альтернатива той же марки
- Матрицы в Excel показывают сравнение: ✅ Совпадает / ⚠️ Отличается

## Быстрый старт

```bash
# Установка
git clone https://github.com/kimicito/price-comparison-skill.git

# Создание Excel с ценами
python3 scripts/runner_v3.py input.xlsx results.json output/

# Проверка готового файла
python3 scripts/eval.py output/price_comparison_main_*.xlsx
```

## Структура репозитория

```
price-comparison-skill/
├── scripts/
│   ├── runner_v3.py          ← Используй это (основной runner)
│   ├── eval.py               ← Используй это (проверка)
│   ├── inline_eval.py        ← Используй это (inline проверки)
│   ├── matrix_builder_v3.py  ← Используй это (матрицы аналогов)
│   └── ...                   ← Другие актуальные скрипты
├── archive/
│   └── v5-v6/                ← ❌ НЕ ИСПОЛЬЗУЙ (старые версии)
│       ├── runner.py
│       ├── runner_v2.py
│       ├── cache_v2.py
│       └── ...
├── SKILL.md                  ← 📖 Документация для агента
├── HARNESS.md                ← 📖 Архитектура
├── README.md                 ← 📖 Этот файл
└── templates/                ← Шаблоны категорий
```

## Архитектура

```
[Excel input] → [Поиск цен] → [Inline Eval] → [Excel + URL] → [Eval] → [Итоговый файл]
                                      ↓
                              [Матрицы аналогов]
```

## Версии

- **v7.9** — Email-fallback: при отсутствии цены агент ищет контактный email поставщика и добавляет его в комментарий (WARN-проверки в eval.py и inline_eval.py)
- **v7.7** — URL validation + fallback prices + matrix sheets
- **v7.3** — Anti-hallucination eval checks
- **v7.0** — Formula 2+1+1 + Clickable Links + Full Design
- **v6.0** — Tests, retry/fallback, cache v2 (в архиве)
- **v5.2** — Excel Format v2 (в архиве)

## Лицензия

MIT — свободное использование в проектах OpenClaw.
