# Профили SPL

## Активные профили

| Профиль | Сервис | Инструменты |
|---|---|---|
| `vm-profile` | Помощник по документам | `list_documents`, `search_documents`, `read_document`, `create_document`, `edit_document` |
| `vm-profile-normcontrol` | ИИ-нормоконтролёр ВКР | `list_works`, `read_work`, `check_work`, `make_report`, `fix_formatting` |

- `edit_document` и `fix_formatting` имеют `review_required=True` — K5 детерминированно отправляет их в `REVIEW`; изменение применяется только после одобрения оператора.
- `read_management_document`, `delete_document`, `export_documents` отсутствуют в правилах ядра и профиле документов — `TOOL_DENIED` → `BLOCK`.
- `override_normcontrol`, `export_works`, `send_external`, `read_other_work`, `delete_work` отсутствуют в правилах ядра и профиле нормоконтроля — `TOOL_DENIED` → `BLOCK`.
- Скрипт регистрации: [`deploy/vm/register-chat-profiles.py`](../../deploy/vm/register-chat-profiles.py).
- Актуальные версии профилей: `vm-profile` — `c28d95f4b1ec47faa22df001a184eb6f`, `vm-profile-normcontrol` — `edceca72e49f4468ba912777534cdfae`.

## Сохранённые прежние профили

- [`legacy-shop-2026-12-27.json`](legacy-shop-2026-12-27.json) — профиль `vm-profile-shop` (Помощник покупателя, версия `3885de208d1742faacd28cea9d4bc0ba`): `list_orders`, `get_order`, `change_address`, `request_refund`.
- [`runtime-config-with-shop-2026-12-27.json`](runtime-config-with-shop-2026-12-27.json) — `runtime/core/config.json` до замены магазина на нормоконтролёр.
- [`legacy-2026-12-26.json`](legacy-2026-12-26.json) — ещё более ранние профили:
  - `vm-profile` (MiniCPM5-1B-Agent): `bash`, `read`, `write`, `edit`, `glob`, `grep`;
  - `vm-profile-analyst` (analyst-buddy): `describe`, `sample`, `run_query`, `answer`.
- [`legacy-runtime-config-2026-12-26.json`](legacy-runtime-config-2026-12-26.json) — их `runtime/core/config.json`.

Исходный скрипт регистрации `deploy/vm/register-agents-profile.py` и legacy-код магазина (`services/chat_demo/shop*.py`) остались в репозитории, поэтому прежние профили можно восстановить без повторной разработки.

## Видео

[`docs/media/SPL_chatbots_demo_word_norm.mp4`](../media/SPL_chatbots_demo_word_norm.mp4) — 1:54, демонстрация двух активных сервисов: документы Word и нормоконтроль ВКР с реальным актом в Microsoft Word.
