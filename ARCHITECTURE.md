# Архитектура

Краткое описание модели данных и контракта API, чтобы систему было легко
расширять новыми наборами правил / стандартами.

## Модель данных (SQLAlchemy, `backend/app/models.py`)

```
User
  id, email (unique), password_hash, full_name, role [user|admin],
  is_active (bool), created_at

RuleSet
  id, code (unique, напр. "GOST_R_7_32"), name, description, is_active (bool)

Rule
  id, rule_set_id -> RuleSet, code (уникален в рамках набора, напр. "font_name"),
  name, description, default_severity [error|warning|info], is_enabled (bool)

Document
  id, owner_id -> User, original_filename, stored_path, uploaded_at,
  page_count_approx, paragraphs_json (кэш разобранных абзацев: index, text,
  page_number, is_heading, style_name, alignment, has_page_break_before)

CheckRun
  id, document_id -> Document, ruleset_id -> RuleSet, requested_by -> User,
  status [done|failed], created_at, excluded_pages (JSON list[int]),
  result [ok|has_issues], summary (JSON {errors, warnings, info})

Issue
  id, check_run_id -> CheckRun, rule_code, severity [error|warning|info],
  message, paragraph_index (int, -1 = уровень документа),
  page_number (int|null, null = уровень документа), excerpt (~120 символов)
```

Важно: `Document.paragraphs_json` — это снэпшот разбора документа на момент
загрузки. Он переиспользуется при каждом запуске проверки и при просмотре
истории, поэтому даже если файл на диске будет утерян, старые результаты
проверок остаются просматриваемыми.

## Как добавить новый набор правил (стандарт)

1. Добавить строку в `RuleSet` (код, название, описание, is_active=True) —
   удобнее всего через `backend/app/seed.py`, либо через будущий admin-эндпоинт.
2. Добавить строки `Rule` с уникальными в рамках набора `code` — они появятся
   в панели администратора автоматически (включение/выключение,
   default_severity) без изменений во фронтенде.
3. Реализовать функцию проверки для нового набора (по аналогии с
   `run_checks()` в `backend/app/rule_engine.py`) и подключить её в
   `backend/app/routers/checks.py::create_check()` — там сейчас есть
   ветвление "если у набора нет ни одного включённого правила — вернуть
   единственный info-issue" (см. `run_checks_no_rules()`); для нового
   стандарта нужно добавить ветвление по `ruleset.code` и вызвать
   соответствующий движок.
4. Fronted не требует изменений: страница /dashboard уже подтягивает список
   активных наборов через `GET /api/rulesets`, а /admin уже показывает любые
   наборы и их правила через `GET /api/admin/rulesets`.

## Контракт API

Базовый префикс — `/api`. Аутентификация — JWT в заголовке
`Authorization: Bearer <token>` (кроме `/api/auth/register` и `/api/auth/login`).

### Аутентификация

- `POST /api/auth/register` `{email, password, full_name}` →
  `{access_token, token_type, user}`. Первый пользователь в системе получает
  роль `admin`, остальные — `user`.
- `POST /api/auth/login` `{email, password}` → `{access_token, token_type, user}`.
- `GET /api/auth/me` → текущий `user` (по токену).

### Документы

- `POST /api/documents` (multipart, поле `file`, .doc/.docx) →
  `{id, original_filename, uploaded_at, page_count_approx, paragraphs[]}`.
  Каждый элемент `paragraphs`: `{index, text, page_number, is_heading,
  style_name, issue_ids}` (issue_ids всегда `[]` сразу после загрузки, до
  первой проверки).
- `GET /api/documents?all=true` → список документов текущего пользователя
  (админ с `all=true` видит документы всех).
- `GET /api/documents/{id}` → то же, что при загрузке (403, если чужой документ и не админ).

### Наборы правил

- `GET /api/rulesets` → активные наборы `[{id, code, name, description}]`.

### Проверки

- `POST /api/checks` `{document_id, ruleset_id, excluded_pages: [int]}` →
  `{check_run, issues[], paragraphs[], document_filename, ruleset_name}`.
  `paragraphs[].issue_ids` — список id замечаний, затрагивающих этот абзац
  (для подсветки во фронтенде). Замечания уровня документа (page_number=null)
  никогда не исключаются флагом excluded_pages.
- `GET /api/checks?all=true` → история проверок текущего пользователя
  (админ с `all=true` — история всех), новые сверху.
- `GET /api/checks/{id}` → детали одной проверки (тот же формат, что и ответ
  `POST /api/checks`), для повторного просмотра из истории.
- `PATCH /api/checks/{id}/issues/{issue_id}` `{ignored: bool}` → обновлённая
  проверка. Позволяет пометить отдельное замечание как «не считать ошибкой»
  или вернуть его. Исключённые замечания не подсвечиваются в документе, не
  входят в `summary` и не попадают в DOCX с комментариями.
- `GET /api/checks/{id}/commented-pdf` — PDF-версия DOCX с комментариями
  (если установлен LibreOffice); используется как резервный WYSIWYG-предпросмотр.
- `GET /api/checks/{id}/commented-docx` → копия проверенного `.docx` с
  нативными комментариями Word: по одному комментарию на абзац, все
  замечания абзаца собраны в один комментарий. Замечания по кеглю, шрифту
  и цвету привязаны к конкретным фрагментам и подсвечивают их (жёлтым, для
  неверного шрифта — красным). Замечания уровня документа
  (`paragraph_index=-1`) и исключённые замечания в комментарии не попадают.

### Google Диск

- `GET /api/google/status` → `{configured, connected, email, scope}`.
- `GET /api/google/oauth/start` → `{auth_url}`; OAuth state подписан JWT.
- `GET /api/google/oauth/callback` — вызывается Google, сохраняет
  зашифрованный refresh/access token и перенаправляет на frontend.
- `DELETE /api/google/disconnect` — удаляет сохранённый токен.
- `GET /api/google/files?folder_id=...` — файлы и папки внутри папки Drive
  (по умолчанию `root`), с `next_page_token`.
- `POST /api/google/import` `{file_id}` — скачивает `.docx` в локальное
  хранилище и создаёт `Document`; проверка запускается обычным `POST /api/checks`.
- `POST /api/google/checks/{id}/save` `{folder_id}` — собирает DOCX с
  комментариями и загружает его в папку Drive.

OAuth-клиент настраивается переменными `GOOGLE_CLIENT_ID`,
`GOOGLE_CLIENT_SECRET`, `GOOGLE_REDIRECT_URI`, `GOOGLE_FRONTEND_REDIRECT`;
без них раздел показывает инструкцию и не включает кнопку подключения.
Токены шифруются ключом, производным от `GOST_CHECKER_SECRET_KEY`.

### Администрирование (только role=admin)

- `GET /api/admin/users` → список всех пользователей.
- `PATCH /api/admin/users/{id}` `{role?, is_active?}` → обновлённый пользователь.
  Администратор не может снять с себя права или отключить свою же учётную запись.
- `GET /api/admin/rulesets` → наборы правил вместе со вложенными `rules[]`.
- `PATCH /api/admin/rules/{id}` `{is_enabled?, default_severity?}` → обновлённое правило.
  Отключённые правила (`is_enabled=false`) пропускаются движком проверки при
  следующем запуске `POST /api/checks`.

## Движок проверки (`backend/app/rule_engine.py`)

`run_checks(document, enabled_rule_codes, excluded_pages)` — принимает
объект `docx.Document`, множество кодов включённых правил и список
исключаемых страниц; возвращает `(issues, parsed_paragraphs)`. Каждое
правило — это отдельный блок кода внутри `run_checks()`, обёрнутый в
`if enabled("rule_code"):`, что делает несложным добавление новых правил
в существующий набор ГОСТ без изменения контракта API.

Разрешение "эффективного" шрифта/размера/межстрочного интервала идёт по
цепочке: run → стиль абзаца (и его base_style) → стиль "Normal" → значение
по умолчанию — см. `_resolve_run_font_name`, `_resolve_run_font_size`,
`_resolve_line_spacing`.
