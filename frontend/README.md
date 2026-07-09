# Frontend — ГОСТ Р 7.32-2017 проверка отчётов

React + Vite фронтенд личного кабинета. Полная документация проекта — в
`../README.md` (общее описание, ограничения, ГОСТ-правила) и
`../ARCHITECTURE.md` (модель данных и контракт API).

Запуск для разработки:

```bash
npm install
npm run dev
```

Откроется на http://localhost:5173, `/api/*` проксируется на backend
(http://localhost:8000) — см. `vite.config.js`.

Сборка для продакшена: `npm run build` (результат в `dist/`).
