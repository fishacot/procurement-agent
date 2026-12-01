# Правило 07. Runtime-конфигурация

## Env-контракт

Все настройки задаются переменными окружения. Минимальный набор:

| Переменная | Назначение | Пример безопасного значения |
|---|---|---|
| `PORT` | HTTP-порт приложения | `8000` |
| `AUTH_PROVIDER` | Провайдер входа | `local` |
| `DATABASE_URL` | Строка подключения к БД, если нужна | `postgresql://app:app@db:5432/app` |
| `ADAPTER_<NAME>` | Выбор mock/real интеграции | `mock` |

В `.env.example` указываются только плейсхолдеры и локальные безопасные значения. Реальные секреты задаются через защищенное хранилище окружения.

## AUTH_PROVIDER

Поддерживаемые значения:

- `dev` - только для демо и локальной разработки;
- `local` - локальный вход;
- `both` - локальный вход и SSO на переходный период;
- `sso` - SSO в контуре.

Если решение не реализует пользователей, оно все равно должно явно описать это в README.

## vibe.yaml

Если стандартного детекта недостаточно, добавь `vibe.yaml`:

```yaml
stack: python
build: "pip install -r requirements.txt"
start: "uvicorn src.main:app --host 0.0.0.0 --port ${PORT:-8000}"
health: "/health"
migrate: ""
profiles:
  sandbox:
    env:
      AUTH_PROVIDER: local
  prod:
    env:
      AUTH_PROVIDER: sso
```

`migrate` должен быть пустым, если БД не используется. Если миграции есть, команда должна быть безопасной для отдельного pre-deploy job.

## Build-time и runtime секреты

- Runtime-секреты передаются только при запуске контейнера.
- Build-time секреты запрещены, кроме явно согласованных случаев.
- Для Vite нельзя передавать секреты через `VITE_*`: они попадут в клиентский bundle.
- NuGet/npm/pip registry credentials не должны сохраняться в Docker layers и логах.

## Проверяется при допуске

- `.env.example` совпадает с README;
- секретоподобные env не попали в app config как публичные значения;
- `PORT`, `AUTH_PROVIDER`, adapter env и migration command описаны;
- build/deploy может выполнить команды без ручных шагов.
