# Складской учёт — веб-версия (стартовый проект)

## Что уже реализовано
- PostgreSQL как основная база данных.
- Веб-интерфейс на FastAPI + Jinja2 + Bootstrap.
- Вход по логину и паролю.
- Приход и расход товара.
- Автоматическое создание товара и ячейки при первой операции.
- Проверка доступного остатка при расходе.
- Блокировка строки остатка при конкурентном изменении.
- Просмотр остатков и истории движений.
- Пользователь операции записывается в журнал.

## Быстрый запуск PostgreSQL через Docker
1. Установите Docker Desktop (Windows) или Docker Engine (Linux).
2. В папке проекта выполните:
   ```bash
   docker compose up -d
   ```
3. Создайте виртуальное окружение и установите зависимости:
   ```bash
   python -m venv .venv
   ```
   Windows PowerShell:
   ```powershell
   .venv\Scripts\Activate.ps1
   ```
   Затем:
   ```bash
   pip install -r requirements.txt
   ```
4. Задайте переменные окружения (PowerShell):
   ```powershell
   $env:DATABASE_URL="postgresql+psycopg://sklad_user:change_me_now@localhost:5432/sklad"
   $env:SECRET_KEY="replace-with-a-long-random-secret"
   $env:ADMIN_LOGIN="admin"
   $env:ADMIN_PASSWORD="change-this-password"
   ```
5. Запустите веб-приложение из корня проекта:
   ```bash
   uvicorn app.main:app --reload --host 0.0.0.0 --port 8000
   ```
6. Откройте на компьютере `http://127.0.0.1:8000`.
   С другого компьютера в той же сети — `http://IP_КОМПЬЮТЕРА_С_СЕРВЕРОМ:8000`.

## Важно перед реальной эксплуатацией
- Сменить ADMIN_PASSWORD и SECRET_KEY.
- Изменить пароль PostgreSQL в docker-compose.yml и DATABASE_URL.
- Не открывать порт приложения в интернет без HTTPS и дополнительной настройки безопасности.
- Настроить резервное копирование PostgreSQL.
- Это стартовая версия: пока нет управления пользователями из интерфейса, импорта Excel, генератора QR/PDF и справочников. Они запланированы следующими этапами.
