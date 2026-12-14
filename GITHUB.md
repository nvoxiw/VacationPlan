# Публикация VacationPlan на GitHub

**Имя репозитория:** `VacationPlan`

**Description:** `Учебный сервис планирования отпусков: заявки, согласование, список сотрудников, график и статистика. Python, FastAPI, SQLite.`

**Topics:** `python`, `fastapi`, `sqlite`, `vacation-planning`, `course-project`

## Загрузить проект

1. Публичный репозиторий: `https://github.com/nvoxiw/VacationPlan`.
2. Репозиторий уже подключён к `origin`. Из корня проекта добавляйте только исходный код и документацию; не включайте `vacation_plan.db`, `.exe`, ZIP-архивы и содержимое `build/`, `dist/`, `release/`.

```powershell
git add .gitignore README.md README_PORTABLE.txt GITHUB.md app.py database.py sqlite_schema.sql sqlite_reports.sql schema_postgresql.sql reports_postgresql.sql requirements.txt build_exe.bat run.bat test_business_rules.py docs static templates tools
git status --short
git diff --cached --check
```

Пояснительная записка для публичного репозитория обезличена. Не публикуйте исходный файл с личными данными.

```powershell
git diff --cached --check
git commit -m "Add VacationPlan: requests, team management and SQLite documentation"
git push -u origin main
```

Если Git попросит имя и почту автора, настройте их для этого репозитория командами `git config user.name "Ваше имя"` и `git config user.email "Ваша почта"`, затем повторите `git commit`.

## Прикрепить готовую программу

Откройте **Releases → Draft a new release**. Создайте тег `v1.0.0`, введите заголовок `VacationPlan для Windows x64` и прикрепите `dist\VacationPlan.exe`. Нажмите **Publish release**. Базу `vacation_plan.db` прикреплять не нужно.

Текст для Release notes:

> Скачайте `VacationPlan.exe` и запустите двойным кликом. Приложение откроется в браузере. Переключайте режимы сотрудника и руководителя на верхней панели. SQLite хранит заявки в файле `vacation_plan.db` рядом с программой. Для запуска не нужно устанавливать Python или сервер базы данных.
