# Код Apps Script таблицы Budget

`App.gs` — сервер приложения (то, что зовёт ссылка `/exec`). После пуша в `main` GitHub сам
выкладывает его в Apps Script таблицы и обновляет текущее развёртывание: ссылка остаётся прежней.

Остальные файлы проекта Apps Script (Sort.gs, перенос сертификатов, AppIndex.html, appsscript.json)
здесь не хранятся и не меняются: при выкладке они скачиваются из таблицы и отправляются обратно как есть.

Если App.gs поправить прямо в редакторе Apps Script, следующая выкладка остановится с ошибкой,
чтобы не затереть эти правки (тогда либо перенести их сюда, либо запустить вручную с `force`).

## Настройка один раз (на компьютере, ~10 минут)

1. Открыть https://script.google.com/home/usersettings и включить **Google Apps Script API**.
2. Если нет Node.js — поставить LTS с https://nodejs.org.
3. В терминале выполнить:
   ```
   npx @google/clasp@3.4.1 login
   ```
   Откроется браузер: выбрать свой Google-аккаунт и разрешить доступ.
   Появится файл `.clasprc.json` в домашней папке (`~/.clasprc.json` на Mac,
   `C:\Users\<имя>\.clasprc.json` на Windows). Это ключ — никому не пересылать и не вставлять в чат.
4. ID скрипта: таблица Budget → Расширения → Apps Script → ⚙ Настройки проекта → «Идентификатор скрипта» → копировать.
5. GitHub: https://github.com/nurkeynw/budget/settings/secrets/actions → **New repository secret**, два раза:
   - `CLASPRC_JSON` — всё содержимое файла `.clasprc.json`;
   - `APPS_SCRIPT_ID` — ID скрипта из шага 4.
6. https://github.com/nurkeynw/budget/actions/workflows/apps-script.yml → **Run workflow**.
   Через минуту-две должна появиться зелёная галочка, а в Apps Script → Развёртывания — новая версия «GitHub …».

Секреты GitHub не видны ни в коде, ни в логах, и в чужие форки не передаются.
Отозвать доступ можно в любой момент: https://myaccount.google.com/permissions → clasp.
