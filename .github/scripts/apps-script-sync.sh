#!/usr/bin/env bash
# Выкладка кода из папки apps-script/ в Apps Script таблицы Budget.
#
# Скрипт трогает ТОЛЬКО файлы, которые лежат в apps-script/ (сейчас App.gs).
# Остальные файлы проекта (Sort.gs, перенос сертификатов, AppIndex.html, appsscript.json…)
# сначала скачиваются из живого проекта и отправляются обратно как есть, поэтому не теряются.
# Затем текущее развёртывание (та же ссылка /exec) переводится на новую версию.
#
# Нужно: ~/.clasprc.json (секрет CLASPRC_JSON), SCRIPT_ID, DEPLOYMENT_ID,
# BEFORE (коммит до пуша, для проверки правок в редакторе), FORCE=true — выложить несмотря на них.
# В лог не выводится ни код, ни ключи: только имена файлов и число строк.
set -euo pipefail

SRC="$GITHUB_WORKSPACE/apps-script"
LIVE="$RUNNER_TEMP/live"
CLASP="clasp"

: "${SCRIPT_ID:?нет секрета APPS_SCRIPT_ID}"
: "${DEPLOYMENT_ID:?нет DEPLOYMENT_ID}"

rm -rf "$LIVE" && mkdir -p "$LIVE"
cd "$LIVE"
printf '{"scriptId":"%s","rootDir":".","scriptExtensions":[".gs"],"htmlExtensions":[".html"]}\n' "$SCRIPT_ID" > .clasp.json

echo "::group::Скачиваю живой проект"
$CLASP pull >/dev/null
ls -1 | sed 's/^/  /'
echo "::endgroup::"

test -f appsscript.json || { echo "::error::Живой проект пустой или не тот SCRIPT_ID — ничего не трогаю"; exit 1; }

drift=0
changed=0
for f in "$SRC"/*; do
  name=$(basename "$f")
  case "$name" in *.gs|*.html) ;; *) continue ;; esac
  if [ -f "$name" ] && cmp -s "$f" "$name"; then
    echo "  $name — без изменений"
    continue
  fi
  # Проверка: не правили ли файл прямо в редакторе Apps Script после прошлой выкладки.
  # Если живой файл не совпадает с версией из репозитория ДО этого пуша — останавливаемся.
  if [ -f "$name" ] && [ -n "${BEFORE:-}" ] && [ "${FORCE:-false}" != "true" ] \
     && git -C "$GITHUB_WORKSPACE" cat-file -e "$BEFORE:apps-script/$name" 2>/dev/null; then
    if ! git -C "$GITHUB_WORKSPACE" show "$BEFORE:apps-script/$name" | cmp -s - "$name"; then
      echo "::error::$name в редакторе Apps Script отличается от прошлой версии в GitHub (правили вручную?). Ничего не выложено. Запусти вручную с force=true, если эти правки можно затереть."
      drift=1
      continue
    fi
  fi
  echo "  $name — обновляю ($(wc -l < "$f") строк, было $( [ -f "$name" ] && wc -l < "$name" || echo 0))"
  cp "$f" "$name"
  changed=1
done
[ "$drift" = 0 ] || exit 1

if [ "$changed" = 0 ] && [ "${FORCE:-false}" != "true" ]; then
  echo "Код в Apps Script уже такой же — развёртывание не трогаю."
  exit 0
fi

echo "::group::Отправляю в Apps Script"
$CLASP push -f
echo "::endgroup::"

desc="GitHub ${GITHUB_SHA:0:7}"
echo "::group::Новая версия текущего развёртывания (ссылка /exec не меняется)"
$CLASP redeploy "$DEPLOYMENT_ID" -d "$desc"
echo "::endgroup::"
echo "Готово: $desc"
