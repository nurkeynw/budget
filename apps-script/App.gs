/**
 * Мини-приложение «как CoinKeeper» для таблицы Budget.
 * Трата/доход/перевод вводится один раз в приложении и сразу пишется в нужные листы:
 *   доход → лист «Доход»;  счёт → категория 05–11 → «На месяц» месяца;  01–04 → «Обязательное» (Реальное);
 *   счёт → «Из доп. доходов» / «Из накоплений» → эти блоки;  счёт → цель → «Накопления» (+);  цель → счёт → «Накопления» (−).
 * Всё пишется в лист «Журнал» (оттуда остатки счетов и отмена операции).
 *
 * Установка: Budget → Расширения → Apps Script → «+» Скрипт «App», вставить этот файл;
 * «+» HTML «AppIndex», вставить AppIndex.html → Сохранить → Развернуть → Новое развертывание →
 * тип «Веб-приложение», выполнять от: «Я», доступ: «Только я» → ссылку открыть на телефоне → «Добавить на главный экран».
 * Имена функций и констант с префиксом app/APP_, чтобы не пересекаться с другими скриптами (onEdit сертификатов и т.д.).
 */

const APP_BUDGET = 'Бюджет 2026';     // первый лист бюджета; старые записи «Журнала» без года — отсюда
const APP_BUDGET_PREFIX = 'Бюджет ';  // листы по годам: «Бюджет 2026», «Бюджет 2027», … (месяц ищется по ключу *.MM.yyyy)
const APP_INCOME = 'Доход';
const APP_SAVINGS = 'Накопления';
const APP_GOAL_ACCOUNT = 'Freedom Deposit';   // где физически лежат деньги целей
const APP_TAGS = 'Теги';
const APP_SUMMARY = 'Сводка';
const APP_JOURNAL = 'Журнал';
const APP_ACCOUNTS = 'Счета';
const APP_TZ = 'Asia/Almaty';

const APP_INCOME_SOURCES = [
  { name: 'Доход', types: ['зарплата', 'подработка', 'тендер'] },
  { name: 'Вознаграждения', types: ['вознаграждение'] },
  { name: 'Другое', types: ['другое', 'семья'] },
];
const APP_DEFAULT_ACCOUNTS = [
  ['Freedom', 313934, 'да'], ['Kaspi Gold', 2010, 'да'], ['Halyk', 8.84, 'да'], ['Freedom Deposit', 0, 'нет'], ['Отбасы банк', 12078, 'нет'], ['Долг', 140000, 'нет'],
];
const APP_CATEGORY_ROWS = [14, 24];      // «Категории» 01–11, строки 14–24
const APP_OBLIG_ROWS = [28, 34];         // «Обязательное», строки 28–34
const APP_BLOCKS = ['На месяц', 'Из доп. доходов', 'Из накоплений'];  // по порядку на листе

/* Доступ: развёртывание открыто «Всем», поэтому и страница, и API пускают только с секретным ключом
 * (свойство скрипта APP_KEY; создаётся один раз функцией app_makeKey). */
function app_keyOk_(k) {
  const key = PropertiesService.getScriptProperties().getProperty('APP_KEY');
  return !!key && String(k || '') === key;
}

function doGet(e) {
  if (!app_keyOk_(e && e.parameter && e.parameter.k)) return HtmlService.createHtmlOutput('Нет доступа');
  return HtmlService.createHtmlOutputFromFile('AppIndex')
    .setTitle('Бюджет')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1');
}

/** API для установленного приложения (PWA): POST {key, fn, args} → {ok, data|error}. */
const APP_API = { app_getState, app_save, app_undo, app_edit, app_getBudget, app_newMonth, app_bigSave, app_bigDelete };
function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    if (!app_keyOk_(req.key)) throw new Error('Неверный ключ');
    const fn = APP_API[req.fn];
    if (!fn) throw new Error('Нет функции ' + req.fn);
    out = { ok: true, data: fn.apply(null, req.args || []) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** Запустить один раз из редактора: создаёт секретный ключ и пишет его в журнал выполнения. */
function app_makeKey() {
  const k = Utilities.getUuid().replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperty('APP_KEY', k);
  Logger.log(k);
}

/* ---------- чтение ---------- */

function app_getState() {
  const ss = SpreadsheetApp.getActive();
  const now = new Date();
  const split = app_salaryStart_(ss);
  const month = app_month_(ss, now, -1, split);
  const bud = month.bud;

  // категории 01–11
  const catNames = bud.getRange(APP_CATEGORY_ROWS[0], 1, APP_CATEGORY_ROWS[1] - APP_CATEGORY_ROWS[0] + 1, 1).getValues();
  const catSums = bud.getRange(APP_CATEGORY_ROWS[0], month.realCol, catNames.length, 1).getValues();
  const catPlans = bud.getRange(APP_CATEGORY_ROWS[0], month.tagCol, catNames.length, 1).getValues();   // «Ожидаемое» (есть у 01–04)
  const obl = bud.getRange(APP_OBLIG_ROWS[0], 1, APP_OBLIG_ROWS[1] - APP_OBLIG_ROWS[0] + 1, 1).getValues().map(r => String(r[0]).trim()).filter(String);
  const tagList = ss.getSheetByName(APP_TAGS).getRange('A10:A60').getValues().map(r => String(r[0]).trim()).filter(String);
  const blocks = app_blocks_(bud, month);
  // суммы по тегам: «На месяц» (05–11) и «Обязательное» (01–04) — то, что внутри категории
  const tagSums = {};
  const addT = (t, v) => { t = String(t).trim(); if (t && app_num_(v)) tagSums[t] = (tagSums[t] || 0) + app_num_(v); };
  if (blocks[0]) bud.getRange(blocks[0].first, month.tagCol, blocks[0].last - blocks[0].first + 1, 2).getValues().forEach(r => addT(r[0], r[1]));
  const oblN = APP_OBLIG_ROWS[1] - APP_OBLIG_ROWS[0] + 1;
  const oblA = bud.getRange(APP_OBLIG_ROWS[0], 1, oblN, 1).getValues(), oblR = bud.getRange(APP_OBLIG_ROWS[0], month.realCol, oblN, 1).getValues();
  oblA.forEach((r, i) => addT(r[0], oblR[i][0]));
  const cats = catNames.map((r, i) => {
    const full = String(r[0]).trim();
    const code = full.slice(0, 2);
    const isObl = Number(code) <= 4;
    const tags = (isObl ? obl : tagList).filter(t => t.slice(0, 2) === code);
    return { id: 'cat:' + full, code, name: full.slice(3), full, sum: app_num_(catSums[i][0]), plan: isObl ? app_num_(catPlans[i][0]) : 0, tags, oblig: isObl,
      parts: tags.filter(t => tagSums[t]).map(t => ({ tag: t, sum: tagSums[t] })).sort((a, b) => b.sum - a.sum) };
  });

  // блоки «Из доп. доходов» / «Из накоплений»
  const allTags = obl.concat(tagList);
  const extra = [1, 2].map(b => ({ id: 'block:' + b, name: APP_BLOCKS[b], sum: blocks[b] ? app_blockSum_(bud, month, blocks[b]) : 0, tags: allTags }));

  // «Ожидаемые» — осталось оплатить обязательных (как «Осталось оплатить» в Сводке)
  const oblPlan = bud.getRange(APP_OBLIG_ROWS[0], month.realCol - 1, obl.length, 2).getValues();
  const expected = { id: 'exp:', name: 'Ожидаемые', tags: obl,
    sum: oblPlan.reduce((a, r) => a + Math.max(0, app_num_(r[0]) - app_num_(r[1])), 0),
    parts: obl.map((t, i) => ({ tag: t, plan: app_num_(oblPlan[i][0]), sum: app_num_(oblPlan[i][1]) })) };

  // доходы за месяц
  const inc = ss.getSheetByName(APP_INCOME);
  const incVals = inc.getRange(3, 2, Math.max(1, inc.getLastRow() - 2), 5).getValues();
  const mk = month.key.slice(1);   // «.MM.yyyy» бюджетного месяца (зарплата в конце месяца уже записана датой 1-го числа следующего)
  const incomes = APP_INCOME_SOURCES.map(s => ({
    id: 'inc:' + s.name, name: s.name, types: s.types,
    sum: incVals.filter(r => String(r[4]).endsWith(mk) && s.types.indexOf(String(r[1]).trim()) >= 0)
      .reduce((a, r) => a + app_num_(r[3]), 0),
  }));

  // цели
  const sav = ss.getSheetByName(APP_SAVINGS);
  const gHead = sav.getRange(1, 7, 2, 10).getValues();
  const targets = {};
  try {
    ss.getSheetByName(APP_SUMMARY).getRange('B19:D23').getValues().forEach(r => { targets[String(r[0]).trim()] = app_num_(r[2]); });
  } catch (e) {}
  const goals = [];
  for (let c = 0; c < gHead[0].length; c++) {
    const n = String(gHead[0][c]).trim();
    if (!n) break;
    goals.push({ id: 'goal:' + n, name: n, sum: app_num_(gHead[1][c]), target: targets[n] || 0 });
  }

  // счета
  const accounts = app_accounts_(ss);

  // сводка
  let left = null, perDay = null, planned = 0;
  try {
    const sv = ss.getSheetByName(APP_SUMMARY);
    if (String(sv.getRange('C2').getValue()).trim() === month.label) {
      left = app_num_(sv.getRange('C11').getValue());
      const pd = sv.getRange('C14').getValue();
      perDay = typeof pd === 'number' ? pd : null;
      planned = app_num_(sv.getRange('C15').getValue());   // «Запланировано крупных» (часть из «На месяц»)
    }
  } catch (e) {}

  return {
    month: month.label,
    split: split ? { day: split.ymd, cur: split.curLabel, next: split.nextLabel, nextKey: split.nextKey } : null,
    today: Utilities.formatDate(now, APP_TZ, 'yyyy-MM-dd'),
    summary: {
      balance: accounts.filter(x => x.inBalance).reduce((a, x) => a + x.sum, 0),
      spent: cats.reduce((a, x) => a + x.sum, 0) + extra.reduce((a, x) => a + x.sum, 0),
      spentMonth: cats.filter(x => !x.oblig).reduce((a, x) => a + x.sum, 0),   // потрачено «На месяц» (05–11)
      left, perDay, planned,
    },
    incomes, accounts, cats, extra, goals, expected,
    recent: app_recent_(ss, 300),
  };
}

/* ---------- запись ---------- */

/**
 * op = {from:'acc:Freedom'|'inc:Доход'|'goal:Роды', to:'cat:05 Продукты и еда'|'block:1'|'acc:..'|'goal:..',
 *       amount, tag, type, source, comment, date:'yyyy-MM-dd'}
 */
function app_save(op) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive();
    const r = app_apply_(ss, op);
    const j = app_journal_(ss);
    j.insertRowBefore(2);
    j.getRange(2, 1, 1, 10).setValues([[Utilities.getUuid().slice(0, 8), r.dateTxt, r.kind, r.fv, r.tv, r.tag, r.amount, r.comment, new Date(), r.target]]);
    j.getRange(2, 2).setNumberFormat('@');
  } finally {
    lock.releaseLock();
  }
  return app_getState();
}

/** Записать операцию в листы (без журнала). Возвращает строку для журнала. */
function app_apply_(ss, op) {
  const amount = Math.round(app_num_(String(op.amount).replace(/\s/g, '').replace(',', '.')) * 100) / 100;
  if (!(amount > 0)) throw new Error('Сумма должна быть больше нуля');
  const d = op.date ? new Date(op.date + 'T12:00:00') : new Date();
  const dateTxt = Utilities.formatDate(d, APP_TZ, 'dd.MM.yyyy');
  const [fk, fv] = app_split_(op.from);
  const [tk, tv] = app_split_(op.to);
  const comment = String(op.comment || '').trim();
  let kind, target = '';

  if (fk === 'inc' && tk === 'acc') {
    kind = 'доход';
    const src = APP_INCOME_SOURCES.find(s => s.name === fv);
    if (!src) throw new Error('Нет источника дохода ' + fv);
    const type = op.type && src.types.indexOf(op.type) >= 0 ? op.type : src.types[0];
    const who = String(op.source || '').trim() || (type === 'вознаграждение' ? 'Депозит' : fv);
    let incDate = dateTxt, info = comment;
    if (type !== 'зарплата') {
      // доп. доход после зарплаты в конце месяца — уже деньги следующего месяца: датой 1-го числа, как сама зарплата
      const bd = app_budgetDate_(ss, d, op);
      if (bd !== dateTxt) { incDate = bd; info = (comment ? comment + ' · ' : '') + 'пришла ' + Utilities.formatDate(d, APP_TZ, 'dd.MM'); }
    }
    if (type === 'зарплата' && d.getDate() >= APP_SALARY_DAY) {
      // зарплата в конце месяца = деньги следующего месяца: в «Доход» датой 1-го числа, с ней начинается новый месяц
      const nk = app_nextKey_(Utilities.formatDate(d, APP_TZ, 'MM.yyyy'));
      incDate = '01' + nk.slice(1);
      info = (comment ? comment + ' · ' : '') + 'пришла ' + Utilities.formatDate(d, APP_TZ, 'dd.MM');
      app_ensureMonth_(ss, nk);
    }
    app_insertTop_(ss.getSheetByName(APP_INCOME), 3, 2, [who, type, info, amount, incDate]);
    target = 'Доход|' + [who, type, info, amount, incDate].join('|');
    op.tag = type;
  } else if (fk === 'acc' && tk === 'cat') {
    kind = 'расход';
    const month = app_opMonth_(ss, d, op);
    const bud = month.bud;
    if (!op.tag) throw new Error('Выбери тег');
    if (Number(tv.slice(0, 2)) <= 4) {
      const r = app_obligRow_(bud, op.tag);
      app_addCell_(bud.getRange(r, month.realCol), amount);
      target = 'obl|' + month.ref + '|' + op.tag;
    } else {
      app_addToBlock_(bud, month, 0, op.tag, amount);
      target = 'block|' + month.ref + '|0|' + op.tag;
    }
  } else if (fk === 'acc' && tk === 'exp') {
    kind = 'расход';
    if (!op.tag) throw new Error('Выбери платёж');
    const month = app_opMonth_(ss, d, op);
    const bud = month.bud;
    app_addCell_(bud.getRange(app_obligRow_(bud, op.tag), month.realCol), amount);
    target = 'obl|' + month.ref + '|' + op.tag;
  } else if (fk === 'acc' && tk === 'block') {
    kind = 'расход';
    if (!op.tag) throw new Error('Выбери тег');
    const month = app_opMonth_(ss, d, op);
    app_addToBlock_(month.bud, month, Number(tv), op.tag, amount);
    target = 'block|' + month.ref + '|' + tv + '|' + op.tag;
  } else if (fk === 'acc' && tk === 'goal') {
    kind = 'в накопления';
    const sd = app_budgetDate_(ss, d, op);   // после зарплаты в конце месяца — в следующий месяц (датой 1-го)
    app_insertTop_(ss.getSheetByName(APP_SAVINGS), 3, 2, [sd, amount, tv.toLowerCase(), comment]);
    target = 'sav|' + [sd, amount, tv.toLowerCase(), comment].join('|');
  } else if (fk === 'goal' && tk === 'acc') {
    kind = 'из накоплений';
    const sd = app_budgetDate_(ss, d, op);
    app_insertTop_(ss.getSheetByName(APP_SAVINGS), 3, 2, [sd, -amount, fv.toLowerCase(), comment]);
    target = 'sav|' + [sd, -amount, fv.toLowerCase(), comment].join('|');
  } else if (fk === 'acc' && tk === 'acc' && fv !== tv) {
    kind = 'перевод';
  } else {
    throw new Error('Так нельзя: ' + fv + ' → ' + tv);
  }
  return { kind, fv, tv, tag: op.tag || '', amount, comment, dateTxt, target };
}

/** Убрать операцию (строку журнала) из листов. Сам журнал не трогает. */
function app_revert_(ss, row) {
  const amount = app_num_(row[6]);
  const t = String(row[9]).split('|');
  if (t[0] === 'Доход') {
    app_deleteMatch_(ss.getSheetByName(APP_INCOME), 3, 2, t.slice(1));
  } else if (t[0] === 'sav') {
    app_deleteMatch_(ss.getSheetByName(APP_SAVINGS), 3, 2, t.slice(1));
  } else if (t[0] === 'obl') {
    const month = app_monthByLabel_(ss, t[1]), bud = month.bud;
    app_addCell_(bud.getRange(app_obligRow_(bud, t[2]), month.realCol), -amount);
  } else if (t[0] === 'big') {
    // big|дата|что|месяц|тег|e;f;g[|done|что|дата|e]
    const sh = ss.getSheetByName(APP_BIG);
    sh.deleteRow(app_bigFind_(sh, t[2], t[1], false));
    const month = app_monthByLabel_(ss, t[3]), bud = month.bud;
    t[5].split(';').map(Number).forEach((p, i) => { if (p > 0) app_addToBlock_(bud, month, i, t[4], -p); });
    if (t[6] === 'done') {
      try { const r = app_bigFind_(sh, t[7], t[8], true); sh.getRange(r, 5).setValue(app_num_(sh.getRange(r, 5).getValue()) + Number(t[9])); }
      catch (e) { /* план был закрыт целиком — восстановить его не пытаемся, добавь заново */ }
    }
  } else if (t[0] === 'block') {
    const month = app_monthByLabel_(ss, t[1]), bud = month.bud;
    app_addToBlock_(bud, month, Number(t[2]), t.slice(3).join('|'), -amount);
  }
}

/** Операция из строки журнала в виде op (для отката неудачной правки). */
function app_rowToOp_(row) {
  const kind = String(row[2]), fv = String(row[3]), tv = String(row[4]), t = String(row[9]).split('|');
  const d = String(row[1]).split('.');
  const op = { amount: app_num_(row[6]), tag: String(row[5]), type: String(row[5]), comment: String(row[7]), date: d[2] + '-' + d[1] + '-' + d[0] };
  if (kind === 'доход') { op.from = 'inc:' + fv; op.to = 'acc:' + tv; op.source = t[1] || ''; }
  else if (kind === 'расход') { op.from = 'acc:' + fv; op.to = t[0] === 'obl' ? 'exp:' : 'block:' + t[2]; op.monthLabel = t[1]; }
  else if (kind === 'в накопления') { op.from = 'acc:' + fv; op.to = 'goal:' + tv; }
  else if (kind === 'из накоплений') { op.from = 'goal:' + fv; op.to = 'acc:' + tv; }
  else { op.from = 'acc:' + fv; op.to = 'acc:' + tv; }
  return op;
}

/** Отменить операцию из журнала (убрать из листов и из журнала). */
function app_undo(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive();
    const j = app_journal_(ss);
    const vals = j.getRange(2, 1, Math.max(1, j.getLastRow() - 1), 10).getValues();
    const i = vals.findIndex(r => String(r[0]) === String(id));
    if (i < 0) throw new Error('Операция не найдена');
    app_revert_(ss, vals[i]);
    j.deleteRow(i + 2);
  } finally {
    lock.releaseLock();
  }
  return app_getState();
}

/**
 * Изменить операцию: убрать старую из листов, записать новую (сумма, тег, счёт, категория, дата, заметка),
 * строка журнала остаётся на месте с тем же ID. Если новая не записалась — старая возвращается.
 */
function app_edit(id, op) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive();
    const j = app_journal_(ss);
    const vals = j.getRange(2, 1, Math.max(1, j.getLastRow() - 1), 10).getValues();
    const i = vals.findIndex(r => String(r[0]) === String(id));
    if (i < 0) throw new Error('Операция не найдена — обнови приложение');
    const old = vals[i];
    if (String(old[9]).split('|')[0] === 'big') throw new Error('Крупную трату так не правим: отмени её и добавь заново на вкладке «Бюджет»');
    // проверки до того, как что-то трогать
    const amount = app_num_(String(op.amount).replace(/\s/g, '').replace(',', '.'));
    if (!(amount > 0)) throw new Error('Сумма должна быть больше нуля');
    const tk = app_split_(op.to)[0];
    op._pos = i;   // месяц по зарплате — по месту старой записи в «Журнале»
    if (['cat', 'exp', 'block'].indexOf(tk) >= 0) {
      if (!op.tag) throw new Error('Выбери тег');
      app_opMonth_(ss, op.date ? new Date(op.date + 'T12:00:00') : new Date(), op);
    }
    app_revert_(ss, old);
    let r;
    try {
      r = app_apply_(ss, op);
    } catch (e) {
      try { const o2 = app_rowToOp_(old); o2._pos = i; app_apply_(ss, o2); } catch (e2) { throw new Error(e.message + '. Старую запись вернуть не удалось: ' + e2.message); }
      throw e;
    }
    j.getRange(i + 2, 2, 1, 7).setValues([[r.dateTxt, r.kind, r.fv, r.tv, r.tag, r.amount, r.comment]]);
    j.getRange(i + 2, 10).setValue(r.target);
    j.getRange(i + 2, 2).setNumberFormat('@');
  } finally {
    lock.releaseLock();
  }
  return app_getState();
}

/* ---------- помощники ---------- */

function app_split_(s) { const i = String(s).indexOf(':'); return [s.slice(0, i), s.slice(i + 1)]; }

function app_num_(v) {
  if (typeof v === 'number') return v;
  const n = parseFloat(String(v).replace(/[^\d,.\-]/g, '').replace(',', '.'));
  return isNaN(n) ? 0 : n;
}

/* ---------- зарплата в конце месяца открывает следующий месяц ----------
 * Зарплата («Доход» → тип «зарплата») 20-го числа или позже — это деньги следующего месяца.
 * С неё начинается следующий бюджетный месяц: траты в тот же день, записанные после неё (выше в «Журнале»),
 * и все траты в следующие дни идут уже в новый месяц; всё, что до неё, — в старый.
 * Граница берётся из «Журнала», так что правка/удаление записи о зарплате сразу двигает её. */
const APP_SALARY_DAY = 20;

function app_nextKey_(mmyyyy) {   // '12.2026' → '*.01.2027'
  let [m, y] = mmyyyy.split('.').map(Number);
  if (++m > 12) { m = 1; y++; }
  return '*.' + String(m).padStart(2, '0') + '.' + y;
}

/** Последняя зарплата в «Журнале»; если она пришла в конце месяца — {ymd, idx, key (её месяц), nextKey, …}, иначе null. */
function app_salaryStart_(ss) {
  const j = app_journal_(ss);
  const n = Math.min(500, Math.max(0, j.getLastRow() - 1));
  if (!n) return null;
  const v = j.getRange(2, 1, n, 6).getValues();
  for (let i = 0; i < n; i++) {
    if (String(v[i][2]) !== 'доход' || String(v[i][5]).trim() !== 'зарплата') continue;
    const p = String(v[i][1]).split('.');
    if (p.length !== 3 || Number(p[0]) < APP_SALARY_DAY) return null;
    const nextKey = app_nextKey_(p[1] + '.' + p[2]);
    const nm = Number(nextKey.slice(2, 4));
    return { ymd: p[2] + '-' + p[1] + '-' + p[0], idx: i, key: '*.' + p[1] + '.' + p[2], nextKey,
      curLabel: APP_MONTHS[Number(p[1]) - 1], nextLabel: APP_MONTHS[nm - 1] };
  }
  return null;
}

/** Ключ бюджетного месяца для даты d. pos — место записи в «Журнале» (0 = верхняя строка), -1 = новая запись. */
function app_budgetKey_(ss, d, pos, split) {
  const key = '*.' + Utilities.formatDate(d, APP_TZ, 'MM.yyyy');
  const s = split === undefined ? app_salaryStart_(ss) : split;
  if (!s || key !== s.key) return key;
  const ymd = Utilities.formatDate(d, APP_TZ, 'yyyy-MM-dd');
  return ymd > s.ymd || (ymd === s.ymd && pos < s.idx) ? s.nextKey : key;
}

/** Месяц для траты: op.month ('*.MM.yyyy', выбран вручную) → месяц старой записи при откате → по зарплате. */
function app_opMonth_(ss, d, op) {
  if (op.monthLabel) return app_monthByLabel_(ss, op.monthLabel);
  if (/^\*\.\d\d\.\d{4}$/.test(String(op.month || ''))) return app_monthByKey_(ss, String(op.month));
  return app_month_(ss, d, op._pos === undefined ? -1 : op._pos);
}

/** Дата для «Доход»/«Накопления» (лист бюджета берёт их по ключу *.MM.yyyy из даты): если по зарплате запись
 *  относится уже к следующему месяцу — '01.MM.yyyy' этого месяца, иначе сама дата. */
function app_budgetDate_(ss, d, op) {
  const own = '*.' + Utilities.formatDate(d, APP_TZ, 'MM.yyyy');
  const key = /^\*\.\d\d\.\d{4}$/.test(String(op.month || '')) ? String(op.month)
    : app_budgetKey_(ss, d, op._pos === undefined ? -1 : op._pos);
  return key === own ? Utilities.formatDate(d, APP_TZ, 'dd.MM.yyyy') : '01' + key.slice(1);
}

/* ---------- листы бюджета по годам ----------
 * Каждый год — свой лист «Бюджет ГГГГ» (новый месяц в нём первым блоком слева, как раньше).
 * Месяц ищется по ключу «*.MM.yyyy» в строке 3: сначала на листе своего года, потом на остальных,
 * так что неважно, на каком листе он стоит (январь 2027, созданный ещё на «Бюджет 2026», тоже найдётся). */

/** Листы бюджета, самый новый год первым. */
function app_budSheets_(ss) {
  return ss.getSheets().map(sh => ({ sh, m: /^Бюджет (\d{4})$/.exec(sh.getName()) })).filter(x => x.m)
    .sort((a, b) => Number(b.m[1]) - Number(a.m[1])).map(x => x.sh);
}

function app_row3_(bud) { return bud.getRange(3, 1, 1, bud.getLastColumn()).getValues()[0].map(v => String(v).trim()); }

/** Месяц на листе bud по колонке «Реальное» (c — 0-based индекс в строке 3). */
function app_monthAt_(bud, row, c) {
  const label = row[c - 1], year = bud.getName().slice(APP_BUDGET_PREFIX.length);
  return { bud, key: row[c], realCol: c + 1, tagCol: c, label, ref: label + ' ' + year };
}

function app_monthByKey_(ss, key) {
  const own = ss.getSheetByName(APP_BUDGET_PREFIX + key.slice(-4));
  const list = (own ? [own] : []).concat(app_budSheets_(ss).filter(sh => sh !== own));
  for (const bud of list) {
    const row = app_row3_(bud), c = row.indexOf(key);
    if (c > 0) return app_monthAt_(bud, row, c);
  }
  throw new Error('В бюджете нет месяца ' + key + ' — сначала добавь блок месяца');
}

/** Колонки месяца: строка 3 содержит ключ «*.MM.YYYY» над «Реальное». */
function app_month_(ss, d, pos, split) {
  return app_monthByKey_(ss, app_budgetKey_(ss, d, pos === undefined ? -1 : pos, split));
}

/** Месяц по записи «Журнала»: «Январь 2027» (лист «Бюджет 2027») или старое «Декабрь» без года (лист «Бюджет 2026»). */
function app_monthByLabel_(ss, ref) {
  const m = /^(.*\S)\s+(\d{4})$/.exec(String(ref).trim());
  const label = m ? m[1] : String(ref).trim();
  const first = ss.getSheetByName(m ? APP_BUDGET_PREFIX + m[2] : APP_BUDGET);
  const list = (first ? [first] : []).concat(app_budSheets_(ss).filter(sh => sh !== first));
  for (const bud of list) {
    const row = app_row3_(bud), c = row.indexOf(label);
    if (c >= 0 && /^\*\.\d\d\.\d{4}$/.test(row[c + 1])) return app_monthAt_(bud, row, c + 1);
  }
  throw new Error('Месяц не найден: ' + ref);
}

/** Самый свежий месяц: первый блок (C:D) самого нового листа. */
function app_latest_(ss) {
  const bud = app_budSheets_(ss)[0];
  const key = String(bud.getRange('D3').getValue()).trim();
  if (!/^\*\.\d\d\.\d{4}$/.test(key)) throw new Error('В «' + bud.getName() + '»!D3 нет ключа месяца, жду вид *.ММ.ГГГГ');
  return { bud, key };
}

/** Если месяца ещё нет и он следующий за самым свежим — добавить его (как «＋ месяц»). */
function app_ensureMonth_(ss, key) {
  try { app_monthByKey_(ss, key); return; } catch (e) {}
  if (app_nextKey_(app_latest_(ss).key.slice(2)) !== key) throw new Error('В бюджете нет месяца ' + key);
  app_newMonth_(ss);
}

/** Блоки месяца: заголовок в колонке тега, строки до первой формулы-суммы в колонке «Реальное». */
function app_blocks_(bud, month) {
  const start = 36, n = 45;
  const tags = bud.getRange(start, month.tagCol, n, 1).getValues();
  const forms = bud.getRange(start, month.realCol, n, 1).getFormulas();
  const blocks = [];
  let r = 0;
  while (r < n && blocks.length < 3) {
    const head = start + r;                   // строка заголовка блока
    let s = r + 1;
    while (s < n && !forms[s][0]) s++;        // строка суммы
    if (s >= n) break;
    blocks.push({ first: head + 1, last: start + s - 1 });
    r = s + 1;
  }
  return blocks;
}

function app_blockSum_(bud, month, b) {
  return bud.getRange(b.first, month.realCol, b.last - b.first + 1, 1).getValues().reduce((a, r) => a + app_num_(r[0]), 0);
}

/** Прибавить сумму к тегу в блоке (или занять пустую строку), убрать обнулённое, отсортировать по убыванию. */
function app_addToBlock_(bud, month, idx, tag, amount) {
  const b = app_blocks_(bud, month)[idx];
  if (!b) throw new Error('Не найден блок «' + APP_BLOCKS[idx] + '»');
  const n = b.last - b.first + 1;
  const rng = bud.getRange(b.first, month.tagCol, n, 2);
  const vals = rng.getValues();
  const forms = rng.getFormulas();
  let rows = vals.map((v, i) => ({ tag: String(v[0]).trim(), val: forms[i][1] || v[1], num: app_num_(v[1]) }))
    .filter(x => x.tag || x.num);
  let hit = rows.find(x => x.tag === tag);
  if (!hit) {
    if (amount < 0) throw new Error('Тег не найден в блоке: ' + tag);
    if (rows.length >= n) throw new Error('В блоке «' + APP_BLOCKS[idx] + '» нет свободных строк');
    hit = { tag, val: 0, num: 0 };
    rows.push(hit);
  }
  if (typeof hit.val === 'string' && hit.val.charAt(0) === '=') {
    hit.val = hit.val + (amount >= 0 ? '+' : '') + amount;
    hit.num += amount;
  } else {
    hit.num = Math.round((hit.num + amount) * 100) / 100;
    hit.val = hit.num;
  }
  rows = rows.filter(x => !(Math.abs(x.num) < 0.005 && !(typeof x.val === 'string' && x.val.charAt(0) === '=')));
  rows.sort((a, b2) => b2.num - a.num);
  const out = [];
  for (let i = 0; i < n; i++) out.push(rows[i] ? [rows[i].tag, rows[i].val] : ['', '']);
  rng.setValues(out.map(r => [r[0], typeof r[1] === 'string' && r[1].charAt(0) === '=' ? r[1] : r[1]]));
}

function app_obligRow_(bud, tag) {
  const names = bud.getRange(APP_OBLIG_ROWS[0], 1, APP_OBLIG_ROWS[1] - APP_OBLIG_ROWS[0] + 1, 1).getValues();
  const i = names.findIndex(r => String(r[0]).trim() === tag);
  if (i < 0) throw new Error('Нет строки «' + tag + '» в «Обязательное»');
  return APP_OBLIG_ROWS[0] + i;
}

function app_addCell_(cell, amount) {
  const f = cell.getFormula();
  if (f) cell.setFormula(f + (amount >= 0 ? '+' : '') + amount);
  else cell.setValue(Math.round((app_num_(cell.getValue()) + amount) * 100) / 100);
}

/** Вставить строку сверху (новые записи сверху), формат берётся со строки ниже, дата — текстом. */
function app_insertTop_(sh, row, col, values) {
  sh.insertRowBefore(row);
  sh.getRange(row + 1, col, 1, values.length).copyTo(sh.getRange(row, col, 1, values.length), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  values.forEach((v, i) => {
    const c = sh.getRange(row, col + i);
    if (typeof v === 'string' && /^\d\d\.\d\d\.\d{4}$/.test(v)) c.setNumberFormat('@');
    c.setValue(v);
  });
}

function app_deleteMatch_(sh, firstRow, col, parts) {
  const n = Math.max(1, sh.getLastRow() - firstRow + 1);
  const vals = sh.getRange(firstRow, col, n, parts.length).getDisplayValues();
  const raw = sh.getRange(firstRow, col, n, parts.length).getValues();
  for (let i = 0; i < n; i++) {
    const ok = parts.every((p, k) => {
      const v = raw[i][k];
      if (typeof v === 'number') return Math.abs(v - app_num_(p)) < 0.005;
      return String(vals[i][k]).trim() === String(p).trim();
    });
    if (ok) { sh.deleteRow(firstRow + i); return; }
  }
  throw new Error('Запись не найдена в «' + sh.getName() + '» — удали руками');
}

function app_journal_(ss) {
  let j = ss.getSheetByName(APP_JOURNAL);
  if (!j) {
    j = ss.insertSheet(APP_JOURNAL);
    j.getRange(1, 1, 1, 10).setValues([['ID', 'Дата', 'Тип', 'Откуда', 'Куда', 'Тег', 'Сумма', 'Комментарий', 'Записано', 'Куда записано']])
      .setFontWeight('bold');
    j.setFrozenRows(1);
    j.getRange('G:G').setNumberFormat('#,##0.##[$₸]');
  }
  return j;
}

function app_accounts_(ss) {
  let a = ss.getSheetByName(APP_ACCOUNTS);
  if (!a) {
    a = ss.insertSheet(APP_ACCOUNTS);
    a.getRange(1, 1, 1, 3).setValues([['Счёт', 'Остаток на старте приложения', 'В балансе']]).setFontWeight('bold');
    a.getRange(2, 1, APP_DEFAULT_ACCOUNTS.length, 3).setValues(APP_DEFAULT_ACCOUNTS);
    a.getRange('B:B').setNumberFormat('#,##0.##[$₸]');
  }
  const list = a.getRange(2, 1, Math.max(1, a.getLastRow() - 1), 3).getValues().filter(r => String(r[0]).trim());
  const j = app_journal_(ss);
  const jv = j.getLastRow() > 1 ? j.getRange(2, 3, j.getLastRow() - 1, 5).getValues() : [];
  return list.map(r => {
    const name = String(r[0]).trim();
    let s = app_num_(r[1]);
    jv.forEach(x => {
      const amt = app_num_(x[4]);
      // деньги целей лежат на Freedom Deposit: «в накопления» = перевод на депозит, «из накоплений» = с депозита
      const f = x[0] === 'из накоплений' ? APP_GOAL_ACCOUNT : String(x[1]);
      const t = x[0] === 'в накопления' ? APP_GOAL_ACCOUNT : String(x[2]);
      if (f === name) s -= amt;   // откуда
      if (t === name) s += amt;   // куда
    });
    return { id: 'acc:' + name, name, sum: Math.round(s * 100) / 100, inBalance: String(r[2]).trim().toLowerCase() !== 'нет' };
  });
}

function app_recent_(ss, n) {
  const j = app_journal_(ss);
  if (j.getLastRow() < 2) return [];
  return j.getRange(2, 1, Math.min(n, j.getLastRow() - 1), 10).getValues()
    .map(r => { const t = String(r[9]).split('|');
      return { id: String(r[0]), date: String(r[1]), kind: r[2], from: r[3], to: r[4], tag: r[5], amount: app_num_(r[6]), comment: r[7],
        mon: t[0] === 'obl' || t[0] === 'block' ? String(t[1]).replace(/ \d{4}$/, '') : '' }; });   // в какой месяц бюджета записана трата
}

/* ---------- вкладка «Бюджет»: месяц целиком из листа «Бюджет ГГГГ» ---------- */

/** Список месяцев (новый лист первым, на листе слева направо) и данные выбранного (по умолчанию — текущего). */
function app_getBudget(label) {
  const ss = SpreadsheetApp.getActive();
  const months = [];
  app_budSheets_(ss).forEach(sh => {
    const row3 = app_row3_(sh);
    row3.forEach((v, i) => { if (i > 0 && /^\*\.\d\d\.\d{4}$/.test(v)) months.push(app_monthAt_(sh, row3, i)); });
  });
  // одинаковое название месяца в разных годах (Апрель 2026 и Апрель 2027) — с годом
  months.forEach(x => { x.name = months.filter(y => y.label === x.label).length > 1 ? x.ref : x.label; });
  const curKey = app_budgetKey_(ss, new Date(), -1);
  const m = months.find(x => x.name === label) || months.find(x => x.key === curKey) || months[0];
  const month = m, bud = m.bud;
  const col = (r1, r2, c) => bud.getRange(r1, c, r2 - r1 + 1, 1).getValues().map(r => r[0]);

  const names = col(4, 11, 1).map(String);
  const real = col(4, 11, month.realCol).map(app_num_);
  const top = {}; names.forEach((n, i) => { if (n) top[n.trim()] = real[i]; });

  const oblN = col(APP_OBLIG_ROWS[0], APP_OBLIG_ROWS[1], 1).map(x => String(x).trim());
  const oblP = col(APP_OBLIG_ROWS[0], APP_OBLIG_ROWS[1], month.tagCol).map(app_num_);
  const oblR = col(APP_OBLIG_ROWS[0], APP_OBLIG_ROWS[1], month.realCol).map(app_num_);
  const oblig = oblN.map((n, i) => ({ name: n, plan: oblP[i], paid: oblR[i] })).filter(x => x.name);

  const catN = col(APP_CATEGORY_ROWS[0], APP_CATEGORY_ROWS[1], 1).map(x => String(x).trim());
  const catR = col(APP_CATEGORY_ROWS[0], APP_CATEGORY_ROWS[1], month.realCol).map(app_num_);
  const cats = catN.map((n, i) => ({ name: n, sum: catR[i] })).filter(x => x.name);

  const blocks = app_blocks_(bud, month).map((b, i) => {
    const v = bud.getRange(b.first, month.tagCol, b.last - b.first + 1, 2).getValues()
      .filter(r => String(r[0]).trim() || app_num_(r[1])).map(r => ({ tag: String(r[0]).trim(), sum: app_num_(r[1]) }));
    return { name: APP_BLOCKS[i], rows: v, sum: v.reduce((a, x) => a + x.sum, 0) };
  });

  // как в «Сводке»: пришло всего − обязательные (макс. из плана/факта) − доп − накопл. = доступно; − «На месяц» = осталось
  const came = real.reduce((a, x) => a + x, 0);
  const oblMax = oblig.reduce((a, x) => a + Math.max(x.plan, x.paid), 0);
  const avail = came - oblMax - (blocks[1] ? blocks[1].sum : 0) - (blocks[2] ? blocks[2].sum : 0);
  const spentMonth = blocks[0] ? blocks[0].sum : 0;

  // крупные траты месяца
  const mm = Number(m.key.slice(2, 4)), yy = Number(m.key.slice(5));
  let big = [];
  const kt = ss.getSheetByName('Крупные траты');
  if (kt && kt.getLastRow() > 1) {
    big = kt.getRange(2, 2, kt.getLastRow() - 1, 7).getValues()
      .filter(r => r[0] instanceof Date && r[0].getMonth() + 1 === mm && r[0].getFullYear() === yy)
      .map(r => ({ date: Utilities.formatDate(r[0], APP_TZ, 'dd.MM'), full: Utilities.formatDate(r[0], APP_TZ, 'dd.MM.yyyy'), iso: Utilities.formatDate(r[0], APP_TZ, 'yyyy-MM-dd'), f: app_num_(r[4]), g: app_num_(r[5]), what: String(r[2]), sum: app_num_(r[3]) + app_num_(r[4]) + app_num_(r[5]),
        fromMonth: app_num_(r[3]), plan: r[6] === true }))
      .sort((a, b) => a.date.slice(3) + a.date < b.date.slice(3) + b.date ? -1 : 1);
  }
  const planned = big.filter(x => x.plan).reduce((a, x) => a + x.fromMonth, 0);
  const left = avail - spentMonth;
  const isCur = m.key === curKey;
  // дней до конца бюджетного месяца (после зарплаты 29.12 январь считается с сегодня по 31.01)
  const daysLeft = isCur ? (() => {
    const t = Utilities.formatDate(new Date(), APP_TZ, 'yyyy-MM-dd').split('-').map(Number);
    const end = new Date(Number(m.key.slice(5)), Number(m.key.slice(2, 4)), 0);
    return Math.round((Date.UTC(end.getFullYear(), end.getMonth(), end.getDate()) - Date.UTC(t[0], t[1] - 1, t[2])) / 864e5) + 1;
  })() : null;

  return {
    months: months.map(x => x.name), month: m.name, isCurrent: isCur,
    top, came, oblig, oblMax, cats, blocks, avail, spentMonth, left, planned,
    leftAfterPlan: left - planned, perDay: daysLeft ? (left - planned) / daysLeft : null, daysLeft, big,
  };
}

/* ---------- новый месяц ---------- */

const APP_BACKUP_ID = '1gv8FwzGGhngQi4qRkZaYDRcyNBpF8ElJklFWA4ZKGFg';   // «Budget — бэкапы листов»
const APP_MONTHS = ['Январь','Февраль','Март','Апрель','Май','Июнь','Июль','Август','Сентябрь','Октябрь','Ноябрь','Декабрь'];

/** Бэкап листа в отдельную книгу (в Budget бэкапы не создаём). */
function app_backup_(sh, why) {
  try {
    const dst = SpreadsheetApp.openById(APP_BACKUP_ID);
    const name = sh.getName() + ' бэкап ' + Utilities.formatDate(new Date(), APP_TZ, 'dd.MM HH:mm') + ' ' + why;
    sh.copyTo(dst).setName(name.slice(0, 99));
  } catch (e) { throw new Error('Не удалось сделать бэкап: ' + e.message); }
}

/** Добавить следующий месяц первым блоком слева (C:E), как делаешь руками: копия текущего, траты очищены.
 *  Январь нового года открывает новый лист «Бюджет ГГГГ». */
function app_newMonth() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    return app_newMonth_(SpreadsheetApp.getActive());
  } finally {
    lock.releaseLock();
  }
}

function app_newMonth_(ss) {
  const latest = app_latest_(ss);                                       // самый свежий месяц стоит первым (C:D)
  let bud = latest.bud;
  const mm = /^\*\.(\d\d)\.(\d{4})$/.exec(latest.key);
  let m = Number(mm[1]) + 1, y = Number(mm[2]);
  if (m > 12) { m = 1; y++; }
  const newKey = '*.' + String(m).padStart(2, '0') + '.' + y, label = APP_MONTHS[m - 1];
  const sheetYear = Number(bud.getName().slice(APP_BUDGET_PREFIX.length));

  if (y > sheetYear && !ss.getSheetByName(APP_BUDGET_PREFIX + y)) {
    // новый год — новый лист «Бюджет ГГГГ»: копия прошлого листа, остаётся только первый блок месяца (C:E)
    const prev = bud;
    bud = ss.insertSheet(APP_BUDGET_PREFIX + y, prev.getIndex() - 1, { template: prev });
    if (bud.getMaxColumns() > 5) bud.deleteColumns(6, bud.getMaxColumns() - 5);
    bud.getRange('A3').setValue(y);
    // «Остаток» с прошлого месяца — с прошлого листа
    bud.getRange('D11').setFormula("='" + prev.getName() + "'!D25");
  } else {
    app_backup_(bud, 'перед ' + label);
    const rows = bud.getMaxRows();
    bud.insertColumnsBefore(3, 3);
    const src = bud.getRange(1, 6, rows, 3), dst = bud.getRange(1, 3, rows, 3);
    src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_NORMAL, false);
    src.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_COLUMN_WIDTHS, false);
    // абсолютные ссылки на свои колонки ($F — теги, $G$3 — ключ) при копировании не сдвигаются: перевести на C/D,
    // иначе категории 05–11 нового месяца считаются по тегам прошлого, а ипотека — по его ключу
    const fr = bud.getRange(1, 3, rows, 2), fs = fr.getFormulas();
    let changed = false;
    const fixed = fs.map(r => r.map(f => {
      if (!f) return f;
      const g = f.replace(/(^|[^A-Za-z0-9_'!$])\$([FG])(\$?\d+)/g, (x, p, c, n) => p + '$' + (c === 'F' ? 'C' : 'D') + n);
      if (g !== f) changed = true;
      return g;
    }));
    if (changed) fs.forEach((r, i) => r.forEach((f, k) => { if (f && fixed[i][k] !== f) bud.getRange(i + 1, 3 + k).setFormula(fixed[i][k]); }));
  }
  bud.getRange('C3').setValue(label);
  bud.getRange('D3').setNumberFormat('@').setValue(newKey);

  const month = { bud, key: newKey, realCol: 4, tagCol: 3, label };
  // траты месяца — очистить (формулы-суммы не трогаем)
  app_blocks_(bud, month).forEach(b => bud.getRange(b.first, 3, b.last - b.first + 1, 2).clearContent());
  const real = bud.getRange(APP_OBLIG_ROWS[0], 4, APP_OBLIG_ROWS[1] - APP_OBLIG_ROWS[0] + 1, 1);
  const f = real.getFormulas();
  real.setValues(f.map(r => [r[0] ? r[0] : '']));
  // в «Сводке» показать новый месяц, если там выбор месяца текстом
  // в C2 строгий список месяцев: если нового месяца в списке нет, не пишем — иначе ошибка проверки данных
  // всплывает позже (при сбросе изменений) и обрывает всю запись, хотя месяц уже создан (так было 29.12)
  try {
    const c2 = ss.getSheetByName(APP_SUMMARY).getRange('C2');
    const dv = c2.getDataValidation();
    const list = dv && dv.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST ? dv.getCriteriaValues()[0] : null;
    if (!list || list.indexOf(label) >= 0) { c2.setValue(label); SpreadsheetApp.flush(); }
  } catch (e) {}
  return label + ' ' + y;
}

/* ---------- крупные траты ---------- */

const APP_BIG = 'Крупные траты';

/**
 * o = {what, date:'yyyy-MM-dd', e, f, g, plan:bool, tag, account, doneOf:{what,date:'dd.MM.yyyy'}|null}
 * План — только строка с галочкой. Факт — строка без галочки + каждая часть идёт в свой блок месяца
 * (E → «На месяц», F → «Из доп. доходов», G → «Из накоплений») с тегом, как ты делал в ноябре.
 * doneOf — «выполнено» по запланированной: её сумма уменьшается (или строка удаляется, если сделано всё).
 */
function app_bigSave(o) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(APP_BIG);
    const parts = [app_num_(o.e), app_num_(o.f), app_num_(o.g)].map(x => Math.round(x * 100) / 100);
    const total = parts[0] + parts[1] + parts[2];
    if (!(total > 0)) throw new Error('Введи сумму');
    const what = String(o.what || '').trim();
    if (!what) throw new Error('Напиши, на что');
    if (!o.plan && !o.tag) throw new Error('Выбери тег');
    const d = new Date(o.date + 'T12:00:00');
    const dTxt = Utilities.formatDate(d, APP_TZ, 'dd.MM.yyyy');

    if (o.doneOf) {   // уменьшить или убрать запланированную
      const r = app_bigFind_(sh, o.doneOf.what, o.doneOf.date, true);
      const left = app_num_(sh.getRange(r, 5).getValue()) - parts[0];
      if (left > 0.004) sh.getRange(r, 5).setValue(left); else sh.deleteRow(r);
    }

    sh.insertRowBefore(2);
    sh.getRange(3, 2, 1, 7).copyTo(sh.getRange(2, 2, 1, 7), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    sh.getRange(3, 8).copyTo(sh.getRange(2, 8), SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
    sh.getRange(2, 2).setValue(d).setNumberFormat('dd.MM.yyyy');
    sh.getRange(2, 4, 1, 5).setValues([[what, parts[0] || '', parts[1] || '', parts[2] || '', !!o.plan]]);

    let target = 'big|' + dTxt + '|' + what;
    if (!o.plan) {
      const month = app_month_(ss, d);
      const bud = month.bud;
      parts.forEach((p, i) => { if (p > 0) app_addToBlock_(bud, month, i, o.tag, p); });
      target += '|' + month.ref + '|' + o.tag + '|' + parts.join(';');
      if (o.doneOf) target += '|done|' + o.doneOf.what + '|' + o.doneOf.date + '|' + parts[0];
      const j = app_journal_(ss);
      j.insertRowBefore(2);
      j.getRange(2, 1, 1, 10).setValues([[Utilities.getUuid().slice(0, 8), dTxt, 'крупная', o.account || 'Freedom', what, o.tag, total, '', new Date(), target]]);
      j.getRange(2, 2).setNumberFormat('@');
    }
  } finally {
    lock.releaseLock();
  }
  return app_getBudget(null);
}

/** Удалить строку крупной траты (план — просто удалить; факт — отменять через историю). */
function app_bigDelete(what, dateTxt) {
  const sh = SpreadsheetApp.getActive().getSheetByName(APP_BIG);
  sh.deleteRow(app_bigFind_(sh, what, dateTxt, true));
  return app_getBudget(null);
}

function app_bigFind_(sh, what, dateTxt, plan) {
  const n = Math.max(1, sh.getLastRow() - 1);
  const v = sh.getRange(2, 2, n, 7).getValues();
  for (let i = 0; i < n; i++) {
    const dt = v[i][0] instanceof Date ? Utilities.formatDate(v[i][0], APP_TZ, 'dd.MM.yyyy') : String(v[i][0]);
    if (dt === dateTxt && String(v[i][2]).trim() === String(what).trim() && (v[i][6] === true) === plan) return i + 2;
  }
  throw new Error('Не нашёл строку «' + what + '» ' + dateTxt + ' в «Крупных тратах»');
}
