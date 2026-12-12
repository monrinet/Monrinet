const LEGACY_ADMIN = 'Адмінікс';
const LOG = 'Журнал';
const LOGHEAD = ['ID', 'Час', 'Учасник', 'Дія', 'Тайтл', 'Розділ', 'Поле', 'Було', 'Стало', 'Відкочено'];
const LOG_LIMIT = 300;
const STATUS = {
  'Статус у нас': ['В процесі', 'Завершено', 'Покинуто'],
  'Статус оригіналу': ['Онгоінг', 'Завершено', 'Перерва']
};
const WRONG = 'Неправильний пароль';
const API_VER = 20;

function json(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function safe(v) {
  if (typeof v !== 'string') return v;
  v = v.trim();
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function mainSheet() {
  const sh = monriSheet_().getSheets()
    .find(s => String(s.getSheetId()) === String(MAIN_GID));
  if (!sh) throw new Error('Не знайдено головну вкладку (MAIN_GID)');
  return sh;
}

function snapshot(who) {
  settlePublishedAssignments();
  const tasks = monriSheet_().getSheetByName(TAB);
  return {
    ver: API_VER,
    role: monriAdmin_(who) ? "admin" : "member",
    telegramLinked: !!monriAccount_(who)?.tg,
    memberNames: Object.fromEntries(monriAccounts_().map(a=>[a.id,a.nick])),
    team: monriAdmin_(who) ? monriTeam_() : [],
    reports: monriAdmin_(who) ? monriReports_() : [],
    stats: mainSheet().getDataRange().getValues(),
    tasks: tasks ? tasks.getDataRange().getValues() : null,
    myTitles: readMyTitles(who),
    taskReminders: readTaskReminders(who),
    sentTaskReminders: monriAdmin_(who) ? readSentTaskReminders() : [],
    assignments: readAssignments()
      .filter(t =>
        who === undefined ||
        monriAdmin_(who) ||
        t.owner === String(who) ||
        t.kind !== 'Власне'
      )
      .map(t =>
        who === undefined ||
        monriAdmin_(who) ||
        t.owner === String(who)
          ? t
          : {
              id: t.id,
              owner: t.owner,
              name: t.name,
              chapter: t.chapter,
              kind: t.kind,
              state: t.state,
              due: t.due,
              label: t.kind
            }
      )
  };
}

function doGet() {
  // Жодних приватних даних без авторизації.
  return json({ error: 'Доступ лише для учасників команди', ver: API_VER });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  let who;

  try {
    const q = JSON.parse(e.postData.contents);

    lock.waitLock(30000);
    if (q.action === 'monriWebhook') return json(monriWebhook_(q));
    who = monriLogin_(q.key);

    if (who === undefined) throw new Error(WRONG);

    if (q.action === 'check') return json({ user: who, role: monriAdmin_(who) ? 'admin' : 'member', ver: API_VER });
    if (q.action === 'monriPassword') return json(monriChangePassword_(who,q.password));
    if (q.action === 'log') return json({ log: readLog() });
    if (q.action === 'snapshot') return json(snapshot(who));

    if (q.action === 'monriTeam') return json(monriManage_(q, who));
    if (q.action === 'monriReveal') return json(monriReveal_(q.id, who));
    if (q.action === 'monriLink') return json(monriLinkCode_(who));
    if (q.action === 'monriResolve') return json(monriResolve_(q, who));
    if (q.action === 'myTitle') {
      changeMyTitle(q, who);

    } else if (q.action === 'remindTask') {
      createTaskReminder(q, who);

    } else if (q.action === 'readReminder') {
      markReminderRead(q, who);

    } else if (q.action === 'myTask') {
      monriTask_(q, who, 'web');

    } else if (q.action === 'task') {
      const current=monriFindTask_(q);
      if(current&&current.owner!==who&&!monriAdmin_(who))throw Error('Це завдання закріплене за іншою учасницею');
      const value = q.value === true;
      const old = writeTask(q.name, q.chapter, q.kind, value);

      if (old !== value) {
        reconcileAssignment(q.name, q.chapter, q.kind, value);
        addLog(who, 'Завдання', q.name, q.chapter, q.kind, old, value);
        if (value) monriQueueEvent_({name:q.name,chapter:q.chapter,kind:q.kind,owner:current?.owner}, 'complete', who,'',true);
      }

    } else if (q.action === 'chapters') {
      const r = addChapter(q.name, q.chapter);
      addLog(who, 'Розділ', r.name, r.chapter,
        '', JSON.stringify(r.flags), 'створено');

    } else if (q.action === 'num') {
      const old = writeNum(q.name, q.field, q.value);
      if (old !== q.value) {
        addLog(who, 'Число', q.name, '', q.field, old, q.value);
      }

    } else if (q.action === 'status') {
      const val = String(q.value || '');
      const old = writeStatus(q.name, q.field, val, undefined, true);

      if (old !== val) {
        addLog(who, 'Статус', q.name, '', q.field, old, val);
      }

    } else if (q.action === 'title') {
      addTitle(q);
      addLog(who, 'Новий тайтл',
        String(q.name).trim(), '', '', '', '');

    } else if (q.action === 'editTitle') {
      if (!monriAdmin_(who)) {
        throw new Error('Редагувати тайтли може лише адмін');
      }
      editTitle(q, who);

    } else if (q.action === 'undoPeriod') {
      if (!monriAdmin_(who)) {
        throw new Error('Відкочувати може лише адмін');
      }
      return json(undoPeriod(q.hours, q.target, who));

    } else if (q.action === 'undo') {
      if (!monriAdmin_(who)) {
        throw new Error('Відкочувати може лише адмін');
      }
      undo(q.id);

    } else {
      throw new Error('Невідома дія: ' + q.action);
    }
    return json(snapshot(who));

  } catch (err) {
    return json({ error: err.message });

  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }

}

function addChapter(name, chapter) {
  name = String(name || '').trim();
  chapter = Number(chapter);

  if (!Number.isSafeInteger(chapter) || chapter < 1) {
    throw new Error('Введіть додатний цілий номер розділу');
  }

  const md = mainSheet().getDataRange().getValues();
  const nameCol = md[0].indexOf('Назва');
  const trCol = md[0].indexOf('Перекладено');

  if (nameCol < 0 || trCol < 0) {
    throw new Error('Не знайдено потрібні колонки статистики');
  }

  const mrow = md.find((r, i) =>
    i > 0 && String(r[nameCol]).trim() === name
  );

  if (!mrow) throw new Error('Тайтл не знайдено');

  const sh = monriSheet_().getSheetByName(TAB);
  if (!sh) {
    throw new Error('Немає вкладки «Завдання». Запустіть setup().');
  }

  const rows = sh.getDataRange().getValues();

  if (rows.some((r, i) =>
    i > 0 &&
    String(r[0]).trim() === name &&
    Number(r[1]) === chapter
  )) {
    throw new Error('Розділ №' + chapter + ' уже є у завданнях');
  }

  const flags = [
    false,
    chapter <= (Number(mrow[trCol]) || 0),
    false,
    false
  ];

  const row = sh.getLastRow() + 1;

  if (row > sh.getMaxRows()) {
    sh.insertRowsAfter(sh.getMaxRows(), row - sh.getMaxRows());
  }

  sh.getRange(row, 3, 1, 4).insertCheckboxes();
  sh.getRange(row, 1, 1, 6)
    .setValues([[name, chapter, ...flags]]);

  SpreadsheetApp.flush();
  return { name, chapter, flags };
}

function undoChapter(name, chapter, was, logData, logIndex) {
  const sh = monriSheet_().getSheetByName(TAB);

  if (!sh) {
    throw new Error('Вкладку «Завдання» не знайдено');
  }

  const data = sh.getDataRange().getValues();
  const matches = [];

  data.forEach((r, i) => {
    if (
      i > 0 &&
      String(r[0]).trim() === name &&
      Number(r[1]) === Number(chapter)
    ) {
      matches.push(i + 1);
    }
  });

  if (matches.length !== 1) {
    throw new Error(
      'Розділ відсутній або дублюється, відкат небезпечний'
    );
  }

  let original;

  try {
    original = JSON.parse(String(was));
  } catch (_) {
    throw new Error('Немає даних для безпечного відкату');
  }

  if (!Array.isArray(original) || original.length !== 4) {
    throw new Error('Некоректний запис створення');
  }

  const current = data[matches[0] - 1]
    .slice(2, 6)
    .map(v => v === true);

  if (current.some((v, i) => v !== original[i])) {
    throw new Error(
      'Завдання цього розділу змінено. Відкат заблоковано'
    );
  }

  const editedLater = logData.slice(logIndex + 1).some(r =>
    !r[9] &&
    String(r[3]) === 'Завдання' &&
    String(r[4]).trim() === name &&
    Number(r[5]) === Number(chapter)
  );

  if (editedLater) {
    throw new Error(
      'Після створення розділу змінювали завдання. Видалення заблоковано'
    );
  }

  if (readAssignments().some(t =>
    t.name === name && t.chapter === Number(chapter)
  )) {
    throw new Error(
      'Спочатку приберіть особисті завдання цього розділу'
    );
  }

  sh.deleteRow(matches[0]);
  SpreadsheetApp.flush();
}

function writeTask(name, chapter, kind, value, expect) {
  name = String(name || '').trim();
  chapter = Number(chapter);

  const column = HEAD.indexOf(kind) + 1;
  if (column < 3) {
    throw new Error('Невідоме завдання');
  }

  const sh = monriSheet_().getSheetByName(TAB);

  if (!sh) {
    throw new Error(
      'Немає вкладки «Завдання». Запустіть setup().'
    );
  }

  const row = sh.getDataRange().getValues()
    .findIndex((r, i) =>
      i > 0 &&
      String(r[0]).trim() === name &&
      Number(r[1]) === chapter
    );

  if (row < 1) {
    throw new Error(
      'Розділ не знайдено у вкладці «Завдання»'
    );
  }

  const cell = sh.getRange(row + 1, column);
  const old = cell.getValue() === true;

  if (expect !== undefined && old !== expect) {
    throw new Error(
      'Значення вже змінене пізніше, спершу відкотіть пізнішу зміну'
    );
  }

  cell.setValue(value);
  SpreadsheetApp.flush();
  return old;
}

function writeNum(name, field, value, expect) {
  name = String(name || '').trim();

  if (!['Усього', 'Перекладено', 'Викладено'].includes(field)) {
    throw new Error('Це поле не редагується');
  }

  if (!Number.isInteger(value) || value < 0) {
    throw new Error('Потрібне ціле число');
  }

  const sh = mainSheet();
  const data = sh.getDataRange().getValues();
  const column = data[0].indexOf(field);

  const row = data.findIndex((r, i) =>
    i > 0 &&
    String(r[data[0].indexOf('Назва')]).trim() === name
  );

  if (row < 1 || column < 0) {
    throw new Error('Тайтл не знайдено');
  }

  const cell = sh.getRange(row + 1, column + 1);

  if (cell.getFormula()) {
    throw new Error(
      'У цій клітинці формула, змініть її в таблиці'
    );
  }

  const old = Number(cell.getValue()) || 0;

  if (expect !== undefined && old !== expect) {
    throw new Error(
      'Значення вже змінене пізніше, спершу відкотіть пізнішу зміну'
    );
  }

  cell.setValue(value);

  if (field === 'Викладено' && value > old) {
    settlePublishedAssignments();
  }

  SpreadsheetApp.flush();
  return old;
}

function writeStatus(name, field, value, expect, strict) {
  name = String(name || '').trim();

  if (!STATUS[field]) {
    throw new Error('Це поле не редагується');
  }

  if (strict && !STATUS[field].includes(value)) {
    throw new Error('Недопустимий статус');
  }

  const sh = mainSheet();
  const data = sh.getDataRange().getValues();
  const column = data[0].indexOf(field);

  const row = data.findIndex((r, i) =>
    i > 0 &&
    String(r[data[0].indexOf('Назва')]).trim() === name
  );

  if (row < 1 || column < 0) {
    throw new Error('Тайтл не знайдено');
  }

  const cell = sh.getRange(row + 1, column + 1);

  if (cell.getFormula()) {
    throw new Error(
      'У цій клітинці формула, змініть її в таблиці'
    );
  }

  const old = String(cell.getValue()).trim();

  if (expect !== undefined && old !== expect) {
    throw new Error(
      'Значення вже змінене пізніше, спершу відкотіть пізнішу зміну'
    );
  }

  cell.setValue(value);
  SpreadsheetApp.flush();
  return old;
}

function soundColumn(sh) {
  const last = sh.getLastColumn();
  const head = sh.getRange(1, 1, 1, last).getValues()[0];
  let col = head.indexOf('Звуки') + 1;

  if (!col) {
    col = last + 1;

    if (col > sh.getMaxColumns()) {
      sh.insertColumnAfter(last);
    }

    sh.getRange(1, col).setValue('Звуки');

    if (sh.getLastRow() > 1) {
      sh.getRange(2, col, sh.getLastRow() - 1, 1)
        .setValue(true);
    }
  }

  return col;
}

function writeTitleSounds(name, value, expect) {
  if (typeof value !== 'boolean') {
    throw new Error('Некоректне значення звуків');
  }

  const sh = mainSheet();
  const col = soundColumn(sh);
  const data = sh.getDataRange().getValues();
  const nameCol = data[0].indexOf('Назва');

  const row = data.findIndex((r, i) =>
    i > 0 && String(r[nameCol]).trim() === name
  );

  if (row < 1) {
    throw new Error('Тайтл не знайдено');
  }

  const cell = sh.getRange(row + 1, col);

  if (cell.getFormula()) {
    throw new Error('Поле «Звуки» містить формулу');
  }

  const raw = cell.getValue();

  const old = raw === ''
    ? true
    : !(
        raw === false ||
        ['false', 'ні', '0'].includes(
          String(raw).trim().toLowerCase()
        )
      );

  if (expect !== undefined && old !== expect) {
    throw new Error(
      'Налаштування звуків уже змінено пізніше'
    );
  }

  cell.setValue(value);
  SpreadsheetApp.flush();
  return old;
}

function addTitle(q) {
  const name = String(q.name || '').trim();

  if (!name) {
    throw new Error('Потрібна назва');
  }

  if (![q.t, q.tr, q.p].every(
    v => Number.isInteger(v) && v >= 0
  )) {
    throw new Error('Потрібні цілі числа');
  }

  if (q.tr > q.t || q.p > q.tr) {
    throw new Error(
      'Має бути: викладено ≤ перекладено ≤ усього'
    );
  }

  const st = String(
    q.st || STATUS['Статус у нас'][0]
  );

  const orig = String(
    q.o || STATUS['Статус оригіналу'][0]
  );

  if (
    !STATUS['Статус у нас'].includes(st) ||
    !STATUS['Статус оригіналу'].includes(orig)
  ) {
    throw new Error('Недопустимий статус');
  }

  const link = v => {
    v = String(v || '').trim();

    if (v && !v.startsWith('https://')) {
      throw new Error(
        'Посилання мають починатися з https://'
      );
    }

    return safe(v);
  };

  const sh = mainSheet();
  soundColumn(sh);

  const data = sh.getDataRange().getValues();
  const head = data[0];
  const nameCol = head.indexOf('Назва');

  if (nameCol < 0) {
    throw new Error(
      'У таблиці немає колонки «Назва»'
    );
  }

  if (data.some((r, i) =>
    i > 0 &&
    String(r[nameCol]).trim().toLowerCase() ===
      name.toLowerCase()
  )) {
    throw new Error('Такий тайтл уже є');
  }

  let last = 1;

  data.forEach((r, i) => {
    if (i > 0 && String(r[nameCol]).trim()) {
      last = i + 1;
    }
  });

  const row = last + 1;
  const cols = head.length;

  if (row > sh.getMaxRows()) {
    sh.insertRowsAfter(
      sh.getMaxRows(), row - sh.getMaxRows()
    );
  }

  const src = sh.getRange(last, 1, 1, cols);
  const dst = sh.getRange(row, 1, 1, cols);

  src.copyTo(
    dst,
    SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
    false
  );

  src.copyTo(
    dst,
    SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION,
    false
  );

  const formulas = last > 1
    ? src.getFormulasR1C1()[0]
    : [];

  const values = {
    'Назва': safe(name),
    'Статус у нас': st,
    'Статус оригіналу': orig,
    'Усього': q.t,
    'Перекладено': q.tr,
    'Викладено': q.p,
    'Оригінал': link(q.u),
    'Наш сайт': link(q.w),
    'Звуки': q.sounds !== false
  };

  head.forEach((h, c) => {
    const cell = sh.getRange(row, c + 1);

    if (formulas[c]) {
      cell.setFormulaR1C1(formulas[c]);
    } else if (
      Object.prototype.hasOwnProperty.call(values, h)
    ) {
      cell.setValue(values[h]);
    }
  });

  SpreadsheetApp.flush();
}

function renameTitle(oldName, newName, expected) {
  oldName = String(oldName || '').trim();
  newName = String(newName || '').trim();

  if (!oldName || !newName) {
    throw new Error('Назва не може бути порожньою');
  }

  const sh = mainSheet();
  const data = sh.getDataRange().getValues();
  const col = data[0].indexOf('Назва');

  if (col < 0) {
    throw new Error('Колонку «Назва» не знайдено');
  }

  const row = data.findIndex((r, i) =>
    i > 0 && String(r[col]).trim() === oldName
  );

  if (row < 1) {
    throw new Error('Тайтл не знайдено');
  }

  if (
    expected !== undefined &&
    String(data[row][col]).trim() !== expected
  ) {
    throw new Error('Назву вже змінено');
  }

  if (data.some((r, i) =>
    i > 0 &&
    i !== row &&
    String(r[col]).trim().toLowerCase() ===
      newName.toLowerCase()
  )) {
    throw new Error(
      'Тайтл із такою назвою вже існує'
    );
  }

  const cell = sh.getRange(row + 1, col + 1);

  if (cell.getFormula()) {
    throw new Error('Назва містить формулу');
  }

  const taskSheet = monriSheet_()
    .getSheetByName(TAB);

  if (taskSheet && taskSheet.getLastRow() > 1) {
    const names = taskSheet.getRange(
      2, 1, taskSheet.getLastRow() - 1, 1
    ).getValues();

    if (names.some(r =>
      String(r[0]).trim() === newName
    )) {
      throw new Error(
        'У завданнях уже є тайтл із новою назвою'
      );
    }
  }

  cell.setValue(safe(newName));

  if (taskSheet && taskSheet.getLastRow() > 1) {
    const range = taskSheet.getRange(
      2, 1, taskSheet.getLastRow() - 1, 1
    );

    const names = range.getValues();

    names.forEach(r => {
      if (String(r[0]).trim() === oldName) {
        r[0] = safe(newName);
      }
    });

    range.setValues(names);
  }

  const logs = logSheet(false);

  if (logs && logs.getLastRow() > 1) {
    const range = logs.getRange(
      2, 5, logs.getLastRow() - 1, 1
    );

    const names = range.getValues();

    names.forEach(r => {
      if (String(r[0]).trim() === oldName) {
        r[0] = safe(newName);
      }
    });

    range.setValues(names);
  }

  const myTitles = myTitlesSheet(false);

  if (myTitles && myTitles.getLastRow() > 1) {
    const rg = myTitles.getRange(
      2, 2, myTitles.getLastRow() - 1, 1
    );

    const vals = rg.getValues();

    vals.forEach(r => {
      if (String(r[0]).trim() === oldName) {
        r[0] = safe(newName);
      }
    });

    rg.setValues(vals);
  }

  const personal = myTasksSheet(false);

  if (personal && personal.getLastRow() > 1) {
    const rg = personal.getRange(
      2, 3, personal.getLastRow() - 1, 1
    );

    const vals = rg.getValues();

    vals.forEach(r => {
      if (String(r[0]).trim() === oldName) {
        r[0] = safe(newName);
      }
    });

    rg.setValues(vals);
  }

  SpreadsheetApp.flush();
}

function writeTitleLink(name, field, value, expect) {
  if (!['Оригінал', 'Наш сайт'].includes(field)) {
    throw new Error('Недоступне поле');
  }

  value = String(value || '').trim();

  if (value && !/^https:\/\/[^\s]+$/i.test(value)) {
    throw new Error(
      'Посилання має починатися з https://'
    );
  }

  const sh = mainSheet();
  const data = sh.getDataRange().getValues();
  const col = data[0].indexOf(field);
  const nameCol = data[0].indexOf('Назва');

  const row = data.findIndex((r, i) =>
    i > 0 && String(r[nameCol]).trim() === name
  );

  if (col < 0 || row < 1) {
    throw new Error('Тайтл або колонку не знайдено');
  }

  const cell = sh.getRange(row + 1, col + 1);

  if (cell.getFormula()) {
    throw new Error('У полі є формула');
  }

  const old = String(cell.getValue() || '').trim();

  if (expect !== undefined && old !== expect) {
    throw new Error('Посилання вже змінено пізніше');
  }

  cell.setValue(value);
  return old;
}

function editTitle(q, who) {
  const oldName = String(q.name || '').trim();
  const newName = String(q.newName || '').trim();

  if (!oldName || !newName) {
    throw new Error('Введіть назву');
  }

  const sh = mainSheet();
  const data = sh.getDataRange().getValues();
  const nameCol = data[0].indexOf('Назва');

  const row = data.findIndex((r, i) =>
    i > 0 && String(r[nameCol]).trim() === oldName
  );

  if (row < 1) {
    throw new Error('Тайтл не знайдено');
  }

  const changes = [
    ['Оригінал', String(q.u || '').trim()],
    ['Наш сайт', String(q.w || '').trim()]
  ];

  for (const [field, value] of changes) {
    if (value && !/^https:\/\/[^\s]+$/i.test(value)) {
      throw new Error(
        'Некоректне посилання: ' + field
      );
    }

    const col = data[0].indexOf(field);

    if (
      col < 0 ||
      sh.getRange(row + 1, col + 1).getFormula()
    ) {
      throw new Error(
        'Не можна змінити поле: ' + field
      );
    }
  }

  if (oldName !== newName) {
    renameTitle(oldName, newName);

    addLog(
      who, 'Редагування тайтлу', newName,
      '', 'Назва', oldName, newName
    );
  }

  for (const [field, value] of changes) {
    const previous = writeTitleLink(
      newName, field, value
    );

    if (previous !== value) {
      addLog(
        who, 'Редагування тайтлу',
        newName, '', field, previous, value
      );
    }
  }

  if (typeof q.sounds === 'boolean') {
    const previous = writeTitleSounds(
      newName, q.sounds
    );

    if (previous !== q.sounds) {
      addLog(
        who, 'Редагування тайтлу',
        newName, '', 'Звуки',
        previous, q.sounds
      );
    }
  }
}

function logSheet(create) {
  const ss = monriSheet_();
  let sh = ss.getSheetByName(LOG);

  if (!sh && create) {
    sh = ss.insertSheet(LOG);

    sh.getRange(1, 1, 1, LOGHEAD.length)
      .setValues([LOGHEAD]);

    sh.setFrozenRows(1);
  }

  return sh;
}

function addLog(who, action, name, chapter, field, was, now) {
  const sh = logSheet(true);
  const tz = 'Europe/Kyiv';

  const row = sh.getLastRow() + 1;

  sh.getRange(row, 1, 1, 2)
    .setNumberFormat('@');

  sh.getRange(row, 1, 1, LOGHEAD.length)
    .setValues([[
      'L' + Utilities.getUuid()
        .replace(/-/g, '')
        .slice(0, 7),
      Utilities.formatDate(
        new Date(),
        tz,
        'dd.MM.yyyy HH:mm:ss'
      ),
      who,
      action,
      safe(String(name)),
      chapter,
      safe(field),
      safe(was),
      safe(now),
      ''
    ]]);
}

function readLog() {
  const sh = logSheet(false);

  if (!sh || sh.getLastRow() < 2) {
    return [];
  }

  const from = Math.max(
    2,
    sh.getLastRow() - LOG_LIMIT + 1
  );

  return sh.getRange(
    from,
    1,
    sh.getLastRow() - from + 1,
    LOGHEAD.length
  ).getDisplayValues().reverse();
}

function undo(id) {
  const sh = logSheet(false);

  if (!sh) {
    throw new Error('Журнал порожній');
  }

  const data = sh.getDataRange().getValues();

  const i = data.findIndex((r, n) =>
    n > 0 && String(r[0]) === String(id)
  );

  if (i < 1) {
    throw new Error('Запис журналу не знайдено');
  }

  const r = data[i];

  const action = r[3];
  const name = String(r[4]).trim();
  const chapter = r[5];
  const field = r[6];
  const was = r[7];
  const now = r[8];
  const done = r[9];

  if (done) {
    throw new Error('Цю зміну вже відкочено');
  }

  if (action === 'Завдання') {
    const restored = String(was).toLowerCase() === 'true';

    writeTask(
      name,
      chapter,
      field,
      restored,
      String(now).toLowerCase() === 'true'
    );

    reconcileAssignment(
      name, chapter, field, restored
    );

  } else if (action === 'Число') {
    writeNum(
      name, field, Number(was), Number(now)
    );

  } else if (action === 'Статус') {
    writeStatus(
      name, field, String(was),
      String(now).trim(), false
    );

  } else if (action === 'Розділ') {
    undoChapter(
      name, chapter, was, data, i
    );

  } else if (action === 'Новий тайтл') {
    undoNewTitle(name, data, i);

  } else if (action === 'Редагування тайтлу') {
    if (field === 'Назва') {
      if (data.slice(i + 1).some(r =>
        String(r[4]).trim() === name &&
        !r[9]
      )) {
        throw new Error(
          'Спочатку відкотіть пізніші зміни цього тайтлу'
        );
      }

      renameTitle(
        name, String(was), String(now)
      );

    } else if (field === 'Звуки') {
      writeTitleSounds(
        name,
        String(was).toLowerCase() === 'true',
        String(now).toLowerCase() === 'true'
      );

    } else {
      writeTitleLink(
        name, field, String(was), String(now)
      );
    }

  } else {
    throw new Error('Цю дію не можна відкотити');
  }

  sh.getRange(
    i + 1,
    LOGHEAD.indexOf('Відкочено') + 1
  ).setValue('так');
}

function undoNewTitle(name, logData, logIndex) {
  const sh = mainSheet();
  const data = sh.getDataRange().getValues();
  const col = data[0].indexOf('Назва');

  const matches = data.map((r, i) =>
    i > 0 && String(r[col]).trim() === name
      ? i + 1
      : 0
  ).filter(Boolean);

  if (matches.length !== 1) {
    throw new Error('Тайтл відсутній або дублюється');
  }

  const tasks = monriSheet_()
    .getSheetByName(TAB);

  if (
    tasks &&
    tasks.getLastRow() > 1 &&
    tasks.getRange(
      2, 1, tasks.getLastRow() - 1, 1
    ).getValues().some(r =>
      String(r[0]).trim() === name
    )
  ) {
    throw new Error(
      'Для тайтлу залишилися розділи. Спочатку відкотіть їх створення'
    );
  }

  if (logData.slice(logIndex + 1).some(r =>
    !r[9] &&
    String(r[4]).trim() === name
  )) {
    throw new Error(
      'Спочатку відкотіть пізніші зміни тайтлу'
    );
  }

  if (
    readAssignments().some(t => t.name === name) ||
    myTitleIsSelected(name)
  ) {
    throw new Error(
      'Спочатку приберіть тайтл з особистих кабінетів і завдання'
    );
  }

  sh.deleteRow(matches[0]);
  SpreadsheetApp.flush();
}

function logTimestamp(value, tz) {
  if (
    value instanceof Date &&
    !isNaN(value.getTime())
  ) {
    return value.getTime();
  }

  const str = String(value || '').trim();

  try {
    return Utilities.parseDate(
      str,
      tz,
      'dd.MM.yyyy HH:mm:ss'
    ).getTime();

  } catch (_) {
    return NaN;
  }
}

function undoPeriod(hours, target, who) {
  target = target === undefined || target === null
    ? 'all'
    : String(target);

  if (
    target !== 'all' &&
    target !== LEGACY_ADMIN && !monriAccount_(target) &&
    !/^(?:[1-9]|1\d|2[0-5])$/.test(target)
  ) {
    throw new Error(
      'Невідомий користувач для відкату'
    );
  }

  if (hours !== 1 && hours !== 24) {
    throw new Error(
      'Доступний відкат лише за 1 або 24 години'
    );
  }

  const sh = logSheet(false);

  if (!sh || sh.getLastRow() < 2) {
    return {
      ...snapshot(who),
      undone: 0
    };
  }

  const tz = 'Europe/Kyiv';

  const cutoff = Date.now() - hours * 3600000;
  const data = sh.getDataRange().getValues();
  const ids = [];

  for (let i = data.length - 1; i >= 1; i--) {
    const r = data[i];
    const when = logTimestamp(r[1], tz);

    if (!Number.isFinite(when)) {
      throw new Error(
        'У журналі є дата невідомого формату. Масовий відкат зупинено'
      );
    }

    if (
      when >= cutoff &&
      !['Рух завдання','Команда','Запит Telegram','Доступ до пароля'].includes(String(r[3])) &&
      !r[9] &&
      (
        target === 'all' ||
        String(r[2]).trim() === target
      )
    ) {
      ids.push(String(r[0]));
    }
  }

  const supported = new Set([
    'Завдання',
    'Число',
    'Статус',
    'Розділ',
    'Новий тайтл',
    'Редагування тайтлу'
  ]);

  const unsupported = ids.filter(id => {
    const r = data.find(row =>
      String(row[0]) === id
    );

    return !supported.has(String(r[3]));
  });

  if (unsupported.length) {
    throw new Error(
      'У періоді є записи без підтримки відкату. Зміни не виконано'
    );
  }

  if (ids.length > 150) {
    throw new Error(
      'Знайдено понад 150 змін. Відкотіть частину вручну, щоб уникнути перевищення часу Apps Script'
    );
  }

  let undone = 0;

  for (const id of ids) {
    try {
      undo(id);
      undone++;

    } catch (e) {
      return {
        ...snapshot(who),
        undone,
        error:
          'Відкочено ' + undone +
          ' із ' + ids.length +
          '. Зупинено на записі ' +
          id + ': ' + e.message
      };
    }
  }

  return {
    ...snapshot(who),
    undone
  };
}

// ============================================
// ОСОБИСТІ ТАЙТЛИ ТА ЗАВДАННЯ
// ============================================

const MY_TITLES_TAB = 'Мої тайтли';
const MY_TASKS_TAB = 'Особисті завдання';

const MY_TASKS_HEAD = [
  'ID', 'Учасник', 'Тайтл', 'Розділ',
  'Назва', 'Тип', 'Створено', 'Дедлайн',
  'Стан', 'Завершено', 'Нагадано'
];

function myTasksSheet(create) {
  const ss = monriSheet_();
  let sh = ss.getSheetByName(MY_TASKS_TAB);

  if (!sh && create) {
    sh = ss.insertSheet(MY_TASKS_TAB);

    sh.getRange(
      1, 1, 1, MY_TASKS_HEAD.length
    ).setValues([MY_TASKS_HEAD]);

    sh.setFrozenRows(1);
  }

  return sh;
}

function readAssignments() {
  const sh = myTasksSheet(false);

  if (!sh || sh.getLastRow() < 2) {
    return [];
  }

  return sh.getRange(
    2,
    1,
    sh.getLastRow() - 1,
    MY_TASKS_HEAD.length
  ).getValues().map(r => ({
    id: String(r[0]),
    owner: String(r[1]),
    name: String(r[2]),
    chapter: Number(r[3]),
    label: String(r[4]),
    kind: String(r[5]),
    created: r[6] instanceof Date
      ? r[6].toISOString()
      : String(r[6]),
    due: r[7] instanceof Date
      ? r[7].toISOString()
      : String(r[7]),
    state: String(r[8]),
    completed: r[9] instanceof Date
      ? r[9].toISOString()
      : String(r[9] || '')
  }));
}

function parseTaskDeadline(raw) {
  const tz = 'Europe/Kyiv';

  const todayKyiv = Utilities.formatDate(new Date(),tz,'yyyy-MM-dd');
  const fallback = new Date(Date.parse(todayKyiv+'T00:00:00Z')+7*86400000).toISOString().slice(0,10);
  const value = String(raw || '').trim() || fallback;

  const match = /^(\d{4}-\d{2}-\d{2})(?:T(?:\d{2}:\d{2}:\d{2}))?$/
    .exec(value);

  if (!match) {
    throw new Error('Вкажіть коректну дату дедлайну');
  }

  const date = Utilities.parseDate(
    match[1] + ' 23:59:59',
    tz,
    'yyyy-MM-dd HH:mm:ss'
  );

  if (
    Utilities.formatDate(date, tz, 'yyyy-MM-dd') !== match[1]
  ) {
    throw new Error('Некоректна дата');
  }

  const now = Date.now();

  if (
    date.getTime() <= now ||
    date.getTime() > now + 366 * 86400000
  ) {
    throw new Error(
      'Оберіть дедлайн від сьогодні до одного року вперед'
    );
  }

  return date;
}

function reconcileAssignment(name, chapter, kind, completed) {
  const sh = myTasksSheet(false);

  if (!sh || sh.getLastRow() < 2) return;

  const rows = sh.getRange(
    2, 1, sh.getLastRow() - 1, MY_TASKS_HEAD.length
  ).getValues();

  const candidates = [];

  rows.forEach((r, i) => {
    if (
      String(r[2]).trim() === String(name).trim() &&
      Number(r[3]) === Number(chapter) &&
      String(r[5]) === String(kind) &&
      String(r[8]) === (
        completed ? 'У роботі' : 'Виконано'
      )
    ) {
      candidates.push({
        row: i + 2,
        stamp: r[9] instanceof Date
          ? r[9].getTime()
          : 0
      });
    }
  });

  if (!candidates.length) return;

  candidates.sort((a, b) =>
    completed
      ? a.row - b.row
      : b.stamp - a.stamp || b.row - a.row
  );

  const row = candidates[0].row;

  sh.getRange(row, 9, 1, 2).setValues([[
    completed ? 'Виконано' : 'У роботі',
    completed ? new Date() : ''
  ]]);

  sh.getRange(row, 11).setValue('');
}

// Автоматичне завершення після викладення розділу
function settlePublishedAssignments() {
  const sh = myTasksSheet(false);

  if (!sh || sh.getLastRow() < 2) return;

  const stats = mainSheet().getDataRange().getValues();
  const head = stats[0];

  const nameCol = head.indexOf('Назва');
  const publishedCol = head.indexOf('Викладено');

  if (nameCol < 0 || publishedCol < 0) return;

  const published = new Map();

  stats.slice(1).forEach(r => {
    published.set(
      String(r[nameCol]).trim(),
      Number(r[publishedCol]) || 0
    );
  });

  const range = sh.getRange(
    2, 1,
    sh.getLastRow() - 1,
    MY_TASKS_HEAD.length
  );

  const rows = range.getValues();
  const now = new Date();
  let changed = false;

  rows.forEach(r => {
    if (
      Number(r[3]) >
      (published.get(String(r[2]).trim()) || 0)
    ) {
      return;
    }

    if (String(r[8]) !== 'Виконано') {
      r[8] = 'Виконано';

      if (!r[9]) {
        r[9] = now;
      }

      changed = true;
    }

    if (r[10] !== '') {
      r[10] = '';
      changed = true;
    }
  });

  if (changed) {
    range.setValues(rows);
  }
}

function changeMyTask(q, who, source) {
  const sh = myTasksSheet(true);
  const action = String(q.operation || '');

  if (action === 'add') {
    const name = String(q.name || '').trim();
    const chapter = Number(q.chapter);
    const kind = String(q.kind || '').trim();
    const label = String(q.label || kind).trim();

    if (
      !name ||
      !Number.isSafeInteger(chapter) ||
      chapter < 1 ||
      !label ||
      label.length > 160
    ) {
      throw new Error(
        'Вкажіть тайтл, розділ і назву завдання'
      );
    }

    if (![
      'Клін', 'Переклад', 'Тайп',
      'Звуки', 'Власне'
    ].includes(kind)) {
      throw new Error('Невідомий тип завдання');
    }

    if (source === "web" && !readMyTitles(who).includes(name)) {
      throw new Error(
        'Спочатку додайте тайтл до особистого кабінету'
      );
    }

    const stats = mainSheet()
      .getDataRange()
      .getValues();

    const head = stats[0];
    const nameCol = head.indexOf('Назва');
    const soundsCol = head.indexOf('Звуки');

    const title = stats.find((r, i) =>
      i > 0 &&
      String(r[nameCol]).trim() === name
    );

    if (!title) {
      throw new Error('Тайтл не знайдено');
    }

    if (
      kind === 'Звуки' &&
      soundsCol >= 0 &&
      (
        title[soundsCol] === false ||
        ['false', 'ні', '0'].includes(
          String(title[soundsCol]).toLowerCase()
        )
      )
    ) {
      throw new Error(
        'Для цього тайтлу звуки вимкнені'
      );
    }

    const tasks = monriSheet_()
      .getSheetByName(TAB);

    if (!tasks) {
      throw new Error('Не знайдено вкладку «Завдання»');
    }

    const taskRow = tasks.getDataRange()
      .getValues()
      .find((r, i) =>
        i > 0 &&
        String(r[0]).trim() === name &&
        Number(r[1]) === chapter
      );

    if (!taskRow) {
      throw new Error(
        'Розділ відсутній у загальному списку'
      );
    }

    const pubCol = head.indexOf('Викладено');

    if (
      pubCol >= 0 &&
      chapter <= (Number(title[pubCol]) || 0)
    ) {
      throw new Error('Цей розділ уже викладено');
    }

    if (kind !== 'Власне') {
      const col = HEAD.indexOf(kind);

      if (col < 2) {
        throw new Error('Невідомий тип завдання');
      }

      if (taskRow[col] === true) {
        throw new Error('Це завдання вже виконано');
      }

      if (readAssignments().some(t =>
        t.name === name &&
        t.chapter === chapter &&
        t.kind === kind &&
        t.state === 'У роботі'
      )) {
        throw new Error(
          'Це завдання вже взято в роботу'
        );
      }
    }

    const due = parseTaskDeadline(q.due);

    sh.appendRow([
      'M' + Utilities.getUuid().replace(/-/g, ''),
      String(who),
      safe(name),
      chapter,
      safe(label),
      kind,
      new Date(),
      due,
      'У роботі',
      '',
      ''
    ]);

    return;
  }

  const id = String(q.id || '');
  const data = sh.getDataRange().getValues();

  const i = data.findIndex((r, n) =>
    n > 0 &&
    String(r[0]) === id
  );

  if (i < 1) {
    throw new Error('Завдання не знайдено');
  }

  const row = data[i];

  if (
    String(row[1]) !== String(who) &&
    !monriAdmin_(who)
  ) {
    throw new Error(
      'Можна змінювати лише власні завдання'
    );
  }

  const isShared = String(row[5]) !== 'Власне';
  const isDone = String(row[8]) === 'Виконано';

  if (action === 'complete') {
    const done = q.value === true;

    if (!done && isShared) {
      throw new Error(
        'Скасування виконання загального завдання — через журнал'
      );
    }

    if (done === isDone) return;

    if (isShared && done) {
      const old = writeTask(
        String(row[2]),
        Number(row[3]),
        String(row[5]),
        true,
        false
      );

      if (!old) {
        addLog(
          who, 'Завдання',
          row[2], row[3], row[5],
          false, true
        );
      }
    }

    sh.getRange(i + 1, 9, 1, 2)
      .setValues([[
        done ? 'Виконано' : 'У роботі',
        done ? new Date() : ''
      ]]);

    sh.getRange(i + 1, 11).setValue('');

  } else if (action === 'remove') {
    if (isShared && isDone) {
      throw new Error(
        'Виконане загальне завдання не можна видалити з історії'
      );
    }

    sh.deleteRow(i + 1);

  } else if (action === 'deadline') {
    if(!q.due || !/^\d{4}-\d{2}-\d{2}/.test(String(q.due)))throw Error('Вкажіть дату дедлайну');
    if(String(q.due).slice(0,10)<Utilities.formatDate(new Date(),'Europe/Kyiv','yyyy-MM-dd'))throw Error('Дедлайн не може бути в минулому');
    if (isDone) {
      throw new Error(
        'Не можна змінювати дедлайн виконаного завдання'
      );
    }

    sh.getRange(i + 1, 8)
      .setValue(parseTaskDeadline(q.due));

    sh.getRange(i + 1, 11).setValue('');

  } else {
    throw new Error('Невідома операція');
  }

  SpreadsheetApp.flush();
}

function myTitlesSheet(create) {
  const ss = monriSheet_();
  let sh = ss.getSheetByName(MY_TITLES_TAB);

  if (!sh && create) {
    sh = ss.insertSheet(MY_TITLES_TAB);

    sh.getRange(1, 1, 1, 3)
      .setValues([[
        'Учасник',
        'Тайтл',
        'Додано'
      ]]);

    sh.setFrozenRows(1);
  }

  return sh;
}

function readMyTitles(who) {
  if (who === undefined || who === null) {
    return [];
  }

  const sh = myTitlesSheet(false);

  if (!sh || sh.getLastRow() < 2) {
    return [];
  }

  return sh.getRange(
    2, 1,
    sh.getLastRow() - 1, 2
  ).getValues()
    .filter(r =>
      String(r[0]) === String(who)
    )
    .map(r =>
      String(r[1])
    );
}

function changeMyTitle(q, who) {
  const name = String(q.name || '').trim();
  const operation = String(q.operation || '');

  if (
    !name ||
    !['add', 'remove'].includes(operation)
  ) {
    throw new Error(
      'Некоректна дія з тайтлом'
    );
  }

  const data = mainSheet()
    .getDataRange()
    .getValues();

  const nameCol = data[0].indexOf('Назва');

  if (
    nameCol < 0 ||
    !data.some((r, i) =>
      i > 0 &&
      String(r[nameCol]).trim() === name
    )
  ) {
    throw new Error('Тайтл не знайдено');
  }

  const sh = myTitlesSheet(true);
  const rows = sh.getDataRange().getValues();

  const found = rows.findIndex((r, i) =>
    i > 0 &&
    String(r[0]) === String(who) &&
    String(r[1]) === name
  );

  if (operation === 'add' && found < 0) {
    sh.appendRow([
      String(who),
      safe(name),
      new Date()
    ]);
  }

  if (operation === 'remove' && found >= 1) {
    sh.deleteRow(found + 1);
  }

  SpreadsheetApp.flush();
}

function myTitleIsSelected(name) {
  const sh = myTitlesSheet(false);

  return !!(
    sh &&
    sh.getLastRow() > 1 &&
    sh.getRange(
      2, 2,
      sh.getLastRow() - 1, 1
    ).getValues().some(r =>
      String(r[0]).trim() === name
    )
  );
}


// Особисті нагадування адміністратора (зберігаються у Google Sheets).
const TASK_REMINDERS_TAB = 'Нагадування завдань';
const TASK_REMINDERS_HEAD = ['ID','Завдання ID','Одержувач','Тайтл','Розділ','Завдання','Дедлайн','Час','Прочитано','Надіслала'];
function taskRemindersSheet(create){
  const ss=monriSheet_();let sh=ss.getSheetByName(TASK_REMINDERS_TAB);
  if(!sh&&create){sh=ss.insertSheet(TASK_REMINDERS_TAB);sh.getRange(1,1,1,TASK_REMINDERS_HEAD.length).setValues([TASK_REMINDERS_HEAD]);sh.setFrozenRows(1)}
  return sh;
}
function reminderRowToObject(r){
  return {
    id:String(r[0]), taskId:String(r[1]), owner:String(r[2]),
    name:String(r[3]), chapter:Number(r[4]), label:String(r[5]),
    due:r[6] instanceof Date?r[6].toISOString():String(r[6]||''),
    created:r[7] instanceof Date?r[7].toISOString():String(r[7]||''),
    sender:String(r[9] || 'Адмінікс'),readAt:r[8] instanceof Date?r[8].toISOString():String(r[8]||'')
  };
}
function readTaskReminders(who){
  const sh=taskRemindersSheet(false);
  if(!sh||sh.getLastRow()<2)return [];
  return sh.getRange(2,1,sh.getLastRow()-1,TASK_REMINDERS_HEAD.length)
    .getValues().filter(r=>String(r[2])===String(who))
    .map(reminderRowToObject).reverse();
}
function readSentTaskReminders(){
  const sh=taskRemindersSheet(false);
  if(!sh||sh.getLastRow()<2)return [];
  return sh.getRange(2,1,sh.getLastRow()-1,TASK_REMINDERS_HEAD.length)
    .getValues().map(reminderRowToObject).reverse();
}
function createTaskReminder(q,who){
  if(!monriAdmin_(who))throw new Error('Лише адміністратор може надсилати нагадування');
  const task=readAssignments().find(t=>t.id===String(q.id));
  if(!task||task.state!=='У роботі')throw new Error('Активне завдання не знайдено');
  if(String(task.owner)===String(who))throw new Error('Нагадування призначене іншому учаснику');
  const sh=taskRemindersSheet(true);
  sh.appendRow(['R'+Utilities.getUuid().replace(/-/g,''),task.id,task.owner,safe(task.name),task.chapter,safe(task.label),new Date(task.due),new Date(),'',who]);
  sh.getRange(1,10).setValue('Надіслала');
  monriQueueReminder_(task, who);
}
function markReminderRead(q,who){
  const sh=taskRemindersSheet(false);if(!sh)throw new Error('Нагадування не знайдено');
  const rows=sh.getDataRange().getValues();const i=rows.findIndex((r,n)=>n>0&&String(r[0])===String(q.id));
  if(i<1||String(rows[i][2])!==String(who))throw new Error('Нагадування не знайдено');
  sh.getRange(i+1,9).setValue(new Date());
}

const MONRI_ADMINS_ = ['Коричка','Вівісі','Ніка'];
const MONRI_NICKS_ = ['Кроля','Руся','Маша','Маргарита','Христя','Сінко','Ліза','Марта','Аскорбінкі','Надя','Тася','христя.','Влада','Соля','Яна','Валерія','Вімун','Пінгвін','Ляля','Ваня','Таббі','Лі'];
const MONRI_REPORT_ = 'Запити Telegram';
const MONRI_OUT_ = 'Черга Telegram';
function monriProps_(){ return PropertiesService.getScriptProperties(); }
function monriSheet_(){
  const id = monriProps_().getProperty('MONRI_SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.getActive();
  if (!ss) throw Error('Вкажіть MONRI_SHEET_ID у властивостях скрипта');
  return ss;
}
function monriHash_(s){
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(s),Utilities.Charset.UTF_8)
    .map(x=>('0'+((x+256)%256).toString(16)).slice(-2)).join('');
}
function monriRandom_(){ return Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,''); }
function monriNorm_(v){ return String(v ?? '').normalize('NFC').trim().toLocaleLowerCase('uk').replace(/[’ʼ]/g,"'"); }
function monriAccounts_(){
  return Object.entries(monriProps_().getProperties()).filter(([k])=>k.startsWith('MONRI_ACC_')).map(([,v])=>JSON.parse(v));
}
function monriSave_(a){monriProps_().setProperty('MONRI_ACC_'+a.id,JSON.stringify(a));}
function monriAccount_(id){
  if (id===undefined||id===null) return null;
  const raw=monriProps_().getProperty('MONRI_ACC_'+id);
  return raw?JSON.parse(raw):null;
}
function monriAdmin_(who){const a=monriAccount_(who);return !!a?.active && a.role==='admin';}
function monriRequireAdmin_(who){if(!monriAdmin_(who))throw Error('Доступ лише для адміністраторок');}
function monriName_(id){return monriAccount_(id)?.nick||String(id);}
function monriPasswordDigest_(key,create=false){
  const props=monriProps_();
  let pepper=props.getProperty('MONRI_PASSWORD_PEPPER');
  if(!pepper&&create){pepper=monriRandom_();props.setProperty('MONRI_PASSWORD_PEPPER',pepper);}
  if(!pepper)return null;
  return Utilities.computeHmacSha256Signature(String(key),pepper,Utilities.Charset.UTF_8)
    .map(x=>('0'+((x+256)%256).toString(16)).slice(-2)).join('');
}
function monriLogin_(key){
  if(typeof key!=='string'||!key||key.length>160)return undefined;
  const legacy=monriHash_(key), digest=monriPasswordDigest_(key);
  return monriAccounts_().find(a=>a.active&&((a.passwordHash&&a.passwordHash===digest)||(a.hash&&a.hash===legacy)))?.id;
}
function monriPassCheck_(password){
  if(typeof password!=='string'||password.length<8||password.length>160||password!==password.trim()||/[\u0000-\u001f\u007f]/.test(password))
    throw Error('Пароль має містити 8–160 символів без пробілів на початку чи в кінці');
}
function monriStorePassword_(a,password,digest){
  a.passwordHash=digest||monriPasswordDigest_(password,true);a.displayPassword=password;delete a.hash;
  monriSave_(a);
  monriProps_().deleteProperty('MONRI_VIEW_'+a.id);
}
function monriApplyPassword_(a,password){
  monriPassCheck_(password);
  const old=monriHash_(password), digest=monriPasswordDigest_(password,true);
  if(monriAccounts_().some(x=>x.id!==a.id&&x.active&&(x.hash===old||x.passwordHash===digest)))
    throw Error('Такий пароль уже використовується. Оберіть інший.');
  monriStorePassword_(a,password,digest);
}
function monriChangePassword_(who,password){
  monriRequireAdmin_(who);
  const a=monriAccount_(who);
  if(!a?.active)throw Error(WRONG);
  monriApplyPassword_(a,password);
  return {changed:true,user:a.id,ver:API_VER};
}
function monriTeam_(){
  const p=monriProps_();
  return monriAccounts_().map(a=>({id:a.id,nick:a.nick,role:a.role,active:a.active,linked:!!a.tg,
    passwordAvailable:a.active&&!!(a.displayPassword||p.getProperty('MONRI_VIEW_'+a.id))})).sort((a,b)=>a.nick.localeCompare(b.nick,'uk'));
}
function monriReveal_(id,who){
  monriRequireAdmin_(who);
  const a=monriAccount_(id);
  if(!a?.active)throw Error('Акаунт неактивний');
  const password=a.displayPassword||monriProps_().getProperty('MONRI_VIEW_'+a.id);
  if(!password)throw Error('Цей пароль ще не перенесено. Задайте новий.');
  addLog(who,'Доступ до пароля',a.nick,'','Пароль','','Переглянуто');
  return {password};
}
// Editor-only housekeeping. Existing sign-in hashes, account IDs and Telegram bindings stay intact.
function monriCompactProperties(){
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const p=monriProps_(), existing=p.getProperties();
    let moved=0;const obsolete=[];
    for(const a of monriAccounts_()){
      const key='MONRI_VIEW_'+a.id, old=existing[key];
      if(!Object.prototype.hasOwnProperty.call(existing,key))continue;
      if(a.active&&!a.displayPassword&&old){
        if(!a.passwordHash||a.passwordHash!==monriPasswordDigest_(old)){
          // Keep the original value untouched when it doesn't match the current hash.
          continue;
        }
        a.displayPassword=old;
        monriSave_(a);moved++;
      }
      obsolete.push(key);
    }
    for(const key of obsolete)p.deleteProperty(key);
    const total=Object.keys(p.getProperties()).length;
    console.log('Готово. Перенесено паролів: '+moved+'. Властивостей залишилось: '+total+'.');
    if(total>50)console.log('Якщо список далі лише для перегляду, нічого не видаляйте вручну.');
  }finally{lock.releaseLock();}
}
function monriImportPasswords(){
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const p=monriProps_(), raw=p.getProperty('MONRI_IMPORT_PASSWORDS');
    if(!raw?.trim())throw Error('Спочатку додайте список у властивість MONRI_IMPORT_PASSWORDS');
    const text=raw.trim().replace(/^const\s+USERS\s*=\s*/,'').replace(/^\{\s*/,'').replace(/\s*\}\s*;?$/,'').replace(/,\s*$/,'');
    const planned=new Map();let base='';
    for(const entry of text.split(',')){
      const m=entry.match(/^\s*['"]([^'"\r\n]+)['"]\s*:\s*(?:([1-9]\d*)|['"]Адмінікс['"])\s*$/u);
      if(!m)throw Error('Неправильний формат списку. Вставте лише рядки пароль: ID.');
      monriPassCheck_(m[1]);
      if(!m[2]){
        if(base)throw Error('Рядок Адмінікс має бути один');
        base=m[1];continue;
      }
      const id=m[2];
      if(Number(id)>24||planned.has(id))throw Error('ID має бути унікальним числом від 1 до 24');
      planned.set(id,{password:m[1],role:'member',nick:MONRI_NICKS_[Number(id)-1]||('Учасниця №'+id)});
    }
    if(!base||planned.size!==24)throw Error('Для перенесення потрібні 24 номери й один рядок Адмінікс');
    MONRI_ADMINS_.forEach((nick,i)=>planned.set(nick,{password:base+['K','V','N'][i],role:'admin',nick}));
    const passwords=new Set(), others=monriAccounts_().filter(a=>a.active&&!planned.has(a.id));
    const patch={};
    for(const [id,x] of planned){
      monriPassCheck_(x.password);
      if(passwords.has(x.password))throw Error('У списку є однакові паролі');
      passwords.add(x.password);
      const digest=monriPasswordDigest_(x.password,true), old=monriHash_(x.password);
      if(others.some(a=>a.hash===old||a.passwordHash===digest))throw Error('Один пароль уже використовується іншим активним акаунтом');
      const prev=monriAccount_(id);
      // A deliberately suspended account stays suspended. V14 setup placeholders are enabled by migration.
      const suspended=!!prev?.suspended;
      const a={...prev,id,nick:prev?.nick||x.nick,role:x.role,active:!suspended};
      delete a.invite;delete a.inviteUntil;delete a.hash;
      if(!suspended){a.passwordHash=digest;a.displayPassword=x.password;}
      else{delete a.passwordHash;delete a.displayPassword;}
      patch['MONRI_ACC_'+id]=JSON.stringify(a);
    }
    p.setProperties(patch,false);
    for(const id of planned.keys())p.deleteProperty('MONRI_VIEW_'+id);
    p.deleteProperty('MONRI_IMPORT_PASSWORDS');
    console.log('Готово: перенесено 24 ID учасниць і 3 адмінські акаунти. Старі записи збережено.');
  }finally{lock.releaseLock();}
}
function monriManage_(q,who){
  monriRequireAdmin_(who);
  let a=monriAccount_(q.id);
  if(q.operation==='add'){
    const nick=String(q.nick||'').trim();
    if(!nick||nick.length>42||/^[=+@-]|[\u0000-\u001f]/.test(nick))throw Error('Вкажіть коректний нік');
    if(monriAccounts_().some(x=>monriNorm_(x.nick)===monriNorm_(nick))||monriNorm_(nick)===monriNorm_(LEGACY_ADMIN))throw Error('Цей нік уже є у списку');
    a={id:'u_'+monriRandom_().slice(0,24),nick,role:'member',active:true};
    monriApplyPassword_(a,q.password);
    addLog(who,'Команда',a.nick,'','Доступ','','Увімкнено');
    return snapshot(who);
  }
  if(!a)throw Error('Акаунт не знайдено');
  if(q.operation==='setPassword'){
    // Admin passwords can be shown to fellow admins, but changed only by the owner or script migration.
    if(a.role==='admin'&&a.id!==who)throw Error('Змінити пароль іншої адміністраторки тут не можна');
    a.active=true;delete a.suspended;
    monriApplyPassword_(a,q.password);
    addLog(who,'Доступ до пароля',a.nick,'','Пароль','','Змінено');
    return snapshot(who);
  }
  if(q.operation==='remove'){
    if(a.role==='admin')throw Error('Адмінські акаунти не можна вимикати через керування командою');
    a.active=false;a.suspended=true;delete a.hash;delete a.passwordHash;delete a.displayPassword;delete a.invite;delete a.inviteUntil;delete a.tg;delete a.link;delete a.linkUntil;
    monriSave_(a);monriProps_().deleteProperty('MONRI_VIEW_'+a.id);
    if(q.release===true){
      for(const t of readAssignments().filter(t=>t.owner===a.id&&t.state==='У роботі'&&t.kind!=='Власне')){
        monriTask_({operation:'remove',id:t.id},who,'web');
      }
    }
    addLog(who,'Команда',a.nick,'','Доступ','Активний','Вимкнено');
    return snapshot(who);
  }
  throw Error('Невідома дія команди');
}
function monriTab_(name,head,create){
  const ss=monriSheet_();let sh=ss.getSheetByName(name);
  if(!sh&&create){sh=ss.insertSheet(name);sh.appendRow(head);sh.setFrozenRows(1);}
  return sh;
}
function monriReportSheet_(create){
  return monriTab_(MONRI_REPORT_,['ID','Учасниця ID','Тайтл','Розділ','Тип','Стан','Створено','Рішення','Telegram ID'],create);
}
function monriReports_(){
  const sh=monriReportSheet_(false);if(!sh)return [];
  return sh.getDataRange().getValues().slice(1).filter(r=>r[5]==='Очікує')
    .map(r=>({id:String(r[0]),nick:monriName_(r[1]),name:String(r[2]),chapter:Number(r[3]),kind:String(r[4])}));
}
function monriResolve_(q,who){
  monriRequireAdmin_(who);
  const sh=monriReportSheet_(false);
  if(!sh)throw Error('Запит не знайдено');
  const rows=sh.getDataRange().getValues(), i=rows.findIndex((r,i)=>i>0&&String(r[0])===String(q.id)&&r[5]==='Очікує');
  if(i<1)throw Error('Запит уже вирішено або не знайдено');
  const r=rows[i], person=monriAccount_(r[1]);
  if(q.approve===true){
    if(!person?.active)throw Error('Учасниця більше не має доступу: відхиліть запит');
    const item={name:String(r[2]),chapter:Number(r[3]),kind:String(r[4])};
    const t=monriFindTask_(item);
    if(t)throw Error('Завдання вже взяте: відхиліть запит');
    changeMyTask({...item,operation:'add'},person.id,'review');
    const made=monriFindTask_(item);
    if(!made)throw Error('Не вдалося створити запис виконання');
    try{monriTask_({operation:'complete',id:made.id,value:true},person.id,'review');}
    catch(e){try{if(monriFindTask_(item)?.id===made.id)changeMyTask({operation:'remove',id:made.id},person.id,'review');}catch(_){}throw e;}
  }
  const status=q.approve===true?'Підтверджено':'Відхилено';
  sh.getRange(i+1,6).setValue(status);
  sh.getRange(i+1,8).setValue(who);
  addLog(who,'Запит Telegram',r[2],r[3],r[4],'Очікує',status);
  if(person?.active&&person.tg)monriEnqueue_(person.tg,'',status+': '+r[2]+' · розділ '+r[3]+' · '+r[4],person.id);
  return snapshot(who);
}
function monriFindTask_(x){return readAssignments().find(t=>t.name===x.name&&t.chapter===Number(x.chapter)&&t.kind===x.kind&&t.state==='У роботі');}
function monriTask_(q,who,source){
  const before=q.operation==='add'?null:readAssignments().find(t=>t.id===String(q.id));
  changeMyTask(q,who,source);
  const after=q.operation==='add'&&q.kind!=='Власне'?monriFindTask_(q):null;
  const item=before||after;
  if(!item||item.kind==='Власне')return;
  const operation=q.operation;
  if(operation==='complete'&&(q.value!==true||before.state==='Виконано'))return;
  if(['add','remove','deadline'].includes(operation))addLog(who,'Рух завдання',item.name,item.chapter,item.kind,operation,source);
  if(source!=='tg-group')monriQueueEvent_(item,operation,who,q.due,source==='web'||source==='review');
}
function monriLinkCode_(who){
  const a=monriAccount_(who);
  if(!a?.active)throw Error(WRONG);
  const props=monriProps_(),bot=props.getProperty('MONRI_TG_BOT_NAME')||'';
  if(!props.getProperty('MONRI_TG_START')||!/^\w{5,32}$/.test(bot))throw Error('Telegram ще не підключено');
  if(a.tg)return {linked:true};
  const token=monriRandom_().slice(0,36);
  a.link=monriHash_(token);a.linkUntil=Date.now()+10*60000;monriSave_(a);
  return {url:'https://t.me/'+bot+'?start='+token};
}

function monriTgConfig_(){
  const p=monriProps_();
  return {token:(p.getProperty('MONRI_TG_TOKEN')||'').trim(),chat:(p.getProperty('MONRI_TG_CHAT_ID')||'').trim(),
    thread:(p.getProperty('MONRI_TG_THREAD_ID')||'').trim(),start:Number(p.getProperty('MONRI_TG_START'))||0};
}
function monriTg_(c,method,data){
  if(!/^[0-9]+:[A-Za-z0-9_-]+$/.test(c.token))throw Error('Токен Telegram не налаштовано');
  let res;
  try{
    res=UrlFetchApp.fetch('https://api.telegram.org/bot'+c.token+'/'+method,{
      method:'post',contentType:'application/json',payload:JSON.stringify(data),muteHttpExceptions:true
    });
  }catch(err){
    const why=String(err?.message||err);
    if(/permission|authoriz|external_request|scope|дозвіл|повноваження/i.test(why))throw Error('Apps Script не має дозволу UrlFetchApp на зовнішні запити');
    if(/allowlist|whitelist|not allowed|blocked|заборонено/i.test(why))throw Error('Зовнішній доступ до api.telegram.org заблоковано налаштуваннями проєкту або організації');
    if(/timed? out|timeout|перевищено час/i.test(why))throw Error('Telegram не відповів вчасно');
    if(/dns|resolve|address unavailable|connection|network|з’єднання/i.test(why))throw Error('Google Apps Script не зміг встановити з’єднання з api.telegram.org');
    throw Error('Запит до api.telegram.org не відправлено; перевірте дозвіл UrlFetchApp');
  }
  let out;
  try{out=JSON.parse(res.getContentText());}
  catch(_){throw Error('Telegram повернув відповідь, яку не вдалося прочитати');}
  if(!out.ok){const e=Error('Помилка Telegram ('+Number(out.error_code)+')');e.code=Number(out.error_code);e.retry=Number(out.parameters?.retry_after)||0;throw e;}
  return out.result;
}
// Editor-only diagnostics. Never call sendMessage and never show credentials or message text.
function monriCheckTelegram(){
  const c=monriTgConfig_();
  if(!c.token){console.log('Не знайдено властивість MONRI_TG_TOKEN');return;}
  if(!/^\d+:[A-Za-z0-9_-]+$/.test(c.token)){
    console.log('Неправильний формат MONRI_TG_TOKEN. Потрібен тільки токен, без лапок і Bot API URL.');return;
  }
  let bot;
  try{bot=monriTg_(c,'getMe',{});}
  catch(e){console.log('Перевірка бота: '+(e.code===401?'HTTP 401. Telegram не прийняв токен.':e.message));return;}
  const configured=(monriProps_().getProperty('MONRI_TG_BOT_NAME')||'').trim();
  console.log('Telegram HTTP 200. Бот: @'+bot.username+'. Privacy Mode: '+(bot.can_read_all_group_messages?'вимкнено':'увімкнено або не підтверджено')+'.');
  if(configured!==bot.username)console.log('MONRI_TG_BOT_NAME не збігається: впишіть '+bot.username+' без @.');
  try{
    if(monriTg_(c,'getWebhookInfo',{}).url){
      console.log('У цього бота є вебхук. Перевірку гілок через getUpdates не запущено.');
      return;
    }
    if(c.start){console.log('Бот уже запущений. Діагностика не читала чергу.');return;}
    monriInspectTopics();
  }catch(e){console.log('Перевірка гілок: '+e.message);}
}
function monriInspectTopics(){
  const c=monriTgConfig_();
  if(c.start)throw Error('Діагностика лише до запуску');
  const batch=monriTg_(c,'getUpdates',{limit:100,timeout:0,allowed_updates:['message']});
  console.log(JSON.stringify(batch.filter(x=>x.message?.chat?.type==='supergroup').map(x=>{
    const m=x.message;
    return {chat:String(m.chat.id),thread:m.message_thread_id||null,topic:!!m.is_topic_message,time:new Date(m.date*1000).toISOString()};
  })));
}
function monriEnableTelegram(){
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const p=monriProps_(),c=monriTgConfig_();const name=p.getProperty('MONRI_TG_BOT_NAME')||'';
    if(!/^-[0-9]+$/.test(c.chat)||!/^[1-9][0-9]*$/.test(c.thread)||!/^\w{5,32}$/.test(name)||!p.getProperty('MONRI_SHEET_ID'))throw Error('Заповніть властивості Telegram і таблиці');
    if(monriTg_(c,'getMe',{}).username!==name)throw Error('Ім’я бота не відповідає токену');
    if(monriTg_(c,'getWebhookInfo',{}).url)throw Error('Спочатку вимкніть вебхук цього бота');
    if(!c.start)p.setProperty('MONRI_TG_START',String(Math.floor(Date.now()/1000)+1));
    if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='monriPollTelegram'))ScriptApp.newTrigger('monriPollTelegram').timeBased().everyMinutes(1).create();
  }finally{lock.releaseLock();}
}
function monriStopTelegram(){
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    monriProps_().deleteProperty('MONRI_TG_START');
    for(const t of ScriptApp.getProjectTriggers())if(t.getHandlerFunction()==='monriPollTelegram')ScriptApp.deleteTrigger(t);
  }finally{lock.releaseLock();}
}
function monriPlace_(m,c){
  if(!c.start||!m?.from||m.from.is_bot||m.sender_chat||Number(m.date)<c.start)return '';
  if(m.chat?.type==='private')return 'tg-private';
  if(String(m.chat?.id)!==c.chat||m.chat.type!=='supergroup')return '';
  const thread=String(m.message_thread_id||'');
  if(c.thread==='1'){
    const parent=String(m.reply_to_message?.message_thread_id||'');
    return (thread==='1'||(!thread&&!m.is_topic_message&&(!parent||parent==='1')))?'tg-group':'';
  }
  return thread===c.thread?'tg-group':'';
}
const MONRI_TITLE_TAGS_ = Object.freeze({
  'відьма':'Відьмине зілля',
  'передрузі':'Комплекс друзів дитинства',
  'білявасучка':'Рядовий провідник',
  'кличко':'Головні герої опинились у пастці мого маєтку',
  'звідниця':'Не хочу бути звідницею',
  'зоря':'Зачекай там, де падає зоря',
  'офісники':'Розлучення - легко, кохання - даремно',
  'штири':'Один із чотирьох',
  'кулісікі':'За кулісами',
  'неприк':'Вкорінена несправедливість',
  'блядство':'Виборола посаду очільниці пропащої вʼязниці',
  'іменники':'Під тиском іменованого',
  'шкандаль':'Аморальний скандал',
  'серунчик':'Заради твого вбивства',
  'марево':'Марево',
  'троян':'Ласкаво просимо до трояндового маєтку',
  'сало':'Жорстокість порятунку',
  'зимокрай':'Зимокрай',
  'солянка':'Солоне студентське серце',
  'заручка':'Заручена з незрячим герцогом',
  'валька':'Рай Валентайн',
  'дохлики':'Гірка журавлина',
  'ісусік':'Я став Богом у грі жахів',
  'крила':'На крилах пристрасті',
  'літо':'Літнє кохання',
  'аборт':'Примарні пошепти',
  'геройка':'Безтурботне життя всесильної покоївки',
  'приблуда':'Ніч пробудження',
  'дітьо':'Від герцога мені потрібна лише дитина',
  'сливка':'Не розчави сливку',
  'цяця':'Моя обіцянка',
  'мітла':'Щастя летить на мітлі',
  'тучка':'Безмежна туга',
  'гречка':'Кохання приходить у місячну ніч',
  'наркіт':'Блідо-блакитні очі',
  'погань':'Лиходій, поглинутий бажанням',
  'роботяжка':'Навіть потрапивши у жахи, мушу працювати',
  'аркадія':'Аркадія',
  'благо':'Благословенна ніч',
  'паладік':'Хіба мій чоловік не був паладином?',
  'пеніс':'Кохання : Нуль',
  'мертвиця':'Чому ти так одержимий мною, якщо я вже мертва',
  'орхідея':'Допоки не стану орхідеєю',
  'смердючки':'У запаху',
  'сектанти':'Хай зійде для тебе світанок',
  'меч':'Те, чому не судилося статися'
});
function monriTitleKey_(v){
  return monriNorm_(v).replace(/'/g,'').replace(/[^\p{L}\p{N}]+/gu,' ').trim()
    .split(/\s+/).map(w=>({'лише':'лиш','опинилися':'опинились'}[w]||w)).join(' ');
}
function monriAliases_(){
  const raw=monriProps_().getProperty('MONRI_TG_ALIASES')||'{}';
  let configured=[];
  try{configured=Object.entries(JSON.parse(raw)).filter(([,v])=>typeof v==='string').map(([k,v])=>[monriNorm_(k.trim().replace(/^#/,'')),v.trim()]);}catch(_){}
  return configured.concat(Object.entries(MONRI_TITLE_TAGS_));
}
function monriTitle_(x){
  const rows=mainSheet().getDataRange().getValues(), col=rows[0].indexOf('Назва');
  if(col<0)throw Error('Не знайдено колонку назв');
  const names=[...new Set(rows.slice(1).map(r=>String(r[col]).trim()).filter(Boolean))];
  const options=monriAliases_().filter(([tag])=>tag===x).map(([,name])=>name);
  for(const name of options){
    const hits=names.filter(n=>monriTitleKey_(n)===monriTitleKey_(name));
    if(hits.length===1)return hits[0];
    if(hits.length>1)throw Error('Для #'+x+' знайдено кілька тайтлів. Завдання не змінено.');
  }
  const exact=names.filter(n=>monriNorm_(n).replace(/\s+/g,'_')===x);
  if(exact.length===1)return exact[0];
  throw Error('Не знайдено тайтл для #'+x+'. Завдання не змінено.');
}
function monriSmallTag_(name){
  const key=monriTitleKey_(name);
  const known=Object.entries(MONRI_TITLE_TAGS_).concat(monriAliases_()).find(([tag,title])=>key&&monriTitleKey_(title)===key&&/^[\p{L}\p{N}_]+$/u.test(tag));
  return known?'#'+known[0]:(key?'#'+key.replace(/ /g,'_'):'');
}
function monriParse_(s){
  const v=monriNorm_(s);
  const m=v.match(/^#([\p{L}\p{N}_'\-]+)\s+([1-9]\d*)\s+(клін|переклад|тайп|звуки)\s+\/([вгсд])(?:\s+(\d{2})\.(\d{2})\.(\d{4}))?$/u);
  if(!m){
    if(/^#/.test(v)&&/\s\/[вгсд](?:\s|$)/u.test(v))throw Error('Формат: #дітьо 35 переклад /в або #дітьо 35 переклад /д 20.12.2026');
    return null;
  }
  const op={в:'add',г:'complete',с:'remove',д:'deadline'}[m[4]], chapter=Number(m[2]);
  if(!Number.isSafeInteger(chapter))throw Error('Некоректний розділ');
  if((op==='deadline')!==!!m[5])throw Error('Дату додайте лише після /д: ДД.ММ.РРРР');
  return {alias:m[1],chapter,kind:{клін:'Клін',переклад:'Переклад',тайп:'Тайп',звуки:'Звуки'}[m[3]],operation:op,due:m[5]?[m[7],m[6],m[5]].join('-'):''};
}
function monriCheckFree_(item){
  if(monriFindTask_(item))throw Error('Це завдання вже взяте');
  const t=monriSheet_().getSheetByName(TAB), rows=t?t.getDataRange().getValues():[];
  const row=rows.slice(1).find(r=>String(r[0]).trim()===item.name&&Number(r[1])===item.chapter), col=HEAD.indexOf(item.kind);
  if(!row||col<2)throw Error('Такого завдання немає');
  if(row[col]===true)throw Error('Завдання вже виконано');
  const stats=mainSheet().getDataRange().getValues(),h=stats[0],n=h.indexOf('Назва'),pub=h.indexOf('Викладено'),sounds=h.indexOf('Звуки');
  const title=stats.slice(1).find(r=>String(r[n]).trim()===item.name);
  if(pub>=0&&item.chapter<=Number(title?.[pub]||0))throw Error('Розділ уже викладено');
  if(item.kind==='Звуки'&&sounds>=0&&(title?.[sounds]===false||/^(false|ні|0)$/i.test(String(title?.[sounds]))))throw Error('Для цього тайтлу звуки вимкнені');
}
function monriCreateReport_(item,a,id){
  const sh=monriReportSheet_(true), rows=sh.getDataRange().getValues().slice(1);
  if(rows.some(r=>String(r[8])===String(id)||r[5]==='Очікує'&&String(r[1])===a.id&&r[2]===item.name&&Number(r[3])===item.chapter&&r[4]===item.kind))
    return 'Такий запит уже очікує підтвердження.';
  sh.appendRow(['R'+monriRandom_().slice(0,20),a.id,safe(item.name),item.chapter,item.kind,'Очікує',new Date(),'',String(id)]);
  return 'Запит передано адміністраторкам.';
}
function monriTgAction_(m,source,uid){
  const message=String(m.text||'');const tg=String(m.from.id);
  if(source==='tg-private'){
    const start=message.trim().match(/^\/start(?:\s+([a-f0-9]{36}))?$/);
    if(start){
      if(!start[1])return 'Для прив’язки відкрийте Монрінет → Особистий кабінет → Прив’язати Telegram.';
      const hash=monriHash_(start[1]),a=monriAccounts_().find(b=>b.active&&b.link===hash&&b.linkUntil>Date.now());
      if(!a)return 'Посилання недійсне, використане або прострочене.';
      if(monriAccounts_().some(b=>b.id!==a.id&&b.active&&b.tg===tg))return 'Цей Telegram уже прив’язано до іншого акаунта.';
      if(a.tg&&a.tg!==tg)return 'Акаунт уже прив’язано до іншого Telegram.';
      a.tg=tg;delete a.link;delete a.linkUntil;monriSave_(a);
      return 'Telegram прив’язано до акаунта '+a.nick+'.';
    }
  }
  const a=monriAccounts_().find(b=>b.active&&b.tg===tg);
  if(!a&&source==='tg-group')return '';
  let item=monriParse_(message);
  if(!item)return '';
  if(!a)return 'Спершу прив’яжіть Telegram в особистому кабінеті Монрінету.';
  item={...item,name:monriTitle_(item.alias)};
  const t=monriFindTask_(item);
  if(item.operation==='add'){
    if(t) return t.owner===a.id?'Ти вже взяла це завдання.':'Це завдання закріплене за іншою учасницею.';
    monriTask_(item,a.id,source);return monriReportText_(item,'add',a.id);
  }
  if(!t&&item.operation==='complete'){monriCheckFree_(item);return monriCreateReport_(item,a,uid);}
  if(!t)return 'Активне завдання не знайдено.';
  if(t.owner!==a.id&&!(item.operation==='deadline'&&monriAdmin_(a.id)))return 'Це завдання закріплене за іншою учасницею.';
  monriTask_({...item,id:t.id,value:true},a.id,source);
  return monriReportText_(t,item.operation,a.id,item.due);
}
function monriOut_(create){return monriTab_(MONRI_OUT_,['ID','Чат','Гілка','Текст','ID учасниці','Стан','Готовність','Спроби','Відповідь на'],create);}
function monriEnqueue_(chat,thread,text,person,reply){
  try{
    if(!monriTgConfig_().start)return;
    const sh=monriOut_(true);
    sh.appendRow([monriRandom_().slice(0,24),String(chat),String(thread||''),safe(String(text).slice(0,3500)),person||'','Очікує',new Date(),0,reply||'']);
    return {sh,row:sh.getLastRow()};
  }catch(_){console.warn('Не вдалося записати повідомлення Telegram у чергу');}
}
function monriReportText_(t,op,who,due){
  const status={add:'взято в роботу',complete:'виконано',remove:'скасовано',deadline:'дедлайн змінено'}[op];
  if(!status)return '';
  const owner=String(t.owner||who);
  const tag=monriSmallTag_(t.name);
  const dueText=due?' - '+String(due).slice(0,10).split('-').reverse().join('.'):'';
  return [String(t.name),'Розділ '+t.chapter+' - '+monriNorm_(t.label||t.kind)+' - '+monriName_(owner),
    (tag?tag+' - ':'')+status+dueText].join('\n');
}
function monriQueueEvent_(t,op,who,due,sendNow){
  const c=monriTgConfig_();if(!c.start||!c.chat||!t||t.kind==='Власне')return;
  const message=monriReportText_(t,op,who,due);
  if(!message)return;
  const entry=monriEnqueue_(c.chat,c.thread,message);
  if(entry&&sendNow){
    try{monriDeliver_(c,entry.sh,entry.row,entry.sh.getRange(entry.row,1,1,9).getValues()[0]);}
    catch(_){console.warn('Повідомлення із сайту лишилося в черзі Telegram');}
  }
}
function monriQueueReminder_(t,who){
  const a=monriAccount_(t.owner);if(!a?.active||!a.tg)return;
  const due=t.due?Utilities.formatDate(new Date(t.due),'Europe/Kyiv','dd.MM.yyyy'):'';
  monriEnqueue_(a.tg,'',monriName_(who)+' надіслала нагадування: '+t.name+' · розділ '+t.chapter+' · '+t.label+(due?' · дедлайн '+due:''),a.id);
}
function monriDeliver_(c,sh,row,data){
  const [id,chat,thread,message,person,state,ready,tries,reply]=data;
  if(state!=='Очікує'||new Date(ready).getTime()>Date.now())return 'skip';
  const a=person?monriAccount_(person):null;
  if(person&&(!a?.active||String(a.tg)!==String(chat))){sh.getRange(row,6).setValue('Скасовано');return 'skip';}
  if(!person&&String(chat)!==c.chat&&String(chat).startsWith('-')){sh.getRange(row,6).setValue('Скасовано');return 'skip';}
  const p={chat_id:String(chat),text:String(message)};
  if(thread&&String(thread)!=='1')p.message_thread_id=Number(thread);
  if(reply)p.reply_parameters={message_id:Number(reply),allow_sending_without_reply:true};
  try{monriTg_(c,'sendMessage',p);sh.getRange(row,6).setValue('Надіслано');return 'sent';}
  catch(e){
    const n=Number(tries)+1;
    sh.getRange(row,6,1,3).setValues([[([400,401,403].includes(e.code)||n>=8)?'Помилка':'Очікує',new Date(Date.now()+1000*Math.max(e.retry||0,60*Math.min(n,15))),n]]);
    return e.code===429?'rate-limit':'failed';
  }
}
function monriFlush_(c){
  const sh=monriOut_(false); if(!sh)return;
  const rows=sh.getDataRange().getValues();
  let attempts=0;
  for(let i=1;i<rows.length&&attempts<12;i++){
    const outcome=monriDeliver_(c,sh,i+1,rows[i]);
    if(outcome==='rate-limit')break;
    if(outcome!=='skip')attempts++;
  }
}
function monriPollTelegram(){
  const lock=LockService.getScriptLock();if(!lock.tryLock(1000))return;
  try{
    const c=monriTgConfig_();if(!c.start)return;
    const props=monriProps_(), offset=Number(props.getProperty('MONRI_TG_OFFSET'))||0;
    let batch=[];
    try{batch=monriTg_(c,'getUpdates',{offset,limit:12,timeout:0,allowed_updates:['message']});}
    catch(e){console.warn('Не вдалося отримати оновлення Telegram: '+(e.code||'мережа'));}
    for(const u of batch){
      const m=u.message,source=monriPlace_(m,c);
      if(source && m.text){
        let response;
        try{response=monriTgAction_(m,source,u.update_id);}
        catch(e){response=e.message||'Не вдалося виконати дію.';}
        if(response)monriEnqueue_(String(m.chat.id),source==='tg-group'?c.thread:'',response,'',m.message_id);
      }
      props.setProperty('MONRI_TG_OFFSET',String(Number(u.update_id)+1));
    }
    monriFlush_(c);
  }finally{lock.releaseLock();}
}


// Telegram webhook via Cloudflare Worker. Do not expose MONRI_TG_WEBHOOK_SECRET in HTML.
function monriWebhook_(q){
  const p=monriProps_(), secret=p.getProperty('MONRI_TG_WEBHOOK_SECRET')||'';
  if(!secret || String(q.secret||'')!==secret)throw Error('Webhook: доступ заборонено');
  const c=monriTgConfig_();
  if(!c.start)throw Error('Telegram вимкнено');
  const u=q.update;
  if(!u||!Number.isSafeInteger(Number(u.update_id)))throw Error('Неправильне оновлення Telegram');
  const id=Number(u.update_id),last=Number(p.getProperty('MONRI_TG_OFFSET'))||0;
  if(id<last)return {ok:true,duplicate:true};
  const m=u.message,source=monriPlace_(m,c);
  if(source&&m.text){
    let response;
    try{response=monriTgAction_(m,source,id);}
    catch(e){response=e.message||'Не вдалося виконати дію.';}
    if(response){
      const chat=String(m.chat.id), thread=source==='tg-group'?c.thread:'';
      const item=monriEnqueue_(chat,thread,response,'',m.message_id);
      if(item){
        try{monriDeliver_(c,item.sh,item.row,item.sh.getRange(item.row,1,1,9).getValues()[0]);}
        catch(e){console.warn('Відповідь залишилася в черзі');}
      }
    }
  }
  p.setProperty('MONRI_TG_OFFSET',String(id+1));
  // Website events are sent immediately; this flushes any delayed outgoing messages.
  monriFlush_(c);
  return {ok:true};
}
// Run ONCE from the Apps Script editor after deploying the Cloudflare Worker.
function monriEnableWebhook(){
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const p=monriProps_(),c=monriTgConfig_();
    const url=(p.getProperty('MONRI_TG_WEBHOOK_URL')||'').trim();
    if(!/^https:\/\/[^\s]+\.workers\.dev\/[^\s]*$/.test(url))throw Error('Вкажіть URL Cloudflare Worker у MONRI_TG_WEBHOOK_URL');
    if(!p.getProperty('MONRI_TG_WEBHOOK_SECRET'))throw Error('Вкажіть MONRI_TG_WEBHOOK_SECRET');
    if(!c.chat||!c.token||!p.getProperty('MONRI_TG_BOT_NAME'))throw Error('Спершу налаштуйте Telegram');
    if(!c.start)p.setProperty('MONRI_TG_START',String(Math.floor(Date.now()/1000)+1));
    // Set webhook first; do not delete polling triggers if registration fails.
    monriTg_(c,'setWebhook',{url,allowed_updates:['message'],drop_pending_updates:false,secret_token:p.getProperty('MONRI_TG_WEBHOOK_SECRET')});
    for(const t of ScriptApp.getProjectTriggers())if(t.getHandlerFunction()==='monriPollTelegram')ScriptApp.deleteTrigger(t);
    console.log('Webhook увімкнено. Хвилинний тригер видалено.');
  }finally{lock.releaseLock();}
}
// Return to existing one-minute polling if needed.
function monriRestorePolling(){
  const c=monriTgConfig_();
  monriTg_(c,'deleteWebhook',{drop_pending_updates:false});
  monriEnableTelegram();
  console.log('Повернено опитування раз на хвилину.');
}
