/**
 * RnSApp: приём отзывов из программы в эту Google Таблицу и перенос выбранных в issue на GitHub.
 *
 * Код вставляется в «Расширения → Apps Script» таблицы отзывов. Порядок настройки и формат
 * запроса — в README.md рядом. Таблица остаётся закрытой: программа отправляет отзыв на адрес
 * веб-приложения, а скрипт записывает его от имени владельца таблицы.
 */

const SHEET_NAME = 'Отзывы';
const HEADERS = ['Дата', 'Тип', 'Заголовок', 'Описание', 'Версия', 'Система', 'Файлы', 'Лог', 'ID', 'Статус', 'Issue'];
const COL = Object.fromEntries(HEADERS.map((name, index) => [name, index + 1]));
const TYPES = {
  bug: { title: 'Ошибка', label: 'bug' },
  idea: { title: 'Предложение', label: 'enhancement' },
};
const LIMITS = {
  perDay: 30, // адрес скрипта лежит в программе, его можно найти и слать мусор
  files: 5,
  fileBytes: 5 * 1024 * 1024,
  title: 200,
  text: 20000, // описание и лог; в ячейку помещается 50 000 символов
};
const FILE_TYPES = [
  'image/png',
  'image/jpeg',
  'text/plain',
  'text/csv',
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
];
const DEFAULT_REPO = 'atepart/RnSApp';
const FOLDER_NAME = 'RnSApp — файлы отзывов';
const STATUS_NEW = 'Новый';
const STATUS_ISSUE = 'В GitHub';
const TEST_PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Отзывы')
    .addItem('Создать issue для выделенных строк', 'createIssues')
    .addItem('Добавить тестовый отзыв', 'addTestReport')
    .addToUi();
}

/** Подготовить лист и папку для файлов. Запускается один раз из редактора и выдаёт разрешения. */
function setup() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', book.getId());
  const sheet = getSheet_();
  const folder = getFolder_();
  console.log(`Готово: лист «${sheet.getName()}», папка «${folder.getName()}» на Google Диске.`);
}

/** Открытый в браузере адрес веб-приложения показывает, что приём работает. */
function doGet() {
  return ContentService.createTextOutput('RnSApp: приём отзывов работает.');
}

/** Приём отзыва из программы: JSON в теле запроса, ответ {ok, id} или {ok: false, error}. */
function doPost(e) {
  let result;
  try {
    result = saveReport_(JSON.parse(e.postData.contents));
  } catch (error) {
    result = { ok: false, error: String((error && error.message) || error) };
  }
  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}

function saveReport_(report) {
  const clean = checkReport_(report);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = getSheet_();
    // Программа повторяет отправку, если не дождалась ответа: второй раз отзыв не записывается.
    if (findRow_(sheet, clean.id)) return { ok: true, id: clean.id, duplicate: true };
    countToday_();
    const folder = clean.files.length ? getFolder_() : null;
    const links = clean.files.map((blob) => folder.createFile(blob).getUrl());
    sheet.appendRow([
      new Date(),
      TYPES[clean.type].title,
      clean.title,
      clean.description,
      clean.version,
      clean.system,
      links.join('\n'),
      clean.log,
      clean.id,
      STATUS_NEW,
      '',
    ]);
    return { ok: true, id: clean.id };
  } finally {
    lock.releaseLock();
  }
}

function checkReport_(report) {
  if (!report || typeof report !== 'object') throw new Error('Пустой отзыв.');
  if (!Object.prototype.hasOwnProperty.call(TYPES, report.type)) throw new Error('Неизвестный тип отзыва.');
  const id = String(report.id || '');
  if (!/^[A-Za-z0-9-]{8,64}$/.test(id)) throw new Error('Нет идентификатора отзыва.');
  const title = text_(report.title, LIMITS.title);
  if (!title) throw new Error('Нет заголовка.');
  const files = Array.isArray(report.files) ? report.files : [];
  if (files.length > LIMITS.files) throw new Error(`Можно приложить не больше ${LIMITS.files} файлов.`);
  return {
    id,
    type: report.type,
    title,
    description: text_(report.description, LIMITS.text),
    version: text_(report.version, 50),
    system: text_(report.system, 200),
    log: text_(report.log, LIMITS.text),
    files: files.map(blob_),
  };
}

function text_(value, limit) {
  const text = String(value === undefined || value === null ? '' : value)
    .trim()
    .slice(0, limit);
  // Текст с = + - @ в начале таблица выполнила бы как формулу; апостроф делает его просто текстом.
  return /^[=+\-@]/.test(text) ? `'${text}` : text;
}

function blob_(file) {
  const type = String(file && file.type);
  if (FILE_TYPES.indexOf(type) < 0) throw new Error(`Файлы такого типа не принимаются: ${type}.`);
  const bytes = Utilities.base64Decode(String(file.data || ''));
  const megabytes = LIMITS.fileBytes / 1024 / 1024;
  if (!bytes.length || bytes.length > LIMITS.fileBytes) throw new Error(`Файл пустой или больше ${megabytes} МБ.`);
  const name = String(file.name || 'файл').replace(/[\\/]/g, '_').slice(0, 100);
  return Utilities.newBlob(bytes, type, name);
}

function findRow_(sheet, id) {
  const rows = sheet.getLastRow() - 1;
  if (rows < 1) return 0;
  const cell = sheet.getRange(2, COL['ID'], rows, 1).createTextFinder(id).matchEntireCell(true).findNext();
  return cell ? cell.getRow() : 0;
}

function countToday_() {
  const properties = PropertiesService.getScriptProperties();
  const today = Utilities.formatDate(new Date(), 'Etc/GMT', 'yyyy-MM-dd');
  const saved = JSON.parse(properties.getProperty('DAILY_COUNT') || '{}');
  const count = saved.day === today ? saved.count : 0;
  if (count >= LIMITS.perDay) throw new Error('Сегодня отзывов слишком много, отправьте завтра.');
  properties.setProperty('DAILY_COUNT', JSON.stringify({ day: today, count: count + 1 }));
}

function getSheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  const book = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  let sheet = book.getSheetByName(SHEET_NAME);
  if (!sheet) {
    const sheets = book.getSheets();
    const blank = sheets.length === 1 && sheets[0].getLastRow() === 0;
    sheet = blank ? sheets[0].setName(SHEET_NAME) : book.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  }
  return sheet;
}

function getFolder_() {
  const properties = PropertiesService.getScriptProperties();
  const id = properties.getProperty('FOLDER_ID');
  if (id) {
    try {
      const folder = DriveApp.getFolderById(id);
      if (!folder.isTrashed()) return folder;
    } catch (error) {
      // Папку удалили насовсем: создаём новую.
    }
  }
  const folder = DriveApp.createFolder(FOLDER_NAME);
  properties.setProperty('FOLDER_ID', folder.getId());
  return folder;
}

/** Меню «Отзывы → Создать issue для выделенных строк». */
function createIssues() {
  const ui = SpreadsheetApp.getUi();
  const properties = PropertiesService.getScriptProperties();
  const token = properties.getProperty('GITHUB_TOKEN');
  if (!token) {
    ui.alert('Сначала добавьте GITHUB_TOKEN: «Расширения → Apps Script → Настройки проекта → Свойства скрипта».');
    return;
  }
  const repo = properties.getProperty('GITHUB_REPO') || DEFAULT_REPO;
  const sheet = SpreadsheetApp.getActiveSheet();
  if (sheet.getName() !== SHEET_NAME) {
    ui.alert(`Выделите строки на листе «${SHEET_NAME}».`);
    return;
  }
  const rows = selectedRows_(sheet);
  if (!rows.length) {
    ui.alert('Выделите строки с отзывами.');
    return;
  }
  const created = [];
  const problems = [];
  rows.forEach((row) => {
    const values = sheet.getRange(row, 1, 1, HEADERS.length).getValues()[0];
    const value = (name) => values[COL[name] - 1];
    if (value('Issue')) {
      problems.push(`строка ${row}: issue уже есть`);
      return;
    }
    const result = postIssue_(repo, token, issueFor_(value, row));
    if (result.url) {
      sheet.getRange(row, COL['Issue']).setValue(result.url);
      sheet.getRange(row, COL['Статус']).setValue(STATUS_ISSUE);
      created.push(result.url);
    } else {
      problems.push(`строка ${row}: ${result.error}`);
    }
  });
  ui.alert([`Создано issue: ${created.length}`, ...created, ...problems].join('\n'));
}

function selectedRows_(sheet) {
  const rows = new Set();
  const selection = sheet.getActiveRangeList();
  if (!selection) return [];
  selection.getRanges().forEach((range) => {
    for (let row = Math.max(range.getRow(), 2); row <= Math.min(range.getLastRow(), sheet.getLastRow()); row += 1) {
      rows.add(row);
    }
  });
  return [...rows].sort((first, second) => first - second);
}

function issueFor_(value, row) {
  const typeName = String(value('Тип'));
  const type = Object.keys(TYPES).find((key) => TYPES[key].title === typeName);
  const files = String(value('Файлы') || '')
    .split('\n')
    .filter(Boolean).length;
  const date = value('Дата');
  const received =
    date instanceof Date ? Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') : String(date);
  const body = [
    quiet_(value('Описание')) || '_Без описания._',
    '',
    '---',
    `Версия: ${value('Версия') || '—'}`,
    `Система: ${value('Система') || '—'}`,
    `Получено: ${received}`,
    files ? `Файлов: ${files}, они в таблице отзывов (строка ${row}).` : 'Файлов нет.',
    '',
    '_Отзыв отправлен из программы RnSApp._',
  ].join('\n');
  return { title: `[${typeName}] ${quiet_(value('Заголовок'))}`, body, labels: type ? [TYPES[type].label] : [] };
}

/** Текст отзыва без упоминаний: «@имя» в issue отправило бы уведомление этому человеку. */
function quiet_(value) {
  return String(value || '')
    .trim()
    .replace(/@(?=\w)/g, '@​');
}

function postIssue_(repo, token, issue) {
  const response = UrlFetchApp.fetch(`https://api.github.com/repos/${repo}/issues`, {
    method: 'post',
    contentType: 'application/json',
    headers: {
      Authorization: `Bearer ${token}`,
      Accept: 'application/vnd.github+json',
      'X-GitHub-Api-Version': '2022-11-28',
    },
    payload: JSON.stringify(issue),
    muteHttpExceptions: true,
  });
  const code = response.getResponseCode();
  let data = {};
  try {
    data = JSON.parse(response.getContentText());
  } catch (error) {
    // Ответ не JSON: ниже показываем его начало.
  }
  if (code === 201) return { url: data.html_url };
  return { error: `GitHub ответил ${code}: ${data.message || response.getContentText().slice(0, 200)}` };
}

/** Меню «Отзывы → Добавить тестовый отзыв»: проверка приёма без программы. */
function addTestReport() {
  try {
    saveReport_({
      id: Utilities.getUuid(),
      type: 'bug',
      title: 'Проверка приёма отзывов',
      description: 'Тестовый отзыв из меню таблицы, его можно удалить.',
      version: 'тест',
      system: 'Google Apps Script',
      files: [{ name: 'test.png', type: 'image/png', data: TEST_PNG }],
    });
    tell_('Тестовый отзыв добавлен в конец листа «Отзывы».');
  } catch (error) {
    tell_(`Ошибка: ${(error && error.message) || error}`);
  }
}

function tell_(text) {
  try {
    SpreadsheetApp.getUi().alert(text);
  } catch (error) {
    console.log(text); // запуск из редактора: окна таблицы нет
  }
}
