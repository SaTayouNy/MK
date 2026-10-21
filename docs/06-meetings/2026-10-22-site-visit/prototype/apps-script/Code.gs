/**
 * МК · прототип. Меню «МК»: запись рейса из листа «Ввод рейса», форма ввода в окне,
 * защита справочников и формул.
 * Установка: Расширения → Apps Script → вставить этот файл как Code.gs,
 * добавить HTML-файл с именем Form (содержимое Form.html) → Сохранить → обновить таблицу.
 */
const SHEET_JOURNAL = 'Журнал';
const SHEET_DICT = 'Справочники';
const SHEET_FORM = 'Ввод рейса';
const FORMULA_COLS = [1, 14, 15, 16, 17, 18]; // A, N, O, P, Q, R — считаются сами

function onOpen() {
  SpreadsheetApp.getUi().createMenu('МК')
    .addItem('Записать рейс из листа «Ввод рейса»', 'submitFromSheet')
    .addItem('Открыть форму ввода (окно)', 'showForm')
    .addSeparator()
    .addItem('Защитить справочники и формулы', 'protectSheets')
    .addToUi();
}

function readList_(col, firstRow, lastRow) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_DICT);
  return sh.getRange(col + firstRow + ':' + col + lastRow).getValues()
    .map(function (r) { return r[0]; })
    .filter(function (v) { return v !== '' && v !== null; });
}

/** Списки для формы. Вызывается из Form.html. */
function getLists() {
  return {
    places: readList_('A', 4, 40),
    trucks: readList_('E', 4, 40),
    drivers: readList_('K', 4, 60),
    mats: readList_('M', 4, 40),
    ways: readList_('R', 4, 10),
    sources: readList_('T', 4, 10),
    shifts: readList_('V', 4, 5)
  };
}

function showForm() {
  const html = HtmlService.createHtmlOutputFromFile('Form').setWidth(440).setHeight(680);
  SpreadsheetApp.getUi().showModalDialog(html, 'Новый рейс');
}

function toDate_(v) {
  if (v instanceof Date) return v;
  const p = String(v).split('-');
  return new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
}

function validate_(t) {
  const need = ['date', 'shift', 'truck', 'driver', 'src', 'dst', 'mat', 'w'];
  for (let i = 0; i < need.length; i++) {
    if (t[need[i]] === '' || t[need[i]] === null || t[need[i]] === undefined) {
      throw new Error('Не заполнено обязательное поле: ' + need[i]);
    }
  }
  if (t.src === t.dst) throw new Error('«Откуда» и «Куда» не могут совпадать.');
  const w = Number(String(t.w).replace(',', '.'));
  if (!(w > 0 && w <= 60)) throw new Error('Вес должен быть числом от 0 до 60 т.');
  t.w = w;
  return t;
}

/** Добавляет рейс в журнал и возвращает результат проверки системы. */
function appendTrip_(t) {
  validate_(t);
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_JOURNAL);
  const colB = sh.getRange(2, 2, sh.getMaxRows() - 1, 1).getValues();
  let row = -1;
  for (let i = 0; i < colB.length; i++) {
    if (colB[i][0] === '') { row = i + 2; break; }
  }
  if (row === -1) { sh.insertRowsAfter(sh.getMaxRows(), 500); row = colB.length + 2; }
  sh.getRange(row, 2, 1, 12).setValues([[
    toDate_(t.date), t.shift, new Date(), t.truck, t.driver, t.src, t.dst, t.mat, t.w,
    t.way || 'Не указан (старые данные)', t.source || 'Не указан (старые данные)', t.comment || ''
  ]]);
  // если строка ниже заранее протянутых формул — копируем формулы со строки выше
  FORMULA_COLS.forEach(function (c) {
    if (sh.getRange(row, c).getFormula() === '') {
      sh.getRange(row - 1, c).copyTo(sh.getRange(row, c));
    }
  });
  SpreadsheetApp.flush();
  return { row: row, check: sh.getRange(row, 18).getValue(), op: sh.getRange(row, 16).getValue() };
}

/** Вызывается из окна формы (Form.html). */
function submitTrip(t) {
  return appendTrip_(t);
}

/** Запись из листа «Ввод рейса» (жёлтые поля C4:C14). */
function submitFromSheet() {
  const ui = SpreadsheetApp.getUi();
  const f = SpreadsheetApp.getActive().getSheetByName(SHEET_FORM);
  const v = f.getRange('C4:C14').getValues().map(function (r) { return r[0]; });
  const check = String(f.getRange('C17').getValue());
  if (check.charAt(0) === '⚠') {
    const ans = ui.alert('Система предупреждает', check + '\n\nВсё равно записать?', ui.ButtonSet.YES_NO);
    if (ans !== ui.Button.YES) return;
  }
  try {
    const res = appendTrip_({ date: v[0], shift: v[1], truck: v[2], driver: v[3], src: v[4], dst: v[5],
                              mat: v[6], w: v[7], way: v[8], source: v[9], comment: v[10] });
    f.getRange('C11').clearContent();   // вес — для следующего рейса
    f.getRange('C14').clearContent();   // комментарий
    SpreadsheetApp.getActive().toast('Строка ' + res.row + ': ' + res.op + ' · ' + res.check, 'Рейс записан', 6);
  } catch (e) {
    ui.alert('Рейс не записан', e.message, ui.ButtonSet.OK);
  }
}

/**
 * Демонстрация уровней доступа: справочники и формулы может менять только владелец файла.
 * Важно: защита ограничивает ПРАВКУ, а не ПРОСМОТР. Чтобы кто-то не видел лист вовсе,
 * этот лист выносится в отдельный файл (так и сделаем на этапе 1).
 */
function protectSheets() {
  const ss = SpreadsheetApp.getActive();
  const me = Session.getEffectiveUser();
  const lock = function (p) {
    p.removeEditors(p.getEditors());
    if (p.canDomainEdit()) p.setDomainEdit(false);
    p.addEditor(me);
  };
  lock(ss.getSheetByName(SHEET_DICT).protect().setDescription('Справочники — правит администратор'));
  const j = ss.getSheetByName(SHEET_JOURNAL);
  const last = j.getMaxRows();
  [['A2:A' + last, 'Номер строки'], ['N2:R' + last, 'Расчётные колонки журнала']].forEach(function (x) {
    lock(j.getRange(x[0]).protect().setDescription(x[1]));
  });
  ['Сводка', 'Остатки', 'Дробилки', 'Выработка', 'Качество данных', 'Доступы'].forEach(function (name) {
    const s = ss.getSheetByName(name);
    if (!s) return;
    const p = s.protect().setDescription(name + ' — только просмотр');
    const free = [];
    ['B3', 'D3'].forEach(function (a) { free.push(s.getRange(a)); });
    if (name === 'Остатки') free.push(s.getRange('C6:D40'));
    p.setUnprotectedRanges(free);
    lock(p);
  });
  ss.toast('Справочники, формулы и сводные листы защищены. Менять можно только жёлтые ячейки.', 'Доступы', 6);
}
