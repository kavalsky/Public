/**
 * Phone backend for the practice log. Lives inside the spreadsheet
 * (Extensions > Apps Script) and can only touch that one spreadsheet.
 * @OnlyCurrentDoc
 */
var PAGE = 'https://kavalsky.github.io/Public/practice/';
var MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July',
              'August', 'September', 'October', 'November', 'December'];
var LETTERS = 'SMTWTFS';
var DAY = 86400000;
var FIRST_COL = 3;   // new months start in column C
var FIRST_ROW = 3;   // rows 1-2 hold weekday letters and day numbers
var FOOD = /^food/i;

/* ---------- menu in the spreadsheet ---------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Phone app')
    .addItem('Show phone link', 'showLink')
    .addItem('Reset key (disconnects phones)', 'resetKey')
    .addToUi();
}

function showLink() {
  var html = '<style>body{font:14px Arial;margin:4px}input{width:100%;box-sizing:border-box;padding:6px;margin:6px 0}' +
    '#q{margin:12px 0}a{word-break:break-all}</style>' +
    'Web app URL (from Deploy, ends in /exec):<input id="u"><button id="b">Make link</button>' +
    '<div id="q"></div><div id="m"></div>' +
    '<script src="https://cdnjs.cloudflare.com/ajax/libs/qrcodejs/1.0.0/qrcode.min.js"></script><script>' +
    'var u=document.getElementById("u"),q=document.getElementById("q"),m=document.getElementById("m");' +
    'function show(r){q.innerHTML="";m.textContent="";if(r.url)u.value=r.url;if(r.error){m.textContent=r.error;return}if(!r.link)return;' +
    'new QRCode(q,{text:r.link,width:240,height:240,correctLevel:QRCode.CorrectLevel.L});' +
    'm.textContent="Scan with the iPhone camera. The link contains your private key, so do not share it. ";' +
    'var a=document.createElement("a");a.href=r.link;a.target="_blank";a.textContent="Open here";m.appendChild(a)}' +
    'function go(v){google.script.run.withSuccessHandler(show).withFailureHandler(function(e){m.textContent=e.message}).makeLink(v)}' +
    'document.getElementById("b").onclick=function(){go(u.value)};go("");</script>';
  SpreadsheetApp.getUi().showModalDialog(
    HtmlService.createHtmlOutput(html).setWidth(420).setHeight(470), 'Phone link');
}

function makeLink(url) {
  var p = PropertiesService.getScriptProperties();
  url = String(url || p.getProperty('URL') || '').trim();
  if (!url) return {};
  var m = url.match(/^https:\/\/script\.google\.com\/macros\/s\/([\w-]+)\/exec$/);
  if (!m) return { url: url, error: 'That is not a web app URL ending in /exec.' };
  p.setProperty('URL', url);
  if (!p.getProperty('KEY')) p.setProperty('KEY', newKey_());
  return { url: url, link: PAGE + '#u=' + m[1] + '&k=' + p.getProperty('KEY') };
}

function resetKey() {
  PropertiesService.getScriptProperties().setProperty('KEY', newKey_());
  SpreadsheetApp.getUi().alert('Done. Use "Show phone link" to connect your phone again.');
}

function newKey_() {
  return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
}

/* ---------- web app ---------- */

function doGet() {
  return ContentService.createTextOutput('Practice log backend is running.');
}

function doPost(e) {
  var out, lock = null;
  try {
    var q = JSON.parse(e.postData.contents);
    var key = PropertiesService.getScriptProperties().getProperty('KEY');
    if (!key || q.key !== key) {
      out = { error: 'Wrong key. Open "Show phone link" in the spreadsheet again.', auth: false };
    } else {
      if (q.action !== 'load') { lock = LockService.getScriptLock(); lock.waitLock(20000); }
      if (q.action === 'load') out = { months: q.months.slice(0, 4).map(safeLoad_) };
      else if (q.action === 'set') out = { results: q.items.slice(0, 300).map(trySet_) };
      else if (q.action === 'newMonth') out = { months: [newMonth_(q.month)] };
      else out = { error: 'Unknown action' };
      if (lock) SpreadsheetApp.flush();
    }
  } catch (err) {
    out = { error: String(err && err.message || err) };
  } finally {
    if (lock) lock.releaseLock();
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- reading the layout ---------- */

function iso_(ms) { return new Date(ms).toISOString().slice(0, 10); }
function parseMonth_(s) {
  var m = /^(\d{4})-(\d{2})$/.exec(s);
  if (!m || +m[2] < 1 || +m[2] > 12) throw new Error('Bad month ' + s);
  return { y: +m[1], m: +m[2] - 1 };
}
function shift_(s, n) {
  var p = parseMonth_(s);
  return iso_(Date.UTC(p.y, p.m + n, 1)).slice(0, 7);
}

/**
 * The tab for a month, or null. Tabs differ: the days may start in column B, C or E, start mid-month,
 * or have weekly totals between them. So every column is dated from its own heading, and the weekday
 * letters must mostly agree, so last year's "January" is never mistaken for this one.
 * days[i] is the date of column (col + i), or '' when that column is not a day.
 */
function findTab_(month) {
  var p = parseMonth_(month), ss = SpreadsheetApp.getActiveSpreadsheet();
  var names = [MONTHS[p.m] + ' ' + p.y, MONTHS[p.m]];
  for (var i = 0; i < names.length; i++) {
    var sh = ss.getSheetByName(names[i]);
    if (!sh || sh.getLastColumn() < 2) continue;
    var head = sh.getRange(1, 1, 2, sh.getLastColumn()).getDisplayValues();
    var first = -1;
    for (var c = 1; c < head[1].length && first < 0; c++) if (isDay_(head[1][c])) first = c;
    if (first < 0) continue;
    var a = date_(head, first, p.y, p.m), b = date_(head, first, p.y, p.m - 1);
    var best = b.match > a.match ? b : a;
    if (best.match < 0.3) continue;   // a wrong year agrees on 1 letter in 7; a few misnumbered days are fine
    return { sheet: sh, col: first + 1, days: best.days, rows: rows_(sh, first) };
  }
  return null;
}

function isDay_(s) { return /^\d{1,2}$/.test(s) && +s >= 1 && +s <= 31; }

/** Dates the headings, taking the first one to be in the given month; the month advances when the number drops. */
function date_(head, first, y, m) {
  var days = [], prev = 0, hits = 0, n = 0;
  for (var c = first; c < head[1].length; c++) {
    if (!isDay_(head[1][c])) { days.push(''); continue; }
    var d = Number(head[1][c]);
    if (d < prev) m++;
    prev = d; n++;
    var t = new Date(Date.UTC(y, m, d));
    days.push(iso_(+t));
    if (String(head[0][c]).charAt(0).toUpperCase() === LETTERS.charAt(t.getUTCDay())) hits++;
  }
  return { days: days, match: hits / n };
}

/**
 * With composer and piece columns, a row with only column A filled is a section heading, and a blank
 * composer repeats the one above. With a single name column, headings are the bold rows.
 */
function rows_(sh, labels) {
  var n = sh.getLastRow() - FIRST_ROW + 1, rows = [], sec = 'Pieces', who = '';
  if (n < 1) return rows;
  var range = sh.getRange(FIRST_ROW, 1, n, Math.min(labels, 2));
  var bold = labels === 1 ? range.getFontWeights() : null;
  range.getDisplayValues().forEach(function (v, i) {
    var a = v[0].trim(), b = bold ? '' : v[1].trim();
    if (bold ? a && bold[i][0] === 'bold' : a && !b) { sec = a; who = ''; return; }
    if (bold) { b = a; a = ''; }
    if (!b) return;
    if (a) who = a;
    rows.push({ r: FIRST_ROW + i, sec: sec, who: who, what: b });
  });
  return rows;
}

function safeLoad_(month) {
  try { return load_(month); }
  catch (err) { return { month: month, exists: false, error: String(err && err.message || err) }; }
}

function load_(month) {
  var t = findTab_(month);
  if (!t) return { month: month, exists: false };
  if (!t.rows.length) return { month: month, exists: true, days: t.days, rows: [] };
  var last = t.rows[t.rows.length - 1].r;
  var vals = t.sheet.getRange(FIRST_ROW, t.col, last - FIRST_ROW + 1, t.days.length).getValues();
  t.rows.forEach(function (row) {
    row.vals = vals[row.r - FIRST_ROW].map(function (v) {
      if (typeof v === 'number') return Math.round(v * 100) / 100;
      v = String(v).trim();
      return v === '.' ? '' : v;   // a dot marks a day that was not played
    });
    if (FOOD.test(row.what))
      row.colors = t.sheet.getRange(row.r, t.col, 1, t.days.length).getFontColors()[0];
  });
  return { month: month, exists: true, days: t.days, rows: t.rows };
}

/* ---------- writing ---------- */

function trySet_(it) {
  try { set_(it); return { ok: true }; }
  catch (err) { return { error: String(err && err.message || err) }; }
}

function findRow_(t, it) {
  var hits = t.rows.filter(function (r) {
    return r.sec === it.sec && r.who === it.who && r.what === it.what;
  });
  var exact = hits.filter(function (r) { return r.r === it.r; });
  return exact[0] || (hits.length === 1 ? hits[0] : null);
}

function set_(it) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(it.date)) throw new Error('Bad date');
  var v = String(it.v);
  if (!/^(x|\d+(\.\d+)?)?$/.test(v)) throw new Error('Bad value for ' + it.what);
  if (it.c && !/^#[0-9a-f]{6}$/i.test(it.c)) throw new Error('Bad colour');
  var month = it.date.slice(0, 7);
  // The first and last weeks appear in two tabs, so keep both copies the same.
  [0, -1, 1].forEach(function (n) {
    var t = findTab_(shift_(month, n));
    var col = t ? t.days.indexOf(it.date) : -1;
    var row = col < 0 ? null : findRow_(t, it);
    if (!row) {
      if (n === 0) throw new Error(it.what + ' was not found in the ' + month + ' tab');
      return;
    }
    var cell = t.sheet.getRange(row.r, t.col + col);
    if (v === '') cell.clearContent();
    else cell.setValue(v === 'x' ? 'x' : Number(v));
    if (it.c && v) cell.setFontColor(it.c);
  });
}

/** Copies the previous month's tab, relabels the days, and keeps only the days both months share. */
function newMonth_(month) {
  if (findTab_(month)) return load_(month);
  var src = findTab_(shift_(month, -1));
  if (!src) throw new Error('There is no tab for the previous month to copy');
  if (src.col !== FIRST_COL || src.days.indexOf('') >= 0 || new Date(src.days[0]).getUTCDay() !== 0)
    throw new Error('The previous month has a different layout, so create this tab in the spreadsheet');
  var p = parseMonth_(month), ss = SpreadsheetApp.getActiveSpreadsheet();
  var first = Date.UTC(p.y, p.m, 1), end = Date.UTC(p.y, p.m + 1, 0);
  var start = first - new Date(first).getUTCDay() * DAY;
  var n = Math.ceil(((end - start) / DAY + 1) / 7) * 7, old = src.days.length;
  var name = ss.getSheetByName(MONTHS[p.m]) ? MONTHS[p.m] + ' ' + p.y : MONTHS[p.m];

  var last = src.sheet.getLastRow(), rowsN = last - FIRST_ROW + 1;
  var body = src.sheet.getRange(FIRST_ROW, FIRST_COL, rowsN, old).getValues();
  var days = [], letters = [], nums = [], i;
  for (i = 0; i < n; i++) {
    var d = new Date(start + i * DAY);
    days.push(iso_(+d)); letters.push(LETTERS.charAt(d.getUTCDay())); nums.push(d.getUTCDate());
  }
  var from = days.map(function (d) { return src.days.indexOf(d); });

  var sh = src.sheet.copyTo(ss).setName(name);
  if (n > old) {
    sh.insertColumnsAfter(FIRST_COL + old - 1, n - old);
    var rows = sh.getMaxRows();
    sh.getRange(1, FIRST_COL, rows, n - old)
      .copyTo(sh.getRange(1, FIRST_COL + old, rows, n - old), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    for (i = 0; i < n - old; i++) sh.setColumnWidth(FIRST_COL + old + i, sh.getColumnWidth(FIRST_COL + i));
  } else if (n < old) {
    sh.deleteColumns(FIRST_COL + n, old - n);
  }
  sh.getRange(1, 1).setValue(name);
  sh.getRange(1, FIRST_COL, 1, n).setValues([letters]);
  sh.getRange(2, FIRST_COL, 1, n).setNumberFormat('0').setValues([nums]);
  sh.getRange(FIRST_ROW, FIRST_COL, rowsN, n).setValues(body.map(function (row) {
    return from.map(function (f) { return f < 0 ? '' : row[f]; });
  }));
  src.rows.forEach(function (r) {
    if (!FOOD.test(r.what)) return;
    var c = src.sheet.getRange(r.r, FIRST_COL, 1, old).getFontColors()[0];
    sh.getRange(r.r, FIRST_COL, 1, n).setFontColors([from.map(function (f) { return f < 0 ? '#0000ff' : c[f]; })]);
  });
  ss.setActiveSheet(sh);
  ss.moveActiveSheet(src.sheet.getIndex());
  SpreadsheetApp.flush();
  return load_(month);
}
