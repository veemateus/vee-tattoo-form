/**
 * Vee Tattoo — request form backend (Google Apps Script)
 *
 * Lives inside Vee's own Google Sheet (Extensions > Apps Script).
 * Each request from the form becomes one row in the "Pedidos" tab,
 * uploads go to a Drive folder, and Vee gets an email alert.
 * No other service sees the data.
 */

const SHEET_NAME = 'Pedidos';
const FOLDER_NAME = 'Vee TTT — pedidos (uploads)';
const MAX_FILES = 5;
const MAX_FILE_BYTES = 10 * 1024 * 1024;

// Column order in the sheet. The first block comes from the form;
// the last block is for Vee (and the Claude follow-up run) to fill in.
const COLUMNS = [
  ['received', 'Received'],
  ['lang', 'Language'],
  ['name', 'Name'],
  ['pronouns', 'Pronouns'],
  ['email', 'Email'],
  ['instagram', 'Instagram'],
  ['where', 'Lisbon / Oslo'],
  ['live', 'Local / traveller'],
  ['kind', 'Type'],
  ['flash', 'Wannado'],
  ['idea', 'Idea'],
  ['about', 'About them'],
  ['styles', 'Styles'],
  ['topics', 'Topics'],
  ['colour', 'Colour'],
  ['placement', 'Placement & size'],
  ['when', 'When'],
  ['dates', 'Dates mentioned'],
  ['budget', 'Budget'],
  ['source', 'Found me via'],
  ['sourceDetail', 'Which post / who'],
  ['files', 'Uploads'],
  ['minutes', 'Minutes to fill'],
  ['device', 'Device'],
  ['referrer', 'Came from (site)'],
  // Filled later, not by the form:
  ['stage', 'Stage'],
  ['firstReply', 'First reply sent'],
  ['quoted', 'Quoted (€)'],
  ['sessionDate', 'Session date'],
  ['deposit', 'Deposit (€)'],
  ['depositDate', 'Deposit paid on'],
  ['notes', 'Notes'],
  // Added 15 Dec 2026: what the person ticked before sending (privacy notice + 18+).
  ['consent', 'Consent']
];

// Limits against someone flooding the form (rows, Drive space, email quota).
const MAX_REQUESTS_PER_HOUR = 15;
const MAX_EVENTS_PER_HOUR = 1500;
// Anonymous step events older than this are deleted by cleanUpOldEvents().
const EVENTS_KEEP_DAYS = 90;

// Codes from the form, written to the sheet in plain English.
const LABELS = {
  where: { lisbon: 'Almada / Lisbon', oslo: 'Oslo', either: 'Either' },
  live: { local: 'Local', traveller: 'Traveller' },
  kind: { flash: 'Wannado (flash)', idea: 'Own idea', guide: 'Guidance' },
  colour: { colour: 'Colour', bw: 'Black and grey', open: 'Open' },
  when: { month: 'This month', soon: 'Next 2–3 months', later: 'Later', norush: 'No rush' },
  budget: { b150: 'Up to €150', b300: '€150–300', b600: '€300–600', b1000: '€600–1000', unsure: 'Not sure' },
  source: { instagram: 'Instagram', friend: 'Recommendation', search: 'Search', ai: 'AI search', site: 'Website',
            covenant: 'Covenant Tattoo', monolitt: 'Monolitt', event: 'Event', other: 'Other' },
  lang: { pt: 'PT', en: 'EN' }
};

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.type === 'event') {
      if (overLimit('events', MAX_EVENTS_PER_HOUR)) return json({ ok: false, error: 'busy' });
      return logEvent(body);
    }

    // Spam guard: hidden field filled in, or sent faster than a person could.
    if (body.website || (body.elapsed && body.elapsed < 8000)) return json({ ok: true });

    const a = body.answers || {};
    if (!a.email || !a.name || !a.placement) return json({ ok: false, error: 'missing' });
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(clean(a.email))) return json({ ok: false, error: 'email' });
    if (overLimit('requests', MAX_REQUESTS_PER_HOUR)) return json({ ok: false, error: 'busy' });

    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const sheet = getSheet();
      const received = new Date();
      const folder = getFolder().createFolder(
        Utilities.formatDate(received, 'Europe/Lisbon', 'yyyy-MM-dd HHmm') + ' — ' + clean(a.name).slice(0, 60));
      const uploads = saveFiles(body.files || [], folder);
      const pdf = savePdf(a, body.lang, received, uploads, folder);

      const row = COLUMNS.map(([key]) => {
        if (key === 'received') return received;
        if (key === 'lang') return LABELS.lang[body.lang] || body.lang || '';
        if (key === 'files') return folder.getUrl();
        if (key === 'stage') return 'new';
        if (key === 'minutes') return body.elapsed ? Math.round(body.elapsed / 6000) / 10 : '';
        if (key === 'device') return clean(body.device);
        if (key === 'referrer') return sheetSafe(clean(body.ref));
        return sheetSafe(label(key, a[key]));
      });
      sheet.appendRow(row);
      notify(a, body.lang, received, folder, uploads, pdf);
    } finally {
      lock.releaseLock();
    }
    return json({ ok: true });
  } catch (err) {
    console.error(err);
    return json({ ok: false, error: 'server' });
  }
}

const EVENT_COLUMNS = ['Time', 'Visit', 'Event', 'Step', 'Language', 'Type', 'Device', 'Came from (site)', 'Link tag (?from=)'];
const EVENTS = ['step', 'submit', 'error'];

/** Anonymous step counts for the drop-off stats. No answers are stored here. */
function logEvent(b) {
  if (EVENTS.indexOf(b.event) < 0) return json({ ok: false });
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Events');
  if (!sh) {
    sh = ss.insertSheet('Events');
    sh.appendRow(EVENT_COLUMNS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, EVENT_COLUMNS.length).setFontWeight('bold');
  }
  const short = v => sheetSafe(clean(v).slice(0, 60));
  sh.appendRow([new Date(), short(b.sid), short(b.event), short(b.step), short(b.lang), short(b.kind),
                short(b.device), short(b.ref), short(b.from)]);
  return json({ ok: true });
}

/** Counts calls per hour in the script cache. True when the limit is reached. */
function overLimit(kind, max) {
  const cache = CacheService.getScriptCache();
  const key = kind + ':' + Utilities.formatDate(new Date(), 'UTC', 'yyyyMMddHH');
  const n = Number(cache.get(key) || 0);
  if (n >= max) return true;
  cache.put(key, String(n + 1), 3700);
  return false;
}

/** Deletes anonymous step events older than EVENTS_KEEP_DAYS. Runs daily once installCleanUp() was run. */
function cleanUpOldEvents() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Events');
  if (!sh || sh.getLastRow() < 2) return;
  const cutoff = new Date(Date.now() - EVENTS_KEEP_DAYS * 864e5);
  const times = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  let old = 0;
  while (old < times.length && times[old][0] instanceof Date && times[old][0] < cutoff) old++;
  if (old) sh.deleteRows(2, old);
}

/** Run once from the editor: makes cleanUpOldEvents run every night. */
function installCleanUp() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'cleanUpOldEvents')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('cleanUpOldEvents').timeBased().everyDays(1).atHour(4).create();
  cleanUpOldEvents();
}

function doGet() {
  return ContentService.createTextOutput('Vee Tattoo form backend is running.');
}

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(COLUMNS.map(c => c[1]));
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, COLUMNS.length).setFontWeight('bold');
    sheet.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm');
  }
  // Older sheets: add headers for columns added later (e.g. Consent) at the end.
  const width = sheet.getLastColumn();
  if (width < COLUMNS.length) {
    sheet.getRange(1, width + 1, 1, COLUMNS.length - width)
      .setValues([COLUMNS.slice(width).map(c => c[1])]).setFontWeight('bold');
  }
  return sheet;
}

/** Saves uploads into the request's folder. Returns the saved Drive files. */
function saveFiles(files, folder) {
  const saved = [];
  files.slice(0, MAX_FILES).forEach((f, i) => {
    if (!/^(image\/|application\/pdf$)/.test(f.type || '')) return;
    const bytes = Utilities.base64Decode(f.data || '');
    if (bytes.length > MAX_FILE_BYTES) return;
    const safe = String(f.name || 'file-' + (i + 1)).replace(/[^\w.\- ]+/g, '_').slice(0, 80);
    saved.push(folder.createFile(Utilities.newBlob(bytes, f.type, safe)));
  });
  return saved;
}

function getFolder() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) { /* folder was deleted: make a new one */ }
  }
  const folder = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('FOLDER_ID', folder.getId());
  return folder;
}

// The answers in reading order, with the labels Vee sees in the email and PDF.
const READ_ORDER = ['name', 'pronouns', 'email', 'instagram', 'where', 'live', 'kind', 'flash', 'idea', 'about',
  'styles', 'topics', 'colour', 'placement', 'when', 'dates', 'budget', 'source', 'sourceDetail', 'consent'];

function label(key, value) {
  const v = clean(value);
  return (LABELS[key] && LABELS[key][v]) || v;
}

function answersHtml(a, lang, received, uploads) {
  const head = Object.fromEntries(COLUMNS);
  const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const rows = READ_ORDER
    .map(k => [head[k], label(k, a[k])])
    .filter(([, v]) => v !== '')
    .map(([h, v]) => '<tr><th>' + esc(h) + '</th><td>' + esc(v).replace(/\n/g, '<br>') + '</td></tr>')
    .join('');
  const files = uploads.length
    ? '<p><b>Uploads:</b> ' + uploads.map(f => esc(f.getName())).join(', ') + '</p>' : '';
  return '<html><head><meta charset="utf-8"><style>' +
    'body{font-family:Helvetica,Arial,sans-serif;color:#111;font-size:12pt;line-height:1.45}' +
    'h1{font-size:18pt;text-transform:uppercase;margin:0 0 4px}p.m{color:#666;margin:0 0 16px;font-size:10pt}' +
    'table{border-collapse:collapse;width:100%}th{text-align:left;vertical-align:top;width:32%;padding:6px 8px;' +
    'border-bottom:1px solid #ddd;font-size:10pt;text-transform:uppercase;color:#444}td{padding:6px 8px;border-bottom:1px solid #ddd}' +
    '</style></head><body><h1>Pedido de tatuagem · ' + esc(clean(a.name)) + '</h1>' +
    '<p class="m">' + Utilities.formatDate(received, 'Europe/Lisbon', 'd MMM yyyy, HH:mm') + ' · ' +
    (LABELS.lang[lang] || lang) + '</p><table>' + rows + '</table>' + files + '</body></html>';
}

function savePdf(a, lang, received, uploads, folder) {
  const name = 'Pedido ' + Utilities.formatDate(received, 'Europe/Lisbon', 'yyyy-MM-dd') + ' — ' +
    clean(a.name).replace(/[^\w\- ]+/g, '').slice(0, 60) + '.pdf';
  const pdf = Utilities.newBlob(answersHtml(a, lang, received, uploads), 'text/html', 'request.html')
    .getAs('application/pdf').setName(name);
  folder.createFile(pdf);
  return pdf;
}

function notify(a, lang, received, folder, uploads, pdf) {
  const me = Session.getEffectiveUser().getEmail();
  const attachments = [pdf];
  let total = pdf.getBytes().length;
  uploads.forEach(f => {
    const b = f.getBlob(); const n = b.getBytes().length;
    if (total + n < 20 * 1024 * 1024) { attachments.push(b); total += n; }
  });
  const html = answersHtml(a, lang, received, uploads)
    .replace('</body>', '<p><a href="' + folder.getUrl() + '">Drive folder</a> · <a href="' +
      SpreadsheetApp.getActiveSpreadsheet().getUrl() + '">Lead tracker</a></p></body>');
  MailApp.sendEmail({
    to: me,
    replyTo: clean(a.email),
    subject: 'Pedido de tatuagem: ' + clean(a.name) + ' · ' + label('where', a.where) + ' · ' + label('kind', a.kind),
    body: READ_ORDER.map(k => [Object.fromEntries(COLUMNS)[k], label(k, a[k])]).filter(([, v]) => v)
      .map(([h, v]) => h + ': ' + v).join('\n') + '\n\nDrive: ' + folder.getUrl(),
    htmlBody: html,
    attachments: attachments
  });
}

function clean(v) {
  if (v == null) return '';
  return String(v).slice(0, 5000).trim();
}

/** Stops a typed answer being read as a spreadsheet formula. */
function sheetSafe(v) {
  return (typeof v === 'string' && /^[=+\-@]/.test(v)) ? "'" + v : v;
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}


/** Builds the "Stats" tab: live formulas over the Pedidos tab. Safe to run again. */
function setupStats() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  getSheet();
  let st = ss.getSheetByName('Stats');
  if (st) st.clear(); else st = ss.insertSheet('Stats');
  const col = key => {
    const i = COLUMNS.findIndex(c => c[0] === key) + 1;
    let s = '', n = i;
    while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  };
  const P = "'" + SHEET_NAME + "'!";
  const R = P + col('received') + '2:' + col('received');
  const range = k => P + col(k) + '2:' + col(k);

  // Month by month, last 12 months.
  st.getRange('A1').setValue('Month by month').setFontWeight('bold');
  st.getRange('A2:H2').setValues([['Month', 'Requests', 'Lisbon', 'Oslo', 'Travellers', 'Deposits paid', 'Conversion', 'Lost / cancelled']]).setFontWeight('bold');
  for (let i = 0; i < 12; i++) {
    const r = 3 + i;
    const start = 'A' + r, end = 'EOMONTH(A' + r + ',0)+1';
    st.getRange('A' + r).setFormula('=EDATE(DATE(YEAR(TODAY()),MONTH(TODAY()),1),' + (-i) + ')');
    const inMonth = R + ',">="&' + start + ',' + R + ',"<"&' + end;
    st.getRange('B' + r).setFormula('=COUNTIFS(' + inMonth + ')');
    st.getRange('C' + r).setFormula('=COUNTIFS(' + inMonth + ',' + range('where') + ',"Almada / Lisbon")');
    st.getRange('D' + r).setFormula('=COUNTIFS(' + inMonth + ',' + range('where') + ',"Oslo")');
    st.getRange('E' + r).setFormula('=COUNTIFS(' + inMonth + ',' + range('live') + ',"Traveller")');
    st.getRange('F' + r).setFormula('=COUNTIFS(' + inMonth + ',' + range('depositDate') + ',"<>")');
    st.getRange('G' + r).setFormula('=IF(B' + r + '=0,"",F' + r + '/B' + r + ')');
    st.getRange('H' + r).setFormula('=COUNTIFS(' + inMonth + ',' + range('stage') + ',"lost*")+COUNTIFS(' + inMonth + ',' + range('stage') + ',"cancel*")');
  }
  st.getRange('A3:A14').setNumberFormat('mmm yyyy');
  st.getRange('G3:G14').setNumberFormat('0%');

  // Drop-off: how many visits reached each step in the last 30 days (from the Events tab).
  const STEPS_ORDER = [['welcome', 'Opened the form'], ['email', 'Email'], ['name', 'Name'], ['where', 'Lisbon / Oslo'],
    ['live', 'Local / traveller'], ['kind', 'Type'], ['flash', '  Wannado (flash path)'], ['idea', '  Idea (own-idea path)'],
    ['about', '  About you (guidance path)'], ['styles', '  Styles (guidance)'], ['topics', '  Topics (guidance)'],
    ['colour', '  Colour (idea + guidance)'], ['refs', '  References (idea + guidance)'], ['place', 'Placement & size'],
    ['when', 'When'], ['budget', 'Budget'], ['source', 'Found me via'], ['insta', 'Instagram'], ['done', 'Sent']];
  if (!ss.getSheetByName('Events')) logEvent({ event: 'step', step: 'setup', sid: 'setup' });
  st.getRange('J1').setValue('Drop-off, last 30 days').setFontWeight('bold');
  st.getRange('J2:M2').setValues([['Step', 'Visits that got here', '% of visits', 'Lost before the next step']]).setFontWeight('bold');
  STEPS_ORDER.forEach(([id, name], i) => {
    const r = 3 + i;
    st.getRange('J' + r).setValue(name);
    st.getRange('K' + r).setFormula('=IFERROR(COUNTUNIQUE(FILTER(Events!B2:B,Events!D2:D="' + id +
      '",Events!A2:A>=TODAY()-30)),0)');
    st.getRange('L' + r).setFormula('=IF($K$3=0,"",K' + r + '/$K$3)');
  });
  // "Lost before the next step" only along the shared steps (path steps vary by type).
  const shared = STEPS_ORDER.map((s, i) => [s, 3 + i]).filter(([s]) => !s[1].startsWith('  '));
  shared.forEach(([s, r], i) => {
    if (i < shared.length - 1) st.getRange('M' + r).setFormula('=IF(K' + r + '=0,"",1-K' + shared[i + 1][1] + '/K' + r + ')');
  });
  st.getRange('L3:M' + (2 + STEPS_ORDER.length)).setNumberFormat('0%');
  const fr = 4 + STEPS_ORDER.length;
  st.getRange('J' + fr).setValue('Other, last 30 days').setFontWeight('bold');
  const recent = P + col('received') + '2:' + col('received') + ',">="&(TODAY()-30)';
  const other = [
    ['Visits that opened the form', '=K3'],
    ['Requests sent', '=COUNTIFS(' + recent + ')'],
    ['Open → sent', '=IF(K3=0,"",K' + (2 + STEPS_ORDER.length) + '/K3)'],
    ['Median minutes to fill', '=IFERROR(MEDIAN(FILTER(' + range('minutes') + ',' + R + '>=TODAY()-30)),"")'],
    ['Sent from a phone', '=IFERROR(COUNTIFS(' + recent + ',' + range('device') + ',"mobile")/COUNTIFS(' + recent + '),"")'],
    ['Visits from Instagram', '=IFERROR(COUNTUNIQUE(FILTER(Events!B2:B,ISNUMBER(SEARCH("instagram",Events!H2:H)),Events!A2:A>=TODAY()-30)),0)'],
    ['Days from request to first reply (median)', '=IFERROR(MEDIAN(FILTER(' + range('firstReply') + '-' + R + ',' + range('firstReply') + '<>"",' + R + '>=TODAY()-90)),"")'],
    ['Deposits by source, all time', '(see the block below)']
  ];
  other.forEach(([k, f], i) => {
    st.getRange('J' + (fr + 1 + i)).setValue(k);
    const cell = st.getRange('K' + (fr + 1 + i));
    if (f.startsWith('=')) cell.setFormula(f); else cell.setValue(f);
  });
  st.getRange('K' + (fr + 3)).setNumberFormat('0%');
  st.getRange('K' + (fr + 5)).setNumberFormat('0%');
  st.getRange('K' + (fr + 7)).setNumberFormat('0.0');
  const db = fr + 10;
  st.getRange('J' + db).setValue('Deposits by source (all time)').setFontWeight('bold');
  st.getRange('J' + (db + 1)).setFormula('=IFERROR(QUERY(' + P + 'A2:' + col(COLUMNS[COLUMNS.length - 1][0]) +
    ',"select ' + col('source') + ', count(' + col('received') + '), count(' + col('depositDate') + ') where ' +
    col('received') + ' is not null and ' + col('source') + ' <> \'\' group by ' + col('source') +
    ' label ' + col('source') + ' \'Found me via\', count(' + col('received') + ') \'Requests\', count(' + col('depositDate') + ') \'Deposits\'",0),"No data yet")');
  st.setColumnWidth(10, 260);

  // All-time breakdowns.
  const blocks = [['Found me via', 'source'], ['Which post / who', 'sourceDetail'], ['Budget', 'budget'],
                  ['Type', 'kind'], ['Lisbon / Oslo', 'where'], ['Local / traveller', 'live'], ['Stage', 'stage'], ['Language', 'lang']];
  let row = 17;
  blocks.forEach(([title, key]) => {
    st.getRange('A' + row).setValue(title + ' (all time)').setFontWeight('bold');
    const c = col(key), a = col('received');
    st.getRange('A' + (row + 1)).setFormula('=IFERROR(QUERY(' + P + 'A2:' + col(COLUMNS[COLUMNS.length - 1][0]) +
      ',"select ' + c + ', count(' + a + ') where ' + a + ' is not null and ' + c + ' <> \'\' group by ' + c +
      ' order by count(' + a + ') desc label ' + c + ' \'' + title + '\', count(' + a + ') \'Requests\'",0),"No data yet")');
    row += 14;
  });
  st.setColumnWidth(1, 200);
  st.setFrozenRows(0);
}

/** Run this once from the editor to create the tab and check everything works. */
function setupAndTest() {
  getSheet();
  getFolder();
  setupStats();
  doPost({ postData: { contents: JSON.stringify({
    lang: 'en', elapsed: 60000,
    answers: { email: Session.getEffectiveUser().getEmail(), name: 'TEST — delete me', where: 'lisbon',
               live: 'local', kind: 'idea', idea: 'Test request', colour: 'open', placement: 'Forearm, 10 cm',
               when: 'soon', budget: 'b300', source: 'other', sourceDetail: 'setup test' },
    files: []
  }) } });
}
