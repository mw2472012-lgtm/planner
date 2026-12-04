// Personal / WORK sheets. The same code runs in both files.
// Works straight away (no permission needed):
//   Pick a Priority -> rows re-order (High, New, Medium, blank, Low). Only High sits at the very top.
//   Tick Done?/Bought? -> row is struck through and stays where it is. Overnight it moves to the bottom
//   of its own priority group, and every Sunday night done rows are deleted (both run by the Planner app's script).
//   Untick it -> strike-through comes off.
//   Pick a tab in Move to -> row moves to that tab.
//   Any change in a row -> Date modified shows today.
// Needs "Extras > Turn on extras" once in each file (Google asks you to Allow):
//   Tick the notes box -> pop-up for longer notes, emails and links.
//   Move to Personal / WORK -> row moves to the other file.
//   Personal file only: 10am email of High items + timed reminders (done rows are skipped).

const FILES = {
  Personal: '1_V6vrgl6jfVMnTlC40_zy7Sn7__FdjIFXh8avcVB3_A',
  WORK: '1ueRmxGq1M2oQX3TkOfiEPdLRHQ-Yw9h5eAbsH-C5tOc',
};
const EMAIL_TO = 'wells247@hotmail.com';
const TZ = 'Europe/London';

const TABS = ['To-do', 'To buy', 'Remember', 'Notes & ideas', 'To film'];

// Finds each column by its heading in row 1, so columns can be moved or added freely.
// Numbers are 1-based; 0 means the tab has no such column. To film has no Done/Move: Captured? keeps the row.
function layout_(sh) {
  if (!sh || TABS.indexOf(sh.getName()) < 0) return null;
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(x => String(x).trim());
  const f = re => h.findIndex(x => re.test(x)) + 1;
  let width = h.length;
  while (width > 0 && h[width - 1] === '') width--;
  return {
    prio: f(/^Priority$/i) || 1,
    text: 2,
    det: f(/📝/),
    area: f(/^(Area|Project)$/i),
    done: f(/^(Done|Bought)\?$/i),
    move: f(/^Move to$/i),
    date: f(/^Date modified$/i),
    remind: f(/Remind me on/i),
    repeat: f(/^Repeat$/i),
    width: width,
  };
}
const RANK = {'High': 0, 'New': 1, 'Medium': 2, '': 3, 'Low': 4};
const REPEAT_HRS = {'Every 1 hr': 1, 'Every 3 hrs': 3, 'Every 6 hrs': 6};
const REPEAT_START_HOUR = 9;   // a repeat set with a date but no time starts at 9am
const HAS_DETAILS = '#9fc5e8';

function thisFileName_(ss) {
  return ss.getId() === FILES.WORK ? 'WORK' : 'Personal';
}
function otherFileName_(ss) {
  return thisFileName_(ss) === 'WORK' ? 'Personal' : 'WORK';
}

// ---------- Simple trigger: runs for every edit, no permission needed ----------
function onEdit(e) {
  const sh = e.range.getSheet();
  if (e.range.getRow() < 2 || e.range.getNumRows() > 1 || e.range.getNumColumns() > 1) return;
  const L = layout_(sh);
  if (!L) return;
  const col = e.range.getColumn();
  const r = e.range.getRow();
  if (L.det && col === L.det) return;                                   // handled by the pop-up
  if (L.move && col === L.move && FILES[e.value]) return;                // handled by the cross-file move
  if (L.done && col === L.done) return doneChanged_(e, sh, L, r);
  if (L.move && col === L.move) return moveRow_(e, sh, L, r);
  if (col !== L.date && col <= L.width) stampDate_(sh, L, r);
  // Sort only once the row has text, so picking a priority before typing (or typing after) both work.
  const hasText = String(sh.getRange(r, L.text).getValue()).trim() !== '';
  const hasPrio = String(sh.getRange(r, L.prio).getValue()).trim() !== '';
  if (hasText && (col === L.prio || (col === L.text && hasPrio))) sortByPriority_(sh, L);
}

// Last row that has text in it (empty tick-boxes below don't count).
function lastDataRow_(sh, L) {
  const n = sh.getLastRow();
  if (n < 2) return 1;
  const t = sh.getRange(2, L.text, n - 1, 1).getValues();
  for (let i = t.length - 1; i >= 0; i--) if (String(t[i][0]).trim() !== '') return i + 2;
  return 1;
}

function stampDate_(sh, L, r) {
  if (!L.date) return;
  sh.getRange(r, L.date).setValue(Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy'));
}

// Ticked: struck through, stays where it is (it moves down its priority group overnight). Unticked: back to normal.
function doneChanged_(e, sh, L, r) {
  if (String(sh.getRange(r, L.text).getValue()).trim() === '') return;
  const ticked = String(e.value).toUpperCase() === 'TRUE';
  sh.getRange(r, L.text).setFontLine(ticked ? 'line-through' : 'none');
  stampDate_(sh, L, r);
  if (ticked) e.source.toast('Done ✓ It moves to the bottom of its priority overnight, and is cleared on Sunday.');
  else sortByPriority_(sh, L);
}

const isDone_ = (L, v) => !!L.done && v[L.done - 1] === true;

// 'yyyyMMdd' for a Date or a dd/mm/yyyy text date ('' if neither).
function dayOf_(d) {
  if (d instanceof Date) return Utilities.formatDate(d, TZ, 'yyyyMMdd');
  const m = String(d || '').match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  return m ? m[3] + ('0' + m[2]).slice(-2) + ('0' + m[1]).slice(-2) : '';
}

// Sorts with the sheet's own sort, so notes, colours and tick-boxes move with their row.
// Order: High, New, Medium, blank, Low. Within each, rows ticked done before today go last
// (rows ticked today stay where they are until the night). Empty rows go to the very bottom.
function sortByPriority_(sh, L) {
  const last = lastDataRow_(sh, L);
  if (last < 3) return;
  const n = last - 1;
  const helper = L.width + 1;
  const rows = sh.getRange(2, 1, n, L.width).getValues();
  const today = Utilities.formatDate(new Date(), TZ, 'yyyyMMdd');
  const keys = rows.map((p, i) => {
    let k = RANK[String(p[L.prio - 1]).trim()];
    if (k === undefined) k = 3;
    k = k * 2 + (isDone_(L, p) && (!L.date || dayOf_(p[L.date - 1]) < today) ? 1 : 0);
    if (String(p[L.text - 1]).trim() === '') k = 99;         // empty rows go to the bottom
    return [k * 100000 + i];
  });
  const hr = sh.getRange(2, helper, n, 1);
  hr.setValues(keys);
  sh.getRange(2, 1, n, helper).sort({column: helper, ascending: true});
  hr.clearContent();
}

// Move to another tab in the same file.
function moveRow_(e, sh, from, r) {
  const targetName = e.value;
  const tgt = e.source.getSheetByName(targetName);
  const to = layout_(tgt);
  if (!to || targetName === sh.getName()) return;
  e.range.clearContent();
  const v = sh.getRange(r, 1, 1, from.width).getValues()[0];
  if (v[from.text - 1] === '') return;
  const start = addRow_(tgt, to);
  // Priority, text, notes box (with its pop-up notes and colour) and area, matched by heading.
  ['prio', 'text', 'det', 'area'].forEach(k => {
    if (from[k] && to[k]) sh.getRange(r, from[k]).copyTo(tgt.getRange(start, to[k]));
  });
  if (to.det) tgt.getRange(start, to.det).setValue(false);
  stampDate_(tgt, to, start);
  sh.deleteRow(r);
  sortByPriority_(tgt, to);
  e.source.toast('Moved to ' + targetName);
}

// Uses the first empty row under the list. Dropdowns and tick-boxes already run down every column.
function addRow_(tgt, L) {
  const start = lastDataRow_(tgt, L) + 1;
  const dst = tgt.getRange(start, 1, 1, L.width);
  dst.clearContent();
  dst.clearNote();
  dst.setBackground(null);
  tgt.getRange(start, L.text).setWrap(true);
  if (L.det) tgt.getRange(start, L.det).setValue(false);
  if (L.done) tgt.getRange(start, L.done).setValue(false);
  return start;
}

// ---------- Installable trigger: needs "Turn on extras" once ----------
function onEditExtras(e) {
  const sh = e.range.getSheet();
  if (e.range.getRow() < 2 || e.range.getNumRows() > 1 || e.range.getNumColumns() > 1) return;
  const L = layout_(sh);
  if (!L) return;
  const col = e.range.getColumn();
  const r = e.range.getRow();
  if (L.det && col === L.det && String(e.value).toUpperCase() === 'TRUE') return openDetails_(sh, L, r, e.range);
  if (L.move && col === L.move && FILES[e.value] && e.value !== thisFileName_(e.source)) return moveToOtherFile_(e, sh, L, r);
}

function openDetails_(sh, L, r, cell) {
  cell.setValue(false);
  const text = String(sh.getRange(r, L.text).getValue());
  const t = HtmlService.createTemplateFromFile('Details');
  t.sheetName = sh.getName();
  t.row = r;
  t.task = text;
  t.details = cell.getNote();
  SpreadsheetApp.getUi().showModalDialog(t.evaluate().setWidth(640).setHeight(520), 'Details');
}

// Called from the pop-up. Finds the row again by its text, in case rows moved while it was open.
function saveDetails(sheetName, row, task, details) {
  const sh = SpreadsheetApp.getActive().getSheetByName(sheetName);
  const L = layout_(sh);
  let r = row;
  if (String(sh.getRange(r, L.text).getValue()) !== task) {
    const texts = sh.getRange(2, L.text, Math.max(sh.getLastRow() - 1, 1), 1).getValues();
    const i = texts.findIndex(x => String(x[0]) === task);
    if (i < 0) throw new Error('Could not find the row. It may have been moved or deleted.');
    r = i + 2;
  }
  const cell = sh.getRange(r, L.det);
  const clean = String(details || '').trim();
  cell.setNote(clean);
  cell.setBackground(clean ? HAS_DETAILS : null);
  stampDate_(sh, L, r);
  return true;
}

function moveToOtherFile_(e, sh, L, r) {
  const targetFile = e.value;
  e.range.clearContent();
  const v = sh.getRange(r, 1, 1, L.width).getValues()[0];
  if (v[L.text - 1] === '') return;
  const note = L.det ? sh.getRange(r, L.det).getNote() : '';
  const other = SpreadsheetApp.openById(FILES[targetFile]);
  const tgt = other.getSheetByName(sh.getName());
  const to = layout_(tgt);
  const start = addRow_(tgt, to);
  // Area is left blank: the two files have different areas.
  tgt.getRange(start, to.prio).setValue(v[L.prio - 1]);
  tgt.getRange(start, to.text).setValue(v[L.text - 1]);
  if (note && to.det) tgt.getRange(start, to.det).setNote(note).setBackground(HAS_DETAILS);
  stampDate_(tgt, to, start);
  if (to.remind && L.remind) tgt.getRange(start, to.remind).setValue(v[L.remind - 1]);
  if (to.repeat && L.repeat) tgt.getRange(start, to.repeat).setValue(v[L.repeat - 1]);
  sh.deleteRow(r);
  sortByPriority_(tgt, to);
  e.source.toast('Moved to ' + targetFile + ' > ' + sh.getName());
}

// ---------- Menu and one-time setup ----------
function onOpen() {
  register_();
  SpreadsheetApp.getUi().createMenu('Extras')
    .addItem('Turn on extras (one time)', 'turnOnExtras')
    .addItem('Open notes box for selected row', 'openDetailsForSelection')
    .addItem('Send me the High priority email now', 'sendDailyEmail')
    .addToUi();
}

// Leaves this script's ID on the sheet, so the Planner script can find it and keep it up to date from GitHub.
function register_() {
  try {
    const ss = SpreadsheetApp.getActive();
    const id = ScriptApp.getScriptId();
    const found = ss.createDeveloperMetadataFinder().withKey('plannerScriptId').find();
    if (found.length === 1 && found[0].getValue() === id) return;
    found.forEach(m => m.remove());
    ss.addDeveloperMetadata('plannerScriptId', id);
  } catch (err) {}
}

function openDetailsForSelection() {
  const sh = SpreadsheetApp.getActiveSheet();
  const L = layout_(sh);
  const r = sh.getActiveRange().getRow();
  if (!L || !L.det || r < 2) return SpreadsheetApp.getUi().alert('Select a row on To-do, To buy, Remember or Notes & ideas first.');
  openDetails_(sh, L, r, sh.getRange(r, L.det));
}

function turnOnExtras() {
  const ss = SpreadsheetApp.getActive();
  register_();
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onEditExtras').forSpreadsheet(ss).onEdit().create();
  if (thisFileName_(ss) === 'Personal') {
    ScriptApp.newTrigger('sendDailyEmail').timeBased().atHour(10).nearMinute(0).everyDays(1).inTimezone(TZ).create();
    ScriptApp.newTrigger('checkReminders').timeBased().everyMinutes(15).create();
    ss.toast('Extras on: notes pop-up, move to WORK, 10am email and reminders.', 'Done', 8);
  } else {
    ss.toast('Extras on: notes pop-up and move to Personal.', 'Done', 8);
  }
}

// ---------- Emails (run from the Personal file) ----------
// No emails at weekends. Weekend date-only reminders go in Monday's 10am email instead.
// (The "Send me the High priority email now" menu item still works any day.)
const isWeekend_ = d => Number(Utilities.formatDate(d, TZ, 'u')) >= 6;   // 6 = Saturday, 7 = Sunday

function sendDailyEmail(e) {
  const now = new Date();
  if (e && isWeekend_(now)) return;
  const today = Utilities.formatDate(now, TZ, 'yyyy-MM-dd');
  let high = '', due = '';
  const toClear = [];
  ['Personal', 'WORK'].forEach(f => {
    const ss = SpreadsheetApp.openById(FILES[f]);
    ['To-do'].forEach(tab => {                       // morning email: To-do tabs only
      const sh = ss.getSheetByName(tab);
      if (!sh || sh.getLastRow() < 2) return;
      const L = layout_(sh);
      const n = sh.getLastRow() - 1;
      const vals = sh.getRange(2, 1, n, L.width).getValues();
      const notes = L.det ? sh.getRange(2, L.det, n, 1).getNotes() : vals.map(() => ['']);
      vals.forEach((v, i) => {
        const text = v[L.text - 1];
        if (!text || isDone_(L, v)) return;            // done rows aren't in the email
        const extra = notes[i][0] ? '<br><span style="color:#666">' + esc_(notes[i][0]).replace(/\n/g, '<br>') + '</span>' : '';
        if (v[L.prio - 1] === 'High') high += '<li><b>' + f + ' &gt; ' + tab + ':</b> ' + esc_(text) + extra + '</li>';
        if (L.remind && v[L.remind - 1] instanceof Date) {
          const d = v[L.remind - 1];
          const dateOnly = d.getHours() === 0 && d.getMinutes() === 0;
          if (dateOnly && !REPEAT_HRS[v[L.repeat - 1]] && Utilities.formatDate(d, TZ, 'yyyy-MM-dd') <= today) {
            due += '<li><b>' + f + ':</b> ' + esc_(text) + extra + '</li>';
            toClear.push(sh.getRange(i + 2, L.remind));
          }
        }
      });
    });
  });
  let body = '<h3>High priority to-dos</h3>' + (high ? '<ul>' + high + '</ul>' : '<p>No to-dos marked High.</p>');
  if (due) body += '<h3>Reminders for today</h3><ul>' + due + '</ul>';
  // Top things to film (WORK > To film): High items not yet captured; if none, the first 3 open ones.
  let film = '';
  const fsh = SpreadsheetApp.openById(FILES.WORK).getSheetByName('To film');
  if (fsh && fsh.getLastRow() > 1) {
    const FL = layout_(fsh);
    const fv = fsh.getRange(2, 1, fsh.getLastRow() - 1, FL.width).getValues();
    const open = fv.filter(v => String(v[1]).trim() !== '' && v[4] !== true);
    let top = open.filter(v => v[0] === 'High');
    if (!top.length) top = open.filter(v => v[0] !== 'Low').slice(0, 3);
    film = top.map(v => '<li>' + esc_(v[1]) + ' <span style="color:#666">(' + esc_(v[3]) + ', ' + esc_(v[5]) + (v[8] ? ', file name ' + esc_(v[8]) : '') + ')</span></li>').join('');
  }
  body += '<h3>Top things to film</h3>' + (film ? '<ul>' + film + '</ul>' : '<p>Nothing on the To film list.</p>');
  body += '<p><a href="https://docs.google.com/spreadsheets/d/' + FILES.Personal + '/edit">Open Personal</a> · <a href="https://docs.google.com/spreadsheets/d/' + FILES.WORK + '/edit">Open WORK</a></p>';
  MailApp.sendEmail({to: EMAIL_TO, subject: 'Today: High priority to-dos (' + Utilities.formatDate(now, TZ, 'EEE d MMM') + ')', htmlBody: body});
  toClear.forEach(c => c.clearContent());
}

// Every 15 minutes: emails timed reminders that are due, then moves repeating ones forward.
// Repeats only run on the reminder's own day (from 9am if no time was set), and stop when the task is done.
function checkReminders() {
  const now = new Date();
  if (isWeekend_(now)) return;                           // no emails at weekends
  ['Personal', 'WORK'].forEach(f => {
    const ss = SpreadsheetApp.openById(FILES[f]);
    const sh = ss.getSheetByName('To-do');
    if (!sh || sh.getLastRow() < 2) return;
    const L = layout_(sh);
    if (!L.remind) return;
    const n = sh.getLastRow() - 1;
    const vals = sh.getRange(2, 1, n, L.width).getValues();
    const notes = L.det ? sh.getRange(2, L.det, n, 1).getNotes() : vals.map(() => ['']);
    vals.forEach((v, i) => {
      let d = v[L.remind - 1];
      const text = v[L.text - 1];
      if (!(d instanceof Date) || !text || isDone_(L, v)) return;
      const hrs = REPEAT_HRS[v[L.repeat - 1]];
      const dateOnly = d.getHours() === 0 && d.getMinutes() === 0;
      if (dateOnly && !hrs) return;                      // date-only goes in the 10am email
      if (dateOnly) d = new Date(d.getTime() + REPEAT_START_HOUR * 3600000);
      if (d > now) return;
      if (!hrs && isWeekend_(d) && Number(Utilities.formatDate(now, TZ, 'H')) < 9) return;  // weekend ones wait until 9am Monday
      const cell = sh.getRange(i + 2, L.remind);
      const day = Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
      if (hrs && day < Utilities.formatDate(now, TZ, 'yyyy-MM-dd')) { cell.clearContent(); return; }  // that day has passed
      const body = '<p><b>' + esc_(text) + '</b></p>' + (notes[i][0] ? '<p>' + esc_(notes[i][0]).replace(/\n/g, '<br>') + '</p>' : '') +
        '<p><a href="https://docs.google.com/spreadsheets/d/' + FILES[f] + '/edit">Open ' + f + '</a></p>';
      MailApp.sendEmail({to: EMAIL_TO, subject: 'Reminder: ' + text, htmlBody: body});
      if (hrs) {
        let next = new Date(d.getTime());
        while (next <= now) next = new Date(next.getTime() + hrs * 3600000);
        if (Utilities.formatDate(next, TZ, 'yyyy-MM-dd') === day) cell.setValue(next);
        else cell.clearContent();                        // no more repeats after that day
      } else {
        cell.clearContent();
      }
    });
  });
}

function esc_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}
