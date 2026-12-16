// Histórico de aulas – Papel Futevôlei
// Cole este código em um projeto do Google Apps Script e implante como "App da Web".
// Troque o código abaixo por um código só seu. O cliente digita esse código uma vez em cada aparelho.
const PIN = 'TROQUE-ESTE-CODIGO';

const DAYS = ['Segunda', 'Terça', 'Quarta', 'Quinta', 'Sexta', 'Sábado', 'Domingo'];
const FIELDS = [['aq', 'Aquecimento'], ['gm', 'Gesto motor'], ['si', 'Situacional']];
const COLS = 3 + DAYS.length * FIELDS.length + 1;

function sheet_() {
  const props = PropertiesService.getScriptProperties();
  let ss = null;
  const id = props.getProperty('SHEET_ID');
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('Histórico de aulas – Papel Futevôlei');
    props.setProperty('SHEET_ID', ss.getId());
  }
  const sh = ss.getSheets()[0];
  if (sh.getLastRow() === 0) {
    const head = ['Semana (segunda)', 'Período', 'Atualizado em'];
    DAYS.forEach(d => FIELDS.forEach(f => head.push(d + ' – ' + f[1])));
    head.push('dados (não editar)');
    sh.appendRow(head);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, head.length).setFontWeight('bold');
  }
  return sh;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function txt_(v) {
  const s = String(v == null ? '' : v).slice(0, 300);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function clean_(w) {
  if (!w || !/^\d{4}-\d{2}-\d{2}$/.test(String(w.date))) throw new Error('semana inválida');
  const days = DAYS.map((_, i) => {
    const d = (w.days || [])[i] || {};
    return { on: !!d.on, aq: String(d.aq || '').slice(0, 300), gm: String(d.gm || '').slice(0, 300), si: String(d.si || '').slice(0, 300) };
  });
  return { date: w.date, period: String(w.period || '').slice(0, 120), days: days, saved: Date.now() };
}

function toRow_(w) {
  const p = w.date.split('-');
  const row = ["'" + p[2] + '/' + p[1] + '/' + p[0], txt_(w.period), new Date()];
  w.days.forEach(d => FIELDS.forEach(f => row.push(d.on ? txt_(d[f[0]]) : (f[0] === 'aq' ? 'sem treino' : ''))));
  row.push(JSON.stringify(w));
  return row;
}

function rows_(sh) {
  const n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, COLS, n - 1, 1).getValues().map(r => { try { return JSON.parse(r[0]); } catch (e) { return null; } });
}

function list_(sh) { return rows_(sh).filter(Boolean); }

function doGet(e) {
  if (String((e.parameter || {}).pin || '') !== PIN) return out_({ ok: false, error: 'pin' });
  return out_({ ok: true, weeks: list_(sheet_()) });
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, error: 'json' }); }
  if (String(b.pin || '') !== PIN) return out_({ ok: false, error: 'pin' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_();
    const date = b.action === 'save' ? (b.week || {}).date : b.date;
    const idx = rows_(sh).findIndex(w => w && w.date === date);
    if (b.action === 'save') {
      const row = toRow_(clean_(b.week));
      if (idx >= 0) sh.getRange(idx + 2, 1, 1, row.length).setValues([row]);
      else sh.appendRow(row);
    } else if (b.action === 'delete') {
      if (idx >= 0) sh.deleteRow(idx + 2);
    }
    return out_({ ok: true, weeks: list_(sh) });
  } catch (err) {
    return out_({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

// Rode esta função uma vez no editor para autorizar e criar a planilha.
function configurar() {
  const sh = sheet_();
  Logger.log('Planilha pronta: ' + sh.getParent().getUrl());
}
