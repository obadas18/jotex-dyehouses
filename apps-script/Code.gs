/**
 * JO TEX · لوحة المصابغ
 * هاد الكود بيشتغل جوّا جدول جوجل الخاص "JO TEX - لوحة المصابغ (خاص)".
 *
 * شغلتين:
 *  1) التطبيق (موبايلات الإخوة) بيطلب البيانات بكلمة السر ← بيرجعلو الإذونات المفتوحة.
 *  2) اللابتوب بيبعت أوراق الإكسل (Delta, LOTOS, aktsadia) بعد كل إذن ← الكود بيرتّب
 *     الإذونات المفتوحة وبيكتبها بالجدول بشكل واضح (تبويب "لوحة_المصابغ" و"ملخص الإذونات").
 *
 * الإكسل هو الأصل. أي تعديل بتعملو بتبويب "لوحة_المصابغ" بينمسح بالتحديث الجاي،
 * فعدّل بالإكسل. التبويب الوحيد اللي بتعدّلو بإيدك هون هو "إذونات منتهية".
 */
const PASSWORD = '1234';          // ← كلمة سر التطبيق (4 أرقام). خليها متل ما كانت عندك
const SYNC_KEY = '';              // ← مفتاح اللابتوب: الصق هون المفتاح اللي بتعطيك ياه جلسة اللابتوب

const TAB = 'لوحة_المصابغ';
const SUMMARY_TAB = 'ملخص الإذونات';
const INFO_TAB = 'معلومات';
const CLOSED_TAB = 'إذونات منتهية';   // أي إذن مكتوب هون ما بيطلع بالتطبيق ولا بالجدول
const README_TAB = 'اقرأني';
const TZ = 'Africa/Cairo';
const MAX_FAILS = 20;             // بعد 20 محاولة غلط بيقفل ربع ساعة
const DAYS_BACK = 60;             // الإذونات الأقدم من هيك ما بتنعرض

const DH_NAME = { delta: 'دلتا', lotos: 'لوتس', eqt: 'الاقتصادية' };
const DH = { delta: 'delta', lotos: 'lotos', eqt: 'eqt', 'دلتا': 'delta', 'لوتس': 'lotos', 'الاقتصادية': 'eqt', 'الاقتصاديه': 'eqt' };
// ورقة الإكسل ← المصبغة، وأرقام الأعمدة (A=0)
const SHEETS = {
  Delta:    { dh: 'delta', c: { factory: 0, machine: 1, permit: 2, kg: 3, colour: 4, raw: 5, sent: 6, order: 7, rdate: 8, rraw: 9, rready: 10, rolls: 11, dp: 12, store: 13, note: 14 } },
  LOTOS:    { dh: 'lotos', c: { factory: 0, machine: 1, permit: 2, kg: 3, colour: 4, raw: 5, sent: 6, order: 7, rdate: 8, rraw: 9, rready: 10, rolls: 11, dp: 12, store: 13, note: 14 } },
  aktsadia: { dh: 'eqt',   c: { factory: 0, machine: 1, permit: 2, kg: 4, colour: 5, raw: 6, sent: 7, order: 3, rdate: 8, rraw: 9, rready: 10, rolls: 11, dp: 12, store: 13, note: 14 } }
};
const HDR = ['المصبغة', 'رقم الإذن', 'تاريخ التسليم', 'وزن الإذن', 'المصنع', 'ماكينة', 'ملاحظة الإذن', 'اللون', 'الكود', 'أمر التشغيل',
  'خام راح', 'ملاحظة الحوض', 'تاريخ الاستلام', 'إذن المصبغة', 'خام رجع', 'جاهز', 'توب', 'مستودع', 'مكانه بالإكسل'];

function doGet(e) { return handle_(e && e.parameter ? e.parameter.pin : ''); }
function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) {}
  if (body && body.action === 'sync') return out_(sync_(body));
  return handle_(body ? body.pin : '');
}

function handle_(pin) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('fails') || 0);
  if (fails >= MAX_FAILS) return out_({ ok: false, error: 'locked' });
  if (String(pin || '') !== PASSWORD) {
    cache.put('fails', String(fails + 1), 900);
    Utilities.sleep(1000);
    return out_({ ok: false, error: 'pin' });
  }
  return out_(Object.assign({ ok: true }, build_()));
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function str_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  if (typeof v === 'number') return Number.isInteger(v) ? String(v) : String(Math.round(v * 1e6) / 1e6);
  return v === null || v === undefined ? '' : String(v).trim();
}
function num_(v) { const n = Number(String(v).replace(/,/g, '')); return isFinite(n) ? n : 0; }

/* ================= قراءة الجدول للتطبيق ================= */

function closedSet_(ss) {
  const closed = {};
  const ct = ss.getSheetByName(CLOSED_TAB);
  if (ct) ct.getDataRange().getValues().slice(1).forEach(function (r) {
    const d = DH[str_(r[0])], n = str_(r[1]);
    if (n) closed[(d || '*') + '|' + n] = true;
  });
  return closed;
}
function isClosed_(closed, dh, permit) { return !!(closed[dh + '|' + permit] || closed['*|' + permit]); }

function build_() {
  const ss = SpreadsheetApp.getActive();
  const rows = ss.getSheetByName(TAB).getDataRange().getValues().slice(1);
  const closed = closedSet_(ss);
  const permits = [], byKey = {};
  rows.forEach(function (r) {
    const dh = DH[str_(r[0])];
    const permit = str_(r[1]);
    if (!dh || !permit) return;
    const key = dh + '|' + permit;
    if (isClosed_(closed, dh, permit)) return;
    let p = byKey[key];
    if (!p) {
      p = byKey[key] = { dh: dh, permit: permit, sent: str_(r[2]) || null, kg: num_(r[3]), factory: str_(r[4]),
        machine: str_(r[5]), note: str_(r[6]) || null, baths: [], _b: {} };
      permits.push(p);
    }
    const colour = str_(r[7]);
    if (!colour) return;
    const bkey = colour + '|' + num_(r[10]);
    let b = p._b[bkey];
    if (!b) {
      b = p._b[bkey] = { colour: colour, code: str_(r[8]), order: str_(r[9]) || null, raw: num_(r[10]), note: str_(r[11]) || null, receipts: [] };
      p.baths.push(b);
    }
    const rdate = str_(r[12]);
    if (rdate) b.receipts.push({ date: rdate, dp: str_(r[13]), raw: num_(r[14]), ready: num_(r[15]), rolls: num_(r[16]), store: str_(r[17]) });
  });
  permits.forEach(function (p) { delete p._b; });
  let updated = '';
  const info = ss.getSheetByName(INFO_TAB);
  if (info) { const v = info.getRange('B1').getValue(); updated = v instanceof Date ? v.toISOString() : str_(v); }
  return { today: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), updated: updated || new Date().toISOString(), permits: permits };
}

/* ================= التحديث من اللابتوب ================= */

function sync_(body) {
  if (!SYNC_KEY || String(body.key || '') !== SYNC_KEY) { Utilities.sleep(1000); return { ok: false, error: 'key' }; }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, error: 'busy' };
  try {
    const ss = SpreadsheetApp.getActive();
    const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
    const all = parseWorkbook_(body.sheets || {}, today);
    const closed = closedSet_(ss);
    const keep = selectOpen_(all, today).filter(function (p) { return !isClosed_(closed, p.dh, p.permit); });
    writeMain_(ss, keep);
    writeSummary_(ss, keep, today);
    const now = new Date();
    const info = ss.getSheetByName(INFO_TAB) || ss.insertSheet(INFO_TAB);
    info.getRange('A1:B2').setValues([['آخر تحديث', now], ['المصدر', 'تحديث تلقائي من اللابتوب: ' + String(body.file || '')]]);
    info.getRange('A4:B5').setValues([['عدد الإذونات المفتوحة', keep.length],
      ['عدد الأسطر', keep.reduce(function (s, p) { return s + rowsOf_(p).length; }, 0)]]);
    info.getRange('B1').setNumberFormat('yyyy-mm-dd hh:mm');
    writeReadme_(ss);
    return { ok: true, permits: keep.length, rows: ss.getSheetByName(TAB).getLastRow() - 1,
      list: keep.map(function (p) { return DH_NAME[p.dh] + ' ' + p.permit; }) };
  } finally { lock.releaseLock(); }
}

/* ---- قراءة أوراق الإكسل: نفس منطق جدول التشكيلات ---- */

function cellStr_(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'number') return Number.isInteger(v) ? String(v) : String(Math.round(v * 1e6) / 1e6);
  return String(v).trim();
}
function cellNum_(v) {
  if (typeof v === 'number') return isFinite(v) && Math.abs(v) < 1e9 ? v : null;   // أخطاء الإكسل (#REF!) بتجي أرقام كبيرة سالبة
  const s = cellStr_(v).replace(/,/g, '');
  if (s === '' || !/^-?[\d.]+$/.test(s)) return null;
  const n = Number(s); return isFinite(n) ? n : null;
}
function isoOf_(y, m, d) { return y + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2); }
function cellDate_(v, today) {
  if (typeof v === 'number' && v > 20000 && v < 80000) {          // رقم تاريخ الإكسل
    const d = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 864e5);
    return isoOf_(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate());
  }
  const s = cellStr_(v);
  let m = s.match(/^(\d{4})-(\d\d)-(\d\d)/);
  if (m) return m[0];
  m = s.match(/^(\d\d?)\/(\d\d?)$/);                                // 12/22 بدون سنة
  if (m) {
    let y = Number(today.slice(0, 4));
    let iso = isoOf_(y, Number(m[1]), Number(m[2]));
    if (iso > today) iso = isoOf_(y - 1, Number(m[1]), Number(m[2]));
    return iso;
  }
  return null;
}
function rowEmpty_(r) { return !r || r.every(function (v) { return v === null || v === undefined || String(v).trim() === ''; }); }

function parseWorkbook_(sheets, today) {
  let all = [];
  Object.keys(SHEETS).forEach(function (name) {
    if (sheets[name]) all = all.concat(parseSheet_(sheets[name], name, SHEETS[name].dh, SHEETS[name].c, today));
  });
  return all;
}

function parseSheet_(grid, sheetName, dh, C, today) {
  const groups = []; let g = [];
  for (let i = 1; i < grid.length; i++) {          // السطر الأول عناوين
    if (rowEmpty_(grid[i])) { if (g.length) groups.push(g); g = []; continue; }
    g.push({ n: i + 1, c: grid[i] });
  }
  if (g.length) groups.push(g);
  const norm = function (s) { return s.replace(/\s+/g, ''); };
  const out = [];
  groups.forEach(function (g) {
    let permit = null, sent = null, kg = null, factory = '', machine = '', first = g[0].n;
    const baths = [], notes = []; let cur = null;
    g.forEach(function (row) {
      const c = row.c, get = function (k) { return cellStr_(c[C[k]]); };
      const p = get('permit');
      if (p && permit === null && /^[\d\-+ ]+$/.test(p)) permit = p;
      const col = get('colour'), raw = cellNum_(c[C.raw]);
      if (get('factory') && !factory) factory = get('factory');
      if (get('machine') && !machine) machine = get('machine');
      const k = cellNum_(c[C.kg]);
      if (k && kg === null) kg = k;
      const sd = cellDate_(c[C.sent], today);
      if (sd && !sent) sent = sd;
      const rd = cellDate_(c[C.rdate], today);
      const note = get('note');
      if (!col && !rd) return;                       // أسطر المجموع والفرق
      const colourRow = !!col && raw !== null && raw > 0;
      if (colourRow) {
        const mc = col.match(/(\d[\d\-]*)\s*$/);
        cur = { colour: col.replace(/\s+/g, ' '), code: mc ? mc[1] : '', raw: raw, order: dh !== 'eqt' ? (get('order') || null) : null, receipts: [], note: null, row: row.n };
        baths.push(cur);
      } else if (col && col.indexOf('درج') < 0 && baths.length) {
        const hit = baths.filter(function (b) { return norm(b.colour) === norm(col); });
        if (hit.length) cur = hit[hit.length - 1];
      }
      if (!colourRow && cur === null && col) {
        cur = { colour: col.replace(/\s+/g, ' '), code: '', raw: 0, order: null, receipts: [], note: null, row: row.n };
        baths.push(cur);
      }
      if (rd && cur !== null) {
        cur.receipts.push({ date: rd, dp: get('dp'), raw: cellNum_(c[C.rraw]) || 0, ready: cellNum_(c[C.rready]) || 0,
          rolls: Math.round(cellNum_(c[C.rolls]) || 0), store: get('store'), seconds: col.indexOf('درج') >= 0, row: row.n });
      }
      if (note) {
        if (cur !== null) cur.note = (cur.note ? cur.note + ' · ' : '') + note;
        else notes.push(note);
      }
    });
    if (permit === null) return;
    out.push({ dh: dh, sheet: sheetName, row: first, permit: permit, sent: sent,
      kg: kg || baths.reduce(function (s, b) { return s + b.raw; }, 0), factory: factory, machine: machine,
      baths: baths, note: notes.join(' · ') || null });
  });
  return out;
}

function bathRem_(b) {
  const rr = b.receipts.reduce(function (s, r) { return s + r.raw; }, 0);
  const rd = b.receipts.reduce(function (s, r) { return s + r.ready; }, 0);
  const rem = Math.max(0, b.raw - Math.max(rr, rd));
  return { rr: rr, rd: rd, rem: rem <= Math.max(30, b.raw * 0.05) ? 0 : rem };
}
function isOpen_(p) {
  if (!p.baths.length) return true;
  return p.baths.some(function (b) { return b.raw > 0 && bathRem_(b).rem > 0; });
}
function ageOf_(p, today) {
  if (!p.sent) return null;
  return Math.round((new Date(today + 'T12:00:00Z') - new Date(p.sent + 'T12:00:00Z')) / 864e5);
}
function selectOpen_(all, today) {
  return all.filter(function (p) {
    const age = ageOf_(p, today);
    if (age !== null && age > DAYS_BACK) return false;
    return isOpen_(p);
  });
}

/* ---- كتابة الجدول ---- */

function rowsOf_(p) {
  const loc = function (n) { return p.sheet + ' · سطر ' + n; };
  const base = [DH_NAME[p.dh], p.permit, p.sent || '', p.kg, p.factory, p.machine, p.note || ''];
  const out = [];
  if (!p.baths.length) { out.push(base.concat(['', '', '', '', '', '', '', '', '', '', '', loc(p.row)])); return out; }
  p.baths.forEach(function (b) {
    const bb = [b.colour, b.code, b.order || '', b.raw, b.note || ''];
    if (!b.receipts.length) out.push(base.concat(bb, ['', '', '', '', '', '', loc(b.row)]));
    b.receipts.forEach(function (r) {
      out.push(base.concat(bb, [r.date, r.dp, r.raw, r.ready, r.rolls, r.store + (r.seconds ? ' (درجة تانية)' : ''), loc(r.row)]));
    });
  });
  return out;
}

function sheet_(ss, name, index) {
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name, index); }
  sh.setRightToLeft(true);
  return sh;
}
function reset_(sh, ncol) {
  if (sh.getMaxColumns() < ncol) sh.insertColumnsAfter(sh.getMaxColumns(), ncol - sh.getMaxColumns());
  sh.getRange(1, 1, sh.getMaxRows(), Math.max(ncol, sh.getMaxColumns())).clear();
}
function header_(sh, hdr) {
  sh.getRange(1, 1, 1, hdr.length).setValues([hdr]).setFontWeight('bold').setBackground('#1f3a5f')
    .setFontColor('#ffffff').setWrap(true).setVerticalAlignment('middle').setHorizontalAlignment('center');
  sh.setFrozenRows(1);
}

function writeMain_(ss, keep) {
  const sh = sheet_(ss, TAB, 0);
  reset_(sh, HDR.length);
  header_(sh, HDR);
  const rows = [], band = [];
  keep.forEach(function (p, i) {
    rowsOf_(p).forEach(function (r) { rows.push(r); band.push(i % 2 ? '#eef3f8' : '#ffffff'); });
  });
  if (rows.length) {
    if (sh.getMaxRows() < rows.length + 1) sh.insertRowsAfter(sh.getMaxRows(), rows.length + 1 - sh.getMaxRows());
    const rg = sh.getRange(2, 1, rows.length, HDR.length);
    rg.setNumberFormat('@');                                   // نص، حتى ما يغيّر شي
    sh.getRange(2, 4, rows.length, 1).setNumberFormat('#,##0.00');
    sh.getRange(2, 11, rows.length, 1).setNumberFormat('#,##0.00');
    sh.getRange(2, 15, rows.length, 2).setNumberFormat('#,##0.00');
    sh.getRange(2, 17, rows.length, 1).setNumberFormat('0');
    rg.setValues(rows);
    rg.setBackgrounds(band.map(function (c) { return HDR.map(function () { return c; }); }));
    rg.setVerticalAlignment('middle');
    sh.getRange(2, 19, rows.length, 1).setFontColor('#8a8f98');
    // خط فوق أول سطر من كل إذن
    let n = 2;
    keep.forEach(function (p) {
      sh.getRange(n, 1, 1, HDR.length).setBorder(true, null, null, null, null, null, '#1f3a5f', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
      sh.getRange(n, 1, 1, 2).setFontWeight('bold');
      n += rowsOf_(p).length;
    });
  }
  [90, 75, 95, 85, 110, 65, 140, 150, 60, 95, 75, 150, 95, 80, 75, 75, 50, 90, 120].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.setFrozenColumns(2);
}

const SUM_HDR = ['المصبغة', 'رقم الإذن', 'تاريخ التسليم', 'عمره (يوم)', 'وزن الإذن', 'خام راح (الألوان)', 'خام رجع', 'جاهز رجع',
  'باقي عند المصبغة', 'ألوان لسا ما رجعت كاملة', 'الحالة', 'مكانه بالإكسل'];

function writeSummary_(ss, keep, today) {
  const sh = sheet_(ss, SUMMARY_TAB, 1);
  reset_(sh, SUM_HDR.length);
  header_(sh, SUM_HDR);
  const r2 = function (x) { return Math.round(x * 100) / 100; };
  const rows = keep.map(function (p) {
    const bs = p.baths.map(function (b) { return Object.assign({ b: b }, bathRem_(b)); });
    const sentRaw = p.baths.length ? bs.reduce(function (s, x) { return s + x.b.raw; }, 0) : p.kg;
    const rr = bs.reduce(function (s, x) { return s + x.rr; }, 0), rd = bs.reduce(function (s, x) { return s + x.rd; }, 0);
    const rem = p.baths.length ? bs.reduce(function (s, x) { return s + x.rem; }, 0) : p.kg;
    const openCols = bs.filter(function (x) { return x.rem > 0; }).map(function (x) { return x.b.colour + ' (' + Math.round(x.rem) + ')'; });
    const age = ageOf_(p, today);
    const status = !p.baths.length ? 'بانتظار التشكيلة' : (rr === 0 ? 'ما رجع منه شي' : 'رجع جزء');
    return [DH_NAME[p.dh], p.permit, p.sent || '', age === null ? '' : age, p.kg, r2(sentRaw), r2(rr), r2(rd), r2(rem),
      openCols.join('، '), status, p.sheet + ' · سطر ' + p.row];
  });
  if (rows.length) {
    if (sh.getMaxRows() < rows.length + 2) sh.insertRowsAfter(sh.getMaxRows(), rows.length + 2 - sh.getMaxRows());
    const rg = sh.getRange(2, 1, rows.length, SUM_HDR.length);
    rg.setNumberFormat('@');
    sh.getRange(2, 4, rows.length, 1).setNumberFormat('0');
    sh.getRange(2, 5, rows.length, 5).setNumberFormat('#,##0.00');
    rg.setValues(rows).setVerticalAlignment('middle').setWrap(true);
    rg.setBackgrounds(rows.map(function (r, i) { return SUM_HDR.map(function () { return i % 2 ? '#eef3f8' : '#ffffff'; }); }));
    sh.getRange(2, 9, rows.length, 1).setFontWeight('bold');
    const tot = rows.reduce(function (s, r) { return s + r[8]; }, 0);
    sh.getRange(rows.length + 2, 1, 1, SUM_HDR.length).setValues([['المجموع', rows.length + ' إذن', '', '', '', '', '', '', r2(tot), '', '', '']])
      .setFontWeight('bold').setBackground('#dfe7f1');
    sh.getRange(rows.length + 2, 9).setNumberFormat('#,##0.00');
  }
  [90, 75, 95, 70, 85, 95, 80, 80, 95, 260, 120, 120].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
}

function writeReadme_(ss) {
  if (ss.getSheetByName(README_TAB)) return;
  const sh = sheet_(ss, README_TAB, ss.getSheets().length);
  const t = [
    ['شو هاد الجدول؟'],
    ['هاد الجدول هو اللي بيقرا منه تطبيق المصابغ عند الإخوة. بيتحدّث لحالو من ملف الإكسل "تشكيلات مصابغ" على اللابتوب بعد كل إذن.'],
    [''],
    ['التبويبات'],
    ['لوحة_المصابغ: كل سطر = استلام واحد (أو لون لسا ما رجع، أو إذن لسا بدون تشكيلة). الخانة الأخيرة "مكانه بالإكسل" بتقلك بأي ورقة وأي سطر تلاقيه.'],
    ['ملخص الإذونات: كل إذن مفتوح بسطر واحد: قديش راح، قديش رجع، قديش باقي عند المصبغة، وأي ألوان لسا ما رجعت.'],
    ['إذونات منتهية: هون بتكتب بإيدك أي إذن خلص (المصبغة ورقم الإذن). بيختفي من التطبيق ومن الجدول.'],
    ['معلومات: وقت آخر تحديث وكم إذن مفتوح.'],
    [''],
    ['بدك تعدّل شي؟'],
    ['عدّل بالإكسل، مش هون. التحديث الجاي بيمسح أي تعديل بتبويبي لوحة_المصابغ وملخص الإذونات.'],
    ['الإذن بيطلع هون إذا: لسا بدون تشكيلة، أو في لون باقي منه عند المصبغة أكتر من 30 كيلو و5٪، وعمره أقل من 60 يوم.']
  ];
  sh.getRange(1, 1, t.length, 1).setValues(t).setWrap(true).setVerticalAlignment('top');
  [1, 4, 10].forEach(function (r) { sh.getRange(r, 1).setFontWeight('bold').setFontSize(13); });
  sh.setColumnWidth(1, 640);
}
