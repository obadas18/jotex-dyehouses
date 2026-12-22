/**
 * JO TEX · لوحة المصابغ
 * هاد الكود بيشتغل جوّا جدول جوجل الخاص "JO TEX - لوحة المصابغ (خاص)".
 * ما بيبعت ولا رقم إلا إذا كلمة السر صح.
 */
const PASSWORD = '1234';          // ← غيّر كلمة السر هون (4 أرقام)
const TAB = 'لوحة_المصابغ';
const INFO_TAB = 'معلومات';
const CLOSED_TAB = 'إذونات منتهية';   // أي إذن مكتوب هون ما بيطلع بالتطبيق
const TZ = 'Africa/Cairo';
const MAX_FAILS = 20;             // بعد 20 محاولة غلط بيقفل ربع ساعة

function doGet(e) { return handle_(e && e.parameter ? e.parameter.pin : ''); }
function doPost(e) {
  let pin = '';
  try { pin = JSON.parse(e.postData.contents).pin; } catch (err) {}
  return handle_(pin);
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
  return v === null || v === undefined ? '' : String(v).trim();
}
function num_(v) { const n = Number(String(v).replace(/,/g, '')); return isFinite(n) ? n : 0; }

const DH = { delta: 'delta', lotos: 'lotos', eqt: 'eqt', 'دلتا': 'delta', 'لوتس': 'lotos', 'الاقتصادية': 'eqt', 'الاقتصاديه': 'eqt', 'جوبراني تكستايل': 'eqt', 'جوبراني': 'eqt' };

function build_() {
  const ss = SpreadsheetApp.getActive();
  const rows = ss.getSheetByName(TAB).getDataRange().getValues().slice(1);
  const closed = {};
  const ct = ss.getSheetByName(CLOSED_TAB);
  if (ct) ct.getDataRange().getValues().slice(1).forEach(function (r) {
    const d = DH[str_(r[0])], n = str_(r[1]);
    if (n) closed[(d || '*') + '|' + n] = true;
  });
  const permits = [], byKey = {};
  rows.forEach(function (r) {
    const dh = DH[str_(r[0])];
    const permit = str_(r[1]);
    if (!dh || !permit) return;
    const key = dh + '|' + permit;
    if (closed[key] || closed['*|' + permit]) return;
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
