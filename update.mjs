// يسحب الشيت ويحوّله إلى data.json ثم يدمج overrides.json
import fs from 'node:fs';
import XLSX from 'xlsx';

const SHEET_ID = process.env.SHEET_ID || '1ClCPjZ_H2T1bzgiZrIp5y3KPZ1WwjKJB';
const URLS = [
  `https://docs.google.com/spreadsheets/d/${SHEET_ID}/export?format=xlsx`,
  `https://drive.google.com/uc?export=download&id=${SHEET_ID}`,
];
const strip = s => String(s ?? '').replace(/[\u064B-\u0652\u0640]/g, '').trim();

async function download() {
  if (process.env.LOCAL_XLSX) return fs.readFileSync(process.env.LOCAL_XLSX);
  for (const u of URLS) {
    try {
      const r = await fetch(u, { redirect: 'follow' });
      const b = Buffer.from(await r.arrayBuffer());
      if (r.ok && b[0] === 0x50 && b[1] === 0x4b) return b; // xlsx = zip (PK)
      console.warn('Not an xlsx from', u, r.status);
    } catch (e) { console.warn('Failed', u, e.message); }
  }
  throw new Error('Could not download the sheet. Check its sharing settings.');
}

const pct = v => {
  const s = strip(v);
  const n = parseFloat(s.replace('%', ''));
  return Number.isFinite(n) ? n : null; // "غير موجود بكاشف" -> null
};

// ترتيب الأعلام: مصفاة، أسطول، (قائمة بلا اسم)، فيصل، ميراج، كاشف، ثاندر، شريعة
const NAMED = ['مصفى', 'أسطول', null, 'فيصل', 'ميراج', 'كاشف', 'ثاندر', 'شريعة'];
function flags(text, cnt) {
  const t = strip(text);
  const f = NAMED.map(n => (n && t.includes(n) ? 1 : 0));
  const named = f.reduce((a, b) => a + b, 0);
  const blank = t.split('،').some(x => !x.trim());
  f[2] = Number.isFinite(cnt) ? (cnt > named ? 1 : 0) : (blank ? 1 : 0);
  return f.join('');
}

const wb = XLSX.read(await download());
const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: false, defval: '' });
const h = rows.findIndex(r => r.some(c => strip(c).includes('رمز السهم')));
if (h < 0) throw new Error('Header row ("رمز السهم") not found');
const hdr = rows[h].map(strip);
const col = fn => hdr.findIndex(fn);
const iC = col(x => x.includes('رمز السهم'));
const iN = col(x => x.includes('اسم السهم'));
const iS = col(x => x.includes('القطاع'));
const iCnt = col(x => x.includes('عدد القوائم'));
const iL = col(x => x.includes('القوائم المتوافق') && !x.includes('عدد'));
const iK = col(x => x.includes('تطهير') && x.includes('كاشف'));
const iM = col(x => x.includes('تطهير') && x.includes('مصفى'));
if ([iC, iN, iS, iL, iK, iM].some(i => i < 0)) throw new Error('Expected columns not found: ' + hdr.join(' | '));

const seen = new Set();
let list = [];
for (const r of rows.slice(h + 1)) {
  const c = strip(r[iC]).toUpperCase();
  if (!/^[A-Z0-9]{2,6}$/.test(c) || seen.has(c)) continue;
  seen.add(c);
  list.push({
    c,
    n: String(r[iN]).trim(),
    s: String(r[iS]).trim(),
    f: flags(r[iL], parseInt(strip(r[iCnt]), 10)),
    k: pct(r[iK]),
    m: pct(r[iM]),
    note: '',
  });
}

// دمج التعديلات اليدوية
const ov = JSON.parse(fs.readFileSync('overrides.json', 'utf8'));
list = list.filter(s => !(ov.hide || []).includes(s.c));
for (const s of list) {
  Object.assign(s, (ov.edit || {})[s.c] || {});
  s.note = (ov.notes || {})[s.c] || s.note || '';
}
for (const a of ov.add || []) {
  if (!list.some(s => s.c === a.c)) list.push({ c: a.c, n: a.n, s: a.s, f: a.f, k: a.k ?? null, m: a.m ?? null, note: a.note || '' });
}

if (list.length < 30) throw new Error(`Only ${list.length} stocks parsed; refusing to overwrite data.json`);

let old = null;
try { old = JSON.parse(fs.readFileSync('data.json', 'utf8')); } catch {}
if (old && JSON.stringify(old.stocks) === JSON.stringify(list)) { console.log('No changes'); process.exit(0); }
fs.writeFileSync('data.json', JSON.stringify({ updated: new Date().toISOString(), stocks: list }, null, 1));
console.log(`Updated: ${list.length} stocks`);
