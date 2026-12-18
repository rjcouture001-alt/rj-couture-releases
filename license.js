'use strict';
/* تفعيل أوفلاين: البرنامج بيتقفل على الجهاز اللي يتفعّل عليه.
   التفعيل بيتم بتوقيع رقمي (Ed25519) - المفتاح الخاص موجود بس عند صاحب البرنامج
   في أداة keygen المنفصلة، ومش موجود جوه البرنامج خالص. */
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const { execFileSync } = require('child_process');

// المفتاح العام فقط - يتحقق من التوقيع، ومينفعش يتستخدم لإنشاء أكواد جديدة
const PUBLIC_KEY_PEM = `-----BEGIN PUBLIC KEY-----
MCowBQYDK2VwAyEAuhoMB12Grw4fLXkBVZgqeQ3nNhdGC5UyizQU0jf52zk=
-----END PUBLIC KEY-----
`;
const publicKey = crypto.createPublicKey(PUBLIC_KEY_PEM);

function getDeviceId(userDataDir) {
  try {
    const out = execFileSync('reg', ['query', 'HKLM\\SOFTWARE\\Microsoft\\Cryptography', '/v', 'MachineGuid'], { encoding: 'utf8', windowsHide: true });
    const m = /MachineGuid\s+REG_SZ\s+([0-9a-fA-F-]{36})/.exec(out);
    if (m) return m[1].toLowerCase();
  } catch (e) { /* مش ويندوز أو تعذرت القراءة - هنعتمد على بديل أدناه */ }
  const idFile = path.join(userDataDir, 'device.id');
  try { return fs.readFileSync(idFile, 'utf8').trim(); } catch (e) {}
  const id = crypto.randomUUID();
  try { fs.mkdirSync(userDataDir, { recursive: true }); fs.writeFileSync(idFile, id); } catch (e) {}
  return id;
}

function licensePath(userDataDir) { return path.join(userDataDir, 'license.lic'); }

/* أنواع النشاط. النوع بيتحدد من كود التفعيل نفسه (متوقّع بنفس التوقيع الرقمي)،
   فالعميل مينفعش يغيّره من غير كود جديد من صاحب البرنامج. */
const BIZ_TYPES = ['clothes', 'grocery', 'pharmacy', 'electronics', 'general', 'restaurant', 'cafe'];

function sigFromB64(s) {
  const b64 = String(s).replace(/-/g, '+').replace(/_/g, '/');
  const pad = b64.length % 4 ? '='.repeat(4 - (b64.length % 4)) : '';
  return Buffer.from(b64 + pad, 'base64');
}
function sigOk(message, sig) {
  try { return sig.length === 64 && crypto.verify(null, Buffer.from(message, 'utf8'), publicKey, sig); }
  catch (e) { return false; }
}

/* بيرجّع { biz, exp } لو التوقيع صحيح لهذا الجهاز (exp = وقت الانتهاء بالثواني أو null لو كود دايم)، وإلا null.
   - كود قديم (توقيع رقم الجهاز بس) = ملابس دايم، عشان العملاء الحاليين يفضلوا شغالين.
   - RJ2.<النوع>.<التوقيع> = نوع محدد دايم.
   - RJ3.<النوع>.<وقت الانتهاء>.<التوقيع> = كود تجريبي بينتهي في وقت محدد، والوقت جزء من التوقيع. */
function codeInfo(deviceId, code) {
  const cleaned = String(code || '').replace(/\s+/g, '');
  if (!cleaned) return null;
  if (/^RJ[23]\./i.test(cleaned)) {
    const parts = cleaned.split('.');
    const v3 = /^RJ3$/i.test(parts[0]);
    if (parts.length !== (v3 ? 4 : 3)) return null;
    const biz = parts[1].toLowerCase();
    if (!BIZ_TYPES.includes(biz)) return null;
    if (v3) {
      if (!/^\d{9,11}$/.test(parts[2])) return null;
      return sigOk('rj3|' + deviceId + '|' + biz + '|' + parts[2], sigFromB64(parts[3])) ? { biz, exp: Number(parts[2]) } : null;
    }
    return sigOk('rj2|' + deviceId + '|' + biz, sigFromB64(parts[2])) ? { biz, exp: null } : null;
  }
  try { return sigOk(deviceId, sigFromB64(cleaned)) ? { biz: 'clothes', exp: null } : null; }
  catch (e) { return null; }
}
function codeBiz(deviceId, code) { const i = codeInfo(deviceId, code); return i ? i.biz : null; }   // توقيع صحيح (من غير فحص الانتهاء)
function expired(info, nowMs) { return !!(info && info.exp && (nowMs == null ? Date.now() : nowMs) >= info.exp * 1000); }
function verifyCode(deviceId, code) { const i = codeInfo(deviceId, code); return !!i && !expired(i); }

function savedLicense(userDataDir) {
  try { return JSON.parse(fs.readFileSync(licensePath(userDataDir), 'utf8')); } catch (e) { return null; }
}
/* معلومات الترخيص المحفوظ لهذا الجهاز: { biz, exp, expired } أو null */
function licenseInfo(userDataDir, deviceId, nowMs) {
  const saved = savedLicense(userDataDir);
  if (!saved || saved.deviceId !== deviceId) return null;
  const i = codeInfo(deviceId, saved.code);
  return i ? { biz: i.biz, exp: i.exp, expired: expired(i, nowMs) } : null;
}
function isActivated(userDataDir, deviceId, nowMs) {
  const i = licenseInfo(userDataDir, deviceId, nowMs);
  return !!i && !i.expired;
}
/* نوع النشاط المرخّص لهذا الجهاز، أو null لو البرنامج مش مفعّل (أو الكود التجريبي خلص) */
function licenseBiz(userDataDir, deviceId, nowMs) {
  const i = licenseInfo(userDataDir, deviceId, nowMs);
  return i && !i.expired ? i.biz : null;
}

function activate(userDataDir, deviceId, code) {
  if (!verifyCode(deviceId, code)) return false;
  try {
    fs.mkdirSync(userDataDir, { recursive: true });
    fs.writeFileSync(licensePath(userDataDir), JSON.stringify({ deviceId, code: String(code).replace(/\s+/g, '') }));
    return true;
  } catch (e) { return false; }
}

/* ---------------- حماية الوقت للنسخة المفعّلة ----------------
   مفيش تجربة مجانية. بعد التفعيل البرنامج بيسجّل آخر وقت اتفتح فيه في مكانين
   (ملف جوه بيانات البرنامج + مفتاح في الريجستري HKCU)، وكل نسخة موقّعة ومربوطة برقم الجهاز.
   لو التاريخ اتغيّر لورا عن آخر وقت مسجّل (أو عن آخر تعديل في ملف البيانات)
   البرنامج بيتقفل لحد ما التاريخ والوقت يتظبطوا. */
const REG_KEY = 'HKCU\\Software\\RJCouture';
const SKEW_MS = 5 * 60 * 1000;

function clkSig(deviceId, l) {
  return crypto.createHash('sha256').update('rj-clk|' + deviceId + '|' + l).digest('hex');
}
function parseClk(raw, deviceId) {
  try {
    const o = JSON.parse(raw);
    if (o && o.d === deviceId && Number.isFinite(o.l) && o.g === clkSig(deviceId, o.l)) return o.l;
  } catch (e) {}
  return null;
}
function clkFile(ud) { return path.join(ud, 'clk.dat'); }
function readClkFile(ud, deviceId) {
  try { return parseClk(fs.readFileSync(clkFile(ud), 'utf8'), deviceId); } catch (e) { return null; }
}
function readClkReg(deviceId) {
  try {
    const out = execFileSync('reg', ['query', REG_KEY, '/v', 'c'], { encoding: 'utf8', windowsHide: true, stdio: ['ignore', 'pipe', 'ignore'] });
    const m = /\s+c\s+REG_SZ\s+(\S+)/.exec(out);
    return m ? parseClk(Buffer.from(m[1], 'base64').toString('utf8'), deviceId) : null;
  } catch (e) { return null; }
}
function writeClk(ud, deviceId, l, alsoReg) {
  const body = JSON.stringify({ d: deviceId, l, g: clkSig(deviceId, l) });
  try { fs.mkdirSync(ud, { recursive: true }); fs.writeFileSync(clkFile(ud), body); } catch (e) {}
  if (alsoReg) {
    try { execFileSync('reg', ['add', REG_KEY, '/v', 'c', '/t', 'REG_SZ', '/d', Buffer.from(body).toString('base64'), '/f'], { windowsHide: true, stdio: 'ignore' }); } catch (e) {}
  }
}

/* refMs: آخر وقت تعديل لملف البيانات (لو موجود). بيرجّع { ok:true } أو { ok:false, reason:'clock' } */
function clockStatus(userDataDir, deviceId, refMs, nowMs) {
  const now = nowMs == null ? Date.now() : nowMs;
  const f = readClkFile(userDataDir, deviceId);
  const r = readClkReg(deviceId);
  const marks = [f, r, refMs].filter(x => Number.isFinite(x) && x > 0);
  const l = marks.length ? Math.max(...marks) : now;
  if (now < l - SKEW_MS) return { ok: false, reason: 'clock', last: l };   // التاريخ رجع لورا: منكتبش حاجة عشان نفضل مقفولين
  const nl = Math.max(l, now);
  const needReg = r == null || (nl - r > 60 * 60 * 1000);
  if (f == null || nl - f > 60 * 1000 || needReg) writeClk(userDataDir, deviceId, nl, needReg);
  return { ok: true, last: nl };
}

/* ---------------- كود فك القفل (من صاحب البرنامج) ----------------
   RJU.<رقم-الكود>.<التوقيع> : توقيع على rju|<رقم الجهاز>|<رقم الكود>. بيتقبل مرة واحدة بس على الجهاز،
   وبيصفّر علامات الوقت لوقت الجهاز الحالي. صاحب البرنامج بيبعته بعد ما يتأكد إن العميل ظبط التاريخ. */
const USED_REG = 'u';
function usedFile(ud) { return path.join(ud, 'clk.used'); }
function readUsed(ud) {
  const set = new Set();
  try { JSON.parse(fs.readFileSync(usedFile(ud), 'utf8')).forEach(x => set.add(String(x))); } catch (e) {}
  try {
    const out = execFileSync('reg', ['query', REG_KEY, '/v', USED_REG], { encoding: 'utf8', windowsHide: true, stdio: ['ignore', 'pipe', 'ignore'] });
    const m = /\s+u\s+REG_SZ\s+(\S+)/.exec(out);
    if (m) Buffer.from(m[1], 'base64').toString('utf8').split(',').filter(Boolean).forEach(x => set.add(x));
  } catch (e) {}
  return set;
}
function saveUsed(ud, set) {
  const arr = Array.from(set);
  try { fs.mkdirSync(ud, { recursive: true }); fs.writeFileSync(usedFile(ud), JSON.stringify(arr)); } catch (e) {}
  try { execFileSync('reg', ['add', REG_KEY, '/v', USED_REG, '/t', 'REG_SZ', '/d', Buffer.from(arr.join(',')).toString('base64'), '/f'], { windowsHide: true, stdio: 'ignore' }); } catch (e) {}
}
function resetSerial(deviceId, code) {
  const c = String(code || '').replace(/\s+/g, '');
  const parts = c.split('.');
  if (parts.length !== 3 || !/^RJU$/i.test(parts[0]) || !/^[0-9a-z]{6,20}$/i.test(parts[1])) return null;
  const serial = parts[1].toLowerCase();
  return sigOk('rju|' + deviceId + '|' + serial, sigFromB64(parts[2])) ? serial : null;
}
function isResetCode(code) { return /^RJU\./i.test(String(code || '').replace(/\s+/g, '')); }
/* dataFile: ملف البيانات (بنحدّث وقت تعديله عشان مايفضلش قافل بسبب وقت في المستقبل) */
function applyReset(userDataDir, deviceId, code, nowMs, dataFile) {
  const serial = resetSerial(deviceId, code);
  if (!serial) return false;
  const used = readUsed(userDataDir);
  if (used.has(serial)) return false;
  const now = nowMs == null ? Date.now() : nowMs;
  writeClk(userDataDir, deviceId, now, true);
  if (dataFile) { try { const d = new Date(now); fs.utimesSync(dataFile, d, d); } catch (e) {} }
  used.add(serial);
  saveUsed(userDataDir, used);
  return true;
}

module.exports = { getDeviceId, isActivated, activate, licenseBiz, licenseInfo, codeInfo, codeBiz, BIZ_TYPES, clockStatus, isResetCode, applyReset };
