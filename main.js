'use strict';
const { app, BrowserWindow, Menu, dialog, ipcMain, protocol, net, shell, clipboard } = require('electron');
const path = require('path');
const fs = require('fs');
const { pathToFileURL } = require('url');
const { createStore, loadGas } = require('./gas-shim');
const license = require('./license');

/* مجلد البيانات ثابت على الاسم القديم عشان بيانات العملاء الحاليين ما تضيعش لما اسم البرنامج اتغيّر */
app.setPath('userData', path.join(app.getPath('appData'), 'RJ COUTURE'));

protocol.registerSchemesAsPrivileged([
  { scheme: 'rjimg', privileges: { standard: true, secure: true, supportFetchAPI: true, bypassCSP: true } }
]);

if (!app.requestSingleInstanceLock()) app.quit();

let win = null, store = null, gas = null;
let dataFile, imgDir, bakDir;

/* ---------- نسخ احتياطي ---------- */
const stamp = () => new Date().toISOString().replace(/[-:T]/g, '').slice(0, 14);
function backup(tag) {
  store.save();
  if (!fs.existsSync(dataFile)) return '';
  const f = path.join(bakDir, 'db-' + stamp() + '-' + tag + '.json');
  fs.copyFileSync(dataFile, f);
  return f;
}
function dailyBackup() {
  const today = stamp().slice(0, 8);
  const files = fs.readdirSync(bakDir).filter(n => n.startsWith('db-')).sort();
  if (!files.some(n => n.startsWith('db-' + today))) backup('auto');
  const all = fs.readdirSync(bakDir).filter(n => n.startsWith('db-')).sort();
  all.slice(0, Math.max(0, all.length - 40)).forEach(n => { try { fs.unlinkSync(path.join(bakDir, n)); } catch (e) {} });
}

/* ---------- تعديل الواجهة (Index.html الأصلي بيفضل زي ما هو) ---------- */
const SHIM = `(function(){
function mk(ok,fail){return new Proxy({},{get:function(t,k){
 if(k==='withSuccessHandler')return function(h){return mk(h,fail)};
 if(k==='withFailureHandler')return function(h){return mk(ok,h)};
 return function(){var a=Array.prototype.slice.call(arguments);
  window.rj.call(String(k),a).then(function(r){if(ok)ok(r)},function(e){if(fail)fail(e)})}}})}
window.google={script:{run:mk(null,null)}};
window.alert=function(m){window.rj.alert(m)};
window.confirm=function(m){return window.rj.confirm(m)};
})();`;

function buildUi() {
  let h = fs.readFileSync(path.join(__dirname, 'app', 'Index.html'), 'utf8');
  const rep = (a, b, label) => {
    if (!h.includes(a)) { console.warn('patch not applied:', label); return; }
    h = h.replace(a, () => b);
  };
  rep('<script>', '<script>' + SHIM + '</script>\n<script>', 'shim');
  rep('data:image\\/)/i.test(u)', 'data:image\\/|rjimg:\\/\\/)/i.test(u)', 'imgNorm');
  rep('function printHtml(html){', 'function printHtml(html){if(window.rj&&window.rj.print){window.rj.print(html);return}', 'print');
  const out = path.join(app.getPath('userData'), 'ui.html');
  fs.writeFileSync(out, h);
  return out;
}

/* ---------- النافذة والقائمة ---------- */
function createWindow() {
  win = new BrowserWindow({
    width: 1366, height: 820, show: false, title: 'RJ SOFT',
    webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, nodeIntegration: false, devTools: false }
  });
  win.maximize();
  win.once('ready-to-show', () => win.show());
  win.webContents.on('did-finish-load', () => { if (isActivated()) win.webContents.executeJavaScript(TRIAL_BAR_JS).catch(() => {}); });
  win.webContents.setWindowOpenHandler(({ url }) => {
    if (/^https?:/i.test(url)) { shell.openExternal(url); return { action: 'deny' }; }
    return { action: 'allow' };
  });
  showGate();
}

let devIdCache = null;
const devId = () => devIdCache || (devIdCache = license.getDeviceId(app.getPath('userData')));

let guardCache = { at: 0, st: { ok: true } };
function dataMtime() { try { return fs.statSync(dataFile).mtimeMs; } catch (e) { return 0; } }
function guardNow(force) {
  const t = Date.now(), c = guardCache;
  if (force || t - c.at > 30000 || t < c.at) {
    guardCache = { at: t, st: license.clockStatus(app.getPath('userData'), devId(), dataMtime()) };
  }
  return guardCache.st;
}
/* ---------------- التحديث التلقائي (GitHub Releases) ---------------- */
let autoUpdater = null, manualCheck = false;
function setupUpdates() {
  if (!app.isPackaged) return;
  try { autoUpdater = require('electron-updater').autoUpdater; } catch (e) { return; }
  autoUpdater.logger = null;
  autoUpdater.autoDownload = true;
  autoUpdater.autoInstallOnAppQuit = true;
  autoUpdater.on('update-not-available', () => {
    if (manualCheck) { manualCheck = false; dialog.showMessageBox(win, { type: 'info', message: 'إنت على آخر إصدار من البرنامج.' }); }
  });
  autoUpdater.on('error', () => {
    if (manualCheck) { manualCheck = false; dialog.showMessageBox(win, { type: 'warning', message: 'تعذّر التحقق من التحديثات.', detail: 'اتأكد إن الإنترنت شغال وجرّب تاني.' }); }
  });
  autoUpdater.on('update-downloaded', (info) => {
    manualCheck = false;
    dialog.showMessageBox(win, {
      type: 'info', buttons: ['إعادة التشغيل وتثبيت التحديث الآن', 'لاحقًا'], defaultId: 0, cancelId: 1,
      title: 'تحديث جديد', message: 'تم تنزيل الإصدار ' + info.version + ' من البرنامج.',
      detail: 'هيتثبّت تلقائيًا لما تقفل البرنامج، أو تقدر تعمل إعادة تشغيل دلوقتي. بياناتك مش هتتأثر.'
    }).then(r => { if (r.response === 0) autoUpdater.quitAndInstall(); }).catch(() => {});
  });
  setTimeout(() => checkForUpdates(false), 15000);
  setInterval(() => checkForUpdates(false), 4 * 60 * 60 * 1000);
}
function checkForUpdates(manual) {
  if (!autoUpdater) {
    if (manual) dialog.showMessageBox(win, { type: 'info', message: 'التحديث التلقائي بيشتغل في النسخة المثبّتة بس.' });
    return;
  }
  manualCheck = !!manual;
  try { Promise.resolve(autoUpdater.checkForUpdates()).catch(() => {}); } catch (e) {}
}

/* الوقت الفعلي = الأكبر بين ساعة الجهاز وآخر وقت مسجّل، عشان رجوع الساعة لورا ميرجّعش تجربة خلصت */
const effNow = () => Math.max(Date.now(), (guardCache.st && guardCache.st.last) || 0);
const isActivated = () => license.isActivated(app.getPath('userData'), devId(), effNow());
const licBiz = () => license.licenseBiz(app.getPath('userData'), devId(), effNow());   // null لو مش مفعّل
const BIZ_NAMES = { clothes: 'ملابس وأحذية', grocery: 'سوبر ماركت وبقالة', pharmacy: 'صيدلية ومستحضرات تجميل', electronics: 'موبايلات وإلكترونيات', general: 'محل تجزئة عام', restaurant: 'مطعم', cafe: 'كافيه' };
const canUse = () => guardNow(false).ok && isActivated();

let onGate = false;
function showGate() {
  if (guardNow(true).ok && isActivated()) { onGate = false; win.loadFile(buildUi()); }
  else { onGate = true; win.loadFile(path.join(__dirname, 'activation.html')); }
}
const licInfo = () => license.licenseInfo(app.getPath('userData'), devId(), effNow());

/* شريط الكود التجريبي (بيظهر بس لو الترخيص تجريبي) */
const TRIAL_BAR_JS = `(async()=>{try{
 if(/activation\\.html$/.test(location.pathname))return;
 const t=await window.license.status(); if(!t||!t.activated||!t.expiresAt)return;
 if(document.getElementById('rjTrialBar'))return;
 const b=document.createElement('div'); b.id='rjTrialBar';
 b.style.cssText='position:fixed;bottom:0;left:0;right:0;z-index:99998;background:#b4883a;color:#fff;padding:6px 14px;font:13px "Segoe UI",Tahoma,sans-serif;direction:rtl;display:flex;gap:12px;align-items:center;justify-content:center';
 const txt=document.createElement('span'), btn=document.createElement('button');
 btn.textContent='إدخال كود دايم'; btn.style.cssText='cursor:pointer;border:none;border-radius:6px;padding:3px 12px';
 btn.onclick=()=>window.license.openActivation();
 b.append(txt,btn); document.body.appendChild(b); document.body.style.paddingBottom='34px';
 const fmt=ms=>{const m=Math.max(0,Math.floor(ms/60000)),d=Math.floor(m/1440),h=Math.floor(m%1440/60),mi=m%60;return d>0?d+' يوم و '+h+' ساعة':(h>0?h+' ساعة و '+mi+' دقيقة':mi+' دقيقة')};
 const tick=()=>{const left=t.expiresAt-Date.now();txt.textContent='نسخة تجريبية - المتبقي: '+fmt(left);b.style.background=left<3600000?'#c0392b':'#b4883a'};
 tick(); setInterval(tick,30000);
}catch(e){}})()`;

async function importXlsx() {
  const r = await dialog.showOpenDialog(win, { title: 'اختر ملف Excel (نسخة الشيت)', filters: [{ name: 'Excel', extensions: ['xlsx', 'xls'] }], properties: ['openFile'] });
  if (r.canceled || !r.filePaths[0]) return;
  try {
    const XLSX = require('xlsx');
    const wb = XLSX.read(fs.readFileSync(r.filePaths[0]), { type: 'buffer', cellDates: true });
    const aoa = {};
    wb.SheetNames.forEach(n => { aoa[n] = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: '', blankrows: false }); });
    const ok = dialog.showMessageBoxSync(win, {
      type: 'warning', buttons: ['استيراد', 'إلغاء'], defaultId: 1, cancelId: 1, noLink: true,
      message: 'الاستيراد هيستبدل بيانات البرنامج الحالية ببيانات الملف.\nهتتحفظ نسخة احتياطية قبلها تلقائيًا. نكمل؟'
    });
    if (ok !== 0) return;
    backup('before-import');
    const done = gas.importSheets(aoa);
    gas.call('setupStore', []);
    win.webContents.reload();
    dialog.showMessageBox(win, { type: 'info', message: 'تم الاستيراد: ' + done.join('، ') });
  } catch (e) {
    dialog.showErrorBox('فشل الاستيراد', String(e.message || e));
  }
}

async function restoreBackup() {
  const r = await dialog.showOpenDialog(win, { title: 'اختر نسخة احتياطية', defaultPath: bakDir, filters: [{ name: 'JSON', extensions: ['json'] }], properties: ['openFile'] });
  if (r.canceled || !r.filePaths[0]) return;
  try {
    JSON.parse(fs.readFileSync(r.filePaths[0], 'utf8'));
    if (dialog.showMessageBoxSync(win, { type: 'warning', buttons: ['استرجاع', 'إلغاء'], defaultId: 1, cancelId: 1, noLink: true, message: 'هيتم استبدال البيانات الحالية بالنسخة المختارة، والبرنامج هيتقفل ويفتح تاني. نكمل؟' }) !== 0) return;
    backup('before-restore');
    fs.copyFileSync(r.filePaths[0], dataFile);
    app.relaunch(); app.exit(0);
  } catch (e) {
    dialog.showErrorBox('فشل الاسترجاع', String(e.message || e));
  }
}

function buildMenu() {
  Menu.setApplicationMenu(Menu.buildFromTemplate([
    { label: 'ملف', submenu: [
      { label: 'استيراد بيانات من ملف Excel…', click: importXlsx },
      { label: 'نسخة احتياطية الآن', click: () => { const f = backup('manual'); dialog.showMessageBox(win, { type: 'info', message: 'تم حفظ النسخة الاحتياطية:\n' + f }); } },
      { label: 'استرجاع نسخة احتياطية…', click: restoreBackup },
      { label: 'فتح مجلد البيانات', click: () => shell.openPath(app.getPath('userData')) },
      { type: 'separator' },
      { role: 'quit', label: 'خروج' }
    ] },
    { label: 'مساعدة', submenu: [
      { label: 'التحقق من وجود تحديث…', click: () => checkForUpdates(true) },
      { label: 'تفعيل البرنامج…', click: () => { const li = licInfo(); if (!isActivated() || (li && li.exp)) { onGate = true; win.loadFile(path.join(__dirname, 'activation.html')); } } },
      { label: 'عن البرنامج ورقم الجهاز', click: () => {
          const deviceId = license.getDeviceId(app.getPath('userData'));
          dialog.showMessageBox(win, { type: 'info', title: 'عن البرنامج', message:
            'RJ SOFT - نظام إدارة المحلات\nالإصدار: ' + app.getVersion() +
            '\n\nصاحب البرنامج: مهندس فادي\nهاتف: 01005883940' +
            (licBiz() ? '\n\nنوع الترخيص: ' + (BIZ_NAMES[licBiz()] || licBiz()) + ((licInfo() && licInfo().exp) ? ' (تجريبي - ينتهي ' + new Date(licInfo().exp * 1000).toLocaleString('en-GB') + ')' : ' (دايم)') : '') +
            '\n\nرقم الجهاز:\n' + deviceId });
        } }
    ] },
    { label: 'عرض', submenu: [
      { role: 'reload', label: 'إعادة تحميل' },
      { role: 'togglefullscreen', label: 'ملء الشاشة' },
      { type: 'separator' },
      { role: 'zoomIn', label: 'تكبير' }, { role: 'zoomOut', label: 'تصغير' }, { role: 'resetZoom', label: 'الحجم الأصلي' }
    ] }
  ]));
}

/* ---------- تشغيل ---------- */
app.whenReady().then(() => {
  const ud = app.getPath('userData');
  dataFile = path.join(ud, 'data', 'db.json'); imgDir = path.join(ud, 'images'); bakDir = path.join(ud, 'backups');
  [path.dirname(dataFile), imgDir, bakDir].forEach(d => fs.mkdirSync(d, { recursive: true }));

  try { store = createStore(dataFile); }
  catch (e) { dialog.showErrorBox('ملف البيانات', e.message + '\n\nالنسخ الاحتياطية موجودة في:\n' + bakDir); shell.openPath(bakDir); app.quit(); return; }
  try { dailyBackup(); } catch (e) { console.warn(e); }

  gas = loadGas(path.join(__dirname, 'app', 'Code.gs'), { store, imgDir });
  try { if (!gas.call('getPublicLicenseStatus', []).active) gas.call('setupStore', []); }
  catch (e) { dialog.showErrorBox('تهيئة النظام', String(e.message || e)); }

  protocol.handle('rjimg', req => {
    const f = path.basename(decodeURIComponent(new URL(req.url).pathname));
    return net.fetch(pathToFileURL(path.join(imgDir, f)).toString());
  });

  ipcMain.handle('gas', (e, fn, args) => {
    if (!canUse()) { setImmediate(showGate); return { ok: false, error: 'انتهت فترة التجربة. فعّل البرنامج بكود التفعيل.' }; }
    try {
      const f = String(fn);
      let a = Array.isArray(args) ? args : [];
      const biz = licBiz();                       // بعد التفعيل: النوع من الكود بس
      if (biz && f === 'saveSettings' && a[1] && typeof a[1] === 'object') { a = a.slice(); a[1] = Object.assign({}, a[1]); delete a[1].BIZ_TYPE; delete a[1].BIZ_LOCKED; }
      let v = gas.call(f, a);
      if (biz && (f === 'getSettings' || f === 'saveSettings') && v && typeof v === 'object') v = Object.assign({}, v, { BIZ_TYPE: biz, BIZ_LOCKED: '1' });
      return { ok: true, value: v };
    }
    catch (err) { return { ok: false, error: String((err && err.message) || err) }; }
  });

  ipcMain.handle('license:version', () => app.getVersion());
  ipcMain.handle('license:status', () => {
    const g = guardNow(true);
    const activated = isActivated();
    const li = licInfo();
    return { activated, locked: activated && !g.ok, reason: g.reason || '', last: g.last || 0, expiresAt: (activated && li && li.exp) ? li.exp * 1000 : 0, trialExpired: !!(li && li.expired) };
  });
  ipcMain.handle('license:retry', () => { showGate(); });
  ipcMain.handle('license:copy', (e, text) => { try { clipboard.writeText(String(text || '')); return true; } catch (err) { return false; } });
  ipcMain.handle('license:open-activation', () => { onGate = true; win.loadFile(path.join(__dirname, 'activation.html')); });
  ipcMain.handle('license:get-device-id', () => license.getDeviceId(ud));
  ipcMain.handle('license:activate', (e, code) => {
    const deviceId = license.getDeviceId(ud);
    if (license.isResetCode(code)) {
      const okR = license.applyReset(ud, deviceId, code, Date.now(), dataFile);
      if (okR) { guardCache = { at: 0, st: { ok: true } }; showGate(); }
      return okR;
    }
    const ok = license.activate(ud, deviceId, code);
    if (ok) showGate();
    return ok;
  });

  ipcMain.on('dlg', (e, kind, msg) => {
    const w = BrowserWindow.fromWebContents(e.sender);
    const r = dialog.showMessageBoxSync(w, {
      type: kind === 'confirm' ? 'question' : 'info', message: msg, title: 'RJ SOFT', noLink: true,
      buttons: kind === 'confirm' ? ['موافق', 'إلغاء'] : ['موافق'], defaultId: 0, cancelId: kind === 'confirm' ? 1 : 0
    });
    e.returnValue = kind === 'confirm' ? r === 0 : true;
    if (w) w.webContents.focus();
  });

  ipcMain.handle('xlsx:save', async (e, rows, sheet, name) => {
    try {
      const XLSX = require('xlsx');
      const safe = String(name || 'export').replace(/[^\p{L}\p{N} ._-]/gu, '');
      const r = await dialog.showSaveDialog(win, { title: 'حفظ ملف Excel', defaultPath: path.join(app.getPath('documents'), safe + '.xlsx'), filters: [{ name: 'Excel', extensions: ['xlsx'] }] });
      if (r.canceled || !r.filePath) return { ok: false };
      const ws = XLSX.utils.aoa_to_sheet(Array.isArray(rows) ? rows : []);
      ws['!cols'] = ((rows && rows[0]) || []).map((_, i) => ({ wch: i === 0 ? 34 : 14 }));
      const wb = XLSX.utils.book_new(); wb.Workbook = { Views: [{ RTL: true }] };
      XLSX.utils.book_append_sheet(wb, ws, String(sheet || 'Sheet1').slice(0, 30));
      XLSX.writeFile(wb, r.filePath);
      return { ok: true, file: r.filePath };
    } catch (err) { return { ok: false, error: String(err.message || err) }; }
  });
  ipcMain.handle('print', (e, html) => new Promise(resolve => {
    const f = path.join(app.getPath('temp'), 'rj-print-' + Date.now() + '.html');
    fs.writeFileSync(f, html);
    const w = new BrowserWindow({ show: false, webPreferences: { sandbox: true } });
    const finish = res => { try { w.close(); } catch (x) {} try { fs.unlinkSync(f); } catch (x) {} resolve(res); };
    w.webContents.once('did-finish-load', () => setTimeout(() => {
      const opt = { silent: false, printBackground: true };
      const m = /@page\s*\{[^}]*size:\s*([\d.]+)mm\s+([\d.]+)mm/.exec(html);
      const mp = /@page\s*\{[^}]*size:\s*(A4|A5)/.exec(html);
      if (mp) opt.pageSize = mp[1];
      if (m) { opt.pageSize = { width: Math.round(m[1] * 1000), height: Math.round(m[2] * 1000) }; opt.margins = { marginType: 'none' }; }
      w.webContents.print(opt, (ok, why) => finish({ ok, why }));
    }, 400));
    w.loadFile(f);
  }));

  createWindow(); buildMenu();
  setupUpdates();
  setInterval(() => { try { if (win && !canUse()) showGate(); } catch (e) {} }, 60000);
});

/* فحص دوري: لو حد غيّر التاريخ والبرنامج شغال، يتقفل */
setInterval(() => { try { if (win && !onGate && !(guardNow(true).ok && isActivated())) showGate(); } catch (e) {} }, 60000);
app.on('second-instance', () => { if (win) { if (win.isMinimized()) win.restore(); win.focus(); } });
app.on('window-all-closed', () => { try { store && store.save(); } catch (e) {} app.quit(); });
