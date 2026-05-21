/* ==========================================================================
 * 0. CONSTANTS
 * ========================================================================== */
const SS = SpreadsheetApp.getActiveSpreadsheet();
const SHEETS = {
  USERS:          'Users',
  CATEGORIES:     'Categories',
  SUB_CATEGORIES: 'Sub_Categories',
  SUPPLIERS:      'Suppliers',
  CUSTOMERS:      'Customers',
  WOOD_STOCKS:    'Wood_Stocks',
  PURCHASES:      'Purchases',
  SALES:          'Sales',
  SALE_ITEMS:     'Sale_Items',
  PAYMENTS:       'Payments',
  EXPENSES:       'Expenses',
  IMPORT_LOGS:    'Import_Logs',
  SETTINGS:       'Settings',
  ACTIVITY_LOGS:  'Activity_Logs'
};

const HEADERS = {
  Users: ['id','name','email','phone','password','role','avatar_drive_id','is_active','created_at','updated_at','otp','otp_expires'],
  Categories: ['id','name','description','is_active','created_at','updated_at'],
  Sub_Categories: ['id','category_id','name','car_number','arrival_date','supplier_id','total_cft','notes','is_active','created_at','updated_at'],
  Suppliers: ['id','name','phone','email','address','balance','is_active','created_at','updated_at'],
  Customers: ['id','name','phone','email','address','balance','total_purchases','last_purchase_at','is_active','created_at','updated_at'],
  Wood_Stocks: ['id','serial','sub_cat_id','purchase_id','width','length','thickness','cft','buy_rate','sell_rate','qty','status','image_drive_id','notes','created_at','updated_at'],
  Purchases: ['id','supplier_id','sub_cat_id','invoice_no','purchase_date','total_amount','paid_amount','balance','notes','created_by','created_at','updated_at'],
  Sales: ['id','invoice_no','customer_id','sale_date','subtotal','discount','tax','total','paid','balance','payment_method','notes','status','created_by','created_at','updated_at'],
  Sale_Items: ['id','sale_id','wood_stock_id','serial','sub_cat_id','qty','cft','rate','line_total','buy_rate','profit'],
  Payments: ['id','type','direction','party_id','party_name','ref_type','ref_id','amount','method','payment_date','notes','created_by','created_at'],
  Expenses: ['id','category','amount','expense_date','description','paid_to','method','created_by','created_at'],
  Import_Logs: ['id','filename','rows_total','rows_ok','rows_failed','created_by','created_at','summary'],
  Settings: ['key','value','updated_at'],
  Activity_Logs: ['id','user_id','user_name','action','meta','created_at']
};

const ROLES = { ADMIN:'admin', MANAGER:'manager', CASHIER:'cashier', WAREHOUSE:'warehouse_staff' };
const OTP_TTL_MS = 10 * 60 * 1000;
const TOKEN_TTL_SEC = 60 * 60 * 4;
const CFT_FACTOR = 35.3146667; // 1 m^3 → ft^3
const DEFAULT_THICKNESS_M = 0.0254;

/* ==========================================================================
 * 1. WEB APP ENTRY
 * ========================================================================== */
function doGet(e) {
  const t = HtmlService.createTemplateFromFile('index');
  return t.evaluate()
    .setTitle(getSettingValue_('business_name') || 'Wood Trading POS')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1');
}

function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

/* ==========================================================================
 * 2. LOW-LEVEL UTILITIES
 * ========================================================================== */
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) throw new Error('Server busy. Please retry.');
  try { return fn(); } finally { try { lock.releaseLock(); } catch (e) {} }
}

function getSheet_(name) {
  let sh = SS.getSheetByName(name);
  if (!sh) {
    sh = SS.insertSheet(name);
    const hdr = HEADERS[name];
    if (hdr) {
      sh.getRange(1, 1, 1, hdr.length).setValues([hdr]).setFontWeight('bold').setBackground('#0B2447').setFontColor('#fff');
      sh.setFrozenRows(1);
    }
  }
  return sh;
}

function readAll_(name) {
  const sh = getSheet_(name);
  const rng = sh.getDataRange().getValues();
  if (!rng || rng.length < 2) return [];
  const hdr = rng[0];
  const out = [];
  for (let i = 1; i < rng.length; i++) {
    const row = rng[i];
    if (row.every(c => c === '' || c === null)) continue;
    const o = {};
    for (let j = 0; j < hdr.length; j++) {
      let v = row[j];
      // google.script.run sometimes drops payloads containing Date objects — coerce to ISO string.
      if (v instanceof Date) v = isNaN(v.getTime()) ? '' : v.toISOString();
      if (v === undefined) v = '';
      o[hdr[j]] = v;
    }
    o.__row = i + 1;
    out.push(o);
  }
  return out;
}

function findRow_(name, col, value) {
  const all = readAll_(name);
  for (const r of all) if (String(r[col]) === String(value)) return r;
  return null;
}

function appendRow_(name, obj) {
  const sh = getSheet_(name);
  const hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const row = hdr.map(h => (obj[h] !== undefined ? obj[h] : ''));
  sh.appendRow(row);
  return Object.assign({ __row: sh.getLastRow() }, obj);
}

function updateRow_(name, id, patch) {
  const sh = getSheet_(name);
  const data = sh.getDataRange().getValues();
  const hdr = data[0];
  const idCol = hdr.indexOf('id');
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idCol]) === String(id)) {
      const row = data[i].slice();
      Object.keys(patch).forEach(k => {
        const c = hdr.indexOf(k);
        if (c >= 0) row[c] = patch[k];
      });
      const upCol = hdr.indexOf('updated_at');
      if (upCol >= 0) row[upCol] = nowISO_();
      sh.getRange(i + 1, 1, 1, hdr.length).setValues([row]);
      const out = {}; hdr.forEach((h, idx) => out[h] = row[idx]);
      out.__row = i + 1;
      return out;
    }
  }
  return null;
}

function deleteRow_(name, id) {
  const sh = getSheet_(name);
  const data = sh.getDataRange().getValues();
  const hdr = data[0];
  const idCol = hdr.indexOf('id');
  for (let i = data.length - 1; i >= 1; i--) {
    if (String(data[i][idCol]) === String(id)) { sh.deleteRow(i + 1); return true; }
  }
  return false;
}

function nextId_(name) {
  const all = readAll_(name);
  let max = 0;
  all.forEach(r => { const n = parseInt(r.id, 10); if (n > max) max = n; });
  return max + 1;
}

function nowISO_() { return new Date().toISOString(); }
function today_()  { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function uid_()    { return Utilities.getUuid(); }

function hashPwd_(p) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(p) + '||wood-pos-salt');
  return raw.map(b => ('0' + (b < 0 ? b + 256 : b).toString(16)).slice(-2)).join('');
}

function genOtp_() {
  let s = '';
  for (let i = 0; i < 6; i++) s += Math.floor(Math.random() * 10);
  return s;
}

function logActivity_(userId, userName, action, meta) {
  appendRow_(SHEETS.ACTIVITY_LOGS, {
    id: nextId_(SHEETS.ACTIVITY_LOGS),
    user_id: userId || '',
    user_name: userName || '',
    action: action,
    meta: typeof meta === 'object' ? JSON.stringify(meta) : (meta || ''),
    created_at: nowISO_()
  });
}

function getSettingValue_(key) {
  const r = findRow_(SHEETS.SETTINGS, 'key', key);
  return r ? r.value : '';
}

function setSettingValue_(key, value) {
  const r = findRow_(SHEETS.SETTINGS, 'key', key);
  if (r) {
    const sh = getSheet_(SHEETS.SETTINGS);
    const hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const vc = hdr.indexOf('value') + 1;
    const uc = hdr.indexOf('updated_at') + 1;
    sh.getRange(r.__row, vc).setValue(value);
    sh.getRange(r.__row, uc).setValue(nowISO_());
  } else {
    appendRow_(SHEETS.SETTINGS, { key:key, value:value, updated_at:nowISO_() });
  }
}

function ok_(data)   { return { ok:true,  data:data }; }
function fail_(msg)  { return { ok:false, error:String(msg) }; }

function round_(n, d) { d = d == null ? 2 : d; const f = Math.pow(10, d); return Math.round((Number(n) || 0) * f) / f; }
function num_(v) { const n = Number(v); return isNaN(n) ? 0 : n; }
function computeCft_(w, l, t) {
  const tt = num_(t) > 0 ? num_(t) : DEFAULT_THICKNESS_M;
  return round_(num_(w) * num_(l) * tt * CFT_FACTOR, 4);
}

/* ==========================================================================
 * 3. AUTH
 * ========================================================================== */
function login(email, password) {
  try {
    if (!email || !password) return fail_('Email and password required.');
    const u = findRow_(SHEETS.USERS, 'email', String(email).toLowerCase().trim());
    if (!u) return fail_('No account with that email.');
    if (String(u.is_active) === 'false' || u.is_active === false) return fail_('Account disabled.');
    if (u.password !== hashPwd_(password)) return fail_('Incorrect password.');
    const token = Utilities.base64EncodeWebSafe(hashPwd_(u.id + '|' + Date.now()));
    CacheService.getScriptCache().put('tok:' + token, JSON.stringify({
      id: u.id, email: u.email, name: u.name, role: u.role
    }), TOKEN_TTL_SEC);
    logActivity_(u.id, u.name, 'login', { email: u.email });
    const safe = Object.assign({}, u); delete safe.password; delete safe.otp; delete safe.otp_expires;
    return ok_({ token: token, user: safe });
  } catch (e) { return fail_(e.message); }
}

function logout(token) {
  try { CacheService.getScriptCache().remove('tok:' + token); } catch (e) {}
  return ok_(true);
}

function verifyToken_(token) {
  if (!token) throw new Error('UNAUTHENTICATED');
  const cached = CacheService.getScriptCache().get('tok:' + token);
  if (!cached) throw new Error('SESSION_EXPIRED');
  return JSON.parse(cached);
}

function getCurrentUser(token) {
  try {
    const session = verifyToken_(token);
    const u = findRow_(SHEETS.USERS, 'id', session.id);
    if (!u) return fail_('User not found.');
    const safe = Object.assign({}, u); delete safe.password; delete safe.otp; delete safe.otp_expires;
    return ok_(safe);
  } catch (e) { return fail_(e.message); }
}

function requestPasswordReset(email) {
  try {
    if (!email) return fail_('Email required.');
    const u = findRow_(SHEETS.USERS, 'email', String(email).toLowerCase().trim());
    if (!u) return ok_({ sent: true }); // do not leak account existence
    const otp = genOtp_();
    const expires = Date.now() + OTP_TTL_MS;
    withLock_(() => updateRow_(SHEETS.USERS, u.id, { otp: otp, otp_expires: expires }));
    const biz = getSettingValue_('business_name') || 'Wood POS';
    try {
      MailApp.sendEmail({
        to: u.email,
        subject: biz + ' — Your password reset code',
        htmlBody: '<div style="font-family:Arial,sans-serif;max-width:520px;margin:auto;padding:24px;border:1px solid #e5e7eb;border-radius:14px">'
          + '<div style="background:linear-gradient(135deg,#0B2447,#19376D);color:#fff;padding:18px;border-radius:10px;text-align:center">'
          + '<div style="font-size:22px;font-weight:700">' + biz + '</div>'
          + '<div style="opacity:.8;font-size:13px;margin-top:4px">Password reset</div></div>'
          + '<p style="color:#111;font-size:15px;margin-top:18px">Hi ' + (u.name || '') + ',</p>'
          + '<p style="color:#374151">Use the code below to reset your password. It expires in 10 minutes.</p>'
          + '<div style="font-size:34px;font-weight:800;letter-spacing:10px;text-align:center;background:#F0F4FF;color:#0B2447;padding:18px;border-radius:10px;margin:18px 0">' + otp + '</div>'
          + '<p style="color:#6b7280;font-size:12px">If you didn\'t request this, ignore this email.</p></div>'
      });
    } catch (e) { /* mail may be unauth on first run */ }
    logActivity_(u.id, u.name, 'password_reset_requested', { email: u.email });
    return ok_({ sent: true });
  } catch (e) { return fail_(e.message); }
}

function resetPasswordWithOtp(email, otp, newPassword) {
  try {
    if (!email || !otp || !newPassword) return fail_('All fields required.');
    if (String(newPassword).length < 6) return fail_('Password must be at least 6 characters.');
    const u = findRow_(SHEETS.USERS, 'email', String(email).toLowerCase().trim());
    if (!u) return fail_('Invalid code.');
    if (!u.otp || String(u.otp) !== String(otp)) return fail_('Invalid code.');
    if (Number(u.otp_expires) < Date.now()) return fail_('Code expired. Request a new one.');
    withLock_(() => updateRow_(SHEETS.USERS, u.id, {
      password: hashPwd_(newPassword), otp: '', otp_expires: ''
    }));
    logActivity_(u.id, u.name, 'password_reset_completed', {});
    return ok_(true);
  } catch (e) { return fail_(e.message); }
}

function changePassword(token, oldPwd, newPwd) {
  try {
    const s = verifyToken_(token);
    const u = findRow_(SHEETS.USERS, 'id', s.id);
    if (!u || u.password !== hashPwd_(oldPwd)) return fail_('Old password incorrect.');
    if (String(newPwd).length < 6) return fail_('Password must be at least 6 characters.');
    withLock_(() => updateRow_(SHEETS.USERS, u.id, { password: hashPwd_(newPwd) }));
    logActivity_(u.id, u.name, 'password_changed', {});
    return ok_(true);
  } catch (e) { return fail_(e.message); }
}

/* ==========================================================================
 * 4. ROLE GATE
 * ========================================================================== */
function requireRole_(token, allowed) {
  const s = verifyToken_(token);
  if (allowed && allowed.indexOf(s.role) === -1) throw new Error('FORBIDDEN');
  return s;
}

/* ==========================================================================
 * 5. USERS (admin only writes; self-profile reads)
 * ========================================================================== */
function listUsers(token) {
  try {
    requireRole_(token, [ROLES.ADMIN, ROLES.MANAGER]);
    return ok_(readAll_(SHEETS.USERS).map(u => { const x = Object.assign({}, u); delete x.password; delete x.otp; delete x.otp_expires; return x; }));
  } catch (e) { return fail_(e.message); }
}

function saveUser(token, u) {
  try {
    requireRole_(token, [ROLES.ADMIN]);
    return withLock_(() => {
      if (!u.email) throw new Error('Email required.');
      const email = String(u.email).toLowerCase().trim();
      if (!u.id) {
        const exists = findRow_(SHEETS.USERS, 'email', email);
        if (exists) throw new Error('Email already in use.');
        const newU = {
          id: nextId_(SHEETS.USERS),
          name: u.name || '',
          email: email,
          phone: u.phone || '',
          password: hashPwd_(u.password || 'changeme'),
          role: u.role || ROLES.CASHIER,
          avatar_drive_id: u.avatar_drive_id || '',
          is_active: u.is_active === false ? false : true,
          created_at: nowISO_(),
          updated_at: nowISO_(),
          otp: '', otp_expires: ''
        };
        appendRow_(SHEETS.USERS, newU);
        delete newU.password;
        return ok_(newU);
      } else {
        const patch = {
          name: u.name, email: email, phone: u.phone, role: u.role,
          is_active: u.is_active === false ? false : true,
          avatar_drive_id: u.avatar_drive_id || ''
        };
        if (u.password) patch.password = hashPwd_(u.password);
        const r = updateRow_(SHEETS.USERS, u.id, patch);
        if (r) { delete r.password; delete r.otp; delete r.otp_expires; }
        return ok_(r);
      }
    });
  } catch (e) { return fail_(e.message); }
}

function deleteUser(token, id) {
  try {
    requireRole_(token, [ROLES.ADMIN]);
    return withLock_(() => { deleteRow_(SHEETS.USERS, id); return ok_(true); });
  } catch (e) { return fail_(e.message); }
}

/* ==========================================================================
 * 6. CATEGORIES + SUB_CATEGORIES (CARS)
 * ========================================================================== */
function listCategories(token) {
  try { verifyToken_(token); return ok_(readAll_(SHEETS.CATEGORIES)); }
  catch (e) { return fail_(e.message); }
}
function saveCategory(token, c) {
  try {
    requireRole_(token, [ROLES.ADMIN, ROLES.MANAGER]);
    return withLock_(() => {
      if (!c.id) {
        const row = { id: nextId_(SHEETS.CATEGORIES), name: c.name || '', description: c.description || '', is_active: c.is_active !== false, created_at: nowISO_(), updated_at: nowISO_() };
        appendRow_(SHEETS.CATEGORIES, row);
        return ok_(row);
      }
      return ok_(updateRow_(SHEETS.CATEGORIES, c.id, { name: c.name, description: c.description, is_active: c.is_active !== false }));
    });
  } catch (e) { return fail_(e.message); }
}
function deleteCategory(token, id) {
  try { requireRole_(token, [ROLES.ADMIN]); return withLock_(() => { deleteRow_(SHEETS.CATEGORIES, id); return ok_(true); }); }
  catch (e) { return fail_(e.message); }
}

function listSubCategories(token) {
  try { verifyToken_(token); return ok_(readAll_(SHEETS.SUB_CATEGORIES)); }
  catch (e) { return fail_(e.message); }
}
function saveSubCategory(token, c) {
  try {
    requireRole_(token, [ROLES.ADMIN, ROLES.MANAGER]);
    return withLock_(() => {
      if (!c.id) {
        const row = {
          id: nextId_(SHEETS.SUB_CATEGORIES),
          category_id: c.category_id || '',
          name: c.name || '',
          car_number: c.car_number || '',
          arrival_date: c.arrival_date || today_(),
          supplier_id: c.supplier_id || '',
          total_cft: num_(c.total_cft),
          notes: c.notes || '',
          is_active: c.is_active !== false,
          created_at: nowISO_(), updated_at: nowISO_()
        };
        appendRow_(SHEETS.SUB_CATEGORIES, row);
        return ok_(row);
      }
      return ok_(updateRow_(SHEETS.SUB_CATEGORIES, c.id, {
        category_id: c.category_id, name: c.name, car_number: c.car_number,
        arrival_date: c.arrival_date, supplier_id: c.supplier_id, total_cft: num_(c.total_cft),
        notes: c.notes, is_active: c.is_active !== false
      }));
    });
  } catch (e) { return fail_(e.message); }
}
function deleteSubCategory(token, id) {
  try { requireRole_(token, [ROLES.ADMIN]); return withLock_(() => { deleteRow_(SHEETS.SUB_CATEGORIES, id); return ok_(true); }); }
  catch (e) { return fail_(e.message); }
}

/* ==========================================================================
 * 7. SUPPLIERS + CUSTOMERS
 * ========================================================================== */
function listSuppliers(token) {
  try { verifyToken_(token); return ok_(readAll_(SHEETS.SUPPLIERS)); }
  catch (e) { return fail_(e.message); }
}
function saveSupplier(token, s) {
  try {
    requireRole_(token, [ROLES.ADMIN, ROLES.MANAGER]);
    return withLock_(() => {
      if (!s.id) {
        const row = { id: nextId_(SHEETS.SUPPLIERS), name: s.name || '', phone: s.phone || '', email: s.email || '', address: s.address || '', balance: num_(s.balance), is_active: s.is_active !== false, created_at: nowISO_(), updated_at: nowISO_() };
        appendRow_(SHEETS.SUPPLIERS, row);
        return ok_(row);
      }
      return ok_(updateRow_(SHEETS.SUPPLIERS, s.id, { name: s.name, phone: s.phone, email: s.email, address: s.address, is_active: s.is_active !== false }));
    });
  } catch (e) { return fail_(e.message); }
}
function deleteSupplier(token, id) {
  try { requireRole_(token, [ROLES.ADMIN]); return withLock_(() => { deleteRow_(SHEETS.SUPPLIERS, id); return ok_(true); }); }
  catch (e) { return fail_(e.message); }
}

function listCustomers(token) {
  try { verifyToken_(token); return ok_(readAll_(SHEETS.CUSTOMERS)); }
  catch (e) { return fail_(e.message); }
}
function saveCustomer(token, c) {
  try {
    requireRole_(token, [ROLES.ADMIN, ROLES.MANAGER, ROLES.CASHIER]);
    return withLock_(() => {
      if (!c.id) {
        const row = { id: nextId_(SHEETS.CUSTOMERS), name: c.name || '', phone: c.phone || '', email: c.email || '', address: c.address || '', balance: num_(c.balance), total_purchases: 0, last_purchase_at: '', is_active: c.is_active !== false, created_at: nowISO_(), updated_at: nowISO_() };
        appendRow_(SHEETS.CUSTOMERS, row);
        return ok_(row);
      }
      return ok_(updateRow_(SHEETS.CUSTOMERS, c.id, { name: c.name, phone: c.phone, email: c.email, address: c.address, is_active: c.is_active !== false }));
    });
  } catch (e) { return fail_(e.message); }
}
function deleteCustomer(token, id) {
  try { requireRole_(token, [ROLES.ADMIN]); return withLock_(() => { deleteRow_(SHEETS.CUSTOMERS, id); return ok_(true); }); }
  catch (e) { return fail_(e.message); }
}

/* ==========================================================================
 * 8. WOOD_STOCKS + image upload
 * ========================================================================== */
function listWoodStocks(token) {
  try { verifyToken_(token); return ok_(readAll_(SHEETS.WOOD_STOCKS)); }
  catch (e) { return fail_(e.message); }
}

function saveWoodStock(token, w) {
  try {
    requireRole_(token, [ROLES.ADMIN, ROLES.MANAGER, ROLES.WAREHOUSE]);
    return withLock_(() => {
      const cft = computeCft_(w.width, w.length, w.thickness);
      if (!w.id) {
        const row = {
          id: nextId_(SHEETS.WOOD_STOCKS),
          serial: w.serial || ('W' + Date.now().toString(36).toUpperCase()),
          sub_cat_id: w.sub_cat_id || '',
          purchase_id: w.purchase_id || '',
          width: num_(w.width), length: num_(w.length), thickness: num_(w.thickness) || DEFAULT_THICKNESS_M,
          cft: cft,
          buy_rate: num_(w.buy_rate),
          sell_rate: num_(w.sell_rate),
          qty: num_(w.qty) || 1,
          status: w.status || 'available',
          image_drive_id: w.image_drive_id || '',
          notes: w.notes || '',
          created_at: nowISO_(), updated_at: nowISO_()
        };
        appendRow_(SHEETS.WOOD_STOCKS, row);
        return ok_(row);
      }
      return ok_(updateRow_(SHEETS.WOOD_STOCKS, w.id, {
        serial: w.serial, sub_cat_id: w.sub_cat_id, width: num_(w.width), length: num_(w.length),
        thickness: num_(w.thickness) || DEFAULT_THICKNESS_M, cft: cft,
        buy_rate: num_(w.buy_rate), sell_rate: num_(w.sell_rate), qty: num_(w.qty),
        status: w.status, image_drive_id: w.image_drive_id, notes: w.notes
      }));
    });
  } catch (e) { return fail_(e.message); }
}

function deleteWoodStock(token, id) {
  try { requireRole_(token, [ROLES.ADMIN, ROLES.MANAGER]); return withLock_(() => { deleteRow_(SHEETS.WOOD_STOCKS, id); return ok_(true); }); }
  catch (e) { return fail_(e.message); }
}

function uploadWoodImage(token, base64, mimeType, filename) {
  try {
    requireRole_(token, [ROLES.ADMIN, ROLES.MANAGER, ROLES.WAREHOUSE]);
    const folder = getOrCreateImageFolder_();
    const blob = Utilities.newBlob(Utilities.base64Decode(base64), mimeType || 'image/jpeg', filename || ('wood_' + Date.now() + '.jpg'));
    const file = folder.createFile(blob);
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
    return ok_({ id: file.getId(), url: 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w600' });
  } catch (e) { return fail_(e.message); }
}

function getOrCreateImageFolder_() {
  const name = 'Wood POS Images';
  const it = DriveApp.getFoldersByName(name);
  return it.hasNext() ? it.next() : DriveApp.createFolder(name);
}

function bulkImportWoodStocks(token, rows) {
  try {
    requireRole_(token, [ROLES.ADMIN, ROLES.MANAGER, ROLES.WAREHOUSE]);
    return withLock_(() => {
      let ok = 0, fail = 0, errs = [];
      (rows || []).forEach((r, idx) => {
        try {
          const row = {
            id: nextId_(SHEETS.WOOD_STOCKS) + idx,
            serial: r.serial || ('W' + Date.now().toString(36) + idx),
            sub_cat_id: r.sub_cat_id || '',
            purchase_id: '',
            width: num_(r.width), length: num_(r.length),
            thickness: num_(r.thickness) || DEFAULT_THICKNESS_M,
            cft: computeCft_(r.width, r.length, r.thickness),
            buy_rate: num_(r.buy_rate), sell_rate: num_(r.sell_rate),
            qty: num_(r.qty) || 1, status: 'available',
            image_drive_id: '', notes: r.notes || '',
            created_at: nowISO_(), updated_at: nowISO_()
          };
          appendRow_(SHEETS.WOOD_STOCKS, row);
          ok++;
        } catch (e) { fail++; errs.push('Row ' + (idx + 1) + ': ' + e.message); }
      });
      appendRow_(SHEETS.IMPORT_LOGS, {
        id: nextId_(SHEETS.IMPORT_LOGS), filename: 'bulk_' + today_() + '.csv',
        rows_total: (rows || []).length, rows_ok: ok, rows_failed: fail,
        created_by: '', created_at: nowISO_(), summary: errs.slice(0, 8).join(' | ')
      });
      return ok_({ ok: ok, fail: fail, errors: errs });
    });
  } catch (e) { return fail_(e.message); }
}

/* ==========================================================================
 * 9. PURCHASES
 * ========================================================================== */
function listPurchases(token) {
  try { verifyToken_(token); return ok_(readAll_(SHEETS.PURCHASES)); }
  catch (e) { return fail_(e.message); }
}

function savePurchase(token, p) {
  try {
    const s = requireRole_(token, [ROLES.ADMIN, ROLES.MANAGER]);
    return withLock_(() => {
      const total = num_(p.total_amount);
      const paid  = num_(p.paid_amount);
      const id = p.id || nextId_(SHEETS.PURCHASES);
      const row = {
        id: id,
        supplier_id: p.supplier_id || '',
        sub_cat_id: p.sub_cat_id || '',
        invoice_no: p.invoice_no || ('PUR-' + id),
        purchase_date: p.purchase_date || today_(),
        total_amount: total, paid_amount: paid, balance: total - paid,
        notes: p.notes || '', created_by: s.id,
        created_at: nowISO_(), updated_at: nowISO_()
      };
      if (p.id) updateRow_(SHEETS.PURCHASES, p.id, row); else appendRow_(SHEETS.PURCHASES, row);

      // Auto-generate stocks if items provided
      (p.items || []).forEach(it => {
        appendRow_(SHEETS.WOOD_STOCKS, {
          id: nextId_(SHEETS.WOOD_STOCKS),
          serial: it.serial || ('W' + Date.now().toString(36) + Math.floor(Math.random() * 1000)),
          sub_cat_id: p.sub_cat_id || '',
          purchase_id: id,
          width: num_(it.width), length: num_(it.length),
          thickness: num_(it.thickness) || DEFAULT_THICKNESS_M,
          cft: computeCft_(it.width, it.length, it.thickness),
          buy_rate: num_(it.buy_rate), sell_rate: num_(it.sell_rate) || num_(it.buy_rate) * 1.25,
          qty: num_(it.qty) || 1, status: 'available',
          image_drive_id: '', notes: '',
          created_at: nowISO_(), updated_at: nowISO_()
        });
      });

      // Payment record
      if (paid > 0) {
        appendRow_(SHEETS.PAYMENTS, {
          id: nextId_(SHEETS.PAYMENTS), type: 'supplier_payment', direction: 'out',
          party_id: p.supplier_id || '', party_name: (findRow_(SHEETS.SUPPLIERS, 'id', p.supplier_id) || {}).name || '',
          ref_type: 'purchase', ref_id: id, amount: paid, method: p.method || 'cash',
          payment_date: p.purchase_date || today_(), notes: 'Auto from purchase', created_by: s.id, created_at: nowISO_()
        });
      }
      // Update supplier balance
      if (p.supplier_id) {
        const sup = findRow_(SHEETS.SUPPLIERS, 'id', p.supplier_id);
        if (sup) updateRow_(SHEETS.SUPPLIERS, sup.id, { balance: num_(sup.balance) + (total - paid) });
      }
      logActivity_(s.id, s.name, 'purchase_created', { id: id, total: total });
      return ok_(row);
    });
  } catch (e) { return fail_(e.message); }
}

function deletePurchase(token, id) {
  try { requireRole_(token, [ROLES.ADMIN]); return withLock_(() => { deleteRow_(SHEETS.PURCHASES, id); return ok_(true); }); }
  catch (e) { return fail_(e.message); }
}

/* ==========================================================================
 * 10. SALES (POS)
 * ========================================================================== */
function listSales(token) {
  try { verifyToken_(token); return ok_(readAll_(SHEETS.SALES)); }
  catch (e) { return fail_(e.message); }
}

function getSale(token, id) {
  try {
    verifyToken_(token);
    const sale = findRow_(SHEETS.SALES, 'id', id);
    if (!sale) return fail_('Sale not found.');
    const items = readAll_(SHEETS.SALE_ITEMS).filter(x => String(x.sale_id) === String(id));
    return ok_({ sale: sale, items: items });
  } catch (e) { return fail_(e.message); }
}

function createSale(token, payload) {
  try {
    const s = requireRole_(token, [ROLES.ADMIN, ROLES.MANAGER, ROLES.CASHIER]);
    return withLock_(() => {
      const items = payload.items || [];
      if (!items.length) throw new Error('Cart is empty.');
      const id = nextId_(SHEETS.SALES);
      const prefix = getSettingValue_('invoice_prefix') || 'INV-';
      const invoice_no = prefix + String(id).padStart(5, '0');

      let subtotal = 0, profit = 0;
      const stocks = readAll_(SHEETS.WOOD_STOCKS);
      const stockMap = {}; stocks.forEach(x => stockMap[x.id] = x);

      // Validate + accumulate
      items.forEach(it => {
        const st = stockMap[it.wood_stock_id];
        if (!st) throw new Error('Wood stock missing: ' + it.wood_stock_id);
        if (num_(st.qty) < num_(it.qty)) throw new Error('Insufficient stock for ' + st.serial);
        const line = num_(it.qty) * num_(it.rate);
        subtotal += line;
        profit += (num_(it.rate) - num_(st.buy_rate)) * num_(it.qty);
      });

      const discount = num_(payload.discount);
      const tax = num_(payload.tax);
      const total = round_(subtotal - discount + tax, 2);
      const paid = num_(payload.paid);
      const balance = round_(total - paid, 2);

      const saleRow = {
        id: id, invoice_no: invoice_no, customer_id: payload.customer_id || '',
        sale_date: payload.sale_date || today_(),
        subtotal: round_(subtotal, 2), discount: discount, tax: tax, total: total,
        paid: paid, balance: balance, payment_method: payload.payment_method || 'cash',
        notes: payload.notes || '', status: balance <= 0 ? 'paid' : 'partial',
        created_by: s.id, created_at: nowISO_(), updated_at: nowISO_()
      };
      appendRow_(SHEETS.SALES, saleRow);

      items.forEach(it => {
        const st = stockMap[it.wood_stock_id];
        const lineTotal = round_(num_(it.qty) * num_(it.rate), 2);
        appendRow_(SHEETS.SALE_ITEMS, {
          id: nextId_(SHEETS.SALE_ITEMS), sale_id: id, wood_stock_id: it.wood_stock_id,
          serial: st.serial, sub_cat_id: st.sub_cat_id, qty: num_(it.qty),
          cft: num_(st.cft), rate: num_(it.rate), line_total: lineTotal,
          buy_rate: num_(st.buy_rate), profit: round_((num_(it.rate) - num_(st.buy_rate)) * num_(it.qty), 2)
        });
        const newQty = num_(st.qty) - num_(it.qty);
        updateRow_(SHEETS.WOOD_STOCKS, st.id, { qty: newQty, status: newQty <= 0 ? 'sold' : 'available' });
      });

      if (paid > 0) {
        appendRow_(SHEETS.PAYMENTS, {
          id: nextId_(SHEETS.PAYMENTS), type: 'customer_payment', direction: 'in',
          party_id: payload.customer_id || '', party_name: (findRow_(SHEETS.CUSTOMERS, 'id', payload.customer_id) || {}).name || 'Walk-in',
          ref_type: 'sale', ref_id: id, amount: paid, method: payload.payment_method || 'cash',
          payment_date: payload.sale_date || today_(), notes: 'Auto from sale', created_by: s.id, created_at: nowISO_()
        });
      }
      if (payload.customer_id) {
        const c = findRow_(SHEETS.CUSTOMERS, 'id', payload.customer_id);
        if (c) updateRow_(SHEETS.CUSTOMERS, c.id, {
          balance: num_(c.balance) + balance,
          total_purchases: num_(c.total_purchases) + total,
          last_purchase_at: payload.sale_date || today_()
        });
      }
      logActivity_(s.id, s.name, 'sale_created', { invoice: invoice_no, total: total });
      return ok_({ sale: saleRow, invoice_no: invoice_no });
    });
  } catch (e) { return fail_(e.message); }
}

function deleteSale(token, id) {
  try {
    requireRole_(token, [ROLES.ADMIN]);
    return withLock_(() => {
      const items = readAll_(SHEETS.SALE_ITEMS).filter(x => String(x.sale_id) === String(id));
      items.forEach(it => deleteRow_(SHEETS.SALE_ITEMS, it.id));
      deleteRow_(SHEETS.SALES, id);
      return ok_(true);
    });
  } catch (e) { return fail_(e.message); }
}

/* ==========================================================================
 * 11. PAYMENTS
 * ========================================================================== */
function listPayments(token) {
  try { verifyToken_(token); return ok_(readAll_(SHEETS.PAYMENTS)); }
  catch (e) { return fail_(e.message); }
}
function savePayment(token, p) {
  try {
    const s = requireRole_(token, [ROLES.ADMIN, ROLES.MANAGER, ROLES.CASHIER]);
    return withLock_(() => {
      const row = {
        id: p.id || nextId_(SHEETS.PAYMENTS),
        type: p.type || 'customer_payment',
        direction: p.direction || (p.type === 'supplier_payment' ? 'out' : 'in'),
        party_id: p.party_id || '', party_name: p.party_name || '',
        ref_type: p.ref_type || '', ref_id: p.ref_id || '',
        amount: num_(p.amount), method: p.method || 'cash',
        payment_date: p.payment_date || today_(),
        notes: p.notes || '', created_by: s.id, created_at: nowISO_()
      };
      if (p.id) updateRow_(SHEETS.PAYMENTS, p.id, row);
      else appendRow_(SHEETS.PAYMENTS, row);

      // Balance update
      if (row.party_id) {
        const sh = row.type === 'supplier_payment' ? SHEETS.SUPPLIERS : SHEETS.CUSTOMERS;
        const party = findRow_(sh, 'id', row.party_id);
        if (party) {
          const delta = row.direction === 'in' ? -num_(row.amount) : -num_(row.amount); // both reduce balance owed
          updateRow_(sh, party.id, { balance: num_(party.balance) + delta });
        }
      }
      return ok_(row);
    });
  } catch (e) { return fail_(e.message); }
}
function deletePayment(token, id) {
  try { requireRole_(token, [ROLES.ADMIN]); return withLock_(() => { deleteRow_(SHEETS.PAYMENTS, id); return ok_(true); }); }
  catch (e) { return fail_(e.message); }
}

/* ==========================================================================
 * 12. EXPENSES
 * ========================================================================== */
function listExpenses(token) {
  try { verifyToken_(token); return ok_(readAll_(SHEETS.EXPENSES)); }
  catch (e) { return fail_(e.message); }
}
function saveExpense(token, e) {
  try {
    const s = requireRole_(token, [ROLES.ADMIN, ROLES.MANAGER]);
    return withLock_(() => {
      const row = {
        id: e.id || nextId_(SHEETS.EXPENSES),
        category: e.category || 'general',
        amount: num_(e.amount),
        expense_date: e.expense_date || today_(),
        description: e.description || '',
        paid_to: e.paid_to || '', method: e.method || 'cash',
        created_by: s.id, created_at: nowISO_()
      };
      if (e.id) updateRow_(SHEETS.EXPENSES, e.id, row); else appendRow_(SHEETS.EXPENSES, row);
      return ok_(row);
    });
  } catch (e) { return fail_(e.message); }
}
function deleteExpense(token, id) {
  try { requireRole_(token, [ROLES.ADMIN]); return withLock_(() => { deleteRow_(SHEETS.EXPENSES, id); return ok_(true); }); }
  catch (e) { return fail_(e.message); }
}

/* ==========================================================================
 * 13. SETTINGS
 * ========================================================================== */
function getSettings(token) {
  try {
    verifyToken_(token);
    const rows = readAll_(SHEETS.SETTINGS);
    const map = {}; rows.forEach(r => map[r.key] = r.value);
    return ok_(map);
  } catch (e) { return fail_(e.message); }
}
function updateSettings(token, kv) {
  try {
    requireRole_(token, [ROLES.ADMIN]);
    return withLock_(() => {
      Object.keys(kv || {}).forEach(k => setSettingValue_(k, kv[k]));
      return ok_(true);
    });
  } catch (e) { return fail_(e.message); }
}

/* ==========================================================================
 * 14. INVOICE DATA
 * ========================================================================== */
function getInvoiceData(token, saleId) {
  try {
    verifyToken_(token);
    const sale = findRow_(SHEETS.SALES, 'id', saleId);
    if (!sale) return fail_('Sale not found.');
    const items = readAll_(SHEETS.SALE_ITEMS).filter(i => String(i.sale_id) === String(saleId));
    const customer = sale.customer_id ? findRow_(SHEETS.CUSTOMERS, 'id', sale.customer_id) : null;
    const sub_cats = readAll_(SHEETS.SUB_CATEGORIES);
    const sg = {}; readAll_(SHEETS.SETTINGS).forEach(r => sg[r.key] = r.value);
    const enriched = items.map(it => {
      const sc = sub_cats.find(x => String(x.id) === String(it.sub_cat_id));
      return Object.assign({}, it, { sub_cat_name: sc ? sc.name : '' });
    });
    return ok_({ sale: sale, items: enriched, customer: customer, settings: sg });
  } catch (e) { return fail_(e.message); }
}

/* ==========================================================================
 * 15. DASHBOARD + REPORTS
 * ========================================================================== */
function getDashboardData(token) {
  try {
    const s = verifyToken_(token);
    const sales = readAll_(SHEETS.SALES);
    const items = readAll_(SHEETS.SALE_ITEMS);
    const stocks = readAll_(SHEETS.WOOD_STOCKS);
    const cust = readAll_(SHEETS.CUSTOMERS);
    const exp = readAll_(SHEETS.EXPENSES);
    const acts = readAll_(SHEETS.ACTIVITY_LOGS);
    const sub_cats = readAll_(SHEETS.SUB_CATEGORIES);

    const today = today_();
    const yest  = Utilities.formatDate(new Date(Date.now() - 86400000), Session.getScriptTimeZone(), 'yyyy-MM-dd');

    const todaySales = sales.filter(x => String(x.sale_date).substring(0, 10) === today);
    const yestSales  = sales.filter(x => String(x.sale_date).substring(0, 10) === yest);

    const sumTotal = arr => arr.reduce((a, b) => a + num_(b.total), 0);
    const itemsBySale = {};
    items.forEach(i => { (itemsBySale[i.sale_id] = itemsBySale[i.sale_id] || []).push(i); });
    const profitFor = saleArr => saleArr.reduce((a, s) => a + (itemsBySale[s.id] || []).reduce((x, y) => x + num_(y.profit), 0), 0);

    // 30-day series
    const series = [];
    for (let i = 29; i >= 0; i--) {
      const d = Utilities.formatDate(new Date(Date.now() - i * 86400000), Session.getScriptTimeZone(), 'yyyy-MM-dd');
      const dayTotal = sales.filter(x => String(x.sale_date).substring(0, 10) === d).reduce((a, b) => a + num_(b.total), 0);
      series.push({ date: d, total: round_(dayTotal, 2) });
    }

    // Stock status by sub_cat
    const scMap = {}; sub_cats.forEach(sc => scMap[sc.id] = sc.name);
    const stockStatus = {};
    stocks.forEach(st => {
      const k = scMap[st.sub_cat_id] || 'Unassigned';
      stockStatus[k] = stockStatus[k] || { sub_cat: k, available: 0, sold: 0 };
      if (String(st.status) === 'sold' || num_(st.qty) <= 0) stockStatus[k].sold += 1;
      else stockStatus[k].available += num_(st.qty);
    });

    // Top 5 customers
    const custTotals = {};
    sales.forEach(s => { if (s.customer_id) custTotals[s.customer_id] = (custTotals[s.customer_id] || 0) + num_(s.total); });
    const top = Object.keys(custTotals).map(id => {
      const c = cust.find(x => String(x.id) === String(id));
      return { name: c ? c.name : 'Customer #' + id, total: round_(custTotals[id], 2) };
    }).sort((a, b) => b.total - a.total).slice(0, 5);

    // Expense breakdown
    const expB = {};
    exp.forEach(e => { expB[e.category] = (expB[e.category] || 0) + num_(e.amount); });
    const expArr = Object.keys(expB).map(k => ({ category: k, total: round_(expB[k], 2) }));

    // Alerts
    const lowThr = num_(getSettingValue_('low_stock_threshold')) || 5;
    const alerts = [];
    const lowCount = stocks.filter(st => num_(st.qty) > 0 && num_(st.qty) <= lowThr).length;
    if (lowCount > 0) alerts.push({ type: 'warning', icon: 'fa-triangle-exclamation', text: lowCount + ' wood stocks running low' });
    const overdue = cust.filter(c => num_(c.balance) > 0).length;
    if (overdue > 0) alerts.push({ type: 'info', icon: 'fa-hand-holding-dollar', text: overdue + ' customers with outstanding balance' });
    const tSales = sumTotal(todaySales);
    if (tSales > 0) alerts.push({ type: 'success', icon: 'fa-chart-line', text: 'Today\'s sales: ' + tSales.toFixed(2) });

    const activity = acts.slice(-20).reverse();

    return ok_({
      greeting_meta: { user: s.name, role: s.role, date: today },
      stats: {
        today_sales: round_(sumTotal(todaySales), 2),
        today_profit: round_(profitFor(todaySales), 2),
        stock_count: stocks.reduce((a, b) => a + num_(b.qty), 0),
        low_stock_alerts: lowCount
      },
      trends: {
        sales_today: round_(sumTotal(todaySales), 2),
        sales_yesterday: round_(sumTotal(yestSales), 2),
        profit_today: round_(profitFor(todaySales), 2),
        profit_yesterday: round_(profitFor(yestSales), 2),
        customers_today: new Set(todaySales.map(x => x.customer_id).filter(Boolean)).size,
        customers_yesterday: new Set(yestSales.map(x => x.customer_id).filter(Boolean)).size
      },
      alerts: alerts,
      daily_sales_series: series,
      stock_status: Object.values(stockStatus),
      top_customers: top,
      expense_breakdown: expArr,
      activity_feed: activity
    });
  } catch (e) { return fail_(e.message); }
}

function getProfitLoss(token, from, to) {
  try {
    verifyToken_(token);
    const sales = readAll_(SHEETS.SALES);
    const items = readAll_(SHEETS.SALE_ITEMS);
    const exp = readAll_(SHEETS.EXPENSES);
    const inRange = (d) => (!from || d >= from) && (!to || d <= to);
    const fSales = sales.filter(s => inRange(String(s.sale_date).substring(0, 10)));
    const sids = new Set(fSales.map(s => String(s.id)));
    const fItems = items.filter(i => sids.has(String(i.sale_id)));
    const fExp   = exp.filter(e => inRange(String(e.expense_date).substring(0, 10)));
    const revenue = fSales.reduce((a, b) => a + num_(b.total), 0);
    const cogs = fItems.reduce((a, b) => a + num_(b.buy_rate) * num_(b.qty), 0);
    const grossProfit = revenue - cogs;
    const expenses = fExp.reduce((a, b) => a + num_(b.amount), 0);
    const net = grossProfit - expenses;
    return ok_({
      from: from || '', to: to || '',
      revenue: round_(revenue), cogs: round_(cogs), gross_profit: round_(grossProfit),
      expenses: round_(expenses), net_profit: round_(net),
      sales_count: fSales.length, expense_count: fExp.length
    });
  } catch (e) { return fail_(e.message); }
}

function getSalesSummary(token, from, to) {
  try {
    verifyToken_(token);
    const sales = readAll_(SHEETS.SALES);
    const inRange = (d) => (!from || d >= from) && (!to || d <= to);
    const f = sales.filter(s => inRange(String(s.sale_date).substring(0, 10)));
    const byDay = {};
    f.forEach(s => { const d = String(s.sale_date).substring(0, 10); byDay[d] = (byDay[d] || 0) + num_(s.total); });
    const series = Object.keys(byDay).sort().map(d => ({ date: d, total: round_(byDay[d]) }));
    return ok_({ rows: f, daily: series, total: round_(f.reduce((a, b) => a + num_(b.total), 0)) });
  } catch (e) { return fail_(e.message); }
}

function getStockAging(token) {
  try {
    verifyToken_(token);
    const stocks = readAll_(SHEETS.WOOD_STOCKS);
    const now = Date.now();
    const rows = stocks.map(st => {
      const d = st.created_at ? new Date(st.created_at).getTime() : now;
      const ageDays = Math.floor((now - d) / 86400000);
      let bucket = '0-30';
      if (ageDays > 30 && ageDays <= 60) bucket = '31-60';
      else if (ageDays > 60 && ageDays <= 90) bucket = '61-90';
      else if (ageDays > 90) bucket = '90+';
      return Object.assign({}, st, { age_days: ageDays, age_bucket: bucket });
    });
    return ok_(rows);
  } catch (e) { return fail_(e.message); }
}

function getCustomerAnalysis(token) {
  try {
    verifyToken_(token);
    const cust = readAll_(SHEETS.CUSTOMERS);
    const sales = readAll_(SHEETS.SALES);
    const rows = cust.map(c => {
      const cs = sales.filter(s => String(s.customer_id) === String(c.id));
      return {
        id: c.id, name: c.name, phone: c.phone,
        sales_count: cs.length,
        total_spend: round_(cs.reduce((a, b) => a + num_(b.total), 0)),
        balance: num_(c.balance), last_purchase_at: c.last_purchase_at
      };
    }).sort((a, b) => b.total_spend - a.total_spend);
    return ok_(rows);
  } catch (e) { return fail_(e.message); }
}

function getCarPnL(token, subCatId) {
  try {
    verifyToken_(token);
    const sub_cats = readAll_(SHEETS.SUB_CATEGORIES);
    const sales = readAll_(SHEETS.SALES);
    const items = readAll_(SHEETS.SALE_ITEMS);
    const purchases = readAll_(SHEETS.PURCHASES);
    const stocks = readAll_(SHEETS.WOOD_STOCKS);
    const filterSub = (x) => !subCatId || String(x.sub_cat_id) === String(subCatId);
    const cars = (subCatId ? sub_cats.filter(c => String(c.id) === String(subCatId)) : sub_cats);
    const out = cars.map(car => {
      const carStocks = stocks.filter(s => String(s.sub_cat_id) === String(car.id));
      const carItems = items.filter(i => String(i.sub_cat_id) === String(car.id));
      const cost = purchases.filter(p => String(p.sub_cat_id) === String(car.id)).reduce((a, b) => a + num_(b.total_amount), 0);
      const revenue = carItems.reduce((a, b) => a + num_(b.line_total), 0);
      const sold_pieces = carItems.reduce((a, b) => a + num_(b.qty), 0);
      const remaining = carStocks.reduce((a, b) => a + num_(b.qty), 0);
      return {
        id: car.id, name: car.name, car_number: car.car_number,
        cost: round_(cost), revenue: round_(revenue), profit: round_(revenue - cost),
        sold_pieces: sold_pieces, remaining_pieces: remaining
      };
    });
    return ok_(out);
  } catch (e) { return fail_(e.message); }
}

/* ==========================================================================
 * 16. ACTIVITY LOGS
 * ========================================================================== */
function listActivity(token, limit) {
  try {
    verifyToken_(token);
    const rows = readAll_(SHEETS.ACTIVITY_LOGS).slice(-(limit || 100)).reverse();
    return ok_(rows);
  } catch (e) { return fail_(e.message); }
}

/* ==========================================================================
 * 17. setupDemoData — idempotent bootstrap + April 2026 seed
 * ========================================================================== */
function setupDemoData() {
  // 1. Create / verify all sheets with headers
  Object.keys(HEADERS).forEach(name => {
    const sh = SS.getSheetByName(name);
    if (!sh) {
      const ns = SS.insertSheet(name);
      ns.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]])
        .setFontWeight('bold').setBackground('#0B2447').setFontColor('#fff');
      ns.setFrozenRows(1);
    } else if (sh.getLastRow() < 1) {
      sh.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]])
        .setFontWeight('bold').setBackground('#0B2447').setFontColor('#fff');
      sh.setFrozenRows(1);
    }
  });

  // 2. Settings (KV)
  const defaults = {
    business_name: 'Your Business Name',
    business_address: 'Your Address',
    business_phone: '+1 000 000 0000',
    business_email: 'info@example.com',
    currency_code: 'USD',
    currency_symbol: '$',
    tax_rate: '0',
    low_stock_threshold: '5',
    theme_primary: '#0B2447',
    theme_accent: '#19376D',
    invoice_prefix: 'INV-',
    otp_from_name: 'Wood POS',
    business_logo_drive_id: '',
    thermal_footer: 'Thank you for your business!'
  };
  Object.keys(defaults).forEach(k => {
    if (!findRow_(SHEETS.SETTINGS, 'key', k)) setSettingValue_(k, defaults[k]);
  });

  // 3. Users (only if Users empty)
  const usersSh = getSheet_(SHEETS.USERS);
  if (usersSh.getLastRow() <= 1) {
    const seedUsers = [
      { name: 'Admin User',     email: 'admin@demo.com',     phone: '+10000000001', pwd: 'admin123',     role: ROLES.ADMIN },
      { name: 'Manager Mike',   email: 'manager@demo.com',   phone: '+10000000002', pwd: 'manager123',   role: ROLES.MANAGER },
      { name: 'Cashier Carol',  email: 'cashier@demo.com',   phone: '+10000000003', pwd: 'cashier123',   role: ROLES.CASHIER },
      { name: 'Warehouse Walt', email: 'warehouse@demo.com', phone: '+10000000004', pwd: 'warehouse123', role: ROLES.WAREHOUSE }
    ];
    seedUsers.forEach((u, i) => appendRow_(SHEETS.USERS, {
      id: i + 1, name: u.name, email: u.email, phone: u.phone,
      password: hashPwd_(u.pwd), role: u.role, avatar_drive_id: '',
      is_active: true, created_at: nowISO_(), updated_at: nowISO_(),
      otp: '', otp_expires: ''
    }));
  }

  // 4. Categories
  if (getSheet_(SHEETS.CATEGORIES).getLastRow() <= 1) {
    [
      { name: 'Teak',     description: 'Premium teak wood' },
      { name: 'Pine',     description: 'Soft pine wood' },
      { name: 'Oak',      description: 'Strong oak wood' },
      { name: 'Mahogany', description: 'Luxury mahogany' }
    ].forEach((c, i) => appendRow_(SHEETS.CATEGORIES, {
      id: i + 1, name: c.name, description: c.description,
      is_active: true, created_at: nowISO_(), updated_at: nowISO_()
    }));
  }

  // 5. Suppliers
  if (getSheet_(SHEETS.SUPPLIERS).getLastRow() <= 1) {
    [
      { name: 'Forest King Timber', phone: '+10000020001', email: 'sales@forestking.com', address: '12 Lumber Rd' },
      { name: 'Asian Hardwoods',    phone: '+10000020002', email: 'orders@asianhw.com',    address: '8 Port Ave' },
      { name: 'Pacific Wood Co.',   phone: '+10000020003', email: 'hello@pacificwood.com', address: '90 Coast Hwy' },
      { name: 'Northern Logs Ltd',  phone: '+10000020004', email: 'info@northlogs.com',    address: '5 Pine Way' },
      { name: 'Tropical Mills',     phone: '+10000020005', email: 'sales@tropmills.com',   address: '21 Jungle St' }
    ].forEach((s, i) => appendRow_(SHEETS.SUPPLIERS, {
      id: i + 1, name: s.name, phone: s.phone, email: s.email, address: s.address,
      balance: 0, is_active: true, created_at: nowISO_(), updated_at: nowISO_()
    }));
  }

  // 6. Customers
  if (getSheet_(SHEETS.CUSTOMERS).getLastRow() <= 1) {
    [
      { name: 'Acme Furniture',    phone: '+10000030001', email: 'po@acme-furn.com',     address: '101 Main St' },
      { name: 'Riverside Carpentry', phone: '+10000030002', email: 'orders@riversidec.com', address: '202 River Rd' },
      { name: 'Modern Interiors',  phone: '+10000030003', email: 'hello@moderninteriors.com', address: '303 Design Blvd' },
      { name: 'Heritage Homes',    phone: '+10000030004', email: 'build@heritage.com',   address: '404 Oak Ln' },
      { name: 'BuildCo Pvt',       phone: '+10000030005', email: 'po@buildco.com',       address: '505 Industry Ave' },
      { name: 'Walk-in Customer',  phone: '',             email: '',                     address: '' }
    ].forEach((c, i) => appendRow_(SHEETS.CUSTOMERS, {
      id: i + 1, name: c.name, phone: c.phone, email: c.email, address: c.address,
      balance: 0, total_purchases: 0, last_purchase_at: '', is_active: true,
      created_at: nowISO_(), updated_at: nowISO_()
    }));
  }

  // 7. Sub_Categories (Cars) — 8 shipments arriving across late March / early April 2026
  if (getSheet_(SHEETS.SUB_CATEGORIES).getLastRow() <= 1) {
    const subs = [
      { category_id: 1, name: 'Teak Car #1',     car_number: 'TK-2604-001', arrival_date: '2026-03-20', supplier_id: 1 },
      { category_id: 1, name: 'Teak Car #2',     car_number: 'TK-2604-002', arrival_date: '2026-04-03', supplier_id: 2 },
      { category_id: 2, name: 'Pine Car #1',     car_number: 'PN-2604-001', arrival_date: '2026-03-25', supplier_id: 3 },
      { category_id: 2, name: 'Pine Car #2',     car_number: 'PN-2604-002', arrival_date: '2026-04-08', supplier_id: 4 },
      { category_id: 3, name: 'Oak Car #1',      car_number: 'OK-2604-001', arrival_date: '2026-04-01', supplier_id: 5 },
      { category_id: 3, name: 'Oak Car #2',      car_number: 'OK-2604-002', arrival_date: '2026-04-12', supplier_id: 1 },
      { category_id: 4, name: 'Mahogany Car #1', car_number: 'MH-2604-001', arrival_date: '2026-04-15', supplier_id: 2 },
      { category_id: 4, name: 'Mahogany Car #2', car_number: 'MH-2604-002', arrival_date: '2026-04-22', supplier_id: 3 }
    ];
    subs.forEach((s, i) => appendRow_(SHEETS.SUB_CATEGORIES, {
      id: i + 1, category_id: s.category_id, name: s.name, car_number: s.car_number,
      arrival_date: s.arrival_date, supplier_id: s.supplier_id, total_cft: 0,
      notes: '', is_active: true, created_at: nowISO_(), updated_at: nowISO_()
    }));
  }

  // 8. Wood Stocks — ~40 pieces spread across the 8 cars
  if (getSheet_(SHEETS.WOOD_STOCKS).getLastRow() <= 1) {
    let id = 1;
    for (let sc = 1; sc <= 8; sc++) {
      const pieces = 5;
      for (let k = 0; k < pieces; k++) {
        const w = 0.15 + Math.random() * 0.45;   // 0.15–0.6 m wide
        const l = 1.2 + Math.random() * 2.5;     // 1.2–3.7 m long
        const t = 0.02 + Math.random() * 0.08;   // 2–10 cm thick
        const buy = 4 + Math.random() * 14;       // $/unit
        const sell = buy * (1.2 + Math.random() * 0.4); // 20–60% markup
        appendRow_(SHEETS.WOOD_STOCKS, {
          id: id,
          serial: 'WD-' + String(sc).padStart(2, '0') + '-' + String(k + 1).padStart(3, '0'),
          sub_cat_id: sc, purchase_id: '',
          width: round_(w, 3), length: round_(l, 3), thickness: round_(t, 3),
          cft: computeCft_(w, l, t),
          buy_rate: round_(buy, 2), sell_rate: round_(sell, 2),
          qty: 3 + Math.floor(Math.random() * 8),
          status: 'available', image_drive_id: '', notes: '',
          created_at: nowISO_(), updated_at: nowISO_()
        });
        id++;
      }
    }
  }

  // 9. Purchases — 12 purchases tied to cars
  if (getSheet_(SHEETS.PURCHASES).getLastRow() <= 1) {
    const subs = readAll_(SHEETS.SUB_CATEGORIES);
    for (let i = 0; i < 12; i++) {
      const sc = subs[i % subs.length];
      const total = round_(4000 + Math.random() * 9000, 2);
      const paid = round_(total * (0.4 + Math.random() * 0.6), 2);
      const d = 1 + (i * 2 % 28);
      const date = '2026-04-' + String(d).padStart(2, '0');
      appendRow_(SHEETS.PURCHASES, {
        id: i + 1, supplier_id: sc.supplier_id, sub_cat_id: sc.id,
        invoice_no: 'PUR-' + String(i + 1).padStart(5, '0'),
        purchase_date: date, total_amount: total, paid_amount: paid,
        balance: round_(total - paid, 2), notes: 'Demo purchase ' + (i + 1),
        created_by: 1, created_at: nowISO_(), updated_at: nowISO_()
      });
      appendRow_(SHEETS.PAYMENTS, {
        id: nextId_(SHEETS.PAYMENTS), type: 'supplier_payment', direction: 'out',
        party_id: sc.supplier_id, party_name: (findRow_(SHEETS.SUPPLIERS, 'id', sc.supplier_id) || {}).name || '',
        ref_type: 'purchase', ref_id: i + 1, amount: paid, method: 'bank',
        payment_date: date, notes: 'Demo', created_by: 1, created_at: nowISO_()
      });
    }
  }

  // 10. Sales — ≥1 per day across April 2026 (30 days)
  if (getSheet_(SHEETS.SALES).getLastRow() <= 1) {
    const stocks = readAll_(SHEETS.WOOD_STOCKS);
    const custs = readAll_(SHEETS.CUSTOMERS);
    let saleId = 1, itemId = 1, payId = nextId_(SHEETS.PAYMENTS);
    const methods = ['cash', 'card', 'bank', 'upi'];
    for (let day = 1; day <= 30; day++) {
      const dateStr = '2026-04-' + String(day).padStart(2, '0');
      const salesToday = 1 + Math.floor(Math.random() * 2); // 1–2 sales/day
      for (let n = 0; n < salesToday; n++) {
        const cust = custs[Math.floor(Math.random() * custs.length)];
        const lineCount = 1 + Math.floor(Math.random() * 3);
        let subtotal = 0;
        const lineRows = [];
        for (let li = 0; li < lineCount; li++) {
          const st = stocks[Math.floor(Math.random() * stocks.length)];
          const qty = 1 + Math.floor(Math.random() * 2);
          const rate = num_(st.sell_rate);
          const line = round_(qty * rate, 2);
          subtotal += line;
          lineRows.push({ st: st, qty: qty, rate: rate, line: line });
        }
        const discount = round_(subtotal * (Math.random() < 0.3 ? 0.05 : 0), 2);
        const total = round_(subtotal - discount, 2);
        const paid = Math.random() < 0.75 ? total : round_(total * 0.5, 2);
        const method = methods[Math.floor(Math.random() * methods.length)];
        appendRow_(SHEETS.SALES, {
          id: saleId, invoice_no: 'INV-' + String(saleId).padStart(5, '0'),
          customer_id: cust.id, sale_date: dateStr,
          subtotal: round_(subtotal, 2), discount: discount, tax: 0, total: total,
          paid: paid, balance: round_(total - paid, 2),
          payment_method: method, notes: '', status: paid >= total ? 'paid' : 'partial',
          created_by: 3, created_at: nowISO_(), updated_at: nowISO_()
        });
        lineRows.forEach(lr => {
          appendRow_(SHEETS.SALE_ITEMS, {
            id: itemId++, sale_id: saleId, wood_stock_id: lr.st.id,
            serial: lr.st.serial, sub_cat_id: lr.st.sub_cat_id,
            qty: lr.qty, cft: num_(lr.st.cft), rate: lr.rate, line_total: lr.line,
            buy_rate: num_(lr.st.buy_rate), profit: round_((lr.rate - num_(lr.st.buy_rate)) * lr.qty, 2)
          });
        });
        if (paid > 0) {
          appendRow_(SHEETS.PAYMENTS, {
            id: payId++, type: 'customer_payment', direction: 'in',
            party_id: cust.id, party_name: cust.name,
            ref_type: 'sale', ref_id: saleId, amount: paid, method: method,
            payment_date: dateStr, notes: '', created_by: 3, created_at: nowISO_()
          });
        }
        saleId++;
      }
    }
  }

  // 11. Expenses
  if (getSheet_(SHEETS.EXPENSES).getLastRow() <= 1) {
    const categories = ['rent','salaries','utilities','transport','marketing','maintenance','general'];
    for (let i = 0; i < 15; i++) {
      const d = 1 + Math.floor(Math.random() * 30);
      appendRow_(SHEETS.EXPENSES, {
        id: i + 1, category: categories[i % categories.length],
        amount: round_(100 + Math.random() * 900, 2),
        expense_date: '2026-04-' + String(d).padStart(2, '0'),
        description: 'Demo expense ' + (i + 1), paid_to: '', method: 'cash',
        created_by: 1, created_at: nowISO_()
      });
    }
  }

  // 12. Activity logs seed
  if (getSheet_(SHEETS.ACTIVITY_LOGS).getLastRow() <= 1) {
    logActivity_(1, 'Admin User', 'system_setup', { date: today_() });
    logActivity_(1, 'Admin User', 'demo_data_seeded', { records: 'all_april_2026' });
  }

  return 'Demo data ready. Users (pwd):\n' +
    '  admin@demo.com / admin123\n' +
    '  manager@demo.com / manager123\n' +
    '  cashier@demo.com / cashier123\n' +
    '  warehouse@demo.com / warehouse123';
}

/* ==========================================================================
 * 18. UTIL FOR FRONTEND: bundle of static reference data
 * ========================================================================== */
function bootstrapData(token) {
  try {
    verifyToken_(token);
    return ok_({
      categories: readAll_(SHEETS.CATEGORIES),
      sub_categories: readAll_(SHEETS.SUB_CATEGORIES),
      suppliers: readAll_(SHEETS.SUPPLIERS),
      customers: readAll_(SHEETS.CUSTOMERS),
      settings: (function () { const m = {}; readAll_(SHEETS.SETTINGS).forEach(r => m[r.key] = r.value); return m; })()
    });
  } catch (e) { return fail_(e.message); }
}
