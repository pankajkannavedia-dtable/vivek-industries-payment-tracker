/***** CONFIG — replace with your actual IDs *****/
const AUTH_SS_ID = '1i6HBTqGBdfNYPJUTQdYXxwOYnpq-9rNzzTR-bSHo2Kk';
const TALLY_SS_ID = '1VXdArjWW0vmalRnWLPvy-C9yqbYHUv0lylBGx2gG2c8';
const MASTER_SS_ID = '1vEPVMBlutB1CI88TaMied0x40xDYG2kNNlJ4_myNPNA';
const PAYTRACK_SYSTEM_ID = 'PAYTRACK'; 

/***** SCHEMA *****/
const SCHEMA = {
  BillsMaster: ['id','billNo','party','billDate','poNumber','billAmount','dueDays','dueDate','method','payAmount','payDate','status','balanceAmount','notes','createdAt','createdBy'],
  FollowupLogs: ['id','billId','plannedDate','actualDate','remarks','nextFollowupDate','enteredBy','timestamp'],
  Config: ['Customer / Party Name','Mobile No.','Credit Days','Due Rule','NEFT Only','GST Split','Running Balance','Last Week Due','Notes'],
  BlockedParties: ['party','blockedBy','blockedAt']
};

const ID_PREFIX = { BillsMaster:'B', FollowupLogs:'F' };

/***** SPREADSHEET HELPERS *****/
function _ss(){ return SpreadsheetApp.getActiveSpreadsheet(); }

function _sheet(name){
  const ss = _ss();
  let sh = ss.getSheetByName(name);
  if (!sh){
    sh = ss.insertSheet(name);
    sh.appendRow(SCHEMA[name]);
  }
  return sh;
}

function _parseDateParam(val) {
  if (!val) return '';
  if (val instanceof Date) return val;
  const parts = String(val).split('-');
  if (parts.length === 3) {
    return new Date(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10));
  }
  const d = new Date(val);
  return isNaN(d) ? val : d;
}

function _readAll(name){
  const sh = _sheet(name);
  const vals = sh.getDataRange().getValues();
  if (vals.length < 2) return [];
  const headers = vals[0];
  const out = [];
  for (let i=1;i<vals.length;i++){
    const row = vals[i];
    if (!row[headers.indexOf('id')] && SCHEMA[name].indexOf('id')>-1) continue;
    const obj = {};
    headers.forEach((h,idx)=> {
      let val = row[idx];
      if (val instanceof Date) {
        val = !isNaN(val.getTime()) ? Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd") : '';
      }
      obj[h] = val;
    });
    obj._row = i+1;
    out.push(obj);
  }
  return out;
}

function _nextId(name){
  const sh = _sheet(name);
  const lastRow = sh.getLastRow();
  const prefix = ID_PREFIX[name];
  const n = lastRow < 2 ? 1 : lastRow; // header occupies row1
  return prefix + String(n).padStart(4,'0');
}

function _now(){ return new Date(); }

/***** MASTER SHEET HELPERS *****/
function _masterSS(){ return SpreadsheetApp.openById(MASTER_SS_ID); }

function _masterSheet(name){
  const sh = _masterSS().getSheetByName(name);
  if (!sh) throw new Error(name + ' tab not found in Master sheet');
  return sh;
}

function _readMaster(name){
  const vals = _masterSheet(name).getDataRange().getValues();
  if (vals.length < 2) return [];
  const headers = vals[0].map(h => String(h || '').trim());
  const tz = Session.getScriptTimeZone();
  const out = [];
  for (let i = 1; i < vals.length; i++){
    const row = vals[i];
    const obj = {};
    headers.forEach((h, idx) => {
      if (!h) return;
      let v = row[idx];
      if (v instanceof Date) v = !isNaN(v.getTime()) ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : '';
      obj[h] = v;
    });
    obj._row = i + 1;
    out.push(obj);
  }
  return out;
}

// dueDays per party from BillMaster (latest bill with a numeric dueDays wins)
function _billDueDays(b){
  const keys = Object.keys(b);
  const hk = keys.find(k => k.replace(/[\s_]/g,'').toLowerCase() === 'duedays');
  const v = hk ? parseFloat(b[hk]) : NaN;
  if (!isNaN(v)) return v;
  const bd = new Date(b.billDate), dd = new Date(b.dueDate);
  if (b.billDate && b.dueDate && !isNaN(bd) && !isNaN(dd)) return Math.round((dd - bd) / 86400000);
  return '';
}

function _billDueDaysMap(){
  const map = {};
  try {
    _readMaster('BillMaster').forEach(b => {
      const k = String(b.party || '').trim().toLowerCase();
      const d = _billDueDays(b);
      if (k && d !== '') map[k] = d;
    });
  } catch (e) {}
  return map;
}

// Vendor Number (Tally Suppliers column E) per party
function _tallyMobileMap(){
  const sh = SpreadsheetApp.openById(TALLY_SS_ID).getSheetByName('Suppliers');
  const map = {};
  if (!sh || sh.getLastRow() < 2) return map;
  sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues().forEach(r => {
    const k = String(r[0] || '').trim().toLowerCase();
    const v = String(r[4] || '').trim();
    if (k && v && !Object.prototype.hasOwnProperty.call(map, k)) map[k] = v;
  });
  return map;
}

function _tallyCreditMap(){
  const sh = SpreadsheetApp.openById(TALLY_SS_ID).getSheetByName('Suppliers');
  const map = {};
  if (!sh || sh.getLastRow() < 2) return map;
  sh.getRange(2, 1, sh.getLastRow() - 1, 13).getValues().forEach(r => {
    const k = String(r[0] || '').trim().toLowerCase();
    if (!k || Object.prototype.hasOwnProperty.call(map, k)) return;
    const m = String(r[12] || '').match(/\d+/);
    map[k] = m ? Number(m[0]) : '';
  });
  return map;
}

/***** AUTH SHEET HELPERS (shared AUTH_SS_ID, same pattern as CLAP) *****/
function _authSS(){ return SpreadsheetApp.openById(AUTH_SS_ID); }
function _authSheet(name){ return _authSS().getSheetByName(name); }

function _authReadAll(name){
  const sh = _authSheet(name);
  const vals = sh.getDataRange().getValues();
  const headers = vals[0];
  const out = [];
  for (let i=1;i<vals.length;i++){
    const row = vals[i];
    const obj = {};
    headers.forEach((h,idx)=> obj[h]=row[idx]);
    out.push(obj);
  }
  return out;
}

// Build Doer list for PAYTRACK from AUTH_USERS ⨝ AUTH_USER_ACCESS ⨝ AUTH_ROLES
function _readDoersFromAuth(){
  const users = _authReadAll('AUTH_USERS');
  const access = _authReadAll('AUTH_USER_ACCESS').filter(a => a.SYSTEM_ID === PAYTRACK_SYSTEM_ID && a.STATUS === 'ACTIVE');
  const roles = _authReadAll('AUTH_ROLES');
  const roleMap = {};
  roles.forEach(r => roleMap[r.ROLE_ID] = r.ROLE_CODE);

  const byUserId = {};
  users.forEach(u => byUserId[u.USER_ID] = u);

  return access.map(a => {
    const u = byUserId[a.USER_ID];
    if (!u) return null;
    const roleCode = roleMap[a.ROLE_ID] || ''; // ADMIN / DOER
    return {
      id: u.USER_ID,
      name: u.FULL_NAME,
      dept: u.DEPARTMENT,
      designation: u.DESIGNATION,
      email: u.EMAIL,
      username: u.USER_ID,
      phone: u.MOBILE,
      role: roleCode,            // 'ADMIN' | 'DOER'
      active: u.STATUS === 'ACTIVE',
      photoUrl: u.AVATAR_URL || ''
    };
  }).filter(Boolean);
}

/***** AUTHENTICATION *****/
function _mkSession(user){
  return {
    sessionToken: Utilities.getUuid(),
    userId: user.id,
    role: user.role,
    user: user
  };
}

function authenticate(p){
  const users = _authReadAll('AUTH_USERS');
  const match = users.find(u =>
    (u.USER_ID === p.userId || u.EMAIL === p.userId) &&
    u.PASSWORD === p.password &&
    u.STATUS === 'ACTIVE'
  );
  if (!match) return { ok:false, error:'Invalid credentials' };

  const access = _authReadAll('AUTH_USER_ACCESS').find(a =>
    a.USER_ID === match.USER_ID && a.SYSTEM_ID === PAYTRACK_SYSTEM_ID && a.STATUS === 'ACTIVE'
  );
  if (!access) return { ok:false, error:'No Payment Tracker access for this user' };

  const roles = _authReadAll('AUTH_ROLES');
  const roleCode = (roles.find(r => r.ROLE_ID === access.ROLE_ID) || {}).ROLE_CODE || '';

  const user = {
    id: match.USER_ID,
    name: match.FULL_NAME,
    dept: match.DEPARTMENT,
    designation: match.DESIGNATION,
    email: match.EMAIL,
    phone: match.MOBILE,
    role: roleCode,
    photoUrl: match.AVATAR_URL || ''
  };
  return { ok:true, ...( _mkSession(user) ) };
}

// SSO from Hub (same mechanism as CLAP's consumeSSOToken)
function consumeSSOToken(p){
  const sh = _authSheet('AUTH_SSO_TOKENS');
  const vals = sh.getDataRange().getValues();
  const headers = vals[0];
  const tIdx = headers.indexOf('TOKEN');
  const eIdx = headers.indexOf('EMAIL');
  const sIdx = headers.indexOf('SYSTEM_ID');
  const expIdx = headers.indexOf('EXPIRES_AT');
  const usedIdx = headers.indexOf('USED');

  for (let i=1;i<vals.length;i++){
    const row = vals[i];
    if (row[tIdx] === p.token){
      if (row[usedIdx] === true) return { ok:false, error:'Token already used' };
      if (row[sIdx] !== PAYTRACK_SYSTEM_ID) return { ok:false, error:'Token not valid for Payment Tracker' };
      if (new Date(row[expIdx]) < new Date()) return { ok:false, error:'Token expired' };

      sh.getRange(i+1, usedIdx+1).setValue(true); // burn single-use
      return _authenticateByEmail(row[eIdx]);
    }
  }
  return { ok:false, error:'Invalid token' };
}

function _authenticateByEmail(email){
  const users = _authReadAll('AUTH_USERS').filter(u => u.EMAIL === email && u.STATUS === 'ACTIVE');
  if (users.length === 0) return { ok:false, error:'No active user for this email' };
  if (users.length > 1) return { ok:false, needLogin:true, email, error:'Multiple accounts share this email — log in with User ID' };

  const match = users[0];
  const access = _authReadAll('AUTH_USER_ACCESS').find(a =>
    a.USER_ID === match.USER_ID && a.SYSTEM_ID === PAYTRACK_SYSTEM_ID && a.STATUS === 'ACTIVE'
  );
  if (!access) return { ok:false, error:'No Payment Tracker access for this user' };

  const roles = _authReadAll('AUTH_ROLES');
  const roleCode = (roles.find(r => r.ROLE_ID === access.ROLE_ID) || {}).ROLE_CODE || '';

  const user = {
    id: match.USER_ID, name: match.FULL_NAME, dept: match.DEPARTMENT,
    designation: match.DESIGNATION, email: match.EMAIL, phone: match.MOBILE,
    role: roleCode, photoUrl: match.AVATAR_URL || ''
  };
  return { ok:true, ...( _mkSession(user) ) };
}

/***** WEB APP ENTRY *****/
function doGet(e){
  const t = HtmlService.createTemplateFromFile('Index');
  t.ssoBootstrap = 'null';
  if (e && e.parameter && e.parameter.sso){
    const result = consumeSSOToken({ token: e.parameter.sso });
    t.ssoBootstrap = JSON.stringify(result);
  }
  return t.evaluate()
    .setTitle('Payment Tracker')
    .addMetaTag('viewport','width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(f){
  return HtmlService.createHtmlOutputFromFile(f).getContent();
}

/***** API DISPATCH *****/
function api(op, payload){
  try{
    const fn = OPS[op];
    if (!fn) return { ok:false, error:'Unknown op: '+op };
    const data = fn(payload || {});
    return { ok:true, data };
  }catch(err){
    return { ok:false, error: err.message };
  }
}

function apiBatch(calls){
  return calls.map(c => api(c.op, c.payload));
}

const OPS = {
  getDoers(){
    return _readDoersFromAuth();
  },

  getBills(p){
    const poMap = {};
    try {
      _readMaster('Src_Purchases').forEach(r => {
        const po = String(r['PO Number (#27)'] || '').trim();
        if (!po) return;
        const k = String(r['Vendor Name (#12)'] || '').trim().toLowerCase() + '|' + String(r['Supplier Invoice No.'] || '').trim();
        if (!poMap[k]) poMap[k] = [];
        if (poMap[k].indexOf(po) === -1) poMap[k].push(po);
      });
    } catch (e) {}

    let bills = _readMaster('BillMaster')
      .filter(b => String(b['Voucher Type'] || '').trim() === 'Purchase' && b.party && String(b.billNo || '').trim() !== '')
      .map(b => {
        const party = String(b.party).trim();
        const billNo = String(b.billNo).trim();
        const status = String(b.status || '').trim();
        return Object.assign(b, {
          id: 'R' + b._row,
          ref: b.id,
          party: party,
          billNo: billNo,
          method: b.Method || '',
          dueDays: _billDueDays(b),
          poNumber: (poMap[party.toLowerCase() + '|' + billNo] || []).join(', '),
          status: status === 'Not Due' ? 'Due' : status
        });
      });
    if (p && p.status) bills = bills.filter(b => b.status === p.status);
    if (p && p.party) bills = bills.filter(b => b.party === p.party);
    return bills;
  },

  getFollowupLogs(p){
    let logs = _readAll('FollowupLogs');
    if (p && p.billId) logs = logs.filter(l => l.billId === p.billId);
    return logs;
  },

  addFollowupLog(p){
    const sh = _sheet('FollowupLogs');
    const id = _nextId('FollowupLogs');
    const row = SCHEMA.FollowupLogs.map(k=>{
      if (k==='id') return id;
      if (k==='timestamp') return _now();
      if (k==='plannedDate' || k==='actualDate' || k==='nextFollowupDate') return _parseDateParam(p[k]);
      return p[k] || '';
    });
    sh.appendRow(row);
    return { id };
  },

  getConfig(){
    const tally = _tallyCreditMap();
    const due = _billDueDaysMap();
    const mob = _tallyMobileMap();
    return _readMaster('Config_Purchase').filter(c => String(c['Customer / Party Name'] || '').trim()).map(c => {
      const k = String(c['Customer / Party Name']).trim().toLowerCase();
      c['Credit Days'] = Object.prototype.hasOwnProperty.call(due, k) ? due[k] : (Object.prototype.hasOwnProperty.call(tally, k) ? tally[k] : '');
      c['Mobile No.'] = mob[k] || String(c['Mobile No.'] || '').trim();
      return c;
    });
  },

  getTallySuppliers(){
    const sh = SpreadsheetApp.openById(TALLY_SS_ID).getSheetByName('Suppliers');
    if (!sh) throw new Error('Suppliers tab not found in Tally sheet');
    const last = sh.getLastRow();
    if (last < 2) return [];
    const vals = sh.getRange(2, 1, last - 1, 13).getValues();
    const due = _billDueDaysMap();
    const seen = {};
    const out = [];
    vals.forEach(r => {
      const name = String(r[0] || '').trim();
      if (!name) return;
      const k = name.toLowerCase();
      if (seen[k]) return;
      seen[k] = true;
      const m = String(r[12] || '').match(/\d+/);
      out.push({
        name,
        creditDays: Object.prototype.hasOwnProperty.call(due, k) ? due[k] : (m ? Number(m[0]) : ''),
        mobile: String(r[4] || '').trim()
      });
    });
    return out;
  },

  saveParty(p){
    const name = String(p.name || '').trim();
    if (!name) throw new Error('Party name is required');
    if (['NEFT','Cheque'].indexOf(p.mode) === -1) throw new Error('Select Payment Mode');
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const sh = _masterSheet('Config_Purchase');
      const vals = sh.getDataRange().getValues();
      const headers = vals[0];
      const nameIdx = headers.indexOf('Customer / Party Name');
      const key = name.toLowerCase();
      for (let i = 1; i < vals.length; i++){
        if (String(vals[i][nameIdx] || '').trim().toLowerCase() === key) throw new Error('Party already exists in Party Master');
      }
      const map = {
        'Customer / Party Name': name,
        'Mobile No.': String(p.mobile || '').trim(),
        'Credit Days': '',
        'NEFT Only': p.mode,
        'GST Split': p.gstSplit === 'Yes' ? 'Yes' : 'No',
        'Running Balance': 'No',
        'Last Week Due': 'No',
        'Notes': String(p.notes || '').trim()
      };
      sh.appendRow(headers.map(h => Object.prototype.hasOwnProperty.call(map, h) ? map[h] : ''));
      return { name };
    } finally {
      lock.releaseLock();
    }
  },

  updateParty(p){
    const name = String(p.name || '').trim();
    if (!name) throw new Error('Party name is required');
    if (['NEFT','Cheque'].indexOf(p.mode) === -1) throw new Error('Select Payment Mode');
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const sh = _masterSheet('Config_Purchase');
      const vals = sh.getDataRange().getValues();
      const headers = vals[0];
      const nameIdx = headers.indexOf('Customer / Party Name');
      const modeIdx = headers.indexOf('NEFT Only');
      const gstIdx = headers.indexOf('GST Split');
      const key = name.toLowerCase();
      for (let i = 1; i < vals.length; i++){
        if (String(vals[i][nameIdx] || '').trim().toLowerCase() === key){
          sh.getRange(i + 1, modeIdx + 1).setValue(p.mode);
          sh.getRange(i + 1, gstIdx + 1).setValue(p.gstSplit === 'Yes' ? 'Yes' : 'No');
          return { name };
        }
      }
      throw new Error('Party not found in Party Master');
    } finally {
      lock.releaseLock();
    }
  },

  getBlockedParties(){
    return _readAll('BlockedParties').map(r => String(r.party || '').trim()).filter(Boolean);
  },

  saveBlockedParties(p){
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const sh = _sheet('BlockedParties');
      const last = sh.getLastRow();
      const old = last > 1 ? sh.getRange(2, 1, last - 1, 3).getValues() : [];
      const existing = {};
      old.forEach(r => { if (r[0]) existing[String(r[0]).trim()] = r; });
      const list = [...new Set((p.parties || []).map(s => String(s).trim()).filter(Boolean))];
      const rows = list.map(name => existing[name] ? [name, existing[name][1], existing[name][2]] : [name, p.user || '', _now()]);
      if (last > 1) sh.getRange(2, 1, last - 1, 3).clearContent();
      if (rows.length) sh.getRange(2, 1, rows.length, 3).setValues(rows);
      return { count: rows.length };
    } finally {
      lock.releaseLock();
    }
  },

  authenticate(p){ return authenticate(p); },
  consumeSSOToken(p){ return consumeSSOToken(p); }
};

/***** DIAGNOSTIC — run this manually from the editor, check Execution log *****/
function _debugGetBills(){
  Logger.log('Active spreadsheet: ' + (_ss() ? _ss().getName() : 'NULL — script is not container-bound'));
  Logger.log('Sheets found: ' + _ss().getSheets().map(s=>s.getName()).join(', '));
  Logger.log('getBills result: ' + JSON.stringify(api('getBills', {})).slice(0, 500));
  const sh = _masterSheet('BillMaster');
  Logger.log('Master BillMaster lastRow: ' + sh.getLastRow() + ' | lastCol: ' + sh.getLastColumn());
  Logger.log('Row 1 (headers): ' + JSON.stringify(sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0]));
  Logger.log('Purchase bills returned: ' + OPS.getBills({}).length);
  Logger.log('Config_Purchase parties: ' + OPS.getConfig().length);
}

