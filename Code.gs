/*************** إعدادات عامة ***************/
const SHEET_NAME  = 'Donors';
const USERS_SHEET = 'Users';
const HEADERS = [
  'Timestamp','Date','Campaign','Location','FullName','NationalID','Age','Gender',
  'BloodGroup','Eligibility','DeferralReason','Hemoglobin','BP_Systolic','BP_Diastolic',
  'UnitsCollected','Phone','Notes','StaffName'
];

// مِلْح للتشفير (عدّله لقيمة قوية وثابتة قبل الاستخدام)
const PWD_SALT = 'CHANGE_THIS_TO_A_STRONG_SECRET_SALT';

/*************** مسار المحطات والحالات ***************/
const STAGES = { reg:'reg', vitals:'vitals', doctor:'doctor', donation:'donation', done:'done' };
const STATUS = { in_progress:'in_progress', accepted:'accepted', deferred:'deferred' };

/*** أعمدة إضافية لميزات المسار ***/
const EXTRA_HEADERS = [
  'Ticket','Stage','Status','RegAt','VitalsAt','DoctorAt','DonationAt','DecisionBy','DecisionNotes'
];

/*************** أدوات عامة ***************/
function _ss_(){ return SpreadsheetApp.getActiveSpreadsheet(); }
function include(filename){ return HtmlService.createHtmlOutputFromFile(filename).getContent(); }
function sha256_(s){
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s)
    .map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}
function uuid_(){ return Utilities.getUuid(); }

/*************** تهيئة الأوراق + ترحيل الأعمدة ***************/
function getSheet_(name, headers) {
  const ss = _ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (headers && headers.length){
    const first = sh.getRange(1,1,1,headers.length).getValues()[0];
    if (first.filter(Boolean).length === 0) sh.getRange(1,1,1,headers.length).setValues([headers]);
  }
  return sh;
}
function migrateSchema_(){
  const sh = getSheet_(SHEET_NAME, HEADERS);
  const header = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];
  const toAdd = EXTRA_HEADERS.filter(h => header.indexOf(h) === -1);
  if (toAdd.length){
    sh.getRange(1, header.length+1, 1, toAdd.length).setValues([toAdd]);
  }
}
function initSheets_(){
  getSheet_(SHEET_NAME, HEADERS);
  getSheet_(USERS_SHEET, ['UserID','FullName','Role','PasswordHash','IsActive','Notes']);
  migrateSchema_();
}

/*************** نشر الويب-أب ***************/
function doGet(e) {
  initSheets_();
  return HtmlService.createTemplateFromFile('index').evaluate()
    .setTitle('Blood Donation App')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getPageContent(pageName) {
  // Security: only allow loading from a predefined list of pages
  const allowedPages = [
    'dashboard', 'donors', 'vitals', 'doctor',
    'donation', 'export', 'account', 'admin'
  ];
  if (allowedPages.indexOf(pageName) === -1) {
    throw new Error('Invalid page requested.');
  }
  return include(pageName + '.html');
}

/*************** جلسات وتسجيل الدخول ***************/
function sessionPut_(token, payload){
  CacheService.getScriptCache().put(token, JSON.stringify(payload), 8*60*60);
}
function sessionGet_(token){
  if (!token) return null;
  const raw = CacheService.getScriptCache().get(token);
  return raw ? JSON.parse(raw) : null;
}
function sessionRequire_(token, allowedRoles){
  const s = sessionGet_(token);
  if (!s || (allowedRoles && !allowedRoles.includes(s.role) && s.role!=='admin')) throw new Error('غير مصرح');
  return s;
}

// إنشاء/تحديث كلمة السر (Admin فقط)
function setUserPassword(userId, newPassword, token){
  sessionRequire_(token, ['admin']);
  if (!userId || !newPassword) throw new Error('userId/password مطلوبان');
  const sh = getSheet_(USERS_SHEET);
  const vals = sh.getDataRange().getValues();
  const i = vals.findIndex((r,idx)=> idx>0 && String(r[0])===String(userId));
  const hash = sha256_(newPassword + PWD_SALT);
  if (i>0){
    sh.getRange(i+1,4).setValue(hash);      // PasswordHash
    sh.getRange(i+1,5).setValue(true);      // IsActive
  } else {
    // لو غير موجود: أنشئه كـ admin لعملية bootstrap (يمكن تغيير الدور لاحقًا من الواجهة)
    sh.appendRow([userId, '', 'admin', hash, true, 'Bootstrap']);
  }
  return {ok:true};
}

// تغيير كلمة سر المستخدم الحالي
function changeOwnPassword(oldPwd, newPwd, token){
  const sess = sessionRequire_(token, ['viewer','reg','vitals','doctor','donation','dataentry','admin']);
  if (!newPwd) throw new Error('أدخل كلمة سر جديدة');

  const sh = getSheet_(USERS_SHEET, ['UserID','FullName','Role','PasswordHash','IsActive','Notes']);
  const v = sh.getDataRange().getValues(); if(v.length<2) throw new Error('قائمة المستخدمين فارغة');

  const idx = v.findIndex((r,i)=> i>0 && String(r[0])===String(sess.userId));
  if (idx <= 0) throw new Error('المستخدم غير موجود');

  const row = v[idx];
  const active = (row[4]===true || String(row[4]).toLowerCase()==='true');
  if (!active) throw new Error('الحساب غير نشط');

  const currentHash = String(row[3]||'');
  if (currentHash) {
    const oldHash = sha256_(oldPwd + PWD_SALT);
    if (currentHash !== oldHash) throw new Error('كلمة السر القديمة غير صحيحة');
  }

  const newHash = sha256_(newPwd + PWD_SALT);
  sh.getRange(idx+1, 4).setValue(newHash);
  return {ok:true};
}

// تسجيل الدخول
function authLogin(userId, password){
  initSheets_();
  const sh = getSheet_(USERS_SHEET);
  const v = sh.getDataRange().getValues();
  if (v.length<2) throw new Error('قائمة المستخدمين فارغة');
  const rows = v.slice(1);
  const hash = sha256_(password + PWD_SALT);
  const row = rows.find(r =>
    String(r[0])===String(userId) &&
    String(r[3])===hash &&
    (r[4]===true || String(r[4]).toLowerCase()==='true')
  );
  if (!row) throw new Error('بيانات الدخول غير صحيحة أو الحساب غير نشط');
  const role = String(row[2]||'viewer').toLowerCase();
  const token = uuid_();
  sessionPut_(token, { userId, role, fullName: row[1]||'' });
  return { ok:true, token, role, userId, fullName: row[1]||'' };
}

// معلومات مختصرة للاسم والدور (من أجل ترحيب شاشة الدخول)
function getUserDisplayName(userId){
  const id = String(userId||'').trim();
  if (!id) return {ok:false};
  const sh = getSheet_(USERS_SHEET, ['UserID','FullName','Role','PasswordHash','IsActive','Notes']);
  const v = sh.getDataRange().getValues();
  if (v.length<2) return {ok:false};
  const rows = v.slice(1);
  const row = rows.find(r => String(r[0])===id);
  if (!row) return {ok:false};
  return {
    ok:true,
    fullName: row[1] || ('المستخدم '+id),
    role: (row[2]||'').toLowerCase(),
    isActive: (row[4]===true || String(row[4]).toLowerCase()==='true')
  };
}

// جلب الجلسة الحالية
function getSession(token){
  const s = sessionGet_(token);
  return s ? { ok:true, token, role:s.role, userId:s.userId, fullName:s.fullName } : { ok:false };
}

/*************** إدارة المستخدمين (Admin) ***************/
function usersList(token){
  sessionRequire_(token, ['admin']);
  const sh = getSheet_(USERS_SHEET);
  const v = sh.getDataRange().getValues();
  const rows = v.slice(1);
  return rows.map(r => ({
    UserID:r[0], FullName:r[1], Role:r[2],
    PasswordHash: !!r[3], IsActive:(r[4]===true||String(r[4]).toLowerCase()==='true'),
    Notes:r[5]
  }));
}
function userUpsert(user, token){
  sessionRequire_(token, ['admin']);
  const sh = getSheet_(USERS_SHEET);
  const v = sh.getDataRange().getValues();
  const idx = v.findIndex((r,i)=> i>0 && String(r[0])===String(user.UserID));
  const row = [
    user.UserID || '', user.FullName||'', (user.Role||'viewer').toLowerCase(),
    (user.PasswordHash?user.PasswordHash:''), (user.IsActive===false?false:true),
    user.Notes||''
  ];
  if (idx>0){ sh.getRange(idx+1,1,1,row.length).setValues([row]); }
  else { sh.appendRow(row); }
  return {ok:true};
}
function userSetActive(userId, isActive, token){
  sessionRequire_(token, ['admin']);
  const sh = getSheet_(USERS_SHEET);
  const v = sh.getDataRange().getValues();
  const idx = v.findIndex((r,i)=> i>0 && String(r[0])===String(userId));
  if (idx>0){ sh.getRange(idx+1,5).setValue(!!isActive); return {ok:true}; }
  throw new Error('المستخدم غير موجود');
}

/*************** القوائم المنسدلة ***************/
function getLookups(){
  return {
    genders:['ذكر','أنثى'],
    bloodGroups:['O+','A+','B+','AB+','O-','A-','B-','AB-'],
    deferralReasons:['Low Hemoglobin','High Blood Pressure','Low Blood Pressure','Recent Illness','Medication','Tattoo/Piercing','Other'],
    eligibilities:['Accepted','Deferred']
  };
}

/*************** عمليات التسجيل والقراءة العامة ***************/
/*** نسخة مُحكمة: تضمن Stage=Vitals فور الحفظ (أو Doctor إذا أُدخلت الفيتالز) ***/
function addDonor(d, token) {
  sessionRequire_(token, ['admin','dataentry','reg']);

  // حماية إضافية لضمان الأعمدة دائمًا موجودة
  initSheets_();
  migrateSchema_();

  const sh = getSheet_(SHEET_NAME, HEADERS);
  const tz = Session.getScriptTimeZone();
  const now = new Date();

  // --- New Sequential Ticket Logic ---
  if (!d.Ticket) {
    const todayPrefix = 'BD-' + Utilities.formatDate(now, tz, 'yyMMdd') + '-';
    const headerRow = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const ticketColumnIndex = headerRow.indexOf('Ticket') + 1;

    let lastSequence = 0;
    if (ticketColumnIndex > 0 && sh.getLastRow() > 1) {
      const ticketValues = sh.getRange(2, ticketColumnIndex, sh.getLastRow() - 1, 1).getValues();
      ticketValues.forEach(ticketCell => {
        const ticket = ticketCell[0];
        if (ticket && typeof ticket === 'string' && ticket.startsWith(todayPrefix)) {
          const sequenceStr = ticket.substring(todayPrefix.length);
          const sequenceNum = parseInt(sequenceStr, 10);
          if (!isNaN(sequenceNum) && sequenceNum > lastSequence) {
            lastSequence = sequenceNum;
          }
        }
      });
    }
    const newSequence = lastSequence + 1;
    const newSequencePadded = ('000' + newSequence).slice(-3); // Pads to 3 digits, e.g., 001, 012, 123
    d.Ticket = todayPrefix + newSequencePadded;
  }
  // --- End of New Logic ---

  d.Date        = d.Date || Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  d.Timestamp   = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm:ss');
  d.UnitsCollected = Number(d.UnitsCollected || 1);

  const sheetHeader = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];
  const H = (name)=> sheetHeader.indexOf(name);

  // بناء الصف مرنًا حسب عناوين الورقة الفعلية
  const row = new Array(sheetHeader.length).fill('');
  const payload = {
    Timestamp:d.Timestamp, Date:d.Date, Campaign:d.Campaign, Location:d.Location,
    FullName:d.FullName, NationalID:d.NationalID, Age:d.Age, Gender:d.Gender,
    BloodGroup:d.BloodGroup, Eligibility:d.Eligibility, DeferralReason:d.DeferralReason,
    Hemoglobin:d.Hemoglobin, BP_Systolic:d.BP_Systolic, BP_Diastolic:d.BP_Diastolic,
    UnitsCollected:d.UnitsCollected, Phone:d.Phone, Notes:d.Notes, StaffName:d.StaffName
  };
  Object.keys(payload).forEach(k=>{ const i=sheetHeader.indexOf(k); if(i>-1) row[i]=payload[k]??''; });

  // الحقول الإضافية للمسار
  if (H('Ticket')>-1) row[H('Ticket')] = d.Ticket;
  if (H('Status')>-1) row[H('Status')] = STATUS.in_progress;
  if (H('RegAt') >-1) row[H('RegAt')]  = d.Timestamp;

  // تحديد المرحلة: افتراضي Vitals — وإن كانت الفيتالز مدخلة، نعتبرها مكتملة ونرسل للطبيب
  let targetStage = STAGES.vitals;
  const hasVitals = !!(d.Hemoglobin || d.BP_Systolic || d.BP_Diastolic);
  if (hasVitals){
    targetStage = STAGES.doctor;
    if (H('VitalsAt')>-1) row[H('VitalsAt')] = d.Timestamp;
  }
  if (H('Stage')>-1) row[H('Stage')] = targetStage;

  sh.appendRow(row);
  return { ok:true, ticket:d.Ticket, stage:targetStage };
}

function listDonors(opts, token) {
  sessionRequire_(token, ['viewer','reg','vitals','doctor','donation','dataentry','admin']);
  opts = opts || {};
  const page = Number(opts.page || 1), pageSize = Number(opts.pageSize || 50);
  const q = (opts.q || '').toString().trim().toLowerCase();

  const sh = getSheet_(SHEET_NAME, HEADERS);
  const values = sh.getDataRange().getValues();
  const header = values[0];
  const rows = values.slice(1).map(r => {
    const obj = {}; header.forEach((h,i)=>obj[h]=r[i]); return obj;
  });

  const filtered = q ? rows.filter(r =>
    Object.values(r).some(v => (v+'').toLowerCase().includes(q))
  ) : rows;

  // 🔑 ترتيب حسب التاريخ والوقت
  filtered.sort((a,b)=>{
    const da = a.RegAt || a.Timestamp || '';
    const db = b.RegAt || b.Timestamp || '';
    return new Date(da) - new Date(db);
  });

  const total = filtered.length;
  const start = (page-1)*pageSize;
  const data = filtered.slice(start, start+pageSize);

  return { data, total, page, pageSize, kpis: computeKpis_(rows) };
}


function computeKpis_(rows){
  const accepted = rows.filter(r => r.Eligibility === 'Accepted').length;
  const deferred = rows.filter(r => r.Eligibility === 'Deferred').length;
  const units = rows.filter(r => r.Eligibility === 'Accepted')
                    .reduce((s,r)=>s + Number(r.UnitsCollected||0), 0);
  const rate = rows.length ? accepted / rows.length : 0;
  const by = (arr, key) => arr.reduce((m,r)=> (m[r[key]]=(m[r[key]]||0)+1, m), {});

  // New Age Distribution Logic
  const ageDist = {
    '18-25': 0, '26-35': 0, '36-45': 0,
    '46-55': 0, '56+': 0, 'Unknown': 0
  };
  rows.forEach(r => {
    const age = Number(r.Age);
    if (!age || isNaN(age)) {
      ageDist['Unknown']++;
    } else if (age >= 18 && age <= 25) {
      ageDist['18-25']++;
    } else if (age >= 26 && age <= 35) {
      ageDist['26-35']++;
    } else if (age >= 36 && age <= 45) {
      ageDist['36-45']++;
    } else if (age >= 46 && age <= 55) {
      ageDist['46-55']++;
    } else if (age >= 56) {
      ageDist['56+']++;
    } else {
      ageDist['Unknown']++; // For ages below 18
    }
  });

  return { total: rows.length, accepted, deferred, units, rate,
           genderDist: by(rows,'Gender'), bgDist: by(rows,'BloodGroup'),
           ageDist: ageDist
         };
}

function getDailyAcceptedSeries(token){
  sessionRequire_(token, ['viewer','reg','vitals','doctor','donation','dataentry','admin']);
  const sh = getSheet_(SHEET_NAME, HEADERS);
  const v = sh.getDataRange().getValues(); if(v.length<2) return [];
  const header = v[0]; const rows = v.slice(1);
  const iDate = header.indexOf('Date'), iElig = header.indexOf('Eligibility');
  const map = {};
  rows.forEach(r=>{
    const d = r[iDate], ok = r[iElig]==='Accepted';
    if (!d) return;
    map[d] = (map[d]||0) + (ok?1:0);
  });
  return Object.keys(map).sort().map(k=>({date:k, accepted:map[k]}));
}

/*************** طوابير المحطات + الانتقال ***************/
function _findByTicket_(ticket){
  const sh = getSheet_(SHEET_NAME, HEADERS);
  const v = sh.getDataRange().getValues(); if(v.length<2) throw new Error('لا توجد بيانات');
  const header = v[0]; const rows = v.slice(1);
  const iTicket = header.indexOf('Ticket');
  if (iTicket<0) throw new Error('لم يتم ترحيل الأعمدة الإضافية (Ticket)');
  const i = rows.findIndex(r => String(r[iTicket])===String(ticket));
  if (i<0) throw new Error('التذكرة غير موجودة');
  return { sh, header, row:rows[i], rowIndex:i+2 };
}

/*** نسخة مُحكمة: تُظهر الصفوف الجديدة حتى لو Stage كان فارغًا بالخطأ ***/
function listQueue(stage, token){
  sessionRequire_(token, ['admin','vitals','doctor','donation']);
  const sh = getSheet_(SHEET_NAME, HEADERS);
  const v  = sh.getDataRange().getValues(); if(v.length<2) return [];
  const header = v[0], rows = v.slice(1);
  const H = (n)=> header.indexOf(n);
  const iStage = H('Stage'), iStatus = H('Status'), iRegAt=H('RegAt'), iTimestamp=H('Timestamp');

  let queue = rows.filter(r => String(r[iStage])===String(stage) && String(r[iStatus])!==STATUS.deferred);

  // دعم إضافي: لو Stage فارغ، اعتبرها في مرحلة الفيتالز
  if (stage===STAGES.vitals){
    const extras = rows.filter(r => (!r[iStage] || String(r[iStage]).trim()==='') && String(r[iStatus])===STATUS.in_progress);
    queue = queue.concat(extras);
  }

  // 🔑 الترتيب حسب الوقت
  queue.sort((a,b)=>{
    const da = a[iRegAt] || a[iTimestamp] || '';
    const db = b[iRegAt] || b[iTimestamp] || '';
    return new Date(da) - new Date(db);
  });

  return queue.map(r => ({
    Ticket: r[H('Ticket')], Date: r[H('Date')], FullName:r[H('FullName')],
    Gender:r[H('Gender')], Age:r[H('Age')], BloodGroup:r[H('BloodGroup')],
    Hemoglobin:r[H('Hemoglobin')], BP_Systolic:r[H('BP_Systolic')], BP_Diastolic:r[H('BP_Diastolic')],
    Eligibility:r[H('Eligibility')], DeferralReason:r[H('DeferralReason')], UnitsCollected:r[H('UnitsCollected')],
    Stage:r[H('Stage')], Status:r[H('Status')]
  }));
}


function stationVitalsUpdate(payload, token){
  sessionRequire_(token, ['admin','vitals']);
  const {ticket, Hemoglobin, BP_Systolic, BP_Diastolic} = payload||{};
  const {sh, header, rowIndex} = _findByTicket_(ticket);
  const H = (n)=> header.indexOf(n);
  if (H('Hemoglobin')>-1)   sh.getRange(rowIndex, H('Hemoglobin')+1).setValue(Hemoglobin||'');
  if (H('BP_Systolic')>-1)  sh.getRange(rowIndex, H('BP_Systolic')+1).setValue(BP_Systolic||'');
  if (H('BP_Diastolic')>-1) sh.getRange(rowIndex, H('BP_Diastolic')+1).setValue(BP_Diastolic||'');
  const tz = Session.getScriptTimeZone(), now = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
  if (H('VitalsAt')>-1)     sh.getRange(rowIndex, H('VitalsAt')+1).setValue(now);
  if (H('Stage')>-1)        sh.getRange(rowIndex, H('Stage')+1).setValue(STAGES.doctor);
  return {ok:true};
}

function stationDoctorDecision(payload, token){
  const s = sessionRequire_(token, ['admin','doctor']);
  const {ticket, eligibility, deferralReason, notes} = payload||{};
  const {sh, header, rowIndex} = _findByTicket_(ticket);
  const H = (n)=> header.indexOf(n);
  if (H('Eligibility')>-1)     sh.getRange(rowIndex, H('Eligibility')+1).setValue(eligibility||'');
  if (H('DeferralReason')>-1)  sh.getRange(rowIndex, H('DeferralReason')+1).setValue(deferralReason||'');
  if (H('DecisionNotes')>-1)   sh.getRange(rowIndex, H('DecisionNotes')+1).setValue(notes||'');
  const tz = Session.getScriptTimeZone(), now = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
  if (H('DoctorAt')>-1)        sh.getRange(rowIndex, H('DoctorAt')+1).setValue(now);

  if (String(eligibility)==='Accepted'){
    if (H('Status')>-1) sh.getRange(rowIndex, H('Status')+1).setValue(STATUS.accepted);
    if (H('Stage')>-1)  sh.getRange(rowIndex, H('Stage')+1).setValue(STAGES.donation);
  } else {
    if (H('Status')>-1) sh.getRange(rowIndex, H('Status')+1).setValue(STATUS.deferred);
    if (H('Stage')>-1)  sh.getRange(rowIndex, H('Stage')+1).setValue(STAGES.done);
  }
  if (H('DecisionBy')>-1) sh.getRange(rowIndex, H('DecisionBy')+1).setValue(s.userId||'');
  return {ok:true};
}

function stationDonationComplete(payload, token){
  sessionRequire_(token, ['admin','donation']);
  const {ticket, units, staff} = payload||{};
  const {sh, header, rowIndex} = _findByTicket_(ticket);
  const H = (n)=> header.indexOf(n);
  if (H('UnitsCollected')>-1) sh.getRange(rowIndex, H('UnitsCollected')+1).setValue(Number(units||1));
  if (H('StaffName')>-1)      sh.getRange(rowIndex, H('StaffName')+1).setValue(staff||'');
  const tz = Session.getScriptTimeZone(), now = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
  if (H('DonationAt')>-1)     sh.getRange(rowIndex, H('DonationAt')+1).setValue(now);
  if (H('Stage')>-1)          sh.getRange(rowIndex, H('Stage')+1).setValue(STAGES.done);
  return {ok:true};
}

function stationSendBack(payload, token) {
  const { ticket, from, to } = payload;
  const s = sessionRequire_(token, ['admin', 'doctor']); // For now, only 'doctor' role can use this

  // Security: Define allowed transitions
  const allowedTransitions = {
    'doctor': ['vitals']
  };
  if (!allowedTransitions[from] || !allowedTransitions[from].includes(to)) {
    throw new Error(`Sending back from ${from} to ${to} is not allowed.`);
  }
  if (s.role !== from && s.role !== 'admin') {
     throw new Error('You do not have permission to perform this action from this station.');
  }

  const { sh, header, rowIndex } = _findByTicket_(ticket);
  const H = (n) => header.indexOf(n);

  // Update stage and status
  sh.getRange(rowIndex, H('Stage') + 1).setValue(to);
  sh.getRange(rowIndex, H('Status') + 1).setValue(STATUS.in_progress);

  // Clear fields related to the 'from' stage
  if (from === 'doctor') {
    const fieldsToClear = ['Eligibility', 'DeferralReason', 'DecisionNotes', 'DoctorAt', 'DecisionBy'];
    fieldsToClear.forEach(fieldName => {
      const colIndex = H(fieldName);
      if (colIndex > -1) {
        sh.getRange(rowIndex, colIndex + 1).clearContent();
      }
    });
  }

  return { ok: true };
}

/*************** طباعة إشعار القرار (PDF) ***************/
function printDecisionSlip(ticket, token, format){
  sessionRequire_(token, ['admin','doctor','donation']);
  const {sh, header, row, rowIndex} = _findByTicket_(ticket);
  const H = (n)=> header.indexOf(n);
  const data = (name)=> row[H(name)];

  const fullName = data('FullName')||'';
  const date     = data('Date')||'';
  const bg       = data('BloodGroup')||'';
  const hb       = data('Hemoglobin')||'';
  const sys      = data('BP_Systolic')||'';
  const dia      = data('BP_Diastolic')||'';
  const elig     = data('Eligibility')||'';
  const reason   = data('DeferralReason')||'';
  const staff    = data('StaffName')||'';
  const decisionBy = data('DecisionBy')||'';
  const status   = data('Status')||'';

  const ss = _ss_();
  const tmp = ss.insertSheet('SLIP_'+String(ticket).replace(/[^A-Za-z0-9]/g,'_'));
  const lines = [
    ['إشعار قرار التبرع'],
    ['رقم التذكرة', String(ticket)],
    ['الاسم', fullName],
    ['التاريخ', date],
    ['الفصيلة', bg],
    ['Hb', hb],
    ['الضغط', `${sys}/${dia}`],
    ['القرار', (elig==='Accepted'?'مقبول للتبرع':'غير مؤهل للتبرع')],
    ['السبب', (elig==='Accepted'?'—':(reason||'—'))],
    ['الموظف/الطبيب', decisionBy || staff || ''],
  ];
  tmp.getRange(1,1,lines.length,2).setValues(lines);

  // تنسيق بسيط
  tmp.getRange('A1:B1').merge();
  tmp.getRange('A1').setFontSize(16).setFontWeight('bold').setHorizontalAlignment('center');
  tmp.getRange(2,1,lines.length-1,1).setFontWeight('bold');
  tmp.setColumnWidths(1,2,220);
  tmp.getRange(1,1,lines.length,2).setVerticalAlignment('middle');

  // تصدير
  const fmt = (format||'pdf').toLowerCase();
  const url = `https://docs.google.com/spreadsheets/d/${ss.getId()}/export?` +
    `format=${encodeURIComponent(fmt==='xlsx'?'xlsx':'pdf')}` +
    `&gid=${encodeURIComponent(String(tmp.getSheetId()))}` +
    `&size=A4&portrait=true&fitw=true&gridlines=false&printnotes=false`;

  const resp = UrlFetchApp.fetch(url, {headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()}});
  const blob = resp.getBlob().setName(`Decision_${ticket}.${fmt==='xlsx'?'xlsx':'pdf'}`);

  ss.deleteSheet(tmp);
  return { name: blob.getName(), b64: Utilities.base64Encode(blob.getBytes()), mime: blob.getContentType(), status, eligibility:elig };
}

/*************** التصدير PDF / Excel ***************/
function exportDailyReport({date, format}, token) {
  sessionRequire_(token, ['dataentry','admin']);
  if (!date) throw new Error('date مطلوب');
  const fmt = (format||'pdf').toLowerCase();
  const ss = _ss_();
  const src = getSheet_(SHEET_NAME, HEADERS);

  const tmp = ss.insertSheet('TMP_Daily_'+Date.now());
  const data = src.getDataRange().getValues();
  const header = data[0];
  const rows = data.slice(1).filter(r => String(r[1]) === String(date)); // B=Date
  tmp.getRange(1,1,1,header.length).setValues([header]);
  if (rows.length) tmp.getRange(2,1,rows.length,header.length).setValues(rows);

  const url = `https://docs.google.com/spreadsheets/d/${ss.getId()}/export?` +
    `format=${encodeURIComponent(fmt==='xlsx'?'xlsx':'pdf')}` +
    `&gid=${encodeURIComponent(String(tmp.getSheetId()))}` +
    `&size=A4&portrait=false&fitw=true&gridlines=false`;
  const resp = UrlFetchApp.fetch(url, {headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()}});
  const blob = resp.getBlob().setName(`Daily_${date}.${fmt==='xlsx'?'xlsx':'pdf'}`);

  ss.deleteSheet(tmp);
  return { name: blob.getName(), b64: Utilities.base64Encode(blob.getBytes()), mime: blob.getContentType() };
}

function exportFinalReport({format}, token) {
  sessionRequire_(token, ['admin']);
  const fmt = (format||'pdf').toLowerCase();
  const ss = _ss_();
  const donors = getSheet_(SHEET_NAME, HEADERS);
  const url = `https://docs.google.com/spreadsheets/d/${ss.getId()}/export?` +
    `format=${encodeURIComponent(fmt==='xlsx'?'xlsx':'pdf')}` +
    `&gid=${encodeURIComponent(String(donors.getSheetId()))}` +
    `&size=A4&portrait=false&fitw=true&gridlines=false`;
  const resp = UrlFetchApp.fetch(url, {headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()}});
  const blob = resp.getBlob().setName(`Final_All.${fmt==='xlsx'?'xlsx':'pdf'}`);
  return { name: blob.getName(), b64: Utilities.base64Encode(blob.getBytes()), mime: blob.getContentType() };
}

/*************** أدوات صيانة (اختياري تشغيل مرة واحدة) ***************/
function repairSchemaAndBackfill(){
  initSheets_();
  migrateSchema_();
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  const header = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];
  const H = (n)=> header.indexOf(n);
  const iTicket  = H('Ticket'), iStage = H('Stage'), iStatus=H('Status'), iRegAt=H('RegAt');

  const lastRow = sh.getLastRow();
  if (lastRow < 2) return {ok:true, fixed:0};

  const rng = sh.getRange(2,1,lastRow-1,sh.getLastColumn());
  const vals = rng.getValues();
  let fixed = 0;
  const tz = Session.getScriptTimeZone();
  const now = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

  for (let r=0; r<vals.length; r++){
    if (iTicket>-1 && !vals[r][iTicket])  { vals[r][iTicket]  = Utilities.getUuid().slice(0,8).toUpperCase(); fixed++; }
    if (iStage>-1  && !vals[r][iStage])   { vals[r][iStage]   = STAGES.vitals; fixed++; }
    if (iStatus>-1 && !vals[r][iStatus])  { vals[r][iStatus]  = STATUS.in_progress; fixed++; }
    if (iRegAt>-1  && !vals[r][iRegAt])   { vals[r][iRegAt]   = now; fixed++; }
  }
  rng.setValues(vals);
  return {ok:true, fixed};
}

/*************** (اختياري) Bootstrap Admin مرة واحدة ***************/
function bootstrapAdminOnce(){
  // شغّلها يدويًا من Run عند أول إعداد فقط، ثم احذفها أو اتركها غير مستخدمة
  initSheets_();
  const sh = getSheet_(USERS_SHEET);
  const id = '1001', pwd='Admin@2025!';
  const hash = sha256_(pwd + PWD_SALT);
  sh.appendRow([id,'مدير النظام','admin',hash,true,'Bootstrap Admin']);
  return {ok:true,userId:id};
}
