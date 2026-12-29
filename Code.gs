// MPS SMKLG2 2027, seksyen 5.3.18; minggu 26 daripada takwim Julai.
const schoolWeeks = [
  ['2027-01-04','2027-01-07'],
  ['2027-01-10','2027-01-14'],
  ['2027-01-17','2027-01-21'],
  ['2027-01-24','2027-01-28'],
  ['2027-01-31','2027-02-04'],
  ['2027-02-14','2027-02-18'],
  ['2027-02-21','2027-02-25'],
  ['2027-02-28','2027-03-04'],
  ['2027-03-14','2027-03-18'],
  ['2027-03-21','2027-03-25'],
  ['2027-03-28','2027-04-01'],
  ['2027-04-04','2027-04-08'],
  ['2027-04-11','2027-04-15'],
  ['2027-04-18','2027-04-22'],
  ['2027-04-25','2027-04-29'],
  ['2027-05-02','2027-05-06'],
  ['2027-05-09','2027-05-13'],
  ['2027-05-16','2027-05-20'],
  ['2027-06-07','2027-06-10'],
  ['2027-06-13','2027-06-17'],
  ['2027-06-20','2027-06-24'],
  ['2027-06-27','2027-07-01'],
  ['2027-07-04','2027-07-08'],
  ['2027-07-11','2027-07-15'],
  ['2027-07-18','2027-07-22'],
  ['2027-07-25','2027-07-29'],
  ['2027-08-01','2027-08-05'],
  ['2027-08-08','2027-08-12'],
  ['2027-08-15','2027-08-19'],
  ['2027-08-22','2027-08-26'],
  ['2027-09-05','2027-09-09'],
  ['2027-09-12','2027-09-16'],
  ['2027-09-19','2027-09-23'],
  ['2027-09-26','2027-09-30'],
  ['2027-10-03','2027-10-07'],
  ['2027-10-10','2027-10-14'],
  ['2027-10-17','2027-10-21'],
  ['2027-10-24','2027-10-28'],
  ['2027-10-31','2027-11-04'],
  ['2027-11-07','2027-11-11'],
  ['2027-11-14','2027-11-18'],
  ['2027-11-21','2027-11-25'],
  ['2027-11-28','2027-12-02'],
];
const schoolWeekIndex = key => schoolWeeks.findIndex(([first,last]) => key >= first && key <= last);
const SCHOOL_CLASSES = [
  '1 Ibnu Sina', '1 Ibnu Rusyd', '1 Ibnu Khaldun', '1 Ibnu Qayyim', '1 Ibnu Battuta',
  '2 Ibnu Sina', '2 Ibnu Rusyd', '2 Ibnu Khaldun', '2 Ibnu Qayyim', '2 Ibnu Battuta',
  '3 Ibnu Sina', '3 Ibnu Rusyd', '3 Ibnu Khaldun', '3 Ibnu Qayyim', '3 Ibnu Battuta',
  '4 Ibnu Sina', '4 Ibnu Rusyd', '4 Ibnu Khaldun', '4 Ibnu Qayyim', '4 Ibnu Battuta',
  '5 Ibnu Sina', '5 Ibnu Rusyd', '5 Ibnu Khaldun', '5 Ibnu Qayyim', '5 Ibnu Battuta'
];
const TAB = {classes:'Kelas', access:'Akses', records:'Kehadiran'};

function setupIHadir_() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  if (!book) throw new Error('Buka Apps Script daripada Google Sheets.');
  const props = PropertiesService.getScriptProperties();
  const previous = props.getProperty('BOOK_ID');
  if (previous && previous !== book.getId()) throw new Error('Projek ini telah dipaut kepada helaian lain.');
  const headers = {
    Kelas:['Kelas'],
    Akses:['E-mel','Peranan'],
    Kehadiran:['Kunci','Tarikh','Kelas','Bilangan murid','Tidak hadir','Senarai JSON','ID lampiran','Versi','Dikemas kini','Kunci suntingan']
  };
  for (const [name, fields] of Object.entries(headers)) {
    const sheet = book.getSheetByName(name) || book.insertSheet(name);
    if (!sheet.getLastRow()) sheet.appendRow(fields);
  }
  const recordSheet = book.getSheetByName(TAB.records);
  if (!recordSheet.getRange('J1').getDisplayValue()) recordSheet.getRange('J1').setValue('Kunci suntingan');
  const classes = book.getSheetByName(TAB.classes);
  const existing = classes.getDataRange().getDisplayValues().slice(1)
    .map(row => row[0].trim()).filter(Boolean);
  const demoClasses = ['1 Ibnu Rusyd','1 Ibnu Khaldun','2 Ibnu Sina'];
  const isDemoList = existing.length === demoClasses.length && demoClasses.every(name => existing.includes(name));
  if (existing.length === 0 || isDemoList) {
    const missing = SCHOOL_CLASSES.filter(name => !existing.includes(name));
    if (missing.length) {
      classes.getRange(classes.getLastRow()+1,1,missing.length,1).setValues(missing.map(name => [name]));
    }
  }
  const access = book.getSheetByName(TAB.access);
  if (access.getRange('A1').getDisplayValue() === 'E-mel DELIMa') access.getRange('A1').setValue('E-mel');
  if (access.getLastRow() === 1) {
    access.appendRow([Session.getEffectiveUser().getEmail(),'pentadbir']);
  }
  props.setProperty('BOOK_ID',book.getId());
  if (!props.getProperty('FOLDER_ID')) {
    props.setProperty('FOLDER_ID',DriveApp.createFolder('i-Hadir SMKLG2 · Lampiran').getId());
  }
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('i-Hadir · SMK Long Ghafar 2')
    .addMetaTag('viewport','width=device-width, initial-scale=1');
}

function openBook_() {
  const bookId = PropertiesService.getScriptProperties().getProperty('BOOK_ID');
  if (!bookId) throw new Error('Pentadbir perlu menjalankan setupIHadir_ dahulu.');
  return SpreadsheetApp.openById(bookId);
}

function cleanEmail_(value) {
  return typeof value === 'string' ? value.trim().toLowerCase().slice(0,254) : '';
}

function editKeyHash_(value) {
  if (typeof value !== 'string' || !/^[a-f0-9]{64}$/i.test(value)) return '';
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,value,Utilities.Charset.UTF_8);
  return Utilities.base64EncodeWebSafe(digest).replace(/=+$/,'');
}

function isAdminUser_(book, email, owner) {
  if (!email) return false;
  if (email === owner) return true;
  const accessSheet = book.getSheetByName(TAB.access);
  if (!accessSheet || accessSheet.getLastRow() < 2) return false;
  const rows = accessSheet.getRange(2, 1, accessSheet.getLastRow() - 1, 2).getDisplayValues();
  return rows.some(row => cleanEmail_(row[0]) === email && String(row[1]).trim().toLowerCase() === 'pentadbir');
}

function context_(forceGuest) {
  const book = openBook_();
  const email = cleanEmail_(Session.getActiveUser().getEmail());
  const owner = cleanEmail_(Session.getEffectiveUser().getEmail());
  const admin = !forceGuest && isAdminUser_(book, email, owner);
  const classes = [...new Set(book.getSheetByName(TAB.classes).getDataRange().getDisplayValues()
    .slice(1).map(row => row[0].trim()).filter(Boolean))].sort((a,b) => {
      const aIndex = SCHOOL_CLASSES.indexOf(a);
      const bIndex = SCHOOL_CLASSES.indexOf(b);
      return (aIndex < 0 ? SCHOOL_CLASSES.length : aIndex) - (bIndex < 0 ? SCHOOL_CLASSES.length : bIndex);
    });
  return {book,admin,publicSummary:true,classes,folderId:PropertiesService.getScriptProperties().getProperty('FOLDER_ID')};
}

function validDate_(date) {
  return typeof date === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(date)
    && !isNaN(Date.parse(date)) && new Date(date).toISOString().slice(0,10) === date;
}

function rowRecord_(row, details) {
  const record = {
    total:Number(row[3]), absent:Number(row[4]), hasPhoto:Boolean(row[6]), revision:String(row[7]),
    updatedAt:row[8] instanceof Date ? row[8].toISOString() : String(row[8])
  };
  if (details) record.absences = JSON.parse(row[5] || '[]');
  return record;
}

function recordRow_(sheet,key) {
  if (sheet.getLastRow() < 2) return null;
  return sheet.getRange(2,1,sheet.getLastRow()-1,1).createTextFinder(key).matchEntireCell(true)
    .matchCase(true).useRegularExpression(false).findNext();
}

function getData(deviceKey, date, className) {
  return getData_(context_(),deviceKey,date,className);
}

function getData_(context, deviceKey, date, className) {
  if (!validDate_(date)) throw new Error('Tarikh tidak sah.');
  const sheet = context.book.getSheetByName(TAB.records);
  const records = {};
  const editHash = editKeyHash_(deviceKey);
  if (sheet.getLastRow()>1) {
    const month = date.slice(0,7);
    const week = schoolWeeks[schoolWeekIndex(date)];
    for (const row of sheet.getRange(2,1,sheet.getLastRow()-1,10).getValues()) {
      const key = String(row[0]).slice(0,10);
      const group = String(row[0]).slice(11);
      if (key.slice(0,7) !== month && !(week && key >= week[0] && key <= week[1])) continue;
      if (!context.classes.includes(group)) continue;
      if (!records[key]) records[key] = {};
      const summary = rowRecord_(row,false);
      if (!context.admin && !ownsRecord_(row,editHash)) {
        summary.hasPhoto = false;
        delete summary.revision;
      }
      records[key][group] = summary;
    }
  }
  let locked = false;
  if (context.classes.includes(className)) {
    const found = recordRow_(sheet,date+'|'+className);
    if (found) {
      const row = sheet.getRange(found.getRow(),1,1,10).getValues()[0];
      if (context.admin || ownsRecord_(row,editHash)) {
        if (!records[date]) records[date] = {};
        records[date][className] = rowRecord_(row,true);
      } else {
        locked = true;
      }
    }
  }
  return {records, classes:context.classes, admin:context.admin, summary:true, locked};
}

function getImage(date, className) {
  const context = context_();
  if (!context.admin) throw new Error('Lampiran hanya tersedia kepada pentadbir.');
  return imageForRow_(attendanceRow_(context,date,className));
}

function attendanceRow_(context,date,className) {
  if (!validDate_(date) || !context.classes.includes(className)) throw new Error('Tarikh atau kelas tidak sah.');
  const sheet = context.book.getSheetByName(TAB.records);
  const found = recordRow_(sheet,date+'|'+className);
  return found ? sheet.getRange(found.getRow(),1,1,10).getValues()[0] : null;
}

function ownsRecord_(row, editHash) {
  return Boolean(row && editHash && row[9] === editHash);
}

function imageForRow_(row) {
  const id = row && row[6];
  if (!id) throw new Error('Tiada lampiran.');
  return 'data:image/jpeg;base64,'+Utilities.base64Encode(DriveApp.getFileById(id).getBlob().getBytes());
}

function saveAttendance(deviceKey, input) {
  return saveAttendance_(context_(),deviceKey,input);
}

function saveAttendance_(context, deviceKey, input) {
  const editHash = editKeyHash_(deviceKey);
  if (!context.admin && !editHash) throw new Error('Muat semula borang untuk meneruskan.');
  const {date, className, total, absent, revision} = input;
  if (!validDate_(date) || !context.classes.includes(className)) throw new Error('Tarikh atau kelas tidak sah.');
  if (!Number.isSafeInteger(total) || !Number.isSafeInteger(absent) || total < 0 || absent < 0 || absent > total) {
    throw new Error('Semak bilangan murid.');
  }
  if (!Array.isArray(input.absences) || input.absences.length > absent) throw new Error('Semak senarai nama.');
  const absences = input.absences.map(entry => ({
    name:String(entry.name ?? '').trim().replace(/\s+/g,' '), reason:String(entry.reason ?? '').trim()
  }));
  if (absences.some(entry => !entry.name || entry.name.length>200 || !entry.reason || entry.reason.length>250)
      || new Set(absences.map(entry => entry.name.toLowerCase())).size !== absences.length) {
    throw new Error('Semak nama dan sebab ketidakhadiran.');
  }
  const encoded = JSON.stringify(absences);
  if (encoded.length>45000) throw new Error('Senarai nama terlalu panjang.');
  const image = input.photo || '';
  const prefix = 'data:image/jpeg;base64,';
  if (image && (typeof image !== 'string' || image.length > 2700000 || !/^data:image\/jpeg;base64,[A-Za-z0-9+/]+={0,2}$/.test(image))) {
    throw new Error('Lampiran JPEG tidak sah atau melebihi 2 MB.');
  }

  let newFile;
  if (image) {
    const bytes = Utilities.base64Decode(image.slice(prefix.length));
    if (bytes[0] !== -1 || bytes[1] !== -40) throw new Error('Format imej tidak sah.');
    newFile = DriveApp.getFolderById(context.folderId).createFile(
      Utilities.newBlob(bytes,'image/jpeg','i-Hadir '+date+' '+className+'.jpg'));
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let committed = false;
  try {
    const sheet = context.book.getSheetByName(TAB.records);
    const key = date+'|'+className;
    const found = recordRow_(sheet,key);
    const old = found ? sheet.getRange(found.getRow(),1,1,10).getValues()[0] : [];
    if (found && !context.admin && !ownsRecord_(old,editHash)) {
      throw new Error('Kelas ini sudah menghantar rekod. Hubungi pentadbir untuk pembetulan.');
    }
    if ((old[7] || '') !== (revision || '')) throw new Error('Rekod telah berubah. Muat semula rekod sebelum menyimpan.');
    const previousId = String(old[6] || '');
    const fileId = newFile ? newFile.getId() : (input.keepPhoto === true ? previousId : '');
    if (absences.length !== absent && !(fileId && absences.length === 0)) throw new Error('Isi semua nama atau lampirkan imej.');
    const now = new Date();
    const row = [key,date,className,total,absent,encoded,fileId,Utilities.getUuid(),now,found ? String(old[9] || '') : editHash];
    sheet.getRange(found ? found.getRow() : sheet.getLastRow()+1,1,1,10).setValues([row]);
    SpreadsheetApp.flush();
    committed = true;
    if (previousId && previousId !== fileId) trashImage_(previousId);
    return rowRecord_(row,true);
  } finally {
    if (newFile && !committed) trashImage_(newFile.getId());
    lock.releaseLock();
  }
}

function trashImage_(id) {
  try { DriveApp.getFileById(id).setTrashed(true); } catch (error) { console.warn('Lampiran lama memerlukan semakan.'); }
}

function getClassAttendance(date, className) {
  const context = context_();
  if (!context.admin) throw new Error('Rumusan kelas terperinci hanya tersedia kepada pentadbir.');
  if (!validDate_(date) || !context.classes.includes(className)) throw new Error('Tarikh atau kelas tidak sah.');
  const sheet = context.book.getSheetByName(TAB.records);
  const found = recordRow_(sheet,date+'|'+className);
  return found ? rowRecord_(sheet.getRange(found.getRow(),1,1,9).getValues()[0],true) : null;
}

function setupIHadir() {
  const user = cleanEmail_(Session.getActiveUser().getEmail());
  const owner = cleanEmail_(Session.getEffectiveUser().getEmail());
  if (!user || user !== owner || !SpreadsheetApp.getActiveSpreadsheet()) {
    throw new Error('Jalankan persediaan dari editor Apps Script yang dipaut pada Google Sheets.');
  }
  setupIHadir_();
}

// The installed PWA uses this endpoint for teacher-only operations.
function doPost(event) {
  try {
    const body = event && event.postData && event.postData.contents;
    if (!body || body.length > 2800000) return pwaResponse_({ok:false,error:'Permintaan tidak sah.'});
    const request = JSON.parse(body);
    if (!request || request.version !== 1) return pwaResponse_({ok:false,error:'Versi PWA tidak disokong.'});
    if (request.action === 'getData') {
      const data = getData_(context_(true),request.deviceKey,request.date,request.className);
      return pwaResponse_({ok:true,data});
    }
    if (request.action === 'saveAttendance' && request.attendance && typeof request.attendance === 'object') {
      const data = saveAttendance_(context_(true),request.deviceKey,request.attendance);
      return pwaResponse_({ok:true,data});
    }
    if (request.action === 'getClassAttendance' || request.action === 'getImage') {
      const row = attendanceRow_(context_(true),request.date,request.className);
      const own = ownsRecord_(row,editKeyHash_(request.deviceKey));
      if (request.action === 'getImage') {
        if (!own) return pwaResponse_({ok:false,error:'Lampiran ini hanya tersedia pada peranti yang menghantar rekod.'});
        return pwaResponse_({ok:true,data:imageForRow_(row)});
      }
      if (!row) return pwaResponse_({ok:true,data:null});
      const data = own ? rowRecord_(row,true) : {total:Number(row[3]),absent:Number(row[4])};
      return pwaResponse_({ok:true,data});
    }
    return pwaResponse_({ok:false,error:'Tindakan tidak tersedia dalam PWA guru.'});
  } catch (error) {
    const message = String(error && error.message || '');
    const expected = /^(Tarikh|Semak|Rekod telah berubah|Kelas ini sudah menghantar|Muat semula borang|Isi semua nama|Lampiran JPEG|Format imej|Senarai nama|Tiada lampiran|Lampiran ini)/;
    return pwaResponse_({ok:false,error:expected.test(message) ? message : 'Rekod belum dapat diproses. Cuba semula sebentar lagi.'});
  }
}

function pwaResponse_(value) {
  return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON);
}
