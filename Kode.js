/**
 * PORTAL KONTEN PT LARIS — v3 Final (Active + Virtual Archive, fixed reupload)
 * Deploy as Web App: Execute as Me, Who has access: Anyone
 */

const CFG = {
  SHEET_ID: '1v4Da5UN1gpCJSx95Rl0grURIFg_C_hC6IJ-GjAYoowY',
  CALENDAR_ID: 'ef5b25471fc65a0947e0b79748e2cee175d07e23dded066fba1fb05ba21fc567@group.calendar.google.com',
  DRIVE_ROOT_FOLDER_ID: '1l2uwJlkmu-fKqW6R7qAWuxiAHVgtxPNz',
  driveRootFolderName: 'SM Portal - Assets',
  notifyToFallback: 'bos@laris.co.id',
  slackWebhookUrl: 'https://hooks.slack.com/services/XXX/YYY/ZZZ',
  whatsappWebhookUrl: 'https://api.mywawebhook.com/notify'
};

// urutan lengkap agar front-end filter rapi
const STATUSES = ['Draft','Revisi','Review','Approved','Scheduled'];

/* ===================== SHEET HELPERS ===================== */
function db_(){
  const ss = SpreadsheetApp.openById(CFG.SHEET_ID);
  const sContents = ss.getSheetByName('Contents') || ss.insertSheet('Contents');
  const sRoles = ss.getSheetByName('Roles') || ss.insertSheet('Roles');
  const sLogs = ss.getSheetByName('Logs') || ss.insertSheet('Logs');

  if (sContents.getLastRow() === 0){
    sContents.appendRow(['PostID','Title','Platform','Caption','AssetURLs','Status','ScheduledAt','PublishedAt','UploaderEmail','CreatedAt','UpdatedAt','CalendarEventId','Notes','LampiranKomentarURLs']);
  }
  if (sRoles.getLastRow() === 0) sRoles.appendRow(['Email','Role']);
  if (sLogs.getLastRow() === 0)  sLogs.appendRow(['Timestamp','ActorEmail','Action','PostID','FromStatus','ToStatus','Note']);
  return { ss, sContents, sRoles, sLogs };
}
function readAll_(sheet){
  const values = sheet.getDataRange().getValues();
  const headers = values.shift();
  return values.map(r => Object.fromEntries(headers.map((h,i)=>[h, r[i]])));
}
function findRowIndexByKey_(sheet, key, value){
  const values = sheet.getDataRange().getValues();
  for (let i=1;i<values.length;i++){ if (values[i][0] === value) return i+1; }
  return -1;
}

/* ===================== DRIVE HELPERS ===================== */
function getRootFolder_(){
  if (CFG.DRIVE_ROOT_FOLDER_ID){
    try { return DriveApp.getFolderById(CFG.DRIVE_ROOT_FOLDER_ID); } catch(e){}
  }
  const folders = DriveApp.getFoldersByName(CFG.driveRootFolderName);
  return folders.hasNext() ? folders.next() : DriveApp.createFolder(CFG.driveRootFolderName);
}
function ensurePostFolder_(postId){
  const root = getRootFolder_();
  const it = root.getFoldersByName(postId);
  return it.hasNext() ? it.next() : root.createFolder(postId);
}
function ensureReviewFolder_(postId){
  const pf = ensurePostFolder_(postId);
  const it = pf.getFoldersByName('REVIEWS');
  return it.hasNext() ? it.next() : pf.createFolder('REVIEWS');
}
function shareView_(file){
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch(_){}
}

/** Pastikan struktur ASSETS/current & ASSETS/archive tersedia */
function ensureAssetsFolders_(postId){
  const pf = ensurePostFolder_(postId);

  // folder ASSETS
  let assets;
  {
    const it = pf.getFoldersByName('ASSETS');
    assets = it.hasNext() ? it.next() : pf.createFolder('ASSETS');
  }
  // current
  let current;
  {
    const it = assets.getFoldersByName('current');
    current = it.hasNext() ? it.next() : assets.createFolder('current');
  }
  // archive
  let archive;
  {
    const it = assets.getFoldersByName('archive');
    archive = it.hasNext() ? it.next() : assets.createFolder('archive');
  }
  return { pf, assets, current, archive };
}
function listFiles_(folder){ const arr=[]; const it=folder.getFiles(); while(it.hasNext()) arr.push(it.next()); return arr; }
function listFolders_(folder){ const arr=[]; const it=folder.getFolders(); while(it.hasNext()) arr.push(it.next()); return arr; }
function makeTsFolder_(parent){
  const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  const stamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd_HH-mm-ss');
  return parent.createFolder(stamp);
}

/** REUPLOAD REVISI — boleh ganti file, boleh hanya ubah caption */
function reuploadAssets(postId, files, options) {
  const { sContents } = db_();
  const idx = findRowIndexByKey_(sContents, 'PostID', postId);
  if (idx === -1) throw new Error('Post tidak ditemukan');

  // Pastikan struktur folder
  const { current, archive } = ensureAssetsFolders_(postId);

  // Siapkan akses headers -> index
  const headers = sContents.getRange(1,1,1,sContents.getLastColumn()).getValues()[0];
  const row = sContents.getRange(idx,1,1,headers.length).getValues()[0];
  const map = Object.fromEntries(headers.map((h,i)=>[h,i]));

  const prevStatus = row[map['Status']];

  // --- 1. Jika ada file baru: arsipkan file lama & upload baru
  const hasNewFiles = Array.isArray(files) && files.length > 0;
  let newUrls = null;

  if (hasNewFiles) {
    const oldFiles = current.getFiles();
    if (oldFiles.hasNext()) {
      const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd_HH-mm-ss');
      const snap = archive.createFolder(stamp);
      while (oldFiles.hasNext()) oldFiles.next().moveTo(snap);
    }

    newUrls = [];
    for (const a of files) {
      if (a && a.base64 && a.name && a.mime) {
        const blob = Utilities.newBlob(Utilities.base64Decode(a.base64), a.mime, a.name);
        const file = current.createFile(blob);
        try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
        newUrls.push(file.getUrl());
      }
    }

    // timpa kolom AssetURLs hanya jika memang ada upload baru
    row[map['AssetURLs']] = newUrls.join('\n');
  }

  // --- 2. Perbarui caption kalau dikirim
  const newCaption = options && typeof options.caption === 'string' ? options.caption : null;
  if (newCaption !== null) {
    row[map['Caption']] = newCaption;
  }

  // --- 3. Status setelah reupload (default: Review)
  const nextStatus = (options && options.moveStatusTo) ? options.moveStatusTo : 'Review';
  row[map['Status']] = nextStatus;

  // --- 4. UpdatedAt
  row[map['UpdatedAt']] = nowIso_();

  // Simpan ke sheet
  sContents.getRange(idx,1,1,row.length).setValues([row]);

  // Log & webhook
  log_(Session.getActiveUser().getEmail()||'anonymous','REUPLOAD_ASSETS',postId,prevStatus,nextStatus,'');
  webhook_('STATUS_CHANGE',{
    postId, judul: row[map['Title']], status: nextStatus, comment:'reupload',
    tanggal: row[map['ScheduledAt']]||''
  });

  return { ok:true, urls:newUrls, status:nextStatus };
}


/* ===================== MISC HELPERS ===================== */
function nowIso_(){ return new Date().toISOString(); }
function pad5_(n){ return ('00000'+n).slice(-5); }
function nextPostId_(){
  const props = PropertiesService.getScriptProperties();
  const n = parseInt(props.getProperty('SEQ')||'0',10) + 1;
  props.setProperty('SEQ', String(n));
  const y = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy');
  return `POST-${y}-${pad5_(n)}`;
}
function isUploaderAllowed_(email){
  if (!email) return false;
  const { sRoles } = db_();
  const data = readAll_(sRoles);
  return data.some(r => (String(r.Email||'').toLowerCase()===String(email).toLowerCase()) && String(r.Role||'').toUpperCase()==='UPLOADER');
}
function getManagerEmails_(){
  const { sRoles } = db_();
  const data = readAll_(sRoles);
  const ms = data.filter(r=>String(r.Role||'').toUpperCase()==='MANAGER').map(r=>String(r.Email||'')).filter(Boolean);
  return ms.length? ms : [CFG.notifyToFallback];
}
function log_(actor, action, postId, fromStatus, toStatus, note){
  const { sLogs } = db_();
  sLogs.appendRow([nowIso_(), actor||'', action||'', postId||'', fromStatus||'', toStatus||'', note||'']);
}

/* ===================== EMAIL & WEBHOOK ===================== */
function email_(to, subject, html){ try{ MailApp.sendEmail({to, subject, htmlBody: html}); }catch(e){ Logger.log('email failed:'+e); } }
function notifyManagers_(subject, html){ getManagerEmails_().forEach(m=>email_(m, subject, html)); }
function postJson_(url, obj){ if(!url) return; try{ UrlFetchApp.fetch(url,{method:'post',contentType:'application/json',payload:JSON.stringify(obj),muteHttpExceptions:true}); }catch(e){ Logger.log('webhook failed:'+e); } }
function webhook_(event, payload){ const body = { event, payload, timestamp: nowIso_() }; postJson_(CFG.slackWebhookUrl, body); postJson_(CFG.whatsappWebhookUrl, body); }

/* ===================== BACKEND API ===================== */
function getBootstrap(){ return { statuses: STATUSES }; }
function loginUploader(email){
  if (!isUploaderAllowed_(email)) throw new Error('Email tidak terdaftar sebagai UPLOADER');
  return { ok:true, email };
}
function listContents(){
  const { sContents } = db_();

  // Ambil seluruh data + header agar bisa update balik jika perlu
  const range   = sContents.getDataRange();
  const values  = range.getValues();
  if (values.length < 2) return []; // hanya header

  const headers = values[0];
  const map     = Object.fromEntries(headers.map((h,i)=>[h,i]));
  const rows    = values.slice(1).map(r => Object.fromEntries(headers.map((h,i)=>[h, r[i]])));

  const updates = []; // queue untuk baris yang perlu disinkron ke sheet

  rows.forEach((rowObj, idx) => {
    const postId = String(rowObj.PostID||'').trim();
    if (!postId) return;

    try{
      // --- Pastikan struktur folder: POST/ASSETS/{current,archive} ---
      const pf = ensurePostFolder_(postId);

      let assetsFolder = pf.getFoldersByName('ASSETS');
      assetsFolder = assetsFolder.hasNext() ? assetsFolder.next() : pf.createFolder('ASSETS');

      let current = assetsFolder.getFoldersByName('current');
      current = current.hasNext() ? current.next() : assetsFolder.createFolder('current');

      let archive = assetsFolder.getFoldersByName('archive');
      archive = archive.hasNext() ? archive.next() : assetsFolder.createFolder('archive');

      // --- Kumpulkan file di current ---
      const filesInCurrent = [];
      let it = current.getFiles();
      while (it.hasNext()) filesInCurrent.push(it.next());

      // Jika current kosong tapi ada file di root POST (legacy upload), pindahkan ke current
      if (filesInCurrent.length === 0) {
        const rootFiles = [];
        let rit = pf.getFiles(); // hanya file langsung di POST (folder ASSETS/REVIEWS bukan file, jadi aman)
        while (rit.hasNext()) rootFiles.push(rit.next());

        if (rootFiles.length > 0) {
          rootFiles.forEach(f => f.moveTo(current));
          // refresh list current
          let it2 = current.getFiles();
          while (it2.hasNext()) filesInCurrent.push(it2.next());
        }
      }

      // --- Build URL dari current (share view juga biar pasti bisa diakses) ---
      const urls = filesInCurrent.map(f => { shareView_(f); return f.getUrl(); });
      const joined = urls.join('\n');

      if (joined) {
        // Override untuk FE
        rowObj.AssetURLs = joined;

        // Rapikan ke sheet jika beda
        const sheetRowVals = values[idx+1].slice(); // baris aktual (index + 1 karena header di index 0)
        const currentCell  = String(sheetRowVals[map['AssetURLs']]||'');
        if (currentCell !== joined) {
          sheetRowVals[map['AssetURLs']] = joined;
          sheetRowVals[map['UpdatedAt']] = nowIso_();
          updates.push({ row: idx+2, vals: sheetRowVals }); // +2 karena 1-based & skip header
        }
      } else {
        // Tidak ada file di current -> fallback pakai nilai yang ada supaya tidak kosong
        rowObj.AssetURLs = String(rowObj.AssetURLs||'');
      }

    } catch (e) {
      // Kalau error (misal folder/permission), biarkan apa adanya
      // Logger.log('[listContents] '+postId+' error: '+e);
    }
  });

  // Tulis balik perubahan ke sheet (sinkronisasi AssetURLs agar konsisten)
  updates.forEach(u => sContents.getRange(u.row, 1, 1, headers.length).setValues([u.vals]));

  return rows;
}


function addContent(payload){
  const { sContents } = db_();
  const {title, platform, caption, scheduledAt, uploaderEmail, notes, assets} = payload;
  if (!uploaderEmail || !isUploaderAllowed_(uploaderEmail)) throw new Error('Uploader tidak valid');
  if (!title) throw new Error('Judul wajib diisi');

  const postId = nextPostId_();
  const pf = ensurePostFolder_(postId);

  const assetUrls = [];
  (assets || []).forEach(a=>{
    if (a && a.base64 && a.name && a.mime){
      const blob = Utilities.newBlob(Utilities.base64Decode(a.base64), a.mime, a.name);
      const f = pf.createFile(blob); // upload awal di root (legacy) — nanti saat revisi dipindahkan otomatis
      shareView_(f);
      assetUrls.push(f.getUrl());
    }
  });

  const created = nowIso_();
  const status = 'Draft';
  const row = [postId, title, platform||'', caption||'', assetUrls.join('\n'), status, scheduledAt||'', '', uploaderEmail, created, created, '', notes||'', ''];
  sContents.appendRow(row);

  log_(uploaderEmail, 'CREATE', postId, '', status, '');
  return { ok:true, id: postId, assetUrls };
}

function updateStatus(postId, newStatus, options){
  const canon = normalizeStatus_(newStatus);
  if (!canon) throw new Error('Status tidak dikenal');
  newStatus = canon;

  const { sContents } = db_();
  const idx = findRowIndexByKey_(sContents, 'PostID', postId);
  if (idx === -1) throw new Error('Post tidak ditemukan');

  const headers = sContents.getRange(1,1,1,sContents.getLastColumn()).getValues()[0];
  const row = sContents.getRange(idx,1,1,headers.length).getValues()[0];
  const map = Object.fromEntries(headers.map((h,i)=>[h,i]));

  const fromStatus = row[map['Status']];

  if (newStatus === 'Scheduled'){
    const sched = (options && options.scheduledAt)
      ? new Date(options.scheduledAt)
      : (row[map['ScheduledAt']] ? new Date(row[map['ScheduledAt']]) : null);
    if (!sched) throw new Error('Tanggal/jam Schedule belum diisi');
    row[map['ScheduledAt']] = sched.toISOString();
    const cal = CalendarApp.getCalendarById(CFG.CALENDAR_ID);
    if (row[map['CalendarEventId']]){
      try{
        const ev = cal.getEventById(String(row[map['CalendarEventId']]));
        if (ev){ ev.setTime(sched, new Date(sched.getTime()+60*60*1000)); }
      }catch(_){}
    } else {
      const ev = cal.createEvent(`[SM] ${row[map['Title']]} (${row[map['Platform']]})`, sched, new Date(sched.getTime()+60*60*1000), { description: row[map['Caption']] });
      row[map['CalendarEventId']] = ev.getId();
    }
  }

  if (newStatus === 'Published' && !row[map['PublishedAt']]){
    row[map['PublishedAt']] = nowIso_();
  }

  row[map['Status']] = newStatus;
  row[map['UpdatedAt']] = nowIso_();

  sContents.getRange(idx,1,1,row.length).setValues([row]);

  log_(Session.getActiveUser().getEmail()||'anonymous', 'STATUS_CHANGE', postId, fromStatus, newStatus, '');

  if (newStatus === 'Review'){
    const html = `Ada konten baru untuk review:<br><b>${row[map['Title']]}</b> (${row[map['Platform']]})<br>PostID: ${row[map['PostID']]}<br>`
      + (row[map['AssetURLs']]? `Asset:<br>${row[map['AssetURLs']].split('\n').map(u=>`<a href="${u}">Link</a>`).join('<br>')}`:'');
    notifyManagers_(`[SM Portal] Review: ${row[map['Title']]}`, html);
  }

  if (['Approved','Revisi'].includes(newStatus)){
    const to = String(row[map['UploaderEmail']]||'');
    if (to){
      email_(to, `[SM Portal] Konten ${newStatus}: ${row[map['Title']]}`, `Status konten <b>${row[map['Title']]}</b> berubah menjadi <b>${newStatus}</b>.`);
    }
  }

  webhook_('STATUS_CHANGE', {
    postId: row[map['PostID']],
    judul: row[map['Title']],
    status: newStatus,
    comment: options && options.comment || '',
    tanggal: row[map['ScheduledAt']]||''
  });

  return { ok:true };
}

function addRevisionAttachment(postId, comment, file){
  const { sContents } = db_();
  const idx = findRowIndexByKey_(sContents, 'PostID', postId);
  if (idx === -1) throw new Error('Post tidak ditemukan');

  const headers = sContents.getRange(1,1,1,sContents.getLastColumn()).getValues()[0];
  const row = sContents.getRange(idx,1,1,headers.length).getValues()[0];
  const map = Object.fromEntries(headers.map((h,i)=>[h,i]));

  const rf = ensureReviewFolder_(postId);
  let url = '';
  if (file && file.base64 && file.name && file.mime){
    const blob = Utilities.newBlob(Utilities.base64Decode(file.base64), file.mime, file.name);
    const stored = rf.createFile(blob);
    shareView_(stored);
    url = stored.getUrl();
  }

  const existing = String(row[map['LampiranKomentarURLs']]||'');
  const merged = existing ? (existing + '\n' + (url||'')) : (url||'');
  row[map['LampiranKomentarURLs']] = merged;
  row[map['UpdatedAt']] = nowIso_();
  row[map['Status']] = 'Revisi';
  // Simpan komentar di kolom Notes agar bisa dilihat Uploader
  const prevNotes = String(row[map['Notes']] || '');
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  const newNote = comment ? `[REV ${stamp}]\n${comment}` : '';
  row[map['Notes']] = prevNotes
    ? (prevNotes + '\n\n' + newNote)
    : newNote;


  sContents.getRange(idx,1,1,row.length).setValues([row]);

  log_(Session.getActiveUser().getEmail()||'anonymous', 'ADD_REVISION', postId, '', 'Revisi', comment||'');

  const to = String(row[map['UploaderEmail']]||'');
  if (to){
    email_(to, `[SM Portal] Revisi: ${row[map['Title']]}`, `Komentar: ${comment||'-'}<br>${url? 'Lampiran: <a href="'+url+'">Link</a>':''}`);
  }

  webhook_('STATUS_CHANGE', { postId: row[map['PostID']], judul: row[map['Title']], status: 'Revisi', comment: comment||'', tanggal: row[map['ScheduledAt']]||'' });

  return { ok:true, url };
}

function updateDate(postId, newDateIso){
  const { sContents } = db_();
  const idx = findRowIndexByKey_(sContents, 'PostID', postId);
  if (idx === -1) throw new Error('Post tidak ditemukan');
  const headers = sContents.getRange(1,1,1,sContents.getLastColumn()).getValues()[0];
  const row = sContents.getRange(idx,1,1,headers.length).getValues()[0];
  const map = Object.fromEntries(headers.map((h,i)=>[h,i]));

  row[map['ScheduledAt']] = new Date(newDateIso).toISOString();
  row[map['UpdatedAt']] = nowIso_();

  if (row[map['CalendarEventId']]){
    try{
      const cal = CalendarApp.getCalendarById(CFG.CALENDAR_ID);
      const sched = new Date(newDateIso);
      const ev = cal.getEventById(String(row[map['CalendarEventId']]));
      if (ev){ ev.setTime(sched, new Date(sched.getTime()+60*60*1000)); }
    }catch(_){}
  }

  sContents.getRange(idx,1,1,row.length).setValues([row]);

  log_(Session.getActiveUser().getEmail()||'anonymous', 'DATE_CHANGE', postId, '', '', newDateIso);
  webhook_('DATE_CHANGE', { postId: row[map['PostID']], judul: row[map['Title']], status: row[map['Status']], comment: '', tanggal: row[map['ScheduledAt']] });

  return { ok:true };
}

function normalizeStatus_(s){
  const w = String(s || '').trim().toLowerCase();

  // buang emoji/simbol (kalau ada)
  const onlyLetters = w.replace(/[^a-z]/g,''); // contoh: "✅published" -> "published"

  // alias yang sering ketemu
  const alias = {
    publish: 'Published',
    published: 'Published',
    schedule: 'Scheduled',
    scheduled: 'Scheduled',
    revisi: 'Revisi',
    review: 'Review',
    draft: 'Draft',
    design: 'Design',
    approved: 'Approved',
    approve: 'Approved'
  };

  if (alias[onlyLetters]) return alias[onlyLetters];

  // fallback: cari yang benar di STATUSES
  const hit = STATUSES.find(x => x.toLowerCase() === w || x.toLowerCase() === onlyLetters);
  return hit || null;
}

/* ===================== WEB APP ===================== */
function doGet(){
  const t = HtmlService.createTemplateFromFile('index');
  t.data = { statuses: STATUSES };
  return t.evaluate().setTitle('SM Portal – PT LARIS').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function include(filename){ return HtmlService.createHtmlOutputFromFile(filename).getContent(); }

/* ===================== SETUP ===================== */
function setup(){
  db_();
  getRootFolder_();
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SEQ')) props.setProperty('SEQ','0');
  Logger.log('Setup done. Sheet ID: '+CFG.SHEET_ID+', Drive Root: '+CFG.DRIVE_ROOT_FOLDER_ID);
}

/**************************************
 * WIPE TOOLS (bersih-bersih portal)
 **************************************/

/**
 * HAPUS data tanpa backup.
 * Opsi:
 *  - deleteDriveFolders: hapus (trash) semua folder child di root portal
 *  - deleteCalendar: hapus event berdasarkan CalendarEventId di sheet
 *  - clearLogs: kosongkan sheet Logs (kecuali header)
 *  - resetSeq: reset nomor urut SEQ ke 0
 */
function wipePortalData_(opts){
  const t0 = Date.now();
  opts = opts || {};
  const deleteDriveFolders = !!opts.deleteDriveFolders;
  const deleteCalendar     = !!opts.deleteCalendar;
  const clearLogs          = opts.clearLogs !== false; // default true
  const resetSeq           = opts.resetSeq  !== false; // default true

  const { sContents, sLogs } = db_();

  // 1) Hapus event kalender (jika diminta)
  let calDeleted = 0;
  if (deleteCalendar && CFG.CALENDAR_ID){
    try{
      const cal = CalendarApp.getCalendarById(CFG.CALENDAR_ID);
      // Ambil semua CalendarEventId unik dari sheet
      const values = sContents.getDataRange().getValues();
      const headers = values.shift() || [];
      const idx = headers.indexOf('CalendarEventId');
      if (idx >= 0){
        const ids = new Set(values.map(r => String(r[idx]||'').trim()).filter(Boolean));
        ids.forEach(id=>{
          try{
            const ev = cal.getEventById(id);
            if (ev){ ev.deleteEvent(); calDeleted++; }
          }catch(_){}
        });
      }
    }catch(e){ Logger.log('deleteCalendar err: '+e); }
  }

  // 2) Kosongkan Contents (sisakan header)
  const lastRow = sContents.getLastRow();
  if (lastRow > 1){
    sContents.getRange(2,1,lastRow-1,sContents.getLastColumn()).clearContent();
  }

  // 3) Kosongkan Logs (jika diminta)
  if (clearLogs){
    const lr = sLogs.getLastRow();
    if (lr > 1){
      sLogs.getRange(2,1,lr-1,sLogs.getLastColumn()).clearContent();
    }
  }

  // 4) Hapus folder post di Drive (trash), hanya anak-anak dari root portal
  let trashed = 0;
  if (deleteDriveFolders){
    try{
      const root = getRootFolder_(); // sudah kamu punya di file
      const it = root.getFolders();
      while (it.hasNext()){
        const f = it.next();
        // Trash semua subfolder di root (biasanya nama folder = POST-xxxx)
        f.setTrashed(true);
        trashed++;
      }
    }catch(e){ Logger.log('deleteDriveFolders err: '+e); }
  }

  // 5) Reset SEQ (penomoran PostID)
  if (resetSeq){
    try{
      PropertiesService.getScriptProperties().setProperty('SEQ','0');
    }catch(e){ Logger.log('resetSeq err: '+e); }
  }

  return {
    ok: true,
    driveFoldersTrashed: trashed,
    calendarEventsDeleted: calDeleted,
    contentsCleared: true,
    logsCleared: !!clearLogs,
    seqReset: !!resetSeq,
    seconds: (Date.now()-t0)/1000.0
  };
}

/** PREVIEW saja (tidak menghapus apa-apa), cuma hitung kandidat. */
function previewWipe_(){
  const { sContents, sLogs } = db_();
  const stats = {
    contentsRows: Math.max(0, sContents.getLastRow()-1),
    logsRows: Math.max(0, sLogs.getLastRow()-1),
    driveChildFolders: 0,
    calendarEventIds: 0
  };

  try{
    const root = getRootFolder_();
    const it = root.getFolders();
    while (it.hasNext()){ it.next(); stats.driveChildFolders++; }
  }catch(_){}

  try{
    if (CFG.CALENDAR_ID){
      const values = sContents.getDataRange().getValues();
      const headers = values.shift() || [];
      const idx = headers.indexOf('CalendarEventId');
      if (idx >= 0){
        const ids = new Set(values.map(r => String(r[idx]||'').trim()).filter(Boolean));
        stats.calendarEventIds = ids.size;
      }
    }
  }catch(_){}

  Logger.log(JSON.stringify(stats, null, 2));
  return stats;
}

/* ==== WIPE: ONE BUTTON (clear sheet + trash drive + delete calendar + reset seq) ==== */
function wipeNOW(){
  const t0 = Date.now();
  const { sContents, sLogs } = db_();

  // 1) Hapus event kalender berdasar CalendarEventId di sheet
  let calDeleted = 0;
  try{
    if (CFG.CALENDAR_ID){
      const cal = CalendarApp.getCalendarById(CFG.CALENDAR_ID);
      const values = sContents.getDataRange().getValues();
      const headers = values.shift() || [];
      const idIdx = headers.indexOf('CalendarEventId');
      if (idIdx >= 0){
        const ids = [...new Set(values.map(r => String(r[idIdx]||'').trim()).filter(Boolean))];
        ids.forEach(id=>{
          try{ const ev = cal.getEventById(id); if (ev){ ev.deleteEvent(); calDeleted++; } }catch(_){}
        });
      }
    }
  }catch(e){ Logger.log('Calendar wipe err: '+e); }

  // 2) Kosongkan Contents & Logs (sisakan header)
  try{
    const lrC = sContents.getLastRow();
    if (lrC > 1) sContents.getRange(2,1,lrC-1,sContents.getLastColumn()).clearContent();
    const lrL = sLogs.getLastRow();
    if (lrL > 1) sLogs.getRange(2,1,lrL-1,sLogs.getLastColumn()).clearContent();
  }catch(e){ Logger.log('Sheet wipe err: '+e); }

  // 3) Trash semua subfolder di root Drive portal
  let trashed = 0;
  try{
    const root = getRootFolder_();
    const it = root.getFolders();
    while (it.hasNext()){ it.next().setTrashed(true); trashed++; }
  }catch(e){ Logger.log('Drive wipe err: '+e); }

  // 4) Reset nomor urut PostID
  try{
    PropertiesService.getScriptProperties().setProperty('SEQ','0');
  }catch(e){ Logger.log('SEQ reset err: '+e); }

  Logger.log(JSON.stringify({
    ok:true,
    driveFoldersTrashed: trashed,
    calendarEventsDeleted: calDeleted,
    seconds: (Date.now()-t0)/1000
  }, null, 2));
}



