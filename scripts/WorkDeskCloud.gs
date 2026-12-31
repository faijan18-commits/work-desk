/***********************************************************************
 *  My Work Desk — Cloud helper  (runs on faijan.labs Google account)
 *  Two jobs in one script:
 *   A) INSTANT TRIGGER — pings GitHub the moment a Secondary / MIS /
 *      coverage mail lands, so the app updates within ~1 minute instead
 *      of waiting for GitHub's slow schedule.
 *   B) SYNC ENDPOINT — stores the app's (encrypted) data so your phone
 *      and laptop stay in sync.
 *
 *  SETUP (one time) is in the chat message that came with this file.
 ***********************************************************************/

var GITHUB_REPO = 'faijan18-commits/work-desk';
var SYNC_FILE   = 'workdesk_sync.json';
function _props(){ return PropertiesService.getScriptProperties(); }

/* ========== A) INSTANT TRIGGER ==========
   Add a time-driven trigger on checkAndPing (every 1 minute).          */
function checkAndPing(){
  try{
  var p = _props(), token = p.getProperty('GH_TOKEN');
  if(!token){ Logger.log('Set GH_TOKEN in Script Properties first.'); return; }
  var last = Number(p.getProperty('LAST_PING_TS') || 0), newest = last;
  // any recent mail carrying our data files
  var q = 'newer_than:2h has:attachment (filename:xlsb OR filename:xlsx OR filename:pdf OR subject:secondary OR subject:MIS OR subject:"daily mis" OR subject:coverage OR filename:coverage.json OR subject:ATP OR subject:DEPOTWISE OR subject:primary OR subject:KPI OR subject:keynote OR subject:PSP OR subject:Channel OR subject:"V Score" OR subject:VScore)';
  var threads = GmailApp.search(q, 0, 30);
  for (var i=0; i<threads.length; i++){
    var msgs = threads[i].getMessages();
    for (var j=0; j<msgs.length; j++){ var d = msgs[j].getDate().getTime(); if(d > newest) newest = d; }
  }
  if (newest > last){
    var res = UrlFetchApp.fetch('https://api.github.com/repos/'+GITHUB_REPO+'/dispatches', {
      method:'post', contentType:'application/json', muteHttpExceptions:true,
      headers:{ Authorization:'Bearer '+token, Accept:'application/vnd.github+json', 'X-GitHub-Api-Version':'2022-11-28' },
      payload: JSON.stringify({ event_type:'sgsa' })
    });
    Logger.log('Pinged GitHub — status ' + res.getResponseCode());
    p.setProperty('LAST_PING_TS', String(newest));
  } else {
    Logger.log('No new data mail.');
  }
  }catch(e){ Logger.log('checkAndPing transient error, skipped (will retry next run): '+e); }
}

/* ========== B) SYNC ENDPOINT ==========
   Deploy as a Web App (execute as: Me, access: Anyone with the link).
   The app stores an ENCRYPTED blob here, so this file is unreadable
   without your app password.                                           */
function _syncFile(){
  var it = DriveApp.getFilesByName(SYNC_FILE);
  if (it.hasNext()) return it.next();
  return DriveApp.createFile(SYNC_FILE, '{}', 'application/json');
}
function _pingGitHub(){
  var token = _props().getProperty('GH_TOKEN');
  if(!token) return { ok:false, error:'no token' };
  var res = UrlFetchApp.fetch('https://api.github.com/repos/'+GITHUB_REPO+'/dispatches', {
    method:'post', contentType:'application/json', muteHttpExceptions:true,
    headers:{ Authorization:'Bearer '+token, Accept:'application/vnd.github+json', 'X-GitHub-Api-Version':'2022-11-28' },
    payload: JSON.stringify({ event_type:'sgsa' })
  });
  return { ok: res.getResponseCode()===204, status: res.getResponseCode() };
}
function doGet(e){
  var secret = _props().getProperty('SYNC_SECRET');
  if (secret && (!e.parameter || e.parameter.k !== secret)) return _json({ error:'unauthorized' });
  if (e.parameter && e.parameter.ping) return _json(_pingGitHub());   // Force cloud refresh from the app
  var f = _syncFile();
  return _json({ ok:true, data:f.getBlob().getDataAsString(), ts:f.getLastUpdated().getTime() });
}
function doPost(e){
  var secret = _props().getProperty('SYNC_SECRET');
  var body = {};
  try { body = JSON.parse(e.postData.contents); } catch(_){}
  if (secret && body.k !== secret) return _json({ error:'unauthorized' });
  var f = _syncFile();
  f.setContent(body.data || '{}');
  return _json({ ok:true, ts:(new Date()).getTime() });
}
function _json(o){
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
