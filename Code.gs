/** Run setup once from the editor, signed in as the owner. */
function setup() {
  var email = Session.getActiveUser().getEmail().toLowerCase();
  if (!email || email !== Session.getEffectiveUser().getEmail().toLowerCase()) throw new Error('Run setup in the editor using the deploying owner account.');
  return locked_(function(){
    var p = PropertiesService.getScriptProperties(), owner = p.getProperty('OWNER_EMAIL');
    if (owner && owner !== email) throw new Error('Only the owner can run setup.');
    p.setProperty('OWNER_EMAIL', email);
    var id = p.getProperty('SPREADSHEET_ID'), ss;
    if (id) ss = SpreadsheetApp.openById(id);
    else {ss = SpreadsheetApp.create('Ruang Dosen — Data'); p.setProperty('SPREADSHEET_ID', ss.getId());}
    var sh = ss.getSheetByName('Revisions') || ss.insertSheet('Revisions');
    if (!sh.getLastRow()) {sh.appendRow(['entityId','version','snapshotJson']); sh.setFrozenRows(1);}
    ss.setSpreadsheetTimeZone(RD.timezone);
    if (!p.getProperty('SETTINGS')) p.setProperty('SETTINGS', JSON.stringify(defaultSettings_()));
    // Re-running setup upgrades an existing one-tab database without deleting its revisions.
    rebuildViews_();
    console.log('Database: '+ss.getUrl());
    return {url:ss.getUrl(),owner:email};
  });
}
function assertOwner_() {
  var owner = PropertiesService.getScriptProperties().getProperty('OWNER_EMAIL');
  var actual = Session.getActiveUser().getEmail().toLowerCase();
  if (!owner || !actual || actual !== owner) throw new Error('Access denied. Run setup in the editor with the owner account.');
  return actual;
}
function locked_(fn) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {return fn();} finally {lock.releaseLock();}
}
function doGet() {
  
  return HtmlService.createTemplateFromFile('Index').evaluate().setTitle('Ruang Dosen').addMetaTag('viewport','width=device-width, initial-scale=1');
}
function include_(name) {
  // Preserve JavaScript source; do not create an intermediate HtmlOutput.
  if (['Styles', 'Client'].indexOf(name) === -1) throw new Error('Unknown partial.');
  return HtmlService.createTemplateFromFile(name).getRawContent();
}
function sheet_() {return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID')).getSheetByName('Revisions');}
function records_() {
  var sh=sheet_(), n=sh.getLastRow();
  if(n<2) return [];
  return sh.getRange(2,3,n-1,1).getValues().map(function(row){return JSON.parse(row[0]);});
}
function latest_(records,includeDeleted) {
  var map={}; records.forEach(function(t){if(!map[t.id]||map[t.id].version<t.version)map[t.id]=t;});
  return Object.keys(map).map(function(id){return map[id];}).filter(function(t){return includeDeleted||!t.deleted;});
}
function append_(t) {
  var json=JSON.stringify(t);
  if(json.length>45000)throw new Error('The record is too long to save.');
  // Append to the authoritative log first; human-readable tabs are rebuilt afterward.
  var sh=sheet_(); sh.getRange(sh.getLastRow()+1,1,1,3).setValues([[t.id,t.version,json]]);
  SpreadsheetApp.flush(); rebuildViews_(); return t;
}
function settings_(){return JSON.parse(PropertiesService.getScriptProperties().getProperty('SETTINGS')||JSON.stringify(defaultSettings_()));}
function today_(){return Utilities.formatDate(new Date(),RD.timezone,'yyyy-MM-dd');}
function getBootstrap_() {
  var owner=PropertiesService.getScriptProperties().getProperty('OWNER_EMAIL');
  ensureViews_();
  return {owner:owner,today:today_(),timezone:RD.timezone,settings:settings_(),tasks:latest_(records_()),activities:latest_(activityRecords_()),fields:RD.fields,statuses:RD.statuses};
}
function getTaskHistory_(id) {return records_().filter(function(t){return t.id===id;}).reverse();}
function saveTask_(input, requestId) {
  
  if(!/^[a-zA-Z0-9-]{16,80}$/.test(requestId||''))throw new Error('Invalid request ID.');
  return locked_(function(){
    var records=records_(), replay=records.find(function(t){return t.requestId===requestId;});
    if(replay){if(viewsDirty_())rebuildViews_();return latest_(records).find(function(t){return t.id===replay.id;});}
    var old=input.id?latest_(records).find(function(t){return t.id===input.id;}):null;
    if(input.id&&!old)throw new Error('Task not found.');
    if(old&&old.archived)throw new Error('Restore the task before editing.');
    if(old&&old.version!==Number(input.version))throw new Error('CONFLICT: Task changed in another session. Reopen it before saving.');
    var t=normalizeTask_(input), now=new Date().toISOString();
    if(t.activityId&&!latest_(activityRecords_()).some(function(a){return a.id===t.activityId;}))throw new Error('Activity not found. Choose an existing activity or leave it unassigned.');
    var sourceEmailId=old?old.sourceEmailId:text_(input.sourceEmailId,100);
    if(sourceEmailId&&!/^[a-f0-9]+$/i.test(sourceEmailId))throw new Error('Invalid email ID.');
    if(!old&&sourceEmailId){
      var duplicate=latest_(records).find(function(x){return x.sourceEmailId===sourceEmailId;});
      if(duplicate)throw new Error('This email already has a task: '+duplicate.title);
      // Verify the source message belongs to this authenticated mailbox.
      Gmail.Users.Messages.get('me',sourceEmailId,{format:'minimal'});
    }
    Object.assign(t,{id:old?old.id:Utilities.getUuid(),version:old?old.version+1:1,createdAt:old?old.createdAt:now,updatedAt:now,
      completedAt:t.status==='Selesai'?(old&&old.status==='Selesai'?old.completedAt:now):'',archived:false,
      academicSourceId:old?old.academicSourceId||'':'',sourceEmailId:sourceEmailId||'',calendarLink:old?old.calendarLink||null:null,requestId:requestId,change:old?'Pembaruan':'Dibuat'});
    return append_(t);
  });
}
function archiveTask_(id,version,archived) {
   if(typeof archived!=='boolean')throw new Error('Invalid archive status.');
  return locked_(function(){
    var t=latest_(records_()).find(function(x){return x.id===id;});
    if(!t)throw new Error('Task not found.');
    if(t.archived===archived)return t;
    if(t.version!==Number(version))throw new Error('CONFLICT: Reopen the task.');
    if(archived&&!['Selesai','Dibatalkan'].includes(t.status))throw new Error('Only completed or cancelled tasks can be archived.');
    t=JSON.parse(JSON.stringify(t)); t.archived=archived;t.version++;t.updatedAt=new Date().toISOString();t.change=archived?'Diarsipkan':'Dipulihkan';t.requestId='';
    return append_(t);
  });
}
function saveSettings_(input) {
  return locked_(function(){
    var old=settings_();if(old.version!==Number(input.version))throw new Error('CONFLICT: Settings changed. Reopen Settings.');
    var s=normalizeSettings_(input);s.version=old.version+1;
    var json=JSON.stringify(s);if(Utilities.newBlob(json).getBytes().length>8500)throw new Error('Settings are too long. Reduce the number of keywords.');
    PropertiesService.getScriptProperties().setProperty('SETTINGS',json);rebuildViews_();return s;
  });
}

/** Logical deletion preserves revision history, but removes work from all live projections. */
function deleteTask_(id,version){return locked_(function(){
 var t=latest_(records_(),true).find(function(x){return x.id===id;});
 if(!t)throw new Error('Task not found.');if(t.deleted){if(viewsDirty_())rebuildViews_();return t;}
 if(t.version!==Number(version))throw new Error('CONFLICT: Reopen the task before deleting.');
 t.deleted=true;t.version++;t.updatedAt=new Date().toISOString();t.change='Deleted';t.requestId='';return append_(t);
});}
