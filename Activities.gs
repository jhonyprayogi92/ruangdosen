function ensureActivitySheet_(){
  var ss=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID'));
  var sh=ss.getSheetByName('ActivityRevisions')||ss.insertSheet('ActivityRevisions');
  if(!sh.getLastRow()){sh.getRange(1,1,1,3).setValues([['entityId','version','snapshotJson']]);sh.setFrozenRows(1);}
  return sh;
}
/** Activity revisions are separate from task revisions; existing tasks stay intact. */
function activityRecords_(){
  var ss=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID')),sh=ss.getSheetByName('ActivityRevisions');
  if(!sh||sh.getLastRow()<2)return [];
  return sh.getRange(2,3,sh.getLastRow()-1,1).getValues().map(function(r){return JSON.parse(r[0]);});
}
function normalizeActivity_(input){
  var a={title:text_(input.title,200),description:text_(input.description,5000),field:text_(input.field,50),status:text_(input.status,50),start:text_(input.start,10),due:text_(input.due,10)};
  if(!a.title)throw new Error('Activity title is required.');
  if(!RD.fields.includes(a.field)||!RD.statuses.includes(a.status))throw new Error('Invalid activity area or status.');
  if((a.start&&!dateValid_(a.start))||(a.due&&!dateValid_(a.due)))throw new Error('Invalid activity date.');
  if(a.start&&a.due&&a.start>a.due)throw new Error('Activity deadline cannot precede its start date.');
  return a;
}
function saveActivity_(input,requestId){
  if(!/^[a-zA-Z0-9-]{16,80}$/.test(requestId||''))throw new Error('Invalid request ID.');
  return locked_(function(){
    var revisions=activityRecords_(),all=latest_(revisions),replay=revisions.find(function(a){return a.requestId===requestId;});
    if(replay){if(viewsDirty_())rebuildViews_();return all.find(function(a){return a.id===replay.id;});}
    var old=input.id?all.find(function(a){return a.id===input.id;}):null;
    if(input.id&&!old)throw new Error('Activity not found.');
    if(old&&old.version!==Number(input.version))throw new Error('CONFLICT: Activity changed. Reopen Activities before saving.');
    var a=normalizeActivity_(input),now=new Date().toISOString();
    Object.assign(a,{academicSourceId:old?old.academicSourceId||'':'',id:old?old.id:Utilities.getUuid(),version:old?old.version+1:1,createdAt:old?old.createdAt:now,updatedAt:now,requestId:requestId});
    var sh=ensureActivitySheet_();
    sh.getRange(sh.getLastRow()+1,1,1,3).setValues([[a.id,a.version,JSON.stringify(a)]]);
    SpreadsheetApp.flush();rebuildViews_();return a;
  });
}

function getActivities_(){return latest_(activityRecords_());}
