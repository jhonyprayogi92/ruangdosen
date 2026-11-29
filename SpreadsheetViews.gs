/** Human-readable spreadsheet tabs. Revisions remains the authoritative audit log. */
var RD_VIEW_HEADERS = {
 'Classes':['ID','Class','Code','Semester','Section','Status','PIC','PIC contact','Schedule','Room','LMS URL','Notes'],
 'Students':['Class ID','Class','Student record ID','Student ID','Name','Email'],
 'Assessments':['ID','Class ID','Title','Type','Student deadline','Grading deadline','Weight (%)','Max raw score','Instructions','URL'],
 'Scores':['Assessment ID','Class ID','Student ID','Name','Raw score','Max raw score','Weight (%)'],
 'GradeSummary':['Class ID','Student ID','Name','Weighted points / 100','Graded weight (%)','Allocated weight (%)','Missing components','Final / 100'],
 'Articles':['ID','Title','Stage','Authors','PIC','Journal','Next deadline','Next action','Manuscript URL','Journal URL','DOI','Notes'],
 'Submissions':['Article ID','Journal','Manuscript ID','Submitted','Decision','Decision date','Revision deadline','Notes'],
  'Targets':['ID','Title','Purpose','Template','Start','Deadline','Status','Activities','Created','Updated'],
  'TargetPlan':['Target ID','Milestone','Start','Milestone deadline','Task','Task deadline','Effort (minutes)','Next action','Activity ID'],
  'Activities': ['ID','Version','Title','Description','Area','Status','Start date','Due date','Active to-dos','Completed to-dos','Progress (%)','Created','Updated'],
  'Pekerjaan': ['ID','Versi','Judul','Deskripsi','Bidang','PIC','Prioritas','Status','Progres (%)','Tanggal mulai','Tenggat','Periode akademik','Kendala aktif','Tindak lanjut terbaru','Target tindak lanjut','Catatan terakhir','Alasan pembatalan','Diarsipkan','Dibuat pada','Diperbarui pada','Selesai pada','ID email sumber','ID kalender','ID acara kalender','URL acara kalender','Terakhir sinkron kalender','Remaining effort (minutes)','Waiting for','Waiting since','Follow-up date','Activity ID','Activity title'],
  'Riwayat': ['ID pekerjaan','Versi','Waktu perubahan','Jenis perubahan','Judul','Status','Progres (%)','Bidang','PIC','Kendala','Tindak lanjut','Catatan','Alasan pembatalan','Diarsipkan'],
  'Checklist': ['ID pekerjaan','Judul pekerjaan','Urutan','Langkah','Selesai'],
  'Dokumen': ['ID pekerjaan','Judul pekerjaan','Urutan','Nama dokumen','URL'],
  'PIC': ['Nama PIC','Jumlah pekerjaan aktif','Jumlah pekerjaan selesai','Jumlah pekerjaan diarsipkan'],
  'AturanEmail': ['Nama topik','Aktif','Kata kunci (dipisah koma)','Pengirim/domain'],
  'Pengaturan': ['Pengaturan','Nilai']
};
function viewCell_(value) {
  if (value === null || value === undefined) return '';
  if (typeof value === 'boolean' || typeof value === 'number') return value;
  var s=String(value);
  // A spreadsheet projection must not execute formulas supplied through a title or email.
  return /^[=+\-@]/.test(s) ? "'"+s : s;
}
function viewRow_(values) {return values.map(viewCell_);}
function writeView_(ss, name, rows) {
  var sh=ss.getSheetByName(name)||ss.insertSheet(name), headers=RD_VIEW_HEADERS[name];
  if (sh.getMaxColumns()<headers.length) sh.insertColumnsAfter(sh.getMaxColumns(),headers.length-sh.getMaxColumns());
  if (sh.getMaxRows()<rows.length+1) sh.insertRowsAfter(sh.getMaxRows(),rows.length+1-sh.getMaxRows());
  sh.clearContents();
  // Plain-text cells preserve untrusted titles and email fields as data.
  sh.getRange(1,1,Math.max(rows.length+1,1),headers.length).setNumberFormat('@');
  sh.getRange(1,1,1,headers.length).setValues([headers]);
  sh.setFrozenRows(1);
  if (rows.length) sh.getRange(2,1,rows.length,headers.length).setValues(rows.map(viewRow_));
}
function viewsDirty_() {
  var p=PropertiesService.getScriptProperties(), ss=SpreadsheetApp.openById(p.getProperty('SPREADSHEET_ID'));
  var revisionCount=String(sheet_().getLastRow()-1), settingsVersion=String(settings_().version);
  return p.getProperty('VIEW_SCHEMA')!=='5' || p.getProperty('VIEWS_ACADEMIC_COUNT')!==String(academicRecords_().length) || p.getProperty('VIEWS_TARGET_COUNT')!==String(targetRecords_().length) || p.getProperty('VIEWS_ACTIVITY_COUNT')!==String(activityRecords_().length) || p.getProperty('VIEWS_REVISION_COUNT')!==revisionCount || p.getProperty('VIEWS_SETTINGS_VERSION')!==settingsVersion || Object.keys(RD_VIEW_HEADERS).some(function(n){return !ss.getSheetByName(n);});
}
function ensureViews_() {
  if (viewsDirty_()) locked_(function(){if(viewsDirty_())rebuildViews_();});
}
function rebuildViews_() {
  ensureActivitySheet_();
  var p=PropertiesService.getScriptProperties(), ss=SpreadsheetApp.openById(p.getProperty('SPREADSHEET_ID'));
  var revisions=records_(), tasks=latest_(revisions), settings=settings_(), activityRevisions=activityRecords_(), activities=latest_(activityRevisions), activityMap={};
  activities.forEach(function(a){activityMap[a.id]=a.title;});
  var taskRows=tasks.map(function(t){var c=t.calendarLink||{};return [t.id,t.version,t.title,t.description,t.field,t.pic,t.priority,t.status,t.progress,t.start,t.due,t.period,t.issue,t.next,t.target,t.note,t.cancelReason,t.archived,t.createdAt,t.updatedAt,t.completedAt,t.sourceEmailId,c.calendarId,c.eventId,c.url,c.syncedAt,t.remainingMinutes==null?60:t.remainingMinutes,t.waitingFor,t.waitingSince,t.followUpDate,t.activityId||'',activityMap[t.activityId]||''];});
  var historyRows=revisions.map(function(t){return [t.id,t.version,t.updatedAt,t.change,t.title,t.status,t.progress,t.field,t.pic,t.issue,t.next,t.note,t.cancelReason,t.archived];});
  var checklistRows=[], documentRows=[], picMap={};
  tasks.forEach(function(t){
    (t.checklist||[]).forEach(function(c,i){checklistRows.push([t.id,t.title,i+1,c.text,c.done]);});
    (t.links||[]).forEach(function(d,i){documentRows.push([t.id,t.title,i+1,d.title,d.url]);});
    var name=t.pic||'(Tanpa PIC)', stat=picMap[name]||(picMap[name]=[name,0,0,0]);
    if(t.archived)stat[3]++;else if(t.status==='Selesai')stat[2]++;else if(t.status!=='Dibatalkan')stat[1]++;
  });
  var picRows=Object.keys(picMap).sort().map(function(name){return picMap[name];});
  var ruleRows=settings.rules.map(function(r){return [r.name,r.enabled,r.words,r.sender];});
  var settingsRows=[['Nama dosen',settings.name],['ID kalender',settings.calendarId],['Rentang email (hari)',settings.lookbackDays],['Batas mendesak (hari)',settings.urgentDays],['Email penting/berbintang dianggap mendesak',settings.importantIsUrgent],['Zona waktu',RD.timezone],['Versi pengaturan',settings.version],['Work starts (hour)',settings.workStart==null?9:settings.workStart],['Work ends (hour)',settings.workEnd==null?17:settings.workEnd],['Focus duration (minutes)',settings.focusMinutes||60],['Work days (0=Sunday)',(settings.workDays||[1,2,3,4,5]).join(',')]];
  writeView_(ss,'Pekerjaan',taskRows);writeView_(ss,'Riwayat',historyRows);writeView_(ss,'Checklist',checklistRows);
  writeView_(ss,'Dokumen',documentRows);writeView_(ss,'PIC',picRows);writeView_(ss,'AturanEmail',ruleRows);writeView_(ss,'Pengaturan',settingsRows);
  writeView_(ss,'Activities',activities.map(function(a){
    var linked=tasks.filter(function(t){return t.activityId===a.id&&!t.archived&&t.status!=='Dibatalkan';});
    return [a.id,a.version,a.title,a.description,a.field,a.status,a.start,a.due,linked.filter(function(t){return t.status!=='Selesai';}).length,linked.filter(function(t){return t.status==='Selesai';}).length,linked.length?Math.round(linked.reduce(function(n,t){return n+t.progress;},0)/linked.length):0,a.createdAt,a.updatedAt];
  }));
  var targets=latest_(targetRecords_()),planRows=[];
  writeView_(ss,'Targets',targets.map(function(t){return [t.id,t.title,t.purpose,t.kind,t.start,t.due,t.status,(t.activityIds||[]).join(', '),t.createdAt,t.updatedAt];}));
  targets.forEach(function(t){t.stages.forEach(function(s,i){s.tasks.forEach(function(x){planRows.push([t.id,s.title,s.start,s.due,x.title,x.due,x.minutes,x.next,(t.activityIds||[])[i]||'']);});});});
  writeView_(ss,'TargetPlan',planRows);
  academicViews_(ss);
  SpreadsheetApp.flush();
  // Set the marker only after every tab is successfully rebuilt. A later read repairs a partial projection.
  p.setProperty('VIEW_SCHEMA','5');
  p.setProperty('VIEWS_ACADEMIC_COUNT',String(academicRecords_().length));
  p.setProperty('VIEWS_TARGET_COUNT',String(targetRecords_().length));
  p.setProperty('VIEWS_ACTIVITY_COUNT',String(activityRevisions.length));
  p.setProperty('VIEWS_REVISION_COUNT',String(sheet_().getLastRow()-1));
  p.setProperty('VIEWS_SETTINGS_VERSION',String(settings.version));
}
