/** Personal teaching and manuscript records. All public access goes through the PIN-gated api(). */
var RD_RESEARCH_STAGES=['Idea','Preparation','Writing','Editing','Ready to submit','Submitted','Under review','Revision','Accepted','Published','On hold'];
function academicSheet_(){
 var ss=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID'));
 var sh=ss.getSheetByName('AcademicRevisions')||ss.insertSheet('AcademicRevisions');
 if(!sh.getLastRow()){sh.getRange(1,1,1,3).setValues([['entityId','version','snapshotJson']]);sh.setFrozenRows(1);}return sh;
}
function academicRecords_(){
 var ss=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID')),sh=ss.getSheetByName('AcademicRevisions');
 return !sh||sh.getLastRow()<2?[]:sh.getRange(2,3,sh.getLastRow()-1,1).getValues().map(function(r){return JSON.parse(r[0]);});
}
function academicLive_(){var all=latest_(academicRecords_());return all.filter(function(x){return x.type!=='assessment'||all.some(function(c){return c.type==='course'&&c.id===x.courseId;});});}
function getAcademics_(){ensureViews_();return {records:academicLive_(),stages:RD_RESEARCH_STAGES};}
function academicDate_(v,label){v=text_(v,10);if(v&&!dateValid_(v))throw new Error('Invalid '+label+'.');return v;}
function academicLink_(v){v=text_(v,1000);if(v&&!/^https:\/\/[^\s]+$/i.test(v))throw new Error('Document links must begin with https://.');return v;}
function academicNumber_(v,min,max,label){if(v===''||v==null||typeof v==='boolean')throw new Error(label+' is required.');var n=Number(v);if(!Number.isFinite(n)||n<min||n>max)throw new Error(label+' must be between '+min+' and '+max+'.');return n;}
function academicEnum_(v,values,label){if(!values.includes(v))throw new Error('Choose a valid '+label+'.');return v;}
function normalizeAcademic_(input,old,all){
 var type=old?old.type:input.type,x={type:type,title:text_(input.title,200)};
 if(!x.title)throw new Error('Title is required.');
 if(type==='course'){
  ['code','semester','section','pic','picContact','schedule','room'].forEach(function(k){x[k]=text_(input[k],200);});
  if(!x.semester)throw new Error('Academic semester is required.');
  x.status=academicEnum_(input.status,['Planned','Active','Completed'],'class status');x.notes=text_(input.notes,4000);x.link=academicLink_(input.link);
  if(!Array.isArray(input.students)||input.students.length>150)throw new Error('Use at most 150 students per class.');
  var seen=Object.create(null),existing=(old&&old.students)||[];
  x.students=input.students.map(function(s){var nim=text_(s.nim,50),name=text_(s.name,150),email=text_(s.email,150);
   if(!nim||!name||seen[nim])throw new Error('Each student needs a unique student ID and a name.');seen[nim]=true;
   if(email&&!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email))throw new Error('Invalid student email.');
   var prev=existing.find(function(p){return p.nim===nim;});return {id:prev?prev.id:Utilities.getUuid(),nim:nim,name:name,email:email};
  });
  existing.forEach(function(s){if(!x.students.some(function(n){return n.id===s.id;})&&all.some(function(a){return a.type==='assessment'&&a.courseId===old.id&&a.scores&&a.scores[s.id]!=null;}))throw new Error('Clear this student’s scores before removing or changing their student ID: '+s.nim);});
 }else if(type==='assessment'){
  x.courseId=old?old.courseId:text_(input.courseId,100);var course=all.find(function(c){return c.id===x.courseId&&c.type==='course';});if(!course)throw new Error('Class not found.');
  x.kind=academicEnum_(input.kind,['Assignment','Quiz','Midterm','Final exam','Project','Participation'],'assessment type');
  x.due=academicDate_(input.due,'submission deadline');x.gradeDue=academicDate_(input.gradeDue,'grading deadline');
  if(x.due&&x.gradeDue&&x.gradeDue<x.due)throw new Error('Grading deadline cannot precede submission deadline.');
  x.weight=academicNumber_(input.weight,0,100,'Weight');x.maxScore=academicNumber_(input.maxScore,1,10000,'Maximum score');
  var total=all.filter(function(a){return a.type==='assessment'&&a.courseId===x.courseId&&(!old||a.id!==old.id);}).reduce(function(n,a){return n+a.weight;},x.weight);
  if(total>100.000001)throw new Error('Assessment weights exceed 100%. Reduce another component first.');
  x.instructions=text_(input.instructions,4000);x.link=academicLink_(input.link);x.scores={};
  var scores=input.scores||{};if(typeof scores!=='object'||Array.isArray(scores))throw new Error('Invalid scores.');
  Object.keys(scores).forEach(function(id){if(!course.students.some(function(s){return s.id===id;}))throw new Error('Student roster changed. Reopen the assessment.');
   var v=scores[id];if(v===null||v==='')return;x.scores[id]=academicNumber_(v,0,x.maxScore,'Score');
  });
 }else if(type==='article'){
  x.stage=academicEnum_(input.stage,RD_RESEARCH_STAGES,'article stage');
  ['journal','authors','pic','doi'].forEach(function(k){x[k]=text_(input[k],600);});
  x.due=academicDate_(input.due,'article deadline');x.next=text_(input.next,1500);x.notes=text_(input.notes,5000);x.link=academicLink_(input.link);x.journalLink=academicLink_(input.journalLink);
  if(!Array.isArray(input.sections)||input.sections.length>20)throw new Error('Use at most 20 manuscript sections.');
  x.sections=input.sections.map(function(s){if(!text_(s.title,150))throw new Error('Section title is required.');return {title:text_(s.title,150),owner:text_(s.owner,150),status:academicEnum_(s.status,['Not started','Drafting','Reviewing','Done'],'section status')};});
  if(!Array.isArray(input.submissions)||input.submissions.length>30)throw new Error('Use at most 30 submission history entries.');
  x.submissions=input.submissions.map(function(s){var item={journal:text_(s.journal,200),manuscriptId:text_(s.manuscriptId,100),submitted:academicDate_(s.submitted,'submission date'),decision:academicEnum_(s.decision,['Submitted','Under review','Minor revision','Major revision','Accepted','Rejected','Withdrawn'],'decision'),decisionDate:academicDate_(s.decisionDate,'decision date'),revisionDue:academicDate_(s.revisionDue,'revision deadline'),notes:text_(s.notes,1500)};
   if(!item.journal||!item.submitted)throw new Error('Each submission needs a journal and submission date.');
   if(item.decisionDate&&item.decisionDate<item.submitted||item.revisionDue&&item.revisionDue<(item.decisionDate||item.submitted))throw new Error('Submission history dates are out of order.');return item;
  });
 }else throw new Error('Invalid academic record type.');
 return x;
}
function appendAcademic_(x){
 x.updatedAt=new Date().toISOString();var json=JSON.stringify(x);if(json.length>42000)throw new Error('This record is too large. Shorten notes or use a smaller class.');
 var sh=academicSheet_();sh.getRange(sh.getLastRow()+1,1,1,3).setValues([[x.id,x.version,json]]);SpreadsheetApp.flush();rebuildViews_();return x;
}
function saveAcademic_(input,requestId){
 if(!/^[a-zA-Z0-9-]{16,80}$/.test(requestId||''))throw new Error('Invalid request ID.');
 return locked_(function(){
  var records=academicRecords_(),all=academicLive_(),replay=records.find(function(x){return x.requestId===requestId;});
  if(replay){var current=all.find(function(x){return x.id===replay.id;});if(!current)throw new Error('Record was deleted.');if(viewsDirty_())rebuildViews_();return current;}
  var old=input.id?all.find(function(x){return x.id===input.id;}):null;
  if(input.id&&!old)throw new Error('Record not found.');
  if(old&&old.version!==Number(input.version))throw new Error('CONFLICT: Record changed in another session. Cancel and reopen it before saving.');
  var x=normalizeAcademic_(input,old,all);Object.assign(x,{id:old?old.id:Utilities.getUuid(),version:old?old.version+1:1,createdAt:old?old.createdAt:new Date().toISOString(),requestId:requestId});return appendAcademic_(x);
 });
}
function deleteAcademic_(id,version){return locked_(function(){
 var x=latest_(academicRecords_(),true).find(function(x){return x.id===id;});if(!x)throw new Error('Record not found.');
 if(x.deleted){if(viewsDirty_())rebuildViews_();return x;}
 if(x.version!==Number(version))throw new Error('CONFLICT: Reopen the record before deleting.');
 x.deleted=true;x.version++;x.requestId='';return appendAcademic_(x);
});}
/** Blank is missing, zero is a real score. Final marks require every positive-weight component and 100% allocation. */
function academicGrades_(course,assessments){
 var total=assessments.reduce(function(n,a){return n+a.weight;},0);
 return {weight:total,rows:course.students.map(function(s){var earned=0,gradedWeight=0,missing=0;
  assessments.forEach(function(a){if(a.weight<=0)return;var score=a.scores[s.id];if(score==null){missing++;return;}earned+=score/a.maxScore*a.weight;gradedWeight+=a.weight;});
  var complete=Math.abs(total-100)<0.000001&&missing===0;
  return {student:s,earned:Math.round(earned*100)/100,gradedWeight:gradedWeight,missing:missing,final:complete?Math.round(earned*100)/100:null};
 })};
}
/** Reuses a single source activity; a stable request ID makes retry safe after a partial write. Caller holds the lock. */
function academicActivity_(source){
 var revisions=activityRecords_(),key='academic-activity-'+source.id,replay=revisions.find(function(a){return a.requestId===key;});
 if(replay){var found=latest_(revisions).find(function(a){return a.id===replay.id;});if(!found)throw new Error('Linked activity is no longer available.');return found;}
 var now=new Date().toISOString(),a=normalizeActivity_({title:source.title,description:(source.type==='course'?'Education class: ':'Research article: ')+source.title,field:source.type==='course'?'Pendidikan':'Penelitian',status:'Belum Dimulai',due:source.due||''});
 Object.assign(a,{id:Utilities.getUuid(),version:1,createdAt:now,updatedAt:now,requestId:key,academicSourceId:source.id});
 var sh=ensureActivitySheet_();sh.getRange(sh.getLastRow()+1,1,1,3).setValues([[a.id,a.version,JSON.stringify(a)]]);SpreadsheetApp.flush();return a;
}
function createAcademicTask_(id,input,requestId){
 if(!/^[a-zA-Z0-9-]{16,80}$/.test(requestId||''))throw new Error('Invalid request ID.');
 return locked_(function(){
  var all=academicLive_(),source=all.find(function(x){return x.id===id;});if(!source)throw new Error('Source record not found.');
  var records=records_(),replay=records.find(function(t){return t.requestId===requestId;});
  if(replay){if(replay.academicSourceId!==id)throw new Error('Request ID belongs to another record.');var saved=latest_(records).find(function(t){return t.id===replay.id;});if(!saved)throw new Error('The linked task was deleted. Start a new to-do instead.');if(viewsDirty_())rebuildViews_();return saved;}
  if(source.version!==Number(input.sourceVersion))throw new Error('CONFLICT: Source changed. Reopen it before creating a task.');
  var parent=source.type==='assessment'?all.find(function(x){return x.id===source.courseId;}):source;
  var t=normalizeTask_({title:input.title,next:input.next,description:'From '+(source.type==='article'?'Research':'Education')+': '+source.title,pic:settings_().name||'Joni Prayogi',field:parent.type==='course'?'Pendidikan':'Penelitian',status:'Belum Dimulai',priority:'Sedang',progress:0,due:input.due,remainingMinutes:input.minutes,checklist:[],links:[]});
  var a=academicActivity_(parent),now=new Date().toISOString();Object.assign(t,{activityId:a.id,id:Utilities.getUuid(),version:1,createdAt:now,updatedAt:now,completedAt:'',archived:false,sourceEmailId:'',calendarLink:null,requestId:requestId,change:'Dibuat',academicSourceId:source.id});return append_(t);
 });
}
function academicViews_(ss){
 var all=academicLive_(),courses=all.filter(function(x){return x.type==='course';}),assessments=all.filter(function(x){return x.type==='assessment';}),articles=all.filter(function(x){return x.type==='article';}),students=[],grades=[],submissions=[];
 writeView_(ss,'Classes',courses.map(function(c){return [c.id,c.title,c.code,c.semester,c.section,c.status,c.pic,c.picContact,c.schedule,c.room,c.link,c.notes];}));
 courses.forEach(function(c){c.students.forEach(function(s){students.push([c.id,c.title,s.id,s.nim,s.name,s.email]);});var list=assessments.filter(function(a){return a.courseId===c.id;});academicGrades_(c,list).rows.forEach(function(r){grades.push([c.id,r.student.nim,r.student.name,r.earned,r.gradedWeight,list.reduce(function(n,a){return n+a.weight;},0),r.missing,r.final==null?'Incomplete':r.final]);});});
 writeView_(ss,'Students',students);writeView_(ss,'GradeSummary',grades);
 writeView_(ss,'Assessments',assessments.map(function(a){return [a.id,a.courseId,a.title,a.kind,a.due,a.gradeDue,a.weight,a.maxScore,a.instructions,a.link];}));
 var scores=[];assessments.forEach(function(a){var c=courses.find(function(c){return c.id===a.courseId;});c.students.forEach(function(s){scores.push([a.id,c.id,s.nim,s.name,a.scores[s.id]==null?'':a.scores[s.id],a.maxScore,a.weight]);});});writeView_(ss,'Scores',scores);
 writeView_(ss,'Articles',articles.map(function(a){a.submissions.forEach(function(s){submissions.push([a.id,s.journal,s.manuscriptId,s.submitted,s.decision,s.decisionDate,s.revisionDue,s.notes]);});return [a.id,a.title,a.stage,a.authors,a.pic,a.journal,a.due,a.next,a.link,a.journalLink,a.doi,a.notes];}));
 writeView_(ss,'Submissions',submissions);
}

function academicGradingQueue_(courses,assessments,today){
 var rows=[];courses.forEach(function(c){assessments.filter(function(a){return a.courseId===c.id;}).forEach(function(a){
  var missing=c.students.filter(function(s){return a.scores[s.id]==null;}).length;
  if(missing)rows.push({assessmentId:a.id,courseId:c.id,title:a.title,courseTitle:c.title,missing:missing,due:a.gradeDue||'',overdue:!!a.gradeDue&&a.gradeDue<today});
 });});
 rows.sort(function(a,b){return (a.due||'9999').localeCompare(b.due||'9999')||a.title.localeCompare(b.title);});
 return {rows:rows,assessments:rows.length,missing:rows.reduce(function(n,r){return n+r.missing;},0),overdue:rows.filter(function(r){return r.overdue;}).length};
}
