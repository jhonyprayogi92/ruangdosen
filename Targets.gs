/** Template plans are suggestions, not verified university requirements. */
function targetRecords_(){
  var ss=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID')),sh=ss.getSheetByName('TargetRevisions');
  if(!sh||sh.getLastRow()<2)return [];
  return sh.getRange(2,3,sh.getLastRow()-1,1).getValues().map(function(r){return JSON.parse(r[0]);});
}
function appendTarget_(t){
  var ss=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID')),sh=ss.getSheetByName('TargetRevisions')||ss.insertSheet('TargetRevisions');
  if(!sh.getLastRow()){sh.getRange(1,1,1,3).setValues([['entityId','version','snapshotJson']]);sh.setFrozenRows(1);}
  t.updatedAt=new Date().toISOString();
  sh.getRange(sh.getLastRow()+1,1,1,3).setValues([[t.id,t.version,JSON.stringify(t)]]);SpreadsheetApp.flush();rebuildViews_();return t;
}
function targetInput_(input){
  var t={title:text_(input.title,200),purpose:text_(input.purpose,2000),kind:text_(input.kind,30),start:text_(input.start,10),due:text_(input.due,10)};
  if(!t.title)throw new Error('Target title is required.');
  if(!['Doctoral study','Research publication','Custom target'].includes(t.kind))throw new Error('Choose a valid template.');
  if(!dateValid_(t.start)||!dateValid_(t.due)||t.start>=t.due)throw new Error('Target deadline must be after its start date.');
  return t;
}
function generateTargetPlan_(input){
  var t=targetInput_(input),groups=t.kind==='Doctoral study'?[
    ['Program & supervisor shortlist','Compare programs, entry requirements and official application dates','Shortlist supervisors and research fit'],
    ['Research proposal','Map the research gap and draft a research question','Draft the proposal and seek academic feedback'],
    ['Application documents','Check language requirements and plan any required test','Prepare CV, transcripts, certificates and references'],
    ['Funding & study arrangements','Compare funding requirements and prepare a budget','Confirm employment leave, family and study arrangements'],
    ['Application & interview','Verify official deadlines and submit the application','Prepare for interviews and track admission decisions']
  ]:t.kind==='Research publication'?[
    ['Research design','Define the research question and expected contribution','Review literature and confirm methods and ethics needs'],
    ['Data & analysis','Prepare data and document analysis steps','Check results and obtain co-author feedback'],
    ['Writing & submission','Draft the manuscript and review journal requirements','Revise the manuscript and submit to the selected journal']
  ]:[['Define the outcome','Specify success criteria and constraints','List requirements, resources and risks'],['Prepare & execute','Prepare the resources and agree the next steps','Complete the main deliverable'],['Review & finish','Review results against success criteria','Resolve gaps and record completion evidence']];
  var days=Math.round((Date.parse(t.due+'T00:00:00Z')-Date.parse(t.start+'T00:00:00Z'))/86400000);
  t.stages=groups.map(function(g,i){var stageStart=addDays_(t.start,Math.floor(days*i/groups.length)),stageDue=addDays_(t.start,Math.floor(days*(i+1)/groups.length));return {title:g[0],start:stageStart,due:stageDue,tasks:g.slice(1).map(function(title,j){return {title:title,next:'Review requirements and record the next concrete action.',due:addDays_(stageStart,Math.floor((Date.parse(stageDue)-Date.parse(stageStart))/86400000*(j+1)/2)),minutes:120};})};});
  return t;
}
function normalizeTarget_(input){
  var t=targetInput_(input);
  if(!Array.isArray(input.stages)||!input.stages.length||input.stages.length>8)throw new Error('Choose 1–8 milestones.');
  t.generator=input.generator==='AI'?'AI':'Template';t.context=text_(input.context,3000);
  t.stages=input.stages.map(function(s){
    if(!text_(s.title,200)||!dateValid_(s.start)||!dateValid_(s.due)||s.start<t.start||s.due>t.due||s.start>s.due)throw new Error('Milestone dates must fit inside the target period.');
    if(!Array.isArray(s.tasks)||!s.tasks.length||s.tasks.length>6)throw new Error('Each milestone needs 1–6 tasks.');
    return {title:text_(s.title,200),start:s.start,due:s.due,tasks:s.tasks.map(function(x){var minutes=Number(x.minutes);if(!text_(x.title,200)||!dateValid_(x.due)||x.due<s.start||x.due>s.due||!Number.isInteger(minutes)||minutes<1||minutes>60000)throw new Error('Task deadline must fit its milestone; effort must be 1–60,000 minutes.');return {title:text_(x.title,200),next:text_(x.next,1000),due:x.due,minutes:minutes};})};
  });
  if(JSON.stringify(t).length>40000)throw new Error('Plan is too long. Shorten the descriptions.');
  return t;
}
function saveTarget_(input,requestId){
  if(!/^[a-zA-Z0-9-]{16,80}$/.test(requestId||''))throw new Error('Invalid request ID.');
  return locked_(function(){var all=latest_(targetRecords_()),old=all.find(function(t){return t.requestId===requestId;});if(old){if(viewsDirty_())rebuildViews_();return old;}
    var t=normalizeTarget_(input);Object.assign(t,{id:Utilities.getUuid(),version:1,status:'Planned',requestId:requestId,createdAt:new Date().toISOString(),activityIds:[]});return appendTarget_(t);
  });
}
function getTargets_(){return latest_(targetRecords_());}
/** Per-child idempotency permits retry after a partial failure without duplicate work. */
function activateTarget_(id){
  var t=locked_(function(){var t=latest_(targetRecords_()).find(function(x){return x.id===id;});if(!t)throw new Error('Target not found.');if(t.status==='Planned'){t.status='Activating';t.version++;appendTarget_(t);}return t;});
  if(t.status==='Active')return t;
  var ids=(t.activityIds||[]).slice(),i=t.stageCursor||0,s=t.stages[i];
  (function(){
    var a=saveActivity_({title:s.title,description:'Target: '+t.title+'\n'+t.purpose,field:t.kind==='Research publication'?'Penelitian':t.kind==='Doctoral study'?'Pendidikan':'Lain-lain',status:'Belum Dimulai',start:s.start,due:s.due},t.id+'-activity-'+i);ids[i]=a.id;
    s.tasks.forEach(function(x,j){saveTask_({title:x.title,description:'Target: '+t.title,activityId:a.id,pic:settings_().name||'Joni Prayogi',field:a.field,status:'Belum Dimulai',priority:'Sedang',progress:0,start:s.start,due:x.due,next:x.next,remainingMinutes:x.minutes,checklist:[],links:[]},t.id+'-task-'+i+'-'+j);});
  })();
  return locked_(function(){var current=latest_(targetRecords_()).find(function(x){return x.id===id;});if(current.status==='Active'||(current.stageCursor||0)>i)return current;current.stageCursor=i+1;current.status=current.stageCursor===current.stages.length?'Active':'Activating';current.activityIds=ids;current.version++;return appendTarget_(current);});
}

function updateTarget_(input,requestId){
 if(!/^[a-zA-Z0-9-]{16,80}$/.test(requestId||''))throw new Error('Invalid request ID.');
 return locked_(function(){
 var records=targetRecords_(),t=latest_(records).find(function(x){return x.id===input.id;});
 if(!t)throw new Error('Target not found.');
 if(records.some(function(x){return x.id===t.id&&x.editRequestId===requestId;})){if(viewsDirty_())rebuildViews_();return t;}
 if(t.version!==Number(input.version))throw new Error('CONFLICT: Reopen the target before saving.');
 if(t.status==='Activating')throw new Error('Resume creating work before editing this target.');
 var changes=t.status==='Planned'?normalizeTarget_(input):targetInput_(input);
 Object.assign(t,changes);t.version++;t.editRequestId=requestId;return appendTarget_(t);
 });
}
function deleteTarget_(id,version){return locked_(function(){
 var t=latest_(targetRecords_(),true).find(function(x){return x.id===id;});
 if(!t)throw new Error('Target not found.');if(t.deleted){if(viewsDirty_())rebuildViews_();return t;}
 if(t.version!==Number(version))throw new Error('CONFLICT: Reopen the target before deleting.');
 if(t.status==='Activating')throw new Error('Resume creating work before deleting this target.');
 t.deleted=true;t.version++;return appendTarget_(t);
});}
