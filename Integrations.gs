/** Google integrations. Gmail changes only when the user explicitly archives a message. */
function decodeGmailText_(data) {
  if (typeof data !== 'string') return {text:'',failed:true};
  var clean=data.replace(/\s/g,'');
  if (!/^[A-Za-z0-9_\-+/]*={0,2}$/.test(clean)) return {text:'',failed:true};
  var padded=clean+'='.repeat((4-clean.length%4)%4);
  try {
    return {text:Utilities.newBlob(Utilities.base64DecodeWebSafe(padded)).getDataAsString('UTF-8'),failed:false};
  } catch (webSafeError) {
    try {
      // Some messages contain standard Base64 rather than URL-safe Base64.
      var standard=padded.replace(/-/g,'+').replace(/_/g,'/');
      return {text:Utilities.newBlob(Utilities.base64Decode(standard)).getDataAsString('UTF-8'),failed:false};
    } catch (standardError) {
      return {text:'',failed:true};
    }
  }
}
function plainBody_(payload) {
  if (!payload) return {text:'',failed:false};
  if (payload.mimeType==='text/plain' && payload.body && payload.body.data) return decodeGmailText_(payload.body.data);
  var parts=(payload.parts||[]).map(plainBody_);
  return {text:parts.map(function(p){return p.text;}).filter(Boolean).join('\n'),
    failed:parts.some(function(p){return p.failed;})};
}
function readMail_(id) {
  var raw=Gmail.Users.Messages.get('me',id,{format:'full'}), headers={};
  var payload=raw.payload||{}, decoded=plainBody_(payload);
  (payload.headers||[]).forEach(function(h){headers[h.name.toLowerCase()]=h.value;});
  return {id:raw.id,threadId:raw.threadId,subject:headers.subject||'(No subject)',from:headers.from||'',
    receivedAt:new Date(Number(raw.internalDate)).toISOString(),labels:raw.labelIds||[],
    body:(decoded.text||raw.snippet||'').slice(0,30000),snippet:raw.snippet||'',bodyDecodeFailed:decoded.failed};
}
function getPriorityEmails_(pageToken) {
  var s=settings_(), q=gmailQuery_(s);
  if(!q)return {messages:[],nextPageToken:'',syncedAt:new Date().toISOString(),scanned:0,skipped:0,decodeFallbacks:0};
  var params={q:q,maxResults:25};if(pageToken)params.pageToken=text_(pageToken,1000);
  var result=Gmail.Users.Messages.list('me',params), output=[], skipped=0, decodeFallbacks=0;
  (result.messages||[]).forEach(function(ref){
    try {
      var m=classifyMail_(readMail_(ref.id),s,today_());
      if(m.bodyDecodeFailed) decodeFallbacks++;
      // Gmail search is approximate; verify exact local rules on each message.
      if(m.topics.length){delete m.body;output.push(m);}
    } catch (error) {
      // One broken/unavailable message must not hide the entire priority inbox.
      skipped++;
      console.warn('Could not read Gmail message '+String(ref.id).slice(0,30)+': '+String(error));
    }
  });
  output.sort(function(a,b){return Number(b.urgent)-Number(a.urgent)||(a.suggestedDue||'9999').localeCompare(b.suggestedDue||'9999')||b.receivedAt.localeCompare(a.receivedAt);});
  return {messages:output,nextPageToken:result.nextPageToken||'',syncedAt:new Date().toISOString(),scanned:(result.messages||[]).length,skipped:skipped,decodeFallbacks:decodeFallbacks};
}
function getEmailDetail_(id) {
  if(!/^[a-f0-9]+$/i.test(id))throw new Error('Invalid email ID.');
  return classifyMail_(readMail_(id),settings_(),today_());
}
function archivePriorityEmail_(id) {
  
  if(!/^[a-f0-9]+$/i.test(id||''))throw new Error('Invalid email ID.');
  var message=Gmail.Users.Messages.get('me',id,{format:'minimal'});
  if(!message.threadId)throw new Error('Gmail conversation not found.');
  // Archive the whole conversation so sibling messages do not reappear after refresh.
  // Only INBOX is removed; labels, stars, read state, and related work remain intact.
  Gmail.Users.Threads.modify({removeLabelIds:['INBOX']},'me',message.threadId);
  return {id:id,threadId:message.threadId,archived:true};
}
function getCalendarMonth_(month) {
  
  if(!/^20\d{2}-(0[1-9]|1[0-2])$/.test(month))throw new Error('Invalid month.');
  var start=month+'-01', d=new Date(start+'T00:00:00Z');d.setUTCMonth(d.getUTCMonth()+1);
  var end=d.toISOString().slice(0,10), all=[], token, pages=0;
  do {
    var args={timeMin:start+'T00:00:00+07:00',timeMax:end+'T00:00:00+07:00',singleEvents:true,orderBy:'startTime',maxResults:250,timeZone:RD.timezone};
    if(token)args.pageToken=token;
    var result=Calendar.Events.list(settings_().calendarId,args);
    (result.items||[]).forEach(function(e){
      if(e.status==='cancelled')return;
      all.push({id:e.id,title:e.summary||'(Untitled)',start:e.start.date||e.start.dateTime,end:e.end.date||e.end.dateTime,
        allDay:!!e.start.date,location:e.location||'',url:e.htmlLink||'',taskId:e.extendedProperties&&e.extendedProperties.private?e.extendedProperties.private.ruangDosenTask||'':''});
    });
    token=result.nextPageToken; pages++;
  }while(token&&pages<8);
  return {events:all,syncedAt:new Date().toISOString(),truncated:!!token,calendarId:settings_().calendarId};
}
function exportTaskToCalendar_(id, version) {
  return locked_(function(){
    var t=latest_(records_()).find(function(x){return x.id===id;});
    if(!t||t.archived)throw new Error('Task is unavailable.');
    if(t.version!==Number(version))throw new Error('CONFLICT: Reopen the task before syncing.');
    if(!t.due)throw new Error('Set a deadline first.');
    var calendarId=t.calendarLink?t.calendarLink.calendarId:settings_().calendarId;
    var eventId=t.calendarLink?t.calendarLink.eventId:'rd'+t.id.replace(/-/g,'');
    var resource={summary:'['+t.status+'] '+t.title,start:{date:t.due},end:{date:addDays_(t.due,1)},
      description:'Ruang Dosen\nBidang: '+t.field+'\nPIC: '+t.pic+'\nProgres: '+t.progress+'%\nTindak lanjut: '+t.next,
      extendedProperties:{private:{ruangDosenTask:t.id}}};
    var existing=null;
    try {existing=Calendar.Events.get(calendarId,eventId);} catch(e) {
      if(!/not found|404/i.test(String(e)))throw e;
    }
    if(existing){
      if(existing.status==='cancelled')throw new Error('This event was deleted in Google Calendar. Restore it before syncing again.');
      if(!existing.extendedProperties||!existing.extendedProperties.private||existing.extendedProperties.private.ruangDosenTask!==t.id)throw new Error('Calendar event does not belong to this task.');
      existing=Calendar.Events.patch(resource,calendarId,eventId,{sendUpdates:'none'});
    }else{
      resource.id=eventId;
      existing=Calendar.Events.insert(resource,calendarId,{sendUpdates:'none'});
    }
    // Deterministic event IDs make retries safe if the Sheet write fails after insertion.
    t=JSON.parse(JSON.stringify(t));t.calendarLink={calendarId:calendarId,eventId:eventId,url:existing.htmlLink||'',syncedAt:new Date().toISOString()};
    t.version++;t.updatedAt=new Date().toISOString();t.change='Tenggat dikirim ke Google Calendar';t.requestId='';
    return append_(t);
  });
}
/** Half-open date interval [start, end), up to 42 days. Includes events that overlap. */
function getCalendarRange_(start,end){
  if(!dateValid_(start)||!dateValid_(end)||start>=end||(Date.parse(end)-Date.parse(start))/86400000>42)throw new Error('Invalid calendar range. Choose up to 42 days.');
  var all=[],token,pages=0;
  do{
    var args={timeMin:start+'T00:00:00+07:00',timeMax:end+'T00:00:00+07:00',singleEvents:true,orderBy:'startTime',maxResults:250,timeZone:RD.timezone};
    if(token)args.pageToken=token;
    var result=Calendar.Events.list(settings_().calendarId,args);
    (result.items||[]).forEach(function(e){if(e.status==='cancelled')return;
      var tags=e.extendedProperties&&e.extendedProperties.private||{};
      all.push({id:e.id,title:e.summary||'(Untitled)',start:e.start.date||e.start.dateTime,end:e.end.date||e.end.dateTime,allDay:!!e.start.date,location:e.location||'',url:e.htmlLink||'',taskId:tags.ruangDosenTask||'',focusTaskId:tags.ruangDosenFocus||''});
    });token=result.nextPageToken;pages++;
  }while(token&&pages<8);
  return {events:all,start:start,end:end,truncated:!!token,syncedAt:new Date().toISOString(),calendarId:settings_().calendarId};
}
