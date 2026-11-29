/** Explainable ranking and a conservative seven-day planner. No AI service. */
function openTask_(t){return !t.archived&&!['Selesai','Dibatalkan'].includes(t.status);}
function rankTask_(t,today) {
  var score={Tinggi:30,Sedang:15,Rendah:5}[t.priority]||0,reasons=[];
  if(t.priority==='Tinggi')reasons.push('High impact');
  if(t.due){var days=Math.round((new Date(t.due+'T00:00:00Z')-new Date(today+'T00:00:00Z'))/86400000);
    if(days<0){score+=100;reasons.push('Overdue');}else if(days<=2){score+=65;reasons.push('Due within 2 days');}else if(days<=7){score+=35;reasons.push('Due this week');}}
  if(t.status==='Terhambat'){score+=20;reasons.push('Needs unblocking');}
  if(t.status==='Menunggu'&&t.followUpDate&&t.followUpDate<=today){score+=45;reasons.push('Follow-up is due');}
  if(t.remainingMinutes>0&&t.remainingMinutes<=30){score+=10;reasons.push('Quick action');}
  return {score:score,reasons:reasons.length?reasons:['Regular priority']};
}
function calendarRange_(start,end) {
  var events=[],token,pages=0;
  do{
    var opts={timeMin:start,timeMax:end,singleEvents:true,orderBy:'startTime',maxResults:250,timeZone:RD.timezone};
    if(token)opts.pageToken=token;
    var result=Calendar.Events.list(settings_().calendarId,opts);
    (result.items||[]).forEach(function(e){
      if(e.status==='cancelled'||e.transparency==='transparent'||(e.attendees||[]).some(function(a){return a.self&&a.responseStatus==='declined';}))return;
      events.push(e);
    });token=result.nextPageToken;pages++;
  }while(token&&pages<12);
  if(token)throw new Error('Calendar is too large for a reliable plan. No plan was generated.');
  return events;
}
function eventBounds_(e){return {start:Date.parse(e.start.dateTime||(e.start.date+'T00:00:00+07:00')),end:Date.parse(e.end.dateTime||(e.end.date+'T00:00:00+07:00'))};}
function freeSlots_(today,s,events,now) {
  var busy=events.map(eventBounds_).sort(function(a,b){return a.start-b.start;}),out=[];
  for(var i=0;i<7;i++){
    var day=addDays_(today,i),weekday=new Date(day+'T00:00:00Z').getUTCDay();
    if(!s.workDays.includes(weekday))continue;
    var midnight=Date.parse(day+'T00:00:00+07:00'),start=Math.max(midnight+s.workStart*3600000,Math.ceil(now/900000)*900000),end=midnight+s.workEnd*3600000,cursor=start;
    busy.forEach(function(b){if(b.end<=cursor||b.start>=end)return;if(b.start>cursor)out.push({start:cursor,end:Math.min(b.start,end)});cursor=Math.max(cursor,b.end);});
    if(cursor<end)out.push({start:cursor,end:end});
  }
  return out.filter(function(x){return x.end-x.start>=15*60000;});
}
function planTasks_(tasks,today,s,events,now) {
  var slots=freeSlots_(today,s,events,now),available=slots.reduce(function(n,x){return n+(x.end-x.start)/60000;},0),ranked=tasks.filter(openTask_).sort(function(a,b){return rankTask_(b,today).score-rankTask_(a,today).score||(a.due||'9999').localeCompare(b.due||'9999')||a.id.localeCompare(b.id);}),blocks=[],risks=[],demand=0;
  ranked.forEach(function(t){
    var needed=t.remainingMinutes==null?60:t.remainingMinutes,booked=0;
    events.forEach(function(e){var tags=e.extendedProperties&&e.extendedProperties.private;if(tags&&tags.ruangDosenFocus===t.id){var b=eventBounds_(e);if(b.start>=now&&(!t.due||b.end<=Date.parse(t.due+'T23:59:59+07:00')))booked+=(b.end-b.start)/60000;}});
    needed=Math.max(0,needed-booked);
    if(!t.due||t.due<=addDays_(today,6))demand+=needed;
    if(t.status==='Menunggu'||t.status==='Terhambat'){if(needed)risks.push({id:t.id,title:t.title,minutes:needed,reason:t.status==='Menunggu'?'Waiting for a response; follow up before scheduling.':'Resolve the blocker before scheduling.'});return;}
    for(var i=0;i<slots.length&&needed>=15;i++){
      var slot=slots[i],latest=t.due?Date.parse(t.due+'T23:59:59+07:00'):Infinity,availableMinutes=Math.floor((Math.min(slot.end,latest)-slot.start)/60000),minutes=Math.min(needed,s.focusMinutes,availableMinutes);
      // Multiple sessions can use one free interval, while staying bounded.
      while(minutes>=15&&blocks.length<100){blocks.push({taskId:t.id,version:t.version,title:t.title,start:new Date(slot.start).toISOString(),end:new Date(slot.start+minutes*60000).toISOString(),minutes:minutes});slot.start+=minutes*60000;needed-=minutes;availableMinutes=Math.floor((Math.min(slot.end,latest)-slot.start)/60000);minutes=Math.min(needed,s.focusMinutes,availableMinutes);}
    }
    if(needed>0)risks.push({id:t.id,title:t.title,minutes:needed,reason:'Insufficient free time before the deadline in this seven-day window (minimum block: 15 minutes).'});
  });
  return {blocks:blocks,risks:risks,availableMinutes:available,demandMinutes:demand};
}
function getWorkPlan_(){var today=today_(),s=Object.assign(defaultSettings_(),settings_()),events=calendarRange_(today+'T00:00:00+07:00',addDays_(today,7)+'T00:00:00+07:00');return Object.assign(planTasks_(latest_(records_()),today,s,events,Date.now()),{generatedAt:new Date().toISOString(),calendarId:s.calendarId,today:today});}
function bookFocus_(input,requestId) {
  if(!/^[a-f0-9-]{36}$/i.test(requestId||''))throw new Error('Invalid booking request.');
  return locked_(function(){
    var s=Object.assign(defaultSettings_(),settings_()),id='rdf'+requestId.replace(/-/g,'').toLowerCase(),existing;
    try{existing=Calendar.Events.get(s.calendarId,id);}catch(e){if(!/404|not found/i.test(String(e)))throw e;}
    if(existing){if(existing.status==='cancelled')throw new Error('This focus block was deleted. Generate a new plan.');var tag=existing.extendedProperties&&existing.extendedProperties.private;if(!tag||tag.ruangDosenFocus!==input.taskId)throw new Error('Booking ID mismatch.');return {url:existing.htmlLink||'',id:id};}
    var t=latest_(records_()).find(function(t){return t.id===input.taskId;}),start=Date.parse(input.start),end=Date.parse(input.end),today=today_();
    if(!t||!openTask_(t)||['Menunggu','Terhambat'].includes(t.status)||t.version!==Number(input.version))throw new Error('Task changed. Generate a new plan.');
    if(!isFinite(start)||!isFinite(end)||start<Date.now()||end<=start||end-start>120*60000||end-start<15*60000||end>Date.parse(addDays_(today,7)+'T00:00:00+07:00'))throw new Error('Invalid or expired focus time. Generate a new plan.');
    var day=Utilities.formatDate(new Date(start),RD.timezone,'yyyy-MM-dd'),midnight=Date.parse(day+'T00:00:00+07:00');
    if(!s.workDays.includes(new Date(day+'T00:00:00Z').getUTCDay())||start<midnight+s.workStart*3600000||end>midnight+s.workEnd*3600000||(t.due&&end>Date.parse(t.due+'T23:59:59+07:00')))throw new Error('Focus block is outside work hours or after the deadline.');
    if(calendarRange_(new Date(start).toISOString(),new Date(end).toISOString()).some(function(e){var b=eventBounds_(e);return b.start<end&&b.end>start;}))throw new Error('The calendar now contains a conflicting event. Generate a new plan.');
    var e=Calendar.Events.insert({id:id,summary:'Focus · '+t.title,description:'RuangDosen\nNext action: '+t.next,start:{dateTime:new Date(start).toISOString(),timeZone:RD.timezone},end:{dateTime:new Date(end).toISOString(),timeZone:RD.timezone},extendedProperties:{private:{ruangDosenFocus:t.id}}},s.calendarId,{sendUpdates:'none'});
    return {url:e.htmlLink||'',id:e.id};
  });
}
