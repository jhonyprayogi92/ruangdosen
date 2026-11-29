/** Only login, logout, api and doGet are callable by visitors. Administrative
 * functions require the active owner's Google identity, never effective user. */
function digest_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,s,Utilities.Charset.UTF_8).map(function(b){return ('0'+((b+256)%256).toString(16)).slice(-2);}).join('');
}
function equalSecret_(a,b) {
  if(typeof a!=='string'||typeof b!=='string')return false;
  var diff=a.length^b.length;
  for(var i=0;i<Math.max(a.length,b.length);i++)diff|=(a.charCodeAt(i)||0)^(b.charCodeAt(i)||0);
  return diff===0;
}
/** Editor only: set RD_NEW_PIN in Script Properties, then run configurePin.
 * No PIN is included in source code or sent to the browser. */
function configurePin() {
  assertOwner_();
  return locked_(function(){
    var p=PropertiesService.getScriptProperties(),pin=p.getProperty('RD_NEW_PIN');
    if(!/^\d{8,12}$/.test(pin||''))throw new Error('Set RD_NEW_PIN to 8–12 digits in Script Properties first.');
    var salt=Utilities.getUuid()+Utilities.getUuid();
    p.setProperty('PIN_SALT',salt);
    p.setProperty('PIN_HASH',digest_(salt+':'+pin));
    p.deleteProperty('RD_NEW_PIN');p.deleteProperty('PIN_ATTEMPTS');
    return {configured:true};
  });
}
function login(pin) {
  return locked_(function(){
    var p=PropertiesService.getScriptProperties(),salt=p.getProperty('PIN_SALT'),hash=p.getProperty('PIN_HASH');
    if(!salt||!hash)throw new Error('PIN access is not configured. The owner must run configurePin in the editor.');
    var now=Date.now(),attempt=JSON.parse(p.getProperty('PIN_ATTEMPTS')||'{}');
    if(attempt.until>now)throw new Error('Too many attempts. Please try again in 15 minutes.');
    if(!/^\d{8,12}$/.test(pin||'')||!equalSecret_(digest_(salt+':'+pin),hash)){
      var count=attempt.started&&now-attempt.started<900000?(attempt.count||0)+1:1;
      p.setProperty('PIN_ATTEMPTS',JSON.stringify({started:count===1?now:attempt.started,count:count,until:count>=5?now+900000:0}));
      throw new Error('Incorrect PIN.');
    }
    p.deleteProperty('PIN_ATTEMPTS');
    var token=Utilities.getUuid()+Utilities.getUuid(),expiresAt=now+3600000;
    CacheService.getScriptCache().put('session:'+digest_(token),JSON.stringify({salt:salt,expiresAt:expiresAt}),3600);
    return {token:token,expiresAt:expiresAt};
  });
}
function assertSession_(token) {
  if(typeof token!=='string'||token.length!==72)throw new Error('SESSION_EXPIRED: Enter your PIN to continue.');
  var raw=CacheService.getScriptCache().get('session:'+digest_(token)),session=raw&&JSON.parse(raw);
  if(!session||session.expiresAt<=Date.now()||session.salt!==PropertiesService.getScriptProperties().getProperty('PIN_SALT'))throw new Error('SESSION_EXPIRED: Enter your PIN to continue.');
}
function logout(token) {
  if(typeof token==='string'&&token.length===72)CacheService.getScriptCache().remove('session:'+digest_(token));
  return true;
}
function api(token,action,args) {
  assertSession_(token);
  var allowed={getAcademics:getAcademics_,saveAcademic:saveAcademic_,deleteAcademic:deleteAcademic_,createAcademicTask:createAcademicTask_,updateTarget:updateTarget_,deleteTarget:deleteTarget_,deleteTask:deleteTask_,generateTargetPlanAI:generateTargetPlanAI_,getTargets:getTargets_,generateTargetPlan:generateTargetPlan_,saveTarget:saveTarget_,activateTarget:activateTarget_,getActivities:getActivities_,saveActivity:saveActivity_,getCalendarRange:getCalendarRange_,getBootstrap:getBootstrap_,getTaskHistory:getTaskHistory_,saveTask:saveTask_,archiveTask:archiveTask_,saveSettings:saveSettings_,getPriorityEmails:getPriorityEmails_,getEmailDetail:getEmailDetail_,archivePriorityEmail:archivePriorityEmail_,getCalendarMonth:getCalendarMonth_,exportTaskToCalendar:exportTaskToCalendar_,getWorkPlan:getWorkPlan_,bookFocus:bookFocus_};
  if(!Object.prototype.hasOwnProperty.call(allowed,action)||!Array.isArray(args)||args.length>4)throw new Error('Invalid request.');
  return allowed[action].apply(null,args);
}
