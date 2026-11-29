/** Pure validation and classification, shared by server tests. */
var RD = {
  timezone: 'Asia/Jakarta',
  fields: ['Pendidikan', 'Penelitian', 'Pengabdian', 'Lain-lain'],
  statuses: ['Belum Dimulai', 'Berjalan', 'Menunggu', 'Terhambat', 'Selesai', 'Dibatalkan']
};
function text_(v, max) { return String(v == null ? '' : v).trim().slice(0, max || 3000); }
function dateValid_(v) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(v)) return false;
  var d = new Date(v + 'T00:00:00Z');
  return !isNaN(d.getTime()) && d.toISOString().slice(0, 10) === v && +v.slice(0, 4) >= 2000;
}
function addDays_(d, n) { var x = new Date(d + 'T00:00:00Z'); x.setUTCDate(x.getUTCDate() + n); return x.toISOString().slice(0, 10); }
function defaultSettings_() {
  return {version: 0, name: 'My workspace', calendarId: 'primary', lookbackDays: 90, urgentDays: 2,
    workStart: 9, workEnd: 17, focusMinutes: 60, workDays: [1,2,3,4,5], importantIsUrgent: false, rules: [
      {name: 'Editor & reviewer', words: 'review invitation,reviewer,editor,manuscript', sender: '', enabled: true},
      {name: 'Exam requests', words: 'soal ujian,uts,uas,kisi-kisi', sender: '', enabled: true},
      {name: 'Grants & research', words: 'hibah,proposal penelitian', sender: '', enabled: true}
    ]};
}
function normalizeSettings_(input) {
  var s = defaultSettings_();
  s.workStart = input.workStart == null ? 9 : Number(input.workStart);
  s.workEnd = input.workEnd == null ? 17 : Number(input.workEnd);
  s.focusMinutes = input.focusMinutes == null ? 60 : Number(input.focusMinutes);
  s.workDays = input.workDays == null ? [1,2,3,4,5] : input.workDays;
  if (!Number.isInteger(s.workStart) || !Number.isInteger(s.workEnd) || s.workStart < 0 || s.workEnd > 24 || s.workStart >= s.workEnd) throw new Error('Invalid work hours.');
  if (![30,60,90,120].includes(s.focusMinutes)) throw new Error('Invalid focus session length.');
  if (!Array.isArray(s.workDays) || !s.workDays.length || s.workDays.some(function(d){return !Number.isInteger(d)||d<0||d>6;}) || new Set(s.workDays).size !== s.workDays.length) throw new Error('Choose valid work days.');
  s.name = text_(input.name, 100) || 'My workspace';
  s.calendarId = text_(input.calendarId, 300) || 'primary';
  s.lookbackDays = Number(input.lookbackDays); s.urgentDays = Number(input.urgentDays);
  if (![7,30,90,180].includes(s.lookbackDays)) throw new Error('Invalid email lookback.');
  if (!Number.isInteger(s.urgentDays) || s.urgentDays < 0 || s.urgentDays > 14) throw new Error('Urgency must be between 0 and 14 days.');
  s.importantIsUrgent = input.importantIsUrgent === true;
  if (!Array.isArray(input.rules) || input.rules.length > 20) throw new Error('Maximum 20 topics.');
  s.rules = input.rules.map(function(r) {
    var name = text_(r.name, 80), words = text_(r.words, 600), sender = text_(r.sender, 200);
    if (!name || (!words && !sender)) throw new Error('Each topic needs a name and keywords or a sender.');
    if (words.split(',').length > 20) throw new Error('Maximum 20 keywords per topic.');
    return {name: name, words: words, sender: sender, enabled: r.enabled === true};
  });
  return s;
}
function normalizeTask_(input) {
  var t = {};
  t.activityId = text_(input.activityId, 100);
  t.remainingMinutes = input.remainingMinutes == null || input.remainingMinutes === '' ? 60 : Number(input.remainingMinutes);
  if (!Number.isInteger(t.remainingMinutes) || t.remainingMinutes < 0 || t.remainingMinutes > 60000) throw new Error('Remaining time must be a whole number between 0 and 60,000 minutes.');
  t.waitingFor = text_(input.waitingFor, 200);
  t.followUpDate = text_(input.followUpDate, 10);
  if (t.followUpDate && !dateValid_(t.followUpDate)) throw new Error('Invalid follow-up date.');
  t.waitingSince = text_(input.waitingSince, 10);
  if (t.waitingSince && !dateValid_(t.waitingSince)) throw new Error('Invalid waiting date.');
  ['title','description','pic','issue','next','note','cancelReason','period'].forEach(function(k) {t[k] = text_(input[k], k === 'title' ? 200 : k === 'description' ? 5000 : 2000);});
  t.field = text_(input.field); t.status = text_(input.status); t.priority = text_(input.priority);
  if (!t.title || !t.pic) throw new Error('A title and task owner are required.');
  if (!RD.fields.includes(t.field) || !RD.statuses.includes(t.status)) throw new Error('Invalid work area or status.');
  if (!['Rendah','Sedang','Tinggi'].includes(t.priority)) throw new Error('Invalid impact level.');
  if (input.progress === '' || input.progress == null) throw new Error('Progress is required.');
  t.progress = Number(input.progress);
  if (!Number.isInteger(t.progress) || t.progress < 0 || t.progress > 100) throw new Error('Progress must be a whole number from 0 to 100.');
  if (t.status === 'Selesai') t.progress = 100;
  else if (t.progress === 100 && t.status !== 'Dibatalkan') t.status = 'Selesai';
  if (t.status === 'Selesai') t.remainingMinutes = 0;
  if (t.status === 'Belum Dimulai' && t.progress !== 0) throw new Error('Not started tasks must have 0% progress.');
  if (t.status === 'Terhambat' && !t.issue) throw new Error('Describe the blocker for a blocked task.');
  if (['Berjalan','Menunggu','Terhambat'].includes(t.status) && !t.next) throw new Error('A next action is required.');
  if (t.status === 'Dibatalkan' && !t.cancelReason) throw new Error('A cancellation reason is required.');
  ['start','due','target'].forEach(function(k){ t[k] = text_(input[k], 10); if (t[k] && !dateValid_(t[k])) throw new Error('Invalid '+k+' date.'); });
  if (t.start && t.due && t.start > t.due) throw new Error('The deadline cannot be before the start date.');
  t.checklist = (Array.isArray(input.checklist) ? input.checklist : []).slice(0, 40).map(function(c){return {text: text_(c.text, 200), done: c.done === true};}).filter(function(c){return c.text;});
  t.links = (Array.isArray(input.links) ? input.links : []).slice(0, 20).map(function(l){
    var url = text_(l.url, 1000); if (!/^https:\/\/[^\s<>"']+$/i.test(url)) throw new Error('Document links must use HTTPS.');
    return {title: text_(l.title, 100) || url, url: url};
  });
  return t;
}
function matchRules_(mail, settings) {
  var hay = (mail.subject + '\n' + mail.body).toLowerCase(), sender = mail.from.toLowerCase();
  return settings.rules.filter(function(r){
    if (!r.enabled) return false;
    var words = r.words.split(',').map(function(w){return w.trim().toLowerCase();}).filter(Boolean);
    // A sender constraint is ANDed with keywords, not ORed.
    return (!r.sender || sender.includes(r.sender.toLowerCase())) && (!words.length || words.some(function(w){return hay.includes(w);}));
  }).map(function(r){return r.name;});
}
function detectDeadline_(body) {
  // Only explicit dates with a year near deadline language; never infer a missing year.
  var months = {januari:1,februari:2,maret:3,april:4,mei:5,juni:6,juli:7,agustus:8,september:9,oktober:10,november:11,desember:12,january:1,february:2,march:3,may:5,june:6,july:7,august:8,october:10,december:12};
  var dates = [], re = /(?:deadline|tenggat|paling lambat|batas waktu|sebelum|due(?: date)?|by)\b[^\n.!?]{0,100}/gi;
  var windows = body.match(re) || [];
  windows.forEach(function(w){
    (w.match(/\b20\d{2}-\d{2}-\d{2}\b/g) || []).forEach(function(d){if(dateValid_(d)) dates.push(d);});
    var dmy = /\b(\d{1,2})\s+([a-z]+)\s+(20\d{2})\b/gi, m;
    while ((m = dmy.exec(w))) {
      var month = months[m[2].toLowerCase()]; if (!month) continue;
      var d = m[3]+'-'+String(month).padStart(2,'0')+'-'+m[1].padStart(2,'0'); if(dateValid_(d)) dates.push(d);
    }
  });
  return dates.sort()[0] || '';
}
function classifyMail_(m, settings, today) {
  m.topics = matchRules_(m, settings);
  m.suggestedDue = detectDeadline_(m.subject + '\n' + m.body);
  m.reasons = m.topics.map(function(t){return 'Topic: '+t;});
  m.urgent = !!(m.suggestedDue && m.suggestedDue <= addDays_(today, settings.urgentDays));
  if (m.urgent) m.reasons.push('Suggested deadline is past / within '+settings.urgentDays+' days');
  if (settings.importantIsUrgent && m.labels.some(function(l){return ['IMPORTANT','STARRED'].includes(l);})) {m.urgent = true; m.reasons.push('Marked important / starred in Gmail');}
  return m;
}
function gmailQuery_(s) {
  function quote(v){return '"'+v.replace(/["\\]/g,' ').trim()+'"';}
  var clauses = s.rules.filter(function(r){return r.enabled;}).map(function(r){
    var words = r.words.split(',').map(function(w){return w.trim();}).filter(Boolean);
    return '('+(r.sender ? 'from:'+quote(r.sender)+' ' : '')+(words.length ? '{'+words.map(quote).join(' ')+'}' : '')+')';
  });
  return clauses.length ? 'in:inbox newer_than:'+s.lookbackDays+'d {'+clauses.join(' ')+'}' : '';
}
