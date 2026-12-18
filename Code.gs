// الصق هذا الكود في Google Apps Script المرتبط بـ Google Sheet جديد
var OWNER_EMAIL = 'Mahmoud@bca.sa';
var OWNER_KEY   = 'غيّر-هذه-الكلمة-السرية';   // هي كلمة المرور التي تكتبها في زر «دخول المالك» بالموقع
var START_TOTAL = 0;                           // اكتب هنا عدد زوار سابق إن أردت البدء من رقم معين

function sheet_(name, head) {
  var ss = SpreadsheetApp.getActive(), s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(head); }
  return s;
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
var CH = ['id','parent','name','text','time','owner'], PH = ['id','title','text','time','imageId','category'];

function doGet(e) {
  var a = (e && e.parameter && e.parameter.a) || 'comments';
  if (a === 'auth') return json_({ ok: e.parameter.key === OWNER_KEY });
  if (a === 'posts') {
    return json_(sheet_('Posts', PH).getDataRange().getValues().slice(1).map(function (r) {
      return { id: String(r[0]), title: r[1], text: r[2], time: r[3], category: r[5] || 'مقال',
               image: r[4] ? 'https://drive.google.com/thumbnail?id=' + r[4] + '&sz=w1000' : '' };
    }));
  }
  if (a === 'hit') {
    var lock = LockService.getScriptLock(); lock.waitLock(5000);
    var sp = PropertiesService.getScriptProperties(), c = CacheService.getScriptCache();
    var on = JSON.parse(c.get('on') || '{}'), now = Date.now(), k;
    if (!e.parameter.peek) on[String(e.parameter.vid).slice(0, 40)] = now;
    for (k in on) if (now - on[k] > 90000) delete on[k];
    c.put('on', JSON.stringify(on), 600);
    var total = Number(sp.getProperty('total') || START_TOTAL);
    if (e.parameter.new === '1' && !e.parameter.peek) { total++; sp.setProperty('total', String(total)); }
    lock.releaseLock();
    return json_({ online: Object.keys(on).length, total: total });
  }
  return json_(sheet_('Comments', CH).getDataRange().getValues().slice(1).map(function (r) {
    return { id: String(r[0]), parent: String(r[1] || ''), name: r[2], text: r[3], time: r[4], owner: r[5] === true };
  }));
}

function doPost(e) {
  var d = JSON.parse(e.postData.contents);
  var cut = function (v, n) { return String(v || '').slice(0, n); };
  var owner = d.key === OWNER_KEY;
  if (d.type === 'comment') {
    var name = owner ? 'محمود فايد' : cut(d.name, 60);
    sheet_('Comments', CH).appendRow([Utilities.getUuid(), cut(d.parent, 60), name, cut(d.text, 800), new Date().toISOString(), owner]);
    if (!owner) MailApp.sendEmail(OWNER_EMAIL, 'تعليق جديد على الموقع', name + ':\n' + cut(d.text, 800));
  } else if (d.type === 'contact') {
    sheet_('Messages', ['time','name','phone','email','subject','message'])
      .appendRow([new Date(), cut(d.name,80), cut(d.phone,30), cut(d.email,80), cut(d.subject,120), cut(d.message,2000)]);
    MailApp.sendEmail({ to: OWNER_EMAIL, replyTo: cut(d.email,80), subject: 'رسالة جديدة: ' + cut(d.subject,120),
      body: 'الاسم: ' + d.name + '\nالهاتف: ' + d.phone + '\nالبريد: ' + d.email + '\n\n' + d.message });
  } else if (d.type === 'post' && owner) {
    var imgId = '';
    if (d.image) {
      var b = Utilities.newBlob(Utilities.base64Decode(String(d.image).split(',')[1]), 'image/jpeg', 'post-' + Date.now() + '.jpg');
      var f = DriveApp.createFile(b); f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); imgId = f.getId();
    }
    sheet_('Posts', PH).appendRow([Utilities.getUuid(), cut(d.title, 140), cut(d.text, 4000), new Date().toISOString(), imgId, cut(d.category, 30) || 'مقال']);
  } else if (d.type === 'delpost' && owner) {
    var s = sheet_('Posts', PH), rows = s.getDataRange().getValues();
    for (var i = rows.length - 1; i >= 1; i--) if (String(rows[i][0]) === String(d.id)) { s.deleteRow(i + 1); break; }
  }
  return ContentService.createTextOutput('ok');
}
