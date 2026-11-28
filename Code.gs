/**
 * Backend for the courses site. Google Apps Script web app + Google Sheet as database.
 * Deploy: Execute as ME, access ANYONE. Run setup() once, then set script properties
 * (ADMIN_PASSWORD, TG_TOKEN, TG_CHAT_ID) - see README.
 */
var P = PropertiesService.getScriptProperties();
function ss_() { return SpreadsheetApp.openById(P.getProperty('SHEET_ID')); }
function sheet_(n) { return ss_().getSheetByName(n); }

function setup() {
  var ss = SpreadsheetApp.create('CodeAcademy DB');
  P.setProperty('SHEET_ID', ss.getId());
  var c = ss.getSheets()[0]; c.setName('Courses');
  c.appendRow(['id','title','description','price','lessons','active']);
  var o = ss.insertSheet('Orders');
  o.appendRow(['id','createdAt','courseId','name','phone','method','reference','fromNumber','status','token','note']);
  if (!P.getProperty('ADMIN_PASSWORD')) P.setProperty('ADMIN_PASSWORD', Utilities.getUuid().slice(0, 10));
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('pollTelegram').timeBased().everyMinutes(1).create();
  seedCourse_();
  return ss.getUrl();
}

function rows_(name) {
  var v = sheet_(name).getDataRange().getValues(), h = v.shift();
  return v.map(function (r, i) { var o = { _row: i + 2 }; h.forEach(function (k, j) { o[k] = r[j]; }); return o; });
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet() { return out_({ ok: true, msg: 'API running' }); }

function doPost(e) {
  try {
    var d = JSON.parse(e.postData.contents), a = d.action;
    var pub = { listCourses: listCourses, createOrder: createOrder, orderStatus: orderStatus, getContent: getContent };
    if (pub[a]) return out_(pub[a](d));
    if (a.indexOf('admin') === 0) {
      if (!d.adminPassword || d.adminPassword !== P.getProperty('ADMIN_PASSWORD')) { Utilities.sleep(1000); return out_({ ok: false, error: 'كلمة السر غلط' }); }
      var adm = { adminListOrders: adminListOrders, adminSetStatus: adminSetStatus, adminListCourses: adminListCourses,
        adminSaveCourse: adminSaveCourse, adminDeleteCourse: adminDeleteCourse, adminGrant: adminGrant };
      if (adm[a]) return out_(adm[a](d));
    }
    return out_({ ok: false, error: 'unknown action' });
  } catch (err) { return out_({ ok: false, error: String(err) }); }
}

function listCourses() {
  return { ok: true, courses: rows_('Courses').filter(function (c) { return c.active === true || c.active === 'TRUE'; })
    .map(function (c) { var n = 0; try { n = JSON.parse(c.lessons).length; } catch (_) {}
      return { id: c.id, title: c.title, description: c.description, price: c.price, lessons: n }; }) };
}
function course_(id) { return rows_('Courses').filter(function (c) { return c.id === id; })[0]; }

function createOrder(d) {
  var c = course_(d.courseId);
  if (!c) return { ok: false, error: 'الكورس مش موجود' };
  var name = String(d.name || '').slice(0, 80), phone = String(d.phone || '').replace(/\D/g, '').slice(0, 15), ref = String(d.reference || '').trim().slice(0, 60);
  if (!name || phone.length < 10 || ref.length < 4) return { ok: false, error: 'بيانات ناقصة' };
  var dup = rows_('Orders').filter(function (o) { return String(o.reference) === ref && o.status !== 'rejected'; });
  if (dup.length) return { ok: false, error: 'رقم العملية ده مستخدم قبل كده' };
  var id = 'ORD-' + Utilities.getUuid().slice(0, 8).toUpperCase(), token = Utilities.getUuid();
  var method = d.method === 'instapay' ? 'instapay' : 'vodafone_cash';
  sheet_('Orders').appendRow([id, new Date().toISOString(), c.id, name, "'" + phone, method, "'" + ref, "'" + String(d.fromNumber || '').slice(0, 20), 'pending', token, '']);
  var txt = '🆕 طلب شراء جديد\nالطلب: ' + id + '\nالكورس: ' + c.title + ' (' + c.price + ' ج)\nالاسم: ' + name + '\nالموبايل: ' + phone +
    '\nالدفع: ' + (method === 'instapay' ? 'إنستاباي' : 'فودافون كاش') + '\nرقم العملية: ' + ref + '\nالمحول منه: ' + (d.fromNumber || '-') +
    '\n\nتأكد إن المبلغ ' + c.price + ' ج وصل وإن رقم العملية مطابق.';
  tg_(txt, { inline_keyboard: [[{ text: '✅ قبول', callback_data: 'a:' + id }, { text: '❌ رفض', callback_data: 'r:' + id }]] });
  return { ok: true, orderId: id };
}

function tg_(text, markup) {
  var t = P.getProperty('TG_TOKEN'), chat = P.getProperty('TG_CHAT_ID');
  if (!t || !chat) return;
  var body = { chat_id: chat, text: text }; if (markup) body.reply_markup = markup;
  UrlFetchApp.fetch('https://api.telegram.org/bot' + t + '/sendMessage', { method: 'post', contentType: 'application/json', payload: JSON.stringify(body), muteHttpExceptions: true });
}

// Runs every minute (trigger). Handles the Approve/Reject buttons in Telegram.
function pollTelegram() {
  var t = P.getProperty('TG_TOKEN'); if (!t) return;
  var off = Number(P.getProperty('TG_OFFSET') || 0);
  var r = JSON.parse(UrlFetchApp.fetch('https://api.telegram.org/bot' + t + '/getUpdates?timeout=0&offset=' + off, { muteHttpExceptions: true }).getContentText());
  (r.result || []).forEach(function (u) {
    P.setProperty('TG_OFFSET', String(u.update_id + 1));
    var cb = u.callback_query; if (!cb) return;
    if (String(cb.from.id) !== String(P.getProperty('TG_CHAT_ID'))) return; // admin only
    var p = cb.data.split(':'), st = p[0] === 'a' ? 'approved' : 'rejected';
    var res = setStatus_(p[1], st, '');
    if (res.ok) tg_((st === 'approved' ? '✅ تم قبول الطلب ' : '❌ تم رفض الطلب ') + p[1] + (st === 'approved' ? '\nالطالب يقدر يفتح الكورس دلوقتي.' : ''));
    UrlFetchApp.fetch('https://api.telegram.org/bot' + t + '/answerCallbackQuery', { method: 'post', contentType: 'application/json', payload: JSON.stringify({ callback_query_id: cb.id, text: res.ok ? (st === 'approved' ? 'تم القبول' : 'تم الرفض') : res.error }), muteHttpExceptions: true });
    if (cb.message) UrlFetchApp.fetch('https://api.telegram.org/bot' + t + '/editMessageReplyMarkup', { method: 'post', contentType: 'application/json', payload: JSON.stringify({ chat_id: cb.message.chat.id, message_id: cb.message.message_id, reply_markup: { inline_keyboard: [] } }), muteHttpExceptions: true });
  });
}

function setStatus_(id, st, note) {
  var o = rows_('Orders').filter(function (x) { return x.id === id; })[0];
  if (!o) return { ok: false, error: 'order not found' };
  var s = sheet_('Orders'); s.getRange(o._row, 9).setValue(st); s.getRange(o._row, 11).setValue(note || '');
  return { ok: true };
}

function orderStatus(d) {
  var o = rows_('Orders').filter(function (x) { return x.id === String(d.orderId).toUpperCase() && String(x.phone).replace(/\D/g, '') === String(d.phone).replace(/\D/g, ''); })[0];
  if (!o) return { ok: false, error: 'الطلب أو الرقم غلط' };
  return { ok: true, status: o.status, note: o.note, token: o.status === 'approved' ? o.token : null };
}

function getContent(d) {
  var o = rows_('Orders').filter(function (x) { return x.id === d.orderId && x.token === d.token && x.status === 'approved'; })[0];
  if (!o) return { ok: false, error: 'مفيش صلاحية. ادخل تاني.' };
  var c = course_(o.courseId); if (!c) return { ok: false, error: 'الكورس مش موجود' };
  return { ok: true, title: c.title, lessons: JSON.parse(c.lessons), buyer: { name: o.name, phone: String(o.phone) } };
}

function adminListOrders() {
  var cs = {}; rows_('Courses').forEach(function (c) { cs[c.id] = c; });
  return { ok: true, orders: rows_('Orders').reverse().map(function (o) { return { id: o.id, createdAt: o.createdAt, name: o.name, phone: String(o.phone), method: o.method,
    reference: String(o.reference), fromNumber: String(o.fromNumber), status: o.status, courseTitle: cs[o.courseId] ? cs[o.courseId].title : o.courseId, price: cs[o.courseId] ? cs[o.courseId].price : '' }; }) };
}
function adminSetStatus(d) { return setStatus_(d.orderId, d.status === 'approved' ? 'approved' : 'rejected', d.note); }
function adminListCourses() { return { ok: true, courses: rows_('Courses') }; }
function adminSaveCourse(d) {
  if (!/^[a-z0-9-]{2,40}$/.test(d.id || '')) return { ok: false, error: 'المعرف إنجليزي صغير وأرقام وشرطة فقط' };
  var s = sheet_('Courses'), c = course_(d.id), row = [d.id, d.title, d.description, d.price, d.lessons, !!d.active];
  if (c) s.getRange(c._row, 1, 1, 6).setValues([row]); else s.appendRow(row);
  return { ok: true };
}
function adminDeleteCourse(d) { var c = course_(d.id); if (c) sheet_('Courses').deleteRow(c._row); return { ok: true }; }
function adminGrant(d) {
  if (!course_(d.courseId)) return { ok: false, error: 'كورس غلط' };
  var id = 'ORD-' + Utilities.getUuid().slice(0, 8).toUpperCase(), phone = String(d.phone || '').replace(/\D/g, '');
  sheet_('Orders').appendRow([id, new Date().toISOString(), d.courseId, d.name, "'" + phone, 'manual', "'MANUAL-" + id, "'", 'approved', Utilities.getUuid(), 'granted by admin']);
  return { ok: true, orderId: id };
}

function seedCourse_() {
  var c = {"id": "html-basics", "title": "كورس HTML من الصفر", "description": "اتعلم أساسيات بناء صفحات الويب بـ HTML في 7 دروس عملية مع تمارين ومشروع ختامي.", "price": 200, "lessons": "[{\"title\": \"يعني إيه HTML؟\", \"html\": \"<p>HTML هي لغة بناء صفحات الويب. بتقول للمتصفح فين العنوان وفين الفقرة وفين الصورة. الملف بيتحفظ بامتداد <b>.html</b> وبيتفتح في أي متصفح.</p><p>هتحتاج برنامج <b>VS Code</b> ومتصفح. اعمل ملف اسمه <b>index.html</b>.</p><pre><code>&lt;!DOCTYPE html&gt;\\n&lt;html lang=\\\"ar\\\" dir=\\\"rtl\\\"&gt;\\n&lt;head&gt;\\n  &lt;meta charset=\\\"UTF-8\\\"&gt;\\n  &lt;title&gt;صفحتي الأولى&lt;/title&gt;\\n&lt;/head&gt;\\n&lt;body&gt;\\n  &lt;h1&gt;أهلاً بالعالم&lt;/h1&gt;\\n&lt;/body&gt;\\n&lt;/html&gt;</code></pre><p>تمرين: غيّر العنوان لاسمك وافتح الملف في المتصفح.</p>\"}, {\"title\": \"العناوين والفقرات والتنسيق\", \"html\": \"<p>العناوين من <b>h1</b> لـ <b>h6</b>، والفقرة <b>p</b>.</p><pre><code>&lt;h1&gt;عنوان رئيسي&lt;/h1&gt;\\n&lt;h2&gt;عنوان فرعي&lt;/h2&gt;\\n&lt;p&gt;فقرة فيها كلمة &lt;strong&gt;مهمة&lt;/strong&gt; وكلمة &lt;em&gt;مائلة&lt;/em&gt;.&lt;/p&gt;\\n&lt;br&gt;\\n&lt;hr&gt;</code></pre><p>استخدم h1 مرة واحدة بس في الصفحة.</p><p>تمرين: اكتب صفحة تعريف عن نفسك بعنوانين وفقرتين.</p>\"}, {\"title\": \"الروابط والصور\", \"html\": \"<p>الرابط بيستخدم <b>a</b> والصورة <b>img</b>.</p><pre><code>&lt;a href=\\\"https://google.com\\\" target=\\\"_blank\\\"&gt;افتح جوجل&lt;/a&gt;\\n&lt;img src=\\\"photo.jpg\\\" alt=\\\"وصف الصورة\\\" width=\\\"300\\\"&gt;</code></pre><p>خاصية <b>alt</b> مهمة لمحركات البحث وللي مش شايفين الصورة.</p><p>تمرين: حط صورة ورابط لموقعك المفضل.</p>\"}, {\"title\": \"القوائم والجداول\", \"html\": \"<p>قائمة غير مرتبة <b>ul</b>، مرتبة <b>ol</b>، والعنصر <b>li</b>.</p><pre><code>&lt;ul&gt;\\n  &lt;li&gt;HTML&lt;/li&gt;\\n  &lt;li&gt;CSS&lt;/li&gt;\\n&lt;/ul&gt;\\n&lt;ol&gt;\\n  &lt;li&gt;تعلم&lt;/li&gt;\\n  &lt;li&gt;طبق&lt;/li&gt;\\n&lt;/ol&gt;\\n&lt;table border=\\\"1\\\"&gt;\\n  &lt;tr&gt;&lt;th&gt;الاسم&lt;/th&gt;&lt;th&gt;الدرجة&lt;/th&gt;&lt;/tr&gt;\\n  &lt;tr&gt;&lt;td&gt;أحمد&lt;/td&gt;&lt;td&gt;90&lt;/td&gt;&lt;/tr&gt;\\n&lt;/table&gt;</code></pre><p>تمرين: اعمل جدول مواعيد مذاكرة أسبوعي.</p>\"}, {\"title\": \"الفورم (النماذج)\", \"html\": \"<p>الفورم بياخد بيانات من المستخدم.</p><pre><code>&lt;form&gt;\\n  &lt;label&gt;الاسم&lt;/label&gt;\\n  &lt;input type=\\\"text\\\" name=\\\"name\\\" required&gt;\\n  &lt;label&gt;الإيميل&lt;/label&gt;\\n  &lt;input type=\\\"email\\\" name=\\\"email\\\"&gt;\\n  &lt;select name=\\\"level\\\"&gt;\\n    &lt;option&gt;مبتدئ&lt;/option&gt;\\n    &lt;option&gt;متقدم&lt;/option&gt;\\n  &lt;/select&gt;\\n  &lt;textarea name=\\\"msg\\\"&gt;&lt;/textarea&gt;\\n  &lt;button type=\\\"submit\\\"&gt;إرسال&lt;/button&gt;\\n&lt;/form&gt;</code></pre><p>تمرين: اعمل فورم تسجيل بـ 4 حقول.</p>\"}, {\"title\": \"بنية الصفحة والـ Semantic\", \"html\": \"<p>استخدم عناصر بتوصف معناها: <b>header, nav, main, section, article, footer</b>.</p><pre><code>&lt;header&gt;&lt;nav&gt;&lt;a href=\\\"#\\\"&gt;الرئيسية&lt;/a&gt;&lt;/nav&gt;&lt;/header&gt;\\n&lt;main&gt;\\n  &lt;section&gt;&lt;h2&gt;من أنا&lt;/h2&gt;&lt;p&gt;...&lt;/p&gt;&lt;/section&gt;\\n&lt;/main&gt;\\n&lt;footer&gt;جميع الحقوق محفوظة&lt;/footer&gt;</code></pre><p>بتساعد في ترتيب الكود وفي الـ SEO.</p>\"}, {\"title\": \"مشروع الكورس: صفحة تعريف شخصية\", \"html\": \"<p>اجمع كل اللي اتعلمته في صفحة واحدة فيها: عنوان، صورة، نبذة عنك، قائمة مهاراتك، جدول، فورم تواصل، وفوتر.</p><p>اتأكد إن كل صورة فيها alt وإن في h1 واحد وإن الصفحة بتفتح من غير أخطاء. بعد ما تخلص، الخطوة الجاية هي CSS لتنسيق الشكل.</p>\"}]", "active": true};
  sheet_('Courses').appendRow([c.id, c.title, c.description, c.price, c.lessons, c.active]);
}
