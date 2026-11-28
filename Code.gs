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
  var c = {"id": "html-basics", "title": "كورس HTML من الصفر بالفيديو", "description": "اتعلم HTML من الصفر بالفيديو: 12 درس بالشرح العملي والتجربة خطوة بخطوة، وكل درس معاه تمرين عملي، لحد ما تبني مشروعك الختامي كامل.", "price": 200, "lessons": "[{\"title\":\"يعني إيه HTML؟ وتجهيز عدتك\",\"html\":\"<video controls preload=\\\"none\\\" poster=\\\"videos/lesson-01.jpg\\\" src=\\\"videos/lesson-01.mp4\\\"></video><p>HTML هي لغة ترميز بتبني هيكل أي صفحة ويب: بتقول للمتصفح فين العنوان وفين الفقرة وفين الصورة. مش لغة برمجة، لغة وصف وتنظيم، وسهلة جداً.</p><p><b>عدتك:</b> برنامج VS Code + متصفح + مجلد <code>my-site</code>. اعمل ملف <code>index.html</code> واكتب فيه:</p><pre><code>&lt;!DOCTYPE html&gt;\\n&lt;html lang=\\\"ar\\\" dir=\\\"rtl\\\"&gt;\\n&lt;head&gt;\\n  &lt;meta charset=\\\"UTF-8\\\"&gt;\\n  &lt;title&gt;صفحتي الأولى&lt;/title&gt;\\n&lt;/head&gt;\\n&lt;body&gt;\\n  &lt;h1&gt;أهلاً بالعالم!&lt;/h1&gt;\\n  &lt;p&gt;دي أول صفحة أعملها بنفسي.&lt;/p&gt;\\n&lt;/body&gt;\\n&lt;/html&gt;</code></pre><div class=\\\"ex\\\"><b>💪 تمرين عملي:</b> غيّر العنوان لاسمك، اكتب فقرة تعرّف عنك، وافتح الملف في المتصفح. لو اسمك ظهر يبقى نجحت.</div>\"},{\"title\":\"بنية أي صفحة HTML\",\"html\":\"<video controls preload=\\\"none\\\" poster=\\\"videos/lesson-02.jpg\\\" src=\\\"videos/lesson-02.mp4\\\"></video><p>أي صفحة HTML ماشية على نفس الهيكل الثابت: <code>DOCTYPE</code> ثم <code>html</code> وبداخله <code>head</code> للمعلومات و <code>body</code> للمحتوى اللي الزائر بيشوفه.</p><pre><code>&lt;!DOCTYPE html&gt;\\n&lt;html lang=\\\"ar\\\" dir=\\\"rtl\\\"&gt;\\n&lt;head&gt;\\n  &lt;meta charset=\\\"UTF-8\\\"&gt;\\n  &lt;meta name=\\\"viewport\\\" content=\\\"width=device-width, initial-scale=1\\\"&gt;\\n  &lt;title&gt;عنوان الصفحة&lt;/title&gt;\\n&lt;/head&gt;\\n&lt;body&gt;\\n  &lt;!-- المحتوى هنا --&gt;\\n&lt;/body&gt;\\n&lt;/html&gt;</code></pre><p><code>charset</code> بيحمي العربي من التكسير، <code>viewport</code> بيظبط الصفحة على الموبايل، <code>title</code> بيظهر على لسان المتصفح. التعليق <code>&lt;!-- --&gt;</code> ملاحظة ليك بس والمتصفح بيتجاهلها.</p><div class=\\\"ex\\\"><b>💪 تمرين عملي:</b> اعمل <code>page2.html</code> بالهيكل الكامل، خلي title باسم موقعك، ضيف تعليق بتاريخ النهاردة، واحذف سطر charset مؤقتاً عشان تشوف تأثيره على العربي ثم رجّعه.</div>\"},{\"title\":\"العناوين والفقرات وتنسيق النصوص\",\"html\":\"<video controls preload=\\\"none\\\" poster=\\\"videos/lesson-03.jpg\\\" src=\\\"videos/lesson-03.mp4\\\"></video><p>العناوين من <code>h1</code> لـ <code>h6</code>، و <code>h1</code> يتكتب مرة واحدة بس في الصفحة. الفقرة بعنصر <code>p</code>.</p><pre><code>&lt;h1&gt;عنوان رئيسي&lt;/h1&gt;\\n&lt;h2&gt;عنوان فرعي&lt;/h2&gt;\\n&lt;p&gt;كلمة &lt;strong&gt;مهمة&lt;/strong&gt; وكلمة &lt;em&gt;مائلة&lt;/em&gt;.&lt;/p&gt;\\n&lt;p&gt;السطر ده &lt;br&gt; اتكسر هنا&lt;/p&gt;\\n&lt;hr&gt;\\n&lt;p&gt;سعره &lt;del&gt;500&lt;/del&gt; 200 جنيه&lt;/p&gt;\\n&lt;blockquote&gt;اقتباس&lt;/blockquote&gt;\\n&lt;p&gt;نص &lt;mark&gt;مظلل&lt;/mark&gt; و &lt;small&gt;تنويه&lt;/small&gt; و س&lt;sup&gt;2&lt;/sup&gt;&lt;/p&gt;</code></pre><p><b>فرق مهم:</b> العناوين والفقرات عناصر block بتنزل سطر جديد، أما strong و em و mark عناصر inline بتكمل في نفس السطر.</p><div class=\\\"ex\\\"><b>💪 تمرين عملي:</b> صفحة تعريف فيها h1 باسمك، h2 نبذة عني، فقرتين فيهم strong و em، خط hr، h2 أهدافي، واقتباس blockquote بمثل بتحبه.</div>\"},{\"title\":\"الروابط: شريان الإنترنت\",\"html\":\"<video controls preload=\\\"none\\\" poster=\\\"videos/lesson-04.jpg\\\" src=\\\"videos/lesson-04.mp4\\\"></video><p>الرابط بعنصر <code>a</code> وخاصية <code>href</code> فيها العنوان، و <code>target=\\\"_blank\\\"</code> بيفتح في تبويب جديد.</p><pre><code>&lt;a href=\\\"https://google.com\\\" target=\\\"_blank\\\"&gt;جوجل&lt;/a&gt;\\n&lt;a href=\\\"about.html\\\"&gt;صفحة داخلية&lt;/a&gt;\\n&lt;a href=\\\"#skills\\\"&gt;قسم في نفس الصفحة&lt;/a&gt;\\n&lt;a href=\\\"mailto:me@mail.com\\\"&gt;ابعتلي إيميل&lt;/a&gt;\\n&lt;a href=\\\"tel:01007024003\\\"&gt;كلمنا&lt;/a&gt;\\n&lt;h2 id=\\\"skills\\\"&gt;قسم المهارات&lt;/h2&gt;</code></pre><p>اكتب نص رابط يوصف اللي هيحصل، وجرب كل روابطك قبل النشر. تقدر تحط صورة جوا a فتبقى رابط كامل.</p><div class=\\\"ex\\\"><b>💪 تمرين عملي:</b> صفحة links.html فيها 3 مواقع مفضلة في تبويب جديد، رابط إيميل ورابط تليفون، ورابط بينزل لقسم جوا الصفحة بـ id.</div>\"},{\"title\":\"الصور: صفحة من غير صور صفحة ميتة\",\"html\":\"<video controls preload=\\\"none\\\" poster=\\\"videos/lesson-05.jpg\\\" src=\\\"videos/lesson-05.mp4\\\"></video><p>الصورة بعنصر <code>img</code> (بيقفل نفسه): <code>src</code> لمكانها و <code>alt</code> لوصفها وده أساسي للوصول ومحركات البحث.</p><pre><code>&lt;img src=\\\"photo.jpg\\\" alt=\\\"صورتي الشخصية\\\" width=\\\"300\\\"&gt;\\n&lt;img src=\\\"images/logo.png\\\" alt=\\\"لوجو الموقع\\\"&gt;\\n\\n&lt;figure&gt;\\n  &lt;img src=\\\"sunset.jpg\\\" alt=\\\"غروب الشمس\\\" width=\\\"350\\\"&gt;\\n  &lt;figcaption&gt;غروب الشمس في إسكندرية&lt;/figcaption&gt;\\n&lt;/figure&gt;</code></pre><p>حدد width و height، صغّر حجم الصور قبل الرفع، وسمّ الملفات إنجليزي من غير مسافات. JPG للصور، PNG للشفافية، SVG للأيقونات.</p><div class=\\\"ex\\\"><b>💪 تمرين عملي:</b> صفحة gallery.html فيها 3 صور من مجلد images، كل واحدة في figure مع figcaption، وواحدة منهم رابط لموقع.</div>\"},{\"title\":\"القوائم: رتّب معلوماتك\",\"html\":\"<video controls preload=\\\"none\\\" poster=\\\"videos/lesson-06.jpg\\\" src=\\\"videos/lesson-06.mp4\\\"></video><p>ثلاثة أنواع قوائم: <code>ul</code> نقط (الترتيب مش مهم)، <code>ol</code> أرقام (الترتيب مهم)، و <code>dl</code> قائمة وصف بـ <code>dt</code> للمصطلح و <code>dd</code> لشرحه. العناصر كلها جوا <code>li</code>.</p><pre><code>&lt;ul&gt;\\n  &lt;li&gt;HTML&lt;/li&gt;\\n  &lt;li&gt;CSS&lt;/li&gt;\\n&lt;/ul&gt;\\n&lt;ol start=\\\"5\\\" reversed&gt;\\n  &lt;li&gt;اتعلم&lt;/li&gt;\\n  &lt;li&gt;طبق&lt;/li&gt;\\n&lt;/ol&gt;\\n&lt;dl&gt;\\n  &lt;dt&gt;HTML&lt;/dt&gt;\\n  &lt;dd&gt;لغة هيكلة الصفحة&lt;/dd&gt;\\n&lt;/dl&gt;</code></pre><p>تقدر تحط قائمة جوا li بتاع قائمة تانية (قوائم متداخلة زي المنيوهات). استخدم القوائم لما الكلام فعلاً قائمة، مش عشان الشكل.</p><div class=\\\"ex\\\"><b>💪 تمرين عملي:</b> صفحة CV فيها ul مهارات، ol خطوات، قائمة متداخلة واحدة، و dl بمصطلحين وشرحهم.</div>\"},{\"title\":\"الجداول: عرض البيانات بشكل منظم\",\"html\":\"<video controls preload=\\\"none\\\" poster=\\\"videos/lesson-07.jpg\\\" src=\\\"videos/lesson-07.mp4\\\"></video><p>الجدول: <code>table</code> وجواه صفوف <code>tr</code>، الخلية العادية <code>td</code> وخلية العنوان <code>th</code>.</p><pre><code>&lt;table border=\\\"1\\\"&gt;\\n  &lt;caption&gt;درجات الطلبة&lt;/caption&gt;\\n  &lt;thead&gt;\\n    &lt;tr&gt;&lt;th&gt;الاسم&lt;/th&gt;&lt;th&gt;الدرجة&lt;/th&gt;&lt;/tr&gt;\\n  &lt;/thead&gt;\\n  &lt;tbody&gt;\\n    &lt;tr&gt;&lt;td&gt;سارة&lt;/td&gt;&lt;td&gt;95&lt;/td&gt;&lt;/tr&gt;\\n    &lt;tr&gt;&lt;td colspan=\\\"2\\\"&gt;خلية مدمجة على عمودين&lt;/td&gt;&lt;/tr&gt;\\n  &lt;/tbody&gt;\\n&lt;/table&gt;</code></pre><p>قسّم الجدول لـ thead و tbody و tfoot وضيف caption. الدمج بـ colspan (أعمدة) و rowspan (صفوف). الجداول للبيانات، مش لتنسيق شكل الصفحة.</p><div class=\\\"ex\\\"><b>💪 تمرين عملي:</b> جدول مذاكرة أسبوعي بـ caption و thead (اليوم/المادة/المدة) و 5 صفوف tbody وصف tfoot بإجمالي الساعات باستخدام colspan.</div>\"},{\"title\":\"النماذج (1): حقول الإدخال\",\"html\":\"<video controls preload=\\\"none\\\" poster=\\\"videos/lesson-08.jpg\\\" src=\\\"videos/lesson-08.mp4\\\"></video><p>الفورم بعنصر <code>form</code>. كل حقل <code>input</code> معاه <code>label</code> مربوط بـ for/id. <code>required</code> يجبري، و <code>placeholder</code> تلميح.</p><pre><code>&lt;form&gt;\\n  &lt;label for=\\\"name\\\"&gt;الاسم&lt;/label&gt;\\n  &lt;input type=\\\"text\\\" id=\\\"name\\\" name=\\\"name\\\" required&gt;\\n  &lt;label for=\\\"mail\\\"&gt;الإيميل&lt;/label&gt;\\n  &lt;input type=\\\"email\\\" id=\\\"mail\\\" name=\\\"email\\\"&gt;\\n  &lt;input type=\\\"password\\\" name=\\\"pass\\\"&gt;\\n  &lt;input type=\\\"number\\\" name=\\\"age\\\" min=\\\"10\\\" max=\\\"99\\\"&gt;\\n  &lt;input type=\\\"date\\\" name=\\\"birth\\\"&gt;\\n  &lt;button type=\\\"submit\\\"&gt;سجل&lt;/button&gt;\\n&lt;/form&gt;</code></pre><p>النوع الصح (email, number, tel, date...) بيطلع كيبورد مناسب على الموبايل وبيتحقق من البيانات لوحده. خواص مفيدة: value, min/max, maxlength, disabled, readonly.</p><div class=\\\"ex\\\"><b>💪 تمرين عملي:</b> فورم تسجيل فيه اسم وإيميل وباسورد (required)، سن من 10-99، تليفون maxlength 11، وزرار إنشاء الحساب. جرب الإرسال فاضي.</div>\"},{\"title\":\"النماذج (2): اختيارات وقوائم منسدلة\",\"html\":\"<video controls preload=\\\"none\\\" poster=\\\"videos/lesson-09.jpg\\\" src=\\\"videos/lesson-09.mp4\\\"></video><p><code>select</code> قائمة منسدلة فيها <code>option</code>. <code>radio</code> لاختيار واحد (بيتربطوا بنفس name). <code>checkbox</code> لاختيارات متعددة.</p><pre><code>&lt;select name=\\\"level\\\"&gt;\\n  &lt;option value=\\\"\\\"&gt;اختار...&lt;/option&gt;\\n  &lt;option value=\\\"beg\\\"&gt;مبتدئ&lt;/option&gt;\\n  &lt;option value=\\\"adv\\\" selected&gt;متقدم&lt;/option&gt;\\n&lt;/select&gt;\\n\\n&lt;input type=\\\"radio\\\" name=\\\"pay\\\" value=\\\"vc\\\"&gt; فودافون كاش\\n&lt;input type=\\\"radio\\\" name=\\\"pay\\\" value=\\\"ip\\\"&gt; إنستاباي\\n&lt;input type=\\\"checkbox\\\" name=\\\"cert\\\" checked&gt; عايز الشهادة\\n\\n&lt;textarea name=\\\"notes\\\" rows=\\\"4\\\"&gt;&lt;/textarea&gt;\\n&lt;fieldset&gt;\\n  &lt;legend&gt;بيانات الطلب&lt;/legend&gt;\\n  ...\\n&lt;/fieldset&gt;</code></pre><p>button type=\\\"submit\\\" يبعت الفورم، و type=\\\"button\\\" زرار عادي. datalist بتحط اقتراحات جاهزة على حقل نصي.</p><div class=\\\"ex\\\"><b>💪 تمرين عملي:</b> فورم طلب كورس: select بثلاث كورسات، radio للدفع، checkbox للشهادة والفاتورة، textarea للملاحظات، وكلهم في fieldset بعنوان.</div>\"},{\"title\":\"بنية الصفحة بالعناصر الدلالية\",\"html\":\"<video controls preload=\\\"none\\\" poster=\\\"videos/lesson-10.jpg\\\" src=\\\"videos/lesson-10.mp4\\\"></video><p>العناصر الدلالية بتوصف معنى المحتوى: <code>header</code>, <code>nav</code>, <code>main</code> (مرة واحدة), <code>section</code>, <code>article</code>, <code>aside</code>, <code>footer</code>.</p><pre><code>&lt;header&gt;\\n  &lt;h1&gt;موقعي&lt;/h1&gt;\\n  &lt;nav&gt;&lt;a href=\\\"#\\\"&gt;الرئيسية&lt;/a&gt;&lt;/nav&gt;\\n&lt;/header&gt;\\n&lt;main&gt;\\n  &lt;section&gt;\\n    &lt;h2&gt;أحدث المقالات&lt;/h2&gt;\\n    &lt;article&gt;مقال مستقل&lt;/article&gt;\\n  &lt;/section&gt;\\n  &lt;aside&gt;محتوى جانبي&lt;/aside&gt;\\n&lt;/main&gt;\\n&lt;footer&gt;جميع الحقوق محفوظة&lt;/footer&gt;</code></pre><p><code>div</code> و <code>span</code> حاويات بلا معنى للتنسيق فقط. القاعدة: لو في عنصر دلالي يوصف المحتوى استخدمه. الدلالية بتحسّن السيو وتسهّل على القارئات الصوتية.</p><div class=\\\"ex\\\"><b>💪 تمرين عملي:</b> أعد بناء صفحة التعريف بتاعتك بالعناصر الدلالية: header و nav فوق، main و section لكل قسم، و footer تحت.</div>\"},{\"title\":\"الوسائط وعناصر متقدمة\",\"html\":\"<video controls preload=\\\"none\\\" poster=\\\"videos/lesson-11.jpg\\\" src=\\\"videos/lesson-11.mp4\\\"></video><p><code>video</code> و <code>audio</code> لتشغيل الوسائط (مع <code>controls</code> دائماً)، و <code>details</code>/<code>summary</code> لسؤال وجواب من غير جافا سكريبت.</p><pre><code>&lt;video controls width=\\\"400\\\" poster=\\\"cover.jpg\\\"&gt;\\n  &lt;source src=\\\"lesson.mp4\\\" type=\\\"video/mp4\\\"&gt;\\n&lt;/video&gt;\\n\\n&lt;details&gt;\\n  &lt;summary&gt;إيه هي HTML؟&lt;/summary&gt;\\n  &lt;p&gt;لغة ترميز بتبني هيكل صفحات الويب.&lt;/p&gt;\\n&lt;/details&gt;\\n\\n&amp;lt; &amp;gt; &amp;amp; &amp;copy;  &lt;!-- الرموز الخاصة --&gt;</code></pre><p>خواص عامة على أي عنصر: id (عنصر واحد)، class (مجموعة للتنسيق)، title (تلميح بالماوس)، hidden (إخفاء).</p><div class=\\\"ex\\\"><b>💪 تمرين عملي:</b> صفحة FAQ بثلاث أسئلة details، مشغل audio أو video بـ controls، سطر حقوق برمز &amp;copy;، و title على سؤال.</div>\"},{\"title\":\"المشروع الختامي: صفحة تعريف كاملة\",\"html\":\"<video controls preload=\\\"none\\\" poster=\\\"videos/lesson-12.jpg\\\" src=\\\"videos/lesson-12.mp4\\\"></video><p>المشروع الختامي: صفحة تعريف شخصية متكاملة تجمع كل دروس الكورس.</p><p><b>المتطلبات:</b> هيكل دلالي (header/nav/main/footer)، صورة ونبذة وقائمة مهارات، جدول، فورم تواصل (اسم/إيميل/رسالة)، وروابط حسابات في تبويب جديد.</p><pre><code>&lt;header&gt;&lt;h1&gt;اسمك&lt;/h1&gt;&lt;nav&gt;...&lt;/nav&gt;&lt;/header&gt;\\n&lt;main&gt;\\n  &lt;section id=\\\"about\\\"&gt;نبذة + صورة&lt;/section&gt;\\n  &lt;section id=\\\"skills\\\"&gt;قائمة المهارات&lt;/section&gt;\\n  &lt;section id=\\\"schedule\\\"&gt;الجدول&lt;/section&gt;\\n  &lt;section id=\\\"contact\\\"&gt;فورم التواصل&lt;/section&gt;\\n&lt;/main&gt;\\n&lt;footer&gt;حقوق + روابط&lt;/footer&gt;</code></pre><p><b>قائمة المراجعة:</b> h1 واحد، كل قسم ليه عنوان، كل صورة ليها alt، كل حقل ليه label، كل الروابط شغالة، الصفحة بتفتح من غير أخطاء.</p><div class=\\\"ex\\\"><b>💪 تمرين عملي:</b> ابني الصفحة قسم قسم، نفذ المتطلبات الخمسة، راجع على قائمة المراجعة. الخطوة الجاية: كورس CSS على نفس المنصة إن شاء الله.</div>\"}]", "active": true};
  sheet_('Courses').appendRow([c.id, c.title, c.description, c.price, c.lessons, c.active]);
}
