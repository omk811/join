// خادم صفحة طلبات دخول مجتمع الواتساب — نسخة آمنة
// لا توجد أي عملية إدارة أو جلب بيانات: العدد فقط، وإنشاء طلب واحد بقواعد خادمية كاملة.
// النشر: Web app، التنفيذ باسم المالك، الوصول: Anyone (لأن الصفحة عامة).
// خاصية اختيارية في Script Properties: SHEET_ID لمعرف جدول الطلبات إن لم يكن السكربت مربوطًا بالجدول.

const MAX_CAPACITY_ = 250;
// العدد الفعلي في المجتمع 67 والمتبقي 13 (2026-12-28)، بينما صفوف الجدول 85؛
// يُحسب المتبقي من هذه القاعدة وينقص مع كل طلب جديد حتى الإغلاق عند الصفر.
const SHEET_BASE_ = 85;
const REMAINING_START_ = 13;
function remaining_(n) { return Math.max(0, REMAINING_START_ - Math.max(0, n - SHEET_BASE_)); }
const HEADERS_ = ['id','name','governorate','wilayat','school','email','phone','submitted_at']; // بنية الجدول الفعلية
const WILAYAT_ = {
  'مسقط':['مسقط','مطرح','بوشر','السيب','العامرات','قريات'],
  'ظفار':['صلالة','طاقة','مرباط','سدح','رخيوت','ضلكوت','مقشن','شليم وجزر الحلانيات','ثمريت','المزيونة'],
  'مسندم':['خصب','بخا','دبا','مدحا'],
  'البريمي':['البريمي','محضة','السنينة'],
  'الداخلية':['نزوى','بهلاء','منح','الحمراء','إزكي','سمائل','أدم','بدبد'],
  'شمال الباطنة':['صحار','شناص','لوى','صحم','الخابورة','السويق'],
  'جنوب الباطنة':['الرستاق','العوابي','نخل','وادي المعاول','بركاء','المصنعة'],
  'شمال الشرقية':['إبراء','المضيبي','بدية','القابل','وادي بني خالد','دماء والطائيين'],
  'جنوب الشرقية':['صور','جعلان بني بوعلي','جعلان بني بوحسن','الكامل والوافي','مصيرة'],
  'الظاهرة':['عبري','ينقل','ضنك'],
  'الوسطى':['هيماء','الدقم','محوت','الجازر']
};

function sheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  const ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw Error('NO_SHEET');
  // الورقة التي تحمل عناوين الطلبات، وإلا الورقة الأولى
  for (const s of ss.getSheets()) {
    if (s.getLastRow() < 1) continue;
    const head = s.getRange(1, 1, 1, Math.min(8, s.getLastColumn())).getDisplayValues()[0];
    if (head.join('|').includes('email') && head.join('|').includes('phone')) return s;
  }
  return ss.getSheets()[0];
}
function count_(s) { return Math.max(0, s.getLastRow() - 1); }
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const action = e && e.parameter ? String(e.parameter.action || '') : '';
  if (action !== 'test') return json_({status:'error', message:'عملية غير متاحة'});
  try {
    const n = count_(sheet_());
    return json_({status:'success', remaining:remaining_(n)});
  } catch (_) {
    return json_({status:'error', message:'تعذر قراءة العدد'});
  }
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/[\u0000-\u001F\u007F]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, max);
}
function normalizeArabic_(v) {
  return String(v || '').replace(/[\u064B-\u065F\u0670]/g,'').replace(/\u0640/g,'')
    .replace(/[أإآ]/g,'ا').replace(/ة/g,'ه').replace(/ى/g,'ي').replace(/ؤ/g,'و').replace(/ئ/g,'ي')
    .replace(/[^\u0600-\u06FF0-9]+/g,' ').replace(/\s+/g,' ').trim();
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return json_({status:'error', message:'الخدمة مشغولة، أعد المحاولة'});
  try {
    let data;
    try { data = JSON.parse(e.postData.contents); } catch (_) { return json_({status:'error', message:'بيانات غير صالحة'}); }
    if (!data || data.action !== 'create') return json_({status:'error', message:'عملية غير متاحة'});

    const name = clean_(data.name, 80);
    const email = clean_(data.email, 80).replace(/\s/g,'').toLowerCase();
    const phone = clean_(data.phone, 20).replace(/[٠-٩]/g, d => String('٠١٢٣٤٥٦٧٨٩'.indexOf(d))).replace(/[\s-]/g,'');
    const governorate = clean_(data.governorate, 40);
    const wilayat = clean_(data.wilayat, 40);
    const school = clean_(data.school, 100);

    if (name.length < 3) return json_({status:'error', message:'يرجى إدخال الاسم الثلاثي'});
    if (!/^[A-Za-z0-9._%+-]+@std\.moe\.om$/i.test(email))
      return json_({status:'error', message:'البريد الإلكتروني الوزاري @std.moe.om إلزامي'});
    if (!/^[0-9]{8}$/.test(phone))
      return json_({status:'error', message:'رقم الهاتف يجب أن يكون 8 أرقام إنجليزية'});
    if (!WILAYAT_[governorate] || !WILAYAT_[governorate].includes(wilayat))
      return json_({status:'error', message:'يرجى اختيار المحافظة والولاية'});
    if (!school) return json_({status:'error', message:'اسم المدرسة إلزامي'});
    const normSchool = normalizeArabic_(school);
    if (normSchool.includes('سعد بن معاذ') || normSchool.includes('سعد ابن معاذ') ||
        normSchool.replace(/\s/g,'').includes('سعدبنمعاذ'))
      return json_({status:'error', message:'لا أستقبل طلبة مدرسة سعد بن معاذ التي أدرّس فيها، لأغراض شخصية ومهنية'});

    // حد معدل: محاولة واحدة كل دقيقة لكل بريد أو هاتف، وسقف عام للطلبات في الساعة
    const cache = CacheService.getScriptCache();
    const keys = ['join:e:' + email, 'join:p:' + phone];
    if (keys.some(k => cache.get(k))) return json_({status:'error', message:'تم استلام محاولة قريبة، انتظر دقيقة ثم أعد المحاولة'});
    const hourKey = 'join:hour:' + Math.floor(Date.now() / 3600000);
    const hourCount = Number(cache.get(hourKey) || 0);
    if (hourCount >= 60) return json_({status:'error', message:'طلبات كثيرة الآن، أعد المحاولة بعد قليل'});

    const s = sheet_();
    const n = count_(s);
    if (remaining_(n) <= 0) return json_({status:'error', code:'FULL', message:'اكتمل العدد'});

    if (n > 0) {
      const rows = s.getRange(2, 1, n, 8).getDisplayValues();
      for (const r of rows) {
        if (String(r[5]).trim().toLowerCase() === email)
          return json_({status:'error', code:'DUPLICATE_EMAIL', message:'البريد الإلكتروني مسجل مسبقاً'});
        if (String(r[6]).replace(/[\s-]/g,'') === phone)
          return json_({status:'error', code:'DUPLICATE_PHONE', message:'رقم الهاتف مسجل مسبقاً'});
      }
    }

    const safe = v => (/^[=+\-@]/.test(v) ? "'" + v : v); // منع حقن الصيغ في الجدول
    s.appendRow(['ID_' + Date.now() + '_' + Math.random().toString(36).slice(2, 11), safe(name), governorate, wilayat, safe(school), email, phone, new Date().toISOString()]);
    keys.forEach(k => cache.put(k, '1', 60));
    cache.put(hourKey, String(hourCount + 1), 3600);
    notifyOwner_(name, email, phone, governorate, wilayat, school, n + 1);
    return json_({status:'success', message:'تم استلام الطلب', remaining:remaining_(n + 1)});
  } catch (_) {
    return json_({status:'error', message:'تعذر استلام الطلب، أعد المحاولة'});
  } finally {
    lock.releaseLock();
  }
}

function notifyOwner_(name, email, phone, governorate, wilayat, school, total) {
  // تنبيه بريدي عند كل طلب جديد؛ الوجهة خاصية NOTIFY_EMAIL أو بريد مالك السكربت
  try {
    const to = PropertiesService.getScriptProperties().getProperty('NOTIFY_EMAIL');
    if (!to) throw Error('NOTIFY_EMAIL غير مضبوطة في Script Properties');
    MailApp.sendEmail(to,
      'طلب انضمام جديد لمجتمع الدروس (المتبقي ' + remaining_(total) + ')',
      'وصل طلب دخول جديد لمجتمع واتساب الدروس المجانية:\n\n' +
      'الاسم: ' + name + '\nالبريد الوزاري: ' + email + '\nالهاتف: ' + phone +
      '\nالمحافظة: ' + governorate + ' - ' + wilayat + '\nالمدرسة: ' + school +
      '\n\nالمتبقي من المقاعد: ' + remaining_(total));
  } catch (err) {
    // فشل التنبيه لا يلغي الطلب، لكنه يُسجل لتشخيصه
    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const log = ss.getSheetByName('AdminLogs');
      if (log) log.appendRow([new Date().toISOString(), 'NOTIFY_FAILED', String(err && err.message || err)]);
    } catch (_) {}
  }
}

function testNotify() {
  // شغّلها مرة من المحرر للموافقة على صلاحية إرسال البريد واختبار التنبيه
  notifyOwner_('اختبار', 'test@std.moe.om', '90000000', 'مسقط', 'بوشر', 'مدرسة اختبار', SHEET_BASE_);
}
