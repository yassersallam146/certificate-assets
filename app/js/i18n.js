/* Arabic / English for the app's own words (buttons, labels, messages).
 * The screens are written in English; when Arabic is chosen this layer swaps
 * those words and turns the layout right-to-left. Client names, devices,
 * numbers and the documents themselves are never changed. */

const KEY = "eagle_lang";
export function getLang() { try { return localStorage.getItem(KEY) === "ar" ? "ar" : "en"; } catch { return "en"; } }
export function setLang(l) { try { localStorage.setItem(KEY, l); } catch {} location.reload(); }

const AR = {
  // general
  "DEKA Eagle Generator": "DEKA Eagle Generator",
  "Next": "التالي", "Review": "مراجعة", "Back": "رجوع", "Home": "الرئيسية", "Cancel": "إلغاء", "Save": "حفظ",
  "Open": "فتح", "Send": "إرسال", "Other": "أخرى", "Loading…": "جارٍ التحميل…", "Working…": "جارٍ العمل…",
  "Opening…": "جارٍ الفتح…", "Profile": "الملف الشخصي", "PDF": "PDF",
  // sign in
  "E-mail": "البريد الإلكتروني", "Password": "كلمة المرور", "Sign in": "تسجيل الدخول", "Signing in…": "جارٍ تسجيل الدخول…",
  "Forgot password?": "نسيت كلمة المرور؟", "No account? Ask the admin to create one.": "ليس لديك حساب؟ اطلب من المدير إنشاءه.",
  "Enter your e-mail and password.": "أدخل البريد الإلكتروني وكلمة المرور.",
  "Type your e-mail first, then press Forgot password.": "اكتب بريدك الإلكتروني أولًا ثم اضغط نسيت كلمة المرور.",
  "Wrong e-mail or password.": "البريد الإلكتروني أو كلمة المرور غير صحيحة.",
  "Your account is blocked – contact the admin.": "حسابك موقوف – تواصل مع المدير.",
  "Your account is not set up yet – ask the admin.": "حسابك غير مُعدّ بعد – اطلب من المدير.",
  // home
  "Hello,": "أهلًا،", "Quotation": "عرض سعر", "One device": "جهاز واحد", "Package": "باكدج", "Several devices": "عدة أجهزة",
  "Certificates": "الشهادات", "Training": "تدريب", "History": "السجل", "All employees": "كل الموظفين",
  "My quotations": "عروض أسعاري", "Last 6 months": "آخر 6 شهور", "Admin": "الإدارة", "Users": "المستخدمون",
  "Add employees, block, reset passwords": "إضافة موظفين، إيقاف، إعادة تعيين كلمات المرور",
  "Developed By Dr. Yasser Sallam - AME": "تطوير د. ياسر سلام - AME", "Version 17.0 Pro": "الإصدار 17.0 Pro",
  "Please complete your profile (Emp Code, phone) – they are printed on quotations.": "يرجى إكمال ملفك الشخصي (كود الموظف، الجوال) – يُطبعان على عروض الأسعار.",
  "Open profile": "فتح الملف الشخصي",
  // quotation
  "New quotation": "عرض سعر جديد", "Choose the device": "اختر الجهاز", "Search device…": "ابحث عن جهاز…",
  "No device found.": "لا يوجد جهاز بهذا الاسم.", "Unit price (SAR)": "سعر الوحدة (ريال)", "Qty": "الكمية",
  "Client and payment": "العميل والدفع", "Client / clinic name": "اسم العميل / العيادة", "City": "المدينة", "Date": "التاريخ",
  "Down payment %": "الدفعة المقدمة %", "Installments (months)": "الأقساط (أشهر)", "Notes (optional)": "ملاحظات (اختياري)",
  "Type the down payment %, e.g. 35": "اكتب نسبة الدفعة المقدمة، مثلًا 35",
  "Type the number of months, e.g. 9": "اكتب عدد الأشهر، مثلًا 9",
  "Check and create": "راجع وأنشئ", "Device": "الجهاز", "Client": "العميل", "Price × Qty": "السعر × الكمية",
  "Down payment": "الدفعة المقدمة", "Installments": "الأقساط", "Quotation number (serial)": "رقم عرض السعر (التسلسل)",
  "Create quotation": "إنشاء عرض السعر", "Creating quotation…": "جارٍ إنشاء عرض السعر…", "Quotation created": "تم إنشاء عرض السعر",
  "Enter the client name.": "أدخل اسم العميل.", "Enter the price.": "أدخل السعر.", "The serial must be a number.": "رقم التسلسل يجب أن يكون أرقامًا.",
  "Down payment must be a number from 0 to 100.": "الدفعة المقدمة يجب أن تكون رقمًا من 0 إلى 100.",
  "Installments must be whole months (0 to 120).": "الأقساط يجب أن تكون عدد أشهر صحيحًا (من 0 إلى 120).",
  // package
  "Package quotation": "عرض سعر باكدج", "Tick devices, enter price and qty": "اختر الأجهزة وأدخل السعر والكمية",
  "Price SAR": "السعر بالريال", "Tick at least one device.": "اختر جهازًا واحدًا على الأقل.",
  "Create package quotation": "إنشاء عرض الباكدج", "Creating package quotation…": "جارٍ إنشاء عرض الباكدج…",
  "Package quotation created": "تم إنشاء عرض الباكدج", "Devices": "الأجهزة", "Total": "الإجمالي",
  // certificates
  "Training certificates": "شهادات التدريب", "Certificate style": "شكل الشهادة", "With frame": "بإطار", "No frame": "بدون إطار",
  "Training details": "تفاصيل التدريب", "From": "من", "To": "إلى", "Trainee names – one per line": "أسماء المتدربين – اسم في كل سطر",
  "Paste names here (from WhatsApp, Excel …)": "الصق الأسماء هنا (من واتساب، Excel …)", "📥 Import from Excel": "📥 استيراد من Excel",
  "Add the company stamp": "إضافة ختم الشركة", "Add QR code with the certificate details": "إضافة رمز QR للتحقق من الشهادة",
  "First certificate number": "رقم أول شهادة", "Trainees": "المتدربون", "Dates": "التواريخ", "Style": "الشكل", "Stamp / QR": "الختم / QR",
  "Enter the city.": "أدخل المدينة.", "Add at least one trainee name.": "أضف اسم متدرب واحد على الأقل.",
  "The number must be digits only (e.g. 0042).": "الرقم يجب أن يكون أرقامًا فقط (مثلًا 0042).",
  "Creating certificates…": "جارٍ إنشاء الشهادات…", "Certificate": "شهادة",
  // done / send
  "Ready to send – the PDF looks the same on every phone and prints directly.": "جاهز للإرسال – ملف PDF يظهر بنفس الشكل على كل الموبايلات ويُطبع مباشرة.",
  "Share the Word file on WhatsApp or e-mail.": "أرسل ملف Word عبر واتساب أو الإيميل.",
  "Word files (to edit)": "ملفات Word (للتعديل)", "Share Word file": "مشاركة ملف Word", "Share Word files": "مشاركة ملفات Word",
  "Download all as one ZIP": "تنزيل الكل في ملف ZIP واحد", "📤 Send to the client": "📤 الإرسال للعميل",
  "Press": "اضغط", "below – your phone's share menu opens with the PDF.": "بالأسفل – تفتح قائمة المشاركة في الموبايل مع ملف PDF.",
  "below – your phone's share menu opens with the file.": "بالأسفل – تفتح قائمة المشاركة في الموبايل مع الملف.",
  "Send": "إرسال", "💬 WhatsApp": "💬 واتساب", "✉️ E-mail": "✉️ إيميل", "✈️ Telegram": "✈️ تيليجرام", "⋯ More": "⋯ المزيد",
  "📤 Send PDF": "📤 إرسال PDF", "📤 Send Word": "📤 إرسال Word",
  // history
  "History – all": "السجل – الكل", "Search client, device, name, number…": "ابحث بالعميل أو الجهاز أو الاسم أو الرقم…",
  "Search client, device, number…": "ابحث بالعميل أو الجهاز أو الرقم…", "📤 Open & send": "📤 فتح وإرسال", "✏️ Edit": "✏️ تعديل",
  "Your quotations of the last 6 months.": "عروض أسعارك خلال آخر 6 شهور.", "Edit": "تعديل",
  "opens a copy with a new number.": "يفتح نسخة برقم جديد.", "Nothing yet.": "لا يوجد شيء بعد.",
  "No quotations in the last 6 months.": "لا توجد عروض أسعار خلال آخر 6 شهور.",
  "⬇ Export to Excel (CSV)": "⬇ تصدير إلى Excel (CSV)", "🗑 Clear all history": "🗑 مسح السجل بالكامل",
  "This cannot be undone. The Word/PDF files already shared are not affected.": "لا يمكن التراجع عن ذلك. ملفات Word وPDF التي أُرسلت لا تتأثر.",
  "Export to Excel": "تصدير إلى Excel", "first if you want to keep a copy.": "أولًا إذا أردت الاحتفاظ بنسخة.",
  "Yes, delete all": "نعم، احذف الكل", "Deleting history…": "جارٍ حذف السجل…",
  "Copy opened – change what you need. It will get a new number.": "تم فتح نسخة – عدّل ما تريد، وستأخذ رقمًا جديدًا.",
  "This device is no longer in the list.": "هذا الجهاز لم يعد موجودًا في القائمة.",
  // users
  "＋ Add employee": "＋ إضافة موظف", "Add employee": "إضافة موظف", "Full name (printed on quotations)": "الاسم الكامل (يُطبع على عروض الأسعار)",
  "E-mail (used to sign in)": "البريد الإلكتروني (للدخول)", "Emp Code": "كود الموظف", "Mobile": "الجوال",
  "First password (they can change it)": "كلمة المرور الأولى (يمكنه تغييرها)",
  "Admin (can manage users and see everyone's history)": "مدير (يدير المستخدمين ويرى سجل الجميع)",
  "Create account": "إنشاء الحساب", "Creating account…": "جارٍ إنشاء الحساب…", "Account created": "تم إنشاء الحساب",
  "Send the e-mail and first password to the employee (e.g. on WhatsApp) with the app link.": "أرسل البريد الإلكتروني وكلمة المرور الأولى للموظف (مثلًا على واتساب) مع رابط التطبيق.",
  "Send to employee": "إرسال للموظف", "Block": "إيقاف", "Unblock": "تفعيل", "Make admin": "جعله مديرًا", "Make user": "جعله مستخدمًا",
  "Send password reset": "إرسال رابط إعادة تعيين كلمة المرور", "Enter the name and a valid e-mail.": "أدخل الاسم وبريدًا إلكترونيًا صحيحًا.",
  "The password needs at least 6 characters.": "كلمة المرور تحتاج 6 أحرف على الأقل.",
  "This e-mail already has an account.": "هذا البريد الإلكتروني له حساب بالفعل.",
  // profile
  "My profile": "ملفي الشخصي", "Full name": "الاسم الكامل", "Change password": "تغيير كلمة المرور",
  "Current password": "كلمة المرور الحالية", "New password": "كلمة المرور الجديدة", "Repeat new password": "أعد كتابة كلمة المرور الجديدة",
  "Sign out": "تسجيل الخروج", "Saved ✓": "تم الحفظ ✓", "Password changed ✓": "تم تغيير كلمة المرور ✓",
  "The new passwords do not match.": "كلمتا المرور الجديدتان غير متطابقتين.", "Use at least 6 characters.": "استخدم 6 أحرف على الأقل.",
  "Current password is not correct.": "كلمة المرور الحالية غير صحيحة.", "Language": "اللغة",
  // roles
  "Manager": "مدير مبيعات", "User": "موظف", "Role": "الصلاحية", "Make manager": "جعله مدير مبيعات",
  "Employee: own quotations, certificates and forecast.": "موظف: عروض أسعاره وشهاداته والفوركاست الخاص به.",
  "Manager: like an employee + sees everyone's history (view only) and the team forecast. Cannot manage users.": "مدير مبيعات: مثل الموظف + يرى سجل الجميع (اطلاع فقط) وفوركاست الفريق. لا يدير المستخدمين.",
  "Admin: everything, including users and clearing the history.": "مدير النظام: كل الصلاحيات، ومنها المستخدمون ومسح السجل.",
  // forecast
  "Forecast": "الفوركاست", "My expected sales": "مبيعاتي المتوقعة", "Team forecast": "فوركاست الفريق",
  "All employees · charts · Excel": "كل الموظفين · رسوم · Excel", "New forecast": "فوركاست جديد", "Update forecast": "تحديث الفوركاست",
  "＋ New forecast": "＋ فوركاست جديد", "Forecast period": "مدة الفوركاست", "Yearly": "سنوي", "Quarterly": "ربع سنوي", "Monthly": "شهري",
  "Year": "السنة", "Month": "الشهر", "Quarter": "الربع", "Account name (clinic / center)": "اسم الحساب (عيادة / مركز)",
  "Price (optional)": "السعر (اختياري)", "SAR": "ريال", "＋ Add another account": "＋ إضافة حساب آخر", "Save forecast": "حفظ الفوركاست",
  "Saving forecast…": "جارٍ حفظ الفوركاست…", "Forecast saved ✓": "تم حفظ الفوركاست ✓", "👁 View": "👁 عرض", "✏️ Update": "✏️ تحديث",
  "No forecast yet.": "لا يوجد فوركاست بعد.", "Version": "النسخة", "Write the account name.": "اكتب اسم الحساب.",
  "Add at least one account with devices.": "أضف حسابًا واحدًا على الأقل به أجهزة.",
  "The same account is written twice – put its devices in one account.": "نفس الحساب مكتوب مرتين – ضع أجهزته في حساب واحد.",
  "Your expected sales per account.": "مبيعاتك المتوقعة لكل حساب.", "saves a new version with its date – the old one is kept.": "يحفظ نسخة جديدة بتاريخها – وتبقى القديمة محفوظة.",
  "Delete forecast?": "حذف الفوركاست؟", "Delete this version only": "حذف هذه النسخة فقط", "Delete": "حذف", "🗑 Delete": "🗑 حذف",
  "Deleting…": "جارٍ الحذف…", "Excel ready": "ملف Excel جاهز", "ZIP ready": "ملف ZIP جاهز", "Excel (CSV) ready": "ملف Excel (CSV) جاهز",
  "File ready": "الملف جاهز", "📤 Save / Share": "📤 حفظ / مشاركة", "⬇ Download": "⬇ تنزيل", "Forecast deleted": "تم حذف الفوركاست", "Preparing Excel…": "جارٍ تجهيز ملف Excel…",
  "This deletes your forecast for": "سيتم حذف الفوركاست الخاص بك لـ", ". It cannot be undone.": ". لا يمكن التراجع عن ذلك.", "Update": "تحديث",
  "You already have a forecast for": "لديك بالفعل فوركاست لـ", "Saving adds an": "الحفظ يضيف", "updated version": "نسخة محدّثة",
  "– the old one is kept.": "– وتبقى القديمة محفوظة.", "Employees": "الموظفون", "Accounts": "الحسابات",
  "SAR (with prices)": "ريال (بالأسعار)", "Devices – all employees": "الأجهزة – كل الموظفين", "Per employee": "لكل موظف",
  "(tick for Excel)": "(اختر للإكسل)", "Select all": "تحديد الكل", "Select none": "إلغاء التحديد", "⬇ Excel": "⬇ Excel",
  "Tick at least one employee.": "اختر موظفًا واحدًا على الأقل.", "January": "يناير", "February": "فبراير", "March": "مارس",
  "April": "أبريل", "May": "مايو", "June": "يونيو", "July": "يوليو", "August": "أغسطس", "September": "سبتمبر",
  "October": "أكتوبر", "November": "نوفمبر", "December": "ديسمبر",
};
const MONTH_AR = { January: "يناير", February: "فبراير", March: "مارس", April: "أبريل", May: "مايو", June: "يونيو", July: "يوليو",
  August: "أغسطس", September: "سبتمبر", October: "أكتوبر", November: "نوفمبر", December: "ديسمبر" };
const monthsAr = t => t.replace(/January|February|March|April|May|June|July|August|September|October|November|December/g, m => MONTH_AR[m]);

// sentences that contain numbers or names
const RULES = [
  [/^(\d+) documents?$/, (m, n) => `${n} ${+n === 1 ? "مستند" : n <= 10 ? "مستندات" : "مستند"}`],
  [/^(\d+) certificates? created$/, (m, n) => `تم إنشاء ${n} ${+n === 1 ? "شهادة" : "شهادات"}`],
  [/^Create (\d+) certificates?$/, (m, n) => `إنشاء ${n} ${+n === 1 ? "شهادة" : "شهادات"}`],
  [/^Creating (\d+) \/ (\d+)…$/, (m, a, b) => `جارٍ الإنشاء ${a} / ${b}…`],
  [/^(\d+) months$/, (m, n) => `${n} شهر`],
  [/ · (\d+(?:\.\d+)?)% \/ (\d+) months$/, (m, a, b) => ` · ${a}% / ${b} شهر`],
  [/^(\d+(?:\.\d+)?)% \/ (\d+) months$/, (m, a, b) => `${a}% / ${b} شهر`],
  [/^Delete all (\d+ )?records for all employees\?$/, (m, n) => `حذف ${n ? n + "سجل" : "كل السجلات"} لكل الموظفين؟`],
  [/^History cleared – (\d+) records? deleted\.$/, (m, n) => `تم مسح السجل – حُذف ${n} سجل.`],
  [/^Printed as (.*)#number#\. You can type a different start number – the next one continues from it\.$/,
    (m, c) => `يُطبع بالشكل ${c}#الرقم#. يمكنك كتابة رقم بداية مختلف – وسيكمل العدّ منه.`],
  [/^Printed as (.*)-number \(e\.g\. (.*)\), then \+1 for each trainee\.$/,
    (m, c, e) => `يُطبع بالشكل ${c}-الرقم (مثلًا ${e})، ويزيد 1 لكل متدرب.`],
  [/^⚠ The price looks very low \((.*)\)\. Check it before creating\.$/, (m, p) => `⚠ السعر يبدو منخفضًا جدًا (${p.replace(" SAR", " ريال")}). راجعه قبل الإنشاء.`],
  [/^e\.g\. (.*)$/, (m, x) => `مثلًا ${x}`],
  [/^(\d+) names imported$/, (m, n) => `تم استيراد ${n} اسم`],
  [/^(\d+) not created – (.*)$/, (m, n, r) => `لم يتم إنشاء ${n} – ${r}`],
  [/^(\d+) device\(s\) of this package are no longer in the list\.$/, (m, n) => `${n} من أجهزة هذا الباكدج لم تعد في القائمة.`],
  [/^A reset link was sent to (.*)$/, (m, e) => `تم إرسال رابط إعادة التعيين إلى ${e}`],
  [/^Reset link sent to (.*)$/, (m, e) => `تم إرسال رابط إعادة التعيين إلى ${e}`],
  [/^Could not read the file: (.*)$/, (m, e) => `تعذّرت قراءة الملف: ${e}`],
  [/^(.*) · Admin$/, (m, e) => `${e} · مدير النظام`],
  [/^(.*) · Manager$/, (m, e) => `${e} · مدير مبيعات`],
  [/^(.*) · User$/, (m, e) => `${e} · موظف`],
  [/^(.*) · Blocked$/, (m, e) => `${e} · موقوف`],
  [/^Version 17\.0 Pro · Developed by Dr\. Yasser Sallam – AME(.*)$/, (m, d) => `الإصدار 17.0 Pro · تطوير د. ياسر سلام – AME${d}`],
  [/^Quotation (.*#\d+#)$/, (m, q) => `عرض سعر ${q}`],
  [/^(\d+) files? have no PDF form yet – use the Word file\.$/, (m, n) => `${n} ملف ليس له نموذج PDF بعد – استخدم ملف Word.`],
  [/^📤 Send (PDF|Word) \((\d+)\)$/, (m, k, n) => `📤 إرسال ${k} (${n})`],
  [/^([\d,.]+) SAR$/, (m, a) => `${a} ريال`],
  [/^Year (\d{4})$/, (m, y) => `سنة ${y}`],
  [/^Q([1-4]) (\d{4}) \((.*)\)$/, (m, q, y, ms) => `الربع ${q} ${y} (${monthsAr(ms)})`],
  [/^(January|February|March|April|May|June|July|August|September|October|November|December) (\d{4})$/, (m, mo, y) => `${MONTH_AR[mo]} ${y}`],
  [/^(April|January|July|October) · (\w+) · (\w+)$/, (m) => monthsAr(m)],
  [/^(\d+) accounts? · (\d+) devices?( · ([\d,.]+) SAR)?$/, (m, a, d, x, v) => `${a} حساب · ${d} جهاز${v ? ` · ${v} ريال` : ""}`],
  [/^(Saved|Updated) (.+?)( · (\d+) versions)?$/, (m, k, t, x, n) => `${k === "Saved" ? "حُفظ" : "حُدّث"} ${t}${n ? ` · ${n} نسخ` : ""}`],
  [/^(.*) · saved (.*)$/, (m, by, t) => `${by} · حُفظ ${t}`],
  [/^(\d+) devices?( · ([\d,.]+) SAR)?$/, (m, d, x, v) => `${d} جهاز${v ? ` · ${v} ريال` : ""}`],
  [/^Latest · (.*)$/, (m, t) => `الأحدث · ${t}`],
  [/^Choose at least one device for (.*)\.$/, (m, n) => `اختر جهازًا واحدًا على الأقل لـ ${n}.`],
  [/^Check the prices for (.*)\.$/, (m, n) => `راجع الأسعار لـ ${n}.`],
  [/^No forecast for (.*) yet\.$/, (m, p) => `لا يوجد فوركاست لـ ${p} بعد.`],
  [/^No forecast yet: (.*)$/, (m, n) => `لم يُدخل فوركاست بعد: ${n}`],
  [/^Delete all (\d+) versions$/, (m, n) => `حذف كل النسخ (${n})`],
  [/^This deletes (.*)'s forecast for$/, (m, n) => `سيتم حذف فوركاست ${n} لـ`],
  [/^(.+?) · No\. ([^·]+?)( · ([\d,.]+) SAR)?$/, (m, d, no, x, a) => `${d} · رقم ${no}${a ? ` · ${a} ريال` : ""}`],
  [/^This cannot be undone\. The Word\/PDF files already shared are not affected\.\s+Press$/,
    () => "لا يمكن التراجع عن ذلك. ملفات Word وPDF التي أُرسلت لا تتأثر. اضغط"],
];

function tr(text) {
  const t = text.trim();
  if (!t) return null;
  if (AR[t] !== undefined) return text.replace(t, AR[t]);
  for (const [re, fn] of RULES) {
    if (re.test(t)) return text.replace(t, t.replace(re, fn));
  }
  return null;
}
const SKIP = "script,style,textarea,input,.file span,[data-notr]";
function walk(root) {
  if (root.nodeType === 3) { fixText(root); return; }
  if (root.nodeType !== 1) return;
  if (root.matches && root.matches("script,style")) return;
  const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  let n; while ((n = w.nextNode())) fixText(n);
  fixAttrs(root);
  root.querySelectorAll && root.querySelectorAll("[placeholder],[aria-label],[title]").forEach(fixAttrs);
}
function fixText(n) {
  const p = n.parentElement;
  if (!p || p.closest(SKIP)) return;
  const v = tr(n.nodeValue);
  if (v !== null && v !== n.nodeValue) n.nodeValue = v;
}
function fixAttrs(el) {
  if (!el.getAttribute) return;
  for (const a of ["placeholder", "aria-label", "title"]) {
    const v = el.getAttribute(a); if (!v) continue;
    const t = tr(v); if (t !== null && t !== v) el.setAttribute(a, t);
  }
}

export function initI18n() {
  const lang = getLang();
  document.documentElement.lang = lang;
  document.documentElement.dir = lang === "ar" ? "rtl" : "ltr";
  if (lang !== "ar") return;
  walk(document.body);
  new MutationObserver(ms => {
    for (const m of ms) {
      if (m.type === "characterData") fixText(m.target);
      else if (m.type === "attributes") fixAttrs(m.target);
      else m.addedNodes.forEach(walk);
    }
  }).observe(document.body, { subtree: true, childList: true, characterData: true, attributes: true, attributeFilter: ["placeholder", "aria-label", "title"] });
}

/* small switch: "English | العربية" */
export function langSwitch() {
  const l = getLang();
  return `<div class="lang-switch" data-notr>
    <button type="button" class="${l === "en" ? "on" : ""}" data-lang="en">English</button>
    <button type="button" class="${l === "ar" ? "on" : ""}" data-lang="ar">العربية</button></div>`;
}
export function bindLangSwitch(root = document) {
  root.querySelectorAll("[data-lang]").forEach(b => (b.onclick = () => { if (b.dataset.lang !== getLang()) setLang(b.dataset.lang); }));
}
