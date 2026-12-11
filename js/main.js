/* ====== EDIT YOUR CONTENT HERE ====== */
const DATA = {
 name: "Aymen Ahmed Mohmed",
 role: "Full-Stack Developer & Automation Engineer",
 headline: "I build full stack products and automation systems that hold up in production.",
 lead: "Websites, web apps and mobile apps, alongside browser automation, monitoring bots and Chrome extensions, from the interface to the backend.",
 workIntro: "More projects across mobile, web and automation. Filter by type, then open any project for the details.",
 bio: "I'm a full stack developer and automation engineer. I build modern websites, web apps and mobile apps, alongside browser automation, real-time monitoring bots and Chrome extensions in Python and JavaScript. I handle everything from UI design to server-side logic, and ship products that real users rely on.",
 stats: [["9","Projects shipped"],["3","Automation and bot systems"],["4","Platforms: Web, Android, iOS, Chrome"]],
 about: [
  ["Full Stack Development","Frontend, backend and databases for websites, web apps and mobile apps."],
  ["UI / UX Design","Clean, modern and usable interfaces, from first sketch to shipped screen."],
  ["Automation Engineering","Resilient bots and monitoring systems with rate-limit handling, smart retries and crash-safe state."],
  ["Browser Automation","Playwright, Chrome DevTools Protocol and Chrome extensions for complex, multi-step web flows."]
 ],
 cats: {apps:"Apps", web:"Websites", auto:"Automation & Bots"},
 /* img = file prefix in /images (-sm for cards, -lg for the modal). dim = [width,height] of the -sm file. shape = wide | phone */
 projects: [
  {id:"qayd", cat:"apps", t:"Qayd XBRL Financial Statements Automation Tool", ctx:"Desktop App",
   d:"A standalone Windows desktop application built with Python to automate the extraction, mapping, and validation of corporate financial statements (.xlsx) into the official macro-enabled XBRL regulatory template (.xlsm) required by Kuwait's Ministry of Commerce & Industry (MOCI).",
   ov:"A standalone Windows desktop application built with Python to automate the extraction, mapping, and validation of corporate financial statements (.xlsx) into the official macro-enabled XBRL regulatory template (.xlsm) required by Kuwait's Ministry of Commerce & Industry (MOCI). Designed for accounting and auditing firms to transform hours of manual data entry into a fast, reproducible workflow.",
   h:["Macro-Safe Excel Automation (pywin32): Populates all four core financial statements (Financial Position, Profit or Loss, Cash Flows, and Changes in Equity) via Excel COM automation while preserving VBA macros, sheet protections, and built-in XLOOKUP validation formulas.","Arabic Accounting NLP & Lookup Matching: Normalizes Arabic financial terminology and maps company line items to exact regulatory taxonomy labels from the template's lookup tables, automatically enforcing sign conventions.","Hidden Row/Column Compliance: Strictly respects hidden (Hide) rows and columns in source workbooks so inactive or excluded accounts are never transferred.","Rule-Driven Disclosure Engine: Dynamically parses active validation rules (MUST_EXIST / REQUIRED_IF_PRESENT) from the regulatory template and extracts complete, untruncated multi-line notes only for applicable financial items.","Real-Time Reconciliation Dashboard (CustomTkinter): Modern Arabic RTL interface with Light/Dark mode, featuring instant balance verification cards (Balance Sheet, Net Profit, Cash Reconciliation, Ending Equity) and an unmatched-items audit tab.","Standalone Deployment: Packaged with PyInstaller into a single .exe executable requiring zero local Python setup."],
   s:["Python","CustomTkinter","openpyxl","pywin32 (COM)","PyInstaller","Excel VBA/XLSM","XBRL"],
   img:"qayd", shots:[["images/3-qayd-clean-sm.jpg","images/2-qayd-clean-lg.jpg"],["images/26-qayd-dark-sm.jpg","images/27-qayd-dark-lg.jpg"],["images/30-qayd-before-sm.jpg","images/29-qayd-before-lg.jpg"]],
   shape:"wide", frame:"Qayd XBRL Financial Statements Automation Tool", dim:[1000,639], alt:"Qayd XBRL Financial Statements Automation Tool review panel after a transfer: four check cards for financial position, profit or loss, equity and cash, each showing the current and prior year, with the filled disclosure count"},
  {id:"sanae3y", cat:"apps", t:"Sanae3y Pro", ctx:"Android and iOS",
   d:"A mobile application available on both Google Play and the App Store.",
   ov:"A mobile application published on both Google Play and the App Store, with a full stack backend behind it. Designed and built end to end, from the interface to the server.",
   h:["Published on Google Play and the App Store","Android and iOS releases backed by a full stack backend","Interface designed and built end to end"],
   s:["Android","iOS","Full Stack"],
   l:[["Google Play","https://play.google.com/store/apps/details?id=com.blink.sanae3ypro"],["App Store","https://apps.apple.com/us/app/sanae3y-pro/id6774985991"]],
   img:"sanae3y", shape:"phone", dim:[480,1094], alt:"Sanae3y Pro home screen with service categories"},
  {id:"lamma", cat:"apps", t:"Lamma (لمة)", ctx:"Web app",
   d:"A real-time chat platform and app with instant messaging and group chat rooms.",
   ov:"A real-time chat platform with instant messaging and group chat rooms, built as a full stack web app.",
   h:["Instant messaging delivered in real time","Group chat rooms for communities","Designed and built end to end"],
   s:["Real-time","Chat","Full Stack"],
   l:[["Live demo","https://lamma-chat-final.vercel.app/"]],
   img:"lamma", shape:"phone", dim:[480,918], alt:"Lamma chat app home screen listing active rooms"},
  {id:"school", cat:"apps", t:"Masar: School Management Platform (Demo)", ctx:"Web demo",
   d:"A demo of a school management platform with a dedicated dashboard for each role: platform admin, school admin, teacher, parent and student.",
   ov:"A live demo of Masar, a school management platform. Visitors pick an account type (platform admin, school admin, teacher, parent or student) and explore the dashboard built for that role.",
   h:["Five role-based dashboards, each focused on what that user needs","Platform admin manages schools and subscriptions; school admin manages students, teachers and expenses","Teachers handle assignments, exams and attendance; parents follow their children academically and financially","Live demo hosted on Vercel, opened and tried straight from the browser"],
   s:["Web","Role-based dashboards","Education"],
   l:[["Live demo","https://school-demo-nu-lake.vercel.app/"]],
   img:"school", shape:"wide", frame:"school-demo-nu-lake.vercel.app", dim:[1000,589], alt:"Masar demo landing screen with five account types: platform admin, school admin, teacher, parent and student"},
  {id:"egypt", cat:"web", t:"Egypt Tours Finders", ctx:"egypttoursfinders.com",
   d:"A website for a tourism company in Egypt, helping visitors discover and book tours.",
   ov:"A website for a tourism company in Egypt, helping visitors discover and book tours. Designed and developed end to end.",
   h:["Tour discovery and booking experience for visitors","Design-led, responsive front end","Built end to end: design, frontend and backend"],
   s:["Web","Design","Full Stack"],
   l:[["Visit website","https://egypttoursfinders.com/"]],
   img:"egypttours", shape:"wide", frame:"egypttoursfinders.com", dim:[1000,596], alt:"Egypt Tours Finders homepage with hero search"},
  {id:"yusr", cat:"apps", t:"Yusr (now Qurbat)", ctx:"iOS app",
   d:"An open-source Islamic app on the Apple App Store, contributed to with new features: Quran, prayer times and adhan, qibla compass, tasbih counter, morning and evening adhkar, and a prayer log. Works offline, free and ad-free.",
   ov:"An open-source Islamic app available on the Apple App Store, with features contributed as part of its open-source development. It brings daily worship tools together: Quran reading, prayer times and adhan, a qibla compass, a tasbih counter, morning and evening adhkar, and a prayer log. Fully offline, free, and ad-free.",
   h:["Contributed new features as part of the app's open-source development","Quran, prayer times and adhan, qibla compass, tasbih counter, morning and evening adhkar, and prayer log","Works offline, free and ad-free","Open-source code publicly available on GitHub"],
   s:["iOS","RTL","Offline-first"],
   l:[["View on App Store","https://apps.apple.com/eg/app/id6759193445"]],
   img:"yusr", shape:"phone", dim:[480,1094], alt:"Qurbat (Yusr) app Quran reader showing Surah Al-Fatiha with the app toolbar and reciter controls"},
  {id:"sakani", cat:"auto", t:"Sakani Real-Time Automation & Monitoring System", ctx:"sakani.sa",
   d:"A high-speed hybrid automation engine with a local control dashboard for real-time availability tracking and multi-step workflow execution.",
   ov:"An automated workflow and monitoring system for sakani.sa. It pairs fast direct API polling with a live browser session, so availability is detected quickly and complex multi-step flows still complete reliably, all controlled from a local dashboard.",
   h:["Hybrid architecture: fast direct API polling combined with Playwright CDP browser session attachment","Rate-limit resilience: HTTP 429 protection, adaptive throttling and smart retry logic","Reliable handling of complex Angular UI flows, dynamic modals, confirmation steps and session continuity","Real-time local dashboard for live control and monitoring, paired with instant Telegram notifications"],
   flow:[["Local dashboard","Start, pause and monitor runs in real time"],["API poller","Direct REST polling with adaptive throttling and retries"],["Browser session","Playwright attaches over CDP to run the multi-step UI flow"],["Telegram alerts","Instant notification when something changes"]],
   s:["Python","Playwright","Chrome DevTools Protocol","REST APIs","Telegram Bot API","Local Web Dashboard"],
   img:"sakani", shape:"wide", frame:"Local control dashboard", dim:[1000,594], alt:"Sakani automation bot dashboard showing system status, scan rate, activity log and booking settings"},
  {id:"webook", cat:"auto", t:"Webook Event & Queue Monitoring Suite", ctx:"webook.com",
   d:"A resilient monitoring backend and dashboard that tracks live event availability and virtual queue changes with instant alerts.",
   ov:"A real-time ticketing and virtual queue monitor for webook.com. A modular Python backend keeps orchestration and state separate, so monitoring cycles can run continuously and recover cleanly, while a web dashboard shows live status and configuration.",
   h:["Modular Python architecture separating server orchestration from state management","Crash-safe atomic state persistence (state.json) that keeps data intact across continuous monitoring cycles","Real-time queue and ticket availability detection with instant, actionable Telegram alerts","Clean monitoring dashboard for live status visibility and configuration"],
   flow:[["Server orchestration","Python service schedules each monitoring cycle"],["State manager","Atomic writes to state.json survive crashes"],["Detection","Event availability and virtual queue changes"],["Alerts and dashboard","Telegram messages plus a live status view"]],
   s:["Python","Custom Server Architecture","Atomic JSON State Persistence","Telegram Bot API","Web Dashboard"],
   img:"webook", shape:"wide", frame:"Monitoring dashboard", dim:[1000,594], alt:"Webook monitoring suite dashboard with quick-path settings, live status cards and an operations log"},
  {id:"sede", cat:"auto", t:"Spanish Government Portal Automation Extension", ctx:"gob.es",
   d:"A Manifest V3 Chrome extension that automates complex, multi-page government portal workflows reliably and smoothly.",
   ov:"A multi-step form automation for Spain's official Sede Electrónica portal, built as a Manifest V3 Chrome extension. It reacts to what the page is doing instead of waiting on fixed timers, and a dedicated dashboard manages profiles and shows execution status.",
   h:["Event-driven DOM Mutation Observers that react instantly to dynamic page changes, with no fragile hardcoded delays","Automated multi-step form filling and navigation across complex legacy web interfaces","Integrated proxy routing for flexible and stable session management","Dedicated dashboard and popup interface for managing profiles and tracking execution status"],
   flow:[["Dashboard","Enter task details, start a run or stop it instantly"],["WebSocket bridge","Connects the dashboard to the installed extension"],["Content scripts","Fill forms and move through each portal step"],["Mutation observers","Wait on the page itself, not on timers"]],
   s:["JavaScript","Chrome Extension (Manifest V3)","Content Scripts","DOM Mutation Observers","Proxy Integration"],
   img:"sede", shape:"wide", frame:"Automation dashboard", dim:[1000,594], alt:"Sede Electrónica automation dashboard with system status and a task control form (sample data shown)"}

 ],
 skills: [
  {g:"Automation & bots", core:1, items:[["Python","python"],["Playwright","playwright"],["Chrome Extensions (MV3)","chrome"],["Chrome DevTools Protocol"],["Browser Automation"],["REST APIs"],["Telegram Bot API","telegram"],["DOM Mutation Observers"]]},
  {g:"Frontend", items:[["HTML5","html5"],["CSS3","css3"],["JavaScript","javascript"],["TypeScript","typescript"],["React","react"],["Next.js","nextjs"]]},
  {g:"Backend & data", items:[["Node.js","nodejs"],["MongoDB","mongodb"],["MySQL","mysql"]]},
  {g:"Tools & design", items:[["Git","git"],["GitHub","github"],["Figma","figma"]]}
 ],
 whatsapp: "201062390038",
 links: [["Email","aakm96355@gmail.com","mailto:aakm96355@gmail.com"],["WhatsApp","+20 106 239 0038","https://wa.me/201062390038"],["GitHub","github.com/aymen-co","https://github.com/aymen-co"],["LinkedIn","linkedin.com/in/aymen-ahmed-274a17416","https://www.linkedin.com/in/aymen-ahmed-274a17416/"]]
};
/* ==================================== */

/* ====== ARABIC CONTENT ====== */
const AR = {
 data: {
  name: "أيمن أحمد محمد",
  role: "مطوّر Full Stack ومهندس أتمتة",
  headline: "أبني منتجات Full Stack وأنظمة أتمتة تعمل بثبات في بيئة الإنتاج.",
  lead: "المواقع وتطبيقات الويب والجوال، إلى جانب أتمتة المتصفحات وبوتات المراقبة وإضافات Chrome، من الواجهة حتى الخادم.",
  workIntro: "مشاريع أخرى بين الجوال والويب والأتمتة. رتّبها حسب النوع، ثم افتح أي مشروع لتطّلع على تفاصيله.",
  bio: "أنا مطوّر Full Stack ومهندس أتمتة. أبني مواقع حديثة وتطبيقات ويب وجوال، إلى جانب أنظمة أتمتة المتصفحات وبوتات المراقبة الفورية وإضافات Chrome بلغتَي Python وJavaScript. أتولى كل شيء من تصميم الواجهة حتى منطق الخادم، وأُطلق منتجات يعتمد عليها مستخدمون حقيقيون.",
  stats: [["9","مشاريع منجزة"],["3","أنظمة أتمتة وبوتات"],["4","منصات: ويب وأندرويد وiOS وChrome"]],
  about: [
   ["تطوير Full Stack","واجهات وخوادم وقواعد بيانات للمواقع وتطبيقات الويب والجوال."],
   ["تصميم UI / UX","واجهات نظيفة وحديثة وسهلة الاستخدام، من أول مخطط حتى الشاشة النهائية."],
   ["هندسة الأتمتة","بوتات وأنظمة مراقبة متينة، مع التعامل مع حدود الطلبات وإعادة المحاولة الذكية وحفظ الحالة بأمان عند الأعطال."],
   ["أتمتة المتصفحات","Playwright وChrome DevTools Protocol وإضافات Chrome لتنفيذ مسارات ويب معقدة متعددة الخطوات."]
  ]
 },
 cats: {apps:"تطبيقات", web:"مواقع", auto:"الأتمتة والبوتات"},
 groups: ["الأتمتة والبوتات","الواجهات الأمامية","الخادم والبيانات","الأدوات والتصميم"],
 projects: {
  qayd: {t:"أداة النقل التلقائي لمنظومة «قيد»", ctx:"تطبيق سطح مكتب لويندوز",
   d:"تطبيق سطح مكتب بلغة Python لمكاتب المحاسبة والتدقيق: ينقل القوائم المالية من ملف الشركة (xlsx) إلى قالب منظومة «قيد» الرسمي (xlsm) مع الحفاظ على الماكرو ومعادلات التحقق.",
   ov:"تطبيق سطح مكتب بلغة Python لمكاتب المحاسبة والتدقيق: ينقل القوائم المالية من ملف الشركة (xlsx) إلى قالب منظومة «قيد» الرسمي (xlsm) مع الحفاظ على الماكرو ومعادلات التحقق، ويطابق المسميات المحاسبية العربية مع قوائم الاعتماد داخل قالب الوزارة، ويتجاهل البنود المخفية، ويعبّي نصوص الإيضاحات المطبقة على البنود الفعلية. قبل فتح الملف في Excel، تعرض لوحة المراجعة توازن المركز المالي وصافي الربح وحقوق الملكية والنقد للسنة الحالية والسابقة، وتبويبًا للبنود التي لم تُصنّف.",
   h:["يشغّل Excel عبر COM فيبقى ماكرو VBA وحماية الأوراق ومعادلات التحقق كما هي","مطابقة المسميات المحاسبية العربية مع قوائم الاعتماد داخل القالب مع ضبط الإشارات تلقائيًا","تجاهل الصفوف والأعمدة المخفية","استخراج نصوص الإيضاحات التفصيلية للبنود الفعلية فقط","لوحة مراجعة عربية بالوضع الليلي: أربع بطاقات تحقق وتبويب للبنود غير المصنفة وتبويب لمقارنة ملفين","نسخة تنفيذية exe تعمل على ويندوز دون تثبيت Python"]},
  sakani: {t:"نظام ساكني للأتمتة والمراقبة الفورية", frame:"لوحة تحكم محلية",
   d:"محرك أتمتة هجين عالي السرعة مع لوحة تحكم محلية لتتبع التوفر لحظيًا وتنفيذ مسارات عمل متعددة الخطوات.",
   ov:"نظام أتمتة ومراقبة لموقع sakani.sa. يجمع بين الاستعلام المباشر السريع عبر الـ API وجلسة متصفح حية، فيُكتشف التوفر بسرعة وتكتمل المسارات المعقدة بموثوقية، وكل ذلك يُدار من لوحة تحكم محلية.",
   h:["بنية هجينة تجمع الاستعلام المباشر السريع عبر الـ API مع ربط جلسة المتصفح عبر Playwright وCDP","مقاومة حدود الطلبات: حماية من خطأ HTTP 429 وتحكم تكيفي في السرعة ومنطق ذكي لإعادة المحاولة","تعامل موثوق مع واجهات Angular المعقدة والنوافذ الديناميكية وخطوات التأكيد واستمرارية الجلسة","لوحة تحكم محلية فورية للمراقبة والتحكم المباشر، مع إشعارات Telegram الفورية"],
   flow:[["لوحة التحكم المحلية","ابدأ التشغيل وأوقفه وراقبه لحظيًا"],["مُستعلم الـ API","استعلام REST مباشر مع تحكم تكيفي في السرعة وإعادة المحاولة"],["جلسة المتصفح","يرتبط Playwright عبر CDP لتنفيذ مسار الواجهة متعدد الخطوات"],["تنبيهات Telegram","إشعار فوري عند حدوث أي تغيير"]]},
  webook: {t:"منظومة مراقبة فعاليات وطوابير ويبوك", frame:"لوحة المراقبة",
   d:"خلفية مراقبة متينة مع لوحة تحكم تتبع توفر الفعاليات وتغيرات الطابور الافتراضي مع تنبيهات فورية.",
   ov:"مراقب فوري للتذاكر والطابور الافتراضي على webook.com. خلفية Python معيارية تفصل التنسيق عن إدارة الحالة، فتعمل دورات المراقبة باستمرار وتتعافى بسلاسة، بينما تعرض لوحة الويب الحالة المباشرة والإعدادات.",
   h:["بنية Python معيارية تفصل تنسيق الخادم عن إدارة الحالة","حفظ ذري آمن للحالة (state.json) يحافظ على سلامة البيانات عبر دورات المراقبة المتواصلة","اكتشاف فوري لتوفر التذاكر وتغيرات الطابور مع تنبيهات Telegram فورية وقابلة للتنفيذ","لوحة مراقبة نظيفة لعرض الحالة المباشرة وضبط الإعدادات"],
   flow:[["تنسيق الخادم","خدمة Python تجدول كل دورة مراقبة"],["مدير الحالة","كتابات ذرية في state.json تنجو من الأعطال"],["الاكتشاف","توفر الفعاليات وتغيرات الطابور الافتراضي"],["التنبيهات واللوحة","رسائل Telegram مع عرض مباشر للحالة"]]},
  sede: {t:"إضافة Chrome لأتمتة بوابة الحكومة الإسبانية", frame:"لوحة الأتمتة",
   d:"إضافة Chrome بنظام Manifest V3 تؤتمت مسارات العمل المعقدة متعددة الصفحات في بوابة حكومية بموثوقية وسلاسة.",
   ov:"أتمتة نماذج متعددة الخطوات للبوابة الرسمية الإسبانية Sede Electrónica، مبنية كإضافة Chrome بنظام Manifest V3. تستجيب لما يحدث في الصفحة بدل الانتظار بمؤقتات ثابتة، وتدير لوحة مخصصة الملفات وتعرض حالة التنفيذ.",
   h:["مراقبو تغيّر DOM (Mutation Observers) تستجيب فورًا لتغيرات الصفحة الديناميكية دون تأخيرات ثابتة هشة","تعبئة نماذج متعددة الخطوات والتنقل تلقائيًا عبر واجهات قديمة معقدة","دعم مدمج لتوجيه البروكسي لإدارة جلسات مرنة ومستقرة","لوحة وواجهة منبثقة مخصصة لإدارة الملفات وتتبع حالة التنفيذ"],
   flow:[["لوحة التحكم","أدخل بيانات المهمة وابدأ التشغيل أو أوقفه فورًا"],["جسر WebSocket","يربط اللوحة بالإضافة المثبّتة"],["Content Scripts","تعبئ النماذج وتنتقل بين خطوات البوابة"],["Mutation Observers","تنتظر الصفحة نفسها لا المؤقتات"]]},
  sanae3y: {t:"صنايعي برو", ctx:"أندرويد وiOS",
   d:"تطبيق جوال متاح على Google Play وApp Store.",
   ov:"تطبيق جوال منشور على Google Play وApp Store، خلفه نظام Full Stack متكامل. صُمم وبُني من الواجهة حتى الخادم.",
   h:["منشور على Google Play وApp Store","إصدارات أندرويد وiOS مدعومة بخلفية Full Stack","واجهة مصمَّمة ومبنية من البداية للنهاية"]},
  lamma: {t:"لمّة", ctx:"تطبيق ويب",
   d:"منصة وتطبيق دردشة فورية مع مراسلة لحظية وغرف محادثة جماعية.",
   ov:"منصة دردشة فورية مع مراسلة لحظية وغرف محادثة جماعية، مبنية كتطبيق ويب Full Stack.",
   h:["مراسلة فورية تصل لحظيًا","غرف محادثة جماعية للمجتمعات","صُمم وبُني من البداية للنهاية"]},
  school: {t:"مِسار: منصة إدارة مدرسية (عرض تجريبي)", ctx:"ديمو ويب",
   d:"عرض تجريبي لمنصة إدارة مدرسية بلوحة تحكم مخصصة لكل دور: مدير المنصة ومدير المدرسة والمعلم وولي الأمر والطالب.",
   ov:"عرض مباشر لمنصة مِسار لإدارة المدارس. يختار الزائر نوع الحساب (مدير المنصة أو مدير المدرسة أو المعلم أو ولي الأمر أو الطالب) ويستكشف لوحة التحكم المصممة لذلك الدور.",
   h:["خمس لوحات تحكم حسب الدور، كل منها يركز على ما يحتاجه المستخدم","مدير المنصة يدير المدارس والاشتراكات، ومدير المدرسة يدير الطلاب والمعلمين والمصروفات","المعلم يتابع الواجبات والامتحانات والحضور، وولي الأمر يتابع أبناءه أكاديميًا وماليًا","ديمو مباشر على Vercel يُفتح ويُجرَّب من المتصفح مباشرة"]},
  egypt: {t:"إيجبت تورز فايندرز",
   d:"موقع لشركة سياحة في مصر، يساعد الزوار على اكتشاف الجولات وحجزها.",
   ov:"موقع لشركة سياحة في مصر يساعد الزوار على اكتشاف الجولات وحجزها. صُمم وطُوّر من البداية للنهاية.",
   h:["تجربة اكتشاف وحجز للجولات السياحية","واجهة متجاوبة قائمة على التصميم","مبني من البداية للنهاية: تصميم وواجهة وخادم"]},
  yusr: {t:"يسر (حاليًا قربات)", ctx:"تطبيق iOS",
   d:"تطبيق إسلامي مفتوح المصدر على Apple App Store، ساهم فيه بإضافة ميزات: قرآن، مواقيت الصلاة والأذان، بوصلة القبلة، مسبحة، أذكار الصباح والمساء، وسجل للصلوات. يعمل دون إنترنت، مجاني وبلا إعلانات.",
   ov:"تطبيق إسلامي مفتوح المصدر متاح على Apple App Store، ساهم في تطويره بإضافة ميزات جديدة ضمن تطويره المفتوح المصدر. يجمع أدوات العبادة اليومية: قراءة القرآن، مواقيت الصلاة والأذان، بوصلة القبلة، مسبحة، أذكار الصباح والمساء، وسجل للصلوات. يعمل دون اتصال، مجاني وبلا إعلانات.",
   h:["ساهم بميزات جديدة ضمن التطوير المفتوح المصدر للتطبيق","قرآن ومواقيت صلاة وأذان وبوصلة قبلة ومسبحة وأذكار وسجل صلوات","يعمل دون إنترنت، مجاني وبلا إعلانات","الكود متاح مفتوح المصدر على GitHub"]}
 }
};

const UI = {
 en: {
  langBtn:"عربي", langAria:"التبديل إلى اللغة العربية",
  skip:"Skip to projects", nCases:"Case studies", nWork:"More work", casesH:"Case studies", casesP:"Four products I designed and built, from the first screen to the server behind it.", caseLbl:"Case study", roleLbl:"My role", roleTxt:"Design and full stack development", viewCase:"View details", nAbout:"About", nStack:"Stack", nContact:"Contact", menu:"Open menu",
  viewProjects:"View projects", touch:"Get in touch", cv:"Download CV",
  workH:"More work", aboutH:"About", skillsH:"Skills and stack",
  skillsP:"A full stack toolkit for the interface, the server and everything between, with deep automation expertise.",
  contactH:"Let’s build something reliable",
  contactP:"Have an automation, browser extension or product in mind? Send a message and I’ll get back to you.",
  fName:"Name", fEmail:"Email", fMsg:"Message", send:"Send via WhatsApp",
  lbHint:"Click the image to toggle full size", closePreview:"Close preview",
  all:"All", filterAria:"Filter projects", viewDetails:"View details", overview:"Overview", highlights:"Engineering highlights",
  how:"How it works", tech:"Tech stack", enlarge:"Enlarge", closeDetails:"Close details", liveDemo:"Live demo",
  privateNote:"This is a private project, so there is no public link. Get in touch for a walkthrough.",
  discuss:"Discuss a similar project", foot:"Designed and developed by",
  count:(n,t)=>`Showing ${n} of ${t} projects`,
  detailsAria:t=>`View details: ${t}`, enlargeAria:t=>`Enlarge preview of ${t}`,
  links:{}, contact:{}
 },
 ar: {
  langBtn:"EN", langAria:"Switch to English",
  skip:"تخطَّ إلى المشاريع", nCases:"دراسات الحالة", nWork:"أعمال أخرى", casesH:"دراسات الحالة", casesP:"أربعة منتجات صممتها وبنيتها، من أول شاشة حتى الخادم خلفها.", caseLbl:"دراسة حالة", roleLbl:"دوري", roleTxt:"التصميم والتطوير Full Stack", viewCase:"عرض التفاصيل", nAbout:"نبذة", nStack:"المهارات", nContact:"تواصل", menu:"فتح القائمة",
  viewProjects:"استعرض المشاريع", touch:"تواصل معي", cv:"تحميل السيرة الذاتية",
  workH:"أعمال أخرى", aboutH:"نبذة عني", skillsH:"المهارات والتقنيات",
  skillsP:"مجموعة أدوات Full Stack للواجهة والخادم وكل ما بينهما، مع خبرة عميقة في الأتمتة.",
  contactH:"لنبنِ معًا شيئًا موثوقًا",
  contactP:"هل لديك فكرة لأتمتة أو إضافة متصفح أو منتج؟ أرسل رسالتك وسأرد عليك.",
  fName:"الاسم", fEmail:"البريد الإلكتروني", fMsg:"الرسالة", send:"أرسل عبر واتساب",
  lbHint:"اضغط على الصورة للتبديل بين الحجم الكامل والملائم", closePreview:"إغلاق المعاينة",
  all:"الكل", filterAria:"تصفية المشاريع", viewDetails:"عرض التفاصيل", overview:"نظرة عامة", highlights:"أبرز النقاط الهندسية",
  how:"طريقة العمل", tech:"التقنيات", enlarge:"تكبير", closeDetails:"إغلاق التفاصيل", liveDemo:"معاينة مباشرة",
  privateNote:"هذا مشروع خاص، لذلك لا يوجد رابط عام. تواصل معي لعرض توضيحي.",
  discuss:"ناقش مشروعًا مشابهًا", foot:"تصميم وتطوير",
  count:(n,t)=>`عرض ${n} من ${t} مشاريع`,
  detailsAria:t=>`عرض تفاصيل: ${t}`, enlargeAria:t=>`تكبير معاينة ${t}`,
  links:{"Google Play":"Google Play","App Store":"App Store","Live demo":"معاينة مباشرة","Visit website":"زيارة الموقع"},
  contact:{"Email":"البريد الإلكتروني","WhatsApp":"واتساب"}
 }
};

/* ====== LOGIC ====== */
const $=(s,r=document)=>r.querySelector(s);
const esc=s=>String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const ICON={
 ext:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M7 17L17 7M8 7h9v9"/></svg>',
 close:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M6 6l12 12M18 6L6 18"/></svg>',
 expand:'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M15 3h6v6M9 21H3v-6M21 3l-7 7M3 21l7-7"/></svg>'
};
const INVERT=['nextjs','github'];

let lang='en', filter='all', current=null;
const T=k=>UI[lang][k];
const D=()=>lang==='ar'?Object.assign({},DATA,AR.data):DATA;
const P=p=>lang==='ar'?Object.assign({},p,AR.projects[p.id]||{}):p;
const CATS=()=>lang==='ar'?AR.cats:DATA.cats;
const LBL=l=>(lang==='ar'&&UI.ar.links[l])||l;
const FEAT=['sanae3y','lamma','school','egypt'];
const REST=DATA.projects.filter(p=>!FEAT.includes(p.id));
const total=REST.length;

function renderStatic(){
 const d=D();
 document.title=d.name+" | "+d.role;
 $('#name').textContent=d.name;
 $('#role').textContent=d.role;
 $('#headline').textContent=d.headline;
 $('#lead').textContent=d.lead;
 $('#initials').textContent=DATA.name.split(' ').map(w=>w[0]).join('');
 $('#work-intro').textContent=d.workIntro;
 $('#bio').textContent=d.bio;
 $('#foot').textContent=T('foot')+" "+d.name;
 document.querySelectorAll('[data-i]').forEach(el=>el.textContent=T(el.dataset.i));
 document.querySelectorAll('[data-ia]').forEach(el=>el.setAttribute('aria-label',T(el.dataset.ia)));
 $('#stats').innerHTML=d.stats.map(s=>`<div class="stat"><b>${esc(s[0])}</b><small>${esc(s[1])}</small></div>`).join('');
 $('#caps').innerHTML=d.about.map(a=>`<div class="cap"><h3>${esc(a[0])}</h3><p>${esc(a[1])}</p></div>`).join('');
 $('#links').innerHTML=DATA.links.map(l=>`<a href="${esc(l[2])}" target="_blank" rel="noopener"><small>${esc(lang==='ar'?(UI.ar.contact[l[0]]||l[0]):l[0])}</small><span dir="ltr">${esc(l[1])}</span></a>`).join('');
 $('#stack').innerHTML=DATA.skills.map((g,i)=>`
  <div class="sg${g.core?' core':''}"><h3>${esc(lang==='ar'?AR.groups[i]:g.g)}</h3><div class="chips">${g.items.map(([n,ic])=>`
   <span class="chip" dir="ltr">${ic?`<img src="https://cdn.jsdelivr.net/gh/devicons/devicon/icons/${ic}/${ic}-original.svg" alt="" width="20" height="20" loading="lazy" class="${INVERT.includes(ic)?'inv':''}" onerror="this.remove()">`:''}${esc(n)}</span>`).join('')}</div></div>`).join('');
 $('#tabs').setAttribute('aria-label',T('filterAria'));
 const lb=$('#lang');lb.textContent=T('langBtn');lb.setAttribute('aria-label',T('langAria'));lb.setAttribute('lang',lang==='ar'?'en':'ar');
}

/* preview (card + modal share one renderer) */
function stage(p,big){
 if(!p.img)return `<div class="win"><div class="win-bar"><i></i><i></i><i></i><span>${esc(p.frame||'')}</span></div><div class="win-body"><div class="win-ph"><span>${esc(p.t)}<small>${p.l&&p.l.length?esc(T('liveDemo')):''}</small></span></div></div></div>`;
 const src=p.shots?p.shots[0][big?1:0]:`images/${p.img}-${big?'lg':'sm'}.webp`;
 const img=`<img src="${src}" width="${p.dim[0]}" height="${p.dim[1]}" alt="${esc(p.alt)}" decoding="async"${big?'':' loading="lazy"'}>`;
 return p.shape==='phone'
  ? `<div class="phone">${img}</div>`
  : `<div class="win"><div class="win-bar"><i></i><i></i><i></i><span>${esc(p.frame||'')}</span></div><div class="win-body">${img}</div></div>`;
}
const pills=(arr,max)=>{const shown=max?arr.slice(0,max):arr;return shown.map(s=>`<span class="pill">${esc(s)}</span>`).join('')+(max&&arr.length>max?`<span class="pill more">+${arr.length-max}</span>`:'')};
const links=p=>(p.l||[]).map(l=>`<a href="${esc(l[1])}" target="_blank" rel="noopener">${esc(LBL(l[0]))}${ICON.ext}</a>`).join('');

function card(p){
 return `<article class="card" data-cat="${p.cat}" data-id="${p.id}">
  <div class="stage" data-open="${p.id}">${stage(p,false)}</div>
  <div class="card-b">
   <div class="meta"><span class="tag">${esc(CATS()[p.cat])}</span><span class="ctx">${esc(p.ctx)}</span></div>
   <h3>${esc(p.t)}</h3>
   <p class="d">${esc(p.d)}</p>
   <ul class="hl">${p.h.slice(0,2).map(x=>`<li>${esc(x)}</li>`).join('')}</ul>
   <div class="pills">${pills(p.s,4)}</div>
   <div class="card-f">
    <button class="btn btn-s" data-open="${p.id}" aria-label="${esc(UI[lang].detailsAria(p.t))}">${esc(T('viewDetails'))}</button>
    <div class="xl">${links(p)}</div>
   </div>
  </div></article>`;
}

function renderTabs(){
 const tabs=[['all',T('all'),total],...Object.entries(CATS()).map(([k,v])=>[k,v,REST.filter(p=>p.cat===k).length])].filter(t=>t[2]>0);
 $('#tabs').innerHTML=tabs.map(([k,v,n])=>`<button data-f="${k}" aria-pressed="${k===filter}">${esc(v)} <span>${n}</span></button>`).join('');
}
function applyFilter(f,animate){
 filter=f;let shown=0;
 document.querySelectorAll('.card').forEach(c=>{
  const on=f==='all'||c.dataset.cat===f;
  c.hidden=!on;
  if(on){shown++;if(animate){c.classList.remove('enter');void c.offsetWidth;c.classList.add('enter')}}
 });
 document.querySelectorAll('#tabs button').forEach(b=>b.setAttribute('aria-pressed',b.dataset.f===f));
 $('#count').textContent=UI[lang].count(shown,total);
}
function renderCases(){
 $('#cases-list').innerHTML=FEAT.map((id,i)=>{
  const p=P(DATA.projects.find(x=>x.id===id));
  const cover=({sanae3y:'sanae3y',lamma:'lamma',school:'school',egypt:'egypttours'})[id];
  return `<article class="case">
   <a class="case-img" data-open="${id}" role="button" tabindex="0" aria-label="${esc(UI[lang].detailsAria(p.t))}"><img src="images/case-${cover}.webp" width="1400" height="1050" alt="${esc(p.alt)}" decoding="async"${i?' loading="lazy"':''}></a>
   <div class="case-t">
    <span class="case-n">${esc(T('caseLbl'))} 0${i+1}</span>
    <h3>${esc(p.t)}</h3>
    <p class="sum">${esc(p.ov)}</p>
    <p class="role"><b>${esc(T('roleLbl'))}:</b> ${esc(T('roleTxt'))}</p>
    <ul>${p.h.slice(0,3).map(x=>`<li>${esc(x)}</li>`).join('')}</ul>
    <div class="pills">${pills(p.s)}</div>
    <div class="da">${(p.l||[]).map((l,j)=>`<a class="btn ${j?'btn-g':'btn-p'}" href="${esc(l[1])}" target="_blank" rel="noopener">${esc(LBL(l[0]))}${ICON.ext}</a>`).join('')}<button class="btn btn-g" data-open="${id}">${esc(T('viewCase'))}</button></div>
   </div></article>`}).join('');
}
function renderGrid(){
 $('#grid').innerHTML=REST.map(p=>card(P(p))).join('');
 renderCases();
 applyFilter(filter,false);
}
$('#tabs').addEventListener('click',e=>{const b=e.target.closest('button');if(b)applyFilter(b.dataset.f,true)});

/* details dialog */
const dlg=$('#dlg'),body=$('#dlg-body'),lbx=$('#lb'),lbImg=$('#lb-img');
function modal(p){
 return `<div class="dm" data-cat="${p.cat}">
  <header class="dh">
   <div><span class="tag" style="font-size:.85rem">${esc(CATS()[p.cat])}</span><h2 id="dlg-title">${esc(p.t)}</h2></div>
   <button class="x" data-close aria-label="${esc(T('closeDetails'))}">${ICON.close}</button>
  </header>
  <div class="stage big"${p.img?` data-zoom role="button" tabindex="0" aria-label="${esc(UI[lang].enlargeAria(p.t))}"`:' style="cursor:default"'}>
   ${stage(p,true)}
   ${p.img?`<span class="zoom">${ICON.expand}${esc(T('enlarge'))}</span>`:''}
  </div>
  ${p.shots?`<div class="shots">${p.shots.map((s,i)=>`<button type="button" data-shot="${i}" aria-pressed="${i?'false':'true'}"${i?'':' class="on"'}><img src="${s[0]}" alt=""></button>`).join('')}</div>`:''}
  <div class="db">
   <div class="col">
    <section><h3>${esc(T('overview'))}</h3><p class="ov">${esc(p.ov)}</p></section>
    <section><h3>${esc(T('highlights'))}</h3><ul class="hl lg">${p.h.map(x=>`<li>${esc(x)}</li>`).join('')}</ul></section>
   </div>
   <div class="col">
    ${p.flow?`<section><h3>${esc(T('how'))}</h3><ol class="flow">${p.flow.map(f=>`<li><b>${esc(f[0])}</b><span>${esc(f[1])}</span></li>`).join('')}</ol></section>`:''}
    <section><h3>${esc(T('tech'))}</h3><div class="pills">${pills(p.s)}</div></section>
    <section>${p.l?`<div class="da">${p.l.map((l,i)=>`<a class="btn ${i?'btn-g':'btn-p'}" href="${esc(l[1])}" target="_blank" rel="noopener">${esc(LBL(l[0]))}${ICON.ext}</a>`).join('')}</div>`
      :`<p class="note">${esc(T('privateNote'))}</p><div class="da" style="margin-top:14px"><a class="btn btn-p" href="#contact" data-close>${esc(T('discuss'))}</a></div>`}</section>
   </div>
  </div></div>`;
}
body.addEventListener('click',e=>{
 const b=e.target.closest('[data-shot]');if(!b)return;
 const i=+b.dataset.shot,im=body.querySelector('.stage.big img');
 if(!im||!current||!current.shots||!current.shots[i])return;
 im.src=current.shots[i][1];
 body.querySelectorAll('[data-shot]').forEach(x=>{const on=x===b;x.classList.toggle('on',on);x.setAttribute('aria-pressed',on)});
});
function openProject(id){
 current=DATA.projects.find(p=>p.id===id);if(!current)return;
 body.innerHTML=modal(P(current));
 dlg.showModal();dlg.scrollTop=0;
}
function openLB(){
 if(!current||!current.img)return;
 lbImg.src=current.shots?current.shots[0][1]:`images/${current.img}-lg.webp`;lbImg.alt=current.alt;lbImg.classList.remove('actual');
 lbx.showModal();
}
['#grid','#cases-list'].forEach(sel=>$(sel).addEventListener('click',e=>{
 if(e.target.closest('.xl a,.da a'))return;
 const t=e.target.closest('[data-open]');if(t)openProject(t.dataset.open);
}));
dlg.addEventListener('click',e=>{
 if(e.target===dlg||e.target.closest('[data-close]')){dlg.close();return}
 if(e.target.closest('[data-zoom]'))openLB();
});
dlg.addEventListener('keydown',e=>{
 if((e.key==='Enter'||e.key===' ')&&e.target.matches('[data-zoom]')){e.preventDefault();openLB()}
});
lbx.addEventListener('click',e=>{
 if(e.target.closest('[data-lbclose]')||e.target===lbx){lbx.close();return}
 if(e.target===lbImg)lbImg.classList.toggle('actual');
});

/* language */
function setLang(l,fromUser){
 lang=l;
 document.documentElement.lang=l;
 document.documentElement.dir=l==='ar'?'rtl':'ltr';
 renderStatic();renderTabs();renderGrid();
 if(dlg.open&&current){const y=dlg.scrollTop;body.innerHTML=modal(P(current));dlg.scrollTop=y}
 if(fromUser){try{history.replaceState(null,'',l==='ar'?'?lang=ar'+location.hash:location.pathname+location.hash)}catch(e){}}
}
$('#lang').addEventListener('click',()=>setLang(lang==='ar'?'en':'ar',true));

/* nav */
const burger=$('#burger'),menu=$('#menu');
burger.addEventListener('click',()=>{const o=menu.classList.toggle('open');burger.setAttribute('aria-expanded',o)});
menu.addEventListener('click',e=>{if(e.target.closest('a')){menu.classList.remove('open');burger.setAttribute('aria-expanded','false')}});
const links$=[...menu.querySelectorAll('a')];
const spy=new IntersectionObserver(es=>es.forEach(x=>{
 if(x.isIntersecting)links$.forEach(a=>a.getAttribute('href')==='#'+x.target.id?a.setAttribute('aria-current','true'):a.removeAttribute('aria-current'));
}),{rootMargin:'-45% 0px -50% 0px'});
['work','about','skills','contact'].forEach(id=>spy.observe($('#'+id)));

/* WhatsApp form */
$('#form').addEventListener('submit',e=>{
 e.preventDefault();
 const t=`Name: ${$('#fn').value}\nEmail: ${$('#fe').value}\n${$('#fm').value}`;
 window.open(`https://wa.me/${DATA.whatsapp}?text=${encodeURIComponent(t)}`,'_blank','noopener');
});

/* start in English; ?lang=ar opens the Arabic version directly */
setLang(new URLSearchParams(location.search).get('lang')==='ar'?'ar':'en',false);

