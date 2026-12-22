// البند 4: قالب التصنيف الافتراضي الموحَّد لأي مؤسسة جديدة (ثانوية أو متوسطة) — أبواب ومواد
// الإيرادات والنفقات وفق البنية المعتمدة شائعاً في ميزانية التسيير للمؤسسات التربوية الجزائرية
// (نفس الروح المرجعية المذكورة في شاشة «الأبواب والمواد»: المنشور الوزاري 197/2019 ومدونة ميزانية
// التسيير). هذا ملف بيانات/قالب بحت — لا منطق حسابي فيه إطلاقاً (لا علاقة له بـ src/lib/calc.ts
// أو src/lib/money.ts، وكلاهما غير مُعدَّلين)، ولا يحمل أي مبلغ مالي على الإطلاق (لا
// initial_credit_centimes ولا أي حقل مبلغ آخر) — المبالغ تُدخَل لاحقاً يدوياً لكل مادة، وتظهر
// فارغة ("—") حتى ذلك الحين، تماماً كما هي الحالة الحالية لأي مادة جديدة في التطبيق.
//
// التسميات هنا قابلة للتعديل الكامل دوماً من شاشة «الأبواب والمواد» في التطبيق (كما في التصنيف
// الحالي تماماً) — فهذا القالب نقطة انطلاق عملية ومنظَّمة فقط، لا تصنيف رسمي ملزم ولا نهائي.
//
// لم يُستدعَ أو يُربَط هذا الملف بعد بأي شاشة أو محرك بيانات (سيُستهلَك لاحقاً من src/lib/localDb.ts
// عند إنشاء مؤسسة جديدة) — إنشاؤه هنا هو كل ما طُلب في هذا البند تحديداً.

export interface DefaultItemTemplate {
  code: string;
  title: string;
  sort_order: number;
}

export interface DefaultChapterTemplate {
  code: string;
  title: string;
  sort_order: number;
  items: DefaultItemTemplate[];
}

// الإيرادات: 13 باباً و17 مادة إجمالاً (من الباب 01 مادة 01-01 إلى الباب 13 مادة 13-01) —
// الأبواب 01 إلى 04 بمادتين لكل منها (8 مواد)، والأبواب 05 إلى 13 بمادة واحدة لكل منها (9 مواد)،
// فالمجموع 8 + 9 = 17 مادة بالضبط.
export const DEFAULT_REVENUE_CHAPTERS: DefaultChapterTemplate[] = [
  {
    code: '01', title: 'إعانات الدولة للتسيير', sort_order: 1,
    items: [
      { code: '01-01', title: 'الإعانة الأساسية للدولة', sort_order: 1 },
      { code: '01-02', title: 'إعانات استثنائية من الدولة', sort_order: 2 },
    ],
  },
  {
    code: '02', title: 'إعانات الجماعات المحلية', sort_order: 2,
    items: [
      { code: '02-01', title: 'إعانة الولاية', sort_order: 1 },
      { code: '02-02', title: 'إعانة البلدية', sort_order: 2 },
    ],
  },
  {
    code: '03', title: 'حقوق التسجيل والمشاركة في الأنشطة', sort_order: 3,
    items: [
      { code: '03-01', title: 'حقوق التسجيل الإدارية', sort_order: 1 },
      { code: '03-02', title: 'مساهمات الأنشطة الثقافية والرياضية', sort_order: 2 },
    ],
  },
  {
    code: '04', title: 'منتوجات الإطعام والنقل المدرسي', sort_order: 4,
    items: [
      { code: '04-01', title: 'منتوج الإطعام المدرسي', sort_order: 1 },
      { code: '04-02', title: 'منتوج النقل المدرسي', sort_order: 2 },
    ],
  },
  {
    code: '05', title: 'إيرادات الأملاك والإيجارات', sort_order: 5,
    items: [{ code: '05-01', title: 'إيجارات الأملاك والمرافق', sort_order: 1 }],
  },
  {
    code: '06', title: 'الهبات والوصايا', sort_order: 6,
    items: [{ code: '06-01', title: 'هبات ووصايا متنوعة', sort_order: 1 }],
  },
  {
    code: '07', title: 'فوائد الأموال الموظفة والمداخيل المالية', sort_order: 7,
    items: [{ code: '07-01', title: 'فوائد الحسابات والودائع المالية', sort_order: 1 }],
  },
  {
    code: '08', title: 'اقتطاعات ومساهمات لفائدة ميزانية التسيير', sort_order: 8,
    items: [{ code: '08-01', title: 'اقتطاعات ومساهمات متنوعة', sort_order: 1 }],
  },
  {
    code: '09', title: 'إيرادات مختلفة ومتنوعة', sort_order: 9,
    items: [{ code: '09-01', title: 'إيرادات مختلفة غير مصنفة', sort_order: 1 }],
  },
  {
    code: '10', title: 'بيع المطبوعات والوثائق المدرسية', sort_order: 10,
    items: [{ code: '10-01', title: 'منتوج بيع المطبوعات والوثائق', sort_order: 1 }],
  },
  {
    code: '11', title: 'التبرعات والمساعدات من الجمعيات', sort_order: 11,
    items: [{ code: '11-01', title: 'تبرعات جمعية أولياء التلاميذ والجمعيات', sort_order: 1 }],
  },
  {
    code: '12', title: 'فائض ميزانية السنة المالية السابقة', sort_order: 12,
    items: [{ code: '12-01', title: 'فائض الترحيل من السنة السابقة', sort_order: 1 }],
  },
  {
    code: '13', title: 'إيرادات أخرى غير مصنفة', sort_order: 13,
    items: [{ code: '13-01', title: 'إيرادات أخرى غير مصنفة', sort_order: 1 }],
  },
];

// النفقات: 20 باباً و59 مادة إجمالاً (من الباب 01 مادة 01-01 إلى الباب 20 مادة 20-02) — الأبواب
// 01 إلى 19 بثلاث مواد لكل منها (19 × 3 = 57 مادة)، والباب 20 بمادتين فقط (2 مادة)، فالمجموع
// 57 + 2 = 59 مادة بالضبط.
export const DEFAULT_EXPENSE_CHAPTERS: DefaultChapterTemplate[] = [
  {
    code: '01', title: 'التغذية المدرسية (الإطعام)', sort_order: 1,
    items: [
      { code: '01-01', title: 'المواد الغذائية', sort_order: 1 },
      { code: '01-02', title: 'مصاريف تحضير الوجبات', sort_order: 2 },
      { code: '01-03', title: 'لوازم المطعم والتجهيزات المرافقة', sort_order: 3 },
    ],
  },
  {
    code: '02', title: 'الكساء والتجهيز الداخلي (الداخلية)', sort_order: 2,
    items: [
      { code: '02-01', title: 'الكساء والألبسة', sort_order: 1 },
      { code: '02-02', title: 'الأغطية والفراش', sort_order: 2 },
      { code: '02-03', title: 'لوازم المبيت والداخلية', sort_order: 3 },
    ],
  },
  {
    code: '03', title: 'الصيدلية والعلاج والوقاية الصحية', sort_order: 3,
    items: [
      { code: '03-01', title: 'الأدوية ومستلزمات الإسعاف', sort_order: 1 },
      { code: '03-02', title: 'الفحوصات والمتابعة الطبية', sort_order: 2 },
      { code: '03-03', title: 'الوقاية الصحية والتعقيم', sort_order: 3 },
    ],
  },
  {
    code: '04', title: 'التدفئة والإنارة والطاقة', sort_order: 4,
    items: [
      { code: '04-01', title: 'التدفئة (المازوت / الغاز)', sort_order: 1 },
      { code: '04-02', title: 'الكهرباء', sort_order: 2 },
      { code: '04-03', title: 'الغاز الطبيعي', sort_order: 3 },
    ],
  },
  {
    code: '05', title: 'الماء ومواد النظافة', sort_order: 5,
    items: [
      { code: '05-01', title: 'استهلاك الماء', sort_order: 1 },
      { code: '05-02', title: 'مواد ومعدات النظافة', sort_order: 2 },
      { code: '05-03', title: 'نظافة المحيط الخارجي', sort_order: 3 },
    ],
  },
  {
    code: '06', title: 'الأثاث والتجهيزات التربوية والعلمية', sort_order: 6,
    items: [
      { code: '06-01', title: 'الأثاث المدرسي والإداري', sort_order: 1 },
      { code: '06-02', title: 'التجهيزات العلمية والمخبرية', sort_order: 2 },
      { code: '06-03', title: 'التجهيزات الإعلامية والمعلوماتية', sort_order: 3 },
    ],
  },
  {
    code: '07', title: 'صيانة المباني والتجهيزات', sort_order: 7,
    items: [
      { code: '07-01', title: 'صيانة المباني والهياكل القاعدية', sort_order: 1 },
      { code: '07-02', title: 'صيانة التجهيزات التقنية', sort_order: 2 },
      { code: '07-03', title: 'صيانة شبكات الماء والكهرباء', sort_order: 3 },
    ],
  },
  {
    code: '08', title: 'النقل المدرسي', sort_order: 8,
    items: [
      { code: '08-01', title: 'نقل التلاميذ', sort_order: 1 },
      { code: '08-02', title: 'نقل العمال والموظفين', sort_order: 2 },
      { code: '08-03', title: 'صيانة وسائل النقل', sort_order: 3 },
    ],
  },
  {
    code: '09', title: 'اللوازم المكتبية والإدارية والوثائق', sort_order: 9,
    items: [
      { code: '09-01', title: 'اللوازم المكتبية', sort_order: 1 },
      { code: '09-02', title: 'الطباعة والتصوير', sort_order: 2 },
      { code: '09-03', title: 'الوثائق والسجلات الإدارية', sort_order: 3 },
    ],
  },
  {
    code: '10', title: 'الاتصالات والبريد', sort_order: 10,
    items: [
      { code: '10-01', title: 'الهاتف', sort_order: 1 },
      { code: '10-02', title: 'الإنترنت', sort_order: 2 },
      { code: '10-03', title: 'مصاريف البريد والطرود', sort_order: 3 },
    ],
  },
  {
    code: '11', title: 'التأمينات', sort_order: 11,
    items: [
      { code: '11-01', title: 'تأمين الممتلكات والمباني', sort_order: 1 },
      { code: '11-02', title: 'تأمين المسؤولية المدنية', sort_order: 2 },
      { code: '11-03', title: 'تأمينات أخرى', sort_order: 3 },
    ],
  },
  {
    code: '12', title: 'أجور وأتعاب العمال المؤقتين والخدمات', sort_order: 12,
    items: [
      { code: '12-01', title: 'أجور العمال المؤقتين', sort_order: 1 },
      { code: '12-02', title: 'أتعاب الخدمات الخارجية', sort_order: 2 },
      { code: '12-03', title: 'مصاريف اليد العاملة الموسمية', sort_order: 3 },
    ],
  },
  {
    code: '13', title: 'النشاطات الثقافية والرياضية والترفيهية', sort_order: 13,
    items: [
      { code: '13-01', title: 'الأنشطة الثقافية', sort_order: 1 },
      { code: '13-02', title: 'الأنشطة الرياضية', sort_order: 2 },
      { code: '13-03', title: 'الأنشطة الترفيهية والنوادي المدرسية', sort_order: 3 },
    ],
  },
  {
    code: '14', title: 'التكوين وتحسين المستوى المهني', sort_order: 14,
    items: [
      { code: '14-01', title: 'تكوين الموظفين الإداريين', sort_order: 1 },
      { code: '14-02', title: 'تكوين العمال المهنيين', sort_order: 2 },
      { code: '14-03', title: 'أيام دراسية وندوات تكوينية', sort_order: 3 },
    ],
  },
  {
    code: '15', title: 'المصاريف القضائية والتعويضات', sort_order: 15,
    items: [
      { code: '15-01', title: 'المصاريف القضائية', sort_order: 1 },
      { code: '15-02', title: 'التعويضات المستحقة', sort_order: 2 },
      { code: '15-03', title: 'رسوم ومصاريف إدارية مختلفة', sort_order: 3 },
    ],
  },
  {
    code: '16', title: 'أقسام الرياضة والدراسة (نفقات خاصة)', sort_order: 16,
    items: [
      { code: '16-01', title: 'تجهيزات أقسام الرياضة والدراسة', sort_order: 1 },
      { code: '16-02', title: 'تأطير ومتابعة أقسام الرياضة والدراسة', sort_order: 2 },
      { code: '16-03', title: 'تنقلات أقسام الرياضة والدراسة', sort_order: 3 },
    ],
  },
  {
    code: '17', title: 'الامتحانات والمسابقات المدرسية', sort_order: 17,
    items: [
      { code: '17-01', title: 'تنظيم الامتحانات الرسمية', sort_order: 1 },
      { code: '17-02', title: 'المسابقات والمباريات المدرسية', sort_order: 2 },
      { code: '17-03', title: 'طباعة ومراقبة أوراق الامتحانات', sort_order: 3 },
    ],
  },
  {
    code: '18', title: 'الرحلات والخرجات التربوية', sort_order: 18,
    items: [
      { code: '18-01', title: 'الرحلات التربوية الداخلية', sort_order: 1 },
      { code: '18-02', title: 'الخرجات الميدانية والزيارات العلمية', sort_order: 2 },
      { code: '18-03', title: 'مصاريف تأطير الرحلات والخرجات', sort_order: 3 },
    ],
  },
  {
    code: '19', title: 'الأعياد والمناسبات الوطنية والدينية', sort_order: 19,
    items: [
      { code: '19-01', title: 'إحياء المناسبات الوطنية', sort_order: 1 },
      { code: '19-02', title: 'إحياء المناسبات الدينية', sort_order: 2 },
      { code: '19-03', title: 'حفلات نهاية السنة الدراسية', sort_order: 3 },
    ],
  },
  {
    code: '20', title: 'نفقات أخرى ذات طابع خاص (غير مصنفة)', sort_order: 20,
    items: [
      { code: '20-01', title: 'نفقات استثنائية غير متوقعة', sort_order: 1 },
      { code: '20-02', title: 'نفقات أخرى غير مصنفة', sort_order: 2 },
    ],
  },
];
