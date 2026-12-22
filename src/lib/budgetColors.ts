// الجزء ب: نظام ألوان وعتبات موحَّد لكل مؤشرات النِّسب المالية في التطبيق — كل العتبات والألوان
// مجمَّعة هنا في مكان واحد فقط، لتسهيل تعديلها لاحقاً دون البحث عبر كل الملف. هذا ملف عرض/تصنيف
// لوني بحت — لا يُعاد حساب أي نسبة هنا ولا يُغيَّر مصدرها: كل الدوال تستقبل نسبة مئوية جاهزة
// محسوبة مسبقاً في src/lib/calc.ts (غير المعدَّل إطلاقاً) وتُرجع فقط اللون/التصنيف المناسب لها.

export const BUDGET_COLORS = {
  green: '#16a34a',
  yellow: '#eab308',
  orange: '#f97316',
  red: '#dc2626',
} as const;

// نسبة استهلاك الميزانية (الملتزم ÷ الاعتماد الحاكم) — عكس منطق التخصيص تماماً: الأخضر يعني عدم
// استهلاك (جيد)، والأحمر يعني اقتراباً من الاستنفاد الكامل أو تجاوزه (خطر). تُستعمل في دائرة
// النسبة وأشرطة النفقات بلوحة القيادة وفي شاشة تفاصيل النفقات.
//   < 50%            أخضر
//   50% إلى < 70%    أصفر
//   70% إلى < 90%    برتقالي
//   90% فما فوق       أحمر
//   فوق 100% (تجاوز)  أحمر وامض + تنبيه — استعملوا isConsumptionOverrun أدناه لتفعيل الوميض
export function consumptionColor(pct: number): string {
  if (pct >= 90) return BUDGET_COLORS.red;
  if (pct >= 70) return BUDGET_COLORS.orange;
  if (pct >= 50) return BUDGET_COLORS.yellow;
  return BUDGET_COLORS.green;
}
export function isConsumptionOverrun(pct: number): boolean {
  return pct > 100;
}

// نسبة التخصيص (شاشة تخصيص اعتمادات النفقات فقط) — عكس نسبة الاستهلاك بالكامل: الأخضر هنا يعني
// تخصيصاً كاملاً سليماً (100%)، والأحمر يعني غياب التخصيص أو ضعفه الشديد.
//   = 0%                 أحمر (لا يوجد تخصيص إطلاقاً)
//   > 0% و < 30%          أحمر
//   30% إلى 50%           برتقالي
//   أكبر من 50% وأقل من 100%  أصفر
//   = 100%                أخضر (التخصيص سليم)
// تجاوز فعلي للإيرادات المحصَّلة أو السقف اليدوي (overrun=true من المستدعي، مثل isOverrun القادمة
// من computeDistributionSummary في calc.ts) يُجبر اللون على أحمر دائماً بصرف النظر عن النسبة
// الحسابية — استعملوا مع budgetOverrunBlinkClass لتفعيل الوميض في هذه الحالة.
export function allocationColor(pct: number, overrun?: boolean): string {
  if (overrun) return BUDGET_COLORS.red;
  if (pct >= 100) return BUDGET_COLORS.green;
  if (pct > 50) return BUDGET_COLORS.yellow;
  if (pct >= 30) return BUDGET_COLORS.orange;
  return BUDGET_COLORS.red; // يغطي 0% وكل ما بين 0% و30%
}

// فئة CSS موحَّدة لوميض التجاوز (استهلاك فوق 100% أو تخصيص متجاوز للسقف) — معرَّفة في
// src/index.css بدورة أقل من 3 وميضات في الثانية، وتتحول تلقائياً لحمراء ثابتة بإطار دون أي وميض
// عند تفعيل المستخدم لتفضيل تقليل الحركة (prefers-reduced-motion).
export const BUDGET_OVERRUN_BLINK_CLASS = 'budget-overrun-blink';
