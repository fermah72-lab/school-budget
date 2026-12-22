// البند 3: عرض المبالغ أثناء الكتابة مفصولة كل ثلاث خانات بمسافة (مثل "480 000" أو "48 000,50")،
// حتى تظهر الأصفار بوضوح عند إدخال أي مبلغ في التطبيق. هذا ملف عرض/تنسيق فقط — لا يُعاد تعريف أي
// منطق تحويل مالي هنا: القيمة الفعلية المحفوظة تبقى تُحسب دائماً بـ toCentimes (من money.ts) على
// النص المعروض نفسه، لأن toCentimes يتسامح أصلاً مع الفواصل البيضاء (\s تطابق أيضاً المسافة
// الفاصلة بين المجموعات هنا) وفاصلة عشرية واحدة — فلا يتغيّر أي حساب موجود، فقط طريقة العرض.

const ARABIC_INDIC_DIGITS = '٠١٢٣٤٥٦٧٨٩';

// يحوّل الأرقام الهندية (٠-٩) إلى أرقام لاتينية مكافئة — toCentimes في money.ts لا يتعرّف إلا على
// 0-9 لاتينية، فيجب تطبيع أي رقم هندي قبل أن يصل إلى القيمة المعروضة/المحفوظة.
function normalizeDigits(s: string): string {
  return s.replace(/[٠-٩]/g, (d) => String(ARABIC_INDIC_DIGITS.indexOf(d)));
}

// ينسّق نصّ إدخال مبلغ خام (قد يحتوي أرقاماً لاتينية أو هندية، فاصلة أو نقطة عشرية، أو أي رمز آخر
// أُدخل بالخطأ) إلى نص عرض نظيف: أرقام لاتينية فقط، مجموعة كل ثلاث خانات من اليمين بمسافة، وفاصلة
// عشرية واحدة (دائماً ",") بحد أقصى خانتين بعدها — أي رمز آخر (حروف، إشارة سالب، فاصلة/نقطة ثانية)
// يُحذف تماماً بصمت دون رفض الإدخال، تماشياً مع "تمنع أي رمز آخر".
export function formatAmountInput(raw: string): string {
  if (!raw) return '';
  const normalized = normalizeDigits(raw);

  // عند اللصق أو وجود أكثر من فاصل واحد في النص (مثال: "1,234.50" أو "1.234,50"): كان يُعتمد أول
  // فاصل يُصادَف كعشري دائماً، فيُنتج من "1,234.50" نتيجة خاطئة "1,23" (يُهمَل كل ما بعد أول فاصل
  // باعتباره كسراً عشرياً مقتطَعاً لخانتين، فتضيع خانة الآلاف كاملة). الفاصل العشري الحقيقي الوحيد
  // هو آخر فاصل في النص، وبشرط أن يتبعه رقم أو رقمان فقط (كسر عشري صالح)؛ وما قبله فواصل آلاف
  // تُحذف بصمت (أرقامها تُدمَج في الجزء الصحيح). إن تبع آخر فاصل صفر أو 3 خانات فأكثر، فلا فاصل
  // عشري إطلاقاً، وتُعامَل كل الفواصل كفواصل آلاف (مثال: "1,234,567" تبقى عدداً صحيحاً 1234567).
  // حالة الفاصل الواحد (الأكثر شيوعاً أثناء الكتابة العادية حرفاً بحرف) تبقى كما كانت تماماً دون
  // أي تغيير: يُعتمد دائماً عشرياً، وتُقتطع الخانات الزائدة عن اثنتين.
  const sepPositions: number[] = [];
  for (let i = 0; i < normalized.length; i++) if (normalized[i] === ',' || normalized[i] === '.') sepPositions.push(i);
  let decimalSepPos = -1;
  if (sepPositions.length === 1) {
    decimalSepPos = sepPositions[0];
  } else if (sepPositions.length >= 2) {
    const last = sepPositions[sepPositions.length - 1];
    const digitsAfterLast = normalized.slice(last + 1).replace(/[^0-9]/g, '').length;
    if (digitsAfterLast === 1 || digitsAfterLast === 2) decimalSepPos = last;
  }

  let intDigits = '';
  let decDigits = '';
  let seenSep = false;
  for (let i = 0; i < normalized.length; i++) {
    const ch = normalized[i];
    if (ch >= '0' && ch <= '9') {
      if (!seenSep) intDigits += ch;
      else if (decDigits.length < 2) decDigits += ch;
    } else if ((ch === ',' || ch === '.') && i === decimalSepPos && !seenSep) {
      seenSep = true;
    }
    // أي فاصل آخر غير الفاصل العشري المحدَّد أعلاه (فواصل آلاف زائدة من اللصق)، أو أي حرف آخر
    // (حروف، إشارات، مسافات متكررة...)، يُتجاهل تماماً بصمت.
  }
  const grouped = intDigits.replace(/\B(?=(\d{3})+(?!\d))/g, ' ');
  if (!seenSep) return grouped;
  return `${grouped},${decDigits}`;
}

// عدد الخانات الرقمية (بعد تطبيع الأرقام الهندية، بصرف النظر عن أي رمز تنسيق) الواقعة قبل موضع
// معيّن ضمن نص — تُستعمل لحساب أين يجب أن يعود المؤشر بعد إعادة التنسيق، كي لا يُفاجأ المستخدم
// بقفز المؤشر إلى نهاية الحقل أثناء التعديل في منتصف رقم طويل.
function digitsBefore(text: string, pos: number): number {
  return normalizeDigits(text.slice(0, pos)).replace(/[^0-9]/g, '').length;
}

// يُستدعى من onChange لأي حقل إدخال مبلغ: يُعيد صياغة القيمة المعروضة فوراً، ثم يُعيد وضع المؤشر
// في موضعه المنطقي الصحيح (بعد نفس عدد الخانات الرقمية التي كانت قبله قبل إعادة التنسيق) بدل أن
// يُترك القفز الافتراضي للمؤشر إلى نهاية الحقل عند كل ضغطة زر، وهو ما يربك الكتابة والتعديل في
// منتصف رقم طويل.
export function handleAmountInputChange(
  e: { target: HTMLInputElement },
  setValue: (formatted: string) => void
): void {
  const el = e.target;
  const raw = el.value;
  const cursorPos = el.selectionStart ?? raw.length;
  const digitsBeforeCursor = digitsBefore(raw, cursorPos);
  // عندما يكون آخر حرف وقع قبل المؤشر غير رقمي مباشرة (مثل الفاصلة العشرية التي كتبها المستخدم
  // للتو)، يجب أن يستقر المؤشر بعد رمز التنسيق المقابل لها في النص المُعاد تنسيقه أيضاً، لا قبله —
  // وإلا يُدرَج أي رقم تالٍ في الخانة الخطأ (قبل الفاصلة بدل بعدها)، وهو الخلل المُصحَّح هنا.
  const lastCharWasSeparator = cursorPos > 0 && !(raw[cursorPos - 1] >= '0' && raw[cursorPos - 1] <= '9');
  const formatted = formatAmountInput(raw);
  setValue(formatted);
  requestAnimationFrame(() => {
    if (!document.body.contains(el)) return;
    if (digitsBeforeCursor === 0 && !lastCharWasSeparator) { try { el.setSelectionRange(0, 0); } catch { /* ignore */ } return; }
    let count = 0, pos = formatted.length;
    for (let i = 0; i < formatted.length; i++) {
      if (formatted[i] >= '0' && formatted[i] <= '9') {
        count++;
        if (count === digitsBeforeCursor) { pos = i + 1; break; }
      }
    }
    if (lastCharWasSeparator) {
      while (pos < formatted.length && !(formatted[pos] >= '0' && formatted[pos] <= '9')) pos++;
    }
    try { el.setSelectionRange(pos, pos); } catch { /* ignore */ }
  });
}
