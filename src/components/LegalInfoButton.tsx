import { useState } from 'react';
import { DEFAULT_REVENUE_CHAPTERS, DEFAULT_EXPENSE_CHAPTERS } from '../lib/defaultTemplate';

interface LegalInfoButtonProps {
  code: string;
  budgetType: 'revenue' | 'expense';
  title?: string;
}

function normalizeCode(raw: string): string {
  const s = String(raw || '').trim();
  // إذا كان رمز باب مثل "1" أو "01" نوحّده لرقمين مثل "01"
  if (/^\d+$/.test(s)) return s.padStart(2, '0');
  // إذا كان رمز مادة مثل "1-1" أو "01-01" نوحّد كل جزء لرقمين
  if (/^\d+-\d+$/.test(s)) {
    const [a, b] = s.split('-');
    return `${a.padStart(2, '0')}-${b.padStart(2, '0')}`;
  }
  return s;
}

function findLegalNote(code: string, budgetType: 'revenue' | 'expense'): string | undefined {
  const target = normalizeCode(code);
  const chapters = budgetType === 'revenue' ? DEFAULT_REVENUE_CHAPTERS : DEFAULT_EXPENSE_CHAPTERS;
  for (const ch of chapters) {
    if (normalizeCode(ch.code) === target) return ch.note;
    for (const it of ch.items) {
      if (normalizeCode(it.code) === target) return it.note || ch.note;
    }
  }
  return undefined;
}

export function LegalInfoButton({ code, budgetType, title }: LegalInfoButtonProps) {
  const [open, setOpen] = useState(false);
  const specificNote = findLegalNote(code, budgetType);
  const note =
    specificNote ||
    'مُدرج ضمن المدونة الرسمية لميزانية التسيير (مدونة 2019 وتحديثاتها والمنشور الوزاري رقم 13/2026 المؤرخ في 15 فبراير 2026). لا توجد ملاحظة استثنائية خاصة مسجَّلة لهذا الباب أو المادة حالياً.';

  return (
    <>
      <button
        type="button"
        onClick={(e) => {
          e.stopPropagation();
          setOpen(true);
        }}
        title="معلومات والسند القانوني"
        aria-label={`معلومات والسند القانوني لـ ${code}`}
        className="inline-flex items-center justify-center w-5 h-5 mr-1.5 rounded-full bg-blue-100 text-blue-700 hover:bg-blue-200 dark:bg-sky-900/50 dark:text-sky-300 dark:hover:bg-sky-800/60 text-xs font-bold leading-none transition-colors shrink-0"
      >
        ⓘ
      </button>

      {open && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4"
          onClick={() => setOpen(false)}
          dir="rtl"
          role="dialog"
          aria-modal="true"
        >
          <div
            className="card w-full max-w-md rounded-2xl p-5 shadow-xl text-right"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-center justify-between border-b border-gray-200 dark:border-[#24375c] pb-3 mb-3">
              <h3 className="font-bold text-base">
                السند القانوني والملاحظات ({code})
              </h3>
              <button
                type="button"
                onClick={() => setOpen(false)}
                className="text-gray-400 hover:text-gray-700 dark:hover:text-gray-200 text-xl leading-none px-1"
                aria-label="إغلاق"
              >
                ×
              </button>
            </div>
            {title && (
              <p className="text-sm font-semibold text-blue-800 dark:text-sky-300 mb-2">
                {title}
              </p>
            )}
            <p className="text-sm leading-relaxed whitespace-pre-line">{note}</p>
            <div className="mt-5 flex justify-end">
              <button
                type="button"
                onClick={() => setOpen(false)}
                className="rounded-xl bg-blue-600 px-4 py-2 text-sm font-semibold text-white hover:bg-blue-700"
              >
                إغلاق
              </button>
            </div>
          </div>
        </div>
      )}
    </>
  );
}
