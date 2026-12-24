import { useState } from 'react';
import { DEFAULT_REVENUE_CHAPTERS, DEFAULT_EXPENSE_CHAPTERS } from '../lib/defaultTemplate';

interface LegalInfoButtonProps {
  code: string;
  budgetType: 'revenue' | 'expense';
  title?: string;
}

function findLegalNote(code: string, budgetType: 'revenue' | 'expense'): string | undefined {
  const chapters = budgetType === 'revenue' ? DEFAULT_REVENUE_CHAPTERS : DEFAULT_EXPENSE_CHAPTERS;
  for (const ch of chapters) {
    if (ch.code === code) return ch.note;
    for (const it of ch.items) {
      if (it.code === code) return it.note;
    }
  }
  return undefined;
}

export function LegalInfoButton({ code, budgetType, title }: LegalInfoButtonProps) {
  const [open, setOpen] = useState(false);
  const note = findLegalNote(code, budgetType);

  if (!note) return null;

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
        className="inline-flex items-center justify-center w-5 h-5 mr-1.5 rounded-full bg-blue-100 text-blue-700 hover:bg-blue-200 text-xs font-bold leading-none transition-colors shrink-0"
      >
        ⓘ
      </button>

      {open && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4"
          onClick={() => setOpen(false)}
          dir="rtl"
        >
          <div
            className="w-full max-w-md rounded-2xl bg-white p-5 shadow-xl text-right"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-center justify-between border-b pb-3 mb-3">
              <h3 className="font-bold text-gray-900 text-base">
                السند القانوني والملاحظات ({code})
              </h3>
              <button
                type="button"
                onClick={() => setOpen(false)}
                className="text-gray-400 hover:text-gray-700 text-xl leading-none px-1"
                aria-label="إغلاق"
              >
                ×
              </button>
            </div>
            {title && <p className="text-sm font-semibold text-blue-800 mb-2">{title}</p>}
            <p className="text-sm text-gray-700 leading-relaxed whitespace-pre-line">{note}</p>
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

