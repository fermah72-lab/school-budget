import { useCallback, useEffect, useRef, useState } from 'react';

export interface VoiceCommandResult {
  rawText: string;
  section?: 'dashboard' | 'revenues' | 'expenses' | 'transfers' | 'credits' | 'settings';
  amount?: string;
  subject?: string;
}

interface SpeechRecognitionAlternativeLike {
  transcript: string;
}

interface SpeechRecognitionResultLike {
  [index: number]: SpeechRecognitionAlternativeLike;
  length: number;
}

interface SpeechRecognitionEventLike {
  results: ArrayLike<SpeechRecognitionResultLike>;
}

interface SpeechRecognitionLike {
  lang: string;
  interimResults: boolean;
  maxAlternatives: number;
  onresult: ((event: SpeechRecognitionEventLike) => void) | null;
  onerror: (() => void) | null;
  onend: (() => void) | null;
  start: () => void;
  stop: () => void;
}

export function parseArabicBudgetCommand(text: string): VoiceCommandResult {
  const normalized = text.trim();
  const lower = normalized.toLowerCase();

  let section: VoiceCommandResult['section'];
  if (normalized.includes('لوحة') || normalized.includes('الرئيسية')) section = 'dashboard';
  else if (normalized.includes('إيراد') || normalized.includes('ايراد')) section = 'revenues';
  else if (normalized.includes('نفق') || normalized.includes('مصروف')) section = 'expenses';
  else if (normalized.includes('تحويل')) section = 'transfers';
  else if (normalized.includes('تخصيص') || normalized.includes('اعتماد')) section = 'credits';
  else if (normalized.includes('إعداد') || normalized.includes('اعداد')) section = 'settings';

  const digitsMatch = normalized
    .replace(/[٠-٩]/g, (d) => String(d.charCodeAt(0) - 1632))
    .match(/\d+(?:[.,]\d+)?/);
  const amount = digitsMatch ? digitsMatch[0].replace(',', '.') : undefined;

  return {
    rawText: normalized,
    section,
    amount,
    subject: lower ? normalized : undefined,
  };
}

export function useVoiceAssistant(lang = 'ar-DZ') {
  const recognitionRef = useRef<SpeechRecognitionLike | null>(null);
  const [listening, setListening] = useState(false);
  const [supported, setSupported] = useState(false);
  const [lastResult, setLastResult] = useState<VoiceCommandResult | null>(null);
  const [error, setError] = useState('');

  useEffect(() => {
    if (typeof window === 'undefined') return;
    const w = window as unknown as {
      SpeechRecognition?: new () => SpeechRecognitionLike;
      webkitSpeechRecognition?: new () => SpeechRecognitionLike;
    };
    const Ctor = w.SpeechRecognition || w.webkitSpeechRecognition;
    setSupported(Boolean(Ctor));
  }, []);

  const startListening = useCallback(
    (onResult?: (res: VoiceCommandResult) => void) => {
      if (typeof window === 'undefined') return;
      const w = window as unknown as {
        SpeechRecognition?: new () => SpeechRecognitionLike;
        webkitSpeechRecognition?: new () => SpeechRecognitionLike;
      };
      const Ctor = w.SpeechRecognition || w.webkitSpeechRecognition;
      if (!Ctor) {
        setError('الإملاء الصوتي غير مدعوم في هذا المتصفح');
        return;
      }

      try {
        recognitionRef.current?.stop();
        const rec = new Ctor();
        rec.lang = lang;
        rec.interimResults = false;
        rec.maxAlternatives = 1;

        rec.onresult = (event) => {
          const transcript = event.results?.[0]?.[0]?.transcript || '';
          const parsed = parseArabicBudgetCommand(transcript);
          setLastResult(parsed);
          onResult?.(parsed);
        };
        rec.onerror = () => setError('تعذّر التقاط الصوت');
        rec.onend = () => setListening(false);

        recognitionRef.current = rec;
        setError('');
        setListening(true);
        rec.start();
      } catch {
        setListening(false);
        setError('تعذّر تشغيل الميكروفون');
      }
    },
    [lang]
  );

  const stopListening = useCallback(() => {
    recognitionRef.current?.stop();
    setListening(false);
  }, []);

  return { supported, listening, lastResult, error, startListening, stopListening };
}
