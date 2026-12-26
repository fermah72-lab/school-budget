export interface VoiceCommandResult {
  rawText: string;
  section?: 'dashboard' | 'revenues' | 'expenses' | 'transfers' | 'credits' | 'settings';
  amount?: string;
  subject?: string;
}

export function useVoiceAssistant(lang = 'ar-DZ') {
  // ...
}
```[span_2](start_span)[span_2](end_span)

### 2. في `src/App.tsx`
* حدّث سطر الاستيراد (حوالي السطر 23):
```ts
import { useVoiceAssistant, type VoiceCommandResult } from './lib/useVoiceAssistant';

