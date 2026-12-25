export type SoundKind = 'success' | 'warning' | 'guide' | 'error';

const SOUND_PREF_KEY = 'dz-school-budget-sound-fx-v1';

export function isSoundEnabled(): boolean {
  try {
    const raw = localStorage.getItem(SOUND_PREF_KEY);
    return raw === null ? true : raw === '1';
  } catch {
    return true;
  }
}

export function setSoundEnabled(enabled: boolean): void {
  try {
    localStorage.setItem(SOUND_PREF_KEY, enabled ? '1' : '0');
  } catch {
    // ignore storage errors
  }
}

function getAudioContext(): AudioContext | null {
  if (typeof window === 'undefined') return null;
  const Ctx =
    window.AudioContext ||
    (window as unknown as { webkitAudioContext?: typeof AudioContext }).webkitAudioContext;
  return Ctx ? new Ctx() : null;
}

function playTone(
  ctx: AudioContext,
  freq: number,
  startOffset: number,
  duration: number,
  type: OscillatorType,
  peakGain: number
): void {
  const now = ctx.currentTime + startOffset;
  const osc = ctx.createOscillator();
  const gain = ctx.createGain();

  osc.type = type;
  osc.frequency.setValueAtTime(freq, now);

  gain.gain.setValueAtTime(0.0001, now);
  gain.gain.exponentialRampToValueAtTime(peakGain, now + 0.015);
  gain.gain.exponentialRampToValueAtTime(0.0001, now + duration);

  osc.connect(gain);
  gain.connect(ctx.destination);

  osc.start(now);
  osc.stop(now + duration + 0.02);
}

export function playSoundFx(kind: SoundKind): void {
  if (!isSoundEnabled()) return;
  const ctx = getAudioContext();
  if (!ctx) return;

  try {
    if (kind === 'success') {
      playTone(ctx, 587.33, 0, 0.11, 'sine', 0.07);
      playTone(ctx, 880, 0.09, 0.16, 'triangle', 0.07);
    } else if (kind === 'warning') {
      playTone(ctx, 330, 0, 0.13, 'sawtooth', 0.045);
      playTone(ctx, 277.18, 0.14, 0.18, 'sawtooth', 0.045);
    } else if (kind === 'guide') {
      playTone(ctx, 523.25, 0, 0.08, 'sine', 0.05);
      playTone(ctx, 659.25, 0.07, 0.1, 'sine', 0.045);
    } else {
      playTone(ctx, 220, 0, 0.22, 'sine', 0.06);
    }

    window.setTimeout(() => {
      ctx.close().catch(() => {});
    }, 650);
  } catch {
    // ignore Web Audio restrictions
  }
}

