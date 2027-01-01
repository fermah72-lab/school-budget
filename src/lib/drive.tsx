import { useEffect, useRef, useState } from 'react';

const CLIENT_ID = '906550892904-s8qq3lk4r2ujlpej6daue4rmn854nrda.apps.googleusercontent.com';
const CFG = 'drive_cfg';
const KEEP = 5;

type Props = { getData: () => Promise<any>; restore: (data: any) => Promise<any> };

const cfg = (): any => { try { return JSON.parse(localStorage.getItem(CFG) || '{}'); } catch { return {}; } };
const save = (patch: any) => { localStorage.setItem(CFG, JSON.stringify({ ...cfg(), ...patch })); window.dispatchEvent(new Event('drive-cfg')); };
const b64 = (u: Uint8Array) => { let s = ''; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode(...u.subarray(i, i + 0x8000)); return btoa(s); };
const unb64 = (s: string) => Uint8Array.from(atob(s), c => c.charCodeAt(0));

async function keyBits(password: string, salt: Uint8Array) {
  const base = await crypto.subtle.importKey('raw', new TextEncoder().encode(password), 'PBKDF2', false, ['deriveBits']);
  return new Uint8Array(await crypto.subtle.deriveBits({ name: 'PBKDF2', salt: salt as any, iterations: 210000, hash: 'SHA-256' }, base, 256));
}
const aes = (raw: Uint8Array) => crypto.subtle.importKey('raw', raw as any, 'AES-GCM', false, ['encrypt', 'decrypt']);

function loadGoogle(): Promise<void> {
  const w = window as any;
  if (w.google?.accounts?.oauth2) return Promise.resolve();
  return new Promise((ok, fail) => {
    const s = document.createElement('script');
    s.src = 'https://accounts.google.com/gsi/client';
    s.onload = () => ok();
    s.onerror = () => { s.remove(); fail(new Error('تعذّر الاتصال بـ Google، تحقق من الإنترنت')); };
    document.head.appendChild(s);
  });
}

// يجب استدعاؤها بعد ضغطة من المستخدم، لأن Google تفتح نافذة
async function signIn(): Promise<void> {
  await loadGoogle();
  return new Promise((ok, fail) => {
    (window as any).google.accounts.oauth2.initTokenClient({
      client_id: CLIENT_ID,
      scope: 'https://www.googleapis.com/auth/drive.file',
      callback: (r: any) => {
        if (!r.access_token) return fail(new Error('لم يتم منح الإذن'));
        save({ token: r.access_token, expires: Date.now() + (Number(r.expires_in) - 60) * 1000 });
        ok();
      },
      error_callback: () => fail(new Error('أُغلقت نافذة الدخول')),
    }).requestAccessToken();
  });
}
const hasToken = () => !!cfg().token && cfg().expires > Date.now();

async function drive(url: string, opts: RequestInit = {}) {
  const res = await fetch(url, { ...opts, headers: { ...(opts.headers || {}), Authorization: `Bearer ${cfg().token}` } });
  if (res.status === 401) save({ token: '', expires: 0 });
  if (!res.ok) throw new Error('خطأ من Google Drive (' + res.status + ')');
  return res;
}

async function listBackups(): Promise<any[]> {
  const q = encodeURIComponent("name contains 'budget-backup' and trashed=false");
  const r = await drive(`https://www.googleapis.com/drive/v3/files?q=${q}&orderBy=createdTime%20desc&pageSize=50&fields=files(id,name,createdTime)`);
  return (await r.json()).files || [];
}

async function snapshot(getData: Props['getData']) {
  const data = await getData();
  const text = JSON.stringify(data);
  const stable = text.replace(/"exported_at":"[^"]*",?/g, '');
  const hash = b64(new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(stable))));
  return { data, text, hash, empty: !(data?.institutions?.length) };
}

let uploading = false;
async function upload(getData: Props['getData']) {
  if (uploading) return;
  uploading = true;
  try {
    const s = await snapshot(getData);
    if (s.empty || s.hash === cfg().lastHash) return;
    const iv = crypto.getRandomValues(new Uint8Array(12));
    const enc = await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, await aes(unb64(cfg().key)), new TextEncoder().encode(s.text));
    const body = JSON.stringify({ app: 'budget-tasier-enc', salt: cfg().salt, iv: b64(iv), data: b64(new Uint8Array(enc)) });
    const name = `budget-backup-${new Date().toISOString().slice(0, 19).replace(/:/g, '-')}.json`;
    const form = new FormData();
    form.append('metadata', new Blob([JSON.stringify({ name })], { type: 'application/json' }));
    form.append('file', new Blob([body], { type: 'application/json' }));
    await drive('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart', { method: 'POST', body: form });
    save({ lastHash: s.hash, lastAt: Date.now() });
    for (const old of (await listBackups()).slice(KEEP)) await drive(`https://www.googleapis.com/drive/v3/files/${old.id}`, { method: 'DELETE' });
  } finally { uploading = false; }
}

export function DriveCard({ getData, restore, restoreOnly }: Props & { restoreOnly?: boolean }) {
  const [c, setC] = useState<any>(cfg);
  const [pw, setPw] = useState('');
  const [msg, setMsg] = useState('');
  const [files, setFiles] = useState<any[] | null>(null);
  const [busy, setBusy] = useState(false);
  useEffect(() => { loadGoogle().catch(() => {}); const f = () => setC(cfg()); window.addEventListener('drive-cfg', f); return () => window.removeEventListener('drive-cfg', f); }, []);
  const run = async (fn: () => Promise<any>) => { setBusy(true); setMsg(''); try { await fn(); } catch (e: any) { setMsg(e.message || 'تعذّرت العملية'); } finally { setBusy(false); } };

  const link = () => run(async () => {
    if (pw.length < 6) throw new Error('كلمة المرور: 6 أحرف على الأقل');
    await signIn();
    const salt = crypto.getRandomValues(new Uint8Array(16));
    save({ salt: b64(salt), key: b64(await keyBits(pw, salt)), linked: true, auto: false, lastHash: '' });
    setPw(''); setMsg('تم الربط. احتفظ بكلمة المرور، فلا يمكن استرجاعها.');
  });
  const now = () => run(async () => { if (!hasToken()) await signIn(); await upload(getData); setMsg('النسخة في Drive محدَّثة.'); });
  const show = () => run(async () => { if (!hasToken()) await signIn(); const l = await listBackups(); setFiles(l); if (!l.length) setMsg('لا توجد نسخ في هذا الحساب.'); });
  const open = (id: string) => run(async () => {
    if (!pw) throw new Error('اكتب كلمة مرور التشفير أولاً');
    const f = await (await drive(`https://www.googleapis.com/drive/v3/files/${id}?alt=media`)).json();
    let data: any;
    try {
      const plain = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: unb64(f.iv) }, await aes(await keyBits(pw, unb64(f.salt))), unb64(f.data));
      data = JSON.parse(new TextDecoder().decode(plain));
    } catch { throw new Error('كلمة المرور غير صحيحة'); }
    if (!window.confirm('ستُستبدل كل بيانات التطبيق بهذه النسخة. هل أنت متأكد؟')) return;
    await restore(data);
    window.location.reload();
  });

  return (
    <div className="card p-5 space-y-3 md:col-span-2">
      <h3 className="font-head font-extrabold">☁️ Google Drive (اختياري)</h3>
      {!restoreOnly && !c.linked && <p className="text-sm">الحفظ في الهاتف يعمل دون ربط. للربط اختر كلمة مرور للتشفير.</p>}
      {(restoreOnly || !c.linked || files) && <input type="password" className="inp" placeholder="كلمة مرور التشفير" value={pw} onChange={e => setPw(e.target.value)} />}
      {!restoreOnly && !c.linked && <button type="button" className="btn-p w-full" disabled={busy} onClick={link}>ربط Google Drive</button>}
      {!restoreOnly && c.linked && <>
        <button type="button" className="btn-p w-full" disabled={busy} onClick={now}>حفظ في Drive الآن</button>
        <label className="flex items-center gap-2 font-bold text-sm"><input type="checkbox" checked={!!c.auto} onChange={e => save({ auto: e.target.checked })} /> حفظ تلقائي بعد كل تعديل</label>
        {c.lastAt && <p className="text-sm">آخر حفظ: {new Date(c.lastAt).toLocaleString('fr-DZ')}</p>}
        <button type="button" className="btn-s w-full" onClick={() => { localStorage.removeItem(CFG); setFiles(null); setC({}); }}>إلغاء الربط</button>
      </>}
      {(restoreOnly || c.linked || !files) && <button type="button" className="btn-s w-full" disabled={busy} onClick={show}>استرجاع نسخة من Drive</button>}
      {files?.map(f => <button key={f.id} type="button" className="btn-s w-full" disabled={busy} onClick={() => open(f.id)}>{new Date(f.createdTime).toLocaleString('fr-DZ')}</button>)}
      {msg && <p className="text-sm font-bold">{msg}</p>}
    </div>
  );
}

// الحفظ التلقائي + واجهة الخروج
export function DriveAgent({ getData }: { getData: Props['getData'] }) {
  const [needTap, setNeedTap] = useState(false);
  const [exit, setExit] = useState(false);
  const [busy, setBusy] = useState(false);
  const [msg, setMsg] = useState('');
  const [done, setDone] = useState(false);
  const leaving = useRef(false);

  useEffect(() => {
    let seen = '', since = 0;
    if (cfg().linked) loadGoogle().catch(() => {});
    const tick = async () => {
      const c = cfg();
      if (!c.linked || !c.auto) return setNeedTap(false);
      try {
        const s = await snapshot(getData);
        if (s.empty || s.hash === c.lastHash) return setNeedTap(false);
        if (s.hash !== seen) { seen = s.hash; since = Date.now(); return; }
        if (Date.now() - since < 120000 || !navigator.onLine) return;
        if (!hasToken()) return setNeedTap(true);
        await upload(getData);
        setNeedTap(false);
      } catch { /* تُعاد المحاولة في الدورة القادمة */ }
    };
    const id = window.setInterval(tick, 30000);
    return () => window.clearInterval(id);
  }, []);

  useEffect(() => {
    // يُضاف حاجز في سجل التصفح عند أول لمسة، فيفتح زر الرجوع واجهة الخروج
    const arm = () => { if (!leaving.current && !history.state?.guard) history.pushState({ guard: true }, ''); };
    const back = () => { if (leaving.current) return; setMsg(''); setExit(true); };
    window.addEventListener('pointerup', arm);
    window.addEventListener('popstate', back);
    return () => { window.removeEventListener('pointerup', arm); window.removeEventListener('popstate', back); };
  }, []);

  const leave = () => { leaving.current = true; setExit(false); setDone(true); window.close(); };
  const yes = async () => {
    setBusy(true); setMsg('');
    try {
      if (cfg().linked) {
        if (!navigator.onLine) throw new Error('لا يوجد إنترنت. بياناتك محفوظة في الهاتف وستُرفع لاحقاً.');
        if (!hasToken()) await signIn();
        await upload(getData);
      } else {
        const s = await snapshot(getData);
        const a = document.createElement('a');
        a.href = URL.createObjectURL(new Blob([s.text], { type: 'application/json' }));
        a.download = 'budget-backup.json';
        a.click();
      }
      leave();
    } catch (e: any) { setMsg(e.message); } finally { setBusy(false); }
  };

  return (
    <>
      {needTap && <button type="button" className="fixed bottom-20 left-3 right-3 z-40 btn-p" onClick={async () => { try { await signIn(); await upload(getData); setNeedTap(false); } catch { /* يبقى الزر ظاهراً */ } }}>☁️ اضغط للمزامنة مع Drive</button>}
      {done && <div className="fixed inset-0 z-[100] bg-black/80 grid place-items-center p-4">
        <div className="card p-5 space-y-3 w-full max-w-sm text-center">
          <h3 className="font-head font-black text-lg">يمكنك الخروج الآن ✅</h3>
          <p className="text-sm">اضغط زر الرجوع ◀ مرة أخرى، أو زر الهاتف الرئيسي.</p>
          <button type="button" className="btn-s w-full" onClick={() => { leaving.current = false; setDone(false); }}>العودة إلى التطبيق</button>
        </div>
      </div>}
      {exit && <div className="fixed inset-0 z-[100] bg-black/60 grid place-items-center p-4">
        <div className="card p-5 space-y-3 w-full max-w-sm">
          <h3 className="font-head font-black text-lg">هل تريد الخروج؟</h3>
          {msg && <p className="text-sm font-bold text-red-600">{msg}</p>}
          <button type="button" className="btn-p w-full" disabled={busy} onClick={yes}>{busy ? 'جارٍ الحفظ...' : cfg().linked ? 'نعم، احفظ في Drive واخرج' : 'نعم، احفظ نسخة في الهاتف واخرج'}</button>
          {msg && <button type="button" className="btn-s w-full" onClick={leave}>خروج دون رفع</button>}
          <button type="button" className="btn-s w-full" disabled={busy} onClick={() => { history.pushState({ guard: true }, ''); setExit(false); }}>لا، ابقَ</button>
        </div>
      </div>}
    </>
  );
}
