import { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import { LegalInfoButton } from './components/LegalInfoButton';
import {
  LayoutDashboard, TrendingUp, TrendingDown, ArrowLeftRight, FolderTree, CalendarRange, FileBarChart,
  History, DatabaseBackup, Users, Settings, LogOut, Plus, Pencil, Ban, Trash2, Search, Printer,
  FileSpreadsheet, X, Check, AlertTriangle, Download, Upload, Landmark, User, WifiOff, Eye, EyeOff,
  Sun, Moon, MonitorSmartphone, Building2, Repeat, ShieldAlert, Wallet, Gauge, Split, ChevronDown, Menu, RotateCcw,
  RefreshCw, Receipt, MoreVertical, Lock, Unlock, Sparkles, Mic, MicOff
} from 'lucide-react';
import * as localDb from './lib/localDb';
import { DriveCard, DriveAgent } from './lib/drive';

const driveData = () => api('/api/backup?all=1');
const driveRestore = (data: any) => api('/api/backup', { method: 'POST', body: JSON.stringify({ data, confirm: true, fullSystemRestore: true }) });
import { toCentimes, fromCentimes, fmtDZD as rawFmtDZD, todayStr, fmtDateTime, ltrCode } from './lib/money';
function fmtDZD(centimes: number): string {
  const s = rawFmtDZD(centimes);
  const clean = s.replace(/دج/g, '').trim();
  return `\u2067\u2066${clean}\u2069 دج\u2069`;
}
import { formatAmountInput, handleAmountInputChange } from './lib/amountInput';
import { computeItemStats, sumStats, sortItemsOfficialOrder, sortChaptersOfficialOrder, computeDistributionSummary } from './lib/calc';
import { consumptionColor, isConsumptionOverrun, allocationColor, BUDGET_OVERRUN_BLINK_CLASS } from './lib/budgetColors';
import './css/waterRipple.css';
import { isSoundEnabled, playSoundFx, setSoundEnabled } from './lib/soundFx';
import { useVoiceAssistant, type VoiceCommandResult } from './lib/useVoiceAssistant';

type Section = 'closing' | 'dashboard'|'revenues'|'expenses'|'transfers'|'classification'|'credits'|'years'|'reports'|'audit'|'backup'|'settings'|'institutions';
const CACHE_KEY_PREFIX = 'dz-school-budget-cache-v1';
const SETTINGS_KEY = 'dz-school-budget-settings-v1';
const THEME_KEY = 'dz-school-budget-theme-v1';
const INSTITUTION_KEY = 'dz-school-budget-institution-v1';

// Day/night mode: 'system' auto-follows the phone/OS setting live, or force 'light'/'dark' manually.
function useTheme() {
  // الهوية البصرية المرجعية (الخلفية الكحلية الداكنة والبطاقات الزرقاء الداكنة) هي المظهر
  // الافتراضي الدائم للتطبيق عند أول استعمال — وليست تابعة لإعداد نظام تشغيل الزائر، تماماً كما في
  // التصميم المرجعي القديم — مع إبقاء التبديل اليدوي (فاتح/داكن/تلقائي) متاحاً بالكامل كما كان.
  const [mode, setModeState] = useState<'system' | 'light' | 'dark'>(() => {
    const saved = localStorage.getItem(THEME_KEY);
    return saved === 'light' || saved === 'dark' || saved === 'system' ? saved : 'dark';
  });
  const [systemDark, setSystemDark] = useState(() => window.matchMedia?.('(prefers-color-scheme: dark)').matches ?? false);
  useEffect(() => {
    const mq = window.matchMedia('(prefers-color-scheme: dark)');
    const handler = (e: MediaQueryListEvent) => setSystemDark(e.matches);
    mq.addEventListener ? mq.addEventListener('change', handler) : (mq as any).addListener(handler);
    return () => { mq.removeEventListener ? mq.removeEventListener('change', handler) : (mq as any).removeListener(handler); };
  }, []);
  const resolved = mode === 'system' ? (systemDark ? 'dark' : 'light') : mode;
  useEffect(() => { document.documentElement.classList.toggle('dark', resolved === 'dark'); }, [resolved]);
  const setMode = (m: 'system' | 'light' | 'dark') => { setModeState(m); localStorage.setItem(THEME_KEY, m); };
  return { mode, resolved, setMode };
}
function ThemeToggle({ theme, className, iconOnly }: any) {
  const order: ('system' | 'light' | 'dark')[] = ['system', 'light', 'dark'];
  const icon: any = { system: MonitorSmartphone, light: Sun, dark: Moon };
  const label: any = { system: 'تلقائي (حسب الهاتف)', light: 'فاتح', dark: 'داكن' };
  const Icon = icon[theme.mode];
  const next = () => theme.setMode(order[(order.indexOf(theme.mode) + 1) % order.length]);
  if (iconOnly) {
    return <button type="button" className={`btn-s !px-2.5 ${className || ''}`} title={`المظهر: ${label[theme.mode]} — اضغط للتبديل (فاتح/داكن/تلقائي)`} aria-label="تبديل المظهر" onClick={next}>
      <Icon size={18} />
    </button>;
  }
  return <button type="button" className={`btn-s flex items-center gap-1.5 ${className || ''}`} title="المظهر: فاتح / داكن / تلقائي حسب إعدادات الهاتف" onClick={next}>
    <Icon size={16} /><span className="text-[12.5px]">{label[theme.mode]}</span>
  </button>;
}

// التحول إلى وضع محلي بالكامل (Local-First): لا توجد جلسة خادم أو مستخدم خارجي متعدد بعد الآن
// — التطبيق دفتر شخصي واحد للمسيّر المالي نفسه، فلا حاجة لأي جلسة أو دور (الجميع دائماً «مدير»
// فعلياً من بياناته المحفوظة محلياً). سجل «العمليات والتعديلات» (audit log) يُحفظ محلياً عبر
// getSetting/setSetting العامة المُصدرة من localDb.ts (دون الحاجة لإضافة مخزن جديد له في الملف)
// بنفس بنية السجل المعتمدة سابقاً (entity_type/entity_id/action/reason/old_value/new_value/
// user_email/created_at)، محدودة بآخر 1000 سجل لتفادي نمو غير محدود عبر السنين.
const LOCAL_PROFILE = { id: 1, email: 'local-user', full_name: 'المسيّر المالي', role: 'admin', is_active: true };
async function writeAudit(fiscalYearId: number | null, entityType: string, entityId: any, action: string, oldValue?: any, newValue?: any, reason?: string) {
  const current = (await localDb.getSetting<any[]>('audit_log')) || [];
  const entry = {
    id: (current.reduce((m: number, a: any) => Math.max(m, a.id || 0), 0)) + 1,
    fiscal_year_id: fiscalYearId, entity_type: entityType, entity_id: entityId, action,
    old_value: oldValue !== undefined && oldValue !== null ? String(oldValue).slice(0, 2000) : null,
    new_value: newValue !== undefined && newValue !== null ? String(newValue).slice(0, 2000) : null,
    reason: reason || '', user_email: LOCAL_PROFILE.full_name, created_at: new Date().toISOString(),
  };
  current.unshift(entry);
  await localDb.setSetting('audit_log', current.slice(0, 1000));
  return entry;
}

// المؤسسة النشطة تُتابَع هنا (تُضبط من Shell عند كل تبديل)، تماماً كما كانت سابقاً.
let ACTIVE_INSTITUTION_ID: number | null = null;
function setActiveInstitutionId(id: number | null) { ACTIVE_INSTITUTION_ID = id; }

// البند 1 (هذه الدفعة): موجّه محلي كامل يحل محل استدعاءات fetch('/api/...') السابقة بالكامل —
// نفس توقيع الدالة (api(path, opts)) ونفس أشكال الطلب/الاستجابة التي تعتمدها كل نقطة استدعاء في
// الواجهة دون تغيير، لكن التنفيذ الداخلي يستعمل localDb (IndexedDB) حصراً بدل أي طلب شبكة نحو
// /api/* أو Supabase.
async function api(path: string, opts: RequestInit = {}): Promise<any> {
  const method = (opts.method || 'GET').toUpperCase();
  const [pathname, qs] = path.split('?');
  const params = new URLSearchParams(qs || '');
  let body: any = {};
  if (typeof opts.body === 'string') { try { body = JSON.parse(opts.body); } catch { body = {}; } }
  const institutionIdParam = params.get('institution_id');
  const institutionId = institutionIdParam ? Number(institutionIdParam) : (ACTIVE_INSTITUTION_ID ?? undefined);

  // --- /api/institutions ---------------------------------------------------------------------
  if (pathname === '/api/institutions') {
    if (method === 'GET') {
      const rows = await localDb.listInstitutions();
      const out = [];
      for (const inst of rows as any[]) {
        const years = await localDb.listFiscalYears(Number(inst.id));
        out.push({ ...inst, fiscal_years_count: years.length });
      }
      return out;
    }
    if (method === 'POST') {
      if (!body.name || !String(body.name).trim()) throw new Error('الاسم الرسمي للمؤسسة إجباري');
      const { institution } = await localDb.createInstitution({ name: body.name, type: body.type || 'ثانوية', code: body.code, wilaya: body.wilaya, commune: body.commune });
      await writeAudit(null, 'institution', institution.id, 'create', null, JSON.stringify(institution), '');
      return institution;
    }
    if (method === 'PUT') {
      const old = await localDb.getById(localDb.STORES.institutions, Number(body.id));
      if (!old) throw new Error('المؤسسة غير موجودة');
      const patch: any = {};
      for (const k of ['name', 'type', 'wilaya', 'commune', 'code', 'is_active']) if (body[k] !== undefined) patch[k] = body[k];
      const updated = await localDb.updateInstitution(Number(body.id), patch);
      await writeAudit(null, 'institution', body.id, body.is_active === false ? 'deactivate' : 'update', JSON.stringify(old), JSON.stringify(updated), body.reason || '');
      return updated;
    }
    if (method === 'DELETE') {
      const years = await localDb.listFiscalYears(Number(body.id));
      if (years.length > 0) throw new Error(`لا يمكن حذف هذه المؤسسة: ترتبط بها ${years.length} سنة مالية وبيانات مالية. استخدم «تعطيل المؤسسة» بدلاً من الحذف.`);
      const old = await localDb.getById(localDb.STORES.institutions, Number(body.id));
      await localDb.remove(localDb.STORES.institutions, Number(body.id));
      await writeAudit(null, 'institution', body.id, 'delete', JSON.stringify(old), null, 'حذف نهائي — لا سنوات مالية مرتبطة');
      return { ok: true };
    }
  }

  // --- /api/state: نقطة التحميل الرئيسية لكل بيانات المؤسسة النشطة ------------------------------
  if (pathname === '/api/state' && method === 'GET') {
    if (!institutionId) throw new Error('يجب تحديد المؤسسة النشطة');
    const years = await localDb.listFiscalYears(institutionId) as any[];
    const yearIds = years.map(y => Number(y.id));
    const chapters: any[] = [], items: any[] = [], revenues: any[] = [], expenses: any[] = [], transfers: any[] = [], allocations: any[] = [], councilMeetings: any[] = [];
    for (const yid of yearIds) {
      chapters.push(...await localDb.listChapters(yid) as any[]);
      items.push(...await localDb.listItems(yid) as any[]);
      revenues.push(...await localDb.listRevenues(yid) as any[]);
      expenses.push(...await localDb.listExpenses(yid) as any[]);
      transfers.push(...await localDb.listTransfers(yid) as any[]);
      allocations.push(...await localDb.listAllocations(yid) as any[]);
      councilMeetings.push(...await localDb.listCouncilMeetings(yid) as any[]);
    }
    const expensePaymentTracking: any[] = [];
    for (const e of expenses) { const t = await localDb.trackingForExpense(Number(e.id)); if (t) expensePaymentTracking.push(t); }
    const creditDeclarations: any[] = [];
    const revenueDateUnifications: any[] = [];
    for (const yid of yearIds) {
      const rev = await localDb.getSetting(`credit_declaration:${yid}:revenue`); if (rev) creditDeclarations.push(rev);
      const exp = await localDb.getSetting(`credit_declaration:${yid}:expense_distribution`); if (exp) creditDeclarations.push(exp);
      const unif = await localDb.getSetting(`revenue_date_unification:${yid}`); if (unif) revenueDateUnifications.push(unif);
    }
    // رابط التخصيص بالاجتماع يُشتق مباشرة من حقل meeting_id المخزَّن على سجل التخصيص نفسه
    // (localDb.addAllocation يحفظه مباشرة)، دون حاجة لجدول ربط منفصل.
    const allocationMeetingLinks = allocations.filter(a => a.meeting_id).map(a => ({ allocation_id: a.id, meeting_id: a.meeting_id }));
    const auditAll = (await localDb.getSetting<any[]>('audit_log')) || [];
    const expenseIds = new Set(expenses.map(e => Number(e.id)));
    const allocationIds = new Set(allocations.map(a => Number(a.id)));
    const auditForThisInstitution = auditAll.filter(a =>
      (a.fiscal_year_id != null && yearIds.includes(Number(a.fiscal_year_id))) ||
      (a.entity_type === 'expense' && expenseIds.has(Number(a.entity_id))) ||
      (a.entity_type === 'allocation' && allocationIds.has(Number(a.entity_id))) ||
      (a.entity_type === 'institution' && Number(a.entity_id) === institutionId)
    ).slice(0, 500);
    return {
      profile: LOCAL_PROFILE, years, chapters, items, revenues, expenses, transfers, allocations,
      creditDeclarations, revenueDateUnifications, councilMeetings, allocationMeetingLinks, allocationRevenueLinks: [],
      audit: auditForThisInstitution, profiles: [LOCAL_PROFILE], expensePaymentTracking,
    };
  }

  // --- /api/chapters --------------------------------------------------------------------------
  if (pathname === '/api/chapters') {
    if (method === 'POST') {
      if (!body.fiscal_year_id || !body.budget_type || !body.code || !body.title) throw new Error('رقم الباب وتسميته ونوع الميزانية حقول إجبارية');
      const existing = await localDb.listChapters(Number(body.fiscal_year_id), body.budget_type) as any[];
      if (existing.some(c => String(c.code).trim() === String(body.code).trim())) throw new Error('رقم الباب مكرر ضمن التصنيف نفسه لهذه السنة');
      const created = await localDb.addChapter({ fiscal_year_id: Number(body.fiscal_year_id), institution_id: institutionId!, budget_type: body.budget_type, code: String(body.code).trim(), title: String(body.title).trim(), sort_order: body.sort_order ?? 99 });
      await writeAudit(Number(body.fiscal_year_id), 'chapter', created.id, 'create', null, JSON.stringify(created), '');
      return created;
    }
    if (method === 'PUT') {
      const old = await localDb.getById<any>(localDb.STORES.chapters, Number(body.id));
      if (!old) throw new Error('الباب غير موجود');
      const patch: any = {};
      if (body.code !== undefined) patch.code = String(body.code).trim();
      if (body.title !== undefined) patch.title = String(body.title).trim();
      if (body.sort_order !== undefined) patch.sort_order = body.sort_order;
      if (body.is_active !== undefined) patch.is_active = body.is_active;
      const updated = await localDb.updateChapter(Number(body.id), patch);
      await writeAudit(old.fiscal_year_id, 'chapter', body.id, body.is_active === false ? 'deactivate' : 'update', JSON.stringify(old), JSON.stringify(updated), body.reason || '');
      return updated;
    }
    if (method === 'DELETE') {
      const old = await localDb.getById<any>(localDb.STORES.chapters, Number(body.id));
      await localDb.deleteChapter(Number(body.id));
      await writeAudit(old?.fiscal_year_id ?? null, 'chapter', body.id, 'delete', JSON.stringify(old), null, 'حذف نهائي — لا عمليات مرتبطة');
      return { ok: true };
    }
  }

  // --- /api/items -------------------------------------------------------------------------------
  if (pathname === '/api/items') {
    if (method === 'POST') {
      if (!body.chapter_id || !body.code || !body.title) throw new Error('رقم المادة وتسميتها وبابها حقول إجبارية');
      const ch = await localDb.getById<any>(localDb.STORES.chapters, Number(body.chapter_id));
      if (!ch) throw new Error('الباب غير موجود');
      const siblings = await localDb.listItems(ch.fiscal_year_id) as any[];
      if (siblings.some(i => Number(i.chapter_id) === ch.id && String(i.code).trim() === String(body.code).trim())) throw new Error(`رقم المادة «${body.code}» مكرر ضمن التصنيف نفسه`);
      const created = await localDb.addItem({ chapter_id: ch.id, fiscal_year_id: ch.fiscal_year_id, code: String(body.code).trim(), title: String(body.title).trim(), sort_order: body.sort_order ?? 99, initial_credit_centimes: body.initial_credit_centimes !== undefined ? Math.round(Number(body.initial_credit_centimes) || 0) : null });
      await writeAudit(ch.fiscal_year_id, 'item', created.id, 'create', null, JSON.stringify(created), body.reason || '');
      return created;
    }
    if (method === 'PUT') {
      const old = await localDb.getById<any>(localDb.STORES.items, Number(body.id));
      if (!old) throw new Error('المادة غير موجودة');
      const patch: any = {};
      if (body.code !== undefined) patch.code = String(body.code).trim();
      if (body.title !== undefined) patch.title = String(body.title).trim();
      if (body.initial_credit_centimes !== undefined) patch.initial_credit_centimes = Math.round(Number(body.initial_credit_centimes) || 0);
      if (body.sort_order !== undefined) patch.sort_order = body.sort_order;
      if (body.is_active !== undefined) patch.is_active = body.is_active;
      if (body.chapter_id !== undefined && Number(body.chapter_id) !== Number(old.chapter_id)) {
        if (!body.reason) throw new Error('سبب نقل المادة بين الأبواب إجباري (ضابط موثّق)');
        patch.chapter_id = Number(body.chapter_id);
      }
      const updated = await localDb.updateItem(Number(body.id), patch);
      await writeAudit(old.fiscal_year_id, 'item', body.id, patch.chapter_id ? 'move' : (body.is_active === false ? 'deactivate' : 'update'), JSON.stringify(old), JSON.stringify(updated), body.reason || '');
      return updated;
    }
    if (method === 'DELETE') {
      const old = await localDb.getById<any>(localDb.STORES.items, Number(body.id));
      await localDb.deleteItem(Number(body.id));
      await writeAudit(old?.fiscal_year_id ?? null, 'item', body.id, 'delete', JSON.stringify(old), null, 'حذف نهائي — لا عمليات مرتبطة');
      return { ok: true };
    }
  }

  // --- /api/revenues ----------------------------------------------------------------------------
  if (pathname === '/api/revenues') {
    if (method === 'POST') {
      const item = await localDb.getById<any>(localDb.STORES.items, Number(body.item_id));
      if (!item) throw new Error('المادة غير موجودة');
      const created = await localDb.addRevenue({ fiscal_year_id: item.fiscal_year_id, chapter_id: item.chapter_id, item_id: item.id, operation_type: body.operation_type, amount_centimes: Math.round(Number(body.amount_centimes)), operation_date: body.operation_date, reference: body.reference, notes: body.notes });
      await writeAudit(item.fiscal_year_id, 'revenue', created.id, 'create', null, JSON.stringify(created), body.reason || '');
      return created;
    }
    if (method === 'PUT') {
      const old = await localDb.getById<any>(localDb.STORES.revenues, Number(body.id));
      if (!old) throw new Error('عملية الإيراد غير موجودة');
      if (body.action === 'cancel') {
        if (!body.reason) throw new Error('سبب إلغاء عملية الإيراد إجباري');
        const updated = await localDb.cancelRevenue(Number(body.id), body.reason);
        await writeAudit(old.fiscal_year_id, 'revenue', body.id, 'cancel', JSON.stringify(old), JSON.stringify(updated), body.reason);
        return updated;
      }
      if (!body.reason) throw new Error('سبب التعديل إجباري');
      const patch: any = {};
      for (const k of ['operation_type', 'operation_date', 'reference', 'notes']) if (body[k] !== undefined) patch[k] = body[k];
      if (body.amount_centimes !== undefined) patch.amount_centimes = Math.round(Number(body.amount_centimes));
      if (body.item_id !== undefined && Number(body.item_id) !== Number(old.item_id)) {
        const newItem = await localDb.getById<any>(localDb.STORES.items, Number(body.item_id));
        if (!newItem) throw new Error('المادة الجديدة غير موجودة');
        if (Number(newItem.fiscal_year_id) !== Number(old.fiscal_year_id)) throw new Error('لا يمكن نقل عملية الإيراد إلى مادة تابعة لسنة مالية مختلفة');
        patch.item_id = newItem.id; patch.chapter_id = newItem.chapter_id;
      }
      const updated = await localDb.updateRevenue(Number(body.id), patch);
      await writeAudit(old.fiscal_year_id, 'revenue', body.id, 'update', JSON.stringify(old), JSON.stringify(updated), body.reason);
      return updated;
    }
  }

  // --- /api/expenses ------------------------------------------------------------------------------
  if (pathname === '/api/expenses') {
    if (method === 'POST') {
      const item = await localDb.getById<any>(localDb.STORES.items, Number(body.item_id));
      if (!item) throw new Error('المادة غير موجودة');
      const created = await localDb.addExpense({
        fiscal_year_id: item.fiscal_year_id, chapter_id: item.chapter_id, item_id: item.id, subject: body.subject, beneficiary: body.beneficiary,
        amount_centimes: Math.round(Number(body.amount_centimes)), committed_centimes: body.committed_centimes !== undefined ? Math.round(Number(body.committed_centimes)) : undefined,
        liquidated_centimes: body.liquidated_centimes, mandated_centimes: body.mandated_centimes, paid_centimes: body.paid_centimes,
        stage: body.stage, document_ref: body.document_ref, notes: body.notes, expense_date: body.expense_date, source: body.source || 'full',
        payment_order_number: body.payment_order_number, treasury_check_number: body.treasury_check_number, allow_overdraft: !!body.allow_overdraft,
      });
      if (body.reminder_offset_days) {
        const tr = await localDb.trackingForExpense(Number(created.id));
        if (tr) { const due = new Date(); due.setDate(due.getDate() + Number(body.reminder_offset_days)); await localDb.put(localDb.STORES.paymentTracking, { ...tr, reminder_offset_days: body.reminder_offset_days, reminder_due_at: due.toISOString() }); }
      }
      await writeAudit(item.fiscal_year_id, 'expense', created.id, 'create', null, JSON.stringify(created), body.reason || '');
      return created;
    }
    if (method === 'PUT') {
      const old = await localDb.getById<any>(localDb.STORES.expenses, Number(body.id));
      if (!old) throw new Error('النفقة غير موجودة');
      if (body.action === 'cancel') {
        if (!body.reason) throw new Error('سبب إلغاء النفقة إجباري');
        const updated = await localDb.cancelExpense(Number(body.id), body.reason);
        await writeAudit(old.fiscal_year_id, 'expense', body.id, 'cancel', JSON.stringify(old), JSON.stringify(updated), body.reason);
        return updated;
      }
      if (body.action === 'zero') {
        if (!body.reason) throw new Error('سبب التصفير إجباري');
        const updated = await localDb.zeroExpense(Number(body.id), body.reason);
        await writeAudit(old.fiscal_year_id, 'expense', body.id, 'zero', JSON.stringify(old), JSON.stringify(updated), body.reason);
        return updated;
      }
      if (!body.reason) throw new Error('سبب التعديل إجباري');
      const patch: any = {};
      for (const k of ['subject', 'beneficiary', 'document_ref', 'notes', 'expense_date', 'stage']) if (body[k] !== undefined) patch[k] = body[k];
      for (const k of ['amount_centimes', 'committed_centimes', 'liquidated_centimes', 'mandated_centimes', 'paid_centimes']) if (body[k] !== undefined) patch[k] = Math.round(Number(body[k]));
      if (body.item_id !== undefined && Number(body.item_id) !== Number(old.item_id)) {
        const newItem = await localDb.getById<any>(localDb.STORES.items, Number(body.item_id));
        if (!newItem) throw new Error('المادة الجديدة غير موجودة');
        if (Number(newItem.fiscal_year_id) !== Number(old.fiscal_year_id)) throw new Error('لا يمكن نقل النفقة إلى مادة تابعة لسنة مالية مختلفة');
        patch.item_id = newItem.id; patch.chapter_id = newItem.chapter_id;
      }
      const targetItemId = patch.item_id ?? old.item_id;
      const stats = await localDb.statsForItem(old.fiscal_year_id, Number(targetItemId));
      const remainingExcludingThis = stats.governingRemaining + (patch.item_id ? 0 : Number(old.committed_centimes));
      const newCommitted = patch.committed_centimes !== undefined ? Number(patch.committed_centimes) : Number(old.committed_centimes);
      if (newCommitted > remainingExcludingThis && !body.allow_overdraft) {
        throw new Error(`تجاوز الاعتماد المتاح: الرصيد المتاح لهذه المادة ${fmtDZD(remainingExcludingThis)}، والمبلغ الملتزم به ${fmtDZD(newCommitted)}. فعّل تجاوز الاعتماد إن رغبت في المتابعة.`);
      }
      const updated = await localDb.updateExpense(Number(body.id), patch, body.reason);
      await writeAudit(old.fiscal_year_id, 'expense', body.id, 'update', JSON.stringify(old), JSON.stringify(updated), body.reason);
      return updated;
    }
  }

  // --- /api/transfers ------------------------------------------------------------------------------
  if (pathname === '/api/transfers') {
    if (method === 'POST') {
      const fromItem = await localDb.getById<any>(localDb.STORES.items, Number(body.from_item_id));
      const toItem = await localDb.getById<any>(localDb.STORES.items, Number(body.to_item_id));
      if (!fromItem || !toItem) throw new Error('إحدى المادتين غير موجودة');
      if ((await cateringTargets(fromItem.fiscal_year_id)).expense?.id === fromItem.id) throw new Error('أموال الإطعام مقيَّدة، ولا تُحوَّل إلى مادة أخرى');
      if (Number(fromItem.fiscal_year_id) !== Number(toItem.fiscal_year_id)) throw new Error('التحويل يجب أن يكون داخل السنة المالية نفسها');
      if (body.transfer_type === 'internal' && Number(fromItem.chapter_id) !== Number(toItem.chapter_id)) throw new Error('التحويل الداخلي يكون بين مادتين في الباب نفسه فقط. للتحويل بين بابين اختر «تحويل بين الأبواب».');
      if (body.transfer_type === 'inter_chapter' && Number(fromItem.chapter_id) === Number(toItem.chapter_id)) throw new Error('التحويل بين الأبواب يتطلب بابين مختلفين');
      const created = await localDb.createTransfer({
        fiscal_year_id: fromItem.fiscal_year_id, transfer_type: body.transfer_type, from_chapter_id: fromItem.chapter_id, to_chapter_id: toItem.chapter_id,
        from_item_id: fromItem.id, to_item_id: toItem.id, amount_centimes: Math.round(Number(body.amount_centimes)), transfer_date: body.transfer_date,
        license_number: body.license_number, license_date: body.license_date, license_file_name: body.license_file_name, license_file_url: body.license_file_url, notes: body.notes,
      });
      await writeAudit(fromItem.fiscal_year_id, 'transfer', created.id, 'create', null, JSON.stringify(created), '');
      return created;
    }
    if (method === 'PUT') {
      if (body.action !== 'cancel') throw new Error('التحويلات لا تُعدّل مباشرة: ألغِها بقيد عكسي ثم سجّل تحويلاً صحيحاً');
      const old = await localDb.getById<any>(localDb.STORES.transfers, Number(body.id));
      const updated = await localDb.cancelTransfer(Number(body.id), body.reason);
      await writeAudit(old?.fiscal_year_id ?? null, 'transfer', body.id, 'reverse_cancel', JSON.stringify(old), JSON.stringify(updated), body.reason);
      return updated;
    }
  }

  // --- /api/allocations ----------------------------------------------------------------------------
  if (pathname === '/api/allocations') {
    if (method === 'POST') {
      const item = await localDb.getById<any>(localDb.STORES.items, Number(body.item_id));
      if (!item) throw new Error('المادة غير موجودة');
      if ((await cateringTargets(item.fiscal_year_id)).expense?.id === item.id) throw new Error('اعتماد الإطعام آلي، ويتغير فقط بتعديل تعداد التلاميذ');
      let allocationDate = body.allocation_date;
      if (body.meeting_id) { const meeting = await localDb.getById<any>(localDb.STORES.councilMeetings, Number(body.meeting_id)); if (meeting) allocationDate = meeting.meeting_date; }
      const created = await localDb.addAllocation({ fiscal_year_id: item.fiscal_year_id, chapter_id: item.chapter_id, item_id: item.id, amount_centimes: Math.round(Number(body.amount_centimes)), allocation_date: allocationDate, notes: body.notes, meeting_id: body.meeting_id ? Number(body.meeting_id) : undefined });
      await writeAudit(item.fiscal_year_id, 'allocation', created.id, 'create', null, JSON.stringify(created), body.reason || '');
      return created;
    }
    if (method === 'PUT') {
      if (body.action === 'zero' || body.action === 'cancel') throw new Error('تعديل أو تصفير أو إلغاء التخصيصات المسجَّلة غير متاح — التخصيصات تُسجَّل لأول مرة فقط.');
      const old = await localDb.getById<any>(localDb.STORES.allocations, Number(body.id));
      if (!old) throw new Error('التخصيص غير موجود');
      if (old.notes === AUTO_REF) throw new Error('اعتماد الإطعام آلي، ويتغير فقط بتعديل تعداد التلاميذ');
      const updated = await localDb.correctAllocationAmount(Number(body.id), Math.round(Number(body.amount_centimes)), body.reason);
      await writeAudit(old.fiscal_year_id, 'allocation', body.id, 'amount_correction', JSON.stringify(old), JSON.stringify(updated), body.reason);
      return updated;
    }
  }

  // --- /api/years --------------------------------------------------------------------------------
  if (pathname === '/api/years') {
    if (method === 'POST') {
      if (!body.year) throw new Error('السنة المالية إجبارية');
      if (!institutionId) throw new Error('يجب تحديد المؤسسة النشطة التي ستنتمي إليها هذه السنة المالية');
      const created = await localDb.createFiscalYear(institutionId, Number(body.year), body.label, !body.sourceYearId && !!body.withDefaults);
      if (body.sourceYearId) {
        const srcChapters = await localDb.listChapters(Number(body.sourceYearId)) as any[];
        const chapterMap: Record<number, number> = {};
        for (const c of srcChapters) {
          const nc = await localDb.addChapter({ fiscal_year_id: Number(created.id), institution_id: institutionId, budget_type: c.budget_type, code: c.code, title: c.title, sort_order: c.sort_order });
          chapterMap[c.id] = nc.id;
        }
        const srcItems = await localDb.listItems(Number(body.sourceYearId)) as any[];
        for (const it of srcItems) { if (!chapterMap[it.chapter_id]) continue; await localDb.addItem({ chapter_id: chapterMap[it.chapter_id], fiscal_year_id: Number(created.id), code: it.code, title: it.title, sort_order: it.sort_order, initial_credit_centimes: it.initial_credit_centimes }); }
      }
      await writeAudit(Number(created.id), 'fiscal_year', created.id, 'create', null, JSON.stringify(created), body.sourceYearId ? 'استنساخ من سنة سابقة' : '');
      return created;
    }
    if (method === 'PUT') {
      const old = await localDb.getById<any>(localDb.STORES.fiscalYears, Number(body.id));
      const patch: any = {};
      if (body.label !== undefined) patch.label = body.label;
      if (body.status !== undefined) patch.status = body.status;
      if (body.is_default !== undefined) patch.is_default = body.is_default;
      const updated = await localDb.updateFiscalYear(Number(body.id), patch);
      await writeAudit(Number(body.id), 'fiscal_year', body.id, 'update', JSON.stringify(old), JSON.stringify(updated), '');
      return updated;
    }
  }

  // --- /api/council-meetings -----------------------------------------------------------------------
  if (pathname === '/api/council-meetings') {
    if (method === 'POST') {
      if (!body.fiscal_year_id || !body.meeting_date) throw new Error('السنة المالية وتاريخ اجتماع المجلس حقلان إجباريان');
      const inst = institutionId ? await localDb.getById<any>(localDb.STORES.institutions, institutionId) : null;
      const created = await localDb.addCouncilMeeting({ fiscal_year_id: Number(body.fiscal_year_id), institution_id: institutionId!, council_name: councilNameForType(inst?.type), meeting_date: body.meeting_date, notes: body.notes });
      await writeAudit(Number(body.fiscal_year_id), 'council_meeting', created.id, 'create', null, JSON.stringify(created), '');
      return created;
    }
    if (method === 'PUT') {
      const old = await localDb.getById<any>(localDb.STORES.councilMeetings, Number(body.id));
      if (!old) throw new Error('الاجتماع غير موجود');
      const dateChanged = body.meeting_date !== undefined && body.meeting_date !== old.meeting_date;
      const updated = await localDb.updateCouncilMeeting(Number(body.id), { meeting_date: body.meeting_date, notes: body.notes }, body.reason);
      let cascadedCount = 0;
      if (dateChanged) { const allocs = (await localDb.listAllocations(old.fiscal_year_id) as any[]).filter(a => a.meeting_id === Number(body.id)); cascadedCount = allocs.length; }
      await writeAudit(old.fiscal_year_id, 'council_meeting', body.id, dateChanged ? 'reschedule' : 'update', old.meeting_date, updated.meeting_date, body.reason || '');
      return { ...updated, cascaded_count: cascadedCount };
    }
  }

  // --- /api/credit-declarations --------------------------------------------------------------------
  if (pathname === '/api/credit-declarations' && method === 'POST') {
    if (!body.fiscal_year_id || !['revenue', 'expense_distribution'].includes(body.budget_type)) throw new Error('السنة المالية ونوع الاعتماد حقلان إجباريان');
    const key = `credit_declaration:${body.fiscal_year_id}:${body.budget_type}`;
    const old = await localDb.getSetting<any>(key);
    const total = Math.round(Number(body.total_centimes));
    const record = { id: old?.id || Date.now(), fiscal_year_id: Number(body.fiscal_year_id), budget_type: body.budget_type, total_centimes: total, notes: body.notes || '', updated_by: LOCAL_PROFILE.full_name, created_at: old?.created_at || new Date().toISOString() };
    await localDb.setSetting(key, record);
    await writeAudit(Number(body.fiscal_year_id), 'credit_declaration', record.id, old ? (total === 0 ? 'zero' : 'update') : 'create', old ? JSON.stringify(old) : null, JSON.stringify(record), body.reason || '');
    return record;
  }

  // --- /api/revenue-date-unification ------------------------------------------------------------------
  if (pathname === '/api/revenue-date-unification' && method === 'POST') {
    if (!body.fiscal_year_id || !body.unified_date) throw new Error('السنة المالية والتاريخ الموحَّد حقلان إجباريان');
    const key = `revenue_date_unification:${body.fiscal_year_id}`;
    const old = await localDb.getSetting<any>(key);
    const record = { id: old?.id || Date.now(), fiscal_year_id: Number(body.fiscal_year_id), unified_date: body.unified_date, notes: body.notes || old?.notes || '', created_at: old?.created_at || new Date().toISOString() };
    await localDb.setSetting(key, record);
    let appliedCount = 0;
    if (body.apply_to_existing !== false) {
      const revs = (await localDb.listRevenues(Number(body.fiscal_year_id)) as any[]).filter(r => r.status === 'active' && r.operation_date !== body.unified_date);
      for (const r of revs) await localDb.put(localDb.STORES.revenues, { ...r, operation_date: body.unified_date });
      appliedCount = revs.length;
    }
    await writeAudit(Number(body.fiscal_year_id), 'revenue_date_unification', record.id, old ? 'update' : 'create', old ? old.unified_date : null, body.unified_date, body.reason || '');
    return { ...record, applied_count: appliedCount };
  }

  // --- /api/payment-tracking ------------------------------------------------------------------------
  if (pathname === '/api/payment-tracking' && method === 'PUT') {
    if (!body.expense_id) throw new Error('معرّف النفقة إجباري');
    const expense = await localDb.getById<any>(localDb.STORES.expenses, Number(body.expense_id));
    if (!expense) throw new Error('النفقة غير موجودة');
    const updated = await localDb.setPaymentTracking(Number(body.expense_id), body.payment_order_number, body.treasury_check_number);
    await writeAudit(expense.fiscal_year_id, 'expense', expense.id, 'complete_payment_order', null, JSON.stringify(updated), 'استكمال رقم حوالة الدفع');
    return updated;
  }

  // --- /api/correction-log (GET) ---------------------------------------------------------------------
  if (pathname === '/api/correction-log' && method === 'GET') {
    const all = await localDb.listCorrectionLog();
    if (!institutionId) return all;
    const years = await localDb.listFiscalYears(institutionId) as any[];
    const yearIds = years.map(y => Number(y.id));
    const expenses: any[] = []; for (const yid of yearIds) expenses.push(...await localDb.listExpenses(yid) as any[]);
    const allocations: any[] = []; for (const yid of yearIds) allocations.push(...await localDb.listAllocations(yid) as any[]);
    const expenseIds = new Set(expenses.map(e => Number(e.id)));
    const allocationIds = new Set(allocations.map(a => Number(a.id)));
    return all.filter((c: any) => (c.entity_type === 'expense' && expenseIds.has(Number(c.entity_id))) || (c.entity_type === 'allocation' && allocationIds.has(Number(c.entity_id))));
  }

  // --- /api/upload: لا خادم تخزين في الوضع المحلي — يُحفظ الملف نفسه كرابط Data URI داخل السجل
  // (يفتح مباشرة بالمتصفح دون أي خدمة)، مطابقاً لشكل {url, fileName} المتوقَّع في كل نقاط النداء.
  if (pathname === '/api/upload' && method === 'POST') {
    if (!body.fileName || !body.fileBase64) throw new Error('الملف إجباري');
    const sizeBytes = (body.fileBase64.length * 3) / 4;
    if (sizeBytes > 5 * 1024 * 1024) throw new Error('حجم الملف يتجاوز 5 ميغا');
    const url = `data:${body.contentType || 'application/octet-stream'};base64,${body.fileBase64}`;
    return { url, fileName: body.fileName };
  }

  // --- /api/backup -------------------------------------------------------------------------------
  if (pathname === '/api/backup') {
    if (method === 'GET') {
      if (params.get('all') === '1') {
        const out: any = { app: 'budget-tasier-local-full', version: 1, exported_at: new Date().toISOString() };
        for (const s of Object.values(localDb.STORES)) out[s] = await localDb.getAll(s as any);
        out.audit_log = (await localDb.getSetting('audit_log')) || [];
        return out;
      }
      if (!institutionId) throw new Error('يجب تحديد المؤسسة النشطة قبل التصدير');
      const backup = await localDb.exportInstitutionBackup(institutionId);
      const yearIdFilter = params.get('year_id');
      if (yearIdFilter) {
        const yid = Number(yearIdFilter);
        return {
          ...backup, fiscal_years: backup.fiscal_years.filter(y => Number(y.id) === yid),
          chapters: backup.chapters.filter(c => Number(c.fiscal_year_id) === yid), items: backup.items.filter(i => Number(i.fiscal_year_id) === yid),
          revenues: backup.revenues.filter(r => Number(r.fiscal_year_id) === yid), expenses: backup.expenses.filter(e => Number(e.fiscal_year_id) === yid),
          transfers: backup.transfers.filter(t => Number(t.fiscal_year_id) === yid), allocations: backup.allocations.filter(a => Number(a.fiscal_year_id) === yid),
          council_meetings: backup.council_meetings.filter(m => Number(m.fiscal_year_id) === yid),
        };
      }
      return backup;
    }
    if (method === 'POST') {
      if (body.fullSystemRestore) {
        const summary: any = {}; for (const s of Object.values(localDb.STORES)) summary[s] = Array.isArray(body.data?.[s]) ? body.data[s].length : 0;
        if (!body.confirm) return { summary, scope: 'full', message: 'ملف سليم. تحذير: سيستبدل هذا كل بيانات كل المؤسسات في التطبيق المحلي. راجع الملخص ثم أكّد.' };
        for (const s of Object.values(localDb.STORES)) { await localDb.clearStore(s as any); const rows = body.data?.[s]; if (Array.isArray(rows)) for (const r of rows) await localDb.put(s as any, r); }
        if (body.data?.audit_log) await localDb.setSetting('audit_log', body.data.audit_log);
        return { ok: true, summary, scope: 'full' };
      }
      if (!body.institution_id && !institutionId) throw new Error('يجب تحديد المؤسسة النشطة قبل الاسترجاع');
      const targetInstId = Number(body.institution_id || institutionId);
      const summary: any = {};
      summary.fiscal_years = body.data?.fiscal_years?.length || 0;
      for (const k of ['chapters', 'items', 'revenues', 'expenses', 'transfers', 'allocations', 'council_meetings']) summary[k] = Array.isArray(body.data?.[k]) ? body.data[k].length : 0;
      if (!body.confirm) {
        const target = await localDb.getById<any>(localDb.STORES.institutions, targetInstId);
        return { summary, scope: 'institution', institution: target?.name, message: `ملف سليم يخص مؤسسة «${target?.name}». راجع الملخص ثم أكّد الاسترجاع — لن تتأثر أي مؤسسة أخرى.` };
      }
      await localDb.importInstitutionBackup(targetInstId, body.data);
      await writeAudit(null, 'backup', null, 'restore_institution', null, JSON.stringify(summary), 'استرجاع نسخة محلية دون التأثير على باقي المؤسسات');
      return { ok: true, summary, scope: 'institution' };
    }
  }

  throw new Error('مسار غير مدعوم محلياً: ' + pathname);
}
function loadSettings() {
  try { return { institution: '', director: '', wilaya: '', allowOverdraft: false, ...JSON.parse(localStorage.getItem(SETTINGS_KEY) || '{}') }; }
  catch { return { institution: '', director: '', wilaya: '', allowOverdraft: false }; }
}
const ROLE_LABEL: Record<string, string> = { admin: 'مدير', finance: 'مستخدم مالي', viewer: 'اطلاع فقط' };
const STAGE_LABEL: Record<string, string> = { commitment: 'الالتزام', liquidation: 'التصفية', mandate: 'الأمر بالصرف', payment: 'الدفع' };
const ENTITY_LABEL: Record<string, string> = { chapter: 'باب', item: 'مادة', revenue: 'إيراد', expense: 'نفقة', transfer: 'تحويل', fiscal_year: 'سنة مالية', profile: 'مستخدم', backup: 'نسخ احتياطي', institution: 'مؤسسة', allocation: 'تخصيص نفقة', credit_declaration: 'إعلان اعتماد إجمالي', revenue_date_unification: 'التاريخ المحاسبي الموحَّد للإيرادات', council_meeting: 'اجتماع المجلس المختص' };
function councilNameForType(type?: string) {
  if (type === 'ثانوية') return 'مجلس التوجيه والتسيير';
  if (type === 'متوسطة') return 'مجلس التربية والتسيير';
  return 'المجلس المختص';
}
const STATUS_LABEL: Record<string, string> = { unset: 'غير مخصص', available: 'متاح', low: 'منخفض الرصيد', depleted: 'مستنفد', overrun: 'متجاوز' };
const STATUS_COLOR: Record<string, string> = { unset: 'bg-gray-100 text-gray-600', available: 'bg-green-100 text-green-800', low: 'bg-amber-100 text-amber-800', depleted: 'bg-orange-100 text-orange-800', overrun: 'bg-red-100 text-red-800' };
// Detects a still-unconfigured institution name so the UI can proactively prompt the user to
// replace it with the real official name instead of silently leaving a generic placeholder in place.
const PLACEHOLDER_INSTITUTION_NAMES = ['مؤسسة افتراضية', 'المؤسسة الافتراضية', 'مؤسسة جديدة', 'مؤسسة بدون اسم', 'اسم المؤسسة', ''];
function isPlaceholderInstitutionName(name?: string) {
  const n = (name || '').trim();
  return PLACEHOLDER_INSTITUTION_NAMES.includes(n);
}

function Modal({ title, onClose, children, wide }: any) {
  // تصحيح جوهري: كانت النافذة المنبثقة الموحَّدة (المستعملة في كل نماذج التطبيق تقريباً) بخلفية
  // بيضاء ثابتة (bg-white) دون أي نظير للوضع الداكن، بينما يرث العنوان ونصوص المحتوى لون نص الوضع
  // الداكن الفاتح (body) — فيظهر نص شبه أبيض على خلفية بيضاء، أي غير مقروء إطلاقاً في الوضع
  // الداكن. استعمال فئة `.card` (المعرَّفة بتبايُن صحيح في كلا الوضعين) يُصلح هذا الخلل عبر كل
  // نوافذ التطبيق دفعة واحدة، دون أي تغيير في المحتوى أو السلوك.
  //
  // البند 5 (المرحلة 2): كل نافذة منبثقة في التطبيق تمر عبر هذا المكوّن الموحَّد، فإضافة
  // role="dialog" وaria-modal ومستمع زر Escape ومنع تمرير الصفحة خلف النافذة هنا يُطبَّق دفعة
  // واحدة على كل النوافذ دون أي تعديل في أي نموذج على حدة. الإغلاق بالضغط على الخلفية كان يعمل
  // أصلاً (onClick={onClose} على الطبقة الخارجية)، وعلى الهاتف تظهر من الأسفل بعرض كامل كما كانت
  // (items-end sm:items-center + rounded-t-2xl sm:rounded-2xl) دون أي تغيير. أزرار الحفظ/الإلغاء
  // تبقى ظاهرة عبر position:sticky (انظر src/index.css) دون المساس بأي محتوى آخر.
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => { if (e.key === 'Escape') onClose(); };
    document.addEventListener('keydown', onKey);
    const prevOverflow = document.body.style.overflow;
    document.body.style.overflow = 'hidden';
    return () => { document.removeEventListener('keydown', onKey); document.body.style.overflow = prevOverflow; };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);
  return (
    <div className="fixed inset-0 z-50 flex items-end sm:items-center justify-center bg-black/50 p-0 sm:p-4" onClick={onClose} role="dialog" aria-modal="true" aria-label={title}>
      <div className={`card w-full ${wide ? 'max-w-3xl' : 'max-w-lg'} max-h-[92vh] overflow-y-auto rounded-t-2xl sm:rounded-2xl p-5`} onClick={e => e.stopPropagation()}>
        <div className="flex items-center justify-between mb-4">
          <h3 className="font-head font-extrabold text-lg">{title}</h3>
          <button className="btn-s !px-2" onClick={onClose} aria-label="إغلاق النافذة"><X size={18} /></button>
        </div>
        {children}
      </div>
    </div>
  );
}

export default function App() {
  const theme = useTheme();
  // البند 3/4 (هذه الدفعة): لا توجد جلسة خادم أو مستخدم خارجي بعد الآن — التطبيق يفتح مباشرة كدفتر
  // شخصي للمسيّر المالي. خيار «قفل التطبيق برمز PIN محلي» (اختياري، من الإعدادات) هو الحارس الوحيد
  // المتبقي: رمز مكوَّن من 4 أرقام فأكثر يُحفظ محلياً فقط (localDb عبر getSetting/setSetting)، ولا
  // يُرسَل أو يُقارَن بأي خادم خارجي إطلاقاً.
  const [pinRequired, setPinRequired] = useState<boolean | null>(null);
  const [unlocked, setUnlocked] = useState(false);
  useEffect(() => { localDb.getSetting<string>('pin_lock').then(p => { setPinRequired(!!p); setUnlocked(!p); }); }, []);
  if (pinRequired === null) return <div className="min-h-screen grid place-items-center font-bold dark:bg-[#0f1713] dark:text-[#e7efe9]">جارٍ تحميل التطبيق...</div>;
  if (pinRequired && !unlocked) return <PinGate theme={theme} onUnlock={() => setUnlocked(true)} />;
  return <><InstitutionGate theme={theme} /><DriveAgent getData={driveData} /></>;
}

// شاشة قفل برمز PIN محلي — بديل اختياري بسيط عن تسجيل الدخول الخارجي الملغى، لحماية بيانات التطبيق
// على هذا الجهاز فقط (لا تحقق عن بُعد ولا إمكانية استرجاع الرمز، فهو محلي بحت كما يتطلب الأمر).
function PinGate({ theme, onUnlock }: any) {
  const [pin, setPin] = useState(''); const [err, setErr] = useState('');
  const submit = async (e: any) => {
    e.preventDefault();
    const saved = await localDb.getSetting<string>('pin_lock');
    if (pin === saved) onUnlock();
    else setErr('رمز PIN غير صحيح');
  };
  return (
    <div className="min-h-screen flex items-center justify-center p-4" style={{ background: 'linear-gradient(160deg,#081429,#10275a 45%,#eef6fd)' }}>
      <form onSubmit={submit} className="card w-full max-w-sm p-7 space-y-3 text-center">
        <div className="w-14 h-14 rounded-2xl bg-green-800 text-white grid place-items-center mx-auto"><Lock size={28} /></div>
        <h1 className="font-head font-black text-xl">التطبيق مقفل</h1>
        <p className="text-sm text-gray-500">أدخل رمز PIN لفتح دفترك المالي المحلي.</p>
        <input className="inp text-center text-2xl tracking-widest" style={{ direction: 'ltr' }} type="password" inputMode="numeric" autoFocus value={pin} onChange={e => setPin(e.target.value)} />
        {err && <p className="text-red-600 text-sm font-bold">{err}</p>}
        <button className="btn-p w-full">فتح القفل</button>
        <ThemeToggle theme={theme} />
      </form>
    </div>
  );
}

// يختار (أو ينشئ) المؤسسة النشطة، ثم يُركِّب Shell مخصوصاً بها. التبديل بين المؤسستين لا يتطلب
// أي تسجيل خروج — إعادة تركيب Shell بـ key={institutionId} يضمن بداية نظيفة تماماً فلا تتسرب أي
// بيانات من المؤسسة السابقة.
function InstitutionGate({ theme }: any) {
  const [institutions, setInstitutions] = useState<any[] | null>(null);
  const [err, setErr] = useState('');
  const [institutionId, setInstitutionId] = useState<number | null>(() => { const s = localStorage.getItem(INSTITUTION_KEY); return s ? Number(s) : null; });

  const fetchInstitutions = async () => {
    try { const data = await api('/api/institutions'); setInstitutions(data); setErr(''); return data; }
    catch (e: any) { setErr(e.message); setInstitutions([]); return []; }
  };
  useEffect(() => { fetchInstitutions(); }, []);

  const selectInstitution = (id: number) => { setInstitutionId(id); localStorage.setItem(INSTITUTION_KEY, String(id)); };
  const clearInstitution = () => { setInstitutionId(null); localStorage.removeItem(INSTITUTION_KEY); };

  if (institutions === null) return <div className="min-h-screen grid place-items-center font-bold dark:bg-[#0f1713] dark:text-[#e7efe9]">جارٍ تحميل قائمة المؤسسات...</div>;

  const active = institutions.find(i => i.id === institutionId && i.is_active !== false);
  if (!active) {
    return <InstitutionPicker institutions={institutions} err={err} onSelect={selectInstitution} onRefresh={fetchInstitutions} theme={theme} />;
  }
  return (
    <Shell
      key={institutionId}
      theme={theme}
      institutionId={institutionId}
      institutions={institutions}
      activeInstitution={active}
      onSwitchInstitution={selectInstitution}
      onClearInstitution={clearInstitution}
      refreshInstitutions={fetchInstitutions}
    />
  );
}

function InstitutionPicker({ institutions, err, onSelect, onRefresh, theme }: any) {
  const [form, setForm] = useState<any>(null); const [busy, setBusy] = useState(false); const [fErr, setFErr] = useState('');
  const activeList = institutions.filter((i: any) => i.is_active !== false);
  // البند 3 (هذه الدفعة): شاشة ترحيب مخصَّصة عند أول فتح مطلق للتطبيق (لا مؤسسات مسجَّلة بعد
  // إطلاقاً) — نموذج إنشاء المؤسسة يُفتح تلقائياً بدل انتظار ضغطة إضافية، مع رسالة ترحيب دافئة
  // بدل الرسالة الجافة المعتادة. بمجرد وجود مؤسسة واحدة على الأقل تعود الشاشة لحالتها العادية
  // (قائمة الاختيار + زر الإضافة اليدوي) دون أي تغيير آخر.
  const isFirstEverOpen = institutions.length === 0;
  useEffect(() => { if (isFirstEverOpen && !form) setForm({ name: '', type: 'ثانوية', wilaya: '', commune: '', code: '' }); }, [isFirstEverOpen]);
  const [pupils, setPupils] = useState<any>(() => pupilData());
  const [later, setLater] = useState(false);
  const restoreFirst = async (f?: File) => {
    if (!f) return;
    setBusy(true); setFErr('');
    try {
      const raw = JSON.parse(await f.text());
      const data = raw?.data ?? raw?.backup ?? raw;
      if (Array.isArray(data?.institutions)) {
        await api('/api/backup', { method: 'POST', body: JSON.stringify({ data, confirm: true, fullSystemRestore: true }) });
        await onRefresh();
      } else {
        if (!Array.isArray(data?.fiscal_years)) throw new Error('ملف النسخة الاحتياطية غير صالح');
        const src = data.institution || {};
        const { institution } = await localDb.createInstitution({ name: src.name || 'مؤسسة مسترجعة', type: src.type || 'ثانوية', code: src.code, wilaya: src.wilaya, commune: src.commune });
        await localDb.importInstitutionBackup(Number(institution.id), data);
        await onRefresh();
        onSelect(Number(institution.id));
      }
      setForm(null);
    } catch (e: any) { setFErr(e.message || 'تعذّر الاسترجاع'); } finally { setBusy(false); }
  };
  const create = async () => {
    setBusy(true); setFErr('');
    try {
      if (!form.name.trim()) throw new Error('الاسم الرسمي للمؤسسة إجباري');
      const inst = await api('/api/institutions', { method: 'POST', body: JSON.stringify(form) });
      try {
        const years: any[] = await localDb.listFiscalYears(inst.id) as any[];
        const data = later ? { ...pupils, counts: { ...ZERO_COUNTS } } : pupils;
        await localDb.setSetting(`revenue_basis:${years[0].id}`, data);
        if (!pupilsMissing(data) && data.regime !== 'external') await applyCatering(Number(years[0].id), data);
      } catch (e: any) { alert('أُنشئت المؤسسة، لكن تعذّر حفظ التعداد: ' + e.message); }
      await onRefresh();
      setForm(null);
      onSelect(inst.id);
    } catch (e: any) { setFErr(e.message); } finally { setBusy(false); }
  };
  return (
    <div className="min-h-screen flex items-center justify-center p-4" style={{ background: 'linear-gradient(160deg,#081429,#10275a 45%,#eef6fd)' }}>
      <div className="card w-full max-w-2xl p-7">
        {isFirstEverOpen ? (
          <div className="mb-4">
            <div className="flex justify-between items-center mb-3">
              <div className="w-12 h-12 rounded-2xl bg-green-800 text-white grid place-items-center"><Sparkles size={26} /></div>
              <ThemeToggle theme={theme} />
            </div>
            <h1 className="font-head font-black text-xl leading-tight">مرحباً بك في تطبيق ميزانية التسيير</h1>
            <p className="text-sm text-gray-500">يعمل دون إنترنت، وبياناتك تبقى على جهازك. لنبدأ بإنشاء مؤسستك الأولى.</p>
          </div>
        ) : (
          <div className="flex items-start gap-3 mb-4">
            <div className="w-12 h-12 rounded-2xl bg-green-800 text-white grid place-items-center"><Building2 size={26} /></div>
            <div className="flex-1"><h1 className="font-head font-black text-xl leading-tight">اختر المؤسسة النشطة</h1><p className="text-sm text-gray-500">كل مؤسسة تمتلك ميزانية وأبواباً ومواداً وعمليات مالية مستقلة تماماً (بحد أقصى مؤسستين). لا يمكن تنفيذ أي عملية قبل اختيار مؤسسة.</p></div>
            <ThemeToggle theme={theme} />
          </div>
        )}
        {err && <p className="text-red-600 text-sm font-bold mb-3">{err}</p>}
        {!isFirstEverOpen && (
          <div className="grid sm:grid-cols-2 gap-3 mb-4">
            {activeList.map((i: any) => (
              <button key={i.id} onClick={() => onSelect(i.id)} className="text-right card p-4 hover:border-green-600 hover:shadow-md transition">
                <p className="font-head font-extrabold">{i.name}</p>
                {isPlaceholderInstitutionName(i.name) && <p className="text-[12px] text-amber-700 font-bold">⚠ تسمية مؤقتة — يُفضَّل تسجيل الاسم الرسمي بعد الفتح</p>}
                <p className="text-[12px] text-gray-500">{i.type || '—'}{i.wilaya ? ` • ${i.wilaya}` : ''}{i.commune ? ` • ${i.commune}` : ''}</p>
                <p className="text-[12px] text-gray-400 mt-1">{i.code ? `الرمز: ${i.code} • ` : ''}{i.fiscal_years_count || 0} سنة مالية</p>
              </button>
            ))}
          </div>
        )}
        {isFirstEverOpen && (
          <label className="btn-s w-full block text-center mb-3 cursor-pointer">📂 استرجاع نسخة احتياطية
            <input type="file" accept=".json,application/json" className="hidden" disabled={busy} onChange={e => restoreFirst(e.target.files?.[0])} />
          </label>
        )}
        {isFirstEverOpen && <div className="mb-3"><DriveCard getData={driveData} restore={driveRestore} restoreOnly /></div>}
        {!form ? (
          activeList.length < localDb.MAX_INSTITUTIONS && <button className="btn-p w-full" onClick={() => { setForm({ name: '', type: 'ثانوية', wilaya: '', commune: '', code: '' }); setFErr(''); }}><Plus size={16} className="inline" /> {isFirstEverOpen ? 'أنشئ مؤسستك الأولى' : 'إضافة مؤسسة جديدة'}</button>
        ) : (
          <div className="border border-green-200 bg-green-50 rounded-xl p-4 space-y-2">
            {isFirstEverOpen && <p className="text-[13px] font-bold text-green-800">الخطوة 1: بيانات المؤسسة — ستُفتح أول سنة مالية لها تلقائياً فور الإنشاء، مع تصنيف افتراضي جاهز للأبواب والمواد (بلا أي مبالغ، تظهر «—» حتى تُدخلها بنفسك).</p>}
            <div className="grid sm:grid-cols-2 gap-2">
              <div className="sm:col-span-2"><label className="lbl">الاسم الرسمي *</label><input className="inp" value={form.name} onChange={e => setForm({ ...form, name: e.target.value })} placeholder="مثال: ثانوية ..." autoFocus /></div>
              <div><label className="lbl">نوع المؤسسة</label><select className="inp" value={form.type} onChange={e => setForm({ ...form, type: e.target.value })}><option value="ثانوية">ثانوية</option><option value="متوسطة">متوسطة</option></select></div>
              <div><label className="lbl">الرقم الميكانوغرافي</label><input className="inp" value={form.code} onChange={e => setForm({ ...form, code: e.target.value })} placeholder="مثال: 16A001" /></div>
              <div><label className="lbl">الولاية</label><input className="inp" list="wilayas" placeholder="اختر أو اكتب" value={form.wilaya} onChange={e => setForm({ ...form, wilaya: e.target.value })} /><datalist id="wilayas">{'أدرار,الشلف,الأغواط,أم البواقي,باتنة,بجاية,بسكرة,بشار,البليدة,البويرة,تمنراست,تبسة,تلمسان,تيارت,تيزي وزو,الجزائر,الجلفة,جيجل,سطيف,سعيدة,سكيكدة,سيدي بلعباس,عنابة,قالمة,قسنطينة,المدية,مستغانم,المسيلة,معسكر,ورقلة,وهران,البيض,إليزي,برج بوعريريج,بومرداس,الطارف,تندوف,تيسمسيلت,الوادي,خنشلة,سوق أهراس,تيبازة,ميلة,عين الدفلى,النعامة,عين تموشنت,غرداية,غليزان,تيميمون,برج باجي مختار,أولاد جلال,بني عباس,عين صالح,عين قزام,تقرت,جانت,المغير,المنيعة'.split(',').map(w => <option key={w} value={w} />)}</datalist></div>
              <div><label className="lbl">البلدية</label><input className="inp" value={form.commune} onChange={e => setForm({ ...form, commune: e.target.value })} /></div>
            </div>
            <PupilFields data={pupils} disabled={later} onChange={setPupils} />
            <label className="flex items-center gap-2 text-[13px] font-bold"><input type="checkbox" checked={later} onChange={e => setLater(e.target.checked)} /> لا أعرف العدد الآن (أدخله لاحقاً)</label>
            {fErr && <p className="text-red-600 text-sm font-bold">{fErr}</p>}
            <div className="flex gap-2"><button className="btn-p flex-1" disabled={busy} onClick={create}>{busy ? 'جارٍ الإنشاء...' : 'إنشاء وفتح المؤسسة'}</button>{!isFirstEverOpen && <button className="btn-s" onClick={() => setForm(null)}>إلغاء</button>}</div>
          </div>
        )}
      </div>
    </div>
  );
}

function Shell({ theme, institutionId, institutions, activeInstitution, onSwitchInstitution, onClearInstitution, refreshInstitutions }: any) {
  const CACHE_KEY = `${CACHE_KEY_PREFIX}-${institutionId}`;
  const [state, setState] = useState<any>(() => { try { return JSON.parse(localStorage.getItem(CACHE_KEY) || 'null'); } catch { return null; } });
  const [loading, setLoading] = useState(true); const [offline, setOffline] = useState(false);
  const [pending, setPending] = useState(false);
  const [section, setSection] = useState<Section>('dashboard');
  const [toast, setToast] = useState(''); const [menuOpen, setMenuOpen] = useState(false);
  // منع تمرير الصفحة خلف القائمة الجانبية على الهاتف بينما هي مفتوحة — يُعاد overflow الأصلي فور
  // الإغلاق أو عند تفكيك المكوّن، فلا يبقى الحظر عالقاً في أي حالة.
  useEffect(() => {
    if (!menuOpen) return;
    const prevOverflow = document.body.style.overflow;
    document.body.style.overflow = 'hidden';
    return () => { document.body.style.overflow = prevOverflow; };
  }, [menuOpen]);
  const [switcherOpen, setSwitcherOpen] = useState(false);
  // أيقونة إشعارات رأس الصفحة: نافذة النفقات السريعة غير المستكملة الحوالة، منفصلة عن مؤشر لوحة
  // القيادة لكنها تعيد استعمال نفس IncompletePaymentOrdersModal (بلا أي نظام إشعارات موازٍ).
  const [notifOpen, setNotifOpen] = useState(false);
  const [settings, setSettings] = useState(loadSettings);
  const [yearId, setYearId] = useState<number | null>(null);
  const [installEvt, setInstallEvt] = useState<any>(null);
  // نوع التحويل النشط لأيقونة «التحويلات» الموحَّدة في الشريط الجانبي: يسمح بفتح أي من نوعي
  // التحويل مباشرة من القائمة الفرعية، مع إبقاء كامل منطق صفحة التحويلات كما هو دون أي تغيير.
  const [transferType, setTransferType] = useState<'internal' | 'inter_chapter'>('internal');
  // «نفقة سريعة»: نافذة عامة يمكن فتحها من أي مكان في التطبيق (زر الشريط العلوي أو زر لوحة
  // القيادة)، عبر ctx.openQuickExpense — تستعمل نفس /api/expenses وقواعد التحقق المعتمدة.
  const [quickExpenseOpen, setQuickExpenseOpen] = useState(false);
  const [allocPreset, setAllocPreset] = useState<number | null>(null);
  const [revenueModalSignal, setRevenueModalSignal] = useState(0);
  const [expenseModalSignal, setExpenseModalSignal] = useState(0);
  const [transferModalSignal, setTransferModalSignal] = useState(0);
  const [allocModalSignal, setAllocModalSignal] = useState(0);
  const [chapterModalSignal, setChapterModalSignal] = useState(0);
  const [itemModalSignal, setItemModalSignal] = useState(0);
  const [yearModalSignal, setYearModalSignal] = useState(0);
  const [institutionModalSignal, setInstitutionModalSignal] = useState(0);
  const voice = useVoiceAssistant('ar-DZ');
  const [voiceDraft, setVoiceDraft] = useState('');

  // ملاحظة تدقيق استقلال المؤسستين: Shell يُستدعى دائماً بـ key={institutionId} من InstitutionGate
  // (انظر أسفل الملف) — هذا يفرض على React تفكيك المكوّن بالكامل وإعادة تركيبه من جديد عند أي
  // تبديل للمؤسسة، فتُعاد تهيئة "state" من الصفر (فقط من ذاكرة التخزين المحلي الخاصة بمعرّف هذه
  // المؤسسة تحديداً عبر CACHE_KEY، أو null)، وتُعاد تهيئة "yearId" إلى null، دون أي بقاء محتمل
  // لبيانات المؤسسة السابقة في الذاكرة — هذا هو الضمان المعماري الفعلي لعدم تسرّب أي رصيد أو باب
  // أو مادة من مؤسسة إلى أخرى عبر الواجهة، تم التحقق منه ولم يُعثر على ثغرة فيه.
  useEffect(() => { setActiveInstitutionId(institutionId); return () => setActiveInstitutionId(null); }, [institutionId]);

  const notify = (m: string) => {
    setToast(m);
    playSoundFx(m.includes('تحذير') || m.includes('تجاوز') || m.includes('تذكير') ? 'warning' : 'success');
    setTimeout(() => setToast(''), 3800);
  };
  const refresh = async () => {
    try {
      const data = await api('/api/state');
      setState(data); localStorage.setItem(CACHE_KEY, JSON.stringify(data)); setOffline(false); setPending(false);
      setYearId(prev => prev ?? (data.years.find((y: any) => y.is_default)?.id ?? data.years[0]?.id ?? null));
    } catch (e: any) { if (e.code === 'account_pending') setPending(true); else setOffline(true); }
    finally { setLoading(false); }
  };
  useEffect(() => { refresh(); const h = (e: any) => { e.preventDefault(); setInstallEvt(e); }; window.addEventListener('beforeinstallprompt', h); return () => window.removeEventListener('beforeinstallprompt', h); }, [institutionId]);

  const profile = state?.profile; const canWrite = profile && (profile.role === 'admin' || profile.role === 'finance'); const isAdmin = profile?.role === 'admin';
  const years = state?.years || [];
  const year = years.find((y: any) => y.id === yearId) || years[0];
  const chapters = useMemo(() => (state?.chapters || []).filter((c: any) => !year || c.fiscal_year_id === year.id), [state, year]);
  const items = useMemo(() => (state?.items || []).filter((i: any) => !year || i.fiscal_year_id === year.id), [state, year]);
  const revenues = useMemo(() => (state?.revenues || []).filter((r: any) => !year || r.fiscal_year_id === year.id), [state, year]);
  const expenses = useMemo(() => (state?.expenses || []).filter((r: any) => !year || r.fiscal_year_id === year.id), [state, year]);
  const transfers = useMemo(() => (state?.transfers || []).filter((r: any) => !year || r.fiscal_year_id === year.id), [state, year]);
  const allocations = useMemo(() => (state?.allocations || []).filter((r: any) => !year || r.fiscal_year_id === year.id), [state, year]);
  const creditDeclarations = useMemo(() => (state?.creditDeclarations || []).filter((r: any) => !year || r.fiscal_year_id === year.id), [state, year]);
  const revenuePool = creditDeclarations.find((d: any) => d.budget_type === 'revenue') || null;
  const expensePool = creditDeclarations.find((d: any) => d.budget_type === 'expense_distribution') || null;
  const revenueDateUnification = useMemo(() => (state?.revenueDateUnifications || []).find((d: any) => year && d.fiscal_year_id === year.id) || null, [state, year]);
  const councilMeetings = useMemo(() => (state?.councilMeetings || []).filter((m: any) => !year || m.fiscal_year_id === year.id), [state, year]);
  const allocationMeetingLinks = useMemo(() => state?.allocationMeetingLinks || [], [state]);
  const meetingIdForAllocation = (allocationId: any) => allocationMeetingLinks.find((l: any) => l.allocation_id === allocationId)?.meeting_id ?? null;
  const meetingById = (id: any) => councilMeetings.find((m: any) => m.id === Number(id)) || null;
  // رابط «تخصيص إيراد لنفقة»: يحدّد مادة الإيرادات المصدر لكل تخصيص موزَّع على مادة نفقات،
  // لمنع ازدواج احتساب نفس مبلغ الإيراد في أكثر من تخصيص وإظهار الرصيد غير المخصَّص لكل مادة.
  const allocationRevenueLinks = useMemo(() => state?.allocationRevenueLinks || [], [state]);
  const revenueLinkForAllocation = (allocationId: any) => allocationRevenueLinks.find((l: any) => l.allocation_id === allocationId) || null;
  const revenueAllocatedOut = (revenueItemId: any) => allocationRevenueLinks
    .filter((l: any) => Number(l.revenue_item_id) === Number(revenueItemId))
    .reduce((s: number, l: any) => { const a = allocations.find((x: any) => x.id === l.allocation_id); return a && a.status === 'active' ? s + Number(a.amount_centimes || 0) : s; }, 0);

  // متابعة حوالات الدفع: مصدر واحد لكل نفقة (بحث سريع عبر Map)، مفصول تماماً عن سجل النفقة
  // المالي نفسه — "حالة استكمال الوثائق" (وجود رقم حوالة الدفع) لا علاقة لها بـ"حالة الدفع"
  // (paid_centimes مقابل amount_centimes)، تماماً كما يتطلب الفصل الإلزامي بين المفهومين.
  const expensePaymentTracking = useMemo(() => (state?.expensePaymentTracking || []).filter((t: any) => !year || t.fiscal_year_id === year.id), [state, year]);
  const trackingByExpenseId = useMemo(() => { const m = new Map(); for (const t of expensePaymentTracking) m.set(Number(t.expense_id), t); return m; }, [expensePaymentTracking]);
  const trackingForExpense = (expenseId: any) => trackingByExpenseId.get(Number(expenseId)) || null;
  const isDocComplete = (expenseId: any) => !!(trackingForExpense(expenseId)?.payment_order_number || '').trim();
  const incompletePaymentOrders = useMemo(() => expenses
    .filter((e: any) => e.status === 'active' && !isDocComplete(e.id))
    .sort((a: any, b: any) => new Date(a.created_at).getTime() - new Date(b.created_at).getTime())
    , [expenses, expensePaymentTracking]);
  // أيقونة الإشعارات في رأس الصفحة: تخصّ تحديداً النفقات السريعة (المدفوعة بالكامل فوراً) التي لم
  // يُستكمل فيها رقم حوالة الدفع بعد — مجموعة فرعية من incompletePaymentOrders، مفلترة بحقل
  // "source" المسجَّل فعلياً في جدول المتابعة expense_payment_tracking لكل عملية، ومرتبطة بالمؤسسة
  // والسنة الماليتين النشطتين فقط (نفس مصدر incompletePaymentOrders تماماً، بلا أي مصدر موازٍ).
  const incompleteQuickPaymentOrders = useMemo(() => incompletePaymentOrders
    .filter((e: any) => trackingForExpense(e.id)?.source === 'quick')
    , [incompletePaymentOrders]);

  const statsByItem = useMemo(() => { const m = new Map(); for (const it of items) m.set(it.id, computeItemStats(it, revenues, expenses, transfers, allocations)); return m; }, [items, revenues, expenses, transfers, allocations]);
  const chName = (id: any) => { const c = chapters.find((x: any) => x.id === Number(id)); return c ? `${ltrCode(c.code)} — ${c.title}` : '—'; };
  const itName = (id: any) => { const i = items.find((x: any) => x.id === Number(id)); return i ? `${ltrCode(i.code)} — ${i.title}` : '—'; };
  const saveSettings = (s: any) => { setSettings(s); localStorage.setItem(SETTINGS_KEY, JSON.stringify(s)); };

  const ctx: any = { goAllocate: (itemId: number) => { setAllocPreset(itemId); setSection('credits'); }, state, refresh, notify, canWrite, isAdmin, profile, settings, saveSettings, year, chapters, items, revenues, expenses, transfers, allocations, creditDeclarations, revenuePool, expensePool, revenueDateUnification, councilMeetings, allocationMeetingLinks, meetingIdForAllocation, meetingById, allocationRevenueLinks, revenueLinkForAllocation, revenueAllocatedOut, statsByItem, chName, itName, institutionId, activeInstitution, institutions, onSwitchInstitution, refreshInstitutions, transferType, setTransferType, openQuickExpense: () => setQuickExpenseOpen(true), expensePaymentTracking, trackingForExpense, isDocComplete, incompletePaymentOrders, incompleteQuickPaymentOrders, go: setSection };

  // تذكيرات استكمال رقم حوالة الدفع: أفضل جهد ممكن ضمن حدود منصة الويب الحقيقية — بلا أي خدمة
  // دفع إشعارات خارجية (لا تتوفر بيانات اعتماد لذلك). عند استحقاق موعد التذكير المختار وقت تسجيل
  // النفقة (فوري/يوم/يومين/3أيام)، نحاول إشعار نظام التشغيل (Notification API) فقط إذا منح
  // المستخدم الإذن صراحةً والتطبيق/التبويب مفتوح وقتها، + نعرض دائماً تنبيهاً داخل التطبيق — وهو
  // الضمان الوحيد الصادق القابل للتحقق: لا ندّعي وصول إشعار بعد إغلاق التطبيق كلياً، لأن ذلك يتطلب
  // خادم دفع (push) وبيانات اعتماد خارجية غير متوفرة لهذا التطبيق.
  useEffect(() => {
    if (!incompletePaymentOrders.length) return;
    const now = Date.now();
    const dueKey = `dz-budget-reminder-shown-v1`;
    let shown: Record<string, number> = {};
    try { shown = JSON.parse(localStorage.getItem(dueKey) || '{}'); } catch { shown = {}; }
    const due = incompletePaymentOrders.filter((e: any) => {
      const t = trackingForExpense(e.id); if (!t?.reminder_due_at) return false;
      if (new Date(t.reminder_due_at).getTime() > now) return false;
      const lastShown = shown[e.id] || 0;
      return now - lastShown > 12 * 3600 * 1000; // لا يُعاد عرض نفس التذكير إلا كل 12 ساعة كحد أدنى
    });
    if (!due.length) return;
    due.forEach((e: any) => { shown[e.id] = now; });
    try { localStorage.setItem(dueKey, JSON.stringify(shown)); } catch { /* ignore */ }
    notify(`تذكير: ${due.length} نفقة بانتظار استكمال رقم حوالة الدفع — افتح مؤشر «حوالات غير مستكملة» في لوحة القيادة`);
    if (typeof Notification !== 'undefined' && Notification.permission === 'granted') {
      try { new Notification('تذكير: حوالات دفع غير مستكملة', { body: `${due.length} نفقة بانتظار إدخال رقم حوالة الدفع في ${activeInstitution?.name || 'المؤسسة النشطة'}` }); } catch { /* ignore */ }
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [incompletePaymentOrders.length, year?.id]);
  const nav: [Section, string, any][] = [
    ['dashboard', 'لوحة القيادة', LayoutDashboard], ['revenues', 'الإيرادات', TrendingUp], ['expenses', 'النفقات', TrendingDown],
    ['transfers', 'التحويلات', ArrowLeftRight], ['classification', 'الأبواب والمواد', FolderTree],
    ['credits', 'تخصيص اعتمادات النفقات', Wallet], ['years', 'السنوات المالية', CalendarRange],
    ['reports', 'التقارير والكشوف', FileBarChart], ['closing', 'غلق السنة وخارج الميزانية', FileBarChart], ['audit', 'سجل العمليات والتعديلات', History], ['backup', 'النسخ الاحتياطي', DatabaseBackup],
    ['institutions', 'إدارة المؤسسات', Building2], ['settings', 'الإعدادات', Settings],
  ];

  return (
    <div className="min-h-screen flex">
      <style>{CARD_FX_CSS}</style>
      {/* Sidebar */}
      {/* عرض القائمة الجانبية على الهاتف محدود صراحة بـ 85% من عرض الشاشة كحد أقصى (min(85vw,16rem))
          — w-64 (256px) كانت أصلاً أقل من 85% على شاشة 360، لكن هذا يضمن عدم تجاوزها الحد حتى على
          شاشات أضيق؛ على الحاسوب (lg فما فوق) تبقى 16rem ثابتة تماماً كما كانت دون أي تغيير. */}
      <aside className={`no-print fixed lg:static z-40 inset-y-0 right-0 w-[min(85vw,16rem)] lg:w-64 bg-green-950 text-white p-4 flex-col ${menuOpen ? 'flex' : 'hidden'} lg:flex`}>
        <div className="flex items-center gap-2 mb-1"><div className="w-10 h-10 rounded-xl bg-white/10 grid place-items-center"><Landmark size={22} /></div>
          <div><p className="font-head font-black leading-tight">ميزانية التسيير</p><p className="text-[12px] text-green-300">الجزائر — DZD</p></div></div>
        <button onClick={() => setSwitcherOpen(true)} className="text-right bg-white/10 hover:bg-white/20 rounded-xl px-3 py-2 mb-2 flex items-center gap-2">
          <Building2 size={16} className="shrink-0" />
          <span className="truncate flex-1"><span className="block text-[13px] font-bold truncate">{activeInstitution?.name}</span><span className="block text-[12px] text-green-300">المؤسسة النشطة — تبديل</span></span>
          <Repeat size={14} className="shrink-0" />
        </button>
        {/* السنة المالية النشطة: موضعها المناسب بجانب تبديل المؤسسة، بعد إزالتها من الشريط العلوي لمنع التكرار */}
        <div className="mb-3">
          <label className="block text-[12px] font-bold text-green-300 mb-1">السنة المالية النشطة</label>
          <select className="w-full rounded-xl bg-white/10 border border-white/20 text-white text-[13px] px-2 py-2" value={year?.id || ''} onChange={e => setYearId(Number(e.target.value))}>
            {years.map((y: any) => <option key={y.id} value={y.id} className="text-black">{y.label}{y.status === 'archived' ? ' (مؤرشفة)' : ''}</option>)}
          </select>
        </div>
        <nav className="space-y-1 overflow-y-auto flex-1">
          {nav.map(([k, label, Icon]) => {
            {/* أيقونة «التحويلات» الموحَّدة: تجمع كل أنواع عمليات التحويل الحالية (الداخلي وبين الأبواب)
                في عنصر واحد بالقائمة الجانبية؛ الضغط عليها يفتح صفحة التحويلات وتظهر تحتها مباشرة
                قائمة فرعية بجميع الأنواع المتاحة، دون حذف أو تغيير أي من وظائفها الحالية. */}
            if (k === 'transfers') {
              const transferOpen = section === 'transfers';
              return (
                <div key={k}>
                  <button type="button" onClick={() => { setSection('transfers'); setMenuOpen(false); }} className={`w-full flex items-center gap-2 rounded-xl px-3 py-2 text-[14px] font-bold ${transferOpen ? 'bg-white text-green-950' : 'hover:bg-white/10'}`}>
                    <Icon size={18} />{label}
                    <ChevronDown size={14} className={`mr-auto transition-transform ${transferOpen ? 'rotate-180' : ''}`} />
                  </button>
                  {transferOpen && (
                    <div className="pr-7 pl-1 py-1 space-y-1">
                      <button type="button" onClick={() => { setTransferType('internal'); setMenuOpen(false); }} className={`w-full text-right rounded-lg px-3 py-1.5 text-[12.5px] font-bold ${transferType === 'internal' ? 'bg-white/25' : 'hover:bg-white/10 text-green-100'}`}>تحويل داخل الباب نفسه</button>
                      <button type="button" onClick={() => { setTransferType('inter_chapter'); setMenuOpen(false); }} className={`w-full text-right rounded-lg px-3 py-1.5 text-[12.5px] font-bold ${transferType === 'inter_chapter' ? 'bg-white/25' : 'hover:bg-white/10 text-green-100'}`}>تحويل بين بابين (بترخيص المديرية)</button>
                    </div>
                  )}
                </div>
              );
            }
            return (
              <button key={k} onClick={() => { setSection(k); setMenuOpen(false); }} className={`w-full flex items-center gap-2 rounded-xl px-3 py-2 text-[14px] font-bold ${section === k ? 'bg-white text-green-950' : 'hover:bg-white/10'}`}>
                <Icon size={18} />{label}</button>
            );
          })}
        </nav>
        <div className="border-t border-white/15 pt-3 text-[12px] space-y-2">
          <p className="truncate">{profile?.full_name || 'المسيّر المالي'}<br /><span className="text-green-300">دفتر محلي على هذا الجهاز{offline ? ' • وضع عدم الاتصال (قراءة من النسخة المحلية)' : ''}</span></p>
          {/* زر تبديل الوضع الليلي/النهاري موجود مرة واحدة فقط أعلى يسار الشريط العلوي — أُزيل من
              هنا لمنع التكرار، دون أي تغيير في وظيفته. */}
          {installEvt && <button className="btn-s w-full !bg-white" onClick={() => installEvt.prompt()}>تثبيت التطبيق (PWA)</button>}
          {/* البند 4 (هذه الدفعة): لا يوجد تسجيل خروج بعد إلغاء المصادقة الخارجية — الزر الوحيد
              المتبقي هنا هو تبديل المؤسسة النشطة (نفس زر «المؤسسة النشطة — تبديل» أعلى القائمة)،
              فأُزيل الزر المكرر دون أي أثر وظيفي. */}
        </div>
      </aside>
      {menuOpen && <div className="fixed inset-0 bg-black/40 z-30 lg:hidden no-print" onClick={() => setMenuOpen(false)} />}

      {/* البند 3 (المرحلة 2): شريط تنقّل سفلي ثابت على الهاتف فقط (أقل من lg) — أهم 4 أقسام مباشرة
          (لوحة القيادة، النفقات، الإيرادات، التحويلات) وزر خامس «المزيد» يفتح القائمة الجانبية
          الكاملة (كل الأقسام الأخرى + تبديل المؤسسة/السنة + تسجيل الخروج بقيت فيها دون أي تغيير).
          القسم الحالي من الأربعة يُميَّز بصرياً؛ على الحاسوب (lg فما فوق) مخفي تماماً دون أي أثر. */}
      <nav className="lg:hidden fixed inset-x-0 bottom-0 z-40 no-print bg-green-950 border-t border-white/15 pb-[env(safe-area-inset-bottom)]" role="navigation" aria-label="تنقّل سريع">
        <div className="grid grid-cols-5">
          {([
            ['dashboard', 'الرئيسية', LayoutDashboard],
            ['expenses', 'النفقات', TrendingDown],
            ['revenues', 'الإيرادات', TrendingUp],
            ['transfers', 'التحويلات', ArrowLeftRight],
          ] as [Section, string, any][]).map(([k, label, Icon]) => (
            <button key={k} type="button" onClick={() => setSection(k)}
              className={`flex flex-col items-center justify-center gap-0.5 py-2 min-h-[56px] text-[12px] font-bold transition-colors ${section === k ? 'text-white' : 'text-green-300'}`}
              aria-label={label} aria-current={section === k ? 'page' : undefined}>
              <Icon size={20} />{label}
            </button>
          ))}
          <button type="button" onClick={() => setMenuOpen(true)}
            className="flex flex-col items-center justify-center gap-0.5 py-2 min-h-[56px] text-[12px] font-bold text-green-300"
            aria-label="المزيد — فتح القائمة الجانبية الكاملة">
            <Menu size={20} />المزيد
          </button>
        </div>
      </nav>

      <main className="flex-1 min-w-0 p-3 sm:p-5 pb-24 lg:pb-5">
        <PrintFrame section={section} institution={activeInstitution} year={year} title={PRINT_TITLES[section] || nav.find(n => n[0] === section)?.[1] || ''}>
        <header className="no-print card rim-glow-surface p-2.5 mb-3 space-y-1.5">
          {/* الصف العلوي: توزيع دقيق —
              يسار (أعلى): زر الوضع الليلي/النهاري، وتحته مباشرة (عمودياً وليس بجواره) زر التحديث
              بأيقونة سهم دائري واحد؛ وظيفته تحديث بيانات المؤسسة/الواجهة فقط دون أي تغيير للحساب
              أو المؤسسة. زر تغيير المؤسسة نُقل بالكامل إلى الشريط الجانبي (زر «المؤسسة النشطة —
              تبديل» الموجود هناك أعلى القائمة)، فلم يعد اسم المؤسسة هنا قابلاً للضغط لتفادي الخلط
              بين وظيفتين مختلفتين في نفس العنصر. وسط: اسم المؤسسة يتوسّط الشريط تماماً (عمود مرآة
              فارغ على اليمين بنفس عرض عمود الأزرار على اليسار يضمن التوسيط الهندسي الدقيق)، بخط
              كبير بارز يمتد على سطرين دون اقتطاع ودون تداخل مع أي زر. */}
          <div className="flex items-center justify-between gap-2">
            <button type="button" className="btn-s lg:hidden !px-2.5 shrink-0" aria-label="فتح القائمة الجانبية" onClick={() => setMenuOpen(true)}><Menu size={20} /></button>
            <div className="hidden lg:block w-9 shrink-0" />
            <div className="shrink-0 flex items-center gap-1.5 mr-auto">
              <ThemeToggle theme={theme} iconOnly />
              <button type="button" className="btn-s !px-2" title="تحديث بيانات المؤسسة والواجهة" aria-label="تحديث" onClick={refresh}><RefreshCw size={16} /></button>
              <button type="button" className={`btn-s !px-2 ${voice.listening ? 'border-[#0ea5e9] text-[#0284c7]' : ''}`} title={voice.listening ? 'إيقاف الإملاء الصوتي' : 'إملاء وتنقل صوتي'} aria-label="إملاء وتنقل صوتي" onClick={() => {
                if (voice.listening) { voice.stopListening(); return; }
                voice.startListening((res: VoiceCommandResult) => {
                  setVoiceDraft(res.rawText);
                  if (res.section) setSection(res.section);
                  playSoundFx('guide');
                });
              }}>{voice.listening ? <MicOff size={16} /> : <Mic size={16} />}</button>
              {/* أيقونة إشعارات دائرية صغيرة أسفل زر التحديث مباشرة: عدد كل النفقات الفعّالة
                  الناقصة رقم حوالة الدفع (سريعة وعادية معاً — incompletePaymentOrders بدل
                  incompleteQuickPaymentOrders المقتصرة على السريعة فقط)، مرتبطة حصراً بالمؤسسة
                  والسنة الماليتين النشطتين. وميض أحمر هادئ ومتكرر يلفت الانتباه عند وجود
                  إشعارات فعلية. ظاهرة دائماً (لا تُخفى عند الصفر) لتبقى قابلة للتحقق البصري
                  الدائم أسفل زر التحديث مباشرة؛ عند الصفر تتحول إلى دائرة رمادية هادئة بلا وميض
                  تعرض الرقم 0 بوضوح، بدل اختفائها بالكامل. تفتح نفس نافذة «عمليات بانتظار
                  استكمال رقم حوالة الدفع» (بلا نظام إشعارات موازٍ)، مرتبطة حصراً بالمؤسسة والسنة
                  الماليتين النشطتين عبر نفس مصدر incompletePaymentOrders/expensePaymentTracking الموحَّد. */}
              <button type="button" onClick={() => setNotifOpen(true)}
                className={`relative z-10 w-8 h-8 rounded-full text-white grid place-items-center shrink-0 water-wave-icon ${incompletePaymentOrders.length > 0 ? 'bg-red-600 notif-bell-pulse water-wave-alert' : 'bg-gray-400 dark:bg-[#2a3a5c]'}`}
                title={incompletePaymentOrders.length > 0 ? `${incompletePaymentOrders.length} عملية بانتظار استكمال رقم حوالة الدفع` : 'لا توجد عمليات بانتظار استكمال رقم حوالة الدفع'}
                aria-label="إشعارات: عمليات بانتظار استكمال رقم حوالة الدفع">
                <span className="font-head font-black text-[13px] num leading-none">{incompletePaymentOrders.length}</span>
              </button>
            </div>
          </div>
          <div className="text-center px-1 py-0.5">
            <h1 className="font-head font-black text-[17px] sm:text-2xl leading-snug break-words whitespace-normal">{activeInstitution?.name || 'ميزانية التسيير'}</h1>
          </div>
          {/* الصف الثاني: عنوان القسم الحالي (نمط موحَّد لكل الأقسام)، وفي لوحة القيادة تحديداً زر
              «نفقة سريعة» (الوحيد في كامل التطبيق) بجانب العنوان مباشرة بدل الزر العريض السابق تحت
              الهيدر — نفس الأيقونة والنص والوظيفة والشرط (ctx.canWrite) كما كانا تماماً، مع الحفاظ
              على شارتي «دون اتصال» و«اطلاع فقط». زر فتح القائمة في الصف الأول أعلى يمين الشريط. */}
          <div className="flex flex-wrap items-center gap-2.5">
            <div className="flex items-center gap-2 min-w-0 h-10 bg-[#0ea5e9]/10 dark:bg-[#0ea5e9]/15 rounded-xl pl-3 pr-1.5 py-1">
              {/* في قسم لوحة القيادة: لا أيقونة داخل مربع العنوان، النص فقط — زر «نفقة سريعة»
                  المنفصل بجانبه هو من يحمل الأيقونة والوظيفة الآن. بقية الأقسام تحتفظ بأيقونتها
                  العادية كما كانت دون أي تغيير. */}
              {section !== 'dashboard' && (
                <span className="w-8 h-8 rounded-lg grid place-items-center shrink-0 bg-[#0ea5e9] text-white">
                  {(() => { const SectionIcon = nav.find(n => n[0] === section)?.[2] || LayoutDashboard; return <SectionIcon size={17} />; })()}
                </span>
              )}
              <h2 className="font-head font-black text-lg sm:text-xl tracking-wide text-[#0c4a73] dark:text-[#7dd3fc] truncate">{nav.find(n => n[0] === section)?.[1]}</h2>
            </div>
            {section === 'dashboard' && canWrite && year && (
              <button type="button" onClick={() => setQuickExpenseOpen(true)} title="نفقة سريعة" aria-label="نفقة سريعة" className="mr-auto flex items-center justify-center gap-1.5 shrink-0 h-10 rounded-xl border-2 border-dashed border-[#0ea5e9] bg-[#eaf7ff]/95 dark:bg-[#0c2338]/95 text-[#0369a1] dark:text-[#7dd3fc] font-head font-extrabold text-[13px] px-3 shadow-sm">
                <QuickExpenseIcon size={16} /><span className="whitespace-nowrap">نفقة سريعة</span>
              </button>
            )}
            {offline && <span className="flex items-center gap-1 bg-amber-100 text-amber-800 text-xs font-bold rounded-lg px-2 py-1"><WifiOff size={14} />دون اتصال — البيانات المعروضة من الحفظ المحلي</span>}
            {!canWrite && <span className="flex items-center gap-1 bg-gray-100 text-xs font-bold rounded-lg px-2 py-1"><Eye size={14} />اطلاع فقط</span>}
          </div>
        </header>
        {section === 'dashboard' && year && <DashboardChips ctx={ctx} onYear={(id: number) => setYearId(id)} onNewYear={() => { setYearModalSignal(n => n + 1); setSection('years'); }} onEdit={() => setSection('revenues')} />}
        {canWrite && (year || section === 'years') && (
          <div className="no-print mb-3 ml-2.5 mr-auto w-fit max-w-full flex flex-wrap items-center gap-1.5">
          {year && section !== 'expenses' && section !== 'dashboard' && (
            <button type="button" onClick={() => setQuickExpenseOpen(true)} title="نفقة سريعة" aria-label="نفقة سريعة" className="flex items-center justify-center gap-1.5 shrink-0 h-10 min-w-10 rounded-xl border-2 border-dashed border-[#0ea5e9] bg-[#eaf7ff]/95 dark:bg-[#0c2338]/95 text-[#0369a1] dark:text-[#7dd3fc] font-head font-extrabold text-[13px] px-2.5 shadow-lg backdrop-blur-sm">
              <QuickExpenseIcon size={16} /><span className="whitespace-nowrap">نفقة سريعة</span>
            </button>
          )}
          {section === 'revenues' && (
            <button type="button" onClick={() => setRevenueModalSignal(n => n + 1)} title="تسجيل إيراد" aria-label="تسجيل إيراد" className="flex items-center gap-1.5 shrink-0 h-10 rounded-xl border-2 border-dashed border-[#0ea5e9] bg-[#eaf7ff]/95 dark:bg-[#0c2338]/95 text-[#0369a1] dark:text-[#7dd3fc] font-head font-extrabold text-[13px] sm:text-[14px] px-3 shadow-lg backdrop-blur-sm">
              <Plus size={16} /> <span className="whitespace-nowrap">تسجيل إيراد</span>
            </button>
          )}
          {section === 'expenses' && (
            <button type="button" onClick={() => setExpenseModalSignal(n => n + 1)} title="تسجيل نفقة" aria-label="تسجيل نفقة" className="flex items-center gap-1.5 shrink-0 h-10 rounded-xl border-2 border-dashed border-[#0ea5e9] bg-[#eaf7ff]/95 dark:bg-[#0c2338]/95 text-[#0369a1] dark:text-[#7dd3fc] font-head font-extrabold text-[13px] sm:text-[14px] px-3 shadow-lg backdrop-blur-sm">
              <Plus size={16} /> <span className="whitespace-nowrap">تسجيل نفقة</span>
            </button>
          )}
          {section === 'transfers' && (
            <button type="button" onClick={() => setTransferModalSignal(n => n + 1)} title="تسجيل تحويل" aria-label="تسجيل تحويل" className="flex items-center gap-1.5 shrink-0 h-10 rounded-xl border-2 border-dashed border-[#0ea5e9] bg-[#eaf7ff]/95 dark:bg-[#0c2338]/95 text-[#0369a1] dark:text-[#7dd3fc] font-head font-extrabold text-[13px] sm:text-[14px] px-3 shadow-lg backdrop-blur-sm">
              <Plus size={16} /> <span className="whitespace-nowrap">تسجيل تحويل</span>
            </button>
          )}
          {section === 'credits' && (
            <button type="button" onClick={() => setAllocModalSignal(n => n + 1)} title="تسجيل تخصيص" aria-label="تسجيل تخصيص" className="flex items-center gap-1.5 shrink-0 h-10 rounded-xl border-2 border-dashed border-[#0ea5e9] bg-[#eaf7ff]/95 dark:bg-[#0c2338]/95 text-[#0369a1] dark:text-[#7dd3fc] font-head font-extrabold text-[13px] sm:text-[14px] px-3 shadow-lg backdrop-blur-sm">
              <Plus size={16} /> <span className="whitespace-nowrap">تسجيل تخصيص</span>
            </button>
          )}
          {section === 'classification' && (
            <>
            <button type="button" onClick={() => setChapterModalSignal(n => n + 1)} title="باب جديد" aria-label="باب جديد" className="flex items-center gap-1.5 shrink-0 h-10 rounded-xl border-2 border-dashed border-[#0ea5e9] bg-[#eaf7ff]/95 dark:bg-[#0c2338]/95 text-[#0369a1] dark:text-[#7dd3fc] font-head font-extrabold text-[13px] sm:text-[14px] px-3 shadow-lg backdrop-blur-sm">
              <Plus size={16} /> <span className="whitespace-nowrap">باب جديد</span>
            </button>
            <button type="button" onClick={() => setItemModalSignal(n => n + 1)} title="مادة جديدة" aria-label="مادة جديدة" className="flex items-center gap-1.5 shrink-0 h-10 rounded-xl border-2 border-dashed border-[#0ea5e9] bg-[#eaf7ff]/95 dark:bg-[#0c2338]/95 text-[#0369a1] dark:text-[#7dd3fc] font-head font-extrabold text-[13px] sm:text-[14px] px-3 shadow-lg backdrop-blur-sm">
              <Plus size={16} /> <span className="whitespace-nowrap">مادة جديدة</span>
            </button>
            </>
          )}
          {section === 'years' && (
            <button type="button" onClick={() => setYearModalSignal(n => n + 1)} title="سنة مالية جديدة" aria-label="سنة مالية جديدة" className="flex items-center gap-1.5 shrink-0 h-10 rounded-xl border-2 border-dashed border-[#0ea5e9] bg-[#eaf7ff]/95 dark:bg-[#0c2338]/95 text-[#0369a1] dark:text-[#7dd3fc] font-head font-extrabold text-[13px] sm:text-[14px] px-3 shadow-lg backdrop-blur-sm">
              <Plus size={16} /> <span className="whitespace-nowrap">سنة مالية جديدة</span>
            </button>
          )}
          {section === 'institutions' && (
            <button type="button" onClick={() => setInstitutionModalSignal(n => n + 1)} title="مؤسسة جديدة" aria-label="مؤسسة جديدة" className="flex items-center gap-1.5 shrink-0 h-10 rounded-xl border-2 border-dashed border-[#0ea5e9] bg-[#eaf7ff]/95 dark:bg-[#0c2338]/95 text-[#0369a1] dark:text-[#7dd3fc] font-head font-extrabold text-[13px] sm:text-[14px] px-3 shadow-lg backdrop-blur-sm">
              <Plus size={16} /> <span className="whitespace-nowrap">مؤسسة جديدة</span>
            </button>
          )}
          </div>
        )}
        {voiceDraft && (
          <div className="no-print mb-3 flex items-center justify-between gap-2 rounded-xl bg-sky-50 dark:bg-[#0c2338] border border-sky-200 dark:border-sky-900 px-3 py-2 text-[12.5px]">
            <span className="truncate">نص صوتي للمراجعة: <b>{voiceDraft}</b></span>
            <button type="button" className="btn-s !py-1 !px-2 text-[12px]" onClick={() => setVoiceDraft('')}>مسح</button>
          </div>
        )}

        {pending ? (
          <div className="card p-8 text-center space-y-3">
            <ShieldAlert size={40} className="mx-auto text-amber-600" />
            <h3 className="font-head font-black text-lg">تعذّر تحميل بيانات هذه المؤسسة</h3>
            <p className="text-gray-500">حدث خطأ غير متوقع أثناء القراءة من قاعدة البيانات المحلية على هذا الجهاز. جرّب تحديث الصفحة، أو بدّل إلى مؤسسة أخرى.</p>
            <button className="btn-s" onClick={onClearInstitution}><Repeat size={16} className="inline" /> تبديل المؤسسة</button>
          </div>
        ) : loading && !state ? <PageSkeleton /> : !year && section !== 'years' ? (
          <div className="card p-8 text-center"><p className="font-bold mb-3">لا توجد سنة مالية بعد. أنشئ سنة مالية للبدء.</p>{canWrite && <button className="btn-p" onClick={() => setSection('years')}>الانتقال إلى السنوات المالية</button>}</div>
        ) : <>
          {section === 'dashboard' && <Dashboard ctx={ctx} go={setSection} />}
          {section === 'revenues' && <Revenues ctx={ctx} openModalSignal={revenueModalSignal} />}
          {section === 'expenses' && <Expenses ctx={ctx} openModalSignal={expenseModalSignal} />}
          {section === 'transfers' && <Transfers ctx={ctx} openModalSignal={transferModalSignal} />}
          {section === 'classification' && <Classification ctx={ctx} openChapterSignal={chapterModalSignal} openItemSignal={itemModalSignal} />}
          {section === 'credits' && <CreditsAllocations ctx={ctx} openModalSignal={allocModalSignal} presetItem={allocPreset} clearPreset={() => setAllocPreset(null)} />}
          {section === 'years' && <Years ctx={ctx} setYearId={setYearId} openModalSignal={yearModalSignal} />}
          {section === 'reports' && <Reports ctx={ctx} />}
          {section === 'closing' && <ClosingDocs key={`${activeInstitution?.id}-${year.id}`} ctx={ctx} institution={activeInstitution} />}
          {section === 'audit' && <Audit ctx={ctx} />}
          {section === 'backup' && <Backup ctx={ctx} />}
          {section === 'institutions' && <InstitutionsPage ctx={ctx} openModalSignal={institutionModalSignal} />}
          {section === 'settings' && <SettingsPage ctx={ctx} />}
        </>}
        <footer className="text-center text-[12px] text-gray-400 mt-6 no-print">تطبيق مساعد على التسيير والمتابعة المالية — لا يعوّض النصوص القانونية والتنظيمية ولا المحاسبة الرسمية. المبالغ بالدينار الجزائري (DZD) محفوظة داخلياً بالسنتيم.</footer>
        </PrintFrame>
      </main>
      {/* البند 3: على الهاتف، شريط التنقّل السفلي الجديد يغطي أسفل الشاشة — فتُرفع رسالة التأكيد
          (toast) فوقه (bottom-20) بدل تداخلهما؛ على الحاسوب (lg فما فوق، حيث لا شريط سفلي) تعود
          لموضعها الأصلي تماماً (bottom-4). */}
      {toast && <div className="fixed bottom-20 lg:bottom-4 left-1/2 -translate-x-1/2 z-[60] bg-green-900 text-white font-bold rounded-xl px-4 py-3 shadow-xl flex items-center gap-2"><Check size={18} />{toast}</div>}
      {switcherOpen && <InstitutionSwitcherModal ctx={ctx} onClose={() => setSwitcherOpen(false)} onClearInstitution={onClearInstitution} />}
      {notifOpen && <IncompletePaymentOrdersModal ctx={ctx} list={incompletePaymentOrders} title="عمليات بانتظار استكمال رقم حوالة الدفع" onClose={() => setNotifOpen(false)} />}
      {quickExpenseOpen && year && <QuickExpenseModal ctx={ctx} onClose={() => setQuickExpenseOpen(false)} />}
    </div>
  );
}

function InstitutionSwitcherModal({ ctx, onClose, onClearInstitution }: any) {
  const list = (ctx.institutions || []).filter((i: any) => i.is_active !== false);
  return <Modal title="التبديل بين المؤسسات" onClose={onClose}>
    <p className="text-[13px] text-gray-500 mb-3">عند التبديل، تُحدَّث كل البيانات والأرصدة والجداول تلقائياً لتعرض بيانات المؤسسة الجديدة فقط — دون تسجيل خروج.</p>
    <div className="space-y-2 max-h-72 overflow-y-auto">
      {list.map((i: any) => (
        <button key={i.id} onClick={() => { ctx.onSwitchInstitution(i.id); onClose(); }} className={`w-full text-right card p-3 flex items-center justify-between ${i.id === ctx.institutionId ? 'border-green-600 bg-green-50' : ''}`}>
          <span><span className="block font-bold">{i.name}</span><span className="block text-[12px] text-gray-500">{i.type || '—'}{i.wilaya ? ` • ${i.wilaya}` : ''}</span></span>
          {i.id === ctx.institutionId ? <span className="text-[12px] font-bold text-green-700">نشط</span> : <Repeat size={16} className="text-gray-400" />}
        </button>
      ))}
    </div>
    <button className="btn-s w-full mt-3" onClick={() => { onClose(); onClearInstitution(); }}>عرض كل المؤسسات / إضافة مؤسسة جديدة</button>
  </Modal>;
}

function Kpi({ title, value, sub, highlight }: any) {
  return <div className={`card p-4 ${highlight ? 'border-green-600 border-2' : ''}`}><p className="text-[12px] font-bold text-gray-500">{title}</p><p className="font-head font-black text-lg num">{value}</p>{sub && <p className="text-[12px] text-gray-500">{sub}</p>}</div>;
}

// بطاقة الإيرادات الموحَّدة: تدمج «التقديرات» و«المحصّل فعلياً» في بطاقة واحدة تفاعلية — تعرض
// افتراضياً مبلغ التقديرات فقط (محتسب حيّاً من مجموع اعتمادات أبواب ومواد الإيرادات)، وبالضغط
// عليها تُظهر التفاصيل (التقديرات + المحصّل من عمليات التحصيل الفعلية) داخل البطاقة نفسها دون
// الانتقال لصفحة أخرى، وبالضغط مجدداً تعود للعرض المختصر. مرتبطة بالبيانات الحقيقية لكل مؤسسة.
function RevenueKpiCard({ estimated, collected }: any) {
  const [open, setOpen] = useState(false);
  return (
    <button type="button" onClick={() => setOpen(!open)} className="card p-4 text-right w-full">
      <div className="flex items-center justify-between gap-2">
        <p className="text-[13px] font-head font-extrabold">الإيرادات</p>
        {open ? <EyeOff size={15} className="text-gray-400 shrink-0" /> : <Eye size={15} className="text-gray-400 shrink-0" />}
      </div>
      {!open ? (
        <p className="font-head font-black text-lg num mt-1">{fmtDZD(estimated)}</p>
      ) : (
        <div className="mt-1.5 space-y-1.5">
          <div className="flex items-center justify-between gap-2">
            <span className="text-[12.5px] font-bold text-gray-500">التقديرات</span>
            <span className="font-head font-black text-[15px] num">{fmtDZD(estimated)}</span>
          </div>
          <div className="flex items-center justify-between gap-2">
            <span className="text-[12.5px] font-bold text-gray-500">المحصّل عليه</span>
            <span className="font-head font-black text-[15px] num text-green-700">{fmtDZD(collected)}</span>
          </div>
        </div>
      )}
    </button>
  );
}

// تدرّج لوني مستمر (أحمر ← برتقالي ← أصفر ← أخضر) يعكس نسبة "جودة" مالية حقيقية حسب السياق:
// للإيرادات — نسبة التحصيل نفسها (كلما ارتفع التحصيل زاد الأخضر)؛ للنفقات — نسبة الرصيد المتبقي
// غير المستهلك (كلما ارتفع الاستهلاك اقترب اللون من الأحمر). يُستعمل حصراً في مؤشري لوحة القيادة
// «المتبقي تحصيله» و«الرصيد المتبقي» دون أي تغيير في الحسابات المالية نفسها — تلوين بصري فقط.
function gradientColor(goodnessPct: number): string {
  const g = Math.max(0, Math.min(100, goodnessPct));
  const hue = (g / 100) * 120; // 0=أحمر .. 60=أصفر/برتقالي .. 120=أخضر
  return `hsl(${hue.toFixed(0)}, 82%, 38%)`;
}

// أيقونة مركَّبة واضحة لزر «نفقة سريعة»: رمز إيصال/نفقة مع علامة زائد صغيرة، تدل صراحةً على
// إضافة نفقة جديدة — تُستعمل في الشريط العلوي وفي لوحة القيادة معاً لتوحيد الهوية البصرية للزر.
function QuickExpenseIcon({ size = 16 }: { size?: number }) {
  return (
    <span className="relative inline-flex items-center justify-center shrink-0" style={{ width: size, height: size }}>
      <Receipt size={size} />
      <Plus size={Math.round(size * 0.62)} className="absolute -top-1 -left-1 bg-white dark:bg-[#0d1a33] rounded-full p-[1px]" strokeWidth={3} />
    </span>
  );
}

// نافذة تحذير فورية بوميض خلفية أحمر/برتقالي يغطي الشاشة لمرة واحدة وقصيرة (يتوقف تلقائياً عبر
// حركة CSS محدودة التكرار)، تظهر فور محاولة تسجيل نفقة تتجاوز الاعتماد المالي المتاح — رسالة
// صريحة مع قيمة التجاوز والمادة المعنية؛ لا تمنح أي صلاحية تجاوز بذاتها، فقط تنبيه رقابي واضح،
// بينما يبقى منع الحفظ الفعلي محكوماً بنفس قواعد الخادم (allow_overdraft + صلاحية مدير + مبرر).
function OverdraftFlashOverlay({ flash, onClose }: { flash: { itemLabel: string; overdraftAmount: number } | null; onClose: () => void }) {
  // البند 5 (المرحلة 2): نافذة التحذير الوحيدة في التطبيق غير المبنية على مكوّن Modal الموحَّد —
  // نفس إضافات role="dialog" وaria-modal ومستمع Escape ومنع تمرير الصفحة ومنها خلفها، بالإضافة
  // إلى الإغلاق بالضغط على الخلفية (لم يكن متاحاً من قبل، فقط زر «فهمت»).
  useEffect(() => {
    if (!flash) return;
    const onKey = (e: KeyboardEvent) => { if (e.key === 'Escape') onClose(); };
    document.addEventListener('keydown', onKey);
    const prevOverflow = document.body.style.overflow;
    document.body.style.overflow = 'hidden';
    return () => { document.removeEventListener('keydown', onKey); document.body.style.overflow = prevOverflow; };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [!!flash]);
  if (!flash) return null;
  return (
    <div className="fixed inset-0 z-[200] flex items-center justify-center p-4" role="dialog" aria-modal="true" aria-label="تحذير: تجاوز الاعتماد المالي المتاح" onClick={onClose}>
      <div className="absolute inset-0 overdraft-flash-bg" />
      <div className="relative bg-white dark:bg-[#0d1a33] border-4 border-red-600 rounded-2xl p-6 max-w-md w-full text-center shadow-2xl" onClick={e => e.stopPropagation()}>
        <ShieldAlert size={44} className="mx-auto text-red-600 mb-2" />
        <h3 className="font-head font-black text-lg sm:text-xl text-red-700 mb-2">تحذير: تجاوز الاعتماد المالي المتاح</h3>
        {flash.itemLabel && <p className="text-[13.5px] text-gray-700 dark:text-gray-200 mb-1">المادة: <b>{flash.itemLabel}</b></p>}
        <p className="text-[13.5px] text-gray-700 dark:text-gray-200 mb-4">قيمة التجاوز: <b className="num text-red-700">{fmtDZD(flash.overdraftAmount)}</b></p>
        <p className="text-[12px] text-gray-500 mb-4">لن يُحفَظ هذا التسجيل إلا بصلاحية مدير واستثناء موثّق يُسجَّل في سجل الرقابة.</p>
        <button className="btn-p w-full" onClick={onClose}>فهمت</button>
      </div>
    </div>
  );
}

// البند 2 (الجزء أ): هيكل تحميل (skeleton) بسيط موحَّد يُستبدَل به نص «جارٍ تحميل البيانات...»
// الفارغ أثناء الجلب الأولي لبيانات المؤسسة/السنة — يحاكي شكل شريط الفلاتر وصفوف الجدول الفعلي
// لأي من صفحات النفقات/الإيرادات/التحويلات (وبقية الصفحات أيضاً، نفس المظهر العام) فيبدو التطبيق
// جاهزاً للاستعمال فوراً بدل شاشة فارغة بلا أي تلميح بصري. motion-safe: يحترم تلقائياً تفضيل
// المستخدم لتقليل الحركة (prefers-reduced-motion) — لا نبض إطلاقاً في هذه الحالة، فقط أشرطة ثابتة.
function PageSkeleton() {
  return (
    <div className="space-y-3" aria-hidden="true">
      <div className="card p-3 flex flex-wrap gap-2">
        {[0, 1, 2, 3].map(i => <div key={i} className="motion-safe:animate-pulse h-10 flex-1 min-w-[110px] bg-gray-200 dark:bg-[#1c2d4e] rounded-xl" />)}
      </div>
      <div className="card p-4 space-y-2.5">
        {[0, 1, 2, 3, 4, 5].map(i => <div key={i} className="motion-safe:animate-pulse h-11 bg-gray-200 dark:bg-[#1c2d4e] rounded-lg" />)}
      </div>
    </div>
  );
}

// شريط تقدم مصغَّر موحَّد يستعمل داخل بطاقات الأبواب والمواد — يتحول للأحمر تلقائياً عند تجاوز 100%.
function MiniProgress({ pct }: { pct: number }) {
  const clamped = Math.min(100, Math.max(0, pct));
  return (
    <div className="flex items-center gap-2">
      <div className="flex-1 h-2 bg-gray-200 dark:bg-[#1c2d4e] rounded-full overflow-hidden">
        <div className={`h-full fx-wave ${pct > 100 ? 'bg-red-500' : 'bg-[#0ea5e9]'}`} style={{ width: `${clamped}%` }} />
      </div>
      <span className="text-[12px] font-bold num shrink-0">{pct}%</span>
    </div>
  );
}

// بطاقة فرعية لمادة واحدة داخل الباب: رقم المادة ورمزها واسمها، الاعتماد المخصَّص، المبلغ
// المحصَّل/المصروف، الرصيد المتبقي، نسبة الإنجاز/الاستهلاك، وأزرار العمليات الخاصة بها.
// ثلاثة مبالغ بألوان مختلفة — كل مبلغ لا ينقسم، وينزل إلى سطر جديد عند ضيق المكان
function Amounts({ isRevenue, credit, achieved, achievedLabel, remaining }: any) {
  const cell = (label: string, value: number, color: string) => (
    <span className="whitespace-nowrap">
      <span className="block text-[11.5px] font-bold text-gray-500 dark:text-gray-400">{label}</span>
      <span className={`block font-head font-black num text-[13.5px] ${color}`}>{fmtDZD(value)}</span>
    </span>
  );
  return (
    <span className="flex flex-wrap justify-between gap-x-3 gap-y-1">
      {cell(isRevenue ? 'المقدر' : 'الاعتماد', credit, 'text-[#10275a] dark:text-white')}
      {cell(achievedLabel, achieved, isRevenue ? 'text-sky-600 dark:text-sky-400' : 'text-amber-600 dark:text-amber-400')}
      {cell(isRevenue ? 'الباقي' : 'المتبقي', remaining, remaining < 0 ? 'text-red-600' : 'text-emerald-600 dark:text-emerald-400')}
    </span>
  );
}

function CardProgress({ isRevenue, credit, achieved, pct }: any) {
  if (!isRevenue) return pct === undefined ? null : <MiniProgress pct={pct} />;
  const value = credit > 0 ? Math.round((achieved / credit) * 100) : 0;
  return (
    <div className="h-2 rounded-full bg-sky-100 dark:bg-sky-950 overflow-hidden">
      <div className="h-full rounded-full bg-sky-500 fx-wave" style={{ width: `${Math.min(100, Math.max(0, value))}%` }} />
    </div>
  );
}

// غلق السنة: وضعية استهلاك الميزانية + الحسابات الخارجة عن الميزانية (سجل مستمر لا يرتبط بالسنة المالية)
const SHB_ACCOUNTS: Record<string, string> = { '511': '511', '512': '512', lib: '512 — دعم المكتبات', '513': '513' };
const SPECIAL_ROWS = [['b2', 'الفرع 02: نفقات تسيير أقسام الرياضة والدراسة'], ['b3a', 'الفرع 03: نفقات النشاط التربوي الاستثنائي'], ['b3b', 'الفرع 03: المنحة المدرسية للتجهيز'], ['b3c', 'الفرع 03: نفقات الكتاب المدرسي']];

function ClosingDocs({ ctx, institution }: any) {
  const key = `shb:${institution?.id}`;
  const yearNo = Number(ctx.year.year);
  const [tab, setTab] = useState('usage');
  const [asOf, setAsOf] = useState(`${yearNo}-12-31`);
  const [shb, setShb] = useState<any>(null);
  const [account, setAccount] = useState('511');
  const [form, setForm] = useState<any>({ date: todayStr(), finYear: String(yearNo), receipt: '', label: '', amount: '' });
  const [pay, setPay] = useState<any>(null);
  const [err, setErr] = useState('');
  useEffect(() => {
    let alive = true;
    localDb.getSetting<any>(key).then(v => { if (alive) setShb({ treasury: '', rows: [], branches: {}, ...v }); }).catch(() => { if (alive) setErr('تعذّر تحميل السجل'); });
    return () => { alive = false; };
  }, [key]);
  if (!shb) return <div className="card p-4 font-bold">{err || 'جارٍ التحميل...'}</div>;

  const persist = async (next: any) => {
    try { await localDb.setSetting(key, next); setShb(next); setErr(''); return true; }
    catch { setErr('تعذّر الحفظ'); return false; }
  };
  const paid = (row: any, from: string, to: string) => row.payments.filter((p: any) => p.date >= from && p.date <= to).reduce((t: number, p: any) => t + p.amount, 0);
  const remaining = (row: any) => row.date <= asOf ? row.amount - paid(row, '', asOf) : 0;
  const rowsOf = (acc: string) => shb.rows.filter((r: any) => r.account === acc);
  const balance = (acc: string) => rowsOf(acc).reduce((t: number, r: any) => t + remaining(r), 0);
  const print = (title: string) => window.dispatchEvent(new CustomEvent('app-print', { detail: { title } }));
  const addReceipt = async () => {
    const amount = toCentimes(form.amount);
    if (!form.date || !form.label.trim() || amount <= 0) { setErr('التاريخ والتعيين ومبلغ موجب إجبارية'); return; }
    const row = { id: Date.now(), account, date: form.date, finYear: form.finYear, receipt: form.receipt, label: form.label.trim(), amount, payments: [] };
    if (await persist({ ...shb, rows: [...shb.rows, row] })) setForm({ ...form, receipt: '', label: '', amount: '' });
  };
  const addPayment = async () => {
    const amount = toCentimes(pay.amount);
    const row = shb.rows.find((r: any) => r.id === pay.id);
    const left = row.amount - row.payments.reduce((t: number, p: any) => t + p.amount, 0);
    if (!pay.date || pay.date < row.date || amount <= 0) { setErr('تاريخ الدفع لا يسبق القبض، والمبلغ موجب'); return; }
    if (amount > left) { setErr(`لا يمكن أن يصبح الرصيد سالباً. المتبقي: ${fmtDZD(left)}`); return; }
    const rows = shb.rows.map((r: any) => r.id === pay.id ? { ...r, payments: [...r.payments, { date: pay.date, amount, note: pay.note }] } : r);
    if (await persist({ ...shb, rows })) setPay(null);
  };
  const remove = async (row: any) => {
    if (!window.confirm(row.payments.length ? 'إلغاء آخر دفع من هذا الوصل؟' : 'حذف هذا الوصل المسجل خطأ؟')) return;
    const rows = row.payments.length
      ? shb.rows.map((r: any) => r.id === row.id ? { ...r, payments: r.payments.slice(0, -1) } : r)
      : shb.rows.filter((r: any) => r.id !== row.id);
    await persist({ ...shb, rows });
  };

  const chapters = ctx.chapters.filter((c: any) => c.budget_type === 'expense').sort((a: any, b: any) => parseInt(a.code, 10) - parseInt(b.code, 10));
  const chapterRows = chapters.map((c: any) => {
    const st = sumStats(ctx.items.filter((i: any) => i.chapter_id === c.id).map((i: any) => ctx.statsByItem.get(i.id)).filter(Boolean));
    return { key: c.id, label: `${c.code} — ${c.title}`, credit: st.governingCredit, used: st.paid };
  });
  const special = shb.branches[ctx.year.id] || {};
  const specialRows = SPECIAL_ROWS.map(([k, label]) => ({ key: k, label, credit: special[k]?.credit || 0, used: special[k]?.used || 0 }));
  const allRows = [...chapterRows, ...specialRows];
  const totals = allRows.reduce((t: any, r: any) => ({ credit: t.credit + r.credit, used: t.used + r.used }), { credit: 0, used: 0 });
  const pct = (used: number, credit: number) => credit > 0 ? `${Math.round((used / credit) * 1000) / 10}%` : '—';
  const setSpecial = (k: string, field: string, value: string) => persist({ ...shb, branches: { ...shb.branches, [ctx.year.id]: { ...special, [k]: { ...special[k], [field]: toCentimes(value || '0') } } } });

  const yearStart = `${asOf.slice(0, 4)}-01-01`;
  const recap = Object.keys(SHB_ACCOUNTS).map(acc => {
    const opening = rowsOf(acc).reduce((t: number, r: any) => t + (r.date < yearStart ? r.amount - r.payments.filter((p: any) => p.date < yearStart).reduce((a: number, p: any) => a + p.amount, 0) : 0), 0);
    const income = rowsOf(acc).reduce((t: number, r: any) => t + (r.date >= yearStart && r.date <= asOf ? r.amount : 0), 0);
    const out = rowsOf(acc).reduce((t: number, r: any) => t + paid(r, yearStart, asOf), 0);
    return { acc, opening, income, out, closing: opening + income - out };
  });

  const table = (head: string[], body: any[][], foot?: any[]) => (
    <div className="overflow-x-auto"><table className="w-full text-[12px] border-collapse">
      <thead><tr>{head.map(h => <th key={h} className="border p-1">{h}</th>)}</tr></thead>
      <tbody>{body.map((r, i) => <tr key={i}>{r.map((c, j) => <td key={j} className="border p-1 text-center">{c}</td>)}</tr>)}
        {foot && <tr className="font-black">{foot.map((c, j) => <td key={j} className="border p-1 text-center">{c}</td>)}</tr>}
      </tbody>
    </table></div>
  );
  const field = (label: string, value: string, onChange: any, type = 'text') => (
    <label className="block text-[13px] font-bold">{label}<input className="inp" type={type} inputMode={label.includes('المبلغ') ? 'decimal' : undefined} value={value} onChange={e => onChange(e.target.value)} /></label>
  );
  const open = shb.rows.filter((r: any) => r.account === account && r.amount > r.payments.reduce((t: number, p: any) => t + p.amount, 0) || r.account === account && r.payments.length);

  return <div className="space-y-3">
    <div className="no-print grid grid-cols-2 sm:grid-cols-4 gap-2">
      {[['usage', 'الاستهلاك'], ['shb', 'خارج الميزانية'], ['alloc512', 'تخصيص 512'], ['recap', 'الخلاصة']].map(([k, l]) => <button key={k} type="button" className={tab === k ? 'btn-p' : 'btn-s'} onClick={() => { setTab(k); setErr(''); setPay(null); }}>{l}</button>)}
    </div>
    {err && <p className="no-print font-bold text-red-600">{err}</p>}

    {tab === 'usage' && <div className="card p-3 space-y-3 print-area">
      <p className="font-black text-center">وضعية استهلاك ميزانية التسيير حسب الأبواب — موقوفة إلى غاية {yearNo}/12/31</p>
      {table(['الباب', 'الاعتماد المفتوح', 'المستهلك', 'الرصيد', 'النسبة'],
        allRows.map((r: any) => [r.label, fmtDZD(r.credit), fmtDZD(r.used), fmtDZD(r.credit - r.used), pct(r.used, r.credit)]),
        ['المجموع العام', fmtDZD(totals.credit), fmtDZD(totals.used), fmtDZD(totals.credit - totals.used), pct(totals.used, totals.credit)])}
      {ctx.canWrite && <details className="no-print"><summary className="font-bold">مبالغ الفرعين 02 و03 (تُدخل يدوياً)</summary>
        {SPECIAL_ROWS.map(([k, label]) => <div key={k} className="grid grid-cols-2 gap-2 mt-2">
          <p className="col-span-2 text-[12px] font-bold">{label}</p>
          {['credit', 'used'].map(f => <input key={`${ctx.year.id}${k}${f}`} className="inp" inputMode="decimal" placeholder={f === 'credit' ? 'الاعتماد (دج)' : 'المستهلك (دج)'} defaultValue={special[k]?.[f] ? special[k][f] / 100 : ''} onBlur={e => setSpecial(k, f, e.target.value)} />)}
        </div>)}
      </details>}
      <button type="button" className="no-print btn-p w-full" onClick={() => print('وضعية استهلاك ميزانية التسيير')}>طباعة / PDF</button>
    </div>}

    {tab !== 'usage' && <div className="no-print card p-3 space-y-2">
      {field('الوضعية إلى غاية', asOf, setAsOf, 'date')}
      <label className="block text-[13px] font-bold">رقم حساب الخزينة<input key={shb.treasury} className="inp" defaultValue={shb.treasury} disabled={!ctx.canWrite} onBlur={e => persist({ ...shb, treasury: e.target.value })} /></label>
    </div>}

    {tab === 'shb' && <>
      <div className="no-print grid grid-cols-2 gap-2">
        {Object.entries(SHB_ACCOUNTS).map(([k, l]) => <button key={k} type="button" className={account === k ? 'btn-p' : 'btn-s'} onClick={() => { setAccount(k); setPay(null); setErr(''); }}>{l}</button>)}
      </div>
      {ctx.canWrite && <details className="no-print card p-3"><summary className="font-black">➕ تسجيل وصل قبض في {SHB_ACCOUNTS[account]}</summary>
        <div className="space-y-2 mt-2">
          {field('تاريخ القبض', form.date, (v: string) => setForm({ ...form, date: v, finYear: v.slice(0, 4) }), 'date')}
          {field('السنة المالية', form.finYear, (v: string) => setForm({ ...form, finYear: v }))}
          {field('رقم الوصل', form.receipt, (v: string) => setForm({ ...form, receipt: v }))}
          {field('التعيين (أدق التفاصيل وصاحب المبلغ)', form.label, (v: string) => setForm({ ...form, label: v }))}
          {field('المبلغ (دج)', form.amount, (v: string) => setForm({ ...form, amount: v }))}
          <button type="button" className="btn-p w-full" onClick={addReceipt}>حفظ</button>
        </div>
      </details>}
      <div className="card p-3 space-y-3 print-area">
        <p className="font-black text-center">الحسابات الخارجة عن الميزانية SHB — البند {SHB_ACCOUNTS[account]} — إلى غاية {asOf}</p>
        {shb.treasury && <p className="hidden print:block">حساب الخزينة: {shb.treasury}</p>}
        {table(['السنة المالية', 'رقم الوصل', 'التعيين', 'المبلغ'],
          rowsOf(account).filter((r: any) => remaining(r) > 0).map((r: any) => [r.finYear, r.receipt, r.label, fmtDZD(remaining(r))]),
          ['', '', `الرصيد إلى غاية ${asOf}`, fmtDZD(balance(account))])}
        <button type="button" className="no-print btn-p w-full" onClick={() => print(`الحسابات الخارجة عن الميزانية — ${SHB_ACCOUNTS[account]}`)}>طباعة / PDF</button>
      </div>
      {ctx.canWrite && open.length > 0 && <div className="no-print card p-3 space-y-2">
        <p className="font-black">عمليات الوصولات</p>
        {open.map((r: any) => {
          const left = r.amount - r.payments.reduce((t: number, p: any) => t + p.amount, 0);
          return <div key={r.id} className="border rounded-xl p-2 space-y-2 text-[13px] font-bold">
            <p>{r.receipt ? `وصل ${r.receipt} — ` : ''}{r.label}</p>
            <p>المقبوض {fmtDZD(r.amount)} • المتبقي {fmtDZD(left)}</p>
            <div className="grid grid-cols-2 gap-2">
              <button type="button" className="btn-s" disabled={left <= 0} onClick={() => setPay({ id: r.id, date: todayStr(), amount: '', note: '' })}>دفع</button>
              <button type="button" className="btn-s" onClick={() => remove(r)}>{r.payments.length ? 'إلغاء آخر دفع' : 'حذف'}</button>
            </div>
            {pay?.id === r.id && <div className="space-y-2">
              {field('تاريخ الدفع', pay.date, (v: string) => setPay({ ...pay, date: v }), 'date')}
              {field('المبلغ (دج)', pay.amount, (v: string) => setPay({ ...pay, amount: v }))}
              {field('البيان', pay.note, (v: string) => setPay({ ...pay, note: v }))}
              <button type="button" className="btn-p w-full" onClick={addPayment}>تأكيد الدفع</button>
            </div>}
          </div>;
        })}
      </div>}
    </>}

    {tab === 'alloc512' && <Account512Panel institution={institution} fiscalYear={String(yearNo)} currentBalanceCentimes={balance('512')} canWrite={ctx.canWrite} onAfterChange={async () => { const v = await localDb.getSetting<any>(key); setShb({ treasury: '', rows: [], branches: {}, ...v }); }} />}

    {tab === 'recap' && <div className="card p-3 space-y-3 print-area">
      <p className="font-black text-center">خلاصة الحسابات الخارجة عن الميزانية SHB إلى غاية {asOf}</p>
      {shb.treasury && <p className="hidden print:block">حساب الخزينة: {shb.treasury}</p>}
      {table(['البند', 'رصيد أول السنة', 'المداخيل', 'المصاريف', 'الرصيد'],
        recap.map(r => [SHB_ACCOUNTS[r.acc], fmtDZD(r.opening), fmtDZD(r.income), fmtDZD(r.out), fmtDZD(r.closing)]),
        ['المجموع', ...(['opening', 'income', 'out', 'closing'] as const).map(k => fmtDZD(recap.reduce((t, r) => t + r[k], 0)))])}
      <button type="button" className="no-print btn-p w-full" onClick={() => print('خلاصة الحسابات الخارجة عن الميزانية')}>طباعة / PDF</button>
    </div>}
  </div>;
}

// الطباعة: ترويس رسمي أعلى الوثيقة، ومكان وتاريخ التحرير وتوقيع محرر الوثيقة أسفلها
const PRINT_TITLES: Record<string, string> = { revenues: 'كشف الإيرادات', expenses: 'كشف النفقات', transfers: 'سجل التحويلات', credits: 'كشف اعتمادات النفقات' };
const SIGNERS = { director: 'المدير - الآمر بالصرف', accountant: 'المقتصد - المسير المالي' };

const PRINT_CONTENT = { chapters: 'الأبواب والمواد فقط', all: 'الأبواب والمواد مع العمليات', ops: 'العمليات وحدها' };

function PrintFrame({ institution, year, title, section, children }: any) {
  const hasContent = section === 'revenues' || section === 'expenses';
  const [content, setContent] = useState<keyof typeof PRINT_CONTENT>('chapters');
  const key = `print_info:${institution?.id}`;
  const [info, setInfo] = useState<any>({ wilaya: '', mecano: '', place: '', date: todayStr(), signer: 'both', title: '' });
  const [open, setOpen] = useState(false);
  useEffect(() => {
    let alive = true;
    const show = async (event?: any) => {
      const saved: any = await localDb.getSetting<any>(key).catch(() => null);
      if (!alive) return;
      setInfo({ wilaya: saved?.wilaya || institution?.wilaya || '', mecano: saved?.mecano || '', place: saved?.place || institution?.commune || '', signer: saved?.signer || 'both', date: todayStr(), title: event?.detail?.title || title });
      setContent('chapters');
      setOpen(true);
    };
    window.addEventListener('app-print', show);
    return () => { alive = false; window.removeEventListener('app-print', show); };
  }, [key, title, institution]);
  const set = (name: string, value: string) => setInfo({ ...info, [name]: value });
  const confirm = async () => {
    const { wilaya, mecano, place, signer } = info;
    await localDb.setSetting(key, { wilaya, mecano, place, signer }).catch(() => {});
    setOpen(false);
    document.body.dataset.print = hasContent ? content : 'all';
    setTimeout(() => window.print(), 300);
  };
  const field = (name: string, label: string, type = 'text') => (
    <div><label className="lbl">{label}</label><input className="inp" type={type} value={info[name]} onChange={e => set(name, e.target.value)} /></div>
  );
  const sign = (who: 'director' | 'accountant') => <div className="min-w-[45%] text-center font-bold">{SIGNERS[who]}<div className="h-24" /></div>;
  return <>
    <div className="hidden print:block text-center text-black mb-4 leading-relaxed">
      <p className="font-bold">الجمهورية الجزائرية الديمقراطية الشعبية</p>
      <p className="font-bold">وزارة التربية الوطنية</p>
      <div className="text-right mt-2">
        <p>مديرية التربية لولاية: {info.wilaya || institution?.wilaya || '............'}</p>
        <p>المؤسسة: {institution?.name}</p>
        <p>الرقم الميكانوغرافي: {info.mecano || '............'}</p>
      </div>
      <p className="font-black text-lg mt-3">{info.title || title}{year?.year ? ` — السنة المالية ${year.year}` : ''}</p>
    </div>
    {children}
    <div className="hidden print:block text-black mt-8" style={{ breakInside: 'avoid' }}>
      <p className="text-left mb-3">حُرّر بـ: {info.place || '............'} في: {info.date}</p>
      <div dir="rtl" className={`flex ${info.signer === 'both' ? 'justify-between' : 'justify-end'}`}>
        {info.signer !== 'director' && sign('accountant')}
        {info.signer !== 'accountant' && sign('director')}
      </div>
    </div>
    {open && <Modal title="إعداد الطباعة" onClose={() => setOpen(false)}>
      <div className="space-y-3">
        <div><label className="lbl">محرر الوثيقة</label>
          <select className="inp" value={info.signer} onChange={e => set('signer', e.target.value)}>
            <option value="director">{SIGNERS.director}</option>
            <option value="accountant">{SIGNERS.accountant}</option>
            <option value="both">كلاهما</option>
          </select>
        </div>
        {hasContent && <div><label className="lbl">محتوى الطباعة</label>
          <select className="inp" value={content} onChange={e => { const v = e.target.value as keyof typeof PRINT_CONTENT; setContent(v); set('title', v === 'ops' ? (section === 'revenues' ? 'سجل الإيرادات' : 'سجل النفقات') : title); }}>
            {Object.entries(PRINT_CONTENT).map(([k, v]) => <option key={k} value={k}>{v}</option>)}
          </select>
        </div>}
        {field('title', 'عنوان الكشف')}
        {field('wilaya', 'الولاية')}
        {field('mecano', 'الرقم الميكانوغرافي')}
        {field('place', 'مكان التحرير')}
        {field('date', 'تاريخ التحرير', 'date')}
        <button type="button" className="btn-p w-full" onClick={confirm}>طباعة / PDF</button>
      </div>
    </Modal>}
  </>;
}

// مؤثرات البطاقات: موج في شريط التقدم، لمعة مرآة، توهج بلون القسم، ووميض عند تجاوز الاعتماد
const CARD_FX_CSS = `
.fx-card{position:relative;box-shadow:0 0 12px -3px var(--fx-glow)}
.fx-rev{--fx-glow:rgba(14,165,233,.55)}
.fx-exp{--fx-glow:rgba(16,185,129,.55)}
.fx-card::after{content:"";position:absolute;inset:0;border-radius:inherit;pointer-events:none;background:linear-gradient(115deg,transparent 40%,rgba(255,255,255,.12) 50%,transparent 60%) no-repeat;background-size:250% 100%;background-position:150% 0;animation:fx-shine 6s ease-in-out infinite}
.fx-over{border-color:#ef4444!important;animation:fx-pulse 1.4s ease-in-out infinite}
.fx-wave{background-image:repeating-linear-gradient(115deg,rgba(255,255,255,0) 0 6px,rgba(255,255,255,.4) 10px,rgba(255,255,255,0) 14px 20px);background-size:44px 100%;animation:fx-wave 1.6s linear infinite}
@keyframes fx-shine{0%,60%{background-position:150% 0}90%,100%{background-position:-50% 0}}
@keyframes fx-pulse{0%,100%{box-shadow:0 0 0 0 rgba(239,68,68,.15)}50%{box-shadow:0 0 14px 3px rgba(239,68,68,.75)}}
@keyframes fx-wave{to{background-position:44px 0}}
@media (prefers-reduced-motion:reduce){.fx-card::after{display:none}.fx-over,.fx-wave{animation:none}}
@media print{.fx-card{box-shadow:none}.fx-card::after{display:none}body[data-print="chapters"] .print-ops,body[data-print="ops"] .print-chapters{display:none!important}}
`;
const cardFx = (isRevenue: boolean, over: boolean) => `fx-card ${isRevenue ? 'fx-rev' : 'fx-exp'} ${over ? 'fx-over' : ''}`;

function ItemSubCard({ code, title, isRevenue = false, credit, achieved, achievedLabel, remaining, pct, statusBadge, actions }: any) {
  return (
    <div className={`rounded-xl border border-[#dce5f5] dark:border-[#1c2d4e] bg-[#f7fafe] dark:bg-[#0f1e38] p-3 space-y-2 ${cardFx(isRevenue, !isRevenue && remaining < 0)}`}>
      <div className="flex items-start justify-between gap-2">
        <p className="font-bold text-[13px] leading-snug inline-flex items-center flex-wrap gap-1">{ltrCode(code)} — {title}<LegalInfoButton code={code} budgetType={isRevenue ? 'revenue' : 'expense'} title={title} /></p>
        {statusBadge}
      </div>
      <Amounts isRevenue={isRevenue} credit={credit} achieved={achieved} achievedLabel={achievedLabel} remaining={remaining} />
      <CardProgress isRevenue={isRevenue} credit={credit} achieved={achieved} pct={pct} />
      {actions && <div className="flex flex-wrap gap-1 pt-1 no-print">{actions}</div>}
    </div>
  );
}

// بطاقة الباب الموحَّدة (النموذج المرجعي): رقم الباب واسمه، أيقونة تدل على طبيعته (إيرادات/نفقات)،
// مؤشر قابل للطي والتوسيع، ملخص مالي (الاعتماد، المحصَّل/المصروف، المتبقي)، وشريط تقدم. عند
// التوسيع تظهر مواده كبطاقات فرعية (ItemSubCard) أسفلها.
function ChapterCard({ code, title, isRevenue, isActive = true, credit, achieved, achievedLabel, remaining, pct, open, onToggle, children, extraHeader }: any) {
  const share = isRevenue ? (credit > 0 ? Math.round((achieved / credit) * 100) : 0) : pct;
  const tone = isRevenue
    ? { border: 'border-sky-300 dark:border-sky-900', bg: 'bg-sky-50 dark:bg-[#10233f]', box: 'bg-sky-500', pill: 'bg-sky-100 text-sky-700 dark:bg-sky-950 dark:text-sky-300' }
    : { border: 'border-emerald-300 dark:border-emerald-900', bg: 'bg-emerald-50 dark:bg-[#0f2a2a]', box: 'bg-emerald-600', pill: 'bg-emerald-100 text-emerald-700 dark:bg-emerald-950 dark:text-emerald-300' };
  return (
    <div className={`rounded-2xl border overflow-hidden ${tone.border} ${isActive ? '' : 'opacity-60'} ${cardFx(isRevenue, !isRevenue && remaining < 0)}`}>
      <button type="button" onClick={onToggle} className={`w-full block p-3 space-y-2.5 text-right no-print ${tone.bg}`}>
        <span className="flex items-center gap-2">
          <span className={`w-11 h-11 rounded-xl grid place-items-center shrink-0 text-white font-head font-black num text-[15px] ${tone.box}`}>{ltrCode(code)}</span>
          <span className="flex-1 min-w-0 font-head font-extrabold text-[14px] leading-snug">{title}{!isActive && ' (معطّل)'} <LegalInfoButton code={code} budgetType={isRevenue ? 'revenue' : 'expense'} title={title} /></span>
          {share !== undefined && <span className={`shrink-0 rounded-full px-2 py-0.5 text-[12px] font-bold num ${tone.pill}`}>{share}%</span>}
          <ChevronDown size={18} className={`shrink-0 text-gray-500 transition-transform ${open ? 'rotate-180' : ''}`} />
        </span>
        {extraHeader}
        <Amounts isRevenue={isRevenue} credit={credit} achieved={achieved} achievedLabel={achievedLabel} remaining={remaining} />
        <span className="block"><CardProgress isRevenue={isRevenue} credit={credit} achieved={achieved} pct={pct} /></span>
      </button>
      <div className="hidden print:block font-bold px-3 py-2">{ltrCode(code)} — {title} — الاعتماد: {fmtDZD(credit)} — {achievedLabel}: {fmtDZD(achieved)} — المتبقي: {fmtDZD(remaining)}{pct !== undefined ? ` — ${pct}%` : ''}</div>
      {open && <div className="p-3 pt-0 grid sm:grid-cols-2 gap-2 bg-white dark:bg-[#0d1a33]">{children}</div>}
    </div>
  );
}

// بطاقة لوحة القيادة الموحَّدة: أيقونة واحدة مختصرة للإيرادات وأخرى للنفقات (الإيرادات أولاً ثم
// النفقات تحتها مباشرة)، دون أي تصنيفات فرعية (لا «ملتزم به» ولا «مدفوع» منفصلة هنا) — فقط رقم
// رئيسي واحد ومؤشران مختصران ورصيد متبقٍ وشريط تقدم. الضغط عليها ينقل إلى الصفحة التفصيلية
// الكاملة (الإيرادات أو النفقات) التي تحوي كل العمليات وتفاصيل الأبواب والمواد.
// مؤشرا «المتبقي تحصيله» و«الرصيد المتبقي» هنا تحديداً يحملان لوناً متدرجاً حيّاً (أحمر ← برتقالي
// ← أصفر ← أخضر) يعكس goodnessPct الممرَّرة (نسبة التحصيل الفعلية للإيرادات، أو نسبة ما تبقّى غير
// مستهلك للنفقات) — وليس مجرد تغيير شكلي، فهو يعاد احتسابه حيّاً من نفس القيم المالية المعروضة.
function DashboardSummaryCard({ title, icon: Icon, isRevenue, primaryLabel, primary, secondaryLabel, secondary, remainingLabel, remaining, pct, goodnessPct, onClick }: any) {
  const color = gradientColor(goodnessPct);
  return (
    <button type="button" onClick={onClick} className="w-full text-right rounded-2xl border border-[#cfdcf2] dark:border-[#24375c] overflow-hidden hover:shadow-md transition-shadow bg-white dark:bg-[#0d1a33]">
      <div className="flex items-center gap-3 p-3">
        <div className={`w-14 h-14 rounded-2xl grid place-items-center shrink-0 text-white ${isRevenue ? 'bg-[#0ea5e9]' : 'bg-[#10275a]'}`}><Icon size={28} /></div>
        <div className="flex-1 min-w-0">
          <p className="font-head font-extrabold text-[18px]">{title}</p>
          <p className="text-[12px] text-gray-500">{primaryLabel} <b className="font-head font-black num text-[16px] text-[#0f2a5c] dark:text-[#7dd3fc]">{primary}</b></p>
        </div>
        <ChevronDown size={20} className="shrink-0 text-gray-400 -rotate-90" />
      </div>
      <div className="grid grid-cols-2 gap-2 px-4 pb-3 text-center">
        <div className="bg-[#f7fafe] dark:bg-[#0f1e38] rounded-xl p-2"><p className="text-[12px] font-bold text-gray-500">{secondaryLabel}</p><p className="font-head font-black num text-[14px] text-[#0369a1] dark:text-[#7dd3fc]">{secondary}</p></div>
        <div className="rounded-xl p-2 border-2" style={{ background: `${color}14`, borderColor: `${color}55` }}>
          <p className="text-[12px] font-bold" style={{ color }}>{remainingLabel}</p>
          <p className="font-head font-black num text-[14px]" style={{ color }}>{fmtDZD(remaining)}</p>
        </div>
      </div>
      <div className="px-4 pb-4">
        <div className="flex items-center gap-2">
          <div className="flex-1 h-2 bg-gray-200 dark:bg-[#1c2d4e] rounded-full overflow-hidden">
            <div className="h-full rounded-full transition-all duration-300" style={{ width: `${Math.min(100, Math.max(0, pct))}%`, background: color }} />
          </div>
          <span className="text-[12px] font-bold num shrink-0" style={{ color }}>{pct}%</span>
        </div>
      </div>
    </button>
  );
}

// بطاقة مؤشر عريضة وعمودية بأسلوب التصميم المرجعي القديم: مربع أيقونة ملوَّن أعلى اليمين، عنوان
// بارز، رقم رئيسي كبير بلون سماوي فاتح، صف من الخلايا الثانوية (رمادية مزرقة للعناوين، سماوية
// للأرقام) أسفله، وشريط تقدم اختياري مع نسبة مئوية — بديل شبكة البطاقات الصغيرة ذات العمودين،
// مناسب للهاتف (عمود واحد) والحاسوب (يتمدد أفقياً) معاً دون تغيير أي مصدر بيانات.
// الجزء ب (البند 1/2): colorMode='consumption' يُفعِّل نظام ألوان نسبة استهلاك الميزانية الموحَّد
// (src/lib/budgetColors.ts) بدل التدرج اللوني المستمر gradientColor — تحديداً لبطاقة النفقات في
// لوحة القيادة (الملتزم ÷ الاعتماد الحاكم)؛ بطاقة الإيرادات تبقى بلا هذا الخيار فتستمر بـ
// gradientColor تماماً كما كانت («شريط تحصيل الإيرادات يبقى كما هو»). عند تجاوز 100%: الشريط
// يومض أحمر مع سطر تنبيه إضافي أسفله، بدل مجرد لون أحمر ثابت.
function WideMetricCard({ title, icon: Icon, tone, primary, primaryLabel, cells, pct, goodnessPct, onClick, colorMode }: any) {
  const toneMap: Record<string, string> = {
    sky: 'bg-[#0ea5e9]', navy: 'bg-[#10275a]', amber: 'bg-amber-500',
    violet: 'bg-violet-600', rose: 'bg-rose-500', emerald: 'bg-emerald-600',
  };
  const isConsumptionMode = colorMode === 'consumption';
  const overrun = isConsumptionMode && pct !== undefined && isConsumptionOverrun(pct);
  const color = pct !== undefined ? (isConsumptionMode ? consumptionColor(pct) : gradientColor(goodnessPct ?? pct)) : null;
  return (
    <button type="button" onClick={onClick} className="w-full text-right rounded-2xl border border-[#cfdcf2] dark:border-[#24375c] overflow-hidden hover:shadow-md transition-shadow bg-white dark:bg-[#0d1a33]">
      <div className="flex items-center gap-3 p-4">
        <div className={`w-14 h-14 rounded-2xl grid place-items-center shrink-0 text-white ${toneMap[tone] || toneMap.navy}`}><Icon size={26} /></div>
        <div className="flex-1 min-w-0">
          <p className="font-head font-extrabold text-[16px] sm:text-[18px]">{title}</p>
          {primaryLabel && <p className="text-[12px] text-gray-500 dark:text-gray-400">{primaryLabel}</p>}
        </div>
        <ChevronDown size={20} className="shrink-0 text-gray-400 -rotate-90" />
      </div>
      <p className="font-head font-black text-2xl sm:text-3xl num text-center text-[#0f2a5c] dark:text-[#7dd3fc] px-4 -mt-1 pb-2" style={{ direction: 'rtl' }}>{primary}</p>
      {cells && cells.length > 0 && (
        <div className="grid gap-2 px-4 pb-3" style={{ gridTemplateColumns: `repeat(${Math.min(cells.length, 2)}, minmax(0,1fr))` }}>
          {cells.map((c: any, i: number) => (
            <div key={i} className="bg-[#f7fafe] dark:bg-[#0f1e38] rounded-xl p-2.5 text-center">
              <p className="text-[12px] font-bold text-gray-500 dark:text-[#9db3dc]">{c.label}</p>
              <p className={`font-head font-black num text-[14px] ${c.tone === 'warn' ? 'text-amber-700 dark:text-amber-400' : c.tone === 'danger' ? 'text-red-600' : 'text-[#0369a1] dark:text-[#7dd3fc]'}`}>{c.value}</p>
            </div>
          ))}
        </div>
      )}
      {pct !== undefined && (
        <div className="px-4 pb-4">
          <div className="flex items-center gap-2">
            <div className="flex-1 h-2 bg-gray-200 dark:bg-[#1c2d4e] rounded-full overflow-hidden">
              <div className={`h-full rounded-full transition-all duration-300 ${overrun ? BUDGET_OVERRUN_BLINK_CLASS : ''}`} style={{ width: `${Math.min(100, Math.max(0, pct))}%`, background: overrun ? undefined : (color || '#0ea5e9') }} />
            </div>
            <span className="text-[12px] font-bold num shrink-0" style={{ color: color || '#0ea5e9' }}>{pct}%</span>
          </div>
          {overrun && <p className="text-[12px] font-bold text-red-700 dark:text-red-400 mt-1.5 flex items-center gap-1"><AlertTriangle size={13} className="shrink-0" /> تجاوز الاعتماد الحاكم — الاستهلاك يفوق 100%</p>}
        </div>
      )}
    </button>
  );
}

function Dashboard({ ctx, go }: any) {
  const revItems = ctx.items.filter((i: any) => ctx.chapters.find((c: any) => c.id === i.chapter_id)?.budget_type === 'revenue');
  const expItems = ctx.items.filter((i: any) => ctx.chapters.find((c: any) => c.id === i.chapter_id)?.budget_type === 'expense');
  const rev = sumStats(revItems.map((i: any) => ctx.statsByItem.get(i.id)));
  // مؤشرات الإيرادات الثلاثة مفصولة تماماً (الفقرة 1 من الأمر): إجمالي (الاعتماد النهائي المسجَّل
  // على مواد الإيرادات)، تقديرات (عمليات "تقدير/اعتماد" فقط)، ومحصَّلة فعلياً (عمليات "تحصيل" فقط)
  // — لا تُجمع هذه الطبائع المحاسبية المختلفة في رقم واحد مضلِّل.
  const revTotal = rev.finalCredit;
  const revEstimated = rev.estimated;
  const revCollected = rev.collected;
  const revBase = revEstimated > 0 ? revEstimated : revTotal;
  const revPct = revBase > 0 ? Math.round((revCollected / revBase) * 1000) / 10 : 0;

  // مصدر موحَّد وحيد (lib/calc.ts) لأرقام التخصيص/التوزيع — نفس القيم حرفياً المعروضة في واجهة
  // «تخصيص اعتمادات النفقات»، فلا يمكن أن يختلف الرقم بين الشاشتين لنفس البيانات.
  const distSummary = distribution(ctx, revItems);
  // الالتزامات القائمة والنفقات المدفوعة فعلياً والرصيد المتاح: تُحتسب من نفس "governingRemaining"
  // الموحَّد (lib/calc.ts) المستعمل في كل شاشات تسجيل النفقة والتحقق في الخادم معاً — فلا يوجد خصم
  // مزدوج: committed يشمل أصلاً أي مبلغ دُفع من نفس العملية (paid ≤ committed دائماً لكل سجل نفقة)،
  // فطرح committed مرة واحدة فقط من الاعتماد الحاكم يُعطي الرصيد الصحيح دون طرح المدفوعات مجدداً.
  const expAll = sumStats(expItems.map((i: any) => ctx.statsByItem.get(i.id)));
  const outstandingCommitments = expAll.unpaidCommitted;
  const actualPaid = expAll.paid;
  const availableBalance = expAll.governingRemaining;
  const expConsumptionPct = expAll.governingPct;
  const expGoodnessPct = Math.max(0, 100 - expConsumptionPct);

  return (
    <div className="space-y-4">
      {isPlaceholderInstitutionName(ctx.activeInstitution?.name) && (
        <div className="bg-amber-50 border border-amber-300 rounded-xl p-3 flex flex-wrap items-center gap-2 no-print">
          <ShieldAlert size={18} className="text-amber-700 shrink-0" />
          <p className="text-[13px] text-amber-800 flex-1">هذه المؤسسة لا تزال بتسمية مؤقتة. أدخل الاسم الرسمي الحقيقي الآن ليظهر في كل مكان بالتطبيق (لوحة التحكم، التقارير، النسخ الاحتياطية...).</p>
          <button className="btn-p text-[13px]" onClick={() => go('institutions')}>تسجيل الاسم الرسمي الآن</button>
        </div>
      )}
      {ctx.items.length === 0 && <div className="bg-amber-50 border border-amber-200 rounded-xl p-3 text-sm">التصنيف فارغ من المواد عمداً: التطبيق لا يخترع تسميات رسمية. أضف المواد يدوياً أو استوردها من Excel في قسم «الأبواب والمواد». <button className="text-green-800 font-bold underline" onClick={() => go('classification')}>فتح التصنيف</button></div>}
      <div className="max-w-xl mx-auto w-full space-y-3">
        {/* زر «نفقة سريعة» العريض السابق انتقل إلى صف عنوان الهيدر مباشرة بجانب «لوحة القيادة» —
            لم يعد مكرَّراً هنا، نفس الدالة ونفس الشرط (ctx.canWrite) محفوظان هناك بلا أي تغيير. */}
        {/* بطاقات عريضة وعمودية مجمَّعة منطقياً (إيرادات / نفقات واعتمادات / حوالات غير مستكملة) —
            كل التسعة مؤشرات محفوظة بالكامل، موزَّعة ضمن ثلاث بطاقات بأسلوب التصميم المرجعي القديم. */}
        <WideMetricCard
          title="الإيرادات" icon={TrendingUp} tone="sky"
          primaryLabel="الإيرادات المقدَّرة" primary={fmtDZD(revEstimated)}
          onClick={() => go('revenues')}
        />
        <WideMetricCard
          title="النفقات والاعتمادات" icon={TrendingDown} tone="navy"
          primaryLabel="النفقات المدفوعة فعلياً" primary={fmtDZD(actualPaid)}
          onClick={() => go('expenses')}
        />
        {/* الدائرة النسبية لنسبة استهلاك الميزانية — العنوان يميناً والدائرة يساراً */}
        <div className="card p-4 flex items-center gap-4 transition-all duration-300 hover:shadow-[0_0_20px_rgba(14,165,233,0.22)]">
          <div className="flex-1 min-w-0">
            <p className="font-head font-extrabold text-[15px] sm:text-[16px]">نسبة استهلاك الميزانية</p>
            <p className="text-[12.5px] text-gray-500 dark:text-gray-400 mt-0.5">
              المدفوع فعلياً: <b className="num text-[#0f2a5c] dark:text-[#7dd3fc]" style={{ direction: 'rtl' }}>{fmtDZD(actualPaid)}</b>
            </p>
            <p className="text-[12.5px] text-gray-500 dark:text-gray-400">
              المتبقي: <b className={`num ${availableBalance < 0 ? 'text-red-600' : 'text-emerald-700 dark:text-emerald-400'}`} style={{ direction: 'rtl' }}>{fmtDZD(availableBalance)}</b>
            </p>
            {isConsumptionOverrun(expConsumptionPct) && (
              <p className="text-[12px] font-bold text-red-600 mt-1 flex items-center gap-1"><AlertTriangle size={13} /> تجاوز الاعتماد المالي المتاح</p>
            )}
          </div>
          <div className="relative shrink-0" style={{ width: 96, height: 96 }}>
            <svg width={96} height={96} viewBox="0 0 96 96">
              <circle cx={48} cy={48} r={40} fill="none" stroke="currentColor" className="text-gray-200 dark:text-[#1c2d4e]" strokeWidth={10} />
              <circle cx={48} cy={48} r={40} fill="none"
                stroke={isConsumptionOverrun(expConsumptionPct) ? undefined : consumptionColor(expConsumptionPct)}
                className={isConsumptionOverrun(expConsumptionPct) ? 'budget-overrun-blink-stroke' : ''}
                strokeWidth={10}
                strokeDasharray={2 * Math.PI * 40}
                strokeDashoffset={(2 * Math.PI * 40) * (1 - Math.max(0, Math.min(100, expConsumptionPct)) / 100)}
                strokeLinecap="round"
                transform="rotate(-90 48 48)"
                style={{ transition: 'stroke-dashoffset 0.8s ease-out', filter: 'drop-shadow(0 0 6px rgba(14,165,233,0.45))' }}
              />
            </svg>
            <div className="absolute inset-0 grid place-items-center">
              <span className="font-head font-black text-lg num" style={{ color: consumptionColor(expConsumptionPct) }}>{expConsumptionPct}%</span>
            </div>
          </div>
        </div>

      </div>
    </div>
  );
}

// تسمية مصدر التسجيل + حالة الدفع + حالة استكمال الوثائق — ثلاث حالات مستقلة تماماً، تُحتسب من
// البيانات المحفوظة الفعلية فقط، دون أي قيمة افتراضية: الفصل الإلزامي المطلوب صراحة بين «حالة
// الدفع» (مدفوعة بالكامل أو لا، من paid_centimes مقابل amount_centimes) و«حالة استكمال الوثائق»
// (وجود رقم حوالة الدفع في جدول المتابعة المنفصل expense_payment_tracking أو عدمه).
function sourceLabel(e: any, ctx: any) { return ctx.trackingForExpense(e.id)?.source === 'quick' ? 'نفقة سريعة' : 'إجراء نفقة'; }
function paymentStatusOf(e: any) {
  if (e.status === 'cancelled') return { label: 'ملغاة', cls: 'bg-gray-100 text-gray-600 dark:bg-white/10 dark:text-gray-300' };
  const amt = Number(e.amount_centimes), paid = Number(e.paid_centimes);
  if (amt > 0 && paid >= amt) return { label: 'مدفوعة بالكامل', cls: 'bg-green-50 text-green-700 dark:bg-green-900/30 dark:text-green-300' };
  if (paid > 0) return { label: 'مدفوعة جزئياً', cls: 'bg-blue-50 text-blue-700 dark:bg-blue-900/30 dark:text-blue-300' };
  return { label: 'غير مدفوعة بعد', cls: 'bg-amber-50 text-amber-700 dark:bg-amber-900/30 dark:text-amber-300' };
}
function docStatusOf(e: any, ctx: any) {
  return ctx.isDocComplete(e.id)
    ? { label: 'وثائق مكتملة', cls: 'bg-green-50 text-green-700 dark:bg-green-900/30 dark:text-green-300' }
    : { label: 'بانتظار رقم الحوالة', cls: 'bg-amber-50 text-amber-700 dark:bg-amber-900/30 dark:text-amber-300' };
}
function daysSince(dateStr: string) { return Math.max(0, Math.floor((Date.now() - new Date(dateStr).getTime()) / 86400000)); }

// نافذة خفيفة ومستقلة تماماً عن نموذج تعديل النفقة المالي: إجراء واحد فقط — استكمال رقم حوالة
// الدفع (ورقم صك الخزينة اختيارياً) — عبر /api/payment-tracking، التي تُحدِّث صف المتابعة فقط ولا
// تمسّ سجل النفقة أو مبلغها المدفوع أو رصيد الاعتماد إطلاقاً، تماماً كما يتطلب الأمر (البند 3).
function PaymentOrderModal({ ctx, expense, onClose }: any) {
  const tracking = ctx.trackingForExpense(expense.id);
  const [po, setPo] = useState(tracking?.payment_order_number || '');
  const [chk, setChk] = useState(tracking?.treasury_check_number || '');
  const [err, setErr] = useState(''); const [busy, setBusy] = useState(false);
  const save = async () => {
    if (!po.trim()) { setErr('رقم حوالة الدفع إجباري'); return; }
    setBusy(true); setErr('');
    try {
      await api('/api/payment-tracking', { method: 'PUT', body: JSON.stringify({ expense_id: expense.id, payment_order_number: po.trim(), treasury_check_number: chk.trim() }) });
      ctx.notify('تم استكمال رقم حوالة الدفع — دون أي تغيير في المبلغ المدفوع أو الرصيد');
      await ctx.refresh();
      onClose();
    } catch (e: any) { setErr(e.message); } finally { setBusy(false); }
  };
  return <Modal title="إدخال رقم حوالة الدفع" onClose={onClose}>
    <div className="space-y-3">
      <div className="bg-gray-50 dark:bg-white/5 rounded-xl p-3 text-[12.5px] space-y-0.5">
        <p><b>{expense.subject}</b>{expense.beneficiary ? ` — ${expense.beneficiary}` : ''}</p>
        <p>التاريخ: <span className="num">{expense.expense_date}</span> • المبلغ: <b className="num">{fmtDZD(expense.amount_centimes)}</b> • المادة: {ctx.itName(expense.item_id)}</p>
      </div>
      <div><label className="lbl">رقم حوالة الدفع *</label><input className="inp" value={po} onChange={e => setPo(e.target.value)} autoFocus /></div>
      <div><label className="lbl">رقم صك الخزينة (اختياري)</label><input className="inp" value={chk} onChange={e => setChk(e.target.value)} /></div>
      <p className="text-[12px] text-gray-500">لن يتغيّر المبلغ المدفوع أو رصيد الاعتماد بهذا الإجراء — تحديث لوثيقة الدفع فقط.</p>
      {err && <p className="text-red-600 text-sm font-bold">{err}</p>}
      <button className="btn-p w-full" disabled={busy} onClick={save}>{busy ? 'جارٍ الحفظ...' : 'حفظ رقم الحوالة'}</button>
    </div>
  </Modal>;
}

// مؤشر لوحة القيادة «حوالات غير مستكملة»: قائمة مرتبطة بالمؤسسة والسنة النشطتين فقط (ctx.incompletePaymentOrders
// محسوبة أصلاً من expenses المفلترة بالسنة)، مرتبة بالأقدم أولاً (الأكثر إلحاحاً)، مع عدد الأيام
// منذ تاريخ تسجيل العملية (created_at) وزر إجراء مباشر لكل عملية.
function IncompletePaymentOrdersModal({ ctx, onClose, list, title }: any) {
  const [poFor, setPoFor] = useState<any>(null);
  const items = list || ctx.incompletePaymentOrders;
  return <>
    <Modal wide title={`${title || 'حوالات دفع غير مستكملة'} (${items.length}) — ${ctx.activeInstitution?.name || ''}`} onClose={onClose}>
      {items.length === 0 ? <p className="text-center text-gray-400 py-6">لا توجد حوالات غير مستكملة حالياً — كل النفقات موثّقة بالكامل.</p> : (
        <div className="space-y-2">
          {items.map((e: any) => (
            <div key={e.id} className="border rounded-xl p-3 flex flex-wrap items-center gap-2 dark:border-[#24375c]">
              <div className="flex-1 min-w-[180px]">
                <p className="font-bold text-[13.5px]">{e.subject}{e.beneficiary ? ` — ${e.beneficiary}` : ''}</p>
                <p className="text-[12px] text-gray-500">{ctx.itName(e.item_id)} • {e.document_ref ? `فاتورة: ${e.document_ref} • ` : ''}منذ {daysSince(e.created_at)} يوم</p>
              </div>
              <div className="text-[13px] font-bold num">{fmtDZD(e.amount_centimes)}</div>
              <span className="text-[12px] num text-gray-400">{e.expense_date}</span>
              {ctx.canWrite && <button className="btn-p !py-1.5 text-[12px]" onClick={() => setPoFor(e)}>إدخال رقم حوالة الدفع</button>}
            </div>
          ))}
        </div>
      )}
    </Modal>
    {poFor && <PaymentOrderModal ctx={ctx} expense={poFor} onClose={() => setPoFor(null)} />}
  </>;
}

// نافذة تفاصيل النفقة الكاملة: تُفتح من السجل الرئيسي بدل حشر كل الحقول في الجدول — مراحل النفقة
// كاملة (ملتزم/مصفّى/مأمور/مدفوع)، وثائق الدفع، مصدر التسجيل، وزر اختياري (مدير فقط) للاطلاع على
// سجل التعديلات المهمة (correction_log) الخاص بهذه النفقة تحديداً عند الحاجة.
function ExpenseDetailModal({ ctx, expense, onClose, onEdit }: any) {
  const tracking = ctx.trackingForExpense(expense.id);
  const [poOpen, setPoOpen] = useState(false);
  const [corrections, setCorrections] = useState<any[] | null>(null);
  const [loadingCorr, setLoadingCorr] = useState(false);
  const loadCorrections = async () => {
    setLoadingCorr(true);
    try { const all = await api('/api/correction-log'); setCorrections(all.filter((c: any) => c.entity_type === 'expense' && Number(c.entity_id) === expense.id)); }
    catch { setCorrections([]); } finally { setLoadingCorr(false); }
  };
  const pay = paymentStatusOf(expense); const doc = docStatusOf(expense, ctx);
  // الجزء ب (البند 1): نسبة استهلاك المادة الحاكمة (governingPct من lib/calc.ts، غير مُعدَّل) —
  // نفس نظام الألوان الموحَّد المطبَّق في لوحة القيادة (أخضر/أصفر/برتقالي/أحمر، ووميض عند التجاوز).
  const itemStats = ctx.statsByItem.get(Number(expense.item_id));
  const consPct = itemStats ? itemStats.governingPct : null;
  const consOverrun = consPct !== null && isConsumptionOverrun(consPct);
  const consColor = consPct !== null ? consumptionColor(consPct) : null;
  return <>
    <Modal wide title={`تفاصيل النفقة #${expense.id}`} onClose={onClose}>
      <div className="space-y-3">
        <div className="flex flex-wrap gap-2">
          <span className={`px-2 py-1 rounded-full text-[12px] font-bold ${pay.cls}`}>{pay.label}</span>
          <span className={`px-2 py-1 rounded-full text-[12px] font-bold ${doc.cls}`}>{doc.label}</span>
          <span className="px-2 py-1 rounded-full text-[12px] font-bold bg-sky-50 text-sky-700 dark:bg-sky-900/30 dark:text-sky-300">{sourceLabel(expense, ctx)}</span>
        </div>
        {itemStats && (
          <div className="bg-gray-50 dark:bg-white/5 rounded-xl p-3">
            <p className="text-[12px] font-bold text-gray-500 dark:text-gray-400 mb-1">نسبة استهلاك المادة (الملتزم ÷ الاعتماد الحاكم)</p>
            <div className="flex items-center gap-2">
              <div className="flex-1 h-2.5 bg-gray-200 dark:bg-[#1c2d4e] rounded-full overflow-hidden">
                <div className={`h-full rounded-full transition-all duration-300 ${consOverrun ? BUDGET_OVERRUN_BLINK_CLASS : ''}`} style={{ width: `${Math.min(100, Math.max(0, consPct || 0))}%`, background: consOverrun ? undefined : (consColor || undefined) }} />
              </div>
              <span className="text-[12.5px] font-black num shrink-0" style={{ color: consColor || undefined }}>{consPct}%</span>
            </div>
            {consOverrun && <p className="text-[12px] font-bold text-red-700 dark:text-red-400 mt-1.5 flex items-center gap-1"><AlertTriangle size={13} className="shrink-0" /> تجاوز الاعتماد الحاكم لهذه المادة — الاستهلاك يفوق 100%</p>}
          </div>
        )}
        <table className="w-full text-[13px]"><tbody>
          {[['رقم العملية', `#${expense.id}`], ['الباب', ctx.chName(expense.chapter_id)], ['المادة', ctx.itName(expense.item_id)],
            ['الموضوع', expense.subject], ['المورد/المستفيد', expense.beneficiary || '—'],
            ['تاريخ النفقة الفعلي', expense.expense_date], ['تاريخ ووقت الإدراج', fmtDateTime(expense.created_at)],
            ['رقم الفاتورة/المرجع', expense.document_ref || '—'], ['رقم حوالة الدفع', tracking?.payment_order_number || '— بانتظار الاستكمال —'],
            ['رقم صك الخزينة', tracking?.treasury_check_number || '—'],
            ['مبلغ النفقة', fmtDZD(expense.amount_centimes)], ['الملتزم به', fmtDZD(expense.committed_centimes)],
            ['المصفّى', fmtDZD(expense.liquidated_centimes)], ['المأمور بصرفه', fmtDZD(expense.mandated_centimes)], ['المدفوع فعلياً', fmtDZD(expense.paid_centimes)],
            ['المرحلة', STAGE_LABEL[expense.stage] || expense.stage], ['ملاحظات', expense.notes || '—'],
            ...(expense.status === 'cancelled' ? [['سبب الإلغاء', expense.cancel_reason || '—']] : [])]
            .map(([k, v]: any) => <tr key={k} className="border-b last:border-0 dark:border-[#24375c]"><td className="font-bold w-44 py-1.5 align-top">{k}</td><td className="py-1.5">{v}</td></tr>)}
        </tbody></table>
        <div className="flex flex-wrap gap-2 pt-2">
          {ctx.canWrite && expense.status === 'active' && <button className="btn-p text-[13px]" onClick={() => setPoOpen(true)}>{doc.label === 'وثائق مكتملة' ? 'تعديل رقم الحوالة' : 'إدخال رقم حوالة الدفع'}</button>}
          {ctx.canWrite && expense.status === 'active' && <button className="btn-s text-[13px]" onClick={onEdit}><Pencil size={14} className="inline" /> تعديل بيانات النفقة</button>}
          {ctx.isAdmin && <button className="btn-s text-[13px]" onClick={loadCorrections}><History size={14} className="inline" /> {loadingCorr ? 'جارٍ التحميل...' : 'سجل التعديلات المهمة'}</button>}
        </div>
        {corrections !== null && (
          <div className="bg-gray-50 dark:bg-white/5 rounded-xl p-3 text-[12px] space-y-2 max-h-56 overflow-y-auto">
            {corrections.length === 0 ? <p className="text-gray-400">لا توجد تعديلات مسجَّلة على هذه النفقة.</p> : corrections.map((c: any) => (
              <div key={c.id} className="border-b last:border-0 pb-2 dark:border-[#24375c]">
                <p className="font-bold">{c.action === 'zero' ? 'تصفير' : 'تعديل'} — {fmtDateTime(c.created_at)} — {c.user_email}</p>
                {c.reason && <p className="text-gray-600 dark:text-gray-300">السبب: {c.reason}</p>}
              </div>
            ))}
          </div>
        )}
      </div>
    </Modal>
    {poOpen && <PaymentOrderModal ctx={ctx} expense={expense} onClose={() => setPoOpen(false)} />}
  </>;
}

function ReasonModal({ title, onClose, onConfirm }: any) {
  const [reason, setReason] = useState(''); const [busy, setBusy] = useState(false); const [err, setErr] = useState('');
  return <Modal title={title} onClose={onClose}>
    <label className="lbl">السبب (إجباري ومحفوظ في سجل التدقيق)</label>
    <textarea className="inp" rows={3} value={reason} onChange={e => setReason(e.target.value)} placeholder="اكتب سبباً واضحاً..." />
    {err && <p className="text-red-600 text-sm font-bold mt-2">{err}</p>}
    <div className="flex gap-2 mt-4"><button className="btn-p flex-1" disabled={busy || !reason.trim()} onClick={async () => { setBusy(true); try { await onConfirm(reason.trim()); onClose(); } catch (e: any) { setErr(e.message); setBusy(false); } }}>{busy ? 'جارٍ التنفيذ...' : 'تأكيد'}</button><button className="btn-s" onClick={onClose}>رجوع</button></div>
  </Modal>;
}

// تصحيح جوهري للخلل الأصلي: كانت هذه القائمة المنسدلة (المستعملة في شاشة تسجيل النفقة والنفقة
// السريعة) تعرض دائماً "s.remaining" — وهو الرصيد المحسوب من الاعتماد الموازَناتي الخام للمادة
// (initial_credit_centimes + تحويلات − ملتزم) فقط، متجاهلاً تماماً طبقة التخصيص (fund_allocations).
// في هذا التطبيق، تُخصَّص اعتمادات النفقات عبر «تخصيص اعتمادات النفقات» دون إدخال initial_credit
// يدوياً لكل مادة — فتبقى هذه القيمة الخام صفراً دائماً حتى بعد تخصيص مبلغ حقيقي للمادة، فتظهر
// القائمة "متبقي 0.00 دج" رغم وجود اعتماد مخصص فعلي، وهو بالضبط الخلل المُبلَّغ عنه. التصحيح:
// استعمال "governingRemaining" (المرجع الحاكم الفعلي: المخصَّص إن وُجد تخصيص، وإلا الاعتماد
// الخام) كما تفعل تماماً شاشتا تسجيل النفقة وتحقق الخادم في itemFinancials — نفس المصدر الموحَّد
// دائماً، بلا أي قيمة افتراضية صفرية خاطئة عندما يوجد تخصيص مسجَّل فعلياً. مُفعَّل فقط عند
// useGoverningBalance=true (شاشتا تسجيل النفقة)، مع إبقاء السلوك الأصلي للتحويلات (التي تتحقق من
// الاعتماد الخام فعلياً وفق api/transfers.js) واختيار مادة التخصيص نفسها كما كانا تماماً.
function ItemSelect({ ctx, budgetType, value, onChange, label, useGoverningBalance }: any) {
  const chapters = ctx.chapters.filter((c: any) => c.budget_type === budgetType && c.is_active);
  return <div><label className="lbl">{label}</label><select className="inp" value={value || ''} onChange={e => onChange(Number(e.target.value))}>
    <option value="">— اختر مادة —</option>
    {chapters.map((c: any) => <optgroup key={c.id} label={`${ltrCode(c.code)} — ${c.title}`}>
      {ctx.items.filter((i: any) => i.chapter_id === c.id && i.is_active).map((i: any) => { const s = ctx.statsByItem.get(i.id); const bal = useGoverningBalance ? (s?.governingRemaining ?? 0) : (s?.remaining ?? 0); return <option key={i.id} value={i.id}>{ltrCode(i.code)} — {i.title} (متبقي {fmtDZD(bal)})</option>; })}
    </optgroup>)}
  </select></div>;
}

// الإطعام (المنشور 13/2026): نظام المؤسسة، الأعداد، المعاينة، ثم الإدراج الآلي في الإيرادات والنفقات
const AUTO_REF = 'AUTO-CATERING';
const REGIMES: Record<string, string> = { both: 'داخلي ونصف داخلي', half: 'نصف داخلي', boarding: 'داخلي', external: 'خارجي' };
const ZERO_COUNTS = { boarderGranted: 0, boarderPaying: 0, halfGranted: 0, halfPaying: 0 };

// المنحة (سنتيم): الممنوح يأخذها كاملة، وغير الممنوح تُنقص منها مساهمة عائلته
const DEFAULT_PUPIL_RATES = { grantBoarder: 3369600, grantHalf: 1324800, shareBoarder: 129600, shareHalf: 64800 };

function computePupilRevenue(c: any, x: any) {
  const grants = c.boarderGranted * x.grantBoarder + c.boarderPaying * (x.grantBoarder - x.shareBoarder) + c.halfGranted * x.grantHalf + c.halfPaying * (x.grantHalf - x.shareHalf);
  const families = c.boarderPaying * x.shareBoarder + c.halfPaying * x.shareHalf;
  return { state: 0, grants, families, total: grants + families };
}

function pupilData(saved?: any) {
  return { regime: saved?.regime || 'both', counts: { ...ZERO_COUNTS, ...saved?.counts }, rates: { ...DEFAULT_PUPIL_RATES, ...saved?.rates } };
}

const pupilsMissing = (d: any) => d.regime !== 'external' && !Object.values(effectiveCounts(d)).some((n: any) => n > 0);

function effectiveCounts(data: any) {
  const boarding = data.regime === 'both' || data.regime === 'boarding';
  const half = data.regime === 'both' || data.regime === 'half';
  return { boarderGranted: boarding ? data.counts.boarderGranted : 0, boarderPaying: boarding ? data.counts.boarderPaying : 0, halfGranted: half ? data.counts.halfGranted : 0, halfPaying: half ? data.counts.halfPaying : 0 };
}

async function cateringTargets(yearId: number) {
  const chapters: any[] = await localDb.listChapters(yearId) as any[];
  const items: any[] = await localDb.listItems(yearId) as any[];
  const pick = (type: string, chapter: number, index: number) => {
    const ch = chapters.find(x => x.budget_type === type && parseInt(x.code, 10) === chapter);
    return ch ? items.filter(i => i.chapter_id === ch.id).sort((a, b) => (a.sort_order ?? 0) - (b.sort_order ?? 0))[index] : undefined;
  };
  return { state: pick('revenue', 1, 0), grants: pick('revenue', 1, 1), families: pick('revenue', 7, 0), expense: pick('expense', 6, 0) };
}

async function applyCatering(yearId: number, data: any) {
  const r = computePupilRevenue(effectiveCounts(data), data.rates);
  const t = await cateringTargets(yearId);
  const missing = (r.state && !t.state) || (r.grants && !t.grants) || (r.families && !t.families) || (r.total && !t.expense);
  if (missing) throw new Error('إحدى مواد الإطعام غير موجودة (ب01 و ب07 في الإيرادات، ب06 في النفقات)');
  // إلغاء الإدراج الآلي السابق حتى لا يتضاعف المبلغ
  for (const row of await localDb.listRevenues(yearId) as any[]) {
    if (row.reference === AUTO_REF && row.status === 'active') await localDb.cancelRevenue(row.id, 'تحديث أعداد التلاميذ');
  }
  for (const row of await localDb.listAllocations(yearId) as any[]) {
    if (row.notes === AUTO_REF && row.status === 'active') await localDb.put(localDb.STORES.allocations, { ...row, status: 'cancelled' } as any);
  }
  for (const [item, amount] of [[t.state, r.state], [t.grants, r.grants], [t.families, r.families]] as any[]) {
    if (amount > 0) await localDb.addRevenue({ fiscal_year_id: yearId, chapter_id: item.chapter_id, item_id: item.id, operation_type: 'estimate', amount_centimes: amount, operation_date: todayStr(), reference: AUTO_REF, notes: 'إدراج آلي — الإطعام' });
  }
  if (r.total > 0) await localDb.addAllocation({ fiscal_year_id: yearId, chapter_id: t.expense.chapter_id, item_id: t.expense.id, amount_centimes: r.total, allocation_date: todayStr(), notes: AUTO_REF });
}

function distribution(ctx: any, revItems: any[]) {
  const s = computeDistributionSummary(revItems.map((i: any) => ctx.statsByItem.get(i.id)), ctx.expensePool, ctx.allocations);
  const sum = (rows: any[]) => rows.reduce((n: number, x: any) => n + Number(x.amount_centimes || 0), 0);
  const estimated = sum(ctx.revenues.filter((x: any) => x.status === 'active' && x.operation_type === 'estimate'));
  const catering = sum(ctx.allocations.filter((x: any) => x.status === 'active' && x.notes === AUTO_REF));
  const manual = Number(ctx.expensePool?.total_centimes || 0);
  const base = manual > 0 ? manual : estimated;
  const remaining = base - s.expenseDistributed;
  return { ...s, distributionBase: base, remainingToDistribute: remaining, isOverrun: remaining < 0,
    distributedPct: base > 0 ? Math.round((s.expenseDistributed / base) * 1000) / 10 : 0, estimated, catering };
}

function PupilFields({ data, onChange, disabled }: any) {
  const counts = effectiveCounts(data);
  const r = computePupilRevenue(counts, data.rates);
  const boarding = data.regime === 'both' || data.regime === 'boarding';
  const half = data.regime === 'both' || data.regime === 'half';
  const input = (group: string, name: string, label: string, scale = 1) => (
    <label className="block text-[13px] font-bold">{label}
      <input type="number" inputMode="numeric" min="0" disabled={disabled} placeholder="0" className="inp"
        value={data[group][name] ? data[group][name] / scale : ''}
        onChange={e => onChange({ ...data, [group]: { ...data[group], [name]: Math.max(0, Math.round((Number(e.target.value) || 0) * scale)) } })} />
    </label>
  );
  const line = (label: string, value: number) => <div className="flex justify-between gap-2"><span>{label}</span><span className="whitespace-nowrap">{fmtDZD(value)}</span></div>;
  return <div className="space-y-3">
    <label className="block text-[13px] font-bold">نظام المؤسسة
      <select className="inp" disabled={disabled} value={data.regime} onChange={e => onChange({ ...data, regime: e.target.value })}>
        {Object.entries(REGIMES).map(([k, v]) => <option key={k} value={k}>{v}</option>)}
      </select>
    </label>
    <div className="grid grid-cols-2 gap-2">
      {boarding && input('counts', 'boarderGranted', 'داخلي ممنوح')}
      {boarding && input('counts', 'boarderPaying', 'داخلي غير ممنوح')}
      {half && input('counts', 'halfGranted', 'نصف داخلي ممنوح')}
      {half && input('counts', 'halfPaying', 'نصف داخلي غير ممنوح')}
    </div>
    <details className="text-[13px]"><summary className="font-bold">المبلغ السنوي لكل تلميذ (دج)</summary>
      <div className="grid grid-cols-2 gap-2 mt-2">
        {input('rates', 'grantBoarder', 'المنحة: داخلي', 100)}
        {input('rates', 'grantHalf', 'المنحة: نصف داخلي', 100)}
        {input('rates', 'shareBoarder', 'مساهمة العائلة: داخلي', 100)}
        {input('rates', 'shareHalf', 'مساهمة العائلة: نصف داخلي', 100)}
      </div>
    </details>
    <div className="rounded-xl border-2 border-emerald-600 p-3 text-[13px] font-bold space-y-1">
      {line('الإيرادات ب01 م2: المنحة الوطنية', r.grants)}
      {line('الإيرادات ب07: العائلات', r.families)}
      {line('النفقات ب06: اعتماد الإطعام', r.total)}
    </div>
  </div>;
}

// لوحة القيادة: السنة المالية (قائمة منسدلة) ونظام المؤسسة (نافذة معطيات الإطعام)
function DashboardChips({ ctx, onYear, onNewYear, onEdit }: any) {
  const [menu, setMenu] = useState(false);
  const [info, setInfo] = useState(false);
  const [data, setData] = useState<any>(null);
  useEffect(() => {
    let alive = true;
    setData(null);
    localDb.getSetting<any>(`revenue_basis:${ctx.year.id}`).then(v => { if (alive) setData({ ...pupilData(v), saved: !!v }); }).catch(() => {});
    return () => { alive = false; };
  }, [ctx.year.id]);
  const counts = data ? effectiveCounts(data) : ZERO_COUNTS;
  const r = data ? computePupilRevenue(counts, data.rates) : null;
  const chip = 'h-11 rounded-xl border-2 border-[#0ea5e9] bg-[#eaf7ff] dark:bg-[#0c2338] text-[#0369a1] dark:text-[#7dd3fc] font-head font-extrabold text-[13px] px-3 flex items-center justify-center gap-1';
  const line = (label: string, value: any) => <div className="flex justify-between gap-2"><span>{label}</span><span className="whitespace-nowrap num">{value}</span></div>;
  return (
    <div className="no-print mb-3 grid grid-cols-2 gap-2">
      <div className="relative">
        <button type="button" className={`${chip} w-full`} aria-expanded={menu} onClick={() => setMenu(!menu)}>📅 السنة المالية {ctx.year.year} <ChevronDown size={15} /></button>
        {menu && <>
          <div className="fixed inset-0 z-30" onClick={() => setMenu(false)} />
          <div className="absolute right-0 left-0 top-12 z-40 rounded-xl border-2 border-[#0ea5e9] bg-white dark:bg-[#0f1e38] shadow-xl overflow-hidden font-bold text-[14px]">
            {ctx.state.years.map((y: any) => <button key={y.id} type="button" className="w-full h-11 px-3 flex justify-between items-center" onClick={() => { setMenu(false); onYear(y.id); }}><span>{y.year}</span>{y.id === ctx.year.id && <span>✓</span>}</button>)}
            {ctx.canWrite && <button type="button" className="w-full h-11 px-3 text-right border-t text-[#0369a1] dark:text-[#7dd3fc]" onClick={() => { setMenu(false); onNewYear(); }}>➕ سنة مالية جديدة</button>}
          </div>
        </>}
      </div>
      <button type="button" className={chip} onClick={() => setInfo(true)}>{data && pupilsMissing(data) ? '⚠️ أدخل تعداد التلاميذ' : `🏫 ${data ? REGIMES[data.regime] : 'نظام المؤسسة'}`}</button>
      {info && <Modal title="معطيات الإطعام" onClose={() => setInfo(false)}>
        <div className="space-y-2 text-[14px] font-bold">
          {line('السنة المالية', ctx.year.year)}
          {!data?.saved ? <p>لم تُحفظ أعداد التلاميذ بعد.</p> : <>
            {line('نظام المؤسسة', REGIMES[data.regime])}
            {line('داخلي ممنوح', counts.boarderGranted)}
            {line('داخلي غير ممنوح', counts.boarderPaying)}
            {line('نصف داخلي ممنوح', counts.halfGranted)}
            {line('نصف داخلي غير ممنوح', counts.halfPaying)}
            <div className="border-t pt-2 space-y-2">
              {line('المنحة الوطنية', fmtDZD(r!.grants))}
              {line('مساهمة العائلات', fmtDZD(r!.families))}
              {line('اعتماد الإطعام', fmtDZD(r!.total))}
            </div>
          </>}
          <button type="button" className="btn-p w-full" onClick={() => { setInfo(false); onEdit(); }}>تعديل الأعداد</button>
        </div>
      </Modal>}
    </div>
  );
}

function PupilRevenueCard({ ctx }: any) {
  const key = `revenue_basis:${ctx.year.id}`;
  const [open, setOpen] = useState(false);
  const [data, setData] = useState<any>(null);
  const [msg, setMsg] = useState('');
  const [busy, setBusy] = useState(false);
  useEffect(() => {
    let alive = true;
    localDb.getSetting<any>(key)
      .then(v => { if (alive) setData(pupilData(v)); })
      .catch(() => { if (alive) setMsg('تعذّر تحميل الأعداد'); });
    return () => { alive = false; };
  }, [key]);
  if (!data) return msg ? <div className="font-bold text-red-600">{msg}</div> : null;
  const total = computePupilRevenue(effectiveCounts(data), data.rates).total;
  const run = async (apply: boolean) => {
    setBusy(true); setMsg('');
    try {
      if (apply) {
        const t = await cateringTargets(ctx.year.id);
        const ids = [t.state?.id, t.grants?.id, t.families?.id];
        const manual = (await localDb.listRevenues(ctx.year.id) as any[]).some(x => x.status === 'active' && x.operation_type === 'estimate' && x.reference !== AUTO_REF && ids.includes(x.item_id));
        if (manual) setMsg('تنبيه: توجد تقديرات يدوية في مواد الإطعام، ألغها حتى لا يتضاعف المقدر.');
        await applyCatering(ctx.year.id, data);
      }
      await localDb.setSetting(key, data);
      setMsg(m => (m ? m + ' ' : '') + (apply ? 'تم اعتماد الحساب.' : 'تم الحفظ.'));
      if (apply) await ctx.refresh();
    } catch (e: any) { setMsg(e.message || 'تعذّر الحفظ'); }
    finally { setBusy(false); }
  };
  return (
    <div className={`no-print rounded-2xl border-2 border-[#0ea5e9] p-3 space-y-3 ${pupilsMissing(data) ? 'pupil-blink' : ''}`}>
      <style>{'@keyframes pupil-blink{50%{background:rgba(245,158,11,.35);border-color:#f59e0b}}.pupil-blink{animation:pupil-blink .8s ease-in-out 4}'}</style>
      <button type="button" onClick={() => setOpen(!open)} className="w-full flex flex-col items-center gap-1 font-head font-extrabold">
        <span>🍽️ تعداد التلاميذ والمنحة {open ? '▲' : '▼'}</span>
        {pupilsMissing(data) && <span className="text-[12px]">اضغط هنا لإدخال التعداد وحساب الإيرادات</span>}<span className="whitespace-nowrap">{fmtDZD(total)}</span>
      </button>
      {open && <>
        <PupilFields data={data} disabled={!ctx.canWrite} onChange={(v: any) => { setMsg(''); setData(v); }} />
        {ctx.canWrite && <div className="grid grid-cols-2 gap-2">
          <button type="button" className="btn-s" disabled={busy} onClick={() => run(false)}>حفظ الأعداد</button>
          <button type="button" className="btn-p" disabled={busy} onClick={() => run(true)}>اعتماد الحساب</button>
        </div>}
      </>}
      {msg && <div className="text-center font-bold text-[13px]">{msg}</div>}
    </div>
  );
}

const estimatedOf = (st: any) => (st.estimated > 0 ? st.estimated : st.finalCredit);

function Revenues({ ctx, openModalSignal }: any) {
  const [q, setQ] = useState(''); const [typeF, setTypeF] = useState(''); const [from, setFrom] = useState(''); const [to, setTo] = useState('');
  const [form, setForm] = useState<any>(null); const [cancelId, setCancelId] = useState<any>(null); const [err, setErr] = useState(''); const [busy, setBusy] = useState(false);
  const [unifyForm, setUnifyForm] = useState<any>(null); const [unifyErr, setUnifyErr] = useState(''); const [unifyBusy, setUnifyBusy] = useState(false);
  // المرحلة 2 — البند 2: نفس منطق إخفاء الملغاة الموجود فعلاً في النفقات (showCancelled افتراضياً
  // false)، يُطبَّق هنا بالضبط على سجل عمليات الإيرادات دون أي تغيير آخر.
  const [showCancelled, setShowCancelled] = useState(false);
  const unified = ctx.revenueDateUnification;
  // تفاصيل الأبواب والمواد (الاعتمادات المقدَّرة، المحصَّل، المتبقي) — الصفحة التفصيلية الكاملة
  // للإيرادات التي تُفتح من أيقونة «الإيرادات» في لوحة القيادة.
  const [chQ, setChQ] = useState('');
  const [showChTransfers, setShowChTransfers] = useState(false);
  const [openChChapters, setOpenChChapters] = useState<Record<number, boolean>>({});
  const revChapters = sortChaptersOfficialOrder(ctx.chapters.filter((c: any) => c.budget_type === 'revenue' && (!chQ || c.code.includes(chQ) || c.title.includes(chQ))));
  const hasRevChTransfers = ctx.items.some((i: any) => { const c = ctx.chapters.find((x: any) => x.id === i.chapter_id); if (c?.budget_type !== 'revenue') return false; const s = ctx.statsByItem.get(i.id); return s && (Number(s.transferIn) > 0 || Number(s.transferOut) > 0); });
  const list = ctx.revenues.filter((r: any) => {
    if (r.status === 'cancelled' && !showCancelled) return false;
    if (typeF && r.operation_type !== typeF) return false;
    if (from && r.operation_date < from) return false; if (to && r.operation_date > to) return false;
    if (q && !`${ctx.itName(r.item_id)} ${r.reference} ${r.notes} ${r.amount_centimes / 100}`.toLowerCase().includes(q.toLowerCase())) return false;
    return true;
  });
  const openNew = () => { setErr(''); setForm({ item_id: '', operation_type: 'collection', amount: '', operation_date: unified ? unified.unified_date : todayStr(), reference: '', notes: '', reason: '', overrideUnified: false }); };
  useEffect(() => {
    if (openModalSignal && ctx.canWrite) {
      setErr('');
      setForm({ item_id: '', operation_type: 'collection', amount: '', operation_date: unified ? unified.unified_date : todayStr(), reference: '', notes: '', reason: '', overrideUnified: false });
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [openModalSignal]);
  const openEdit = (r: any) => { setErr(''); setForm({ ...r, amount: formatAmountInput(fromCentimes(r.amount_centimes)), reason: '', overrideUnified: false }); };
  const dateLocked = !!unified && !form?.overrideUnified;
  const save = async () => {
    setBusy(true); setErr('');
    try {
      const amt = toCentimes(form.amount);
      if (!form.item_id || amt <= 0 || !form.operation_date) throw new Error('المادة والمبلغ الموجب والتاريخ إجبارية');
      const payload: any = { item_id: form.item_id, operation_type: form.operation_type, amount_centimes: amt, operation_date: form.operation_date, reference: form.reference, notes: form.notes, override_unified_date: form.overrideUnified };
      if (form.id) { if (!form.reason) throw new Error('سبب التعديل إجباري'); await api('/api/revenues', { method: 'PUT', body: JSON.stringify({ id: form.id, ...payload, reason: form.reason }) }); ctx.notify('تم تعديل العملية وتحديث الأرصدة'); }
      else { await api('/api/revenues', { method: 'POST', body: JSON.stringify({ ...payload, reason: form.reason }) }); ctx.notify('تم تسجيل عملية الإيراد'); }
      setForm(null); await ctx.refresh();
    } catch (e: any) { setErr(e.message); } finally { setBusy(false); }
  };
  const openUnify = () => { setUnifyErr(''); setUnifyForm({ unified_date: unified ? unified.unified_date : todayStr(), notes: unified?.notes || '', reason: '' }); };
  const saveUnify = async () => {
    setUnifyBusy(true); setUnifyErr('');
    try {
      const out = await api('/api/revenue-date-unification', { method: 'POST', body: JSON.stringify({ fiscal_year_id: ctx.year.id, unified_date: unifyForm.unified_date, notes: unifyForm.notes, apply_to_existing: true, reason: unifyForm.reason }) });
      ctx.notify(`تم ضبط التاريخ المحاسبي الموحّد وتطبيقه على ${out.applied_count ?? 0} عملية إيراد`); setUnifyForm(null); await ctx.refresh();
    } catch (e: any) { setUnifyErr(e.message); } finally { setUnifyBusy(false); }
  };
  return <div className="space-y-3">
    <PupilRevenueCard key={ctx.year.id} ctx={ctx} />
    <div className="card p-3 flex flex-wrap items-center gap-2 no-print">
      <div className="flex items-center gap-2">
        <CalendarRange size={18} className="text-green-700" />
        <div>
          <p className="text-[12px] text-gray-500 font-bold">التاريخ المحاسبي الموحّد لإيرادات {ctx.year.label}</p>
          <p className="font-head font-black num">{unified ? unified.unified_date : 'لم يُحدّد بعد — كل عملية بتاريخها الخاص'}</p>
        </div>
      </div>
      {ctx.canWrite && <button className="btn-s text-[13px]" onClick={openUnify}><Pencil size={13} className="inline" /> {unified ? 'تعديل التاريخ الموحّد' : 'تحديد تاريخ موحّد'}</button>}
      {unified && <span className="text-[12px] text-amber-700 bg-amber-50 border border-amber-200 rounded-lg px-2 py-1">كل عمليات الإيرادات تعتمد هذا التاريخ محاسبياً، مستقل عن تاريخ ووقت التسجيل الفعلي المحفوظ لكل عملية على حدة</span>}
    </div>

    {/* الصفحة التفصيلية للإيرادات: الاعتمادات المقدَّرة والمبالغ المحصَّلة والمتبقية، مع تفاصيل الأبواب والمواد */}
    <div className="card p-4 print-area print-chapters">
      <div className="flex flex-wrap gap-2 items-center mb-3 no-print">
        <h3 className="font-head font-extrabold ml-auto">تفاصيل الأبواب والمواد — الإيرادات — {ctx.year.label}</h3>
        <div className="flex items-center gap-1 border rounded-xl px-2"><Search size={16} className="text-gray-400" /><input className="py-2 outline-none" placeholder="بحث بالرقم أو الاسم" value={chQ} onChange={e => setChQ(e.target.value)} /></div>
        {hasRevChTransfers && (
          <button type="button" className="btn-s !py-1 !px-2 text-[12px]" onClick={() => setShowChTransfers(!showChTransfers)}>
            {showChTransfers ? <EyeOff size={12} className="inline" /> : <Eye size={12} className="inline" />} {showChTransfers ? 'إخفاء' : 'إظهار'} تحويل (+)/(-)
          </button>
        )}
        <button className="btn-s" onClick={() => window.dispatchEvent(new Event('app-print'))}><Printer size={16} className="inline" /> طباعة / PDF</button>
      </div>
      <div className="space-y-2">
        {revChapters.map((c: any) => {
          const its = sortItemsOfficialOrder(ctx.items.filter((i: any) => i.chapter_id === c.id && !localDb.isTextbookRevenueItem(i)), ctx.chapters);
          const s = sumStats(its.map((i: any) => ctx.statsByItem.get(i.id)));
          const estimated = its.reduce((t: number, x: any) => { const st = ctx.statsByItem.get(x.id); return t + (st ? estimatedOf(st) : 0); }, 0);
          const isOpen = !!openChChapters[c.id];
          return (
            <ChapterCard key={c.id} code={c.code} title={c.title} isRevenue isActive={c.is_active}
              credit={estimated} achieved={s.collected} achievedLabel="محصّل" remaining={estimated - s.collected}
              open={isOpen} onToggle={() => setOpenChChapters(p => ({ ...p, [c.id]: !p[c.id] }))}
              extraHeader={showChTransfers && (s.transferIn > 0 || s.transferOut > 0) ? <span className="text-[12px] font-bold hidden md:block"><span className="text-green-700">+{fromCentimes(s.transferIn)}</span> / <span className="text-red-600">-{fromCentimes(s.transferOut)}</span></span> : null}>
              {its.map((i: any) => { const st = ctx.statsByItem.get(i.id);
                return <ItemSubCard key={i.id} code={i.code} title={i.title} isRevenue credit={estimatedOf(st)} achieved={st.collected} achievedLabel="محصّل" remaining={st.remainingToCollect} />;
              })}
              {its.length === 0 && <p className="text-center text-gray-400 text-[12.5px] py-2 col-span-2">لا مواد في هذا الباب بعد.</p>}
            </ChapterCard>
          );
        })}
        {revChapters.length === 0 && <p className="text-center text-gray-400 py-3">لا أبواب إيرادات مطابقة.</p>}
      </div>
    </div>

    <div className="card p-3 flex flex-wrap gap-2 items-center no-print">
      <div className="flex items-center gap-1 border rounded-xl px-2"><Search size={16} className="text-gray-400" /><input className="py-2 outline-none" placeholder="بحث: مادة، مرجع، مبلغ..." value={q} onChange={e => setQ(e.target.value)} /></div>
      <select className="inp fw-auto" value={typeF} onChange={e => setTypeF(e.target.value)}><option value="">كل الأنواع</option><option value="estimate">تقديرات/اعتمادات</option><option value="collection">تحصيلات</option></select>
      <input className="inp fw-auto" type="date" value={from} onChange={e => setFrom(e.target.value)} /><input className="inp fw-auto" type="date" value={to} onChange={e => setTo(e.target.value)} />
      <label className="flex items-center gap-1.5 text-sm font-bold"><input type="checkbox" checked={showCancelled} onChange={e => setShowCancelled(e.target.checked)} /> إظهار الملغاة</label>
      {!showCancelled && <span className="text-sm text-gray-500">ملغاة مخفية: {ctx.revenues.filter((r: any) => r.status === 'cancelled').length}</span>}
      <span className="text-sm font-bold ml-auto">{list.filter((r: any) => r.status === 'active').length} عملية فعالة • تحصيلات {fmtDZD(list.filter((r: any) => r.status === 'active' && r.operation_type === 'collection').reduce((s: number, r: any) => s + Number(r.amount_centimes), 0))}</span>
      
    </div>
    {/* البند 6 (المرحلة 2): الجدول يبقى تماماً كما كان على الحاسوب (md فما فوق)؛ على الهاتف فقط
        (أقل من md) يتحوّل إلى بطاقات — العنوان (الباب/المادة) والمبلغ بارزان أعلى كل بطاقة، وبقية
        الحقول تحتهما، والإجراءات عبر نفس RowActionMenu. بيانات وصلاحيات مطابقة تماماً للجدول. */}
    <div className="card p-4 print-area print-ops overflow-x-auto hidden md:block print:block"><table className="w-full text-[13px]"><thead><tr><th>التاريخ المحاسبي<br /><span className="font-normal text-gray-500">الإدراج</span></th><th>الباب / المادة</th><th>النوع</th><th>المبلغ</th><th>المرجع</th><th>ملاحظات</th><th>سجّلها</th><th className="no-print">إجراءات</th></tr></thead><tbody>
      {list.map((r: any) => <tr key={r.id} className={r.status === 'cancelled' ? 'bg-red-50 opacity-70' : ''}>
        <td className="num">{r.operation_date}<br /><span className="text-gray-500 text-[12px]">{fmtDateTime(r.created_at)}</span></td><td className="font-bold">{ctx.chName(r.chapter_id)}<br /><span className="font-normal">{ctx.itName(r.item_id)}</span></td>
        <td>{r.operation_type === 'estimate' ? 'تقدير/اعتماد' : 'تحصيل'}{r.status === 'cancelled' ? <span className="text-red-600 font-bold"> • ملغاة</span> : ''}</td>
        <td className="num font-bold">{fmtDZD(r.amount_centimes)}</td><td>{r.reference || '—'}</td><td>{r.notes || '—'}{r.cancel_reason ? <span className="block text-red-600">سبب الإلغاء: {r.cancel_reason}</span> : null}</td><td className="text-[12px]">{r.created_by}</td>
        <td className="no-print">{ctx.canWrite && r.status === 'active' && <RowActionMenu ariaLabel="خيارات عملية الإيراد" items={[
          { key: 'edit', label: 'تعديل', icon: Pencil, onClick: () => openEdit(r) },
          { key: 'cancel', label: 'إلغاء العملية', icon: Ban, danger: true, onClick: () => setCancelId(r.id) },
        ]} />}</td></tr>)}
      {list.length === 0 && <tr><td colSpan={8} className="text-center text-gray-400 py-6">لا عمليات مطابقة. تأكد من إضافة مواد إيرادات في «الأبواب والمواد» أولاً.</td></tr>}
    </tbody></table></div>
    <div className="md:hidden space-y-2 print:hidden">
      {list.length === 0 ? (
        <div className="card p-6 text-center space-y-2">
          <p className="text-gray-400">لا توجد عمليات إيرادات بعد.</p>
          
        </div>
      ) : list.map((r: any) => (
        <div key={r.id} className={`card p-3 ${r.status === 'cancelled' ? 'bg-red-50 dark:bg-red-950/20 opacity-70' : ''}`}>
          <div className="flex items-start justify-between gap-2">
            <div className="min-w-0">
              <p className="font-bold text-[13.5px] truncate">{ctx.chName(r.chapter_id)}</p>
              <p className="text-[12.5px] text-gray-500 truncate">{ctx.itName(r.item_id)}</p>
            </div>
            <p className="font-head font-black text-lg num text-green-800 dark:text-green-400 shrink-0">{fmtDZD(r.amount_centimes)}</p>
          </div>
          <div className="flex flex-wrap items-center gap-1.5 mt-2 text-[12px]">
            <span className="px-1.5 py-0.5 rounded-full bg-sky-50 text-sky-700 dark:bg-sky-900/30 dark:text-sky-300 font-bold">{r.operation_type === 'estimate' ? 'تقدير/اعتماد' : 'تحصيل'}</span>
            {r.status === 'cancelled' && <span className="px-1.5 py-0.5 rounded-full bg-red-100 text-red-700 dark:bg-red-900/30 dark:text-red-300 font-bold">ملغاة</span>}
            <span className="num text-gray-500">{r.operation_date}</span>
          </div>
          {(r.reference || r.notes) && <p className="text-[12px] text-gray-500 mt-1">{r.reference ? `المرجع: ${r.reference}` : ''}{r.reference && r.notes ? ' • ' : ''}{r.notes || ''}</p>}
          {r.cancel_reason && <p className="text-[12px] text-red-600 mt-1">سبب الإلغاء: {r.cancel_reason}</p>}
          {ctx.canWrite && r.status === 'active' && <div className="flex justify-end mt-2"><RowActionMenu ariaLabel="خيارات عملية الإيراد" items={[
            { key: 'edit', label: 'تعديل', icon: Pencil, onClick: () => openEdit(r) },
            { key: 'cancel', label: 'إلغاء العملية', icon: Ban, danger: true, onClick: () => setCancelId(r.id) },
          ]} /></div>}
        </div>
      ))}
    </div>
    {form && <Modal title={form.id ? 'تعديل عملية إيراد' : 'تسجيل إيراد (تقدير أو تحصيل)'} onClose={() => setForm(null)}>
      <div className="space-y-3">
        <ItemSelect ctx={ctx} budgetType="revenue" label="المادة (إيرادات)" value={form.item_id} onChange={(v: number) => setForm({ ...form, item_id: v })} />
        <div><label className="lbl">نوع العملية</label><select className="inp" value={form.operation_type} onChange={e => setForm({ ...form, operation_type: e.target.value })}><option value="estimate">تقدير / اعتماد</option><option value="collection">تحصيل فعلي</option></select></div>
        <div className="grid grid-cols-2 gap-2">
          <div><label className="lbl">المبلغ (دج)</label><input className="inp num" inputMode="decimal" value={form.amount} onChange={e => handleAmountInputChange(e, v => setForm({ ...form, amount: v }))} placeholder="0.00" /></div>
          <div><label className="lbl">التاريخ المحاسبي{unified ? ' (موحّد)' : ' الفعلي'}</label><input className="inp" type="date" value={form.operation_date} disabled={dateLocked} onChange={e => setForm({ ...form, operation_date: e.target.value })} /></div>
        </div>
        {unified && <div className="bg-amber-50 border border-amber-200 rounded-xl p-2.5 text-[12.5px] space-y-1">
          <p>التاريخ المحاسبي موحّد لهذه السنة المالية: <b className="num">{unified.unified_date}</b>. لتغييره لكل العمليات معاً استعمل زر «تعديل التاريخ الموحّد» أعلاه.</p>
          {ctx.isAdmin && <label className="flex items-center gap-2 font-bold"><input type="checkbox" checked={!!form.overrideUnified} onChange={e => setForm({ ...form, overrideUnified: e.target.checked, operation_date: e.target.checked ? form.operation_date : unified.unified_date })} /> استثناء موثّق: تسجيل هذه العملية فقط بتاريخ مختلف (يسجّل في سجل الرقابة)</label>}
        </div>}
        <div className="grid grid-cols-2 gap-2">
          <div><label className="lbl">المرجع</label><input className="inp" value={form.reference} onChange={e => setForm({ ...form, reference: e.target.value })} /></div>
          <div><label className="lbl">ملاحظات</label><input className="inp" value={form.notes} onChange={e => setForm({ ...form, notes: e.target.value })} /></div>
        </div>
        {form.id && <div><label className="lbl">سبب التعديل *</label><input className="inp" value={form.reason} onChange={e => setForm({ ...form, reason: e.target.value })} /></div>}
        {!form.id && form.overrideUnified && <div><label className="lbl">سبب الاستثناء *</label><input className="inp" value={form.reason} onChange={e => setForm({ ...form, reason: e.target.value })} /></div>}
        {err && <p className="text-red-600 text-sm font-bold whitespace-pre-line">{err}</p>}
        <button className="btn-p w-full" disabled={busy || (form.overrideUnified && !form.reason)} onClick={save}>{busy ? 'جارٍ الحفظ...' : 'حفظ'}</button>
      </div></Modal>}
    {cancelId && <ReasonModal title="إلغاء عملية إيراد (تُحفظ في الأرشيف، دون حذف)" onClose={() => setCancelId(null)} onConfirm={async (reason: string) => { await api('/api/revenues', { method: 'PUT', body: JSON.stringify({ id: cancelId, action: 'cancel', reason }) }); ctx.notify('أُلغيت العملية وحُدّثت الأرصدة'); await ctx.refresh(); }} />}
    {unifyForm && <Modal title={unified ? 'تعديل التاريخ المحاسبي الموحّد للإيرادات' : 'تحديد تاريخ محاسبي موحّد للإيرادات'} onClose={() => setUnifyForm(null)}>
      <div className="space-y-3">
        <p className="text-[13px] text-gray-600">سيُطبّق هذا التاريخ تلقائياً على جميع عمليات الإيرادات الفعّالة لهذه السنة المالية ({ctx.revenues.filter((r: any) => r.status === 'active').length} عملية)، دون المساس بتاريخ ووقت تسجيل كل عملية.</p>
        <div><label className="lbl">التاريخ الموحّد *</label><input className="inp" type="date" value={unifyForm.unified_date} onChange={e => setUnifyForm({ ...unifyForm, unified_date: e.target.value })} /></div>
        <div><label className="lbl">ملاحظات</label><input className="inp" value={unifyForm.notes} onChange={e => setUnifyForm({ ...unifyForm, notes: e.target.value })} /></div>
        {unified && <div><label className="lbl">سبب التعديل *</label><input className="inp" value={unifyForm.reason} onChange={e => setUnifyForm({ ...unifyForm, reason: e.target.value })} /></div>}
        {unifyErr && <p className="text-red-600 text-sm font-bold">{unifyErr}</p>}
        <button className="btn-p w-full" disabled={unifyBusy || (!!unified && !unifyForm.reason)} onClick={saveUnify}>{unifyBusy ? 'جارٍ التطبيق...' : 'حفظ وتطبيق على الجميع'}</button>
      </div></Modal>}
  </div>;
}

// قائمة إجراءات موحَّدة لكل صف (زر مسنن واحد بدل أزرار أيقونات متعددة) — نفس الدوال والشروط
// الحالية بالضبط تُمرَّر كعناصر، فلا يتغيّر أي منطق أو صلاحية، فقط طريقة العرض. على الحاسوب تظهر
// قائمة صغيرة مُعلَّقة أسفل الزر (بإحداثيات fixed محسوبة من موضع الزر فعلياً، لا position:absolute،
// لتفادي اقتطاعها داخل حاوية الجدول ذات overflow-x-auto)، وعلى الهاتف تظهر كورقة سفلية بعرض كامل
// الشاشة. تُغلق بالضغط خارجها أو بزر Escape، عبر مستمعين على document يُزالان فور الإغلاق.
function RowActionMenu({ items, ariaLabel }: { items: { key: string; label: string; icon: any; onClick: () => void; danger?: boolean }[]; ariaLabel?: string }) {
  const [open, setOpen] = useState(false);
  const [pos, setPos] = useState<{ top: number; left: number } | null>(null);
  const btnRef = useRef<HTMLButtonElement>(null);
  const mobileRef = useRef<HTMLDivElement>(null);
  const desktopRef = useRef<HTMLDivElement>(null);
  const MENU_WIDTH = 190; // يطابق min-w-[190px] أدناه

  const openMenu = () => {
    const rect = btnRef.current?.getBoundingClientRect();
    if (rect) {
      // محاذاة الحافة اليمنى للقائمة مع الحافة اليمنى للزر (الوضع الطبيعي لواجهة من اليمين لليسار)،
      // مع تثبيت (clamp) الموضع الأفقي داخل حدود الشاشة دائماً — عمود «إجراءات» هو العمود الأخير في
      // الجدول، أي يظهر بصرياً أقصى يسار الشاشة في تخطيط RTL، فقد تكون الحافة اليسرى الحرة للزر
      // قريبة جداً من حافة الشاشة اليسرى؛ بدون هذا التثبيت كانت القائمة تمتد خارج حدود الشاشة
      // وتُقتطع جزئياً. 8px هامش أمان من كل جهة.
      const left = Math.max(8, Math.min(rect.right - MENU_WIDTH, window.innerWidth - MENU_WIDTH - 8));
      setPos({ top: rect.bottom + 6, left });
    }
    setOpen(true);
  };

  useEffect(() => {
    if (!open) return;
    const onDocClick = (e: MouseEvent) => {
      const target = e.target as Node;
      if (btnRef.current?.contains(target) || mobileRef.current?.contains(target) || desktopRef.current?.contains(target)) return;
      setOpen(false);
    };
    const onKey = (e: KeyboardEvent) => { if (e.key === 'Escape') setOpen(false); };
    document.addEventListener('mousedown', onDocClick, true);
    document.addEventListener('keydown', onKey, true);
    return () => {
      document.removeEventListener('mousedown', onDocClick, true);
      document.removeEventListener('keydown', onKey, true);
    };
  }, [open]);

  return (
    <>
      {/* البند 1: الأيقونة كانت بحجم 15px داخل زر .btn-s (ارتفاع فعلي نحو 31px بعد الحشو العمودي
          الافتراضي للفئة)، أصغر من الحد الأدنى المطلوب لحجم اللمس المريح (40px) ولوضوح الأيقونة
          على شاشة الهاتف — رُفع الحجم إلى 18px، وفُرض حد أدنى صريح 40×40px على الزر نفسه عبر
          min-w/min-h بصرف النظر عن حشو .btn-s، دون المساس بلونه (يرث لون نص .btn-s الحالي، وهو
          متباين بوضوح في كلا الوضعين: #0b1830 على خلفية فاتحة، و#e7edf9 على خلفية داكنة). */}
      <button ref={btnRef} type="button" className="btn-s !px-2 min-w-[40px] min-h-[40px] flex items-center justify-center" aria-label={ariaLabel || 'خيارات العملية'} aria-haspopup="true" aria-expanded={open} onClick={() => (open ? setOpen(false) : openMenu())}>
        <MoreVertical size={18} />
      </button>
      {open && (
        <>
          <div className="sm:hidden fixed inset-0 z-50 bg-black/40" onClick={() => setOpen(false)} />
          <div ref={mobileRef} className="sm:hidden fixed z-50 inset-x-0 bottom-0 card rounded-t-2xl rounded-b-none p-2 space-y-1 max-h-[70vh] overflow-y-auto">
            {items.map(it => (
              <button key={it.key} type="button" className={`w-full flex items-center gap-2 rounded-xl px-3 py-3 text-[14px] font-bold text-right hover:bg-gray-100 dark:hover:bg-white/10 ${it.danger ? 'text-red-600' : ''}`} onClick={() => { setOpen(false); it.onClick(); }}>
                <it.icon size={16} className="shrink-0" />{it.label}
              </button>
            ))}
          </div>
          <div ref={desktopRef} className="hidden sm:block fixed z-50 min-w-[190px] card p-1.5 space-y-0.5 shadow-lg" style={pos ? { top: pos.top, left: pos.left } : undefined}>
            {items.map(it => (
              <button key={it.key} type="button" className={`w-full flex items-center gap-2 rounded-lg px-3 py-2 text-[13px] font-bold text-right hover:bg-gray-100 dark:hover:bg-white/10 ${it.danger ? 'text-red-600' : ''}`} onClick={() => { setOpen(false); it.onClick(); }}>
                <it.icon size={15} className="shrink-0" />{it.label}
              </button>
            ))}
          </div>
        </>
      )}
    </>
  );
}

function Expenses({ ctx, openModalSignal }: any) {
  const [q, setQ] = useState(''); const [statusF, setStatusF] = useState(''); const [from, setFrom] = useState(''); const [to, setTo] = useState('');
  const [sourceF, setSourceF] = useState(''); const [payF, setPayF] = useState(''); const [docF, setDocF] = useState(''); const [itemF, setItemF] = useState(''); const [benF, setBenF] = useState('');
  const [showCancelled, setShowCancelled] = useState(false);
  const [form, setForm] = useState<any>(null); const [step, setStep] = useState(1); const [cancelId, setCancelId] = useState<any>(null); const [err, setErr] = useState(''); const [busy, setBusy] = useState(false);
  // «تصفير» نفقة خاطئة: يحدِّث نفس سجل النفقة إلى 0.00 دج على كل المبالغ، دون إنشاء عملية مالية
  // جديدة ودون أي أثر في سجل التحويلات — تتطلب سبباً موثّقاً وتأكيداً صريحاً.
  const [zeroExpenseId, setZeroExpenseId] = useState<any>(null);
  // تنبيه فوري (وميض شاشة كامل قصير + رسالة صريحة) عند محاولة تسجيل نفقة تتجاوز الرصيد المتاح —
  // رقابة بصرية إضافية فقط؛ منع الحفظ الفعلي يبقى محكوماً بنفس قواعد الخادم كما كانت تماماً.
  const [overdraftFlash, setOverdraftFlash] = useState<any>(null);
  // فتح تفاصيل العملية (مرجع موحَّد لكل النفقات أياً كان مصدر تسجيلها: إجراء نفقة أو نفقة سريعة).
  const [detailId, setDetailId] = useState<any>(null);
  // تفاصيل الأبواب والمواد (الاعتمادات المخصصة، الملتزم به، المدفوع، المتبقي) — الصفحة التفصيلية
  // الكاملة للنفقات التي تُفتح من أيقونة «النفقات» في لوحة القيادة.
  const [chQ, setChQ] = useState('');
  const [showChCommitted, setShowChCommitted] = useState(false);
  const [showChTransfers, setShowChTransfers] = useState(false);
  const [openChChapters, setOpenChChapters] = useState<Record<number, boolean>>({});
  const expChapters = sortChaptersOfficialOrder(ctx.chapters.filter((c: any) => c.budget_type === 'expense' && (!chQ || c.code.includes(chQ) || c.title.includes(chQ))));
  const hasExpChTransfers = ctx.items.some((i: any) => { const c = ctx.chapters.find((x: any) => x.id === i.chapter_id); if (c?.budget_type !== 'expense') return false; const s = ctx.statsByItem.get(i.id); return s && (Number(s.transferIn) > 0 || Number(s.transferOut) > 0); });
  const allExpenseItems = sortItemsOfficialOrder(ctx.items.filter((i: any) => ctx.chapters.find((c: any) => c.id === i.chapter_id)?.budget_type === 'expense'), ctx.chapters);
  const list = ctx.expenses.filter((e: any) => {
    if (e.status === 'cancelled' && !showCancelled && statusF !== 'cancelled') return false;
    if (statusF && e.status !== statusF) return false;
    if (from && e.expense_date < from) return false; if (to && e.expense_date > to) return false;
    if (itemF && Number(e.item_id) !== Number(itemF)) return false;
    if (benF && !(e.beneficiary || '').toLowerCase().includes(benF.toLowerCase())) return false;
    if (sourceF && (ctx.trackingForExpense(e.id)?.source || 'full') !== sourceF) return false;
    if (payF === 'paid_full' && !(Number(e.paid_centimes) >= Number(e.amount_centimes) && Number(e.amount_centimes) > 0)) return false;
    if (payF === 'not_full' && Number(e.paid_centimes) >= Number(e.amount_centimes) && Number(e.amount_centimes) > 0) return false;
    if (docF === 'complete' && !ctx.isDocComplete(e.id)) return false;
    if (docF === 'incomplete' && ctx.isDocComplete(e.id)) return false;
    const tr = ctx.trackingForExpense(e.id);
    if (q && !`${e.subject} ${e.beneficiary} ${e.document_ref} ${e.notes} ${tr?.payment_order_number || ''} ${tr?.treasury_check_number || ''} ${ctx.itName(e.item_id)} ${e.amount_centimes / 100}`.toLowerCase().includes(q.toLowerCase())) return false;
    return true;
  }).sort((a: any, b: any) => new Date(b.created_at).getTime() - new Date(a.created_at).getTime());
  const blank = () => ({ item_id: '', subject: '', beneficiary: '', amount: '', committed: '', liquidated: '0', mandated: '0', paid: '0', stage: 'commitment', document_ref: '', notes: '', expense_date: todayStr(), reason: '', overrideReason: '', payment_order_number: '', treasury_check_number: '', reminder_offset_days: 0 });
  const openNew = () => { setErr(''); setStep(1); setForm(blank()); };
  const [payItemId, setPayItemId] = useState<number | null>(null);
  const lastSignal = useRef(openModalSignal);
  useEffect(() => {
    if (openModalSignal !== lastSignal.current) {
      lastSignal.current = openModalSignal;
      if (ctx.canWrite) openNew();
    }
  }, [openModalSignal]);
  const openEdit = (e: any) => { setErr(''); setStep(1); setDetailId(null); setForm({ ...e, amount: formatAmountInput(fromCentimes(e.amount_centimes)), committed: formatAmountInput(fromCentimes(e.committed_centimes)), liquidated: formatAmountInput(fromCentimes(e.liquidated_centimes)), mandated: formatAmountInput(fromCentimes(e.mandated_centimes)), paid: formatAmountInput(fromCentimes(e.paid_centimes)), reason: '', overrideReason: '' }); };
  const validateLocal = () => {
    if (!form.item_id || !form.subject.trim() || !form.expense_date) return 'المادة وموضوع النفقة والتاريخ الفعلي إجبارية';
    const amt = toCentimes(form.amount);
    if (amt <= 0) return 'المبلغ يجب أن يكون موجباً';
    
    return '';
  };
  const save = async () => {
    setBusy(true); setErr('');
    try {
      const willOverride = !!form.overrideReason.trim();
      const payload: any = { item_id: form.item_id, subject: form.subject, beneficiary: form.beneficiary, amount_centimes: toCentimes(form.amount), committed_centimes: toCentimes(form.amount), liquidated_centimes: toCentimes(form.amount), mandated_centimes: toCentimes(form.amount), paid_centimes: toCentimes(form.amount), stage: 'payment', document_ref: form.document_ref, notes: form.notes, expense_date: form.expense_date, allow_overdraft: !!ctx.settings.allowOverdraft || willOverride, override_reason: form.overrideReason || undefined };
      if (form.id) { if (!form.reason) throw new Error('سبب التعديل إجباري'); await api('/api/expenses', { method: 'PUT', body: JSON.stringify({ id: form.id, ...payload, reason: form.reason }) }); ctx.notify('تم تعديل النفقة وإعادة حساب الأرصدة'); }
      else { await api('/api/expenses', { method: 'POST', body: JSON.stringify({ ...payload, source: 'full', payment_order_number: form.payment_order_number, treasury_check_number: form.treasury_check_number, reminder_offset_days: form.reminder_offset_days }) }); ctx.notify('تم تسجيل النفقة بعد التأكيد'); }
      setForm(null); await ctx.refresh();
    } catch (e: any) { setErr(e.message); setStep(1); } finally { setBusy(false); }
  };
  const item = form ? ctx.items.find((i: any) => i.id === Number(form.item_id)) : null;
  const itemStats = item ? ctx.statsByItem.get(item.id) : null;
  const newCommitted = form ? toCentimes(form.amount) : 0;
  const isOverdraft = itemStats ? newCommitted > itemStats.governingRemaining : false;
  const overdraftAmount = itemStats ? newCommitted - itemStats.governingRemaining : 0;
  const detailExpense = detailId ? ctx.expenses.find((e: any) => e.id === detailId) : null;
  // تنبيه احترازي غير حاجب للحفظ (الفقرة 10 من الأمر): تشابه المورد + المبلغ مع نفقة أخرى فعّالة
  // ضمن نفس السنة المالية (باستثناء السجل نفسه عند التعديل) — مجرد تنبيه، لا يمنع الحفظ أبداً.
  const formAmountC = form ? toCentimes(form.amount) : 0;
  const similarExpense = (form && form.beneficiary?.trim() && formAmountC > 0) ? ctx.expenses.find((e: any) => e.status === 'active' && e.id !== form.id
    && (e.beneficiary || '').trim().toLowerCase() === form.beneficiary.trim().toLowerCase()
    && Number(e.amount_centimes) === formAmountC) : null;
  return <div className="space-y-3">
    {/* الصفحة التفصيلية للنفقات: الاعتمادات المخصصة والمبالغ الملتزم بها والمدفوعة والأرصدة المتبقية، مع تفاصيل الأبواب والمواد */}
    <div className="card p-4 print-area print-chapters">
      <div className="flex flex-wrap gap-2 items-center mb-3 no-print">
        <h3 className="font-head font-extrabold ml-auto">تفاصيل الأبواب والمواد — النفقات — {ctx.year.label}</h3>
        <div className="flex items-center gap-1 border rounded-xl px-2"><Search size={16} className="text-gray-400" /><input className="py-2 outline-none" placeholder="بحث بالرقم أو الاسم" value={chQ} onChange={e => setChQ(e.target.value)} /></div>
        <button type="button" className="btn-s text-[12px]" onClick={() => setShowChCommitted(!showChCommitted)}>
          {showChCommitted ? <EyeOff size={13} className="inline" /> : <Eye size={13} className="inline" />} {showChCommitted ? 'إخفاء الملتزم به (تقديري)' : 'إظهار الملتزم به (تقديري)'}
        </button>
        {hasExpChTransfers && (
          <button type="button" className="btn-s !py-1 !px-2 text-[12px]" onClick={() => setShowChTransfers(!showChTransfers)}>
            {showChTransfers ? <EyeOff size={12} className="inline" /> : <Eye size={12} className="inline" />} {showChTransfers ? 'إخفاء' : 'إظهار'} تحويل (+)/(-)
          </button>
        )}
        <button className="btn-s" onClick={() => window.dispatchEvent(new Event('app-print'))}><Printer size={16} className="inline" /> طباعة / PDF</button>
      </div>
      {showChCommitted && <p className="text-[12px] text-amber-700 bg-amber-50 border border-amber-200 rounded-lg px-2.5 py-1.5 mb-2">قيمة الملتزم به تقديرية للاستئناس فقط؛ المرجع المعتمد دائماً هو المدفوع فعلياً.</p>}
      <div className="space-y-2">
        {expChapters.map((c: any) => {
          const its = sortItemsOfficialOrder(ctx.items.filter((i: any) => i.chapter_id === c.id), ctx.chapters);
          const s = sumStats(its.map((i: any) => ctx.statsByItem.get(i.id)));
          // تصحيح عرض: مواد النفقات تُحكَم بالتخصيص الفعلي (fund_allocations) إن وُجد، لا بالاعتماد
          // الخام finalCredit فقط — استعمال governingCredit/governingRemaining/governingPct/
          // governingConfirmedRemaining/governingConfirmedPct (المخصَّص إن وُجد تخصيص، وإلا الاعتماد
          // الخام كما كان تماماً لمادة بلا تخصيص) بدل finalCredit/remaining/confirmedRemaining/
          // consumptionPct/confirmedConsumptionPct.
          const remainingVal = showChCommitted ? s.governingRemaining : s.governingConfirmedRemaining;
          const pctVal = showChCommitted ? s.governingPct : s.governingConfirmedPct;
          const isOpen = !!openChChapters[c.id];
          return (
            <ChapterCard key={c.id} code={c.code} title={c.title} isRevenue={false} isActive={c.is_active}
              credit={s.governingCredit} achieved={showChCommitted ? s.committed : s.paid} achievedLabel={showChCommitted ? 'ملتزم (تقديري)' : 'مدفوع'} remaining={remainingVal} pct={pctVal}
              open={isOpen} onToggle={() => setOpenChChapters(p => ({ ...p, [c.id]: !p[c.id] }))}
              extraHeader={showChTransfers && (s.transferIn > 0 || s.transferOut > 0) ? <span className="text-[12px] font-bold hidden md:block"><span className="text-green-700">+{fromCentimes(s.transferIn)}</span> / <span className="text-red-600">-{fromCentimes(s.transferOut)}</span></span> : null}>
              {its.map((i: any) => { const st = ctx.statsByItem.get(i.id); const r = showChCommitted ? st.governingRemaining : st.governingConfirmedRemaining; const p = showChCommitted ? st.governingPct : st.governingConfirmedPct;
                return <ItemSubCard key={i.id} code={i.code} title={i.title} credit={st.governingCredit} achieved={showChCommitted ? st.committed : st.paid} achievedLabel={showChCommitted ? 'ملتزم' : 'مدفوع'} remaining={r} pct={p} actions={ctx.canWrite && i.is_active !== false && i.is_active !== 0 ? <>
                  <button type="button" onClick={() => ctx.goAllocate(i.id)} className="flex-1 h-10 flex items-center justify-center gap-1 rounded-xl border border-emerald-600 text-emerald-700 dark:text-emerald-300 font-bold text-[13px]">✏️ تخصيص</button>
                  <button type="button" onClick={() => setPayItemId(i.id)} className="flex-1 h-10 flex items-center justify-center gap-1 rounded-xl bg-emerald-600 text-white font-bold text-[13px]"><Plus size={15} /> صرف نفقة</button>
                </> : null} />;
              })}
              {its.length === 0 && <p className="text-center text-gray-400 text-[12.5px] py-2 col-span-2">لا مواد في هذا الباب بعد.</p>}
            </ChapterCard>
          );
        })}
        {expChapters.length === 0 && <p className="text-center text-gray-400 py-3">لا أبواب نفقات مطابقة.</p>}
      </div>
    </div>

    {/* السجل الرئيسي الموحَّد لكل النفقات (إجراء نفقة + نفقة سريعة معاً) — فلاتر شاملة دون ازدحام.
        شبكة عمود واحد على الهاتف (كل حقل بعرض كامل w-full min-w-0)، وعمودان فأكثر من sm فصاعداً —
        تصحيح لخلل كان يوسّع الصفحة بأكملها أفقياً على الهاتف، مصدره تحديداً قائمة «كل الأبواب
        والمواد» (عناصرها الطويلة فرضت على القائمة المنسدلة عرضاً ذاتياً أكبر من الشاشة، ولأن عناصر
        flex لا تنكمش دون عرضها الداخلي الطبيعي افتراضياً، امتدّ الصف—وبالتبعية الصفحة كاملة—خارج
        حدود الشاشة). min-w-0 هنا تحديداً هو ما يسمح لعنصر الشبكة بالانكماش عن عرضه الداخلي الطبيعي. */}
    <div className="card p-3 space-y-2 no-print">
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2 items-center">
        <div className="flex items-center gap-1 border rounded-xl px-2 w-full min-w-0 max-w-full"><Search size={16} className="text-gray-400 shrink-0" /><input className="py-2 outline-none w-full min-w-0" placeholder="بحث: موضوع، مرجع، رقم حوالة..." value={q} onChange={e => setQ(e.target.value)} /></div>
        <input className="inp w-full min-w-0 max-w-full" placeholder="تصفية بالمورد" value={benF} onChange={e => setBenF(e.target.value)} />
        <select className="inp w-full min-w-0 max-w-full truncate" value={itemF} onChange={e => setItemF(e.target.value)}>
          <option value="">كل الأبواب والمواد</option>
          {expChapters.map((c: any) => <optgroup key={c.id} label={`${ltrCode(c.code)} — ${c.title}`}>
            {allExpenseItems.filter((i: any) => i.chapter_id === c.id).map((i: any) => <option key={i.id} value={i.id}>{ltrCode(i.code)} — {i.title}</option>)}
          </optgroup>)}
        </select>
        <div className="grid grid-cols-2 gap-2 min-w-0"><input className="inp w-full min-w-0 max-w-full" type="date" value={from} onChange={e => setFrom(e.target.value)} /><input className="inp w-full min-w-0 max-w-full" type="date" value={to} onChange={e => setTo(e.target.value)} /></div>
        
      </div>
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2 items-center">
        <select className="inp w-full min-w-0 max-w-full truncate" value={statusF} onChange={e => setStatusF(e.target.value)}><option value="">كل حالات النفقة</option><option value="active">فعالة</option><option value="cancelled">ملغاة</option></select>
        <select className="inp w-full min-w-0 max-w-full truncate" value={sourceF} onChange={e => setSourceF(e.target.value)}><option value="">كل مصادر التسجيل</option><option value="full">إجراء نفقة</option><option value="quick">نفقة سريعة</option></select>
        <select className="inp w-full min-w-0 max-w-full truncate" value={payF} onChange={e => setPayF(e.target.value)}><option value="">كل حالات الدفع</option><option value="paid_full">مدفوعة بالكامل</option><option value="not_full">غير مدفوعة بالكامل</option></select>
        <select className="inp w-full min-w-0 max-w-full truncate" value={docF} onChange={e => setDocF(e.target.value)}><option value="">كل حالات استكمال الوثائق</option><option value="incomplete">حوالات غير مستكملة فقط</option><option value="complete">وثائق مكتملة فقط</option></select>
      </div>
      <div className="flex items-center gap-2 flex-wrap">
        <label className="flex items-center gap-1.5 text-sm font-bold"><input type="checkbox" checked={showCancelled} onChange={e => setShowCancelled(e.target.checked)} /> إظهار الملغاة</label>
        {!showCancelled && <span className="text-sm text-gray-500">ملغاة مخفية: {ctx.expenses.filter((e: any) => e.status === 'cancelled').length}</span>}
      </div>
      <span className="block text-sm font-bold">مدفوع (معروض): {fmtDZD(list.filter((e: any) => e.status === 'active').reduce((s: number, e: any) => s + Number(e.paid_centimes), 0))}</span>
    </div>
    {/* البند 1 (الجزء أ): الجدول يبقى تماماً كما كان على الحاسوب (md فما فوق)؛ على الهاتف فقط
        (أقل من md) يتحوّل إلى بطاقات — الموضوع والمبلغ بارزان أعلى كل بطاقة، وبقية الحقول تحتهما،
        والإجراءات عبر نفس RowActionMenu ونفس الشروط والدوال الحالية حرفياً. */}
    <div className="card p-4 print-area print-ops overflow-x-auto hidden md:block print:block"><table className="w-full text-[12.5px]"><thead><tr>
      <th>التاريخ</th><th>رقم<br />العملية</th><th>المورد</th><th>الباب / المادة</th><th>المبلغ</th><th>المصدر</th><th>حالة الدفع</th><th>الوثائق</th><th className="no-print">إجراءات</th>
    </tr></thead><tbody>
      {list.map((e: any) => { const pay = paymentStatusOf(e); const doc = docStatusOf(e, ctx); return (
      <tr key={e.id} className={e.status === 'cancelled' ? 'opacity-60' : ''}>
        <td className="num">{e.expense_date}</td>
        <td className="num text-gray-500">#{e.id}</td>
        <td className="font-bold">{e.subject}<br /><span className="font-normal text-gray-600">{e.beneficiary || '—'}</span></td>
        <td>{ctx.itName(e.item_id)}</td>
        <td className="num font-bold">{fmtDZD(e.amount_centimes)}</td>
        <td><span className="px-1.5 py-0.5 rounded-full text-[12px] font-bold bg-sky-50 text-sky-700 dark:bg-sky-900/30 dark:text-sky-300">{sourceLabel(e, ctx)}</span></td>
        <td><span className={`px-1.5 py-0.5 rounded-full text-[12px] font-bold ${pay.cls}`}>{pay.label}</span></td>
        <td><span className={`px-1.5 py-0.5 rounded-full text-[12px] font-bold ${doc.cls}`}>{doc.label}</span></td>
        <td className="no-print">{(() => {
          // نفس الشروط والدوال الحالية بالضبط، فقط مُجمَّعة في قائمة واحدة بدل أزرار أيقونات منفصلة:
          // «عرض التفاصيل» متاحة دائماً للجميع؛ البقية تظهر فقط لمن يملك صلاحية الكتابة على نفقة
          // فعّالة (نفس شرط ctx.canWrite && e.status === 'active' الأصلي)، و«تصفير المبلغ» إضافياً
          // فقط إذا كان المبلغ أكبر من صفر (نفس الشرط الأصلي).
          const actionItems: any[] = [{ key: 'view', label: 'عرض التفاصيل', icon: Eye, onClick: () => setDetailId(e.id) }];
          if (ctx.canWrite && e.status === 'active') {
            actionItems.push({ key: 'edit', label: 'تعديل', icon: Pencil, onClick: () => openEdit(e) });
            if (Number(e.amount_centimes) > 0) actionItems.push({ key: 'zero', label: 'تصفير المبلغ', icon: RotateCcw, onClick: () => setZeroExpenseId(e.id) });
            actionItems.push({ key: 'cancel', label: 'إلغاء النفقة', icon: Ban, danger: true, onClick: () => setCancelId(e.id) });
          }
          return <RowActionMenu items={actionItems} />;
        })()}</td>
      </tr>); })}
      {list.length === 0 && <tr><td colSpan={9} className="text-center text-gray-400 py-6">لا نفقات مطابقة.</td></tr>}
    </tbody></table></div>
    <div className="md:hidden space-y-2 print:hidden">
      {list.length === 0 ? (
        <div className="card p-6 text-center space-y-2">
          <p className="text-gray-400">لا توجد نفقات بعد.</p>
          
        </div>
      ) : list.map((e: any) => {
        const pay = paymentStatusOf(e); const doc = docStatusOf(e, ctx);
        const actionItems: any[] = [{ key: 'view', label: 'عرض التفاصيل', icon: Eye, onClick: () => setDetailId(e.id) }];
        if (ctx.canWrite && e.status === 'active') {
          actionItems.push({ key: 'edit', label: 'تعديل', icon: Pencil, onClick: () => openEdit(e) });
          if (Number(e.amount_centimes) > 0) actionItems.push({ key: 'zero', label: 'تصفير المبلغ', icon: RotateCcw, onClick: () => setZeroExpenseId(e.id) });
          actionItems.push({ key: 'cancel', label: 'إلغاء النفقة', icon: Ban, danger: true, onClick: () => setCancelId(e.id) });
        }
        return (
          <div key={e.id} className={`card p-3 ${e.status === 'cancelled' ? 'opacity-60' : ''}`}>
            <div className="flex items-start justify-between gap-2">
              <div className="min-w-0">
                <p className="font-bold text-[13.5px] truncate">{e.subject}</p>
                <p className="text-[12.5px] text-gray-500 truncate">{e.beneficiary || '—'} • {ctx.itName(e.item_id)}</p>
              </div>
              <p className="font-head font-black text-lg num text-[#0f2a5c] dark:text-[#7dd3fc] shrink-0">{fmtDZD(e.amount_centimes)}</p>
            </div>
            <div className="flex flex-wrap items-center gap-1.5 mt-2 text-[12px]">
              <span className="px-1.5 py-0.5 rounded-full bg-sky-50 text-sky-700 dark:bg-sky-900/30 dark:text-sky-300 font-bold">{sourceLabel(e, ctx)}</span>
              <span className={`px-1.5 py-0.5 rounded-full font-bold ${pay.cls}`}>{pay.label}</span>
              <span className={`px-1.5 py-0.5 rounded-full font-bold ${doc.cls}`}>{doc.label}</span>
              <span className="num text-gray-500">{e.expense_date}</span>
              {e.status === 'cancelled' && <span className="px-1.5 py-0.5 rounded-full bg-red-100 text-red-700 dark:bg-red-900/30 dark:text-red-300 font-bold">ملغاة</span>}
            </div>
            <div className="flex justify-end mt-2"><RowActionMenu ariaLabel="خيارات النفقة" items={actionItems} /></div>
          </div>
        );
      })}
    </div>

    {payItemId && <QuickExpenseModal ctx={ctx} lockedItemId={payItemId} onClose={() => setPayItemId(null)} />}
    {form && <Modal wide title={form.id ? 'تعديل النفقة' : step === 1 ? 'تسجيل نفقة — إدخال البيانات' : 'مراجعة النفقة قبل التسجيل'} onClose={() => setForm(null)}>
      {step === 1 ? <div className="space-y-3">
        <ItemSelect ctx={ctx} budgetType="expense" label="المادة (نفقات)" value={form.item_id} onChange={(v: number) => setForm({ ...form, item_id: v })} useGoverningBalance />
        {itemStats && <div className="bg-green-50 border border-green-200 rounded-xl p-3 text-[13px] space-y-1">
          <div className="flex items-center gap-2 flex-wrap">
            <span className={`px-2 py-0.5 rounded-full text-[12px] font-bold ${STATUS_COLOR[itemStats.status]}`}>{STATUS_LABEL[itemStats.status]}</span>
            {itemStats.hasAllocation && <span className="text-[12px] text-purple-700 font-bold">(محكومة بالتخصيص المالي لا بالاعتماد الخام فقط)</span>}
          </div>
          <div>الاعتماد النهائي: <b className="num">{fmtDZD(itemStats.finalCredit)}</b>{itemStats.hasAllocation && <> • المبلغ المخصص (التوزيع): <b className="num text-purple-800">{fmtDZD(itemStats.allocated)}</b></>}</div>
          <div>مجموع الالتزامات السابقة (الملتزم به): <b className="num">{fmtDZD(itemStats.committed)}</b></div>
          <div>مجموع المدفوعات السابقة فعلياً: <b className="num text-green-800">{fmtDZD(itemStats.paid)}</b>{itemStats.unpaidCommitted > 0 && <> • الرصيد غير المدفوع من الالتزامات السابقة: <b className="num text-amber-700">{fmtDZD(itemStats.unpaidCommitted)}</b></>}</div>
          <div><b className={itemStats.governingRemaining < 0 ? 'text-red-600' : ''}>الرصيد المتاح للالتزام قبل هذه النفقة{form.id ? ' (قابل للتعديل)' : ''}: <span className="num">{fmtDZD(itemStats.governingRemaining)}</span></b></div>
        </div>}
        <div className="grid sm:grid-cols-2 gap-2">
          <div><label className="lbl">موضوع النفقة *</label><input className="inp" value={form.subject} onChange={e => setForm({ ...form, subject: e.target.value })} /></div>
          <div><label className="lbl">المورد / المستفيد</label><input className="inp" value={form.beneficiary} onChange={e => setForm({ ...form, beneficiary: e.target.value })} /></div>
          <div><label className="lbl">التاريخ الفعلي للنفقة * (يمكن أن يكون سابقاً)</label><input className="inp" type="date" value={form.expense_date} onChange={e => setForm({ ...form, expense_date: e.target.value })} /><p className="text-[12px] text-gray-500 mt-1">تاريخ ووقت الإدراج سيُحفظ تلقائياً ومستقلاً عند التأكيد{form.id ? ` — أُدرجت أصلاً: ${fmtDateTime(form.created_at)}` : ''}.</p></div>
          <div><label className="lbl">رقم الفاتورة / المرجع</label><input className="inp" value={form.document_ref} onChange={e => setForm({ ...form, document_ref: e.target.value })} /></div>
        </div>
        <div className="grid grid-cols-2 sm:grid-cols-3 gap-2">
          <div><label className="lbl">مبلغ النفقة (دج) *</label><input className="inp num" inputMode="decimal" value={form.amount} onChange={e => handleAmountInputChange(e, v => setForm({ ...form, amount: v }))} /></div>
        </div>
        {similarExpense && <p className="text-[12px] bg-amber-50 border border-amber-200 text-amber-800 rounded-lg px-2.5 py-1.5 flex items-center gap-1"><ShieldAlert size={14} className="shrink-0" /> تنبيه: توجد نفقة أخرى بنفس المورد والمبلغ (#{similarExpense.id} بتاريخ {similarExpense.expense_date}) — تحقق من عدم التكرار قبل المتابعة. لا يمنع هذا التنبيه الحفظ.</p>}
        {!form.id && <div className="bg-sky-50 dark:bg-[#0c2338] border border-sky-200 dark:border-sky-900 rounded-xl p-3 space-y-2">
          <p className="text-[12.5px] font-bold text-sky-800 dark:text-sky-300">وثائق الدفع (اختيارية الآن — تُستكمل لاحقاً من تفاصيل العملية عند الحاجة)</p>
          <div className="grid grid-cols-2 gap-2">
            <div><label className="lbl">رقم حوالة الدفع</label><input className="inp" value={form.payment_order_number} onChange={e => setForm({ ...form, payment_order_number: e.target.value })} placeholder="إن توفر الآن" /></div>
            <div><label className="lbl">رقم صك الخزينة</label><input className="inp" value={form.treasury_check_number} onChange={e => setForm({ ...form, treasury_check_number: e.target.value })} /></div>
          </div>
          {!form.payment_order_number.trim() && <>
            <label className="lbl">تذكير باستكمال رقم الحوالة</label>
            <select className="inp" value={form.reminder_offset_days} onChange={e => { const v = Number(e.target.value); setForm({ ...form, reminder_offset_days: v }); if (typeof Notification !== 'undefined' && Notification.permission === 'default') Notification.requestPermission().catch(() => {}); }}>
              <option value={0}>فوراً بعد التسجيل</option><option value={1}>بعد يوم واحد</option><option value={2}>بعد يومين</option><option value={3}>بعد ثلاثة أيام</option>
            </select>
            <p className="text-[12px] text-gray-500">تنبيه داخل التطبيق عند فتحه دائماً مضمون؛ إشعار النظام يعمل فقط إذا مُنح إذن الإشعارات والتطبيق مفتوح أو قريب من الخلفية — لا ضمان لوصوله بعد إغلاق التطبيق كلياً.</p>
          </>}
        </div>}
        <div><label className="lbl">ملاحظات</label><input className="inp" value={form.notes} onChange={e => setForm({ ...form, notes: e.target.value })} /></div>
        {form.id && <div><label className="lbl">سبب التعديل *</label><input className="inp" value={form.reason} onChange={e => setForm({ ...form, reason: e.target.value })} placeholder="سيُحفظ مع القيم السابقة والجديدة في سجل التدقيق" /></div>}
        {err && <p className="text-red-600 text-sm font-bold flex gap-1"><AlertTriangle size={16} />{err}</p>}
        <div className="flex gap-2"><button className="btn-p flex-1" onClick={() => { const v = validateLocal(); if (v) { setErr(v); return; } setErr(''); setStep(2); if (isOverdraft) setOverdraftFlash({ itemLabel: item ? `${item.code} — ${item.title}` : '', overdraftAmount }); }}>{form.id ? 'مراجعة التعديل' : 'مراجعة قبل التسجيل ←'}</button><button className="btn-s" onClick={() => setForm(null)}>إلغاء</button></div>
      </div> : <div>
        <div className="bg-amber-50 border border-amber-200 rounded-xl p-3 text-sm mb-3">لم تُسجَّل النفقة بعد. تحقق من كل الحقول. لن يتم أي حفظ إلا بعد الضغط على «تأكيد التسجيل».</div>
        <table className="w-full text-sm"><tbody>
          {[['الباب', item ? ctx.chName(item.chapter_id) : '—'], ['المادة', item ? `${ltrCode(item.code)} — ${item.title}` : '—'], ['الموضوع', form.subject], ['المورد/المستفيد', form.beneficiary || '—'], ['التاريخ الفعلي للنفقة', form.expense_date], ['تاريخ/وقت الإدراج', form.id ? fmtDateTime(form.created_at) + ' (الأصلي، لن يتغير)' : 'الآن عند التأكيد (تلقائي)'], ['مبلغ النفقة', fmtDZD(toCentimes(form.amount))], ['مرجع الفاتورة', form.document_ref || '—'], ['ملاحظات', form.notes || '—'], ...(form.id ? [['سبب التعديل', form.reason || '⚠ ناقص']] : [])].map(([k, v]: any) => <tr key={k}><td className="font-bold w-44">{k}</td><td>{v}</td></tr>)}
        </tbody></table>
        {itemStats && <div className="mt-3">
          <p className="text-[13px]">أثرها: الرصيد المتبقي للمادة سيصبح <b className={`num ${itemStats.governingRemaining - newCommitted < 0 ? 'text-red-600' : ''}`}>{fmtDZD(itemStats.governingRemaining - newCommitted)}</b></p>
          {isOverdraft && <div className="bg-red-50 border-2 border-red-300 rounded-xl p-3 mt-2 text-[13px] space-y-1">
            <p className="font-bold text-red-700 flex items-center gap-1"><ShieldAlert size={16} /> تنبيه: تجاوز في الاعتماد — لا يسمح بالتسجيل العادي</p>
            <p>• {itemStats.hasAllocation ? 'المبلغ المخصص (التوزيع)' : 'الاعتماد الأصلي/النهائي'}: <b className="num">{fmtDZD(itemStats.governingCredit)}</b></p>
            <p>• مجموع النفقات السابقة: <b className="num">{fmtDZD(itemStats.committed)}</b></p>
            <p>• الرصيد المتبقي قبل هذه النفقة: <b className="num">{fmtDZD(itemStats.governingRemaining)}</b></p>
            <p>• مبلغ النفقة الجديدة (الملتزم به): <b className="num">{fmtDZD(newCommitted)}</b></p>
            <p>• قيمة التجاوز: <b className="num text-red-700">{fmtDZD(overdraftAmount)}</b></p>
            {!ctx.isAdmin ? <p className="font-bold text-red-700 mt-2">معالجة التجاوز تتطلب صلاحية مدير — لا يمكنك المتابعة.</p> : <>
              <label className="lbl mt-2">مبرر التجاوز * (يُسجّل في سجل الرقابة)</label>
              <textarea className="inp" rows={2} value={form.overrideReason} onChange={e => setForm({ ...form, overrideReason: e.target.value })} placeholder="اكتب مبرراً صريحاً للسماح بهذا التجاوز..." />
            </>}
          </div>}
        </div>}
        {err && <p className="text-red-600 text-sm font-bold mt-2 whitespace-pre-line">{err}</p>}
        <div className="flex gap-2 mt-4"><button className="btn-s flex-1" onClick={() => setStep(1)}>← تعديل</button><button className="btn-p flex-1" disabled={busy || (isOverdraft && (!ctx.isAdmin || !form.overrideReason.trim()))} onClick={save}>{busy ? 'جارٍ التسجيل...' : form.id ? 'تأكيد التعديل' : 'تأكيد التسجيل'}</button></div>
      </div>}
    </Modal>}
    {detailExpense && <ExpenseDetailModal ctx={ctx} expense={detailExpense} onClose={() => setDetailId(null)} onEdit={() => openEdit(detailExpense)} />}
    {cancelId && <ReasonModal title="إلغاء النفقة (أرشفة + أثر مالي عكسي، دون حذف نهائي)" onClose={() => setCancelId(null)} onConfirm={async (reason: string) => { await api('/api/expenses', { method: 'PUT', body: JSON.stringify({ id: cancelId, action: 'cancel', reason }) }); ctx.notify('أُلغيت النفقة وحُدّثت الأرصدة'); await ctx.refresh(); }} />}
    {zeroExpenseId && <ReasonModal title="تصفير النفقة إلى 0.00 دج على كل المبالغ (تحديث نفس السجل، دون عملية مالية جديدة ودون أثر في سجل التحويلات)" onClose={() => setZeroExpenseId(null)} onConfirm={async (reason: string) => { await api('/api/expenses', { method: 'PUT', body: JSON.stringify({ id: zeroExpenseId, action: 'zero', reason }) }); ctx.notify('تم تصفير النفقة إلى 0.00 دج وإعادة احتساب الأرصدة'); await ctx.refresh(); }} />}
    <OverdraftFlashOverlay flash={overdraftFlash} onClose={() => setOverdraftFlash(null)} />
  </div>;
}

// «نفقة سريعة»: نافذة تسجيل مختصرة تُفتح من لوحة القيادة أو من الشريط العلوي مباشرة دون الدخول
// إلى واجهة النفقات الكاملة — لكنها تستعمل نفس نقطة النهاية (/api/expenses) ونفس قواعد التحقق
// وحساب الرصيد (itemStats.governingRemaining) وآلية تجاوز الاعتماد المعتمدة هناك تماماً، دون أي
// نظام تسجيل أو تحقق منفصل. تُحدَّث كل الأرصدة والمؤشرات فوراً عبر ctx.refresh() بعد الحفظ.
function QuickExpenseModal({ ctx, onClose, lockedItemId }: any) {
  const [form, setForm] = useState<any>({ item_id: lockedItemId || '', amount: '', expense_date: todayStr(), subject: '', beneficiary: '', document_ref: '', payment_order_number: '', treasury_check_number: '', reminder_offset_days: 0, overrideReason: '' });
  const [err, setErr] = useState(''); const [busy, setBusy] = useState(false);
  const [overdraftFlash, setOverdraftFlash] = useState<any>(null);
  const item = form.item_id ? ctx.items.find((i: any) => i.id === Number(form.item_id)) : null;
  const itemStats = item ? ctx.statsByItem.get(item.id) : null;
  const amountC = toCentimes(form.amount);
  const isOverdraft = itemStats ? amountC > itemStats.governingRemaining : false;
  const overdraftAmount = itemStats ? amountC - itemStats.governingRemaining : 0;
  // تنبيه احترازي غير حاجب للحفظ (الفقرة 10 من الأمر): تشابه المورد + المبلغ (ورقم الفاتورة إن
  // أُدخل) مع نفقة أخرى فعّالة ضمن نفس السنة المالية — مجرد تنبيه، لا يمنع الحفظ.
  const similarExpense = (form.beneficiary.trim() && amountC > 0) ? ctx.expenses.find((e: any) => e.status === 'active'
    && (e.beneficiary || '').trim().toLowerCase() === form.beneficiary.trim().toLowerCase()
    && Number(e.amount_centimes) === amountC) : null;
  const save = async () => {
    setErr('');
    if (!form.item_id || !form.expense_date) { setErr('باب ومادة النفقة والتاريخ حقول إجبارية'); return; }
    if (lockedItemId && !form.subject.trim()) { setErr('اكتب موضوع النفقة'); return; }
    if (amountC <= 0) { setErr('المبلغ يجب أن يكون موجباً'); return; }
    if (isOverdraft) {
      setOverdraftFlash({ itemLabel: item ? `${item.code} — ${item.title}` : '', overdraftAmount });
      if (!ctx.isAdmin) { setErr('تحذير: تجاوز الاعتماد المالي المتاح لهذه المادة — التسجيل ممنوع إلا بصلاحية مدير واستثناء موثّق.'); return; }
      if (!form.overrideReason.trim()) { setErr('التجاوز يتطلب كتابة مبرر صريح أدناه قبل الحفظ.'); return; }
    }
    setBusy(true);
    try {
      // النفقة السريعة تُعتبر دائماً مدفوعة بالكامل فور تسجيلها (حالة الدفع)، بصرف النظر تماماً عن
      // وجود رقم حوالة الدفع من عدمه (حالة استكمال الوثائق) — فصل إلزامي بين المفهومين، يُطبَّق هنا
      // وفي الخادم معاً (دفاع مزدوج) تنفيذاً صريحاً للأمر.
      const payload: any = {
        item_id: form.item_id, subject: form.subject.trim(), beneficiary: form.beneficiary.trim(), amount_centimes: amountC, source: 'quick',
        committed_centimes: amountC, liquidated_centimes: amountC, mandated_centimes: amountC, paid_centimes: amountC,
        stage: 'payment', document_ref: form.document_ref.trim(), notes: '', expense_date: form.expense_date,
        allow_overdraft: isOverdraft, override_reason: form.overrideReason || undefined,
        payment_order_number: form.payment_order_number.trim(), treasury_check_number: form.treasury_check_number.trim(),
        reminder_offset_days: form.reminder_offset_days,
      };
      await api('/api/expenses', { method: 'POST', body: JSON.stringify(payload) });
      ctx.notify(form.payment_order_number.trim() ? 'تم تسجيل النفقة السريعة كمدفوعة بالكامل' : 'تم تسجيل النفقة السريعة كمدفوعة بالكامل — رقم حوالة الدفع بانتظار الاستكمال');
      await ctx.refresh();
      onClose();
    } catch (e: any) { setErr(e.message); } finally { setBusy(false); }
  };
  if (lockedItemId) {
    const chapter = ctx.chapters.find((c: any) => c.id === item?.chapter_id);
    return <>
      <Modal title="صرف نفقة" onClose={onClose}>
        <div className="space-y-3">
          <div className="rounded-xl border-2 border-emerald-600 p-3 text-[13px] font-bold space-y-1">
            <p>🔒 الباب: {chapter ? `${chapter.code} — ${chapter.title}` : ''}</p>
            <p>🔒 المادة: {item ? `${item.code} — ${item.title}` : ''}</p>
            {itemStats && <p>الرصيد المتاح: <span className={`num ${itemStats.governingRemaining < 0 ? 'text-red-600' : ''}`}>{fmtDZD(itemStats.governingRemaining)}</span></p>}
          </div>
          <div><label className="lbl">موضوع النفقة *</label><input className="inp" value={form.subject} onChange={e => setForm({ ...form, subject: e.target.value })} /></div>
          <div><label className="lbl">المبلغ (دج) *</label><input className="inp num" inputMode="decimal" value={form.amount} onChange={e => handleAmountInputChange(e, v => setForm({ ...form, amount: v }))} /></div>
          <div><label className="lbl">التاريخ *</label><input className="inp" type="date" value={form.expense_date} onChange={e => setForm({ ...form, expense_date: e.target.value })} /></div>
          {isOverdraft && <div className="rounded-xl border-2 border-red-400 p-3 text-[13px] space-y-1">
            <p className="font-bold text-red-600">تجاوز الرصيد المتاح بمقدار {fmtDZD(overdraftAmount)}</p>
            {ctx.isAdmin && <><label className="lbl">مبرر التجاوز *</label><textarea className="inp" rows={2} value={form.overrideReason} onChange={e => setForm({ ...form, overrideReason: e.target.value })} /></>}
          </div>}
          {err && <p className="text-red-600 text-sm font-bold">{err}</p>}
          <button className="btn-p w-full" disabled={busy || (isOverdraft && (!ctx.isAdmin || !form.overrideReason.trim()))} onClick={save}>{busy ? 'جارٍ الحفظ...' : 'حفظ'}</button>
        </div>
      </Modal>
      <OverdraftFlashOverlay flash={overdraftFlash} onClose={() => setOverdraftFlash(null)} />
    </>;
  }
  return <>
    <Modal title="نفقة سريعة" onClose={onClose}>
      <div className="space-y-3">
        <ItemSelect ctx={ctx} budgetType="expense" label="باب ومادة النفقة *" value={form.item_id} onChange={(v: number) => setForm({ ...form, item_id: v })} useGoverningBalance />
        {/* شفافية كاملة لمصدر الرصيد: نفس تفصيل (المخصَّص − النفقات المسجَّلة = المتاح) المعروض في
            شاشة تسجيل النفقة الكاملة — حتى يتضح فوراً أن أي رصيد صفري أو سالب ناتج عن نفقات حقيقية
            سابقة تستهلك التخصيص بالكامل، لا عن خطأ في ربط التخصيص بالمادة. مصدر واحد موحَّد
            (itemStats.governingCredit/committed/governingRemaining) في كل واجهات النفقات. */}
        {itemStats && <div className="bg-green-50 border border-green-200 rounded-xl p-3 text-[13px] space-y-1">
          <div className="flex items-center gap-2 flex-wrap">
            <span className={`px-2 py-0.5 rounded-full text-[12px] font-bold ${STATUS_COLOR[itemStats.status]}`}>{STATUS_LABEL[itemStats.status]}</span>
            {itemStats.hasAllocation && <span className="text-[12px] text-purple-700 font-bold">(محكومة بالتخصيص المالي المسجَّل لهذه المادة)</span>}
          </div>
          <div>{itemStats.hasAllocation ? 'المبلغ المخصص لهذه المادة (التوزيع)' : 'الاعتماد النهائي'}: <b className="num">{fmtDZD(itemStats.governingCredit)}</b></div>
          <div>مجموع الالتزامات السابقة (الملتزم به) على المادة نفسها: <b className="num">{fmtDZD(itemStats.committed)}</b></div>
          <div>مجموع المدفوعات السابقة فعلياً: <b className="num text-green-800">{fmtDZD(itemStats.paid)}</b>{itemStats.unpaidCommitted > 0 && <> • الرصيد غير المدفوع من الالتزامات السابقة: <b className="num text-amber-700">{fmtDZD(itemStats.unpaidCommitted)}</b></>}</div>
          <div className="pt-1 border-t border-green-200">الرصيد المتاح للالتزام حالياً في هذه المادة: <b className={`num ${itemStats.governingRemaining < 0 ? 'text-red-600' : ''}`}>{fmtDZD(itemStats.governingRemaining)}</b></div>
        </div>}
        <div><label className="lbl">بيان / وصف العملية (اختياري)</label><input className="inp" value={form.subject} onChange={e => setForm({ ...form, subject: e.target.value })} placeholder="إن ترك فارغاً يُستعاض من اسم المورد" /></div>
        <div className="grid grid-cols-2 gap-2">
          <div><label className="lbl">المبلغ (دج) *</label><input className="inp num" inputMode="decimal" value={form.amount} onChange={e => handleAmountInputChange(e, v => setForm({ ...form, amount: v }))} /></div>
          <div><label className="lbl">تاريخ النفقة * (قابل للتعديل)</label><input className="inp" type="date" value={form.expense_date} onChange={e => setForm({ ...form, expense_date: e.target.value })} /></div>
          <div><label className="lbl">المورد (اختياري)</label><input className="inp" value={form.beneficiary} onChange={e => setForm({ ...form, beneficiary: e.target.value })} /></div>
          <div><label className="lbl">رقم الفاتورة (اختياري)</label><input className="inp" value={form.document_ref} onChange={e => setForm({ ...form, document_ref: e.target.value })} /></div>
        </div>
        {similarExpense && <p className="text-[12px] bg-amber-50 border border-amber-200 text-amber-800 rounded-lg px-2.5 py-1.5 flex items-center gap-1"><ShieldAlert size={14} className="shrink-0" /> تنبيه: توجد نفقة أخرى بنفس المورد والمبلغ (#{similarExpense.id} بتاريخ {similarExpense.expense_date}) — تحقق من عدم التكرار قبل المتابعة. لا يمنع هذا التنبيه الحفظ.</p>}
        {itemStats && amountC > 0 && (
          <p className="text-[12.5px]">الرصيد بعد هذه النفقة: <b className={`num ${itemStats.governingRemaining - amountC < 0 ? 'text-red-600' : ''}`}>{fmtDZD(itemStats.governingRemaining - amountC)}</b></p>
        )}
        <div className="bg-sky-50 dark:bg-[#0c2338] border border-sky-200 dark:border-sky-900 rounded-xl p-3 space-y-2">
          <p className="text-[12.5px] font-bold text-sky-800 dark:text-sky-300">وثائق الدفع (اختيارية الآن — تُعتبر النفقة مدفوعة بالكامل فوراً سواء أُدخلت أم لا)</p>
          <div className="grid grid-cols-2 gap-2">
            <div><label className="lbl">رقم حوالة الدفع</label><input className="inp" value={form.payment_order_number} onChange={e => setForm({ ...form, payment_order_number: e.target.value })} placeholder="إن توفر الآن" /></div>
            <div><label className="lbl">رقم صك الخزينة</label><input className="inp" value={form.treasury_check_number} onChange={e => setForm({ ...form, treasury_check_number: e.target.value })} /></div>
          </div>
          {!form.payment_order_number.trim() && <>
            <label className="lbl">تذكير باستكمال رقم الحوالة</label>
            <select className="inp" value={form.reminder_offset_days} onChange={e => { const v = Number(e.target.value); setForm({ ...form, reminder_offset_days: v }); if (v >= 0 && typeof Notification !== 'undefined' && Notification.permission === 'default') Notification.requestPermission().catch(() => {}); }}>
              <option value={0}>فوراً بعد التسجيل</option><option value={1}>بعد يوم واحد</option><option value={2}>بعد يومين</option><option value={3}>بعد ثلاثة أيام</option>
            </select>
            <p className="text-[12px] text-gray-500">تنبيه داخل التطبيق عند فتحه دائماً مضمون؛ إشعار النظام يعمل فقط إذا مُنح إذن الإشعارات والتطبيق مفتوح أو قريب من الخلفية — لا ضمان لوصوله بعد إغلاق التطبيق كلياً.</p>
          </>}
        </div>
        {isOverdraft && <div className="bg-red-50 border-2 border-red-300 rounded-xl p-3 text-[13px] space-y-1">
          <p className="font-bold text-red-700 flex items-center gap-1"><ShieldAlert size={16} /> تحذير: تجاوز الاعتماد المالي المتاح بمقدار <span className="num">{fmtDZD(overdraftAmount)}</span></p>
          {!ctx.isAdmin ? <p className="font-bold text-red-700">معالجة التجاوز تتطلب صلاحية مدير — لا يمكنك المتابعة من هنا.</p> : <>
            <label className="lbl mt-1">مبرر التجاوز * (يُسجَّل في سجل الرقابة)</label>
            <textarea className="inp" rows={2} value={form.overrideReason} onChange={e => setForm({ ...form, overrideReason: e.target.value })} placeholder="اكتب مبرراً صريحاً للسماح بهذا التجاوز..." />
          </>}
        </div>}
        {err && <p className="text-red-600 text-sm font-bold whitespace-pre-line flex gap-1"><AlertTriangle size={16} className="shrink-0" />{err}</p>}
        <button className="btn-p w-full" disabled={busy || (isOverdraft && (!ctx.isAdmin || !form.overrideReason.trim()))} onClick={save}>{busy ? 'جارٍ التسجيل...' : 'تسجيل النفقة'}</button>
      </div>
    </Modal>
    <OverdraftFlashOverlay flash={overdraftFlash} onClose={() => setOverdraftFlash(null)} />
  </>;
}

function Transfers({ ctx, openModalSignal }: any) {
  // نوع التحويل مرفوع إلى المستوى الأعلى (ctx) ليبقى متزامناً مع القائمة الفرعية الموحَّدة
  // «التحويلات» في الشريط الجانبي، مع الاحتفاظ الكامل بأزرار التبديل الموجودة هنا كما كانت.
  const type = ctx.transferType || 'internal'; const setType = (t: string) => ctx.setTransferType?.(t);
  const [form, setForm] = useState<any>(null); const [cancelId, setCancelId] = useState<any>(null); const [err, setErr] = useState(''); const [busy, setBusy] = useState(false); const fileRef = useRef<any>(null); const [q, setQ] = useState('');
  // المرحلة 2 — البند 2: نفس منطق إخفاء الملغاة الموجود فعلاً في النفقات/الإيرادات.
  const [showCancelled, setShowCancelled] = useState(false);
  const list = ctx.transfers.filter((t: any) => {
    if (t.status === 'cancelled' && !showCancelled) return false;
    return !q || `${ctx.itName(t.from_item_id)} ${ctx.itName(t.to_item_id)} ${t.license_number} ${t.notes}`.toLowerCase().includes(q.toLowerCase());
  });
  const fromStats = form?.from_item_id ? ctx.statsByItem.get(Number(form.from_item_id)) : null;
  const open = () => { setErr(''); setForm({ transfer_type: type, from_item_id: '', to_item_id: '', amount: '', transfer_date: todayStr(), license_number: '', license_date: '', license_file_name: '', license_file_url: '', notes: '' }); };
  const lastSignal = useRef(openModalSignal);
  useEffect(() => {
    if (openModalSignal !== lastSignal.current) {
      lastSignal.current = openModalSignal;
      if (ctx.canWrite) open();
    }
  }, [openModalSignal]);
  const onFile = (f: File) => new Promise<void>((resolve) => {
    const r = new FileReader(); r.onload = async () => { try { const out = await api('/api/upload', { method: 'POST', body: JSON.stringify({ fileName: f.name, fileBase64: String(r.result).split(',')[1], contentType: f.type }) }); setForm((p: any) => ({ ...p, license_file_name: f.name, license_file_url: out.url || '' })); if (out.warning) setErr(out.warning); } catch (e: any) { setForm((p: any) => ({ ...p, license_file_name: f.name })); setErr('حُفظ اسم ملف الترخيص فقط: ' + e.message); } resolve(); }; r.readAsDataURL(f);
  });
  const save = async () => {
    setBusy(true); setErr('');
    try { await api('/api/transfers', { method: 'POST', body: JSON.stringify({ ...form, transfer_type: type, amount_centimes: toCentimes(form.amount), budget_type: 'expense' }) }); ctx.notify('تم تنفيذ التحويل المتوازن (خصم/إضافة)'); setForm(null); await ctx.refresh(); }
    catch (e: any) { setErr(e.message); } finally { setBusy(false); }
  };
  return <div className="space-y-3">
    <div className="card p-3 no-print">
      <div className="flex flex-wrap gap-2 items-center">
        <div className="flex flex-wrap bg-gray-100 rounded-xl p-1 max-w-full">
          <button className={`px-3 py-2 rounded-lg font-bold text-sm ${type === 'internal' ? 'bg-green-800 text-white' : ''}`} onClick={() => setType('internal')}>تحويل داخل الباب نفسه</button>
          <button className={`px-3 py-2 rounded-lg font-bold text-sm ${type === 'inter_chapter' ? 'bg-green-800 text-white' : ''}`} onClick={() => setType('inter_chapter')}>تحويل بين بابين (بترخيص المديرية)</button>
        </div>
        <div className="flex items-center gap-1 border rounded-xl px-2"><Search size={16} className="text-gray-400" /><input className="py-2 outline-none" placeholder="بحث..." value={q} onChange={e => setQ(e.target.value)} /></div>
        <button className="btn-s" onClick={() => window.dispatchEvent(new Event('app-print'))}><Printer size={15} className="inline" /> طباعة السجل</button>
        
      </div>
      <p className="text-[13px] text-gray-600 mt-2">{type === 'internal' ? 'بين مادتين في الباب نفسه — تحقق تلقائي من الرصيد المتاح.' : 'بين بابين مختلفين — لا يُنفذ دون رقم وتاريخ ترخيص مديرية التربية ونسخته الإلكترونية.'} التحويل ليس إيراداً ولا نفقة، ويحافظ على مجموع الاعتمادات. التصحيح بإلغاء بقيد عكسي فقط.</p>
      <div className="flex items-center gap-2 flex-wrap mt-2">
        <label className="flex items-center gap-1.5 text-sm font-bold"><input type="checkbox" checked={showCancelled} onChange={e => setShowCancelled(e.target.checked)} /> إظهار الملغاة</label>
        {!showCancelled && <span className="text-sm text-gray-500">ملغاة مخفية: {ctx.transfers.filter((t: any) => t.status === 'cancelled').length}</span>}
      </div>
    </div>
    {/* البند 1 (الجزء أ): الجدول يبقى تماماً كما كان على الحاسوب (md فما فوق)؛ على الهاتف فقط
        (أقل من md) يتحوّل إلى بطاقات — من/إلى والمبلغ بارزان أعلى كل بطاقة، وبقية الحقول تحتهما. */}
    <div className="card p-4 print-area overflow-x-auto hidden md:block"><table className="w-full text-[13px]"><thead><tr><th>التاريخ</th><th>النوع</th><th>من (مانحة)</th><th>إلى (مستفيدة)</th><th>المبلغ</th><th>الترخيص</th><th>ملاحظات / الحالة</th><th className="no-print">إجراءات</th></tr></thead><tbody>
      {list.map((t: any) => <tr key={t.id} className={t.status === 'cancelled' ? 'bg-red-50 opacity-70' : ''}>
        <td className="num">{t.transfer_date}</td><td><span className={`px-2 py-0.5 rounded-full text-[12px] font-bold ${t.transfer_type === 'internal' ? 'bg-blue-100 text-blue-800' : 'bg-purple-100 text-purple-800'}`}>{t.transfer_type === 'internal' ? 'داخلي (داخل الباب)' : 'بين الأبواب'}{t.is_reversal ? ' • قيد عكسي' : ''}</span></td>
        <td>{ctx.chName(t.from_chapter_id)}<br />{ctx.itName(t.from_item_id)}</td><td>{ctx.chName(t.to_chapter_id)}<br />{ctx.itName(t.to_item_id)}</td>
        <td className="num font-bold">{fmtDZD(t.amount_centimes)}</td>
        <td>{t.license_number ? <>رقم {t.license_number}<br />{t.license_date}{t.license_file_url ? <><br /><a className="text-green-800 underline font-bold" href={t.license_file_url} target="_blank" rel="noreferrer">عرض النسخة</a></> : t.license_file_name ? <><br />📎 {t.license_file_name}</> : null}</> : '—'}</td>
        <td>{t.notes || '—'}{t.status === 'cancelled' ? <span className="block text-red-600 font-bold">ملغى{t.cancel_reason ? `: ${t.cancel_reason}` : ''}</span> : ''}</td>
        <td className="no-print">{ctx.canWrite && t.status === 'active' && <RowActionMenu ariaLabel="خيارات التحويل" items={[
          { key: 'cancel', label: 'إلغاء (قيد عكسي)', icon: Ban, danger: true, onClick: () => setCancelId(t.id) },
        ]} />}</td></tr>)}
      {list.length === 0 && <tr><td colSpan={8} className="text-center text-gray-400 py-6">لا تحويلات.</td></tr>}
    </tbody></table></div>
    <div className="md:hidden space-y-2">
      {list.length === 0 ? (
        <div className="card p-6 text-center space-y-2">
          <p className="text-gray-400">لا توجد تحويلات بعد.</p>
          
        </div>
      ) : list.map((t: any) => (
        <div key={t.id} className={`card p-3 ${t.status === 'cancelled' ? 'bg-red-50 dark:bg-red-950/20 opacity-70' : ''}`}>
          <div className="flex items-start justify-between gap-2">
            <div className="min-w-0">
              <p className="font-bold text-[13px] truncate">{ctx.itName(t.from_item_id)} ← {ctx.itName(t.to_item_id)}</p>
              <p className="text-[12px] text-gray-500 truncate">{ctx.chName(t.from_chapter_id)} ← {ctx.chName(t.to_chapter_id)}</p>
            </div>
            <p className="font-head font-black text-lg num text-[#0f2a5c] dark:text-[#7dd3fc] shrink-0">{fmtDZD(t.amount_centimes)}</p>
          </div>
          <div className="flex flex-wrap items-center gap-1.5 mt-2 text-[12px]">
            <span className={`px-1.5 py-0.5 rounded-full font-bold ${t.transfer_type === 'internal' ? 'bg-blue-100 text-blue-800' : 'bg-purple-100 text-purple-800'}`}>{t.transfer_type === 'internal' ? 'داخلي' : 'بين الأبواب'}{t.is_reversal ? ' • قيد عكسي' : ''}</span>
            {t.status === 'cancelled' && <span className="px-1.5 py-0.5 rounded-full bg-red-100 text-red-700 dark:bg-red-900/30 dark:text-red-300 font-bold">ملغى</span>}
            <span className="num text-gray-500">{t.transfer_date}</span>
          </div>
          {t.license_number && <p className="text-[12px] text-gray-500 mt-1">ترخيص رقم {t.license_number} — {t.license_date}{t.license_file_url && <> • <a className="text-green-800 underline font-bold" href={t.license_file_url} target="_blank" rel="noreferrer">عرض النسخة</a></>}</p>}
          {t.notes && <p className="text-[12px] text-gray-500 mt-1">{t.notes}</p>}
          {t.cancel_reason && <p className="text-[12px] text-red-600 mt-1">سبب الإلغاء: {t.cancel_reason}</p>}
          {ctx.canWrite && t.status === 'active' && <div className="flex justify-end mt-2"><RowActionMenu ariaLabel="خيارات التحويل" items={[
            { key: 'cancel', label: 'إلغاء (قيد عكسي)', icon: Ban, danger: true, onClick: () => setCancelId(t.id) },
          ]} /></div>}
        </div>
      ))}
    </div>
    {form && <Modal title={type === 'internal' ? 'تحويل اعتماد داخل الباب نفسه' : 'تحويل اعتماد بين بابين — بترخيص'} onClose={() => setForm(null)}>
      <div className="space-y-3">
        <ItemSelect ctx={ctx} budgetType="expense" label="المادة المانحة" value={form.from_item_id} onChange={(v: number) => setForm({ ...form, from_item_id: v })} />
        {fromStats && <div className="bg-green-50 border border-green-200 rounded-xl p-3 text-[13px]">أصلي <b className="num">{fmtDZD(fromStats.initial)}</b> • وارد <b className="num">{fmtDZD(fromStats.transferIn)}</b> • صادر <b className="num">{fmtDZD(fromStats.transferOut)}</b> • نهائي <b className="num">{fmtDZD(fromStats.finalCredit)}</b> • ملتزم <b className="num">{fmtDZD(fromStats.committed)}</b> • <b>المتاح للتحويل: <span className="num">{fmtDZD(fromStats.remaining)}</span></b></div>}
        <ItemSelect ctx={ctx} budgetType="expense" label="المادة المستفيدة" value={form.to_item_id} onChange={(v: number) => setForm({ ...form, to_item_id: v })} />
        <div className="grid grid-cols-2 gap-2">
          <div><label className="lbl">المبلغ المحوّل (دج) *</label><input className="inp num" inputMode="decimal" value={form.amount} onChange={e => handleAmountInputChange(e, v => setForm({ ...form, amount: v }))} /></div>
          <div><label className="lbl">تاريخ التحويل *</label><input className="inp" type="date" value={form.transfer_date} onChange={e => setForm({ ...form, transfer_date: e.target.value })} /></div>
        </div>
        {type === 'inter_chapter' && <div className="border border-purple-200 bg-purple-50 rounded-xl p-3 space-y-2">
          <p className="font-bold text-sm">ترخيص مديرية التربية (إجباري)</p>
          <div className="grid grid-cols-2 gap-2">
            <div><label className="lbl">رقم الترخيص *</label><input className="inp" value={form.license_number} onChange={e => setForm({ ...form, license_number: e.target.value })} /></div>
            <div><label className="lbl">تاريخ الترخيص *</label><input className="inp" type="date" value={form.license_date} onChange={e => setForm({ ...form, license_date: e.target.value })} /></div>
          </div>
          <input ref={fileRef} type="file" className="hidden" accept=".pdf,.png,.jpg,.jpeg" onChange={e => e.target.files?.[0] && onFile(e.target.files[0])} />
          <button className="btn-s w-full" onClick={() => fileRef.current?.click()}><Upload size={15} className="inline" /> إرفاق نسخة إلكترونية من الترخيص *</button>
          {form.license_file_name && <p className="text-[13px] font-bold text-green-800">📎 {form.license_file_name}</p>}
        </div>}
        <div><label className="lbl">ملاحظات</label><input className="inp" value={form.notes} onChange={e => setForm({ ...form, notes: e.target.value })} /></div>
        {err && <p className="text-red-600 text-sm font-bold">{err}</p>}
        <button className="btn-p w-full" disabled={busy} onClick={save}>{busy ? 'جارٍ التنفيذ...' : 'تنفيذ التحويل (خصم وإضافة آليان)'}</button>
      </div></Modal>}
    {cancelId && <ReasonModal title="إلغاء تحويل بقيد عكسي موثّق" onClose={() => setCancelId(null)} onConfirm={async (reason: string) => { await api('/api/transfers', { method: 'PUT', body: JSON.stringify({ id: cancelId, action: 'cancel', reason }) }); ctx.notify('أُلغي التحويل بقيد عكسي'); await ctx.refresh(); }} />}
  </div>;
}
function Classification({ ctx, openChapterSignal, openItemSignal }: any) {
  const [tab, setTab] = useState<'revenue' | 'expense'>('expense');
  const [chForm, setChForm] = useState<any>(null); const [itForm, setItForm] = useState<any>(null); const [err, setErr] = useState(''); const [busy, setBusy] = useState(false);
  const chapters = ctx.chapters.filter((c: any) => c.budget_type === tab);
  const fileRef = useRef<any>(null);
  useEffect(() => {
    if (openChapterSignal && ctx.canWrite) {
      setErr('');
      setChForm({ code: '', title: '', sort_order: chapters.length + 1 });
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [openChapterSignal]);
  useEffect(() => {
    if (openItemSignal && ctx.canWrite) {
      const firstCh = chapters[0];
      if (!firstCh) { setErr('أضف باباً أولاً قبل إضافة مادة'); return; }
      setErr('');
      const its = ctx.items.filter((i: any) => i.chapter_id === firstCh.id);
      setItForm({ chapter_id: firstCh.id, code: '', title: '', initial: '', sort_order: its.length + 1 });
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [openItemSignal]);
  const act = async (fn: () => Promise<any>, msg: string) => { setBusy(true); setErr(''); try { await fn(); ctx.notify(msg); setChForm(null); setItForm(null); await ctx.refresh(); } catch (e: any) { setErr(e.message); } finally { setBusy(false); } };
  const downloadTemplate = () => {
    const ws = XLSX.utils.aoa_to_sheet([['النوع (revenue/expense)', 'رقم الباب', 'تسمية الباب', 'رقم المادة', 'تسمية المادة', 'الاعتماد الأصلي (دج)'], ['expense', '01', 'مثال: تسمية بابكم الرسمية', '01-01', 'مثال: تسمية المادة الرسمية', 100000]]);
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'التصنيف'); XLSX.writeFile(wb, 'قالب-التصنيف.xlsx');
  };
  const importExcel = async (f: File) => {
    setBusy(true); setErr('');
    try {
      const buf = await f.arrayBuffer(); const wb = XLSX.read(buf); const rows: any[] = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1 });
      const data = rows.slice(1).filter((r: any) => r && (r[1] || r[3]));
      if (!data.length) throw new Error('الملف فارغ أو لا يطابق القالب');
      let chCreated = 0, itCreated = 0;
      const chapterCache = new Map<string, number>();
      const fresh = await api('/api/state');
      for (const c of fresh.chapters.filter((c: any) => c.fiscal_year_id === ctx.year.id)) chapterCache.set(`${c.budget_type}|${c.code}`, c.id);
      for (const r of data) {
        const type = String(r[0] || tab).trim() === 'revenue' ? 'revenue' : 'expense';
        const chCode = String(r[1] || '').trim(); const chTitle = String(r[2] || '').trim(); const itCode = String(r[3] || '').trim(); const itTitle = String(r[4] || '').trim(); const credit = toCentimes(String(r[5] ?? '0'));
        if (!chCode) continue;
        let chId = chapterCache.get(`${type}|${chCode}`);
        if (!chId) { const nc = await api('/api/chapters', { method: 'POST', body: JSON.stringify({ fiscal_year_id: ctx.year.id, budget_type: type, code: chCode, title: chTitle || chCode, sort_order: parseInt(chCode) || 99 }) }); chId = nc.id; chapterCache.set(`${type}|${chCode}`, chId!); chCreated++; }
        if (itCode && itTitle) { await api('/api/items', { method: 'POST', body: JSON.stringify({ chapter_id: chId, code: itCode, title: itTitle, initial_credit_centimes: credit, sort_order: itCreated + 1 }) }); itCreated++; }
      }
      ctx.notify(`اكتمل الاستيراد: ${chCreated} باباً جديداً و${itCreated} مادة`); await ctx.refresh();
    } catch (e: any) { setErr('فشل الاستيراد: ' + e.message); } finally { setBusy(false); }
  };
  return <div className="space-y-3">
    <div className="card p-3 flex flex-wrap gap-2 items-center no-print">
      <div className="flex flex-wrap bg-gray-100 rounded-xl p-1 max-w-full">
        <button className={`px-4 py-2 rounded-lg font-bold ${tab === 'revenue' ? 'bg-green-800 text-white' : ''}`} onClick={() => setTab('revenue')}>تصنيف الإيرادات ({ctx.chapters.filter((c: any) => c.budget_type === 'revenue').length} باباً)</button>
        <button className={`px-4 py-2 rounded-lg font-bold ${tab === 'expense' ? 'bg-green-800 text-white' : ''}`} onClick={() => setTab('expense')}>تصنيف النفقات ({ctx.chapters.filter((c: any) => c.budget_type === 'expense').length} باباً)</button>
      </div>
      <span className="text-[12px] text-gray-500">أعداد وتسميات افتراضية وقابلة للتغيير دوماً دون المساس بالعمليات المالية المسجلة.</span>
      {ctx.canWrite && <div className="flex gap-2 ml-auto flex-wrap">
        <input ref={fileRef} type="file" className="hidden" accept=".xlsx,.xls" onChange={e => e.target.files?.[0] && importExcel(e.target.files[0])} />
        <button className="btn-s" onClick={downloadTemplate}><FileSpreadsheet size={15} className="inline" /> قالب Excel</button>
        <button className="btn-s" disabled={busy} onClick={() => fileRef.current?.click()}><Upload size={15} className="inline" /> استيراد تصنيف Excel</button>
        
      </div>}
    </div>
    <div className="bg-green-50 border border-green-200 rounded-xl p-2.5 text-[12px] no-print">المرجع المعتمد لتسميات هذا التصنيف: مدونة 2019 والمنشور الوزاري رقم 13/2026 المؤرخ في 15 فبراير 2026. اضغط على أيقونة المعلومات <b>ⓘ</b> بجانب أي باب أو مادة للاطلاع على السند القانوني والضوابط المالية.</div>
    {err && <p className="text-red-600 font-bold text-sm">{err}</p>}
    {chapters.map((c: any) => {
      const its = ctx.items.filter((i: any) => i.chapter_id === c.id);
      const s = sumStats(its.map((i: any) => ctx.statsByItem.get(i.id)));
      const chapterCreditDisplay = tab === 'revenue' ? s.finalCredit : s.governingCredit;
      const chapterRemainingDisplay = tab === 'revenue' ? s.remainingToCollect : s.governingRemaining;
      return <div key={c.id} className={`card p-4 ${c.is_active ? '' : 'opacity-60'}`}>
        <div className="flex flex-wrap items-center gap-2 mb-2">
          <h3 className="font-head font-extrabold inline-flex items-center flex-wrap gap-1">الباب {ltrCode(c.code)} — {c.title}{!c.is_active && ' (معطّل)'}<LegalInfoButton code={c.code} budgetType={tab} title={c.title} /></h3>
          <span className="text-[12px] text-gray-500">مجموع الاعتمادات النهائية <b className="num">{fmtDZD(chapterCreditDisplay)}</b> • الرصيد المتاح <b className="num">{fmtDZD(chapterRemainingDisplay)}</b></span>
          {ctx.canWrite && <div className="flex items-center gap-1 ml-auto no-print">
            <button className="btn-s !px-2 text-[12px]" onClick={() => { setErr(''); setItForm({ chapter_id: c.id, code: '', title: '', initial: '', sort_order: its.length + 1 }); }}><Plus size={14} /> مادة</button>
            <RowActionMenu ariaLabel="خيارات الباب" items={[
              { key: 'edit', label: 'تعديل', icon: Pencil, onClick: () => setChForm({ ...c }) },
              { key: 'toggle', label: c.is_active ? 'تعطيل' : 'تفعيل', icon: c.is_active ? Ban : Check, onClick: () => act(() => api('/api/chapters', { method: 'PUT', body: JSON.stringify({ id: c.id, is_active: !c.is_active, reason: c.is_active ? 'تعطيل باب' : 'إعادة تفعيل باب' }) }), c.is_active ? 'عُطّل الباب' : 'فُعّل الباب') },
              { key: 'delete', label: 'حذف', icon: Trash2, danger: true, onClick: () => confirm('حذف نهائي للباب؟ لن يُسمح إن ارتبطت به عمليات مالية.') && act(() => api('/api/chapters', { method: 'DELETE', body: JSON.stringify({ id: c.id }) }), 'حُذف الباب') },
            ]} />
          </div>}
        </div>
        <div className="overflow-x-auto"><table className="w-full text-[12.5px]"><thead><tr><th>المادة</th><th>أصلي</th><th>وارد</th><th>صادر</th><th>نهائي</th><th>{tab === 'revenue' ? 'محصّل' : 'مستهلك (ملتزم)'}</th><th>متبقي</th><th>استهلاك</th><th className="no-print">إجراءات</th></tr></thead><tbody>
          {its.map((i: any) => { const st = ctx.statsByItem.get(i.id);
            const itemCreditDisplay = tab === 'revenue' ? st.finalCredit : st.governingCredit;
            const itemRemainingDisplay = tab === 'revenue' ? st.remainingToCollect : st.governingRemaining;
            const itemPctDisplay = tab === 'revenue' ? st.consumptionPct : st.governingPct;
            return <tr key={i.id} className={i.is_active ? '' : 'opacity-50'}>
            <td className="font-bold"><span className="inline-flex items-center flex-wrap gap-1">{ltrCode(i.code)} — {i.title}{!i.is_active && ' (معطّلة)'}<LegalInfoButton code={i.code} budgetType={tab} title={i.title} /></span></td>
            <td className="num">{fmtDZD(st.initial)}</td><td className="num text-green-700">{fmtDZD(st.transferIn)}</td><td className="num text-red-600">{fmtDZD(st.transferOut)}</td><td className="num font-bold">{fmtDZD(itemCreditDisplay)}</td>
            <td className="num">{fmtDZD(tab === 'revenue' ? st.collected : st.committed)}</td><td className={`num font-bold ${itemRemainingDisplay < 0 ? 'text-red-600' : ''}`}>{fmtDZD(itemRemainingDisplay)}</td><td>{itemPctDisplay}%</td>
            <td className="no-print">{ctx.canWrite && <RowActionMenu ariaLabel="خيارات المادة" items={[
              { key: 'edit', label: 'تعديل', icon: Pencil, onClick: () => setItForm({ ...i, initial: formatAmountInput(fromCentimes(i.initial_credit_centimes)), reason: '' }) },
              { key: 'toggle', label: i.is_active ? 'تعطيل' : 'تفعيل', icon: i.is_active ? Ban : Check, onClick: () => act(() => api('/api/items', { method: 'PUT', body: JSON.stringify({ id: i.id, is_active: !i.is_active, reason: i.is_active ? 'تعطيل مادة' : 'إعادة تفعيل مادة' }) }), i.is_active ? 'عُطّلت المادة (محفوظة تاريخياً)' : 'فُعّلت') },
              { key: 'delete', label: 'حذف', icon: Trash2, danger: true, onClick: () => confirm('حذف نهائي للمادة؟ سيُمنع إذا ارتبطت بها عمليات: التعطيل هو البديل.') && act(() => api('/api/items', { method: 'DELETE', body: JSON.stringify({ id: i.id }) }), 'حُذفت المادة') },
            ]} />}</td></tr>; })}
          {its.length === 0 && <tr><td colSpan={9} className="text-center text-gray-400 py-3">لا مواد — أضف مادة أو استورد التصنيف.</td></tr>}
        </tbody></table></div>
      </div>;
    })}
    {chForm && <Modal title={chForm.id ? 'تعديل باب' : `باب ${tab === 'revenue' ? 'إيرادات' : 'نفقات'} جديد`} onClose={() => setChForm(null)}>
      <div className="space-y-3">
        <div className="grid grid-cols-3 gap-2"><div><label className="lbl">رقم الباب *</label><input className="inp" value={chForm.code} onChange={e => setChForm({ ...chForm, code: e.target.value })} /></div>
        <div className="col-span-2"><label className="lbl">التسمية *</label><input className="inp" value={chForm.title} onChange={e => setChForm({ ...chForm, title: e.target.value })} placeholder="أدخل التسمية الرسمية المستعملة لديكم" /></div></div>
        <div><label className="lbl">الترتيب</label><input className="inp" type="number" value={chForm.sort_order} onChange={e => setChForm({ ...chForm, sort_order: Number(e.target.value) })} /></div>
        {err && <p className="text-red-600 text-sm font-bold">{err}</p>}
        <button className="btn-p w-full" disabled={busy} onClick={() => chForm.id ? act(() => api('/api/chapters', { method: 'PUT', body: JSON.stringify({ id: chForm.id, code: chForm.code, title: chForm.title, sort_order: chForm.sort_order }) }), 'تم تعديل الباب') : act(() => api('/api/chapters', { method: 'POST', body: JSON.stringify({ fiscal_year_id: ctx.year.id, budget_type: tab, code: chForm.code, title: chForm.title, sort_order: chForm.sort_order }) }), 'تمت إضافة الباب')}>حفظ</button>
      </div></Modal>}
    {itForm && <Modal title={itForm.id ? 'تعديل / نقل مادة' : 'مادة جديدة'} onClose={() => setItForm(null)}>
      <div className="space-y-3">
        <div className="grid grid-cols-3 gap-2"><div><label className="lbl">رقم المادة *</label><input className="inp" value={itForm.code} onChange={e => setItForm({ ...itForm, code: e.target.value })} /></div>
        <div className="col-span-2"><label className="lbl">التسمية *</label><input className="inp" value={itForm.title} onChange={e => setItForm({ ...itForm, title: e.target.value })} /></div></div>
        <div className="grid grid-cols-2 gap-2">
          <div><label className="lbl">الباب التابع له{itForm.id ? ' (تغييره = نقل موثّق بالسبب)' : ''}</label><select className="inp" required value={itForm.chapter_id || ''} onChange={e => setItForm({ ...itForm, chapter_id: Number(e.target.value) })}><option value="">— اختر الباب (إجباري) —</option>{chapters.map((c: any) => <option key={c.id} value={c.id}>{ltrCode(c.code)} — {c.title}</option>)}</select></div>
          <div><label className="lbl">الاعتماد الأصلي (دج)</label><input className="inp num" inputMode="decimal" value={itForm.initial} onChange={e => handleAmountInputChange(e, v => setItForm({ ...itForm, initial: v }))} /></div>
        </div>
        <div><label className="lbl">الترتيب</label><input className="inp" type="number" value={itForm.sort_order} onChange={e => setItForm({ ...itForm, sort_order: Number(e.target.value) })} /></div>
        {itForm.id && <div><label className="lbl">سبب التعديل/النقل (إجباري عند النقل)</label><input className="inp" value={itForm.reason || ''} onChange={e => setItForm({ ...itForm, reason: e.target.value })} /></div>}
        {err && <p className="text-red-600 text-sm font-bold">{err}</p>}
        <button className="btn-p w-full" disabled={busy} onClick={() => { if (!itForm.chapter_id) { setErr('اختيار الباب الذي تندرج ضمنه المادة إجباري'); return; } itForm.id ? act(() => api('/api/items', { method: 'PUT', body: JSON.stringify({ id: itForm.id, code: itForm.code, title: itForm.title, chapter_id: itForm.chapter_id, initial_credit_centimes: toCentimes(itForm.initial), sort_order: itForm.sort_order, reason: itForm.reason }) }), 'تم تعديل المادة') : act(() => api('/api/items', { method: 'POST', body: JSON.stringify({ chapter_id: itForm.chapter_id, code: itForm.code, title: itForm.title, initial_credit_centimes: toCentimes(itForm.initial), sort_order: itForm.sort_order }) }), 'تمت إضافة المادة'); }}>حفظ</button>
      </div></Modal>}
  </div>;
}
// كل تسمية ومبلغها المرتبط يُعرضان معاً كوحدة واحدة في سطر مستقل خاص بهما (لا تداخل ولا تقسيم
// للتسمية بين طرفي السطر)، مع مؤشر نسبة التوزيع البصري كعنصر مستقل أسفلها — يعمل بشكل متّسق
// على اتجاه RTL وعلى عرض الهاتف دون اقتطاع أو تشابك النصوص.
function PoolBar({ title, label, total, distributed, colorClass, distributedLabel = 'إجمالي المبلغ الموزَّع', remainingLabel = 'إجمالي المبلغ غير الموزَّع' }: any) {
  const remaining = total - distributed;
  const pct = total > 0 ? Math.min(100, Math.max(0, Math.round((distributed / total) * 100))) : 0;
  const Row = ({ rowLabel, value, danger }: any) => (
    <div className="flex items-center justify-between gap-3 flex-wrap">
      <span className={`font-bold text-[13px] ${danger ? 'text-red-700' : 'text-gray-700'}`}>{rowLabel}</span>
      <span className={`font-head font-black num text-[15px] ${danger ? 'text-red-700' : ''}`}>{fmtDZD(value)}</span>
    </div>
  );
  return (
    <div className="space-y-2.5">
      {title && <h3 className="font-head font-extrabold text-[15px]">{title}</h3>}
      <div className="space-y-1.5">
        <Row rowLabel={label} value={total} />
        <Row rowLabel={distributedLabel} value={distributed} />
        <Row rowLabel={remainingLabel} value={remaining} danger={remaining < 0} />
      </div>
      <div className="flex items-center gap-2 pt-1">
        <div className="flex-1 h-2.5 bg-gray-200 rounded-full overflow-hidden"><div className={`h-full ${remaining < 0 ? 'bg-red-500' : colorClass}`} style={{ width: `${pct}%` }} /></div>
        <span className="text-[12.5px] font-bold num shrink-0">{pct}%</span>
      </div>
    </div>
  );
}

// Visual progress ring for the revenue→expense distribution: shows % distributed vs %
// remaining at a glance, recomputed live from the real allocations/revenue data (never a
// cosmetic/static number) — turns red the instant distribution exceeds the reference total.
// الجزء ب (البند 3): نظام ألوان نسبة التخصيص منقول الآن بالكامل إلى src/lib/budgetColors.ts
// (مكان واحد موحَّد لكل عتبات/ألوان النسب في التطبيق) — عكس المنطق السابق هنا تماماً: 100% يعني
// الآن أخضر (تخصيص سليم) بدل أحمر، وضعف التخصيص (أقل من 30%) يعني أحمر بدل أخضر، كما يتطلب الأمر
// الجديد صراحةً. لا تغيير في طريقة حساب النسبة نفسها (distributedPct من calc.ts).

// شريط تقدم مخصَّص لنسبة التخصيص في واجهة الاعتمادات (مستقل عن MiniProgress العام المستعمل لبقية
// مؤشرات التحصيل/الاستهلاك في التطبيق). عند تجاوز فعلي (overrun=true): وميض أحمر واضح بدل اللون
// الثابت، يحترم تلقائياً تفضيل تقليل الحركة.
function AllocationProgressBar({ pct, overrun }: { pct: number; overrun?: boolean }) {
  const clamped = Math.max(0, Math.min(100, pct));
  const color = allocationColor(pct, overrun);
  return (
    <div className="flex items-center gap-2">
      <div className="flex-1 h-3 bg-gray-200 dark:bg-[#1c2d4e] rounded-full overflow-hidden">
        <div className={`h-full rounded-full transition-all duration-300 ${overrun ? BUDGET_OVERRUN_BLINK_CLASS : ''}`} style={{ width: `${clamped}%`, background: overrun ? undefined : color }} />
      </div>
      <span className="text-[12.5px] font-black num shrink-0" style={{ color }}>{pct}%</span>
    </div>
  );
}

function ProgressDonut({ pct, overrun, size = 132 }: { pct: number; overrun: boolean; size?: number }) {
  const stroke = 12;
  const r = (size - stroke) / 2;
  const c = 2 * Math.PI * r;
  const clamped = Math.max(0, Math.min(100, pct));
  const offset = c - (clamped / 100) * c;
  const color = allocationColor(pct, overrun);
  return (
    <div className="relative shrink-0" style={{ width: size, height: size }}>
      <svg width={size} height={size} viewBox={`0 0 ${size} ${size}`}>
        <circle cx={size / 2} cy={size / 2} r={r} fill="none" stroke="#e5e7eb" strokeWidth={stroke} />
        <circle cx={size / 2} cy={size / 2} r={r} fill="none" stroke={overrun ? undefined : color} strokeWidth={stroke}
          className={overrun ? 'budget-overrun-blink-stroke' : ''}
          strokeDasharray={c} strokeDashoffset={offset} strokeLinecap="round"
          transform={`rotate(-90 ${size / 2} ${size / 2})`} style={{ transition: 'stroke-dashoffset .3s ease' }} />
      </svg>
      <div className="absolute inset-0 grid place-items-center">
        <div className="text-center">
          <p className="font-head font-black text-xl num" style={{ color }}>{Math.round(pct)}%</p>
          <p className="text-[12px] text-gray-500 font-bold">موزَّع</p>
        </div>
      </div>
    </div>
  );
}

// لوحة الملخص المالي الموحَّدة لاعتمادات النفقات: خمسة مؤشرات مستقلة تُعاد احتسابها دائماً حيّاً
// من بيانات فعلية حقيقية — بلا أي احتساب مزدوج ولا تخصيص افتراضي:
// 1) مجموع الإيرادات المحصّلة فعلياً (المرجع التلقائي عند عدم وجود سقف يدوي).
// 2) إجمالي اعتماد النفقات (المبلغ الإجمالي المرصود، المستخرج من مجموع الإيرادات المتاحة) — يبقى
//    بذاته غير مخصَّص إطلاقاً بمجرد إدراجه؛ لا يُحتسب موزَّعاً أو مخصَّصاً إلا بعد توزيعه فعلياً.
// 3) مجموع اعتمادات النفقات المخصصة فعلياً (ما وُزِّع بالفعل على أبواب ومواد النفقات، من
//    fund_allocations الفعّالة فقط).
// 4) الرصيد غير المخصص = (2) − (3)، ويتناقص آلياً مع كل عملية تخصيص جديدة.
// 5) نسبة التخصيص ونسبة المتبقي.
// تُستعمل في كل من تبويب «تخصيص اعتمادات النفقات» و«لوحة متابعة الاعتمادات» معاً لضمان اتساق
// الأرقام المعروضة في كل مكان بالتطبيق.
// البطاقة الموحَّدة «إجمالي اعتماد النفقات»: تدمج ما كان يُعرض سابقاً في بطاقتين منفصلتين (إجمالي
// الاعتماد غير المخصَّص، والرصيد المتبقي) في بطاقة واحدة فقط. في الوضع العادي تُظهر أيقونة واحدة
// والمبلغ الإجمالي بخط كبير وواضح، دون أي تكرار للمعلومات. الضغط عليها يكبّر الأيقونة ويفتح مساحة
// تفاصيل موسَّعة داخل البطاقة نفسها (دون نافذة منفصلة) تعرض حصراً: الإجمالي، المخصَّص، المتبقي،
// ونسبة التخصيص — ولا شيء غير ذلك، وتحديداً دون أي تفاصيل أبواب أو مواد نفقات (معروضة في مكانها
// المخصَّص بالتطبيق، تفادياً للتكرار). الحسابات نفسها غير متأثرة إطلاقاً — تعديل عرض فقط.
function TotalExpenseCreditCard({ distributionBase, expenseDistributed, remainingToDistribute, distributedPct, isOverrun, hasManualPool }: any) {
  const [open, setOpen] = useState(false);
  const pctColor = allocationColor(distributedPct, isOverrun);
  return (
    <button type="button" onClick={() => setOpen(o => !o)}
      className={`text-right rounded-2xl border transition-all duration-200 p-3 w-full ${open ? 'bg-amber-100 dark:bg-[#2a2110] border-amber-400 shadow-md' : 'bg-amber-50 dark:bg-[#1f1a0c] border-amber-200 dark:border-amber-900 hover:bg-amber-100 dark:hover:bg-amber-900/30'}`}>
      <div className="flex items-center gap-3">
        <div className={`rounded-xl grid place-items-center shrink-0 text-white bg-amber-600 transition-all duration-200 ${open ? 'w-14 h-14' : 'w-11 h-11'}`}>
          <Wallet size={open ? 28 : 20} />
        </div>
        <div className="flex-1 min-w-0">
          <p className="text-[12px] font-bold text-amber-800 dark:text-amber-300 truncate">إجمالي اعتماد النفقات{hasManualPool ? ' (سقف يدوي)' : ''}</p>
          <p className="font-head font-black text-xl sm:text-2xl num text-amber-900 dark:text-amber-200">{fmtDZD(distributionBase)}</p>
        </div>
        <ChevronDown size={18} className={`shrink-0 text-amber-700 dark:text-amber-400 transition-transform ${open ? 'rotate-180' : ''}`} />
      </div>
      {open && (
        <div className="mt-3 pt-3 border-t border-amber-300 dark:border-amber-800 grid grid-cols-2 gap-2.5 text-center">
          <div className="bg-white/60 dark:bg-black/20 rounded-lg p-2"><p className="text-[12px] font-bold text-amber-700 dark:text-amber-400">إجمالي اعتماد النفقات</p><p className="font-head font-black num text-[13.5px] text-amber-900 dark:text-amber-200">{fmtDZD(distributionBase)}</p></div>
          <div className="bg-white/60 dark:bg-black/20 rounded-lg p-2"><p className="text-[12px] font-bold text-purple-700 dark:text-purple-300">مجموع الاعتمادات المخصصة</p><p className="font-head font-black num text-[13.5px] text-purple-800 dark:text-purple-200">{fmtDZD(expenseDistributed)}</p></div>
          <div className="bg-white/60 dark:bg-black/20 rounded-lg p-2"><p className={`text-[12px] font-bold ${isOverrun ? 'text-red-700' : 'text-blue-700 dark:text-blue-300'}`}>الرصيد غير المخصص</p><p className={`font-head font-black num text-[13.5px] ${isOverrun ? 'text-red-700' : 'text-blue-900 dark:text-blue-200'}`}>{fmtDZD(remainingToDistribute)}</p></div>
          <div className="bg-white/60 dark:bg-black/20 rounded-lg p-2"><p className="text-[12px] font-bold text-gray-600 dark:text-gray-300">نسبة التخصيص</p><p className="font-head font-black num text-[13.5px]" style={{ color: pctColor }}>{distributedPct}%</p></div>
        </div>
      )}
    </button>
  );
}

function AllocationSummaryPanel({ estimated, catering, revenueCollected, distributionBase, expenseDistributed, remainingToDistribute, distributedPct, isOverrun, hasManualPool }: any) {
  return (
    <div className="card p-4">
      <div className="flex flex-wrap items-center gap-5">
        <ProgressDonut pct={distributedPct} overrun={isOverrun} />
        <div className="flex-1 min-w-[260px] space-y-3">
          <div className="grid sm:grid-cols-2 gap-3">
            <div className="bg-green-50 border border-green-200 rounded-xl p-2.5 flex flex-col justify-center">
              <p className="text-[12px] font-bold text-green-800">مجموع الإيرادات المحصّلة</p>
              <p className="font-head font-black text-lg num text-green-900">{fmtDZD(revenueCollected)}</p>
<p className="text-[12px] font-bold text-green-800">المقدَّرة: {fmtDZD(estimated)}</p>
<p className="text-[12px] font-bold text-green-800">الباقي للتحصيل: {fmtDZD(Math.max(0, estimated - revenueCollected))}</p>
            </div>
            <TotalExpenseCreditCard distributionBase={distributionBase} expenseDistributed={expenseDistributed} remainingToDistribute={remainingToDistribute}
              distributedPct={distributedPct} isOverrun={isOverrun} hasManualPool={hasManualPool} />
          </div>
          <div>
            <p className="text-[12px] font-bold text-gray-600 mb-1">نسبة التخصيص</p>
<p className="text-[12px] font-bold mb-1">🍽️ الإطعام (مقيَّد، آلي): {fmtDZD(catering)}</p>
<p className="text-[12px] font-bold mb-1">المتاح للتوزيع اليدوي: {fmtDZD(Math.max(0, remainingToDistribute))}</p>
            <AllocationProgressBar pct={distributedPct} overrun={isOverrun} />
          </div>
          {isOverrun && <p className="text-[12px] font-bold text-red-700 flex items-center gap-1"><ShieldAlert size={14} /> تنبيه: مجموع اعتمادات النفقات المخصصة يتجاوز إجمالي اعتماد النفقات بمقدار {fmtDZD(-remainingToDistribute)}. كل تخصيص جديد يتجاوز هذا الإجمالي يُمنع تلقائياً إلا بتبرير موثّق (آلية تجاوز مسجَّلة في سجل الرقابة).</p>}
        </div>
      </div>
    </div>
  );
}

function CreditsAllocations({ ctx, openModalSignal, presetItem, clearPreset }: any) {
  const [tab, setTab] = useState<'expense' | 'monitor'>('expense');
  // Official 2019 budget-nomenclature order everywhere in this module: chapters by their
  // registered sort_order/code, items within each chapter by their registered sort_order/code —
  // never alphabetical, never by insertion date, never by amount (see sortItemsOfficialOrder).
  const revenueItemsRaw = ctx.items.filter((i: any) => ctx.chapters.find((c: any) => c.id === i.chapter_id)?.budget_type === 'revenue');
  const expenseItemsRaw = ctx.items.filter((i: any) => ctx.chapters.find((c: any) => c.id === i.chapter_id)?.budget_type === 'expense');
  const revenueItems = sortItemsOfficialOrder(revenueItemsRaw, ctx.chapters);
  const expenseItems = sortItemsOfficialOrder(expenseItemsRaw, ctx.chapters);
  const expenseChaptersOrdered = sortChaptersOfficialOrder(ctx.chapters.filter((c: any) => c.budget_type === 'expense'));
  // Per-باب toggle: one unified icon per chapter shows the total estimated credit by default;
  // clicking it reveals the second amount (collected for revenue / executed for expense) inline,
  // clicking again hides it — independent control per chapter, never shown automatically on load.
  const [openMonitorChapters, setOpenMonitorChapters] = useState<Record<number, boolean>>({});
  const toggleMonitorChapter = (id: number) => setOpenMonitorChapters(p => ({ ...p, [id]: !p[id] }));
  // Allocations table must follow the official باب/مادة order (not allocation_date) per the
  // explicit requirement for "قائمة التخصيصات المسجلة على مواد النفقات".
  const itemRankOf = (itemId: any) => { const idx = expenseItems.findIndex((i: any) => i.id === Number(itemId)); return idx === -1 ? Number.MAX_SAFE_INTEGER : idx; };
  const allocationsOrdered = [...ctx.allocations].sort((a: any, b: any) => itemRankOf(a.item_id) - itemRankOf(b.item_id));

  // --- مصدر موحَّد وحيد (lib/calc.ts: computeDistributionSummary) لكل أرقام التوزيع — تستعمله هذه
  // الشاشة ولوحة القيادة معاً حرفياً، فلا يمكن أن يختلف الرقم بين الشاشتين لنفس البيانات. ---
  const distSummary = distribution(ctx, revenueItems);
  const { revenueCollected, distributionBase, expenseDistributed, remainingToDistribute, distributedPct, isOverrun: isDistributionOverrun } = distSummary;
  const remainingPct = Math.round((100 - distributedPct) * 10) / 10;
  // الجزء ب (البند 4): إشعار toast عند اكتشاف تجاوز فعلي حقيقي (المخصَّص يتجاوز الإيرادات
  // المحصَّلة أو السقف اليدوي) — إضافياً إلى بطاقة التنبيه الدائمة والشريط الأحمر الوامض أدناه،
  // وليس بدلاً منهما. يُطلق مرة واحدة فقط عند تحوّل الحالة إلى true (لا عند كل إعادة رسم).
  useEffect(() => {
    if (isDistributionOverrun) ctx.notify('تنبيه: مجموع اعتمادات النفقات المخصصة يتجاوز إجمالي اعتماد النفقات المتاح');
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [isDistributionOverrun]);

  // --- Pool declaration (both tabs share this form shape) ---
  const [poolForm, setPoolForm] = useState<any>(null); const [poolErr, setPoolErr] = useState(''); const [poolBusy, setPoolBusy] = useState(false);
  const openPool = (budgetType: 'revenue' | 'expense_distribution') => {
    const existing = budgetType === 'revenue' ? ctx.revenuePool : ctx.expensePool;
    setPoolErr(''); setPoolForm({ budget_type: budgetType, total: existing ? formatAmountInput(fromCentimes(existing.total_centimes)) : '', notes: existing?.notes || '' });
  };
  const savePool = async () => {
    setPoolBusy(true); setPoolErr('');
    try {
      await api('/api/credit-declarations', { method: 'POST', body: JSON.stringify({ fiscal_year_id: ctx.year.id, budget_type: poolForm.budget_type, total_centimes: toCentimes(poolForm.total), notes: poolForm.notes }) });
      ctx.notify('تم تسجيل الاعتماد الإجمالي'); setPoolForm(null); await ctx.refresh();
    } catch (e: any) { setPoolErr(e.message); } finally { setPoolBusy(false); }
  };

  // --- Council meetings (اجتماع المجلس المختص) that unify the accounting date of a whole
  // distribution batch — council name auto-derived from institution type, never freely typed. ---
  const councilLabel = councilNameForType(ctx.activeInstitution?.type);
  const [meetingForm, setMeetingForm] = useState<any>(null); const [meetingErr, setMeetingErr] = useState(''); const [meetingBusy, setMeetingBusy] = useState(false);
  const openNewMeeting = () => { setMeetingErr(''); setMeetingForm({ meeting_date: todayStr(), notes: '', reason: '' }); };
  const openEditMeeting = (m: any) => { setMeetingErr(''); setMeetingForm({ id: m.id, meeting_date: m.meeting_date, notes: m.notes || '', reason: '' }); };
  const saveMeeting = async () => {
    setMeetingBusy(true); setMeetingErr('');
    try {
      if (meetingForm.id) {
        const out = await api('/api/council-meetings', { method: 'PUT', body: JSON.stringify({ id: meetingForm.id, meeting_date: meetingForm.meeting_date, notes: meetingForm.notes, reason: meetingForm.reason }) });
        ctx.notify(`تم تعديل تاريخ الاجتماع، وتحديث ${out.cascaded_count ?? 0} تخصيص مرتبط به تلقائياً`);
      } else {
        await api('/api/council-meetings', { method: 'POST', body: JSON.stringify({ fiscal_year_id: ctx.year.id, meeting_date: meetingForm.meeting_date, notes: meetingForm.notes }) });
        ctx.notify('تم تسجيل اجتماع جديد');
      }
      setMeetingForm(null); await ctx.refresh();
    } catch (e: any) { setMeetingErr(e.message); } finally { setMeetingBusy(false); }
  };

  // --- Expense fund allocation (fund_allocations table) ---
  // تصحيح جوهري بطلب صريح: «التخصيصات المسجَّلة على مواد النفقات» أصبحت قائمة تسجيل أصلي فقط —
  // لا تعديل ولا تصفير ولا إلغاء من هذه الواجهة بعد اليوم (أُزيلت الوظائف المرتبطة بها من الخادم
  // أيضاً في api/allocations.js). كل تخصيص جديد يُسجَّل لأول مرة عبر openAlloc/saveAlloc فقط.
  const [allocForm, setAllocForm] = useState<any>(null); const [allocErr, setAllocErr] = useState(''); const [allocBusy, setAllocBusy] = useState(false);
  const openAlloc = () => { setAllocErr(''); setAllocForm({ item_id: '', amount: '', meeting_id: '', allocation_date: todayStr(), notes: '', override: false, reason: '' }); };
  const lastSignal = useRef(openModalSignal);
  useEffect(() => {
    if (openModalSignal !== lastSignal.current) {
      lastSignal.current = openModalSignal;
      if (ctx.canWrite) openAlloc();
    }
  }, [openModalSignal]);
  useEffect(() => {
    if (presetItem && ctx.canWrite) {
      setAllocErr('');
      setAllocForm({ item_id: presetItem, amount: '', meeting_id: '', allocation_date: todayStr(), notes: '', override: false, reason: '' });
      clearPreset();
    }
  }, [presetItem]);
  const allocLinkedMeeting = allocForm?.meeting_id ? ctx.meetingById(allocForm.meeting_id) : null;
  const allocDateLocked = !!allocLinkedMeeting;
  // Live preview inside the modal: total already distributed to existing allocations, so the
  // ceiling check and numbers update the instant the user types the new amount.
  const allocAlreadyDistributedExcludingThis = ctx.allocations.filter((a: any) => a.status === 'active').reduce((s: number, a: any) => s + Number(a.amount_centimes || 0), 0);
  const allocPreviewAmount = allocForm ? toCentimes(allocForm.amount) : 0;
  const allocPreviewAfter = allocAlreadyDistributedExcludingThis + allocPreviewAmount;
  const allocWouldOverrun = distributionBase > 0 && allocPreviewAfter > distributionBase;
  const saveAlloc = async () => {
    setAllocBusy(true); setAllocErr('');
    try {
      const payload: any = { item_id: allocForm.item_id, amount_centimes: toCentimes(allocForm.amount), allocation_date: allocLinkedMeeting ? allocLinkedMeeting.meeting_date : allocForm.allocation_date, notes: allocForm.notes, override_pool: allocForm.override, reason: allocForm.reason };
      if (allocForm.meeting_id) payload.meeting_id = allocForm.meeting_id;
      await api('/api/allocations', { method: 'POST', body: JSON.stringify(payload) }); ctx.notify('تم تخصيص المبلغ للمادة لأول مرة');
      setAllocForm(null); await ctx.refresh();
    } catch (e: any) { setAllocErr(e.message); } finally { setAllocBusy(false); }
  };

  // البند 2: تصحيح مبلغ تخصيص مسجَّل (خطأ إدخال فقط، مثل عدد أصفار خاطئ) — لا تاريخ ولا ربط
  // اجتماع يتغيّران، ولا يُنشئ أي سجل جديد؛ عبر PUT /api/allocations المخصَّص حصراً لهذا الغرض.
  const [correctAlloc, setCorrectAlloc] = useState<any>(null);
  const [correctAmount, setCorrectAmount] = useState('');
  const [correctReason, setCorrectReason] = useState('');
  const [correctErr, setCorrectErr] = useState('');
  const [correctBusy, setCorrectBusy] = useState(false);
  const openCorrectAlloc = (a: any) => { setCorrectErr(''); setCorrectReason(''); setCorrectAmount(formatAmountInput(fromCentimes(a.amount_centimes))); setCorrectAlloc(a); };
  const correctItemStats = correctAlloc ? ctx.statsByItem.get(correctAlloc.item_id) : null;
  const saveCorrectAlloc = async () => {
    setCorrectErr('');
    const newAmountC = toCentimes(correctAmount);
    if (correctAmount.trim() && Number.isNaN(newAmountC)) { setCorrectErr('مبلغ غير صالح'); return; }
    if (!(newAmountC > 0)) { setCorrectErr('مبلغ غير صالح'); return; }
    if (correctReason.trim().length < 5) { setCorrectErr('سبب التصحيح إجباري، ويجب ألا يقل عن 5 أحرف'); return; }
    setCorrectBusy(true);
    try {
      await api('/api/allocations', { method: 'PUT', body: JSON.stringify({ id: correctAlloc.id, amount_centimes: newAmountC, reason: correctReason.trim() }) });
      ctx.notify('تم تصحيح مبلغ التخصيص');
      setCorrectAlloc(null); await ctx.refresh();
    } catch (e: any) { setCorrectErr(e.message); } finally { setCorrectBusy(false); }
  };

  // --- Monitoring drill-down ---
  const [detailItem, setDetailItem] = useState<any>(null);
  // تصفير السقف اليدوي للتوزيع (credit_declarations، وليس سجلات التخصيص نفسها) يبقى متاحاً —
  // إعداد عام منفصل تماماً عن قائمة التخصيصات المسجَّلة، وليس من بينها.
  const [zeroPoolConfirm, setZeroPoolConfirm] = useState(false);

  const exportAllocationsExcel = () => {
    const ws = XLSX.utils.aoa_to_sheet([['الباب', 'المادة', 'مصدر الإيراد', 'التاريخ', 'المبلغ المخصص', 'ملاحظات', 'الحالة'], ...allocationsOrdered.map((a: any) => { const rl = ctx.revenueLinkForAllocation(a.id); return [ctx.chName(a.chapter_id), ctx.itName(a.item_id), rl ? ctx.itName(rl.revenue_item_id) : '—', a.allocation_date, a.amount_centimes / 100, a.notes || '', a.status === 'cancelled' ? 'ملغى' : 'فعال']; })]);
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'التخصيصات'); XLSX.writeFile(wb, `توزيع-النفقات-${ctx.year.year}.xlsx`); ctx.notify('تم تصدير Excel');
  };
  const exportMonitorExcel = () => {
    const ws = XLSX.utils.aoa_to_sheet([['الباب', 'المادة', 'الاعتماد/المخصص', 'المنجز', 'المتبقي', 'الاستهلاك %', 'الحالة'], ...expenseItems.map((i: any) => { const s = ctx.statsByItem.get(i.id); const c = ctx.chapters.find((x: any) => x.id === i.chapter_id); return [`${c?.code} ${c?.title}`, `${i.code} ${i.title}`, s.governingCredit / 100, s.committed / 100, s.governingRemaining / 100, s.governingPct, STATUS_LABEL[s.status]]; })]);
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'متابعة الاعتمادات'); XLSX.writeFile(wb, `متابعة-الاعتمادات-${ctx.year.year}.xlsx`); ctx.notify('تم تصدير Excel');
  };

  return <div className="space-y-3">
    {/* قسم وظيفي واحد فقط: «تخصيص اعتمادات النفقات» — دون أي تكرار لعرض اعتمادات الإيرادات أو
        تفاصيل توزيعها (هذه موجودة أصلاً في قسم الإيرادات). إجمالي اعتماد النفقات يُستمَد تلقائياً
        من مجموع الإيرادات المحصَّلة (انظر distributionBase/revenueCollected أعلاه)، دون إعادة
        إدخالها أو توزيعها هنا — هذا القسم مخصَّص حصراً لتوزيع ذلك الإجمالي على أبواب ومواد النفقات. */}
    <div className="card p-3 no-print">
      <div className="flex bg-gray-100 rounded-xl p-1 flex-wrap">
        <button className={`px-3 py-2 rounded-lg font-bold text-sm ${tab === 'expense' ? 'bg-green-800 text-white' : ''}`} onClick={() => setTab('expense')}><Split size={14} className="inline" /> تخصيص اعتمادات النفقات</button>
        <button className={`px-3 py-2 rounded-lg font-bold text-sm ${tab === 'monitor' ? 'bg-green-800 text-white' : ''}`} onClick={() => setTab('monitor')}><Gauge size={14} className="inline" /> لوحة متابعة الاعتمادات</button>
      </div>
    </div>

    {tab === 'expense' && <div className="space-y-3">
      <AllocationSummaryPanel estimated={distSummary.estimated} catering={distSummary.catering} revenueCollected={revenueCollected} distributionBase={distributionBase} expenseDistributed={expenseDistributed}
        remainingToDistribute={remainingToDistribute} distributedPct={distributedPct}
        isOverrun={isDistributionOverrun} hasManualPool={!!ctx.expensePool && Number(ctx.expensePool.total_centimes) > 0} />

      <div className="card p-4 space-y-2">
        <div className="flex flex-wrap items-center gap-2">
          <h4 className="font-bold text-[13px]"><Gauge size={14} className="inline text-green-700" /> اجتماعات {councilLabel} — التاريخ الموحَّد لعمليات التوزيع</h4>
          {ctx.canWrite && <button className="btn-p text-[12px] ml-auto" onClick={openNewMeeting}><Plus size={13} className="inline" /> تسجيل اجتماع جديد</button>}
        </div>
        <p className="text-[12px] text-gray-500">تحديد نوع المؤسسة («ثانوية» أو «متوسطة») في «إدارة المؤسسات» يضبط تلقائياً اسم المجلس المختص المعتمد هنا.</p>
        {ctx.councilMeetings.length === 0 ? <p className="text-[12px] text-amber-700">لا اجتماعات مسجَّلة بعد. سجّل اجتماعاً لتوحيد تاريخ عمليات التوزيع المرتبطة به.</p> : (
          <table className="w-full text-[12.5px]"><thead><tr><th>تاريخ الاجتماع</th><th>المجلس</th><th>ملاحظات</th><th>عدد التخصيصات المرتبطة</th><th className="no-print">إجراءات</th></tr></thead><tbody>
            {ctx.councilMeetings.map((m: any) => {
              const linkedCount = ctx.allocationMeetingLinks.filter((l: any) => l.meeting_id === m.id).length;
              return <tr key={m.id}><td className="num font-bold">{m.meeting_date}</td><td>{m.council_name || councilLabel}</td><td>{m.notes || '—'}</td><td>{linkedCount}</td>
                <td className="no-print">{ctx.canWrite && <RowActionMenu ariaLabel="خيارات الاجتماع" items={[
                  { key: 'edit', label: 'تعديل التاريخ', icon: Pencil, onClick: () => openEditMeeting(m) },
                ]} />}</td></tr>;
            })}
          </tbody></table>
        )}
      </div>

      <div className="card p-4 space-y-2">
        <div className="flex flex-wrap items-center gap-2">
          <h4 className="font-bold text-[13px]">سقف يدوي اختياري للتوزيع (إن لم يُحدَّد، يُعتمد مجموع الإيرادات المحصَّلة تلقائياً كمرجع)</h4>
          <div className="flex gap-2 ml-auto">
            {ctx.canWrite && ctx.expensePool && Number(ctx.expensePool.total_centimes) > 0 && <button className="btn-s text-[12px] !text-red-700" onClick={() => setZeroPoolConfirm(true)}><RotateCcw size={13} className="inline" /> تصفير السقف</button>}
            {ctx.canWrite && <button className="btn-s text-[12px]" onClick={() => openPool('expense_distribution')}><Pencil size={13} className="inline" /> {ctx.expensePool ? 'تعديل السقف اليدوي' : 'تحديد سقف يدوي'}</button>}
          </div>
        </div>
        {ctx.expensePool && Number(ctx.expensePool.total_centimes) > 0 && <PoolBar label="السقف اليدوي المحدَّد" total={Number(ctx.expensePool.total_centimes)} distributed={expenseDistributed} colorClass="bg-purple-600" />}
        
      </div>

      <div className="card p-4 print-area overflow-x-auto">
        <div className="flex items-center justify-between mb-2 no-print"><h3 className="font-head font-extrabold">التخصيصات المسجَّلة على مواد النفقات</h3><div className="flex gap-2"><button className="btn-s text-[12px]" onClick={exportAllocationsExcel}><FileSpreadsheet size={14} className="inline" /> Excel</button><button className="btn-s text-[12px]" onClick={() => window.dispatchEvent(new Event('app-print'))}><Printer size={14} className="inline" /> طباعة</button></div></div>
        <p className="text-[12px] text-gray-500 mb-2 no-print">المرجع: إجمالي اعتماد النفقات <b className="num">{fmtDZD(distributionBase)}</b> • قائمة التخصيصات الأصلية المسجَّلة لأول مرة فقط — لا تعديل ولا تصفير ولا إلغاء من هذه الواجهة. «مصدر الإيراد» أدناه يظهر فقط لتخصيصات تاريخية قديمة مرتبطة بمادة إيراد محددة.</p>
        <table className="w-full text-[13px]"><thead><tr><th>التاريخ</th><th>مصدر الإيراد</th><th>الاجتماع</th><th>الباب</th><th>المادة</th><th>المبلغ المخصص</th><th>ملاحظات</th><th className="no-print">إجراءات</th></tr></thead><tbody>
          {allocationsOrdered.map((a: any) => {
            const mId = ctx.meetingIdForAllocation(a.id); const meeting = mId ? ctx.meetingById(mId) : null;
            const revLink = ctx.revenueLinkForAllocation(a.id);
            return <tr key={a.id}>
            <td className="num">{a.allocation_date}</td>
            <td>{revLink ? <span className="text-[12px] text-green-700 font-bold">{ctx.itName(revLink.revenue_item_id)}{revLink.reference ? <span className="block text-gray-500 font-normal">مرجع: {revLink.reference}</span> : null}</span> : <span className="text-[12px] text-gray-400">—</span>}</td>
            <td>{meeting ? <span className="text-[12px] text-purple-700 font-bold">{meeting.council_name}</span> : <span className="text-[12px] text-gray-400">بدون اجتماع</span>}</td><td>{ctx.chName(a.chapter_id)}</td><td className="font-bold">{ctx.itName(a.item_id)}</td><td className="num font-bold">{fmtDZD(a.amount_centimes)}</td>
            <td>{a.notes === AUTO_REF ? 'إدراج آلي — الإطعام' : a.notes || '—'}</td>
            {/* البند 2: «تعديل المبلغ» يظهر فقط لمن يملك صلاحية إنشاء التخصيصات (نفس شرط ctx.canWrite
                المعتمد في زر «تخصيص اعتمادات النفقات» وفي الخادم requireWriter)، وفقط على تخصيص
                فعّال — لا يظهر على تخصيص غير فعّال إن وُجد مستقبلاً. */}
            <td className="no-print">{ctx.canWrite && a.status === 'active' && <RowActionMenu ariaLabel="خيارات التخصيص" items={[{ key: 'correct', label: 'تعديل المبلغ', icon: Pencil, onClick: () => openCorrectAlloc(a) }]} />}</td>
            </tr>;
          })}
          {allocationsOrdered.length === 0 && <tr><td colSpan={8} className="text-center text-gray-400 py-4">لا تخصيصات بعد.</td></tr>}
        </tbody></table>
      </div>
    </div>}

    {tab === 'monitor' && <div className="space-y-3">
      <AllocationSummaryPanel estimated={distSummary.estimated} catering={distSummary.catering} revenueCollected={revenueCollected} distributionBase={distributionBase} expenseDistributed={expenseDistributed}
        remainingToDistribute={remainingToDistribute} distributedPct={distributedPct}
        isOverrun={isDistributionOverrun} hasManualPool={!!ctx.expensePool && Number(ctx.expensePool.total_centimes) > 0} />
      <div className="card p-4 print-area overflow-x-auto">
      <div className="flex items-center justify-between mb-2 no-print"><h3 className="font-head font-extrabold">لوحة متابعة اعتمادات النفقات — تفصيل حسب الباب والمادة</h3><div className="flex gap-2"><button className="btn-s" onClick={exportMonitorExcel}><FileSpreadsheet size={15} className="inline" /> Excel</button><button className="btn-s" onClick={() => window.dispatchEvent(new Event('app-print'))}><Printer size={15} className="inline" /> طباعة</button></div></div>
      <p className="text-[12px] text-gray-500 mb-2 no-print">أيقونة واحدة لكل باب: الاعتماد/المخصص الكلي ظاهر دائماً؛ اضغط عليها لإظهار المنفَّذ فعلياً، واضغط مجدداً لإخفائه.</p>
      <div className="space-y-2">
        {expenseChaptersOrdered.map((c: any) => {
          const chapterItems = expenseItems.filter((i: any) => i.chapter_id === c.id);
          if (chapterItems.length === 0) return null;
          const estTotal = chapterItems.reduce((s: number, i: any) => s + (ctx.statsByItem.get(i.id)?.governingCredit || 0), 0);
          const execTotal = chapterItems.reduce((s: number, i: any) => s + (ctx.statsByItem.get(i.id)?.committed || 0), 0);
          const remTotal = chapterItems.reduce((s: number, i: any) => s + (ctx.statsByItem.get(i.id)?.governingRemaining || 0), 0);
          const pctTotal = estTotal > 0 ? Math.round((execTotal / estTotal) * 1000) / 10 : 0;
          const isOpen = !!openMonitorChapters[c.id];
          return (
            <ChapterCard key={c.id} code={c.code} title={c.title} isRevenue={false} isActive={c.is_active}
              credit={estTotal} achieved={execTotal} achievedLabel="منفَّذ فعلياً" remaining={remTotal} pct={pctTotal}
              open={isOpen} onToggle={() => toggleMonitorChapter(c.id)}>
              {chapterItems.map((i: any) => { const s = ctx.statsByItem.get(i.id);
                return <ItemSubCard key={i.id} code={i.code} title={i.title} credit={s.governingCredit} achieved={s.committed} achievedLabel="منجز" remaining={s.governingRemaining} pct={s.governingPct}
                  statusBadge={<span className={`px-2 py-0.5 rounded-full text-[12px] font-bold shrink-0 ${STATUS_COLOR[s.status]}`}>{STATUS_LABEL[s.status]}</span>}
                  actions={<button className="btn-s !px-2 text-[12px]" onClick={() => setDetailItem(i)}>عرض العمليات</button>} />;
              })}
            </ChapterCard>
          );
        })}
        {expenseItems.length === 0 && <p className="text-center text-gray-400 py-4">لا مواد نفقات بعد.</p>}
      </div>
      </div>
    </div>}

    {poolForm && <Modal title={poolForm.budget_type === 'revenue' ? 'الإجمالي المقرر لاعتمادات الإيرادات' : 'الإجمالي المراد توزيعه على النفقات'} onClose={() => setPoolForm(null)}>
      <div className="space-y-3">
        <div><label className="lbl">المبلغ الإجمالي (دج) *</label><input className="inp num" inputMode="decimal" value={poolForm.total} onChange={e => handleAmountInputChange(e, v => setPoolForm({ ...poolForm, total: v }))} /></div>
        <div><label className="lbl">ملاحظات</label><input className="inp" value={poolForm.notes} onChange={e => setPoolForm({ ...poolForm, notes: e.target.value })} /></div>
        {poolErr && <p className="text-red-600 text-sm font-bold">{poolErr}</p>}
        <button className="btn-p w-full" disabled={poolBusy} onClick={savePool}>{poolBusy ? 'جارٍ الحفظ...' : 'حفظ'}</button>
      </div></Modal>}

    {allocForm && <Modal title="تخصيص اعتمادات النفقات — من مجموع الإيرادات المحصَّلة" onClose={() => setAllocForm(null)}>
      <div className="space-y-3">
        <ItemSelect ctx={ctx} budgetType="expense" label="المادة المستفيدة من التخصيص" value={allocForm.item_id} onChange={(v: number) => setAllocForm({ ...allocForm, item_id: v })} />
        <div><label className="lbl">الربط باجتماع {councilLabel} (اختياري — يُوحّد التاريخ)</label><select className="inp" value={allocForm.meeting_id} onChange={e => setAllocForm({ ...allocForm, meeting_id: e.target.value })}><option value="">بدون اجتماع — تاريخ حر لهذا التخصيص فقط</option>{ctx.councilMeetings.map((m: any) => <option key={m.id} value={m.id}>{m.meeting_date} — {m.council_name}</option>)}</select></div>
        <div className="grid grid-cols-2 gap-2">
          <div><label className="lbl">المبلغ المخصص (دج) *</label><input className="inp num" inputMode="decimal" value={allocForm.amount} onChange={e => handleAmountInputChange(e, v => setAllocForm({ ...allocForm, amount: v }))} /></div>
          <div><label className="lbl">التاريخ {allocLinkedMeeting ? '(موحّد بالاجتماع)' : '*'}</label><input className="inp" type="date" value={allocLinkedMeeting ? allocLinkedMeeting.meeting_date : allocForm.allocation_date} disabled={allocDateLocked} onChange={e => setAllocForm({ ...allocForm, allocation_date: e.target.value })} /></div>
        </div>
        <div><label className="lbl">ملاحظات</label><input className="inp" value={allocForm.notes} onChange={e => setAllocForm({ ...allocForm, notes: e.target.value })} /></div>
        {/* معاينة حيّة لأثر هذا التخصيص على سقف التوزيع قبل الحفظ — الجزء ب (البند 4): شريط أحمر
            وامض إضافي (بدل اللون الثابت فقط) عند محاولة تجاوز السقف، يحترم تلقائياً تفضيل تقليل
            الحركة، مع بطاقة التنبيه النصية الموجودة أصلاً. */}
        <div className={`rounded-xl p-2.5 text-[12.5px] border ${allocWouldOverrun ? 'diff-old' : 'bg-gray-50 border-gray-200 dark:bg-[#0f1e38] dark:border-[#24375c]'}`}>
          {allocWouldOverrun && <div className={`h-1.5 rounded-full mb-2 ${BUDGET_OVERRUN_BLINK_CLASS}`} />}
          إجمالي اعتماد النفقات <b className="num">{fmtDZD(distributionBase)}</b> • مخصَّص سابقاً <b className="num">{fmtDZD(allocAlreadyDistributedExcludingThis)}</b> • بعد هذا التخصيص <b className={`num ${allocWouldOverrun ? 'text-red-700 dark:text-red-400' : ''}`}>{fmtDZD(allocPreviewAfter)}</b>
          {allocWouldOverrun && <span className="block font-bold text-red-700 dark:text-red-400 mt-1"><ShieldAlert size={13} className="inline" /> يتجاوز إجمالي اعتماد النفقات بمقدار {fmtDZD(allocPreviewAfter - distributionBase)} — يتطلب تفعيل «تجاوز السقف» وكتابة مبرر.</span>}
        </div>
        {allocWouldOverrun && <label className="flex items-center gap-2 text-sm font-bold"><input type="checkbox" checked={allocForm.override} onChange={e => setAllocForm({ ...allocForm, override: e.target.checked })} /> تجاوز السقف الإجمالي للتوزيع (آلية موثّقة)</label>}
        {allocWouldOverrun && allocForm.override && <div><label className="lbl">سبب التجاوز *</label><input className="inp" value={allocForm.reason} onChange={e => setAllocForm({ ...allocForm, reason: e.target.value })} /></div>}
        {allocErr && <p className="text-red-600 text-sm font-bold whitespace-pre-line">{allocErr}</p>}
        <button className="btn-p w-full" disabled={allocBusy || (allocWouldOverrun && !allocForm.override)} onClick={saveAlloc}>{allocBusy ? 'جارٍ التنفيذ...' : 'تخصيص المبلغ'}</button>
      </div></Modal>}

    {zeroPoolConfirm && <ReasonModal title="تصفير السقف اليدوي للتوزيع إلى 0.00 دج (يعود المرجع التلقائي: الإيرادات المقدَّرة)" onClose={() => setZeroPoolConfirm(false)} onConfirm={async (reason: string) => { await api('/api/credit-declarations', { method: 'POST', body: JSON.stringify({ fiscal_year_id: ctx.year.id, budget_type: 'expense_distribution', total_centimes: 0, notes: ctx.expensePool?.notes || '', reason }) }); ctx.notify('تم تصفير السقف اليدوي؛ المرجع الآن مجموع الإيرادات المحصَّلة تلقائياً'); await ctx.refresh(); }} />}

    {/* البند 2: نافذة تصحيح مبلغ تخصيص مسجَّل — تحديث نفس السجل فقط (لا تاريخ، لا ربط اجتماع، لا
        سجل جديد)، مع عرض المبلغ الحالي والمنفَق على المادة والمتبقي غير الموزَّع في السقف قبل
        الحفظ، وسبب تصحيح إجباري يُحفظ في سجل التدقيق مع المبلغين القديم والجديد. */}
    {correctAlloc && <Modal title="تعديل مبلغ تخصيص مسجَّل" onClose={() => setCorrectAlloc(null)}>
      <div className="space-y-3">
        <div className="bg-gray-50 dark:bg-white/5 rounded-xl p-3 text-[12.5px] space-y-1">
          <p><b>{ctx.itName(correctAlloc.item_id)}</b> — {ctx.chName(correctAlloc.chapter_id)}</p>
          <p>المبلغ الحالي: <b className="num">{fmtDZD(correctAlloc.amount_centimes)}</b> • التاريخ: <span className="num">{correctAlloc.allocation_date}</span> (لا يتغيّر)</p>
        </div>
        <div><label className="lbl">المبلغ الجديد (دج) *</label><input className="inp num" inputMode="decimal" value={correctAmount} onChange={e => handleAmountInputChange(e, setCorrectAmount)} /></div>
        {correctItemStats && (
          <p className="text-[12px] text-gray-600 dark:text-gray-300">المنفق فعلياً على هذه المادة: <b className="num">{fmtDZD(correctItemStats.committed)}</b> • المتبقي غير الموزَّع في السقف الإجمالي حالياً: <b className="num">{fmtDZD(Math.max(0, remainingToDistribute))}</b></p>
        )}
        <div><label className="lbl">سبب التصحيح * (5 أحرف على الأقل، يُحفظ في سجل التدقيق مع المبلغ القديم)</label><textarea className="inp" rows={2} value={correctReason} onChange={e => setCorrectReason(e.target.value)} placeholder="مثال: خطأ في عدد الأصفار عند الإدخال الأول..." /></div>
        {correctErr && <p className="text-red-600 text-sm font-bold whitespace-pre-line">{correctErr}</p>}
        <button className="btn-p w-full" disabled={correctBusy} onClick={saveCorrectAlloc}>{correctBusy ? 'جارٍ الحفظ...' : 'حفظ التصحيح'}</button>
      </div>
    </Modal>}

    {meetingForm && <Modal title={meetingForm.id ? `تعديل تاريخ اجتماع ${councilLabel}` : `تسجيل اجتماع ${councilLabel} جديد`} onClose={() => setMeetingForm(null)}>
      <div className="space-y-3">
        <div className="bg-green-50 border border-green-200 rounded-xl p-2.5 text-[12.5px]">اسم المجلس المختص لهذه المؤسسة: <b>{councilLabel}</b> (مستمد تلقائياً من نوع المؤسسة المسجَّل في «إدارة المؤسسات»)</div>
        <div><label className="lbl">تاريخ الاجتماع *</label><input className="inp" type="date" value={meetingForm.meeting_date} onChange={e => setMeetingForm({ ...meetingForm, meeting_date: e.target.value })} /></div>
        <div><label className="lbl">ملاحظات</label><input className="inp" value={meetingForm.notes} onChange={e => setMeetingForm({ ...meetingForm, notes: e.target.value })} /></div>
        {meetingForm.id && <div><label className="lbl">سبب تعديل التاريخ *</label><input className="inp" value={meetingForm.reason} onChange={e => setMeetingForm({ ...meetingForm, reason: e.target.value })} placeholder="سيُطبَّق على كل التخصيصات المرتبطة بهذا الاجتماع تلقائياً" /></div>}
        {meetingErr && <p className="text-red-600 text-sm font-bold">{meetingErr}</p>}
        <button className="btn-p w-full" disabled={meetingBusy || (meetingForm.id && !meetingForm.reason)} onClick={saveMeeting}>{meetingBusy ? 'جارٍ الحفظ...' : meetingForm.id ? 'حفظ وتحديث كل التخصيصات المرتبطة' : 'تسجيل الاجتماع'}</button>
      </div></Modal>}

    {detailItem && <Modal wide title={`العمليات المرتبطة بالمادة — ${ltrCode(detailItem.code)} — ${detailItem.title}`} onClose={() => setDetailItem(null)}>
      <div className="space-y-4">
        <div><h4 className="font-bold mb-1">النفقات</h4><table className="w-full text-[12.5px]"><thead><tr><th>التاريخ</th><th>الموضوع</th><th>المبلغ</th><th>الحالة</th></tr></thead><tbody>
          {ctx.expenses.filter((e: any) => e.item_id === detailItem.id).map((e: any) => <tr key={e.id}><td className="num">{e.expense_date}</td><td>{e.subject}</td><td className="num">{fmtDZD(e.amount_centimes)}</td><td>{e.status === 'cancelled' ? 'ملغاة' : 'فعالة'}</td></tr>)}
          {ctx.expenses.filter((e: any) => e.item_id === detailItem.id).length === 0 && <tr><td colSpan={4} className="text-center text-gray-400 py-2">لا نفقات.</td></tr>}
        </tbody></table></div>
        <div><h4 className="font-bold mb-1">التخصيصات</h4><table className="w-full text-[12.5px]"><thead><tr><th>التاريخ</th><th>المبلغ</th><th>ملاحظات</th><th>الحالة</th></tr></thead><tbody>
          {ctx.allocations.filter((a: any) => a.item_id === detailItem.id).map((a: any) => <tr key={a.id}><td className="num">{a.allocation_date}</td><td className="num">{fmtDZD(a.amount_centimes)}</td><td>{a.notes === AUTO_REF ? 'إدراج آلي — الإطعام' : a.notes || '—'}</td><td>{a.status === 'cancelled' ? 'ملغى' : 'فعال'}</td></tr>)}
          {ctx.allocations.filter((a: any) => a.item_id === detailItem.id).length === 0 && <tr><td colSpan={4} className="text-center text-gray-400 py-2">لا تخصيصات.</td></tr>}
        </tbody></table></div>
        <div><h4 className="font-bold mb-1">التحويلات (وارد/صادر)</h4><table className="w-full text-[12.5px]"><thead><tr><th>التاريخ</th><th>النوع</th><th>الاتجاه</th><th>المبلغ</th><th>الحالة</th></tr></thead><tbody>
          {ctx.transfers.filter((t: any) => t.from_item_id === detailItem.id || t.to_item_id === detailItem.id).map((t: any) => <tr key={t.id}><td className="num">{t.transfer_date}</td><td>{t.transfer_type === 'internal' ? 'داخلي' : 'بين الأبواب'}</td><td>{t.to_item_id === detailItem.id ? 'وارد' : 'صادر'}</td><td className="num">{fmtDZD(t.amount_centimes)}</td><td>{t.status === 'cancelled' ? 'ملغى' : 'فعال'}</td></tr>)}
          {ctx.transfers.filter((t: any) => t.from_item_id === detailItem.id || t.to_item_id === detailItem.id).length === 0 && <tr><td colSpan={5} className="text-center text-gray-400 py-2">لا تحويلات.</td></tr>}
        </tbody></table></div>
      </div>
    </Modal>}
  </div>;
}

function Years({ ctx, setYearId, openModalSignal }: any) {
  const [form, setForm] = useState<any>(null); const [err, setErr] = useState(''); const [busy, setBusy] = useState(false);
  const [pupils, setPupils] = useState<any>(pupilData());
  const loadPupils = async (id: any) => setPupils(pupilData(id ? await localDb.getSetting<any>(`revenue_basis:${id}`) : null));
  const startForm = () => {
    const source: any = ctx.year || ctx.state.years[0];
    setForm({ year: source ? Number(source.year) + 1 : new Date().getFullYear(), label: '', sourceYearId: source?.id || '', withDefaults: !source });
    loadPupils(source?.id);
  };
  useEffect(() => {
    if (openModalSignal && ctx.canWrite) {
      setErr('');
      startForm();
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [openModalSignal]);
  const save = async () => { setBusy(true); setErr(''); try { const y = await api('/api/years', { method: 'POST', body: JSON.stringify(form) }); await localDb.setSetting(`revenue_basis:${y.id}`, pupils); try { await applyCatering(Number(y.id), pupils); } catch (x: any) { ctx.notify('أُنشئت السنة دون إدراج الإطعام: ' + x.message); } ctx.notify('أُنشئت السنة المالية' + (form.sourceYearId ? ' مع استنساخ التصنيف' : '')); setForm(null); await ctx.refresh(); setYearId(y.id); } catch (e: any) { setErr(e.message); } finally { setBusy(false); } };
  const exportYear = async (id: number, label: string) => { const data = await api(`/api/backup?year_id=${id}`); const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([JSON.stringify(data, null, 2)], { type: 'application/json' })); a.download = `سنة-${label}.json`; a.click(); ctx.notify('تم تصدير بيانات السنة منفصلة'); };
  return <div className="space-y-3">
    
    <div className="grid md:grid-cols-2 xl:grid-cols-3 gap-3">
      {ctx.state.years.map((y: any) => <div key={y.id} className="card p-4">
        <div className="flex items-start justify-between"><div><h3 className="font-head font-black text-lg">{y.label}</h3><p className="text-[13px] text-gray-500">{y.status === 'archived' ? 'مؤرشفة' : 'نشطة'}{y.is_default ? ' • الافتراضية' : ''} • {ctx.state.chapters.filter((c: any) => c.fiscal_year_id === y.id).length} باباً • {ctx.state.items.filter((i: any) => i.fiscal_year_id === y.id).length} مادة</p></div>
        <span className="font-head font-black text-2xl text-green-800">{y.year}</span></div>
        <div className="flex flex-wrap items-center gap-1 mt-3 no-print">
          <button className="btn-s text-[12px]" onClick={() => setYearId(y.id)}>فتح السنة</button>
          {(() => {
            // المرحلة 2 — البند 2: تجميع إجراءات الإدارة الثانوية (تصدير، جعلها افتراضية، أرشفة)
            // في قائمة ⋮ واحدة بدل أزرار متفرقة — نفس الدوال والشروط الحالية بالضبط. «فتح السنة»
            // تبقى ظاهرة مباشرة لأنها الإجراء الأكثر استعمالاً (تنقّل لا إدارة).
            const actionItems: any[] = [{ key: 'export', label: 'تصديرها', icon: Download, onClick: () => exportYear(y.id, y.label) }];
            if (ctx.canWrite) {
              actionItems.push({ key: 'default', label: 'جعلها افتراضية', icon: Check, onClick: async () => { await api('/api/years', { method: 'PUT', body: JSON.stringify({ id: y.id, is_default: true }) }); ctx.notify('أصبحت افتراضية'); ctx.refresh(); } });
              actionItems.push({ key: 'archive', label: y.status === 'archived' ? 'إلغاء الأرشفة' : 'أرشفة', icon: DatabaseBackup, onClick: async () => { await api('/api/years', { method: 'PUT', body: JSON.stringify({ id: y.id, status: y.status === 'archived' ? 'active' : 'archived' }) }); ctx.refresh(); } });
            }
            return <RowActionMenu ariaLabel="خيارات السنة المالية" items={actionItems} />;
          })()}
        </div></div>)}
    </div>
    <p className="text-[13px] text-gray-500">بيانات كل سنة مستقلة تماماً. استنساخ التصنيف ينسخ الأبواب والمواد والاعتمادات الأصلية فقط، دون العمليات، وتعديله في السنة الجديدة لا يمسّ السنوات الماضية.</p>
    {form && <Modal title="سنة مالية جديدة" onClose={() => setForm(null)}><div className="space-y-3">
      <div className="grid grid-cols-2 gap-2"><div><label className="lbl">السنة *</label><input className="inp" type="number" value={form.year} onChange={e => setForm({ ...form, year: Number(e.target.value), label: form.label || `السنة المالية ${e.target.value}` })} /></div>
      <div><label className="lbl">التسمية</label><input className="inp" value={form.label} onChange={e => setForm({ ...form, label: e.target.value })} placeholder={`السنة المالية ${form.year}`} /></div></div>
      <div><label className="lbl">استنساخ التصنيف من سنة سابقة</label><select className="inp" value={form.sourceYearId} onChange={e => { const id = e.target.value ? Number(e.target.value) : ''; setForm({ ...form, sourceYearId: id, withDefaults: false }); loadPupils(id); }}><option value="">— بدون استنساخ —</option>{ctx.state.years.map((y: any) => <option key={y.id} value={y.id}>{y.label}</option>)}</select></div>
      {!form.sourceYearId && <label className="flex items-center gap-2 text-sm font-bold"><input type="checkbox" checked={form.withDefaults} onChange={e => setForm({ ...form, withDefaults: e.target.checked })} /> إنشاء 13 باب إيرادات + 16 باب نفقات فارغة التسمية (قابلة للتعديل)</label>}
      <PupilFields data={pupils} onChange={setPupils} />
      <button type="button" className="btn-s w-full" onClick={() => setPupils({ ...pupils, counts: { ...ZERO_COUNTS } })}>تصفير الأعداد</button>
      {err && <p className="text-red-600 text-sm font-bold">{err}</p>}
      <button className="btn-p w-full" disabled={busy} onClick={save}>{busy ? 'جارٍ الإنشاء...' : 'إنشاء السنة'}</button>
    </div></Modal>}
  </div>;
}

const REPORTS: [string, string][] = [
  ['credits', 'الاعتمادات حسب الباب والمادة'], ['revenues', 'كشف الإيرادات'], ['expenses', 'كشف النفقات'],
  ['transfers', 'التحويلات بنوعيها'], ['overall', 'الوضعية الإجمالية'], ['commitments', 'الالتزامات'],
  ['payments', 'المدفوعات'], ['balances', 'الأرصدة'], ['period', 'العمليات حسب الفترة'], ['changes', 'سجل التعديلات والإلغاءات'],
];

function Reports({ ctx }: any) {
  const [kind, setKind] = useState('credits'); const [from, setFrom] = useState(''); const [to, setTo] = useState(''); const [q, setQ] = useState(''); const [typeF, setTypeF] = useState('');
  const build = (): { headers: string[]; rows: any[][]; totals?: string } => {
    const inPeriod = (d: string) => (!from || d >= from) && (!to || d <= to);
    if (kind === 'credits' || kind === 'balances') {
      const rows: any[][] = [];
      for (const c of ctx.chapters.filter((c: any) => !typeF || c.budget_type === typeF)) for (const i of ctx.items.filter((i: any) => i.chapter_id === c.id)) {
        const s = ctx.statsByItem.get(i.id);
        if (q && !`${c.code} ${c.title} ${i.code} ${i.title}`.includes(q)) continue;
        // تصحيح عرض لمواد النفقات فقط: governingCredit/governingRemaining/governingPct (المخصَّص
        // فعلياً إن وُجد تخصيص، وإلا الاعتماد الخام كما كان) بدل finalCredit/remaining/consumptionPct
        // — مواد الإيرادات تبقى تماماً كما كانت دون أي تغيير.
        const isRev = c.budget_type === 'revenue';
        rows.push([isRev ? 'إيرادات' : 'نفقات', `${c.code} — ${c.title}`, `${i.code} — ${i.title}`, s.initial / 100, s.transferIn / 100, s.transferOut / 100, (isRev ? s.finalCredit : s.governingCredit) / 100, (isRev ? s.collected : s.committed) / 100, s.paid / 100, (isRev ? s.remainingToCollect : s.governingRemaining) / 100, `${isRev ? s.consumptionPct : s.governingPct}%`]);
      }
      return { headers: ['النوع', 'الباب', 'المادة', 'أصلي', 'وارد', 'صادر', 'نهائي', 'محصّل/ملتزم', 'مدفوع', 'متبقي', 'استهلاك'], rows };
    }
    if (kind === 'revenues') {
      const rows = ctx.revenues.filter((r: any) => inPeriod(r.operation_date) && (!q || `${ctx.itName(r.item_id)} ${r.reference} ${r.notes}`.toLowerCase().includes(q.toLowerCase())))
        .map((r: any) => [r.operation_date, ctx.chName(r.chapter_id), ctx.itName(r.item_id), r.operation_type === 'estimate' ? 'تقدير' : 'تحصيل', r.amount_centimes / 100, r.reference || '', r.status === 'cancelled' ? 'ملغاة' : 'فعالة', r.created_by || '']);
      return { headers: ['التاريخ', 'الباب', 'المادة', 'النوع', 'المبلغ (دج)', 'المرجع', 'الحالة', 'المستخدم'], rows };
    }
    if (kind === 'expenses' || kind === 'commitments' || kind === 'payments') {
      const rows = ctx.expenses.filter((e: any) => inPeriod(e.expense_date) && (!q || `${e.subject} ${e.beneficiary} ${e.document_ref}`.toLowerCase().includes(q.toLowerCase())))
        .filter((e: any) => kind === 'expenses' ? true : kind === 'commitments' ? (Number(e.committed_centimes) > 0) : (Number(e.paid_centimes) > 0))
        .map((e: any) => [e.expense_date, e.subject, e.beneficiary || '', ctx.itName(e.item_id), e.amount_centimes / 100, e.committed_centimes / 100, e.liquidated_centimes / 100, e.mandated_centimes / 100, e.paid_centimes / 100, STAGE_LABEL[e.stage] || e.stage, e.document_ref || '', e.status === 'cancelled' ? 'ملغاة' : 'فعالة']);
      return { headers: ['التاريخ الفعلي', 'الموضوع', 'المورد/المستفيد', 'المادة', 'المبلغ', 'ملتزم', 'مصفّى', 'مأمور', 'مدفوع', 'المرحلة', 'المرجع', 'الحالة'], rows };
    }
    if (kind === 'transfers') {
      const rows = ctx.transfers.filter((t: any) => inPeriod(t.transfer_date)).map((t: any) => [t.transfer_date, t.transfer_type === 'internal' ? 'داخلي' : 'بين الأبواب', ctx.itName(t.from_item_id), ctx.itName(t.to_item_id), t.amount_centimes / 100, t.license_number || '—', t.status === 'cancelled' ? 'ملغى' : 'فعال', t.created_by || '']);
      return { headers: ['التاريخ', 'النوع', 'من', 'إلى', 'المبلغ (دج)', 'رقم الترخيص', 'الحالة', 'المستخدم'], rows };
    }
    if (kind === 'overall') {
      const rows = ctx.chapters.filter((c: any) => !typeF || c.budget_type === typeF).map((c: any) => {
        const s = sumStats(ctx.items.filter((i: any) => i.chapter_id === c.id).map((i: any) => ctx.statsByItem.get(i.id)));
        // تصحيح عرض لأبواب النفقات فقط: governingCredit/governingRemaining/governingPct بدل
        // finalCredit/remaining/consumptionPct — أبواب الإيرادات تبقى دون أي تغيير.
        const isRev = c.budget_type === 'revenue';
        return [isRev ? 'إيرادات' : 'نفقات', `${c.code} — ${c.title}`, (isRev ? s.finalCredit : s.governingCredit) / 100, s.collected / 100, s.committed / 100, s.paid / 100, (isRev ? s.remainingToCollect : s.governingRemaining) / 100, `${isRev ? s.consumptionPct : s.governingPct}%`];
      });
      return { headers: ['النوع', 'الباب', 'اعتماد نهائي', 'محصّل', 'ملتزم', 'مدفوع', 'متبقي', 'استهلاك'], rows };
    }
    if (kind === 'changes') {
      const rows = (ctx.state.audit || []).filter((a: any) => ['update', 'cancel', 'reverse_paid', 'reverse_cancel'].includes(a.action) && a.fiscal_year_id === ctx.year.id)
        .map((a: any) => [fmtDateTime(a.created_at), ENTITY_LABEL[a.entity_type] || a.entity_type, a.entity_id, a.action, a.user_email, a.reason || '']);
      return { headers: ['التاريخ/الوقت', 'العنصر', 'الرقم', 'الإجراء', 'المستخدم', 'السبب'], rows };
    }
    // period
    const rows: any[][] = [];
    for (const r of ctx.revenues.filter((r: any) => inPeriod(r.operation_date))) rows.push([r.operation_date, 'إيراد/' + (r.operation_type === 'estimate' ? 'تقدير' : 'تحصيل'), ctx.itName(r.item_id), r.amount_centimes / 100, r.reference || '', r.status]);
    for (const e of ctx.expenses.filter((e: any) => inPeriod(e.expense_date))) rows.push([e.expense_date, 'نفقة', e.subject, e.amount_centimes / 100, e.document_ref || '', e.status]);
    for (const t of ctx.transfers.filter((t: any) => inPeriod(t.transfer_date))) rows.push([t.transfer_date, 'تحويل/' + (t.transfer_type === 'internal' ? 'داخلي' : 'بين الأبواب'), `${ctx.itName(t.from_item_id)} ← ${ctx.itName(t.to_item_id)}`, t.amount_centimes / 100, t.license_number || '', t.status]);
    rows.sort((a, b) => String(a[0]).localeCompare(String(b[0])));
    return { headers: ['التاريخ', 'نوع العملية', 'البيان', 'المبلغ (دج)', 'المرجع', 'الحالة'], rows };
  };
  const rep = useMemo(build, [kind, from, to, q, typeF, ctx.state, ctx.year]);
  const excel = () => { const ws = XLSX.utils.aoa_to_sheet([rep.headers, ...rep.rows]); const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'تقرير'); XLSX.writeFile(wb, `${REPORTS.find(r => r[0] === kind)?.[1]}-${ctx.year.year}.xlsx`); ctx.notify('تم تصدير Excel'); };
  return <div className="space-y-3">
    <div className="card p-3 no-print space-y-2">
      <div className="flex flex-wrap gap-1.5">{REPORTS.map(([k, label]) => <button key={k} onClick={() => setKind(k)} className={`px-3 py-1.5 rounded-full text-[13px] font-bold ${kind === k ? 'bg-green-800 text-white' : 'bg-gray-100'}`}>{label}</button>)}</div>
      <div className="flex flex-wrap gap-2 items-center">
        <div className="flex items-center gap-1 border rounded-xl px-2"><Search size={15} className="text-gray-400" /><input className="py-2 outline-none" placeholder="بحث/تصفية..." value={q} onChange={e => setQ(e.target.value)} /></div>
        <select className="inp fw-auto" value={typeF} onChange={e => setTypeF(e.target.value)}><option value="">إيرادات + نفقات</option><option value="revenue">إيرادات فقط</option><option value="expense">نفقات فقط</option></select>
        <input className="inp fw-auto" type="date" value={from} onChange={e => setFrom(e.target.value)} /><input className="inp fw-auto" type="date" value={to} onChange={e => setTo(e.target.value)} />
        <div className="flex gap-2 ml-auto"><button className="btn-s" onClick={excel}><FileSpreadsheet size={15} className="inline" /> Excel</button><button className="btn-p" onClick={() => window.dispatchEvent(new Event('app-print'))}><Printer size={15} className="inline" /> طباعة / PDF</button></div>
      </div>
    </div>
    <div className="card p-4 print-area">
      <div className="text-center mb-3">
        <p className="font-bold text-sm">الجمهورية الجزائرية الديمقراطية الشعبية — وزارة التربية الوطنية</p>
        <p className="text-sm">{ctx.activeInstitution?.name || ctx.settings.institution}{(ctx.activeInstitution?.wilaya || ctx.settings.wilaya) ? ` — ${ctx.activeInstitution?.wilaya || ctx.settings.wilaya}` : ''}</p>
        <h3 className="font-head font-black text-lg mt-1">{REPORTS.find(r => r[0] === kind)?.[1]} — {ctx.year.label}</h3>
        <p className="text-[12px] text-gray-500">{from || to ? `الفترة: ${from || '...'} إلى ${to || '...'}` : 'كل الفترة'} • أُنتج بتاريخ {new Date().toLocaleString('fr-DZ')} • المبالغ بالدينار الجزائري</p>
      </div>
      <div className="overflow-x-auto"><table className="w-full text-[12.5px]"><thead><tr>{rep.headers.map(h => <th key={h}>{h}</th>)}</tr></thead><tbody>
        {rep.rows.map((r, i) => <tr key={i}>{r.map((c, j) => <td key={j} className={typeof c === 'number' ? 'num' : ''}>{typeof c === 'number' ? c.toLocaleString('fr-DZ', { minimumFractionDigits: 2 }) : String(c ?? '')}</td>)}</tr>)}
        {rep.rows.length === 0 && <tr><td colSpan={rep.headers.length} className="text-center text-gray-400 py-6">لا بيانات مطابقة للتصفية.</td></tr>}
      </tbody></table></div>
      <p className="text-[12px] text-gray-400 mt-3">وثيقة مساعدة مستخرجة آلياً من عمليات التطبيق — تخضع للمراجعة والتوقيع وفق التنظيم المعمول به.</p>
    </div>
  </div>;
}

function Audit({ ctx }: any) {
  const [q, setQ] = useState(''); const [typeF, setTypeF] = useState(''); const [sel, setSel] = useState<any>(null);
  const list = (ctx.state.audit || []).filter((a: any) => (!typeF || a.entity_type === typeF) && (!q || `${a.user_email} ${a.action} ${a.reason} ${a.entity_id}`.toLowerCase().includes(q.toLowerCase())));
  // سجل التصحيحات الداخلي (correction_log): مخفي تماماً عن الاستعمال العادي ولا يُحمَّل إطلاقاً
  // عند فتح هذه الصفحة — لا يُستدعى إلا عند ضغط المدير صراحةً على الزر أدناه (قسم إداري مستقل
  // بصلاحية مدير فقط)، ويُجلب من نقطة نهاية منفصلة تماماً عن /api/state التي يقرأ منها كل
  // التطبيق العادي، فلا يظهر لأي مستخدم آخر ولا يُحتسب ضمن أي إحصائية أو تقرير.
  const [showCorrections, setShowCorrections] = useState(false);
  const [corrections, setCorrections] = useState<any[]>([]);
  const [corrLoading, setCorrLoading] = useState(false);
  const [corrSel, setCorrSel] = useState<any>(null);
  const loadCorrections = async () => {
    if (showCorrections) { setShowCorrections(false); return; }
    setCorrLoading(true);
    try { const data = await api('/api/correction-log'); setCorrections(data); setShowCorrections(true); }
    catch (e: any) { ctx.notify('تعذّر تحميل سجل التصحيحات: ' + e.message); }
    finally { setCorrLoading(false); }
  };
  return <div className="space-y-3">
    <div className="card p-3 flex flex-wrap gap-2 no-print">
      <div className="flex items-center gap-1 border rounded-xl px-2"><Search size={15} className="text-gray-400" /><input className="py-2 outline-none" placeholder="بحث بالمستخدم/السبب/الإجراء..." value={q} onChange={e => setQ(e.target.value)} /></div>
      <select className="inp fw-auto" value={typeF} onChange={e => setTypeF(e.target.value)}><option value="">كل العناصر</option>{Object.entries(ENTITY_LABEL).map(([k, v]) => <option key={k} value={k}>{v}</option>)}</select>
      <button className="btn-s ml-auto" onClick={() => window.dispatchEvent(new Event('app-print'))}><Printer size={15} className="inline" /> طباعة</button>
    </div>
    <div className="card p-4 print-area overflow-x-auto"><table className="w-full text-[12.5px]"><thead><tr><th>التاريخ/الوقت</th><th>العنصر</th><th>الإجراء</th><th>المستخدم</th><th>السبب</th><th className="no-print">التفاصيل</th></tr></thead><tbody>
      {list.map((a: any) => <tr key={a.id}><td className="num">{fmtDateTime(a.created_at)}</td><td>{ENTITY_LABEL[a.entity_type] || a.entity_type} #{a.entity_id ?? '—'}</td><td className="font-bold">{a.action}</td><td>{a.user_email}</td><td>{a.reason || '—'}</td>
      <td className="no-print"><button className="btn-s !px-2 text-[12px]" onClick={() => setSel(a)}>قيم سابقة/جديدة</button></td></tr>)}
      {list.length === 0 && <tr><td colSpan={6} className="text-center text-gray-400 py-6">لا سجلات.</td></tr>}
    </tbody></table></div>
    {sel && <Modal wide title={`تفاصيل سجل التدقيق #${sel.id}`} onClose={() => setSel(null)}>
      <p className="text-sm mb-2">{ENTITY_LABEL[sel.entity_type]} #{sel.entity_id} • {sel.action} • {sel.user_email} • {fmtDateTime(sel.created_at)}{sel.reason ? ` • السبب: ${sel.reason}` : ''}</p>
      <div className="grid md:grid-cols-2 gap-2 text-[12px]">
        <div><p className="font-bold mb-1">القيمة السابقة</p><pre className="diff-old rounded-xl p-2 overflow-auto whitespace-pre-wrap" style={{ direction: 'ltr', textAlign: 'left' }}>{sel.old_value || '—'}</pre></div>
        <div><p className="font-bold mb-1">القيمة الجديدة</p><pre className="diff-new rounded-xl p-2 overflow-auto whitespace-pre-wrap" style={{ direction: 'ltr', textAlign: 'left' }}>{sel.new_value || '—'}</pre></div>
      </div></Modal>}

    {/* قسم إداري مستقل بصلاحية مدير فقط: سجل التصحيحات الداخلي غير الظاهر (تعديل/تصفير نفقة على
        نفس سجلها دون عملية مالية جديدة) — مخفي افتراضياً، لا يُحمَّل إلا بضغط صريح من المدير. */}
    {ctx.isAdmin && (
      <div className="card p-3 no-print border-2 border-dashed border-amber-300 dark:border-amber-700">
        <button type="button" className="btn-s text-[12.5px] flex items-center gap-1.5" onClick={loadCorrections} disabled={corrLoading}>
          <ShieldAlert size={14} className="text-amber-600" /> {corrLoading ? 'جارٍ التحميل...' : showCorrections ? 'إخفاء سجل التصحيحات الداخلي' : 'عرض سجل التصحيحات الداخلي (صلاحية مدير فقط)'}
        </button>
        <p className="text-[12px] text-gray-500 mt-1.5">يوثّق تلقائياً كل تعديل أو تصفير لنفقة مسجَّلة سابقاً على نفس سجلها (دون إنشاء عملية مالية جديدة) — محفوظ دائماً، ومخفي عن الاستعمال العادي وسجل العمليات أعلاه.</p>
        {showCorrections && (
          <div className="overflow-x-auto mt-3"><table className="w-full text-[12px]"><thead><tr><th>التاريخ/الوقت</th><th>العنصر</th><th>النوع</th><th>المستخدم</th><th>السبب</th><th>التفاصيل</th></tr></thead><tbody>
            {corrections.map((c: any) => <tr key={c.id}><td className="num">{fmtDateTime(c.created_at)}</td><td>{ENTITY_LABEL[c.entity_type] || c.entity_type} #{c.entity_id ?? '—'}</td><td className="font-bold">{c.action === 'zero' ? 'تصفير' : 'تعديل/تصحيح'}</td><td>{c.user_email}</td><td>{c.reason || '—'}</td>
              <td><button className="btn-s !px-2 text-[12px]" onClick={() => setCorrSel(c)}>قيم سابقة/جديدة</button></td></tr>)}
            {corrections.length === 0 && <tr><td colSpan={6} className="text-center text-gray-400 py-4">لا سجلات تصحيح محفوظة.</td></tr>}
          </tbody></table></div>
        )}
      </div>
    )}
    {corrSel && <Modal wide title={`تفاصيل تصحيح داخلي #${corrSel.id}`} onClose={() => setCorrSel(null)}>
      <p className="text-sm mb-2">{ENTITY_LABEL[corrSel.entity_type]} #{corrSel.entity_id} • {corrSel.action === 'zero' ? 'تصفير' : 'تعديل/تصحيح'} • {corrSel.user_email} • {fmtDateTime(corrSel.created_at)}{corrSel.reason ? ` • السبب: ${corrSel.reason}` : ''}</p>
      <div className="grid md:grid-cols-2 gap-2 text-[12px]">
        <div><p className="font-bold mb-1">القيمة السابقة</p><pre className="diff-old rounded-xl p-2 overflow-auto whitespace-pre-wrap" style={{ direction: 'ltr', textAlign: 'left' }}>{corrSel.old_value || '—'}</pre></div>
        <div><p className="font-bold mb-1">القيمة الجديدة</p><pre className="diff-new rounded-xl p-2 overflow-auto whitespace-pre-wrap" style={{ direction: 'ltr', textAlign: 'left' }}>{corrSel.new_value || '—'}</pre></div>
      </div></Modal>}
  </div>;
}

function Backup({ ctx }: any) {
  const [pending, setPending] = useState<any>(null); const [checkResult, setCheckResult] = useState<any>(null); const [err, setErr] = useState(''); const [busy, setBusy] = useState(false); const fileRef = useRef<any>(null);
  const [fullPending, setFullPending] = useState<any>(null); const [fullCheck, setFullCheck] = useState<any>(null); const [fullErr, setFullErr] = useState(''); const [fullBusy, setFullBusy] = useState(false); const fullFileRef = useRef<any>(null);

  const exportAll = async (yearId?: number) => {
    try { const data = await api(`/api/backup${yearId ? `?year_id=${yearId}` : ''}`); const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([JSON.stringify(data, null, 2)], { type: 'application/json' })); a.download = yearId ? `نسخة-${ctx.activeInstitution?.name}-سنة-${yearId}.json` : `نسخة-${ctx.activeInstitution?.name}-كاملة-${todayStr()}.json`; a.click(); ctx.notify('تم تنزيل النسخة الاحتياطية الخاصة بهذه المؤسسة'); }
    catch (e: any) { setErr(e.message); }
  };
  const checkFile = async (f: File) => {
    setBusy(true); setErr(''); setCheckResult(null);
    try { const data = JSON.parse(await f.text()); const out = await api('/api/backup', { method: 'POST', body: JSON.stringify({ data }) }); setPending(data); setCheckResult(out); }
    catch (e: any) { setErr('الملف غير صالح أو العملية مرفوضة: ' + e.message); } finally { setBusy(false); }
  };
  const restore = async () => {
    if (!confirm(`سيتم استبدال كل بيانات مؤسسة «${ctx.activeInstitution?.name}» فقط ببيانات الملف — لن تتأثر أي مؤسسة أخرى. هل أنت متأكد؟ يُنصح بتنزيل نسخة احتياطية من الحالة الحالية أولاً.`)) return;
    setBusy(true); try { await api('/api/backup', { method: 'POST', body: JSON.stringify({ data: pending, confirm: true }) }); setPending(null); setCheckResult(null); ctx.notify('تم استرجاع نسخة هذه المؤسسة بنجاح دون التأثير على أي مؤسسة أخرى'); await ctx.refresh(); } catch (e: any) { setErr(e.message); } finally { setBusy(false); }
  };

  const exportFullSystem = async () => {
    try { const data = await api('/api/backup?all=1'); const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([JSON.stringify(data, null, 2)], { type: 'application/json' })); a.download = `نسخة-شاملة-كل-المؤسسات-${todayStr()}.json`; a.click(); ctx.notify('تم تنزيل نسخة شاملة لكل المؤسسات'); }
    catch (e: any) { setFullErr(e.message); }
  };
  const checkFullFile = async (f: File) => {
    setFullBusy(true); setFullErr(''); setFullCheck(null);
    try { const data = JSON.parse(await f.text()); const out = await api('/api/backup', { method: 'POST', body: JSON.stringify({ data, fullSystemRestore: true }) }); setFullPending(data); setFullCheck(out); }
    catch (e: any) { setFullErr('الملف غير صالح: ' + e.message); } finally { setFullBusy(false); }
  };
  const restoreFull = async () => {
    if (!confirm('تحذير شديد: سيستبدل هذا كل بيانات كل المؤسسات في التطبيق دون استثناء. هل أنت متأكد تماماً؟')) return;
    setFullBusy(true); try { await api('/api/backup', { method: 'POST', body: JSON.stringify({ data: fullPending, confirm: true, fullSystemRestore: true }) }); setFullPending(null); setFullCheck(null); ctx.notify('تم استرجاع نسخة شاملة لكل المؤسسات'); await ctx.refresh(); await ctx.refreshInstitutions(); } catch (e: any) { setFullErr(e.message); } finally { setFullBusy(false); }
  };
  const exportExcelAll = () => {
    const wb = XLSX.utils.book_new();
    const add = (name: string, rows: any[][]) => XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), name);
    add('الأبواب والمواد', [['النوع', 'الباب', 'المادة', 'أصلي', 'نهائي', 'متبقي'], ...ctx.items.map((i: any) => { const c = ctx.chapters.find((x: any) => x.id === i.chapter_id); const s = ctx.statsByItem.get(i.id); const isRev = c?.budget_type === 'revenue'; return [isRev ? 'إيرادات' : 'نفقات', `${c?.code} ${c?.title}`, `${i.code} ${i.title}`, s.initial / 100, (isRev ? s.finalCredit : s.governingCredit) / 100, (isRev ? s.remaining : s.governingRemaining) / 100]; })]);
    add('الإيرادات', [['التاريخ', 'المادة', 'النوع', 'المبلغ', 'المرجع', 'الحالة'], ...ctx.revenues.map((r: any) => [r.operation_date, ctx.itName(r.item_id), r.operation_type, r.amount_centimes / 100, r.reference, r.status])]);
    add('النفقات', [['التاريخ الفعلي', 'الإدراج', 'الموضوع', 'المادة', 'المبلغ', 'مدفوع', 'المرجع', 'الحالة'], ...ctx.expenses.map((e: any) => [e.expense_date, fmtDateTime(e.created_at), e.subject, ctx.itName(e.item_id), e.amount_centimes / 100, e.paid_centimes / 100, e.document_ref, e.status])]);
    add('التحويلات', [['التاريخ', 'النوع', 'من', 'إلى', 'المبلغ', 'الترخيص', 'الحالة'], ...ctx.transfers.map((t: any) => [t.transfer_date, t.transfer_type, ctx.itName(t.from_item_id), ctx.itName(t.to_item_id), t.amount_centimes / 100, t.license_number, t.status])]);
    XLSX.writeFile(wb, `ميزانية-${ctx.year.year}-شامل.xlsx`); ctx.notify('تم تصدير Excel الشامل للسنة الحالية');
  };
  return <div className="grid md:grid-cols-2 gap-3">
    <DriveCard getData={driveData} restore={driveRestore} />
    <div className="card p-5 space-y-3">
      <h3 className="font-head font-extrabold flex items-center gap-2"><Download size={18} /> نسخة احتياطية مستقلة لمؤسسة «{ctx.activeInstitution?.name}»</h3>
      <p className="text-sm text-gray-600">بياناتك محفوظة في هذا الهاتف فقط، فخذ نسخة احتياطية بانتظام. هذه النسخة تشمل سنوات وبيانات المؤسسة النشطة حالياً فقط، وتتضمّن هوية المؤسسة للتحقق منها قبل أي استرجاع.</p>
      <button className="btn-p w-full" onClick={() => exportAll()}>تنزيل نسخة احتياطية كاملة لهذه المؤسسة (كل سنواتها) — JSON</button>
      <button className="btn-s w-full" onClick={() => exportAll(ctx.year.id)}>تصدير السنة الحالية فقط ({ctx.year.label}) — JSON</button>
      <button className="btn-s w-full" onClick={exportExcelAll}><FileSpreadsheet size={15} className="inline" /> تصدير شامل Excel (السنة الحالية)</button>
      <p className="text-[12px] text-gray-500">الحالة الحالية لهذه المؤسسة: {ctx.state.years.length} سنة • {ctx.state.chapters.length} باباً • {ctx.state.items.length} مادة • {ctx.state.revenues.length} عملية إيراد • {ctx.state.expenses.length} نفقة • {ctx.state.transfers.length} تحويل.</p>
    </div>
    <div className="card p-5 space-y-3">
      <h3 className="font-head font-extrabold flex items-center gap-2"><Upload size={18} /> استرجاع نسخة احتياطية (لهذه المؤسسة فقط)</h3>
      {!ctx.isAdmin ? <p className="text-sm text-amber-700 bg-amber-50 border border-amber-200 rounded-xl p-3">الاسترجاع مخصص لدور «مدير» فقط.</p> : <>
        <p className="text-sm text-gray-600">يتم فحص سلامة الملف وتوافقه، والتحقق من أن الرقم الميكانوغرافي في الملف يطابق «{ctx.activeInstitution?.name}» النشطة حالياً، قبل عرض الملخص. لن تتأثر أي مؤسسة أخرى. لا يُستبدل أي شيء قبل تأكيدك الصريح.</p>
        <input ref={fileRef} type="file" className="hidden" accept=".json" onChange={e => e.target.files?.[0] && checkFile(e.target.files[0])} />
        <button className="btn-s w-full" disabled={busy} onClick={() => fileRef.current?.click()}>{busy ? 'جارٍ الفحص...' : 'اختيار ملف نسخة احتياطية (JSON)'}</button>
        {checkResult && <div className="bg-amber-50 border border-amber-200 rounded-xl p-3 text-sm">
          <p className="font-bold mb-1">{checkResult.message || 'ملخص الملف — تحقق قبل الاسترجاع:'}</p>
          {Object.entries(checkResult.summary || {}).map(([k, v]) => <p key={k}>• {k}: {String(v)} سجلاً</p>)}
          <div className="flex gap-2 mt-3"><button className="btn-d flex-1" disabled={busy} onClick={restore}>تأكيد استرجاع هذه المؤسسة فقط</button><button className="btn-s" onClick={() => { setPending(null); setCheckResult(null); }}>إلغاء</button></div>
        </div>}
      </>}
      {err && <p className="text-red-600 text-sm font-bold flex items-center gap-1"><ShieldAlert size={15} />{err}</p>}
    </div>
    {ctx.isAdmin && <div className="card p-5 space-y-3 md:col-span-2 border-2 border-red-200">
      <h3 className="font-head font-extrabold flex items-center gap-2 text-red-700"><ShieldAlert size={18} /> متقدم: نسخة شاملة لكل المؤسسات (للطوارئ فقط)</h3>
      <p className="text-sm text-gray-600">هذا القسم منفصل عمداً عن النسخ الاحتياطي العادي أعلاه: استرجاع نسخة شاملة يستبدل بيانات <b>كل</b> المؤسسات في التطبيق. لا تستخدمه إلا لاستعادة كارثة شاملة للنظام كله.</p>
      <div className="grid sm:grid-cols-2 gap-3">
        <div className="space-y-2">
          <button className="btn-s w-full" onClick={exportFullSystem}><Download size={15} className="inline" /> تصدير نسخة شاملة لكل المؤسسات</button>
        </div>
        <div className="space-y-2">
          <input ref={fullFileRef} type="file" className="hidden" accept=".json" onChange={e => e.target.files?.[0] && checkFullFile(e.target.files[0])} />
          <button className="btn-d w-full" disabled={fullBusy} onClick={() => fullFileRef.current?.click()}>{fullBusy ? 'جارٍ الفحص...' : 'استرجاع نسخة شاملة (خطر)'}</button>
        </div>
      </div>
      {fullCheck && <div className="bg-red-50 border border-red-200 rounded-xl p-3 text-sm">
        <p className="font-bold mb-1">{fullCheck.message}</p>
        {Object.entries(fullCheck.summary || {}).map(([k, v]) => <p key={k}>• {k}: {String(v)} سجلاً</p>)}
        <div className="flex gap-2 mt-3"><button className="btn-d flex-1" disabled={fullBusy} onClick={restoreFull}>تأكيد استرجاع النسخة الشاملة</button><button className="btn-s" onClick={() => { setFullPending(null); setFullCheck(null); }}>إلغاء</button></div>
      </div>}
      {fullErr && <p className="text-red-600 text-sm font-bold">{fullErr}</p>}
    </div>}
  </div>;
}

function InstitutionsPage({ ctx, openModalSignal }: any) {
  const [form, setForm] = useState<any>(null); const [err, setErr] = useState(''); const [busy, setBusy] = useState(false);
  const [compareOpen, setCompareOpen] = useState(false); const [compareRows, setCompareRows] = useState<any[] | null>(null); const [compareBusy, setCompareBusy] = useState(false);
  const list: any[] = ctx.institutions || [];
  useEffect(() => {
    if (openModalSignal && ctx.canWrite) {
      setErr('');
      setForm({ name: '', type: '', wilaya: '', commune: '', code: '' });
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [openModalSignal]);

  const openNew = () => { setErr(''); setForm({ name: '', type: '', wilaya: '', commune: '', code: '' }); };
  const openEdit = (i: any) => { setErr(''); setForm({ ...i, reason: '' }); };
  const save = async () => {
    setBusy(true); setErr('');
    try {
      if (!form.name.trim()) throw new Error('الاسم الرسمي للمؤسسة إجباري');
      if (form.id) await api('/api/institutions', { method: 'PUT', body: JSON.stringify(form) });
      else await api('/api/institutions', { method: 'POST', body: JSON.stringify(form) });
      ctx.notify(form.id ? 'تم تعديل بيانات المؤسسة' : 'تمت إضافة مؤسسة جديدة'); setForm(null);
      await ctx.refreshInstitutions();
    } catch (e: any) { setErr(e.message); } finally { setBusy(false); }
  };
  const toggleActive = async (i: any) => {
    if (i.id === ctx.institutionId && i.is_active !== false) { ctx.notify('لا يمكن تعطيل المؤسسة النشطة حالياً؛ بدّل إلى مؤسسة أخرى أولاً.'); return; }
    try { await api('/api/institutions', { method: 'PUT', body: JSON.stringify({ id: i.id, is_active: !i.is_active, reason: i.is_active ? 'تعطيل مؤسسة' : 'إعادة تفعيل مؤسسة' }) }); ctx.notify(i.is_active ? 'عُطّلت المؤسسة' : 'فُعّلت المؤسسة'); await ctx.refreshInstitutions(); }
    catch (e: any) { ctx.notify(e.message); }
  };
  const remove = async (i: any) => {
    if (!confirm(`حذف نهائي للمؤسسة «${i.name}»؟ لن يُسمح إن ارتبطت بها سنوات مالية أو بيانات.`)) return;
    try { await api('/api/institutions', { method: 'DELETE', body: JSON.stringify({ id: i.id }) }); ctx.notify('حُذفت المؤسسة'); await ctx.refreshInstitutions(); }
    catch (e: any) { ctx.notify(e.message); }
  };

  // View-only cross-institution comparison: fetches each institution's own current/default
  // year independently and shows the figures side-by-side — balances are never summed or merged.
  const runCompare = async () => {
    setCompareOpen(true); setCompareBusy(true); setCompareRows(null);
    try {
      const rows: any[] = [];
      for (const inst of list.filter(i => i.is_active !== false)) {
        try {
          const data = await api(`/api/state?institution_id=${inst.id}`);
          const year = data.years.find((y: any) => y.is_default) || data.years[0];
          if (!year) { rows.push({ inst, year: null }); continue; }
          const yItems = data.items.filter((it: any) => it.fiscal_year_id === year.id);
          const expItems = yItems.filter((it: any) => data.chapters.find((c: any) => c.id === it.chapter_id)?.budget_type === 'expense');
          const revItems = yItems.filter((it: any) => data.chapters.find((c: any) => c.id === it.chapter_id)?.budget_type === 'revenue');
          // تصحيح: يجب تمرير allocations (التخصيصات الفعلية) حتى تُحتسب governingCredit/
          // governingRemaining لمواد النفقات بشكل صحيح — كانت مفقودة هنا فتتجاهل أي تخصيص فعلي
          // تماماً مهما كان، وتُرجع دائماً finalCredit/remaining الخام فقط.
          const statsFor = (it: any) => computeItemStats(it, data.revenues, data.expenses, data.transfers, data.allocations);
          const exp = sumStats(expItems.map(statsFor)); const rev = sumStats(revItems.map(statsFor));
          rows.push({ inst, year, exp, rev });
        } catch { rows.push({ inst, year: null }); }
      }
      setCompareRows(rows);
    } finally { setCompareBusy(false); }
  };

  return <div className="space-y-3">
    <div className="card p-3 flex flex-wrap gap-2 items-center no-print">
      <h3 className="font-head font-extrabold">إدارة المؤسسات ({list.length})</h3>
      <button className="btn-s" onClick={runCompare}><FileBarChart size={15} className="inline" /> تقرير إجمالي للاطلاع (دون جمع الأرصدة)</button>
      
    </div>
    <div className="grid md:grid-cols-2 xl:grid-cols-3 gap-3">
      {list.map(i => (
        <div key={i.id} className={`card p-4 ${i.is_active === false ? 'opacity-50' : ''} ${i.id === ctx.institutionId ? 'border-green-600' : ''}`}>
          <div className="flex items-start justify-between">
            <div><h4 className="font-head font-extrabold">{i.name}{i.id === ctx.institutionId && <span className="text-[12px] text-green-700 font-bold"> • نشط</span>}{i.is_active === false && <span className="text-[12px] text-red-600 font-bold"> • معطّلة</span>}</h4>
              {isPlaceholderInstitutionName(i.name) && <p className="text-[12px] text-amber-700 font-bold">⚠ تسمية مؤقتة — يُرجى تسجيل الاسم الرسمي الحقيقي</p>}
              <p className="text-[12px] text-gray-500">{i.type || '—'}{i.wilaya ? ` • ${i.wilaya}` : ''}{i.commune ? ` • ${i.commune}` : ''}</p>
              <p className="text-[12px] text-gray-400">{i.code ? `الرمز: ${i.code} • ` : ''}{i.fiscal_years_count || 0} سنة مالية مرتبطة</p>
            </div>
          </div>
          <div className="flex flex-wrap items-center gap-1 mt-3 no-print">
            {i.id !== ctx.institutionId && <button className="btn-s text-[12px]" onClick={() => ctx.onSwitchInstitution(i.id)}><Repeat size={13} className="inline" /> فتحها</button>}
            {(() => {
              // المرحلة 2 — البند 2: تجميع إجراءات الإدارة الثانوية (تعديل، تفعيل/تعطيل، حذف) في
              // قائمة ⌋ واحدة بدل أزرار متفرقة — نفس الدوال والشروط الحالية بالضبط، فقط مُجمّعة.
              // «فتحها» تبقى ظاهرة مباشرة لأنها الإجراء الأكثر استعمالاً (تنقّل لا إدارة).
              const actionItems: any[] = [];
              if (ctx.canWrite) actionItems.push({ key: 'edit', label: 'تعديل', icon: Pencil, onClick: () => openEdit(i) });
              if (ctx.canWrite) actionItems.push({ key: 'toggle', label: i.is_active === false ? 'تفعيل' : 'تعطيل', icon: i.is_active === false ? Check : Ban, onClick: () => toggleActive(i) });
              if (ctx.isAdmin) actionItems.push({ key: 'delete', label: 'حذف', icon: Trash2, danger: true, onClick: () => remove(i) });
              return actionItems.length > 0 ? <RowActionMenu ariaLabel="خيارات المؤسسة" items={actionItems} /> : null;
            })()}
          </div>
        </div>
      ))}
    </div>
    <div className="bg-amber-50 border border-amber-200 rounded-xl p-3 text-[13px]">كل مؤسسة تمتلك سنواتها وأبوابها ومواداها وعملياتها المالية المستقلة تماماً — لا تُجمع الاعتمادات أو الإيرادات أو النفقات بين مؤسستين أبداً. حذف مؤسسة نهائياً ممنوع إن ارتبطت بها أي سنة مالية أو بيانات؛ استخدم التعطيل بدلاً من ذلك.</div>
    {form && <Modal title={form.id ? 'تعديل بيانات مؤسسة' : 'مؤسسة جديدة'} onClose={() => setForm(null)}>
      <div className="space-y-3">
        <div><label className="lbl">الاسم الرسمي *</label><input className="inp" value={form.name} onChange={e => setForm({ ...form, name: e.target.value })} /></div>
        <div className="grid grid-cols-2 gap-2">
          <div><label className="lbl">نوع المؤسسة</label><select className="inp" value={form.type || ''} onChange={e => setForm({ ...form, type: e.target.value })}><option value="">—</option><option value="ثانوية">ثانوية</option><option value="متوسطة">متوسطة</option><option value="أخرى">أخرى</option></select></div>
          <div><label className="lbl">الرقم الميكانوغرافي</label><input className="inp" value={form.code || ''} onChange={e => setForm({ ...form, code: e.target.value })} /></div>
          <div><label className="lbl">الولاية</label><input className="inp" value={form.wilaya || ''} onChange={e => setForm({ ...form, wilaya: e.target.value })} /></div>
          <div><label className="lbl">البلدية</label><input className="inp" value={form.commune || ''} onChange={e => setForm({ ...form, commune: e.target.value })} /></div>
        </div>
        {form.id && <div><label className="lbl">سبب التعديل (اختياري، يُحفظ في سجل التدقيق)</label><input className="inp" value={form.reason || ''} onChange={e => setForm({ ...form, reason: e.target.value })} /></div>}
        {err && <p className="text-red-600 text-sm font-bold">{err}</p>}
        <button className="btn-p w-full" disabled={busy} onClick={save}>{busy ? 'جارٍ الحفظ...' : 'حفظ'}</button>
      </div></Modal>}
    {compareOpen && <Modal wide title="تقرير إجمالي للمؤسسات — للاطلاع فقط" onClose={() => setCompareOpen(false)}>
      <p className="text-[13px] text-gray-500 mb-3">كل سطر يعرض السنة الافتراضية لكل مؤسسة بشكل مستقل. الأرقام هنا للمقارنة البصرية فقط ولا تُجمع في حساب مالي موحد بين المؤسسات.</p>
      {compareBusy ? <p className="text-center py-6 font-bold">جارٍ التحميل...</p> : (
        <div className="overflow-x-auto"><table className="w-full text-[12.5px]"><thead><tr><th>المؤسسة</th><th>السنة المعروضة</th><th>اعتماد نفقات نهائي</th><th>ملتزم</th><th>مدفوع</th><th>متبقي</th><th>إيرادات محصّلة</th></tr></thead><tbody>
          {(compareRows || []).map(r => <tr key={r.inst.id}>
            <td className="font-bold">{r.inst.name}</td>
            {r.year ? <>
              {/* تصحيح عرض لعمود النفقات فقط: governingCredit/governingRemaining (المخصَّص فعلياً
                  إن وُجد تخصيص، وإلا الاعتماد الخام كما كان) بدل finalCredit/remaining — عمود
                  الإيرادات (r.rev) يبقى دون أي تغيير. */}
              <td>{r.year.label}</td><td className="num">{fmtDZD(r.exp.governingCredit)}</td><td className="num">{fmtDZD(r.exp.committed)}</td><td className="num">{fmtDZD(r.exp.paid)}</td>
              <td className={`num ${r.exp.governingRemaining < 0 ? 'text-red-600 font-bold' : ''}`}>{fmtDZD(r.exp.governingRemaining)}</td><td className="num">{fmtDZD(r.rev.collected)}</td>
            </> : <td colSpan={6} className="text-gray-400">لا سنة مالية بعد</td>}
          </tr>)}
        </tbody></table></div>
      )}
    </Modal>}
  </div>;
}

// البند 4 (هذه الدفعة): شاشة «المستخدمون والصلاحيات» الخاصة بالمصادقة الخارجية المتعددة أُلغيت
// بالكامل مع التحويل إلى دفتر شخصي محلي واحد (لا مستخدمين آخرين ولا أدوار لإدارتها) — تم حذف
// UsersPage وإزالة مدخلها من القائمة الجانبية وإزالة استدعاء /api/profiles المرتبط بها حصرياً.

function SettingsPage({ ctx }: any) {
  const s = ctx.settings; const set = (k: string, v: any) => ctx.saveSettings({ ...s, [k]: v });
  return <div className="grid md:grid-cols-2 gap-3">
    <div className="card p-5 space-y-3">
      <h3 className="font-head font-extrabold">بيانات تكميلية (تظهر في التقارير المطبوعة)</h3>
      <p className="text-[12px] text-amber-700 bg-amber-50 border border-amber-200 rounded-xl p-2">اسم المؤسسة ووﻻيتها الرسميان يُضبطان الآن من «إدارة المؤسسات» ويظهران تلقائياً في كل تقرير. الحقول هنا احتياطية فقط (مثل اسم المدير) وتُحفظ محلياً على هذا الجهاز.</p>
      <div><label className="lbl">اسم المؤسسة (احتياطي إن لم تُضبط من إدارة المؤسسات)</label><input className="inp" value={s.institution} onChange={e => set('institution', e.target.value)} placeholder="مثال: ثانوية ..." /></div>
      <div className="grid grid-cols-2 gap-2"><div><label className="lbl">مديرية التربية / الولاية (احتياطي)</label><input className="inp" value={s.wilaya} onChange={e => set('wilaya', e.target.value)} /></div>
      <div><label className="lbl">اسم المدير</label><input className="inp" value={s.director} onChange={e => set('director', e.target.value)} /></div></div>
      <p className="text-[12px] text-gray-500">تُحفظ هذه البيانات محلياً على هذا الجهاز.</p>
    </div>
    <div className="card p-5 space-y-3">
      <h3 className="font-head font-extrabold">قواعد وضوابط</h3>
      <label className="flex items-start gap-2 text-sm font-bold bg-amber-50 border border-amber-200 rounded-xl p-3">
        <input type="checkbox" className="mt-1" checked={!!s.allowOverdraft} onChange={e => set('allowOverdraft', e.target.checked)} disabled={!ctx.isAdmin} />
        السماح بتجاوز الاعتماد عند تسجيل نفقة (للمدير فقط)<span className="block font-normal text-[12px] text-gray-600">افتراضياً تُمنع أي نفقة تتجاوز الاعتماد النهائي. لا تفعّل هذا إلا إن كان التنظيم المعمول به لديكم يسمح بذلك؛ يُسجَّل التجاوز في سجل التدقيق. {!ctx.isAdmin ? 'يتطلب دور مدير لتغييره.' : ''}</span>
      </label>
      <div className="text-[13px] space-y-1 text-gray-700">
        <p>• العملة: الدينار الجزائري (DZD) — الحفظ الداخلي بالسنتيم كأعداد صحيحة دون أخطاء كسور.</p>
        <p>• لا حذف نهائي لأي عملية مالية: التعطيل والإلغاء الموثّق والقيود العكسية هي وسائل التصحيح.</p>
        <p>• التصنيف الرسمي (أرقام/تسميات الأبواب والمواد) تُدخلونه أنتم يدوياً أو عبر Excel؛ التطبيق لا يفترض أي نص قانوني.</p>
        <p>• التطبيق أداة مساعدة على التسيير ولا يعوّض النصوص القانونية والتنظيمية ولا المحاسبة الرسمية.</p>
        <p>• يعمل كـ PWA قابل للتثبيت: تصل إلى الوظائف الأساسية دون إنترنت بقراءة آخر بيانات محفوظة محلياً، وتُستأنف الكتابة عند عودة الاتصال. التحويل لاحقاً إلى APK يمكن تغليف هذه النسخة PWA بأدوات مثل Bubblewrap/Capacitor.</p>
      </div>
      <div className="flex flex-wrap gap-2">
        <button type="button" className="btn-s" onClick={() => { const next = !isSoundEnabled(); setSoundEnabled(next); ctx.notify(next ? 'تم تشغيل المؤثرات الصوتية' : 'تم كتم المؤثرات الصوتية'); }}>
          {isSoundEnabled() ? 'إيقاف المؤثرات الصوتية' : 'تشغيل المؤثرات الصوتية'}
        </button>
        <button className="btn-p" onClick={() => ctx.notify('حُفظت الإعدادات على هذا الجهاز')}>تأكيد الحفظ</button>
      </div>
    </div>
    <PinLockCard ctx={ctx} />
  </div>;
}

// البند 4 (هذه الدفعة): قفل التطبيق برمز PIN محلي اختياري — بديل بسيط عن تسجيل الدخول الخارجي
// الملغى، يحمي بيانات هذا الجهاز فقط. الرمز نفسه يُحفظ محلياً عبر localDb (getSetting/setSetting)
// ولا يُرسَل لأي خادم أو خدمة خارجية إطلاقاً.
function PinLockCard({ ctx }: any) {
  const [hasPin, setHasPin] = useState<boolean | null>(null);
  const [pin1, setPin1] = useState(''); const [pin2, setPin2] = useState(''); const [err, setErr] = useState('');
  useEffect(() => { localDb.getSetting<string>('pin_lock').then(p => setHasPin(!!p)); }, []);
  const savePin = async () => {
    setErr('');
    if (pin1.length < 4) { setErr('رمز PIN يجب أن يتكوّن من 4 أرقام على الأقل'); return; }
    if (pin1 !== pin2) { setErr('الرمزان غير متطابقين'); return; }
    await localDb.setSetting('pin_lock', pin1);
    setHasPin(true); setPin1(''); setPin2('');
    ctx.notify('تم تفعيل قفل التطبيق برمز PIN — سيُطلب عند كل فتح للتطبيق على هذا الجهاز');
  };
  const removePin = async () => {
    await localDb.setSetting('pin_lock', '');
    setHasPin(false);
    ctx.notify('تم إلغاء قفل التطبيق برمز PIN');
  };
  if (hasPin === null) return null;
  return (
    <div className="card p-5 space-y-3">
      <h3 className="font-head font-extrabold flex items-center gap-2"><Lock size={16} /> قفل التطبيق برمز PIN (اختياري ومحلي بالكامل)</h3>
      <p className="text-[12px] text-gray-500">يحمي هذا الرمز فتح التطبيق على هذا الجهاز فقط — لا يُرسَل إلى أي خادم، ولا يمكن استرجاعه إن نُسي (احتفظ بنسخة احتياطية منتظمة دائماً).</p>
      {hasPin ? (
        <div className="flex items-center gap-2 bg-emerald-50 dark:bg-emerald-900/20 border border-emerald-200 dark:border-emerald-800 rounded-xl p-3">
          <Unlock size={18} className="text-emerald-700 dark:text-emerald-400 shrink-0" />
          <p className="text-[13px] font-bold flex-1">القفل مفعَّل حالياً على هذا الجهاز.</p>
          <button className="btn-d text-[12px]" onClick={removePin}>إلغاء القفل</button>
        </div>
      ) : (
        <div className="space-y-2">
          <div className="grid grid-cols-2 gap-2">
            <div><label className="lbl">رمز PIN جديد (4 أرقام فأكثر)</label><input className="inp" style={{ direction: 'ltr' }} type="password" inputMode="numeric" value={pin1} onChange={e => setPin1(e.target.value)} /></div>
            <div><label className="lbl">تأكيد الرمز</label><input className="inp" style={{ direction: 'ltr' }} type="password" inputMode="numeric" value={pin2} onChange={e => setPin2(e.target.value)} /></div>
          </div>
          {err && <p className="text-red-600 text-sm font-bold">{err}</p>}
          <button className="btn-p" onClick={savePin}>تفعيل القفل</button>
        </div>
      )}
    </div>
  );
}


// لوحة تخصيص مبالغ الحساب 512 (مرنة لأي باب/مادة أو وجهة خارج الأبواب بترخيص المديرية) + سجل التراخيص للطباعة
function Account512Panel({ institution, fiscalYear, currentBalanceCentimes, canWrite, onAfterChange }: any) {
  const [records, setRecords] = useState<localDb.Directorate512AuditRecord[]>([]);
  const [amount, setAmount] = useState('');
  const [authorizationRef, setAuthorizationRef] = useState('');
  const [authorizationDate, setAuthorizationDate] = useState(todayStr());
  const [targetType, setTargetType] = useState<localDb.Account512TargetType>('budget_chapter_article');
  const [chapterCode, setChapterCode] = useState('');
  const [articleCode, setArticleCode] = useState('');
  const [externalTargetLabel, setExternalTargetLabel] = useState('');
  const [notes, setNotes] = useState('');
  const [err, setErr] = useState('');
  const [ok, setOk] = useState('');
  const [busy, setBusy] = useState(false);

  const load = async () => {
    if (!institution?.id) return;
    const rows = await localDb.list512Authorizations(Number(institution.id), fiscalYear);
    setRecords(rows);
  };
  useEffect(() => { load(); }, [institution?.id, fiscalYear]);

  const submit = async (e: any) => {
    e.preventDefault();
    setErr(''); setOk('');
    const amt = Number(amount);
    if (!Number.isFinite(amt) || amt <= 0) { setErr('أدخل مبلغاً صحيحاً أكبر من الصفر.'); return; }
    setBusy(true);
    try {
      const res = await localDb.allocateAccount512WithAudit({
        allocationId: `512-${Date.now()}`,
        institutionId: Number(institution.id),
        fiscalYear,
        amount: amt,
        authorizationRef,
        authorizationDate,
        targetType,
        chapterCode: targetType === 'budget_chapter_article' ? chapterCode : undefined,
        articleCode: targetType === 'budget_chapter_article' ? articleCode : undefined,
        externalTargetLabel: targetType === 'extrabudgetary_target' ? externalTargetLabel : undefined,
        notes: notes.trim() || undefined,
      });
      if (!res.ok) { setErr(res.reason); return; }
      setOk(`تم تخصيص ${amt.toLocaleString('fr-DZ')} دج بنجاح — الرصيد المتبقي في 512: ${res.record.balanceAfter.toLocaleString('fr-DZ')} دج.`);
      setAmount(''); setAuthorizationRef(''); setChapterCode(''); setArticleCode(''); setExternalTargetLabel(''); setNotes('');
      await load();
      await onAfterChange?.();
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="space-y-3">
      {canWrite && (
        <form onSubmit={submit} className="no-print card p-3 space-y-2.5">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <h3 className="font-head font-extrabold text-[14px]">تخصيص مبالغ الحساب 512 (بترخيص المديرية)</h3>
            <span className="text-[12.5px] font-bold num bg-sky-50 dark:bg-[#0c2338] px-2.5 py-1 rounded-lg">
              الرصيد المتاح: {fmtDZD(currentBalanceCentimes)}
            </span>
          </div>
          {err && <p className="text-red-600 text-[13px] font-bold">{err}</p>}
          {ok && <p className="text-emerald-700 text-[13px] font-bold">{ok}</p>}
          <div className="grid sm:grid-cols-2 gap-2">
            <label className="text-[12.5px] font-bold">المبلغ المخصّص (دج)<input className="inp num" type="number" step="0.01" min="0.01" value={amount} onChange={e => setAmount(e.target.value)} required /></label>
            <label className="text-[12.5px] font-bold">رقم/مرجع ترخيص المديرية<input className="inp" value={authorizationRef} onChange={e => setAuthorizationRef(e.target.value)} placeholder="مثال: 124/2026" required /></label>
            <label className="text-[12.5px] font-bold">تاريخ الترخيص<input className="inp" type="date" value={authorizationDate} onChange={e => setAuthorizationDate(e.target.value)} required /></label>
            <label className="text-[12.5px] font-bold">نوع الوجهة
              <select className="inp" value={targetType} onChange={e => setTargetType(e.target.value as localDb.Account512TargetType)}>
                <option value="budget_chapter_article">داخل الميزانية (أي باب / مادة)</option>
                <option value="extrabudgetary_target">وجهة خارج أبواب النفقات</option>
              </select>
            </label>
            {targetType === 'budget_chapter_article' ? (
              <>
                <label className="text-[12.5px] font-bold">الباب<input className="inp" value={chapterCode} onChange={e => setChapterCode(e.target.value)} placeholder="مثال: 07 أو 03" required /></label>
                <label className="text-[12.5px] font-bold">المادة (اختياري)<input className="inp" value={articleCode} onChange={e => setArticleCode(e.target.value)} placeholder="مثال: 01" /></label>
              </>
            ) : (
              <label className="text-[12.5px] font-bold sm:col-span-2">الوجهة خارج الأبواب<input className="inp" value={externalTargetLabel} onChange={e => setExternalTargetLabel(e.target.value)} placeholder="مثال: تسوية/استرجاع حسب ترخيص المديرية" required /></label>
            )}
            <label className="text-[12.5px] font-bold sm:col-span-2">ملاحظات (اختياري)<input className="inp" value={notes} onChange={e => setNotes(e.target.value)} /></label>
          </div>
          <button type="submit" className="btn-p w-full" disabled={busy || currentBalanceCentimes <= 0}>
            {busy ? 'جارٍ الحفظ...' : 'تسجيل تخصيص الحساب 512'}
          </button>
        </form>
      )}

      <div className="card p-3 space-y-2 print-area">
        <p className="font-black text-center">سجل تراخيص المديرية — تخصيص مبالغ الحساب 512 — السنة {fiscalYear}</p>
        <div className="overflow-x-auto">
          <table className="w-full text-[12px] border-collapse">
            <thead>
              <tr>
                <th className="border p-1">#</th>
                <th className="border p-1">مرجع الترخيص</th>
                <th className="border p-1">التاريخ</th>
                <th className="border p-1">الوجهة المعتمدة</th>
                <th className="border p-1">الرصيد قبل</th>
                <th className="border p-1">المخصّص</th>
                <th className="border p-1">الرصيد بعد</th>
                <th className="border p-1">ملاحظات</th>
              </tr>
            </thead>
            <tbody>
              {records.length === 0 ? (
                <tr><td colSpan={8} className="border p-2 text-center text-gray-500">لا توجد تخصيصات مسجّلة للحساب 512 في هذه السنة.</td></tr>
              ) : records.map((r, i) => (
                <tr key={r.idempotencyKey}>
                  <td className="border p-1 text-center">{i + 1}</td>
                  <td className="border p-1 text-center">{r.authorizationRef}</td>
                  <td className="border p-1 text-center num">{r.authorizationDate}</td>
                  <td className="border p-1 text-center">
                    {r.targetType === 'budget_chapter_article'
                      ? `باب ${r.chapterCode}${r.articleCode ? ` / مادة ${r.articleCode}` : ''}`
                      : r.externalTargetLabel || 'خارج الأبواب'}
                  </td>
                  <td className="border p-1 text-center num">{r.balanceBefore.toLocaleString('fr-DZ')} دج</td>
                  <td className="border p-1 text-center num font-bold">{r.amount.toLocaleString('fr-DZ')} دج</td>
                  <td className="border p-1 text-center num">{r.balanceAfter.toLocaleString('fr-DZ')} دج</td>
                  <td className="border p-1 text-center">{r.notes || '—'}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <button type="button" className="no-print btn-p w-full" onClick={() => window.dispatchEvent(new CustomEvent('app-print', { detail: { title: 'سجل تراخيص المديرية — الحساب 512' } }))}>
          طباعة / PDF
        </button>
      </div>
    </div>
  );
}
