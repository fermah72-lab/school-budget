// البند 5: محرك بيانات محلي قائم على IndexedDB — بديل تخزين مستقل بالكامل عن أي خادم، مُجهَّز هنا
// فقط كطبقة بيانات مستقلة (object stores + دوال CRUD أساسية + دالة إنشاء مؤسسة جديدة تُدرج القالب
// الافتراضي تلقائياً). هذا الملف غير مربوط بعد بـ src/App.tsx ولا بأي شاشة — إنشاؤه فقط هو
// المطلوب في هذا البند، دون تعديل سلوك التطبيق الحالي الذي يستمر بالعمل عبر /api كما هو تماماً.
//
// يستعمل IndexedDB الخام (vanilla، بدون أي مكتبة خارجية) عبر طبقة Promise رقيقة فوق الواجهة
// الصريحة (callback-based) لقاعدة بيانات المتصفح — لا تبعية جديدة في package.json.

import { DEFAULT_REVENUE_CHAPTERS, DEFAULT_EXPENSE_CHAPTERS } from './defaultTemplate';
import { computeItemStats, sumStats } from './calc';

const DB_NAME = 'budget_tasier_local_db';
const DB_VERSION = 2;

// أسماء المخازن (Object Stores) الاثنا عشر المطلوبة بالضبط.
// مبلغ موحَّد للرسائل: «دج» على يسار الرقم
const dzd = (centimes: number) => `\u2067\u2066${(centimes / 100).toLocaleString('fr-DZ', { minimumFractionDigits: 2 })}\u2069 دج\u2069`;

export const STORES = {
  institutions: 'institutions',
  fiscalYears: 'fiscal_years',
  chapters: 'chapters',
  items: 'items',
  revenues: 'revenues',
  expenses: 'expenses',
  transfers: 'transfers',
  allocations: 'allocations',
  councilMeetings: 'council_meetings',
  correctionLog: 'correction_log',
  paymentTracking: 'payment_tracking',
  settings: 'settings',
  directorate512Authorizations: 'directorate_512_authorizations',
  autoBackups: 'auto_backups',
} as const;

export type StoreName = typeof STORES[keyof typeof STORES];

// الحد الأقصى القانوني لعدد المؤسسات المُدارة من تطبيق واحد (مؤسستان كحد أقصى للمسيّر المالي
// الواحد وفق التنظيم الجزائري المشار إليه في الطلب).
export const MAX_INSTITUTIONS = 2;

// --- فتح قاعدة البيانات وإنشاء المخازن عند أول استعمال (onupgradeneeded) -----------------------
let dbPromise: Promise<IDBDatabase> | null = null;

function openDatabase(): Promise<IDBDatabase> {
  if (dbPromise) return dbPromise;
  dbPromise = new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('متصفحك لا يدعم التخزين المحلي (IndexedDB) — التطبيق المحلي يتطلب متصفحاً حديثاً.'));
      return;
    }
    const req = indexedDB.open(DB_NAME, DB_VERSION);

    req.onupgradeneeded = () => {
      const db = req.result;

      const ensureStore = (name: string, keyPath = 'id', autoIncrement = true) => {
        if (!db.objectStoreNames.contains(name)) {
          return db.createObjectStore(name, { keyPath, autoIncrement });
        }
        return null;
      };

      ensureStore(STORES.institutions);
      const fy = ensureStore(STORES.fiscalYears);
      fy?.createIndex('institution_id', 'institution_id', { unique: false });

      const ch = ensureStore(STORES.chapters);
      ch?.createIndex('fiscal_year_id', 'fiscal_year_id', { unique: false });
      ch?.createIndex('budget_type', 'budget_type', { unique: false });

      const it = ensureStore(STORES.items);
      it?.createIndex('chapter_id', 'chapter_id', { unique: false });
      it?.createIndex('fiscal_year_id', 'fiscal_year_id', { unique: false });

      const rev = ensureStore(STORES.revenues);
      rev?.createIndex('fiscal_year_id', 'fiscal_year_id', { unique: false });
      rev?.createIndex('item_id', 'item_id', { unique: false });

      const exp = ensureStore(STORES.expenses);
      exp?.createIndex('fiscal_year_id', 'fiscal_year_id', { unique: false });
      exp?.createIndex('item_id', 'item_id', { unique: false });

      const tr = ensureStore(STORES.transfers);
      tr?.createIndex('fiscal_year_id', 'fiscal_year_id', { unique: false });

      const al = ensureStore(STORES.allocations);
      al?.createIndex('fiscal_year_id', 'fiscal_year_id', { unique: false });
      al?.createIndex('item_id', 'item_id', { unique: false });

      const cm = ensureStore(STORES.councilMeetings);
      cm?.createIndex('fiscal_year_id', 'fiscal_year_id', { unique: false });

      const cl = ensureStore(STORES.correctionLog);
      cl?.createIndex('entity_type', 'entity_type', { unique: false });

      const pt = ensureStore(STORES.paymentTracking);
      pt?.createIndex('expense_id', 'expense_id', { unique: false });

      // المفتاح هنا نصّي (مثل 'current_institution_id') لا رقمي — إعدادات مفردة بصيغة مفتاح/قيمة.
      ensureStore(STORES.settings, 'key', false);

      // سجل تراخيص المديرية الخاصة بتخصيص الحساب 512 (مع مفتاح منع الازدواج الفريد)
      const auth512 = ensureStore(STORES.directorate512Authorizations);
      if (auth512 && !auth512.indexNames.contains('idempotencyKey')) {
        auth512.createIndex('idempotencyKey', 'idempotencyKey', { unique: true });
      }
      if (auth512 && !auth512.indexNames.contains('fiscalYear')) {
        auth512.createIndex('fiscalYear', 'fiscalYear', { unique: false });
      }
      if (auth512 && !auth512.indexNames.contains('institutionId')) {
        auth512.createIndex('institutionId', 'institutionId', { unique: false });
      }

      // سجل النسخ الاحتياطية التلقائية المحلية (آخر 5 نسخ مجمّعة خلال دقيقة)
      const ab = ensureStore(STORES.autoBackups);
      if (ab && !ab.indexNames.contains('institution_id')) {
        ab.createIndex('institution_id', 'institution_id', { unique: false });
      }
    };

    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error('تعذّر فتح قاعدة البيانات المحلية'));
  });
  return dbPromise;
}

// --- دوال CRUD عامة (Promise-based) فوق أي مخزن ------------------------------------------------
function tx(db: IDBDatabase, store: string, mode: IDBTransactionMode) {
  return db.transaction(store, mode).objectStore(store);
}

export async function getAll<T = any>(store: StoreName): Promise<T[]> {
  const db = await openDatabase();
  return new Promise((resolve, reject) => {
    const req = tx(db, store, 'readonly').getAll();
    req.onsuccess = () => resolve(req.result as T[]);
    req.onerror = () => reject(req.error || new Error(`فشل جلب بيانات مخزن ${store}`));
  });
}

export async function getById<T = any>(store: StoreName, id: IDBValidKey): Promise<T | undefined> {
  const db = await openDatabase();
  return new Promise((resolve, reject) => {
    const req = tx(db, store, 'readonly').get(id);
    req.onsuccess = () => resolve(req.result as T | undefined);
    req.onerror = () => reject(req.error || new Error(`فشل جلب سجل من مخزن ${store}`));
  });
}

export async function getAllByIndex<T = any>(store: StoreName, indexName: string, value: IDBValidKey): Promise<T[]> {
  const db = await openDatabase();
  return new Promise((resolve, reject) => {
    const idx = tx(db, store, 'readonly').index(indexName);
    const req = idx.getAll(value);
    req.onsuccess = () => resolve(req.result as T[]);
    req.onerror = () => reject(req.error || new Error(`فشل الاستعلام عن مخزن ${store}`));
  });
}

export async function add<T extends Record<string, any>>(store: StoreName, record: T): Promise<T & { id: number }> {
  const db = await openDatabase();
  return new Promise((resolve, reject) => {
    const req = tx(db, store, 'readwrite').add(record);
    req.onsuccess = () => resolve({ ...record, id: record.id ?? req.result } as T & { id: number });
    req.onerror = () => reject(req.error || new Error(`فشل إضافة سجل إلى مخزن ${store}`));
  });
}

export async function put<T extends Record<string, any>>(store: StoreName, record: T): Promise<T> {
  const db = await openDatabase();
  return new Promise((resolve, reject) => {
    const req = tx(db, store, 'readwrite').put(record);
    req.onsuccess = () => resolve(record);
    req.onerror = () => reject(req.error || new Error(`فشل تحديث سجل في مخزن ${store}`));
  });
}

export async function remove(store: StoreName, id: IDBValidKey): Promise<void> {
  const db = await openDatabase();
  return new Promise((resolve, reject) => {
    const req = tx(db, store, 'readwrite').delete(id);
    req.onsuccess = () => resolve();
    req.onerror = () => reject(req.error || new Error(`فشل حذف سجل من مخزن ${store}`));
  });
}

export async function clearStore(store: StoreName): Promise<void> {
  const db = await openDatabase();
  return new Promise((resolve, reject) => {
    const req = tx(db, store, 'readwrite').clear();
    req.onsuccess = () => resolve();
    req.onerror = () => reject(req.error || new Error(`فشل تفريغ مخزن ${store}`));
  });
}

// --- إعدادات التطبيق (مفتاح/قيمة): المؤسسة الحالية، السنة المالية الحالية، قفل PIN، إلخ ---------
export async function getSetting<T = any>(key: string): Promise<T | undefined> {
  const row = await getById<{ key: string; value: T }>(STORES.settings, key);
  return row?.value;
}
export async function setSetting<T = any>(key: string, value: T): Promise<void> {
  await put(STORES.settings, { key, value });
}

// --- إنشاء مؤسسة جديدة مع إدراج القالب الافتراضي تلقائياً (بحد أقصى مؤسستين) --------------------
export interface NewInstitutionInput {
  name: string;
  type: 'متوسطة' | 'ثانوية';
  code?: string;
  wilaya?: string;
  commune?: string;
}

export async function createInstitution(input: NewInstitutionInput) {
  const existing = await getAll(STORES.institutions);
  if (existing.length >= MAX_INSTITUTIONS) {
    throw new Error(`بلغتَ الحد الأقصى المسموح به لعدد المؤسسات المُدارة (مؤسستان اثنتان) وفق التنظيم الجزائري — لا يمكن إضافة مؤسسة ثالثة.`);
  }
  if (!input.name || !input.name.trim()) {
    throw new Error('اسم المؤسسة إجباري');
  }

  const institution = await add(STORES.institutions, {
    name: input.name.trim(),
    type: input.type,
    code: input.code || '',
    wilaya: input.wilaya || '',
    commune: input.commune || '',
    is_active: true,
    created_at: new Date().toISOString(),
  });

  const currentYear = new Date().getFullYear();
  const fiscalYear = await add(STORES.fiscalYears, {
    institution_id: institution.id,
    year: currentYear,
    label: `السنة المالية ${currentYear}`,
    status: 'active',
    is_default: true,
    created_at: new Date().toISOString(),
  });

  await seedDefaultTemplate(Number(fiscalYear.id), Number(institution.id));

  return { institution, fiscalYear };
}

export async function seedDefaultTemplate(fiscalYearId: number, institutionId: number) {
  const insertChapterGroup = async (chapters: typeof DEFAULT_REVENUE_CHAPTERS, budgetType: 'revenue' | 'expense') => {
    for (const ch of chapters) {
      const chapterRow = await add(STORES.chapters, {
        fiscal_year_id: fiscalYearId,
        institution_id: institutionId,
        budget_type: budgetType,
        code: ch.code,
        title: ch.title,
        sort_order: ch.sort_order,
        is_active: true,
      });
      for (const it of ch.items) {
        await add(STORES.items, {
          chapter_id: chapterRow.id,
          fiscal_year_id: fiscalYearId,
          code: it.code,
          title: it.title,
          sort_order: it.sort_order,
          initial_credit_centimes: null,
          is_active: true,
        });
      }
    }
  };
  await insertChapterGroup(DEFAULT_REVENUE_CHAPTERS, 'revenue');
  await insertChapterGroup(DEFAULT_EXPENSE_CHAPTERS, 'expense');
}

export async function getInstitutionsCount(): Promise<number> {
  const all = await getAll(STORES.institutions);
  return all.length;
}

const nowIso = () => new Date().toISOString();
export function algeriaDateStr(): string {
  return new Intl.DateTimeFormat('en-CA', { timeZone: 'Africa/Algiers', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date());
}

// --- المؤسسات -----------------------------------------------------------------------------------
export async function listInstitutions() { return getAll(STORES.institutions); }
export async function updateInstitution(id: number, patch: Record<string, any>) {
  const row = await getById<any>(STORES.institutions, id);
  if (!row) throw new Error('المؤسسة غير موجودة');
  return put(STORES.institutions, { ...row, ...patch, id });
}
export async function setInstitutionActive(id: number, is_active: boolean) {
  return updateInstitution(id, { is_active });
}

// --- السنوات المالية ------------------------------------------------------------------------------
export async function listFiscalYears(institutionId: number) {
  return getAllByIndex(STORES.fiscalYears, 'institution_id', institutionId);
}
export async function createFiscalYear(institutionId: number, year: number, label?: string, withDefaults = false) {
  const existing = await listFiscalYears(institutionId);
  if (existing.some((y: any) => Number(y.year) === Number(year))) {
    throw new Error('هذه السنة المالية موجودة مسبقاً لهذه المؤسسة');
  }
  const fy = await add(STORES.fiscalYears, {
    institution_id: institutionId, year: Number(year), label: label || `السنة المالية ${year}`,
    status: 'active', is_default: existing.length === 0, created_at: nowIso(),
  });
  if (withDefaults) await seedDefaultTemplate(Number(fy.id), institutionId);
  return fy;
}
export async function updateFiscalYear(id: number, patch: Record<string, any>) {
  const row = await getById<any>(STORES.fiscalYears, id);
  if (!row) throw new Error('السنة المالية غير موجودة');
  if (patch.is_default) {
    const siblings = await listFiscalYears(row.institution_id);
    for (const s of siblings) if (s.id !== id && s.is_default) await put(STORES.fiscalYears, { ...s, is_default: false });
  }
  return put(STORES.fiscalYears, { ...row, ...patch, id });
}

// --- الأبواب ---------------------------------------------------------------------------------------
export async function listChapters(fiscalYearId: number, budgetType?: 'revenue' | 'expense') {
  const rows = await getAllByIndex<any>(STORES.chapters, 'fiscal_year_id', fiscalYearId);
  return budgetType ? rows.filter(c => c.budget_type === budgetType) : rows;
}
export async function addChapter(data: { fiscal_year_id: number; institution_id: number; budget_type: 'revenue' | 'expense'; code: string; title: string; sort_order: number }) {
  if (!data.code || !data.title) throw new Error('رقم الباب والتسمية إجباريان');
  return add(STORES.chapters, { ...data, is_active: true });
}
export async function updateChapter(id: number, patch: Record<string, any>) {
  const row = await getById<any>(STORES.chapters, id);
  if (!row) throw new Error('الباب غير موجود');
  return put(STORES.chapters, { ...row, ...patch, id });
}
export async function deleteChapter(id: number) {
  const items = await getAllByIndex(STORES.items, 'chapter_id', id);
  if (items.length) throw new Error('حذف نهائي للباب؟ لن يُسمح إن ارتبطت به مواد. عطّله بدلاً من حذفه.');
  return remove(STORES.chapters, id);
}

// --- المواد -----------------------------------------------------------------------------------------
export async function listItems(fiscalYearId: number, chapterId?: number) {
  const rows = await getAllByIndex<any>(STORES.items, 'fiscal_year_id', fiscalYearId);
  return chapterId ? rows.filter(i => Number(i.chapter_id) === Number(chapterId)) : rows;
}
export async function addItem(data: { chapter_id: number; fiscal_year_id: number; code: string; title: string; sort_order: number; initial_credit_centimes?: number | null }) {
  if (!data.code || !data.title) throw new Error('رقم المادة والتسمية إجباريان');
  return add(STORES.items, { ...data, initial_credit_centimes: data.initial_credit_centimes ?? null, is_active: true });
}
export async function updateItem(id: number, patch: Record<string, any>) {
  const row = await getById<any>(STORES.items, id);
  if (!row) throw new Error('المادة غير موجودة');
  return put(STORES.items, { ...row, ...patch, id });
}
export async function deleteItem(id: number) {
  const [revs, exps, allocs] = await Promise.all([
    getAllByIndex(STORES.revenues, 'item_id', id), getAllByIndex(STORES.expenses, 'item_id', id), getAllByIndex(STORES.allocations, 'item_id', id),
  ]);
  if (revs.length || exps.length || allocs.length) throw new Error('حذف نهائي للمادة؟ سيُمنع إذا ارتبطت بها عمليات: عطّلها بدلاً من ذلك.');
  return remove(STORES.items, id);
}

async function yearContext(fiscalYearId: number) {
  const [items, revenues, expenses, transfers, allocations] = await Promise.all([
    listItems(fiscalYearId), getAllByIndex<any>(STORES.revenues, 'fiscal_year_id', fiscalYearId),
    getAllByIndex<any>(STORES.expenses, 'fiscal_year_id', fiscalYearId), getAllByIndex<any>(STORES.transfers, 'fiscal_year_id', fiscalYearId),
    getAllByIndex<any>(STORES.allocations, 'fiscal_year_id', fiscalYearId),
  ]);
  return { items, revenues, expenses, transfers, allocations };
}
export async function statsForItem(fiscalYearId: number, itemId: number) {
  const { items, revenues, expenses, transfers, allocations } = await yearContext(fiscalYearId);
  const item = items.find((i: any) => Number(i.id) === Number(itemId));
  if (!item) throw new Error('المادة غير موجودة');
  return computeItemStats(item, revenues, expenses, transfers, allocations);
}

// --- الإيرادات ---------------------------------------------------------------------------------------
export async function listRevenues(fiscalYearId: number) { return getAllByIndex(STORES.revenues, 'fiscal_year_id', fiscalYearId); }
export async function addRevenue(data: { fiscal_year_id: number; chapter_id: number; item_id: number; operation_type: 'estimate' | 'collection'; amount_centimes: number; operation_date: string; reference?: string; notes?: string }) {
  if (!data.item_id || !(Number(data.amount_centimes) > 0) || !data.operation_date) throw new Error('المادة والمبلغ الموجب والتاريخ حقول إجبارية');
  if (!['estimate', 'collection'].includes(data.operation_type)) throw new Error('نوع العملية يجب أن يكون تقدير/اعتماد أو تحصيل فعلي فقط');
  return add(STORES.revenues, { ...data, amount_centimes: Math.round(Number(data.amount_centimes)), notes: data.notes || '', reference: data.reference || '', status: 'active', created_by: 'المسيّر المالي', created_at: nowIso() });
}
export async function updateRevenue(id: number, patch: Record<string, any>, _reason?: string) {
  const row = await getById<any>(STORES.revenues, id);
  if (!row) throw new Error('عملية الإيراد غير موجودة');
  if (patch.operation_type !== undefined && !['estimate', 'collection'].includes(patch.operation_type)) throw new Error('نوع العملية يجب أن يكون تقدير/اعتماد أو تحصيل فعلي فقط');
  if (patch.amount_centimes !== undefined) { if (!(Number(patch.amount_centimes) > 0)) throw new Error('المبلغ يجب أن يكون موجباً'); patch.amount_centimes = Math.round(Number(patch.amount_centimes)); }
  return put(STORES.revenues, { ...row, ...patch, id });
}
export async function cancelRevenue(id: number, reason: string) {
  if (!reason) throw new Error('سبب إلغاء عملية الإيراد إجباري');
  const row = await getById<any>(STORES.revenues, id);
  if (!row) throw new Error('عملية الإيراد غير موجودة');
  if (row.status === 'cancelled') throw new Error('العملية ملغاة مسبقاً');
  return put(STORES.revenues, { ...row, status: 'cancelled', cancel_reason: reason, cancelled_by: 'المسيّر المالي', cancelled_at: nowIso() });
}

// --- النفقات -----------------------------------------------------------------------------------------
// نفقة لها رقم حوالة دفع تُعدّ مدفوعة بكامل مبلغها
async function markPaid(row: any) {
  const amount = Number(row.amount_centimes);
  if (row.status !== 'active' || Number(row.paid_centimes) >= amount) return row;
  const updated: any = await put(STORES.expenses, { ...row, committed_centimes: amount, liquidated_centimes: amount, mandated_centimes: amount, paid_centimes: amount, stage: 'payment' });
  await add(STORES.correctionLog, { entity_type: 'expense', entity_id: row.id, action: 'update', old_value: JSON.stringify(row), new_value: JSON.stringify(updated), reason: 'مدفوعة لوجود رقم حوالة الدفع', user_email: 'المسيّر المالي', created_at: nowIso() });
  return updated;
}
export async function listExpenses(fiscalYearId: number) {
  const rows: any[] = await getAllByIndex(STORES.expenses, 'fiscal_year_id', fiscalYearId) as any[];
  return Promise.all(rows.map(async row => {
    if (row.status !== 'active' || Number(row.paid_centimes) >= Number(row.amount_centimes)) return row;
    const tracking: any = await trackingForExpense(row.id);
    return tracking?.payment_order_number?.trim() ? markPaid(row) : row;
  }));
}
export async function addExpense(data: {
  fiscal_year_id: number; chapter_id: number; item_id: number; subject: string; beneficiary?: string;
  amount_centimes: number; committed_centimes?: number; liquidated_centimes?: number; mandated_centimes?: number; paid_centimes?: number;
  stage: string; document_ref?: string; notes?: string; expense_date: string; source: 'full' | 'quick';
  payment_order_number?: string; treasury_check_number?: string; allow_overdraft?: boolean;
}) {
  if (!data.item_id || !data.subject?.trim() || !data.expense_date) throw new Error('المادة وموضوع النفقة والتاريخ الفعلي حقول إجبارية');
  const amount = Math.round(Number(data.amount_centimes));
  if (!(amount > 0)) throw new Error('المبلغ يجب أن يكون موجباً');
  const committed = Math.round(Number(data.committed_centimes ?? amount));
  if (committed > amount) throw new Error('الملتزم به لا يتجاوز مبلغ النفقة');
  const stats = await statsForItem(data.fiscal_year_id, data.item_id);
  if (committed > stats.governingRemaining && !data.allow_overdraft) {
    throw new Error(`تجاوز الاعتماد المتاح: الرصيد المتاح لهذه المادة ${dzd(stats.governingRemaining)}، والمبلغ الملتزم به ${dzd(committed)}. فعّل تجاوز الاعتماد إن رغبت في المتابعة.`);
  }
  const row = await add(STORES.expenses, {
    fiscal_year_id: data.fiscal_year_id, chapter_id: data.chapter_id, item_id: data.item_id, subject: data.subject.trim(),
    beneficiary: data.beneficiary || '', amount_centimes: amount, committed_centimes: committed,
    liquidated_centimes: Math.round(Number(data.liquidated_centimes || 0)), mandated_centimes: Math.round(Number(data.mandated_centimes || 0)), paid_centimes: Math.round(Number(data.paid_centimes || 0)),
    stage: data.stage || 'commitment', document_ref: data.document_ref || '', notes: data.notes || '', expense_date: data.expense_date,
    status: 'active', created_by: 'المسيّر المالي', created_at: nowIso(),
  });
  await add(STORES.paymentTracking, { expense_id: row.id, source: data.source, payment_order_number: data.payment_order_number || '', treasury_check_number: data.treasury_check_number || '', created_at: nowIso() });
  return row;
}
export async function updateExpense(id: number, patch: Record<string, any>, reason: string) {
  if (!reason) throw new Error('سبب التعديل إجباري');
  const row = await getById<any>(STORES.expenses, id);
  if (!row) throw new Error('النفقة غير موجودة');
  const merged = { ...row, ...patch };
  if (Number(merged.amount_centimes) < Number(row.paid_centimes)) throw new Error('لا يمكن إنقاص مبلغ نفقة مدفوعة إلى ما دون المدفوع. استخدم إجراء الإلغاء/القيد العكسي الموثّق.');
  const updated = await put(STORES.expenses, { ...merged, id, updated_by: 'المسيّر المالي' });
  await add(STORES.correctionLog, { entity_type: 'expense', entity_id: id, action: 'update', old_value: JSON.stringify(row), new_value: JSON.stringify(updated), reason, user_email: 'المسيّر المالي', created_at: nowIso() });
  return updated;
}
export async function zeroExpense(id: number, reason: string) {
  if (!reason) throw new Error('سبب التصفير إجباري');
  const row = await getById<any>(STORES.expenses, id);
  if (!row) throw new Error('النفقة غير موجودة');
  const updated = await put(STORES.expenses, { ...row, amount_centimes: 0, committed_centimes: 0, liquidated_centimes: 0, mandated_centimes: 0, paid_centimes: 0, updated_by: 'المسيّر المالي' });
  await add(STORES.correctionLog, { entity_type: 'expense', entity_id: id, action: 'zero', old_value: JSON.stringify(row), new_value: JSON.stringify(updated), reason, user_email: 'المسيّر المالي', created_at: nowIso() });
  return updated;
}
export async function cancelExpense(id: number, reason: string) {
  if (!reason) throw new Error('سبب إلغاء النفقة إجباري');
  const row = await getById<any>(STORES.expenses, id);
  if (!row) throw new Error('النفقة غير موجودة');
  if (row.status === 'cancelled') throw new Error('النفقة ملغاة مسبقاً');
  return put(STORES.expenses, { ...row, status: 'cancelled', cancel_reason: reason, cancelled_by: 'المسيّر المالي', cancelled_at: nowIso() });
}

// --- تتبّع الدفع ----------------------------------------------------------------------------------------
export async function trackingForExpense(expenseId: number) {
  const rows = await getAllByIndex<any>(STORES.paymentTracking, 'expense_id', expenseId);
  return rows[0];
}
export async function setPaymentTracking(expenseId: number, payment_order_number: string, treasury_check_number?: string) {
  if (!payment_order_number?.trim()) throw new Error('رقم حوالة الدفع إجباري');
  const existing = await trackingForExpense(expenseId);
  const row = { id: existing?.id, expense_id: expenseId, payment_order_number: payment_order_number.trim(), treasury_check_number: treasury_check_number?.trim() || '', created_at: existing?.created_at || nowIso(), updated_at: nowIso() };
  const saved = await put(STORES.paymentTracking, row as any);
  const expense: any = await getById(STORES.expenses, expenseId);
  if (expense) await markPaid(expense);
  return saved;
}

// --- التحويلات ------------------------------------------------------------------------------------------
export async function listTransfers(fiscalYearId: number) { return getAllByIndex(STORES.transfers, 'fiscal_year_id', fiscalYearId); }
export async function createTransfer(data: {
  fiscal_year_id: number; transfer_type: 'internal' | 'inter_chapter'; from_chapter_id: number; to_chapter_id: number;
  from_item_id: number; to_item_id: number; amount_centimes: number; transfer_date: string;
  license_number?: string; license_date?: string; license_file_name?: string; license_file_url?: string; notes?: string;
}) {
  const amount = Math.round(Number(data.amount_centimes));
  if (!data.from_item_id || !data.to_item_id || !(amount > 0) || !data.transfer_date) throw new Error('المادة المانحة والمستفيدة والمبلغ الموجب والتاريخ حقول إجبارية');
  if (Number(data.from_item_id) === Number(data.to_item_id)) throw new Error('لا يمكن التحويل من المادة إلى نفسها');
  if (data.transfer_type === 'inter_chapter' && (!data.license_number || !data.license_date)) throw new Error('التحويل بين الأبواب يتطلب رقم وتاريخ ترخيص مديرية التربية');
  const fromStats = await statsForItem(data.fiscal_year_id, data.from_item_id);
  if (amount > fromStats.remaining) throw new Error(`الرصيد المتاح للتحويل من هذه المادة ${dzd(fromStats.remaining)}، أقل من المبلغ المطلوب تحويله.`);
  return add(STORES.transfers, { ...data, amount_centimes: amount, status: 'active', created_by: 'المسيّر المالي', created_at: nowIso() });
}
export async function cancelTransfer(id: number, reason: string) {
  if (!reason) throw new Error('سبب إلغاء التحويل إجباري');
  const row = await getById<any>(STORES.transfers, id);
  if (!row) throw new Error('التحويل غير موجود');
  if (row.status === 'cancelled') throw new Error('التحويل ملغى مسبقاً');
  const beneficiaryStats = await statsForItem(row.fiscal_year_id, row.to_item_id);
  if (!beneficiaryStats.hasAllocation) {
    const after = beneficiaryStats.governingCredit - Number(row.amount_centimes);
    if (after < beneficiaryStats.committed) {
      throw new Error(`لا يمكن إلغاء هذا التحويل: بعد خصم مبلغه (${dzd(Number(row.amount_centimes))}) سيصبح اعتماد المادة المستفيدة ${dzd(after)}، وهو أقل من الملتزم به فيها فعلياً ${dzd(beneficiaryStats.committed)}.`);
    }
  }
  const reversal = await add(STORES.transfers, {
    fiscal_year_id: row.fiscal_year_id, transfer_type: row.transfer_type, from_chapter_id: row.to_chapter_id, to_chapter_id: row.from_chapter_id,
    from_item_id: row.to_item_id, to_item_id: row.from_item_id, amount_centimes: row.amount_centimes, transfer_date: algeriaDateStr(),
    license_number: row.license_number, license_date: row.license_date, notes: `قيد عكسي لإلغاء التحويل رقم ${row.id}: ${reason}`,
    status: 'cancelled', created_by: 'المسيّر المالي', is_reversal: true, reverses_id: row.id, cancel_reason: reason, cancelled_by: 'المسيّر المالي', created_at: nowIso(),
  });
  await put(STORES.transfers, { ...row, status: 'cancelled', cancel_reason: reason, cancelled_by: 'المسيّر المالي', cancelled_at: nowIso() });
  return reversal;
}

// --- التخصيصات ------------------------------------------------------------------------------------------
export async function listAllocations(fiscalYearId: number) { return getAllByIndex(STORES.allocations, 'fiscal_year_id', fiscalYearId); }
export async function addAllocation(data: { fiscal_year_id: number; chapter_id: number; item_id: number; amount_centimes: number; allocation_date: string; notes?: string; meeting_id?: number }) {
  const amount = Math.round(Number(data.amount_centimes));
  if (!data.item_id || !(amount > 0) || !data.allocation_date) throw new Error('المادة والمبلغ الموجب وتاريخ التخصيص حقول إجبارية');
  return add(STORES.allocations, { ...data, amount_centimes: amount, notes: data.notes || '', status: 'active', created_by: 'المسيّر المالي', updated_by: 'المسيّر المالي', created_at: nowIso() });
}
export async function correctAllocationAmount(id: number, newAmountCentimes: number, reason: string) {
  if (!reason || reason.trim().length < 5) throw new Error('سبب التصحيح إجباري، ويجب ألا يقل عن 5 أحرف');
  const row = await getById<any>(STORES.allocations, id);
  if (!row) throw new Error('التخصيص غير موجود');
  if (row.status !== 'active') throw new Error('لا يمكن تصحيح تخصيص غير فعّال');
  const newAmount = Math.round(Number(newAmountCentimes));
  if (!Number.isFinite(newAmount) || newAmount <= 0) throw new Error('المبلغ الجديد يجب أن يكون رقماً صحيحاً موجباً');
  if (newAmount < Number(row.amount_centimes)) {
    const allAllocs = await listAllocations(row.fiscal_year_id);
    const otherAllocated = (allAllocs as any[]).filter(a => a.item_id === row.item_id && a.status === 'active' && a.id !== id).reduce((s, a) => s + Number(a.amount_centimes || 0), 0);
    const expenses = (await listExpenses(row.fiscal_year_id) as any[]).filter(e => e.item_id === row.item_id && e.status === 'active');
    const committed = expenses.reduce((s, e) => s + Number(e.committed_centimes || 0), 0);
    if (otherAllocated + newAmount < committed) {
      throw new Error(`لا يمكن تخفيض المبلغ إلى هذا الحد: المنفق فعلياً على هذه المادة ${dzd(committed)}، فلا يجوز أن يقل مجموع تخصيصاتها الفعّالة عن ${dzd((committed - otherAllocated))}.`);
    }
  }
  const updated = await put(STORES.allocations, { ...row, amount_centimes: newAmount, updated_by: 'المسيّر المالي' });
  await add(STORES.correctionLog, { entity_type: 'allocation', entity_id: id, action: 'amount_correction', old_value: JSON.stringify(row), new_value: JSON.stringify(updated), reason, user_email: 'المسيّر المالي', created_at: nowIso() });
  return updated;
}

// --- اجتماعات المجلس -------------------------------------------------------------------------------------
export async function listCouncilMeetings(fiscalYearId: number) { return getAllByIndex(STORES.councilMeetings, 'fiscal_year_id', fiscalYearId); }
export async function addCouncilMeeting(data: { fiscal_year_id: number; institution_id: number; council_name: string; meeting_date: string; notes?: string }) {
  if (!data.meeting_date) throw new Error('تاريخ اجتماع المجلس إجباري');
  return add(STORES.councilMeetings, { ...data, notes: data.notes || '', status: 'active', created_by: 'المسيّر المالي', created_at: nowIso() });
}
export async function updateCouncilMeeting(id: number, patch: { meeting_date?: string; notes?: string }, reason?: string) {
  const row = await getById<any>(STORES.councilMeetings, id);
  if (!row) throw new Error('الاجتماع غير موجود');
  if (patch.meeting_date !== undefined && patch.meeting_date !== row.meeting_date && !reason) throw new Error('تعديل تاريخ اجتماع المجلس يتطلب سبباً موثَّقاً');
  const updated = await put(STORES.councilMeetings, { ...row, ...patch, id, updated_by: 'المسيّر المالي', updated_at: nowIso() });
  if (patch.meeting_date !== undefined && patch.meeting_date !== row.meeting_date) {
    const allocs = (await listAllocations(row.fiscal_year_id) as any[]).filter(a => a.meeting_id === id);
    for (const a of allocs) await put(STORES.allocations, { ...a, allocation_date: patch.meeting_date, updated_by: 'المسيّر المالي' });
  }
  return updated;
}

// --- سجل التصحيحات --------------------------------------------------------------------------------------
export async function listCorrectionLog(entityType?: string, entityId?: number) {
  const all = await getAll<any>(STORES.correctionLog);
  return all.filter(c => (!entityType || c.entity_type === entityType) && (entityId === undefined || Number(c.entity_id) === Number(entityId)));
}

// =================================================================================================
// النسخ الاحتياطي المحلي (تصدير واستيراد مرن وآمن)
// =================================================================================================
export interface LocalBackup {
  app: 'budget-tasier-local'; version: 1; exported_at: string; institution: any;
  fiscal_years: any[]; chapters: any[]; items: any[]; revenues: any[]; expenses: any[];
  transfers: any[]; allocations: any[]; council_meetings: any[]; correction_log: any[]; payment_tracking: any[];
  revenue_basis?: Record<string, any>;
  print_info?: any;
  shb?: any;
}

export async function exportInstitutionBackup(institutionId: number): Promise<LocalBackup> {
  const institution = await getById<any>(STORES.institutions, institutionId);
  if (!institution) throw new Error('المؤسسة غير موجودة');
  const years = await listFiscalYears(institutionId);
  const yearIds = new Set(years.map((y: any) => y.id));
  const filterByYear = (rows: any[]) => rows.filter(r => yearIds.has(r.fiscal_year_id));

  const [allChapters, allItems, allRevenues, allExpenses, allTransfers, allAllocations, allMeetings, allCorrections, allTracking] = await Promise.all([
    getAll<any>(STORES.chapters), getAll<any>(STORES.items), getAll<any>(STORES.revenues), getAll<any>(STORES.expenses),
    getAll<any>(STORES.transfers), getAll<any>(STORES.allocations), getAll<any>(STORES.councilMeetings),
    getAll<any>(STORES.correctionLog), getAll<any>(STORES.paymentTracking),
  ]);
  const expenses = filterByYear(allExpenses);
  const expenseIds = new Set(expenses.map(e => e.id));

  const revenueBasis: Record<string, any> = {};
  for (const y of years as any[]) {
    const value = await getSetting(`revenue_basis:${y.id}`);
    if (value) revenueBasis[y.id] = value;
  }

  return {
    revenue_basis: revenueBasis,
    print_info: await getSetting(`print_info:${institutionId}`),
    shb: await getSetting(`shb:${institutionId}`),
    app: 'budget-tasier-local', version: 1, exported_at: nowIso(), institution,
    fiscal_years: years, chapters: filterByYear(allChapters), items: filterByYear(allItems),
    revenues: filterByYear(allRevenues), expenses, transfers: filterByYear(allTransfers),
    allocations: filterByYear(allAllocations), council_meetings: filterByYear(allMeetings),
    correction_log: allCorrections.filter(c => c.entity_type === 'expense' ? expenseIds.has(Number(c.entity_id)) : true),
    payment_tracking: allTracking.filter(p => expenseIds.has(p.expense_id)),
  };
}

// استيراد نسخة احتياطية: مرن ومتوافق مع جميع أشكال الملفات الاحتياطية مع حماية ضد الحقول الفارغة
export async function importInstitutionBackup(institutionId: number, rawBackup: any) {
  const backup = rawBackup?.data ?? rawBackup?.backup ?? rawBackup;

  if (!backup || (!Array.isArray(backup.fiscal_years) && backup.app !== 'budget-tasier-local')) {
    throw new Error('ملف النسخة الاحتياطية غير صالح أو غير متوافق مع هذا التطبيق');
  }

  const fiscalYears = Array.isArray(backup.fiscal_years) ? backup.fiscal_years : [];
  const chapters = Array.isArray(backup.chapters) ? backup.chapters : [];
  const items = Array.isArray(backup.items) ? backup.items : [];
  const revenues = Array.isArray(backup.revenues) ? backup.revenues : [];
  const expenses = Array.isArray(backup.expenses) ? backup.expenses : [];
  const transfers = Array.isArray(backup.transfers) ? backup.transfers : [];
  const allocations = Array.isArray(backup.allocations) ? backup.allocations : [];
  const councilMeetings = Array.isArray(backup.council_meetings) ? backup.council_meetings : [];
  const paymentTracking = Array.isArray(backup.payment_tracking) ? backup.payment_tracking : [];
  const correctionLog = Array.isArray(backup.correction_log) ? backup.correction_log : [];

  const safetySnapshot = await exportInstitutionBackup(institutionId).catch(() => null);
  try {
    const years = await listFiscalYears(institutionId);
    for (const y of years) {
      const existingChapters = (await listChapters(y.id)) as any[];
      for (const c of existingChapters) await remove(STORES.chapters, c.id).catch(() => {});
      const existingItems = (await listItems(y.id)) as any[];
      for (const it of existingItems) await remove(STORES.items, it.id).catch(() => {});
      for (const store of [STORES.revenues, STORES.expenses, STORES.transfers, STORES.allocations, STORES.councilMeetings] as StoreName[]) {
        const rows = await getAllByIndex<any>(store, 'fiscal_year_id', y.id);
        for (const r of rows) await remove(store, r.id).catch(() => {});
      }
      await remove(STORES.fiscalYears, y.id).catch(() => {});
    }

  const shbIds = new Map<any, any>();
  if (backup.print_info) await setSetting(`print_info:${institutionId}`, backup.print_info);
    const yearIdMap = new Map<number, number>();
    for (const y of fiscalYears) {
      const { id: oldId, ...rest } = y;
      const created = await add(STORES.fiscalYears, { ...rest, institution_id: institutionId });
      yearIdMap.set(oldId, Number(created.id));
      const basis = backup.revenue_basis?.[oldId];
      if (basis) await setSetting(`revenue_basis:${created.id}`, basis);
      shbIds.set(String(oldId), created.id);
    }
    if (backup.shb) {
      const branches = Object.fromEntries(Object.entries(backup.shb.branches || {}).map(([id, v]) => [shbIds.get(id) ?? id, v]));
      await setSetting(`shb:${institutionId}`, { ...backup.shb, branches });
    }
    const chapterIdMap = new Map<number, number>();
    for (const c of chapters) {
      const { id: oldId, ...rest } = c;
      const created = await add(STORES.chapters, { ...rest, fiscal_year_id: yearIdMap.get(c.fiscal_year_id) ?? c.fiscal_year_id, institution_id: institutionId });
      chapterIdMap.set(oldId, Number(created.id));
    }
    const itemIdMap = new Map<number, number>();
    for (const it of items) {
      const { id: oldId, ...rest } = it;
      const created = await add(STORES.items, { ...rest, fiscal_year_id: yearIdMap.get(it.fiscal_year_id) ?? it.fiscal_year_id, chapter_id: chapterIdMap.get(it.chapter_id) ?? it.chapter_id });
      itemIdMap.set(oldId, Number(created.id));
    }
    const expenseIdMap = new Map<number, number>();
    for (const r of revenues) { const { id, ...rest } = r; await add(STORES.revenues, { ...rest, fiscal_year_id: yearIdMap.get(r.fiscal_year_id) ?? r.fiscal_year_id, chapter_id: chapterIdMap.get(r.chapter_id) ?? r.chapter_id, item_id: itemIdMap.get(r.item_id) ?? r.item_id }); }
    for (const e of expenses) { const { id: oldId, ...rest } = e; const created = await add(STORES.expenses, { ...rest, fiscal_year_id: yearIdMap.get(e.fiscal_year_id) ?? e.fiscal_year_id, chapter_id: chapterIdMap.get(e.chapter_id) ?? e.chapter_id, item_id: itemIdMap.get(e.item_id) ?? e.item_id }); expenseIdMap.set(oldId, Number(created.id)); }
    for (const t of transfers) { const { id, ...rest } = t; await add(STORES.transfers, { ...rest, fiscal_year_id: yearIdMap.get(t.fiscal_year_id) ?? t.fiscal_year_id, from_chapter_id: chapterIdMap.get(t.from_chapter_id) ?? t.from_chapter_id, to_chapter_id: chapterIdMap.get(t.to_chapter_id) ?? t.to_chapter_id, from_item_id: itemIdMap.get(t.from_item_id) ?? t.from_item_id, to_item_id: itemIdMap.get(t.to_item_id) ?? t.to_item_id }); }
    for (const a of allocations) { const { id, ...rest } = a; await add(STORES.allocations, { ...rest, fiscal_year_id: yearIdMap.get(a.fiscal_year_id) ?? a.fiscal_year_id, chapter_id: chapterIdMap.get(a.chapter_id) ?? a.chapter_id, item_id: itemIdMap.get(a.item_id) ?? a.item_id, updated_by: 'المسيّر المالي' }); }
    for (const m of councilMeetings) { const { id, ...rest } = m; await add(STORES.councilMeetings, { ...rest, fiscal_year_id: yearIdMap.get(m.fiscal_year_id) ?? m.fiscal_year_id, institution_id: institutionId }); }
    for (const p of paymentTracking) { const { id, ...rest } = p; await add(STORES.paymentTracking, { ...rest, expense_id: expenseIdMap.get(p.expense_id) ?? p.expense_id }); }
    for (const c of correctionLog) { const { id, ...rest } = c; await add(STORES.correctionLog, { ...rest, entity_id: c.entity_type === 'expense' ? (expenseIdMap.get(c.entity_id) ?? c.entity_id) : c.entity_id }); }

    return { ok: true };
  } catch (err: any) {
    if (safetySnapshot) {
      try { await importInstitutionBackup(institutionId, safetySnapshot); } catch { /* best effort */ }
    }
    throw new Error(`فشل الاستيراد (${err.message}) — تمت محاولة استعادة البيانات القديمة تلقائياً.`);
  }
}


// =================================================================================================
// استبعاد بند «الكتاب المدرسي» من الإيرادات (تعطيل/إخفاء دون حذف السجلات التاريخية)
// =================================================================================================
export function isTextbookRevenueItem(item: { title?: string; code?: string } | null | undefined): boolean {
  if (!item) return false;
  const title = (item.title || '').trim();
  return title.includes('الكتاب المدرسي') || title.includes('كتاب مدرسي');
}

// =================================================================================================
// تخصيص الحساب 512 (مبالغ في انتظار التخصيص) بترخيص المديرية — مرن دون حصر بالباب 07
// =================================================================================================
export type Account512TargetType = 'budget_chapter_article' | 'extrabudgetary_target';

export interface Account512AllocationInput {
  allocationId: string;
  institutionId: number;
  fiscalYear: string;           // مثال: "2026"
  amount: number;               // مبلغ التخصيص الموجب (دج)
  authorizationRef: string;     // رقم/مرجع ترخيص المديرية (إلزامي)
  authorizationDate: string;    // تاريخ الترخيص YYYY-MM-DD
  targetType: Account512TargetType;
  chapterCode?: string;         // أي باب داخل الميزانية عند اختيار budget_chapter_article
  articleCode?: string;         // المادة إن وجدت
  externalTargetLabel?: string; // وجهة خارج الأبواب عند اختيار extrabudgetary_target
  notes?: string;
}

export interface Directorate512AuditRecord extends Account512AllocationInput {
  id?: number;
  idempotencyKey: string;
  createdAt: string;
  status: 'allocated';
  balanceBefore: number;
  balanceAfter: number;
}

export interface AllocationGuardState {
  current512Balance: number;
  existingKeys: Set<string>;
}

export function buildAllocationKey(input: Account512AllocationInput): string {
  const ref = input.authorizationRef.trim().toUpperCase();
  const target =
    input.targetType === 'budget_chapter_article'
      ? `${(input.chapterCode ?? '').trim()}:${(input.articleCode ?? '').trim()}`
      : (input.externalTargetLabel ?? '').trim().toUpperCase();
  return `${input.institutionId}|${input.fiscalYear.trim()}|${ref}|${target}|${input.amount.toFixed(2)}`;
}

export function validate512Allocation(
  input: Account512AllocationInput,
  state: AllocationGuardState
): { ok: true; key: string } | { ok: false; reason: string } {
  if (!(input.amount > 0)) {
    return { ok: false, reason: 'مبلغ التخصيص يجب أن يكون أكبر من الصفر.' };
  }
  if (!input.authorizationRef.trim()) {
    return { ok: false, reason: 'رقم/مرجع ترخيص المديرية إلزامي.' };
  }
  if (!input.authorizationDate.trim()) {
    return { ok: false, reason: 'تاريخ ترخيص المديرية إلزامي.' };
  }
  if (input.targetType === 'budget_chapter_article' && !input.chapterCode?.trim()) {
    return { ok: false, reason: 'يجب تحديد الباب عند التخصيص داخل الميزانية.' };
  }
  if (input.targetType === 'extrabudgetary_target' && !input.externalTargetLabel?.trim()) {
    return { ok: false, reason: 'يجب تحديد الوجهة خارج الأبواب.' };
  }
  if (input.amount > state.current512Balance) {
    return {
      ok: false,
      reason: 'المبلغ يتجاوز الرصيد المتاح في الحساب 512 (يُمنع الرصيد السالب).',
    };
  }

  const key = buildAllocationKey(input);
  if (state.existingKeys.has(key)) {
    return {
      ok: false,
      reason: 'تم تسجيل هذا التخصيص مسبقاً بنفس مرجع الترخيص والوجهة والمبلغ.',
    };
  }

  return { ok: true, key };
}

export async function list512Authorizations(
  institutionId: number,
  fiscalYear?: string
): Promise<Directorate512AuditRecord[]> {
  const rows = await getAllByIndex<Directorate512AuditRecord>(
    STORES.directorate512Authorizations,
    'institutionId',
    institutionId
  );
  return rows
    .filter((r) => !fiscalYear || String(r.fiscalYear) === String(fiscalYear))
    .sort((a, b) => new Date(b.createdAt).getTime() - new Date(a.createdAt).getTime());
}

export async function computeShb512AvailableCentimes(institutionId: number): Promise<number> {
  const shb = (await getSetting<any>(`shb:${institutionId}`)) || { rows: [] };
  const rows = Array.isArray(shb.rows) ? shb.rows : [];
  return rows
    .filter((r: any) => r.account === '512')
    .reduce((sum: number, r: any) => {
      const paid = Array.isArray(r.payments)
        ? r.payments.reduce((t: number, p: any) => t + Number(p.amount || 0), 0)
        : 0;
      return sum + Math.max(0, Number(r.amount || 0) - paid);
    }, 0);
}

export async function allocateAccount512WithAudit(
  input: Account512AllocationInput
): Promise<{ ok: true; record: Directorate512AuditRecord } | { ok: false; reason: string }> {
  const currentCentimes = await computeShb512AvailableCentimes(input.institutionId);
  const current512Balance = Number((currentCentimes / 100).toFixed(2));
  const existing = await list512Authorizations(input.institutionId, input.fiscalYear);
  const existingKeys = new Set(existing.map((e) => e.idempotencyKey));

  const check = validate512Allocation(input, { current512Balance, existingKeys });
  if (!check.ok) return check;

  const amountCentimes = Math.round(input.amount * 100);
  const balanceAfter = Number((current512Balance - input.amount).toFixed(2));
  if (balanceAfter < 0) {
    return { ok: false, reason: 'تعذر التنفيذ: النتيجة ستؤدي إلى رصيد سالب في الحساب 512.' };
  }

  // خصم آمن من وصولات الحساب 512 (الأقدم أولاً) مع إبقاء السجل المستقل لـ 511 و513 ودعم المكتبات
  const shbKey = `shb:${input.institutionId}`;
  const shb = (await getSetting<any>(shbKey)) || { treasury: '', rows: [], branches: {} };
  let leftToDeduct = amountCentimes;
  const targetLabel =
    input.targetType === 'budget_chapter_article'
      ? `تخصيص لـ باب ${input.chapterCode}${input.articleCode ? ` / مادة ${input.articleCode}` : ''} (ترخيص ${input.authorizationRef.trim()})`
      : `تخصيص خارج الأبواب: ${input.externalTargetLabel} (ترخيص ${input.authorizationRef.trim()})`;

  const updatedRows = (shb.rows || []).map((r: any) => {
    if (r.account !== '512' || leftToDeduct <= 0) return r;
    const paid = Array.isArray(r.payments)
      ? r.payments.reduce((t: number, p: any) => t + Number(p.amount || 0), 0)
      : 0;
    const available = Math.max(0, Number(r.amount || 0) - paid);
    if (available <= 0) return r;
    const take = Math.min(available, leftToDeduct);
    leftToDeduct -= take;
    return {
      ...r,
      payments: [
        ...(r.payments || []),
        { date: input.authorizationDate, amount: take, note: targetLabel },
      ],
    };
  });

  if (leftToDeduct > 0) {
    return { ok: false, reason: 'الرصيد الفعلي المتاح في وصولات 512 غير كافٍ لإتمام الخصم.' };
  }

  await setSetting(shbKey, { ...shb, rows: updatedRows });

  const record: Directorate512AuditRecord = {
    ...input,
    authorizationRef: input.authorizationRef.trim(),
    idempotencyKey: check.key,
    createdAt: nowIso(),
    status: 'allocated',
    balanceBefore: current512Balance,
    balanceAfter,
  };

  await add(STORES.directorate512Authorizations, record);
  return { ok: true, record };
}

// =================================================================================================
// النسخ الاحتياطية التلقائية المحلية (آخر 5 نسخ مجمّعة خلال دقيقة)
// =================================================================================================
export const MAX_AUTO_BACKUPS = 5;
const AUTO_BACKUP_DEBOUNCE_MS = 60_000;

export interface AutoBackupEntry {
  id?: number;
  institution_id: number;
  created_at: string;
  label: string;
  data: LocalBackup;
}

export async function listAutoBackups(institutionId: number): Promise<AutoBackupEntry[]> {
  const rows = await getAllByIndex<AutoBackupEntry>(
    STORES.autoBackups,
    'institution_id',
    institutionId
  );
  return rows.sort((a, b) => new Date(b.created_at).getTime() - new Date(a.created_at).getTime());
}

export async function recordAutoBackup(institutionId: number, label = 'حفظ تلقائي'): Promise<AutoBackupEntry[]> {
  const backup = await exportInstitutionBackup(institutionId);
  const existing = await listAutoBackups(institutionId);
  const now = Date.now();

  if (existing.length > 0 && now - new Date(existing[0].created_at).getTime() < AUTO_BACKUP_DEBOUNCE_MS) {
    const updated: AutoBackupEntry = {
      ...existing[0],
      created_at: nowIso(),
      label,
      data: backup,
    };
    await put(STORES.autoBackups, updated);
  } else {
    await add(STORES.autoBackups, {
      institution_id: institutionId,
      created_at: nowIso(),
      label,
      data: backup,
    });
  }

  const refreshed = await listAutoBackups(institutionId);
  if (refreshed.length > MAX_AUTO_BACKUPS) {
    for (const old of refreshed.slice(MAX_AUTO_BACKUPS)) {
      if (old.id !== undefined) await remove(STORES.autoBackups, old.id);
    }
  }
  return listAutoBackups(institutionId);
}

export async function restoreAutoBackup(institutionId: number, backupId: number) {
  const entry = await getById<AutoBackupEntry>(STORES.autoBackups, backupId);
  if (!entry || entry.institution_id !== institutionId) {
    throw new Error('النسخة التلقائية غير موجودة لهذه المؤسسة');
  }
  return importInstitutionBackup(institutionId, entry.data);
}
