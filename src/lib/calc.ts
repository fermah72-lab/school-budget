export type ItemStatus = 'unset' | 'available' | 'low' | 'depleted' | 'overrun';

export interface ItemStats {
  initial: number; transferIn: number; transferOut: number; finalCredit: number;
  estimated: number; collected: number; committed: number; liquidated: number; mandated: number; paid: number;
  remaining: number; remainingToCollect: number; consumptionPct: number;
  // Fund-allocation layer (التوزيع/التخصيص): distinct from budgeted credit, filled only when
  // active fund_allocations rows target this item (section 2 of the allocation module).
  allocated: number; allocationRemaining: number; hasAllocation: boolean;
  // The balance that actually governs expense registration: the allocation balance when the
  // item has been allocated funds, otherwise the ordinary budget-credit balance — so schools
  // that never use the allocation workflow keep behaving exactly as before.
  governingCredit: number; governingRemaining: number; governingPct: number; status: ItemStatus;
  // Confirmed figures based solely on actual payments (المدفوعة فعلياً) — never on the tentative
  // committed estimate (الملتزم به التقديري). These are the "مؤكد" indicators the dashboard must
  // rely on by default; committed-based figures above remain available only as a hidden, optional,
  // reference/reminder view and must never feed these confirmed numbers.
  confirmedRemaining: number; confirmedConsumptionPct: number;
  // الرصيد غير المدفوع من الالتزامات السابقة (committed − paid) — يمثّل المبالغ المحجوزة
  // فعلاً من الرصيد لالتزامات قائمة لم تُدفع بعد، سواء كلياً أو جزئياً — المطلوب صراحةً عرضه
  // عند اختيار الباب والمادة في شاشة «إجراء نفقة».
  unpaidCommitted: number;
  // نسخة "مؤكَّدة" (مبنية على المدفوع فعلياً paid، لا الملتزم به التقديري) من governingRemaining/
  // governingPct — تصحيح عرض فقط: confirmedRemaining/confirmedConsumptionPct أعلاه كانا يُحسَبان
  // دائماً من finalCredit (الاعتماد الموازَناتي الخام)، متجاهلين تماماً طبقة التخصيص (fund_allocations)،
  // فتظهر مادة نفقات اعتمادها الأصلي 0 لكن مخصَّص لها مبلغ فعلي بـ"متبقٍ مؤكَّد" سالب كبير ونسبة
  // استهلاك 0% رغم دفع جزء حقيقي منها. الحساب هنا مطابق لنمط governingCredit/governingRemaining/
  // governingPct الموجود أصلاً (المخصَّص إن وُجد تخصيص فعلي، وإلا الاعتماد الخام)، فلا يتغيّر شيء
  // لمادة بلا تخصيص إطلاقاً.
  governingConfirmedRemaining: number; governingConfirmedPct: number;
}

function statusFor(governingCredit: number, governingRemaining: number, pct: number): ItemStatus {
  if (governingCredit <= 0) return 'unset';
  if (governingRemaining < 0) return 'overrun';
  if (governingRemaining === 0) return 'depleted';
  if (pct >= 80) return 'low';
  return 'available';
}

export function computeItemStats(item: any, revenues: any[], expenses: any[], transfers: any[], allocations: any[] = []): ItemStats {
  const initial = Number(item.initial_credit_centimes) || 0;
  let transferIn = 0, transferOut = 0;
  for (const t of transfers) {
    if (t.status !== 'active') continue;
    if (Number(t.to_item_id) === Number(item.id)) transferIn += Number(t.amount_centimes) || 0;
    if (Number(t.from_item_id) === Number(item.id)) transferOut += Number(t.amount_centimes) || 0;
  }
  const finalCredit = initial + transferIn - transferOut;
  let estimated = 0, collected = 0;
  for (const r of revenues) {
    if (r.status !== 'active' || Number(r.item_id) !== Number(item.id)) continue;
    if (r.operation_type === 'estimate') estimated += Number(r.amount_centimes) || 0;
    else collected += Number(r.amount_centimes) || 0;
  }
  let committed = 0, liquidated = 0, mandated = 0, paid = 0;
  for (const e of expenses) {
    if (e.status !== 'active' || Number(e.item_id) !== Number(item.id)) continue;
    committed += Number(e.committed_centimes) || 0;
    liquidated += Number(e.liquidated_centimes) || 0;
    mandated += Number(e.mandated_centimes) || 0;
    paid += Number(e.paid_centimes) || 0;
  }
  const remaining = finalCredit - committed;
  const base = estimated > 0 ? estimated : finalCredit;
  const remainingToCollect = base - collected;
  const consumptionPct = finalCredit > 0 ? Math.round((committed / finalCredit) * 1000) / 10 : 0;
  // Confirmed balance/consumption derived strictly from actual payments — committed (tentative,
  // often unknown precisely at order time) never enters these two figures.
  const confirmedRemaining = finalCredit - paid;
  const confirmedConsumptionPct = finalCredit > 0 ? Math.round((paid / finalCredit) * 1000) / 10 : 0;

  let allocated = 0; let hasAllocation = false;
  for (const a of allocations) {
    if (a.status !== 'active' || Number(a.item_id) !== Number(item.id)) continue;
    allocated += Number(a.amount_centimes) || 0; hasAllocation = true;
  }
  const allocationRemaining = allocated - committed;
  const governingCredit = hasAllocation ? allocated : finalCredit;
  const governingRemaining = hasAllocation ? allocationRemaining : remaining;
  const governingPct = governingCredit > 0 ? Math.round((committed / governingCredit) * 1000) / 10 : 0;
  const status = statusFor(governingCredit, governingRemaining, governingPct);

  const unpaidCommitted = committed - paid;
  const governingConfirmedRemaining = governingCredit - paid;
  const governingConfirmedPct = governingCredit > 0 ? Math.round((paid / governingCredit) * 1000) / 10 : 0;
  return {
    initial, transferIn, transferOut, finalCredit, estimated, collected, committed, liquidated, mandated, paid,
    remaining, remainingToCollect, consumptionPct, allocated, allocationRemaining, hasAllocation,
    governingCredit, governingRemaining, governingPct, status,
    confirmedRemaining, confirmedConsumptionPct, unpaidCommitted,
    governingConfirmedRemaining, governingConfirmedPct,
  };
}

// Official ordering per the 2019 budget nomenclature (مدونة الميزانية لسنة 2019): chapters in
// their registered sort_order/code, and — within each chapter — items in their registered
// sort_order/code. Never alphabetical, never by insertion date, never by amount. Used everywhere
// budget items are listed grouped by chapter (credits/allocation screens, exports, reports) so a
// flat items array fetched from the API (which can tie-break arbitrarily across chapters sharing
// the same per-chapter sort_order, e.g. every chapter's first item is sort_order=1) always renders
// in the correct official sequence instead of interleaving across chapters.
function chapterRank(chapters: any[], chapterId: any) {
  const c = chapters.find((x: any) => x.id === Number(chapterId));
  if (!c) return [Number.MAX_SAFE_INTEGER, ''];
  return [Number(c.sort_order) || 0, String(c.code || '')];
}
export function sortItemsOfficialOrder<T extends { chapter_id: any; sort_order?: any; code?: any }>(items: T[], chapters: any[]): T[] {
  return [...items].sort((a, b) => {
    const [caRank, caCode] = chapterRank(chapters, a.chapter_id);
    const [cbRank, cbCode] = chapterRank(chapters, b.chapter_id);
    if (caRank !== cbRank) return (caRank as number) - (cbRank as number);
    if (caCode !== cbCode) return String(caCode).localeCompare(String(cbCode));
    const ia = Number(a.sort_order) || 0, ib = Number(b.sort_order) || 0;
    if (ia !== ib) return ia - ib;
    return String(a.code || '').localeCompare(String(b.code || ''));
  });
}
export function sortChaptersOfficialOrder<T extends { sort_order?: any; code?: any }>(chapters: T[]): T[] {
  return [...chapters].sort((a, b) => {
    const ia = Number(a.sort_order) || 0, ib = Number(b.sort_order) || 0;
    if (ia !== ib) return ia - ib;
    return String(a.code || '').localeCompare(String(b.code || ''));
  });
}

export function sumStats(list: ItemStats[]): ItemStats {
  const s: any = {
    initial: 0, transferIn: 0, transferOut: 0, finalCredit: 0, estimated: 0, collected: 0, committed: 0, liquidated: 0, mandated: 0, paid: 0,
    remaining: 0, remainingToCollect: 0, consumptionPct: 0, allocated: 0, allocationRemaining: 0, governingCredit: 0, governingRemaining: 0, governingPct: 0,
    confirmedRemaining: 0, confirmedConsumptionPct: 0, unpaidCommitted: 0, governingConfirmedRemaining: 0, governingConfirmedPct: 0,
  };
  let anyAllocation = false;
  for (const x of list) {
    for (const k of Object.keys(s)) s[k] += Number((x as any)[k]) || 0;
    if ((x as any).hasAllocation) anyAllocation = true;
  }
  s.consumptionPct = s.finalCredit > 0 ? Math.round((s.committed / s.finalCredit) * 1000) / 10 : 0;
  s.governingPct = s.governingCredit > 0 ? Math.round((s.committed / s.governingCredit) * 1000) / 10 : 0;
  s.confirmedConsumptionPct = s.finalCredit > 0 ? Math.round((s.paid / s.finalCredit) * 1000) / 10 : 0;
  s.governingConfirmedPct = s.governingCredit > 0 ? Math.round((s.paid / s.governingCredit) * 1000) / 10 : 0;
  s.hasAllocation = anyAllocation;
  s.status = statusFor(s.governingCredit, s.governingRemaining, s.governingPct);
  return s as ItemStats;
}

export interface DistributionSummary {
  revenueCollected: number; distributionBase: number; expenseDistributed: number;
  remainingToDistribute: number; distributedPct: number; isOverrun: boolean; hasManualPool: boolean;
}

// مصدر برمجي موحَّد وحيد لحساب «الاعتماد الكلي المخصص للنفقات» (= السقف القابل للتوزيع: سقف يدوي
// مُعلَن صراحة عبر credit_declarations، وإلا تلقائياً مجموع الإيرادات المحصَّلة فعلياً) و«الاعتماد
// الموزَّع فعلياً على أبواب ومواد النفقات» (= مجموع fund_allocations الفعّالة) — تستعمله كل من لوحة
// القيادة وواجهة «تخصيص اعتمادات النفقات» حرفياً، فلا يمكن لرقم أن يختلف بين الشاشتين لنفس البيانات.
export function computeDistributionSummary(revenueItemStats: ItemStats[], expensePool: any, allocations: any[]): DistributionSummary {
  const revStats = sumStats(revenueItemStats);
  const revenueCollected = revStats.collected;
  const hasManualPool = !!expensePool && Number(expensePool.total_centimes) > 0;
  const distributionBase = hasManualPool ? Number(expensePool.total_centimes) : revenueCollected;
  const expenseDistributed = (allocations || []).filter((a: any) => a.status === 'active').reduce((s: number, a: any) => s + Number(a.amount_centimes || 0), 0);
  const remainingToDistribute = distributionBase - expenseDistributed;
  const distributedPct = distributionBase > 0 ? Math.round((expenseDistributed / distributionBase) * 1000) / 10 : 0;
  const isOverrun = remainingToDistribute < 0;
  return { revenueCollected, distributionBase, expenseDistributed, remainingToDistribute, distributedPct, isOverrun, hasManualPool };
}
