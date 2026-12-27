export type ItemStatus = 'unset' | 'available' | 'low' | 'depleted' | 'overrun';

export interface ItemStats {
  initial: number; transferIn: number; transferOut: number; finalCredit: number;
  estimated: number; collected: number; committed: number; liquidated: number; mandated: number; paid: number;
  remaining: number; remainingToCollect: number; consumptionPct: number;
  allocated: number; allocationRemaining: number; hasAllocation: boolean;
  governingCredit: number; governingRemaining: number; governingPct: number; status: ItemStatus;
  confirmedRemaining: number; confirmedConsumptionPct: number;
  unpaidCommitted: number;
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
  const rawInitial = Number(item.initial_credit_centimes) || 0;
  let transferIn = 0, transferOut = 0;
  for (const t of transfers) {
    if (t.status !== 'active') continue;
    if (Number(t.to_item_id) === Number(item.id)) transferIn += Number(t.amount_centimes) || 0;
    if (Number(t.from_item_id) === Number(item.id)) transferOut += Number(t.amount_centimes) || 0;
  }

  let allocated = 0;
  let hasAllocation = false;
  for (const a of allocations) {
    if (a.status !== 'active' || Number(a.item_id) !== Number(item.id)) continue;
    allocated += Number(a.amount_centimes) || 0;
    hasAllocation = true;
  }

  // إصلاح التوازن المحاسبي لعمود "أصلي" في التقارير وExcel:
  // إذا كان الاعتماد الأولي الخام 0 ولكن وُجد تخصيص فعلي (allocation)، يُعتمد المبلغ المخصَّص كاعتماد أصلي
  // حتى تتوازن معادلة (أصلي + وارد - صادر = نهائي) في كل الجداول والتصديرات.
  const initial = rawInitial > 0 ? rawInitial : (hasAllocation ? allocated : 0);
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
  const confirmedRemaining = finalCredit - paid;
  const confirmedConsumptionPct = finalCredit > 0 ? Math.round((paid / finalCredit) * 1000) / 10 : 0;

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

// دوال مساعدة وفق المنشور الوزاري رقم 13/2026 المؤرخ في 15 فبراير 2026
// تعريفات سنوية لكل تلميذ بالسنتيم (قابلة للتعديل من الواجهة) — تُراجع مع المنشور 13/2026
export const DEFAULT_PUPIL_RATES = { stateBoarder: 2304000, stateHalf: 1260000, familyBoarder: 129600, familyHalf: 64800 };
export type PupilRates = typeof DEFAULT_PUPIL_RATES;
export interface PupilCounts { boarderGranted: number; boarderPaying: number; halfGranted: number; halfPaying: number; }

export function computePupilRevenue(n: PupilCounts, r: PupilRates = DEFAULT_PUPIL_RATES) {
  const state = (n.boarderGranted + n.boarderPaying) * r.stateBoarder + (n.halfGranted + n.halfPaying) * r.stateHalf;
  const grants = n.boarderGranted * r.familyBoarder + n.halfGranted * r.familyHalf;
  const families = n.boarderPaying * r.familyBoarder + n.halfPaying * r.familyHalf;
  return { state, grants, families, total: state + grants + families };
}

export function calcCatering2026Centimes(boardersCount: number, halfBoardersCount: number): number {
  return computePupilRevenue({ boarderGranted: 0, boarderPaying: Math.max(0, Number(boardersCount) || 0), halfGranted: 0, halfPaying: Math.max(0, Number(halfBoardersCount) || 0) }).total;
}

// فحص نسبة التكاليف الملحقة (الباب 02) بشكل إرشادي مرن:
// يُسمح بنسبة أقل من 35% بترخيص من الوصاية متى كانت كافية لتغطية الاحتياجات الفعلية.
export function checkUtilitiesShare2026(
  utilitiesCreditCentimes: number,
  totalOperatingCreditCentimes: number,
  approvedMinPct = 35
) {
  const sharePct = totalOperatingCreditCentimes > 0
    ? Math.round((utilitiesCreditCentimes / totalOperatingCreditCentimes) * 1000) / 10
    : 0;
  const isBelowReference = totalOperatingCreditCentimes > 0 && sharePct < approvedMinPct;
  return {
    sharePct,
    referencePct: approvedMinPct,
    isCompliant: true, // غير حاجب للعمل: يُسمح بنسبة أقل بترخيص الوصاية
    needsAuthorityApproval: isBelowReference,
    note: isBelowReference
      ? `النسبة الحالية (${sharePct}%) أقل من النسبة المرجعية (${approvedMinPct}%) — تأكد من توفر ترخيص الوصاية وكفايتها لتغطية الاحتياجات الفعلية.`
      : `النسبة الحالية (${sharePct}%) مطابقة للنسبة المرجعية أو تفوقها.`,
  };
}
