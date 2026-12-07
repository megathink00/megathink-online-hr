// Megathink Online HR — 計糧引擎（獨立版）
// 純函數，冇任何網絡／Drive／登入依賴，可以喺前端做預覽，
// 但正式計數以 Google Apps Script 後端為準（後端會再用同一套邏輯計一次）。
// 規則來源：SPEC.md（來源：MEMORY.md、payroll-teacher-alias-draft.md、
// payroll-audit-2026-12-04.md）。唔好喺呢度改規則而不改 SPEC.md。

'use strict';

// ---- 通用 ----

function round1(x) { return Math.round((x + Number.EPSILON) * 10) / 10; }
function roundInt(x) { return Math.round(x); }

// 銀行手續費／堂：((套票堂數 × 每堂學費 × 3.4%) + $2.35) / 套票堂數
function chargePerLesson(fee, packageLessons) {
  return ((packageLessons * fee * 0.034) + 2.35) / packageLessons;
}
function netPerLesson(fee, packageLessons) {
  return fee - chargePerLesson(fee, packageLessons);
}

// ---- 數學累計 ----
// 只有課程名以 Maths 開頭（Maths-xxx、Maths Mock-006）先計。
// 計入：有薪、按百分比計嘅數學堂。唔計：Availability／Trial／IT Support／
// Curtis／Sanko 固定堂／固定金額堂／時薪堂。
function isMathsCourse(courseName) {
  return typeof courseName === 'string' && courseName.trim().startsWith('Maths');
}
function mathsTier(totalMathsLessons) {
  if (totalMathsLessons <= 15) return 0.50;
  if (totalMathsLessons <= 35) return 0.55;
  return 0.60; // >=36，超過 100 堂維持最高級
}

// 數一數嗰位老師嗰個月嘅數學累計堂數。
// lessons: [{course, tutor, status, kind}]，status='paid' 先計，kind='percentage' 先計。
function countMathsCumulative(lessons, tutor) {
  let n = 0;
  for (const l of lessons) {
    if (l.tutor !== tutor) continue;
    if (l.status !== 'paid') continue;
    if (l.kind && l.kind !== 'percentage') continue;
    if (!isMathsCourse(l.course)) continue;
    n += l.lessons || 0;
  }
  return n;
}

// ---- 分成判斷 ----
// rule: {kind: 'progressive'|'fixed-split'|'fixed-amount'|'hourly',
//         tiers:[{upTo,split}], fixedSplit, fixedAmount, hourlyRates}
// 判斷準則（SPEC §4）：有 15／35／100 三級先係累進；得一級（100）就係固定。
// 固定分成課程：唔睇堂數，用 fixedSplit（60% 或 70%），唔可以用數學累計。
function splitForCourse(rule, mathsCumulative) {
  if (!rule) return { found: false };
  if (rule.kind === 'fixed-amount') return { found: true, kind: 'fixed-amount', amountPerLesson: rule.fixedAmount };
  if (rule.kind === 'hourly') return { found: true, kind: 'hourly', hourlyRates: rule.hourlyRates };
  if (rule.kind === 'fixed-split') return { found: true, kind: 'fixed-split', split: rule.fixedSplit };
  if (rule.kind === 'progressive') {
    return { found: true, kind: 'progressive', split: mathsTier(mathsCumulative) };
  }
  return { found: false };
}

// ---- 每科計數 ----
// lessonGroup: {tutor, course, fee, packageLessons, lessons, rule}
// 傳回 {subtotal1dp, exact, splitUsed, note}
function calcCourse(group, mathsCumulative) {
  const { fee, packageLessons, lessons, rule } = group;
  // Sanko 例外：見 calcTeacher 之前已經處理，唔會入到呢度。
  const s = splitForCourse(rule, mathsCumulative);
  if (!s.found) return { found: false, course: group.course };
  if (s.kind === 'fixed-amount') {
    const exact = s.amountPerLesson * lessons;
    return { found: true, kind: 'fixed-amount', exact, subtotal1dp: round1(exact), splitUsed: null, note: `固定 $${s.amountPerLesson}／堂 × ${lessons} 堂` };
  }
  if (s.kind === 'hourly') {
    // 時薪制：hourlyRates 由年級決定，呢度用傳入嘅每小時費率計（grade 已喺 rule 入面對好）。
    const rate = group.hourlyRate;
    if (rate == null) return { found: false, course: group.course, reason: 'missing-hourly-rate' };
    const exact = rate * (group.hours || lessons);
    return { found: true, kind: 'hourly', exact, subtotal1dp: round1(exact), splitUsed: null, note: `時薪 $${rate} × ${group.hours || lessons} 小時` };
  }
  const net = netPerLesson(fee, packageLessons);
  const exact = net * lessons * s.split;
  return {
    found: true, kind: s.kind, exact, subtotal1dp: round1(exact),
    splitUsed: s.split, chargePerLesson: chargePerLesson(fee, packageLessons), netPerLesson: net,
    note: `${s.kind === 'progressive' ? '數學累進' : '固定分成'} ${Math.round(s.split * 100)}%`,
  };
}

// ---- 每月固定薪金（SPEC §19）----
// 有 fixedMonthlySalary（>0）嘅老師，嗰個月出固定月薪。
// 模式開關 fixedMonthlyMode：'replace'（預設，成個月就係固定月薪，堂費唔再計，
// 糧單唔加堂費行）／'additional'（固定月薪＋堂費）。
// 生效：fixedMonthlyFrom（YYYY-MM）優先，其次 joinDate 嗰個月；
// 兩樣都無就恒生效（舊記錄兼容）。由部署後第一個計嘅月份起，唔按比例計。
// 固定月薪計入月總同年度總數（online 老師，年度範圍 ONLINE＋CG＋DRAWING）。
// 預設 'replace'（Jacky 前例：固定月薪即係唔計堂費）——用戶 2026-12-07 01:23 已確認代替堂費。
// 開關位置：老師記錄 fixedMonthlyMode（'replace' | 'additional'），
// 或者呢度 FIXED_MONTHLY_DEFAULT_MODE。改一行就轉到。
var FIXED_MONTHLY_DEFAULT_MODE = 'replace';
function resolveFixedMonthlyMode(mode) {
  return mode === 'additional' ? 'additional' : FIXED_MONTHLY_DEFAULT_MODE;
}
function isFixedMonthlyEffective(month, joinDate, fromMonth) {
  if (!month) return true;
  var start = null;
  if (fromMonth) start = String(fromMonth).slice(0, 7);
  else if (joinDate) start = String(joinDate).slice(0, 7);
  if (!start) return true;
  return String(month).slice(0, 7) >= start;
}
function fixedMonthlyRow(amount) {
  return {
    course: '固定月薪', lessons: null, hours: 0,
    subtotal1dp: round1(amount), exact: amount,
    kind: 'fixed-monthly', splitUsed: null, module: 'online_split',
  };
}

// ---- 每位老師全月計數 ----
// groups: 每科一組（已按導師 × 課程 × 學費分好組）。
// Sanko：網上所有堂一律固定費率／堂（預設 $300，費率由老師記錄 teachers.json 嘅 fixedLessonRate 決定，
// HR 喺老師資料改呢個數就生效，唔使改 code），唔扣手續費，唔計入數學累計。
// 呼叫者經 opts.fixedLessonRate 傳入費率；無傳入就預設 $300。
// Curtis Kwok 嘅堂：呼叫者要喺傳入之前排除（status='excluded-curtis'，唔入 groups）。
// 固定月薪（SPEC §19）：呼叫者經 opts.fixedMonthlySalary（>0）＋ opts.fixedMonthlyMode
// （'replace' 預設／'additional'）＋ opts.month（'YYYY-MM'）＋ opts.joinDate
// ＋ opts.fixedMonthlyFrom（YYYY-MM，優先過 joinDate）傳入。
function calcTeacher(tutor, groups, mathsCumulative, opts = {}) {
  const isSanko = tutor === 'Sanko Tsang' || tutor === 'SANKO';
  // Sanko 固定費率：由老師記錄讀入，預設 $300（唔好寫死）。
  const sankoRate = (opts && opts.fixedLessonRate != null && isFinite(Number(opts.fixedLessonRate)) && Number(opts.fixedLessonRate) > 0)
    ? Number(opts.fixedLessonRate) : 300;
  // 固定月薪：生效先計；replace 模式唔計堂費、糧單唔加堂費行。
  const fixedAmount = (opts && opts.fixedMonthlySalary != null && isFinite(Number(opts.fixedMonthlySalary)) && Number(opts.fixedMonthlySalary) > 0)
    ? Number(opts.fixedMonthlySalary) : 0;
  const fixedMode = resolveFixedMonthlyMode(opts && opts.fixedMonthlyMode);
  const fixedEffective = fixedAmount > 0 && isFixedMonthlyEffective(opts && opts.month, opts && opts.joinDate, opts && opts.fixedMonthlyFrom);
  const rows = [];
  let totalExact = 0;
  if (fixedEffective && fixedMode === 'replace') {
    rows.push(fixedMonthlyRow(fixedAmount));
    totalExact += fixedAmount;
  } else {
    for (const g of groups) {
      if (isSanko && !opts.includeFaceToFaceSanko && g.source !== 'face-to-face') {
        // Sanko 網上堂：固定費率／堂（只適用於 Sanko）。
        const exact = sankoRate * g.lessons;
        rows.push({ course: g.course, lessons: g.lessons, subtotal1dp: round1(exact), exact, kind: 'sanko-fixed', fixedRate: sankoRate, splitUsed: null });
        totalExact += exact;
        continue;
      }
      const r = calcCourse(g, mathsCumulative);
      if (!r.found) {
        rows.push({ course: g.course, lessons: g.lessons, subtotal1dp: null, exact: null, kind: 'missing-rule', splitUsed: null });
        continue;
      }
      rows.push({ course: g.course, lessons: g.lessons, subtotal1dp: r.subtotal1dp, exact: r.exact, kind: r.kind, splitUsed: r.splitUsed });
      totalExact += r.exact;
    }
    if (fixedEffective) {
      // additional 模式：堂費照計，再加固定月薪一行。
      rows.push(fixedMonthlyRow(fixedAmount));
      totalExact += fixedAmount;
    }
  }
  const subtotalSum1dp = rows.reduce((a, r) => a + (r.subtotal1dp || 0), 0);
  return {
    tutor,
    rows,
    // 總數：每科小計（小數一位）相加，再四捨五入到整數。
    totalInt: roundInt(subtotalSum1dp),
    total1dp: round1(subtotalSum1dp),
    totalExact,
    hasMissingRule: rows.some(r => r.kind === 'missing-rule'),
  };
}

// ---- CG／DRAWING ----
// CG 以 Wing Man 發票為準（見 data/cg-invoices.json）。傳入發票表，唔啱就警告。
const CG_INVOICE_AMOUNTS = {
  '2026-05': 32028.00,
  '2026-08': 27674.40,
  '2026-09': 25482.00,
  '2026-10': 30191.60,
};
const CG_NO_INVOICE = { '2026-06': 24984, '2026-11': 31365.36 }; // 待發票核對
function cgTeacherAmount(month, computedFromEnrollment) {
  if (Object.prototype.hasOwnProperty.call(CG_INVOICE_AMOUNTS, month)) {
    const invoice = CG_INVOICE_AMOUNTS[month];
    return {
      teacherAmount: invoice, source: 'invoice',
      warning: Math.abs(invoice - computedFromEnrollment) > 0.005
        ? `發票 $${invoice} 同 Enrollment 計出嚟 $${computedFromEnrollment} 唔同，以發票為準`
        : null,
    };
  }
  return { teacherAmount: computedFromEnrollment, source: 'enrollment-no-invoice', warning: '未有發票核對' };
}
// CG／DRAWING 係項目總數，計到仙（小數兩位），唔係每科小計嘅小數一位。
// 例：11 月 CG $52,275.6 × 60% = $31,365.36（唔係 $31,365.4）。
function round2(x) { return Math.round((x + Number.EPSILON) * 100) / 100; }
function cgFromEnrollment(studentFees) { return round2(studentFees * 0.60); }
function drawingFromEnrollment(studentFees) { return round2(studentFees * 0.65); }

// ---- 年度來源規則 ----
// 2026-11 及之前用舊 AUDIT 數；2026-12 起用 App 計嘅數；唔可以相加。
// CG 例外：以發票為準（見上）。
function annualSourceForMonth(month) {
  return month <= '2026-11' ? 'old-audit' : 'app';
}

// 匯出：Node.js 用 module.exports（測試用）；瀏覽器用 window.MEGATHINK_PAYROLL
// （前端預覽用，例如 CG 預覽計數）。正式計數以後端為準。
var MEGATHINK_PAYROLL_EXPORTS = {
  round1, roundInt, chargePerLesson, netPerLesson,
  isMathsCourse, mathsTier, countMathsCumulative,
  splitForCourse, calcCourse, calcTeacher,
  FIXED_MONTHLY_DEFAULT_MODE, resolveFixedMonthlyMode,
  isFixedMonthlyEffective, fixedMonthlyRow,
  CG_INVOICE_AMOUNTS, CG_NO_INVOICE, cgTeacherAmount, cgFromEnrollment, drawingFromEnrollment,
  annualSourceForMonth,
};
if (typeof module !== 'undefined' && module.exports) {
  module.exports = MEGATHINK_PAYROLL_EXPORTS;
}
if (typeof window !== 'undefined') {
  window.MEGATHINK_PAYROLL = MEGATHINK_PAYROLL_EXPORTS;
}
