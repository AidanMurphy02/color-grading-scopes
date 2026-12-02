// Federal tax estimate for a self-employed person (sole proprietor / single-member LLC).
// This is an estimate, not tax advice. Figures are the IRS-published inflation-adjusted
// amounts for each year (2025 and 2026 reflect the 2025 tax law changes).

const TAX_YEARS = {
  2025: {
    ssWageBase: 176100,
    standard: { single: 15750, mfj: 31500, hoh: 23625 },
    brackets: {
      single: [[11925, 0.10], [48475, 0.12], [103350, 0.22], [197300, 0.24], [250525, 0.32], [626350, 0.35], [Infinity, 0.37]],
      mfj:    [[23850, 0.10], [96950, 0.12], [206700, 0.22], [394600, 0.24], [501050, 0.32], [751600, 0.35], [Infinity, 0.37]],
      hoh:    [[17000, 0.10], [64850, 0.12], [103350, 0.22], [197300, 0.24], [250500, 0.32], [626350, 0.35], [Infinity, 0.37]],
    },
    qbiThreshold: { single: 197300, mfj: 394600, hoh: 197300 },
  },
  2026: {
    ssWageBase: 184500,
    standard: { single: 16100, mfj: 32200, hoh: 24150 },
    brackets: {
      single: [[12400, 0.10], [50400, 0.12], [105700, 0.22], [201775, 0.24], [256225, 0.32], [640600, 0.35], [Infinity, 0.37]],
      mfj:    [[24800, 0.10], [100800, 0.12], [211400, 0.22], [403550, 0.24], [512450, 0.32], [768700, 0.35], [Infinity, 0.37]],
      hoh:    [[17700, 0.10], [67450, 0.12], [105700, 0.22], [201775, 0.24], [256200, 0.32], [640600, 0.35], [Infinity, 0.37]],
    },
    qbiThreshold: { single: 201750, mfj: 403500, hoh: 201750 },
  },
};

const ADDL_MEDICARE_THRESHOLD = { single: 200000, mfj: 250000, hoh: 200000 };

function taxTableFor(year) {
  if (TAX_YEARS[year]) return { table: TAX_YEARS[year], exact: true };
  const years = Object.keys(TAX_YEARS).map(Number).sort((a, b) => a - b);
  const nearest = year < years[0] ? years[0] : years[years.length - 1];
  return { table: TAX_YEARS[nearest], exact: false, usedYear: nearest };
}

function bracketTax(taxable, brackets) {
  let tax = 0, lower = 0;
  const rows = [];
  for (const [upper, rate] of brackets) {
    if (taxable <= lower) break;
    const slice = Math.min(taxable, upper) - lower;
    tax += slice * rate;
    rows.push({ rate, slice, tax: slice * rate });
    lower = upper;
  }
  const marginal = rows.length ? rows[rows.length - 1].rate : brackets[0][1];
  return { tax, rows, marginal };
}

/**
 * inputs: {
 *   year, filingStatus ('single'|'mfj'|'hoh'),
 *   grossIncome, expenses,
 *   otherIncome   (W-2 wages or other taxable income),
 *   w2Wages       (portion of otherIncome that is W-2 wages, for the Social Security cap),
 *   stateRate     (percent, applied to AGI as a rough flat estimate),
 *   withholding, estimatedPaid
 * }
 */
function estimateTax(inp) {
  const status = inp.filingStatus || 'single';
  const { table, exact, usedYear } = taxTableFor(Number(inp.year));
  const net = Math.max(0, (inp.grossIncome || 0) - (inp.expenses || 0));
  const loss = Math.min(0, (inp.grossIncome || 0) - (inp.expenses || 0));

  // Self-employment tax (Schedule SE)
  const seBase = net * 0.9235;
  const seApplies = seBase >= 400;
  const ssRoom = Math.max(0, table.ssWageBase - (inp.w2Wages || 0));
  const ssTax = seApplies ? Math.min(seBase, ssRoom) * 0.124 : 0;
  const medicareTax = seApplies ? seBase * 0.029 : 0;
  const addlMedicare = seApplies
    ? Math.max(0, seBase + (inp.w2Wages || 0) - ADDL_MEDICARE_THRESHOLD[status]) * 0.009
    : 0;
  const seTax = ssTax + medicareTax;
  const halfSE = seTax / 2;

  // Income tax
  const agi = Math.max(0, net + loss + (inp.otherIncome || 0) - halfSE);
  const standard = table.standard[status];
  const beforeQBI = Math.max(0, agi - standard);
  const qbiIncome = Math.max(0, net - halfSE);
  const qbi = Math.min(qbiIncome * 0.20, beforeQBI * 0.20);
  const overQbiThreshold = beforeQBI > table.qbiThreshold[status];
  const taxable = Math.max(0, beforeQBI - qbi);
  const fed = bracketTax(taxable, table.brackets[status]);

  const stateTax = agi * ((inp.stateRate || 0) / 100);
  const total = fed.tax + seTax + addlMedicare + stateTax;
  const paid = (inp.withholding || 0) + (inp.estimatedPaid || 0);

  return {
    exactYear: exact, usedYear,
    net, loss, seBase, ssTax, medicareTax, addlMedicare, seTax, halfSE,
    agi, standard, qbi, overQbiThreshold, taxable,
    federalIncomeTax: fed.tax, brackets: fed.rows, marginal: fed.marginal,
    stateTax, total, paid,
    remaining: total - paid,
    effectiveOnBusiness: net > 0 ? (fed.tax + seTax + addlMedicare + stateTax) / net : 0,
  };
}

// Quarterly estimated-tax due dates for a tax year (payment 4 lands in January of the next year).
function quarterlyDueDates(year) {
  return [
    { label: 'Q1', period: 'Jan 1 – Mar 31', due: `${year}-04-15` },
    { label: 'Q2', period: 'Apr 1 – May 31', due: `${year}-06-15` },
    { label: 'Q3', period: 'Jun 1 – Aug 31', due: `${year}-09-15` },
    { label: 'Q4', period: 'Sep 1 – Dec 31', due: `${year + 1}-01-15` },
  ];
}

if (typeof module !== 'undefined') module.exports = { estimateTax, bracketTax, TAX_YEARS, quarterlyDueDates };
