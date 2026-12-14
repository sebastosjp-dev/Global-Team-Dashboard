/**
 * services.js — Data processing and statistics functions.
 * Uses columnFinder.js for DRY column key resolution.
 * @module services
 */
import { CONFIG } from './config.js';
import { parseCurrency, formatCurrency, normalizeCountry, isCountryMatch, sortCountriesByCount, parseQuarterTag, matchQuarterForYear, getReportYear, getReportYearState } from './utils.js';
import {
    findCountryKey, findKorTcvKey, findArrKey, findMrrKey,
    findContractStartKey, findContractEndKey, findStatusKey,
    findDealNameKey, findPocNameKey, findPocStartKey,
    findEstimatedValueKey, findWeightedValueKey, findRevenueTypeKey,
    findDealTypeKey, findKey, parseExcelDateSafe
} from './columnFinder.js';

/**
 * Canonical deal-Type buckets for the pipeline "reachable basket" breakdown.
 */
export const PIPELINE_DEAL_TYPES = ['POC (BANT)', 'Trial Only', 'Untagged'];

/**
 * Normalize a raw pipeline "Type" cell into one of PIPELINE_DEAL_TYPES.
 * POC (BANT) deals are BANT-qualified (Budget/Authority/Need/Timeline) and
 * treated as the reachable target; Trial Only deals are earlier-stage.
 * @param {*} raw
 * @returns {string}
 */
function _normalizeDealType(raw) {
    if (raw === null || raw === undefined) return 'Untagged';
    const u = String(raw).trim().toLowerCase();
    if (!u) return 'Untagged';
    if (u.includes('poc') || u.includes('bant')) return 'POC (BANT)';
    if (u.includes('trial')) return 'Trial Only';
    return 'Untagged';
}

/**
 * Normalize a raw Revenue Type cell into one of: 'New', 'Upsell', 'Recurring', or 'Unspecified'.
 * @param {*} raw
 * @returns {string}
 */
function _normalizeRevenueType(raw) {
    if (raw === null || raw === undefined) return 'Unspecified';
    const s = String(raw).trim();
    if (!s) return 'Unspecified';
    const u = s.toLowerCase();
    if (u === 'new') return 'New';
    if (u === 'upsell' || u === 'up-sell' || u === 'up sell') return 'Upsell';
    if (u === 'recurring' || u === 'renewal') return 'Recurring';
    return s.charAt(0).toUpperCase() + s.slice(1);
}

/* ═══════════════════════════════════════════════════════════════
   ORDER SHEET
   ═══════════════════════════════════════════════════════════════ */

/**
 * Compute aggregated stats for the ORDER SHEET tab.
 * @param {Object[]} data
 * @param {string|null} filterCountry
 * @param {string} tabName
 * @param {Object} workbookData
 * @returns {Object}
 */
export function getOrderSheetStats(data, filterCountry, tabName, workbookData) {
    const orderData = tabName === 'ORDER SHEET' ? data : (workbookData['ORDER SHEET'] || []);
    if (orderData.length === 0) return {
        sumLocalTcv: 0, sumKorTcv: 0, sumArr: 0, sumMrr: 0, dealCount: 0,
        yearlyTcv: {}, qSums: { Q1: 0, Q2: 0, Q3: 0, Q4: 0 },
        qDeals: { Q1: [], Q2: [], Q3: [], Q4: [] }
    };

    const keys = Object.keys(orderData[0]);
    const korTcvKey = findKorTcvKey(keys);
    const arrKey = findArrKey(keys);
    const mrrKey = findMrrKey(keys);
    const startDateKey = findContractStartKey(keys);
    const dealNameKey = findDealNameKey(keys);
    const countryKey = findCountryKey(keys);
    const revenueTypeKey = findRevenueTypeKey(keys);

    let sumLocalTcv = 0, sumKorTcv = 0, sumArr = 0, sumMrr = 0, dealCount = 0;
    const yearlyTcv = {};
    const yearlyArr = {};
    const yearlyMrr = {};
    const qSums = { Q1: 0, Q2: 0, Q3: 0, Q4: 0 };
    const qDeals = { Q1: [], Q2: [], Q3: [], Q4: [] };
    const lastYearQSums = { Q1: 0, Q2: 0, Q3: 0, Q4: 0 };
    const tcvByCountry = {};
    const localTcvByCountry = {}; // Local TCV per country — currencies differ, so never summed across countries
    const tcvByCountryYear = {};
    /**
     * Revenue Type breakdown — keyed by normalized type.
     * `tcv` = accumulated KOR TCV, `arr` = sum of per-contract KOR ARR,
     * `currentYearTcv` = KOR TCV of contracts whose Contract Start falls in the current year.
     */
    const revenueTypeBreakdown = {};
    const currentYear = getReportYear();

    /**
     * Collect per-contract start years and ARR/MRR values first,
     * then build cumulative yearly totals in a second pass.
     * Premise: contracts renew each year unless explicitly terminated.
     */
    const contractEntries = [];

    orderData.filter(r => isCountryMatch(r, filterCountry)).forEach(row => {
        // Totals are "as of" the report year: skip contracts starting later.
        const startD = parseExcelDateSafe(row[startDateKey]);
        if (startD && startD.getFullYear() > currentYear) return;
        const lTcv = parseCurrency(row['Local TCV'] || row['Local TCV Amount']);
        const kTcv = korTcvKey ? parseCurrency(row[korTcvKey]) : 0;
        const arrVal = arrKey ? parseCurrency(row[arrKey]) : 0;
        const mrrVal = mrrKey ? parseCurrency(row[mrrKey]) : 0;

        sumLocalTcv += lTcv;
        sumKorTcv += kTcv;
        sumArr += arrVal;
        sumMrr += mrrVal;
        dealCount++;

        const countryName = countryKey ? (normalizeCountry(row[countryKey]) || 'Other') : 'Other';
        tcvByCountry[countryName] = (tcvByCountry[countryName] || 0) + kTcv;
        localTcvByCountry[countryName] = (localTcvByCountry[countryName] || 0) + lTcv;

        const rType = _normalizeRevenueType(revenueTypeKey ? row[revenueTypeKey] : null);
        if (!revenueTypeBreakdown[rType]) {
            revenueTypeBreakdown[rType] = { tcv: 0, arr: 0, mrr: 0, deals: 0, currentYearTcv: 0, currentYearArr: 0 };
        }
        revenueTypeBreakdown[rType].tcv += kTcv;
        revenueTypeBreakdown[rType].arr += arrVal;
        revenueTypeBreakdown[rType].mrr += mrrVal;
        revenueTypeBreakdown[rType].deals += 1;

        const d = parseExcelDateSafe(row[startDateKey]);
        if (d) {
            const startYear = d.getFullYear();
            if (!yearlyTcv[startYear]) yearlyTcv[startYear] = { local: 0, korea: 0 };
            yearlyTcv[startYear].local += lTcv;
            yearlyTcv[startYear].korea += kTcv;

            if (!tcvByCountryYear[countryName]) tcvByCountryYear[countryName] = {};
            tcvByCountryYear[countryName][startYear] = (tcvByCountryYear[countryName][startYear] || 0) + kTcv;

            // Store for cumulative ARR/MRR calculation
            contractEntries.push({ startYear, arrVal, mrrVal });

            const qId = `Q${Math.floor(d.getMonth() / 3) + 1}`;
            if (startYear === currentYear) {
                qSums[qId] += kTcv;
                const name = dealNameKey ? String(row[dealNameKey] || 'N/A').trim() : 'N/A';
                qDeals[qId].push({ name, tcv: kTcv, arr: arrVal });
                revenueTypeBreakdown[rType].currentYearTcv += kTcv;
                revenueTypeBreakdown[rType].currentYearArr += arrVal;
            } else if (startYear === currentYear - 1) {
                lastYearQSums[qId] += kTcv;
            }
        }
    });

    /* ── Build cumulative ARR / MRR ──
     * Each contract's ARR accumulates from its start year through
     * the current year (no termination flag = assumed renewal). */
    if (contractEntries.length > 0) {
        const minYear = contractEntries.reduce((m, e) => Math.min(m, e.startYear), Infinity);
        for (let y = minYear; y <= currentYear; y++) {
            yearlyArr[y] = 0;
            yearlyMrr[y] = 0;
        }
        contractEntries.forEach(({ startYear, arrVal, mrrVal }) => {
            for (let y = startYear; y <= currentYear; y++) {
                yearlyArr[y] += arrVal;
                yearlyMrr[y] += mrrVal;
            }
        });
        // Override headline sumArr/sumMrr with cumulative current-year total
        sumArr = yearlyArr[currentYear] || sumArr;
        sumMrr = yearlyMrr[currentYear] || sumMrr;
    }

    return {
        sumLocalTcv, sumKorTcv, sumArr, sumMrr, dealCount,
        yearlyTcv, yearlyArr, yearlyMrr,
        qSums, qDeals, lastYearQSums, tcvByCountry, localTcvByCountry, tcvByCountryYear,
        revenueTypeBreakdown, hasRevenueType: !!revenueTypeKey
    };
}

/**
 * Quarterly Revenue-Type mix — WON TCV of the current year from the ORDER SHEET,
 * split into New / Upsell / Recurring (renewal) per contract-start quarter.
 * Used by the KPI dashboard to distinguish the three revenue streams.
 *
 * @param {Object[]} orderRows - workbookData['ORDER SHEET'] rows
 * @param {string|null} [filterCountry]
 * @returns {{year:number, hasRevenueType:boolean, types:Object, qTotals:Object, annualTotal:number, dealTotal:number}}
 */
export function getRevenueTypeQuarterlyMix(orderRows, filterCountry = null, year = getReportYear()) {
    const currentYear = year;
    const result = {
        year: currentYear, hasRevenueType: false,
        types: {}, qTotals: { Q1: 0, Q2: 0, Q3: 0, Q4: 0 },
        annualTotal: 0, dealTotal: 0,
        entries: []   // one per contract, for drill-down popups
    };
    const rows = Array.isArray(orderRows) ? orderRows : [];
    if (!rows.length) return result;

    const keys = Object.keys(rows[0]);
    const tcvKey = findKorTcvKey(keys);
    const startKey = findContractStartKey(keys);
    const revKey = findRevenueTypeKey(keys);
    const nameKey = findDealNameKey(keys);
    const countryKey = findCountryKey(keys);
    result.hasRevenueType = !!revKey;

    rows.filter(r => isCountryMatch(r, filterCountry)).forEach(row => {
        const d = parseExcelDateSafe(row[startKey]);
        if (!d || d.getFullYear() !== currentYear) return;
        const qId = `Q${Math.floor(d.getMonth() / 3) + 1}`;
        const tcv = tcvKey ? parseCurrency(row[tcvKey]) : 0;
        const rType = _normalizeRevenueType(revKey ? row[revKey] : null);
        if (!result.types[rType]) {
            result.types[rType] = { Q1: 0, Q2: 0, Q3: 0, Q4: 0, annual: 0, deals: 0 };
        }
        result.types[rType][qId] += tcv;
        result.types[rType].annual += tcv;
        result.types[rType].deals += 1;
        result.qTotals[qId] += tcv;
        result.annualTotal += tcv;
        result.dealTotal += 1;
        result.entries.push({
            account: nameKey ? String(row[nameKey] || '').trim() || '(No name)' : '(No name)',
            country: countryKey ? normalizeCountry(row[countryKey]) || '' : '',
            startDate: d, quarter: qId, type: rType, tcv
        });
    });
    result.entries.sort((a, b) => b.tcv - a.tcv);

    return result;
}

/* ═══════════════════════════════════════════════════════════════
   PIPELINE
   ═══════════════════════════════════════════════════════════════ */

/**
 * Estimate contract years from a pipeline deal name. Used to derive ARR ≈ TCV / years
 * because the PIPELINE sheet lacks an explicit ARR column.
 * Recognized patterns: "_5yr" / "5 year(s)", "24.04-26.04" / "24.04.15-26.04.14",
 * "2024-2026". Falls back to 1.
 * @param {string} dealName
 * @returns {number} years (>=1)
 */
export function parseContractYears(dealName) {
    if (!dealName) return 1;
    const s = String(dealName);
    let m = s.match(/(\d+)\s*(?:yr|years?)\b/i);
    if (m) {
        const y = parseInt(m[1], 10);
        if (y >= 1 && y <= 10) return y;
    }
    m = s.match(/\b(\d{2})\.\d{1,2}(?:\.\d{1,2})?\s*[-~]\s*(\d{2})\.\d{1,2}/);
    if (m) {
        const diff = parseInt(m[2], 10) - parseInt(m[1], 10);
        if (diff >= 1 && diff <= 10) return diff;
    }
    m = s.match(/\b(20\d{2})\s*[-~]\s*(20\d{2})\b/);
    if (m) {
        const diff = parseInt(m[2], 10) - parseInt(m[1], 10);
        if (diff >= 1 && diff <= 10) return diff;
    }
    return 1;
}

export function getPipelineStats(pData, orderData = []) {
    let pipelineByCountry = {};
    let pipelineByQuarter = {
        Q1: { countries: {}, deals: [] },
        Q2: { countries: {}, deals: [] },
        Q3: { countries: {}, deals: [] },
        Q4: { countries: {}, deals: [] }
    };
    let pipelineByStage = {};
    // Reachable-basket breakdown by deal Type (POC (BANT) vs Trial Only).
    let pipelineByType = {};
    PIPELINE_DEAL_TYPES.forEach(t => { pipelineByType[t] = { amount: 0, weighted: 0, arr: 0, count: 0 }; });

    // --- TCV FROM ORDER SHEET ---
    const orderTcvByQuarterCountry = { Q1: {}, Q2: {}, Q3: {}, Q4: {} };
    const currentYear = getReportYear();

    if (orderData.length > 0) {
        const oKeys = Object.keys(orderData[0]);
        const oCountryKey = findCountryKey(oKeys);
        const oTcvKey = findKorTcvKey(oKeys);
        const oStartKey = findContractStartKey(oKeys);

        orderData.forEach(row => {
            const country = normalizeCountry(row[oCountryKey]) || 'Other';
            const tcv = parseCurrency(row[oTcvKey]);
            const d = parseExcelDateSafe(row[oStartKey]);

            if (tcv > 0 && d && d.getFullYear() === currentYear) {
                const qId = `Q${Math.floor(d.getMonth() / 3) + 1}`;
                if (!pipelineByCountry[country]) pipelineByCountry[country] = { amount: 0, weighted: 0, arr: 0, tcv: 0, count: 0 };
                pipelineByCountry[country].tcv = (pipelineByCountry[country].tcv || 0) + tcv;
                pipelineByCountry[country].count++;

                if (!pipelineByQuarter[qId].countries[country]) pipelineByQuarter[qId].countries[country] = { amount: 0, weighted: 0, arr: 0, tcv: 0, count: 0 };
                pipelineByQuarter[qId].countries[country].tcv = (pipelineByQuarter[qId].countries[country].tcv || 0) + tcv;
                pipelineByQuarter[qId].countries[country].count++;
            }
        });
    }

    let pipelineByYearCountry = {};
    const pipelineInfluxData = Array(12).fill(0).map(() => ({ count: 0, amount: 0, weighted: 0, value: 0, accounts: [] }));
    const currentYearStr = currentYear.toString();
    // Deals whose Quarter tag points at a future year ("Q1-2027"): excluded
    // from the hero totals but surfaced so they don't silently disappear.
    const pipelineFutureYears = {};

    pData.forEach(r => {
        const keys = Object.keys(r);
        const c = normalizeCountry(r[findCountryKey(keys)]) || 'Other';

        const amtRaw = findKey(keys, k => (k.toUpperCase().includes('KOR TCV') && k.toUpperCase().includes('USD')) || k === 'Amount') || 'Amount';
        const wAmtRaw = findKey(keys, k => (k.toUpperCase().includes('WEIGHTED') && k.toUpperCase().includes('KOR TCV')) || k === 'Weighted Amount') || 'Weighted Amount';
        const nameKey = findKey(keys, k => k.toLowerCase().includes('deal name'), k => k.toLowerCase().includes('crm deal name'), k => k.toLowerCase().includes('customer'), k => k.toLowerCase().includes('end user'));

        const amt = parseCurrency(r[amtRaw] || r['Amount']);
        const wAmt = parseCurrency(r[wAmtRaw] || r['Weighted Amount']);
        const dealName = r[nameKey] || 'N/A';

        const dKey = findKey(keys, k => k.toLowerCase().includes('date'), k => k.toLowerCase().includes('start'));
        const d = dKey ? parseExcelDateSafe(r[dKey]) : null;
        const year = d ? d.getFullYear().toString() : 'Unknown';

        // Quarter tags may carry a year suffix from the sheet's Close-Date formula
        // ("Q1-2027"). Only current-year tags (or legacy year-less "Q1".."Q4")
        // count toward the hero totals; future-year tags are tracked separately.
        const qKey = findKey(keys, k => k.toLowerCase() === 'quarter', k => k.toLowerCase().includes('qtr'), k => k.toLowerCase() === 'q');
        const qTag = qKey ? parseQuarterTag(r[qKey]) : null;
        const qMatch = qTag && (qTag.year === null || qTag.year === currentYear) ? qTag.q : '';

        const stageKey = findKey(keys,
            k => k.toLowerCase().replace(/\s/g, '') === 'dealstage',
            k => k.toLowerCase().includes('stage'));
        const stage = stageKey && r[stageKey] ? String(r[stageKey]).trim() : 'Unknown';

        const dealType = _normalizeDealType(r[findDealTypeKey(keys)]);
        const pRevTypeKey = findRevenueTypeKey(keys);
        const revenueType = _normalizeRevenueType(pRevTypeKey ? r[pRevTypeKey] : null);

        // Resolve contract years for ARR = TCV / years.
        // 1) explicit "Contract Yr" column (Perpetual → 1, matching collection logic)
        // 2) pattern parsed from Deal Name
        // 3) default 1
        const yrKey = findKey(keys,
            k => k.toUpperCase().replace(/\s/g, '') === 'CONTRACTYR',
            k => k.toUpperCase().replace(/\s/g, '').includes('CONTRACTYR'));
        const yrRaw = yrKey ? r[yrKey] : '';
        let years = 0;
        if (yrRaw !== undefined && yrRaw !== null && String(yrRaw).trim() !== '') {
            if (String(yrRaw).toLowerCase().includes('perpetual')) {
                years = 1;
            } else {
                const parsed = parseInt(yrRaw, 10);
                if (parsed >= 1) years = parsed;
            }
        }
        if (years < 1) years = parseContractYears(dealName);
        const arr = years > 0 ? amt / years : amt;

        // Only count rows tagged with a current-year quarter. Untagged rows are
        // legacy/Lost/Won/Dropped entries that should not inflate the global hero.
        if (qMatch) {
            if (!pipelineByCountry[c]) pipelineByCountry[c] = { amount: 0, weighted: 0, arr: 0, tcv: 0, count: 0 };
            pipelineByCountry[c].amount += amt;
            pipelineByCountry[c].weighted += wAmt;
            pipelineByCountry[c].arr = (pipelineByCountry[c].arr || 0) + arr;
            pipelineByCountry[c].count++;

            if (!pipelineByQuarter[qMatch].countries[c]) {
                pipelineByQuarter[qMatch].countries[c] = { amount: 0, weighted: 0, arr: 0, tcv: 0, count: 0 };
            }
            pipelineByQuarter[qMatch].countries[c].amount += amt;
            pipelineByQuarter[qMatch].countries[c].weighted += wAmt;
            pipelineByQuarter[qMatch].countries[c].arr = (pipelineByQuarter[qMatch].countries[c].arr || 0) + arr;
            pipelineByQuarter[qMatch].countries[c].count++;
            pipelineByQuarter[qMatch].deals.push({ name: dealName, amount: amt, weighted: wAmt, arr, years, country: c, year, stage, dealType, revenueType, month: d ? d.getMonth() + 1 : null });

            if (!pipelineByStage[stage]) pipelineByStage[stage] = { amount: 0, weighted: 0, arr: 0, count: 0 };
            pipelineByStage[stage].amount += amt;
            pipelineByStage[stage].weighted += wAmt;
            pipelineByStage[stage].arr += arr;
            pipelineByStage[stage].count++;

            const tb = pipelineByType[dealType];
            tb.amount += amt;
            tb.weighted += wAmt;
            tb.arr += arr;
            tb.count++;
        } else if (qTag && qTag.year !== null && qTag.year > currentYear) {
            const fy = qTag.year;
            if (!pipelineFutureYears[fy]) pipelineFutureYears[fy] = { amount: 0, weighted: 0, arr: 0, count: 0 };
            pipelineFutureYears[fy].amount += amt;
            pipelineFutureYears[fy].weighted += wAmt;
            pipelineFutureYears[fy].arr += arr;
            pipelineFutureYears[fy].count++;
        }

        if (year === currentYearStr && d) {
            const m = d.getMonth();
            pipelineInfluxData[m].count++;
            pipelineInfluxData[m].amount += amt;
            pipelineInfluxData[m].weighted += wAmt;
            pipelineInfluxData[m].value += amt;
            const nKey = findKey(keys, k => k.toLowerCase().includes('name'), k => k.toLowerCase().includes('customer'), k => k.toLowerCase().includes('end user'));
            if (nKey) pipelineInfluxData[m].accounts.push(String(r[nKey]).trim());
        }

        if (!pipelineByYearCountry[year]) pipelineByYearCountry[year] = {};
        if (!pipelineByYearCountry[year][c]) pipelineByYearCountry[year][c] = { amount: 0, weighted: 0 };
        pipelineByYearCountry[year][c].amount += amt;
        pipelineByYearCountry[year][c].weighted += wAmt;
    });

    return {
        pipelineByCountry,
        pipelineByQuarter,
        pipelineByStage,
        pipelineByType,
        pipelineInfluxData,
        pipelineByYearCountry,
        pipelineFutureYears,
        sortedPipeline: Object.entries(pipelineByCountry).sort((a, b) => b[1].amount - a[1].amount),
        sortedQuarterly: Object.entries(pipelineByQuarter).sort((a, b) => a[0].localeCompare(b[0])),
        sortedStage: Object.entries(pipelineByStage).sort((a, b) => b[1].weighted - a[1].weighted),
        globalTotalAmount: Object.values(pipelineByCountry).reduce((acc, curr) => acc + curr.amount, 0),
        globalTotalWeighted: Object.values(pipelineByCountry).reduce((acc, curr) => acc + curr.weighted, 0),
        globalTotalArr: Object.values(pipelineByCountry).reduce((acc, curr) => acc + (curr.arr || 0), 0),
        globalTotalTcv: Object.values(pipelineByCountry).reduce((acc, curr) => acc + (curr.tcv || 0), 0),
        globalTotalCount: Object.values(pipelineByCountry).reduce((acc, curr) => acc + (curr.count || 0), 0)
    };
}

/* ═══════════════════════════════════════════════════════════════
   QUARTERLY FORECAST (per-country, Q1–Q4, current year)
   Combines:
     - ORDER SHEET (booked: ARR + TCV by contract start)
     - PIPELINE   (weighted forecast: wARR + wTCV by quarter tag)
     - END USER (CSM) (renewal target: ARR by license end date)
   Used for the COO Quarterly panel on ORDER SHEET > {Country}.
   ═══════════════════════════════════════════════════════════════ */

/**
 * Build a per-quarter forecast snapshot.
 * @param {Object} workbookData - Full workbook (needs ORDER SHEET, PIPELINE, END USER (CSM))
 * @param {string|null} filterCountry - When null/falsy, aggregates across all countries (Global view)
 * @returns {Object}
 */
export function getQuarterlyForecastStats(workbookData, filterCountry) {
    const countryLabel = filterCountry || 'Global (All Countries)';

    const currentYear = getReportYear();
    const today = new Date(); today.setHours(0, 0, 0, 0);
    const yearState = getReportYearState(currentYear);
    const currentQuarter = yearState === 'current' ? `Q${Math.floor(today.getMonth() / 3) + 1}` : '';

    const mkTypeBuckets = () => ({
        New:         { tcv: 0, arr: 0, deals: 0 },
        Upsell:      { tcv: 0, arr: 0, deals: 0 },
        Recurring:   { tcv: 0, arr: 0, deals: 0 },
        Unspecified: { tcv: 0, arr: 0, deals: 0 }
    });
    const mkQ = () => ({
        booked:   { arr: 0, tcv: 0, deals: [], byType: mkTypeBuckets() },
        forecast: { wArr: 0, wTcv: 0, arr: 0, tcv: 0, deals: [] },
        renewal:  { arr: 0, deals: [] }
    });
    const quarters = { Q1: mkQ(), Q2: mkQ(), Q3: mkQ(), Q4: mkQ() };
    let hasRevenueType = false;

    /* ── BOOKED (ORDER SHEET, current year) ── */
    const orderData = (workbookData['ORDER SHEET'] || []).filter(r => isCountryMatch(r, filterCountry));
    if (orderData.length > 0) {
        const oKeys = Object.keys(orderData[0]);
        const oTcvKey = findKorTcvKey(oKeys);
        const oArrKey = findArrKey(oKeys);
        const oStartKey = findContractStartKey(oKeys);
        const oNameKey = findDealNameKey(oKeys);
        const oRevTypeKey = findRevenueTypeKey(oKeys);
        const oCountryKey = findCountryKey(oKeys);
        hasRevenueType = !!oRevTypeKey;

        orderData.forEach(row => {
            const d = parseExcelDateSafe(row[oStartKey]);
            if (!d || d.getFullYear() !== currentYear) return;
            const qId = `Q${Math.floor(d.getMonth() / 3) + 1}`;
            const arrVal = oArrKey ? parseCurrency(row[oArrKey]) : 0;
            const tcvVal = oTcvKey ? parseCurrency(row[oTcvKey]) : 0;
            const name = oNameKey ? String(row[oNameKey] || 'N/A').trim() : 'N/A';
            const country = oCountryKey ? (normalizeCountry(row[oCountryKey]) || '') : '';
            const rType = _normalizeRevenueType(oRevTypeKey ? row[oRevTypeKey] : null);
            quarters[qId].booked.arr += arrVal;
            quarters[qId].booked.tcv += tcvVal;
            quarters[qId].booked.deals.push({ name, country, arr: arrVal, tcv: tcvVal, revenueType: rType });
            const bucket = quarters[qId].booked.byType[rType]
                || (quarters[qId].booked.byType[rType] = { tcv: 0, arr: 0, deals: 0 });
            bucket.tcv += tcvVal;
            bucket.arr += arrVal;
            bucket.deals += 1;
        });
    }

    /* ── FORECAST (PIPELINE, weighted by stage probability) ── */
    const pipelineData = (workbookData['PIPELINE'] || []).filter(r => isCountryMatch(r, filterCountry));
    if (pipelineData.length > 0) {
        const pStats = getPipelineStats(pipelineData, []);
        ['Q1', 'Q2', 'Q3', 'Q4'].forEach(q => {
            const qData = pStats.pipelineByQuarter[q];
            if (!qData) return;
            qData.deals.forEach(d => {
                const wTcv = d.weighted || 0;
                const tcv = d.amount || 0;
                const years = d.years > 0 ? d.years : 1;
                const wArr = wTcv / years;
                const arr = tcv / years;
                quarters[q].forecast.wTcv += wTcv;
                quarters[q].forecast.wArr += wArr;
                quarters[q].forecast.tcv += tcv;
                quarters[q].forecast.arr += arr;
                quarters[q].forecast.deals.push({
                    name: d.name,
                    country: d.country || '',
                    weighted: wTcv,
                    wArr,
                    tcv,
                    arr,
                    stage: d.stage || 'Unknown',
                    revenueType: d.revenueType || 'Unspecified'
                });
            });
        });
    }

    /* ── RENEWAL (END USER (CSM), license end date in current year) ── */
    const csmData = (workbookData['END USER (CSM)'] || []).filter(r => isCountryMatch(r, filterCountry));
    const csmCountryKey = csmData.length > 0 ? findCountryKey(Object.keys(csmData[0])) : null;
    csmData.forEach(row => {
        const endDate = parseExcelDateSafe(row['End License Date']);
        if (!endDate || endDate.getFullYear() !== currentYear) return;
        const qId = `Q${Math.floor(endDate.getMonth() / 3) + 1}`;
        const arrVal = parseCurrency(row['ARR Amount']);
        const name = String(row['End User'] || 'Unknown').trim();
        const country = csmCountryKey ? (normalizeCountry(row[csmCountryKey]) || '') : '';
        const status = row['Status'] || '';
        const diffDays = Math.ceil((endDate - today) / 86400000);
        const dDay = diffDays === 0 ? 'D-Day' : (diffDays > 0 ? `D-${diffDays}` : `D+${Math.abs(diffDays)}`);
        quarters[qId].renewal.arr += arrVal;
        quarters[qId].renewal.deals.push({
            name,
            country,
            currentArr: arrVal,
            targetArr: arrVal,
            endDate: endDate.toISOString().split('T')[0],
            dDay,
            status
        });
    });

    /* ── Sort each list and trim deals to N for display ──
       Forecast: closest-to-close stage first (Negotiation → Quotation → PoC → Discovery), then largest KTCV. */
    const FORECAST_STAGE_RANK = { negotiation: 0, quotation: 1, poc: 2, discovery: 3 };
    const stageRank = s => {
        const r = FORECAST_STAGE_RANK[String(s || '').trim().toLowerCase()];
        return r === undefined ? 99 : r;
    };
    ['Q1', 'Q2', 'Q3', 'Q4'].forEach(q => {
        quarters[q].booked.deals.sort((a, b) => (b.arr || b.tcv) - (a.arr || a.tcv));
        quarters[q].forecast.deals.sort((a, b) => (stageRank(a.stage) - stageRank(b.stage)) || (b.tcv - a.tcv));
        quarters[q].renewal.deals.sort((a, b) => b.currentArr - a.currentArr);
    });

    /* ── Annual KPI totals ── */
    const kpiTotals = ['Q1', 'Q2', 'Q3', 'Q4'].reduce((acc, q) => ({
        bookedArr:   acc.bookedArr   + quarters[q].booked.arr,
        bookedTcv:   acc.bookedTcv   + quarters[q].booked.tcv,
        renewalArr:  acc.renewalArr  + quarters[q].renewal.arr,
        weightedArr: acc.weightedArr + quarters[q].forecast.wArr
    }), { bookedArr: 0, bookedTcv: 0, renewalArr: 0, weightedArr: 0 });

    return { country: countryLabel, currentYear, currentQuarter, yearState, quarters, kpiTotals, hasRevenueType };
}

/* ═══════════════════════════════════════════════════════════════
   PARTNER
   ═══════════════════════════════════════════════════════════════ */

/**
 * Normalize a partner display name so variants collapse to one entry.
 * Blank / Unknown / "Direct/Unknown" all become "Direct".
 * Trailing parentheticals like "Bangun Selaras Solusindo (BSS)" are stripped
 * so the POC sheet's short form merges with the PARTNER sheet's long form.
 * @param {*} raw
 * @returns {string}
 */
function normalizePartnerName(raw) {
    let n = String(raw == null ? '' : raw).trim();
    if (!n) return 'Direct';
    const lower = n.toLowerCase();
    if (lower === 'unknown' || lower === 'n/a' || lower === 'direct/unknown' || lower === 'direct_unknown') return 'Direct';
    n = n.replace(/\s*\([^)]*\)\s*$/, '').trim();
    return n || 'Direct';
}

/**
 * @param {Object[]} data
 * @param {string|null} filterCountry
 * @param {Object} workbookData
 * @param {('current'|'previous'|'all')} [partnerYearFilter='all']
 * @returns {Object}
 */
export function getPartnerStats(data, filterCountry, workbookData, partnerYearFilter) {
    const pKeys = Object.keys(data[0]);
    const pCountryKey = findCountryKey(pKeys);
    const pNameKey = findKey(pKeys, k => k.toLowerCase().includes('partner'), k => k.toLowerCase().includes('name')) || pKeys[0];

    const counts = {};
    const partnerGroups = {};
    const seenInCountry = {};
    data.forEach(r => {
        const country = normalizeCountry(r[pCountryKey]);
        if (!country) return;
        const norm = normalizePartnerName(r[pNameKey]);
        const key = norm.toLowerCase();
        if (!partnerGroups[country]) { partnerGroups[country] = []; seenInCountry[country] = new Set(); }
        if (seenInCountry[country].has(key)) return; // dedupe by normalized name
        seenInCountry[country].add(key);
        partnerGroups[country].push(r);
        counts[country] = (counts[country] || 0) + 1;
    });

    const pocDataForPartner = workbookData['POC'] || [];
    const currentPartnerNames = new Set(data.map(p => normalizePartnerName(p[pNameKey]).toLowerCase()));

    const currentYear = getReportYear();
    const yearFilter = partnerYearFilter || 'all';
    const targetYear = yearFilter === 'current' ? currentYear
        : yearFilter === 'previous' ? (currentYear - 1)
        : null;

    let pRankingData = {};
    pocDataForPartner.forEach(r => {
        const keys = Object.keys(r);
        const sKey = findStatusKey(keys);
        const statusStr = sKey ? String(r[sKey]).trim().toLowerCase() : '';
        const isRunning = statusStr.includes('running') || statusStr.includes('progress') || statusStr.includes('ing');
        const isWon = statusStr.includes('won') || statusStr.includes('complete');
        if (!isRunning && !isWon) return;

        if (targetYear !== null) {
            const startKey = findPocStartKey(keys);
            const d = parseExcelDateSafe(r[startKey]);
            if (!d || d.getFullYear() !== targetYear) return;
        }

        const pKey = findKey(keys, k => k.toLowerCase() === 'partner');
        const pName = normalizePartnerName(pKey ? r[pKey] : '');

        if (filterCountry && pName !== 'Direct' && !currentPartnerNames.has(pName.toLowerCase())) return;

        const vKey = findEstimatedValueKey(keys);
        const estValTotal = vKey ? parseCurrency(r[vKey]) : 0;
        const pocNameKey = findPocNameKey(keys);
        const customer = pocNameKey ? String(r[pocNameKey] || '').trim() : '';

        if (!pRankingData[pName]) pRankingData[pName] = { count: 0, sumValue: 0, wonCount: 0, wonValue: 0, customers: new Set(), wonCustomers: new Set() };
        if (isRunning) {
            pRankingData[pName].count += 1;
            pRankingData[pName].sumValue += estValTotal;
            if (customer) pRankingData[pName].customers.add(customer);
        }
        if (isWon) {
            pRankingData[pName].wonCount += 1;
            pRankingData[pName].wonValue += estValTotal;
            if (customer) pRankingData[pName].wonCustomers.add(customer);
        }
    });

    const partnersArr = Object.entries(pRankingData).map(([name, st]) => ({
        name,
        count: st.count,
        sumValue: st.sumValue,
        wonCount: st.wonCount,
        wonValue: st.wonValue,
        customerCount: st.customers.size,
        wonCustomerCount: st.wonCustomers.size
    }));

    // Revenue ranking sourced from ORDER SHEET (signed contracts), not POC.
    // POC tracks evaluation status; revenue and deal count belong to closed orders.
    const orderData = workbookData['ORDER SHEET'] || [];
    const revenueByPartner = {};
    if (orderData.length > 0) {
        const oKeys = Object.keys(orderData[0]);
        const oPartnerKey = findKey(oKeys, k => k.toLowerCase() === 'partner', k => k.toLowerCase().includes('partner'));
        const oCountryKey = findCountryKey(oKeys);
        const oTcvKey = findKorTcvKey(oKeys);
        const oStartKey = findContractStartKey(oKeys);

        orderData.forEach(r => {
            if (oStartKey == null) return;
            const d = parseExcelDateSafe(r[oStartKey]);
            if (!d) return;
            if (targetYear !== null && d.getFullYear() !== targetYear) return;

            if (filterCountry && filterCountry !== 'All') {
                const orderCountry = oCountryKey ? normalizeCountry(r[oCountryKey]) : '';
                if (orderCountry !== filterCountry) return;
            }

            const pName = normalizePartnerName(oPartnerKey ? r[oPartnerKey] : '');
            const tcv = oTcvKey ? parseCurrency(r[oTcvKey]) : 0;
            if (!revenueByPartner[pName]) revenueByPartner[pName] = { name: pName, wonCount: 0, wonValue: 0 };
            revenueByPartner[pName].wonCount += 1;
            revenueByPartner[pName].wonValue += tcv;
        });
    }
    const revenuePartnersArr = Object.values(revenueByPartner);

    /* ── Activation status (PARTNER sheet "Activation Status") ── */
    const activationKey = findKey(pKeys, k => k.toLowerCase().includes('activation'));
    const accTcvKey = findKey(pKeys, k => {
        const l = k.toLowerCase();
        return l.includes('accumulated') && l.includes('tcv') && !l.includes('number');
    });

    // Same deduped population the country tiles count.
    const dedupedPartnerRows = Object.values(partnerGroups).flat();
    const activePartners = dedupedPartnerRows
        .filter(r => activationKey && String(r[activationKey]).trim().toLowerCase() === 'active')
        .map(r => ({
            name: normalizePartnerName(r[pNameKey]),
            country: normalizeCountry(r[pCountryKey]) || '',
            tcv: accTcvKey ? parseCurrency(r[accTcvKey]) : 0
        }))
        .sort((a, b) => b.tcv - a.tcv);

    /* ── Open pipeline: PIPELINE weighted KOR TCV in open stages ── */
    const OPEN_STAGES = new Set(['discovery', 'quotation', 'negotiation', 'poc']);
    const pipelineRows = ((workbookData && workbookData['PIPELINE']) || [])
        .filter(r => isCountryMatch(r, filterCountry));
    let plStageKey, plWeightedKey, plPartnerKey, plDealNameKey, plCloseKey, plTechKey, plSalesKey;
    if (pipelineRows.length > 0) {
        const plKeys = Object.keys(pipelineRows[0]);
        plStageKey    = findKey(plKeys, k => k.toLowerCase().includes('deal stage'), k => k.toLowerCase() === 'stage');
        plWeightedKey = findKey(plKeys, k => { const u = k.toUpperCase(); return u.includes('WEIGHTED') && u.includes('KOR TCV'); });
        plPartnerKey  = findKey(plKeys, k => k.toLowerCase() === 'partner', k => k.toLowerCase().includes('partner'));
        plDealNameKey = findKey(plKeys, k => k.toLowerCase().includes('deal name'));
        plCloseKey    = findKey(plKeys, k => k.toLowerCase().includes('close date'), k => k.toLowerCase().includes('close'));
        plTechKey     = findKey(plKeys, k => k.toLowerCase().includes('technical ownership'));
        plSalesKey    = findKey(plKeys, k => {
            const l = k.toLowerCase();
            return l.includes('ownership') && (l.includes('sales') || l.includes('prospect'));
        });
    }

    const openPipeByName = {};
    let openPipelineTotal = 0;
    let openPipelineDeals = 0;
    pipelineRows.forEach(r => {
        const stage = plStageKey ? String(r[plStageKey]).trim().toLowerCase() : '';
        if (!OPEN_STAGES.has(stage)) return;
        const w = plWeightedKey ? parseCurrency(r[plWeightedKey]) : 0;
        const pName = normalizePartnerName(plPartnerKey ? r[plPartnerKey] : '');
        const key = pName.toLowerCase();
        if (!openPipeByName[key]) openPipeByName[key] = { name: pName, total: 0, count: 0 };
        openPipeByName[key].total += w;
        openPipeByName[key].count += 1;
        openPipelineTotal += w;
        openPipelineDeals += 1;
    });

    /* ── Partner tiers from Accumulated TCV percentiles ──
       Gold ≥ p80, Silver ≥ p20, Bronze > 0, Not Activated = 0.
       Percentiles run over revenue-producing partners only, on the FULL
       PARTNER sheet, so a partner's tier never shifts with the country filter. */
    const tierSourceRows = (workbookData && workbookData['PARTNER'] && workbookData['PARTNER'].length > 0)
        ? workbookData['PARTNER'] : data;
    const tKeys = Object.keys(tierSourceRows[0] || {});
    const tNameKey = findKey(tKeys, k => k.toLowerCase().includes('company'), k => k.toLowerCase().includes('name')) || tKeys[0];
    const tCountryKey = findCountryKey(tKeys);
    const tActivationKey = findKey(tKeys, k => k.toLowerCase().includes('activation'));
    const tAccTcvKey = findKey(tKeys, k => {
        const l = k.toLowerCase();
        return l.includes('accumulated') && l.includes('tcv') && !l.includes('number');
    });

    const tierSeen = new Set();
    const tierEntries = [];
    tierSourceRows.forEach(r => {
        const name = normalizePartnerName(r[tNameKey]);
        const key = name.toLowerCase();
        if (key === 'direct' || tierSeen.has(key)) return;
        tierSeen.add(key);
        tierEntries.push({
            name,
            key,
            country: tCountryKey ? (normalizeCountry(r[tCountryKey]) || '') : '',
            tcv: tAccTcvKey ? parseCurrency(r[tAccTcvKey]) : 0,
            status: tActivationKey ? String(r[tActivationKey]).trim() : ''
        });
    });
    const producingTcvs = tierEntries.filter(e => e.tcv > 0).map(e => e.tcv).sort((a, b) => a - b);
    const percentileInc = (p) => {
        if (producingTcvs.length === 0) return 0;
        const idx = (producingTcvs.length - 1) * p;
        const lo = Math.floor(idx), hi = Math.ceil(idx);
        return producingTcvs[lo] + (producingTcvs[hi] - producingTcvs[lo]) * (idx - lo);
    };
    const tierP80 = percentileInc(0.8);
    const tierP20 = percentileInc(0.2);
    const tierOf = (tcv) => tcv <= 0 ? 'Not Activated' : tcv >= tierP80 ? 'Gold' : tcv >= tierP20 ? 'Silver' : 'Bronze';
    const tierByName = {};
    tierEntries.forEach(e => { e.tier = tierOf(e.tcv); tierByName[e.key] = e.tier; });

    const tierInScope = (e) => !filterCountry || filterCountry === 'All' || e.country === filterCountry;
    const tierMembers = { 'Gold': [], 'Silver': [], 'Bronze': [], 'Not Activated': [] };
    tierEntries.filter(tierInScope).forEach(e => tierMembers[e.tier].push(e));
    Object.values(tierMembers).forEach(list => list.sort((a, b) => b.tcv - a.tcv));

    /* ── Sales & Technical Ownership splits from tagged PIPELINE deals ── */
    const normalizeOwner = (raw) => {
        const l = String(raw == null ? '' : raw).trim().toLowerCase();
        if (!l) return null;
        if (l.includes('whatap')) return 'WhaTap';
        if (l.includes('shared') || l.includes('joint')) return 'Shared';
        if (l.includes('partner')) return 'Partner';
        return null;
    };
    const ownershipByPartner = {};
    pipelineRows.forEach(r => {
        const techRaw = plTechKey ? String(r[plTechKey]).trim() : '';
        const salesRaw = plSalesKey ? String(r[plSalesKey]).trim() : '';
        if (!techRaw && !salesRaw) return;
        const pName = normalizePartnerName(plPartnerKey ? r[plPartnerKey] : '');
        const key = pName.toLowerCase();
        if (key === 'direct') return; // ownership split only meaningful for partner deals
        if (!ownershipByPartner[key]) ownershipByPartner[key] = {
            name: pName,
            taggedCount: 0,
            tech:  { 'Partner': 0, 'Shared': 0, 'WhaTap': 0, total: 0 },
            sales: { 'Partner': 0, 'Shared': 0, 'WhaTap': 0, total: 0 },
            deals: []
        };
        const e = ownershipByPartner[key];
        e.taggedCount += 1;
        const tOwn = normalizeOwner(techRaw);
        const sOwn = normalizeOwner(salesRaw);
        if (tOwn) { e.tech[tOwn] += 1; e.tech.total += 1; }
        if (sOwn) { e.sales[sOwn] += 1; e.sales.total += 1; }
        const closeD = plCloseKey ? parseExcelDateSafe(r[plCloseKey]) : null;
        e.deals.push({
            name: (plDealNameKey && String(r[plDealNameKey] || '').trim()) || '(unnamed)',
            stage: plStageKey ? String(r[plStageKey]).trim() : '',
            weighted: plWeightedKey ? parseCurrency(r[plWeightedKey]) : 0,
            closeDate: closeD
                ? `${closeD.getFullYear()}-${String(closeD.getMonth() + 1).padStart(2, '0')}-${String(closeD.getDate()).padStart(2, '0')}`
                : '',
            tech: techRaw || '—',
            sales: salesRaw || '—'
        });
    });
    const ownershipPartners = Object.values(ownershipByPartner)
        .sort((a, b) => b.taggedCount - a.taggedCount || a.name.localeCompare(b.name));

    return {
        counts,
        partnerGroups,
        sortedCountries: Object.keys(partnerGroups).sort((a, b) => partnerGroups[b].length - partnerGroups[a].length),
        sortedP: [...partnersArr].sort((a, b) => b.count - a.count || b.sumValue - a.sumValue),
        sortedByRevenue: revenuePartnersArr
            .filter(p => p.wonCount > 0)
            .sort((a, b) => b.wonValue - a.wonValue || b.wonCount - a.wonCount),
        sortedByCustomers: [...partnersArr]
            .filter(p => p.wonCustomerCount > 0)
            .sort((a, b) => b.wonCustomerCount - a.wonCustomerCount || b.wonCount - a.wonCount),
        pNameKey,
        partnerYearFilter: yearFilter,
        currentYear,
        previousYear: currentYear - 1,
        activation: {
            key: activationKey || null,
            active: activePartners.length,
            total: dedupedPartnerRows.length,
            pct: dedupedPartnerRows.length > 0 ? Math.round(activePartners.length / dedupedPartnerRows.length * 100) : 0,
            activeList: activePartners
        },
        openPipeline: {
            total: openPipelineTotal,
            dealCount: openPipelineDeals,
            partners: Object.values(openPipeByName).sort((a, b) => b.total - a.total)
        },
        openPipeByName,
        tiers: {
            p80: tierP80,
            p20: tierP20,
            producingCount: producingTcvs.length,
            members: tierMembers
        },
        tierByName,
        ownership: {
            partners: ownershipPartners,
            hasColumns: !!(plTechKey || plSalesKey)
        }
    };
}

/* ═══════════════════════════════════════════════════════════════
   GENERIC COUNTRY STATS
   ═══════════════════════════════════════════════════════════════ */

/**
 * @param {Object[]} data
 * @param {string|null} filterCountry
 * @returns {Object|null}
 */
export function getGenericCountryStats(data, filterCountry) {
    if (!data || data.length === 0) return null;
    const keys = Object.keys(data[0]);
    const countryKey = findCountryKey(keys);
    if (!countryKey) return null;

    const countryCounts = {};
    const yearlyCounts = {};

    const getYear = (row) => {
        const dKey = findContractStartKey(keys) || findKey(keys, k => k.toUpperCase().includes('YEAR'));
        const d = parseExcelDateSafe(row[dKey]);
        if (d) return d.getFullYear().toString();
        const v = row[dKey];
        if (v) { const m = String(v).match(/(20\d{2})/); if (m) return m[1]; }
        return 'Unknown';
    };

    data.forEach(row => {
        const c = normalizeCountry(row[countryKey]);
        if (c) {
            countryCounts[c] = (countryCounts[c] || 0) + 1;
            const y = getYear(row);
            if (!yearlyCounts[y]) yearlyCounts[y] = {};
            yearlyCounts[y][c] = (yearlyCounts[y][c] || 0) + 1;
        }
    });

    return {
        sortedTotal: Object.entries(countryCounts).sort(sortCountriesByCount),
        yearlyCounts,
        sortedYears: Object.keys(yearlyCounts).sort((a, b) => (a === 'Unknown' ? 1 : b === 'Unknown' ? -1 : b - a))
    };
}

/* ═══════════════════════════════════════════════════════════════
   EXPIRING CONTRACTS
   ═══════════════════════════════════════════════════════════════ */

/**
 * @param {Object[]} data
 * @returns {Object[]|null}
 */
export function getExpiringContractsStats(data) {
    if (!data || data.length === 0) return null;
    const keys = Object.keys(data[0]);
    const endKey = findContractEndKey(keys);
    if (!endKey) return null;

    const dealNameKey = findDealNameKey(keys);
    const clientKey = findKey(keys, k => k.toUpperCase().includes('CLIENT'), k => k.toUpperCase().includes('CUSTOMER'), k => k.toUpperCase().includes('ACCOUNT'));
    const contractYrKey = findKey(keys, k => k.toUpperCase().replace(/\s/g, '').includes('CONTRACTYR'), k => k.toUpperCase().includes('YR'), k => k.toUpperCase().includes('YEAR'));

    const now = new Date();
    now.setHours(0, 0, 0, 0);
    const threeMonthsLater = new Date(now);
    threeMonthsLater.setMonth(now.getMonth() + 3);

    const expiringDeals = data.filter(row => {
        const expDate = parseExcelDateSafe(row[endKey]);
        return expDate && expDate >= now && expDate <= threeMonthsLater;
    }).sort((a, b) => (parseExcelDateSafe(a[endKey]) || 0) - (parseExcelDateSafe(b[endKey]) || 0));

    if (expiringDeals.length === 0) return null;

    return expiringDeals.map(deal => {
        const expDate = parseExcelDateSafe(deal[endKey]);
        let name = 'Unknown Deal';
        if (dealNameKey && deal[dealNameKey]) name = deal[dealNameKey];
        else if (clientKey && deal[clientKey]) name = deal[clientKey];
        return { name, date: expDate ? expDate.toISOString().split('T')[0] : 'N/A', year: contractYrKey ? deal[contractYrKey] : '' };
    });
}

/* ═══════════════════════════════════════════════════════════════
   CHURN RISK
   ═══════════════════════════════════════════════════════════════ */

/**
 * Combines ORDER SHEET + CSM data to produce tiered churn risk stats.
 * @param {Object[]} orderData  - Rows from ORDER SHEET
 * @param {Object[]} csmData    - Rows from END USER (CSM)
 * @returns {{ critical: Object[], warning: Object[], overdue: Object[], totalArrAtRisk: number, criticalArr: number, warningArr: number, overdueArr: number }|null}
 */
export function getChurnRiskStats(orderData, csmData) {
    const now = new Date();
    now.setHours(0, 0, 0, 0);
    const in30 = new Date(now); in30.setDate(now.getDate() + 30);
    const in90 = new Date(now); in90.setDate(now.getDate() + 90);

    const items = [];

    // --- CSM sheet (preferred: has ARR Amount, TCV Amount, Country, Status) ---
    if (csmData && csmData.length > 0) {
        csmData.forEach(row => {
            const d = parseExcelDateSafe(row['End License Date']);
            if (!d) return;
            const daysLeft = Math.ceil((d - now) / 86400000);
            const arr = parseCurrency(row['ARR Amount']) || 0;
            const tcv = parseCurrency(row['TCV Amount']) || 0;
            const name = String(row['End User'] || row['Customer'] || 'Unknown').trim();
            if (!name || name === 'Unknown') return;
            items.push({
                name,
                country: String(row['Country'] || '').trim(),
                date: d.toISOString().split('T')[0],
                daysLeft,
                arr,
                tcv,
                status: String(row['Status'] || '').trim(),
                source: 'csm'
            });
        });
    }

    // --- ORDER SHEET (supplement: adds deals not in CSM) ---
    if (orderData && orderData.length > 0) {
        const keys = Object.keys(orderData[0]);
        const endKey = findContractEndKey(keys);
        const dealNameKey = findDealNameKey(keys);
        const arrKey = findArrKey(keys);
        const countryKey = findCountryKey(keys);
        const existingNames = new Set(items.map(i => i.name.toLowerCase()));

        if (endKey) {
            orderData.forEach(row => {
                const d = parseExcelDateSafe(row[endKey]);
                if (!d) return;
                const daysLeft = Math.ceil((d - now) / 86400000);
                if (daysLeft > 90) return;
                const name = String((dealNameKey && row[dealNameKey]) || 'Unknown').trim();
                if (!name || name === 'Unknown' || existingNames.has(name.toLowerCase())) return;
                items.push({
                    name,
                    country: String((countryKey && row[countryKey]) || '').trim(),
                    date: d.toISOString().split('T')[0],
                    daysLeft,
                    arr: parseCurrency(arrKey && row[arrKey]) || 0,
                    tcv: 0,
                    status: '',
                    source: 'order'
                });
            });
        }
    }

    if (items.length === 0) return null;

    const byArr = (a, b) => b.arr - a.arr || a.daysLeft - b.daysLeft;

    const overdue  = items.filter(i => i.daysLeft < 0).sort(byArr);
    const critical = items.filter(i => i.daysLeft >= 0 && i.daysLeft <= 30).sort(byArr);
    const warning  = items.filter(i => i.daysLeft > 30 && i.daysLeft <= 90).sort(byArr);

    const sumArr = arr => arr.reduce((s, i) => s + i.arr, 0);
    const criticalArr = sumArr(critical);
    const warningArr  = sumArr(warning);
    const overdueArr  = sumArr(overdue);

    if (critical.length === 0 && warning.length === 0 && overdue.length === 0) return null;

    return { critical, warning, overdue, criticalArr, warningArr, overdueArr, totalArrAtRisk: criticalArr + warningArr + overdueArr };
}

/* ═══════════════════════════════════════════════════════════════
   PARTNER PERFORMANCE
   ═══════════════════════════════════════════════════════════════ */

/**
 * @param {Object[]} data
 * @returns {Object[]|null}
 */
export function getPartnerPerformanceStats(data) {
    if (!data || data.length === 0) return null;
    const keys = Object.keys(data[0]);
    const companyKey = findKey(keys, k => k.toLowerCase().replace(/\s/g, '') === 'companyname');
    const countryKey = findCountryKey(keys);
    const tcvKey = findKey(keys, k => k.toLowerCase().replace(/\s/g, '') === 'accumulatedtcv');

    if (!companyKey || !tcvKey) return null;

    const stats = data.map(row => ({
        name: String(row[companyKey] || 'Unknown').trim(),
        country: String(row[countryKey] || 'N/A').trim(),
        tcv: parseCurrency(row[tcvKey])
    })).filter(p => p.tcv > 0).sort((a, b) => b.tcv - a.tcv).slice(0, 10);

    return stats.length > 0 ? stats : null;
}

/* ═══════════════════════════════════════════════════════════════
   PARTNER ROI
   ═══════════════════════════════════════════════════════════════ */

/**
 * Computes win-rate and value-per-POC efficiency for each partner.
 * @param {Object[]} pocData
 * @param {string|null} filterCountry
 * @returns {{ partners: Object[], avgWinRate: number }|null}
 */
export function getPartnerROIStats(pocData, filterCountry) {
    if (!pocData || pocData.length === 0) return null;

    const byPartner = {};

    pocData.forEach(r => {
        const keys = Object.keys(r);
        const cKey = findCountryKey(keys);
        const pKey = findKey(keys, k => k.toLowerCase() === 'partner');
        const sKey = findStatusKey(keys);
        const vKey = findEstimatedValueKey(keys);

        if (filterCountry) {
            const country = normalizeCountry(r[cKey]);
            if (country !== filterCountry) return;
        }

        let pName = pKey ? String(r[pKey] || '').trim() : '';
        if (!pName) pName = 'Direct/Unknown';

        const status = sKey ? String(r[sKey]).trim().toLowerCase() : '';
        const value = vKey ? parseCurrency(r[vKey]) : 0;

        if (!byPartner[pName]) byPartner[pName] = { total: 0, won: 0, drop: 0, running: 0, hold: 0, wonValue: 0 };

        byPartner[pName].total++;
        if (status.includes('won')) { byPartner[pName].won++; byPartner[pName].wonValue += value; }
        else if (status.includes('drop') || status.includes('lost')) byPartner[pName].drop++;
        else if (status.includes('running') || status.includes('progress')) byPartner[pName].running++;
        else if (status.includes('hold')) byPartner[pName].hold++;
        else byPartner[pName].hold++; // others
    });

    if (Object.keys(byPartner).length === 0) return null;

    // Average win rate across partners that have at least one decided POC
    const decidedRates = Object.values(byPartner)
        .map(p => { const d = p.won + p.drop; return d > 0 ? p.won / d : null; })
        .filter(r => r !== null);
    const avgWinRate = decidedRates.length > 0
        ? Math.round(decidedRates.reduce((s, r) => s + r, 0) / decidedRates.length * 100)
        : 0;

    const partners = Object.entries(byPartner).map(([name, p]) => {
        const decided = p.won + p.drop;
        const winRate = decided > 0 ? Math.round(p.won / decided * 100) : null;
        const valuePerPoc = p.total > 0 ? Math.round(p.wonValue / p.total) : 0;
        let efficiency = 'normal';
        if (winRate !== null && decided >= 2) {
            if (winRate >= avgWinRate + 10) efficiency = 'efficient';
            else if (winRate <= avgWinRate - 15 && p.total >= 3) efficiency = 'low-win';
        }
        return { name, ...p, decided, winRate, valuePerPoc, efficiency };
    }).filter(p => p.total > 0).sort((a, b) => b.total - a.total || b.wonValue - a.wonValue);

    return partners.length > 0 ? { partners, avgWinRate } : null;
}

/* ═══════════════════════════════════════════════════════════════
   PIPELINE COVERAGE
   ═══════════════════════════════════════════════════════════════ */

/**
 * Computes quarterly pipeline coverage ratio vs. last-year TCV as benchmark.
 * @param {Object[]} pData   - PIPELINE rows
 * @param {Object[]} orderData - ORDER SHEET rows
 * @returns {Object|null}
 */
export function getPipelineCoverageStats(pData, orderData) {
    if (!pData || pData.length === 0) return null;

    const now = new Date();
    const currentYear = getReportYear();
    const _ys = getReportYearState(currentYear);
    const currentQ = _ys === 'past' ? 5 : _ys === 'future' ? 0 : Math.floor(now.getMonth() / 3) + 1;

    const bookedByQ    = { Q1: 0, Q2: 0, Q3: 0, Q4: 0 };
    const lastYearByQ  = { Q1: 0, Q2: 0, Q3: 0, Q4: 0 };

    if (orderData && orderData.length > 0) {
        const oKeys = Object.keys(orderData[0]);
        const tcvKey   = findKorTcvKey(oKeys);
        const startKey = findContractStartKey(oKeys);
        orderData.forEach(row => {
            const d   = parseExcelDateSafe(row[startKey]);
            const tcv = parseCurrency(row[tcvKey]);
            if (!d || !tcv) return;
            const yr  = d.getFullYear();
            const qId = `Q${Math.floor(d.getMonth() / 3) + 1}`;
            if (yr === currentYear)     bookedByQ[qId]   += tcv;
            else if (yr === currentYear - 1) lastYearByQ[qId] += tcv;
        });
    }

    const weightedByQ = { Q1: 0, Q2: 0, Q3: 0, Q4: 0 };
    const rawByQ      = { Q1: 0, Q2: 0, Q3: 0, Q4: 0 };
    const countByQ    = { Q1: 0, Q2: 0, Q3: 0, Q4: 0 };

    pData.forEach(r => {
        const keys    = Object.keys(r);
        const qKey    = findKey(keys, k => k.toLowerCase() === 'quarter', k => k.toLowerCase().includes('qtr'), k => k.toLowerCase() === 'q');
        const wAmtKey = findKey(keys, k => (k.toUpperCase().includes('WEIGHTED') && k.toUpperCase().includes('KOR TCV')) || k === 'Weighted Amount');
        const amtKey  = findKey(keys, k => (k.toUpperCase().includes('KOR TCV') && k.toUpperCase().includes('USD')) || k === 'Amount');
        if (!qKey || !r[qKey]) return;
        // Year-aware: "Q1-2027" must not count toward this year's coverage.
        const qId = matchQuarterForYear(r[qKey], currentYear) || null;
        if (!qId) return;
        weightedByQ[qId] += parseCurrency(wAmtKey && r[wAmtKey]) || 0;
        rawByQ[qId]      += parseCurrency(amtKey  && r[amtKey])  || 0;
        countByQ[qId]++;
    });

    const quarters = ['Q1', 'Q2', 'Q3', 'Q4'].map((q, i) => {
        const qNum     = i + 1;
        const isPast   = qNum < currentQ;
        const isCurrent = qNum === currentQ;
        const target   = lastYearByQ[q];
        const booked   = bookedByQ[q];
        const weighted = weightedByQ[q];
        const effective = isPast ? booked : booked + weighted;
        const coverage = target > 0 ? Math.round(effective / target * 100) : null;
        return { q, qNum, isPast, isCurrent, target, booked, weighted, raw: rawByQ[q], count: countByQ[q], effective, coverage };
    });

    const totalWeighted = Object.values(weightedByQ).reduce((s, v) => s + v, 0);
    const totalBooked   = Object.values(bookedByQ).reduce((s, v) => s + v, 0);
    const totalTarget   = Object.values(lastYearByQ).reduce((s, v) => s + v, 0);
    const annualCoverage = totalTarget > 0 ? Math.round((totalBooked + totalWeighted) / totalTarget * 100) : null;

    return { quarters, currentQ, totalWeighted, totalBooked, totalTarget, annualCoverage };
}

/* ═══════════════════════════════════════════════════════════════
   POC
   ═══════════════════════════════════════════════════════════════ */

/**
 * @param {Object[]} data
 * @param {Object} filters
 * @param {Object} workbookData
 * @returns {{ stats: Object, uniqueValues: Object }}
 */
export function getPocStats(data, filters, workbookData) {
    const sheet9Data = workbookData['Sheet9'] || [];
    const mergedData = data.map(pRow => {
        const nameKey = findPocNameKey(Object.keys(pRow));
        const pName = nameKey ? String(pRow[nameKey]).trim().toLowerCase() : '';
        const matchedS9 = sheet9Data.find(sRow => {
            const sNameKey = findPocNameKey(Object.keys(sRow));
            return sNameKey && String(sRow[sNameKey]).trim().toLowerCase() === pName;
        });
        return { ...pRow, _s9: matchedS9 || {} };
    });

    const uniqueValues = { countries: new Set(['All']), industries: new Set(['All']), partners: new Set(['All']) };
    mergedData.forEach(r => {
        const cKey = findCountryKey(Object.keys(r));
        const iKey = findKey(Object.keys(r), k => k.toLowerCase().includes('industry'));
        const pKey = findKey(Object.keys(r), k => k.toLowerCase() === 'partner');
        if (cKey && r[cKey]) uniqueValues.countries.add(normalizeCountry(r[cKey]));
        if (iKey && r[iKey]) uniqueValues.industries.add(String(r[iKey]).trim());
        if (pKey && r[pKey]) uniqueValues.partners.add(String(r[pKey]).trim());
    });

    const displayData = mergedData.filter(r => {
        const cKey = findCountryKey(Object.keys(r));
        const rCountry = cKey ? normalizeCountry(r[cKey]) : '';
        const rIndustry = String(r[findKey(Object.keys(r), k => k.toLowerCase().includes('industry'))] || '').trim();
        const rPartner = String(r[findKey(Object.keys(r), k => k.toLowerCase() === 'partner')] || '').trim();
        return (filters.country === 'All' || rCountry === filters.country) &&
            (filters.industry === 'All' || rIndustry === filters.industry) &&
            (filters.partner === 'All' || rPartner === filters.partner);
    });

    let s = {
        longTermCount: 0, midTermCount: 0, normalCount: 0,
        runningList: [], staledRunningList: [], overTwoMonthsList: [], runningNames: [], overTwoMonthsNames: [],
        partnerRunDays: {},
        statusStats: { won: 0, drop: 0, running: 0, hold: 0, others: 0 },
        totalWonDays: 0, wonCountForStats: 0,
        totalHold: 0, holdNames: [],
        influxData: Array(12).fill(0).map(() => ({ count: 0, estimated: 0, weighted: 0, accounts: [] })),
        industryVal: {}, partnerRankingData: {},
        monthlyActive: Array(12).fill(0).map(() => ({ count: 0, tcv: 0 }))
    };

    displayData.forEach(r => {
        const allKeys = Object.keys(r);
        const s9Keys = Object.keys(r._s9 || {});

        const wdKey = findKey(allKeys, k => k.toLowerCase().includes('working days'), k => k.toLowerCase().includes('workingdays'), k => k.toLowerCase().includes('running days'));
        const s9WdKey = findKey(s9Keys, k => k.toLowerCase().includes('working days'), k => k.toLowerCase().includes('workingdays'), k => k.toLowerCase().includes('running days'));
        let runningDays = Number(r[wdKey] || (r._s9 && r._s9[s9WdKey]) || 0);

        if (runningDays >= 100) s.longTermCount++; else if (runningDays >= 60) s.midTermCount++; else s.normalCount++;

        const statusKey = findStatusKey(allKeys);
        const curStatus = String(r[statusKey] || '').trim().toLowerCase();

        // New Won Criteria
        const pnKey = findKey(allKeys, k => k.toLowerCase().replace(/\s/g, '') === 'pocnotes');
        const peKey = findKey(allKeys, k => k.toLowerCase().replace(/\s/g, '') === 'pocend');
        const notesStr = String(r[pnKey] || '').trim().toLowerCase();
        const pEndDate = parseExcelDateSafe(r[peKey]);
        const analysisYear = getReportYear();
        const now = new Date();
        const twoMonthsAgo = new Date(now);
        twoMonthsAgo.setMonth(twoMonthsAgo.getMonth() - 2);
        const isActuallyWon = notesStr.includes('won') && pEndDate && pEndDate.getFullYear() === analysisYear && pEndDate <= now;

        if (isActuallyWon || curStatus.includes('won') || curStatus.includes('complete')) {
            s.statusStats.won++;
        } else if (curStatus.includes('hold') || curStatus.includes('pause')) {
            s.totalHold++;
            const name = r[findPocNameKey(allKeys)] || 'Unknown';
            s.holdNames.push(name);
            s.statusStats.hold++;
        } else if (curStatus.includes('running') || curStatus.includes('progress') || curStatus.includes('ing')) {
            s.statusStats.running++;
            const name = r[findPocNameKey(allKeys)] || 'Unknown';
            s.runningNames.push(name);
        } else if (curStatus.includes('drop') || curStatus.includes('cancel') || curStatus.includes('fail')) {
            s.statusStats.drop++;
        } else if (curStatus !== '') {
            s.statusStats.others++;
        }

        const isWon = curStatus.includes('won') || curStatus.includes('complete') || isActuallyWon;

        const startValKey = findPocStartKey(allKeys);
        const startVal = r[startValKey];
        const startDateObj = startVal ? parseExcelDateSafe(startVal) : null;
        const daysSinceStart = startDateObj ? Math.floor((now - startDateObj) / (1000 * 60 * 60 * 24)) : null;
        const isOverTwoMonths = startDateObj ? startDateObj <= twoMonthsAgo : false;
        const startDateDisplay = startDateObj ? startDateObj.toLocaleDateString('en-US', { year: 'numeric', month: 'short', day: 'numeric' }) : null;

        if (!isWon && (curStatus.includes('running') || curStatus.includes('progress') || runningDays >= 100)) {
            let statusLabel = 'Running';
            let statusColor = '#007AFF';
            if (curStatus.includes('hold') || curStatus.includes('pause')) { statusLabel = 'Hold'; statusColor = '#FF9500'; }
            else if (curStatus.includes('drop') || curStatus.includes('cancel') || curStatus.includes('fail')) { statusLabel = 'Drop'; statusColor = '#FF3B30'; }
            else if (curStatus.includes('won') || curStatus.includes('complete')) { statusLabel = 'Won'; statusColor = '#34C759'; }
            else if (curStatus === '') { statusLabel = 'Others'; statusColor = '#9CA3AF'; }

            const estValEntry = parseCurrency(r[findEstimatedValueKey(allKeys)] || 0);
            const licEndKey = findKey(allKeys, k => k.toLowerCase().replace(/[^a-z]/g, '') === 'poclicenseend', k => k.toLowerCase().includes('license') && k.toLowerCase().includes('end'));
            const licEndDate = licEndKey ? parseExcelDateSafe(r[licEndKey]) : null;
            const indRaw = String(r[findKey(allKeys, k => k.toLowerCase().includes('industry'))] || 'Unknown').trim();
            const indClean = indRaw.split('|').pop().replace(/[ㄱ-ㅎㅏ-ㅣ가-힣]/g, '').trim() || indRaw || 'Unknown';

            const entry = {
                name: r[findPocNameKey(allKeys)] || 'Unknown',
                partner: r[findKey(allKeys, k => k.toLowerCase() === 'partner')] || 'Unknown',
                country: r[findCountryKey(allKeys)] || 'Unknown',
                industry: indClean,
                days: runningDays,
                status: statusLabel,
                statusColor,
                // Prefer the POC sheet's own "POC Notes" column so the dashboard stays in
                // sync with the POC tab; fall back to Sheet9's NOTES only when it's blank.
                notes: (pnKey && String(r[pnKey] || '').trim()) || (r._s9 && r._s9[findKey(s9Keys, k => k.toLowerCase().includes('notes'))]) || '',
                techComm: r[findKey(allKeys, k => k.toLowerCase().includes('technical comment'), k => k.toLowerCase().includes('report'))] || '',
                isStalled: runningDays >= 100,
                startDate: startDateDisplay,
                startDateMs: startDateObj ? startDateObj.getTime() : null,
                daysSinceStart,
                isOverTwoMonths,
                estValue: estValEntry,
                licenseEndMs: licEndDate ? licEndDate.getTime() : null,
                licenseEndDisplay: licEndDate ? licEndDate.toLocaleDateString('en-US', { year: 'numeric', month: 'short', day: 'numeric' }) : null
            };
            s.runningList.push(entry);
            if (runningDays >= 100) s.staledRunningList.push(entry);
            if (isOverTwoMonths) { s.overTwoMonthsList.push(entry); s.overTwoMonthsNames.push(entry.name); }
        }

        const estValKey = findEstimatedValueKey(allKeys);
        const wValKey = findWeightedValueKey(allKeys);
        const estVal = parseCurrency(r[estValKey] || 0);
        const wVal = parseCurrency(r[wValKey] || 0);

        if (startVal) {
            const d = parseExcelDateSafe(startVal);
            const pocAnalysisYear = getReportYear();
            if (d && d.getFullYear() === pocAnalysisYear) {
                const m = d.getMonth();
                s.influxData[m].count++;
                s.influxData[m].estimated += estVal;
                s.influxData[m].weighted += wVal;
                const pocNameKey = findPocNameKey(allKeys);
                if (pocNameKey && r[pocNameKey]) s.influxData[m].accounts.push(String(r[pocNameKey]).trim());
            }

            if (d) {
                let pocEndDate = new Date(8640000000000000);
                if (curStatus.includes('won') || curStatus.includes('drop') || curStatus.includes('fail') || curStatus.includes('complete')) {
                    pocEndDate = new Date(d.getTime() + (runningDays * 86400 * 1000));
                }
                for (let m = 0; m < 12; m++) {
                    const monthStart = new Date(pocAnalysisYear, m, 1);
                    const monthEnd = new Date(pocAnalysisYear, m + 1, 0);
                    if (d <= monthEnd && pocEndDate >= monthStart) {
                        s.monthlyActive[m].tcv += estVal;
                        s.monthlyActive[m].count++;
                    }
                }
            }
        }

        const pName = String(r[findKey(allKeys, k => k.toLowerCase() === 'partner')] || 'Unknown').trim();
        if (pName && pName !== 'Unknown' && pName !== '') {
            if (!s.partnerRunDays[pName]) s.partnerRunDays[pName] = { sum: 0, count: 0 };
            s.partnerRunDays[pName].sum += runningDays;
            s.partnerRunDays[pName].count++;
        }

        if (isActuallyWon) {
            const wd = parseCurrency(r[findKey(allKeys, k => k.toLowerCase().includes('working days'))] || 0);
            if (wd > 0) { s.totalWonDays += wd; s.wonCountForStats++; }
        }

        if (curStatus.includes('running') || curStatus.includes('progress') || curStatus.includes('ing')) {
            const rawInd = String(r[findKey(allKeys, k => k.toLowerCase().includes('industry'))] || 'Other').trim();
            const ind = rawInd.split('|').pop().replace(/[ㄱ-ㅎㅏ-ㅣ가-힣]/g, '').trim() || 'Other';
            s.industryVal[ind] = (s.industryVal[ind] || 0) + estVal;
            if (!s.partnerRankingData[pName]) s.partnerRankingData[pName] = { count: 0, sumValue: 0 };
            s.partnerRankingData[pName].count++;
            s.partnerRankingData[pName].sumValue += estVal;
        }
    });

    s.runningList.sort((a, b) => b.days - a.days);
    s.partnerAvg = Object.keys(s.partnerRunDays).map(p => ({ partner: p, avg: Math.round(s.partnerRunDays[p].sum / s.partnerRunDays[p].count) })).sort((a, b) => b.avg - a.avg);
    s.sortedIndustry = Object.entries(s.industryVal).map(([name, val]) => ({ name, val })).sort((a, b) => b.val - a.val);
    s.sortedPartnersRanking = Object.entries(s.partnerRankingData).map(([name, st]) => ({ name, ...st })).sort((a, b) => b.count - a.count || b.sumValue - a.sumValue);

    return { stats: s, uniqueValues };
}

/* ═══════════════════════════════════════════════════════════════
   PROJECT
   ═══════════════════════════════════════════════════════════════ */

/**
 * Compute aggregated stats for the PROJECT sheet (milestone / issue log).
 * Sheet columns: Country, POC, Date, Category, Status, Resolved Date, Log Details.
 * Builds per-POC timelines by joining PROJECT.POC → POC sheet's CRM POC Name to
 * pick up POC Start / POC End, then attaches each PROJECT row as an activity dot.
 * End User is derived from the ORDER SHEET (matched on the POC name) when present,
 * falling back to the POC name itself.
 * @param {Object[]} data - PROJECT sheet rows
 * @param {Object|string} filters - { country, poc, endUser } or 'All'/country string (back-compat)
 * @param {Object[]} pocSheetData - POC sheet rows for start/end dates
 * @param {Object[]} orderSheetData - ORDER SHEET rows for End User lookup
 * @returns {{stats: Object, uniqueValues: Object}}
 */
export function getProjectStats(data, filters = {}, pocSheetData = [], orderSheetData = []) {
    // Back-compat: callers used to pass a single country string.
    const f = (typeof filters === 'string' || filters === null)
        ? { country: filters || 'All', poc: 'All', endUser: 'All' }
        : { country: filters.country || 'All', poc: filters.poc || 'All', endUser: filters.endUser || 'All' };

    const currentYear = getReportYear();
    const uniqueValues = {
        countries: new Set(['All']),
        categories: new Set(),
        statuses: new Set(),
        pocs: new Set(['All']),
        endUsers: new Set(['All'])
    };

    const sample = data.find(r => Object.values(r).some(v => v !== null && v !== '')) || {};
    const keys = Object.keys(sample);
    const countryKey = findCountryKey(keys);
    const pocKey = findKey(keys, k => k.toLowerCase() === 'poc', k => k.toLowerCase().includes('poc'));
    const dateKey = findKey(keys, k => k.toLowerCase() === 'date', k => k.toLowerCase().includes('date') && !k.toLowerCase().includes('resolved'));
    const categoryKey = findKey(keys, k => k.toLowerCase().includes('category'));
    const statusKey = findStatusKey(keys);
    const resolvedKey = findKey(keys, k => k.toLowerCase().includes('resolved') && k.toLowerCase().includes('date'));
    const logKey = findKey(keys, k => k.toLowerCase().includes('log') || k.toLowerCase().includes('detail'));

    // Build POC name → { startMs, endMs, partner, country, status, industry } from the POC sheet.
    const pocMeta = new Map();
    (pocSheetData || []).forEach(pr => {
        const pKeys = Object.keys(pr);
        const nameKey = findPocNameKey(pKeys);
        if (!nameKey) return;
        const name = String(pr[nameKey] || '').trim();
        if (!name) return;
        const startKey = findPocStartKey(pKeys);
        const endKey = findKey(pKeys, k => k.toLowerCase().replace(/[^a-z0-9]/g, '') === 'pocend',
                                     k => k.toLowerCase().includes('poc') && k.toLowerCase().includes('end') && !k.toLowerCase().includes('license'));
        const partnerKey = findKey(pKeys, k => k.toLowerCase() === 'partner');
        const cKey = findCountryKey(pKeys);
        const sKey = findStatusKey(pKeys);
        const indKey = findKey(pKeys, k => k.toLowerCase().includes('industry'));
        const startD = startKey ? parseExcelDateSafe(pr[startKey]) : null;
        const endD = endKey ? parseExcelDateSafe(pr[endKey]) : null;
        pocMeta.set(name.toLowerCase(), {
            name,
            startMs: startD ? startD.getTime() : null,
            endMs: endD ? endD.getTime() : null,
            partner: partnerKey ? String(pr[partnerKey] || '').trim() : '',
            country: cKey ? normalizeCountry(pr[cKey]) : '',
            status: sKey ? String(pr[sKey] || '').trim() : '',
            industry: indKey ? String(pr[indKey] || '').trim() : ''
        });
    });

    // Build POC name → End User from ORDER SHEET. We match by either exact End User name
    // or by name being a substring (PoCs are often shorthand). Falls back to POC name.
    const orderEndUserByPoc = new Map();
    (orderSheetData || []).forEach(or => {
        const oKeys = Object.keys(or);
        const euKey = findKey(oKeys, k => k.toLowerCase().replace(/\s/g, '') === 'enduser', k => k.toLowerCase().includes('end user'));
        const eu = euKey ? String(or[euKey] || '').trim() : '';
        if (!eu) return;
        const norm = eu.toLowerCase();
        if (!orderEndUserByPoc.has(norm)) orderEndUserByPoc.set(norm, eu);
    });
    const resolveEndUser = (pocName) => {
        if (!pocName) return '';
        const key = pocName.toLowerCase();
        if (orderEndUserByPoc.has(key)) return orderEndUserByPoc.get(key);
        // Fuzzy: any ORDER SHEET End User that contains the POC name as a token.
        for (const [k, v] of orderEndUserByPoc) {
            if (k === key || k.includes(key) || key.includes(k)) return v;
        }
        return pocName;
    };

    // Seed unique values from full dataset so dropdowns don't shrink when filters apply.
    data.forEach(r => {
        if (countryKey && r[countryKey]) uniqueValues.countries.add(normalizeCountry(r[countryKey]));
        if (categoryKey && r[categoryKey]) uniqueValues.categories.add(String(r[categoryKey]).trim());
        if (statusKey && r[statusKey]) uniqueValues.statuses.add(String(r[statusKey]).trim());
        if (pocKey && r[pocKey]) {
            const p = String(r[pocKey]).trim();
            if (p) {
                uniqueValues.pocs.add(p);
                uniqueValues.endUsers.add(resolveEndUser(p));
            }
        }
    });

    const filtered = data.filter(r => {
        if (!Object.values(r).some(v => v !== null && v !== '')) return false;
        const c = countryKey ? normalizeCountry(r[countryKey]) : '';
        if (!(f.country === 'All' || !f.country || c === f.country)) return false;
        const p = pocKey ? String(r[pocKey] || '').trim() : '';
        if (!(f.poc === 'All' || !f.poc || p === f.poc)) return false;
        const eu = resolveEndUser(p);
        if (!(f.endUser === 'All' || !f.endUser || eu === f.endUser)) return false;
        return true;
    });

    const s = {
        totalLogs: 0,
        inProgressCount: 0,
        resolvedCount: 0,
        inProgressList: [],
        resolutionDaysSum: 0,
        resolutionDaysCount: 0,
        newPerMonth: Array(12).fill(0),
        resolvedPerMonth: Array(12).fill(0),
        byCategory: {},
        byStatus: {},
        entries: [],
        pocTimelines: []
    };

    // Per-POC timeline aggregation while we iterate.
    const timelineByPoc = new Map();

    filtered.forEach(r => {
        s.totalLogs++;
        const status = String(r[statusKey] || '').trim();
        const statusLower = status.toLowerCase();
        const category = String(r[categoryKey] || 'Uncategorized').trim() || 'Uncategorized';
        const country = countryKey ? normalizeCountry(r[countryKey]) : '';
        const poc = String(r[pocKey] || '').trim();
        const log = String(r[logKey] || '').trim();
        const dateObj = dateKey ? parseExcelDateSafe(r[dateKey]) : null;
        const resolvedDateObj = resolvedKey ? parseExcelDateSafe(r[resolvedKey]) : null;

        const isResolved = statusLower.includes('resolved') || statusLower.includes('complete') || statusLower.includes('done');
        if (isResolved) s.resolvedCount++;
        else if (status) {
            s.inProgressCount++;
            s.inProgressList.push({ country, poc, category, status, log, date: dateObj });
        }

        s.byCategory[category] = (s.byCategory[category] || 0) + 1;
        const statusBucket = status || 'Unknown';
        s.byStatus[statusBucket] = (s.byStatus[statusBucket] || 0) + 1;

        if (dateObj && dateObj.getFullYear() === currentYear) s.newPerMonth[dateObj.getMonth()]++;
        if (resolvedDateObj && resolvedDateObj.getFullYear() === currentYear) s.resolvedPerMonth[resolvedDateObj.getMonth()]++;

        if (isResolved && dateObj && resolvedDateObj && resolvedDateObj >= dateObj) {
            s.resolutionDaysSum += Math.floor((resolvedDateObj - dateObj) / 86400000);
            s.resolutionDaysCount++;
        }

        s.entries.push({
            country, poc, category, status, log,
            date: dateObj,
            resolvedDate: resolvedDateObj,
            isResolved
        });

        // Per-POC timeline bucket.
        if (poc) {
            if (!timelineByPoc.has(poc)) {
                const meta = pocMeta.get(poc.toLowerCase()) || {};
                timelineByPoc.set(poc, {
                    name: poc,
                    endUser: resolveEndUser(poc),
                    country: country || meta.country || '',
                    partner: meta.partner || '',
                    industry: meta.industry || '',
                    pocStatus: meta.status || '',
                    startMs: meta.startMs || null,
                    endMs: meta.endMs || null,
                    activities: [],
                    openCount: 0,
                    resolvedCount: 0,
                    latestActivityMs: 0
                });
            }
            const t = timelineByPoc.get(poc);
            const aMs = dateObj ? dateObj.getTime() : 0;
            t.activities.push({
                date: dateObj,
                dateMs: aMs,
                category,
                status,
                log,
                isResolved,
                resolvedDate: resolvedDateObj
            });
            if (isResolved) t.resolvedCount++; else if (status) t.openCount++;
            if (aMs > t.latestActivityMs) t.latestActivityMs = aMs;
        }
    });

    // Finalize timelines: sort activities, sort by most-recent activity.
    s.pocTimelines = Array.from(timelineByPoc.values()).map(t => {
        t.activities.sort((a, b) => (a.dateMs || 0) - (b.dateMs || 0));
        t.activityCount = t.activities.length;
        return t;
    }).sort((a, b) => b.latestActivityMs - a.latestActivityMs);

    s.avgResolutionDays = s.resolutionDaysCount > 0 ? Math.round(s.resolutionDaysSum / s.resolutionDaysCount) : null;
    s.entries.sort((a, b) => (b.date?.getTime() || 0) - (a.date?.getTime() || 0));
    s.sortedCategories = Object.entries(s.byCategory).map(([name, val]) => ({ name, val })).sort((a, b) => b.val - a.val);

    return { stats: s, uniqueValues };
}

/* ═══════════════════════════════════════════════════════════════
   EVENT
   ═══════════════════════════════════════════════════════════════ */

/**
 * Customer-journey funnel stages, mapped to CONVERSION LOG "Conversion Type".
 * Order matters: rendered sequentially (MQL → SQL → Opportunity → Customer).
 */
export const EVENT_FUNNEL_STAGES = [
    { stage: 'MQL',         type: 'Interest Expressed', match: s => s.includes('interest') },
    { stage: 'SQL',         type: 'Meeting/Demo',       match: s => s.includes('meeting') || s.includes('demo') },
    { stage: 'Opportunity', type: 'POC Started',        match: s => s.includes('poc') },
    { stage: 'Customer',    type: 'Deal Won',           match: s => s.includes('won') }
];

/** Normalize a raw Conversion Type cell into one of the canonical funnel types (or null). */
function _normalizeConversionType(raw) {
    const s = String(raw || '').trim().toLowerCase();
    if (!s) return null;
    const hit = EVENT_FUNNEL_STAGES.find(f => f.match(s));
    return hit ? hit.type : null;
}

/**
 * EVENT + CONVERSION LOG combined stats.
 *
 * CONVERSION LOG holds one row per lead touch, tagged with a Conversion Type
 * funnel stage. Revenue from closed deals is pre-split in the sheet across
 * every touch that helped close it (Credit Weight → Weighted Generated
 * Amount), so revenue attribution here is a straight SUM of that column.
 *
 * The country filter applies to EVENT rows directly; conversion rows are
 * filtered through their Campaign/Source → EVENT country lookup (rows whose
 * source is not an EVENT row only appear under "All").
 *
 * @param {Object[]} eventData - EVENT sheet rows
 * @param {Object[]} conversionData - CONVERSION LOG sheet rows
 * @param {string|null} filterCountry
 * @returns {Object|null}
 */
export function getEventStats(eventData, conversionData, filterCountry) {
    conversionData = conversionData || [];
    const nonEmpty = (eventData || []).filter(row => !Object.values(row).every(v => v === null || v === ""));
    if (nonEmpty.length === 0 && conversionData.length === 0) return null;

    /* ── EVENT sheet parsing ── */
    const evKeys = nonEmpty.length ? Object.keys(nonEmpty[0]) : [];
    const lk = k => k.trim().toLowerCase();
    const evSpendKey = findKey(evKeys, k => lk(k).includes('spending') && lk(k).includes('usd'), k => lk(k).includes('spending'), k => lk(k).includes('usd'));
    const evCatKey   = findKey(evKeys, k => lk(k).includes('categor'));
    const evDateKey  = findKey(evKeys, k => lk(k).includes('event date'), k => lk(k).includes('date'));
    const evNameKey  = findKey(evKeys, k => lk(k) === 'event name', k => lk(k).includes('event name'), k => lk(k).includes('name'));

    const allEvents = nonEmpty.map(row => {
        const dateObj = evDateKey ? parseExcelDateSafe(row[evDateKey]) : null;
        return {
            name: evNameKey ? String(row[evNameKey] || 'Unnamed').trim() : 'Unnamed',
            category: evCatKey ? (String(row[evCatKey] || '').trim() || 'Uncategorized') : 'Uncategorized',
            date: dateObj,
            dateStr: dateObj ? dateObj.toISOString().split('T')[0] : String(row[evDateKey] || ''),
            monthKey: dateObj ? dateObj.toISOString().substring(0, 7) : 'Unknown',
            spend: evSpendKey ? parseCurrency(row[evSpendKey]) : 0,
            country: normalizeCountry(row['Country'] || row['country']),
            inFilter: isCountryMatch(row, filterCountry)
        };
    });
    const events = allEvents.filter(e => e.inFilter);

    // Source lookup for conversion rows (built from ALL events so country
    // filtering of conversions goes through the event's own country).
    const eventByName = {};
    allEvents.forEach(e => { if (e.name) eventByName[e.name.toLowerCase()] = e; });

    /* ── CONVERSION LOG parsing (headers may carry stray padding) ── */
    const clKeys = conversionData.length ? Object.keys(conversionData[0]) : [];
    const ck = pred => findKey(clKeys, k => pred(lk(k)));
    const cSourceKey  = ck(s => s.includes('campaign') || s.includes('source'));
    const cLeadKey    = ck(s => s.includes('lead person')) || ck(s => s.includes('lead'));
    const cTypeKey    = ck(s => s.includes('conversion type'));
    const cCrmKey     = ck(s => s.includes('crm deal')) || ck(s => s.includes('deal name'));
    const cEndUserKey = ck(s => s.includes('end user'));
    const cDealAmtKey = ck(s => s.includes('deal amount'));
    const cStageKey   = ck(s => s.includes('stage date')) || ck(s => s.includes('date'));
    const cWeightKey  = ck(s => s.includes('weighted'));
    const cEvSpendKey = ck(s => s.includes('event spending'));

    const touches = conversionData.map(row => {
        const source = cSourceKey ? String(row[cSourceKey] || '').trim() : '';
        const type = _normalizeConversionType(cTypeKey ? row[cTypeKey] : '');
        if (!source && !type) return null;
        const dateObj = cStageKey ? parseExcelDateSafe(row[cStageKey]) : null;
        return {
            source,
            leadPerson: cLeadKey ? String(row[cLeadKey] || '').trim() : '',
            type,
            crmDeal: cCrmKey ? String(row[cCrmKey] || '').trim() : '',
            endUser: cEndUserKey ? String(row[cEndUserKey] || '').trim() : '',
            dealAmount: cDealAmtKey ? parseCurrency(row[cDealAmtKey]) : 0,
            weighted: cWeightKey ? parseCurrency(row[cWeightKey]) : 0,
            eventSpending: cEvSpendKey ? parseCurrency(row[cEvSpendKey]) : 0,
            date: dateObj,
            dateStr: dateObj ? dateObj.toISOString().split('T')[0] : String((cStageKey && row[cStageKey]) || ''),
            event: eventByName[source.toLowerCase()] || null
        };
    }).filter(t => t && (!filterCountry || filterCountry === 'All' || (t.event && t.event.inFilter)));

    if (events.length === 0 && touches.length === 0) return null;

    /* ── VIEW 1: headline tiles ── */
    const totalSpend = events.reduce((s, e) => s + e.spend, 0);
    const wonTouches = touches.filter(t => t.type === 'Deal Won');
    const revenueGenerated = wonTouches.reduce((s, t) => s + t.weighted, 0);
    const totalWeighted = touches.reduce((s, t) => s + t.weighted, 0);
    const pocTouches = touches.filter(t => t.type === 'POC Started');

    /* ── VIEW 2: customer journey funnel ── */
    const funnel = EVENT_FUNNEL_STAGES.map(f => {
        const rows = touches.filter(t => t.type === f.type)
            .sort((a, b) => (b.date?.getTime() || 0) - (a.date?.getTime() || 0));
        return { stage: f.stage, type: f.type, count: rows.length, rows };
    });

    /* ── VIEW 3: source leaderboard ── */
    const bySource = {};
    touches.forEach(t => {
        if (!t.source) return;
        if (!bySource[t.source]) bySource[t.source] = { source: t.source, revenue: 0, clSpend: 0, touches: [] };
        bySource[t.source].revenue += t.weighted;
        bySource[t.source].clSpend = Math.max(bySource[t.source].clSpend, t.eventSpending);
        bySource[t.source].touches.push(t);
    });
    const leaderboard = Object.values(bySource).map(g => {
        const ev = eventByName[g.source.toLowerCase()];
        const spend = ev && ev.spend > 0 ? ev.spend : g.clSpend;
        g.touches.sort((a, b) => (b.date?.getTime() || 0) - (a.date?.getTime() || 0));
        return { source: g.source, spend, revenue: g.revenue, ret: spend > 0 ? g.revenue / spend : null, touches: g.touches };
    }).sort((a, b) => b.revenue - a.revenue || b.spend - a.spend);

    /* ── VIEW 4: spend by category ── */
    const byCategory = {};
    events.forEach(e => {
        if (!byCategory[e.category]) byCategory[e.category] = { category: e.category, spend: 0, events: [] };
        byCategory[e.category].spend += e.spend;
        byCategory[e.category].events.push(e);
    });
    const categories = Object.values(byCategory).sort((a, b) => b.spend - a.spend);
    categories.forEach(c => c.events.sort((a, b) => (b.date?.getTime() || 0) - (a.date?.getTime() || 0)));

    /* ── VIEW 5: monthly spend trend ── */
    const byMonth = {};
    events.forEach(e => {
        if (!byMonth[e.monthKey]) byMonth[e.monthKey] = { monthKey: e.monthKey, spend: 0, events: [] };
        byMonth[e.monthKey].spend += e.spend;
        byMonth[e.monthKey].events.push(e);
    });
    const months = Object.values(byMonth).sort((a, b) => a.monthKey.localeCompare(b.monthKey));
    months.forEach(m => {
        m.label = m.monthKey === 'Unknown' ? 'Unknown'
            : new Date(m.monthKey + '-15T00:00:00Z').toLocaleDateString('en-US', { month: 'short', year: 'numeric', timeZone: 'UTC' });
        m.events.sort((a, b) => (b.date?.getTime() || 0) - (a.date?.getTime() || 0));
    });

    return {
        // headline tiles
        totalSpend,
        revenueGenerated,
        returnPerDollar: totalSpend > 0 ? totalWeighted / totalSpend : null,
        totalWeighted,
        costPerPOC: pocTouches.length > 0 ? totalSpend / pocTouches.length : null,
        pocCount: pocTouches.length,
        eventCount: events.length,
        touchCount: touches.length,
        // funnel / leaderboard / charts
        funnel,
        leaderboard,
        categories,
        months,
        // drill-down datasets
        allEvents: [...events].sort((a, b) => (b.date?.getTime() || 0) - (a.date?.getTime() || 0)),
        closedDeals: wonTouches.slice().sort((a, b) => (b.date?.getTime() || 0) - (a.date?.getTime() || 0)),
        pocRows: pocTouches.slice().sort((a, b) => (b.date?.getTime() || 0) - (a.date?.getTime() || 0)),
        hasConversions: touches.length > 0
    };
}

/* ═══════════════════════════════════════════════════════════════
   COUNTRY SPECIFIC
   ═══════════════════════════════════════════════════════════════ */

/**
 * @param {Object[]} data
 * @returns {Object}
 */
export function getCountrySpecificStats(data) {
    const sortedYears = ['2026', '2025', '2024', '2023'];
    const summary = {};
    sortedYears.forEach(y => summary[y] = { kTcv: 0, lArr: 0 });

    data.forEach(row => {
        const dKey = findContractStartKey(Object.keys(row)) || findKey(Object.keys(row), k => k.toLowerCase().includes('date'));
        const d = dKey ? parseExcelDateSafe(row[dKey]) : null;
        if (d) {
            const y = d.getFullYear().toString();
            if (summary[y]) {
                summary[y].kTcv += parseCurrency(row['KOR TCV(USD)'] || row['KOR TCV']);
                summary[y].lArr += parseCurrency(row['Local ARR'] || row['ARR']);
            }
        }
    });
    return { summary, sortedYears };
}

/* ═══════════════════════════════════════════════════════════════
   SERVICE ANALYSIS
   ═══════════════════════════════════════════════════════════════ */

/**
 * Parse End License Date from CSM row.
 * @param {Object} row
 * @returns {Date|null}
 */
function _parseLicenseDate(row, key) {
    const val = row[key];
    if (!val) return null;
    if (val instanceof Date) return val;
    if (typeof val === 'number') return new Date(Math.round((val - 25569) * 86400 * 1000));
    return parseExcelDateSafe(val);
}

/**
 * Compute stats for END USER (CSM) dashboard.
 * Includes total customer count, expiring licenses, and service analysis.
 * @param {Object[]} data - All CSM rows
 * @param {string|null} filterCountry
 * @returns {Object|null}
 */
export function getServiceAnalysisStats(data, filterCountry = null) {
    const countryFiltered = data.filter(r => isCountryMatch(r, filterCountry));

    /* ── Total end user count (rows with End User name) ── */
    const _hasEndUser = r => {
        const name = r['End User'] ?? r['end user'] ?? r['END USER'];
        return name && String(name).trim() !== '';
    };
    const totalEndUsers = countryFiltered.filter(_hasEndUser).length;

    /* ── License expiration analysis (6 months) ── */
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const sixMonthsLater = new Date(today);
    sixMonthsLater.setMonth(today.getMonth() + 6);

    const expiringCustomers = [];
    countryFiltered.forEach(row => {
        const endDate = _parseLicenseDate(row, 'End License Date');
        if (!endDate) return;
        if (endDate >= today && endDate <= sixMonthsLater) {
            const diffDays = Math.ceil((endDate - today) / (1000 * 60 * 60 * 24));
            let urgency = 'normal';
            if (diffDays <= 30) urgency = 'critical';
            else if (diffDays <= 90) urgency = 'warning';

            expiringCustomers.push({
                name: row['End User'] || 'Unknown',
                country: row['Country'] || 'N/A',
                status: row['Status'] || 'N/A',
                endDate,
                endDateStr: endDate.toISOString().split('T')[0],
                startDateStr: (() => {
                    const sd = _parseLicenseDate(row, 'Active License Date');
                    return sd ? sd.toISOString().split('T')[0] : 'N/A';
                })(),
                dDay: diffDays === 0 ? 'D-Day' : `D-${diffDays}`,
                diffDays,
                urgency,
                tcv: parseCurrency(row['TCV Amount']),
                arr: parseCurrency(row['ARR Amount']),
                services: row['Services'] || 'N/A'
            });
        }
    });
    expiringCustomers.sort((a, b) => a.diffDays - b.diffDays);

    /* ── Service analysis (Active only) ── */
    const activeData = countryFiltered.filter(r => r['Status'] === 'Active' && r['Services']);
    if (activeData.length === 0 && totalEndUsers === 0) return null;

    const comboCounts = {};
    const upscaleTargetsArr = [];
    activeData.forEach(row => {
        const raw = String(row['Services'] || '').trim();
        if (!raw) return;
        const services = raw.split(',').map(s => s.trim()).filter(Boolean);
        const combo = [...services].sort().join(' + ');
        comboCounts[combo] = (comboCounts[combo] || 0) + 1;
        if (services.length === 1) {
            upscaleTargetsArr.push({ name: row['End User'], country: row['Country'], service: raw, tcv: parseCurrency(row['TCV Amount']) });
        }
    });

    /* ── Count by urgency ── */
    const criticalCount = expiringCustomers.filter(c => c.urgency === 'critical').length;
    const warningCount = expiringCustomers.filter(c => c.urgency === 'warning').length;
    const normalCount = expiringCustomers.filter(c => c.urgency === 'normal').length;
    const activeCount = countryFiltered.filter(r => r['Status'] === 'Active').length;
    const inactiveCount = countryFiltered.filter(r => r['Status'] === 'Inactive').length;

    /* ── Health Score per customer ── */
    const validRows = countryFiltered.filter(_hasEndUser);

    const healthCustomers = validRows.map(row => {
        const endDate = _parseLicenseDate(row, 'End License Date');
        const services = (row['Services'] || '').split(',').map(s => s.trim()).filter(Boolean);
        const status = row['Status'];
        const arr = parseCurrency(row['ARR Amount']);
        const tcv = parseCurrency(row['TCV Amount']);

        let score = 0;
        const reasons = [];

        if (status === 'Active') {
            score += 40;
        } else {
            reasons.push('Inactive');
        }

        let daysToExpiry = null;
        if (endDate) {
            daysToExpiry = Math.ceil((endDate - today) / (1000 * 60 * 60 * 24));
            if (daysToExpiry > 180) score += 30;
            else if (daysToExpiry > 90) { score += 20; reasons.push(`Expiring in ${daysToExpiry}d`); }
            else if (daysToExpiry > 30) { score += 10; reasons.push(`Expiring in ${daysToExpiry}d`); }
            else { reasons.push(daysToExpiry <= 0 ? 'Expired' : `Expiring in ${daysToExpiry}d`); }
        } else {
            score += 15;
        }

        if (services.length >= 3) score += 30;
        else if (services.length === 2) score += 20;
        else if (services.length === 1) { score += 10; reasons.push('Single service'); }

        let healthColor = 'green';
        if (score < 40) healthColor = 'red';
        else if (score < 70) healthColor = 'yellow';

        return {
            name: row['End User'] || 'Unknown',
            country: row['Country'] || 'N/A',
            status,
            score,
            healthColor,
            reasons,
            arr,
            tcv,
            services: row['Services'] || 'N/A',
            daysToExpiry
        };
    });

    const healthGreen = healthCustomers.filter(c => c.healthColor === 'green').length;
    const healthYellow = healthCustomers.filter(c => c.healthColor === 'yellow').length;
    const healthRed = healthCustomers.filter(c => c.healthColor === 'red').length;
    const atRiskCustomers = healthCustomers
        .filter(c => c.healthColor !== 'green')
        .sort((a, b) => a.score - b.score);

    /* ── ARR / Revenue metrics ── */
    const totalArr = validRows.reduce((s, r) => s + parseCurrency(r['ARR Amount']), 0);
    const activeArr = validRows.filter(r => r['Status'] === 'Active').reduce((s, r) => s + parseCurrency(r['ARR Amount']), 0);
    const atRiskArr = healthCustomers
        .filter(c => c.daysToExpiry !== null && c.daysToExpiry <= 90 && c.daysToExpiry > 0)
        .reduce((s, c) => s + c.arr, 0);
    const churnRate = totalEndUsers > 0 ? Math.round((inactiveCount / totalEndUsers) * 100) : 0;
    const arrRetentionRate = totalArr > 0 ? Math.round((activeArr / totalArr) * 100) : 0;

    /* ── Expansion opportunity ── */
    const expansionOpportunity = upscaleTargetsArr.reduce((s, t) => s + t.tcv, 0);

    return {
        totalEndUsers,
        activeCount,
        inactiveCount,
        totalCustomers: activeData.length,
        singleServiceCustomers: upscaleTargetsArr.length,
        multiServiceCustomers: activeData.length - upscaleTargetsArr.length,
        sortedCombos: Object.entries(comboCounts).sort((a, b) => b[1] - a[1]),
        upsellTargets: upscaleTargetsArr.sort((a, b) => b.tcv - a.tcv),
        palette: CONFIG.COLORS,
        expiringCustomers,
        expiringCount: expiringCustomers.length,
        criticalCount,
        warningCount,
        normalExpCount: normalCount,
        healthGreen,
        healthYellow,
        healthRed,
        atRiskCustomers,
        totalArr,
        activeArr,
        atRiskArr,
        churnRate,
        arrRetentionRate,
        expansionOpportunity
    };
}

/* ═══════════════════════════════════════════════════════════════
   CSM TASKS (from TASK sheet)
   ═══════════════════════════════════════════════════════════════ */

/**
 * Group CSM-category tasks from the TASK sheet by client (End User).
 * Hady and Yoga log Technical/CSM activities here; this surfaces the
 * CSM-tagged ones on the END USER (CSM) dashboard so renewal owners can
 * see what touchpoints have happened per account.
 *
 * @param {Object[]} taskData - rows from the TASK sheet
 * @param {string|null} filterCountry
 * @returns {Object|null} { totalTasks, totalClients, clients: [{...}] } or null when empty
 */
export function getCsmTaskStats(taskData, filterCountry = null) {
    if (!Array.isArray(taskData) || taskData.length === 0) return null;

    const csmRows = taskData.filter(r => {
        const cat = String(r['Category'] ?? '').trim().toUpperCase();
        if (cat !== 'CSM') return false;
        return isCountryMatch(r, filterCountry);
    });
    if (csmRows.length === 0) return null;

    const fmtDate = (d) => {
        if (!d) return '';
        const y = d.getFullYear();
        const m = String(d.getMonth() + 1).padStart(2, '0');
        const day = String(d.getDate()).padStart(2, '0');
        return `${y}-${m}-${day}`;
    };

    const byClient = new Map();
    csmRows.forEach(r => {
        const client = String(r['End User'] ?? '').trim() || '(Unspecified client)';
        const date = parseExcelDateSafe(r['Date']);
        const resolved = parseExcelDateSafe(r['Resolved Date']);
        const status = String(r['Status'] ?? '').trim();
        const log = String(r['Log Details'] ?? '').trim();
        const country = normalizeCountry(r['Country']) || String(r['Country'] ?? '').trim();

        const entry = byClient.get(client) || {
            name: client,
            country,
            tasks: [],
            latestTs: 0,
            openCount: 0,
            resolvedCount: 0
        };
        if (country && !entry.country) entry.country = country;
        const ts = date ? date.getTime() : 0;
        if (ts > entry.latestTs) entry.latestTs = ts;
        if (status && /resolv|done|closed/i.test(status)) entry.resolvedCount += 1;
        else entry.openCount += 1;
        entry.tasks.push({
            no: r['No.'] ?? '',
            date,
            dateStr: fmtDate(date),
            resolvedDate: resolved,
            resolvedDateStr: fmtDate(resolved),
            status,
            log
        });
        byClient.set(client, entry);
    });

    const clients = Array.from(byClient.values()).map(c => {
        c.tasks.sort((a, b) => (b.date?.getTime() || 0) - (a.date?.getTime() || 0));
        return c;
    });
    clients.sort((a, b) => b.latestTs - a.latestTs);

    return {
        totalTasks: csmRows.length,
        totalClients: clients.length,
        clients
    };
}

/* ═══════════════════════════════════════════════════════════════
   CSM View — full TASK-sheet log filtered by Category / End User /
   Status. Powers the dedicated CSM sidebar tab.
   ═══════════════════════════════════════════════════════════════ */

/**
 * Compute filterable + groupable view of the TASK sheet for the
 * CSM dashboard tab.
 * @param {Object[]} taskData
 * @param {Object} filters { category, endUser, status }
 * @returns {{ stats: Object, uniqueValues: Object }}
 */
export function getCsmViewStats(taskData, filters = {}) {
    const f = {
        category: filters.category || 'All',
        endUser: filters.endUser || 'All',
        status: filters.status || 'All'
    };

    const uniqueValues = {
        categories: new Set(['All']),
        endUsers: new Set(['All']),
        statuses: new Set(['All'])
    };

    if (!Array.isArray(taskData) || taskData.length === 0) {
        return {
            stats: { rows: [], grouped: [], totalRows: 0, totalClients: 0, filters: f },
            uniqueValues
        };
    }

    const sample = taskData.find(r => Object.values(r).some(v => v !== null && v !== '')) || {};
    const keys = Object.keys(sample);
    const categoryKey = findKey(keys, k => k.toLowerCase().includes('category')) || 'Category';
    const endUserKey = findKey(keys, k => k.toLowerCase().replace(/\s/g, '') === 'enduser',
                                          k => k.toLowerCase().includes('end user'),
                                          k => k.toLowerCase().includes('client')) || 'End User';
    const statusKey = findStatusKey(keys) || 'Status';
    const dateKey = findKey(keys, k => k.toLowerCase() === 'date',
                                       k => k.toLowerCase().includes('date') && !k.toLowerCase().includes('resolved')) || 'Date';
    const logKey = findKey(keys, k => k.toLowerCase().includes('log') || k.toLowerCase().includes('detail')) || 'Log Details';
    const pocServiceKey = findKey(keys,
        k => k.toLowerCase().replace(/[^a-z]/g, '') === 'pocservice',
        k => k.toLowerCase() === 'poc',
        k => k.toLowerCase() === 'service',
        k => k.toLowerCase().includes('poc') && k.toLowerCase().includes('service'),
        k => k.toLowerCase().includes('poc'));

    const fmtDate = (d) => {
        if (!d) return '';
        const day = String(d.getDate()).padStart(2, '0');
        const m = String(d.getMonth() + 1).padStart(2, '0');
        const y = String(d.getFullYear()).slice(-2);
        return `${day}-${m}-${y}`;
    };

    // Seed dropdowns from the full dataset so they don't shrink when filters apply.
    taskData.forEach(r => {
        if (!Object.values(r).some(v => v !== null && v !== '')) return;
        const cat = String(r[categoryKey] ?? '').trim();
        const eu = String(r[endUserKey] ?? '').trim();
        const st = String(r[statusKey] ?? '').trim();
        if (cat) uniqueValues.categories.add(cat);
        if (eu) uniqueValues.endUsers.add(eu);
        if (st) uniqueValues.statuses.add(st);
    });

    const rows = taskData
        .filter(r => Object.values(r).some(v => v !== null && v !== ''))
        .map(r => {
            const dateObj = parseExcelDateSafe(r[dateKey]);
            return {
                client: String(r[endUserKey] ?? '').trim() || '(Unspecified client)',
                category: String(r[categoryKey] ?? '').trim(),
                pocService: pocServiceKey ? String(r[pocServiceKey] ?? '').trim() : '',
                date: dateObj,
                dateStr: fmtDate(dateObj),
                status: String(r[statusKey] ?? '').trim(),
                log: String(r[logKey] ?? '').trim()
            };
        })
        .filter(r => {
            if (f.category !== 'All' && r.category !== f.category) return false;
            if (f.endUser !== 'All' && r.client !== f.endUser) return false;
            if (f.status !== 'All' && r.status !== f.status) return false;
            return true;
        })
        .sort((a, b) => (b.date?.getTime() || 0) - (a.date?.getTime() || 0));

    // Group rows by client (used when category is specific but no End User filter).
    const groupMap = new Map();
    rows.forEach(r => {
        const list = groupMap.get(r.client) || [];
        list.push(r);
        groupMap.set(r.client, list);
    });
    const grouped = Array.from(groupMap.entries())
        .map(([client, items]) => ({
            client,
            items,
            latestTs: items[0]?.date?.getTime() || 0
        }))
        .sort((a, b) => b.latestTs - a.latestTs);

    // Group rows by End User alphabetically (used when a specific Category is selected).
    const groupedByEndUser = Array.from(groupMap.entries())
        .map(([client, items]) => ({
            client,
            items,
            latestTs: items[0]?.date?.getTime() || 0
        }))
        .sort((a, b) => String(a.client).localeCompare(String(b.client)));

    // Group rows by Category (used when no Category filter is active).
    const categoryMap = new Map();
    rows.forEach(r => {
        const key = r.category || '(Uncategorized)';
        const list = categoryMap.get(key) || [];
        list.push(r);
        categoryMap.set(key, list);
    });
    const groupedByCategory = Array.from(categoryMap.entries())
        .map(([category, items]) => ({
            category,
            items,
            latestTs: items[0]?.date?.getTime() || 0
        }))
        .sort((a, b) => b.latestTs - a.latestTs);

    return {
        stats: {
            rows,
            grouped,
            groupedByEndUser,
            groupedByCategory,
            totalRows: rows.length,
            totalClients: grouped.length,
            totalCategories: groupedByCategory.length,
            filters: f
        },
        uniqueValues
    };
}

/* ═══════════════════════════════════════════════════════════════
   COLLECTION
   ═══════════════════════════════════════════════════════════════ */

const _COLL_MS_DAY = 86400000;

/** Midnight-local copy of a date, for whole-day arithmetic. */
function _collDayStart(d) {
    return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

/** Format a Date as YYYY-MM-DD (local); '' when null. */
function _collFmtDay(d) {
    if (!d) return '';
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

export const COLLECTION_AGING_BUCKETS = [
    { key: 'notdue', label: 'Not yet due' },
    { key: 'd1_30',  label: '1–30 days overdue' },
    { key: 'd31_60', label: '31–60 days overdue' },
    { key: 'd61_90', label: '61–90 days overdue' },
    { key: 'd90p',   label: '90+ days overdue' }
];

/** Bucket key for a days-overdue count (null = no due date set). */
function _collAgingBucketKey(daysOverdue) {
    if (daysOverdue === null || daysOverdue <= 0) return 'notdue';
    if (daysOverdue <= 30) return 'd1_30';
    if (daysOverdue <= 60) return 'd31_60';
    if (daysOverdue <= 90) return 'd61_90';
    return 'd90p';
}

function _normalizeCollectionStatus(raw) {
    const s = String(raw || '').trim().toLowerCase();
    if (s === 'paid') return 'Paid';
    if (s === 'partial') return 'Partial';
    if (s === 'unpaid') return 'Unpaid';
    if (s === 'pending') return 'Pending';
    return String(raw || '').trim();
}

/**
 * Extract the Files-column hyperlinks from the raw COLLECTION worksheet.
 * XLSX cell objects carry links in cell.l.Target; sheet_to_json drops them,
 * so this walks the raw sheet (window.__rawSheets['COLLECTION']) instead.
 * When one contract has several installment rows, the first link wins.
 *
 * @param {Object|null|undefined} rawSheet
 * @returns {Object<string,string>} CRM Deal Name → URL
 */
export function getCollectionFileLinks(rawSheet) {
    const links = {};
    if (!rawSheet) return links;
    const cellRe = /^([A-Z]+)(\d+)$/;
    let dealCol = null, filesCol = null, headerRow = null;
    Object.keys(rawSheet).forEach(addr => {
        const m = cellRe.exec(addr);
        if (!m) return;
        const v = String(rawSheet[addr] && rawSheet[addr].v != null ? rawSheet[addr].v : '').trim().toLowerCase();
        if (v === 'crm deal name') { dealCol = m[1]; headerRow = parseInt(m[2], 10); }
        if (v === 'files' && filesCol === null) filesCol = m[1];
    });
    if (!dealCol || !filesCol || headerRow === null) return links;
    Object.keys(rawSheet).forEach(addr => {
        const m = cellRe.exec(addr);
        if (!m || m[1] !== filesCol) return;
        const rowNum = parseInt(m[2], 10);
        if (rowNum <= headerRow) return;
        const cell = rawSheet[addr];
        const target = cell && cell.l && cell.l.Target;
        if (!target) return;
        const dealCell = rawSheet[`${dealCol}${rowNum}`];
        const deal = String(dealCell && dealCell.v != null ? dealCell.v : '').trim();
        if (deal && !links[deal]) links[deal] = target;
    });
    return links;
}

/**
 * Compute stats for the COLLECTION dashboard (installment-level layout).
 *
 * Each sheet row is one scheduled payment; CRM Deal Name (col B) groups the
 * rows of one contract. Amount Due (P), Balance (S), and Status (V) are
 * formula results in the sheet and are read as-is — only day-based aging and
 * the drill-down groupings are computed here, against today's date.
 * Status "Pending" rows are split into their own view and never mixed into
 * the Active numbers.
 *
 * @param {Object[]} data - COLLECTION rows (already country/search filtered)
 * @returns {Object}
 */
export function getCollectionStats(data) {
    const today = _collDayStart(new Date());
    const currentYear = today.getFullYear();

    const empty = {
        rows: [],
        deals: {},
        byStatusAmount: { Paid: 0, Partial: 0, Unpaid: 0, Pending: 0 },
        byStatusCount:  { Paid: 0, Partial: 0, Unpaid: 0, Pending: 0 },
        active: {
            rowCount: 0, contractCount: 0,
            totalDue: 0, totalPaid: 0, totalBalance: 0, collectionRate: 0,
            overdueAmount: 0, overdueAccounts: 0,
            agingBuckets: COLLECTION_AGING_BUCKETS.map(b => ({ ...b, amount: 0, dealCount: 0, byYear: [], byDistributor: {} })),
            distributors: [],
            topAccounts: []
        },
        pending: { recordCount: 0, totalValue: 0, table: [] },
        trend: [],
        timeliness: [],
        avgDaysByYear: []
    };
    if (!data || data.length === 0) return empty;

    const keys = Object.keys(data[0]);
    const kDeal     = findKey(keys, k => k.toLowerCase().includes('crm deal'), k => k.toLowerCase().includes('deal name'));
    const kCountry  = findKey(keys, k => k.toLowerCase().trim() === 'country');
    const kDist     = findKey(keys, k => k.toLowerCase().trim() === 'distributor');
    const kPartner  = findKey(keys, k => k.toLowerCase().trim() === 'partner');
    const kEndUser  = findKey(keys, k => k.toLowerCase().includes('end user'));
    const kTerms    = findKey(keys, k => k.toLowerCase().trim() === 'terms');
    const kInstall  = findKey(keys, k => k.toLowerCase().includes('installment'));
    const kTrigger  = findKey(keys, k => k.toLowerCase().includes('trigger'));
    const kStart    = findKey(keys, k => k.toLowerCase().includes('contract start'));
    const kDue      = findKey(keys, k => k.toLowerCase().trim() === 'due date', k => k.toLowerCase().includes('due date'));
    const kAmtDue   = findKey(keys, k => k.toLowerCase().includes('amount due'));
    const kDatePaid = findKey(keys, k => k.toLowerCase().includes('date paid'));
    const kAmtPaid  = findKey(keys, k => k.toLowerCase().includes('amount paid'));
    const kBalance  = findKey(keys, k => k.toLowerCase().trim() === 'balance');
    const kPayDays  = findKey(keys, k => k.toLowerCase().includes('payment days'));
    const kOnTime   = findKey(keys, k => k.toLowerCase().replace(/[^a-z]/g, '') === 'ontime', k => k.toLowerCase().includes('on-time'));
    const kStatus   = findKey(keys, k => k.toLowerCase().trim() === 'status');
    const kInvoice  = findKey(keys, k => k.toLowerCase().includes('invoice'));
    const kNotes    = findKey(keys, k => k.toLowerCase().trim() === 'notes');
    if (!kDeal || !kStatus) return empty;

    /* ── Normalize rows (skip sheet padding: rows with no deal name) ── */
    const rows = [];
    data.forEach(raw => {
        const deal = String(raw[kDeal] || '').trim();
        if (!deal) return;
        const dueDate = kDue ? parseExcelDateSafe(raw[kDue]) : null;
        const paidDate = kDatePaid ? parseExcelDateSafe(raw[kDatePaid]) : null;
        const status = _normalizeCollectionStatus(raw[kStatus]);
        const amountDue = kAmtDue ? parseCurrency(raw[kAmtDue]) : 0;
        const amountPaid = kAmtPaid ? parseCurrency(raw[kAmtPaid]) : 0;
        const balance = (kBalance && raw[kBalance] !== '' && raw[kBalance] !== null)
            ? parseCurrency(raw[kBalance])
            : amountDue - amountPaid;
        const due = dueDate ? _collDayStart(dueDate) : null;
        const daysOverdue = due ? Math.round((today - due) / _COLL_MS_DAY) : null;
        rows.push({
            deal,
            country: kCountry ? String(raw[kCountry] || '').trim() : '',
            distributor: (kDist ? String(raw[kDist] || '').trim() : '') || 'Unknown',
            partner: kPartner ? String(raw[kPartner] || '').trim() : '',
            endUser: (kEndUser ? String(raw[kEndUser] || '').trim() : '') || 'N/A',
            terms: kTerms ? String(raw[kTerms] || '').trim() : '',
            installmentNo: kInstall ? String(raw[kInstall] ?? '').trim() : '',
            triggerEvent: kTrigger ? String(raw[kTrigger] || '').trim() : '',
            invoiceNo: kInvoice ? String(raw[kInvoice] || '').trim() : '',
            contractStart: kStart ? parseExcelDateSafe(raw[kStart]) : null,
            due,
            dueStr: _collFmtDay(due),
            daysOverdue,
            paidDate: paidDate ? _collDayStart(paidDate) : null,
            paidDateStr: _collFmtDay(paidDate ? _collDayStart(paidDate) : null),
            amountDue,
            amountPaid,
            balance,
            paymentDays: (kPayDays && raw[kPayDays] !== '' && raw[kPayDays] !== null) ? parseCurrency(raw[kPayDays]) : null,
            onTime: kOnTime ? String(raw[kOnTime] || '').trim().toLowerCase() === 'yes' : false,
            status,
            notes: kNotes ? String(raw[kNotes] || '').trim() : '',
            // "Still expects money": positive balance on a not-fully-paid row.
            // Status "Paid" tolerates a sub-$1 residual, so it never counts.
            isOutstanding: balance > 0 && status !== 'Paid' && status !== 'Pending'
        });
    });

    const stats = {
        ...empty,
        rows,
        deals: {},
        byStatusAmount: { Paid: 0, Partial: 0, Unpaid: 0, Pending: 0 },
        byStatusCount:  { Paid: 0, Partial: 0, Unpaid: 0, Pending: 0 }
    };

    /* ── Per-status row aggregation (feeds the change log) ── */
    rows.forEach(r => {
        if (stats.byStatusCount[r.status] === undefined) return;
        stats.byStatusCount[r.status] += 1;
        stats.byStatusAmount[r.status] += (r.status === 'Paid' || r.status === 'Partial') ? r.amountPaid
            : (r.status === 'Unpaid') ? r.balance
            : r.amountDue;
    });

    /* ── Per-contract map (detail views, change log) ── */
    rows.forEach(r => {
        if (!stats.deals[r.deal]) {
            stats.deals[r.deal] = {
                deal: r.deal, country: r.country, distributor: r.distributor,
                partner: r.partner, endUser: r.endUser, terms: r.terms,
                contractStartStr: _collFmtDay(r.contractStart ? _collDayStart(r.contractStart) : null),
                notes: '', installments: [],
                totalDue: 0, totalPaid: 0, totalBalance: 0
            };
        }
        const d = stats.deals[r.deal];
        if (!d.notes && r.notes) d.notes = r.notes;
        if (!d.terms && r.terms) d.terms = r.terms;
        if (!d.contractStartStr && r.contractStart) d.contractStartStr = _collFmtDay(_collDayStart(r.contractStart));
        d.installments.push(r);
        d.totalDue += r.amountDue;
        d.totalPaid += r.amountPaid;
        d.totalBalance += r.balance;
    });

    Object.values(stats.deals).forEach(d => {
        const st = d.installments.map(i => i.status);
        d.aggStatus = st.every(s => s === 'Pending') ? 'Pending'
            : st.some(s => s === 'Partial') ? 'Partial'
            : st.some(s => s === 'Unpaid') ? 'Unpaid'
            : 'Paid';
        // Earliest Due Date among this contract's rows that still carry a balance.
        const unpaidDues = d.installments.filter(i => i.isOutstanding && i.due).map(i => i.due.getTime());
        d.nextDue = unpaidDues.length ? new Date(Math.min(...unpaidDues)) : null;
        d.nextDueStr = _collFmtDay(d.nextDue);
    });

    /* ── VIEW 1: Active Collections (Status ≠ Pending) ── */
    const activeRows = rows.filter(r => r.status !== 'Pending');
    const act = stats.active;
    act.rowCount = activeRows.length;
    act.contractCount = new Set(activeRows.map(r => r.deal)).size;
    activeRows.forEach(r => {
        act.totalDue += r.amountDue;
        act.totalPaid += r.amountPaid;
        act.totalBalance += r.balance;
    });
    act.collectionRate = act.totalDue > 0 ? Math.round((act.totalPaid / act.totalDue) * 100) : 0;

    const outRows = activeRows.filter(r => r.isOutstanding);

    const overdueRows = outRows.filter(r => r.daysOverdue !== null && r.daysOverdue > 0);
    act.overdueAmount = overdueRows.reduce((s, r) => s + r.balance, 0);
    act.overdueAccounts = new Set(overdueRows.map(r => r.deal)).size;

    // Year-of-Due-Date breakdown used by the click-to-expand drill-downs.
    const yearBreakdown = (rowsIn) => {
        const map = new Map();
        rowsIn.forEach(r => {
            const label = r.due ? String(r.due.getFullYear()) : 'No due date set';
            if (!map.has(label)) map.set(label, { label, amount: 0, deals: new Set() });
            const e = map.get(label);
            e.amount += r.balance;
            e.deals.add(r.deal);
        });
        return [...map.values()]
            .sort((a, b) => {
                const aBlank = a.label === 'No due date set', bBlank = b.label === 'No due date set';
                if (aBlank !== bBlank) return aBlank ? 1 : -1;
                return a.label.localeCompare(b.label);
            })
            .map(e => ({ label: e.label, amount: e.amount, dealCount: e.deals.size }));
    };

    act.agingBuckets = COLLECTION_AGING_BUCKETS.map(b => {
        const bRows = outRows.filter(r => _collAgingBucketKey(r.daysOverdue) === b.key);
        const byDistributor = {};
        bRows.forEach(r => { byDistributor[r.distributor] = (byDistributor[r.distributor] || 0) + r.balance; });
        return {
            ...b,
            amount: bRows.reduce((s, r) => s + r.balance, 0),
            dealCount: new Set(bRows.map(r => r.deal)).size,
            byYear: yearBreakdown(bRows),
            byDistributor
        };
    });

    const distMap = new Map();
    outRows.forEach(r => {
        if (!distMap.has(r.distributor)) distMap.set(r.distributor, []);
        distMap.get(r.distributor).push(r);
    });
    act.distributors = [...distMap.entries()]
        .map(([name, rws]) => ({
            name,
            amount: rws.reduce((s, r) => s + r.balance, 0),
            dealCount: new Set(rws.map(r => r.deal)).size,
            byYear: yearBreakdown(rws)
        }))
        .filter(d => d.amount > 0)
        .sort((a, b) => b.amount - a.amount);

    const dealOutstanding = new Map();
    activeRows.forEach(r => {
        if (!dealOutstanding.has(r.deal)) {
            dealOutstanding.set(r.deal, { deal: r.deal, distributor: r.distributor, endUser: r.endUser, outstanding: 0 });
        }
        dealOutstanding.get(r.deal).outstanding += r.balance;
    });
    act.topAccounts = [...dealOutstanding.values()]
        .filter(a => a.outstanding > 0.5)
        .sort((a, b) => b.outstanding - a.outstanding)
        .slice(0, 10)
        .map(a => {
            const d = stats.deals[a.deal];
            const nextDue = d ? d.nextDue : null;
            let statusLabel = 'No due date', statusKind = 'neutral', agingLabel = '';
            if (nextDue) {
                const days = Math.round((today - nextDue) / _COLL_MS_DAY);
                if (days > 0) {
                    statusLabel = 'Overdue';
                    statusKind = 'overdue';
                    const bucket = COLLECTION_AGING_BUCKETS.find(b => b.key === _collAgingBucketKey(days));
                    agingLabel = bucket ? bucket.label : '';
                } else if (nextDue.getFullYear() > currentYear) {
                    statusLabel = 'On track';
                    statusKind = 'ontrack';
                } else {
                    statusLabel = 'Upcoming';
                    statusKind = 'upcoming';
                }
            }
            return { ...a, nextDue, nextDueStr: d ? d.nextDueStr : '', statusLabel, statusKind, agingLabel };
        })
        // Past-due next-due dates first (oldest at top), then upcoming by earliest due; no due date last.
        .sort((a, b) => {
            if (!a.nextDue && !b.nextDue) return b.outstanding - a.outstanding;
            if (!a.nextDue) return 1;
            if (!b.nextDue) return -1;
            const diff = a.nextDue - b.nextDue;
            return diff !== 0 ? diff : b.outstanding - a.outstanding;
        });

    /* ── VIEW 2: Pending Records (Status = Pending) ── */
    const pendingRows = rows.filter(r => r.status === 'Pending');
    const pendMap = new Map();
    pendingRows.forEach(r => {
        if (!pendMap.has(r.deal)) {
            pendMap.set(r.deal, { deal: r.deal, distributor: r.distributor, endUser: r.endUser, value: 0 });
        }
        pendMap.get(r.deal).value += r.amountDue;
    });
    stats.pending = {
        recordCount: pendMap.size,
        totalValue: pendingRows.reduce((s, r) => s + r.amountDue, 0),
        table: [...pendMap.values()].sort((a, b) => b.value - a.value)
    };

    /* ── Collection trend: expected (Amount Due) vs collected (Amount Paid)
       per calendar month of Due Date, active rows only. The uncollected gap
       is split into already-overdue vs not-yet-due so the chart can color
       "missed" money apart from money that simply isn't due yet. ── */
    const trendMap = new Map();
    activeRows.forEach(r => {
        if (!r.due) return;
        const k = `${r.due.getFullYear()}-${String(r.due.getMonth() + 1).padStart(2, '0')}`;
        if (!trendMap.has(k)) {
            trendMap.set(k, { key: k, expected: 0, collected: 0, overdueGap: 0, upcomingGap: 0, rows: [] });
        }
        const e = trendMap.get(k);
        e.expected += r.amountDue;
        e.collected += r.amountPaid;
        if (r.isOutstanding) {
            if (r.daysOverdue !== null && r.daysOverdue > 0) e.overdueGap += r.balance;
            else e.upcomingGap += r.balance;
        }
        e.rows.push(r);
    });
    stats.trend = [...trendMap.values()]
        .sort((a, b) => a.key.localeCompare(b.key))
        .map(e => {
            const [y, m] = e.key.split('-').map(Number);
            return {
                ...e,
                label: new Date(y, m - 1, 1).toLocaleString('en-US', { month: 'short', year: 'numeric' }),
                gap: e.overdueGap + e.upcomingGap
            };
        });

    /* ── Payment timeliness + avg payment days, by year of Date Paid ── */
    const tlMap = new Map();
    rows.forEach(r => {
        if (!r.paidDate) return;
        const y = r.paidDate.getFullYear();
        if (!tlMap.has(y)) tlMap.set(y, { year: y, paid: 0, onTime: 0, daysSum: 0, daysCount: 0 });
        const e = tlMap.get(y);
        e.paid += 1;
        if (r.onTime) e.onTime += 1;
        if (r.paymentDays !== null) { e.daysSum += r.paymentDays; e.daysCount += 1; }
    });
    const tlYears = [...tlMap.values()].sort((a, b) => a.year - b.year);
    stats.timeliness = tlYears.map(e => ({
        year: e.year,
        label: `FY${e.year}${e.year === currentYear ? ' (YTD)' : ''}`,
        pct: e.paid > 0 ? Math.round((e.onTime / e.paid) * 100) : 0,
        onTime: e.onTime,
        paid: e.paid
    }));
    stats.avgDaysByYear = tlYears.filter(e => e.daysCount > 0).map(e => ({
        year: e.year,
        label: `FY${e.year}${e.year === currentYear ? ' (YTD)' : ''}`,
        avg: Math.round((e.daysSum / e.daysCount) * 10) / 10,
        count: e.daysCount
    }));

    return stats;
}

/* ═══════════════════════════════════════════════════════════════
   TCV vs ARR (Revenue Mix Analysis)
   ═══════════════════════════════════════════════════════════════ */

/**
 * Compute aggregated TCV vs ARR stats grouped by End User.
 * Rows with KOR TCV <= 0 or empty are excluded.
 * Empty KOR ARR is treated as 0 (Perpetual License).
 * @param {Object[]} data - ORDER SHEET rows
 * @param {{ country: string, contractYr: string }} filters
 * @returns {Object}
 */
export function getTcvArrStats(data, filters = {}) {
    if (!data || data.length === 0) return null;

    const keys = Object.keys(data[0]);
    const korTcvKey = findKorTcvKey(keys);
    const arrKey = findArrKey(keys);
    const countryKey = findCountryKey(keys);
    const endUserKey = findKey(keys,
        k => k.toUpperCase().replace(/\s/g, '') === 'ENDUSER',
        k => k.toUpperCase().includes('END USER'),
        k => k.toUpperCase().includes('CUSTOMER')
    );
    const contractYrKey = findKey(keys,
        k => k.toUpperCase().replace(/\s/g, '').includes('CONTRACTYR'),
        k => k.toUpperCase().includes('YR'),
        k => k.toUpperCase().includes('YEAR')
    );

    if (!endUserKey || !korTcvKey) return null;

    const uniqueCountries = new Set();
    const uniqueYears = new Set();

    /* ── Phase 1: Collect unique filter values ── */
    data.forEach(row => {
        const country = countryKey ? normalizeCountry(row[countryKey]) : null;
        if (country) uniqueCountries.add(country);
        const yr = contractYrKey ? String(row[contractYrKey]).trim() : '';
        if (yr && yr !== '' && yr !== 'undefined') uniqueYears.add(yr);
    });

    /* ── Phase 2: Filter + Aggregate by End User ── */
    const aggregated = {};
    let totalTcv = 0;
    let totalArr = 0;
    let totalRecurringTcv = 0;
    let totalPureGap = 0;
    let perpetualCount = 0;
    let recurringCount = 0;

    data.forEach(row => {
        const tcv = korTcvKey ? parseCurrency(row[korTcvKey]) : 0;
        if (tcv <= 0) return;

        const country = countryKey ? normalizeCountry(row[countryKey]) : null;
        if (filters.country && filters.country !== 'All' && country !== filters.country) return;

        const yr = contractYrKey ? String(row[contractYrKey]).trim() : '';
        if (filters.contractYr && filters.contractYr !== 'All' && yr !== filters.contractYr) return;

        const endUser = String(row[endUserKey] || 'Unknown').trim();
        const arr = arrKey ? parseCurrency(row[arrKey]) : 0;

        let numYears = parseInt(yr) || 1;
        if (yr.toLowerCase().includes('perpetual')) {
            numYears = 1;
        }
        if (numYears <= 0) numYears = 1;

        const expectedTcvFromArr = arr * numYears;
        const dealRecurringTcv = Math.min(tcv, expectedTcvFromArr);
        const dealPureGap = Math.max(0, tcv - dealRecurringTcv);

        if (!aggregated[endUser]) {
            aggregated[endUser] = { tcv: 0, arr: 0, recurringTcv: 0, pureGap: 0, country: country || 'N/A', deals: 0 };
        }
        aggregated[endUser].tcv += tcv;
        aggregated[endUser].arr += arr;
        aggregated[endUser].recurringTcv += dealRecurringTcv;
        aggregated[endUser].pureGap += dealPureGap;
        aggregated[endUser].deals += 1;

        totalTcv += tcv;
        totalArr += arr;
        totalRecurringTcv += dealRecurringTcv;
        totalPureGap += dealPureGap;
    });

    /* ── Phase 3: Build sorted list & classify ── */
    const sorted = Object.entries(aggregated)
        .map(([name, vals]) => {
            const gap = vals.pureGap;
            const gapPct = vals.tcv > 0 ? (gap / vals.tcv) * 100 : 0;
            const recurringPct = vals.tcv > 0 ? (vals.recurringTcv / vals.tcv) * 100 : 0;
            const isPerpetual = vals.arr === 0;
            if (isPerpetual) perpetualCount++;
            else recurringCount++;
            return { name, ...vals, gap, gapPct, recurringPct, isPerpetual };
        })
        .sort((a, b) => b.tcv - a.tcv);

    return {
        items: sorted,
        totalTcv,
        totalArr,
        totalRecurringTcv,
        totalGap: totalPureGap,
        accountCount: sorted.length,
        perpetualCount,
        recurringCount,
        uniqueCountries: ['All', ...Array.from(uniqueCountries).sort()],
        uniqueYears: ['All', ...Array.from(uniqueYears).sort()]
    };
}

/* ═══════════════════════════════════════════════════════════════
   DEAL LOST
   ═══════════════════════════════════════════════════════════════ */

/**
 * Compute aggregated stats for the DEAL LOST tab, sourced from the PIPELINE
 * sheet. Only rows whose Deal Stage is "Lost" are considered.
 *
 * Pipeline columns used: Country, Deal Name (→ account), Deal Stage,
 * KOR TCV (USD) (→ amount), Close Date (→ lost date), Partner.
 * Pipeline does not carry Industry / Lost Reason / Competitor / Description /
 * Pipeline Created Date, so those dimensions resolve to empty and the
 * corresponding cards render as "No data".
 *
 * @param {Object[]} data - PIPELINE rows
 * @param {string|null} filterCountry - 'All' or a specific country
 * @returns {{stats:Object, uniqueValues:Object}}
 */
export function getDealLostStats(data, filterCountry) {
    const currentYear = getReportYear();
    const uniqueValues = {
        countries: new Set(['All']),
        reasons: new Set(),
        industries: new Set()
    };

    const sample = (data || []).find(r => Object.values(r).some(v => v !== null && v !== '')) || {};
    const keys = Object.keys(sample);
    const countryKey = findCountryKey(keys);
    const industryKey = findKey(keys, k => k.toLowerCase() === 'industry', k => k.toLowerCase().includes('industry'));
    const accountKey = findKey(keys,
        k => k.toLowerCase().includes('deal name'),
        k => k.toLowerCase().includes('account'),
        k => k.toLowerCase().includes('customer'),
        k => k.toLowerCase().includes('end user'));
    const partnerKey = findKey(keys, k => k.toLowerCase() === 'partner');
    const createdKey = findKey(keys, k => k.toLowerCase().includes('pipeline') && k.toLowerCase().includes('created'));
    const lostDateKey = findKey(keys,
        k => k.toLowerCase().includes('lost') && k.toLowerCase().includes('date'),
        k => k.toLowerCase().includes('close') && k.toLowerCase().includes('date'),
        k => k.toLowerCase().includes('date'));
    const stageKey = findKey(keys,
        k => k.toLowerCase().replace(/\s/g, '') === 'dealstage',
        k => k.toLowerCase().includes('stage'));
    const competitorKey = findKey(keys, k => k.toLowerCase().includes('competitor'));
    const amountKey = findKorTcvKey(keys)
        || findKey(keys, k => k.toLowerCase().includes('amount') && k.toLowerCase().includes('usd'), k => k.toLowerCase().includes('amount'));
    const reasonKey = findKey(keys,
        k => k.toLowerCase().replace(/\s/g, '') === 'dealexplanation',
        k => k.toLowerCase().includes('deal') && k.toLowerCase().includes('explanation'),
        k => k.toLowerCase().includes('explanation'),
        k => k.toLowerCase().includes('reason'));
    const descKey = findKey(keys, k => k.toLowerCase().includes('description'));

    // Pipeline rows are "lost" iff Deal Stage equals "Lost" (case-insensitive).
    // Then require a real signal — account, non-zero amount, or a close/lost date —
    // to skip empty template rows.
    const lostOnly = (data || []).filter(r => {
        const stage = stageKey ? String(r[stageKey] || '').trim().toLowerCase() : '';
        return stage === 'lost';
    });
    const real = lostOnly.filter(r => {
        const hasAccount = accountKey && String(r[accountKey] || '').trim() !== '';
        const hasAmount = amountKey && parseCurrency(r[amountKey]) > 0;
        const hasLostDate = lostDateKey && parseExcelDateSafe(r[lostDateKey]);
        return hasAccount || hasAmount || hasLostDate;
    });

    real.forEach(r => {
        if (countryKey && r[countryKey]) uniqueValues.countries.add(normalizeCountry(r[countryKey]));
        if (reasonKey && r[reasonKey]) uniqueValues.reasons.add(String(r[reasonKey]).trim());
        if (industryKey && r[industryKey]) uniqueValues.industries.add(String(r[industryKey]).trim());
    });

    const filtered = real.filter(r => {
        if (filterCountry === 'All' || !filterCountry) return true;
        const c = countryKey ? normalizeCountry(r[countryKey]) : '';
        return c === filterCountry;
    });

    const s = {
        totalDeals: 0,
        totalAmount: 0,
        avgDealSize: 0,
        avgDaysInPipeline: null,
        topReason: null,
        byReason: {},
        byCountry: {},
        byIndustry: {},
        byCompetitor: {},
        byPartner: {},
        lostPerMonth: Array(12).fill(0),
        amountPerMonth: Array(12).fill(0),
        entries: []
    };

    let pipelineDaysSum = 0;
    let pipelineDaysCount = 0;

    filtered.forEach(r => {
        const country = countryKey ? (normalizeCountry(r[countryKey]) || '') : '';
        const industryRaw = industryKey ? String(r[industryKey] || '').trim() : '';
        const industry = industryRaw || 'Unknown';
        const account = String(r[accountKey] || '').trim() || '(No name)';
        const partner = String(r[partnerKey] || '').trim() || 'Direct';
        const competitorRaw = competitorKey ? String(r[competitorKey] || '').trim() : '';
        const competitor = competitorRaw || 'N/A';
        const reasonRaw = reasonKey ? String(r[reasonKey] || '').trim() : '';
        const reason = reasonRaw || 'Unspecified';
        const desc = String(r[descKey] || '').trim();
        const amount = parseCurrency(r[amountKey]);
        const createdDate = createdKey ? parseExcelDateSafe(r[createdKey]) : null;
        const lostDate = lostDateKey ? parseExcelDateSafe(r[lostDateKey]) : null;

        s.totalDeals++;
        s.totalAmount += amount;

        const bump = (bucket, key) => {
            if (!bucket[key]) bucket[key] = { count: 0, amount: 0 };
            bucket[key].count++;
            bucket[key].amount += amount;
        };

        // Only bump dimension buckets when the source data carries a real
        // value, so dashboards driven by Pipeline (which has no Industry /
        // Reason / Competitor) render "No data" placeholders rather than a
        // single synthetic "Unknown" bar.
        if (reasonRaw) bump(s.byReason, reason);
        if (country) bump(s.byCountry, country);
        if (industryRaw) bump(s.byIndustry, industry);
        if (competitorRaw) bump(s.byCompetitor, competitor);
        bump(s.byPartner, partner);

        if (lostDate && lostDate.getFullYear() === currentYear) {
            s.lostPerMonth[lostDate.getMonth()]++;
            s.amountPerMonth[lostDate.getMonth()] += amount;
        }

        if (createdDate && lostDate && lostDate >= createdDate) {
            pipelineDaysSum += Math.floor((lostDate - createdDate) / 86400000);
            pipelineDaysCount++;
        }

        s.entries.push({ country, industry, account, partner, competitor: competitorRaw, reason, desc, amount, createdDate, lostDate });
    });

    s.avgDealSize = s.totalDeals > 0 ? s.totalAmount / s.totalDeals : 0;
    s.avgDaysInPipeline = pipelineDaysCount > 0 ? Math.round(pipelineDaysSum / pipelineDaysCount) : null;

    const toSortedArr = (obj) => Object.entries(obj)
        .map(([name, v]) => ({ name, count: v.count, amount: v.amount }));

    s.sortedReasons = toSortedArr(s.byReason).sort((a, b) => b.count - a.count);
    s.sortedCountries = toSortedArr(s.byCountry).sort((a, b) => b.amount - a.amount);
    s.sortedIndustries = toSortedArr(s.byIndustry).sort((a, b) => b.count - a.count);
    s.sortedCompetitors = toSortedArr(s.byCompetitor).sort((a, b) => b.amount - a.amount);
    s.sortedPartners = toSortedArr(s.byPartner).sort((a, b) => b.count - a.count);

    s.topReason = s.sortedReasons[0] || null;
    s.entries.sort((a, b) => (b.lostDate?.getTime() || 0) - (a.lostDate?.getTime() || 0));

    return { stats: s, uniqueValues };
}

/* ═══════════════════════════════════════════════════════════════
   TASK Dashboard — operational summary over the TASK sheet.
   Differs from CSM tab (which is a filterable log): focuses on
   distributions, throughput trends, resolution time, and backlog
   health so owners can spot pressure points at a glance.
   ═══════════════════════════════════════════════════════════════ */

/**
 * Compute aggregated TASK dashboard stats — distributions, monthly
 * throughput, resolution-time, backlog aging, country / client / service
 * breakdowns, and a recent activity feed.
 * @param {Object[]} taskData - raw rows from the TASK sheet
 * @param {string|null} filterCountry
 * @returns {Object|null}
 */
export function getTaskDashboardStats(taskData, filterCountry = null, taskView = 'All') {
    if (!Array.isArray(taskData) || taskData.length === 0) return null;

    const sample = taskData.find(r => Object.values(r).some(v => v !== null && v !== '')) || {};
    const keys = Object.keys(sample);
    const categoryKey = findKey(keys, k => k.toLowerCase().includes('category')) || 'Category';
    const endUserKey = findKey(keys, k => k.toLowerCase().replace(/\s/g, '') === 'enduser',
                                          k => k.toLowerCase().includes('end user'),
                                          k => k.toLowerCase().includes('client')) || 'End User';
    const statusKey = findStatusKey(keys) || 'Status';
    const dateKey = findKey(keys, k => k.toLowerCase() === 'date',
                                       k => k.toLowerCase().includes('date') && !k.toLowerCase().includes('resolved')) || 'Date';
    const resolvedKey = findKey(keys, k => k.toLowerCase().includes('resolved')) || 'Resolved Date';
    const logKey = findKey(keys, k => k.toLowerCase().includes('log') || k.toLowerCase().includes('detail')) || 'Log Details';
    const pocServiceKey = findKey(keys,
        k => k.toLowerCase().replace(/[^a-z]/g, '') === 'pocservice',
        k => k.toLowerCase() === 'poc',
        k => k.toLowerCase() === 'service',
        k => k.toLowerCase().includes('poc') && k.toLowerCase().includes('service'),
        k => k.toLowerCase().includes('poc'));

    const hasVal = (v) => {
        const s = String(v ?? '').trim();
        return s !== '' && s !== '-';
    };

    // Pre-classify status into a coarse bucket so charts agree on definitions.
    const classifyStatus = (raw) => {
        const s = String(raw || '').trim().toLowerCase();
        if (!s) return 'Unspecified';
        if (/resolv|done|closed|complete/.test(s)) return 'Resolved';
        if (/progress|ongoing|wip/.test(s)) return 'In Progress';
        if (/open|new|pending|todo|backlog/.test(s)) return 'Open';
        return 'Other';
    };

    const rows = taskData
        .filter(r => Object.values(r).some(v => v !== null && v !== ''))
        .filter(r => isCountryMatch(r, filterCountry))
        .map(r => {
            const date = parseExcelDateSafe(r[dateKey]);
            const resolved = parseExcelDateSafe(r[resolvedKey]);
            const status = String(r[statusKey] ?? '').trim();
            const rawPoc = pocServiceKey ? String(r[pocServiceKey] ?? '').trim() : '';
            const rawEndUser = String(r[endUserKey] ?? '').trim();
            return {
                date,
                resolved,
                status,
                bucket: classifyStatus(status),
                category: String(r[categoryKey] ?? '').trim() || '(Uncategorized)',
                client: rawEndUser || '(Unspecified)',
                country: normalizeCountry(r['Country']) || String(r['Country'] ?? '').trim() || '',
                pocService: rawPoc,
                hasPoc: hasVal(rawPoc),
                hasEndUser: hasVal(rawEndUser),
                log: String(r[logKey] ?? '').trim()
            };
        })
        .filter(r => {
            if (taskView === 'POC') return r.hasPoc;
            if (taskView === 'EndUser') return r.hasEndUser && !r.hasPoc;
            return true;
        });

    if (rows.length === 0) return { filterCountry, taskView, totalTasks: 0 };

    const now = new Date();
    const oneDay = 86400000;

    let openCount = 0, resolvedCount = 0, inProgressCount = 0;
    const byCategory = new Map();
    const byStatus = new Map();
    const byCountry = new Map();
    const byClient = new Map();
    const byService = new Map();
    const monthlyCreated = new Array(12).fill(0);
    const monthlyResolved = new Array(12).fill(0);
    const monthLabels = new Array(12).fill('');
    const resolutionDaysAll = [];
    const resolutionByCategory = new Map();
    const agingBuckets = { '0-6d': 0, '7-13d': 0, '14-29d': 0, '30d+': 0 };

    // Build rolling 12-month label/index map (month at index 0 = 11 months ago).
    const monthIndex = new Map();
    for (let i = 0; i < 12; i++) {
        const d = new Date(now.getFullYear(), now.getMonth() - (11 - i), 1);
        const key = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
        monthIndex.set(key, i);
        monthLabels[i] = d.toLocaleString('en-US', { month: 'short' }) + (d.getMonth() === 0 ? ` '${String(d.getFullYear()).slice(-2)}` : '');
    }

    rows.forEach(r => {
        if (r.bucket === 'Resolved') resolvedCount++;
        else if (r.bucket === 'In Progress') inProgressCount++;
        else openCount++;

        byCategory.set(r.category, (byCategory.get(r.category) || { count: 0, open: 0, resolved: 0 }));
        const c = byCategory.get(r.category);
        c.count++;
        if (r.bucket === 'Resolved') c.resolved++;
        else c.open++;

        const sLabel = r.status || 'Unspecified';
        byStatus.set(sLabel, (byStatus.get(sLabel) || 0) + 1);

        if (r.country) byCountry.set(r.country, (byCountry.get(r.country) || 0) + 1);

        byClient.set(r.client, (byClient.get(r.client) || { count: 0, open: 0, resolved: 0, latestTs: 0 }));
        const cl = byClient.get(r.client);
        cl.count++;
        if (r.bucket === 'Resolved') cl.resolved++;
        else cl.open++;
        const ts = r.date ? r.date.getTime() : 0;
        if (ts > cl.latestTs) cl.latestTs = ts;

        if (r.pocService) byService.set(r.pocService, (byService.get(r.pocService) || 0) + 1);

        if (r.date) {
            const k = `${r.date.getFullYear()}-${String(r.date.getMonth() + 1).padStart(2, '0')}`;
            if (monthIndex.has(k)) monthlyCreated[monthIndex.get(k)]++;
        }
        if (r.resolved) {
            const k = `${r.resolved.getFullYear()}-${String(r.resolved.getMonth() + 1).padStart(2, '0')}`;
            if (monthIndex.has(k)) monthlyResolved[monthIndex.get(k)]++;
        }

        if (r.date && r.resolved && r.bucket === 'Resolved') {
            const days = Math.max(0, Math.round((r.resolved.getTime() - r.date.getTime()) / oneDay));
            resolutionDaysAll.push(days);
            const arr = resolutionByCategory.get(r.category) || [];
            arr.push(days);
            resolutionByCategory.set(r.category, arr);
        }

        if (r.bucket !== 'Resolved' && r.date) {
            const ageDays = Math.max(0, Math.round((now.getTime() - r.date.getTime()) / oneDay));
            if (ageDays <= 6) agingBuckets['0-6d']++;
            else if (ageDays <= 13) agingBuckets['7-13d']++;
            else if (ageDays <= 29) agingBuckets['14-29d']++;
            else agingBuckets['30d+']++;
        }
    });

    const median = (arr) => {
        if (!arr.length) return null;
        const s = [...arr].sort((a, b) => a - b);
        const m = Math.floor(s.length / 2);
        return s.length % 2 ? s[m] : Math.round((s[m - 1] + s[m]) / 2);
    };
    const avg = (arr) => arr.length ? Math.round(arr.reduce((a, b) => a + b, 0) / arr.length) : null;

    const resolutionByCategoryArr = Array.from(resolutionByCategory.entries())
        .map(([category, days]) => ({
            category,
            avg: avg(days),
            median: median(days),
            count: days.length
        }))
        .filter(r => r.count > 0)
        .sort((a, b) => (b.avg || 0) - (a.avg || 0));

    const categoryArr = Array.from(byCategory.entries())
        .map(([name, v]) => ({ name, ...v }))
        .sort((a, b) => b.count - a.count);

    const statusArr = Array.from(byStatus.entries())
        .map(([name, count]) => ({ name, count, bucket: classifyStatus(name) }))
        .sort((a, b) => b.count - a.count);

    const countryArr = Array.from(byCountry.entries())
        .map(([name, count]) => ({ name, count }))
        .sort((a, b) => b.count - a.count);

    const clientArr = Array.from(byClient.entries())
        .map(([name, v]) => ({ name, ...v }))
        .sort((a, b) => b.count - a.count)
        .slice(0, 10);

    const serviceArr = Array.from(byService.entries())
        .map(([name, count]) => ({ name, count }))
        .sort((a, b) => b.count - a.count)
        .slice(0, 10);

    const fmtDate = (d) => {
        if (!d) return '';
        const day = String(d.getDate()).padStart(2, '0');
        const m = String(d.getMonth() + 1).padStart(2, '0');
        const y = String(d.getFullYear()).slice(-2);
        return `${day}-${m}-${y}`;
    };

    const recent = rows
        .filter(r => r.date)
        .sort((a, b) => b.date.getTime() - a.date.getTime())
        .slice(0, 20)
        .map(r => ({
            dateStr: fmtDate(r.date),
            client: r.client,
            category: r.category,
            status: r.status,
            bucket: r.bucket,
            log: r.log,
            pocService: r.pocService
        }));

    return {
        filterCountry,
        taskView,
        totalTasks: rows.length,
        openCount,
        inProgressCount,
        resolvedCount,
        resolutionRate: rows.length ? Math.round((resolvedCount / rows.length) * 100) : 0,
        avgResolutionDays: avg(resolutionDaysAll),
        medianResolutionDays: median(resolutionDaysAll),
        categories: categoryArr,
        statuses: statusArr,
        countries: countryArr,
        topClients: clientArr,
        services: serviceArr,
        monthLabels,
        monthlyCreated,
        monthlyResolved,
        resolutionByCategory: resolutionByCategoryArr,
        agingBuckets,
        recent
    };
}

/* ═══════════════════════════════════════════════════════════════
   MATERIALS (sales / marketing file library)
   ═══════════════════════════════════════════════════════════════ */

/**
 * Extract hyperlinks embedded in the raw MATERIALS sheet cells.
 * Google's xlsx export keeps in-cell hyperlinks on cell.l.Target; the
 * plain-text value of "Source Link" may also itself be a URL. Returns a
 * map: trimmed File Name -> URL (embedded link wins over nothing).
 * @param {Object|null} rawSheet - raw XLSX worksheet (window.__rawSheets['Materials'])
 * @returns {Object<string,string>}
 */
export function getMaterialsFileLinks(rawSheet) {
    const links = {};
    if (!rawSheet) return links;
    const cellRe = /^([A-Z]+)(\d+)$/;
    let nameCol = null, linkCol = null, headerRow = null;
    Object.keys(rawSheet).forEach(addr => {
        const m = cellRe.exec(addr);
        if (!m) return;
        const v = String(rawSheet[addr] && rawSheet[addr].v != null ? rawSheet[addr].v : '').trim().toLowerCase();
        if (v === 'file name' && nameCol === null) { nameCol = m[1]; headerRow = parseInt(m[2], 10); }
        if (v === 'source link' && linkCol === null) linkCol = m[1];
    });
    if (!nameCol || headerRow === null) return links;
    Object.keys(rawSheet).forEach(addr => {
        const m = cellRe.exec(addr);
        if (!m || m[1] !== nameCol) return;
        const rowNum = parseInt(m[2], 10);
        if (rowNum <= headerRow) return;
        const nameCell = rawSheet[addr];
        const name = String(nameCell && nameCell.v != null ? nameCell.v : '').trim();
        if (!name) return;
        const linkCell = linkCol ? rawSheet[`${linkCol}${rowNum}`] : null;
        const target =
            (linkCell && linkCell.l && linkCell.l.Target) ||
            (linkCell && /^https?:\/\//i.test(String(linkCell.v || '').trim()) ? String(linkCell.v).trim() : '') ||
            (nameCell && nameCell.l && nameCell.l.Target) || '';
        if (target && !links[name]) links[name] = target;
    });
    return links;
}

/**
 * Group MATERIALS rows into Category -> Topic -> files for the library view.
 * Rows without a File Name are skipped; rows without a link still render
 * (the button shows but reports that no link is attached yet).
 * @param {Object[]} data - MATERIALS rows from sheet_to_json
 * @param {Object|null} rawSheet - raw worksheet for embedded hyperlinks
 * @returns {{totalFiles:number, totalLinks:number, categories:Object[]}}
 */
export function getMaterialsStats(data, rawSheet) {
    const rows = Array.isArray(data) ? data : [];
    const keys = rows.length ? Object.keys(rows[0]) : [];
    const pick = (re) => keys.find(k => re.test(String(k).trim()));
    const kName = pick(/^file\s*name$/i) || pick(/file/i);
    const kCat = pick(/^category$/i);
    const kTopic = pick(/^topic$/i);
    const kLang = pick(/^language$/i);
    const kFmt = pick(/^format$/i);
    const kMod = pick(/^last\s*modified$/i);
    const kLink = pick(/^source\s*link$/i) || pick(/link/i);
    const kNote = pick(/^note/i);

    const embedded = getMaterialsFileLinks(rawSheet);

    const fmtDate = (v) => {
        const months = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
        // Excel serial number (sheet_to_json returns these when the cell lacks date formatting)
        const num = typeof v === 'number' ? v : (/^\d{5}$/.test(String(v).trim()) ? parseInt(v, 10) : NaN);
        if (isFinite(num) && num > 20000 && num < 80000) {
            v = new Date(Math.round((num - 25569) * 86400 * 1000));
            return `${String(v.getUTCDate()).padStart(2, '0')}-${months[v.getUTCMonth()]}-${v.getUTCFullYear()}`;
        }
        if (v instanceof Date && !isNaN(v)) {
            return `${String(v.getDate()).padStart(2, '0')}-${months[v.getMonth()]}-${v.getFullYear()}`;
        }
        return String(v || '').trim();
    };

    const catMap = new Map();
    let totalFiles = 0, totalLinks = 0;

    rows.forEach(r => {
        const name = String(kName ? r[kName] : '').trim();
        if (!name) return;
        const category = String(kCat ? r[kCat] : '').trim() || 'Uncategorized';
        const topic = String(kTopic ? r[kTopic] : '').trim() || 'General';
        const rawLink = String(kLink ? r[kLink] : '').trim();
        const link = /^https?:\/\//i.test(rawLink) ? rawLink : (embedded[name] || '');

        const file = {
            name,
            topic,
            language: String(kLang ? r[kLang] : '').trim(),
            format: String(kFmt ? r[kFmt] : '').trim(),
            lastModified: fmtDate(kMod ? r[kMod] : ''),
            link,
            note: String(kNote ? r[kNote] : '').trim()
        };

        if (!catMap.has(category)) catMap.set(category, new Map());
        const topicMap = catMap.get(category);
        if (!topicMap.has(topic)) topicMap.set(topic, []);
        topicMap.get(topic).push(file);
        totalFiles++;
        if (link) totalLinks++;
    });

    const categories = Array.from(catMap.entries()).map(([name, topicMap]) => {
        const topics = Array.from(topicMap.entries()).map(([tName, files]) => ({ name: tName, files }));
        return {
            name,
            count: topics.reduce((s, t) => s + t.files.length, 0),
            topics
        };
    });

    return { totalFiles, totalLinks, categories };
}
