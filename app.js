/**
 * Presupuesto_Capital.xlsx — Calculadora desde Datos Iniciales del Planteamiento
 * + Pestaña Aparte de Ejercicios de Ejemplo + Exportación Nativa .XLSX y PDF.
 */

(function () {
    'use strict';

    const DEFAULT_HORIZON = 5;
    const MIN_HORIZON = 1;
    const MAX_HORIZON = 15;

    /* ==========================================================================
       Estado Central (Calculadora Principal 100% vacía al iniciar)
       ========================================================================== */
    function createEmptyAnnualRow() {
        return {
            price: '',
            unitsA: '',
            salesA: '',
            savingsA: '',
            costsA: '',
            flowA: '',
            unitsB: '',
            salesB: '',
            savingsB: '',
            costsB: '',
            flowB: ''
        };
    }

    const state = {
        activeSheet: 'calculator', // 'calculator' | 'example'
        evalMode: 'single',        // 'single' | 'compare'
        projType: 'new',           // 'new' | 'replace'
        opMode: 'rates',           // 'rates' | 'table' | 'givenflows'
        activeExampleId: 'textiles',
        hasCalculated: false,
        lastResult: null,
        annualRows: Array.from({ length: MAX_HORIZON }, createEmptyAnnualRow)
    };

    /* ==========================================================================
       Referencias del DOM
       ========================================================================== */
    const dom = {
        tabBtnCalc: document.getElementById('tab-btn-calc'),
        tabBtnExample: document.getElementById('tab-btn-example'),
        footTabCalc: document.getElementById('foot-tab-calc'),
        footTabExample: document.getElementById('foot-tab-example'),

        calculatorToolbar: document.getElementById('calculator-toolbar'),
        sheetCalculator: document.getElementById('sheet-calculator'),
        sheetExample: document.getElementById('sheet-example'),

        modeSingleBtn: document.getElementById('mode-single'),
        modeCompareBtn: document.getElementById('mode-compare'),
        typeNewBtn: document.getElementById('type-new'),
        typeReplaceBtn: document.getElementById('type-replace'),
        opModeBtns: document.querySelectorAll('[data-opmode]'),

        btnCalculateTop: document.getElementById('btn-calculate-top'),
        btnCalculateMain: document.getElementById('btn-calculate-main'),
        btnClear: document.getElementById('btn-clear'),

        btnExportXlsxTop: document.getElementById('btn-export-xlsx'),
        btnExportPdfTop: document.getElementById('btn-export-pdf'),
        btnExportXlsxRes: document.getElementById('btn-export-xlsx-2'),
        btnExportPdfRes: document.getElementById('btn-export-pdf-2'),

        activeCellRef: document.getElementById('active-cell-ref'),
        formulaBarText: document.getElementById('formula-bar-text'),
        validationAlert: document.getElementById('validation-alert'),
        statusBarSummary: document.getElementById('status-bar-summary'),

        // Bloque 1: Generales y Equipo Actual
        inStudyTitle: document.getElementById('in-study-title'),
        inHorizon: document.getElementById('in-horizon'),
        inTmar: document.getElementById('in-tmar'),
        inPartnerRate: document.getElementById('in-partner-rate'),
        inIsr: document.getElementById('in-isr'),

        oldAssetBox: document.getElementById('old-asset-box'),
        inOldMode: document.getElementById('in-old-mode'),
        oldHistoryRows: document.getElementById('old-history-rows'),
        oldDirectBvRows: document.getElementById('old-directbv-rows'),
        inOldOrigCost: document.getElementById('in-old-orig-cost'),
        inOldOrigLife: document.getElementById('in-old-orig-life'),
        inOldYearsUsed: document.getElementById('in-old-years-used'),
        inOldOrigRes: document.getElementById('in-old-orig-res'),
        inOldDirectBv: document.getElementById('in-old-direct-bv'),

        // Bloque 2: Inversión y Rescate
        colOptBElements: document.querySelectorAll('.col-opt-b'),
        replaceOnlyRows: document.querySelectorAll('.row-replace-only'),

        inNameA: document.getElementById('in-name-a'),
        inNameB: document.getElementById('in-name-b'),
        inTmarA: document.getElementById('in-tmar-a'),
        inTmarB: document.getElementById('in-tmar-b'),
        inEqA: document.getElementById('in-eq-a'),
        inEqB: document.getElementById('in-eq-b'),
        inInstA: document.getElementById('in-inst-a'),
        inInstB: document.getElementById('in-inst-b'),
        inWcA: document.getElementById('in-wc-a'),
        inWcB: document.getElementById('in-wc-b'),
        inOldSaleA: document.getElementById('in-oldsale-a'),
        inOldSaleB: document.getElementById('in-oldsale-b'),
        inOldBvOptA: document.getElementById('in-oldbv-opt-a'),
        inOldBvOptB: document.getElementById('in-oldbv-opt-b'),
        inOldSalePctA: document.getElementById('in-oldsalepct-a'),
        inOldSalePctB: document.getElementById('in-oldsalepct-b'),
        inNewBvA: document.getElementById('in-newbv-a'),
        inNewBvB: document.getElementById('in-newbv-b'),
        inNewBvPctA: document.getElementById('in-newbvpct-a'),
        inNewBvPctB: document.getElementById('in-newbvpct-b'),
        inNewSaleA: document.getElementById('in-newsale-a'),
        inNewSaleB: document.getElementById('in-newsale-b'),
        inRecoverWc: document.getElementById('in-recover-wc'),

        // Bloque 3A: Tasas
        opRatesPanel: document.getElementById('op-rates-panel'),
        inRev1A: document.getElementById('in-rev1-a'),
        inRev1B: document.getElementById('in-rev1-b'),
        inGRevA: document.getElementById('in-grev-a'),
        inGRevB: document.getElementById('in-grev-b'),
        inSav1A: document.getElementById('in-sav1-a'),
        inSav1B: document.getElementById('in-sav1-b'),
        inCvPctA: document.getElementById('in-cvpct-a'),
        inCvPctB: document.getElementById('in-cvpct-b'),
        inCvAmtA: document.getElementById('in-cvamt-a'),
        inCvAmtB: document.getElementById('in-cvamt-b'),
        inFc1A: document.getElementById('in-fc1-a'),
        inFc1B: document.getElementById('in-fc1-b'),
        inGFcA: document.getElementById('in-gfc-a'),
        inGFcB: document.getElementById('in-gfc-b'),

        // Bloque 3B: Tabla Anual
        opAnnualPanel: document.getElementById('op-annual-panel'),
        annualPanelTitle: document.getElementById('annual-panel-title'),
        tableCvHelper: document.getElementById('table-cv-helper'),
        inTableCvPct: document.getElementById('in-table-cvpct'),
        btnCopyRow1: document.getElementById('btn-copy-row1'),
        annualThead: document.getElementById('annual-thead'),
        annualTbody: document.getElementById('annual-tbody'),

        // Resultados Calculadora Principal
        resultsSection: document.getElementById('results-section'),
        outBannerTitle: document.getElementById('out-banner-title'),
        outBannerSubtitle: document.getElementById('out-banner-subtitle'),
        outTableInvResumen: document.getElementById('out-table-inv-resumen'),
        outTableEvaluacion: document.getElementById('out-table-evaluacion'),
        outTableFlujosResumen: document.getElementById('out-table-flujos-resumen'),
        outFlujosFootnote: document.getElementById('out-flujos-footnote'),
        outRecommendationBox: document.getElementById('out-recommendation-box'),
        outRecTitle: document.getElementById('out-rec-title'),
        outRecText: document.getElementById('out-rec-text'),
        detailedBreakdownZone: document.getElementById('detailed-breakdown-zone'),
        inInterp1: document.getElementById('in-interp-1'),
        inInterp2: document.getElementById('in-interp-2'),
        outInterpolation: document.getElementById('out-interpolation'),

        // Pestaña 2: Ejercicio de Ejemplo
        exCaseBtns: document.querySelectorAll('[data-excase]'),
        btnLoadIntoCalc: document.getElementById('btn-load-into-calc'),
        exampleStatementBox: document.getElementById('example-statement-box'),
        exampleRenderedSolution: document.getElementById('example-rendered-solution')
    };

    /* ==========================================================================
       Utilidades de Formato
       ========================================================================== */
    const moneyFmt = new Intl.NumberFormat('en-US', {
        minimumFractionDigits: 2,
        maximumFractionDigits: 2
    });

    const qtyFmt = new Intl.NumberFormat('en-US', {
        minimumFractionDigits: 0,
        maximumFractionDigits: 2
    });

    function toNum(raw) {
        if (raw === '' || raw === null || raw === undefined) return 0;
        const n = Number(raw);
        return Number.isFinite(n) ? n : 0;
    }

    function fmtMoney(v) {
        if (!Number.isFinite(v)) return '$0.00';
        const clean = Math.abs(v) < 0.00005 ? 0 : v;
        return `${clean < 0 ? '-' : ''}$${moneyFmt.format(Math.abs(clean))}`;
    }

    function fmtSignedMoney(v) {
        if (!Number.isFinite(v) || Math.abs(v) < 0.00005) return '$0.00';
        return `${v > 0 ? '+' : '-'}$${moneyFmt.format(Math.abs(v))}`;
    }

    function fmtQty(raw) {
        if (raw === '' || raw === null || raw === undefined) return '—';
        const n = Number(raw);
        return Number.isFinite(n) ? qtyFmt.format(n) : '—';
    }

    function fmtPct(v, dec = 2) {
        return Number.isFinite(v) ? `${v.toFixed(dec)}%` : '—';
    }

    function fmtPayback(pb) {
        if (pb === null) return '—';
        if (!Number.isFinite(pb)) return 'No recupera';
        return `${pb.toFixed(2)} años`;
    }

    function esc(str) {
        return String(str ?? '')
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;');
    }

    function getHorizon() {
        const raw = dom.inHorizon.value.trim();
        if (raw === '') return DEFAULT_HORIZON;
        const p = Math.round(Number(raw));
        if (!Number.isFinite(p)) return DEFAULT_HORIZON;
        return Math.min(MAX_HORIZON, Math.max(MIN_HORIZON, p));
    }

    /* ==========================================================================
       Motor Numérico Financiero (VAN, TIR Newton-Raphson + Bisección, Recuperación)
       ========================================================================== */
    function npv(rate, flows) {
        if (rate <= -1) return NaN;
        let sum = 0;
        const base = 1 + rate;
        for (let t = 0; t < flows.length; t++) {
            sum += flows[t] / Math.pow(base, t);
        }
        return sum;
    }

    function npvDeriv(rate, flows) {
        if (rate <= -1) return NaN;
        let dSum = 0;
        const base = 1 + rate;
        for (let t = 1; t < flows.length; t++) {
            dSum -= (t * flows[t]) / Math.pow(base, t + 1);
        }
        return dSum;
    }

    function solveIRR(flows, guess = 0.12) {
        const signs = [];
        for (let i = 0; i < flows.length; i++) {
            if (Math.abs(flows[i]) > 1e-8) signs.push(flows[i] > 0 ? 1 : -1);
        }
        if (!signs.length) return { valid: false, reason: 'Sin flujos' };
        if (!signs.includes(1) || !signs.includes(-1)) {
            return { valid: false, reason: 'Sin cambio de signo' };
        }

        const scale = Math.max(1, ...flows.map((v) => Math.abs(v)));
        const fTol = 1e-7 * scale;
        const rTol = 1e-9;

        const seeds = [Math.min(Math.max(guess, -0.85), 3.0), 0.1, 0.0];
        for (let s = 0; s < seeds.length; s++) {
            let r = seeds[s];
            for (let iter = 0; iter < 100; iter++) {
                const f = npv(r, flows);
                if (!Number.isFinite(f)) break;
                if (Math.abs(f) <= fTol) return { valid: true, rate: r, method: 'Newton-Raphson' };
                const df = npvDeriv(r, flows);
                if (!Number.isFinite(df) || Math.abs(df) < 1e-12) break;
                let nextR = r - f / df;
                if (nextR <= -0.9999) nextR = (r - 0.9999) / 2;
                if (nextR > 100) break;
                if (Math.abs(nextR - r) < rTol && Math.abs(npv(nextR, flows)) <= 1e-4 * scale) {
                    return { valid: true, rate: nextR, method: 'Newton-Raphson' };
                }
                r = nextR;
            }
        }

        const grid = [-0.995, -0.98, -0.95];
        for (let g = -0.9; g <= 2.5; g += 0.02) grid.push(Number(g.toFixed(6)));
        [3, 4, 5, 7.5, 10, 15, 25, 50, 100].forEach((g) => grid.push(g));

        const brackets = [];
        let pR = grid[0];
        let pF = npv(pR, flows);
        for (let i = 1; i < grid.length; i++) {
            const cR = grid[i];
            const cF = npv(cR, flows);
            if (Number.isFinite(pF) && Math.abs(pF) <= fTol) {
                return { valid: true, rate: pR, method: 'Bisección' };
            }
            if (Number.isFinite(pF) && Number.isFinite(cF) && pF * cF <= 0) {
                brackets.push([pR, cR]);
            }
            pR = cR;
            pF = cF;
        }

        if (brackets.length > 0) {
            brackets.sort((a, b) => Math.abs((a[0] + a[1]) / 2 - guess) - Math.abs((b[0] + b[1]) / 2 - guess));
            let [lo, hi] = brackets[0];
            let fLo = npv(lo, flows);
            for (let iter = 0; iter < 150; iter++) {
                const mid = (lo + hi) / 2;
                const fMid = npv(mid, flows);
                if (!Number.isFinite(fMid)) break;
                if (Math.abs(fMid) <= fTol || (hi - lo) / 2 < rTol) {
                    return { valid: true, rate: mid, method: 'Bisección' };
                }
                if (fLo * fMid <= 0) {
                    hi = mid;
                } else {
                    lo = mid;
                    fLo = fMid;
                }
            }
        }

        return { valid: false, reason: 'Sin solución real' };
    }

    function solvePayback(flows) {
        if (!flows.length || flows[0] >= -1e-7) return null;
        let cum = flows[0];
        for (let t = 1; t < flows.length; t++) {
            const prev = cum;
            cum += flows[t];
            if (cum >= -1e-7 && prev < 0) {
                return (t - 1) + (flows[t] > 0 ? Math.abs(prev) / flows[t] : 0);
            }
        }
        return Infinity;
    }

    /* ==========================================================================
       Motor de Evaluación desde Datos Puros del Planteamiento
       ========================================================================== */

    /**
     * Calcula los parámetros contables del equipo actual a partir del planteamiento.
     */
    function deriveOldAsset(oldCfg, horizon) {
        if (!oldCfg || !oldCfg.enabled) {
            return { currentBv: 0, annualDep: 0, endResidualLost: 0 };
        }
        if (oldCfg.mode === 'bookvalue') {
            return {
                currentBv: toNum(oldCfg.directBv),
                annualDep: 0,
                endResidualLost: 0
            };
        }
        const origCost = toNum(oldCfg.origCost);
        const origLife = toNum(oldCfg.origLife);
        const yearsUsed = toNum(oldCfg.yearsUsed);
        const origRes = toNum(oldCfg.origRes);

        const annualDep = origLife > 0 ? (origCost - origRes) / origLife : 0;
        const accumDep = Math.min(origCost - origRes, Math.max(0, annualDep * yearsUsed));
        const currentBv = Math.max(origRes, origCost - accumDep);
        const remainingLife = Math.max(0, origLife - yearsUsed);
        const endBvIfKept =
            remainingLife <= horizon
                ? origRes
                : Math.max(origRes, currentBv - annualDep * horizon);

        return {
            currentBv,
            annualDep: remainingLife > 0 ? annualDep : 0,
            endResidualLost: endBvIfKept
        };
    }

    function evaluateSingleOption(optSpec, commonSpec) {
        const { n, partnerPct, isrPct, isrDec, oldAssetDerived, opMode, tableCvPct } = commonSpec;
        const hasOptTmar =
            optSpec.tmarRaw !== undefined && String(optSpec.tmarRaw).trim() !== '';
        const tmarPct = hasOptTmar ? toNum(optSpec.tmarRaw) : commonSpec.tmarPct;
        const k = tmarPct / 100;

        // 1. Costo total del activo nuevo y Valor en libros del equipo anterior
        const totalAssetCost = optSpec.eqCost + optSpec.instCost;
        const grossNewOutlay = totalAssetCost + optSpec.wcInit;

        const hasOptOldBv =
            optSpec.oldBvRaw !== undefined && String(optSpec.oldBvRaw).trim() !== '';
        const oldBv = hasOptOldBv ? toNum(optSpec.oldBvRaw) : oldAssetDerived.currentBv;
        const oldSalePrice =
            optSpec.oldSaleAmt > 0
                ? optSpec.oldSaleAmt
                : optSpec.oldSalePct > 0
                ? (optSpec.oldSalePct / 100) * oldBv
                : 0;

        const oldGainLoss = oldSalePrice - oldBv;
        const oldIsrTax = oldGainLoss * isrDec; // >0 impuesto, <0 ahorro fiscal
        const isrCashEffect = -oldIsrTax; // + ahorro fiscal, - impuesto pagado
        const oldNetProceeds = oldSalePrice - oldIsrTax;
        const netInvestment = grossNewOutlay - oldNetProceeds;

        // 2. Valor residual contable y Depreciación anual en línea recta
        const newBvEnd =
            optSpec.newBvAmt > 0
                ? optSpec.newBvAmt
                : optSpec.newBvPct > 0
                ? (optSpec.newBvPct / 100) * totalAssetCost
                : 0;

        const depBase = totalAssetCost - newBvEnd;
        const newAnnualDep = n > 0 ? depBase / n : 0;
        const applicableDep = newAnnualDep - oldAssetDerived.annualDep;

        // 3. Flujo Terminal (Año N)
        const hasExplicitMarketSale = String(optSpec.newSaleRaw).trim() !== '';
        const newSaleEnd = hasExplicitMarketSale ? toNum(optSpec.newSaleRaw) : newBvEnd;
        const termGainLoss = newSaleEnd - newBvEnd;
        const termIsrTax = termGainLoss * isrDec;
        const termNetSale = newSaleEnd - termIsrTax;
        const wcRecovered = commonSpec.recoverWc ? optSpec.wcInit : 0;
        const terminalFlow = wcRecovered + termNetSale - oldAssetDerived.endResidualLost;

        // 4. Proyección del Estado de Resultados y Flujos Operativos (Año 1..N)
        const statementRows = [];
        const prices = [];
        const units = [];

        for (let i = 0; i < n; i++) {
            if (opMode === 'rates') {
                prices.push('');
                units.push('');
                const rev = optSpec.rates.rev1 * Math.pow(1 + optSpec.rates.gRev / 100, i);
                const sav = optSpec.rates.sav1;
                const grossBenefit = rev + sav;
                const vc =
                    optSpec.rates.cvPct > 0
                        ? rev * (optSpec.rates.cvPct / 100)
                        : optSpec.rates.cvAmt;
                const fc = optSpec.rates.fc1 * Math.pow(1 + optSpec.rates.gFc / 100, i);
                const dep = applicableDep;
                const uaii = grossBenefit - vc - fc - dep;
                const isr = uaii * isrDec;
                const netInc = uaii - isr;
                const opFlow = netInc + dep;
                statementRows.push({ year: i + 1, rev: grossBenefit, vc, fc, dep, uaii, isr, netInc, opFlow });
            } else if (opMode === 'table') {
                const r = optSpec.tableRows[i];
                prices.push(r.price);
                units.push(r.units);

                const computedSalesFromUnits =
                    String(r.price).trim() !== '' && String(r.units).trim() !== ''
                        ? toNum(r.price) * toNum(r.units)
                        : 0;
                const sales = String(r.sales).trim() !== '' ? toNum(r.sales) : computedSalesFromUnits;
                const savings = toNum(r.savings);
                const grossBenefit = sales + savings;
                const vcFromPct = tableCvPct > 0 ? sales * (tableCvPct / 100) : 0;
                const costs = toNum(r.costs) + vcFromPct;
                const dep = applicableDep;
                const uaii = grossBenefit - costs - dep;
                const isr = uaii * isrDec;
                const netInc = uaii - isr;
                const opFlow = netInc + dep;
                statementRows.push({
                    year: i + 1,
                    rev: grossBenefit,
                    vc: vcFromPct,
                    fc: toNum(r.costs),
                    dep,
                    uaii,
                    isr,
                    netInc,
                    opFlow
                });
            } else {
                const r = optSpec.tableRows[i];
                prices.push(r.price);
                units.push(r.units);
                const opFlow = toNum(r.flow);
                statementRows.push({
                    year: i + 1,
                    rev: 0,
                    vc: 0,
                    fc: 0,
                    dep: applicableDep,
                    uaii: 0,
                    isr: 0,
                    netInc: 0,
                    opFlow
                });
            }
        }

        // 5. Flujos Totales del Proyecto, Descuento, VAN, TIR, PI y Recuperación
        const projectFlows = [-netInvestment];
        for (let i = 0; i < n; i++) {
            projectFlows.push(statementRows[i].opFlow + (i === n - 1 ? terminalFlow : 0));
        }

        const factors = [];
        const pvs = [];
        const cumNom = [];
        const cumPv = [];
        let sNom = 0;
        let sPv = 0;
        let sumPvFuture = 0;

        for (let t = 0; t <= n; t++) {
            const fac = 1 / Math.pow(1 + k, t);
            const pv = projectFlows[t] * fac;
            sNom += projectFlows[t];
            sPv += pv;
            factors.push(fac);
            pvs.push(pv);
            cumNom.push(sNom);
            cumPv.push(sPv);
            if (t >= 1) sumPvFuture += pv;
        }

        const van = -netInvestment + sumPvFuture;
        const irr = solveIRR(projectFlows, k);
        const irrPct = irr.valid ? irr.rate * 100 : null;
        const pi = netInvestment > 1e-7 ? sumPvFuture / netInvestment : null;
        const paybackSimple = solvePayback(projectFlows);
        const paybackDisc = solvePayback(pvs);

        const meetsTmar = van > 0.005;
        const meetsPartner = partnerPct <= 0 || (irrPct !== null && irrPct >= partnerPct - 1e-6);
        const isAccepted = meetsTmar && meetsPartner;

        return {
            name: optSpec.name,
            n,
            tmarPct,
            isrPct,
            partnerPct,
            prices,
            units,
            oldBv,
            oldSalePrice,
            newBvEnd,
            newSaleEnd,
            wcRecovered,
            inv: {
                totalAssetCost,
                grossNewOutlay,
                oldGainLoss,
                oldIsrTax,
                isrCashEffect,
                oldNetProceeds,
                netInvestment
            },
            dep: {
                depBase,
                newAnnualDep,
                oldAnnualDep: oldAssetDerived.annualDep,
                applicableDep
            },
            term: {
                termGainLoss,
                termIsrTax,
                termNetSale,
                endResidualLost: oldAssetDerived.endResidualLost,
                terminalFlow
            },
            statementRows,
            timeline: {
                projectFlows,
                factors,
                pvs,
                cumNom,
                cumPv,
                sumPvFuture
            },
            metrics: {
                van,
                irr,
                irrPct,
                pi,
                paybackSimple,
                paybackDisc,
                meetsTmar,
                meetsPartner,
                isAccepted
            }
        };
    }

    function evaluateFullModel(modelInput) {
        const n = modelInput.n;
        const tmarPct = modelInput.tmarPct;
        const k = tmarPct / 100;
        const isrPct = Math.min(100, Math.max(0, modelInput.isrPct));
        const isrDec = isrPct / 100;
        const oldAssetDerived = deriveOldAsset(modelInput.oldAsset, n);

        const commonSpec = {
            studyTitle: modelInput.studyTitle || 'EVALUACIÓN FINANCIERA',
            studyTypeLabel: modelInput.oldAsset.enabled ? 'Estudio de reemplazo' : 'Proyecto de inversión',
            n,
            tmarPct,
            k,
            partnerPct: modelInput.partnerPct,
            isrPct,
            isrDec,
            recoverWc: modelInput.recoverWc,
            opMode: modelInput.opMode,
            tableCvPct: modelInput.tableCvPct || 0,
            isCompare: modelInput.isCompare,
            oldAssetDerived
        };

        const resA = evaluateSingleOption(modelInput.optA, commonSpec);
        const resB = modelInput.isCompare ? evaluateSingleOption(modelInput.optB, commonSpec) : null;

        return { common: commonSpec, resA, resB };
    }

    /* ==========================================================================
       Lectura del Formulario Principal (Hoja 1)
       ========================================================================== */
    function readFormIntoModel() {
        const n = getHorizon();
        const isComp = state.evalMode === 'compare';

        const mapTableRows = (isA) =>
            state.annualRows.slice(0, n).map((r) => ({
                price: r.price,
                units: isA ? r.unitsA : r.unitsB,
                sales: isA ? r.salesA : r.salesB,
                savings: isA ? r.savingsA : r.savingsB,
                costs: isA ? r.costsA : r.costsB,
                flow: isA ? r.flowA : r.flowB
            }));

        return {
            studyTitle: dom.inStudyTitle.value.trim() || 'EVALUACIÓN FINANCIERA',
            n,
            tmarPct: toNum(dom.inTmar.value),
            partnerPct: toNum(dom.inPartnerRate.value),
            isrPct: toNum(dom.inIsr.value),
            recoverWc: dom.inRecoverWc.checked,
            opMode: state.opMode,
            tableCvPct: toNum(dom.inTableCvPct.value),
            isCompare: isComp,
            oldAsset: {
                enabled: state.projType === 'replace',
                mode: dom.inOldMode.value,
                origCost: dom.inOldOrigCost.value,
                origLife: dom.inOldOrigLife.value,
                yearsUsed: dom.inOldYearsUsed.value,
                origRes: dom.inOldOrigRes.value,
                directBv: dom.inOldDirectBv.value
            },
            optA: {
                name: dom.inNameA.value.trim() || 'Alternativa A',
                tmarRaw: dom.inTmarA.value,
                eqCost: toNum(dom.inEqA.value),
                instCost: toNum(dom.inInstA.value),
                wcInit: toNum(dom.inWcA.value),
                oldSaleAmt: toNum(dom.inOldSaleA.value),
                oldBvRaw: dom.inOldBvOptA.value,
                oldSalePct: toNum(dom.inOldSalePctA.value),
                newBvAmt: toNum(dom.inNewBvA.value),
                newBvPct: toNum(dom.inNewBvPctA.value),
                newSaleRaw: dom.inNewSaleA.value,
                rates: {
                    rev1: toNum(dom.inRev1A.value),
                    gRev: toNum(dom.inGRevA.value),
                    sav1: toNum(dom.inSav1A.value),
                    cvPct: toNum(dom.inCvPctA.value),
                    cvAmt: toNum(dom.inCvAmtA.value),
                    fc1: toNum(dom.inFc1A.value),
                    gFc: toNum(dom.inGFcA.value)
                },
                tableRows: mapTableRows(true)
            },
            optB: {
                name: dom.inNameB.value.trim() || 'Alternativa B',
                tmarRaw: dom.inTmarB.value,
                eqCost: toNum(dom.inEqB.value),
                instCost: toNum(dom.inInstB.value),
                wcInit: toNum(dom.inWcB.value),
                oldSaleAmt: toNum(dom.inOldSaleB.value),
                oldBvRaw: dom.inOldBvOptB.value,
                oldSalePct: toNum(dom.inOldSalePctB.value),
                newBvAmt: toNum(dom.inNewBvB.value),
                newBvPct: toNum(dom.inNewBvPctB.value),
                newSaleRaw: dom.inNewSaleB.value,
                rates: {
                    rev1: toNum(dom.inRev1B.value),
                    gRev: toNum(dom.inGRevB.value),
                    sav1: toNum(dom.inSav1B.value),
                    cvPct: toNum(dom.inCvPctB.value),
                    cvAmt: toNum(dom.inCvAmtB.value),
                    fc1: toNum(dom.inFc1B.value),
                    gFc: toNum(dom.inGFcB.value)
                },
                tableRows: mapTableRows(false)
            }
        };
    }

    /* ==========================================================================
       Renderizado de la Interfaz de Captura Dinámica
       ========================================================================== */
    function refreshInputSheetLayout() {
        const isComp = state.evalMode === 'compare';
        const isReplace = state.projType === 'replace';
        const n = getHorizon();

        dom.colOptBElements.forEach((el) => el.classList.toggle('hidden', !isComp));
        dom.oldAssetBox.classList.toggle('hidden', !isReplace);
        dom.replaceOnlyRows.forEach((el) => el.classList.toggle('hidden', !isReplace));

        const isHist = dom.inOldMode.value === 'history';
        dom.oldHistoryRows.classList.toggle('hidden', !isHist);
        dom.oldDirectBvRows.classList.toggle('hidden', isHist);

        dom.opRatesPanel.classList.toggle('hidden', state.opMode !== 'rates');
        dom.opAnnualPanel.classList.toggle('hidden', state.opMode === 'rates');

        if (state.opMode === 'rates') return;

        const nameA = dom.inNameA.value.trim() || 'Opción A';
        const nameB = dom.inNameB.value.trim() || 'Opción B';

        if (state.opMode === 'table') {
            dom.annualPanelTitle.textContent = 'TABLA ANUAL';
            dom.tableCvHelper.classList.remove('hidden');

            dom.annualThead.innerHTML = isComp
                ? `
                    <tr>
                        <th class="col-rownum">#</th>
                        <th>Año</th>
                        <th>Precio</th>
                        <th>Unid. ${esc(nameA)}</th>
                        <th>Ventas ${esc(nameA)}</th>
                        <th>Ahorros ${esc(nameA)}</th>
                        <th>Costos ${esc(nameA)}</th>
                        <th>Unid. ${esc(nameB)}</th>
                        <th>Ventas ${esc(nameB)}</th>
                        <th>Ahorros ${esc(nameB)}</th>
                        <th>Costos ${esc(nameB)}</th>
                    </tr>
                `
                : `
                    <tr>
                        <th class="col-rownum">#</th>
                        <th>Año</th>
                        <th>Precio</th>
                        <th>Unidades</th>
                        <th>Ventas</th>
                        <th>Ahorros</th>
                        <th>Costos</th>
                    </tr>
                `;

            const rows = [];
            for (let i = 0; i < n; i++) {
                const r = state.annualRows[i];
                rows.push(`
                    <tr>
                        <td class="col-rownum">${20 + i}</td>
                        <td style="text-align:center;font-weight:700;">${i + 1}</td>
                        <td class="cell-editable"><input type="number" step="0.01" class="xl-input js-ann" data-idx="${i}" data-key="price" value="${esc(r.price)}" placeholder="0.00"></td>
                        <td class="cell-editable"><input type="number" step="1" class="xl-input js-ann" data-idx="${i}" data-key="unitsA" value="${esc(r.unitsA)}" placeholder="0"></td>
                        <td class="cell-editable"><input type="number" step="0.01" class="xl-input js-ann" data-idx="${i}" data-key="salesA" value="${esc(r.salesA)}" placeholder="0.00"></td>
                        <td class="cell-editable"><input type="number" step="0.01" class="xl-input js-ann" data-idx="${i}" data-key="savingsA" value="${esc(r.savingsA)}" placeholder="0.00"></td>
                        <td class="cell-editable"><input type="number" step="0.01" class="xl-input js-ann" data-idx="${i}" data-key="costsA" value="${esc(r.costsA)}" placeholder="0.00"></td>
                        ${
                            isComp
                                ? `
                            <td class="cell-editable"><input type="number" step="1" class="xl-input js-ann" data-idx="${i}" data-key="unitsB" value="${esc(r.unitsB)}" placeholder="0"></td>
                            <td class="cell-editable"><input type="number" step="0.01" class="xl-input js-ann" data-idx="${i}" data-key="salesB" value="${esc(r.salesB)}" placeholder="0.00"></td>
                            <td class="cell-editable"><input type="number" step="0.01" class="xl-input js-ann" data-idx="${i}" data-key="savingsB" value="${esc(r.savingsB)}" placeholder="0.00"></td>
                            <td class="cell-editable"><input type="number" step="0.01" class="xl-input js-ann" data-idx="${i}" data-key="costsB" value="${esc(r.costsB)}" placeholder="0.00"></td>`
                                : ''
                        }
                    </tr>
                `);
            }
            dom.annualTbody.innerHTML = rows.join('');
        } else {
            dom.annualPanelTitle.textContent = 'FLUJOS DIRECTOS';
            dom.tableCvHelper.classList.add('hidden');

            dom.annualThead.innerHTML = isComp
                ? `
                    <tr>
                        <th class="col-rownum">#</th>
                        <th>Año</th>
                        <th>Precio</th>
                        <th>Unid. ${esc(nameA)}</th>
                        <th>Flujo ${esc(nameA)}</th>
                        <th>Unid. ${esc(nameB)}</th>
                        <th>Flujo ${esc(nameB)}</th>
                    </tr>
                `
                : `
                    <tr>
                        <th class="col-rownum">#</th>
                        <th>Año</th>
                        <th>Precio</th>
                        <th>Unidades</th>
                        <th>Flujo</th>
                    </tr>
                `;

            const rows = [];
            for (let i = 0; i < n; i++) {
                const r = state.annualRows[i];
                rows.push(`
                    <tr>
                        <td class="col-rownum">${20 + i}</td>
                        <td style="text-align:center;font-weight:700;">${i + 1}</td>
                        <td class="cell-editable"><input type="number" step="0.01" class="xl-input js-ann" data-idx="${i}" data-key="price" value="${esc(r.price)}" placeholder="0.00"></td>
                        <td class="cell-editable"><input type="number" step="1" class="xl-input js-ann" data-idx="${i}" data-key="unitsA" value="${esc(r.unitsA)}" placeholder="0"></td>
                        <td class="cell-editable"><input type="number" step="0.01" class="xl-input js-ann" data-idx="${i}" data-key="flowA" value="${esc(r.flowA)}" placeholder="0.00"></td>
                        ${
                            isComp
                                ? `
                            <td class="cell-editable"><input type="number" step="1" class="xl-input js-ann" data-idx="${i}" data-key="unitsB" value="${esc(r.unitsB)}" placeholder="0"></td>
                            <td class="cell-editable"><input type="number" step="0.01" class="xl-input js-ann" data-idx="${i}" data-key="flowB" value="${esc(r.flowB)}" placeholder="0.00"></td>`
                                : ''
                        }
                    </tr>
                `);
            }
            dom.annualTbody.innerHTML = rows.join('');
        }
    }

    /* ==========================================================================
       Generador Reutilizable de HTML de Resultados (Sirve para Hoja 1 y Hoja 2)
       ========================================================================== */
    function buildReportParts(evaluated) {
        const { common, resA, resB } = evaluated;
        const isComp = common.isCompare && resB;

        const titleSuffix = isComp ? `${resA.name} vs. ${resB.name}` : resA.name;
        const bannerTitle = `${common.studyTitle} — ${titleSuffix}`;

        const diffTmar = isComp && Math.abs(resA.tmarPct - resB.tmarPct) > 1e-6;
        const tmarLabel = diffTmar
            ? `Costo de capital: ${resA.name} ${fmtPct(resA.tmarPct, 2)} / ${resB.name} ${fmtPct(resB.tmarPct, 2)}`
            : `Costo de capital ${fmtPct(resA.tmarPct, 2)}`;

        const subItems = [common.studyTypeLabel, tmarLabel];
        if (common.partnerPct > 0) subItems.push(`Mínimo socios ${fmtPct(common.partnerPct, 2)}`);
        subItems.push(`ISR ${fmtPct(common.isrPct, 2)}`);
        const bannerSubtitle = subItems.join(' | ');

        const invTableHtml = `
            <thead>
                <tr>
                    <th>Concepto</th>
                    <th class="text-right">${esc(resA.name)}</th>
                    ${isComp ? `<th class="text-right">${esc(resB.name)}</th>` : ''}
                </tr>
            </thead>
            <tbody>
                <tr>
                    <td>Costo nuevo</td>
                    <td class="text-right">${fmtMoney(resA.inv.grossNewOutlay)}</td>
                    ${isComp ? `<td class="text-right">${fmtMoney(resB.inv.grossNewOutlay)}</td>` : ''}
                </tr>
                <tr>
                    <td>Venta / Toma</td>
                    <td class="text-right">${resA.oldSalePrice > 0 ? fmtMoney(-resA.oldSalePrice) : '$0.00'}</td>
                    ${isComp ? `<td class="text-right">${resB.oldSalePrice > 0 ? fmtMoney(-resB.oldSalePrice) : '$0.00'}</td>` : ''}
                </tr>
                <tr>
                    <td>Efecto ISR</td>
                    <td class="text-right">${fmtSignedMoney(resA.inv.isrCashEffect)}</td>
                    ${isComp ? `<td class="text-right">${fmtSignedMoney(resB.inv.isrCashEffect)}</td>` : ''}
                </tr>
                <tr class="row-xl-total">
                    <td>INV. NETA</td>
                    <td class="text-right">${fmtMoney(resA.inv.netInvestment)}</td>
                    ${isComp ? `<td class="text-right">${fmtMoney(resB.inv.netInvestment)}</td>` : ''}
                </tr>
            </tbody>
        `;

        const evalTableHtml = `
            <thead>
                <tr>
                    <th>Indicador</th>
                    <th class="text-right">${esc(resA.name)}</th>
                    ${isComp ? `<th class="text-right">${esc(resB.name)}</th>` : ''}
                </tr>
            </thead>
            <tbody>
                ${
                    diffTmar
                        ? `<tr>
                            <td>Costo de capital</td>
                            <td class="text-right">${fmtPct(resA.tmarPct, 2)}</td>
                            <td class="text-right">${fmtPct(resB.tmarPct, 2)}</td>
                        </tr>`
                        : ''
                }
                <tr class="row-xl-total">
                    <td>${diffTmar ? 'VPN' : `VPN ${fmtPct(resA.tmarPct, 1)}`}</td>
                    <td class="text-right ${resA.metrics.van >= 0 ? 'num-pos' : 'num-neg'}">${fmtMoney(resA.metrics.van)}</td>
                    ${isComp ? `<td class="text-right ${resB.metrics.van >= 0 ? 'num-pos' : 'num-neg'}">${fmtMoney(resB.metrics.van)}</td>` : ''}
                </tr>
                <tr>
                    <td>TIR</td>
                    <td class="text-right">${resA.metrics.irr.valid ? fmtPct(resA.metrics.irrPct, 2) : esc(resA.metrics.irr.reason)}</td>
                    ${isComp ? `<td class="text-right">${resB.metrics.irr.valid ? fmtPct(resB.metrics.irrPct, 2) : esc(resB.metrics.irr.reason)}</td>` : ''}
                </tr>
                <tr>
                    <td>PI</td>
                    <td class="text-right">${resA.metrics.pi !== null ? resA.metrics.pi.toFixed(2) : '—'}</td>
                    ${isComp ? `<td class="text-right">${resB.metrics.pi !== null ? resB.metrics.pi.toFixed(2) : '—'}</td>` : ''}
                </tr>
                <tr>
                    <td>Recuperación</td>
                    <td class="text-right">${fmtPayback(resA.metrics.paybackSimple)}</td>
                    ${isComp ? `<td class="text-right">${fmtPayback(resB.metrics.paybackSimple)}</td>` : ''}
                </tr>
                <tr>
                    <td>Recuperación descontada</td>
                    <td class="text-right">${fmtPayback(resA.metrics.paybackDisc)}</td>
                    ${isComp ? `<td class="text-right">${fmtPayback(resB.metrics.paybackDisc)}</td>` : ''}
                </tr>
            </tbody>
        `;

        const hasUnitsOrPrices =
            resA.prices.some((p) => String(p).trim() !== '') ||
            resA.units.some((u) => String(u).trim() !== '') ||
            (isComp && resB.units.some((u) => String(u).trim() !== ''));

        const flowRows = [];
        for (let i = 0; i < common.n; i++) {
            const isLast = i === common.n - 1;
            const starA = isLast && Math.abs(resA.term.terminalFlow) > 0.005 ? '*' : '';
            const starB = isComp && isLast && Math.abs(resB.term.terminalFlow) > 0.005 ? '**' : '';
            const cfA = resA.timeline.projectFlows[i + 1];
            const cfB = isComp ? resB.timeline.projectFlows[i + 1] : 0;

            if (hasUnitsOrPrices) {
                flowRows.push(`
                    <tr>
                        <td><strong>${i + 1}</strong></td>
                        <td class="text-right">${String(resA.prices[i]).trim() !== '' ? fmtMoney(toNum(resA.prices[i])) : '—'}</td>
                        <td class="text-right">${fmtQty(resA.units[i])}</td>
                        <td class="text-right">${fmtMoney(cfA)}${starA}</td>
                        ${isComp ? `<td class="text-right">${fmtQty(resB.units[i])}</td><td class="text-right">${fmtMoney(cfB)}${starB}</td>` : ''}
                    </tr>
                `);
            } else {
                flowRows.push(`
                    <tr>
                        <td><strong>${i + 1}</strong></td>
                        <td class="text-right">${fmtMoney(resA.statementRows[i].opFlow)}</td>
                        <td class="text-right">${fmtMoney(cfA)}${starA}</td>
                        ${isComp ? `<td class="text-right">${fmtMoney(resB.statementRows[i].opFlow)}</td><td class="text-right">${fmtMoney(cfB)}${starB}</td>` : ''}
                    </tr>
                `);
            }
        }

        const flujosTableHtml = hasUnitsOrPrices
            ? `
                <thead>
                    <tr>
                        <th>Año</th>
                        <th class="text-right">Precio</th>
                        <th class="text-right">Unid. ${esc(resA.name)}</th>
                        <th class="text-right">Flujo ${esc(resA.name)}</th>
                        ${isComp ? `<th class="text-right">Unid. ${esc(resB.name)}</th><th class="text-right">Flujo ${esc(resB.name)}</th>` : ''}
                    </tr>
                </thead>
                <tbody>${flowRows.join('')}</tbody>
            `
            : `
                <thead>
                    <tr>
                        <th>Año</th>
                        <th class="text-right">Flujo Operativo ${esc(resA.name)}</th>
                        <th class="text-right">Flujo Neto Proyecto ${esc(resA.name)}</th>
                        ${isComp ? `<th class="text-right">Flujo Operativo ${esc(resB.name)}</th><th class="text-right">Flujo Neto Proyecto ${esc(resB.name)}</th>` : ''}
                    </tr>
                </thead>
                <tbody>${flowRows.join('')}</tbody>
            `;

        const footNotes = [];
        if (Math.abs(resA.term.terminalFlow) > 0.005) {
            footNotes.push(`* ${resA.name} año ${common.n} incluye ${fmtMoney(resA.term.terminalFlow)} de flujo terminal / desecho neto.`);
        }
        if (isComp && Math.abs(resB.term.terminalFlow) > 0.005) {
            footNotes.push(`** ${resB.name} año ${common.n} incluye ${fmtMoney(resB.term.terminalFlow)} de flujo terminal / desecho neto.`);
        }

        // Recomendación
        let recRejected = false;
        let recTitle = '';
        let recText = '';

        if (!isComp) {
            recRejected = !resA.metrics.isAccepted;
            recTitle = !recRejected
                ? `DICTAMEN: PROYECTO VIABLE — ACEPTAR ${resA.name.toUpperCase()}`
                : `DICTAMEN: PROYECTO NO VIABLE — RECHAZAR ${resA.name.toUpperCase()}`;
            recText = !recRejected
                ? `El VAN es positivo (${fmtMoney(resA.metrics.van)}) y la TIR (${resA.metrics.irr.valid ? fmtPct(resA.metrics.irrPct, 2) : 'N/A'}) supera la tasa exigida (${fmtPct(common.tmarPct, 2)}).`
                : `El VAN (${fmtMoney(resA.metrics.van)}) o la TIR no alcanzan la rentabilidad mínima exigida.`;
        } else {
            const aOk = resA.metrics.isAccepted;
            const bOk = resB.metrics.isAccepted;
            const diff = Math.abs(resA.metrics.van - resB.metrics.van);
            if (aOk && bOk) {
                const win = resA.metrics.van >= resB.metrics.van ? resA : resB;
                const oth = resA.metrics.van >= resB.metrics.van ? resB : resA;
                const liq = resA.inv.netInvestment <= resB.inv.netInvestment ? resA : resB;
                recTitle = `RECOMENDACIÓN: ELEGIR ${win.name.toUpperCase()}`;
                recText = `Genera ${fmtMoney(diff)} más de VPN que ${oth.name}${
                    common.partnerPct > 0 ? ` y cumple el ${fmtPct(common.partnerPct, 2)} mínimo de socios` : ''
                }. Ambos se aceptan.${liq !== win ? ` Si hay poca liquidez, elegir ${liq.name}.` : ''}`;
            } else if (aOk || bOk) {
                const win = aOk ? resA : resB;
                const los = aOk ? resB : resA;
                recTitle = `RECOMENDACIÓN: ACEPTAR ${win.name.toUpperCase()} Y RECHAZAR ${los.name.toUpperCase()}`;
                recText = `${win.name} se acepta porque su VAN es positivo (${fmtMoney(win.metrics.van)}) y su TIR (${
                    win.metrics.irr.valid ? fmtPct(win.metrics.irrPct, 2) : 'N/A'
                }) supera su costo de capital (${fmtPct(win.tmarPct, 2)}). ${los.name} se rechaza porque su VAN es negativo (${fmtMoney(
                    los.metrics.van
                )}) y su TIR (${los.metrics.irr.valid ? fmtPct(los.metrics.irrPct, 2) : 'N/A'}) no alcanza su costo de capital (${fmtPct(
                    los.tmarPct,
                    2
                )}).`;
            } else {
                recRejected = true;
                recTitle = 'RECOMENDACIÓN: RECHAZAR AMBAS ALTERNATIVAS';
                recText = 'Ninguna alternativa supera los criterios mínimos de rentabilidad.';
            }
        }

        // Desglose completo paso a paso (Depreciación, Estado de Resultados y Descuento)
        const targets = isComp ? [resA, resB] : [resA];
        const breakdownHtml = targets
            .map((res) => {
                const pfx = isComp ? `[${esc(res.name)}] ` : '';
                let erHtml = '';

                if (common.opMode !== 'givenflows') {
                    const yrTh = res.statementRows.map((r) => `<th class="text-right">Año ${r.year}</th>`).join('');
                    const mkRow = (lbl, fn, cls = '') =>
                        `<tr class="${cls}"><td>${lbl}</td>${res.statementRows.map((r) => `<td class="text-right">${fmtMoney(fn(r))}</td>`).join('')}</tr>`;

                    erHtml = `
                        <div class="xl-block">
                            <div class="xl-block-header">${pfx}ESTADO DE RESULTADOS</div>
                            <div class="table-scroll">
                                <table class="xl-table xl-report-table">
                                    <thead><tr><th>Concepto</th>${yrTh}</tr></thead>
                                    <tbody>
                                        ${mkRow('Ingresos', (r) => r.rev)}
                                        ${mkRow('Costos variables', (r) => r.vc)}
                                        ${mkRow('Gastos fijos', (r) => r.fc)}
                                        ${mkRow('Depreciación', (r) => r.dep)}
                                        ${mkRow('UAII', (r) => r.uaii, 'row-xl-subtotal')}
                                        ${mkRow('ISR', (r) => r.isr)}
                                        ${mkRow('Utilidad neta', (r) => r.netInc, 'row-xl-subtotal')}
                                        ${mkRow('Depreciación', (r) => r.dep)}
                                        ${mkRow('FLUJO OPERATIVO', (r) => r.opFlow, 'row-xl-total')}
                                    </tbody>
                                </table>
                            </div>
                        </div>
                    `;
                }

                const discRows = [];
                for (let t = 0; t <= res.n; t++) {
                    const cf = res.timeline.projectFlows[t];
                    const pv = res.timeline.pvs[t];
                    const cpv = res.timeline.cumPv[t];
                    discRows.push(`
                        <tr>
                            <td><strong>Año ${t}</strong></td>
                            <td class="text-right ${cf < 0 ? 'num-neg' : ''}">${fmtMoney(cf)}</td>
                            <td class="text-right">${res.timeline.factors[t].toFixed(5)}</td>
                            <td class="text-right ${pv < 0 ? 'num-neg' : ''}">${fmtMoney(pv)}</td>
                            <td class="text-right">${fmtMoney(res.timeline.cumNom[t])}</td>
                            <td class="text-right ${cpv >= 0 && t > 0 ? 'num-pos' : cpv < 0 ? 'num-neg' : ''}">${fmtMoney(cpv)}</td>
                        </tr>
                    `);
                }

                return `
                    ${erHtml}
                    <div class="xl-block">
                        <div class="xl-block-header">${pfx}FLUJOS DESCONTADOS</div>
                        <div class="table-scroll">
                            <table class="xl-table xl-report-table">
                                <thead>
                                    <tr>
                                        <th>Periodo</th>
                                        <th class="text-right">Flujo Nominal</th>
                                        <th class="text-right">Factor</th>
                                        <th class="text-right">Valor Presente</th>
                                        <th class="text-right">Acumulado Simple</th>
                                        <th class="text-right">Acumulado Descontado</th>
                                    </tr>
                                </thead>
                                <tbody>
                                    ${discRows.join('')}
                                    <tr class="row-xl-total">
                                        <td>VAN</td>
                                        <td class="text-right">${fmtMoney(res.timeline.cumNom[res.n])}</td>
                                        <td class="text-right">${fmtMoney(res.timeline.sumPvFuture)}</td>
                                        <td class="text-right">${fmtMoney(res.metrics.van)}</td>
                                        <td class="text-right">—</td>
                                        <td class="text-right">${fmtMoney(res.metrics.van)}</td>
                                    </tr>
                                </tbody>
                            </table>
                        </div>
                    </div>
                `;
            })
            .join('');

        return {
            bannerTitle,
            bannerSubtitle,
            invTableHtml,
            evalTableHtml,
            flujosTableHtml,
            footnoteText: footNotes.join(' '),
            recRejected,
            recTitle,
            recText,
            breakdownHtml
        };
    }

    /* ==========================================================================
       Ejecución en Hoja 1 (Calculadora Principal)
       ========================================================================== */
    function runMainCalculation() {
        const model = readFormIntoModel();
        if (model.tmarPct <= -100) {
            dom.validationAlert.textContent = 'El costo de capital / TMAR debe ser mayor a -100%.';
            dom.validationAlert.classList.remove('hidden');
            return;
        }

        const evaluated = evaluateFullModel(model);
        const hasA = evaluated.resA.timeline.projectFlows.some((v) => Math.abs(v) > 1e-7);
        const hasB = evaluated.resB
            ? evaluated.resB.timeline.projectFlows.some((v) => Math.abs(v) > 1e-7)
            : false;

        if (!hasA && !hasB) {
            dom.validationAlert.textContent =
                'Ingresa los datos iniciales del planteamiento (costo del equipo e ingresos/ahorros) antes de calcular.';
            dom.validationAlert.classList.remove('hidden');
            return;
        }

        dom.validationAlert.classList.add('hidden');
        state.hasCalculated = true;
        state.lastResult = evaluated;

        const parts = buildReportParts(evaluated);
        dom.outBannerTitle.textContent = parts.bannerTitle;
        dom.outBannerSubtitle.textContent = parts.bannerSubtitle;
        dom.outTableInvResumen.innerHTML = parts.invTableHtml;
        dom.outTableEvaluacion.innerHTML = parts.evalTableHtml;
        dom.outTableFlujosResumen.innerHTML = parts.flujosTableHtml;
        dom.outFlujosFootnote.textContent = parts.footnoteText;
        dom.outRecommendationBox.classList.toggle('is-rejected', parts.recRejected);
        dom.outRecTitle.textContent = parts.recTitle;
        dom.outRecText.textContent = parts.recText;
        dom.detailedBreakdownZone.innerHTML = parts.breakdownHtml;

        if (dom.inInterp1.value.trim() === '') dom.inInterp1.value = String(model.tmarPct || 12);
        if (dom.inInterp2.value.trim() === '') {
            dom.inInterp2.value = String(
                evaluated.resA.metrics.irrPct
                    ? Math.ceil(evaluated.resA.metrics.irrPct + 2)
                    : (model.tmarPct || 12) + 6
            );
        }
        renderInterpolation();

        dom.resultsSection.classList.remove('hidden');
        [dom.btnExportXlsxTop, dom.btnExportPdfTop].forEach((b) => {
            b.classList.remove('hidden');
            b.disabled = false;
        });

        dom.statusBarSummary.textContent = `Solución calculada · VAN ${evaluated.resA.name}: ${fmtMoney(evaluated.resA.metrics.van)}`;
        dom.resultsSection.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }

    function renderInterpolation() {
        if (!state.lastResult) return;
        const r1 = toNum(dom.inInterp1.value);
        const r2 = toNum(dom.inInterp2.value);
        const { common, resA, resB } = state.lastResult;
        const list = common.isCompare && resB ? [resA, resB] : [resA];

        dom.outInterpolation.innerHTML = list
            .map((res) => {
                const v1 = npv(r1 / 100, res.timeline.projectFlows);
                const v2 = npv(r2 / 100, res.timeline.projectFlows);
                const denom = v1 - v2;
                if (Math.abs(denom) < 1e-9 || Math.abs(r2 - r1) < 1e-9) {
                    return `<div><strong>${esc(res.name)}:</strong> Ingresa dos tasas distintas (i₁ ≠ i₂).</div>`;
                }
                const tirInt = r1 + ((r2 - r1) * v1) / denom;
                return `
                    <div>
                        <strong>${esc(res.name)}:</strong>
                        VAN(${fmtPct(r1, 1)}) = <strong>${fmtMoney(v1)}</strong> |
                        VAN(${fmtPct(r2, 1)}) = <strong>${fmtMoney(v2)}</strong> →
                        TIR interpolada = <strong>${fmtPct(tirInt, 2)}</strong>
                        ${res.metrics.irr.valid ? `(TIR exacta: <strong>${fmtPct(res.metrics.irrPct, 2)}</strong>)` : ''}
                    </div>
                `;
            })
            .join('');
    }

    /* ==========================================================================
       Pestaña 2 Aparte: Ejercicios de Ejemplo (Planteamiento -> Solución)
       ========================================================================== */
    function getExampleDefinition(caseId) {
        if (caseId === 'textiles') {
            const emptyRows = Array.from({ length: 5 }, () => ({
                price: '', units: '', sales: '', savings: '', costs: '', flow: ''
            }));
            return {
                statementHtml: `
                    <p><strong>01 Textiles vs. Panificadora:</strong> Horizonte <strong>5 años</strong> | ISR <strong>30%</strong> | Recuperación del <strong>100%</strong> del capital de trabajo al Año 5.</p>
                    <div class="statement-grid">
                        <div class="statement-card">
                            <h4>Empresa A · Textiles del Norte</h4>
                            <ul>
                                <li>Equipo nuevo: <strong>$850,000</strong> + instalación <strong>$60,000</strong>; capital de trabajo <strong>$100,000</strong>.</li>
                                <li>Equipo anterior: venta <strong>$70,000</strong> vs. valor en libros <strong>$40,000</strong>.</li>
                                <li>Ingresos Año 1: <strong>$900,000</strong> (+<strong>5%</strong> anual); costos variables <strong>48%</strong>; gastos fijos <strong>$200,000</strong> (+<strong>3%</strong> anual).</li>
                                <li>Año 5: valor en libros <strong>$100,000</strong>; venta esperada <strong>$140,000</strong> | TREMA <strong>11%</strong>.</li>
                            </ul>
                        </div>
                        <div class="statement-card">
                            <h4>Empresa B · Panificadora La Espiga</h4>
                            <ul>
                                <li>Equipo nuevo: <strong>$780,000</strong> + instalación <strong>$40,000</strong>; capital de trabajo <strong>$90,000</strong>.</li>
                                <li>Equipo anterior: venta <strong>$50,000</strong> vs. valor en libros <strong>$70,000</strong>.</li>
                                <li>Ingresos Año 1: <strong>$800,000</strong> (+<strong>4%</strong> anual); costos variables <strong>58%</strong>; gastos fijos <strong>$170,000</strong> (+<strong>3.5%</strong> anual).</li>
                                <li>Año 5: valor en libros <strong>$90,000</strong>; venta esperada <strong>$60,000</strong> | TREMA <strong>12%</strong>.</li>
                            </ul>
                        </div>
                    </div>
                `,
                model: {
                    studyTitle: '01 TEXTILES VS. PANIFICADORA',
                    n: 5,
                    tmarPct: 11,
                    partnerPct: 0,
                    isrPct: 30,
                    recoverWc: true,
                    opMode: 'rates',
                    tableCvPct: 0,
                    isCompare: true,
                    oldAsset: { enabled: true, mode: 'bookvalue', directBv: 40000 },
                    optA: {
                        name: 'Textiles del Norte',
                        tmarRaw: '11',
                        eqCost: 850000,
                        instCost: 60000,
                        wcInit: 100000,
                        oldSaleAmt: 70000,
                        oldBvRaw: '40000',
                        oldSalePct: 0,
                        newBvAmt: 100000,
                        newBvPct: 0,
                        newSaleRaw: '140000',
                        rates: { rev1: 900000, gRev: 5, sav1: 0, cvPct: 48, cvAmt: 0, fc1: 200000, gFc: 3 },
                        tableRows: emptyRows
                    },
                    optB: {
                        name: 'Panificadora La Espiga',
                        tmarRaw: '12',
                        eqCost: 780000,
                        instCost: 40000,
                        wcInit: 90000,
                        oldSaleAmt: 50000,
                        oldBvRaw: '70000',
                        oldSalePct: 0,
                        newBvAmt: 90000,
                        newBvPct: 0,
                        newSaleRaw: '60000',
                        rates: { rev1: 800000, gRev: 4, sav1: 0, cvPct: 58, cvAmt: 0, fc1: 170000, gFc: 3.5 },
                        tableRows: emptyRows
                    }
                }
            };
        }

        if (caseId === 'manufacturas') {
            const emptyRows = Array.from({ length: 5 }, () => ({
                price: '', units: '', sales: '', savings: '', costs: '', flow: ''
            }));
            return {
                statementHtml: `
                    <p><strong>Manufacturas del Bajío:</strong> Horizonte <strong>5 años</strong> | Costo de capital <strong>12%</strong> | ISR <strong>30%</strong>.</p>
                    <div class="statement-grid">
                        <div class="statement-card">
                            <h4>Inversión</h4>
                            <ul>
                                <li>Equipo nuevo: <strong>$1,200,000</strong> + instalación <strong>$80,000</strong>.</li>
                                <li>Capital de trabajo: <strong>$150,000</strong>.</li>
                                <li>Equipo actual: valor en libros <strong>$100,000</strong>; venta <strong>$150,000</strong>.</li>
                                <li>Año 5: valor residual <strong>$180,000</strong>; precio venta <strong>$250,000</strong>.</li>
                            </ul>
                        </div>
                        <div class="statement-card">
                            <h4>Operación</h4>
                            <ul>
                                <li>Ingresos Año 1: <strong>$1,200,000</strong> (+<strong>6%</strong> anual).</li>
                                <li>Costos variables: <strong>50%</strong>.</li>
                                <li>Gastos fijos Año 1: <strong>$280,000</strong> (+<strong>3%</strong> anual).</li>
                            </ul>
                        </div>
                    </div>
                `,
                model: {
                    studyTitle: 'MANUFACTURAS DEL BAJÍO',
                    n: 5,
                    tmarPct: 12,
                    partnerPct: 0,
                    isrPct: 30,
                    recoverWc: true,
                    opMode: 'rates',
                    tableCvPct: 0,
                    isCompare: false,
                    oldAsset: { enabled: true, mode: 'bookvalue', directBv: 100000 },
                    optA: {
                        name: 'Línea Nueva',
                        eqCost: 1200000,
                        instCost: 80000,
                        wcInit: 150000,
                        oldSaleAmt: 150000,
                        oldSalePct: 0,
                        newBvAmt: 180000,
                        newBvPct: 0,
                        newSaleRaw: '250000',
                        rates: { rev1: 1200000, gRev: 6, sav1: 0, cvPct: 50, cvAmt: 0, fc1: 280000, gFc: 3 },
                        tableRows: emptyRows
                    },
                    optB: { name: 'B', eqCost: 0, instCost: 0, wcInit: 0, oldSaleAmt: 0, oldSalePct: 0, newBvAmt: 0, newBvPct: 0, newSaleRaw: '', rates: { rev1: 0, gRev: 0, sav1: 0, cvPct: 0, cvAmt: 0, fc1: 0, gFc: 0 }, tableRows: emptyRows }
                }
            };
        }

        if (caseId === 'manodedios') {
            const pPrices = [400, 410, 420, 430, 440, 450, 460];
            const uPel = [14000, 14000, 16000, 16000, 16000, 15000, 15000];
            const fPel = [1892000, 1880800, 2222400, 2219600, 2216800, 2025000, 2018000];
            const uDieg = [19000, 19000, 19000, 22000, 22000, 22000, 22000];
            const fDieg = [2642000, 2651800, 2661600, 3213200, 3235600, 3258000, 3280400];

            return {
                statementHtml: `
                    <p><strong>La Mano de Dios, S.A.:</strong> Horizonte <strong>7 años</strong> | Costo de capital <strong>18%</strong> | Mínimo socios <strong>28%</strong> | ISR <strong>30%</strong> | Valor en libros actual <strong>$3,800,000</strong>.</p>
                    <div class="statement-grid">
                        <div class="statement-card">
                            <h4>Pelusa</h4>
                            <ul>
                                <li>Costo nuevo: <strong>$9,500,000</strong>; Toma: <strong>$3,500,000</strong>.</li>
                                <li>Desecho Año 7: <strong>$100,000</strong>.</li>
                            </ul>
                        </div>
                        <div class="statement-card">
                            <h4>Dieguito</h4>
                            <ul>
                                <li>Costo nuevo: <strong>$12,200,000</strong>; Toma: <strong>$4,000,000</strong>.</li>
                                <li>Desecho Año 7: <strong>$0</strong>.</li>
                            </ul>
                        </div>
                    </div>
                `,
                model: {
                    studyTitle: 'LA MANO DE DIOS, S.A.',
                    n: 7,
                    tmarPct: 18,
                    partnerPct: 28,
                    isrPct: 30,
                    recoverWc: false,
                    opMode: 'givenflows',
                    tableCvPct: 0,
                    isCompare: true,
                    oldAsset: { enabled: true, mode: 'bookvalue', directBv: 3800000 },
                    optA: {
                        name: 'Pelusa',
                        eqCost: 9500000,
                        instCost: 0,
                        wcInit: 0,
                        oldSaleAmt: 3500000,
                        oldSalePct: 0,
                        newBvAmt: 100000,
                        newBvPct: 0,
                        newSaleRaw: '100000',
                        rates: { rev1: 0, gRev: 0, sav1: 0, cvPct: 0, cvAmt: 0, fc1: 0, gFc: 0 },
                        tableRows: pPrices.map((p, i) => ({ price: p, units: uPel[i], sales: '', savings: '', costs: '', flow: fPel[i] }))
                    },
                    optB: {
                        name: 'Dieguito',
                        eqCost: 12200000,
                        instCost: 0,
                        wcInit: 0,
                        oldSaleAmt: 4000000,
                        oldSalePct: 0,
                        newBvAmt: 0,
                        newBvPct: 0,
                        newSaleRaw: '0',
                        rates: { rev1: 0, gRev: 0, sav1: 0, cvPct: 0, cvAmt: 0, fc1: 0, gFc: 0 },
                        tableRows: pPrices.map((p, i) => ({ price: p, units: uDieg[i], sales: '', savings: '', costs: '', flow: fDieg[i] }))
                    }
                }
            };
        }

        // Caso por defecto: Alfa SA de CV (puros datos crudos del planteamiento)
        const rowsA = [
            { price: '', units: '', sales: 1000000, savings: 550000, costs: 0, flow: '' },
            { price: '', units: '', sales: 1000000, savings: 650000, costs: 0, flow: '' },
            { price: '', units: '', sales: 1000000, savings: 650000, costs: 0, flow: '' },
            { price: '', units: '', sales: 1000000, savings: 650000, costs: 0, flow: '' },
            { price: '', units: '', sales: 1000000, savings: 650000, costs: 0, flow: '' }
        ];
        const rowsB = Array.from({ length: 5 }, () => ({
            price: '', units: '', sales: 1100000, savings: 900000, costs: 0, flow: ''
        }));

        return {
            statementHtml: `
                <p><strong>Alfa S.A. de C.V.:</strong> Equipo actual comprado hace <strong>5 años</strong> en <strong>$3,100,000</strong>, vida útil <strong>10 años</strong>, residual <strong>$250,000</strong> | ISR <strong>48%</strong> | Costo de capital <strong>14%</strong> | Horizonte <strong>5 años</strong>.</p>
                <div class="statement-grid">
                    <div class="statement-card">
                        <h4>Equipos Selectos</h4>
                        <ul>
                            <li>Equipo: <strong>$4,000,000</strong> + instalación <strong>$500,000</strong>; residual <strong>$900,000</strong>.</li>
                            <li>Toma equipo actual: <strong>80%</strong> valor en libros.</li>
                            <li>Año 1: ventas +$1,000,000, ahorros $550,000. Años 2–5: ventas +$1,000,000, ahorros $650,000.</li>
                        </ul>
                    </div>
                    <div class="statement-card">
                        <h4>Máquinas del Bajío</h4>
                        <ul>
                            <li>Equipo instalado: <strong>$6,200,000</strong>; residual <strong>20%</strong>.</li>
                            <li>Toma equipo actual: <strong>$1,500,000</strong>.</li>
                            <li>Ventas +<strong>$1,100,000</strong>; ahorros <strong>$900,000</strong>.</li>
                        </ul>
                    </div>
                </div>
            `,
            model: {
                studyTitle: 'ALFA S.A. DE C.V.',
                n: 5,
                tmarPct: 14,
                partnerPct: 0,
                isrPct: 48,
                recoverWc: true,
                opMode: 'table',
                tableCvPct: 0,
                isCompare: true,
                oldAsset: {
                    enabled: true,
                    mode: 'history',
                    origCost: 3100000,
                    origLife: 10,
                    yearsUsed: 5,
                    origRes: 250000
                },
                optA: {
                    name: 'Equipos Selectos',
                    eqCost: 4000000,
                    instCost: 500000,
                    wcInit: 0,
                    oldSaleAmt: 0,
                    oldSalePct: 80,
                    newBvAmt: 900000,
                    newBvPct: 0,
                    newSaleRaw: '',
                    rates: { rev1: 0, gRev: 0, sav1: 0, cvPct: 0, cvAmt: 0, fc1: 0, gFc: 0 },
                    tableRows: rowsA
                },
                optB: {
                    name: 'Máquinas del Bajío',
                    eqCost: 6200000,
                    instCost: 0,
                    wcInit: 0,
                    oldSaleAmt: 1500000,
                    oldSalePct: 0,
                    newBvAmt: 0,
                    newBvPct: 20,
                    newSaleRaw: '',
                    rates: { rev1: 0, gRev: 0, sav1: 0, cvPct: 0, cvAmt: 0, fc1: 0, gFc: 0 },
                    tableRows: rowsB
                }
            }
        };
    }

    function renderExampleTab() {
        const def = getExampleDefinition(state.activeExampleId);
        dom.exampleStatementBox.innerHTML = def.statementHtml;

        const evaluated = evaluateFullModel(def.model);
        const parts = buildReportParts(evaluated);

        dom.exampleRenderedSolution.innerHTML = `
            <div class="executive-report">
                <div class="exec-banner">
                    <span class="exec-num">01</span>
                    <h2 class="exec-title">${esc(parts.bannerTitle)}</h2>
                </div>
                <p class="exec-subtitle">${esc(parts.bannerSubtitle)}</p>

                <div class="exec-top-grid">
                    <div class="exec-panel">
                        <h3 class="exec-section-heading">INVERSIÓN NETA</h3>
                        <div class="table-scroll"><table class="xl-table xl-report-table">${parts.invTableHtml}</table></div>
                    </div>
                    <div class="exec-panel">
                        <h3 class="exec-section-heading">EVALUACIÓN</h3>
                        <div class="table-scroll"><table class="xl-table xl-report-table">${parts.evalTableHtml}</table></div>
                    </div>
                </div>

                <div class="exec-panel xl-mt">
                    <h3 class="exec-section-heading">FLUJOS DE EFECTIVO</h3>
                    <div class="table-scroll"><table class="xl-table xl-report-table">${parts.flujosTableHtml}</table></div>
                    <p class="exec-footnote">${esc(parts.footnoteText)}</p>
                </div>

                <div class="exec-recommendation ${parts.recRejected ? 'is-rejected' : ''}">
                    <h3 class="rec-heading">${esc(parts.recTitle)}</h3>
                    <p class="rec-body">${esc(parts.recText)}</p>
                </div>

                <div class="breakdown-zone">${parts.breakdownHtml}</div>
            </div>
        `;
    }

    function copyActiveExampleToCalculator() {
        const { model } = getExampleDefinition(state.activeExampleId);
        clearCalculator();

        state.evalMode = model.isCompare ? 'compare' : 'single';
        state.projType = model.oldAsset.enabled ? 'replace' : 'new';
        state.opMode = model.opMode;

        dom.modeSingleBtn.classList.toggle('active', !model.isCompare);
        dom.modeCompareBtn.classList.toggle('active', model.isCompare);
        dom.typeNewBtn.classList.toggle('active', !model.oldAsset.enabled);
        dom.typeReplaceBtn.classList.toggle('active', model.oldAsset.enabled);
        dom.opModeBtns.forEach((b) => b.classList.toggle('active', b.dataset.opmode === model.opMode));

        dom.inStudyTitle.value = model.studyTitle;
        dom.inHorizon.value = String(model.n);
        dom.inTmar.value = String(model.tmarPct);
        dom.inPartnerRate.value = model.partnerPct ? String(model.partnerPct) : '';
        dom.inIsr.value = String(model.isrPct);
        dom.inRecoverWc.checked = model.recoverWc;

        if (model.oldAsset.enabled) {
            dom.inOldMode.value = model.oldAsset.mode;
            if (model.oldAsset.mode === 'history') {
                dom.inOldOrigCost.value = String(model.oldAsset.origCost);
                dom.inOldOrigLife.value = String(model.oldAsset.origLife);
                dom.inOldYearsUsed.value = String(model.oldAsset.yearsUsed);
                dom.inOldOrigRes.value = String(model.oldAsset.origRes);
            } else {
                dom.inOldDirectBv.value = String(model.oldAsset.directBv);
            }
        }

        const fillOpt = (opt, isA) => {
            const set = (elA, elB, val) => {
                (isA ? elA : elB).value = val !== 0 && val !== '' ? String(val) : '';
            };
            (isA ? dom.inNameA : dom.inNameB).value = opt.name;
            (isA ? dom.inTmarA : dom.inTmarB).value = opt.tmarRaw || '';
            set(dom.inEqA, dom.inEqB, opt.eqCost);
            set(dom.inInstA, dom.inInstB, opt.instCost);
            set(dom.inWcA, dom.inWcB, opt.wcInit);
            set(dom.inOldSaleA, dom.inOldSaleB, opt.oldSaleAmt);
            (isA ? dom.inOldBvOptA : dom.inOldBvOptB).value = opt.oldBvRaw || '';
            set(dom.inOldSalePctA, dom.inOldSalePctB, opt.oldSalePct);
            set(dom.inNewBvA, dom.inNewBvB, opt.newBvAmt);
            set(dom.inNewBvPctA, dom.inNewBvPctB, opt.newBvPct);
            (isA ? dom.inNewSaleA : dom.inNewSaleB).value = opt.newSaleRaw;

            set(dom.inRev1A, dom.inRev1B, opt.rates.rev1);
            set(dom.inGRevA, dom.inGRevB, opt.rates.gRev);
            set(dom.inSav1A, dom.inSav1B, opt.rates.sav1);
            set(dom.inCvPctA, dom.inCvPctB, opt.rates.cvPct);
            set(dom.inCvAmtA, dom.inCvAmtB, opt.rates.cvAmt);
            set(dom.inFc1A, dom.inFc1B, opt.rates.fc1);
            set(dom.inGFcA, dom.inGFcB, opt.rates.gFc);

            opt.tableRows.forEach((tr, idx) => {
                if (isA) {
                    state.annualRows[idx].price = tr.price;
                    state.annualRows[idx].unitsA = tr.units;
                    state.annualRows[idx].salesA = tr.sales;
                    state.annualRows[idx].savingsA = tr.savings;
                    state.annualRows[idx].costsA = tr.costs;
                    state.annualRows[idx].flowA = tr.flow;
                } else {
                    state.annualRows[idx].unitsB = tr.units;
                    state.annualRows[idx].salesB = tr.sales;
                    state.annualRows[idx].savingsB = tr.savings;
                    state.annualRows[idx].costsB = tr.costs;
                    state.annualRows[idx].flowB = tr.flow;
                }
            });
        };

        fillOpt(model.optA, true);
        if (model.isCompare) fillOpt(model.optB, false);

        switchSheet('calculator');
        refreshInputSheetLayout();
        runMainCalculation();
    }

    /* ==========================================================================
       Exportador Nativo .XLSX (OpenXML + ZIP sin librerías externas) y PDF
       ========================================================================== */
    const crcTable = (function () {
        const tbl = new Uint32Array(256);
        for (let n = 0; n < 256; n++) {
            let c = n;
            for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
            tbl[n] = c >>> 0;
        }
        return tbl;
    })();

    function crc32(bytes) {
        let crc = 0xffffffff;
        for (let i = 0; i < bytes.length; i++) {
            crc = crcTable[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
        }
        return (crc ^ 0xffffffff) >>> 0;
    }

    function createZipBlob(files) {
        const enc = new TextEncoder();
        const locals = [];
        const centrals = [];
        let offset = 0;

        files.forEach((f) => {
            const nb = enc.encode(f.name);
            const db = enc.encode(f.content);
            const crc = crc32(db);
            const len = db.length;

            const lh = new Uint8Array(30 + nb.length);
            const lv = new DataView(lh.buffer);
            lv.setUint32(0, 0x04034b50, true);
            lv.setUint16(4, 20, true);
            lv.setUint16(6, 0x0800, true);
            lv.setUint16(8, 0, true);
            lv.setUint16(10, 0, true);
            lv.setUint16(12, 0x4821, true);
            lv.setUint32(14, crc, true);
            lv.setUint32(18, len, true);
            lv.setUint32(22, len, true);
            lv.setUint16(26, nb.length, true);
            lv.setUint16(28, 0, true);
            lh.set(nb, 30);

            const ch = new Uint8Array(46 + nb.length);
            const cv = new DataView(ch.buffer);
            cv.setUint32(0, 0x02014b50, true);
            cv.setUint16(4, 20, true);
            cv.setUint16(6, 20, true);
            cv.setUint16(8, 0x0800, true);
            cv.setUint16(10, 0, true);
            cv.setUint16(12, 0, true);
            cv.setUint16(14, 0x4821, true);
            cv.setUint32(16, crc, true);
            cv.setUint32(20, len, true);
            cv.setUint32(24, len, true);
            cv.setUint16(28, nb.length, true);
            cv.setUint32(42, offset, true);
            ch.set(nb, 46);

            locals.push(lh, db);
            centrals.push(ch);
            offset += lh.length + len;
        });

        const cSize = centrals.reduce((s, p) => s + p.length, 0);
        const eocd = new Uint8Array(22);
        const ev = new DataView(eocd.buffer);
        ev.setUint32(0, 0x06054b50, true);
        ev.setUint16(8, files.length, true);
        ev.setUint16(10, files.length, true);
        ev.setUint32(12, cSize, true);
        ev.setUint32(16, offset, true);

        return new Blob([...locals, ...centrals, eocd], {
            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        });
    }

    function colName(idx) {
        let n = idx + 1;
        let s = '';
        while (n > 0) {
            s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
            n = Math.floor((n - 1) / 26);
        }
        return s;
    }

    function buildWorksheetXml(aoa, widths) {
        const cols = widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('');
        const rows = aoa
            .map((row, rIdx) => {
                if (!row || !row.length) return '';
                const rNum = rIdx + 1;
                const cells = row
                    .map((c, cIdx) => {
                        if (c === null || c === undefined) return '';
                        const ref = `${colName(cIdx)}${rNum}`;
                        const sAttr = c.s !== undefined ? ` s="${c.s}"` : '';
                        if (c.t === 'n' && Number.isFinite(c.v)) {
                            return `<c r="${ref}"${sAttr}><v>${c.v}</v></c>`;
                        }
                        return `<c r="${ref}"${sAttr} t="inlineStr"><is><t>${esc(c.v)}</t></is></c>`;
                    })
                    .join('');
                return `<row r="${rNum}">${cells}</row>`;
            })
            .filter(Boolean)
            .join('');

        return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols>${cols}</cols><sheetData>${rows}</sheetData></worksheet>`;
    }

    function exportToXlsx() {
        if (!state.hasCalculated || !state.lastResult) return;
        const { common, resA, resB } = state.lastResult;
        const isComp = common.isCompare && resB;

        const cStr = (v, s = 4) => ({ v, t: 's', s });
        const cNum = (v, s = 5) => ({ v: Number.isFinite(v) ? Number(v.toFixed(6)) : 0, t: 'n', s });

        const s1 = [];
        s1.push([cStr(dom.outBannerTitle.textContent, 1)]);
        s1.push([cStr(dom.outBannerSubtitle.textContent, 0)]);
        s1.push([]);
        s1.push([cStr('INVERSIÓN NETA', 2), cStr(resA.name, 3), ...(isComp ? [cStr(resB.name, 3)] : [])]);
        s1.push([cStr('Costo nuevo'), cNum(resA.inv.grossNewOutlay, 5), ...(isComp ? [cNum(resB.inv.grossNewOutlay, 5)] : [])]);
        s1.push([cStr('Venta / Toma'), cNum(-resA.oldSalePrice, 5), ...(isComp ? [cNum(-resB.oldSalePrice, 5)] : [])]);
        s1.push([cStr('Efecto ISR'), cNum(resA.inv.isrCashEffect, 5), ...(isComp ? [cNum(resB.inv.isrCashEffect, 5)] : [])]);
        s1.push([cStr('INV. NETA', 9), cNum(resA.inv.netInvestment, 10), ...(isComp ? [cNum(resB.inv.netInvestment, 10)] : [])]);
        s1.push([]);

        s1.push([cStr('EVALUACIÓN', 2), cStr(resA.name, 3), ...(isComp ? [cStr(resB.name, 3)] : [])]);
        s1.push([cStr(`VPN (${common.tmarPct}%)`, 9), cNum(resA.metrics.van, 10), ...(isComp ? [cNum(resB.metrics.van, 10)] : [])]);
        s1.push([cStr('TIR'), resA.metrics.irr.valid ? cNum(resA.metrics.irr.rate, 6) : cStr('N/A'), ...(isComp ? [resB.metrics.irr.valid ? cNum(resB.metrics.irr.rate, 6) : cStr('N/A')] : [])]);
        s1.push([cStr('PI'), resA.metrics.pi !== null ? cNum(resA.metrics.pi, 8) : cStr('—'), ...(isComp ? [resB.metrics.pi !== null ? cNum(resB.metrics.pi, 8) : cStr('—')] : [])]);
        s1.push([cStr('Recuperación Simple (años)'), Number.isFinite(resA.metrics.paybackSimple) ? cNum(resA.metrics.paybackSimple, 8) : cStr('No recupera'), ...(isComp ? [Number.isFinite(resB.metrics.paybackSimple) ? cNum(resB.metrics.paybackSimple, 8) : cStr('No recupera')] : [])]);
        s1.push([]);

        s1.push([cStr('Año', 2), cStr(`Flujo Operativo ${resA.name}`, 3), cStr(`Flujo Total ${resA.name}`, 3), ...(isComp ? [cStr(`Flujo Operativo ${resB.name}`, 3), cStr(`Flujo Total ${resB.name}`, 3)] : [])]);
        for (let i = 0; i < common.n; i++) {
            s1.push([
                cNum(i + 1, 8),
                cNum(resA.statementRows[i].opFlow, 5),
                cNum(resA.timeline.projectFlows[i + 1], 5),
                ...(isComp ? [cNum(resB.statementRows[i].opFlow, 5), cNum(resB.timeline.projectFlows[i + 1], 5)] : [])
            ]);
        }
        s1.push([]);
        s1.push([cStr(dom.outRecTitle.textContent, 9), cStr(dom.outRecText.textContent, 4)]);

        const s2 = [];
        (isComp ? [resA, resB] : [resA]).forEach((res) => {
            s2.push([cStr(`DESGLOSE DE DESCUENTO — ${res.name}`, 1)]);
            s2.push([cStr('Periodo', 2), cStr('Flujo Nominal', 3), cStr('Factor', 3), cStr('Valor Presente', 3), cStr('Acumulado Simple', 3), cStr('Acumulado Descontado', 3)]);
            for (let t = 0; t <= res.n; t++) {
                s2.push([
                    cStr(`Año ${t}`),
                    cNum(res.timeline.projectFlows[t], 5),
                    cNum(res.timeline.factors[t], 7),
                    cNum(res.timeline.pvs[t], 5),
                    cNum(res.timeline.cumNom[t], 5),
                    cNum(res.timeline.cumPv[t], 5)
                ]);
            }
            s2.push([cStr('VAN', 9), cNum(res.timeline.cumNom[res.n], 10), cStr('VP (1..N)', 9), cNum(res.timeline.sumPvFuture, 10), cStr('VAN', 9), cNum(res.metrics.van, 10)]);
            s2.push([]);
        });

        const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="4">
    <numFmt numFmtId="164" formatCode="$#,##0.00;-$#,##0.00;&quot;$0.00&quot;"/>
    <numFmt numFmtId="165" formatCode="0.00%"/>
    <numFmt numFmtId="166" formatCode="0.00000"/>
    <numFmt numFmtId="167" formatCode="#,##0.##"/>
</numFmts>
<fonts count="4">
    <font><sz val="11"/><color rgb="FF201F1E"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF0F3D23"/><name val="Calibri"/></font>
    <font><b/><sz val="13"/><color rgb="FF107C41"/><name val="Calibri"/></font>
</fonts>
<fills count="4">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF185C37"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE6F2EC"/></patternFill></fill>
</fills>
<borders count="3">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border><left style="thin"><color rgb="FFD4D4D4"/></left><right style="thin"><color rgb="FFD4D4D4"/></right><top style="thin"><color rgb="FFD4D4D4"/></top><bottom style="thin"><color rgb="FFD4D4D4"/></bottom><diagonal/></border>
    <border><left style="thin"><color rgb="FF107C41"/></left><right style="thin"><color rgb="FF107C41"/></right><top style="medium"><color rgb="FF107C41"/></top><bottom style="medium"><color rgb="FF107C41"/></bottom><diagonal/></border>
</borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="11">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
    <xf numFmtId="165" fontId="2" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1"/>
    <xf numFmtId="166" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
    <xf numFmtId="167" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="164" fontId="2" fillId="3" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`;

        const blob = createZipBlob([
            {
                name: '[Content_Types].xml',
                content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`
            },
            {
                name: '_rels/.rels',
                content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`
            },
            {
                name: 'xl/workbook.xml',
                content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Resumen Ejecutivo" sheetId="1" r:id="rId1"/><sheet name="Desglose VAN y TIR" sheetId="2" r:id="rId2"/></sheets></workbook>`
            },
            {
                name: 'xl/_rels/workbook.xml.rels',
                content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`
            },
            { name: 'xl/styles.xml', content: stylesXml },
            { name: 'xl/worksheets/sheet1.xml', content: buildWorksheetXml(s1, [34, 22, 22, 22, 22]) },
            { name: 'xl/worksheets/sheet2.xml', content: buildWorksheetXml(s2, [28, 20, 18, 22, 20, 22]) }
        ]);

        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = 'Evaluacion_Financiera.xlsx';
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        setTimeout(() => URL.revokeObjectURL(url), 1500);
    }

    /* ==========================================================================
       Cambio de Pestañas del Libro (Calculadora Limpia vs Ejemplo) y Eventos
       ========================================================================== */
    function switchSheet(sheetName) {
        state.activeSheet = sheetName;
        const isCalc = sheetName === 'calculator';

        dom.tabBtnCalc.classList.toggle('active', isCalc);
        dom.tabBtnExample.classList.toggle('active', !isCalc);
        dom.footTabCalc.classList.toggle('active', isCalc);
        dom.footTabExample.classList.toggle('active', !isCalc);

        dom.sheetCalculator.classList.toggle('hidden', !isCalc);
        dom.sheetExample.classList.toggle('hidden', isCalc);
        dom.calculatorToolbar.classList.toggle('hidden', !isCalc);

        if (!isCalc) {
            renderExampleTab();
            dom.statusBarSummary.textContent = 'Ejemplo';
        } else {
            dom.statusBarSummary.textContent = state.hasCalculated
                ? 'Calculado'
                : 'Listo';
        }
    }

    function clearCalculator() {
        document.querySelectorAll('#input-sheet-section input:not([type="checkbox"])').forEach((inp) => {
            inp.value = '';
        });
        dom.inRecoverWc.checked = true;
        dom.inOldMode.value = 'history';
        dom.inInterp1.value = '';
        dom.inInterp2.value = '';

        for (let i = 0; i < MAX_HORIZON; i++) {
            state.annualRows[i] = createEmptyAnnualRow();
        }

        state.hasCalculated = false;
        state.lastResult = null;
        dom.validationAlert.classList.add('hidden');
        dom.resultsSection.classList.add('hidden');
        [dom.btnExportXlsxTop, dom.btnExportPdfTop].forEach((b) => {
            b.classList.add('hidden');
            b.disabled = true;
        });

        refreshInputSheetLayout();
        dom.statusBarSummary.textContent = 'Listo';
    }

    function bindEvents() {
        // Pestañas superiores e inferiores (Hoja 1 vs Hoja 2)
        [dom.tabBtnCalc, dom.tabBtnExample, dom.footTabCalc, dom.footTabExample].forEach((btn) => {
            btn.addEventListener('click', () => switchSheet(btn.dataset.sheet));
        });

        // Controles de la barra de herramientas
        [dom.modeSingleBtn, dom.modeCompareBtn].forEach((btn) => {
            btn.addEventListener('click', () => {
                state.evalMode = btn.dataset.evalmode;
                dom.modeSingleBtn.classList.toggle('active', state.evalMode === 'single');
                dom.modeCompareBtn.classList.toggle('active', state.evalMode === 'compare');
                refreshInputSheetLayout();
            });
        });

        [dom.typeNewBtn, dom.typeReplaceBtn].forEach((btn) => {
            btn.addEventListener('click', () => {
                state.projType = btn.dataset.projtype;
                dom.typeNewBtn.classList.toggle('active', state.projType === 'new');
                dom.typeReplaceBtn.classList.toggle('active', state.projType === 'replace');
                refreshInputSheetLayout();
            });
        });

        dom.opModeBtns.forEach((btn) => {
            btn.addEventListener('click', () => {
                state.opMode = btn.dataset.opmode;
                dom.opModeBtns.forEach((b) => b.classList.toggle('active', b === btn));
                refreshInputSheetLayout();
            });
        });

        dom.inOldMode.addEventListener('change', refreshInputSheetLayout);
        dom.inHorizon.addEventListener('input', refreshInputSheetLayout);
        dom.inNameA.addEventListener('input', refreshInputSheetLayout);
        dom.inNameB.addEventListener('input', refreshInputSheetLayout);

        // Tabla anual
        dom.annualTbody.addEventListener('input', (e) => {
            const t = e.target;
            if (!t.classList.contains('js-ann')) return;
            const idx = parseInt(t.dataset.idx, 10);
            const key = t.dataset.key;
            if (Number.isFinite(idx) && idx >= 0 && idx < MAX_HORIZON && key) {
                state.annualRows[idx][key] = t.value;
            }
        });

        dom.btnCopyRow1.addEventListener('click', () => {
            const n = getHorizon();
            const first = state.annualRows[0];
            for (let i = 1; i < n; i++) state.annualRows[i] = { ...first };
            refreshInputSheetLayout();
        });

        // Barra fx
        document.addEventListener('focusin', (e) => {
            const el = e.target;
            if (el && el.classList && el.classList.contains('xl-input')) {
                dom.activeCellRef.textContent = el.dataset.ref || 'CELDA';
                dom.formulaBarText.textContent = el.value !== '' ? el.value : (el.placeholder || '');
            }
        });

        // Botones de cálculo, limpieza y exportación
        dom.btnCalculateTop.addEventListener('click', runMainCalculation);
        dom.btnCalculateMain.addEventListener('click', runMainCalculation);
        dom.btnClear.addEventListener('click', clearCalculator);

        dom.btnExportXlsxTop.addEventListener('click', exportToXlsx);
        dom.btnExportXlsxRes.addEventListener('click', exportToXlsx);
        dom.btnExportPdfTop.addEventListener('click', () => state.hasCalculated && window.print());
        dom.btnExportPdfRes.addEventListener('click', () => state.hasCalculated && window.print());

        dom.inInterp1.addEventListener('input', renderInterpolation);
        dom.inInterp2.addEventListener('input', renderInterpolation);

        // Pestaña de Ejemplo
        dom.exCaseBtns.forEach((btn) => {
            btn.addEventListener('click', () => {
                state.activeExampleId = btn.dataset.excase;
                dom.exCaseBtns.forEach((b) => b.classList.toggle('active', b === btn));
                renderExampleTab();
            });
        });

        dom.btnLoadIntoCalc.addEventListener('click', copyActiveExampleToCalculator);
    }

    function init() {
        bindEvents();
        refreshInputSheetLayout();
    }

    init();
})();
