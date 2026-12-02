/**
 * Evaluacion_Financiera.xlsx — Lógica Financiera, Manipulación del DOM y Exportador Nativo .XLSX / PDF
 * Inicia completamente en blanco sin ejercicios precargados.
 */

(function () {
    'use strict';

    const DEFAULT_VISIBLE_ROWS = 5;
    const MIN_HORIZON = 1;
    const MAX_HORIZON = 15;

    /* ==========================================================================
       Estado Central (Inicia 100% vacío)
       ========================================================================== */
    const state = {
        evalMode: 'single', // 'single' | 'compare'
        flowMode: 'direct', // 'direct' | 'statement' | 'growth'
        hasCalculated: false,
        lastResult: null,
        annualRows: Array.from({ length: MAX_HORIZON }, () => ({
            price: '',
            unitsA: '',
            flowA: '',
            unitsB: '',
            flowB: '',
            revA: '',
            vcA: '',
            fcA: '',
            revB: '',
            vcB: '',
            fcB: ''
        }))
    };

    /* ==========================================================================
       Referencias del DOM
       ========================================================================== */
    const dom = {
        modeSingleBtn: document.getElementById('mode-single'),
        modeCompareBtn: document.getElementById('mode-compare'),
        flowModeBtns: document.querySelectorAll('[data-flowmode]'),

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

        inStudyTitle: document.getElementById('in-study-title'),
        inStudyType: document.getElementById('in-study-type'),
        inHorizon: document.getElementById('in-horizon'),
        inTmar: document.getElementById('in-tmar'),
        inPartnerRate: document.getElementById('in-partner-rate'),
        inIsr: document.getElementById('in-isr'),

        colOptBElements: document.querySelectorAll('.col-opt-b'),

        inNameA: document.getElementById('in-name-a'),
        inNameB: document.getElementById('in-name-b'),
        inEqA: document.getElementById('in-eq-a'),
        inEqB: document.getElementById('in-eq-b'),
        inInstA: document.getElementById('in-inst-a'),
        inInstB: document.getElementById('in-inst-b'),
        inWcA: document.getElementById('in-wc-a'),
        inWcB: document.getElementById('in-wc-b'),
        inOldSaleA: document.getElementById('in-oldsale-a'),
        inOldSaleB: document.getElementById('in-oldsale-b'),
        inOldBvA: document.getElementById('in-oldbv-a'),
        inOldBvB: document.getElementById('in-oldbv-b'),
        inOldDepA: document.getElementById('in-olddep-a'),
        inOldDepB: document.getElementById('in-olddep-b'),
        inNewBvA: document.getElementById('in-newbv-a'),
        inNewBvB: document.getElementById('in-newbv-b'),
        inNewSaleA: document.getElementById('in-newsale-a'),
        inNewSaleB: document.getElementById('in-newsale-b'),
        inWcRecA: document.getElementById('in-wcrec-a'),
        inWcRecB: document.getElementById('in-wcrec-b'),
        inOldResA: document.getElementById('in-oldres-a'),
        inOldResB: document.getElementById('in-oldres-b'),

        growthInputsPanel: document.getElementById('growth-inputs-panel'),
        inRev1A: document.getElementById('in-rev1-a'),
        inRev1B: document.getElementById('in-rev1-b'),
        inGRevA: document.getElementById('in-g-rev-a'),
        inGRevB: document.getElementById('in-g-rev-b'),
        inCvPctA: document.getElementById('in-cvpct-a'),
        inCvPctB: document.getElementById('in-cvpct-b'),
        inFc1A: document.getElementById('in-fc1-a'),
        inFc1B: document.getElementById('in-fc1-b'),
        inGFcA: document.getElementById('in-g-fc-a'),
        inGFcB: document.getElementById('in-g-fc-b'),

        annualInputsPanel: document.getElementById('annual-inputs-panel'),
        annualBlockTitle: document.getElementById('annual-block-title'),
        btnCopyRow1: document.getElementById('btn-copy-row1'),
        annualThead: document.getElementById('annual-thead'),
        annualTbody: document.getElementById('annual-tbody'),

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
        outInterpolation: document.getElementById('out-interpolation')
    };

    /* ==========================================================================
       Utilidades de Formato y Lectura Segura
       ========================================================================== */
    const currencyFmt = new Intl.NumberFormat('en-US', {
        minimumFractionDigits: 2,
        maximumFractionDigits: 2
    });

    const intFmt = new Intl.NumberFormat('en-US', {
        minimumFractionDigits: 0,
        maximumFractionDigits: 2
    });

    function toNum(raw) {
        if (raw === '' || raw === null || raw === undefined) {
            return 0;
        }
        const n = Number(raw);
        return Number.isFinite(n) ? n : 0;
    }

    function fmtMoney(val) {
        if (!Number.isFinite(val)) {
            return '$0.00';
        }
        const clean = Math.abs(val) < 0.00005 ? 0 : val;
        const sign = clean < 0 ? '-' : '';
        return `${sign}$${currencyFmt.format(Math.abs(clean))}`;
    }

    function fmtSignedMoney(val) {
        if (!Number.isFinite(val) || Math.abs(val) < 0.00005) {
            return '$0.00';
        }
        const sign = val > 0 ? '+' : '-';
        return `${sign}$${currencyFmt.format(Math.abs(val))}`;
    }

    function fmtQty(val) {
        if (val === '' || val === null || val === undefined) {
            return '—';
        }
        const n = Number(val);
        return Number.isFinite(n) ? intFmt.format(n) : '—';
    }

    function fmtPct(val, dec = 2) {
        if (!Number.isFinite(val)) {
            return '—';
        }
        return `${val.toFixed(dec)}%`;
    }

    function esc(str) {
        return String(str || '')
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;');
    }

    function getActiveHorizon() {
        const raw = dom.inHorizon.value.trim();
        if (raw === '') {
            return DEFAULT_VISIBLE_ROWS;
        }
        const parsed = Math.round(Number(raw));
        if (!Number.isFinite(parsed)) {
            return DEFAULT_VISIBLE_ROWS;
        }
        return Math.min(MAX_HORIZON, Math.max(MIN_HORIZON, parsed));
    }

    /* ==========================================================================
       Renderizado de la Tabla Anual de Captura
       ========================================================================== */
    function renderAnnualCaptureTable() {
        const n = getActiveHorizon();
        const isComp = state.evalMode === 'compare';
        const fMode = state.flowMode;

        dom.colOptBElements.forEach((el) => {
            el.classList.toggle('hidden', !isComp);
        });

        dom.growthInputsPanel.classList.toggle('hidden', fMode !== 'growth');
        dom.annualInputsPanel.classList.toggle('hidden', fMode === 'growth');

        if (fMode === 'growth') {
            return;
        }

        const nameA = dom.inNameA.value.trim() || 'Opción A';
        const nameB = dom.inNameB.value.trim() || 'Opción B';

        if (fMode === 'direct') {
            dom.annualBlockTitle.textContent = `3. CAPTURA DE FLUJOS ANUALES (AÑO 1 A AÑO ${n})`;
            dom.annualThead.innerHTML = isComp
                ? `
                    <tr>
                        <th class="col-rownum">#</th>
                        <th>Año</th>
                        <th>Precio Unit. ($, opc.)</th>
                        <th>Unid. ${esc(nameA)} (opc.)</th>
                        <th>Flujo ${esc(nameA)} ($)</th>
                        <th>Unid. ${esc(nameB)} (opc.)</th>
                        <th>Flujo ${esc(nameB)} ($)</th>
                    </tr>
                `
                : `
                    <tr>
                        <th class="col-rownum">#</th>
                        <th>Año</th>
                        <th>Precio Unit. ($, opc.)</th>
                        <th>Unidades (opc.)</th>
                        <th>Flujo de Efectivo Neto ($)</th>
                    </tr>
                `;

            const rowsHtml = [];
            for (let i = 0; i < n; i++) {
                const r = state.annualRows[i];
                const rowIdx = 18 + i;
                rowsHtml.push(`
                    <tr>
                        <td class="col-rownum">${rowIdx}</td>
                        <td style="text-align:center;font-weight:600;">${i + 1}</td>
                        <td class="cell-editable">
                            <input type="number" step="0.01" class="xl-input js-annual-in" data-idx="${i}" data-key="price" value="${esc(r.price)}" placeholder="0.00">
                        </td>
                        <td class="cell-editable">
                            <input type="number" step="1" class="xl-input js-annual-in" data-idx="${i}" data-key="unitsA" value="${esc(r.unitsA)}" placeholder="0">
                        </td>
                        <td class="cell-editable">
                            <input type="number" step="0.01" class="xl-input js-annual-in" data-idx="${i}" data-key="flowA" value="${esc(r.flowA)}" placeholder="0.00">
                        </td>
                        ${
                            isComp
                                ? `
                            <td class="cell-editable">
                                <input type="number" step="1" class="xl-input js-annual-in" data-idx="${i}" data-key="unitsB" value="${esc(r.unitsB)}" placeholder="0">
                            </td>
                            <td class="cell-editable">
                                <input type="number" step="0.01" class="xl-input js-annual-in" data-idx="${i}" data-key="flowB" value="${esc(r.flowB)}" placeholder="0.00">
                            </td>`
                                : ''
                        }
                    </tr>
                `);
            }
            dom.annualTbody.innerHTML = rowsHtml.join('');
        } else if (fMode === 'statement') {
            dom.annualBlockTitle.textContent = `3. INGRESOS Y COSTOS OPERATIVOS POR AÑO (LA DEPRECIACIÓN E ISR SE CALCULAN AUTOMÁTICAMENTE)`;
            dom.annualThead.innerHTML = isComp
                ? `
                    <tr>
                        <th class="col-rownum">#</th>
                        <th>Año</th>
                        <th>Ingresos/Ahorros ${esc(nameA)}</th>
                        <th>Costos Var. ${esc(nameA)}</th>
                        <th>Gastos Fijos ${esc(nameA)}</th>
                        <th>Ingresos/Ahorros ${esc(nameB)}</th>
                        <th>Costos Var. ${esc(nameB)}</th>
                        <th>Gastos Fijos ${esc(nameB)}</th>
                    </tr>
                `
                : `
                    <tr>
                        <th class="col-rownum">#</th>
                        <th>Año</th>
                        <th>Ingresos / Ahorros Brutos ($)</th>
                        <th>Costos Variables ($)</th>
                        <th>Gastos Fijos de Operación ($)</th>
                    </tr>
                `;

            const rowsHtml = [];
            for (let i = 0; i < n; i++) {
                const r = state.annualRows[i];
                const rowIdx = 18 + i;
                rowsHtml.push(`
                    <tr>
                        <td class="col-rownum">${rowIdx}</td>
                        <td style="text-align:center;font-weight:600;">${i + 1}</td>
                        <td class="cell-editable"><input type="number" step="0.01" class="xl-input js-annual-in" data-idx="${i}" data-key="revA" value="${esc(r.revA)}" placeholder="0.00"></td>
                        <td class="cell-editable"><input type="number" step="0.01" class="xl-input js-annual-in" data-idx="${i}" data-key="vcA" value="${esc(r.vcA)}" placeholder="0.00"></td>
                        <td class="cell-editable"><input type="number" step="0.01" class="xl-input js-annual-in" data-idx="${i}" data-key="fcA" value="${esc(r.fcA)}" placeholder="0.00"></td>
                        ${
                            isComp
                                ? `
                            <td class="cell-editable"><input type="number" step="0.01" class="xl-input js-annual-in" data-idx="${i}" data-key="revB" value="${esc(r.revB)}" placeholder="0.00"></td>
                            <td class="cell-editable"><input type="number" step="0.01" class="xl-input js-annual-in" data-idx="${i}" data-key="vcB" value="${esc(r.vcB)}" placeholder="0.00"></td>
                            <td class="cell-editable"><input type="number" step="0.01" class="xl-input js-annual-in" data-idx="${i}" data-key="fcB" value="${esc(r.fcB)}" placeholder="0.00"></td>`
                                : ''
                        }
                    </tr>
                `);
            }
            dom.annualTbody.innerHTML = rowsHtml.join('');
        }
    }

    /* ==========================================================================
       Motor Matemático: VAN, TIR (Newton-Raphson + Bisección), PI y Recuperación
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
            if (Math.abs(flows[i]) > 1e-8) {
                signs.push(flows[i] > 0 ? 1 : -1);
            }
        }
        if (signs.length === 0) {
            return { valid: false, reason: 'Sin flujos' };
        }
        if (!signs.includes(1) || !signs.includes(-1)) {
            return { valid: false, reason: 'Sin cambio de signo' };
        }

        const scale = Math.max(1, ...flows.map((v) => Math.abs(v)));
        const fTol = 1e-7 * scale;
        const rTol = 1e-9;

        // 1. Newton-Raphson
        const seeds = [Math.min(Math.max(guess, -0.85), 3.0), 0.1, 0.0];
        for (let s = 0; s < seeds.length; s++) {
            let r = seeds[s];
            for (let iter = 0; iter < 100; iter++) {
                const f = npv(r, flows);
                if (!Number.isFinite(f)) break;
                if (Math.abs(f) <= fTol) {
                    return { valid: true, rate: r, method: 'Newton-Raphson' };
                }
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

        // 2. Respaldo de Bisección
        const grid = [-0.995, -0.98, -0.95];
        for (let g = -0.9; g <= 2.5; g += 0.02) {
            grid.push(Number(g.toFixed(6)));
        }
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
            brackets.sort(
                (a, b) =>
                    Math.abs((a[0] + a[1]) / 2 - guess) -
                    Math.abs((b[0] + b[1]) / 2 - guess)
            );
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
                const frac = flows[t] > 0 ? Math.abs(prev) / flows[t] : 0;
                return (t - 1) + frac;
            }
        }
        return Infinity;
    }

    /* ==========================================================================
       Construcción y Cálculo de una Alternativa (A o B)
       ========================================================================== */
    function readOptionInputs(suffix, common) {
        const isA = suffix === 'A';
        return {
            name: (isA ? dom.inNameA.value : dom.inNameB.value).trim() || `Opción ${suffix}`,
            eqCost: toNum(isA ? dom.inEqA.value : dom.inEqB.value),
            instCost: toNum(isA ? dom.inInstA.value : dom.inInstB.value),
            wcInit: toNum(isA ? dom.inWcA.value : dom.inWcB.value),
            oldSale: toNum(isA ? dom.inOldSaleA.value : dom.inOldSaleB.value),
            oldBv: toNum(isA ? dom.inOldBvA.value : dom.inOldBvB.value),
            oldDep: toNum(isA ? dom.inOldDepA.value : dom.inOldDepB.value),
            newBvEnd: toNum(isA ? dom.inNewBvA.value : dom.inNewBvB.value),
            newSaleEnd: toNum(isA ? dom.inNewSaleA.value : dom.inNewSaleB.value),
            wcRec: toNum(isA ? dom.inWcRecA.value : dom.inWcRecB.value),
            oldResEnd: toNum(isA ? dom.inOldResA.value : dom.inOldResB.value),
            growth: {
                rev1: toNum(isA ? dom.inRev1A.value : dom.inRev1B.value),
                gRev: toNum(isA ? dom.inGRevA.value : dom.inGRevB.value),
                cvPct: toNum(isA ? dom.inCvPctA.value : dom.inCvPctB.value),
                fc1: toNum(isA ? dom.inFc1A.value : dom.inFc1B.value),
                gFc: toNum(isA ? dom.inGFcA.value : dom.inGFcB.value)
            },
            common
        };
    }

    function computeOption(opt, suffix) {
        const { n, k, tmarPct, isrPct, isrDec, partnerPct, flowMode } = opt.common;
        const isA = suffix === 'A';

        // 1. Inversión Neta (Año 0)
        const totalAssetCost = opt.eqCost + opt.instCost;
        const grossNewOutlay = totalAssetCost + opt.wcInit; // "Costo nuevo" total desembolsado
        const oldGainLoss = opt.oldSale - opt.oldBv;
        const oldIsrTax = oldGainLoss * isrDec; // >0 impuesto a pagar; <0 ahorro fiscal
        // Efecto ISR expresado a favor (+) si es ahorro fiscal o en contra (-) si es impuesto pagado:
        const isrCashEffect = -oldIsrTax;
        const oldNetProceeds = opt.oldSale - oldIsrTax;
        const netInvestment = grossNewOutlay - oldNetProceeds;

        // 2. Depreciación anual en línea recta
        const depBase = totalAssetCost - opt.newBvEnd;
        const newAnnualDep = n > 0 ? depBase / n : 0;
        const applicableDep = newAnnualDep - opt.oldDep;

        // 3. Flujo Terminal (Año N)
        const termGainLoss = opt.newSaleEnd - opt.newBvEnd;
        const termIsrTax = termGainLoss * isrDec;
        const termNetSale = opt.newSaleEnd - termIsrTax;
        const terminalFlow = opt.wcRec + termNetSale - opt.oldResEnd;

        // 4. Flujos Operativos por Periodo (1..N)
        const statementRows = [];
        const prices = [];
        const units = [];

        for (let i = 0; i < n; i++) {
            const rowIn = state.annualRows[i];
            prices.push(rowIn.price);
            units.push(isA ? rowIn.unitsA : rowIn.unitsB);

            if (flowMode === 'direct') {
                const rawFlow = isA ? rowIn.flowA : rowIn.flowB;
                const rawUnits = isA ? rowIn.unitsA : rowIn.unitsB;
                let opFlow = 0;
                let rev = 0;
                let uaii = 0;
                let isr = 0;
                let netInc = 0;

                if (String(rawFlow).trim() !== '') {
                    opFlow = toNum(rawFlow);
                } else if (String(rowIn.price).trim() !== '' && String(rawUnits).trim() !== '') {
                    rev = toNum(rowIn.price) * toNum(rawUnits);
                    uaii = rev - applicableDep;
                    isr = uaii * isrDec;
                    netInc = uaii - isr;
                    opFlow = netInc + applicableDep;
                }

                statementRows.push({
                    year: i + 1,
                    rev,
                    vc: 0,
                    fc: 0,
                    dep: applicableDep,
                    uaii,
                    isr,
                    netInc,
                    opFlow
                });
            } else if (flowMode === 'statement') {
                const rev = toNum(isA ? rowIn.revA : rowIn.revB);
                const vc = toNum(isA ? rowIn.vcA : rowIn.vcB);
                const fc = toNum(isA ? rowIn.fcA : rowIn.fcB);
                const dep = applicableDep;
                const uaii = rev - vc - fc - dep;
                const isr = uaii * isrDec;
                const netInc = uaii - isr;
                const opFlow = netInc + dep;
                statementRows.push({ year: i + 1, rev, vc, fc, dep, uaii, isr, netInc, opFlow });
            } else {
                const rev = opt.growth.rev1 * Math.pow(1 + opt.growth.gRev / 100, i);
                const vc = rev * (opt.growth.cvPct / 100);
                const fc = opt.growth.fc1 * Math.pow(1 + opt.growth.gFc / 100, i);
                const dep = applicableDep;
                const uaii = rev - vc - fc - dep;
                const isr = uaii * isrDec;
                const netInc = uaii - isr;
                const opFlow = netInc + dep;
                statementRows.push({ year: i + 1, rev, vc, fc, dep, uaii, isr, netInc, opFlow });
            }
        }

        // 5. Serie Completa del Proyecto (Año 0 a Año N)
        const projectFlows = [-netInvestment];
        for (let i = 0; i < n; i++) {
            const extra = i === n - 1 ? terminalFlow : 0;
            projectFlows.push(statementRows[i].opFlow + extra);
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
        const pi = netInvestment > 1e-7 ? sumPvFuture / netInvestment : null;
        const paybackSimple = solvePayback(projectFlows);
        const paybackDisc = solvePayback(pvs);

        const irrPct = irr.valid ? irr.rate * 100 : null;
        const meetsTmar = van > 0.005;
        const meetsPartner =
            partnerPct <= 0 || (irrPct !== null && irrPct >= partnerPct - 1e-6);
        const isAccepted = meetsTmar && meetsPartner;

        return {
            opt,
            n,
            tmarPct,
            isrPct,
            partnerPct,
            prices,
            units,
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
                applicableDep
            },
            term: {
                termGainLoss,
                termIsrTax,
                termNetSale,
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

    /* ==========================================================================
       Ejecución del Cálculo y Renderizado de Resultados Completos
       ========================================================================== */
    function runCalculation() {
        const n = getActiveHorizon();
        const tmarPct = toNum(dom.inTmar.value);
        const partnerPct = toNum(dom.inPartnerRate.value);
        const isrPct = Math.min(100, Math.max(0, toNum(dom.inIsr.value)));

        if (tmarPct <= -100) {
            showAlert('La tasa de costo de capital / TMAR debe ser mayor a -100%.');
            return;
        }

        const common = {
            studyTitle: dom.inStudyTitle.value.trim() || 'EVALUACIÓN DE PROYECTO',
            studyType: dom.inStudyType.value,
            n,
            tmarPct,
            k: tmarPct / 100,
            partnerPct,
            isrPct,
            isrDec: isrPct / 100,
            flowMode: state.flowMode,
            isCompare: state.evalMode === 'compare'
        };

        const resA = computeOption(readOptionInputs('A', common), 'A');
        const resB = common.isCompare ? computeOption(readOptionInputs('B', common), 'B') : null;

        const hasDataA = resA.timeline.projectFlows.some((v) => Math.abs(v) > 1e-7);
        const hasDataB = resB ? resB.timeline.projectFlows.some((v) => Math.abs(v) > 1e-7) : false;

        if (!hasDataA && !hasDataB) {
            showAlert('Ingresa al menos la inversión inicial y los flujos de efectivo antes de calcular.');
            return;
        }

        hideAlert();
        state.hasCalculated = true;
        state.lastResult = { common, resA, resB };

        // Habilitar y mostrar vista de resultados + botones de exportación PDF y .XLSX
        dom.resultsSection.classList.remove('hidden');
        [dom.btnExportXlsxTop, dom.btnExportPdfTop].forEach((btn) => {
            btn.classList.remove('hidden');
            btn.disabled = false;
        });

        // Inicializar tasas sugeridas de interpolación si están vacías
        if (dom.inInterp1.value.trim() === '') {
            dom.inInterp1.value = String(tmarPct || 10);
        }
        if (dom.inInterp2.value.trim() === '') {
            const suggested2 = resA.metrics.irrPct
                ? Math.ceil(resA.metrics.irrPct + 2)
                : (tmarPct || 10) + 6;
            dom.inInterp2.value = String(suggested2);
        }

        renderExecutiveReport(state.lastResult);
        renderDetailedBreakdowns(state.lastResult);
        renderInterpolationCheck();

        dom.statusBarSummary.textContent = `Calculado · VAN ${resA.opt.name}: ${fmtMoney(resA.metrics.van)}`;
        dom.resultsSection.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }

    function showAlert(msg) {
        dom.validationAlert.textContent = msg;
        dom.validationAlert.classList.remove('hidden');
    }

    function hideAlert() {
        dom.validationAlert.textContent = '';
        dom.validationAlert.classList.add('hidden');
    }

    function fmtPaybackYears(pb) {
        if (pb === null) return '—';
        if (!Number.isFinite(pb)) return 'No recupera';
        return `${pb.toFixed(2)} años`;
    }

    function renderExecutiveReport({ common, resA, resB }) {
        const isComp = common.isCompare && resB;
        const headerSuffix = isComp
            ? `${resA.opt.name} vs. ${resB.opt.name}`
            : resA.opt.name;
        dom.outBannerTitle.textContent = `${common.studyTitle} — ${headerSuffix}`;

        const subParts = [
            common.studyType,
            `Costo de capital ${fmtPct(common.tmarPct, 2)}`
        ];
        if (common.partnerPct > 0) {
            subParts.push(`Mínimo socios ${fmtPct(common.partnerPct, 2)}`);
        }
        subParts.push(`ISR ${fmtPct(common.isrPct, 2)}`);
        dom.outBannerSubtitle.textContent = subParts.join(' | ');

        // 1. Tabla INVERSIÓN NETA (idéntica a la estructura de referencia)
        dom.outTableInvResumen.innerHTML = `
            <thead>
                <tr>
                    <th>Concepto</th>
                    <th class="text-right">${esc(resA.opt.name)}</th>
                    ${isComp ? `<th class="text-right">${esc(resB.opt.name)}</th>` : ''}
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
                    <td class="text-right">${resA.opt.oldSale > 0 ? fmtMoney(-resA.opt.oldSale) : '$0.00'}</td>
                    ${isComp ? `<td class="text-right">${resB.opt.oldSale > 0 ? fmtMoney(-resB.opt.oldSale) : '$0.00'}</td>` : ''}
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

        // 2. Tabla EVALUACIÓN (VPN, TIR, PI, Recuperación + PRI Descontado)
        dom.outTableEvaluacion.innerHTML = `
            <thead>
                <tr>
                    <th>Indicador</th>
                    <th class="text-right">${esc(resA.opt.name)}</th>
                    ${isComp ? `<th class="text-right">${esc(resB.opt.name)}</th>` : ''}
                </tr>
            </thead>
            <tbody>
                <tr class="row-xl-total">
                    <td>VPN ${fmtPct(common.tmarPct, 1)}</td>
                    <td class="text-right ${resA.metrics.van >= 0 ? 'num-pos' : 'num-neg'}">${fmtMoney(resA.metrics.van)}</td>
                    ${
                        isComp
                            ? `<td class="text-right ${resB.metrics.van >= 0 ? 'num-pos' : 'num-neg'}">${fmtMoney(resB.metrics.van)}</td>`
                            : ''
                    }
                </tr>
                <tr>
                    <td>TIR</td>
                    <td class="text-right">${resA.metrics.irr.valid ? fmtPct(resA.metrics.irrPct, 2) : esc(resA.metrics.irr.reason)}</td>
                    ${
                        isComp
                            ? `<td class="text-right">${resB.metrics.irr.valid ? fmtPct(resB.metrics.irrPct, 2) : esc(resB.metrics.irr.reason)}</td>`
                            : ''
                    }
                </tr>
                <tr>
                    <td>PI (Índice de Rentabilidad)</td>
                    <td class="text-right">${resA.metrics.pi !== null ? resA.metrics.pi.toFixed(2) : '—'}</td>
                    ${
                        isComp
                            ? `<td class="text-right">${resB.metrics.pi !== null ? resB.metrics.pi.toFixed(2) : '—'}</td>`
                            : ''
                    }
                </tr>
                <tr>
                    <td>Recuperación (Simple)</td>
                    <td class="text-right">${fmtPaybackYears(resA.metrics.paybackSimple)}</td>
                    ${isComp ? `<td class="text-right">${fmtPaybackYears(resB.metrics.paybackSimple)}</td>` : ''}
                </tr>
                <tr>
                    <td>Recuperación Descontada</td>
                    <td class="text-right">${fmtPaybackYears(resA.metrics.paybackDisc)}</td>
                    ${isComp ? `<td class="text-right">${fmtPaybackYears(resB.metrics.paybackDisc)}</td>` : ''}
                </tr>
            </tbody>
        `;

        // 3. Tabla FLUJOS INCREMENTALES / DE EFECTIVO
        const showPriceUnits =
            common.flowMode === 'direct' &&
            (resA.prices.some((p) => String(p).trim() !== '') ||
                resA.units.some((u) => String(u).trim() !== '') ||
                (isComp && resB.units.some((u) => String(u).trim() !== '')));

        const flowRowsHtml = [];
        for (let i = 0; i < common.n; i++) {
            const isLast = i === common.n - 1;
            const starA = isLast && Math.abs(resA.term.terminalFlow) > 0.005 ? '*' : '';
            const starB = isComp && isLast && Math.abs(resB.term.terminalFlow) > 0.005 ? '**' : '';
            const cfA = resA.timeline.projectFlows[i + 1];
            const cfB = isComp ? resB.timeline.projectFlows[i + 1] : 0;

            if (showPriceUnits) {
                flowRowsHtml.push(`
                    <tr>
                        <td><strong>${i + 1}</strong></td>
                        <td class="text-right">${String(resA.prices[i]).trim() !== '' ? fmtMoney(toNum(resA.prices[i])) : '—'}</td>
                        <td class="text-right">${fmtQty(resA.units[i])}</td>
                        <td class="text-right">${fmtMoney(cfA)}${starA}</td>
                        ${
                            isComp
                                ? `
                            <td class="text-right">${fmtQty(resB.units[i])}</td>
                            <td class="text-right">${fmtMoney(cfB)}${starB}</td>`
                                : ''
                        }
                    </tr>
                `);
            } else {
                flowRowsHtml.push(`
                    <tr>
                        <td><strong>${i + 1}</strong></td>
                        <td class="text-right">${fmtMoney(resA.statementRows[i].opFlow)}</td>
                        <td class="text-right">${fmtMoney(cfA)}${starA}</td>
                        ${
                            isComp
                                ? `
                            <td class="text-right">${fmtMoney(resB.statementRows[i].opFlow)}</td>
                            <td class="text-right">${fmtMoney(cfB)}${starB}</td>`
                                : ''
                        }
                    </tr>
                `);
            }
        }

        dom.outTableFlujosResumen.innerHTML = showPriceUnits
            ? `
                <thead>
                    <tr>
                        <th>Año</th>
                        <th class="text-right">Precio</th>
                        <th class="text-right">Unid. ${esc(resA.opt.name)}</th>
                        <th class="text-right">Flujo ${esc(resA.opt.name)}</th>
                        ${
                            isComp
                                ? `
                            <th class="text-right">Unid. ${esc(resB.opt.name)}</th>
                            <th class="text-right">Flujo ${esc(resB.opt.name)}</th>`
                                : ''
                        }
                    </tr>
                </thead>
                <tbody>${flowRowsHtml.join('')}</tbody>
            `
            : `
                <thead>
                    <tr>
                        <th>Año</th>
                        <th class="text-right">Flujo Operativo ${esc(resA.opt.name)}</th>
                        <th class="text-right">Flujo Neto Total ${esc(resA.opt.name)}</th>
                        ${
                            isComp
                                ? `
                            <th class="text-right">Flujo Operativo ${esc(resB.opt.name)}</th>
                            <th class="text-right">Flujo Neto Total ${esc(resB.opt.name)}</th>`
                                : ''
                        }
                    </tr>
                </thead>
                <tbody>${flowRowsHtml.join('')}</tbody>
            `;

        const footNotes = [];
        if (Math.abs(resA.term.terminalFlow) > 0.005) {
            footNotes.push(
                `* ${resA.opt.name} año ${common.n} incluye ${fmtMoney(resA.term.terminalFlow)} de flujo terminal / desecho neto.`
            );
        }
        if (isComp && Math.abs(resB.term.terminalFlow) > 0.005) {
            footNotes.push(
                `** ${resB.opt.name} año ${common.n} incluye ${fmtMoney(resB.term.terminalFlow)} de flujo terminal / desecho neto.`
            );
        }
        dom.outFlujosFootnote.textContent = footNotes.join(' ');

        // 4. Dictamen y Recomendación Automática
        if (!isComp) {
            const ok = resA.metrics.isAccepted;
            dom.outRecommendationBox.classList.toggle('is-rejected', !ok);
            dom.outRecTitle.textContent = ok
                ? `DICTAMEN: PROYECTO VIABLE — ACEPTAR ${resA.opt.name.toUpperCase()}`
                : `DICTAMEN: PROYECTO NO VIABLE — RECHAZAR ${resA.opt.name.toUpperCase()}`;

            const partnerTxt =
                common.partnerPct > 0
                    ? resA.metrics.meetsPartner
                        ? ` y cumple el mínimo exigido por los socios (${fmtPct(common.partnerPct, 2)})`
                        : `, aunque NO alcanza el mínimo exigido por los socios (${fmtPct(common.partnerPct, 2)})`
                    : '';

            dom.outRecText.textContent = ok
                ? `Genera un Valor Actual Neto positivo de ${fmtMoney(resA.metrics.van)} a la tasa del ${fmtPct(common.tmarPct, 2)}${
                      resA.metrics.irr.valid ? ` con una TIR de ${fmtPct(resA.metrics.irrPct, 2)}` : ''
                  }${partnerTxt}.`
                : `Presenta un Valor Actual Neto de ${fmtMoney(resA.metrics.van)}${
                      resA.metrics.irr.valid ? ` y una TIR de ${fmtPct(resA.metrics.irrPct, 2)}` : ''
                  }${partnerTxt}, por lo que no cumple los criterios financieros requeridos.`;
        } else {
            const aOk = resA.metrics.isAccepted;
            const bOk = resB.metrics.isAccepted;
            const diffVan = Math.abs(resA.metrics.van - resB.metrics.van);

            if (aOk && bOk) {
                const winner = resA.metrics.van >= resB.metrics.van ? resA : resB;
                const other = resA.metrics.van >= resB.metrics.van ? resB : resA;
                const liquidChoice =
                    resA.inv.netInvestment <= resB.inv.netInvestment ? resA : resB;

                dom.outRecommendationBox.classList.remove('is-rejected');
                dom.outRecTitle.textContent = `RECOMENDACIÓN: ELEGIR ${winner.opt.name.toUpperCase()}`;
                dom.outRecText.textContent = `Genera ${fmtMoney(diffVan)} más de VPN que ${other.opt.name}${
                    common.partnerPct > 0 ? ` y cumple el ${fmtPct(common.partnerPct, 2)} mínimo de socios` : ''
                }. Ambos se aceptan individualmente.${
                    liquidChoice !== winner
                        ? ` Si hay poca liquidez inicial, elegir ${liquidChoice.opt.name} (menor inversión neta y recuperación en ${fmtPaybackYears(liquidChoice.metrics.paybackSimple)}).`
                        : ''
                }`;
            } else if (aOk || bOk) {
                const winner = aOk ? resA : resB;
                const loser = aOk ? resB : resA;
                dom.outRecommendationBox.classList.remove('is-rejected');
                dom.outRecTitle.textContent = `RECOMENDACIÓN: ELEGIR ${winner.opt.name.toUpperCase()}`;
                dom.outRecText.textContent = `Única alternativa viable (VPN = ${fmtMoney(winner.metrics.van)}, TIR = ${
                    winner.metrics.irr.valid ? fmtPct(winner.metrics.irrPct, 2) : 'N/A'
                }). La alternativa ${loser.opt.name} se rechaza (VPN = ${fmtMoney(loser.metrics.van)}).`;
            } else {
                dom.outRecommendationBox.classList.add('is-rejected');
                dom.outRecTitle.textContent = 'RECOMENDACIÓN: RECHAZAR AMBAS ALTERNATIVAS';
                dom.outRecText.textContent = `Ninguna opción cumple simultáneamente el costo de capital (${fmtPct(common.tmarPct, 2)})${
                    common.partnerPct > 0 ? ` y el mínimo de socios (${fmtPct(common.partnerPct, 2)})` : ''
                }.`;
            }
        }
    }

    function renderDetailedBreakdowns({ common, resA, resB }) {
        const list = common.isCompare && resB ? [resA, resB] : [resA];
        const blocks = [];

        list.forEach((res) => {
            const titlePrefix = common.isCompare ? `[${esc(res.opt.name)}] ` : '';

            // Estado de Resultados si corresponde
            if (common.flowMode !== 'direct') {
                const yrCols = res.statementRows
                    .map((r) => `<th class="text-right">Año ${r.year}</th>`)
                    .join('');
                const rowBuilder = (lbl, fn, cls = '') =>
                    `<tr class="${cls}"><td>${lbl}</td>${res.statementRows
                        .map((r) => `<td class="text-right">${fmtMoney(fn(r))}</td>`)
                        .join('')}</tr>`;

                blocks.push(`
                    <div class="xl-block">
                        <div class="xl-block-header">${titlePrefix}ESTADO DE RESULTADOS PROYECTADO Y FLUJO OPERATIVO (DEPRECIACIÓN ANUAL: ${fmtMoney(res.dep.applicableDep)})</div>
                        <div class="table-scroll">
                            <table class="xl-table xl-report-table">
                                <thead><tr><th>Concepto</th>${yrCols}</tr></thead>
                                <tbody>
                                    ${rowBuilder('Ingresos / Ahorros brutos', (r) => r.rev)}
                                    ${rowBuilder('(−) Costos variables', (r) => r.vc)}
                                    ${rowBuilder('(−) Gastos fijos', (r) => r.fc)}
                                    ${rowBuilder('(−) Depreciación en línea recta', (r) => r.dep)}
                                    ${rowBuilder('(=) Utilidad antes de impuestos (UAII)', (r) => r.uaii, 'row-xl-subtotal')}
                                    ${rowBuilder(`(−) ISR (${fmtPct(common.isrPct, 0)})`, (r) => r.isr)}
                                    ${rowBuilder('(=) Utilidad neta', (r) => r.netInc, 'row-xl-subtotal')}
                                    ${rowBuilder('(+) Depreciación', (r) => r.dep)}
                                    ${rowBuilder('(=) FLUJO NETO DE EFECTIVO OPERATIVO', (r) => r.opFlow, 'row-xl-total')}
                                </tbody>
                            </table>
                        </div>
                    </div>
                `);
            }

            // Tabla de Flujos Descontados (Año 0 a Año N)
            const discountRows = [];
            for (let t = 0; t <= res.n; t++) {
                const cf = res.timeline.projectFlows[t];
                const pv = res.timeline.pvs[t];
                const cpv = res.timeline.cumPv[t];
                discountRows.push(`
                    <tr>
                        <td><strong>Año ${t}${t === 0 ? ' (Inversión Neta)' : ''}</strong></td>
                        <td class="text-right ${cf < 0 ? 'num-neg' : ''}">${fmtMoney(cf)}</td>
                        <td class="text-right">${res.timeline.factors[t].toFixed(5)}</td>
                        <td class="text-right ${pv < 0 ? 'num-neg' : ''}">${fmtMoney(pv)}</td>
                        <td class="text-right">${fmtMoney(res.timeline.cumNom[t])}</td>
                        <td class="text-right ${cpv >= 0 && t > 0 ? 'num-pos' : cpv < 0 ? 'num-neg' : ''}">${fmtMoney(cpv)}</td>
                    </tr>
                `);
            }

            blocks.push(`
                <div class="xl-block">
                    <div class="xl-block-header">${titlePrefix}DESGLOSE DE FLUJOS DESCONTADOS, VALOR PRESENTE Y RECUPERACIÓN</div>
                    <div class="table-scroll">
                        <table class="xl-table xl-report-table">
                            <thead>
                                <tr>
                                    <th>Periodo</th>
                                    <th class="text-right">Flujo Nominal (FENₜ)</th>
                                    <th class="text-right">Factor (1+${(common.tmarPct / 100).toFixed(4)})⁻ᵗ</th>
                                    <th class="text-right">Flujo Descontado (VP)</th>
                                    <th class="text-right">Acumulado Nominal</th>
                                    <th class="text-right">Acumulado Descontado</th>
                                </tr>
                            </thead>
                            <tbody>
                                ${discountRows.join('')}
                                <tr class="row-xl-total">
                                    <td>VALOR ACTUAL NETO (VAN)</td>
                                    <td class="text-right">${fmtMoney(res.timeline.cumNom[res.n])}</td>
                                    <td class="text-right">VP Flujos (1..${res.n}): ${fmtMoney(res.timeline.sumPvFuture)}</td>
                                    <td class="text-right">${fmtMoney(res.metrics.van)}</td>
                                    <td class="text-right">—</td>
                                    <td class="text-right">${fmtMoney(res.metrics.van)}</td>
                                </tr>
                            </tbody>
                        </table>
                    </div>
                </div>
            `);
        });

        dom.detailedBreakdownZone.innerHTML = blocks.join('');
    }

    function renderInterpolationCheck() {
        if (!state.lastResult) return;
        const r1 = toNum(dom.inInterp1.value);
        const r2 = toNum(dom.inInterp2.value);
        const { common, resA, resB } = state.lastResult;
        const targets = common.isCompare && resB ? [resA, resB] : [resA];

        const lines = targets.map((res) => {
            const v1 = npv(r1 / 100, res.timeline.projectFlows);
            const v2 = npv(r2 / 100, res.timeline.projectFlows);
            const denom = v1 - v2;
            if (Math.abs(denom) < 1e-9 || Math.abs(r2 - r1) < 1e-9) {
                return `<div><strong>${esc(res.opt.name)}:</strong> Ingresa dos tasas distintas (i₁ ≠ i₂).</div>`;
            }
            const tirApprox = r1 + ((r2 - r1) * v1) / denom;
            return `
                <div>
                    <strong>${esc(res.opt.name)}:</strong>
                    VAN(${fmtPct(r1, 1)}) = <strong>${fmtMoney(v1)}</strong> |
                    VAN(${fmtPct(r2, 1)}) = <strong>${fmtMoney(v2)}</strong> →
                    TIR interpolada = <strong>${fmtPct(tirApprox, 2)}</strong>
                    ${res.metrics.irr.valid ? `(TIR exacta: <strong>${fmtPct(res.metrics.irrPct, 2)}</strong>)` : ''}
                </div>
            `;
        });

        dom.outInterpolation.innerHTML = lines.join('');
    }

    /* ==========================================================================
       Generador Nativo de Archivos Excel (.xlsx OpenXML + ZIP sin dependencias)
       ========================================================================== */
    const crcTable = (function () {
        const tbl = new Uint32Array(256);
        for (let n = 0; n < 256; n++) {
            let c = n;
            for (let k = 0; k < 8; k++) {
                c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
            }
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
        const encoder = new TextEncoder();
        const localParts = [];
        const centralParts = [];
        let offset = 0;

        files.forEach((file) => {
            const nameBytes = encoder.encode(file.name);
            const dataBytes = encoder.encode(file.content);
            const crc = crc32(dataBytes);
            const len = dataBytes.length;

            const localHeader = new Uint8Array(30 + nameBytes.length);
            const lv = new DataView(localHeader.buffer);
            lv.setUint32(0, 0x04034b50, true);
            lv.setUint16(4, 20, true);
            lv.setUint16(6, 0x0800, true); // UTF-8
            lv.setUint16(8, 0, true); // Store
            lv.setUint16(10, 0, true);
            lv.setUint16(12, 0x4821, true);
            lv.setUint32(14, crc, true);
            lv.setUint32(18, len, true);
            lv.setUint32(22, len, true);
            lv.setUint16(26, nameBytes.length, true);
            lv.setUint16(28, 0, true);
            localHeader.set(nameBytes, 30);

            const centralHeader = new Uint8Array(46 + nameBytes.length);
            const cv = new DataView(centralHeader.buffer);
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
            cv.setUint16(28, nameBytes.length, true);
            cv.setUint16(30, 0, true);
            cv.setUint16(32, 0, true);
            cv.setUint16(34, 0, true);
            cv.setUint16(36, 0, true);
            cv.setUint32(38, 0, true);
            cv.setUint32(42, offset, true);
            centralHeader.set(nameBytes, 46);

            localParts.push(localHeader, dataBytes);
            centralParts.push(centralHeader);
            offset += localHeader.length + len;
        });

        const centralSize = centralParts.reduce((s, p) => s + p.length, 0);
        const eocd = new Uint8Array(22);
        const ev = new DataView(eocd.buffer);
        ev.setUint32(0, 0x06054b50, true);
        ev.setUint16(4, 0, true);
        ev.setUint16(6, 0, true);
        ev.setUint16(8, files.length, true);
        ev.setUint16(10, files.length, true);
        ev.setUint32(12, centralSize, true);
        ev.setUint32(16, offset, true);
        ev.setUint16(20, 0, true);

        return new Blob([...localParts, ...centralParts, eocd], {
            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        });
    }

    function colName(colIdxZero) {
        let n = colIdxZero + 1;
        let s = '';
        while (n > 0) {
            const rem = (n - 1) % 26;
            s = String.fromCharCode(65 + rem) + s;
            n = Math.floor((n - 1) / 26);
        }
        return s;
    }

    function xmlEsc(val) {
        return String(val ?? '')
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;');
    }

    /**
     * Construye un archivo worksheet XML con anchos de columna y estilos tipados.
     * Estilos en styles.xml:
     * 0=General, 1=Título, 2=Header Izq, 3=Header Der, 4=Texto Celda,
     * 5=Moneda, 6=Porcentaje, 7=Factor 5 dec, 8=Entero/Decimal, 9=Total Etiqueta, 10=Total Moneda
     */
    function buildWorksheetXml(aoa, colWidths) {
        const colsXml = colWidths
            .map(
                (w, idx) =>
                    `<col min="${idx + 1}" max="${idx + 1}" width="${w}" customWidth="1"/>`
            )
            .join('');

        const rowsXml = aoa
            .map((row, rIdx) => {
                if (!row || row.length === 0) return '';
                const rNum = rIdx + 1;
                const cells = row
                    .map((cell, cIdx) => {
                        if (cell === null || cell === undefined) return '';
                        const ref = `${colName(cIdx)}${rNum}`;
                        const obj =
                            typeof cell === 'object'
                                ? cell
                                : { v: cell, t: typeof cell === 'number' ? 'n' : 's', s: typeof cell === 'number' ? 5 : 4 };
                        const styleAttr = obj.s !== undefined ? ` s="${obj.s}"` : '';

                        if (obj.t === 'n' && Number.isFinite(obj.v)) {
                            return `<c r="${ref}"${styleAttr}><v>${obj.v}</v></c>`;
                        }
                        return `<c r="${ref}"${styleAttr} t="inlineStr"><is><t>${xmlEsc(obj.v)}</t></is></c>`;
                    })
                    .join('');
                return `<row r="${rNum}">${cells}</row>`;
            })
            .filter(Boolean)
            .join('');

        return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<cols>${colsXml}</cols>
<sheetData>${rowsXml}</sheetData>
</worksheet>`;
    }

    function exportToXlsx() {
        if (!state.hasCalculated || !state.lastResult) return;

        const { common, resA, resB } = state.lastResult;
        const isComp = common.isCompare && resB;

        const cStr = (v, s = 4) => ({ v, t: 's', s });
        const cNum = (v, s = 5) => ({ v: Number.isFinite(v) ? Number(v.toFixed(6)) : 0, t: 'n', s });

        // Hoja 1: Resumen Ejecutivo (Inversión Neta, Evaluación, Flujos y Recomendación)
        const s1 = [];
        s1.push([cStr(`${common.studyTitle} — ${isComp ? `${resA.opt.name} vs. ${resB.opt.name}` : resA.opt.name}`, 1)]);
        s1.push([cStr(dom.outBannerSubtitle.textContent, 0)]);
        s1.push([]);

        s1.push([cStr('INVERSIÓN NETA (AÑO 0)', 2), cStr(resA.opt.name, 3), ...(isComp ? [cStr(resB.opt.name, 3)] : [])]);
        s1.push([cStr('Costo nuevo'), cNum(resA.inv.grossNewOutlay, 5), ...(isComp ? [cNum(resB.inv.grossNewOutlay, 5)] : [])]);
        s1.push([cStr('Venta / Toma'), cNum(-resA.opt.oldSale, 5), ...(isComp ? [cNum(-resB.opt.oldSale, 5)] : [])]);
        s1.push([cStr('Efecto ISR'), cNum(resA.inv.isrCashEffect, 5), ...(isComp ? [cNum(resB.inv.isrCashEffect, 5)] : [])]);
        s1.push([cStr('INV. NETA', 9), cNum(resA.inv.netInvestment, 10), ...(isComp ? [cNum(resB.inv.netInvestment, 10)] : [])]);
        s1.push([]);

        s1.push([cStr('EVALUACIÓN FINANCIERA', 2), cStr(resA.opt.name, 3), ...(isComp ? [cStr(resB.opt.name, 3)] : [])]);
        s1.push([cStr(`VPN (${common.tmarPct}%)`, 9), cNum(resA.metrics.van, 10), ...(isComp ? [cNum(resB.metrics.van, 10)] : [])]);
        s1.push([
            cStr('TIR'),
            resA.metrics.irr.valid ? cNum(resA.metrics.irr.rate, 6) : cStr(resA.metrics.irr.reason),
            ...(isComp
                ? [resB.metrics.irr.valid ? cNum(resB.metrics.irr.rate, 6) : cStr(resB.metrics.irr.reason)]
                : [])
        ]);
        s1.push([
            cStr('PI (Índice de Rentabilidad)'),
            resA.metrics.pi !== null ? cNum(resA.metrics.pi, 8) : cStr('—'),
            ...(isComp ? [resB.metrics.pi !== null ? cNum(resB.metrics.pi, 8) : cStr('—')] : [])
        ]);
        s1.push([
            cStr('Recuperación Simple (años)'),
            Number.isFinite(resA.metrics.paybackSimple) ? cNum(resA.metrics.paybackSimple, 8) : cStr('No recupera'),
            ...(isComp
                ? [Number.isFinite(resB.metrics.paybackSimple) ? cNum(resB.metrics.paybackSimple, 8) : cStr('No recupera')]
                : [])
        ]);
        s1.push([
            cStr('Recuperación Descontada (años)'),
            Number.isFinite(resA.metrics.paybackDisc) ? cNum(resA.metrics.paybackDisc, 8) : cStr('No recupera'),
            ...(isComp
                ? [Number.isFinite(resB.metrics.paybackDisc) ? cNum(resB.metrics.paybackDisc, 8) : cStr('No recupera')]
                : [])
        ]);
        s1.push([]);

        s1.push([
            cStr('Año', 2),
            cStr('Precio', 3),
            cStr(`Unid. ${resA.opt.name}`, 3),
            cStr(`Flujo ${resA.opt.name}`, 3),
            ...(isComp ? [cStr(`Unid. ${resB.opt.name}`, 3), cStr(`Flujo ${resB.opt.name}`, 3)] : [])
        ]);

        for (let i = 0; i < common.n; i++) {
            s1.push([
                cNum(i + 1, 8),
                String(resA.prices[i]).trim() !== '' ? cNum(toNum(resA.prices[i]), 5) : cStr('—'),
                String(resA.units[i]).trim() !== '' ? cNum(toNum(resA.units[i]), 8) : cStr('—'),
                cNum(resA.timeline.projectFlows[i + 1], 5),
                ...(isComp
                    ? [
                          String(resB.units[i]).trim() !== '' ? cNum(toNum(resB.units[i]), 8) : cStr('—'),
                          cNum(resB.timeline.projectFlows[i + 1], 5)
                      ]
                    : [])
            ]);
        }
        s1.push([]);
        s1.push([cStr(dom.outRecTitle.textContent, 9), cStr(dom.outRecText.textContent, 4)]);

        // Hoja 2: Desglose de Flujos Descontados y Estado de Resultados
        const s2 = [];
        const targets = isComp ? [resA, resB] : [resA];
        targets.forEach((res) => {
            s2.push([cStr(`DESGLOSE DE FLUJOS DESCONTADOS — ${res.opt.name}`, 1)]);
            s2.push([
                cStr('Periodo', 2),
                cStr('Flujo Nominal', 3),
                cStr('Factor Descuento', 3),
                cStr('Flujo Descontado (VP)', 3),
                cStr('Acumulado Nominal', 3),
                cStr('Acumulado Descontado', 3)
            ]);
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
            s2.push([
                cStr('VAN DEL PROYECTO', 9),
                cNum(res.timeline.cumNom[res.n], 10),
                cStr('VP (1..N):', 9),
                cNum(res.timeline.sumPvFuture, 10),
                cStr('VAN:', 9),
                cNum(res.metrics.van, 10)
            ]);
            s2.push([]);

            if (common.flowMode !== 'direct') {
                s2.push([cStr(`ESTADO DE RESULTADOS PROYECTADO — ${res.opt.name}`, 1)]);
                s2.push([cStr('Concepto', 2), ...res.statementRows.map((r) => cStr(`Año ${r.year}`, 3))]);
                s2.push([cStr('Ingresos / Ahorros'), ...res.statementRows.map((r) => cNum(r.rev, 5))]);
                s2.push([cStr('(-) Costos variables'), ...res.statementRows.map((r) => cNum(r.vc, 5))]);
                s2.push([cStr('(-) Gastos fijos'), ...res.statementRows.map((r) => cNum(r.fc, 5))]);
                s2.push([cStr('(-) Depreciación'), ...res.statementRows.map((r) => cNum(r.dep, 5))]);
                s2.push([cStr('(=) UAII', 9), ...res.statementRows.map((r) => cNum(r.uaii, 10))]);
                s2.push([cStr('(-) ISR'), ...res.statementRows.map((r) => cNum(r.isr, 5))]);
                s2.push([cStr('(=) Utilidad Neta', 9), ...res.statementRows.map((r) => cNum(r.netInc, 10))]);
                s2.push([cStr('(+) Depreciación'), ...res.statementRows.map((r) => cNum(r.dep, 5))]);
                s2.push([cStr('(=) Flujo Operativo', 9), ...res.statementRows.map((r) => cNum(r.opFlow, 10))]);
                s2.push([]);
            }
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
    <border>
        <left style="thin"><color rgb="FFD4D4D4"/></left>
        <right style="thin"><color rgb="FFD4D4D4"/></right>
        <top style="thin"><color rgb="FFD4D4D4"/></top>
        <bottom style="thin"><color rgb="FFD4D4D4"/></bottom>
        <diagonal/>
    </border>
    <border>
        <left style="thin"><color rgb="FF107C41"/></left>
        <right style="thin"><color rgb="FF107C41"/></right>
        <top style="medium"><color rgb="FF107C41"/></top>
        <bottom style="medium"><color rgb="FF107C41"/></bottom>
        <diagonal/>
    </border>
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

        const zipFiles = [
            {
                name: '[Content_Types].xml',
                content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
    <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="xml" ContentType="application/xml"/>
    <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
    <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
    <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
    <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`
            },
            {
                name: '_rels/.rels',
                content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
    <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`
            },
            {
                name: 'xl/workbook.xml',
                content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
    <sheets>
        <sheet name="Resumen Ejecutivo" sheetId="1" r:id="rId1"/>
        <sheet name="Desglose VAN y TIR" sheetId="2" r:id="rId2"/>
    </sheets>
</workbook>`
            },
            {
                name: 'xl/_rels/workbook.xml.rels',
                content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
    <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
    <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
    <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`
            },
            { name: 'xl/styles.xml', content: stylesXml },
            { name: 'xl/worksheets/sheet1.xml', content: buildWorksheetXml(s1, [34, 20, 18, 22, 18, 22]) },
            { name: 'xl/worksheets/sheet2.xml', content: buildWorksheetXml(s2, [30, 20, 18, 22, 20, 22, 18, 18, 18]) }
        ];

        const blob = createZipBlob(zipFiles);
        const url = URL.createObjectURL(blob);
        const link = document.createElement('a');
        link.href = url;
        link.download = 'Evaluacion_Financiera.xlsx';
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        setTimeout(() => URL.revokeObjectURL(url), 1500);
    }

    function exportToPdf() {
        if (!state.hasCalculated) return;
        window.print();
    }

    /* ==========================================================================
       Limpieza Total y Enlace de Eventos
       ========================================================================== */
    function clearSheet() {
        document.querySelectorAll('#input-sheet-section input').forEach((inp) => {
            inp.value = '';
        });
        dom.inStudyType.selectedIndex = 0;
        dom.inInterp1.value = '';
        dom.inInterp2.value = '';

        for (let i = 0; i < MAX_HORIZON; i++) {
            state.annualRows[i] = {
                price: '',
                unitsA: '',
                flowA: '',
                unitsB: '',
                flowB: '',
                revA: '',
                vcA: '',
                fcA: '',
                revB: '',
                vcB: '',
                fcB: ''
            };
        }

        state.hasCalculated = false;
        state.lastResult = null;
        hideAlert();

        dom.resultsSection.classList.add('hidden');
        [dom.btnExportXlsxTop, dom.btnExportPdfTop].forEach((btn) => {
            btn.classList.add('hidden');
            btn.disabled = true;
        });

        renderAnnualCaptureTable();
        dom.statusBarSummary.textContent = 'Hoja limpia · Lista para captura';
    }

    function copyFirstYearToRemaining() {
        const n = getActiveHorizon();
        const first = state.annualRows[0];
        for (let i = 1; i < n; i++) {
            state.annualRows[i] = { ...first };
        }
        renderAnnualCaptureTable();
    }

    function bindEvents() {
        // Modalidad 1 Proyecto vs 2 Alternativas
        [dom.modeSingleBtn, dom.modeCompareBtn].forEach((btn) => {
            btn.addEventListener('click', () => {
                state.evalMode = btn.dataset.evalmode;
                dom.modeSingleBtn.classList.toggle('active', state.evalMode === 'single');
                dom.modeCompareBtn.classList.toggle('active', state.evalMode === 'compare');
                renderAnnualCaptureTable();
            });
        });

        // Método de captura de flujos
        dom.flowModeBtns.forEach((btn) => {
            btn.addEventListener('click', () => {
                state.flowMode = btn.dataset.flowmode;
                dom.flowModeBtns.forEach((b) => b.classList.toggle('active', b === btn));
                renderAnnualCaptureTable();
            });
        });

        // Cambio de horizonte o nombres de alternativas actualiza encabezados/filas sin borrar datos
        dom.inHorizon.addEventListener('input', renderAnnualCaptureTable);
        dom.inNameA.addEventListener('input', renderAnnualCaptureTable);
        dom.inNameB.addEventListener('input', renderAnnualCaptureTable);

        // Delegación de entradas en la tabla anual
        dom.annualTbody.addEventListener('input', (e) => {
            const target = e.target;
            if (!target.classList.contains('js-annual-in')) return;
            const idx = parseInt(target.dataset.idx, 10);
            const key = target.dataset.key;
            if (Number.isFinite(idx) && idx >= 0 && idx < MAX_HORIZON && key) {
                state.annualRows[idx][key] = target.value;
            }
        });

        // Barra de fórmulas interactiva estilo Excel al enfocar celdas
        document.addEventListener('focusin', (e) => {
            const el = e.target;
            if (el && el.classList && el.classList.contains('xl-input')) {
                dom.activeCellRef.textContent = el.dataset.ref || 'CELDA';
                dom.formulaBarText.textContent = el.value !== '' ? el.value : (el.placeholder || '');
            }
        });

        document.addEventListener('input', (e) => {
            const el = e.target;
            if (el && el.classList && el.classList.contains('xl-input') && document.activeElement === el) {
                dom.formulaBarText.textContent = el.value;
            }
        });

        // Acciones principales
        dom.btnCalculateTop.addEventListener('click', runCalculation);
        dom.btnCalculateMain.addEventListener('click', runCalculation);
        dom.btnClear.addEventListener('click', clearSheet);
        dom.btnCopyRow1.addEventListener('click', copyFirstYearToRemaining);

        // Exportación .XLSX y PDF
        dom.btnExportXlsxTop.addEventListener('click', exportToXlsx);
        dom.btnExportXlsxRes.addEventListener('click', exportToXlsx);
        dom.btnExportPdfTop.addEventListener('click', exportToPdf);
        dom.btnExportPdfRes.addEventListener('click', exportToPdf);

        // Interpolación reactiva una vez calculada la solución
        dom.inInterp1.addEventListener('input', renderInterpolationCheck);
        dom.inInterp2.addEventListener('input', renderInterpolationCheck);
    }

    function init() {
        bindEvents();
        renderAnnualCaptureTable();
    }

    init();
})();
