/* Finishing data → virtual workbook for the Report Builder engine (core.js).
   state = { config, history: {"YYYY-MM": {...}}, days: {"YYYY-MM-DD": {...}}, months: {"YYYY-MM": {...}} }
   Runs in the browser (window.FinBook) and in Node (tests). */
(function (root) {
  "use strict";
  const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
  const MSHORT = MONTHS.map((m) => m.slice(0, 3));
  const sk = (s) => String(s).replace(/[.#$\[\]\/]/g, "_");          // Firebase-safe key
  const num = (x) => (typeof x === "number" && isFinite(x) ? x : typeof x === "string" && x.trim() !== "" && isFinite(+x) ? +x : 0);
  const has = (x) => (typeof x === "number" && isFinite(x)) || (typeof x === "string" && x.trim() !== "" && isFinite(+x));
  const pad = (n) => String(n).padStart(2, "0");
  const ymKey = (y, mi) => `${y}-${pad(mi + 1)}`;
  const dayKey = (y, mi, d) => `${y}-${pad(mi + 1)}-${pad(d)}`;
  const daysIn = (y, mi) => new Date(y, mi + 1, 0).getDate();
  const g = (o, ...ks) => ks.reduce((a, k) => (a && typeof a === "object" ? a[sk(k)] : undefined), o);
  const sum = (a) => a.reduce((x, y) => x + y, 0);

  // ---------- one month from daily records (or history) ----------
  function monthData(state, y, mi) {
    const C = state.config, M = C.machines.map((m) => m.name), cats = C.cats, P = C.processes || [], PM = C.procMachines || [], A = C.chemAreas || [];
    const nd = daysIn(y, mi), days = [];
    for (let d = 1; d <= nd; d++) { const r = state.days && state.days[dayKey(y, mi, d)]; if (r) days.push({ d, r }); }
    if (!days.length) {
      const h = state.history && state.history[ymKey(y, mi)];
      if (!h) return null;
      return { fromHistory: true, prod: M.map((m) => num(g(h.prod, m))), cats: M.length ? cats.map((c) => num(g(h.cats, c))) : [], catsByM: null, proc: P.map((p) => num(g(h.proc, p.name))), chemKg: num(h.chemKg), total: num(h.total) || sum(M.map((m) => num(g(h.prod, m)))) };
    }
    const prod = M.map((m) => sum(days.map(({ r }) => num(g(r.prod, m)))));
    const catsByM = M.map((m) => cats.map((c) => sum(days.map(({ r }) => num(g(r.dt, m, c))))));
    const procRaw = P.map((p) => sum(days.map(({ r }) => num(g(r.proc, p.name)))));
    const proc = P.map((p, j) => procRaw[j] * (num(p.factor) || 1));
    const pdt = PM.map((m) => cats.map((c) => sum(days.map(({ r }) => num(g(r.pdt, m, c))))));
    const chem = A.map((a) => a.chems.map((ch) => sum(days.map(({ r }) => num(g(r.chem, a.name, ch))))));
    return { fromHistory: false, days, prod, catsByM, cats: cats.map((_, k) => sum(catsByM.map((row) => row[k]))), procRaw, proc, pdt, chem, chemKg: sum(chem.map(sum)), total: sum(prod), sample: sum(days.map(({ r }) => num(r.sample))) };
  }

  // ---------- virtual workbook ----------
  function makeBook(state, y, mi) {
    const C = state.config, M = C.machines.map((m) => m.name), n = M.length, cats = C.cats, K = cats.length, P = C.processes || [], PM = C.procMachines || [], A = C.chemAreas || [];
    if (C.kind === "dw") return makeBookDW(state, y, mi);
    const U = C.unit || "yds";
    const cur = monthData(state, y, mi);
    if (!cur || cur.fromHistory) throw new Error(`No daily entries for ${MONTHS[mi]} ${y} yet.`);
    const mon = (state.months && state.months[ymKey(y, mi)]) || {};
    const S = {}; const put = (sh, r, c, v) => { if (v === undefined || v === null || v === "") return; (S[sh] = S[sh] || {})[r + ":" + c] = v; };
    const nd = daysIn(y, mi);

    // Setup
    put("Setup", 5, 2, C.company); put("Setup", 6, 2, C.dept || "Finishing"); put("Setup", 7, 2, `${MONTHS[mi]} ${y}`); put("Setup", 8, 2, C.note || "Mill data");
    if (C.preparedBy) { put("Setup", 4, 1, "Prepared by"); put("Setup", 4, 2, C.preparedBy); }
    put("Setup", 9, 1, "Machine / line"); put("Setup", 9, 2, C.targetMonthly === false ? `Daily target (${U})` : `Monthly target (${U})`);
    C.machines.forEach((m, j) => { put("Setup", 10 + j, 1, m.name); put("Setup", 10 + j, 2, num(m.target)); });
    put("Setup", 10 + n, 1, "Number of machines"); put("Setup", 10 + n, 2, n);
    const dr = 12 + n; put("Setup", dr, 1, `Month (${y})`); put("Setup", dr, 2, "Days");
    MONTHS.forEach((ml, i) => { put("Setup", dr + 1 + i, 1, ml); put("Setup", dr + 1 + i, 2, daysIn(y, i)); });

    // Daily
    let c = 1; put("Daily", 4, c++, "Date");
    const pc = M.map((m) => { put("Daily", 4, c, `${m} prod (${U})`); return c++; });
    put("Daily", 4, c++, `Total (${U})`); const smc = C.sample === false ? 0 : c; if (smc) put("Daily", 4, c++, "Sample finished (yds)");
    const blk = M.map((m) => { const st = c; put("Daily", 3, st, m); cats.forEach((k) => put("Daily", 4, c++, `${k} (h)`)); const tc = c; put("Daily", 4, c++, "Down total (h)"); return { st, tc }; });
    const rc = c; put("Daily", 4, c++, "Remarks (optional)"); const scc = c; put("Daily", 4, c++, "Source");
    cur.days.forEach(({ d, r }) => {
      const row = 4 + d;
      put("Daily", row, 1, `${pad(d)}/${pad(mi + 1)}/${String(y).slice(2)}`);
      M.forEach((m, j) => { const v = g(r.prod, m); if (has(v)) put("Daily", row, pc[j], num(v)); });
      put("Daily", row, pc[n - 1] + 1, sum(M.map((m) => num(g(r.prod, m)))));
      if (smc && has(r.sample)) put("Daily", row, smc, num(r.sample));
      M.forEach((m, j) => { let t = 0; cats.forEach((k, ki) => { const v = g(r.dt, m, k); if (has(v) && num(v)) { put("Daily", row, blk[j].st + ki, num(v)); t += num(v); } }); put("Daily", row, blk[j].tc, +t.toFixed(2)); });
      if (r.remarks) put("Daily", row, rc, String(r.remarks)); put("Daily", row, scc, "Mill");
    });

    // Month Downtime
    put("Month Downtime", 4, 1, "Machine"); put("Month Downtime", 4, 2, "Production (yds)");
    cats.forEach((k, ki) => put("Month Downtime", 4, 3 + ki, `${k} (h)`)); put("Month Downtime", 4, 3 + K, "Total downtime (h)");
    M.forEach((m, j) => { put("Month Downtime", 5 + j, 1, m); put("Month Downtime", 5 + j, 2, cur.prod[j]); cats.forEach((_, ki) => put("Month Downtime", 5 + j, 3 + ki, +cur.catsByM[j][ki].toFixed(2))); put("Month Downtime", 5 + j, 3 + K, +sum(cur.catsByM[j]).toFixed(2)); });

    // months of the year so far
    const md = []; for (let i = 0; i < mi; i++) md.push(monthData(state, y, i)); md.push(cur);
    put("Monthly Production", 4, 1, "Month"); M.forEach((m, j) => put("Monthly Production", 4, 2 + j, `${m} (yds)`));
    put("Monthly Downtime", 4, 1, "Month"); cats.forEach((k, ki) => put("Monthly Downtime", 4, 2 + ki, k)); put("Monthly Downtime", 4, 2 + K, "Total (h)");
    md.forEach((x, i) => {
      put("Monthly Production", 5 + i, 1, MONTHS[i]); put("Monthly Downtime", 5 + i, 1, MONTHS[i]);
      if (!x) return;
      M.forEach((_, j) => put("Monthly Production", 5 + i, 2 + j, x.prod[j]));
      put("Monthly Production", 5 + i, 2 + n, x.total); put("Monthly Production", 5 + i, 2 + n + 3, +sum(x.cats).toFixed(2));
      cats.forEach((_, ki) => put("Monthly Downtime", 5 + i, 2 + ki, +num(x.cats[ki]).toFixed(2)));
      put("Monthly Downtime", 5 + i, 2 + K, +sum(x.cats).toFixed(2));
    });

    // Summary: KPIs
    let r = 7;
    (C.kpis || []).forEach((k) => {
      put("Summary", r, 1, k.name); put("Summary", r, 2, k.rule); put("Summary", r, 3, num(k.std)); put("Summary", r, 7, k.fmt || "p1");
      let v = null;
      if (k.kind === "rejection") v = has(mon.rejFin) && cur.total ? num(mon.rejFin) / cur.total : null;
      else if (k.kind === "manual") { const mv = g(mon.kpi, k.name); v = has(mv) ? num(mv) : null; }
      if (v !== null) put("Summary", r, 4, v);
      r++;
    });
    put("Summary", r, 1, "KPIs met");
    // Summary: changeovers
    const pcIdx = cats.findIndex((k) => /^process change/i.test(k));
    if ((C.chgAreas || []).length) {
      put("Summary", 30, 1, "D. Changeovers"); ["Area", "Changeovers (no.)", "Process change time (h)", "Average per changeover (min)", "Standard (min)", "Remarks"].forEach((h, i) => put("Summary", 31, 1 + i, h));
      C.chgAreas.forEach((a, i) => {
        const e = g(mon.chg, a.name) || {}, nn = num(e.n);
        const h = pcIdx < 0 ? 0 : a.src === "proc" ? sum(cur.pdt.map((row) => row[pcIdx])) : sum(cur.catsByM.map((row) => row[pcIdx]));
        put("Summary", 32 + i, 1, a.name); if (nn) put("Summary", 32 + i, 2, nn); put("Summary", 32 + i, 3, +h.toFixed(2));
        if (nn) put("Summary", 32 + i, 4, (h * 60) / nn); if (num(a.std)) put("Summary", 32 + i, 5, num(a.std)); if (e.remark) put("Summary", 32 + i, 6, String(e.remark));
      });
    }

    // Yearly Overview
    const yrs = []; for (let yy = y - 6; yy < y; yy++) {
      const cfg = (C.yearly || []).find((x) => +x.year === yy);
      if (cfg) { yrs.push(cfg); continue; }
      const ms = MONTHS.map((_, i) => monthData(state, yy, i)).filter(Boolean);
      if (ms.length) { const t = ms.map((x) => x.total); yrs.push({ year: yy, prod: sum(t), high: Math.max(...t), avg: Math.round(sum(t) / ms.length), remark: "" }); }
    }
    yrs.slice(-6).forEach((x, i) => { put("Yearly Overview", 5 + i, 1, +x.year); put("Yearly Overview", 5 + i, 2, num(x.prod)); put("Yearly Overview", 5 + i, 3, num(x.high)); put("Yearly Overview", 5 + i, 4, num(x.avg)); put("Yearly Overview", 5 + i, 5, x.remark || ""); });
    let bm = C.bestMonth || { v: 0, label: "" };
    for (let yy = y - 6; yy < y; yy++) MONTHS.forEach((_, i) => { const x = monthData(state, yy, i); if (x && x.total > num(bm.v)) bm = { v: x.total, label: `${MONTHS[i]} ${yy}` }; });
    put("Yearly Overview", 16, 2, num(bm.v)); put("Yearly Overview", 16, 3, bm.label);

    // Last 12 Months
    for (let k = 11, row = 5; k >= 0; k--, row++) {
      let yy = y, ii = mi - k; while (ii < 0) { ii += 12; yy--; }
      const x = yy === y && ii === mi ? cur : monthData(state, yy, ii);
      put("Last 12 Months", row, 1, `${MSHORT[ii]}'${String(yy).slice(2)}`); put("Last 12 Months", row, 2, x ? x.total : 0);
    }

    // Processing
    if (P.length) {
      put("Processing", 4, 1, "Month"); P.forEach((p, j) => put("Processing", 4, 2 + j, p.name));
      md.forEach((x, i) => { put("Processing", 5 + i, 1, MONTHS[i]); if (x) P.forEach((_, j) => put("Processing", 5 + i, 2 + j, num(x.proc[j]))); });
      put("Processing", 20, 1, "Process"); put("Processing", 20, 2, "Machine");
      P.forEach((p, j) => { put("Processing", 21 + j, 1, p.name); put("Processing", 21 + j, 2, p.machine); });
      // Processing Daily
      put("Processing Daily", 4, 1, "Date"); P.forEach((p, j) => put("Processing Daily", 4, 2 + j, `${p.name} (yds)`));
      let cc = 2 + P.length; put("Processing Daily", 4, cc++, "Total (yds)");
      const pb = PM.map((m) => { const st = cc; put("Processing Daily", 3, st, m); cats.forEach((k) => put("Processing Daily", 4, cc++, `${k} (h)`)); const tc = cc; put("Processing Daily", 4, cc++, "Down total (h)"); return { st, tc }; });
      cur.days.forEach(({ d, r: rr }) => {
        const row = 4 + d; put("Processing Daily", row, 1, `${pad(d)}/${pad(mi + 1)}/${String(y).slice(2)}`);
        P.forEach((p, j) => { const v = g(rr.proc, p.name); if (has(v)) put("Processing Daily", row, 2 + j, num(v)); });
        PM.forEach((m, j) => { let t = 0, any = false; cats.forEach((k, ki) => { const v = g(rr.pdt, m, k); if (has(v)) { any = true; if (num(v)) put("Processing Daily", row, pb[j].st + ki, num(v)); t += num(v); } }); if (any || t) put("Processing Daily", row, pb[j].tc, +t.toFixed(2)); });
      });
    }

    // Chemicals
    if (A.length) {
      const price = (ch) => num(g(C.prices, ch));
      const areaProd = (a) => (a.prod === "finishing" ? cur.total : num(cur.proc[P.findIndex((p) => p.name === a.prod)]));
      const kgOf = (ch) => sum(A.map((a, ai) => sum(a.chems.map((x, ci) => (x === ch ? cur.chem[ai][ci] : 0)))));
      put("Chemicals", 4, 1, "Chemical"); put("Chemicals", 4, 2, "Qty (kg)"); put("Chemicals", 4, 3, "Standard (kg/yd)");
      let rr = 5;
      (C.chemSummary || []).forEach((s) => { put("Chemicals", rr, 1, s.name); put("Chemicals", rr, 2, sum((s.parts || [s.name]).map(kgOf))); put("Chemicals", rr, 3, num(s.std)); rr++; });
      put("Chemicals", rr, 1, "Total"); rr += 3;
      put("Chemicals", rr, 1, "Chemicals by area");
      ["Area", "Production (yds)", "Chemicals (kg)", "kg/yd", "Chemical cost (USD)", "Cost (USD/yd)", "Standard (USD/yd)"].forEach((h, i) => put("Chemicals", rr + 1, 1 + i, h));
      A.forEach((a, ai) => {
        const q = rr + 2 + ai, pr = areaProd(a), kg = sum(cur.chem[ai]), cost = sum(a.chems.map((ch, ci) => cur.chem[ai][ci] * price(ch)));
        put("Chemicals", q, 1, a.name); put("Chemicals", q, 2, pr); put("Chemicals", q, 3, kg); put("Chemicals", q, 5, cost);
        if (num(g(C.stdUsd, a.name))) put("Chemicals", q, 7, num(g(C.stdUsd, a.name)));
      });
      rr += 2 + A.length + 1;
      put("Chemicals", rr, 1, "Chemicals by process");
      ["Process", "Chemical", "Qty (kg)", "Process yds", "Actual (g/yd)", "Standard (g/yd)", "Cost (USD)"].forEach((h, i) => put("Chemicals", rr + 1, 1 + i, h));
      let q = rr + 2;
      A.forEach((a, ai) => {
        const pr = areaProd(a), groups = [];
        a.chems.forEach((ch, ci) => { const gname = (C.chemGroups || {})[sk(ch)] || ch; let gg = groups.find((x) => x.name === gname); if (!gg) groups.push((gg = { name: gname, kg: 0, cost: 0, std: num(g(C.stdProc, a.name, gname)) })); gg.kg += cur.chem[ai][ci]; gg.cost += cur.chem[ai][ci] * price(ch); });
        groups.forEach((gg) => { put("Chemicals", q, 1, a.name); put("Chemicals", q, 2, gg.name); put("Chemicals", q, 3, gg.kg); put("Chemicals", q, 4, pr); if (pr) put("Chemicals", q, 5, (gg.kg * 1000) / pr); if (gg.std) put("Chemicals", q, 6, gg.std); put("Chemicals", q, 7, gg.cost); q++; });
      });
      put("Chemicals Monthly", 4, 1, "Month"); put("Chemicals Monthly", 4, 2, "Chemicals (kg)");
      md.forEach((x, i) => { put("Chemicals Monthly", 5 + i, 1, MONTHS[i]); if (x) put("Chemicals Monthly", 5 + i, 2, num(x.chemKg)); });
    }

    writeModules(put, state, y, mi, md, cur, M, U);
    if (A.length) writeLossSheets(put, state, y, mi, md, cur, M);

    // Key challenges
    put("Key Challenges", 4, 2, "Challenge");
    (mon.challenges || []).slice(0, 2).forEach((ch, i) => { if (!ch || !ch.title) return; put("Key Challenges", 5 + i, 1, pad(i + 1)); put("Key Challenges", 5 + i, 2, ch.title); (ch.points || []).slice(0, 3).forEach((p, k) => put("Key Challenges", 5 + i, 3 + k, p)); });

    const names = Object.keys(S);
    return { names, sheets: S, has: (s) => s in S, v: (s, rr2, cc2) => { const x = S[s]; if (!x) return null; const val = x[rr2 + ":" + cc2]; return val === undefined ? null : val; } };
  }

  // ---------- month-level modules shared by Weaving and Dyeing & Warping ----------
  const monRec = (state, y, i) => (state.months && state.months[ymKey(y, i)]) || null;
  const histRec = (state, y, i) => (state.history && state.history[ymKey(y, i)]) || null;
  function wasteOf(state, y, i, bl) {           // {U, T, pct} for one waste block, or null
    const r = monRec(state, y, i), e = r && g(r.waste, bl.title);
    if (e) { let U = 0, T = 0; bl.machines.forEach((m) => { const x = g(e, m) || {}; U += num(x.used); T += num(x.a) + num(x.b); }); if (U) return { pct: T / U }; }
    const h = histRec(state, y, i), v = h && g(h.waste, bl.title);
    return has(v) ? { pct: num(v) } : null;
  }
  function rejOf(state, y, i, bl, prodOf) {
    const r = monRec(state, y, i), e = r && g(r.rej, bl.title);
    if (e) { let T = 0; bl.faults.forEach((f) => bl.machines.forEach((m) => (T += num(g(e, f, m))))); const P = sum(bl.machines.map((m) => num(prodOf(m)))); if (T && P) return T / P; }
    const h = histRec(state, y, i), v = h && g(h.rej, bl.title);
    return has(v) ? num(v) : null;
  }
  function writeModules(put, state, y, mi, md, cur, M, U) {
    const C = state.config, mon = monRec(state, y, mi) || {};
    const prodNow = (m) => { const j = M.indexOf(m); return j < 0 ? 0 : cur.prod[j]; };
    // Wastage
    let wr = 3;
    (C.wasteBlocks || []).forEach((bl, k) => {
      const R0 = wr;
      put("Wastage", R0, 1, `${String.fromCharCode(65 + k)}. ${bl.title}`);
      [bl.mLab || "Machine", bl.used || "Yarn used (kg)", bl.a || "Waste A (kg)", bl.b || "Waste B (kg)", "Total waste (kg)", "Waste %", "Standard %"].forEach((h, i) => put("Wastage", R0 + 1, 1 + i, h));
      const e = g(mon.waste, bl.title) || {};
      bl.machines.forEach((m, j) => { const x = g(e, m) || {}; put("Wastage", R0 + 2 + j, 1, m); ["used", "a", "b"].forEach((f, q) => { if (has(x[f])) put("Wastage", R0 + 2 + j, 2 + q, num(x[f])); }); });
      put("Wastage", R0 + 2 + bl.machines.length, 1, bl.totalLabel || "Total"); put("Wastage", R0 + 2 + bl.machines.length, 7, num(bl.std));
      wr = R0 + 2 + bl.machines.length + 2;
    });
    if ((C.wasteBlocks || []).length) {
      const m0 = wr;
      put("Wastage", m0, 1, `${String.fromCharCode(65 + C.wasteBlocks.length)}. Monthly waste % ${y}`); put("Wastage", m0 + 1, 1, "Month");
      C.wasteBlocks.forEach((bl, k) => put("Wastage", m0 + 1, 2 + k, `${bl.short || bl.title} %`));
      for (let i = 0; i < 12; i++) { put("Wastage", m0 + 2 + i, 1, MONTHS[i]); if (i < mi) C.wasteBlocks.forEach((bl, k) => { const w = wasteOf(state, y, i, bl); if (w) put("Wastage", m0 + 2 + i, 2 + k, w.pct); }); }
    }
    // Rejection
    let rr = 3;
    (C.rejBlocks || []).forEach((bl, k) => {
      put("Rejection", rr, 1, `${String.fromCharCode(65 + k)}. ${bl.title}`);
      put("Rejection", rr + 1, 1, "Fault"); bl.machines.forEach((m, j) => put("Rejection", rr + 1, 2 + j, `${m} (${U})`)); put("Rejection", rr + 1, 2 + bl.machines.length, `Total (${U})`);
      const e = g(mon.rej, bl.title) || {};
      bl.faults.forEach((f, q) => { put("Rejection", rr + 2 + q, 1, f); bl.machines.forEach((m, j) => { const v = g(e, f, m); if (has(v)) put("Rejection", rr + 2 + q, 2 + j, num(v)); }); });
      const tr = rr + 2 + bl.faults.length;
      put("Rejection", tr, 1, `Total rejected (${U})`); put("Rejection", tr + 1, 1, `Production (${U})`); bl.machines.forEach((m, j) => put("Rejection", tr + 1, 2 + j, prodNow(m)));
      put("Rejection", tr + 2, 1, "Rejection %"); put("Rejection", tr + 3, 1, "Standard % (max)"); put("Rejection", tr + 3, 2 + bl.machines.length, num(bl.std));
      rr = tr + 5;
    });
    if ((C.rejBlocks || []).length) {
      put("Rejection", rr, 1, `${String.fromCharCode(65 + C.rejBlocks.length)}. Monthly rejection % ${y}`); put("Rejection", rr + 1, 1, "Month");
      C.rejBlocks.forEach((bl, k) => put("Rejection", rr + 1, 2 + k, `${bl.short || bl.title} %`));
      for (let i = 0; i < 12; i++) {
        put("Rejection", rr + 2 + i, 1, MONTHS[i]);
        if (i < mi) C.rejBlocks.forEach((bl, k) => { const x = md[i]; const v = rejOf(state, y, i, bl, (m) => { const j = M.indexOf(m); return x && j >= 0 ? x.prod[j] : 0; }); if (v !== null) put("Rejection", rr + 2 + i, 2 + k, v); });
      }
    }
    // Spare parts
    if (C.spares) {
      put("Spare Parts", 4, 1, "Item"); ["Category", "Unit", "Qty issued", `Unit price (${C.spareCurrency || "BDT"})`, `Value (${C.spareCurrency || "BDT"})`].forEach((h, i) => put("Spare Parts", 4, 2 + i, h));
      let q = 5; (mon.spares || []).forEach((it) => { if (!it || !it.item || !num(it.qty)) return; put("Spare Parts", q, 1, it.item); put("Spare Parts", q, 2, it.cat || "Others"); put("Spare Parts", q, 3, it.unit || "pcs"); put("Spare Parts", q, 4, num(it.qty)); put("Spare Parts", q, 5, num(it.price)); q++; });
      put("Spare Parts", q, 1, "Total");
      put("Spare Parts Monthly", 4, 1, "Month"); put("Spare Parts Monthly", 4, 2, `Spare parts cost (${C.spareCurrency || "BDT"})`);
      for (let i = 0; i < 12; i++) { put("Spare Parts Monthly", 5 + i, 1, MONTHS[i]); if (i < mi) { const r = monRec(state, y, i), h = histRec(state, y, i); const v = r && r.spares ? sum(r.spares.map((it) => num(it.qty) * num(it.price))) : h && has(h.spares) ? num(h.spares) : null; if (v !== null) put("Spare Parts Monthly", 5 + i, 2, v); } }
    }
  }

  // ---------- Finishing: loss inputs, processing chemical cost and rejection by month ----------
  function writeLossSheets(put, state, y, mi, md, cur, M) {
    const C = state.config, mon = monRec(state, y, mi) || {}, P = C.processes || [];
    const price = num(mon.price) || num(C.lossPrice);
    put("Loss Inputs", 3, 1, "Item"); put("Loss Inputs", 3, 2, "Value");
    const li = [["Fabric price (USD/yd)", price || null], ["Hourly production – finishing machines (yds/h)", num(C.lossRateFin) || null], ["Hourly production – Desize machine (yds/h)", num(C.lossRateDesize) || null]];
    const stopM = M.concat((C.procMachines || []).filter((m) => !/stenter/i.test(m)));
    stopM.forEach((m) => { const v = cur.days.map(({ r }) => g(r.stops, m)).filter((x) => has(x)); li.push([`Breakdown stops – ${m}`, v.length ? sum(v.map(num)) : null]); });
    li.forEach(([l, v], i) => { put("Loss Inputs", 4 + i, 1, l); if (v !== null) put("Loss Inputs", 4 + i, 2, v); });
    // processing chemical cost by month
    const areas = (C.chemAreas || []).filter((a) => !/stenter/i.test(a.name));
    const order = ["Sanforizing", "Desizing", "Over Dyeing", "RFD", "Mercerizing"];
    areas.sort((a, b) => order.findIndex((o) => a.name.startsWith(o)) - order.findIndex((o) => b.name.startsWith(o)));
    put("Chemical Cost Monthly", 4, 1, "Month");
    areas.forEach((a, k) => { put("Chemical Cost Monthly", 4, 2 + 2 * k, `${a.name} (USD)`); put("Chemical Cost Monthly", 4, 3 + 2 * k, `${a.name} (yds)`); });
    const priceOf = (ch) => num(g(C.prices, ch));
    for (let i = 0; i < 12; i++) {
      put("Chemical Cost Monthly", 5 + i, 1, MONTHS[i]);
      if (i > mi) continue;
      const x = i === mi ? cur : md[i], h = histRec(state, y, i);
      areas.forEach((a, k) => {
        let cost = null, yds = null;
        if (x && !x.fromHistory) {
          const ai = C.chemAreas.indexOf(a); cost = sum(a.chems.map((ch, ci) => x.chem[ai][ci] * priceOf(ch)));
          yds = a.prod === "finishing" ? x.total : num(x.proc[P.findIndex((p) => p.name === a.prod)]);
        } else if (h && h.procCost) { const e = g(h.procCost, a.name); if (e) { cost = has(e.cost) ? num(e.cost) : null; yds = has(e.yds) ? num(e.yds) : null; } if (yds === null && a.prod === "finishing" && x) yds = x.total; }
        if (cost !== null) put("Chemical Cost Monthly", 5 + i, 2 + 2 * k, cost);
        if (yds !== null) put("Chemical Cost Monthly", 5 + i, 3 + 2 * k, yds);
      });
    }
    // rejection by month
    ["Month", "Production (yds)", "Rejected (yds)", "Rejection %", "Fabric price (USD/yd)"].forEach((t, k) => put("Rejection Monthly", 4, 1 + k, t));
    for (let i = 0; i < 12; i++) {
      put("Rejection Monthly", 5 + i, 1, MONTHS[i]);
      if (i > mi) continue;
      const x = i === mi ? cur : md[i], r = monRec(state, y, i) || {}, h = histRec(state, y, i) || {};
      const rej = has(r.rejFin) ? num(r.rejFin) : has(h.rejFin) ? num(h.rejFin) : null, pc = has(h.rejPct) ? num(h.rejPct) : null, pr = has(r.price) ? num(r.price) : has(h.price) ? num(h.price) : null;
      if (x) put("Rejection Monthly", 5 + i, 2, x.total);
      if (rej !== null) put("Rejection Monthly", 5 + i, 3, rej); else if (pc !== null) put("Rejection Monthly", 5 + i, 4, pc);
      if (pr !== null) put("Rejection Monthly", 5 + i, 5, pr);
    }
  }

  // ---------- Dyeing & Warping (machines in groups Warping / Dyeing, metres) ----------
  function makeBookDW(state, y, mi) {
    const C = state.config, mach = C.machines, M = mach.map((m) => m.name), n = M.length, cats = C.cats, K = cats.length, U = C.unit || "m";
    const W = mach.map((m, j) => (/warp/i.test(m.group) ? j : -1)).filter((j) => j >= 0), D = mach.map((m, j) => (/dye/i.test(m.group) ? j : -1)).filter((j) => j >= 0);
    const cur = monthData(state, y, mi);
    if (!cur || cur.fromHistory) throw new Error(`No daily entries for ${MONTHS[mi]} ${y} yet.`);
    const mon = monRec(state, y, mi) || {};
    const S = {}; const put = (sh, r, c, v) => { if (v === undefined || v === null || v === "") return; (S[sh] = S[sh] || {})[r + ":" + c] = v; };
    const nW = W.length, nD = D.length, PCOL = (j) => (W.includes(j) ? 2 + W.indexOf(j) : 3 + nW + D.indexOf(j));
    // Setup
    put("Setup", 5, 2, C.company); put("Setup", 6, 2, C.dept || "Dyeing & Warping"); put("Setup", 7, 2, `${MONTHS[mi]} ${y}`); put("Setup", 8, 2, C.note || "Mill data");
    if (C.preparedBy) { put("Setup", 4, 1, "Prepared by"); put("Setup", 4, 2, C.preparedBy); }
    put("Setup", 9, 1, "Machine"); put("Setup", 9, 2, "Group"); put("Setup", 9, 3, `Daily target (${U})`); put("Setup", 9, 4, `Std speed (${U}/min)`);
    mach.forEach((m, j) => { put("Setup", 10 + j, 1, m.name); put("Setup", 10 + j, 2, m.group); put("Setup", 10 + j, 3, num(m.target)); put("Setup", 10 + j, 4, num(m.speed)); });
    put("Setup", 10 + n, 1, "Number of machines"); put("Setup", 10 + n, 2, n);
    const dr = 12 + n; put("Setup", dr, 1, `Month (${y})`); put("Setup", dr, 2, "Days");
    MONTHS.forEach((ml, i) => { put("Setup", dr + 1 + i, 1, ml); put("Setup", dr + 1 + i, 2, daysIn(y, i)); });
    // Daily
    put("Daily", 4, 1, "Date");
    W.forEach((j) => put("Daily", 4, PCOL(j), `${M[j]} prod (${U})`)); put("Daily", 4, 2 + nW, `Warping total (${U})`);
    D.forEach((j) => put("Daily", 4, PCOL(j), `${M[j]} prod (${U})`)); put("Daily", 4, 3 + nW + nD, `Dyeing total (${U})`);
    let c = 4 + nW + nD;
    const blk = M.map((m) => { const st = c; put("Daily", 3, st, m); cats.forEach((k) => put("Daily", 4, c++, `${k} (h)`)); const tc = c; put("Daily", 4, c++, "Down total (h)"); return { st, tc }; });
    const rc = c; put("Daily", 4, c++, "Remarks (optional)");
    cur.days.forEach(({ d, r }) => {
      const row = 4 + d; put("Daily", row, 1, `${pad(d)}/${pad(mi + 1)}/${String(y).slice(2)}`);
      M.forEach((m, j) => { const v = g(r.prod, m); if (has(v)) put("Daily", row, PCOL(j), num(v)); });
      M.forEach((m, j) => { let t = 0; cats.forEach((k, ki) => { const v = g(r.dt, m, k); if (has(v) && num(v)) { put("Daily", row, blk[j].st + ki, num(v)); t += num(v); } }); put("Daily", row, blk[j].tc, +t.toFixed(2)); });
      if (r.remarks) put("Daily", row, rc, String(r.remarks));
    });
    // Month Downtime
    put("Month Downtime", 4, 1, "Machine"); put("Month Downtime", 4, 2, "Group"); put("Month Downtime", 4, 3, `Production (${U})`);
    cats.forEach((k, ki) => put("Month Downtime", 4, 4 + ki, `${k} (h)`)); put("Month Downtime", 4, 4 + K, "Total downtime (h)");
    M.forEach((m, j) => { put("Month Downtime", 5 + j, 1, m); put("Month Downtime", 5 + j, 2, mach[j].group); put("Month Downtime", 5 + j, 3, cur.prod[j]); cats.forEach((_, ki) => put("Month Downtime", 5 + j, 4 + ki, +cur.catsByM[j][ki].toFixed(2))); });
    // months
    const md = []; for (let i = 0; i < mi; i++) md.push(monthData(state, y, i)); md.push(cur);
    put("Monthly Production", 4, 1, "Month"); M.forEach((m, j) => put("Monthly Production", 4, PCOL(j), `${m} (${U})`));
    put("Monthly Downtime", 4, 1, "Month"); cats.forEach((k, ki) => put("Monthly Downtime", 4, 2 + ki, k));
    md.forEach((x, i) => { put("Monthly Production", 5 + i, 1, MONTHS[i]); put("Monthly Downtime", 5 + i, 1, MONTHS[i]); if (!x) return; M.forEach((_, j) => put("Monthly Production", 5 + i, PCOL(j), x.prod[j])); cats.forEach((_, ki) => put("Monthly Downtime", 5 + i, 2 + ki, +num(x.cats[ki]).toFixed(2))); });
    // KPIs
    let r = 7;
    (C.kpis || []).forEach((k) => {
      put("Summary", r, 1, k.name); put("Summary", r, 2, k.rule); if (has(k.std)) put("Summary", r, 3, num(k.std)); put("Summary", r, 7, k.fmt || "p1");
      if (k.kind === "manual") { const mv = g(mon.kpi, k.name); if (has(mv)) put("Summary", r, 4, num(mv)); }
      r++;
    });
    put("Summary", r, 1, "KPIs met");
    // Production info (dyeing machines)
    if ((C.infoLabels || []).length) {
      put("Production Info", 4, 1, "Item"); D.forEach((j, k) => put("Production Info", 4, 2 + k, M[j]));
      C.infoLabels.forEach((l, q) => { put("Production Info", 5 + q, 1, l); D.forEach((j, k) => { const v = g(mon.info, l, M[j]); if (has(v)) put("Production Info", 5 + q, 2 + k, num(v)); }); });
    }
    writeModules(put, state, y, mi, md, cur, M, U);
    // Yearly + best + last 12 (warping and dyeing)
    const yrs = []; for (let yy = y - 6; yy < y; yy++) { const cfg = (C.yearly || []).find((x) => +x.year === yy); if (cfg) yrs.push(cfg); }
    yrs.slice(-6).forEach((x, i) => { put("Yearly Overview", 5 + i, 1, +x.year); put("Yearly Overview", 5 + i, 2, num(x.w)); put("Yearly Overview", 5 + i, 3, num(x.d)); put("Yearly Overview", 5 + i, 4, num(x.high)); put("Yearly Overview", 5 + i, 5, num(x.avg)); put("Yearly Overview", 5 + i, 6, x.remark || ""); });
    for (let k = 11, row = 5; k >= 0; k--, row++) {
      let yy = y, ii = mi - k; while (ii < 0) { ii += 12; yy--; }
      const x = yy === y && ii === mi ? cur : monthData(state, yy, ii), h = histRec(state, yy, ii);
      const wv = x && !x.fromHistory ? sum(W.map((j) => x.prod[j])) : x ? sum(W.map((j) => x.prod[j])) || num(h && h.w) : 0;
      const dv = x && !x.fromHistory ? sum(D.map((j) => x.prod[j])) : x ? sum(D.map((j) => x.prod[j])) || num(h && h.d) : 0;
      put("Last 12 Months", row, 1, `${MSHORT[ii]}'${String(yy).slice(2)}`); put("Last 12 Months", row, 2, wv); put("Last 12 Months", row, 3, dv);
    }
    // Chemicals (month entry per dyeing machine, kg; std per 1000 m)
    if ((C.chems || []).length) {
      put("Chemicals", 4, 1, "Chemical"); put("Chemicals", 4, 2, `Std (kg/1000 ${U})`); D.forEach((j, k) => put("Chemicals", 4, 3 + k, `${M[j]} (kg)`));
      C.chems.forEach((ch, q) => { put("Chemicals", 5 + q, 1, ch.name); put("Chemicals", 5 + q, 2, num(ch.std)); D.forEach((j, k) => { const v = g(mon.chem, ch.name, M[j]); put("Chemicals", 5 + q, 3 + k, num(v)); }); });
      put("Chemicals", 5 + C.chems.length, 1, "Total");
      const heads = (C.chemHeads && C.chemHeads.length === 7) ? C.chemHeads : C.chems.slice(0, 6).map((x) => x.name).concat(["Other chemicals"]);
      put("Chemicals Monthly", 4, 1, "Month"); heads.forEach((h, k) => put("Chemicals Monthly", 4, 2 + k, h));
      for (let i = 0; i < mi; i++) {
        put("Chemicals Monthly", 5 + i, 1, MONTHS[i]);
        const rec = monRec(state, y, i), h = histRec(state, y, i);
        let vals = null;
        if (rec && rec.chem) { const tot = C.chems.map((ch) => sum(D.map((j) => num(g(rec.chem, ch.name, M[j]))))); vals = tot.slice(0, 6).concat([sum(tot.slice(6))]); }
        else if (h && h.chemHeads) vals = heads.map((hd) => num(g(h.chemHeads, hd)));
        if (vals) vals.forEach((v, k) => put("Chemicals Monthly", 5 + i, 2 + k, v));
      }
    }
    put("Key Challenges", 4, 2, "Challenge");
    (mon.challenges || []).slice(0, 2).forEach((ch, i) => { if (!ch || !ch.title) return; put("Key Challenges", 5 + i, 1, pad(i + 1)); put("Key Challenges", 5 + i, 2, ch.title); (ch.points || []).slice(0, 3).forEach((p, k) => put("Key Challenges", 5 + i, 3 + k, p)); });
    const names = Object.keys(S);
    return { names, sheets: S, has: (s) => s in S, v: (s, r2, c2) => { const x = S[s]; if (!x) return null; const val = x[r2 + ":" + c2]; return val === undefined ? null : val; } };
  }

  // ---------- simple .xlsx writer (values only), so the data can be kept or dropped on the Report Builder ----------
  function colName(c) { let s = ""; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; }
  const xe = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  async function toXlsx(book, JSZip, order) {
    const zip = new JSZip(), names = order ? order.filter((n) => book.has(n)).concat(book.names.filter((n) => !order.includes(n))) : book.names;
    zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${names.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("")}</Types>`);
    zip.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
    zip.file("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${names.map((n, i) => `<sheet name="${xe(n)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("")}</sheets></workbook>`);
    zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${names.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join("")}<Relationship Id="rId${names.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`);
    zip.file("xl/styles.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf fontId="0"/><xf fontId="1" applyFont="1"/></cellXfs></styleSheet>`);
    names.forEach((n, i) => {
      const cells = book.sheets[n], rows = {};
      Object.entries(cells).forEach(([k, v]) => { const [r, c] = k.split(":").map(Number); (rows[r] = rows[r] || []).push([c, v]); });
      const body = Object.keys(rows).map(Number).sort((a, b) => a - b).map((r) => `<row r="${r}">${rows[r].sort((a, b) => a[0] - b[0]).map(([c, v]) => { const ref = colName(c) + r, st = r <= 4 ? ' s="1"' : ""; return typeof v === "number" ? `<c r="${ref}"${st}><v>${v}</v></c>` : `<c r="${ref}" t="inlineStr"${st}><is><t xml:space="preserve">${xe(v)}</t></is></c>`; }).join("")}</row>`).join("");
      zip.file(`xl/worksheets/sheet${i + 1}.xml`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols><col min="1" max="1" width="30" customWidth="1"/><col min="2" max="60" width="14" customWidth="1"/></cols><sheetData>${body}</sheetData></worksheet>`);
    });
    return zip.generateAsync({ type: "uint8array" });
  }

  // ---------- put a looping, muted video on the title slide (behind nothing, over the cover photo) ----------
  async function addCoverVideo(pptx, video, poster, JSZip, posterExt = "jpeg") {
    const zip = await JSZip.loadAsync(pptx);
    zip.file("ppt/media/cover_video.mp4", video); zip.file("ppt/media/cover_poster." + posterExt, poster);
    let ct = await zip.file("[Content_Types].xml").async("string");
    if (!/Extension="mp4"/.test(ct)) ct = ct.replace("<Default ", '<Default Extension="mp4" ContentType="video/mp4"/><Default ');
    if (!new RegExp('Extension="' + posterExt + '"').test(ct)) ct = ct.replace("<Default ", `<Default Extension="${posterExt}" ContentType="image/${posterExt === "jpg" ? "jpeg" : posterExt}"/><Default `);
    zip.file("[Content_Types].xml", ct);
    const rp = "ppt/slides/_rels/slide1.xml.rels";
    let rels = await zip.file(rp).async("string");
    rels = rels.replace("</Relationships>", `<Relationship Id="rId901" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/cover_poster.${posterExt}"/><Relationship Id="rId902" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/video" Target="../media/cover_video.mp4"/><Relationship Id="rId903" Type="http://schemas.microsoft.com/office/2007/relationships/media" Target="../media/cover_video.mp4"/></Relationships>`);
    zip.file(rp, rels);
    let sx = await zip.file("ppt/slides/slide1.xml").async("string");
    const pic = `<p:pic><p:nvPicPr><p:cNvPr id="900" name="Cover video" descr="Denim fabric running through the finishing machine"><a:hlinkClick r:id="" action="ppaction://media"/></p:cNvPr><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr><a:videoFile r:link="rId902"/><p:extLst><p:ext uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}"><p14:media xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" r:embed="rId903"/></p:ext></p:extLst></p:nvPr></p:nvPicPr><p:blipFill><a:blip r:embed="rId901"/><a:srcRect/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="7406640" y="0"/><a:ext cx="4785055" cy="6858000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
    sx = sx.replace("</p:grpSpPr>", "</p:grpSpPr>" + pic);
    const timing = `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst><p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst><p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="5" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="afterEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="6" dur="indefinite" fill="hold"/><p:tgtEl><p:spTgt spid="900"/></p:tgtEl></p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq><p:video><p:cMediaNode vol="80000" mute="1"><p:cTn id="7" repeatCount="indefinite" fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="900"/></p:tgtEl></p:cMediaNode></p:video></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;
    sx = sx.replace(/<p:timing>[\s\S]*?<\/p:timing>/, "").replace("</p:clrMapOvr>", "</p:clrMapOvr>" + timing);
    zip.file("ppt/slides/slide1.xml", sx);
    // repack the way PowerPoint writes files: [Content_Types].xml first, no folder entries, everything compressed
    const out = new JSZip(), names = Object.keys(zip.files).filter((n) => !zip.files[n].dir);
    names.sort((a2, b2) => (a2 === "[Content_Types].xml" ? -1 : b2 === "[Content_Types].xml" ? 1 : 0));
    for (const n of names) out.file(n, await zip.file(n).async("uint8array"), { createFolders: false });
    return out.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 }, mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation" });
  }

  const api = { addCoverVideo, MONTHS, MSHORT, sk, num, has, ymKey, dayKey, daysIn, monthData, makeBook, toXlsx, SHEET_ORDER: ["Setup", "Summary", "Daily", "Month Downtime", "Monthly Production", "Monthly Downtime", "Yearly Overview", "Last 12 Months", "Processing Daily", "Processing", "Chemicals", "Chemicals Monthly", "Loss Inputs", "Chemical Cost Monthly", "Rejection Monthly", "Key Challenges"] };
  if (typeof module !== "undefined" && module.exports) module.exports = api; else root.FinBook = api;
})(typeof window !== "undefined" ? window : globalThis);
