/* Report Builder core: read a department workbook (.xlsx), validate it, build the PowerPoint.
   Runs in the browser (JSZip + PptxGenJS globals) and in Node (for testing). */
(function (root) {
  "use strict";
  const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
  const MSHORT = MONTHS.map((m) => m.slice(0, 3));

  // ---------------- minimal .xlsx reader ----------------
  const ent = (s) => s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (_, d) => String.fromCharCode(+d)).replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCharCode(parseInt(h, 16))).replace(/&amp;/g, "&");
  const texts = (xml) => { let out = "", m; const re = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>|<t(?:\s[^>]*)?\/>/g; while ((m = re.exec(xml))) out += m[1] ? ent(m[1]) : ""; return out; };
  function colNum(ref) { const m = /^([A-Z]+)(\d+)$/.exec(ref); let c = 0; for (const ch of m[1]) c = c * 26 + ch.charCodeAt(0) - 64; return [c, +m[2]]; }

  async function readXlsx(data, JSZip) {
    const zip = await JSZip.loadAsync(data);
    const get = async (p) => { const f = zip.file(p); return f ? f.async("string") : null; };
    const wbx = await get("xl/workbook.xml");
    if (!wbx) throw new Error("This does not look like an Excel (.xlsx) file.");
    const rels = await get("xl/_rels/workbook.xml.rels");
    const relMap = {}; let m;
    const rre = /<Relationship\b[^>]*>/g;
    while ((m = rre.exec(rels))) { const id = /Id="([^"]+)"/.exec(m[0])[1], t = /Target="([^"]+)"/.exec(m[0])[1]; relMap[id] = t.replace(/^\/?xl\//, "").replace(/^\//, ""); }
    const ss = [], ssx = await get("xl/sharedStrings.xml");
    if (ssx) { const sre = /<si>([\s\S]*?)<\/si>/g; while ((m = sre.exec(ssx))) ss.push(texts(m[1])); }
    const sheets = {}, names = [];
    const sre2 = /<sheet\b[^>]*>/g;
    while ((m = sre2.exec(wbx))) {
      const name = ent(/name="([^"]*)"/.exec(m[0])[1]), rid = /r:id="([^"]+)"/.exec(m[0])[1];
      names.push(name);
      const xml = await get("xl/" + relMap[rid]);
      const cells = {};
      const cre = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g; let cm;
      while ((cm = cre.exec(xml || ""))) {
        const attrs = cm[1], body = cm[2] || "";
        const ref = /r="([A-Z]+\d+)"/.exec(attrs); if (!ref) continue;
        const t = (/t="([^"]+)"/.exec(attrs) || [])[1];
        const vm = /<v>([\s\S]*?)<\/v>/.exec(body);
        let v = null;
        if (t === "s") v = vm ? ss[+vm[1]] : null;
        else if (t === "inlineStr") v = texts(body);
        else if (t === "str") v = vm ? ent(vm[1]) : null;
        else if (t === "b") v = vm ? vm[1] === "1" : null;
        else if (t === "e") v = null;
        else v = vm ? +vm[1] : null;
        const [c, r] = colNum(ref[1]);
        cells[r + ":" + c] = v;
      }
      sheets[name] = cells;
    }
    return {
      names,
      has: (s) => s in sheets,
      v: (s, r, c) => { const x = sheets[s]; if (!x) return null; const val = x[r + ":" + c]; return val === undefined ? null : val; },
    };
  }

  // ---------------- extract ----------------
  const isNum = (x) => typeof x === "number" && isFinite(x);
  const nz = (x) => (isNum(x) ? x : 0);

  function extract(b) {
    const warn = [];
    const need = ["Setup", "Daily", "Month Downtime", "Monthly Production", "Monthly Downtime", "Summary", "Yearly Overview", "Last 12 Months"];
    const miss = need.filter((s) => !b.has(s));
    if (miss.length) throw new Error("Missing sheet(s): " + miss.join(", ") + ". Use the department workbook made for the Report Builder.");
    const S = (r, c) => b.v("Setup", r, c);
    const dep = String(S(6, 2) || "").trim();
    const company = String(S(5, 2) || "Salek Textile Limited (Fabric Unit)");
    const monthLabel = String(S(7, 2) || "").trim();
    const note = String(S(8, 2) || "");
    const mm = /([A-Za-z]+)\s+(\d{4})/.exec(monthLabel);
    if (!mm) throw new Error("Setup › Report month must look like 'October 2026'.");
    const mi = MONTHS.findIndex((x) => x.toLowerCase().startsWith(mm[1].toLowerCase().slice(0, 3)));
    const year = +mm[2];
    if (mi < 0) throw new Error("Could not read the month name in Setup › Report month.");
    if (/dyeing/i.test(dep) && /warping/i.test(dep)) return { d: extractDW(b, { warn, dep, company, monthLabel, note, mi, year }), warn };
    const M = [], T = [];
    for (let r = 10; r < 20; r++) { const a = S(r, 1); if (a === null || a === "Number of machines") break; M.push(String(a)); T.push(nz(S(r, 2))); }
    const n = M.length;
    if (!n) throw new Error("No machines found on Setup (from row 10).");
    let dr = 0; for (let r = 10; r < 40; r++) if (S(r, 1) === "Month (2026)" || /^Month/.test(String(S(r, 1) || ""))) { dr = r; break; }
    const DAYS = MONTHS.map((_, i) => nz(S(dr + 1 + i, 2)) || [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][i]);
    const days = DAYS[mi];
    const F = dep.toLowerCase() === "finishing";
    const unit = { Warping: "machine", Dyeing: "slasher range", Weaving: "shed", Finishing: "sanforizing range" }[dep] || "machine";

    // daily
    const daily = [];
    const dBlocks = readBlocks(b, "Daily");
    const pCol = M.map((m, j) => findCol(b, "Daily", new RegExp("^" + m.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") + " prod")) || 2 + j);
    const dCol = M.map((m, j) => (dBlocks[m] ? dBlocks[m].total : 3 + n + j));
    const rCol = findCol(b, "Daily", /^(Remarks|Cause)/i) || 3 + 3 * n, sCol = findCol(b, "Daily", /^Source/i) || 4 + 3 * n, smpCol = findCol(b, "Daily", /^Sample finished/i);
    let sampleYds = 0;
    for (let r = 5; r <= 35; r++) {
      const date = b.v("Daily", r, 1);
      const prod = M.map((_, j) => b.v("Daily", r, pCol[j])), dt = M.map((_, j) => b.v("Daily", r, dCol[j]));
      const any = prod.some(isNum) || dt.some(isNum);
      if (!date && !any) continue;
      const day = r - 4;
      if (day > days) { if (prod.some((x) => nz(x) > 0) || dt.some((x) => nz(x) > 0)) warn.push(`Daily row ${r}: day ${day} is past the end of ${MONTHS[mi]}; ignored.`); continue; }
      if (!any) { warn.push(`Daily: no figures for ${date || "day " + day}.`); }
      dt.forEach((x, j) => { if (isNum(x) && (x < 0 || x > 24)) warn.push(`Daily ${date}: ${M[j]} downtime ${x} h is outside 0–24.`); });
      if (smpCol) sampleYds += nz(b.v("Daily", r, smpCol));
      daily.push({ day, date: String(date || ""), prod: prod.map(nz), dt: dt.map(nz), run: dt.map((x) => 24 - nz(x)), total: prod.reduce((a, x) => a + nz(x), 0), cause: String(b.v("Daily", r, rCol) || ""), real: /mill/i.test(String(b.v("Daily", r, sCol) || "")) });
    }
    if (daily.length < days) warn.push(`Daily: ${daily.length} of ${days} days have rows.`);
    const prodM = M.map((_, j) => daily.reduce((a, x) => a + x.prod[j], 0));
    const dtM = M.map((_, j) => +daily.reduce((a, x) => a + x.dt[j], 0).toFixed(2));
    const total = prodM.reduce((a, x) => a + x, 0);
    if (!total) throw new Error("The Daily sheet has no production figures.");
    const hrs = days * 24;

    // month downtime split
    const cats = [];
    for (let c = 3; c < 20; c++) { const h = String(b.v("Month Downtime", 4, c) || ""); if (!h || /^Total/i.test(h)) break; cats.push(h.replace(/\s*\(h\)\s*$/, "")); }
    const K = cats.length;
    const cat = M.map((_, j) => cats.map((_, k) => nz(b.v("Month Downtime", 5 + j, 3 + k))));
    cat.forEach((row, j) => { const s = row.reduce((a, x) => a + x, 0); if (Math.abs(s - dtM[j]) > 0.5) warn.push(`Month Downtime: ${M[j]} categories add to ${s.toFixed(1)} h but Daily shows ${dtM[j].toFixed(1)} h.`); });
    const catTot = cats.map((_, k) => +cat.reduce((a, r) => a + r[k], 0).toFixed(2));
    const monthlyT = /monthly/i.test(String(S(9, 2) || ""));   // Setup B9 "Monthly target" = fixed per month
    const target = T.map((t) => (monthlyT ? t : t * days));

    // months
    const tcol = 2 + n, months = [];
    for (let i = 0; i <= mi; i++) {
      let p, dtt, mc;
      if (i === mi) { p = prodM; dtt = +dtM.reduce((a, x) => a + x, 0).toFixed(1); mc = catTot; }
      else {
        p = M.map((_, j) => nz(b.v("Monthly Production", 5 + i, 2 + j)));
        mc = cats.map((_, k) => nz(b.v("Monthly Downtime", 5 + i, 2 + k)));
        dtt = mc.reduce((a, x) => a + x, 0) || nz(b.v("Monthly Production", 5 + i, tcol + 3));
        if (!p.some((x) => x)) warn.push(`Monthly Production: no figures for ${MONTHS[i]}.`);
      }
      const tot = p.reduce((a, x) => a + x, 0);
      months.push({ m: MSHORT[i], ml: MONTHS[i], prod: p, total: tot, dt_total: dtt, cats: mc, dt_pct: dtt / (DAYS[i] * 24 * n) });
    }
    const ytd = { total: months.reduce((a, m) => a + m.total, 0), per: M.map((_, j) => months.reduce((a, m) => a + m.prod[j], 0)), dt: months.reduce((a, m) => a + m.dt_total, 0) };
    const prev = mi > 0 ? { dt: months[mi - 1].dt_total, total: months[mi - 1].total } : { dt: 0, total: 0 };

    // KPIs
    const run = M.map((_, j) => hrs - dtM[j]);
    const eff = run.reduce((a, x) => a + x, 0) / (hrs * n);
    const kpis = [];
    for (let r = 7; r < 30; r++) {
      const nm = b.v("Summary", r, 1); if (!nm || nm === "KPIs met") break;
      const rule = String(b.v("Summary", r, 2) || "≥"), std = nz(b.v("Summary", r, 3));
      let act = b.v("Summary", r, 4);
      if (nm === "Production achievement") act = total / target.reduce((a, x) => a + x, 0);
      else if (nm === "Run-time efficiency") act = eff;
      else if (nm === "Downtime (all causes)") act = 1 - eff;
      const fc = String(b.v("Summary", r, 7) || "p1");
      const fmt = /^p\d$/.test(fc) ? fc : +fc;
      if (!isNum(act)) { warn.push(`Summary: no value for KPI “${nm}”.`); continue; }
      kpis.push({ kpi: String(nm), rule, std, act, fmt, met: rule === "≥" ? act >= std : act <= std });
    }

    // yearly
    const yearly = [];
    for (let r = 5; r <= 10; r++) { const y = b.v("Yearly Overview", r, 1); if (!y) continue; yearly.push({ year: +y, prod: nz(b.v("Yearly Overview", r, 2)), high: nz(b.v("Yearly Overview", r, 3)), avg: nz(b.v("Yearly Overview", r, 4)), remark: String(b.v("Yearly Overview", r, 5) || "") }); }
    const best = months.reduce((a, m) => (m.total > a.total ? m : a));
    yearly.push({ year, prod: ytd.total, high: best.total, avg: Math.round(ytd.total / months.length), remark: `January–${MONTHS[mi]}` });
    const past = yearly.slice(0, -1);
    const peak = past.length ? past.reduce((a, y) => (y.prod > a.prod ? y : a)) : yearly[yearly.length - 1];
    let bm = { v: nz(b.v("Yearly Overview", 16, 2)), label: String(b.v("Yearly Overview", 16, 3) || "") };
    if (best.total > bm.v || !bm.v) bm = { v: best.total, label: `${best.ml} ${year}` };

    // last 12
    const last12 = [];
    for (let r = 5; r <= 16; r++) { const l = b.v("Last 12 Months", r, 1); if (l === null) continue; last12.push([String(l), nz(b.v("Last 12 Months", r, 2))]); }
    if (last12.length) { const lastL = last12[last12.length - 1][0]; if (!lastL.toLowerCase().startsWith(MSHORT[mi].toLowerCase())) warn.push(`Last 12 Months: the last row is ${lastL}; shift the list so it ends with ${MSHORT[mi]}.`); else last12[last12.length - 1][1] = total; }

    // causes
    const counts = {};
    daily.forEach((x) => x.cause.split(",").map((p) => p.trim()).filter(Boolean).forEach((p) => {
      let k = /^(C|B)-(M|E)/.test(p) || /breakdown/i.test(p) ? "Machine breakdown" : p.replace(/\s*\(.*?\)\s*/g, "").trim();
      if (/^lunch/i.test(k)) return;
      counts[k] = (counts[k] || 0) + 1;
    }));
    let top_causes = Object.entries(counts).sort((a, b2) => b2[1] - a[1]).slice(0, 4);
    if (!top_causes.length && Object.keys(dBlocks).length) top_causes = catDays(b, "Daily", dBlocks, M, daily.map((x) => x.day + 4));

    // changeovers: Summary block titled "X. Changeovers" (header row, then Area | Changeovers | Process change (h) | Average (min) | Standard (min))
    const chg = [];
    for (let r = 20; r < 80; r++) if (/^[A-Z]\.\s*Change\s?-?overs?/i.test(String(b.v("Summary", r, 1) || ""))) {
      for (let k = r + 2; k < r + 12; k++) { const a = b.v("Summary", k, 1); if (a === null || a === "") break; const n2 = nz(b.v("Summary", k, 2)), h2 = nz(b.v("Summary", k, 3)), sv = b.v("Summary", k, 5); if (!n2) { warn.push(`Summary: no number of changeovers for “${a}”.`); continue; } chg.push({ area: String(a), n: n2, h: h2, avg: (h2 * 60) / n2, std: isNum(sv) && sv > 0 ? sv : null, rem: String(b.v("Summary", k, 6) ?? "").trim() }); }
      break;
    }
    let preparedBy = ""; for (let r = 1; r < 40; r++) if (/^Prepared by/i.test(String(S(r, 1) || ""))) { preparedBy = String(S(r, 2) || "").trim(); break; }
    const d = { preparedBy, chg, sampleYds: smpCol ? sampleYds : null, cats, name: dep, company, monthLabel, mi, year, days, hrs, note, machines: M, unit, finishing: F, daily, months, ytd, prev, kpis, yearly, peak_year: { year: peak.year, v: peak.prod }, best_month: bm, last12, top_causes,
      oct: { prod: prodM, total, dt: dtM, run, target, target_total: target.reduce((a, x) => a + x, 0), cat, cat_total: catTot, dt_pct: dtM.map((x) => x / hrs), dt_total: +dtM.reduce((a, x) => a + x, 0).toFixed(1) } };

    // chemicals
    if (b.has("Chemicals")) {
      const rows = [];
      const perYd = /^Qty/i.test(String(b.v("Chemicals", 4, 2) || ""));   // Chemical | Qty (kg) | Standard (kg/yd) | Actual (kg/yd)
      d.chemPerYd = perYd;
      for (let r = 5; r < 80; r++) if (String(b.v("Chemicals", r, 1) || "") === "Chemicals by area") {
        d.chemAreas = [];
        for (let q = r + 2; q < r + 20; q++) { const a = b.v("Chemicals", q, 1); if (!a) break; d.chemAreas.push({ name: String(a), prod: nz(b.v("Chemicals", q, 2)), kg: nz(b.v("Chemicals", q, 3)), cost: /USD|cost/i.test(String(b.v("Chemicals", r + 1, 5) || "")) ? nz(b.v("Chemicals", q, 5)) : 0, stdUsd: /standard/i.test(String(b.v("Chemicals", r + 1, 7) || "")) && isNum(b.v("Chemicals", q, 7)) && b.v("Chemicals", q, 7) > 0 ? b.v("Chemicals", q, 7) : null }); }
        break;
      }
      for (let r = 5; r < 120; r++) if (String(b.v("Chemicals", r, 1) || "") === "Chemicals by process") {
        d.chemProc = [];
        for (let q = r + 2; q < r + 80; q++) { const a = b.v("Chemicals", q, 1), c2 = b.v("Chemicals", q, 2); if (!a || !c2) break; const sv = b.v("Chemicals", q, 6); d.chemProc.push({ area: String(a), chem: String(c2), kg: nz(b.v("Chemicals", q, 3)), prod: nz(b.v("Chemicals", q, 4)), std: isNum(sv) && sv > 0 ? sv : null, cost: nz(b.v("Chemicals", q, 7)) }); }
        break;
      }
      for (let r = 5; r < 40; r++) {
        const nm = b.v("Chemicals", r, 1); if (!nm || nm === "Total") break;
        if (perYd) { const tot = nz(b.v("Chemicals", r, 2)), std = nz(b.v("Chemicals", r, 3)), act = total ? tot / total : 0; rows.push({ chem: String(nm), std, per: [], total: tot, act, var: std ? act / std - 1 : 0 }); continue; }
        const std = nz(b.v("Chemicals", r, 2)), per = M.map((_, j) => nz(b.v("Chemicals", r, 3 + j))), tot = per.reduce((a, x) => a + x, 0), act = tot / total * 1000;
        rows.push({ chem: String(nm), std, per, total: tot, act, var: std ? act / std - 1 : 0 });
      }
      d.chem = rows;
      d.chem_trend = months.map((m, i) => {
        const kg = i === mi ? rows.reduce((a, x) => a + x.total, 0) : nz(b.v("Chemicals Monthly", 5 + i, 2));
        return { m: m.m, kg, prod: m.total, per: m.total ? kg / m.total * 1000 : 0 };
      });
    }
    // spares
    if (b.has("Spare Parts")) {
      const items = [];
      for (let r = 5; r < 60; r++) {
        const it = b.v("Spare Parts", r, 1); if (it === "Total") break; if (!it) continue;
        const qty = nz(b.v("Spare Parts", r, 4)), price = nz(b.v("Spare Parts", r, 5));
        items.push({ item: String(it), cat: String(b.v("Spare Parts", r, 2) || ""), unit: String(b.v("Spare Parts", r, 3) || ""), qty, price, value: qty * price });
      }
      d.spares = items;
      const tv = items.reduce((a, x) => a + x.value, 0);
      d.spares_trend = months.map((m, i) => { const v = i === mi ? tv : nz(b.v("Spare Parts Monthly", 5 + i, 2)); return { m: m.m, cost: v, prod: m.total, per: m.total ? v / m.total * 1000 : 0 }; });
      const cats = {}; items.forEach((x) => (cats[x.cat] = (cats[x.cat] || 0) + x.value));
      d.spares_top = Object.entries(cats).sort((a, b2) => b2[1] - a[1])[0] || ["–", 0];
    }
    // processing
    if (b.has("Processing")) {
      const names = []; for (let c = 2; c <= 7; c++) names.push(String(b.v("Processing", 4, c)));
      d.proc_names = names;
      d.procMach = names.map((nm) => (/heat/i.test(nm) ? "Stenter" : "Desize machine"));
      for (let r = 18; r < 45; r++) if (String(b.v("Processing", r, 1) || "") === "Process" && /machine/i.test(String(b.v("Processing", r, 2) || ""))) {
        for (let k = 1; k <= names.length; k++) { const nm = String(b.v("Processing", r + k, 1) || ""), m = String(b.v("Processing", r + k, 2) || ""), j = names.indexOf(nm); if (j >= 0 && m) d.procMach[j] = m; }
        break;
      }
      d.proc = months.map((_, i) => names.map((__, j) => nz(b.v("Processing", 5 + i, 2 + j))));
      if (!d.proc[mi].some((x) => x)) warn.push(`Processing: no figures for ${MONTHS[mi]}.`);
      if (b.has("Processing Daily")) {
        const hdc = {}; for (let c = 2; c < 40; c++) { const h = String(b.v("Processing Daily", 4, c) || ""); if (h) hdc[h] = c; }
        const pBlocks = readBlocks(b, "Processing Daily");
        const prodC = names.map((nm) => hdc[`${nm} (yds)`]), dtC = names.map((nm) => (pBlocks[nm] ? pBlocks[nm].total : hdc[`${nm} DT (h)`]));
        const dp = names.map(() => 0), dd = names.map(() => 0), run = names.map(() => 0); let entered = 0;
        for (let r = 5; r < 5 + days; r++) {
          let any = false;
          names.forEach((nm, j) => {
            const p = prodC[j] ? b.v("Processing Daily", r, prodC[j]) : null, t = dtC[j] ? b.v("Processing Daily", r, dtC[j]) : null;
            if (isNum(p)) { dp[j] += p; run[j]++; any = true; }
            if (isNum(t)) { dd[j] += t; any = true; if (t < 0 || t > 24) warn.push(`Processing Daily row ${r}: ${nm} downtime ${t} h is outside 0–24.`); }
          });
          if (any) entered++;
        }
        if (entered < days) warn.push(`Processing Daily: ${entered} of ${days} days have figures.`);
        const sheetRow = names.map((_, j) => b.v("Processing", 5 + mi, 2 + j));
        d.proc[mi] = sheetRow.some((x) => isNum(x) && x > 0) ? sheetRow.map(nz) : dp;
        d.procDT = dd.some((x) => x) ? dd : null; d.procRunDays = run;
        // downtime is recorded per back-process machine (blocks whose name is not a process)
        const sumCol = (col) => { let t = 0; if (col) for (let r = 5; r < 5 + days; r++) t += nz(b.v("Processing Daily", r, col)); return t; };
        const mNames = Object.keys(pBlocks).filter((k) => !names.includes(k));
        if (mNames.length) {
          d.procMachines = mNames.map((m) => ({ name: m, cats: d.cats.map((k) => sumCol(pBlocks[m].cats[k])), total: sumCol(pBlocks[m].total) }));
          d.procMachines.forEach((m) => { const s2 = m.cats.reduce((a, x) => a + x, 0); if (Math.abs(s2 - m.total) > 0.5) warn.push(`Processing Daily: ${m.name} categories add to ${s2.toFixed(1)} h but 'Down total' shows ${m.total.toFixed(1)} h.`); });
          d.procDT = null;
        }
      }
      const chem = {};
      if (b.has("Back Process Chem")) {
        let cur = null;
        for (let r = 4; r < 80; r++) {
          const a = b.v("Back Process Chem", r, 1);
          if (a && names.includes(String(a))) { cur = String(a); chem[cur] = []; continue; }
          if (!cur || a === "Chemical") continue;
          if (!a) { cur = null; continue; }
          const std = nz(b.v("Back Process Chem", r, 2)), kg = nz(b.v("Back Process Chem", r, 3));
          chem[cur].push({ chem: String(a), std, kg });
        }
      }
      d.back = ["Hot Wash", "Desizing", "RFD", "Over Dyeing"].filter((x) => names.includes(x)).map((nm) => {
        const j = names.indexOf(nm), series = d.proc.map((r) => r[j]), o = series[mi];
        const prevs = series.slice(0, mi), avg = prevs.length ? prevs.reduce((a, x) => a + x, 0) / prevs.length : 0;
        return { name: nm, series, oct: o, sep: mi ? series[mi - 1] : 0, ytd: series.reduce((a, x) => a + x, 0), avg,
          chems: (chem[nm] || []).map((c) => ({ ...c, act: o ? c.kg / o * 1000 : 0, var: o && c.std ? (c.kg / o * 1000) / c.std - 1 : 0 })) };
      });
    }
    // challenges
    d.challenges = [];
    if (b.has("Key Challenges")) for (let r = 5; r <= 6; r++) { const t = b.v("Key Challenges", r, 2); if (!t) continue; d.challenges.push([String(t), [3, 4, 5].map((c) => b.v("Key Challenges", r, c)).filter((x) => x).map(String)]); }
    d.waste = readWaste(b, mi, warn); d.rej = readRej(b, mi, warn);
    readLoss(b, d, warn);
    return { d, warn };
  }

  // ---------------- losses, processing cost and rejection by month (optional sheets) ----------------
  function readLoss(b, d, warn) {
    const T2 = (x) => (x === null || x === undefined ? "" : String(x).trim()), sumA = (a) => a.reduce((x, y) => x + (y || 0), 0);
    if (b.has("Loss Inputs")) {
      const li = []; for (let r = 4; r < 60; r++) { const l = T2(b.v("Loss Inputs", r, 1)); if (l) li.push([l, b.v("Loss Inputs", r, 2)]); }
      const find = (re) => { const x = li.find(([l]) => re.test(l)); return x ? x[1] : null; };
      const price = nz(find(/^Fabric price/i)), rFin = nz(find(/^Hourly production.*finishing/i)), rDes = nz(find(/^Hourly production.*desize/i));
      const rate = (m) => (/desize|process/i.test(m) ? rDes : rFin);
      const bI = d.cats.map((c, k) => (/^(mechanical|electrical|utility)$/i.test(c) ? k : -1)).filter((k) => k >= 0);
      const lm = d.machines.map((m, j) => ({ name: m, cats: bI.map((k) => d.oct.cat[j][k]) }));
      (d.procMachines || []).filter((m) => !/stenter/i.test(m.name)).forEach((m) => lm.push({ name: m.name, cats: bI.map((k) => m.cats[k]) }));
      lm.forEach((m) => { m.hours = sumA(m.cats); m.rate = rate(m.name); const st = find(new RegExp("^Breakdown stops.*" + m.name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "i")); m.stops = isNum(st) ? st : null; m.lostYds = m.hours * m.rate; m.lostUsd = m.lostYds * price; });
      const chg = (d.chg || []).map((c) => { const ex = c.std !== null ? Math.max(0, c.avg - c.std) : null, exH = ex !== null ? (ex * c.n) / 60 : null, r = rate(c.area); return { ...c, exMin: ex, exH, rate: r, lostYds: exH !== null ? exH * r : null, lostUsd: exH !== null ? exH * r * price : null }; });
      if (!price) warn.push("Loss Inputs: no fabric price – the loss slides show hours and yards only.");
      d.loss = { price, rFin, rDes, bcats: bI.map((k) => d.cats[k]), machines: lm, chg };
    }
    if (b.has("Chemical Cost Monthly")) {
      const procs = []; for (let c = 2; c < 30; c += 2) { const h = T2(b.v("Chemical Cost Monthly", 4, c)).replace(/\s*\(USD\)\s*$/i, ""); if (!h) break; procs.push({ name: h, c }); }
      const rows = MONTHS.map((_, i) => ({ m: i, cost: procs.map((p) => b.v("Chemical Cost Monthly", 5 + i, p.c)), yds: procs.map((p) => b.v("Chemical Cost Monthly", 5 + i, p.c + 1)) }));
      if (procs.length) d.costMonthly = { procs: procs.map((p) => p.name), rows };
    }
    if (b.has("Rejection Monthly")) {
      const rows = []; for (let i = 0; i < 12; i++) { const r = 5 + i, prod = b.v("Rejection Monthly", r, 2), rj = b.v("Rejection Monthly", r, 3), pc = b.v("Rejection Monthly", r, 4), pr = b.v("Rejection Monthly", r, 5); const p = isNum(rj) && isNum(prod) && prod ? rj / prod : isNum(pc) ? pc : null; if (p === null) continue; rows.push({ m: i, prod: isNum(prod) ? prod : null, rej: isNum(rj) ? rj : isNum(pc) && isNum(prod) ? pc * prod : null, est: !isNum(rj), pct: p, price: isNum(pr) && pr ? pr : null }); }
      if (rows.length) d.rejMonthly = rows;
    }
  }

  // ---------------- re-order / drop slides of a finished deck by their titles ----------------
  const FIN_PLAN = {
    order: [/^KPIs against standard/i, /^Production by sanforizing range/i, /^Daily production/i, /^Monthly production,/i, /^Processing production/i, /^Machine wise production/i, /^Breakdown loss/i, /^Changeover time above/i, /^Processing chemical cost/i, /^Finished fabric rejection by month/i, "*", /^Key challenges/i],
    drop: [/downtime by category/i, /back-process downtime/i, /chemical consumption/i],
    plainEyebrows: true,
  };
  async function arrangeDeck(bytes, JSZip, plan) {
    const zip = await JSZip.loadAsync(bytes);
    let pres = await zip.file("ppt/presentation.xml").async("string"), prels = await zip.file("ppt/_rels/presentation.xml.rels").async("string"), ct = await zip.file("[Content_Types].xml").async("string");
    const relT = {}; for (const m of prels.matchAll(/<Relationship Id="(rId\d+)"[^>]*?Target="([^"]+)"/g)) relT[m[1]] = m[2];
    const ids = [...pres.matchAll(/<p:sldId id="(\d+)" r:id="(rId\d+)"\/>/g)].map((m) => ({ tag: m[0], id: m[1], rid: m[2], path: "ppt/" + relT[m[2]].replace(/^\//, "").replace(/^ppt\//, "") }));
    const txt = (x) => [...x.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1]).join("");
    for (const sl of ids) { const x = await zip.file(sl.path).async("string"); const i = x.search(/type="title"/); sl.title = i < 0 ? "" : txt(x.slice(i, x.indexOf("</p:sp>", i))).replace(/&amp;/g, "&"); }
    const keep = ids.filter((sl, i) => i === 0 || !plan.drop.some((rx) => rx.test(sl.title))), drop = ids.filter((sl) => !keep.includes(sl));
    const placed = [keep[0]], rest = keep.slice(1);
    const take = (rx) => rest.filter((sl) => !placed.includes(sl) && rx.test(sl.title)).forEach((sl) => placed.push(sl));
    plan.order.forEach((rx) => { if (rx === "*") rest.filter((sl) => !placed.includes(sl) && !plan.order.some((r2) => r2 !== "*" && r2.test(sl.title))).forEach((sl) => placed.push(sl)); else take(rx); });
    rest.filter((sl) => !placed.includes(sl)).forEach((sl) => placed.push(sl));
    pres = pres.replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/, "<p:sldIdLst>" + placed.map((sl) => sl.tag).join("") + "</p:sldIdLst>");
    pres = pres.replace(/<p:ext uri="\{521415D9-36F7-43E2-AB2F-B90AF26B5E84\}">[\s\S]*?<\/p:ext>/, "");
    for (const sl of drop) {
      prels = prels.replace(new RegExp(`<Relationship Id="${sl.rid}"[^>]*/>`), "");
      const rp = sl.path.replace(/slides\/(slide\d+\.xml)$/, "slides/_rels/$1.rels"), rf = zip.file(rp);
      if (rf) { const rx = await rf.async("string"); const nm = /notesSlides\/(notesSlide\d+\.xml)/.exec(rx); if (nm) { zip.remove("ppt/notesSlides/" + nm[1]); zip.remove("ppt/notesSlides/_rels/" + nm[1] + ".rels"); ct = ct.replace(new RegExp(`<Override PartName="/ppt/notesSlides/${nm[1]}"[^>]*/>`), ""); } zip.remove(rp); }
      zip.remove(sl.path); ct = ct.replace(new RegExp(`<Override PartName="/${sl.path}"[^>]*/>`), "");
    }
    if (plan.plainEyebrows) for (const sl of placed.slice(1)) { const x = await zip.file(sl.path).async("string"); zip.file(sl.path, x.replace(/<a:t>\d\d · /, "<a:t>")); }
    zip.file("ppt/presentation.xml", pres); zip.file("ppt/_rels/presentation.xml.rels", prels); zip.file("[Content_Types].xml", ct);
    const out = new JSZip(), names = Object.keys(zip.files).filter((n) => !zip.files[n].dir).sort((a, b) => (a === "[Content_Types].xml" ? -1 : b === "[Content_Types].xml" ? 1 : 0));
    for (const n of names) out.file(n, await zip.file(n).async("uint8array"), { createFolders: false });
    return out.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
  }

  // ---------------- deck ----------------
  const HEX = { dk1: "14213D", lt1: "FFFFFF", dk2: "1F3A64", lt2: "F3F1EC", accent1: "2C5A93", accent2: "D98E2B", accent3: "9A5212", accent4: "B4AC9C", accent5: "4A5568", accent6: "F3E3CC" };
  const C = { text1: HEX.dk1, text2: HEX.dk2, background1: HEX.lt1, background2: HEX.lt2, accent1: HEX.accent1, accent2: HEX.accent2, accent3: HEX.accent3, accent4: HEX.accent4, accent5: HEX.accent5, accent6: HEX.accent6 };
  const W = 13.333, MX = 0.6, CW = W - 2 * MX, TOP = 1.35;
  const num = (x, dd = 0) => (x < 0 ? "−" : "") + Math.abs(x).toLocaleString("en-US", { minimumFractionDigits: dd, maximumFractionDigits: dd });
  const pct = (x, dd = 1) => num(x * 100, dd) + "%";
  const sgn = (x, dd = 1) => (x > 0 ? "+" : "") + num(x, dd);
  const myds = (x) => num(x / 1e6, 2) + "M";

  // ================= Daily downtime blocks =================
  // Row 3 holds a machine/process name over its block; row 4 holds "<Category> (h)" … "Down total (h)".
  function readBlocks(b, sheet) {
    const out = {};
    if (!b.has(sheet)) return out;
    for (let c = 2; c < 200; c++) {
      const lab = b.v(sheet, 3, c); if (lab === null || lab === "") continue;
      const cats = {}; let total = 0;
      for (let k = c; k < c + 20; k++) {
        const h = String(b.v(sheet, 4, k) || "");
        if (/^Down total/i.test(h)) { total = k; break; }
        if (/\(h\)\s*$/.test(h)) cats[h.replace(/\s*\(h\)\s*$/, "")] = k;
      }
      if (total) out[String(lab)] = { cats, total };
    }
    return out;
  }
  const findCol = (b, sheet, re, from = 1) => { for (let c = from; c < 200; c++) if (re.test(String(b.v(sheet, 4, c) || ""))) return c; return 0; };
  // most frequent unplanned categories: [category, days with hours]
  function catDays(b, sheet, blocks, names, rows) {
    const cnt = {};
    names.forEach((nm) => { const bl = blocks[nm]; if (!bl) return; Object.entries(bl.cats).forEach(([k, col]) => { if (/^(lunch|holiday)/i.test(k) || k === "Others") return; rows.forEach((r) => { if (nz(b.v(sheet, r, col)) > 0) cnt[k] = (cnt[k] || 0) + 1; }); }); });
    return Object.entries(cnt).sort((a, b2) => b2[1] - a[1]).slice(0, 4);
  }

  // ================= Wastage and rejection (shared by Dyeing & Warping and Weaving) =================
  // Wastage sheet: blocks titled "A. …", "B. …" (title row, header row, one row per machine, "… total" row with the standard in column G),
  // then "C. Monthly …" (header row, one row per month, one column per block).
  function readWaste(b, mi, warn) {
    if (!b.has("Wastage")) return null;
    const V = (r, c) => b.v("Wastage", r, c), S = (r) => String(V(r, 1) || "").trim();
    const titles = []; for (let r = 1; r < 150; r++) if (/^[A-Z]\.\s/.test(S(r))) titles.push([r, S(r)]);
    const mon = titles.find(([, t]) => /monthly/i.test(t)), blocks = [];
    titles.filter(([, t]) => !/monthly/i.test(t)).forEach(([r0, t]) => {
      const rows = []; let r = r0 + 2;
      for (; r < r0 + 40; r++) { const nm = S(r); if (!nm || /total$/i.test(nm)) break; const used = nz(V(r, 2)), a = nz(V(r, 3)), bb = nz(V(r, 4)); if (!used) warn.push(`Wastage: no yarn quantity for ${nm}.`); rows.push({ name: nm, used, a, b: bb, tot: a + bb, pct: used ? (a + bb) / used : 0 }); }
      const U = rows.reduce((q, x) => q + x.used, 0), T = rows.reduce((q, x) => q + x.tot, 0);
      const title = t.replace(/^[A-Z]\.\s*/, "");
      const uh = String(V(r0 + 1, 2) || ""), un = (/\(([^)]+)\)\s*$/.exec(uh) || [, "kg"])[1];
      blocks.push({ mLab: String(V(r0 + 1, 1) || "Machine"), unit: un, title, short: title.replace(/\s*[–-]\s*fabric waste$/i, "").replace(/\s*(yarn\s*)?waste$/i, ""), aLab: String(V(r0 + 1, 3) || ""), bLab: String(V(r0 + 1, 4) || ""), rows, std: nz(V(r, 7)), U, T, pct: U ? T / U : 0 });
    });
    if (!blocks.length) { warn.push("Wastage sheet: no 'A. …' block found."); return null; }
    if (!blocks.some((bl) => bl.T > 0)) { warn.push("Wastage: no waste quantities entered – the wastage slide is left out."); return null; }
    const monthly = [];
    for (let i = 0; i <= mi; i++) monthly.push({ m: MSHORT[i], v: blocks.map((bl, k) => (i === mi || !mon ? (i === mi ? bl.pct : 0) : nz(V(mon[0] + 2 + i, 2 + k)))) });
    return { blocks, monthly };
  }
  // Rejection sheet: blocks "A. …" (title, header row: Fault | machine… | Total, fault rows, "Total rejected", "Production", "Rejection %", "Standard %"),
  // then "… Monthly rejection %" (one column per block).
  function readRej(b, mi, warn) {
    if (!b.has("Rejection")) return null;
    const V = (r, c) => b.v("Rejection", r, c), S = (r) => String(V(r, 1) || "").trim();
    const titles = []; for (let r = 1; r < 150; r++) if (/^[A-Z]\.\s/.test(S(r))) titles.push([r, S(r)]);
    const mon = titles.find(([, t]) => /monthly/i.test(t)), blocks = [];
    titles.filter(([, t]) => !/monthly/i.test(t)).forEach(([r0, t]) => {
      const mach = []; for (let c = 2; c < 20; c++) { const hd = String(V(r0 + 1, c) || ""); if (!hd || /^Total/i.test(hd)) break; mach.push(hd.replace(/\s*\((m|yds)\)\s*$/, "")); }
      const faults = []; let r = r0 + 2;
      for (; r < r0 + 40; r++) { const f = S(r); if (!f || /^Total rejected/i.test(f)) break; faults.push({ name: f, v: mach.map((_, k) => nz(V(r, 2 + k))) }); }
      const tot = mach.map((_, k) => faults.reduce((a, f) => a + f.v[k], 0)), pr = mach.map((_, k) => nz(V(r + 1, 2 + k)));
      const T = tot.reduce((a, x) => a + x, 0), P = pr.reduce((a, x) => a + x, 0);
      if (!P) warn.push(`Rejection: no production figure in block “${t}”.`);
      blocks.push({ title: t.replace(/^[A-Z]\.\s*/, ""), mach, faults, tot, prod: pr, pct: tot.map((x, k) => (pr[k] ? x / pr[k] : 0)), T, P, all: P ? T / P : 0, std: nz(V(r + 3, 2 + mach.length)) });
    });
    if (!blocks.length) { warn.push("Rejection sheet: no 'A. …' block found."); return null; }
    if (!blocks.some((bl) => bl.T > 0)) { warn.push("Rejection: no rejected yards entered – the rejection slide is left out."); return null; }
    const monthly = [];
    for (let i = 0; i <= mi; i++) monthly.push({ m: MSHORT[i], v: blocks.map((bl, k) => (i === mi ? bl.all : mon ? nz(V(mon[0] + 2 + i, 2 + k)) : 0)) });
    return { blocks, monthly };
  }

  function wasteSlide(s, d, h, U) {
    const { hdr, band, totRow, tOpts, note, cb, C, HEX, MX, CW, W: WW, TOP } = h, wv = d.waste, nb = wv.blocks.length;
    const rowsN = wv.blocks.reduce((a, bl) => a + bl.rows.length + 2, 0), rh = Math.min(0.38, (5.0 - 0.75 * nb) / rowsN);
    let y = TOP;
    wv.blocks.forEach((bl) => {
      s.addText(bl.title, { x: MX, y, w: 7.6, h: 0.32, fontSize: 14, bold: true, color: C.text1, isTextBox: true, margin: 0 });
      const kg = bl.unit === "kg", dp = kg ? 1 : 0;
      const t = [[hdr(bl.mLab), hdr(kg ? "Yarn (kg)" : `Processed (${bl.unit})`, "right"), hdr(bl.aLab, "right"), hdr(bl.bLab, "right"), hdr(`Total (${bl.unit})`, "right"), hdr("Waste %", "right"), hdr("Status")]];
      bl.rows.forEach((x, i) => { const bb = band(i); t.push([{ text: x.name, options: { ...bb, bold: true } }, ...[num(x.used), num(x.a, dp), num(x.b, dp), num(x.tot, dp), pct(x.pct, 2)].map((v) => ({ text: v, options: { ...bb, align: "right" } })), { text: x.pct <= bl.std ? "Met" : "Over", options: { ...bb, bold: true, color: x.pct <= bl.std ? C.accent1 : C.accent3 } }]); });
      const ok = bl.pct <= bl.std;
      t.push([{ text: `Total (std ≤ ${pct(bl.std, 2)})`, options: totRow }, ...[num(bl.U), num(bl.rows.reduce((q, x) => q + x.a, 0), dp), num(bl.rows.reduce((q, x) => q + x.b, 0), dp), num(bl.T, dp), pct(bl.pct, 2)].map((v) => ({ text: v, options: { ...totRow, align: "right" } })), { text: ok ? "Met" : "Over", options: { ...totRow, color: ok ? C.accent1 : C.accent3 } }]);
      s.addTable(t, tOpts({ y: y + 0.38, w: 7.6, colW: [1.95, 1.0, 1.15, 1.15, 0.9, 0.8, 0.65], rowH: [0.46, ...Array(bl.rows.length + 1).fill(rh)], fontSize: 11.5 }));
      y += 0.38 + 0.46 + rh * (bl.rows.length + 1) + 0.3;
    });
    s.addChart(h.charts.BAR, wv.blocks.map((bl, k) => ({ name: `${bl.short} %`, labels: wv.monthly.map((x) => x.m), values: wv.monthly.map((x) => Math.round(x.v[k] * 10000) / 100) })), { ...cb, x: 8.5, y: TOP, w: WW - MX - 8.5, h: 4.95, barDir: "col", barGrouping: "clustered", chartColors: [HEX.accent4, HEX.accent1], showLegend: true, legendPos: "t", showTitle: true, title: `Waste % by month, ${d.year}`, titleFontSize: 13, titleColor: "14213D", valAxisMinVal: 0, valAxisLabelFormatCode: '0.0"%"', valAxisLabelFontSize: 10, catAxisLabelFontSize: 10, objectName: "Waste trend chart" });
    note(s, wv.blocks.map((bl) => `${bl.short} waste ${pct(bl.pct, 2)} (standard ≤ ${pct(bl.std, 2)})`).join(" · ") + ".", 6.55);
  }

  function rejSlide(s, d, h, U) {
    const { hdr, band, totRow, tOpts, note, card, cb, C, HEX, MX, CW, W: WW, TOP } = h, rj = d.rej, nb = rj.blocks.length, mi = d.mi;
    const one = nb === 1, half = one ? 7.7 : (CW - 0.4) / 2;
    const hl = { fill: { color: C.accent6 }, bold: true };
    rj.blocks.forEach((bl, bi) => {
      const x = MX + bi * (half + 0.4), nm = bl.mach.length;
      s.addText(bl.title, { x, y: TOP, w: half, h: 0.32, fontSize: 14, bold: true, color: C.text1, isTextBox: true, margin: 0 });
      const t = [[hdr("Fault"), ...bl.mach.map((m) => hdr(m, "right")), hdr(`Total (${U})`, "right"), hdr("Share", "right")]];
      bl.faults.forEach((f, i) => { const bb = band(i), ft = f.v.reduce((a, v) => a + v, 0); t.push([{ text: f.name, options: bb }, ...f.v.map((v) => ({ text: num(v), options: { ...bb, align: "right" } })), { text: num(ft), options: { ...bb, align: "right", bold: true } }, { text: pct(bl.T ? ft / bl.T : 0, 0), options: { ...bb, align: "right" } }]); });
      t.push([{ text: `Total rejected (${U})`, options: totRow }, ...bl.tot.map((v) => ({ text: num(v), options: { ...totRow, align: "right" } })), { text: num(bl.T), options: { ...totRow, align: "right" } }, { text: "", options: totRow }]);
      t.push([{ text: `Production (${U})`, options: band(1) }, ...bl.prod.map((v) => ({ text: num(v), options: { ...band(1), align: "right" } })), { text: num(bl.P), options: { ...band(1), align: "right" } }, { text: "", options: band(1) }]);
      const ok = bl.all <= bl.std;
      t.push([{ text: `Rejection % (std ≤ ${pct(bl.std, 2)})`, options: hl }, ...bl.pct.map((v) => ({ text: pct(v, 2), options: { ...hl, align: "right", color: v <= bl.std ? C.accent1 : C.accent3 } })), { text: pct(bl.all, 2), options: { ...hl, align: "right", color: ok ? C.accent1 : C.accent3 } }, { text: ok ? "Met" : "Over", options: { ...hl, color: ok ? C.accent1 : C.accent3 } }]);
      const fw = half - 1.05 * nm - 1.05 - 0.7, rh = Math.min(0.42, 4.9 / (bl.faults.length + 4));
      s.addTable(t, tOpts({ x, y: TOP + 0.4, w: half, colW: [fw, ...bl.mach.map(() => 1.05), 1.05, 0.7], rowH: rh, fontSize: bl.faults.length > 7 ? 11.5 : 12 }));
    });
    const topF = (bl) => bl.faults.reduce((a, f) => { const v = f.v.reduce((q, x) => q + x, 0); return v > a[1] ? [f.name, v] : a; }, ["", 0]);
    const pm = mi ? rj.monthly[mi - 1] : null;
    if (one) {
      const bl = rj.blocks[0], rx = MX + half + 0.45, rw = WW - MX - rx, tf = topF(bl), ok = bl.all <= bl.std;
      card(s, rx, TOP, rw, 1.5, true, "Rejection card");
      s.addText([{ text: pct(bl.all, 2), options: { fontSize: 32, bold: true, color: C.background1, breakLine: true } }, { text: `Rejection, standard ≤ ${pct(bl.std, 2)} · ${ok ? "met" : "over"}`, options: { fontSize: 13, color: "BFC9DA" } }], { x: rx + 0.25, y: TOP + 0.1, w: rw - 0.5, h: 1.3, isTextBox: true, margin: 0, valign: "middle" });
      card(s, rx, TOP + 1.7, rw, 1.0, false, "Main fault card");
      s.addText([{ text: `Main fault: ${tf[0]}`, options: { fontSize: 14, bold: true, color: C.text1, breakLine: true } }, { text: `${num(tf[1])} ${U}, ${pct(bl.T ? tf[1] / bl.T : 0, 0)} of rejected length`, options: { fontSize: 12, color: C.accent5 } }], { x: rx + 0.25, y: TOP + 1.78, w: rw - 0.5, h: 0.84, isTextBox: true, margin: 0, valign: "middle" });
      s.addChart(h.charts.BAR, [{ name: "Rejection %", labels: rj.monthly.map((x) => x.m), values: rj.monthly.map((x) => Math.round(x.v[0] * 10000) / 100) }], { ...cb, x: rx, y: TOP + 2.9, w: rw, h: 2.2, barDir: "col", chartColors: rj.monthly.map((_, i) => (i === mi ? HEX.accent2 : HEX.accent1)), showLegend: false, showTitle: true, title: `Rejection % by month, ${d.year}`, titleFontSize: 11, titleColor: "14213D", valAxisMinVal: 0, valAxisLabelFormatCode: '0.0"%"', valAxisLabelFontSize: 9, catAxisLabelFontSize: 9, barGapWidthPct: 40, objectName: "Rejection trend chart" });
    } else {
      note(s, "Main faults: " + rj.blocks.map((bl) => { const tf = topF(bl); return `${bl.title.replace(/\s*rejection$/i, "").toLowerCase()} – ${tf[0]} (${pct(bl.T ? tf[1] / bl.T : 0, 0)})`; }).join(", ") + "." + (pm ? " Previous month: " + rj.blocks.map((bl, k) => `${bl.title.replace(/\s*rejection$/i, "").toLowerCase()} ${pct(pm.v[k], 2)}`).join(", ") + "." : ""), 6.5);
    }
  }

  // ================= Dyeing & Warping (combined department) =================
  function extractDW(b, ctx) {
    const { warn, dep, company, monthLabel, note, mi, year } = ctx;
    const S = (r, c) => b.v("Setup", r, c);
    const mach = [];
    for (let r = 10; r < 30; r++) { const a = S(r, 1); if (a === null || a === "Number of machines") break; mach.push({ name: String(a), group: String(S(r, 2) || ""), target: nz(S(r, 3)), std_speed: nz(S(r, 4)) }); }
    const W = mach.map((m, j) => (/warp/i.test(m.group) ? j : -1)).filter((j) => j >= 0), D = mach.map((m, j) => (/dye/i.test(m.group) ? j : -1)).filter((j) => j >= 0);
    if (!W.length || !D.length) throw new Error("Setup: each machine needs Group = Warping or Dyeing.");
    const n = mach.length, nW = W.length, nD = D.length;
    let dr = 0; for (let r = 10; r < 40; r++) if (/^Month/.test(String(S(r, 1) || ""))) { dr = r; break; }
    const DAYS = MONTHS.map((_, i) => nz(S(dr + 1 + i, 2)) || [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][i]);
    const days = DAYS[mi], hrs = days * 24;
    const PCOL = (j) => (W.includes(j) ? 2 + W.indexOf(j) : 3 + nW + D.indexOf(j));
    const dwBlocks = readBlocks(b, "Daily");
    const DCOL = (j) => (dwBlocks[mach[j].name] ? dwBlocks[mach[j].name].total : 4 + nW + nD + j), CCOL = findCol(b, "Daily", /^(Remarks|Cause)/i) || 4 + nW + nD + n;
    const daily = [];
    for (let r = 5; r <= 35; r++) {
      const date = b.v("Daily", r, 1), prod = mach.map((_, j) => b.v("Daily", r, PCOL(j))), dt = mach.map((_, j) => b.v("Daily", r, DCOL(j)));
      const any = prod.some(isNum) || dt.some(isNum);
      if (!date && !any) continue;
      const day = r - 4;
      if (day > days) { if (prod.some((x) => nz(x) > 0) || dt.some((x) => nz(x) > 0)) warn.push(`Daily row ${r}: day ${day} is past the end of ${MONTHS[mi]}; ignored.`); continue; }
      if (!any) warn.push(`Daily: no figures for ${date || "day " + day}.`);
      dt.forEach((x, j) => { if (isNum(x) && (x < 0 || x > 24)) warn.push(`Daily ${date}: ${mach[j].name} downtime ${x} h is outside 0–24.`); });
      daily.push({ day, date: String(date || ""), prod: prod.map(nz), dt: dt.map(nz), cause: String(b.v("Daily", r, CCOL) || "") });
    }
    if (daily.length < days) warn.push(`Daily: ${daily.length} of ${days} days have rows.`);
    const prod = mach.map((_, j) => daily.reduce((a, x) => a + x.prod[j], 0)), dt = mach.map((_, j) => +daily.reduce((a, x) => a + x.dt[j], 0).toFixed(2));
    const sumI = (arr, idx) => idx.reduce((a, j) => a + arr[j], 0);
    if (!sumI(prod, D) && !sumI(prod, W)) throw new Error("The Daily sheet has no production figures.");
    const cats = [];
    for (let c = 4; c < 20; c++) { const h = String(b.v("Month Downtime", 4, c) || ""); if (!h || /^Total/i.test(h)) break; cats.push(h.replace(/\s*\(h\)\s*$/, "")); }
    const cat = mach.map((_, j) => cats.map((_, k) => nz(b.v("Month Downtime", 5 + j, 4 + k))));
    cat.forEach((row, j) => { const s = row.reduce((a, x) => a + x, 0); if (Math.abs(s - dt[j]) > 0.5) warn.push(`Month Downtime: ${mach[j].name} categories add to ${s.toFixed(1)} h but Daily shows ${dt[j].toFixed(1)} h.`); });
    const catG = (idx) => cats.map((_, k) => idx.reduce((a, j) => a + cat[j][k], 0));
    const target = mach.map((m) => m.target * days);
    const months = [];
    for (let i = 0; i <= mi; i++) {
      let p, mc;
      if (i === mi) { p = prod; mc = catG(mach.map((_, j) => j)); }
      else {
        p = mach.map((_, j) => nz(b.v("Monthly Production", 5 + i, PCOL(j))));
        mc = cats.map((_, k) => nz(b.v("Monthly Downtime", 5 + i, 2 + k)));
        if (!p.some((x) => x)) warn.push(`Monthly Production: no figures for ${MONTHS[i]}.`);
      }
      const dtt = mc.reduce((a, x) => a + x, 0);
      months.push({ m: MSHORT[i], ml: MONTHS[i], prod: p, w: sumI(p, W), d: sumI(p, D), wT: W.reduce((a, j) => a + mach[j].target, 0) * DAYS[i], dT: D.reduce((a, j) => a + mach[j].target, 0) * DAYS[i], cats: mc, dt_total: dtt, dt_pct: dtt / (DAYS[i] * 24 * n) });
    }
    const ytd = { w: months.reduce((a, m) => a + m.w, 0), d: months.reduce((a, m) => a + m.d, 0), per: mach.map((_, j) => months.reduce((a, m) => a + m.prod[j], 0)), dt: months.reduce((a, m) => a + m.dt_total, 0) };
    const prev = mi ? months[mi - 1] : null;
    // KPIs
    const wEff = 1 - sumI(dt, W) / (hrs * nW), dEff = 1 - sumI(dt, D) / (hrs * nD);
    const kpis = [];
    for (let r = 7; r < 40; r++) {
      const nm = b.v("Summary", r, 1); if (!nm || nm === "KPIs met") break;
      const rule = String(b.v("Summary", r, 2) || "≥");
      let std = b.v("Summary", r, 3), act = b.v("Summary", r, 4);
      const sp = /^Average speed – (.+) \(m\/min\)$/.exec(String(nm));
      if (sp && !isNum(std)) { const m = mach.find((x) => x.name === sp[1]); std = m ? m.std_speed : null; }
      if (nm === "Warping production achievement") act = sumI(prod, W) / sumI(target, W);
      else if (nm === "Dyeing production achievement") act = sumI(prod, D) / sumI(target, D);
      else if (/^Warping production \(/.test(nm)) { act = sumI(prod, W); std = sumI(target, W); }
      else if (/^Dyeing production \(/.test(nm)) { act = sumI(prod, D); std = sumI(target, D); }
      else if (nm === "Warping efficiency") act = wEff;
      else if (nm === "Dyeing efficiency") act = dEff;
      else if (nm === "Warping downtime (h)") act = sumI(dt, W);
      else if (nm === "Dyeing downtime (h)") act = sumI(dt, D);
      const fc = String(b.v("Summary", r, 7) || "p1"), fmt = /^p\d$/.test(fc) ? fc : +fc;
      if (!isNum(act) || !isNum(std)) { warn.push(`Summary: no value for KPI “${nm}”.`); continue; }
      kpis.push({ kpi: String(nm), rule, std, act, fmt, met: rule === "≥" ? act >= std : act <= std });
    }
    const speed = mach.map((m) => { const k = kpis.find((x) => x.kpi === `Average speed – ${m.name} (m/min)`); return k ? k.act : null; });
    // production info
    const info = [];
    if (b.has("Production Info")) for (let r = 5; r <= 13; r++) { const l = b.v("Production Info", r, 1); if (!l) continue; info.push({ label: String(l), v: D.map((_, k) => nz(b.v("Production Info", r, 2 + k))) }); }
    const bulk = info.filter((x) => /^Bulk length/.test(x.label)), sampleLen = info.find((x) => /^Sample length/.test(x.label));
    if (info.length) D.forEach((j, k) => { const tot = bulk.reduce((a, x) => a + x.v[k], 0) + (sampleLen ? sampleLen.v[k] : 0); if (prod[j] && Math.abs(tot - prod[j]) / prod[j] > 0.02) warn.push(`Production Info: ${mach[j].name} sample + bulk length is ${num(tot)} m but Daily shows ${num(prod[j])} m.`); });
    const waste = readWaste(b, mi, warn), rej = readRej(b, mi, warn);
    // yearly + last 12
    const yearly = [];
    for (let r = 5; r <= 10; r++) { const y = b.v("Yearly Overview", r, 1); if (!y) continue; yearly.push({ year: +y, w: nz(b.v("Yearly Overview", r, 2)), d: nz(b.v("Yearly Overview", r, 3)), high: nz(b.v("Yearly Overview", r, 4)), avg: nz(b.v("Yearly Overview", r, 5)), remark: String(b.v("Yearly Overview", r, 6) || "") }); }
    const bestD = months.reduce((a, m) => (m.d > a.d ? m : a));
    yearly.push({ year, w: ytd.w, d: ytd.d, high: bestD.d, avg: Math.round(ytd.d / months.length), remark: `January–${MONTHS[mi]}` });
    const last12 = [];
    for (let r = 5; r <= 16; r++) { const l = b.v("Last 12 Months", r, 1); if (l === null) continue; last12.push([String(l), nz(b.v("Last 12 Months", r, 2)), nz(b.v("Last 12 Months", r, 3))]); }
    if (last12.length) { const t = last12[last12.length - 1]; if (!t[0].toLowerCase().startsWith(MSHORT[mi].toLowerCase())) warn.push(`Last 12 Months: the last row is ${t[0]}; shift the list so it ends with ${MSHORT[mi]}.`); else { t[1] = sumI(prod, W); t[2] = sumI(prod, D); } }
    // chemicals
    const chem = [];
    if (b.has("Chemicals")) for (let r = 5; r < 40; r++) {
      const nm = b.v("Chemicals", r, 1); if (!nm || nm === "Total") break;
      const per = D.map((_, k) => nz(b.v("Chemicals", r, 3 + k))), tot = per.reduce((a, x) => a + x, 0), std = nz(b.v("Chemicals", r, 2)), act = sumI(prod, D) ? tot / sumI(prod, D) * 1000 : 0;
      chem.push({ chem: String(nm), std, per, total: tot, act, var: std ? act / std - 1 : 0 });
    }
    const chemMonth = [];
    if (b.has("Chemicals Monthly")) {
      const heads = []; for (let c = 2; c <= 8; c++) heads.push(String(b.v("Chemicals Monthly", 4, c) || ""));
      for (let i = 0; i <= mi; i++) {
        let vals;
        if (i === mi) { const six = chem.slice(0, 6).map((x) => x.total), all = chem.reduce((a, x) => a + x.total, 0); vals = six.concat([all - six.reduce((a, x) => a + x, 0)]); }
        else vals = heads.map((_, k) => nz(b.v("Chemicals Monthly", 5 + i, 2 + k)));
        chemMonth.push({ m: MSHORT[i], ml: MONTHS[i], vals, total: vals.reduce((a, x) => a + x, 0), prod: months[i].d });
      }
      ctx.chemHeads = heads;
    }
    const counts = {};
    daily.forEach((x) => x.cause.split(",").map((p) => p.trim()).filter(Boolean).forEach((p) => { const k = /breakdown/i.test(p) ? "Machine breakdown" : p.replace(/\s*\(.*?\)\s*/g, "").trim(); if (/^lunch/i.test(k)) return; counts[k] = (counts[k] || 0) + 1; }));
    const challenges = [];
    if (b.has("Key Challenges")) for (let r = 5; r <= 6; r++) { const t = b.v("Key Challenges", r, 2); if (!t) continue; challenges.push([String(t), [3, 4, 5].map((c) => b.v("Key Challenges", r, c)).filter((x) => x).map(String)]); }
    return { kind: "dw", rej, name: dep, company, monthLabel, note, mi, year, days, hrs, machines: mach, W, D, daily, cats, months, ytd, prev, kpis, speed, info, waste, yearly, last12, chem, chemMonth, chemHeads: ctx.chemHeads || [], challenges,
      top_causes: (() => { const t = Object.entries(counts).sort((a, b2) => b2[1] - a[1]).slice(0, 4); return t.length || !Object.keys(dwBlocks).length ? t : catDays(b, "Daily", dwBlocks, mach.map((m) => m.name), daily.map((x) => x.day + 4)); })(),
      oct: { prod, dt, target, cat, catW: catG(W), catD: catG(D), catAll: catG(mach.map((_, j) => j)), w: sumI(prod, W), d: sumI(prod, D), wT: sumI(target, W), dT: sumI(target, D), wDT: sumI(dt, W), dDT: sumI(dt, D), dtAll: dt.reduce((a, x) => a + x, 0) } };
  }

  function buildDW(d, pres, h) {
    const { content, hdr, band, curRow, totRow, tOpts, card, note, cb, fmtK, C, HEX, MX, CW, W: WW, TOP } = h;
    const M = d.machines, n = M.length, W = d.W, D = d.D, mi = d.mi, ML = MONTHS[mi], MS = MSHORT[mi], H = d.hrs;
    const o = d.oct, sumI = (arr, idx) => idx.reduce((a, j) => a + arr[j], 0);
    const isLunch = (c) => /^lunch/i.test(c), KC = d.cats.length;

    // KPIs
    let s = content("Month summary", `01 · ${ML} summary`, "KPIs against standard");
    const kr = [[hdr("KPI"), hdr("Standard", "right"), hdr(ML, "right"), hdr("Variance", "right"), hdr("Status")]];
    d.kpis.forEach((k, i) => { const [st, ac, va] = fmtK(k), b2 = band(i); kr.push([{ text: k.kpi, options: b2 }, { text: /achievement$/.test(k.kpi) ? "100%" : `${k.rule} ${st}`, options: { ...b2, align: "right" } }, { text: ac, options: { ...b2, align: "right" } }, { text: va, options: { ...b2, align: "right" } }, { text: k.met ? "Met" : "Below", options: { ...b2, bold: true, color: k.met ? C.accent1 : C.accent3 } }]); });
    const rh = Math.min(0.42, 5.4 / (d.kpis.length + 1));
    s.addTable(kr, tOpts({ w: 8.6, colW: [3.6, 1.45, 1.25, 1.3, 1.0], rowH: rh, fontSize: d.kpis.length > 12 ? 12 : 13 }));
    const met = d.kpis.filter((k) => k.met).length, rx = 9.5, rw = WW - MX - rx;
    card(s, rx, TOP, rw, 1.55, true, "KPIs met card");
    s.addText([{ text: `${met} of ${d.kpis.length}`, options: { fontSize: 36, bold: true, color: C.background1, breakLine: true } }, { text: "KPIs met standard", options: { fontSize: 13, color: "BFC9DA" } }], { x: rx + 0.25, y: TOP + 0.1, w: rw - 0.5, h: 1.35, isTextBox: true, margin: 0, valign: "middle" });
    [["Warping output", o.w, o.wT], ["Dyeing output", o.d, o.dT]].forEach(([lab, v, t], i) => {
      const y = TOP + 1.8 + i * 1.75;
      card(s, rx, y, rw, 1.5, false, `${lab} card`);
      s.addText([{ text: lab, options: { fontSize: 13, color: C.accent5, breakLine: true } }, { text: `${num(v)} m`, options: { fontSize: 22, bold: true, color: C.text1, breakLine: true } }, { text: `${pct(t ? v / t : 0)} of ${num(t)} target`, options: { fontSize: 13, bold: true, color: C.accent3 } }], { x: rx + 0.25, y: y + 0.1, w: rw - 0.5, h: 1.3, isTextBox: true, margin: 0, valign: "middle" });
    });

    // Production by machine
    s = content("Month summary", `01 · ${ML} summary`, "Production by machine");
    const ph = ["Machine", "Group", "Production (m)", "Target (m)", "Achieved", "Avg speed (m/min)", "Downtime (h)", "Downtime %", `${d.year} YTD (m)`];
    const pr = [ph.map((t, j) => hdr(t, j > 1 ? "right" : "left"))];
    const rowFor = (j, i) => { const b2 = band(i); return [M[j].name, M[j].group, num(o.prod[j]), num(o.target[j]), pct(o.target[j] ? o.prod[j] / o.target[j] : 0), d.speed[j] === null ? "–" : num(d.speed[j], M[j].group === "Dyeing" ? 1 : 0), num(o.dt[j], 1), pct(o.dt[j] / H), num(d.ytd.per[j])].map((v, c) => ({ text: v, options: { ...b2, align: c > 1 ? "right" : "left", bold: c === 0 } })); };
    const grp = (lab, idx, v, t, dtv, y) => [lab, "", num(v), num(t), pct(t ? v / t : 0), "", num(dtv, 1), pct(dtv / (H * idx.length)), num(y)].map((x, c) => ({ text: x, options: { ...totRow, align: c > 1 ? "right" : "left" } }));
    let ri = 0;
    W.forEach((j) => pr.push(rowFor(j, ri++)));
    pr.push(grp("Warping total", W, o.w, o.wT, o.wDT, d.ytd.w));
    D.forEach((j) => pr.push(rowFor(j, ri++)));
    pr.push(grp("Dyeing total", D, o.d, o.dT, o.dDT, d.ytd.d));
    s.addTable(pr, tOpts({ colW: [2.35, 0.9, 1.45, 1.35, 1.05, 1.35, 1.2, 1.1, 1.383], rowH: [0.55, ...Array(n + 2).fill(0.46)], fontSize: 13 }));
    note(s, `Warping and dyeing totals are shown separately because the same yarn passes both. Downtime % = downtime ÷ ${num(H)} h per machine (lunch/dinner not counted).`, 6.3);

    // Production info
    if (d.info.length) {
      s = content("Month summary", `01 · ${ML} summary`, "Production info");
      const ir = [[hdr("Item"), ...D.map((j) => hdr(M[j].name, "right")), hdr("Total", "right")]];
      const bulk = d.info.filter((x) => /^Bulk length/.test(x.label));
      d.info.forEach((x, i) => { const b2 = band(i); ir.push([{ text: x.label, options: b2 }, ...x.v.map((v) => ({ text: num(v), options: { ...b2, align: "right" } })), { text: num(x.v.reduce((a, y) => a + y, 0)), options: { ...b2, align: "right", bold: true } }]); });
      const bt = D.map((_, k) => bulk.reduce((a, x) => a + x.v[k], 0));
      ir.push([{ text: "Bulk length – Total (m)", options: totRow }, ...bt.map((v) => ({ text: num(v), options: { ...totRow, align: "right" } })), { text: num(bt.reduce((a, x) => a + x, 0)), options: { ...totRow, align: "right" } }]);
      s.addTable(ir, tOpts({ w: 7.0, colW: [3.4, 1.2, 1.2, 1.2], rowH: 0.44, fontSize: 13 }));
      const colours = bulk.map((x) => x.label.replace(/^Bulk length – /, "").replace(/ \((m|yds)\)$/, ""));
      s.addChart(h.charts.BAR, D.map((j, k) => ({ name: M[j].name, labels: colours, values: bulk.map((x) => Math.round(x.v[k] / 1e3)) })), { ...cb, x: 7.9, y: TOP, w: WW - MX - 7.9, h: 5.0, barDir: "bar", barGrouping: "clustered", chartColors: [HEX.accent1, HEX.accent2], showLegend: true, legendPos: "t", showTitle: true, title: "Bulk length by colour (thousand m)", titleFontSize: 13, titleColor: "14213D", showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "#,##0", dataLabelFontSize: 10, catAxisOrientation: "maxMin", catAxisLabelFontSize: 12, valAxisHidden: true, valGridLine: { style: "none" }, objectName: "Colour-wise bulk chart" });
      note(s, "SBIT = sulphur bottom, indigo top · IBST = indigo bottom, sulphur top.", 6.4);
    }

    // Daily (with target line)
    h.section("Daily data");
    s = content("Daily data", "02 · Daily data", `Daily production in ${ML} against target`);
    const days = d.daily.map((x) => String(x.day));
    [[W, "Warping (thousand m)", TOP], [D, "Dyeing (thousand m)", TOP + 2.6]].forEach(([idx, ttl, y]) => {
      const tgt = idx.reduce((a, j) => a + M[j].target, 0) / 1000;
      s.addChart([
        { type: h.charts.BAR, data: idx.map((j) => ({ name: M[j].name, labels: days, values: d.daily.map((x) => Math.round(x.prod[j] / 100) / 10) })), options: { barDir: "col", barGrouping: "stacked", barGapWidthPct: 40, chartColors: [HEX.accent1, HEX.accent2, HEX.accent4].slice(0, idx.length) } },
        { type: h.charts.LINE, data: [{ name: `Target ${num(tgt, 0)}k/day`, labels: days, values: days.map(() => tgt) }], options: { chartColors: [HEX.accent3], lineSize: 2, lineDash: "dash", lineDataSymbol: "none" } },
      ], { ...cb, x: MX, y, w: 8.3, h: 2.5, showLegend: true, legendPos: "r", legendFontSize: 10, showTitle: true, title: ttl, titleFontSize: 12, titleColor: "14213D", valAxisMinVal: 0, valAxisLabelFormatCode: "0", valAxisLabelFontSize: 9, catAxisLabelFontSize: 8, objectName: ttl + " chart" });
    });
    const ax = 9.2, aw = WW - MX - ax, bl = (t, last) => ({ text: t, options: { bullet: true, fontSize: 13, color: C.accent5, breakLine: !last } });
    const dW = W.reduce((a, j) => a + M[j].target, 0), dD = D.reduce((a, j) => a + M[j].target, 0);
    const daysMet = (idx, t) => d.daily.filter((x) => sumI(x.prod, idx) >= t).length;
    card(s, ax, TOP, aw, 1.35, true, "Average card");
    s.addText([{ text: "Average per day vs target", options: { fontSize: 13, color: "BFC9DA", breakLine: true } }, { text: `W ${num(o.w / d.daily.length)} / ${num(dW)} m`, options: { fontSize: 16, bold: true, color: C.background1, breakLine: true } }, { text: `D ${num(o.d / d.daily.length)} / ${num(dD)} m`, options: { fontSize: 16, bold: true, color: C.background1 } }], { x: ax + 0.25, y: TOP + 0.1, w: aw - 0.5, h: 1.15, isTextBox: true, margin: 0, valign: "middle" });
    card(s, ax, TOP + 1.6, aw, 3.5, false, "Analysis card");
    s.addText([{ text: "Analysis", options: { fontSize: 16, bold: true, color: C.text1, breakLine: true } }, bl(`Target met on ${daysMet(W, dW)} days in warping, ${daysMet(D, dD)} days in dyeing (of ${d.daily.length})`), ...(d.top_causes.length ? [bl(`Production loss mainly due to ${d.top_causes.slice(0, 3).map((c) => c[0]).join(", ")}`)] : []), bl(`Downtime: warping ${num(o.wDT, 1)} h, dyeing ${num(o.dDT, 1)} h`), bl(`Warping efficiency ${pct(1 - o.wDT / (H * W.length))}, dyeing ${pct(1 - o.dDT / (H * D.length))}`, true)], { x: ax + 0.25, y: TOP + 1.75, w: aw - 0.5, h: 3.2, isTextBox: true, margin: 0, valign: "top", paraSpaceAfter: 6 });

    // Monthly trend (with targets)
    h.section(`${d.year} trend`);
    s = content(`${d.year} trend`, `03 · ${d.year} trend`, `Monthly production against target, January–${ML}`);
    const ml = d.months.map((m) => m.m), M2 = (x) => Math.round(x / 1e4) / 100;
    const cwH = (CW - 0.4) / 2;
    [["Warping", "w", "wT", HEX.accent4, "14213D", MX], ["Dyeing", "d", "dT", HEX.accent1, "FFFFFF", MX + cwH + 0.4]].forEach(([lab, k, kt, col, lc, x]) => {
      s.addChart([
        { type: h.charts.BAR, data: [{ name: lab, labels: ml, values: d.months.map((m) => M2(m[k])) }], options: { barDir: "col", barGapWidthPct: 45, chartColors: [col], showValue: true, dataLabelPosition: "inEnd", dataLabelFormatCode: "0.00", dataLabelFontSize: 9, dataLabelColor: lc } },
        { type: h.charts.LINE, data: [{ name: "Target", labels: ml, values: d.months.map((m) => M2(m[kt])) }], options: { chartColors: [HEX.accent3], lineSize: 2, lineDataSymbol: "circle", lineDataSymbolSize: 5, showValue: true, dataLabelPosition: "t", dataLabelFormatCode: "0.00", dataLabelFontSize: 9, dataLabelColor: "9A5212" } },
      ], { ...cb, x, y: TOP, w: cwH, h: 4.95, showLegend: true, legendPos: "t", legendFontSize: 11, showTitle: true, title: `${lab} (million m)`, titleFontSize: 13, titleColor: "14213D", valAxisMinVal: 0, valAxisMaxVal: Math.ceil(Math.max(...d.months.map((m) => Math.max(M2(m[k]), M2(m[kt])))) * 1.25 * 2) / 2, valAxisLabelFormatCode: "0.0", valAxisLabelFontSize: 10, catAxisLabelFontSize: 11, objectName: `${lab} monthly chart` });
    });
    note(s, `${d.year} to date: warping ${myds(d.ytd.w)} m of ${myds(d.months.reduce((a, m) => a + m.wT, 0))} target · dyeing ${myds(d.ytd.d)} m of ${myds(d.months.reduce((a, m) => a + m.dT, 0))} target. Orange line and labels = monthly target.`, 6.4);

    // Downtime
    h.section("Downtime");
    s = content("Downtime", "04 · Downtime", "Machine wise downtime summary (hours)");
    const sr = [[hdr("Machine"), ...d.cats.map((c) => hdr(c, "right")), hdr("Total (h)", "right"), hdr("Downtime %", "right")]];
    const drow = (lab, vals, tot, base, opt) => [lab, ...vals.map((v) => num(v, 1)), num(tot, 1), pct(tot / base)].map((v, c) => ({ text: v, options: { ...opt, align: c ? "right" : "left", bold: c === 0 || opt.bold } }));
    ri = 0;
    W.forEach((j) => sr.push(drow(M[j].name, o.cat[j], o.dt[j], H, band(ri++))));
    sr.push(drow("Warping total", o.catW, o.wDT, H * W.length, totRow));
    D.forEach((j) => sr.push(drow(M[j].name, o.cat[j], o.dt[j], H, band(ri++))));
    sr.push(drow("Dyeing total", o.catD, o.dDT, H * D.length, totRow));
    sr.push(drow("All machines", o.catAll, o.dtAll, H * n, { fill: { color: C.accent6 }, bold: true }));
    const cw2 = (CW - 2.4 - 1.2 - 1.2) / KC;
    s.addTable(sr, tOpts({ colW: [2.4, ...Array(KC).fill(cw2), 1.2, 1.2], rowH: [0.5, ...Array(n + 3).fill(0.42)], fontSize: 13 }));
    const unpl = d.cats.map((c, k) => [c, o.catAll[k]]).filter((x) => !isLunch(x[0]) && x[0] !== "Others").sort((a, b2) => b2[1] - a[1]);
    note(s, `Largest cause: ${unpl[0][0]} (${num(unpl[0][1], 1)} h, ${pct(o.dtAll ? unpl[0][1] / o.dtAll : 0, 0)} of all downtime). Maintenance = Mechanical + Electrical. Downtime % = downtime ÷ ${num(H)} h per machine.`, 6.3);

    s = content("Downtime", "04 · Downtime", `${ML} downtime by category`);
    s.addChart(h.charts.BAR, [{ name: "Warping", labels: d.cats, values: o.catW.map((v) => Math.round(v * 10) / 10) }, { name: "Dyeing", labels: d.cats, values: o.catD.map((v) => Math.round(v * 10) / 10) }], { ...cb, x: MX, y: TOP, w: 7.6, h: 4.9, barDir: "bar", barGrouping: "clustered", chartColors: [HEX.accent4, HEX.accent1], showLegend: true, legendPos: "t", showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: '0.0" h"', dataLabelFontSize: 11, dataLabelColor: "14213D", catAxisOrientation: "maxMin", catAxisLabelFontSize: 13, valAxisHidden: true, valGridLine: { style: "none" }, barGapWidthPct: 40, objectName: "Downtime chart" });
    const rx2 = 8.6, rw2 = WW - MX - rx2;
    card(s, rx2, TOP, rw2, 1.6, true, "Downtime card");
    s.addText([{ text: `${num(o.dtAll, 1)} h`, options: { fontSize: 30, bold: true, color: C.background1, breakLine: true } }, { text: `All machines, ${pct(o.dtAll / (H * n))} of available hours.` + (d.prev ? ` Previous month ${num(d.prev.dt_total, 1)} h` : ""), options: { fontSize: 13, color: "BFC9DA" } }], { x: rx2 + 0.25, y: TOP + 0.1, w: rw2 - 0.5, h: 1.4, isTextBox: true, margin: 0, valign: "middle" });
    [["Warping", o.wDT, W.length], ["Dyeing", o.dDT, D.length]].forEach(([lab, v, cnt], i) => {
      const y = TOP + 1.85 + i * 1.55;
      card(s, rx2, y, rw2, 1.3, false, `${lab} downtime card`);
      s.addText([{ text: `${lab}: ${num(v, 1)} h`, options: { fontSize: 16, bold: true, color: C.text1, breakLine: true } }, { text: `${pct(v / (H * cnt))} of ${num(H * cnt)} available hours`, options: { fontSize: 13, color: C.accent5 } }], { x: rx2 + 0.25, y: y + 0.1, w: rw2 - 0.5, h: 1.1, isTextBox: true, margin: 0, valign: "middle" });
    });

    // Wastage and rejection
    if (d.waste || d.rej) h.section("Wastage & rejection");
    if (d.waste) wasteSlide(content("Wastage & rejection", "05 · Wastage & rejection", "Wastage: warping and dyeing"), d, h, "m");
    if (d.rej) rejSlide(content("Wastage & rejection", "05 · Wastage & rejection", "Rejection %: fault wise"), d, h, "m");

    // Chemicals
    if (d.chem.length) {
      h.section("Chemicals");
      s = content("Chemicals", "06 · Chemicals", `${ML} chemical consumption (kg per 1000 m dyed)`);
      const cr = [[hdr("Chemical"), hdr("Standard", "right"), ...D.map((j) => hdr(M[j].name, "right")), hdr("Department", "right"), hdr("Variance", "right"), hdr("Total (kg)", "right")]];
      d.chem.forEach((c, i) => { const b2 = band(i); cr.push([{ text: c.chem, options: { ...b2, bold: i < 6 } }, { text: num(c.std, 2), options: { ...b2, align: "right" } }, ...c.per.map((v, k) => ({ text: num(o.prod[D[k]] ? v / o.prod[D[k]] * 1000 : 0, 2), options: { ...b2, align: "right" } })), { text: num(c.act, 2), options: { ...b2, align: "right", bold: true } }, { text: sgn(c.var * 100, 1) + "%", options: { ...b2, align: "right", bold: true, color: c.var > 0 ? C.accent3 : C.accent1 } }, { text: num(c.total, 1), options: { ...b2, align: "right" } }]); });
      const tk = d.chem.reduce((a, c) => a + c.total, 0);
      cr.push([{ text: "Total", options: totRow }, { text: "", options: totRow }, ...D.map(() => ({ text: "", options: totRow })), { text: num(o.d ? tk / o.d * 1000 : 0, 2), options: { ...totRow, align: "right" } }, { text: "", options: totRow }, { text: num(tk, 1), options: { ...totRow, align: "right" } }]);
      const cwm = (CW - 3.0 - 1.3 - 1.3 - 1.6) / (D.length + 1);
      s.addTable(cr, tOpts({ colW: [3.0, 1.3, ...D.map(() => cwm), cwm, 1.3, 1.6], rowH: Math.min(0.42, 5.0 / (d.chem.length + 2)), fontSize: d.chem.length > 12 ? 11.5 : 13 }));
      note(s, `${d.chem.filter((c) => c.var > 0).length} of ${d.chem.length} chemicals above standard. Indigo and Black shown as solid and liquid.`, 6.5);
      if (d.chemMonth.length) {
        s = content("Chemicals", "06 · Chemicals", `Monthly chemical consumption ${d.year} (kg)`);
        const hd = ["Month", ...d.chemHeads, "Total (kg)", "kg per 1000 m"];
        const cm = [hd.map((t, j) => hdr(t, j ? "right" : "left"))];
        d.chemMonth.forEach((m, i) => { const oo = i === mi ? curRow : band(i); cm.push([m.ml, ...m.vals.map((v) => num(v)), num(m.total), num(m.prod ? m.total / m.prod * 1000 : 0, 2)].map((v, j) => ({ text: v, options: { ...oo, align: j ? "right" : "left" } }))); });
        const sums = d.chemHeads.map((_, k) => d.chemMonth.reduce((a, m) => a + m.vals[k], 0)), st = sums.reduce((a, x) => a + x, 0);
        cm.push([`${d.year} YTD`, ...sums.map((v) => num(v)), num(st), num(d.ytd.d ? st / d.ytd.d * 1000 : 0, 2)].map((v, j) => ({ text: v, options: { ...totRow, align: j ? "right" : "left" } })));
        const cw3 = (CW - 1.4) / (hd.length - 1);
        s.addTable(cm, tOpts({ colW: [1.4, ...Array(hd.length - 1).fill(cw3)], rowH: d.months.length > 10 ? 0.36 : 0.42, fontSize: 12 }));
        note(s, "Other chemicals = caustic soda, hydrose, wetting and sequestering agents, acetic acid, peroxide, starch, PVA, size wax.", 6.55);
      }
    }

    // Challenges
    h.section("Operations");
    s = content("Operations", "Operations", "Key challenges");
    let chs = d.challenges.filter((c) => !/^\[/.test(c[0]));
    if (chs.length < 2) {
      const auto = [];
      if (unpl[0]) auto.push([unpl[0][0] === "Utility" ? "Utility support" : unpl[0][0], [`${num(unpl[0][1], 1)} h lost in ${ML}, ${pct(o.dtAll ? unpl[0][1] / o.dtAll : 0, 0)} of all downtime`, `Dyeing efficiency ${pct(1 - o.dDT / (H * D.length))}, warping ${pct(1 - o.wDT / (H * W.length))}`, "[Add the action being taken]"]]);
      if (d.top_causes[0]) auto.push([d.top_causes[0][0], [`Recorded on ${d.top_causes[0][1]} of ${d.daily.length} days`, `Dyeing output ${pct(o.dT ? o.d / o.dT : 0)} of target`, "[Add the action being taken]"]]);
      chs = chs.concat(auto).slice(0, 2);
    }
    chs.slice(0, 2).forEach(([head, pts], i) => {
      const w = (CW - 0.4) / 2, x = MX + i * (w + 0.4);
      card(s, x, TOP + 0.1, w, 4.8, false, `Challenge ${i + 1}`);
      s.addText(String(i + 1).padStart(2, "0"), { x: x + 0.4, y: TOP + 0.35, w: 1.5, h: 0.8, fontSize: 40, bold: true, color: C.accent2, isTextBox: true, margin: 0 });
      s.addText(head, { x: x + 0.4, y: TOP + 1.2, w: w - 0.8, h: 0.6, fontSize: 24, bold: true, color: C.text1, isTextBox: true, margin: 0 });
      s.addText(pts.map((p, k) => ({ text: p, options: { bullet: true, breakLine: k < pts.length - 1 } })), { x: x + 0.4, y: TOP + 1.95, w: w - 0.8, h: 2.7, fontSize: 16, color: C.accent5, valign: "top", paraSpaceAfter: 10, isTextBox: true, margin: 0 });
    });
    return { pres, fileName: `Dyeing_Warping_Production_Report_${MS.toUpperCase()}-${String(d.year).slice(2)}.pptx` };
  }

  function buildDeck(d, PptxGenJS, photo) {
    const M = d.machines, n = M.length, F = d.finishing, dep = d.name, mi = d.mi, MS = MSHORT[mi], ML = MONTHS[mi], H = d.hrs;
    if (photo && typeof photo === "object") photo = (d.kind === "dw" ? photo.dw : /weav/i.test(d.name) ? photo.weaving : d.finishing ? photo.finishing : null) || photo.default;
    const pres = new PptxGenJS();
    pres.layout = "LAYOUT_WIDE";
    pres.theme = { headFontFace: "Calibri", bodyFontFace: "Calibri" };
    pres.title = `${dep} Production Report – ${d.monthLabel}`.replace(/&/g, "&amp;");
    pres.company = d.company.replace(/&/g, "&amp;");
    const footer = `${dep} · ${d.monthLabel} · ${d.note || "Replace sample figures with mill actuals"}`;
    pres.defineSlideMaster({
      title: "Cover", background: { color: C.text1 },
      objects: [
        ...(photo ? [{ image: { data: photo, x: 8.1, y: 0, w: 5.233, h: 7.5, sizing: { type: "cover", w: 5.233, h: 7.5 }, altText: d.kind === "dw" ? "Warp yarn sheet running over rollers through the indigo dye range" : /weav/i.test(d.name) ? "Indigo warp passing through the loom reed and woven into denim twill" : d.finishing ? "Denim fabric running over heated finishing cylinders with steam" : "Denim fabric running over machine rollers" } }] : []),
        { placeholder: { options: { name: "eyebrow", type: "body", x: MX, y: 0.8, w: 7.2, h: 0.5, fontSize: 15, bold: true, color: C.accent2, charSpacing: 2, align: "left", margin: 0 }, text: "" } },
        { placeholder: { options: { name: "title", type: "title", x: MX, y: 2.0, w: 7.2, h: 2.0, fontSize: 46, bold: true, color: C.background1, valign: "bottom", align: "left", margin: 0 }, text: "" } },
        { placeholder: { options: { name: "subtitle", type: "body", x: MX, y: 4.15, w: 7.2, h: 0.7, fontSize: 28, color: C.background1, align: "left", margin: 0 }, text: "" } },
        { placeholder: { options: { name: "body", type: "body", x: MX, y: 5.4, w: 7.2, h: 1.4, fontSize: 15, color: "BFC9DA", valign: "top", align: "left", margin: 0 }, text: "" } },
      ],
    });
    pres.defineSlideMaster({
      title: "Content", background: { color: C.background1 },
      objects: [
        { placeholder: { options: { name: "eyebrow", type: "body", x: MX, y: 0.3, w: CW, h: 0.35, fontSize: 12, bold: true, color: C.accent1, charSpacing: 2, margin: 0, align: "left" }, text: "" } },
        { placeholder: { options: { name: "title", type: "title", x: MX, y: 0.62, w: CW, h: 0.6, fontSize: 30, bold: true, color: C.text1, margin: 0, valign: "top", align: "left" }, text: "" } },
        { text: { text: footer, options: { x: MX, y: 6.95, w: 11, h: 0.3, fontSize: 10, color: C.accent5, margin: 0 } } },
      ],
      slideNumber: { x: 12.23, y: 6.95, w: 0.5, h: 0.3, fontSize: 10, color: "4A5568", align: "right" },
    });
    const content = (section, eyebrow, title) => { const s = pres.addSlide({ masterName: "Content", sectionTitle: section }); s.addText(eyebrow.toUpperCase(), { placeholder: "eyebrow" }); s.addText(title, { placeholder: "title" }); return s; };
    const hdr = (t, align = "left", o = {}) => ({ text: t, options: { bold: true, color: C.background1, fill: { color: C.text2 }, align, valign: "middle", ...o } });
    const band = (i) => (i % 2 === 1 ? { fill: { color: C.background2 } } : {});
    const curRow = { fill: { color: C.accent6 }, bold: true }, totRow = { fill: { color: "DDD7CA" }, bold: true };
    const tOpts = (extra) => Object.assign({ x: MX, y: TOP, w: CW, fontSize: 13, color: C.text1, border: { type: "solid", pt: 0.5, color: "DDD7CA" }, valign: "middle", margin: [0.03, 0.08, 0.03, 0.08], autoPage: false }, extra);
    const card = (s, x, y, w, h, dark, name) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: dark ? C.text1 : C.background2 }, line: { color: dark ? C.text1 : "DDD7CA", width: 0.75 }, objectName: name });
    const note = () => {}; // explanatory footnotes switched off at the user's request
    const cb = { valGridLine: { color: "E5E1D8", size: 0.5 }, catGridLine: { style: "none" }, valAxisLabelFontSize: 11, valAxisLabelColor: "4A5568", valAxisLabelFontFace: "Calibri", catAxisLabelFontSize: 11, catAxisLabelColor: "14213D", catAxisLabelFontFace: "Calibri", dataLabelFontSize: 10, dataLabelColor: "4A5568", dataLabelFontFace: "Calibri", legendFontSize: 12, legendFontFace: "Calibri", valAxisTitleFontSize: 11, valAxisTitleColor: "4A5568", valAxisTitleFontFace: "Calibri", titleFontFace: "Calibri" };
    const fmtK = (k) => {
      if (typeof k.fmt === "string") { const p = +k.fmt.slice(1); return [pct(k.std, Math.abs(k.std * 100 - Math.round(k.std * 100)) > 1e-9 ? p : 0), pct(k.act, p), sgn((k.act - k.std) * 100, p) + " pts"]; }
      return [num(k.std, k.fmt), num(k.act, k.fmt), sgn(k.act - k.std, k.fmt)];
    };
    const rng = `Jan–${MS}`;

    // Cover
    pres.addSection({ title: "Month summary" });
    const cv = pres.addSlide({ masterName: "Cover", sectionTitle: "Month summary" });
    cv.addText(`${d.company.toUpperCase()} · ${dep.toUpperCase()} DEPARTMENT`, { placeholder: "eyebrow" });
    cv.addText(`${dep} Production Report`, { placeholder: "title" });
    cv.addText(d.monthLabel, { placeholder: "subtitle" });
    const extra = d.kind === "dw" ? "Warping and dyeing (Karl Mayer, Sucker Müller) · Production info · Wastage and rejection · Chemicals" : F ? `Bruckner and Cibitex sanforizing · ${d.waste || d.rej ? "Wastage and rejection · " : ""}Processing · Chemicals` : d.chem ? `${M.join(" and ")} · Chemical consumption` : d.spares ? `Shed-wise production · ${d.waste || d.rej ? "Wastage and rejection · " : ""}Spare parts` : "Machine-wise production";
    cv.addText([{ text: `Monthly production review · ${extra} · Downtime · ${d.year} trend${d.kind === "dw" ? "" : " · Yearly overview"}`, options: { breakLine: true } }, { text: `Prepared by ${d.preparedBy || "[Name]"}, ${dep}` }], { placeholder: "body" });

    if (d.kind === "dw") return buildDW(d, pres, { content, hdr, band, curRow, totRow, tOpts, card, note, cb, fmtK, C, HEX, MX, CW, W, TOP, charts: pres.charts, section: (t) => pres.addSection({ title: t }) });

    // KPIs
    let s = content("Month summary", `01 · ${ML} summary`, "KPIs against standard");
    const kr = [[hdr("KPI"), hdr("Standard", "right"), hdr(ML, "right"), hdr("Variance", "right"), hdr("Status")]];
    d.kpis.forEach((k, i) => { const [st, ac, va] = fmtK(k), b2 = band(i); kr.push([{ text: k.kpi, options: b2 }, { text: k.kpi === "Production achievement" ? "100%" : `${k.rule} ${st}`, options: { ...b2, align: "right" } }, { text: ac, options: { ...b2, align: "right" } }, { text: va, options: { ...b2, align: "right" } }, { text: k.met ? "Met" : "Below", options: { ...b2, bold: true, color: k.met ? C.accent1 : C.accent3 } }]); });
    s.addTable(kr, tOpts({ w: 8.4, colW: [3.8, 1.2, 1.1, 1.3, 1.0], rowH: d.kpis.length > 8 ? 0.46 : 0.5, fontSize: 14 }));
    if (d.chg.length && !d.loss) {
      const ky = TOP + (d.kpis.length + 1) * (d.kpis.length > 8 ? 0.46 : 0.5) + 0.4, anyStd = d.chg.some((c) => c.std !== null);
      s.addText("Changeovers", { x: MX, y: ky, w: 8.4, h: 0.32, fontSize: 14, bold: true, color: C.text1, isTextBox: true, margin: 0 });
      const ct = [[hdr("Area"), hdr("No.", "right"), hdr("Process change (h)", "right"), hdr("Average (min)", "right"), hdr("Standard (min)", "right"), hdr("Status"), ...(d.chg.some((c) => c.rem) ? [hdr("Remarks")] : [])]];
      d.chg.forEach((c, i) => { const b2 = band(i), ok = c.std === null ? null : c.avg <= c.std; ct.push([{ text: c.area, options: b2 }, ...[num(c.n), num(c.h, 1), num(c.avg, 0), c.std === null ? "–" : `≤ ${num(c.std, 0)}`].map((v) => ({ text: v, options: { ...b2, align: "right" } })), { text: ok === null ? "–" : ok ? "Met" : "Over", options: { ...b2, bold: true, color: ok === null ? C.accent5 : ok ? C.accent1 : C.accent3 } }, ...(d.chg.some((x) => x.rem) ? [{ text: c.rem || "–", options: { ...b2, fontSize: 11 } }] : [])]); });
      s.addTable(ct, tOpts({ y: ky + 0.4, w: 8.4, colW: d.chg.some((c) => c.rem) ? [2.15, 0.75, 1.1, 0.85, 0.9, 0.75, 1.9] : [2.9, 1.2, 1.3, 1.0, 1.0, 1.0], rowH: 0.46, fontSize: 13 }));
      note(s, `Average = process change hours ÷ number of changeovers.${anyStd ? "" : " Type the standard (min) in the Summary sheet, Changeovers block."}`, 6.55);
    }
    card(s, 9.4, TOP, 3.33, 2.3, false, "Output card");
    s.addText([{ text: `${ML} output`, options: { fontSize: 13, color: C.accent5, breakLine: true } }, { text: `${num(d.oct.total)} yds`, options: { fontSize: 24, bold: true, color: C.text1, breakLine: true } }, { text: `Target ${num(d.oct.target_total)} yds`, options: { fontSize: 13, color: C.accent5, breakLine: true } }, { text: `${pct(d.oct.total / d.oct.target_total)} achieved`, options: { fontSize: 16, bold: true, color: C.accent3 } }], { x: 9.65, y: TOP + 0.15, w: 2.9, h: 2.0, isTextBox: true, margin: 0, valign: "middle" });

    // Machine cards
    s = content("Month summary", `01 · ${ML} summary`, `Production by ${d.unit}`);
    const cards = M.map((m, j) => ({ name: m, act: d.oct.prod[j], tgt: d.oct.target[j], ytd: d.ytd.per[j], dt: d.oct.dt[j], dtp: d.oct.dt_pct[j] }));
    cards.push({ name: "Department", act: d.oct.total, tgt: d.oct.target_total, ytd: d.ytd.total, dt: d.oct.dt_total, dtp: d.oct.dt_total / (H * n) });
    const gap = 0.3, cw = (CW - gap * (cards.length - 1)) / cards.length;
    cards.forEach((m, i) => {
      const dark = i === cards.length - 1, x = MX + i * (cw + gap), mut = dark ? "BFC9DA" : C.accent5, main = dark ? C.background1 : C.text1;
      card(s, x, TOP + 0.1, cw, 4.3, dark, `${m.name} card`);
      s.addText([{ text: m.name, options: { fontSize: 20, bold: true, color: main, breakLine: true } }, { text: " ", options: { fontSize: 8, breakLine: true } }, { text: `${ML} production`, options: { fontSize: 13, color: mut, breakLine: true } }, { text: `${num(m.act)} yds`, options: { fontSize: cards.length > 3 ? 24 : 28, bold: true, color: main, breakLine: true } }, { text: `Target ${num(m.tgt)} yds`, options: { fontSize: 14, color: mut, breakLine: true } }, { text: `${pct(m.tgt ? m.act / m.tgt : 0)} achieved`, options: { fontSize: 17, bold: true, color: dark ? C.accent2 : C.accent3, breakLine: true } }, { text: " ", options: { fontSize: 8, breakLine: true } }, { text: `Downtime ${num(m.dt, 1)} h (${pct(m.dtp)})`, options: { fontSize: 14, color: mut, breakLine: true } }, ...(dark && d.sampleYds !== null ? [{ text: `Sample finished ${num(d.sampleYds)} yds`, options: { fontSize: 15, bold: true, color: C.accent2, breakLine: true } }] : []), { text: " ", options: { fontSize: 6, breakLine: true } }, { text: `${d.year} YTD ${num(m.ytd)} yds`, options: { fontSize: 18, bold: true, color: main } }], { x: x + 0.3, y: TOP + 0.35, w: cw - 0.6, h: 3.8, isTextBox: true, margin: 0, valign: "top" });
    });
    note(s, `Downtime % = downtime hours ÷ ${num(H)} available hours (${d.days} days × 24 h), ${d.cats.some((c) => /^lunch/i.test(c)) ? "all causes including lunch/dinner" : "all causes"}.` + (d.sampleYds !== null ? ` Sample finished = 'Sample finished' column on 'Daily' (${pct(d.oct.total ? d.sampleYds / d.oct.total : 0)} of output).` : ""), 5.95);

    // Downtime summary table
    s = content("Month summary", `01 · ${ML} summary`, "Machine wise production and downtime summary");
    const CATS = d.cats, isLunch = (c) => /^lunch/i.test(c);
    const PMs = (d.procMachines || []).map((m) => ({ ...m, prod: (d.proc_names || []).reduce((a, nm, j) => a + (d.procMach[j] === m.name ? d.proc[mi][j] : 0), 0) }));
    const vis = CATS.map((_, k) => k).filter((k) => d.oct.cat_total[k] > 0 || PMs.some((m) => m.cats[k] > 0)), KC = vis.length;
    const sr = [[hdr(d.unit === "shed" ? "Shed" : "Machine"), hdr("Production (yds)", "right"), ...vis.map((k) => hdr((KC > 8 ? ({ Mechanical: "Mech.", Electrical: "Elec.", "Process Change": "Process change", "Input Shortage": "Input short.", "Forklift Unavailability": "Forklift", "CNG Shortage": "CNG", "Trolley Shortage": "Trolley", "Lunch/Dinner": "Lunch/ Dinner" }[CATS[k]] || CATS[k]) : CATS[k].replace("Lunch/Dinner", "Lunch/ Dinner")) + " (h)", "right")), hdr("Total downtime (h)", "right"), hdr("Downtime %", "right")]];
    M.forEach((m, j) => { const b2 = band(j); sr.push([{ text: m, options: { ...b2, bold: true } }, { text: num(d.oct.prod[j]), options: { ...b2, align: "right" } }, ...vis.map((k) => d.oct.cat[j][k]).map((v) => ({ text: num(v, 1), options: { ...b2, align: "right" } })), { text: num(d.oct.dt[j], 1), options: { ...b2, align: "right", bold: true } }, { text: pct(d.oct.dt_pct[j]), options: { ...b2, align: "right" } }]); });
    const tR = { ...totRow, fontSize: KC > 9 ? 12 : KC > 6 ? 13.5 : 14.5 };
    sr.push([{ text: PMs.length ? `${d.name} total` : "Total", options: tR }, { text: num(d.oct.total), options: { ...tR, align: "right" } }, ...vis.map((k) => d.oct.cat_total[k]).map((v) => ({ text: num(v, 1), options: { ...tR, align: "right" } })), { text: num(d.oct.dt_total, 1), options: { ...tR, align: "right" } }, { text: pct(d.oct.dt_total / (H * n)), options: { ...tR, align: "right" } }]);
    if (PMs.length) {
      PMs.forEach((m, j) => { const b2 = band(j); sr.push([{ text: m.name, options: { ...b2, bold: true } }, { text: num(m.prod), options: { ...b2, align: "right" } }, ...vis.map((k) => ({ text: num(m.cats[k], 1), options: { ...b2, align: "right" } })), { text: num(m.total, 1), options: { ...b2, align: "right", bold: true } }, { text: pct(m.total / H), options: { ...b2, align: "right" } }]); });
      const pt = PMs.reduce((a, m) => a + m.total, 0);
      sr.push([{ text: "Processing total", options: tR }, { text: num(PMs.reduce((a, m) => a + m.prod, 0)), options: { ...tR, align: "right" } }, ...vis.map((k) => ({ text: num(PMs.reduce((a, m) => a + m.cats[k], 0), 1), options: { ...tR, align: "right" } })), { text: num(pt, 1), options: { ...tR, align: "right" } }, { text: pct(pt / (H * PMs.length)), options: { ...tR, align: "right" } }]);
    }
    const nRows = n + 1 + (PMs.length ? PMs.length + 1 : 0), srH = PMs.length ? 0.42 : 0.5;
    const [w1, w2, w3, w4] = KC > 8 ? [1.45, 1.15, 0.95, 0.9] : [1.5, 1.5, 1.3, 1.1], cwc = (CW - w1 - w2 - w3 - w4) / KC;
    s.addTable(sr, tOpts({ colW: [w1, w2, ...Array(KC).fill(cwc), w3, w4], rowH: [0.6, ...Array(nRows).fill(srH)], fontSize: KC > 9 ? 10.5 : KC > 6 ? 12 : 13 }));
    if (KC < CATS.length) note(s, `Categories with no hours this month are not shown (${CATS.filter((_, k) => !vis.includes(k)).join(", ")}).`, 6.55);
    const unpl = d.oct.cat_total.map((v, k) => [CATS[k], v]).filter((x) => !isLunch(x[0]) && x[0] !== "Others").sort((a, b2) => b2[1] - a[1]);
    const sy = TOP + 0.6 + nRows * srH + (PMs.length ? 0.35 : 0.5);
    [["Total downtime", `${num(d.oct.dt_total, 1)} h`, mi ? `Previous month ${num(d.prev.dt, 1)} h (${sgn(d.oct.dt_total - d.prev.dt, 1)} h)` : ""], ["Largest cause", unpl[0][0], `${num(unpl[0][1], 1)} h, ${pct(d.oct.dt_total ? unpl[0][1] / d.oct.dt_total : 0, 0)} of all downtime`], ["Maintenance", `${num(d.oct.cat_total[0] + d.oct.cat_total[1], 1)} h`, "Mechanical + electrical breakdowns"]].forEach(([lab, big, sm], i) => {
      const w = (CW - 0.6) / 3, x = MX + i * (w + 0.3);
      card(s, x, sy, w, 1.45, i === 0, `${lab} card`);
      s.addText([{ text: lab, options: { fontSize: 13, color: i === 0 ? "BFC9DA" : C.accent5, breakLine: true } }, { text: big, options: { fontSize: 24, bold: true, color: i === 0 ? C.background1 : C.text1, breakLine: true } }, { text: sm, options: { fontSize: 12, color: i === 0 ? "BFC9DA" : C.accent5 } }], { x: x + 0.25, y: sy + 0.1, w: w - 0.5, h: 1.25, isTextBox: true, margin: 0, valign: "middle" });
    });

    // Weaving and Finishing keep the chart slides only (the table slides repeat the charts)
    const lean = !!d.spares || !!F;
    // Daily chart
    pres.addSection({ title: "Daily data" });
    s = content("Daily data", "02 · Daily data", `Daily production in ${ML}`);
    {
      const dl = d.daily.map((x) => String(x.day));
      // stacked bars per machine + an invisible line carrying the day total as a label ("45k")
      s.addChart([
        { type: pres.charts.BAR, data: M.map((m, j) => ({ name: m, labels: dl, values: d.daily.map((x) => Math.round(x.prod[j] / 100) / 10) })), options: { barDir: "col", barGrouping: "stacked", barGapWidthPct: 40, chartColors: [HEX.accent1, HEX.accent2, HEX.accent4].slice(0, n) } },
        { type: pres.charts.LINE, data: [{ name: "Day total", labels: dl, values: d.daily.map((x) => Math.round(x.total / 1000)) }], options: { chartColors: ["FFFFFF"], lineSize: 0, lineDataSymbol: "none", showValue: true, dataLabelPosition: "t", dataLabelFormatCode: '0"k";-0"k";""', dataLabelFontSize: 8, dataLabelColor: "14213D" } },
      ], { ...cb, x: MX, y: TOP, w: 8.3, h: 5.1, showLegend: true, legendPos: "t", valAxisMinVal: 0, valAxisLabelFormatCode: "0", showValAxisTitle: true, valAxisTitle: "Thousand yds", catAxisLabelFontSize: 9, objectName: "Daily production chart" });
    }
    const ax = 9.2, aw = W - MX - ax;
    card(s, ax, TOP, aw, 1.35, true, "Average card");
    s.addText([{ text: "Average per day", options: { fontSize: 13, color: "BFC9DA", breakLine: true } }, { text: `${num(d.oct.total / d.daily.length)} yds`, options: { fontSize: 26, bold: true, color: C.background1 } }], { x: ax + 0.25, y: TOP + 0.1, w: aw - 0.5, h: 1.15, isTextBox: true, margin: 0, valign: "middle" });
    card(s, ax, TOP + 1.6, aw, 3.5, false, "Analysis card");
    const bestD = d.daily.reduce((a, x) => (x.total > a.total ? x : a)), worstD = (d.daily.filter((x) => x.total > 0).length ? d.daily.filter((x) => x.total > 0) : d.daily).reduce((a, x) => (x.total < a.total ? x : a));
    const bl = (t, last) => ({ text: t, options: { bullet: true, fontSize: 13, color: C.accent5, breakLine: !last } });
    s.addText([{ text: "Analysis", options: { fontSize: 16, bold: true, color: C.text1, breakLine: true } }, ...(d.top_causes.length ? [bl(`Production loss mainly due to ${d.top_causes.slice(0, 3).map((c) => c[0]).join(", ")}`)] : []), bl(`Total downtime ${num(d.oct.dt_total, 1)} h` + (mi ? `; previous month ${num(d.prev.dt, 1)} h` : "")), ...M.map((m, j) => bl(`${m} downtime ${pct(d.oct.dt_pct[j], 2)}`)), bl(`Best day ${bestD.date} (${num(bestD.total)} yds); lowest ${worstD.date} (${num(worstD.total)} yds)`, true)], { x: ax + 0.25, y: TOP + 1.75, w: aw - 0.5, h: 3.2, isTextBox: true, margin: 0, valign: "top", paraSpaceAfter: 5 });

    // Daily table
    if (!lean) {
    s = content("Daily data", "02 · Daily data", "Daily production and downtime data");
    let dh, dw;
    if (n === 2) { dh = ["Date", `${M[0]} (yds)`, `${M[1]} (yds)`, "Total (yds)", `${M[0]} down (h)`, `${M[0]} run (h)`, `${M[1]} down (h)`, `${M[1]} run (h)`, "Cause of downtime"]; dw = [0.85, 1.05, 1.05, 1.05, 0.95, 0.95, 0.95, 0.95, 4.333]; }
    else { dh = ["Date", ...M.map((m) => `${m} (yds)`), "Total (yds)", ...M.map((m) => `${m} down (h)`), "Cause of downtime"]; const pw = 0.95, tw = 1.05, dw1 = 0.9; dw = [0.85, ...Array(n).fill(pw), tw, ...Array(n).fill(dw1), CW - 0.85 - n * pw - tw - n * dw1]; }
    const drows = [dh.map((h, j) => hdr(h, j === 0 || j === dh.length - 1 ? "left" : "right", { fontSize: 9 }))];
    d.daily.forEach((x, i) => { const b2 = band(i); const vals = n === 2 ? [x.date, num(x.prod[0]), num(x.prod[1]), num(x.total), num(x.dt[0], 2), num(x.run[0], 2), num(x.dt[1], 2), num(x.run[1], 2), x.cause] : [x.date, ...x.prod.map((v) => num(v)), num(x.total), ...x.dt.map((v) => num(v, 1)), x.cause]; drows.push(vals.map((v, j) => ({ text: v, options: { ...b2, align: j === 0 || j === vals.length - 1 ? "left" : "right" } }))); });
    const tv = n === 2 ? ["Total", num(d.oct.prod[0]), num(d.oct.prod[1]), num(d.oct.total), num(d.oct.dt[0], 1), num(d.oct.run[0], 1), num(d.oct.dt[1], 1), num(d.oct.run[1], 1), ""] : ["Total", ...d.oct.prod.map((v) => num(v)), num(d.oct.total), ...d.oct.dt.map((v) => num(v, 1)), ""];
    drows.push(tv.map((v, j) => ({ text: v, options: { ...totRow, align: j === 0 ? "left" : "right" } })));
    s.addTable(drows, tOpts({ y: 1.25, colW: dw, rowH: [0.32, ...Array(d.daily.length).fill(Math.min(0.2, 5.1 / d.daily.length)), 0.2], fontSize: 8, margin: [0, 0.05, 0, 0.05] }));
    }

    // Monthly chart
    pres.addSection({ title: `${d.year} trend` });
    s = content(`${d.year} trend`, `03 · ${d.year} trend`, `Monthly production, January–${ML}`);
    s.addChart(pres.charts.BAR, [{ name: "Production", labels: d.months.map((m) => m.m), values: d.months.map((m) => Math.round(m.total / 1e4) / 100) }], { ...cb, x: MX, y: TOP, w: CW, h: 4.95, barDir: "col", chartColors: d.months.map((m, i) => (i === mi ? HEX.accent2 : HEX.accent1)), showLegend: false, barGapWidthPct: 55, showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: '0.00" M"', dataLabelFontSize: 12, dataLabelColor: "14213D", valAxisMinVal: 0, valAxisLabelFormatCode: "0.0", showValAxisTitle: true, valAxisTitle: "Million yds", catAxisLabelFontSize: 12, objectName: "Monthly production chart" });
    note(s, `${d.year} to date: ${num(d.ytd.total)} yds (${myds(d.ytd.total)}), average ${myds(d.ytd.total / d.months.length)} a month. ${ML} in orange.`, 6.4);

    // Monthly table
    if (!lean) {
    s = content(`${d.year} trend`, `03 · ${d.year} trend`, `Monthly production data ${d.year}`);
    const mh = ["Month", ...M.map((m) => `${m} (yds)`), "Total (yds)", "Downtime (h)", "Downtime %"];
    const mr = [mh.map((h, j) => hdr(h, j ? "right" : "left"))];
    d.months.forEach((m, i) => { const o = i === mi ? curRow : band(i); mr.push([m.ml, ...m.prod.map((v) => num(v)), num(m.total), num(m.dt_total, 1), pct(m.dt_pct)].map((v, j) => ({ text: v, options: { ...o, align: j ? "right" : "left" } }))); });
    mr.push([`${d.year} YTD`, ...d.ytd.per.map((v) => num(v)), num(d.ytd.total), num(d.ytd.dt, 1), ""].map((v, j) => ({ text: v, options: { ...totRow, align: j ? "right" : "left" } })));
    const mcw = (CW - 1.8) / (mh.length - 1);
    s.addTable(mr, tOpts({ colW: [1.8, ...Array(mh.length - 1).fill(mcw)], rowH: d.months.length > 10 ? 0.36 : 0.42 }));
    note(s, `${ML} highlighted. Downtime % covers all causes.`, 6.55);
    }

    // Downtime chart
    pres.addSection({ title: "Downtime" });
    s = content("Downtime", "04 · Downtime", `${ML} downtime by category`);
    const catL = CATS, top = unpl[0][0];
    s.addChart(pres.charts.BAR, [{ name: "Hours", labels: catL.map((c, k) => `${c} (${pct(d.oct.dt_total ? d.oct.cat_total[k] / d.oct.dt_total : 0, 0)})`), values: d.oct.cat_total }], { ...cb, x: MX, y: TOP, w: 7.6, h: 4.9, barDir: "bar", chartColors: catL.map((c) => (isLunch(c) ? HEX.accent4 : c === top ? HEX.accent2 : HEX.accent1)), showLegend: false, showTitle: true, title: `Hours lost in ${ML} · total ${num(d.oct.dt_total, 1)} h`, titleFontSize: 14, titleColor: "14213D", showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: '0.0" h"', dataLabelFontSize: 12, dataLabelColor: "14213D", catAxisOrientation: "maxMin", catAxisLabelFontSize: 13, valAxisHidden: true, valGridLine: { style: "none" }, barGapWidthPct: 50, objectName: "Downtime chart" });
    const rx = 8.6, rw = W - MX - rx;
    card(s, rx, TOP, rw, 1.6, true, "Downtime card");
    s.addText([{ text: `${num(d.oct.dt_total, 1)} h`, options: { fontSize: 30, bold: true, color: C.background1, breakLine: true } }, { text: `Total downtime, ${pct(d.oct.dt_total / (H * n))} of available hours.` + (mi ? ` Previous month ${num(d.prev.dt, 1)} h` : ""), options: { fontSize: 13, color: "BFC9DA" } }], { x: rx + 0.25, y: TOP + 0.1, w: rw - 0.5, h: 1.4, isTextBox: true, margin: 0, valign: "middle" });
    card(s, rx, TOP + 1.85, rw, 1.25, false, "Top cause card");
    s.addText([{ text: `Largest cause: ${top}`, options: { fontSize: 15, bold: true, color: C.text1, breakLine: true } }, { text: `${num(unpl[0][1], 1)} h, ${pct(d.oct.dt_total ? unpl[0][1] / d.oct.dt_total : 0, 0)} of downtime`, options: { fontSize: 13, color: C.accent5 } }], { x: rx + 0.25, y: TOP + 1.95, w: rw - 0.5, h: 1.05, isTextBox: true, margin: 0, valign: "middle" });
    card(s, rx, TOP + 3.35, rw, 1.55, false, "By machine card");
    s.addText([{ text: `Downtime by ${d.unit}`, options: { fontSize: 15, bold: true, color: C.text1, breakLine: true } }, ...M.map((m, j) => ({ text: `${m}: ${num(d.oct.dt[j], 1)} h (${pct(d.oct.dt_pct[j])})`, options: { fontSize: 13, color: C.accent5, breakLine: j < n - 1 } }))], { x: rx + 0.25, y: TOP + 3.45, w: rw - 0.5, h: 1.35, isTextBox: true, margin: 0, valign: "middle" });
    note(s, CATS.some(isLunch) ? "Grey = planned lunch/dinner break · orange = largest cause" : "Orange = largest cause", 6.4);

    // Monthly downtime table
    if (!lean) {
    s = content("Downtime", "04 · Downtime", `Monthly downtime by category, ${d.year} (hours)`);
    const th = ["Month", ...CATS.map((c) => c.replace("Lunch/Dinner", "Lunch/ Dinner")), "Total", "Downtime %"], tr = [th.map((t, j) => hdr(t, j ? "right" : "left"))];
    d.months.forEach((m, i) => { const o = i === mi ? curRow : band(i); tr.push([m.ml, ...m.cats.map((v) => num(v, 1)), num(m.dt_total, 1), pct(m.dt_pct)].map((v, j) => ({ text: v, options: { ...o, align: j ? "right" : "left" } }))); });
    const ytdC = CATS.map((_, k) => d.months.reduce((a, m) => a + m.cats[k], 0));
    tr.push([`${d.year} YTD`, ...ytdC.map((v) => num(v, 1)), num(d.ytd.dt, 1), ""].map((v, j) => ({ text: v, options: { ...totRow, align: j ? "right" : "left" } })));
    const mcw2 = (CW - 1.6 - 1.2 - 1.3) / KC;
    s.addTable(tr, tOpts({ colW: [1.6, ...Array(KC).fill(mcw2), 1.2, 1.3], rowH: d.months.length > 10 ? 0.36 : 0.42 }));
    note(s, "Downtime % = all downtime hours ÷ available machine hours.", 6.55);
    }

    // Wastage and rejection (Weaving)
    if (d.waste || d.rej) {
      pres.addSection({ title: "Wastage & rejection" });
      const hq = { hdr, band, totRow, tOpts, note, card, cb, C, HEX, MX, CW, W, TOP, charts: pres.charts };
      if (d.waste) wasteSlide(content("Wastage & rejection", "05 · Wastage & rejection", F ? "Fabric wastage: sanforizing and back processing" : "Yarn wastage: warp and weft"), d, hq, d.unitL || "yds");
      if (d.rej) rejSlide(content("Wastage & rejection", "05 · Wastage & rejection", F ? "Finished fabric rejection %: fault wise" : "Grey fabric rejection %: fault wise"), d, hq, d.unitL || "yds");
    }

    // Yearly
    if (!lean) {
    pres.addSection({ title: "Overview" });
    s = content("Overview", (d.waste || d.rej ? "06" : "05") + " · Overview", `Yearly ${dep.toLowerCase()} production ${d.yearly[0].year}–${d.year}`);
    const yr = [[hdr("Year"), hdr("Production (yds)", "right"), hdr("Highest month (yds)", "right"), hdr("Monthly average (yds)", "right"), hdr("Remarks")]];
    d.yearly.forEach((y, i) => { const o = y.year === d.year ? curRow : band(i); yr.push([String(y.year), num(y.prod), num(y.high), num(y.avg), y.remark].map((v, j) => ({ text: v, options: { ...o, align: j && j < 4 ? "right" : "left" } }))); });
    s.addTable(yr, tOpts({ w: 8.6, colW: [1.0, 1.9, 1.9, 1.9, 1.9], rowH: 0.56, fontSize: 14 }));
    const yc = 9.6, ycw = W - MX - yc;
    [[myds(d.peak_year.v) + " yds", `Peak year · ${d.peak_year.year}`], [myds(d.best_month.v) + " yds", `Best month · ${d.best_month.label}`], [myds(d.ytd.total) + " yds", `${d.year} so far · ${rng}`]].forEach(([big, sm], i) => {
      const y = TOP + i * 1.5; card(s, yc, y, ycw, 1.3, i === 2, `Stat ${i + 1}`);
      s.addText([{ text: big, options: { fontSize: 26, bold: true, color: i === 2 ? C.background1 : C.text1, breakLine: true } }, { text: sm, options: { fontSize: 13, color: i === 2 ? "BFC9DA" : C.accent5 } }], { x: yc + 0.25, y: y + 0.1, w: ycw - 0.5, h: 1.1, isTextBox: true, margin: 0, valign: "middle" });
    });

    // Last 12
    if (d.last12.length) {
      s = content("Overview", (d.waste || d.rej ? "06" : "05") + " · Overview", "Last 12 months production");
      const l12 = d.last12, pk = l12.reduce((a, x) => (x[1] > a[1] ? x : a));
      s.addChart(pres.charts.BAR, [{ name: "Production", labels: l12.map((x) => x[0]), values: l12.map((x) => Math.round(x[1] / 1e4) / 100) }], { ...cb, x: MX, y: TOP, w: CW, h: 4.95, barDir: "col", chartColors: l12.map((x) => (x === pk ? HEX.accent2 : HEX.accent1)), showLegend: false, barGapWidthPct: 50, showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.00", dataLabelFontSize: 12, dataLabelColor: "14213D", valAxisMinVal: 0, valAxisLabelFormatCode: "0.0", showValAxisTitle: true, valAxisTitle: "Million yds", catAxisLabelFontSize: 12, objectName: "Last 12 months chart" });
      note(s, `Peak month: ${pk[0]} · ${myds(pk[1])} yds (orange). 12-month total ${myds(l12.reduce((a, x) => a + x[1], 0))} yds.`, 6.4);
    }
    }

    // Processing
    let secNo = (d.waste || d.rej) && !lean ? 7 : 6;
    if (d.proc) {
      pres.addSection({ title: "Processing" });
      // one page: every process, October vs previous month, average and year to date, plus the monthly mix
      s = content("Processing", `0${secNo} · Processing`, `Processing production, ${ML} and ${d.year} to date (yds)`);
      const PN = d.proc_names, pv = (j, i) => d.proc[i][j];
      const pm = mi ? mi - 1 : null, avgOf = (j) => (mi ? d.proc.slice(0, mi).reduce((a, r) => a + r[j], 0) / mi : 0);
      const chg = (a, b2) => (a && b2 ? `${sgn((a / b2 - 1) * 100, 1)}%` : "–");
      const tcol = (a, b2) => (!b2 ? C.text1 : a >= b2 ? C.accent1 : C.accent3);
      const hasDT = !!d.procDT && !d.procMachines;
      const hd = ["Process", ML, ...(hasDT ? [`${MSHORT[mi]} downtime (h)`] : []), ...(mi ? [MONTHS[pm], `vs ${MSHORT[pm]}`, `Jan–${MSHORT[pm]} avg`, "vs avg"] : []), `${d.year} YTD`, "Share of YTD"];
      const ptab = [hd.map((t, j) => hdr(t, j ? "right" : "left"))];
      const ytd = PN.map((_, j) => d.proc.reduce((a, r) => a + r[j], 0)), YT = ytd.reduce((a, x) => a + x, 0);
      PN.forEach((nm, j) => {
        const o = band(j), oc = pv(j, mi), pr = mi ? pv(j, pm) : 0, av = avgOf(j);
        const cells = [{ text: nm, options: { ...o, bold: true } }, { text: oc ? num(oc) : "–", options: { ...o, align: "right", bold: true } }];
        if (hasDT) cells.push({ text: d.procDT[j] ? num(d.procDT[j], 1) : "–", options: { ...o, align: "right" } });
        if (mi) cells.push({ text: pr ? num(pr) : "–", options: { ...o, align: "right" } }, { text: chg(oc, pr), options: { ...o, align: "right", bold: true, color: tcol(oc, pr) } }, { text: av ? num(av) : "–", options: { ...o, align: "right" } }, { text: chg(oc, av), options: { ...o, align: "right", bold: true, color: tcol(oc, av) } });
        cells.push({ text: num(ytd[j]), options: { ...o, align: "right" } }, { text: pct(YT ? ytd[j] / YT : 0, 0), options: { ...o, align: "right" } });
        ptab.push(cells);
      });
      const tO = PN.reduce((a, _, j) => a + pv(j, mi), 0), tP = mi ? PN.reduce((a, _, j) => a + pv(j, pm), 0) : 0, tA = PN.reduce((a, _, j) => a + avgOf(j), 0);
      ptab.push([{ text: "Total", options: totRow }, { text: num(tO), options: { ...totRow, align: "right" } }, ...(hasDT ? [{ text: num(d.procDT.reduce((a, x) => a + x, 0), 1), options: { ...totRow, align: "right" } }] : []), ...(mi ? [{ text: num(tP), options: { ...totRow, align: "right" } }, { text: chg(tO, tP), options: { ...totRow, align: "right", color: tcol(tO, tP) } }, { text: num(tA), options: { ...totRow, align: "right" } }, { text: chg(tO, tA), options: { ...totRow, align: "right", color: tcol(tO, tA) } }] : []), { text: num(YT), options: { ...totRow, align: "right" } }, { text: "100%", options: { ...totRow, align: "right" } }]);
      const pw = (CW - 1.7) / (hd.length - 1);
      s.addTable(ptab, tOpts({ y: TOP, colW: [1.7, ...Array(hd.length - 1).fill(pw)], rowH: [0.42, ...Array(PN.length + 1).fill(0.33)], fontSize: hd.length > 9 ? 11 : 12 }));
      const cy = TOP + 0.42 + 0.33 * (PN.length + 1) + 0.2;
      const pal = [HEX.accent1, HEX.accent2, HEX.accent4, HEX.accent5, HEX.accent3, "7FA3CF"];
      s.addChart(pres.charts.BAR, PN.map((nm, j) => ({ name: nm, labels: d.months.map((m) => m.m), values: d.proc.map((r) => Math.round(r[j] / 1000)) })), { ...cb, x: MX, y: cy, w: CW, h: 6.55 - cy, barDir: "col", barGrouping: "stacked", barGapWidthPct: 45, chartColors: pal.slice(0, PN.length), showLegend: true, legendPos: "r", legendFontSize: 11, showTitle: true, title: "Monthly processing production by process (thousand yds)", titleFontSize: 12, titleColor: "14213D", valAxisMinVal: 0, valAxisLabelFormatCode: "#,##0", valAxisLabelFontSize: 10, catAxisLabelFontSize: 11, objectName: "Processing monthly chart" });
      note(s, `${d.procMachines ? "Back-process downtime (Desize machine, Stenter) on the next slide. " : ""}Blue = up, brown = down. Back-process chemicals: 'Back Process Chem' sheet.`, 6.6);
      if (d.procMachines) {
        const skip = (k) => /^input shortage/i.test(k);
        const PM = d.procMachines.filter((m) => !/stenter/i.test(m.name)).map((m) => ({ ...m, cats: m.cats.map((v, ci) => (skip(d.cats[ci]) ? 0 : v)), total: m.cats.reduce((a, v, ci) => a + (skip(d.cats[ci]) ? 0 : v), 0) })), Hm = d.days * 24;
        s = content("Processing", `0${secNo} · Processing`, `${ML} back-process downtime: ${PM.map((m) => m.name).join(" and ")}`);
        const used = d.cats.map((k, ci) => [k, ci]).filter(([, ci]) => PM.some((m) => m.cats[ci] > 0));
        // cards
        const cw4 = (CW - 0.3 * (PM.length - 1)) / PM.length;
        PM.forEach((m, i) => {
          const x = MX + i * (cw4 + 0.3), dark = i === 0, top = used.filter(([k]) => !/^(others|holiday|lunch)/i.test(k)).reduce((a, [k, ci]) => (m.cats[ci] > a[1] ? [k, m.cats[ci]] : a), ["–", 0]);
          card(s, x, TOP, cw4, 1.0, dark, `${m.name} card`);
          s.addText([{ text: `${m.name}: ${num(m.total, 1)} h · ${pct(m.total / Hm)} of ${num(Hm)} h`, options: { fontSize: 18, bold: true, color: dark ? C.background1 : C.text1, breakLine: true } }, { text: m.total && top[1] ? `Largest cause: ${top[0]} ${num(top[1], 1)} h (${pct(top[1] / m.total, 0)})` : m.total ? "No breakdowns – planned stops only" : "No downtime recorded", options: { fontSize: 12, color: dark ? "BFC9DA" : C.accent5 } }], { x: x + 0.25, y: TOP + 0.05, w: cw4 - 0.5, h: 0.9, isTextBox: true, margin: 0, valign: "middle" });
        });
        // table: category rows × machines
        const th2 = [hdr("Category"), ...PM.flatMap((m) => [hdr(`${m.name} (h)`, "right"), hdr("%", "right")])];
        const t3 = [th2];
        used.forEach(([k, ci], i) => { const o = band(i); t3.push([{ text: k, options: { ...o, bold: true } }, ...PM.flatMap((m) => [{ text: m.cats[ci] ? num(m.cats[ci], 1) : "–", options: { ...o, align: "right" } }, { text: m.cats[ci] ? pct(m.cats[ci] / Hm) : "–", options: { ...o, align: "right" } }])]); });
        t3.push([{ text: "Total downtime", options: totRow }, ...PM.flatMap((m) => [{ text: num(m.total, 1), options: { ...totRow, align: "right" } }, { text: pct(m.total / Hm), options: { ...totRow, align: "right" } }])]);
        const tw3 = 6.0, cwc = (tw3 - 1.9) / (PM.length * 2);
        s.addTable(t3, tOpts({ y: TOP + 1.2, w: tw3, colW: [1.9, ...Array(PM.length * 2).fill(cwc)], rowH: Math.min(0.42, 4.0 / (used.length + 2)), fontSize: 12 }));
        const catPal = [HEX.accent1, "7FA3CF", HEX.accent2, HEX.accent3, HEX.accent4, "6B8E5A", "C9C2B2", HEX.accent5];
        s.addChart(pres.charts.BAR, PM.map((m, i) => ({ name: m.name, labels: used.map(([k]) => k), values: used.map(([, ci]) => Math.round(m.cats[ci] * 10) / 10) })), { ...cb, x: MX + tw3 + 0.35, y: TOP + 1.2, w: CW - tw3 - 0.35, h: 4.0, barDir: "bar", barGrouping: "clustered", barGapWidthPct: 40, chartColors: [HEX.accent1, HEX.accent2], showLegend: true, legendPos: "t", legendFontSize: 11, showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: '0.0" h"', dataLabelFontSize: 10, catAxisOrientation: "maxMin", catAxisLabelFontSize: 12, valAxisHidden: true, valGridLine: { style: "none" }, objectName: "Back-process downtime chart" });
        note(s, `From 'Processing Daily'. % = hours ÷ ${num(Hm)} h. Desize machine: Hot Wash, Desizing, Mercerizing, RFD, Over Dyeing · Stenter: Heatsetting.`, 6.6);
      }
      secNo++;
    }

    // Chemicals
    if (d.chem && d.chem.length) {
      pres.addSection({ title: "Chemicals" });
      if (d.chemProc && d.chemProc.some((x) => x.kg > 0) && d.chemAreas && d.chemAreas.length) {
        s = content("Chemicals", `0${secNo} · Chemicals`, `${ML} chemical consumption and cost by process`);
        const sh = (n) => n.replace(/\s*\(Bruckner \+ Cibitex\)/, "");
        const noSt = (n) => !/stenter/i.test(n), P = d.chemProc.filter((x) => x.kg > 0 && noSt(x.area)), groups = [];
        P.forEach((x) => { const g = groups.find((g2) => g2.area === x.area); g ? g.rows.push(x) : groups.push({ area: x.area, rows: [x] }); });
        const lt = [[hdr("Process"), hdr("Chemical"), hdr("Qty (kg)", "right"), hdr("Actual (g/yd)", "right"), hdr("Standard (g/yd)", "right")]];
        groups.forEach((g, gi) => { const o = band(gi); g.rows.forEach((x, k) => { const act = x.prod ? (x.kg * 1000) / x.prod : null, over = x.std !== null && act !== null && act > x.std; lt.push([...(k === 0 ? [{ text: sh(g.area), options: { ...o, bold: true, rowspan: g.rows.length, valign: "middle" } }] : []), { text: x.chem, options: o }, { text: num(x.kg, 1), options: { ...o, align: "right" } }, { text: act === null ? "–" : num(act, 2), options: { ...o, align: "right", bold: true, color: x.std === null ? C.text1 : over ? C.accent3 : C.accent1 } }, { text: x.std === null ? "–" : num(x.std, 2), options: { ...o, align: "right" } }]); }); });
        const nL = lt.length, lh = Math.min(0.3, (6.75 - TOP) / nL), lw = 7.15;
        s.addTable(lt, tOpts({ x: MX, y: TOP, w: lw, colW: [1.45, 2.1, 1.15, 1.2, lw - 5.9], rowH: lh, fontSize: lh < 0.24 ? 9 : 10, margin: [0.01, 0.05, 0.01, 0.05] }));
        const rx = MX + lw + 0.25, rw = W - MX - rx;
        const A = d.chemAreas.filter((x) => noSt(x.name)).map((x) => ({ ...x, short: sh(x.name) })), isFin = (x) => /sanfori/i.test(x.name), Pr = A.filter((x) => !isFin(x)), Fn = A.filter(isFin);
        const st = [[hdr("Process"), hdr("Production (yds)", "right"), hdr("Cost (USD)", "right"), hdr("USD/yd", "right"), hdr("Std USD/yd", "right")]];
        A.forEach((x, i) => { const o = band(i), u = x.cost && x.prod ? x.cost / x.prod : null, over = u !== null && x.stdUsd !== null && u > x.stdUsd; st.push([{ text: x.short, options: { ...o, bold: true } }, { text: x.prod ? num(x.prod) : "–", options: { ...o, align: "right" } }, { text: x.cost ? num(x.cost) : "–", options: { ...o, align: "right" } }, { text: u === null ? "–" : num(u, 4), options: { ...o, align: "right", bold: true, color: x.stdUsd === null ? C.text1 : over ? C.accent3 : C.accent1 } }, { text: x.stdUsd === null ? "–" : num(x.stdUsd, 4), options: { ...o, align: "right" } }]); });
        const tot = (lab, arr) => { const pr2 = arr.reduce((a, x) => a + x.prod, 0), co = arr.reduce((a, x) => a + x.cost, 0); return [{ text: lab, options: totRow }, { text: num(pr2), options: { ...totRow, align: "right" } }, { text: num(co), options: { ...totRow, align: "right" } }, { text: pr2 ? num(co / pr2, 4) : "–", options: { ...totRow, align: "right" } }, { text: "", options: totRow }]; };
        if (Fn.length) st.push(tot("Finishing total", Fn));
        if (Pr.length) st.push(tot("Processing total", Pr));
        s.addTable(st, tOpts({ x: rx, y: TOP, w: rw, colW: [1.35, 1.05, 0.85, 0.75, rw - 4.0], rowH: 0.36, fontSize: 10, margin: [0.02, 0.05, 0.02, 0.05] }));
        const tc = A.reduce((a, x) => a + x.cost, 0), tk = P.reduce((a, x) => a + x.kg, 0), cy = TOP + st.length * 0.36 + 0.3;
        card(s, rx, cy, rw, 1.1, true, "Chemical cost total card");
        s.addText([{ text: `USD ${num(tc)}`, options: { fontSize: 24, bold: true, color: C.background1, breakLine: true } }, { text: `${ML} total chemical cost · ${num(tk)} kg`, options: { fontSize: 11, color: "BFC9DA" } }], { x: rx + 0.2, y: cy + 0.05, w: rw - 0.4, h: 1.0, isTextBox: true, margin: 0, valign: "middle" });
      } else if (d.chemPerYd) {
        s = content("Chemicals", `0${secNo} · Chemicals`, `${ML} chemical consumption`);
        const cr = [[hdr("Chemical"), hdr("Qty (kg)", "right"), hdr("Actual (kg/yd)", "right"), hdr("Standard (kg/yd)", "right")]];
        d.chem.forEach((c, i) => { const o = band(i); cr.push([{ text: c.chem, options: { ...o, bold: true } }, { text: num(c.total, 1), options: { ...o, align: "right" } }, { text: num(c.act, 5), options: { ...o, align: "right", bold: true, color: c.std && c.act > c.std ? C.accent3 : C.accent1 } }, { text: num(c.std, 5), options: { ...o, align: "right" } }]); });
        const tk = d.chem.reduce((a, c) => a + c.total, 0), ts = d.chem.reduce((a, c) => a + c.std, 0);
        cr.push([{ text: "Total", options: totRow }, { text: num(tk, 1), options: { ...totRow, align: "right" } }, { text: num(d.oct.total ? tk / d.oct.total : 0, 5), options: { ...totRow, align: "right" } }, { text: num(ts, 5), options: { ...totRow, align: "right" } }]);
        s.addTable(cr, tOpts({ w: 9.0, colW: [3.6, 1.8, 1.8, 1.8], rowH: Math.min(0.42, 5.0 / (d.chem.length + 2)), fontSize: d.chem.length > 10 ? 12 : 13 }));
        const ov = d.chem.filter((c) => c.std && c.act > c.std);
        const rx = 9.75, rw = W - MX - rx;
        card(s, rx, TOP, rw, 1.05, true, "Chemicals total card");
        s.addText([{ text: `${num(tk)} kg`, options: { fontSize: 22, bold: true, color: C.background1, breakLine: true } }, { text: `${ML} total · ${ov.length} of ${d.chem.length} above standard`, options: { fontSize: 11, color: "BFC9DA" } }], { x: rx + 0.2, y: TOP + 0.05, w: rw - 0.4, h: 0.95, isTextBox: true, margin: 0, valign: "middle" });
        if (d.chemAreas && d.chemAreas.length) {
          const hasCost = d.chemAreas.some((x) => x.cost > 0);
          const at = [[hdr("Area"), hdr("kg", "right"), hdr("kg/yd", "right"), ...(hasCost ? [hdr("USD/yd", "right")] : [])]];
          d.chemAreas.forEach((x, i) => { const o = band(i); at.push([{ text: x.name.replace(/\s*\(Bruckner \+ Cibitex\)/, ""), options: { ...o, bold: true } }, { text: x.kg ? num(x.kg) : "–", options: { ...o, align: "right" } }, { text: x.kg && x.prod ? num(x.kg / x.prod, 4) : "–", options: { ...o, align: "right" } }, ...(hasCost ? [{ text: x.cost && x.prod ? num(x.cost / x.prod, 4) : "–", options: { ...o, align: "right", bold: true } }] : [])]); });
          s.addText("Chemicals by area", { x: rx, y: TOP + 1.2, w: rw, h: 0.3, fontSize: 12, bold: true, color: C.text1, isTextBox: true, margin: 0 });
          s.addTable(at, tOpts({ x: rx, y: TOP + 1.52, w: rw, colW: hasCost ? [1.15, 0.62, 0.6, rw - 2.37] : [1.35, 0.8, rw - 2.15], rowH: 0.34, fontSize: 10.5, margin: [0.02, 0.05, 0.02, 0.05] }));
        }
        note(s, "From 'Chemicals Daily'. Actual kg/yd = quantity ÷ department production; area kg/yd = area's chemicals ÷ that area's production. Brown = above standard.", 6.55);
      } else {
      s = content("Chemicals", `0${secNo} · Chemicals`, `${ML} chemical consumption (kg per 1000 yds)`);
      const crow = [[hdr("Chemical"), hdr("Standard", "right"), ...M.map((m) => hdr(m, "right")), hdr("Department", "right"), hdr("Variance", "right"), hdr("Total (kg)", "right")]];
      d.chem.forEach((c, i) => { const b2 = band(i); crow.push([{ text: c.chem, options: b2 }, { text: num(c.std, 2), options: { ...b2, align: "right" } }, ...c.per.map((v, j) => ({ text: num(d.oct.prod[j] ? v / d.oct.prod[j] * 1000 : 0, 2), options: { ...b2, align: "right" } })), { text: num(c.act, 2), options: { ...b2, align: "right", bold: true } }, { text: sgn(c.var * 100, 1) + "%", options: { ...b2, align: "right", bold: true, color: c.var > 0 ? C.accent3 : C.accent1 } }, { text: num(c.total, 1), options: { ...b2, align: "right" } }]); });
      crow.push([{ text: "Total", options: totRow }, { text: "", options: totRow }, ...M.map(() => ({ text: "", options: totRow })), { text: num(d.chem.reduce((a, c) => a + c.total, 0) / d.oct.total * 1000, 2), options: { ...totRow, align: "right" } }, { text: "", options: totRow }, { text: num(d.chem.reduce((a, c) => a + c.total, 0), 1), options: { ...totRow, align: "right" } }]);
      const mw = (CW - (2.8 + 1.3 + 1.3 + 1.6)) / (n + 1);
      s.addTable(crow, tOpts({ colW: [2.8, 1.3, ...Array(n).fill(mw), mw, 1.3, 1.6], rowH: Math.min(d.chem.length > 6 ? 0.42 : 0.5, 5.0 / (d.chem.length + 2)), fontSize: d.chem.length > 10 ? 12 : 13 }));
      note(s, `${d.chem.filter((c) => c.var > 0).length} of ${d.chem.length} chemicals above standard. Variance = department actual vs standard (+ = over).`, 6.55);
      }
      if (!lean) {
      s = content("Chemicals", `0${secNo} · Chemicals`, `Monthly chemical consumption ${d.year}`);
      const ch = [[hdr("Month"), hdr("Chemicals (kg)", "right"), hdr("Production (yds)", "right"), hdr("kg per 1000 yds", "right")]];
      d.chem_trend.forEach((t, i) => { const o = i === mi ? curRow : band(i); ch.push([d.months[i].ml, num(t.kg), num(t.prod), num(t.per, 2)].map((v, j) => ({ text: v, options: { ...o, align: j ? "right" : "left" } }))); });
      const sk = d.chem_trend.reduce((a, t) => a + t.kg, 0);
      ch.push([`${d.year} YTD`, num(sk), num(d.ytd.total), num(sk / d.ytd.total * 1000, 2)].map((v, j) => ({ text: v, options: { ...totRow, align: j ? "right" : "left" } })));
      s.addTable(ch, tOpts({ w: 9.0, colW: [2.4, 2.2, 2.2, 2.2], rowH: d.months.length > 10 ? 0.36 : 0.42 }));
      }
      secNo++;
    }

    // Spares
    if (d.spares && d.spares.length) {
      pres.addSection({ title: "Spare parts" });
      s = content("Spare parts", `0${secNo} · Spare parts`, `${ML} spare parts issued`);
      const srw = [[hdr("Item"), hdr("Category"), hdr("Qty", "right"), hdr("Unit price (BDT)", "right"), hdr("Value (BDT)", "right")]];
      d.spares.forEach((it, i) => { const b2 = band(i); srw.push([{ text: it.item, options: b2 }, { text: it.cat, options: b2 }, { text: num(it.qty), options: { ...b2, align: "right" } }, { text: num(it.price), options: { ...b2, align: "right" } }, { text: num(it.value), options: { ...b2, align: "right" } }]); });
      const tvs = d.spares.reduce((a, x) => a + x.value, 0);
      srw.push([{ text: "Total", options: totRow }, { text: "", options: totRow }, { text: "", options: totRow }, { text: "", options: totRow }, { text: num(tvs), options: { ...totRow, align: "right" } }]);
      s.addTable(srw, tOpts({ w: 8.6, colW: [2.4, 2.5, 1.0, 1.4, 1.3], rowH: Math.min(0.42, 5.2 / (d.spares.length + 2)), fontSize: 13 }));
      const sx = 9.6, sw = W - MX - sx;
      [[`${num(tvs)} BDT`, "Total issued", true], [`${num(tvs / d.oct.total * 1000, 1)} BDT`, "per 1000 yds", false], [String(d.spares_top[0]), `Largest category: ${num(d.spares_top[1])} BDT`, false]].forEach(([big, sm, dark], i) => { const y = TOP + i * 1.6; card(s, sx, y, sw, 1.4, dark, `Spares card ${i + 1}`); s.addText([{ text: big, options: { fontSize: 20, bold: true, color: dark ? C.background1 : C.text1, breakLine: true } }, { text: sm, options: { fontSize: 13, color: dark ? "BFC9DA" : C.accent5 } }], { x: sx + 0.25, y: y + 0.1, w: sw - 0.5, h: 1.2, isTextBox: true, margin: 0, valign: "middle" }); });
    if (!lean) {
      s = content("Spare parts", `0${secNo} · Spare parts`, `Monthly spare parts cost ${d.year}`);
      s.addChart(pres.charts.BAR, [{ name: "Cost", labels: d.spares_trend.map((t) => `${t.m}\n${num(t.per)}`), values: d.spares_trend.map((t) => Math.round(t.cost / 100) / 10) }], { ...cb, x: MX, y: TOP, w: CW, h: 4.95, barDir: "col", chartColors: d.spares_trend.map((t, i) => (i === mi ? HEX.accent2 : HEX.accent1)), showLegend: false, barGapWidthPct: 55, showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0", dataLabelFontSize: 11, valAxisMinVal: 0, valAxisLabelFormatCode: "0", showValAxisTitle: true, valAxisTitle: "Thousand BDT", objectName: "Spare parts chart" });
      const ys = d.spares_trend.reduce((a, t) => a + t.cost, 0);
      note(s, `${d.year} YTD: ${num(ys)} BDT, ${num(ys / d.ytd.total * 1000, 1)} BDT per 1000 yds. Figure under each month = BDT per 1000 yds.`, 6.4);
    }
    }

    // Losses, processing cost and rejection (Finishing, when the sheets are there)
    if (d.loss || d.costMonthly || d.rejMonthly) {
      pres.addSection({ title: "Losses & cost" });
      const sumA = (a) => a.reduce((x, y) => x + (y || 0), 0), usd = (x) => `USD ${num(x)}`;
      if (d.loss) {
        const L = d.loss, LM = L.machines, tH = sumA(LM.map((m) => m.hours)), tY = sumA(LM.map((m) => m.lostYds)), tU = sumA(LM.map((m) => m.lostUsd)), anyS = LM.some((m) => m.stops !== null), tS = sumA(LM.map((m) => m.stops || 0));
        s = content("Losses & cost", "Losses & cost", `Breakdown loss by machine, ${ML}`);
        const bt = [[hdr("Machine"), ...L.bcats.map((c) => hdr(`${c.slice(0, 4)}. h`, "right")), hdr("Total h", "right"), hdr("Stops", "right"), hdr("h per stop", "right"), hdr("Rate yds/h", "right"), hdr("Lost yds", "right"), hdr("Loss USD", "right")]];
        LM.forEach((m, i) => { const b2 = band(i); bt.push([{ text: m.name, options: { ...b2, bold: true } }, ...m.cats.map((v) => ({ text: num(v, 1), options: { ...b2, align: "right" } })), ...[num(m.hours, 1), m.stops !== null ? num(m.stops) : "–", m.stops ? num(m.hours / m.stops, 2) : "–", num(m.rate), num(m.lostYds), L.price ? num(m.lostUsd) : "–"].map((v, k) => ({ text: v, options: { ...b2, align: "right", ...(k === 0 || k === 5 ? { bold: true } : {}), ...(k === 5 ? { color: C.accent3 } : {}) } }))]); });
        bt.push([{ text: "Total", options: totRow }, ...L.bcats.map((_, k) => ({ text: num(sumA(LM.map((m) => m.cats[k])), 1), options: { ...totRow, align: "right" } })), ...[num(tH, 1), anyS ? num(tS) : "–", anyS && tS ? num(tH / tS, 2) : "–", "", num(tY), L.price ? num(tU) : "–"].map((v) => ({ text: v, options: { ...totRow, align: "right" } }))]);
        s.addTable(bt, tOpts({ colW: [2.1, ...L.bcats.map(() => 1.1), 1.0, 0.8, 1.0, 1.05, 1.3, 1.53], rowH: 0.45, fontSize: 12.5 }));
        const cy = TOP + 0.45 * bt.length + 0.35;
        s.addChart(pres.charts.BAR, L.bcats.map((c, k) => ({ name: c, labels: LM.map((m) => m.name), values: LM.map((m) => +m.cats[k].toFixed(1)) })), { ...cb, x: MX, y: cy, w: 7.6, h: 6.85 - cy, barDir: "bar", barGrouping: "stacked", barGapWidthPct: 45, chartColors: [HEX.accent1, HEX.accent2, HEX.accent3], catAxisOrientation: "maxMin", showLegend: true, legendPos: "r", valAxisLabelFormatCode: "0", objectName: "Breakdown hours chart" });
        const cw2 = (CW - 7.8) / 2;
        [[`${num(tH, 1)} h`, `Breakdown hours${anyS ? ` · ${num(tS)} stops` : ""}`, true], [L.price ? usd(tU) : `${num(tY)} yds`, L.price ? `${num(tY)} yds not produced at USD ${num(L.price, 2)}/yd` : "Production lost", false]].forEach(([big, sm, dark], i) => { const x = MX + 7.8 + i * (cw2 + 0.0) + (i ? 0.15 : 0); card(s, x, cy, cw2 - 0.08, 6.85 - cy, dark, `Breakdown card ${i + 1}`); s.addText([{ text: big, options: { fontSize: 22, bold: true, color: dark ? C.background1 : C.text1, breakLine: true } }, { text: sm, options: { fontSize: 12, color: dark ? "BFC9DA" : C.accent5 } }], { x: x + 0.15, y: cy + 0.1, w: cw2 - 0.38, h: 6.65 - cy, isTextBox: true, margin: 0, valign: "middle" }); });
        if (L.chg.length) {
          const CG = L.chg, eH = sumA(CG.map((c) => c.exH || 0)), eY = sumA(CG.map((c) => c.lostYds || 0)), eU = sumA(CG.map((c) => c.lostUsd || 0));
          s = content("Losses & cost", "Losses & cost", `Changeover time above standard, ${ML}`);
          const ct = [[hdr("Area"), hdr("No.", "right"), hdr("Total h", "right"), hdr("Avg min", "right"), hdr("Std min", "right"), hdr("Extra min each", "right"), hdr("Extra h", "right"), hdr("Rate yds/h", "right"), hdr("Lost yds", "right"), hdr("Loss USD", "right")]];
          CG.forEach((c, i) => { const b2 = band(i), over = c.exMin > 0; ct.push([{ text: c.area, options: { ...b2, bold: true } }, ...[num(c.n), num(c.h, 1), num(c.avg, 0), c.std !== null ? num(c.std, 0) : "–", c.exMin !== null ? num(c.exMin, 0) : "–", c.exH !== null ? num(c.exH, 1) : "–", num(c.rate), c.lostYds !== null ? num(c.lostYds) : "–", c.lostUsd !== null && L.price ? num(c.lostUsd) : "–"].map((v, k) => ({ text: v, options: { ...b2, align: "right", ...(k >= 4 && k !== 6 ? { bold: true, color: over ? C.accent3 : C.accent1 } : {}) } }))]); });
          ct.push([{ text: "Total", options: totRow }, ...["", "", "", "", "", num(eH, 1), "", num(eY), L.price ? num(eU) : "–"].map((v) => ({ text: v, options: { ...totRow, align: "right" } }))]);
          s.addTable(ct, tOpts({ colW: [2.85, 1.05, 0.85, 0.85, 0.85, 1.05, 0.85, 1.0, 1.3, 1.48], rowH: 0.5, fontSize: 12.5 }));
          const cy2 = TOP + 0.5 * ct.length + 0.35;
          s.addChart(pres.charts.BAR, [{ name: "Average min", labels: CG.map((c) => c.area.split(" (")[0]), values: CG.map((c) => Math.round(c.avg)) }, { name: "Standard min", labels: CG.map((c) => c.area.split(" (")[0]), values: CG.map((c) => c.std || 0) }], { ...cb, x: MX, y: cy2, w: 7.6, h: 6.85 - cy2, barDir: "col", barGapWidthPct: 60, chartColors: [HEX.accent3, HEX.accent4], showValue: true, dataLabelPosition: "outEnd", showLegend: true, legendPos: "r", valAxisLabelFormatCode: "0", objectName: "Changeover chart" });
          card(s, MX + 7.8, cy2, CW - 7.8, 6.85 - cy2, true, "Changeover loss card");
          s.addText([{ text: L.price ? usd(eU) : `${num(eY)} yds`, options: { fontSize: 24, bold: true, color: C.background1, breakLine: true } }, { text: `${num(eH, 1)} h above standard · ${num(eY)} yds not produced`, options: { fontSize: 12, color: "BFC9DA", breakLine: true } }, ...CG.filter((c) => c.rem).map((c) => ({ text: `${c.area.split(" (")[0]}: ${c.rem}`, options: { fontSize: 12, color: "BFC9DA", breakLine: true } }))], { x: MX + 8.0, y: cy2 + 0.1, w: CW - 8.2, h: 6.65 - cy2, isTextBox: true, margin: 0, valign: "middle" });
        }
      }
      if (d.costMonthly) {
        const CM = d.costMonthly, P = CM.procs, short = (p) => p.replace(/\s*\(.*\)/, "");
        s = content("Losses & cost", "Losses & cost", `Processing chemical cost by month, ${d.year}`);
        const h2 = [hdr("Month"), ...P.flatMap((p) => [hdr(`${short(p)} USD`, "right"), hdr("USD/yd", "right")]), hdr("Total USD", "right")], t2 = [h2];
        CM.rows.forEach((r, i) => { const b2 = band(i), tot = sumA(r.cost.map(nz)); t2.push([{ text: MONTHS[r.m], options: { ...b2, bold: true } }, ...P.flatMap((_, k) => [{ text: nz(r.cost[k]) ? num(r.cost[k]) : "–", options: { ...b2, align: "right" } }, { text: nz(r.cost[k]) && nz(r.yds[k]) ? num(r.cost[k] / r.yds[k], 4) : "–", options: { ...b2, align: "right", color: C.accent1 } }]), { text: tot ? num(tot) : "–", options: { ...b2, align: "right", bold: true } }]); });
        const cT = P.map((_, k) => sumA(CM.rows.map((r) => nz(r.cost[k])))), yT = P.map((_, k) => sumA(CM.rows.filter((r) => nz(r.cost[k])).map((r) => nz(r.yds[k]))));
        t2.push([{ text: "Total", options: totRow }, ...P.flatMap((_, k) => [{ text: cT[k] ? num(cT[k]) : "–", options: { ...totRow, align: "right" } }, { text: cT[k] && yT[k] ? num(cT[k] / yT[k], 4) : "–", options: { ...totRow, align: "right" } }]), { text: num(sumA(cT)), options: { ...totRow, align: "right" } }]);
        const pw = (CW - 1.35 - 1.25) / P.length;
        s.addTable(t2, tOpts({ colW: [1.35, ...P.flatMap(() => [pw * 0.56, pw * 0.44]), 1.25], rowH: 0.375, fontSize: 11 }));
      }
      if (d.rejMonthly) {
        const R = d.rejMonthly, cost = (r) => (r.rej !== null && r.price ? r.rej * r.price : null);
        s = content("Losses & cost", "Losses & cost", `Finished fabric rejection by month, ${d.year}`);
        const rt = [[hdr("Month"), hdr("Production yds", "right"), hdr("Rejected yds", "right"), hdr("Rejection %", "right"), hdr("USD/yd", "right"), hdr("Cost USD", "right")]];
        for (let m = 0; m < 12; m++) { const r = R.find((x) => x.m === m), b2 = band(m), c2 = r ? cost(r) : null; rt.push([{ text: MONTHS[m], options: { ...b2, bold: true } }, ...[r && r.prod ? num(r.prod) : "–", r && r.rej !== null ? (r.est ? "≈ " : "") + num(r.rej) : "–", r ? pct(r.pct, 2) : "–", r && r.price ? num(r.price, 2) : "–", c2 !== null ? num(c2) : "–"].map((v, k) => ({ text: v, options: { ...b2, align: "right", ...(k === 2 ? { bold: true, color: C.accent1 } : k === 4 ? { bold: true, color: C.accent3 } : {}) } }))]); }
        const RR = R.filter((r) => !r.est && r.prod), Pt = sumA(RR.map((r) => r.prod)), Jt = sumA(RR.map((r) => r.rej)), Ct = sumA(R.map((r) => cost(r) || 0));
        rt.push([{ text: "Total", options: totRow }, ...[num(Pt), num(Jt), Pt ? pct(Jt / Pt, 2) : "–", "", Ct ? num(Ct) : "–"].map((v) => ({ text: v, options: { ...totRow, align: "right" } }))]);
        s.addTable(rt, tOpts({ w: 7.3, colW: [1.35, 1.35, 1.2, 1.1, 0.9, 1.4], rowH: 0.375, fontSize: 11.5 }));
        const r12 = MSHORT.map((_, m) => R.find((r) => r.m === m));
        s.addChart(pres.charts.BAR, [{ name: "Rejection %", labels: MSHORT, values: r12.map((r) => (r ? +(r.pct * 100).toFixed(2) : 0)) }], { ...cb, x: 8.15, y: TOP, w: 4.58, h: 5.3, barDir: "col", barGapWidthPct: 35, chartColors: [HEX.accent1], showValue: true, dataLabelFormatCode: '0.00"%";;;', dataLabelFontSize: 8, catAxisLabelFontSize: 9, dataLabelPosition: "outEnd", valAxisLabelFormatCode: '0.0"%"', valAxisMinVal: 0, showLegend: false, objectName: "Rejection by month chart" });
      }
    }

    // Challenges
    pres.addSection({ title: "Operations" });
    s = content("Operations", "Operations", "Key challenges");
    let chs = d.challenges.filter((c) => !/^\[/.test(c[0]));
    if (chs.length < 2) {
      const auto = [];
      if (unpl[0]) auto.push([unpl[0][0] === "Utility" ? "Utility support" : unpl[0][0], [`${num(unpl[0][1], 1)} h lost in ${ML}, ${pct(d.oct.dt_total ? unpl[0][1] / d.oct.dt_total : 0, 0)} of all downtime`, `Total downtime ${num(d.oct.dt_total, 1)} h` + (mi ? ` against ${num(d.prev.dt, 1)} h in ${MONTHS[mi - 1]}` : ""), "[Add the action being taken]"]]);
      if (d.top_causes[0]) auto.push([d.top_causes[0][0], [`Recorded on ${d.top_causes[0][1]} of ${d.daily.length} days`, `${ML} output ${pct(d.oct.total / d.oct.target_total)} of target`, "[Add the action being taken]"]]);
      chs = chs.concat(auto).slice(0, 2);
    }
    chs.slice(0, 2).forEach(([head, pts], i) => {
      const w = (CW - 0.4) / 2, x = MX + i * (w + 0.4);
      card(s, x, TOP + 0.1, w, 4.8, false, `Challenge ${i + 1}`);
      s.addText(String(i + 1).padStart(2, "0"), { x: x + 0.4, y: TOP + 0.35, w: 1.5, h: 0.8, fontSize: 40, bold: true, color: C.accent2, isTextBox: true, margin: 0 });
      s.addText(head, { x: x + 0.4, y: TOP + 1.2, w: w - 0.8, h: 0.6, fontSize: 24, bold: true, color: C.text1, isTextBox: true, margin: 0 });
      s.addText(pts.map((p, k) => ({ text: p, options: { bullet: true, breakLine: k < pts.length - 1 } })), { x: x + 0.4, y: TOP + 1.95, w: w - 0.8, h: 2.7, fontSize: 16, color: C.accent5, valign: "top", paraSpaceAfter: 10, isTextBox: true, margin: 0 });
    });
    const fileName = `${dep}_Production_Report_${MS.toUpperCase()}-${String(d.year).slice(2)}.pptx`;
    return { pres, fileName };
  }

  const api = { readXlsx, extract, buildDeck, arrangeDeck, FIN_PLAN, MONTHS };
  if (typeof module !== "undefined" && module.exports) module.exports = api; else root.ReportCore = api;
})(typeof window !== "undefined" ? window : globalThis);
