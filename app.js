/* Finishing Production – data entry + report download. Firebase (Auth + Realtime Database), or demo mode stored in this browser. */
(function () {
  "use strict";
  const FB = window.FinBook, CORE = window.ReportCore, { sk, num, has, MONTHS } = FB;
  const $ = (id) => document.getElementById(id);
  const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]);
  const fmt = (x, d = 0) => Number(x || 0).toLocaleString("en-US", { minimumFractionDigits: d, maximumFractionDigits: d });
  const pad = (n) => String(n).padStart(2, "0");
  const todayKey = () => { const t = new Date(); return `${t.getFullYear()}-${pad(t.getMonth() + 1)}-${pad(t.getDate())}`; };
  const toast = (msg) => { const t = document.createElement("div"); t.className = "toast"; t.textContent = msg; document.body.appendChild(t); setTimeout(() => t.remove(), 2600); };
  const parseNum = (v) => { v = String(v ?? "").trim().replace(/,/g, ""); if (v === "" || v === "-") return null; const x = +v; return isFinite(x) ? x : NaN; };

  // ---------------- storage ----------------
  const DEMO = !window.FIREBASE_CONFIG;   // no Firebase settings yet → try a local demo (needs seed.json next to the page)
  const Store = {
    user: null,
    async init(onUser) {
      if (DEMO) {
        let s = localStorage.getItem("finDemo");
        if (!s) {
          const r = await fetch("seed.json").catch(() => null);
          if (!r || !r.ok) { $("loading").textContent = "Setup not finished: paste your Firebase settings into config.js (see README)."; return; }
          s = await r.text(); localStorage.setItem("finDemo", s);
        }
        this.user = { email: "demo@local" }; onUser(this.user); return;
      }
      firebase.initializeApp(window.FIREBASE_CONFIG);
      this.db = firebase.database();
      firebase.auth().onAuthStateChanged((u) => { this.user = u; onUser(u); });
    },
    signIn: (e, p) => firebase.auth().signInWithEmailAndPassword(e, p),
    signOut: () => (DEMO ? Promise.resolve() : firebase.auth().signOut()),
    _demo() { return JSON.parse(localStorage.getItem("finDemo")); },
    async get(path) {
      if (DEMO) { let o = this._demo(); for (const k of path.split("/")) o = o == null ? null : o[k]; return o ?? null; }
      return (await this.db.ref(path).get()).val();
    },
    async range(path, from, to) {
      if (DEMO) { const o = (await this.get(path)) || {}; const out = {}; Object.keys(o).filter((k) => k >= from && k <= to).forEach((k) => (out[k] = o[k])); return out; }
      return (await this.db.ref(path).orderByKey().startAt(from).endAt(to).get()).val() || {};
    },
    async set(path, val) {
      if (DEMO) { const all = this._demo(), ks = path.split("/"); let o = all; ks.slice(0, -1).forEach((k) => (o = o[k] = o[k] || {})); if (val === null) delete o[ks.at(-1)]; else o[ks.at(-1)] = val; localStorage.setItem("finDemo", JSON.stringify(all)); return; }
      return this.db.ref(path).set(val);
    },
  };

  let CFG = null;
  const M = () => CFG.machines.map((m) => m.name);

  // ---------------- boot ----------------
  async function boot() {
    await Store.init(async (u) => {
      $("loading").hidden = true;
      if (!u) { $("login").hidden = false; $("app").hidden = $("tabs").hidden = true; $("logout").hidden = true; $("who").textContent = ""; return; }
      $("login").hidden = true; $("who").textContent = (DEMO ? "Demo · " : "") + (u.email || ""); $("logout").hidden = DEMO;
      try { CFG = await Store.get("fin/config"); } catch (e) { CFG = null; $("login").hidden = false; $("lerr").textContent = "No access to the data: " + e.message; return; }
      if (!CFG) { $("app").hidden = false; $("app").innerHTML = '<div class="card"><h2>No settings found</h2><p>Import <b>seed.json</b> into the Realtime Database first (see the setup guide).</p></div>'; return; }
      $("company").textContent = CFG.company || "";
      $("app").hidden = $("tabs").hidden = false;
      const t = todayKey(); $("ddate").value = t; $("mmonth").value = $("rmonth").value = prevOrThisMonth();
      await loadDay(); showTab("daily");
    });
  }
  const prevOrThisMonth = () => { const t = new Date(); if (t.getDate() <= 5) t.setMonth(t.getMonth() - 1); return `${t.getFullYear()}-${pad(t.getMonth() + 1)}`; };

  $("lbtn").onclick = async () => { $("lerr").textContent = ""; try { await Store.signIn($("lemail").value.trim(), $("lpass").value); } catch (e) { $("lerr").textContent = /password|credential|user/i.test(e.code || e.message) ? "Wrong email or password." : e.message; } };
  $("lpass").onkeydown = (e) => { if (e.key === "Enter") $("lbtn").click(); };
  $("logout").onclick = () => Store.signOut();

  function showTab(t) {
    document.querySelectorAll("#tabs button").forEach((b) => b.classList.toggle("on", b.dataset.tab === t));
    ["daily", "month", "report", "settings"].forEach((p) => ($(p).hidden = p !== t));
    if (t === "month") loadMonth(); if (t === "settings") renderSettings(); if (t === "report") $("rwarn").innerHTML = "";
    window.scrollTo(0, 0);
  }
  document.querySelectorAll("#tabs button").forEach((b) => (b.onclick = () => showTab(b.dataset.tab)));

  // ---------------- small form helpers ----------------
  const inp = (id, label, val, extra = "") => `<label>${esc(label)}<input id="${id}" inputmode="decimal" autocomplete="off" value="${has(val) ? esc(val) : ""}" ${extra}></label>`;
  const txt = (id, label, val) => `<label>${esc(label)}<input id="${id}" value="${esc(val || "")}"></label>`;
  const box = (title, body, open = false, sumId = "") => `<details class="card"${open ? " open" : ""}><summary>${esc(title)}${sumId ? `<span class="sum" id="${sumId}"></span>` : ""}</summary>${body}</details>`;
  const gv = (o, ...ks) => ks.reduce((a, k) => (a && typeof a === "object" ? a[sk(k)] : undefined), o);
  const idOf = (...parts) => "f_" + parts.map((p) => sk(p).replace(/[^A-Za-z0-9]/g, "_")).join("__");

  // ---------------- DAILY ----------------
  let dayRec = null;
  $("ddate").onchange = loadDay;
  async function loadDay() {
    const k = $("ddate").value; if (!k) return;
    $("dform").innerHTML = '<p class="muted">Loading…</p>';
    dayRec = (await Store.get("fin/days/" + k)) || {};
    const st = $("dstatus");
    if (dayRec.at || dayRec.by) { st.textContent = `Saved${dayRec.by ? " by " + dayRec.by : ""}${dayRec.at ? " · " + new Date(dayRec.at).toLocaleString() : ""}`; st.className = "pill ok"; }
    else { st.textContent = "Not entered yet"; st.className = "pill"; }
    renderDay(dayRec);
  }
  function renderDay(r) {
    const C = CFG, cats = C.cats;
    let h = box("Production", `<div class="grid">${M().map((m) => inp(idOf("p", m), `${m} (yds)`, gv(r.prod, m))).join("")}${inp("f_sample", "Sample finished (yds)", r.sample)}</div><p class="tot" id="t_prod"></p>`, true, "s_prod");
    M().forEach((m) => {
      h += box(`Downtime – ${m}`, `<div class="grid">${cats.map((c) => inp(idOf("d", m, c), `${c} (h)`, gv(r.dt, m, c))).join("")}</div><p class="tot" id="${idOf("td", m)}"></p>`, false, idOf("sd", m));
    });
    h += box("Remarks (production)", `<label>What happened today (optional)<input id="f_remarks" value="${esc(r.remarks || "")}" placeholder="e.g. Cibitex-E: Singeing burner problem"></label><button class="small" id="f_holiday" type="button">Mark as holiday (24 h Holiday for every machine)</button>`);
    h += box("Processing production", `<div class="grid">${C.processes.map((p) => inp(idOf("pp", p.name), `${p.name} (yds)`, gv(r.proc, p.name))).join("")}</div><p class="note">${C.processes.filter((p) => num(p.factor) > 1).map((p) => `${esc(p.name)}: type the yards once; the report counts them ×${p.factor}.`).join(" ")}</p><p class="tot" id="t_proc"></p>`, false, "s_proc");
    C.procMachines.forEach((m) => {
      h += box(`Downtime – ${m}`, `<div class="grid">${cats.map((c) => inp(idOf("pd", m, c), `${c} (h)`, gv(r.pdt, m, c))).join("")}</div><p class="tot" id="${idOf("tpd", m)}"></p>`, false, idOf("spd", m));
    });
    h += box("Remarks (processing)", `<label>Processing remarks (optional)<input id="f_premarks" value="${esc(r.premarks || "")}"></label>`);
    C.chemAreas.forEach((a) => {
      h += box(`Chemicals – ${a.name}`, `<div class="grid">${a.chems.map((ch) => inp(idOf("c", a.name, ch), `${ch} (kg)`, gv(r.chem, a.name, ch))).join("")}</div><p class="tot" id="${idOf("tc", a.name)}"></p>`, false, idOf("sc", a.name));
    });
    $("dform").innerHTML = h;
    $("dform").oninput = dayTotals;
    $("f_holiday").onclick = () => { M().forEach((m) => { const hc = cats.find((c) => /^holiday/i.test(c)); if (hc) $(idOf("d", m, hc)).value = 24; }); dayTotals(); toast("Holiday 24 h set – remember to Save day"); };
    dayTotals(); $("dmsg").textContent = "";
  }
  function dayTotals() {
    const C = CFG, v = (id) => num(parseNum($(id)?.value));
    const p = M().reduce((a, m) => a + v(idOf("p", m)), 0);
    $("t_prod").textContent = `Total ${fmt(p)} yds`; $("s_prod").textContent = p ? fmt(p) + " yds" : "";
    M().forEach((m) => { const t = C.cats.reduce((a, c) => a + v(idOf("d", m, c)), 0), el = $(idOf("td", m)); el.textContent = `Total ${fmt(t, 1)} h${t > 24 ? " – more than 24 h!" : ""}`; el.className = "tot" + (t > 24 ? " bad" : ""); $(idOf("sd", m)).textContent = t ? fmt(t, 1) + " h" : ""; });
    const pp = C.processes.reduce((a, pr) => a + v(idOf("pp", pr.name)), 0); $("t_proc").textContent = `Total ${fmt(pp)} yds`; $("s_proc").textContent = pp ? fmt(pp) + " yds" : "";
    C.procMachines.forEach((m) => { const t = C.cats.reduce((a, c) => a + v(idOf("pd", m, c)), 0), el = $(idOf("tpd", m)); el.textContent = `Total ${fmt(t, 1)} h${t > 24 ? " – more than 24 h!" : ""}`; el.className = "tot" + (t > 24 ? " bad" : ""); $(idOf("spd", m)).textContent = t ? fmt(t, 1) + " h" : ""; });
    C.chemAreas.forEach((a) => { const t = a.chems.reduce((s, ch) => s + v(idOf("c", a.name, ch)), 0); $(idOf("tc", a.name)).textContent = `Total ${fmt(t, 1)} kg`; $(idOf("sc", a.name)).textContent = t ? fmt(t, 1) + " kg" : ""; });
  }
  $("dsave").onclick = async () => {
    const C = CFG, k = $("ddate").value; if (!k) return;
    const bad = []; const rd = (id, label) => { const x = parseNum($(id).value); if (Number.isNaN(x)) bad.push(label); return x; };
    const rec = { prod: {}, dt: {}, proc: {}, pdt: {}, chem: {} };
    M().forEach((m) => { const x = rd(idOf("p", m), m); if (x !== null) rec.prod[sk(m)] = x; });
    const smp = rd("f_sample", "Sample finished"); if (smp !== null) rec.sample = smp;
    M().forEach((m) => { const o = {}; C.cats.forEach((c) => { const x = rd(idOf("d", m, c), `${m} ${c}`); if (x) o[sk(c)] = x; }); if (Object.keys(o).length) rec.dt[sk(m)] = o; });
    C.processes.forEach((p) => { const x = rd(idOf("pp", p.name), p.name); if (x !== null) rec.proc[sk(p.name)] = x; });
    C.procMachines.forEach((m) => { const o = {}; C.cats.forEach((c) => { const x = rd(idOf("pd", m, c), `${m} ${c}`); if (x) o[sk(c)] = x; }); if (Object.keys(o).length) rec.pdt[sk(m)] = o; });
    C.chemAreas.forEach((a) => { const o = {}; a.chems.forEach((ch) => { const x = rd(idOf("c", a.name, ch), `${a.name} ${ch}`); if (x) o[sk(ch)] = x; }); if (Object.keys(o).length) rec.chem[sk(a.name)] = o; });
    const rm = $("f_remarks").value.trim(), prm = $("f_premarks").value.trim(); if (rm) rec.remarks = rm; if (prm) rec.premarks = prm;
    if (bad.length) { $("dmsg").textContent = "Not a number: " + bad.slice(0, 3).join(", "); return; }
    const over = M().filter((m) => Object.values(rec.dt[sk(m)] || {}).reduce((a, x) => a + x, 0) > 24).concat(C.procMachines.filter((m) => Object.values(rec.pdt[sk(m)] || {}).reduce((a, x) => a + x, 0) > 24));
    if (over.length && !confirm(`Downtime is more than 24 h for ${over.join(", ")}. Save anyway?`)) return;
    ["prod", "dt", "proc", "pdt", "chem"].forEach((x) => { if (!Object.keys(rec[x]).length) delete rec[x]; });
    if (Object.keys(rec).length === 0) { $("dmsg").textContent = "Nothing to save."; return; }
    rec.by = Store.user.email || "user"; rec.at = Date.now();
    $("dsave").disabled = true;
    try { await Store.set("fin/days/" + k, rec); toast("Saved " + k); await loadDay(); }
    catch (e) { $("dmsg").textContent = "Could not save: " + e.message; }
    $("dsave").disabled = false;
  };

  // ---------------- MONTH ----------------
  $("mmonth").onchange = loadMonth;
  let monRec = {};
  async function loadMonth() {
    const ym = $("mmonth").value; if (!ym) return;
    const [y, m] = ym.split("-").map(Number), mi = m - 1, nd = FB.daysIn(y, mi), C = CFG;
    $("mdays").innerHTML = '<p class="muted">Loading…</p>';
    const days = await Store.range("fin/days", `${ym}-01`, `${ym}-31`);
    monRec = (await Store.get("fin/months/" + ym)) || {};
    let rows = "", n = 0;
    for (let d = 1; d <= nd; d++) {
      const k = `${ym}-${pad(d)}`, r = days[k];
      if (!r) { rows += `<tr class="miss click" data-k="${k}"><td>${pad(d)}/${pad(m)}</td><td colspan="${3 + M().length}">not entered</td></tr>`; continue; }
      n++;
      const p = M().map((mm) => num(gv(r.prod, mm))), dt = M().map((mm) => Object.values(gv(r.dt, mm) || {}).reduce((a, x) => a + num(x), 0));
      const pr = Object.values(r.proc || {}).reduce((a, x) => a + num(x), 0), ck = Object.values(r.chem || {}).reduce((a, o) => a + Object.values(o).reduce((s, x) => s + num(x), 0), 0);
      rows += `<tr class="click" data-k="${k}"><td>${pad(d)}/${pad(m)}</td><td>${fmt(p.reduce((a, x) => a + x, 0))}</td>${dt.map((x) => `<td>${fmt(x, 1)}</td>`).join("")}<td>${fmt(pr)}</td><td>${fmt(ck, 1)}</td></tr>`;
    }
    $("mdays").innerHTML = `<p class="muted">${n} of ${nd} days entered. Tap a day to open it.</p><table><thead><tr><th>Day</th><th>Production (yds)</th>${M().map((mm) => `<th>${esc(mm)} DT (h)</th>`).join("")}<th>Processing (yds)</th><th>Chemicals (kg)</th></tr></thead><tbody>${rows}</tbody></table>`;
    $("mdays").querySelectorAll("tr.click").forEach((tr) => (tr.onclick = () => { $("ddate").value = tr.dataset.k; showTab("daily"); loadDay(); }));
    // month items
    const r = monRec;
    let h = box("Changeovers", (C.chgAreas || []).map((a) => `<div class="row2">${inp(idOf("chn", a.name), `${a.name} – number of changeovers`, gv(r.chg, a.name)?.n)}${txt(idOf("chr", a.name), "Remarks", gv(r.chg, a.name)?.remark)}</div>`).join("") + `<p class="note">Process-change hours come from the daily downtime automatically.</p>`, true);
    const kp = (C.kpis || []).filter((k) => k.kind === "rejection" || k.kind === "manual");
    h += box("Rejection and quality KPIs", `<div class="row2">${inp("f_rejfin", "Finishing rejected (yds)", r.rejFin)}${inp("f_rejtot", "Total rejection, all departments (yds)", r.rejTotal)}</div>${kp.filter((k) => k.kind === "manual").map((k) => inp(idOf("kpi", k.name), `${k.name} – this month (as a fraction, e.g. 0.015 = 1.5%)`, gv(r.kpi, k.name))).join("")}<p class="note">Fabric rejection % = finishing rejected yds ÷ finishing production.</p>`, true);
    const chs = r.challenges || [];
    h += box("Key challenges (last slide)", [0, 1].map((i) => `<h3>Challenge ${i + 1}</h3>${txt(`f_ch${i}`, "Title", chs[i]?.title)}${[0, 1, 2].map((k) => txt(`f_ch${i}_${k}`, `Point ${k + 1}`, chs[i]?.points?.[k])).join("")}`).join(""), false);
    $("mform").innerHTML = h; $("mmsg").textContent = "";
  }
  $("msave").onclick = async () => {
    const ym = $("mmonth").value, C = CFG; if (!ym) return;
    const rec = { chg: {}, kpi: {} };
    (C.chgAreas || []).forEach((a) => { const n = parseNum($(idOf("chn", a.name)).value), rm = $(idOf("chr", a.name)).value.trim(); if (n || rm) rec.chg[sk(a.name)] = { ...(n ? { n } : {}), ...(rm ? { remark: rm } : {}) }; });
    const rf = parseNum($("f_rejfin").value), rt = parseNum($("f_rejtot").value); if (rf !== null && !Number.isNaN(rf)) rec.rejFin = rf; if (rt !== null && !Number.isNaN(rt)) rec.rejTotal = rt;
    (C.kpis || []).filter((k) => k.kind === "manual").forEach((k) => { const x = parseNum($(idOf("kpi", k.name)).value); if (x !== null && !Number.isNaN(x)) rec.kpi[sk(k.name)] = x; });
    rec.challenges = [0, 1].map((i) => ({ title: $(`f_ch${i}`).value.trim(), points: [0, 1, 2].map((k) => $(`f_ch${i}_${k}`).value.trim()).filter(Boolean) })).filter((c) => c.title);
    ["chg", "kpi"].forEach((x) => { if (!Object.keys(rec[x]).length) delete rec[x]; }); if (!rec.challenges.length) delete rec.challenges;
    rec.by = Store.user.email || "user"; rec.at = Date.now();
    try { await Store.set("fin/months/" + ym, rec); toast("Month items saved"); } catch (e) { $("mmsg").textContent = "Could not save: " + e.message; }
  };

  // ---------------- REPORT ----------------
  async function loadAll() {
    const [config, history, months, days] = await Promise.all([Store.get("fin/config"), Store.get("fin/history"), Store.get("fin/months"), Store.get("fin/days")]);
    return { config, history: history || {}, months: months || {}, days: days || {} };
  }
  async function photo(name) { try { const b = await (await fetch(name)).blob(); return await new Promise((res) => { const fr = new FileReader(); fr.onload = () => res(String(fr.result).replace(/^data:/, "")); fr.readAsDataURL(b); }); } catch { return null; } }
  async function fetchBytes(u) { try { const r = await fetch(u); return r.ok ? new Uint8Array(await r.arrayBuffer()) : null; } catch { return null; } }
  function download(data, name, type) { const a = document.createElement("a"); a.href = URL.createObjectURL(new Blob([data], { type })); a.download = name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000); }
  async function prepare() {
    const ym = $("rmonth").value; if (!ym) throw new Error("Pick a month.");
    const [y, m] = ym.split("-").map(Number);
    $("rmsg").textContent = "Reading data…"; $("rwarn").innerHTML = ""; $("rsum").innerHTML = "";
    const state = await loadAll(); CFG = state.config;
    const book = FB.makeBook(state, y, m - 1);
    const { d, warn } = CORE.extract(book);
    $("rsum").innerHTML = `<div class="kv"><div>Production<b>${fmt(d.oct.total)} yds</b></div><div>Target<b>${fmt(d.oct.target_total)} yds</b></div><div>Achievement<b>${fmt((d.oct.total / d.oct.target_total) * 100, 1)}%</b></div><div>Downtime<b>${fmt(d.oct.dt_total, 1)} h</b></div><div>Days entered<b>${d.daily.length} of ${d.days}</b></div></div>`;
    $("rwarn").innerHTML = warn.map((w) => `<li>${esc(w)}</li>`).join("");
    return { book, d, y, m };
  }
  $("rppt").onclick = async () => {
    $("rppt").disabled = true;
    try {
      const { d } = await prepare(); $("rmsg").textContent = "Building the PowerPoint…";
      const ph = { finishing: await photo("img/finishing.jpg"), default: await photo("img/default.jpg") };
      const { pres, fileName } = CORE.buildDeck(d, window.PptxGenJS, ph);
      let out = await pres.write({ outputType: "uint8array" });
      $("rmsg").textContent = "Adding the title-slide video…";
      const [vid, pos] = await Promise.all([fetchBytes("img/cover.mp4"), fetchBytes("img/cover_poster.jpeg")]);
      if (vid && pos) out = await FB.addCoverVideo(out, vid, pos, window.JSZip);
      download(out, fileName, "application/vnd.openxmlformats-officedocument.presentationml.presentation"); $("rmsg").textContent = "Downloaded " + fileName;
    } catch (e) { $("rmsg").textContent = "⚠ " + e.message; console.error(e); }
    $("rppt").disabled = false;
  };
  $("rxls").onclick = async () => {
    $("rxls").disabled = true;
    try {
      const { book, y, m } = await prepare();
      const data = await FB.toXlsx(book, window.JSZip, FB.SHEET_ORDER);
      const name = `Finishing_Data_${FB.MSHORT[m - 1].toUpperCase()}-${String(y).slice(2)}.xlsx`;
      download(data, name, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"); $("rmsg").textContent = "Downloaded " + name + " (can also be dropped on the Report Builder page).";
    } catch (e) { $("rmsg").textContent = "⚠ " + e.message; console.error(e); }
    $("rxls").disabled = false;
  };

  // ---------------- SETTINGS ----------------
  function renderSettings() {
    const C = CFG; let h = "";
    h += box("General", `${txt("s_company", "Company", C.company)}${txt("s_prep", "Prepared by (title slide)", C.preparedBy)}${txt("s_note", "Slide footer note", C.note)}`, true);
    h += box("Monthly production targets (yds)", `<div class="grid">${C.machines.map((m) => inp(idOf("s_t", m.name), m.name, m.target)).join("")}</div>`, true);
    h += box("Changeover standards (minutes)", `<div class="grid">${(C.chgAreas || []).map((a) => inp(idOf("s_cs", a.name), a.name, a.std)).join("")}</div>`);
    h += box("KPI standards", (C.kpis || []).map((k) => `<div class="row2"><label>${esc(k.name)} – rule<select id="${idOf("s_kr", k.name)}"><option${k.rule === "≥" ? " selected" : ""}>≥</option><option${k.rule === "≤" ? " selected" : ""}>≤</option></select></label>${inp(idOf("s_ks", k.name), "Standard (fraction, e.g. 0.0035 = 0.35%)", k.std)}</div>`).join(""));
    const allChems = [...new Set(C.chemAreas.flatMap((a) => a.chems))];
    h += box("Chemical prices (USD per kg)", `<div class="grid">${allChems.map((ch) => inp(idOf("s_pr", ch), ch, gv(C.prices, ch))).join("")}</div>`);
    h += box("Chemical cost standard per process (USD per yd)", `<div class="grid">${C.chemAreas.map((a) => inp(idOf("s_su", a.name), a.name, gv(C.stdUsd, a.name))).join("")}</div>`);
    h += box("Chemical standard per process (g per yd of that process)", C.chemAreas.map((a) => { const gs = [...new Set(a.chems.map((ch) => (C.chemGroups || {})[sk(ch)] || ch))]; return `<h3>${esc(a.name)}</h3><div class="grid">${gs.map((gn) => inp(idOf("s_sp", a.name, gn), gn, gv(C.stdProc, a.name, gn))).join("")}</div>`; }).join(""));
    h += box("Chemical standard, whole department (kg per finished yd)", `<div class="grid">${(C.chemSummary || []).map((s) => inp(idOf("s_cd", s.name), s.name, s.std)).join("")}</div>`);
    h += box("Processing count factor", `<div class="grid">${C.processes.map((p) => inp(idOf("s_pf", p.name), `${p.name} ×`, p.factor || 1)).join("")}</div><p class="note">RFD is 2 because each RFD lot runs twice.</p>`);
    $("sform").innerHTML = h; $("smsg").textContent = "";
  }
  $("ssave").onclick = async () => {
    const C = JSON.parse(JSON.stringify(CFG)), v = (id) => parseNum($(id).value), ok = (x) => x !== null && !Number.isNaN(x);
    C.company = $("s_company").value.trim(); C.note = $("s_note").value.trim(); C.preparedBy = $("s_prep").value.trim();
    C.machines.forEach((m) => { const x = v(idOf("s_t", m.name)); if (ok(x)) m.target = x; });
    (C.chgAreas || []).forEach((a) => { const x = v(idOf("s_cs", a.name)); a.std = ok(x) ? x : 0; });
    (C.kpis || []).forEach((k) => { k.rule = $(idOf("s_kr", k.name)).value; const x = v(idOf("s_ks", k.name)); if (ok(x)) k.std = x; });
    C.prices = {}; [...new Set(C.chemAreas.flatMap((a) => a.chems))].forEach((ch) => { const x = v(idOf("s_pr", ch)); if (ok(x) && x) C.prices[sk(ch)] = x; });
    C.stdUsd = {}; C.chemAreas.forEach((a) => { const x = v(idOf("s_su", a.name)); if (ok(x) && x) C.stdUsd[sk(a.name)] = x; });
    C.stdProc = {}; C.chemAreas.forEach((a) => { [...new Set(a.chems.map((ch) => (C.chemGroups || {})[sk(ch)] || ch))].forEach((gn) => { const x = v(idOf("s_sp", a.name, gn)); if (ok(x) && x) (C.stdProc[sk(a.name)] = C.stdProc[sk(a.name)] || {})[sk(gn)] = x; }); });
    (C.chemSummary || []).forEach((s) => { const x = v(idOf("s_cd", s.name)); s.std = ok(x) ? x : 0; });
    C.processes.forEach((p) => { const x = v(idOf("s_pf", p.name)); p.factor = ok(x) && x > 0 ? x : 1; });
    try { await Store.set("fin/config", C); CFG = C; $("company").textContent = C.company; toast("Settings saved"); $("smsg").textContent = ""; }
    catch (e) { $("smsg").textContent = /permission/i.test(e.message) ? "Only the administrator can change settings." : "Could not save: " + e.message; }
  };

  boot();
})();
