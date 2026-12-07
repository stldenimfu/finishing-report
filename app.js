/* Production data entry + monthly PowerPoint for Finishing, Dyeing & Warping and Weaving.
   Firebase (Auth + Realtime Database); demo mode (no config.js settings) keeps data in this browser. */
(function () {
  "use strict";
  const FB = window.FinBook, CORE = window.ReportCore, DEPTS = window.FinDepts, { sk, num, has, MONTHS } = FB;
  const $ = (id) => document.getElementById(id);
  const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]);
  const fmt = (x, d = 0) => Number(x || 0).toLocaleString("en-US", { minimumFractionDigits: d, maximumFractionDigits: d });
  const pad = (n) => String(n).padStart(2, "0");
  const todayKey = () => { const t = new Date(); return `${t.getFullYear()}-${pad(t.getMonth() + 1)}-${pad(t.getDate())}`; };
  const toast = (msg) => { const t = document.createElement("div"); t.className = "toast"; t.textContent = msg; document.body.appendChild(t); setTimeout(() => t.remove(), 2600); };
  const parseNum = (v) => { v = String(v ?? "").trim().replace(/,/g, ""); if (v === "" || v === "-") return null; const x = +v; return isFinite(x) ? x : NaN; };
  const ok = (x) => x !== null && !Number.isNaN(x);
  const emailKey = (e) => String(e || "").toLowerCase().replace(/\./g, ",");
  const ADMINS = (window.ADMIN_EMAILS || []).map((e) => e.toLowerCase());

  // ---------------- storage ----------------
  const DEMO = !window.FIREBASE_CONFIG;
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
        this.user = { email: (window.DEMO_USER || "demo@local") }; onUser(this.user); return;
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
    async transaction(path, fn) {
      if (DEMO) { const cur = await this.get(path); const nv = fn(cur); if (nv === undefined) return { committed: false, value: cur }; await this.set(path, nv); return { committed: true, value: nv }; }
      const r = await this.db.ref(path).transaction(fn, undefined, false);
      return { committed: r.committed, value: r.snapshot.val() };
    },
    async set(path, val) {
      if (DEMO) { const all = this._demo(), ks = path.split("/"); let o = all; ks.slice(0, -1).forEach((k) => (o = o[k] = o[k] || {})); if (val === null) delete o[ks.at(-1)]; else o[ks.at(-1)] = val; localStorage.setItem("finDemo", JSON.stringify(all)); return; }
      return this.db.ref(path).set(val);
    },
  };

  // ---------------- state ----------------
  let D = "fin", CFG = null, ROLES = {}, IS_ADMIN = false, AVAIL = [];
  const M = () => CFG.machines.map((m) => m.name);
  const U = () => CFG.unit || "yds";
  const isFin = () => (CFG.kind || "fin") === "fin";
  const isDW = () => CFG.kind === "dw";
  const canEdit = () => IS_ADMIN || !!ROLES[D];

  // ---------------- boot ----------------
  async function boot() {
    await Store.init(async (u) => {
      $("loading").hidden = true;
      if (!u) { $("login").hidden = false; $("app").hidden = $("tabs").hidden = true; $("logout").hidden = true; $("who").textContent = ""; $("deptsel").hidden = true; return; }
      $("login").hidden = true; $("who").textContent = (DEMO ? "Demo · " : "") + (u.email || ""); $("logout").hidden = DEMO;
      IS_ADMIN = ADMINS.includes(String(u.email || "").toLowerCase()) || (DEMO && !window.DEMO_USER);
      try { ROLES = (await Store.get("roles/" + emailKey(u.email))) || {}; } catch { ROLES = {}; }
      await refreshDepts();
      const saved = localStorage.getItem("dept");
      const first = AVAIL.find((k) => k === saved) || AVAIL.find((k) => ROLES[k]) || AVAIL[0] || "fin";
      $("app").hidden = $("tabs").hidden = false;
      $("ddate").value = todayKey(); $("mmonth").value = $("rmonth").value = $("hmonth").value = prevOrThisMonth();
      await switchDept(first);
    });
  }
  async function refreshDepts() {
    AVAIL = [];
    for (const k of Object.keys(DEPTS)) { try { if (await Store.get(k + "/config/dept")) AVAIL.push(k); } catch { /* no read access */ } }
    const list = IS_ADMIN ? Object.keys(DEPTS) : AVAIL;
    $("deptsel").innerHTML = list.map((k) => `<option value="${k}">${esc(DEPTS[k].label)}${!AVAIL.includes(k) ? " (not set up)" : !IS_ADMIN && !ROLES[k] ? " (view)" : ""}</option>`).join("");
    $("deptsel").hidden = list.length < 2;
  }
  async function switchDept(k) {
    D = k; localStorage.setItem("dept", k); $("deptsel").value = k;
    CFG = await Store.get(D + "/config");
    if (!CFG) { $("app").hidden = false; ["daily", "month", "history", "report"].forEach((p) => ($(p).hidden = true)); showTab("settings"); return; }
    CFG.kind = CFG.kind || (D === "fin" ? "fin" : "std");
    $("company").textContent = `${CFG.dept || DEPTS[D].label} · ${CFG.company || ""}`;
    document.querySelector('#tabs button[data-tab="history"]').hidden = !IS_ADMIN;
    $("dsave").disabled = $("msave").disabled = !canEdit();
    $("dnote").textContent = canEdit() ? "" : "You can view this department but not enter data. Ask the administrator for access.";
    await loadDay(); showTab(currentTab || "daily");
  }
  $("deptsel").onchange = () => switchDept($("deptsel").value);
  const prevOrThisMonth = () => { const t = new Date(); if (t.getDate() <= 5) t.setMonth(t.getMonth() - 1); return `${t.getFullYear()}-${pad(t.getMonth() + 1)}`; };

  $("lbtn").onclick = async () => { $("lerr").textContent = ""; try { await Store.signIn($("lemail").value.trim(), $("lpass").value); } catch (e) { $("lerr").textContent = /password|credential|user/i.test(e.code || e.message) ? "Wrong email or password." : e.message; } };
  // ---- install as an app (phone / computer)
  if ("serviceWorker" in navigator && location.protocol !== "file:") navigator.serviceWorker.register("sw.js").catch(() => {});
  let instEvt = null;
  const standalone = () => matchMedia("(display-mode: standalone)").matches || navigator.standalone;
  const isIOS = /iphone|ipad|ipod/i.test(navigator.userAgent);
  addEventListener("beforeinstallprompt", (e) => { e.preventDefault(); instEvt = e; $("install").hidden = false; });
  if (isIOS && !standalone()) $("install").hidden = false;
  addEventListener("appinstalled", () => { $("install").hidden = true; toast("App installed – open it from your home screen"); });
  $("install").onclick = async () => {
    if (instEvt) { instEvt.prompt(); await instEvt.userChoice; instEvt = null; $("install").hidden = true; return; }
    if (isIOS) toast("On iPhone: tap the Share button ⬆ in Safari, then “Add to Home Screen”.");
  };
  $("lpass").onkeydown = (e) => { if (e.key === "Enter") $("lbtn").click(); };
  $("logout").onclick = () => Store.signOut();

  let currentTab = null;
  function showTab(t) {
    currentTab = t;
    document.querySelectorAll("#tabs button").forEach((b) => b.classList.toggle("on", b.dataset.tab === t));
    ["daily", "month", "history", "report", "settings"].forEach((p) => ($(p).hidden = p !== t));
    if (!CFG && t !== "settings") return;
    if (t === "month") loadMonth(); if (t === "settings") renderSettings(); if (t === "history") loadHist(); if (t === "report") { $("rwarn").innerHTML = ""; $("rsum").innerHTML = ""; $("rmsg").textContent = ""; }
    window.scrollTo(0, 0);
  }
  document.querySelectorAll("#tabs button").forEach((b) => (b.onclick = () => showTab(b.dataset.tab)));

  // ---------------- form helpers ----------------
  const inp = (id, label, val, extra = "") => `<label>${esc(label)}<input id="${id}" inputmode="decimal" autocomplete="off" value="${has(val) ? esc(val) : ""}" ${extra}></label>`;
  const txt = (id, label, val, ph = "") => `<label>${esc(label)}<input id="${id}" value="${esc(val || "")}" placeholder="${esc(ph)}"></label>`;
  const box = (title, body, open = false, sumId = "") => `<details class="card"${open ? " open" : ""}><summary>${esc(title)}${sumId ? `<span class="sum" id="${sumId}"></span>` : ""}</summary>${body}</details>`;
  const gv = (o, ...ks) => ks.reduce((a, k) => (a && typeof a === "object" ? a[sk(k)] : undefined), o);
  const idOf = (...parts) => "f_" + parts.map((p) => sk(p).replace(/[^A-Za-z0-9]/g, "_")).join("__");
  const val = (id) => { const el = $(id); return el ? parseNum(el.value) : null; };
  const sumHours = (o) => Object.values(o || {}).reduce((a, x) => a + num(x), 0);

  // ---------------- safety helpers ----------------
  const META = new Set(["by", "at"]);
  function flat(o, pre = "", out = {}) { if (!o || typeof o !== "object") return out; for (const [k, v] of Object.entries(o)) { if (!pre && META.has(k)) continue; const p = pre ? pre + "/" + k : k; if (v && typeof v === "object" && !Array.isArray(v)) flat(v, p, out); else out[p] = v; } return out; }
  function setPath(o, p, v) { const ks = p.split("/"); let x = o; ks.slice(0, -1).forEach((k) => (x = x[k] = x[k] && typeof x[k] === "object" ? x[k] : {})); if (v === undefined || v === null) delete x[ks.at(-1)]; else x[ks.at(-1)] = v; }
  function prune(o) { if (!o || typeof o !== "object") return o; for (const k of Object.keys(o)) { if (o[k] && typeof o[k] === "object") { prune(o[k]); if (!Object.keys(o[k]).length) delete o[k]; } } return o; }
  const diffKeys = (a, b) => { const fa = flat(a), fb = flat(b); return [...new Set([...Object.keys(fa), ...Object.keys(fb)])].filter((k) => String(fa[k] ?? "") !== String(fb[k] ?? "")); };
  const niceKey = (k) => k.split("/").map((x) => x.replace(/_/g, "/")).join(" › ").replace(/^prod › /, "Production › ").replace(/^dt › /, "Downtime › ").replace(/^pdt › /, "Back-process downtime › ").replace(/^proc › /, "Processing › ").replace(/^chem › /, "Chemicals › ").replace(/^stops › /, "Stops › ").replace(/^price$/, "Fabric price (USD/yd)").replace(/^rejFin$/, "Finishing rejected (yds)").replace(/^rejTotal$/, "Total rejection (yds)").replace(/^chg › /, "Changeovers › ").replace(/^kpi › /, "KPI › ");
  function modal(title, bodyHtml, buttons) {
    return new Promise((res) => {
      const w = document.createElement("div"); w.className = "modal";
      w.innerHTML = `<div class="mbox" role="dialog" aria-modal="true" aria-label="${esc(title)}"><h2>${esc(title)}</h2><div class="mbody">${bodyHtml}</div><div class="mbtns">${buttons.map((b, i) => `<button data-i="${i}" class="${b.primary ? "primary" : ""}">${esc(b.label)}</button>`).join("")}</div></div>`;
      document.body.appendChild(w);
      w.querySelectorAll(".mbtns button").forEach((b) => (b.onclick = () => { w.remove(); res(buttons[+b.dataset.i].value); }));
    });
  }
  const LOCKS = {};
  async function isLocked(ym) { if (!(ym in LOCKS)) { try { LOCKS[ym] = (await Store.get(`${D}/locks/${ym}`)) || null; } catch { LOCKS[ym] = null; } } return LOCKS[ym]; }

  // review of one day before it is saved
  function dayReview(rec, old) {
    const C = CFG, u = U(), changed = new Set(diffKeys(rec, old)), fo = flat(old);
    const cell = (path, v, d = 0) => { const ch = changed.has(path); return `<td class="${ch ? "chg" : ""}">${has(v) ? fmt(v, d) : "–"}${ch && has(fo[path]) ? `<small>was ${fmt(fo[path], d)}</small>` : ch ? "<small>new</small>" : ""}</td>`; };
    const warn = [];
    let h = `<table class="rev"><thead><tr><th>Production (${u})</th><th>Value</th></tr></thead><tbody>`;
    M().forEach((m) => { h += `<tr><td>${esc(m)}</td>${cell("prod/" + sk(m), gv(rec.prod, m))}</tr>`; const dt = sumHours(gv(rec.dt, m)), hol = Object.entries(gv(rec.dt, m) || {}).some(([c, x]) => /^holiday/i.test(c) && num(x) >= 20); if (!num(gv(rec.prod, m)) && !hol) warn.push(`${m}: no production entered and no holiday.`); if (dt > 24) warn.push(`${m}: downtime ${fmt(dt, 1)} h is more than 24 h.`); });
    h += `<tr class="tot"><td>Total</td><td>${fmt(M().reduce((a, m) => a + num(gv(rec.prod, m)), 0))}</td></tr>`;
    if (isFin()) h += `<tr><td>Sample finished</td>${cell("sample", rec.sample)}</tr>`;
    h += `</tbody></table>`;
    const dtRows = (src, ms, label) => ms.map((m) => { const o = gv(rec[src], m) || {}, oo = gv(old[src], m) || {}, keys = [...new Set([...Object.keys(o), ...Object.keys(oo)])]; return `<tr><td>${esc(m)}</td><td>${fmt(sumHours(o), 1)} h</td><td class="small">${keys.map((c) => { const ch = changed.has(`${src}/${sk(m)}/${c}`); return `<span class="${ch ? "chg" : ""}">${esc(c.replace(/_/g, "/"))} ${has(o[c]) ? fmt(o[c], 1) : "0"}${ch ? (has(oo[c]) ? ` (was ${fmt(oo[c], 1)})` : " (new)") : ""}</span>`; }).join(" · ") || "–"}</td></tr>`; }).join("");
    h += `<table class="rev"><thead><tr><th>Downtime</th><th>Total</th><th>By cause</th></tr></thead><tbody>${dtRows("dt", M())}${dtRows("pdt", C.procMachines || [])}</tbody></table>`;
    (C.procMachines || []).forEach((m) => { const t = sumHours(gv(rec.pdt, m)); if (t > 24) warn.push(`${m}: downtime ${fmt(t, 1)} h is more than 24 h.`); });
    if (isFin()) { const sm = M().concat((C.procMachines || []).filter((m) => !/stenter/i.test(m))); h += `<table class="rev"><thead><tr><th>Breakdown stops</th><th>No.</th></tr></thead><tbody>${sm.map((m) => `<tr><td>${esc(m)}</td>${cell("stops/" + sk(m), gv(rec.stops, m))}</tr>`).join("")}</tbody></table>`; }
    if ((C.processes || []).length) { h += `<table class="rev"><thead><tr><th>Processing (yds)</th><th>Value</th></tr></thead><tbody>${C.processes.map((p) => `<tr><td>${esc(p.name)}</td>${cell("proc/" + sk(p.name), gv(rec.proc, p.name))}</tr>`).join("")}<tr class="tot"><td>Total</td><td>${fmt(C.processes.reduce((a, p) => a + num(gv(rec.proc, p.name)), 0))}</td></tr></tbody></table>`; if (!rec.proc) warn.push("Processing production not entered."); }
    if ((C.chemAreas || []).length) { h += `<table class="rev"><thead><tr><th>Chemicals (kg)</th><th>Total</th><th>Changed</th></tr></thead><tbody>${C.chemAreas.map((a) => { const o = gv(rec.chem, a.name) || {}, ch = [...changed].filter((k) => k.startsWith(`chem/${sk(a.name)}/`)); return `<tr><td>${esc(a.name)}</td><td>${fmt(Object.values(o).reduce((x, y) => x + num(y), 0), 1)}</td><td class="small ${ch.length ? "chg" : ""}">${ch.length ? ch.map((k) => esc(k.split("/").pop().replace(/_/g, "/"))).join(", ") : "–"}</td></tr>`; }).join("")}</tbody></table>`; if (!rec.chem) warn.push("Chemicals not entered."); }
    if (rec.remarks || rec.premarks) h += `<p class="small"><b>Remarks:</b> ${esc(rec.remarks || "")} ${rec.premarks ? "· " + esc(rec.premarks) : ""}</p>`;
    const head = `<p class="small">${changed.size ? `<span class="chg">${changed.size} box${changed.size > 1 ? "es" : ""} changed</span> – highlighted below.` : "Nothing changed."}</p>${warn.length ? `<ul class="warn">${warn.map((w) => `<li>${esc(w)}</li>`).join("")}</ul>` : ""}`;
    return { html: head + h, changed: [...changed], warn };
  }

  // ---------------- DAILY ----------------
  let dayRec = null;
  $("ddate").onchange = loadDay;
  async function loadDay() {
    const k = $("ddate").value; if (!k || !CFG) return;
    $("dform").innerHTML = '<p class="muted">Loading…</p>';
    dayRec = (await Store.get(`${D}/days/${k}`)) || {};
    const st = $("dstatus");
    if (dayRec.at || dayRec.by) { st.textContent = `Saved${dayRec.by ? " by " + dayRec.by : ""}${dayRec.at ? " · " + new Date(dayRec.at).toLocaleString() : ""}`; st.className = "pill ok"; }
    else { st.textContent = "Not entered yet"; st.className = "pill"; }
    const lk = await isLocked(k.slice(0, 7));
    $("dlock").hidden = !lk; if (lk) $("dlock").textContent = `🔒 ${k.slice(0, 7)} is locked${lk.by ? " by " + lk.by : ""} – no changes`;
    $("dsave").disabled = !canEdit() || !!lk;
    renderDay(dayRec);
  }
  function renderDay(r) {
    const C = CFG, cats = C.cats, u = U();
    const groups = isDW() ? ["Warping", "Dyeing"].map((gname) => ({ gname, ms: C.machines.filter((m) => new RegExp(gname.slice(0, 3), "i").test(m.group)).map((m) => m.name) })) : [{ gname: "", ms: M() }];
    let h = box("Production", groups.map((g) => `${g.gname ? `<h3>${esc(g.gname)}</h3>` : ""}<div class="grid">${g.ms.map((m) => inp(idOf("p", m), `${m} (${u})`, gv(r.prod, m))).join("")}</div>`).join("") + (isFin() ? `<div class="grid">${inp("f_sample", "Sample finished (yds)", r.sample)}</div>` : "") + `<p class="tot" id="t_prod"></p>`, true, "s_prod");
    M().forEach((m) => { h += box(`Downtime – ${m}`, `<div class="grid">${cats.map((c) => inp(idOf("d", m, c), `${c} (h)`, gv(r.dt, m, c))).join("")}</div><p class="tot" id="${idOf("td", m)}"></p>`, false, idOf("sd", m)); });
    if (isFin()) { const sm = M().concat((C.procMachines || []).filter((m) => !/stenter/i.test(m))); h += box("Breakdown stops (number of times stopped)", `<div class="grid">${sm.map((m) => inp(idOf("st", m), m, gv(r.stops, m))).join("")}</div><p class="note">Count each stop for Mechanical, Electrical or Utility.</p>`); }
    h += box("Remarks (production)", `<label>What happened today (optional)<input id="f_remarks" value="${esc(r.remarks || "")}"></label>${cats.some((c) => /^holiday/i.test(c)) ? `<button class="small" id="f_holiday" type="button">Mark as holiday (24 h Holiday for every machine)</button>` : ""}`);
    (C.processes || []).length && (h += box("Processing production", `<div class="grid">${C.processes.map((p) => inp(idOf("pp", p.name), `${p.name} (yds)`, gv(r.proc, p.name))).join("")}</div><p class="note">${C.processes.filter((p) => num(p.factor) > 1).map((p) => `${esc(p.name)}: type the yards once; the report counts them ×${p.factor}.`).join(" ")}</p><p class="tot" id="t_proc"></p>`, false, "s_proc"));
    (C.procMachines || []).forEach((m) => { h += box(`Downtime – ${m}`, `<div class="grid">${cats.map((c) => inp(idOf("pd", m, c), `${c} (h)`, gv(r.pdt, m, c))).join("")}</div><p class="tot" id="${idOf("tpd", m)}"></p>`, false, idOf("spd", m)); });
    (C.processes || []).length && (h += box("Remarks (processing)", `<label>Processing remarks (optional)<input id="f_premarks" value="${esc(r.premarks || "")}"></label>`));
    (C.chemAreas || []).forEach((a) => { h += box(`Chemicals – ${a.name}`, `<div class="grid">${a.chems.map((ch) => inp(idOf("c", a.name, ch), `${ch} (kg)`, gv(r.chem, a.name, ch))).join("")}</div><p class="tot" id="${idOf("tc", a.name)}"></p>`, false, idOf("sc", a.name)); });
    $("dform").innerHTML = h;
    $("dform").oninput = dayTotals;
    if ($("f_holiday")) $("f_holiday").onclick = () => { const hc = cats.find((c) => /^holiday/i.test(c)); M().forEach((m) => ($(idOf("d", m, hc)).value = 24)); dayTotals(); toast("Holiday 24 h set – remember to Save day"); };
    dayTotals(); $("dmsg").textContent = "";
  }
  function dayTotals() {
    const C = CFG, v = (id) => num(val(id));
    const p = M().reduce((a, m) => a + v(idOf("p", m)), 0);
    $("t_prod").textContent = `Total ${fmt(p)} ${U()}`; $("s_prod").textContent = p ? `${fmt(p)} ${U()}` : "";
    const hrs = (pre, tot, s, m) => { const t = C.cats.reduce((a, c) => a + v(idOf(pre, m, c)), 0), el = $(idOf(tot, m)); el.textContent = `Total ${fmt(t, 1)} h${t > 24 ? " – more than 24 h!" : ""}`; el.className = "tot" + (t > 24 ? " bad" : ""); $(idOf(s, m)).textContent = t ? fmt(t, 1) + " h" : ""; };
    M().forEach((m) => hrs("d", "td", "sd", m));
    if ((C.processes || []).length) { const pp = C.processes.reduce((a, pr) => a + v(idOf("pp", pr.name)), 0); $("t_proc").textContent = `Total ${fmt(pp)} yds`; $("s_proc").textContent = pp ? fmt(pp) + " yds" : ""; }
    (C.procMachines || []).forEach((m) => hrs("pd", "tpd", "spd", m));
    (C.chemAreas || []).forEach((a) => { const t = a.chems.reduce((s, ch) => s + v(idOf("c", a.name, ch)), 0); $(idOf("tc", a.name)).textContent = `Total ${fmt(t, 1)} kg`; $(idOf("sc", a.name)).textContent = t ? fmt(t, 1) + " kg" : ""; });
  }
  $("dsave").onclick = async () => {
    const C = CFG, k = $("ddate").value; if (!k) return;
    const bad = []; const rd = (id, label) => { const x = val(id); if (Number.isNaN(x)) bad.push(label); return x; };
    const rec = { prod: {}, dt: {}, proc: {}, pdt: {}, chem: {} };
    M().forEach((m) => { const x = rd(idOf("p", m), m); if (x !== null) rec.prod[sk(m)] = x; });
    if ($("f_sample")) { const smp = rd("f_sample", "Sample finished"); if (smp !== null) rec.sample = smp; }
    const cat = (pre, m, into) => { const o = {}; C.cats.forEach((c) => { const x = rd(idOf(pre, m, c), `${m} ${c}`); if (x) o[sk(c)] = x; }); if (Object.keys(o).length) into[sk(m)] = o; };
    M().forEach((m) => cat("d", m, rec.dt));
    (C.processes || []).forEach((p) => { const x = rd(idOf("pp", p.name), p.name); if (x !== null) rec.proc[sk(p.name)] = x; });
    (C.procMachines || []).forEach((m) => cat("pd", m, rec.pdt));
    (C.chemAreas || []).forEach((a) => { const o = {}; a.chems.forEach((ch) => { const x = rd(idOf("c", a.name, ch), `${a.name} ${ch}`); if (x) o[sk(ch)] = x; }); if (Object.keys(o).length) rec.chem[sk(a.name)] = o; });
    if (isFin()) { const o = {}; M().concat((C.procMachines || []).filter((m) => !/stenter/i.test(m))).forEach((m) => { const x = rd(idOf("st", m), `${m} stops`); if (x !== null) o[sk(m)] = x; }); if (Object.keys(o).length) rec.stops = o; }
    const rm = ($("f_remarks")?.value || "").trim(), prm = ($("f_premarks")?.value || "").trim(); if (rm) rec.remarks = rm; if (prm) rec.premarks = prm;
    if (bad.length) { $("dmsg").textContent = "Not a number: " + bad.slice(0, 3).join(", "); return; }
    prune(rec);
    if (await isLocked(k.slice(0, 7))) { $("dmsg").textContent = "This month is locked."; return; }
    const old = dayRec || {}, R = dayReview(rec, old);
    if (!R.changed.length) { $("dmsg").textContent = "Nothing changed."; return; }
    const go = await modal(`Check ${k} before saving`, R.html, [{ label: "Back to edit", value: false }, { label: "Confirm and save", value: true, primary: true }]);
    if (!go) return;
    const me = Store.user.email || "user", now = Date.now(), mine = R.changed, fr = flat(rec);
    let conflict = null, before = null;
    $("dsave").disabled = true;
    try {
      const res = await Store.transaction(`${D}/days/${k}`, (cur) => {
        conflict = null; const base = cur ? JSON.parse(JSON.stringify(cur)) : {};
        if (cur) { const theirs = new Set(diffKeys(cur, old)), clash = mine.filter((p) => theirs.has(p) && String(flat(cur)[p] ?? "") !== String(fr[p] ?? "")); if (clash.length) { conflict = { by: cur.by, at: cur.at, keys: clash }; return undefined; } }
        before = cur;
        mine.forEach((p) => setPath(base, p, fr[p]));
        prune(base); base.by = me; base.at = now;
        return base;
      });
      if (!res.committed) {
        if (conflict) { await modal("Someone else changed this day", `<p>${esc(conflict.by || "Another user")} saved ${esc(k)}${conflict.at ? " at " + esc(new Date(conflict.at).toLocaleTimeString()) : ""} after you opened it, and changed the same boxes:</p><ul>${conflict.keys.slice(0, 12).map((x) => `<li>${esc(niceKey(x))}</li>`).join("")}</ul><p>Nothing was saved. The page will reload with their figures; check them and enter your changes again.</p>`, [{ label: "Reload the day", value: true, primary: true }]); await loadDay(); }
        else $("dmsg").textContent = "Not saved – please try again.";
      } else {
        try { await Store.set(`${D}/log/${k}/${now}`, { by: me, at: now, changes: mine.slice(0, 60), prev: before || null }); } catch { /* history is best effort */ }
        const merged = diffKeys(res.value, rec).length ? " (merged with another user's changes)" : "";
        toast("Saved " + k + merged); await loadDay();
      }
    } catch (e) { $("dmsg").textContent = /permission/i.test(e.message) ? "Not allowed: you have no access to this department, or the month is locked." : "Could not save: " + e.message; }
    $("dsave").disabled = !canEdit() || !!(await isLocked(k.slice(0, 7)));
  };

  // history of one day
  $("dhist").onclick = async () => {
    const k = $("ddate").value; if (!k) return;
    const log = (await Store.get(`${D}/log/${k}`)) || {}, ts = Object.keys(log).sort().reverse();
    if (!ts.length) { await modal(`History of ${k}`, "<p>No changes recorded for this day yet.</p>", [{ label: "Close", value: null }]); return; }
    const lk = await isLocked(k.slice(0, 7));
    const body = `<table class="rev"><thead><tr><th>When</th><th>Who</th><th>What changed</th><th></th></tr></thead><tbody>${ts.map((t, i) => `<tr><td>${esc(new Date(+t).toLocaleString())}</td><td>${esc(String(log[t].by || "").split("@")[0])}</td><td class="small">${esc((log[t].changes || []).slice(0, 6).map(niceKey).join(", "))}${(log[t].changes || []).length > 6 ? " …" : ""}</td><td>${log[t].prev && canEdit() && !lk ? `<button class="small" data-r="${t}">Restore version before this</button>` : ""}</td></tr>`).join("")}</tbody></table><p class="small">"Restore" puts the day back exactly as it was before that change. The restore itself is recorded too.</p>`;
    const w = modal(`History of ${k}`, body, [{ label: "Close", value: null }]);
    document.querySelectorAll(".modal [data-r]").forEach((b) => (b.onclick = async () => {
      const t = b.dataset.r, prev = log[t].prev, me = Store.user.email || "user", now = Date.now();
      document.querySelector(".modal")?.remove();
      try { const cur = await Store.get(`${D}/days/${k}`); await Store.set(`${D}/days/${k}`, { ...prev, by: me, at: now }); await Store.set(`${D}/log/${k}/${now}`, { by: me, at: now, changes: ["restored version of " + new Date(+t).toLocaleString()], prev: cur || null }); toast("Restored"); await loadDay(); } catch (e) { toast("Could not restore: " + e.message); }
    }));
    await w;
  };

  // ---------------- MONTH ----------------
  $("mmonth").onchange = loadMonth;
  let monRec = {};
  async function loadMonth() {
    const ym = $("mmonth").value; if (!ym || !CFG) return;
    const [y, m] = ym.split("-").map(Number), nd = FB.daysIn(y, m - 1), C = CFG, u = U();
    $("mdays").innerHTML = '<p class="muted">Loading…</p>';
    const days = await Store.range(`${D}/days`, `${ym}-01`, `${ym}-31`);
    monRec = (await Store.get(`${D}/months/${ym}`)) || {};
    let rows = "", n = 0;
    for (let d = 1; d <= nd; d++) {
      const k = `${ym}-${pad(d)}`, r = days[k];
      if (!r) { rows += `<tr class="miss click" data-k="${k}"><td>${pad(d)}/${pad(m)}</td><td colspan="${2 + M().length}">not entered</td></tr>`; continue; }
      n++;
      const p = M().map((mm) => num(gv(r.prod, mm))), dt = M().map((mm) => sumHours(gv(r.dt, mm)));
      rows += `<tr class="click" data-k="${k}"><td>${pad(d)}/${pad(m)}</td><td>${fmt(p.reduce((a, x) => a + x, 0))}</td>${dt.map((x) => `<td>${fmt(x, 1)}</td>`).join("")}<td>${esc(String(r.by || "").split("@")[0])}</td></tr>`;
    }
    $("mdays").innerHTML = `<p class="muted">${n} of ${nd} days entered. Tap a day to open it.</p><table><thead><tr><th>Day</th><th>Production (${u})</th>${M().map((mm) => `<th>${esc(mm)} DT (h)</th>`).join("")}<th>By</th></tr></thead><tbody>${rows}</tbody></table>`;
    $("mdays").querySelectorAll("tr.click").forEach((tr) => (tr.onclick = () => { $("ddate").value = tr.dataset.k; showTab("daily"); loadDay(); }));
    renderMonthForm(monRec);
    await monthCheck(ym, days);
  }
  async function monthCheck(ym, days) {
    const [y, m] = ym.split("-").map(Number), nd = FB.daysIn(y, m - 1), C = CFG, u = U();
    const miss = [], over = [], noProd = [], noChem = [], noProc = [];
    let prod = 0, dt = 0, proc = 0, chem = 0;
    for (let d = 1; d <= nd; d++) {
      const k = `${ym}-${pad(d)}`, r = days[k], lab = `${pad(d)}/${pad(m)}`;
      if (!r) { miss.push(lab); continue; }
      M().forEach((mm) => { const h = sumHours(gv(r.dt, mm)); dt += h; if (h > 24) over.push(`${lab} ${mm}`); const hol = Object.entries(gv(r.dt, mm) || {}).some(([c, x]) => /^holiday/i.test(c) && num(x) >= 20); if (!num(gv(r.prod, mm)) && !hol) noProd.push(`${lab} ${mm}`); prod += num(gv(r.prod, mm)); });
      (C.procMachines || []).forEach((mm) => { if (sumHours(gv(r.pdt, mm)) > 24) over.push(`${lab} ${mm}`); });
      if ((C.processes || []).length) { const t = Object.values(r.proc || {}).reduce((a, x) => a + num(x), 0); proc += t; const hol = M().every((mm) => Object.entries(gv(r.dt, mm) || {}).some(([c, x]) => /^holiday/i.test(c) && num(x) >= 20)); if (!t && !hol) noProc.push(lab); }
      if ((C.chemAreas || []).length) { const t = Object.values(r.chem || {}).reduce((a, o) => a + Object.values(o).reduce((s2, x) => s2 + num(x), 0), 0); chem += t; const hol = M().every((mm) => Object.entries(gv(r.dt, mm) || {}).some(([c, x]) => /^holiday/i.test(c) && num(x) >= 20)); if (!t && !hol) noChem.push(lab); }
    }
    const lk = await isLocked(ym), list = (a) => (a.length ? a.slice(0, 15).join(", ") + (a.length > 15 ? ` … (+${a.length - 15})` : "") : "none");
    const ok2 = (a) => (a.length ? "bad" : "good");
    let h = `<div class="kv"><div>Production<b>${fmt(prod)} ${u}</b></div><div>Downtime<b>${fmt(dt, 1)} h</b></div>${(C.processes || []).length ? `<div>Processing<b>${fmt(proc)} yds</b></div>` : ""}${(C.chemAreas || []).length ? `<div>Chemicals<b>${fmt(chem)} kg</b></div>` : ""}<div>Days entered<b>${nd - miss.length} of ${nd}</b></div></div>`;
    h += `<ul class="checks"><li class="${ok2(miss)}">Days not entered: ${esc(list(miss))}</li><li class="${ok2(over)}">More than 24 h downtime: ${esc(list(over))}</li><li class="${ok2(noProd)}">No production and no holiday: ${esc(list(noProd))}</li>${(C.processes || []).length ? `<li class="${ok2(noProc)}">No processing entered: ${esc(list(noProc))}</li>` : ""}${(C.chemAreas || []).length ? `<li class="${ok2(noChem)}">No chemicals entered: ${esc(list(noChem))}</li>` : ""}${isFin() ? `<li class="${has(monRec.price) ? "good" : "bad"}">Fabric price for the month: ${has(monRec.price) ? fmt(monRec.price, 2) + " USD/yd" : "not saved yet"}</li>` : ""}</ul>`;
    h += lk ? `<p class="lockline">🔒 Locked${lk.by ? " by " + esc(lk.by) : ""}${lk.at ? " on " + esc(new Date(lk.at).toLocaleString()) : ""}. Nobody can change this month's data.</p>${IS_ADMIN ? `<button id="m_unlock">Unlock month</button>` : ""}` : IS_ADMIN ? `<p class="small">When everything above is right and the report is sent, lock the month so the figures can't change.</p><button class="primary" id="m_lock">Final submit – lock ${esc(ym)}</button>` : `<p class="small">The administrator locks the month after the final check.</p>`;
    $("mcheck").innerHTML = h;
    $("msave").disabled = !canEdit() || !!lk;
    const setLock = async (on) => {
      if (on && !confirm(`Lock ${ym}? Nobody, including you, can change its daily data or month items until you unlock it.`)) return;
      try {
        for (let d = 1; d <= nd; d++) await Store.set(`${D}/locks/${ym}-${pad(d)}`, on ? true : null);
        await Store.set(`${D}/locks/${ym}`, on ? { by: Store.user.email || "admin", at: Date.now() } : null);
        delete LOCKS[ym]; toast(on ? "Month locked" : "Month unlocked"); loadMonth();
      } catch (e) { toast("Could not change the lock: " + e.message); }
    };
    if ($("m_lock")) $("m_lock").onclick = () => setLock(true);
    if ($("m_unlock")) $("m_unlock").onclick = () => setLock(false);
  }
  function renderMonthForm(r) {
    const C = CFG, u = U(); let h = "";
    if ((C.chgAreas || []).length) h += box("Changeovers", C.chgAreas.map((a) => `<div class="row2">${inp(idOf("chn", a.name), `${a.name} – number of changeovers`, gv(r.chg, a.name)?.n)}${txt(idOf("chr", a.name), "Remarks", gv(r.chg, a.name)?.remark)}</div>`).join("") + `<p class="note">Process-change hours come from the daily downtime automatically.</p>`, true);
    const man = (C.kpis || []).filter((k) => k.kind === "manual"), rejK = (C.kpis || []).some((k) => k.kind === "rejection");
    if (isFin()) h += box("Average fabric price", `<div class="grid">${inp("f_price", "Average fabric price this month (USD/yd)", has(r.price) ? r.price : C.lossPrice)}</div><p class="note">Used to value breakdown loss, changeover loss and rejection.</p>`, true);
    if (man.length || rejK) h += box("KPI results this month", `${rejK ? `<div class="row2">${inp("f_rejfin", "Finishing rejected (yds)", r.rejFin)}${inp("f_rejtot", "Total rejection, all departments (yds)", r.rejTotal)}</div><p class="note">Fabric rejection % = finishing rejected yds ÷ finishing production.</p>` : ""}<div class="grid">${man.map((k) => inp(idOf("kpi", k.name), `${k.name}${/^p/.test(k.fmt) ? " (fraction, 0.95 = 95%)" : ""}`, gv(r.kpi, k.name))).join("")}</div>`, true);
    if ((C.infoLabels || []).length) { const Dm = C.machines.filter((m) => /dye/i.test(m.group)).map((m) => m.name); h += box("Production info (dyeing)", C.infoLabels.map((l) => `<h3>${esc(l)}</h3><div class="grid">${Dm.map((m) => inp(idOf("inf", l, m), m, gv(r.info, l, m))).join("")}</div>`).join("")); }
    (C.wasteBlocks || []).forEach((bl) => { h += box(`Wastage – ${bl.title}`, bl.machines.map((m) => `<h3>${esc(m)}</h3><div class="grid">${[["used", bl.used], ["a", bl.a], ["b", bl.b]].map(([f, l]) => inp(idOf("w", bl.title, m, f), l, gv(r.waste, bl.title, m)?.[f])).join("")}</div>`).join("") + `<p class="note">Standard ≤ ${fmt(num(bl.std) * 100, 2)}% (change on Settings).</p>`); });
    (C.rejBlocks || []).forEach((bl) => { h += box(`Rejection – ${bl.title} (${u})`, bl.faults.map((f) => `<h3>${esc(f)}</h3><div class="grid">${bl.machines.map((m) => inp(idOf("rj", bl.title, f, m), m, gv(r.rej, bl.title, f, m))).join("")}</div>`).join("") + `<p class="note">Production comes from the daily entries. Standard ≤ ${fmt(num(bl.std) * 100, 2)}%.</p>`); });
    if (C.spares) {
      const list = (r.spares && r.spares.length ? r.spares : (C.spareItems || []).map((x) => ({ ...x, qty: null }))).concat([{}, {}, {}]);
      h += box(`Spare parts issued (${C.spareCurrency || "BDT"})`, `<div class="scroll"><table class="edit"><thead><tr><th>Item</th><th>Category</th><th>Unit</th><th>Qty</th><th>Unit price</th></tr></thead><tbody>${list.map((it, i) => `<tr><td><input id="sp_i${i}" value="${esc(it.item || "")}"></td><td><input id="sp_c${i}" value="${esc(it.cat || "")}"></td><td><input id="sp_u${i}" value="${esc(it.unit || "")}" size="4"></td><td><input id="sp_q${i}" inputmode="decimal" value="${has(it.qty) ? esc(it.qty) : ""}" size="6"></td><td><input id="sp_p${i}" inputmode="decimal" value="${has(it.price) ? esc(it.price) : ""}" size="7"></td></tr>`).join("")}</tbody></table></div><p class="note">Leave Qty empty for items not issued this month. Three empty rows are for new items.</p>`);
      h += `<input type="hidden" id="sp_n" value="${list.length}">`;
    }
    if ((C.chems || []).length) { const Dm = C.machines.filter((m) => /dye/i.test(m.group)).map((m) => m.name); h += box("Chemicals used this month (kg)", C.chems.map((ch) => `<h3>${esc(ch.name)}</h3><div class="grid">${Dm.map((m) => inp(idOf("ch", ch.name, m), m, gv(r.chem, ch.name, m))).join("")}</div>`).join("")); }
    const chs = r.challenges || [];
    h += box("Key challenges (last slide)", [0, 1].map((i) => `<h3>Challenge ${i + 1}</h3>${txt(`f_ch${i}`, "Title", chs[i]?.title)}${[0, 1, 2].map((k) => txt(`f_ch${i}_${k}`, `Point ${k + 1}`, chs[i]?.points?.[k])).join("")}`).join(""), false);
    $("mform").innerHTML = h; $("mmsg").textContent = "";
  }
  $("msave").onclick = async () => {
    const ym = $("mmonth").value, C = CFG; if (!ym) return;
    const rec = {};
    if ((C.chgAreas || []).length) { rec.chg = {}; C.chgAreas.forEach((a) => { const n = val(idOf("chn", a.name)), rm = $(idOf("chr", a.name)).value.trim(); if (ok(n) || rm) rec.chg[sk(a.name)] = { ...(ok(n) ? { n } : {}), ...(rm ? { remark: rm } : {}) }; }); }
    if ($("f_rejfin")) { const rf = val("f_rejfin"), rt = val("f_rejtot"); if (ok(rf)) rec.rejFin = rf; if (ok(rt)) rec.rejTotal = rt; }
    if ($("f_price")) { const x = val("f_price"); if (ok(x)) rec.price = x; }
    rec.kpi = {}; (C.kpis || []).filter((k) => k.kind === "manual").forEach((k) => { const x = val(idOf("kpi", k.name)); if (ok(x)) rec.kpi[sk(k.name)] = x; });
    if ((C.infoLabels || []).length) { rec.info = {}; const Dm = C.machines.filter((m) => /dye/i.test(m.group)).map((m) => m.name); C.infoLabels.forEach((l) => { const o = {}; Dm.forEach((m) => { const x = val(idOf("inf", l, m)); if (ok(x)) o[sk(m)] = x; }); if (Object.keys(o).length) rec.info[sk(l)] = o; }); }
    if ((C.wasteBlocks || []).length) { rec.waste = {}; C.wasteBlocks.forEach((bl) => { const o = {}; bl.machines.forEach((m) => { const e = {}; ["used", "a", "b"].forEach((f) => { const x = val(idOf("w", bl.title, m, f)); if (ok(x)) e[f] = x; }); if (Object.keys(e).length) o[sk(m)] = e; }); if (Object.keys(o).length) rec.waste[sk(bl.title)] = o; }); }
    if ((C.rejBlocks || []).length) { rec.rej = {}; C.rejBlocks.forEach((bl) => { const o = {}; bl.faults.forEach((f) => { const e = {}; bl.machines.forEach((m) => { const x = val(idOf("rj", bl.title, f, m)); if (ok(x)) e[sk(m)] = x; }); if (Object.keys(e).length) o[sk(f)] = e; }); if (Object.keys(o).length) rec.rej[sk(bl.title)] = o; }); }
    if (C.spares && $("sp_n")) { rec.spares = []; for (let i = 0; i < +$("sp_n").value; i++) { const it = $(`sp_i${i}`).value.trim(); if (!it) continue; const q = parseNum($(`sp_q${i}`).value), p = parseNum($(`sp_p${i}`).value); rec.spares.push({ item: it, cat: $(`sp_c${i}`).value.trim(), unit: $(`sp_u${i}`).value.trim(), ...(ok(q) ? { qty: q } : {}), ...(ok(p) ? { price: p } : {}) }); } }
    if ((C.chems || []).length) { rec.chem = {}; const Dm = C.machines.filter((m) => /dye/i.test(m.group)).map((m) => m.name); C.chems.forEach((ch) => { const o = {}; Dm.forEach((m) => { const x = val(idOf("ch", ch.name, m)); if (ok(x)) o[sk(m)] = x; }); if (Object.keys(o).length) rec.chem[sk(ch.name)] = o; }); }
    rec.challenges = [0, 1].map((i) => ({ title: $(`f_ch${i}`).value.trim(), points: [0, 1, 2].map((k) => $(`f_ch${i}_${k}`).value.trim()).filter(Boolean) })).filter((c) => c.title);
    Object.keys(rec).forEach((x) => { if (rec[x] && typeof rec[x] === "object" && !Object.keys(rec[x]).length) delete rec[x]; });
    if (await isLocked(ym)) { $("mmsg").textContent = "This month is locked."; return; }
    const ch = diffKeys(rec, monRec || {});
    if (!ch.length) { $("mmsg").textContent = "Nothing changed."; return; }
    const fo = flat(monRec || {}), fr = flat(rec);
    if (!(await modal(`Check ${ym} month items before saving`, `<p class="small"><span class="chg">${ch.length} box${ch.length > 1 ? "es" : ""} changed</span></p><table class="rev"><thead><tr><th>Item</th><th>Before</th><th>Now</th></tr></thead><tbody>${ch.slice(0, 80).map((k) => `<tr><td>${esc(niceKey(k))}</td><td>${esc(fo[k] ?? "–")}</td><td class="chg">${esc(fr[k] ?? "(cleared)")}</td></tr>`).join("")}</tbody></table>`, [{ label: "Back to edit", value: false }, { label: "Confirm and save", value: true, primary: true }]))) return;
    rec.by = Store.user.email || "user"; rec.at = Date.now();
    try { await Store.set(`${D}/months/${ym}`, rec); try { await Store.set(`${D}/log/${ym}/${rec.at}`, { by: rec.by, at: rec.at, changes: ch.slice(0, 60), prev: monRec && Object.keys(monRec).length ? monRec : null }); } catch { /* best effort */ } monRec = rec; toast("Month items saved"); } catch (e) { $("mmsg").textContent = /permission/i.test(e.message) ? "You don't have permission to enter data for this department." : "Could not save: " + e.message; }
  };

  // ---------------- PAST MONTHS (history, administrator) ----------------
  $("hmonth").onchange = loadHist;
  async function loadHist() {
    const ym = $("hmonth").value; if (!ym || !CFG) return;
    const C = CFG, u = U(), r = (await Store.get(`${D}/history/${ym}`)) || {};
    const daysThere = Object.keys(await Store.range(`${D}/days`, `${ym}-01`, `${ym}-31`)).length;
    let h = daysThere ? `<div class="card warnbox">${daysThere} days of ${ym} are entered daily, so the report uses those and ignores this page for that month.</div>` : "";
    h += box("Production per machine", `<div class="grid">${M().map((m) => inp(idOf("hp", m), `${m} (${u})`, gv(r.prod, m))).join("")}</div>`, true);
    h += box("Downtime by cause – department total (h)", `<div class="grid">${C.cats.map((c) => inp(idOf("hc", c), c, gv(r.cats, c))).join("")}</div>`, true);
    if ((C.processes || []).length) h += box("Processing production (yds, as counted)", `<div class="grid">${C.processes.map((p) => inp(idOf("hpp", p.name), p.name, gv(r.proc, p.name))).join("")}</div>`);
    if ((C.chemAreas || []).length) {
      h += box("Chemicals", `<div class="grid">${inp("h_chemkg", "Total chemicals (kg)", r.chemKg)}</div>`);
      h += box("Processing chemical cost (USD) and yards", C.chemAreas.filter((a) => !/stenter/i.test(a.name)).map((a) => `<h3>${esc(a.name)}</h3><div class="row2">${inp(idOf("hpc", a.name), "Chemical cost (USD)", gv(r.procCost, a.name)?.cost)}${inp(idOf("hpy", a.name), "Yards processed", gv(r.procCost, a.name)?.yds)}</div>`).join(""));
      h += box("Rejection and fabric price", `<div class="grid">${inp("h_rejfin", "Finishing rejected (yds)", r.rejFin)}${inp("h_rejpct", "or rejection % (fraction, 0.0096 = 0.96%)", r.rejPct)}${inp("h_price", "Average fabric price (USD/yd)", r.price)}</div>`);
    }
    if ((C.chems || []).length) { const heads = C.chemHeads || []; h += box("Chemicals (kg)", `<div class="grid">${heads.map((hd) => inp(idOf("hch", hd), hd, gv(r.chemHeads, hd))).join("")}</div>`); }
    if ((C.wasteBlocks || []).length) h += box("Wastage % (fraction, 0.004 = 0.4%)", `<div class="grid">${C.wasteBlocks.map((bl) => inp(idOf("hw", bl.title), bl.title, gv(r.waste, bl.title))).join("")}</div>`);
    if ((C.rejBlocks || []).length) h += box("Rejection % (fraction, 0.009 = 0.9%)", `<div class="grid">${C.rejBlocks.map((bl) => inp(idOf("hr", bl.title), bl.title, gv(r.rej, bl.title))).join("")}</div>`);
    if (C.spares) h += box("Spare parts", `<div class="grid">${inp("h_spares", `Spare parts cost (${C.spareCurrency || "BDT"})`, r.spares)}</div>`);
    $("hform").innerHTML = h; $("hmsg").textContent = "";
  }
  $("hsave").onclick = async () => {
    const ym = $("hmonth").value, C = CFG; if (!ym) return;
    const rec = { prod: {}, cats: {} }, put = (o, k, x) => { if (ok(x)) o[sk(k)] = x; };
    M().forEach((m) => put(rec.prod, m, val(idOf("hp", m)))); C.cats.forEach((c) => put(rec.cats, c, val(idOf("hc", c))));
    if ((C.processes || []).length) { rec.proc = {}; C.processes.forEach((p) => put(rec.proc, p.name, val(idOf("hpp", p.name)))); }
    if ($("h_chemkg") && ok(val("h_chemkg"))) rec.chemKg = val("h_chemkg");
    if ($("h_rejfin")) { const a1 = val("h_rejfin"), a2 = val("h_rejpct"), a3 = val("h_price"); if (ok(a1)) rec.rejFin = a1; if (ok(a2)) rec.rejPct = a2; if (ok(a3)) rec.price = a3; rec.procCost = {}; C.chemAreas.filter((a) => !/stenter/i.test(a.name)).forEach((a) => { const c1 = val(idOf("hpc", a.name)), y1 = val(idOf("hpy", a.name)); if (ok(c1) || ok(y1)) rec.procCost[sk(a.name)] = { ...(ok(c1) ? { cost: c1 } : {}), ...(ok(y1) ? { yds: y1 } : {}) }; }); }
    if ((C.chems || []).length) { rec.chemHeads = {}; (C.chemHeads || []).forEach((hd) => put(rec.chemHeads, hd, val(idOf("hch", hd)))); }
    if ((C.wasteBlocks || []).length) { rec.waste = {}; C.wasteBlocks.forEach((bl) => put(rec.waste, bl.title, val(idOf("hw", bl.title)))); }
    if ((C.rejBlocks || []).length) { rec.rej = {}; C.rejBlocks.forEach((bl) => put(rec.rej, bl.title, val(idOf("hr", bl.title)))); }
    if ($("h_spares") && ok(val("h_spares"))) rec.spares = val("h_spares");
    Object.keys(rec).forEach((x) => { if (rec[x] && typeof rec[x] === "object" && !Object.keys(rec[x]).length) delete rec[x]; });
    try { await Store.set(`${D}/history/${ym}`, Object.keys(rec).length ? rec : null); toast("Saved " + ym); } catch (e) { $("hmsg").textContent = /permission/i.test(e.message) ? "Only the administrator can change past months." : "Could not save: " + e.message; }
  };

  // ---------------- REPORT ----------------
  async function loadAll() {
    const [config, history, months, days] = await Promise.all([Store.get(D + "/config"), Store.get(D + "/history"), Store.get(D + "/months"), Store.get(D + "/days")]);
    config.kind = config.kind || (D === "fin" ? "fin" : "std");
    return { config, history: history || {}, months: months || {}, days: days || {} };
  }
  async function dataUrl(name) { try { const r = await fetch(name); if (!r.ok) return null; const b = await r.blob(); return await new Promise((res) => { const fr = new FileReader(); fr.onload = () => res(String(fr.result).replace(/^data:/, "")); fr.readAsDataURL(b); }); } catch { return null; } }
  async function fetchBytes(u) { try { const r = await fetch(u); return r.ok ? new Uint8Array(await r.arrayBuffer()) : null; } catch { return null; } }
  function download(data, name, type) { const a = document.createElement("a"); a.href = URL.createObjectURL(new Blob([data], { type })); a.download = name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000); }
  async function prepare() {
    const ym = $("rmonth").value; if (!ym) throw new Error("Pick a month.");
    const [y, m] = ym.split("-").map(Number);
    $("rmsg").textContent = "Reading data…"; $("rwarn").innerHTML = ""; $("rsum").innerHTML = "";
    const state = await loadAll(); CFG = state.config;
    const book = FB.makeBook(state, y, m - 1);
    const { d, warn } = CORE.extract(book);
    const u = U();
    $("rsum").innerHTML = d.kind === "dw"
      ? `<div class="kv"><div>Warping<b>${fmt(d.oct.w)} ${u}</b></div><div>Dyeing<b>${fmt(d.oct.d)} ${u}</b></div><div>Downtime<b>${fmt(d.oct.dtAll, 1)} h</b></div><div>Days entered<b>${d.daily.length} of ${d.days}</b></div></div>`
      : `<div class="kv"><div>Production<b>${fmt(d.oct.total)} ${u}</b></div><div>Target<b>${fmt(d.oct.target_total)} ${u}</b></div><div>Achievement<b>${fmt((d.oct.total / d.oct.target_total) * 100, 1)}%</b></div><div>Downtime<b>${fmt(d.oct.dt_total, 1)} h</b></div><div>Days entered<b>${d.daily.length} of ${d.days}</b></div></div>`;
    $("rwarn").innerHTML = warn.map((w) => `<li>${esc(w)}</li>`).join("");
    return { book, d, y, m };
  }
  $("rppt").onclick = async () => {
    $("rppt").disabled = true;
    try {
      const { d } = await prepare(); $("rmsg").textContent = "Building the PowerPoint…";
      const ph = { finishing: await dataUrl("img/finishing.jpg"), dw: await dataUrl("img/dw.jpg"), weaving: await dataUrl("img/weaving.jpg"), default: await dataUrl("img/default.jpg") };
      const { pres, fileName } = CORE.buildDeck(d, window.PptxGenJS, ph);
      let out = await pres.write({ outputType: "uint8array" });
      if (isFin()) { $("rmsg").textContent = "Arranging the slides…"; out = await CORE.arrangeDeck(out, window.JSZip, CORE.FIN_PLAN); }
      if (isFin()) {
        $("rmsg").textContent = "Adding the title-slide video…";
        const [vid, pos] = await Promise.all([fetchBytes("img/cover.mp4"), fetchBytes("img/cover_poster.jpeg")]);
        if (vid && pos) out = await FB.addCoverVideo(out, vid, pos, window.JSZip);
      }
      download(out, fileName, "application/vnd.openxmlformats-officedocument.presentationml.presentation"); $("rmsg").textContent = "Downloaded " + fileName;
    } catch (e) { $("rmsg").textContent = "⚠ " + e.message; console.error(e); }
    $("rppt").disabled = false;
  };
  $("rxls").onclick = async () => {
    $("rxls").disabled = true;
    try {
      const { book, y, m } = await prepare();
      const data = await FB.toXlsx(book, window.JSZip, FB.SHEET_ORDER);
      const name = `${(CFG.dept || "Dept").replace(/[^A-Za-z]+/g, "_")}_Data_${FB.MSHORT[m - 1].toUpperCase()}-${String(y).slice(2)}.xlsx`;
      download(data, name, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"); $("rmsg").textContent = "Downloaded " + name + " (can also be dropped on the Report Builder page).";
    } catch (e) { $("rmsg").textContent = "⚠ " + e.message; console.error(e); }
    $("rxls").disabled = false;
  };

  // ---------------- SETTINGS ----------------
  function renderSettings() {
    let h = "";
    if (!CFG) {
      h += `<div class="card"><h2>${esc(DEPTS[D].label)} is not set up yet</h2>${IS_ADMIN ? `<p>Create it with the standard machines, downtime causes, KPIs and lists. Everything can be changed afterwards.</p><button class="primary" id="s_create">Create ${esc(DEPTS[D].label)}</button>` : "<p>Ask the administrator to create it.</p>"}</div>`;
    } else {
      const C = CFG, u = U();
      h += box("General", `${txt("s_prep", "Prepared by (title slide)", C.preparedBy)}${txt("s_company", "Company", C.company)}${txt("s_note", "Slide footer note", C.note)}`, true);
      const tLabel = isDW() ? `Daily target (${u})` : C.targetMonthly === false ? `Daily target (${u})` : `Monthly target (${u})`;
      h += box("Machines and targets", `${C.machines.map((m, i) => `<div class="row2">${txt(`s_mn${i}`, `Machine ${i + 1} name`, m.name)}${inp(`s_mt${i}`, tLabel, m.target)}${isDW() ? `<label>Group<select id="s_mg${i}"><option${/warp/i.test(m.group) ? " selected" : ""}>Warping</option><option${/dye/i.test(m.group) ? " selected" : ""}>Dyeing</option></select></label>${inp(`s_ms${i}`, `Standard speed (${u}/min)`, m.speed)}` : ""}</div>`).join("")}${!isFin() && !isDW() ? `<label>Target is given<select id="s_tm"><option value="day"${C.targetMonthly === false ? " selected" : ""}>per day (× days in month)</option><option value="month"${C.targetMonthly !== false ? " selected" : ""}>per month (fixed)</option></select></label>` : ""}<p class="note">Renaming a machine keeps its past entries only if you rename it before entering data. Ask Claude to add or remove machines.</p>`, true);
      if (isFin()) h += box("Loss valuation", `<div class="grid">${inp("s_rf", "Hourly production – finishing machines (yds/h)", C.lossRateFin)}${inp("s_rd", "Hourly production – Desize machine (yds/h)", C.lossRateDesize)}${inp("s_lp", "Default fabric price (USD/yd)", C.lossPrice)}</div><p class="note">The Month page can override the price each month.</p>`);
      if ((C.chgAreas || []).length) h += box("Changeover standards (minutes)", `<div class="grid">${C.chgAreas.map((a) => inp(idOf("s_cs", a.name), a.name, a.std)).join("")}</div>`);
      h += box("KPI standards", (C.kpis || []).map((k) => `<div class="row2"><label>${esc(k.name)} – rule<select id="${idOf("s_kr", k.name)}"><option${k.rule === "≥" ? " selected" : ""}>≥</option><option${k.rule === "≤" ? " selected" : ""}>≤</option></select></label>${k.std === null && k.kind === "auto" ? `<p class="note">Standard = machine targets</p>` : k.std === null ? `<p class="note">Standard = machine standard speed</p>` : inp(idOf("s_ks", k.name), `Standard${/^p/.test(k.fmt) ? " (fraction, 0.95 = 95%)" : ""}`, k.std)}</div>`).join(""));
      if ((C.wasteBlocks || []).length || (C.rejBlocks || []).length) h += box("Wastage and rejection standards (fraction, 0.005 = 0.5%)", `<div class="grid">${(C.wasteBlocks || []).map((bl) => inp(idOf("s_wb", bl.title), bl.title, bl.std)).join("")}${(C.rejBlocks || []).map((bl) => inp(idOf("s_rb", bl.title), bl.title, bl.std)).join("")}</div>`);
      if ((C.chems || []).length) h += box(`Chemical standards (kg per 1000 ${u})`, `<div class="grid">${C.chems.map((ch) => inp(idOf("s_dc", ch.name), ch.name, ch.std)).join("")}</div>`);
      if (C.spares) h += box(`Spare parts list and prices (${C.spareCurrency || "BDT"})`, `<div class="grid">${(C.spareItems || []).map((it, i) => inp(`s_sp${i}`, `${it.item} (${it.unit})`, it.price)).join("")}</div><p class="note">This list pre-fills the Month page each month.</p>`);
      if ((C.chemAreas || []).length) {
        const allChems = [...new Set(C.chemAreas.flatMap((a) => a.chems))];
        h += box("Chemical prices (USD per kg)", `<div class="grid">${allChems.map((ch) => inp(idOf("s_pr", ch), ch, gv(C.prices, ch))).join("")}</div>`);
        h += box("Chemical cost standard per process (USD per yd)", `<div class="grid">${C.chemAreas.map((a) => inp(idOf("s_su", a.name), a.name, gv(C.stdUsd, a.name))).join("")}</div>`);
        h += box("Chemical standard per process (g per yd of that process)", C.chemAreas.map((a) => { const gs = [...new Set(a.chems.map((ch) => (C.chemGroups || {})[sk(ch)] || ch))]; return `<h3>${esc(a.name)}</h3><div class="grid">${gs.map((gn) => inp(idOf("s_sp", a.name, gn), gn, gv(C.stdProc, a.name, gn))).join("")}</div>`; }).join(""));
        h += box("Chemical standard, whole department (kg per finished yd)", `<div class="grid">${(C.chemSummary || []).map((s) => inp(idOf("s_cd", s.name), s.name, s.std)).join("")}</div>`);
      }
      if ((C.processes || []).length) h += box("Processing count factor", `<div class="grid">${C.processes.map((p) => inp(idOf("s_pf", p.name), `${p.name} ×`, p.factor || 1)).join("")}</div><p class="note">RFD is 2 because each RFD lot runs twice.</p>`);
    }
    if (IS_ADMIN && CFG) h += `<div class="card"><h2>Backup</h2><p class="muted">Download everything for ${esc(DEPTS[D].label)} (settings, every day, month items, history) as one file. Keep a copy each month; it can be imported back into Firebase if needed.</p><button id="s_backup">Download backup</button></div>`;
    if (IS_ADMIN) h += `<div class="card"><h2>Users and departments</h2><p class="muted">Tick the departments each person may enter data for. Everyone signed in can view and download reports. Add the person in Firebase › Authentication first.</p><div id="s_roles">Loading…</div><div class="row2">${txt("s_newemail", "Add a person (email)", "", "name@salektextile.com")}<div></div></div><button class="small" id="s_addrole">Add person</button></div>`;
    $("sform").innerHTML = h; $("smsg").textContent = ""; $("ssave").hidden = !CFG;
    if ($("s_create")) $("s_create").onclick = createDept;
    if (IS_ADMIN) renderRoles();
    if ($("s_backup")) $("s_backup").onclick = async () => { const all = await Store.get(D); const name = `${D}_backup_${todayKey()}.json`; download(JSON.stringify({ [D]: all }, null, 1), name, "application/json"); toast("Backup downloaded"); };
  }
  async function createDept() {
    const cfg = JSON.parse(JSON.stringify(DEPTS[D].config));
    try { await Store.set(`${D}/config`, cfg); toast(`${DEPTS[D].label} created`); await refreshDepts(); await switchDept(D); showTab("settings"); }
    catch (e) { $("smsg").textContent = "Could not create: " + e.message; }
  }
  async function renderRoles() {
    const all = (await Store.get("roles")) || {};
    const keys = Object.keys(DEPTS);
    $("s_roles").innerHTML = Object.keys(all).length ? `<div class="scroll"><table><thead><tr><th>Email</th>${keys.map((k) => `<th>${esc(DEPTS[k].label)}</th>`).join("")}</tr></thead><tbody>${Object.entries(all).map(([ek, r]) => `<tr><td>${esc(ek.replace(/,/g, "."))}</td>${keys.map((k) => `<td><input type="checkbox" data-ek="${esc(ek)}" data-d="${k}"${r && r[k] ? " checked" : ""}></td>`).join("")}</tr>`).join("")}</tbody></table></div>` : '<p class="muted">Nobody added yet.</p>';
    $("s_roles").querySelectorAll("input[type=checkbox]").forEach((cb) => (cb.onchange = async () => { try { await Store.set(`roles/${cb.dataset.ek}/${cb.dataset.d}`, cb.checked ? true : null); toast("Access updated"); } catch (e) { toast("Could not change: " + e.message); cb.checked = !cb.checked; } }));
    $("s_addrole").onclick = async () => { const e = $("s_newemail").value.trim(); if (!/@/.test(e)) return; try { await Store.set(`roles/${emailKey(e)}/${D}`, true); $("s_newemail").value = ""; renderRoles(); } catch (er) { toast("Could not add: " + er.message); } };
  }
  $("ssave").onclick = async () => {
    const C = JSON.parse(JSON.stringify(CFG));
    C.company = $("s_company").value.trim(); C.note = $("s_note").value.trim(); C.preparedBy = $("s_prep").value.trim();
    const ren = {};
    C.machines.forEach((m, i) => {
      const nn = $(`s_mn${i}`).value.trim(); if (nn && nn !== m.name) { ren[m.name] = nn; m.name = nn; }
      const t = val(`s_mt${i}`); if (ok(t)) m.target = t;
      if ($(`s_mg${i}`)) m.group = $(`s_mg${i}`).value; if ($(`s_ms${i}`)) { const s2 = val(`s_ms${i}`); if (ok(s2)) m.speed = s2; }
    });
    if (Object.keys(ren).length) {
      const rn = (x) => ren[x] || x;
      (C.wasteBlocks || []).forEach((bl) => (bl.machines = bl.machines.map(rn))); (C.rejBlocks || []).forEach((bl) => (bl.machines = bl.machines.map(rn)));
      (C.kpis || []).forEach((k) => { Object.entries(ren).forEach(([o, n2]) => (k.name = k.name.replace(`– ${o} (`, `– ${n2} (`))); });
    }
    if ($("s_rf")) { const a1 = val("s_rf"), a2 = val("s_rd"), a3 = val("s_lp"); if (ok(a1)) C.lossRateFin = a1; if (ok(a2)) C.lossRateDesize = a2; if (ok(a3)) C.lossPrice = a3; }
    if ($("s_tm")) C.targetMonthly = $("s_tm").value === "month";
    (C.chgAreas || []).forEach((a) => { const x = val(idOf("s_cs", a.name)); a.std = ok(x) ? x : 0; });
    (C.kpis || []).forEach((k) => { const sel = $(idOf("s_kr", k.name)); if (sel) k.rule = sel.value; const el = $(idOf("s_ks", k.name)); if (el) { const x = parseNum(el.value); if (ok(x)) k.std = x; } });
    (C.wasteBlocks || []).forEach((bl) => { const x = val(idOf("s_wb", bl.title)); if (ok(x)) bl.std = x; });
    (C.rejBlocks || []).forEach((bl) => { const x = val(idOf("s_rb", bl.title)); if (ok(x)) bl.std = x; });
    (C.chems || []).forEach((ch) => { const x = val(idOf("s_dc", ch.name)); if (ok(x)) ch.std = x; });
    (C.spareItems || []).forEach((it, i) => { const x = val(`s_sp${i}`); if (ok(x)) it.price = x; });
    if ((C.chemAreas || []).length) {
      C.prices = {}; [...new Set(C.chemAreas.flatMap((a) => a.chems))].forEach((ch) => { const x = val(idOf("s_pr", ch)); if (ok(x) && x) C.prices[sk(ch)] = x; });
      C.stdUsd = {}; C.chemAreas.forEach((a) => { const x = val(idOf("s_su", a.name)); if (ok(x) && x) C.stdUsd[sk(a.name)] = x; });
      C.stdProc = {}; C.chemAreas.forEach((a) => { [...new Set(a.chems.map((ch) => (C.chemGroups || {})[sk(ch)] || ch))].forEach((gn) => { const x = val(idOf("s_sp", a.name, gn)); if (ok(x) && x) (C.stdProc[sk(a.name)] = C.stdProc[sk(a.name)] || {})[sk(gn)] = x; }); });
      (C.chemSummary || []).forEach((s) => { const x = val(idOf("s_cd", s.name)); s.std = ok(x) ? x : 0; });
    }
    (C.processes || []).forEach((p) => { const x = val(idOf("s_pf", p.name)); p.factor = ok(x) && x > 0 ? x : 1; });
    try { await Store.set(`${D}/config`, C); CFG = C; $("company").textContent = `${C.dept || DEPTS[D].label} · ${C.company || ""}`; toast("Settings saved"); $("smsg").textContent = ""; renderSettings(); }
    catch (e) { $("smsg").textContent = /permission/i.test(e.message) ? "Only the administrator can change settings." : "Could not save: " + e.message; }
  };

  boot();
})();
