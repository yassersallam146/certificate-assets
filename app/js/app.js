/* Eagle Generator – web app (phones first) */
import { getBackend } from "./backend.js?v=21";
import * as D from "./data.js?v=21";
import * as E from "./engine.js?v=21";
import { APP_VERSION, VERIFY_URL } from "./config.js?v=21";
import { drawPdf } from "./pdfdraw.js?v=21";
import { initI18n, langSwitch, bindLangSwitch } from "./i18n.js?v=21";
initI18n();

const $ = s => document.querySelector(s);
const view = $("#view");
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const today = () => new Date(Date.now() - new Date().getTimezoneOffset() * 60000).toISOString().slice(0, 10);

let B, me = null, prof = null, L = null, lastFiles = [];

/* ── small UI helpers ─────────────────────────────────────────────────── */
function toast(msg, err = false) {
  const t = $("#toast"); t.textContent = msg; t.className = err ? "err" : ""; t.hidden = false;
  clearTimeout(toast._t); toast._t = setTimeout(() => (t.hidden = true), err ? 5000 : 2600);
}
function busy(on, text = "Working…") { $("#busy").hidden = !on; $("#busy-text").textContent = text; }
function header(title, back) {
  $("#title").textContent = title;
  $("#back").hidden = !back; $("#back").onclick = back || null;
  $("#me").hidden = !me; $("#me").onclick = () => go("profile");
}
function bar(html) {
  document.querySelector(".bar")?.remove();
  if (!html) return;
  const b = document.createElement("div"); b.className = "bar"; b.innerHTML = `<div class="inner">${html}</div>`;
  document.body.appendChild(b); return b;
}
function chips(el, values, current, onPick) {
  el.innerHTML = values.map(v => `<button type="button" class="chip ${String(v) === String(current) ? "on" : ""}" data-v="${esc(v)}">${esc(v)}</button>`).join("");
  el.onclick = e => { const b = e.target.closest(".chip"); if (!b) return;
    el.querySelectorAll(".chip").forEach(c => c.classList.toggle("on", c === b)); onPick(b.dataset.v); };
}
const steps = (n, total) => `<div class="steps">${Array.from({ length: total }, (_, i) => `<i class="${i < n ? "on" : ""}"></i>`).join("")}</div>`;
const label = e => e.name || e.id;
const roleOf = () => prof.role === "admin" ? "admin" : prof.role === "manager" ? "manager" : "user";
const ROLE_NAME = { admin: "Admin", manager: "Manager", user: "User" };

/* ready message that goes with the file (WhatsApp / e-mail text) */
function messageFor(r, count = 1) {
  const sign = `\n\nBest regards,\n${prof.name || ""}${prof.phone ? "\n" + prof.phone : ""}\nDEKA – AME`;
  const qno = `${prof.empCode || r.empCode || ""}#${r.serial}#`;
  if (r.kind === "quotation")
    return `Dear ${r.account},\n\nPlease find attached our quotation No. ${qno} for the ${r.deviceLabel}.\nWe are happy to answer any questions.${sign}`;
  if (r.kind === "package")
    return `Dear ${r.account},\n\nPlease find attached our package quotation No. ${qno} for: ${r.deviceLabel}.\nWe are happy to answer any questions.${sign}`;
  if (r.kind === "certificate")
    return count > 1
      ? `Dear Doctors,\n\nCongratulations on completing the ${r.deviceLabel} training. Please find attached your training certificates.${sign}`
      : `Dear ${r.trainee},\n\nCongratulations on completing the ${r.deviceLabel} training. Please find attached your training certificate (No. ${r.serial}).${sign}`;
  return "";
}

async function share(files, title, text = "") {
  try {
    if (navigator.canShare && navigator.canShare({ files })) {
      await navigator.share(text ? { files, title, text } : { files, title }); return;
    }
  } catch (e) { if (e.name === "AbortError") return; }
  files.forEach(download);
  if (text) { try { await navigator.clipboard.writeText(text); toast("Files saved · message copied – paste it in WhatsApp or e-mail"); } catch {} }
}
function download(file) {
  const a = document.createElement("a"); a.href = URL.createObjectURL(file); a.download = file.name;
  document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000);
}
const DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const PDF = "application/pdf";
const plain = map => Object.fromEntries(Object.entries(map).map(([k, v]) => [k.replace(/[{}]/g, ""), v]));
const pdfName = n => n.replace(/\.docx$/i, ".pdf");
async function libsReady() {           // pdf-lib / fontkit are loaded with "defer"
  for (let i = 0; i < 50 && !(window.PDFLib && window.fontkit); i++) await new Promise(r => setTimeout(r, 100));
  return !!(window.PDFLib && window.fontkit);
}
/* result of every build: { word: File, pdf: File | null } */

/* ── routing ──────────────────────────────────────────────────────────── */
const screens = {};
function go(name, ...args) { bar(null); view.onclick = null; window.scrollTo(0, 0); screens[name](...args); history.replaceState(null, "", "#" + name); }

/* ═════════════════════════ LOGIN ═════════════════════════ */
screens.login = () => {
  header("DEKA Eagle Generator");
  view.innerHTML = `${langSwitch()}<div class="login">
    <img src="img/logo.webp" alt="DEKA" onerror="this.src='${D.logoUrl}'">
    <div class="card">
      <label for="em">E-mail</label><input id="em" type="email" autocomplete="username" inputmode="email" placeholder="name@company.com">
      <label for="pw">Password</label><input id="pw" type="password" autocomplete="current-password">
      <div style="height:14px"></div>
      <button class="btn" id="go" style="width:100%">Sign in</button>
      <p class="small center" style="padding:12px 0 0"><a href="#" id="forgot">Forgot password?</a></p>
    </div>
    <p class="small muted center" style="padding:6px 0">No account? Ask the admin to create one.<br>Version 17.0 Pro · Developed by Dr. Yasser Sallam – AME${B.demo ? " · DEMO" : ""}</p>
  </div>`;
  const doLogin = async () => {
    const em = $("#em").value.trim(), pw = $("#pw").value;
    if (!em || !pw) return toast("Enter your e-mail and password.", true);
    busy(true, "Signing in…");
    try { await B.signIn(em, pw); } catch (e) { busy(false); toast(e.message, true); }
  };
  bindLangSwitch(view);
  $("#go").onclick = doLogin; $("#pw").onkeydown = e => { if (e.key === "Enter") doLogin(); };
  $("#forgot").onclick = async e => {
    e.preventDefault(); const em = $("#em").value.trim();
    if (!em) return toast("Type your e-mail first, then press Forgot password.", true);
    try { await B.resetPassword(em); toast("A reset link was sent to " + em); } catch (er) { toast(er.message, true); }
  };
};

/* ═════════════════════════ HOME ═════════════════════════ */
screens.home = () => {
  header("DEKA Eagle Generator");
  const admin = prof.role === "admin", manager = prof.role === "manager", seeAll = admin || manager;
  view.innerHTML = `
    <img class="home-logo" src="img/logo.webp" alt="DEKA" onerror="this.remove()">
    <div class="hello">Hello, <b>${esc(prof.name || me.email)}</b>${prof.empCode ? ` <span class="pill">${esc(prof.empCode)}</span>` : ""}</div>
    ${!prof.empCode || !prof.phone ? `<div class="note">Please complete your profile (Emp Code, phone) – they are printed on quotations. <a href="#" id="fix">Open profile</a></div>` : ""}
    <div class="tiles" style="margin-top:12px">
      <button class="tile t1" data-go="quote"><span class="ico">📄</span><b>Quotation</b><span>One device</span></button>
      <button class="tile t2" data-go="pkg"><span class="ico">📦</span><b>Package</b><span>Several devices</span></button>
      <button class="tile t3" data-go="cert"><span class="ico">🎓</span><b>Certificates</b><span>Training</span></button>
      <button class="tile t4" data-go="history"><span class="ico">🕘</span><b>${seeAll ? "History" : "My quotations"}</b><span>${seeAll ? "All employees" : "Last 6 months"}</span></button>
      <button class="tile t5 wide" data-go="forecast"><span class="ico">📈</span><b>Forecast</b><span>My expected sales</span></button>
    </div>
    ${manager ? `<h2>Manager</h2>
      <button class="list-btn" data-go="team"><span class="ico">📊</span><span><b>Team forecast</b><small>All employees · charts · Excel</small></span></button>` : ""}
    ${admin ? `<h2>Admin</h2>
      <button class="list-btn" data-go="users"><span class="ico">👥</span><span><b>Users</b><small>Add employees, block, reset passwords</small></span></button>` : ""}
    <p class="small muted center" style="padding:18px 0">Developed By Dr. Yasser Sallam - AME<br>Version 17.0 Pro</p>`;
  view.querySelectorAll("[data-go]").forEach(b => (b.onclick = () => go(b.dataset.go)));
  $("#fix") && ($("#fix").onclick = e => { e.preventDefault(); go("profile"); });
};

/* ═════════════════════════ QUOTATION ═════════════════════════ */
function deviceGrid(list, selected, onPick) {
  const wrap = document.createElement("div");
  wrap.innerHTML = `<input class="search" placeholder="Search device…" type="search"><div class="devices"></div>`;
  const grid = wrap.querySelector(".devices"), search = wrap.querySelector("input");
  const draw = () => {
    const q = search.value.toLowerCase();
    grid.innerHTML = list.filter(e => label(e).toLowerCase().includes(q))
      .map(e => `<button class="dev ${e.id === selected ? "on" : ""}" data-id="${esc(e.id)}">${esc(label(e))}</button>`).join("")
      || `<div class="muted small">No device found.</div>`;
  };
  grid.onclick = ev => { const b = ev.target.closest(".dev"); if (!b) return; selected = b.dataset.id; draw(); onPick(selected); };
  search.oninput = draw; draw(); return wrap;
}

function termsFields(st) {
  return `
  <label>Client / clinic name</label><input id="acc" value="${esc(st.account)}" placeholder="e.g. مجمع العالم الطبي">
  <div class="row"><div><label>City</label><input id="city" value="${esc(st.city)}"></div>
    <div><label>Date</label><input id="date" type="date" value="${esc(st.date)}"></div></div>
  <label>Down payment %</label><div class="chips" id="dp"></div>
  <input id="dpOther" class="other" inputmode="decimal" placeholder="Type the down payment %, e.g. 35" hidden>
  <label>Installments (months)</label><div class="chips" id="ins"></div>
  <input id="insOther" class="other" inputmode="numeric" placeholder="Type the number of months, e.g. 9" hidden>
  <label>Notes (optional)</label><textarea id="notes" rows="3" style="min-height:80px">${esc(st.notes)}</textarea>`;
}
/* ready-made choices + "Other" that opens a box to type any value */
function chipsOther(el, input, values, st, key) {
  const custom = !values.includes(String(st[key]));
  chips(el, [...values, "Other"], custom ? "Other" : st[key], v => {
    if (v === "Other") { input.hidden = false; input.focus(); st[key] = input.value.trim(); }
    else { input.hidden = true; st[key] = v; }
  });
  if (custom) { input.hidden = false; input.value = st[key]; }
  input.addEventListener("input", () => { st[key] = input.value.trim(); });
}
function checkTerms(st) {
  const dp = Number(String(st.dp).replace(/[%\s]/g, "").replace(",", "."));
  if (st.dp === "" || !Number.isFinite(dp) || dp < 0 || dp > 100) return "Down payment must be a number from 0 to 100.";
  const ins = Number(String(st.ins).trim());
  if (st.ins === "" || !Number.isInteger(ins) || ins < 0 || ins > 120) return "Installments must be whole months (0 to 120).";
  st.dp = String(dp); st.ins = String(ins);
  return "";
}
function bindTerms(st) {
  chipsOther($("#dp"), $("#dpOther"), ["0", "10", "20", "30", "40", "50"], st, "dp");
  chipsOther($("#ins"), $("#insOther"), ["0", "6", "12", "15", "18", "24"], st, "ins");
  const keep = () => { st.account = $("#acc").value.trim(); st.city = $("#city").value.trim(); st.date = $("#date").value; st.notes = $("#notes").value.trim(); };
  ["#acc", "#city", "#date", "#notes"].forEach(s => $(s).addEventListener("input", keep));
  return keep;
}

screens.quote = (st = { step: 1, device: null, account: "", city: "", date: today(), price: "", qty: "1", dp: "20", ins: "12", notes: "" }) => {
  const back = () => (st.step > 1 ? (st.step--, screens.quote(st)) : go("home"));
  header("New quotation", back);
  if (st.step === 1) {
    view.innerHTML = `${steps(1, 3)}<h2>Choose the device</h2>`;
    view.appendChild(deviceGrid(L.quot, st.device, id => { st.device = id; $("#next").disabled = false; }));
    bar(`<button class="btn" id="next" ${st.device ? "" : "disabled"}>Next</button>`).querySelector("#next").onclick = () => { st.step = 2; screens.quote(st); };
  } else if (st.step === 2) {
    const dev = L.quot.find(e => e.id === st.device);
    view.innerHTML = `${steps(2, 3)}<h2>${esc(label(dev))}</h2>
      <div class="row"><div><label>Unit price (SAR)</label><input id="price" inputmode="decimal" value="${esc(st.price)}" placeholder="250,000"></div>
      <div><label>Qty</label><input id="qty" inputmode="numeric" value="${esc(st.qty)}"></div></div>
      ${termsFields(st)}`;
    const keep = bindTerms(st);
    bar(`<button class="btn" id="next">Review</button>`).querySelector("#next").onclick = () => {
      keep(); st.price = $("#price").value.trim(); st.qty = $("#qty").value.trim();
      try { if (E.parseAmount(st.price) <= 0) throw new Error("Enter the price."); E.parseQty(st.qty); }
      catch (e) { return toast(e.message, true); }
      if (!st.account) return toast("Enter the client name.", true);
      const bad = checkTerms(st); if (bad) return toast(bad, true);
      st.step = 3; screens.quote(st);
    };
  } else {
    const dev = L.quot.find(e => e.id === st.device);
    const price = E.parseAmount(st.price), qty = E.parseQty(st.qty), total = price * qty;
    view.innerHTML = `${steps(3, 3)}<h2>Check and create</h2>
      <div class="card"><dl class="sum">
        <dt>Device</dt><dd>${esc(label(dev))}</dd><dt>Client</dt><dd>${esc(st.account)}</dd><dt>City</dt><dd>${esc(st.city)}</dd>
        <dt>Date</dt><dd>${esc(E.longDate(st.date))}</dd><dt>Price × Qty</dt><dd>${E.fmt(price)} × ${qty}</dd>
        <dt>Down payment</dt><dd>${esc(st.dp)}%</dd><dt>Installments</dt><dd>${esc(st.ins)} months</dd></dl>
        <div class="total">${E.fmt(total)} SAR</div><div class="small muted" style="text-align:right">${esc(E.wordsSAR(total))}</div></div>
      ${price < 5000 ? `<div class="note">⚠ The price looks very low (${E.fmt(price)} SAR). Check it before creating.</div>` : ""}
      <label>Quotation number (serial)</label><input id="serial" inputmode="numeric" value="${esc(prof.quotNext || "10001")}">
      <p class="small muted">Printed as ${esc(prof.empCode || "CODE")}#number#. You can type a different start number – the next one continues from it.</p>`;
    bar(`<button class="btn green" id="make">Create quotation</button>`).querySelector("#make").onclick = async () => {
      const serial = $("#serial").value.trim();
      if (!/^\d+$/.test(serial)) return toast("The serial must be a number.", true);
      busy(true, "Creating quotation…");
      try {
        const f = { kind: "quotation", device: dev.id, deviceLabel: label(dev), account: st.account, city: st.city, date: st.date,
          price: st.price, qty: st.qty, dp: st.dp, installments: st.ins, notes: st.notes, serial };
        const res = await buildQuotation(f, dev);
        await B.takeSerials(me.uid, "quotNext", serial, 1);
        prof.quotNext = String(+serial + 1).padStart(serial.length, "0");
        await B.addRegister({ uid: me.uid, by: prof.name || me.email, empCode: prof.empCode || "", ...f, total, file: res.word.name });
        busy(false); go("done", [res], "Quotation created", messageFor(f));
      } catch (e) { busy(false); toast(e.message, true); }
    };
  }
};

async function buildQuotation(f, dev) {
  const zip = await E.openDocx(await D.quotationForm(dev));
  const price = E.parseAmount(f.price), qty = E.parseQty(f.qty), dp = E.parseAmount(f.dp);
  const map = E.quotationMap({ ...f, empCode: prof.empCode || "", empName: prof.name || "", empPhone: prof.phone || "",
    installments: f.installments }, price * qty, price, qty, dp);
  await E.fill(zip, map);
  const name = `${E.safeName(f.deviceLabel)}_Quotation_${E.safeName(f.account)}_${f.serial}.docx`;
  const word = new File([await E.toBlob(zip)], name, { type: DOCX });
  let pdf = null;
  const pair = await D.quotationPdf(dev);
  if (pair && await libsReady()) pdf = new File([await drawPdf(pair.bg, pair.layout, plain(map))], pdfName(name), { type: PDF });
  return { word, pdf };
}

/* ═════════════════════════ PACKAGE ═════════════════════════ */
screens.pkg = (st = { step: 1, sel: {}, account: "", city: "", date: today(), dp: "20", ins: "12", notes: "" }) => {
  const back = () => (st.step > 1 ? (st.step--, screens.pkg(st)) : go("home"));
  header("Package quotation", back);
  const devs = L.pkg.length ? L.pkg : L.quot.map(e => ({ id: e.id, name: e.name, desc: "" }));
  if (st.step === 1) {
    view.innerHTML = `${steps(1, 3)}<h2>Tick devices, enter price and qty</h2><div id="items"></div>`;
    $("#items").innerHTML = devs.map(d => {
      const s = st.sel[d.id];
      return `<div class="pkg-item" data-id="${esc(d.id)}"><input type="checkbox" ${s ? "checked" : ""}>
        <div><b>${esc(label(d))}</b><div class="small muted">${esc((d.desc || "").slice(0, 90))}</div></div>
        <div class="fields" ${s ? "" : "hidden"}><input class="p" inputmode="decimal" placeholder="Price SAR" value="${esc(s?.price || "")}">
        <input class="q" inputmode="numeric" placeholder="Qty" value="${esc(s?.qty || "1")}"></div></div>`;
    }).join("");
    $("#items").onclick = e => {
      const it = e.target.closest(".pkg-item"); if (!it || e.target.tagName === "INPUT" && e.target.type !== "checkbox") return;
      const cb = it.querySelector("[type=checkbox]"); if (e.target !== cb) cb.checked = !cb.checked;
      it.querySelector(".fields").hidden = !cb.checked;
      if (cb.checked) st.sel[it.dataset.id] = st.sel[it.dataset.id] || { price: "", qty: "1" }; else delete st.sel[it.dataset.id];
    };
    $("#items").oninput = e => { const it = e.target.closest(".pkg-item"); const s = st.sel[it.dataset.id]; if (!s) return;
      s.price = it.querySelector(".p").value.trim(); s.qty = it.querySelector(".q").value.trim(); };
    bar(`<button class="btn" id="next">Next</button>`).querySelector("#next").onclick = () => {
      const ids = Object.keys(st.sel);
      if (!ids.length) return toast("Tick at least one device.", true);
      try { ids.forEach(id => { if (E.parseAmount(st.sel[id].price) <= 0) throw new Error(`Enter the price for ${label(devs.find(d => d.id === id))}.`); E.parseQty(st.sel[id].qty); }); }
      catch (e) { return toast(e.message, true); }
      st.step = 2; screens.pkg(st);
    };
  } else if (st.step === 2) {
    view.innerHTML = `${steps(2, 3)}<h2>Client and payment</h2>${termsFields(st)}`;
    const keep = bindTerms(st);
    bar(`<button class="btn" id="next">Review</button>`).querySelector("#next").onclick = () => {
      keep(); if (!st.account) return toast("Enter the client name.", true);
      const bad = checkTerms(st); if (bad) return toast(bad, true);
      st.step = 3; screens.pkg(st); };
  } else {
    const rows = Object.entries(st.sel).map(([id, s]) => { const d = devs.find(x => x.id === id);
      return { id, label: label(d), desc: d.desc || "", price: E.parseAmount(s.price), qty: E.parseQty(s.qty) }; });
    const gt = rows.reduce((a, r) => a + r.price * r.qty, 0);
    view.innerHTML = `${steps(3, 3)}<h2>Check and create</h2>
      <div class="card"><dl class="sum">${rows.map(r => `<dt>${esc(r.label)}</dt><dd>${E.fmt(r.price)} × ${r.qty}</dd>`).join("")}
        <dt>Client</dt><dd>${esc(st.account)}</dd><dt>Down payment</dt><dd>${esc(st.dp)}%</dd><dt>Installments</dt><dd>${esc(st.ins)} months</dd></dl>
        <div class="total">${E.fmt(gt)} SAR</div></div>
      ${rows.some(r => r.price < 5000) ? `<div class="note">⚠ Some prices look very low. Check them before creating.</div>` : ""}
      <label>Quotation number (serial)</label><input id="serial" inputmode="numeric" value="${esc(prof.quotNext || "10001")}">`;
    bar(`<button class="btn green" id="make">Create package quotation</button>`).querySelector("#make").onclick = async () => {
      const serial = $("#serial").value.trim();
      if (!/^\d+$/.test(serial)) return toast("The serial must be a number.", true);
      busy(true, "Creating package quotation…");
      try {
        const f = { kind: "package", items: rows, account: st.account, city: st.city, date: st.date, dp: st.dp,
          installments: st.ins, notes: st.notes, serial };
        const res = await buildPackage(f);
        await B.takeSerials(me.uid, "quotNext", serial, 1);
        prof.quotNext = String(+serial + 1).padStart(serial.length, "0");
        await B.addRegister({ uid: me.uid, by: prof.name || me.email, empCode: prof.empCode || "", ...f,
          deviceLabel: rows.map(r => r.label).join(" + "), total: gt, file: res.word.name });
        busy(false); go("done", [res], "Package quotation created", messageFor({ ...f, deviceLabel: rows.map(r => r.label).join(" + ") }));
      } catch (e) { busy(false); toast(e.message, true); }
    };
  }
};

async function buildPackage(f) {
  const zip = await E.openDocx(await D.packageForm());
  const gt = f.items.reduce((a, r) => a + r.price * r.qty, 0);
  const map = E.quotationMap({ ...f, empCode: prof.empCode || "", empName: prof.name || "", empPhone: prof.phone || "" },
    gt, 0, 0, E.parseAmount(f.dp));
  await E.fill(zip, map);
  await E.packageRows(zip, f.items, gt);
  const name = `Package_Quotation_${E.safeName(f.account)}_${f.serial}.docx`;
  const word = new File([await E.toBlob(zip)], name, { type: DOCX });
  let pdf = null;
  const pair = await D.packagePdf();
  if (pair && pair.layout.slots && f.items.length <= pair.layout.slots.length && await libsReady()) {
    const rows = f.items.map(r => ({ label: r.label, desc: r.desc, price: E.fmt(r.price), qty: String(r.qty), total: E.fmt(r.price * r.qty) }));
    pdf = new File([await drawPdf(pair.bg, pair.layout, plain(map), { rows })], pdfName(name), { type: PDF });
  }
  return { word, pdf };
}

/* ═════════════════════════ CERTIFICATES ═════════════════════════ */
screens.cert = (st = { step: 1, framed: true, device: null, from: today(), to: today(), city: "", names: "", stamp: true, qr: true }) => {
  const back = () => (st.step > 1 ? (st.step--, screens.cert(st)) : go("home"));
  header("Training certificates", back);
  const list = st.framed ? L.framed : L.unframed;
  if (st.step === 1) {
    view.innerHTML = `${steps(1, 3)}<h2>Certificate style</h2><div class="chips" id="frame"></div><h2>Device</h2>`;
    chips($("#frame"), ["With frame", "No frame"], st.framed ? "With frame" : "No frame", v => { st.framed = v === "With frame"; st.device = null; screens.cert(st); });
    view.appendChild(deviceGrid(list, st.device, id => { st.device = id; $("#next").disabled = false; }));
    bar(`<button class="btn" id="next" ${st.device ? "" : "disabled"}>Next</button>`).querySelector("#next").onclick = () => { st.step = 2; screens.cert(st); };
  } else if (st.step === 2) {
    view.innerHTML = `${steps(2, 3)}<h2>Training details</h2>
      <div class="row"><div><label>From</label><input id="from" type="date" value="${esc(st.from)}"></div><div><label>To</label><input id="to" type="date" value="${esc(st.to)}"></div></div>
      <label>City</label><input id="city" value="${esc(st.city)}">
      <label>Trainee names – one per line</label><textarea id="names" placeholder="Paste names here (from WhatsApp, Excel …)">${esc(st.names)}</textarea>
      <div style="margin-top:8px"><button class="btn sec btn-inline" id="xl">📥 Import from Excel</button><input type="file" id="xlf" accept=".xlsx,.xls,.csv" hidden></div>
      <label class="toggle"><input type="checkbox" id="stamp" ${st.stamp ? "checked" : ""}> Add the company stamp</label>
      <label class="toggle"><input type="checkbox" id="qr" ${st.qr ? "checked" : ""}> Add QR code with the certificate details</label>`;
    $("#xl").onclick = () => $("#xlf").click();
    $("#xlf").onchange = async e => {
      const file = e.target.files[0]; if (!file) return;
      try {
        const wb = window.XLSX.read(await file.arrayBuffer());
        const rows = window.XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1 });
        let names = rows.map(r => String(r[0] ?? "").trim()).filter(Boolean);
        if (names.length && /^(name|names|full name|trainee|trainees|الاسم|اسم|الأسماء|الاسماء|اسم المتدرب)$/i.test(names[0])) names = names.slice(1);
        $("#names").value = names.join("\n"); toast(`${names.length} names imported`);
      } catch (er) { toast("Could not read the file: " + er.message, true); }
    };
    bar(`<button class="btn" id="next">Review</button>`).querySelector("#next").onclick = () => {
      st.from = $("#from").value; st.to = $("#to").value; st.city = $("#city").value.trim();
      st.names = $("#names").value; st.stamp = $("#stamp").checked; st.qr = $("#qr").checked;
      const names = st.names.split(/[\n,]+/).map(s => s.trim()).filter(Boolean);
      if (!names.length) return toast("Add at least one trainee name.", true);
      if (!st.city) return toast("Enter the city.", true);
      st.step = 3; screens.cert(st);
    };
  } else {
    const dev = list.find(e => e.id === st.device);
    const names = st.names.split(/[\n,]+/).map(s => s.trim()).filter(Boolean);
    view.innerHTML = `${steps(3, 3)}<h2>Check and create</h2>
      <div class="card"><dl class="sum"><dt>Device</dt><dd>${esc(label(dev))}</dd><dt>Style</dt><dd>${st.framed ? "With frame" : "No frame"}</dd>
      <dt>Dates</dt><dd>${E.shortDate(st.from)} – ${E.shortDate(st.to)}</dd><dt>City</dt><dd>${esc(st.city)}</dd>
      <dt>Trainees</dt><dd>${names.length}</dd><dt>Stamp / QR</dt><dd>${st.stamp ? "✓" : "–"} / ${st.qr ? "✓" : "–"}</dd></dl></div>
      <label>First certificate number</label><input id="serial" inputmode="numeric" value="${esc(prof.certNext || "0001")}">
      <p class="small muted">Printed as ${esc(prof.empCode || "CODE")}-number (e.g. ${esc(prof.empCode || "YS")}-${esc(prof.certNext || "0001")}), then +1 for each trainee.</p>`;
    bar(`<button class="btn green" id="make">Create ${names.length} certificate${names.length > 1 ? "s" : ""}</button>`).querySelector("#make").onclick = async () => {
      const serial = $("#serial").value.trim();
      if (!/^\d+$/.test(serial)) return toast("The number must be digits only (e.g. 0042).", true);
      busy(true, "Creating certificates…");
      try {
        await B.takeSerials(me.uid, "certNext", serial, names.length);   // reserve all numbers first
        prof.certNext = String(+serial + names.length).padStart(serial.length, "0");
        const form = await D.certificateForm(dev, st.framed);
        const pair = await D.certificatePdf(dev, st.framed);
        const stampBytes = st.stamp ? await D.stampImage() : null;
        const files = [], failed = [];
        for (let i = 0; i < names.length; i++) {
          $("#busy-text").textContent = `Creating ${i + 1} / ${names.length}…`;
          const no = String(+serial + i).padStart(serial.length, "0");
          const certNo = prof.empCode ? `${prof.empCode}-${no}` : no;
          try {
            const res = await buildCertificate({ form, pair, stampBytes, qr: st.qr, name: names[i], certNo, dev, from: st.from, to: st.to, city: st.city });
            files.push(res); const file = res.word;
            try { await B.publishCert(certNo, { uid: me.uid, certNo, name: names[i], device: label(dev),
              from: st.from, to: st.to, city: st.city, issuer: "AME – DEKA Laser" }); }
            catch (e) { console.warn("certificate check record", e); }
            await B.addRegister({ uid: me.uid, by: prof.name || me.email, empCode: prof.empCode || "", kind: "certificate",
              serial: certNo, device: dev.id, deviceLabel: label(dev), framed: st.framed, trainee: names[i],
              from: st.from, to: st.to, city: st.city, stamp: st.stamp, qr: st.qr, file: file.name });
          } catch (e) { failed.push(`${names[i]}: ${e.message}`); }
        }
        busy(false);
        if (failed.length) toast(`${failed.length} not created – ${failed[0]}`, true);
        go("done", files, `${files.length} certificate${files.length > 1 ? "s" : ""} created`,
          messageFor({ kind: "certificate", deviceLabel: label(dev), trainee: names[0], serial: prof.empCode ? `${prof.empCode}-${serial}` : serial }, files.length));
      } catch (e) { busy(false); toast(e.message, true); }
    };
  }
};

async function buildCertificate({ form, pair, stampBytes, qr, name, certNo, dev, from, to, city }) {
  const zip = await E.openDocx(form.slice(0));
  const map = { "{{NAME}}": name, "{{DEVICE}}": label(dev), "{{DATE}}": `${E.shortDate(from)} to ${E.shortDate(to)}`,
    "{{CITY}}": city, "{{SERIAL}}": certNo };
  await E.fill(zip, { ...map, ...(qr ? {} : { "{{QR}}": "" }), ...(stampBytes ? {} : { "{{STAMP_HERE}}": "" }) });
  if (stampBytes) await E.stamp(zip, stampBytes);
  const qrBytes = qr ? await E.qrPng(VERIFY_URL + "?no=" + encodeURIComponent(certNo)) : null;   // opens the check page
  if (qrBytes) await E.addQR(zip, qrBytes);
  const fname = `${E.safeName(label(dev))}_Certificate_${E.safeName(name)}.docx`;
  const word = new File([await E.toBlob(zip)], fname, { type: DOCX });
  let pdf = null;
  if (pair && await libsReady()) {
    pdf = new File([await drawPdf(pair.bg.slice(0), { ...pair.layout, kind: "certificate" }, plain(map),
      { stamp: stampBytes, qr: qrBytes })], pdfName(fname), { type: PDF });
  }
  return { word, pdf };
}

/* ═════════════════════════ DONE / SHARE ═════════════════════════ */
let lastMsg = "";
screens.done = (results = lastFiles, title = "Done", msg = lastMsg) => {
  lastFiles = results; lastMsg = msg;
  header(title, () => go("home"));
  const pdfs = results.map(r => r.pdf).filter(Boolean), words = results.map(r => r.word);
  const list = (files, kind) => files.map((f, i) => `<div class="file"><span>${kind === "pdf" ? "📕" : "📄"}</span><span style="flex:1">${esc(f.name)}</span>
      <button class="btn sec btn-inline" data-k="${kind}" data-i="${i}">Open</button></div>`).join("");
  view.innerHTML = `<div class="done"><div class="big">✅</div><h2 style="text-align:center">${esc(title)}</h2>
    <p class="small muted">${pdfs.length ? "Ready to send – the PDF looks the same on every phone and prints directly." : "Share the Word file on WhatsApp or e-mail."}</p></div>
    ${pdfs.length ? `<h2>PDF</h2>${list(pdfs, "pdf")}` : ""}
    ${pdfs.length && pdfs.length < words.length ? `<div class="note">${words.length - pdfs.length} file(s) have no PDF form yet – use the Word file.</div>` : ""}
    <details style="margin-top:14px"${pdfs.length ? "" : " open"}><summary class="small muted" style="cursor:pointer;padding:6px 2px">Word files (to edit)</summary>
      ${list(words, "word")}
      <button class="btn sec" id="shareword" style="width:100%;margin-top:6px">Share Word file${words.length > 1 ? "s" : ""}</button></details>
    ${results.length > 1 ? `<button class="btn sec" id="zip" style="width:100%;margin-top:10px">Download all as one ZIP</button>` : ""}
    <div class="card send">
      <h2 style="margin:0 0 4px">📤 Send to the client</h2>
      <p class="small muted" style="margin:0 0 8px">Press <b>Send</b> below – your phone's share menu opens with the ${pdfs.length ? "PDF" : "file"}.</p>
      <div class="apps"><span>💬 WhatsApp</span><span>✉️ E-mail</span><span>✈️ Telegram</span><span>⋯ More</span></div>
    </div>`;
  view.querySelectorAll("[data-k]").forEach(b => (b.onclick = () => open((b.dataset.k === "pdf" ? pdfs : words)[+b.dataset.i])));
  $("#shareword").onclick = () => share(words, title);
  $("#zip") && ($("#zip").onclick = async () => {
    const z = new window.JSZip(); (pdfs.length ? pdfs : words).forEach(f => z.file(f.name, f));
    download(new File([await z.generateAsync({ type: "blob" })], `Eagle_${today()}.zip`, { type: "application/zip" }));
  });
  const main = pdfs.length ? pdfs : words;
  bar(`<button class="btn sec" id="home">Home</button><button class="btn green" id="share">📤 Send ${pdfs.length ? "PDF" : "Word"}${main.length > 1 ? ` (${main.length})` : ""}</button>`);
  $("#home").onclick = () => go("home");
  $("#share").onclick = () => share(main, title);
};
function open(file) {                       // show the file (PDF opens in the phone's viewer)
  const url = URL.createObjectURL(file);
  const w = window.open(url, "_blank");
  if (!w) download(file);
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}

/* ═════════════════════════ HISTORY ═════════════════════════ */
screens.history = async () => {
  const canClear = prof.role === "admin";
  const admin = prof.role === "admin" || prof.role === "manager";      // sees everyone (manager: view only)
  header(admin ? "History – all" : "My quotations", () => go("home"));
  view.innerHTML = `<div class="center muted">Loading…</div>`;
  let rows;
  try { rows = admin ? await B.listRegister(me.uid, true) : await B.listMyQuotations(me.uid, 6); }
  catch (e) { view.innerHTML = `<div class="note">${esc(e.message)}</div>`; return; }
  const kindPill = k => k === "certificate" ? `<span class="pill c">Certificate</span>` : k === "package" ? `<span class="pill p">Package</span>` : `<span class="pill q">Quotation</span>`;
  view.innerHTML = `<input class="search" type="search" id="q" placeholder="${admin ? "Search client, device, name, number…" : "Search client, device, number…"}">
    <div class="small muted" id="cnt" style="margin:6px 2px"></div>
    ${admin ? "" : `<p class="small muted" style="margin:0 2px 8px">Your quotations of the last 6 months. <b>Edit</b> opens a copy with a new number.</p>`}
    <div id="lst"></div>
    ${canClear && rows.length ? `<div style="margin:22px 0 6px"><button class="btn sec btn-inline" id="clr" style="color:var(--red)">🗑 Clear all history</button></div>
    <div class="note" id="clrBox" hidden><b>Delete all ${rows.length >= 300 ? "" : rows.length + " "}records for all employees?</b><br>
      This cannot be undone. The Word/PDF files already shared are not affected.
      Press <b>Export to Excel</b> first if you want to keep a copy.
      <div style="display:flex;gap:8px;margin-top:10px"><button class="btn red btn-inline" id="clrYes">Yes, delete all</button>
      <button class="btn sec btn-inline" id="clrNo">Cancel</button></div></div>` : ""}`;
  const draw = () => {
    const q = $("#q").value.toLowerCase();
    const f = rows.filter(r => JSON.stringify([r.account, r.deviceLabel, r.trainee, r.serial, r.by, r.city]).toLowerCase().includes(q));
    $("#cnt").textContent = `${f.length} document${f.length === 1 ? "" : "s"}`;
    $("#lst").innerHTML = f.map(r => `<div class="card hist" data-id="${esc(r.id)}">
      <div class="t"><span>${kindPill(r.kind)} <b>${esc(r.kind === "certificate" ? r.trainee : r.account)}</b></span><span class="small muted">${new Date(r.createdAt).toLocaleDateString("en-GB")}</span></div>
      <div class="small">${esc(r.deviceLabel)} · No. ${esc(r.serial)}${r.total ? ` · ${E.fmt(r.total)} SAR` : ""}</div>
      <div class="small muted">${[admin ? esc(r.by) : "", esc(r.city || ""), r.dp !== undefined && r.kind !== "certificate" ? `${esc(r.dp)}% / ${esc(r.installments)} months` : ""].filter(Boolean).join(" · ")}</div>
      <div style="display:flex;gap:8px;margin-top:8px">
        <button class="btn sec btn-inline" data-re="${esc(r.id)}">📤 Open &amp; send</button>
        ${r.kind !== "certificate" ? `<button class="btn sec btn-inline" data-ed="${esc(r.id)}">✏️ Edit</button>` : ""}</div></div>`).join("")
      || `<div class="center muted">${admin ? "Nothing yet." : "No quotations in the last 6 months."}</div>`;
  };
  $("#q").oninput = draw; draw();
  if ($("#clr")) {
    $("#clr").onclick = () => { $("#clrBox").hidden = false; $("#clr").style.display = "none"; $("#clrBox").scrollIntoView({ behavior: "smooth" }); };
    $("#clrNo").onclick = () => { $("#clrBox").hidden = true; $("#clr").style.display = ""; };
    $("#clrYes").onclick = async () => {
      busy(true, "Deleting history…");
      try { const n = await B.clearRegister(); toast(`History cleared – ${n} record${n === 1 ? "" : "s"} deleted.`); screens.history(); }
      catch (er) { toast(er.message, true); } finally { busy(false); }
    };
  }
  $("#lst").onclick = async e => {
    const ed = e.target.closest("[data-ed]");
    if (ed) return editQuotation(rows.find(x => x.id === ed.dataset.ed));
    const b = e.target.closest("[data-re]"); if (!b) return;
    const r = rows.find(x => x.id === b.dataset.re);
    busy(true, "Opening…");
    try { go("done", [await rebuild(r)], r.kind === "certificate" ? "Certificate" : "Quotation " + (r.empCode || prof.empCode || "") + "#" + r.serial + "#", messageFor(r)); }
    catch (er) { toast(er.message, true); } finally { busy(false); }
  };
  if (admin) bar(`<button class="btn sec" id="csv">⬇ Export to Excel (CSV)</button>`).querySelector("#csv").onclick = () => {
    const cols = ["createdAt", "kind", "serial", "by", "empCode", "account", "city", "deviceLabel", "trainee", "qty", "price", "total", "dp", "installments", "from", "to", "file"];
    const csv = "\ufeff" + [cols.join(",")].concat(rows.map(r => cols.map(c => {
      let v = c === "createdAt" ? new Date(r[c]).toLocaleString("en-GB") : (r[c] ?? "");
      return `"${String(v).replace(/"/g, '""')}"`; }).join(","))).join("\n");
    download(new File([csv], `Eagle_Register_${today()}.csv`, { type: "text/csv" }));
  };
};

/* Edit = a new quotation filled with the old one's details (it gets the next number) */
function editQuotation(r) {
  const common = { account: r.account || "", city: r.city || "", date: today(), dp: String(r.dp ?? "20"),
    ins: String(r.installments ?? "12"), notes: r.notes || "" };
  if (r.kind === "package") {
    const devs = L.pkg.length ? L.pkg : L.quot;
    const sel = {}; let missing = 0;
    (r.items || []).forEach(it => { if (devs.some(d => d.id === it.id)) sel[it.id] = { price: E.fmt(it.price), qty: String(it.qty) }; else missing++; });
    if (missing) toast(`${missing} device(s) of this package are no longer in the list.`, true);
    go("pkg", { step: 1, sel, ...common });
  } else {
    if (!L.quot.some(e => e.id === r.device)) return toast("This device is no longer in the list.", true);
    go("quote", { step: 2, device: r.device, price: String(r.price ?? ""), qty: String(r.qty ?? "1"), ...common });
  }
  toast("Copy opened – change what you need. It will get a new number.");
}

async function rebuild(r) {
  if (r.kind === "quotation") return buildQuotation(r, L.quot.find(e => e.id === r.device) || { id: r.device });
  if (r.kind === "package") return buildPackage(r);
  const list = r.framed ? L.framed : L.unframed;
  const dev = list.find(e => e.id === r.device) || { id: r.device, name: r.deviceLabel };
  return buildCertificate({ form: await D.certificateForm(dev, r.framed), pair: await D.certificatePdf(dev, r.framed), stampBytes: r.stamp ? await D.stampImage() : null,
    qr: r.qr, name: r.trainee, certNo: r.serial, dev, from: r.from, to: r.to, city: r.city });
}

/* ═════════════════════════ PROFILE ═════════════════════════ */
screens.profile = () => {
  header("My profile", () => go("home"));
  view.innerHTML = `<div class="card">
      <label>Full name (printed on quotations)</label><input id="nm" value="${esc(prof.name)}">
      <div class="row"><div><label>Emp Code</label><input id="code" value="${esc(prof.empCode)}" placeholder="e.g. YS"></div>
      <div><label>Mobile</label><input id="ph" inputmode="tel" value="${esc(prof.phone)}"></div></div>
      <div style="height:12px"></div><button class="btn" id="save" style="width:100%">Save</button></div>
    <h2>Change password</h2><div class="card">
      <label>Current password</label><input id="o" type="password" autocomplete="current-password">
      <label>New password</label><input id="n1" type="password" autocomplete="new-password">
      <label>Repeat new password</label><input id="n2" type="password" autocomplete="new-password">
      <div style="height:12px"></div><button class="btn sec" id="pw" style="width:100%">Change password</button></div>
    <h2>Language</h2>${langSwitch()}
    <p class="small muted center">${esc(me.email)} · ${ROLE_NAME[roleOf()]}</p>`;
  bindLangSwitch(view);
  $("#save").onclick = async () => {
    const data = { name: $("#nm").value.trim(), empCode: $("#code").value.trim().toUpperCase(), phone: $("#ph").value.trim() };
    try { await B.updateProfile(me.uid, data); Object.assign(prof, data); toast("Saved ✓"); } catch (e) { toast(e.message, true); }
  };
  $("#pw").onclick = async () => {
    const o = $("#o").value, a = $("#n1").value, b = $("#n2").value;
    if (a.length < 6) return toast("Use at least 6 characters.", true);
    if (a !== b) return toast("The new passwords do not match.", true);
    try { await B.changePassword(o, a); toast("Password changed ✓"); ["#o", "#n1", "#n2"].forEach(s => ($(s).value = "")); }
    catch (e) { toast(e.message, true); }
  };
  bar(`<button class="btn red" id="out">Sign out</button>`).querySelector("#out").onclick = () => B.signOut();
};

/* ═════════════════════════ FORECAST ═════════════════════════ */
const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const QMONTHS = q => MONTHS.slice((q - 1) * 3, q * 3);
const QTY_MAX = 50;
const pKey = st => st.ptype === "year" ? `${st.year}` : st.ptype === "quarter" ? `${st.year}-Q${st.q}` : `${st.year}-${String(st.m).padStart(2, "0")}`;
const pLabel = f => f.ptype === "year" ? `Year ${f.year}` : f.ptype === "quarter" ? `Q${f.q} ${f.year} (${QMONTHS(f.q).join(" · ")})` : `${MONTHS[f.m - 1]} ${f.year}`;
const dt = ms => new Date(ms).toLocaleString("en-GB", { day: "2-digit", month: "2-digit", year: "numeric", hour: "2-digit", minute: "2-digit" });
const acctKey = n => String(n || "").trim().toLowerCase().replace(/[\s\-_.,،'"`/\\]+/g, " ").trim();
const fcDevices = () => L.quot.map(d => ({ id: d.id, label: label(d) }));
const fcTotals = f => f.accounts.reduce((t, a) => { a.items.forEach(i => { t.qty += i.qty; t.value += (i.price || 0) * i.qty; }); return t; }, { qty: 0, value: 0 });
/** newest version of every (person, period) */
function latestOf(list) {
  const m = new Map();
  list.forEach(f => { const k = f.uid + "|" + f.periodKey; const o = m.get(k);
    if (!o || f.createdAt > o.createdAt) m.set(k, { ...f, versions: (o?.versions || 0) + 1 }); else o.versions = (o.versions || 1) + 1; });
  return [...m.values()];
}
let acctNames = null;
async function loadAcctNames(extra = []) {
  if (!acctNames) { try { acctNames = await B.listAccountNames(); } catch { acctNames = []; } }
  const all = new Map(); [...acctNames, ...extra].forEach(n => { if (n && !all.has(acctKey(n))) all.set(acctKey(n), n); });
  return all;                                // key → the spelling that was used first
}

/* my forecasts */
screens.forecast = async () => {
  header("Forecast", () => go("home"));
  view.innerHTML = `<div class="center muted">Loading…</div>`;
  let mine;
  try { mine = await B.listMyForecasts(me.uid); } catch (e) { view.innerHTML = `<div class="note">${esc(e.message)}</div>`; return; }
  const latest = latestOf(mine).sort((a, b) => b.year - a.year || b.createdAt - a.createdAt);
  view.innerHTML = `<p class="small muted" style="margin:2px 2px 10px">Your expected sales per account. Forecasts are never deleted – <b>Update</b> saves a new version with its date.</p>
    ${latest.map(f => { const t = fcTotals(f); return `<div class="card hist">
      <div class="t"><span><span class="pill ${f.ptype === "year" ? "q" : f.ptype === "quarter" ? "p" : "c"}">${f.ptype === "year" ? "Yearly" : f.ptype === "quarter" ? "Quarterly" : "Monthly"}</span> <b>${esc(pLabel(f))}</b></span></div>
      <div class="small">${f.accounts.length} account${f.accounts.length === 1 ? "" : "s"} · ${t.qty} device${t.qty === 1 ? "" : "s"}${t.value ? ` · ${E.fmt(t.value)} SAR` : ""}</div>
      <div class="small muted">${f.versions > 1 ? "Updated" : "Saved"} ${dt(f.createdAt)}${f.versions > 1 ? ` · ${f.versions} versions` : ""}</div>
      <div style="display:flex;gap:8px;margin-top:8px"><button class="btn sec btn-inline" data-fv="${esc(f.periodKey)}">👁 View</button>
      <button class="btn sec btn-inline" data-fu="${esc(f.periodKey)}">✏️ Update</button></div></div>`; }).join("")
      || `<div class="center muted" style="padding:30px 0">No forecast yet.</div>`}`;
  view.onclick = e => {
    const v = e.target.closest("[data-fv]"), u = e.target.closest("[data-fu]");
    if (v) go("fcView", mine.filter(f => f.periodKey === v.dataset.fv));
    if (u) { const f = latest.find(x => x.periodKey === u.dataset.fu); go("fcEdit", fcStateFrom(f)); }
  };
  bar(`<button class="btn" id="new">＋ New forecast</button>`).querySelector("#new").onclick = () => go("fcEdit");
};

function fcStateFrom(f) {
  return { ptype: f.ptype, year: f.year, q: f.q || 1, m: f.m || 1, fixed: true,
    accounts: f.accounts.map(a => ({ name: a.name, qty: Object.fromEntries(a.items.map(i => [i.id, i.qty])),
      price: Object.fromEntries(a.items.filter(i => i.price).map(i => [i.id, E.fmt(i.price)])) })) };
}

/* new forecast / update (a new version) */
screens.fcEdit = async (st) => {
  const now = new Date();
  st = st || { ptype: "quarter", year: now.getFullYear(), q: Math.floor(now.getMonth() / 3) + 1, m: now.getMonth() + 1, accounts: [{ name: "", qty: {}, price: {} }] };
  header(st.fixed ? "Update forecast" : "New forecast", () => go("forecast"));
  let mine = [];
  try { mine = await B.listMyForecasts(me.uid); } catch {}
  const names = await loadAcctNames(mine.flatMap(f => f.accounts.map(a => a.name)));
  const devs = fcDevices();
  const yrs = [now.getFullYear() - 1, now.getFullYear(), now.getFullYear() + 1, now.getFullYear() + 2];
  const qtyOpts = n => Array.from({ length: QTY_MAX + 1 }, (_, i) => `<option value="${i}"${i === n ? " selected" : ""}>${i === 0 ? "–" : i}</option>`).join("");
  const draw = () => {
    const existing = latestOf(mine).find(f => f.periodKey === pKey(st));
    view.innerHTML = `<div class="card">
      <label>Forecast period</label><div class="chips" id="ptype"></div>
      <div class="row"><div><label>Year</label><select id="yr">${yrs.map(y => `<option${y === +st.year ? " selected" : ""}>${y}</option>`).join("")}</select></div>
        ${st.ptype === "month" ? `<div><label>Month</label><select id="mo">${MONTHS.map((n, i) => `<option value="${i + 1}"${i + 1 === +st.m ? " selected" : ""}>${n}</option>`).join("")}</select></div>` : "<div></div>"}</div>
      ${st.ptype === "quarter" ? `<label>Quarter</label><div class="chips" id="qq"></div><p class="small muted" id="qm" style="margin:6px 2px 0">${QMONTHS(st.q).join(" · ")}</p>` : ""}
      ${existing ? `<div class="note" style="margin-top:10px">You already have a forecast for <b>${esc(pLabel(existing))}</b> (saved ${dt(existing.createdAt)}). Saving adds an <b>updated version</b> – the old one is kept.</div>` : ""}
      </div>
      <datalist id="acctList">${[...names.values()].sort().map(n => `<option value="${esc(n)}">`).join("")}</datalist>
      <div id="accts">${st.accounts.map((a, ai) => `<div class="card fc-acct" data-ai="${ai}">
        <div class="fc-head"><input class="acct" list="acctList" placeholder="Account name (clinic / center)" value="${esc(a.name)}">
          ${st.accounts.length > 1 ? `<button class="icon-btn fc-del" data-del="${ai}" aria-label="Remove account">✕</button>` : ""}</div>
        <div class="fc-grid"><span class="small muted">Device</span><span class="small muted">Qty</span><span class="small muted">Price (optional)</span>
        ${devs.map(d => `<span class="fc-dev">${esc(d.label)}</span>
          <select class="q" data-d="${esc(d.id)}">${qtyOpts(+(a.qty[d.id] || 0))}</select>
          <input class="p" data-d="${esc(d.id)}" inputmode="decimal" placeholder="SAR" value="${esc(a.price[d.id] || "")}">`).join("")}</div></div>`).join("")}</div>
      <button class="btn sec" id="addA" style="width:100%;margin-top:4px">＋ Add another account</button>`;
    chips($("#ptype"), ["Yearly", "Quarterly", "Monthly"], { year: "Yearly", quarter: "Quarterly", month: "Monthly" }[st.ptype], v => {
      keep(); st.ptype = { Yearly: "year", Quarterly: "quarter", Monthly: "month" }[v]; draw(); });
    if ($("#qq")) chips($("#qq"), ["Q1", "Q2", "Q3", "Q4"], "Q" + st.q, v => { keep(); st.q = +v.slice(1); draw(); });
    $("#yr").onchange = () => { keep(); st.year = +$("#yr").value; draw(); };
    if ($("#mo")) $("#mo").onchange = () => { keep(); st.m = +$("#mo").value; draw(); };
    $("#addA").onclick = () => { keep(); st.accounts.push({ name: "", qty: {}, price: {} }); draw();
      const all = view.querySelectorAll(".acct"); all[all.length - 1].focus(); };
    view.querySelectorAll("[data-del]").forEach(b => (b.onclick = () => { keep(); st.accounts.splice(+b.dataset.del, 1); draw(); }));
  };
  const keep = () => view.querySelectorAll(".fc-acct").forEach(card => {
    const a = st.accounts[+card.dataset.ai]; if (!a) return;
    a.name = card.querySelector(".acct").value;
    card.querySelectorAll("select.q").forEach(s => { a.qty[s.dataset.d] = +s.value; });
    card.querySelectorAll("input.p").forEach(i => { a.price[i.dataset.d] = i.value.trim(); });
  });
  draw();
  bar(`<button class="btn green" id="save">Save forecast</button>`).querySelector("#save").onclick = async () => {
    keep();
    const accounts = [];
    for (const a of st.accounts) {
      const items = devs.filter(d => +(a.qty[d.id] || 0) > 0).map(d => {
        let price = null;
        if (a.price[d.id]) { try { price = E.parseAmount(a.price[d.id]); } catch { price = NaN; } }
        return { id: d.id, label: d.label, qty: +a.qty[d.id], price };
      });
      const nm = a.name.trim();
      if (!nm && !items.length) continue;
      if (!nm) return toast("Write the account name.", true);
      if (!items.length) return toast(`Choose at least one device for ${nm}.`, true);
      if (items.some(i => Number.isNaN(i.price))) return toast(`Check the prices for ${nm}.`, true);
      const known = names.get(acctKey(nm));                   // same account → same spelling
      accounts.push({ name: known || nm, items: items.map(i => i.price ? i : { id: i.id, label: i.label, qty: i.qty }) });
    }
    if (!accounts.length) return toast("Add at least one account with devices.", true);
    const dup = accounts.map(a => acctKey(a.name)).find((k, i, arr) => arr.indexOf(k) !== i);
    if (dup) return toast("The same account is written twice – put its devices in one account.", true);
    const f = { uid: me.uid, by: prof.name || me.email, empCode: prof.empCode || "", ptype: st.ptype, year: +st.year,
      ...(st.ptype === "quarter" ? { q: st.q } : {}), ...(st.ptype === "month" ? { m: st.m } : {}), periodKey: pKey(st), accounts };
    f.periodLabel = pLabel(f);
    const t = fcTotals(f); f.totalQty = t.qty; f.totalValue = t.value;
    busy(true, "Saving forecast…");
    try {
      await B.addForecast(f);
      for (const a of accounts) if (!names.has(acctKey(a.name))) { await B.addAccountName(acctKey(a.name).replace(/\//g, " ").slice(0, 120), a.name); acctNames = null; }
      busy(false); toast("Forecast saved ✓"); go("forecast");
    } catch (e) { busy(false); toast(e.message, true); }
  };
};

/* one period: newest version + older versions */
function fcDetailHtml(f) {
  const t = fcTotals(f);
  return `<div class="small muted" style="margin-bottom:6px">${esc(f.by || "")} · saved ${dt(f.createdAt)}</div>
    ${f.accounts.map(a => `<div class="fc-view"><b>${esc(a.name)}</b>
      ${a.items.map(i => `<div class="fc-line"><span>${esc(i.label)}</span><span>× ${i.qty}</span><span>${i.price ? E.fmt(i.price * i.qty) + " SAR" : ""}</span></div>`).join("")}</div>`).join("")}
    <div class="total" style="margin-top:8px">${t.qty} device${t.qty === 1 ? "" : "s"}${t.value ? ` · ${E.fmt(t.value)} SAR` : ""}</div>`;
}
screens.fcView = (versions) => {
  versions = [...versions].sort((a, b) => b.createdAt - a.createdAt);
  let sel = 0;
  header(pLabel(versions[0]), () => go(prof.role === "manager" && versions[0].uid !== me.uid ? "team" : "forecast"));
  const draw = () => {
    view.innerHTML = `${versions.length > 1 ? `<label>Version</label><div class="chips" id="ver"></div>` : ""}
      <div class="card">${fcDetailHtml(versions[sel])}</div>`;
    if (versions.length > 1) chips($("#ver"), versions.map((v, i) => (i === 0 ? "Latest · " : "") + dt(v.createdAt)), (sel === 0 ? "Latest · " : "") + dt(versions[sel].createdAt),
      v => { sel = versions.findIndex((x, i) => (i === 0 ? "Latest · " : "") + dt(x.createdAt) === v); draw(); });
  };
  draw();
  if (versions[0].uid === me.uid)
    bar(`<button class="btn" id="up">✏️ Update</button>`).querySelector("#up").onclick = () => go("fcEdit", fcStateFrom(versions[0]));
};

/* ═════════════════════════ TEAM FORECAST (manager) ═════════════════════════ */
screens.team = async (st) => {
  if (prof.role !== "manager") return go("home");
  const now = new Date();
  st = st || { year: now.getFullYear(), ptype: "quarter", q: Math.floor(now.getMonth() / 3) + 1, m: now.getMonth() + 1 };
  header("Team forecast", () => go("home"));
  view.innerHTML = `<div class="center muted">Loading…</div>`;
  let all, users = [];
  try { all = await B.listForecastsYear(+st.year); } catch (e) { view.innerHTML = `<div class="note">${esc(e.message)}</div>`; return; }
  try { users = (await B.listUsers()).filter(u => u.active !== false); } catch {}
  const key = pKey(st);
  const versionsOf = uid => all.filter(f => f.uid === uid && f.periodKey === key);
  const latest = latestOf(all.filter(f => f.periodKey === key)).sort((a, b) => fcTotals(b).qty - fcTotals(a).qty);
  const devs = fcDevices();
  const devTot = devs.map(d => ({ ...d, qty: latest.reduce((s, f) => s + f.accounts.reduce((x, a) => x + a.items.filter(i => i.id === d.id).reduce((y, i) => y + i.qty, 0), 0), 0) }))
    .filter(d => d.qty).sort((a, b) => b.qty - a.qty);
  const tot = latest.reduce((t, f) => { const x = fcTotals(f); t.qty += x.qty; t.value += x.value; t.acc += f.accounts.length; return t; }, { qty: 0, value: 0, acc: 0 });
  const without = users.filter(u => !latest.some(f => f.uid === u.uid));
  const maxD = Math.max(1, ...devTot.map(d => d.qty)), maxE = Math.max(1, ...latest.map(f => fcTotals(f).qty));
  const yrs = [now.getFullYear() - 1, now.getFullYear(), now.getFullYear() + 1, now.getFullYear() + 2];
  view.innerHTML = `<div class="card">
      <div class="chips" id="ptype"></div>
      <div class="row" style="margin-top:8px"><div><select id="yr">${yrs.map(y => `<option${y === +st.year ? " selected" : ""}>${y}</option>`).join("")}</select></div>
      ${st.ptype === "month" ? `<div><select id="mo">${MONTHS.map((n, i) => `<option value="${i + 1}"${i + 1 === +st.m ? " selected" : ""}>${n}</option>`).join("")}</select></div>` : "<div></div>"}</div>
      ${st.ptype === "quarter" ? `<div class="chips" id="qq" style="margin-top:8px"></div><p class="small muted" style="margin:6px 2px 0">${QMONTHS(st.q).join(" · ")}</p>` : ""}</div>
    <div class="kpis"><div><b>${latest.length}</b><span>Employees</span></div><div><b>${tot.acc}</b><span>Accounts</span></div>
      <div><b>${tot.qty}</b><span>Devices</span></div><div><b>${tot.value ? E.fmt(tot.value) : "–"}</b><span>SAR (with prices)</span></div></div>
    ${latest.length ? `<h2>Devices – all employees</h2><div class="card">${devTot.map(d => `<div class="hbar"><span>${esc(d.label)}</span>
        <i style="width:${Math.max(4, d.qty / maxD * 100)}%"></i><b>${d.qty}</b></div>`).join("")}</div>
      <h2>Per employee</h2><div class="card">${latest.map(f => `<div class="hbar"><span>${esc(f.by)}</span>
        <i class="e" style="width:${Math.max(4, fcTotals(f).qty / maxE * 100)}%"></i><b>${fcTotals(f).qty}</b></div>`).join("")}</div>
      <h2>Employees <small class="muted" style="font-weight:400">(tick for Excel)</small></h2>
      <div class="chips" style="margin-bottom:8px"><button class="chip" id="selAll">Select all</button><button class="chip" id="selNone">Select none</button></div>
      ${latest.map(f => { const t = fcTotals(f); return `<div class="card hist">
        <div class="t"><label class="fc-pick"><input type="checkbox" class="pick" value="${esc(f.uid)}" checked> <b>${esc(f.by)}</b> ${f.empCode ? `<span class="pill">${esc(f.empCode)}</span>` : ""}</label></div>
        <div class="small">${f.accounts.length} account${f.accounts.length === 1 ? "" : "s"} · ${t.qty} device${t.qty === 1 ? "" : "s"}${t.value ? ` · ${E.fmt(t.value)} SAR` : ""}</div>
        <div class="small muted">${f.versions > 1 ? "Updated" : "Saved"} ${dt(f.createdAt)}${f.versions > 1 ? ` · ${f.versions} versions` : ""}</div>
        <button class="btn sec btn-inline" data-tv="${esc(f.uid)}" style="margin-top:8px">👁 View</button></div>`; }).join("")}`
      : `<div class="center muted" style="padding:24px 0">No forecast for ${esc(pLabel({ ...st, year: +st.year }))} yet.</div>`}
    ${without.length ? `<p class="small muted">No forecast yet: ${without.map(u => esc(u.name || u.email)).join(", ")}</p>` : ""}`;
  chips($("#ptype"), ["Yearly", "Quarterly", "Monthly"], { year: "Yearly", quarter: "Quarterly", month: "Monthly" }[st.ptype],
    v => { st.ptype = { Yearly: "year", Quarterly: "quarter", Monthly: "month" }[v]; screens.team(st); });
  if ($("#qq")) chips($("#qq"), ["Q1", "Q2", "Q3", "Q4"], "Q" + st.q, v => { st.q = +v.slice(1); screens.team(st); });
  $("#yr").onchange = () => { st.year = +$("#yr").value; screens.team(st); };
  if ($("#mo")) $("#mo").onchange = () => { st.m = +$("#mo").value; screens.team(st); };
  if ($("#selAll")) { $("#selAll").onclick = () => view.querySelectorAll(".pick").forEach(c => (c.checked = true));
    $("#selNone").onclick = () => view.querySelectorAll(".pick").forEach(c => (c.checked = false)); }
  view.querySelectorAll("[data-tv]").forEach(b => (b.onclick = () => go("fcView", versionsOf(b.dataset.tv))));
  if (latest.length) bar(`<button class="btn green" id="xl">⬇ Excel</button>`).querySelector("#xl").onclick = () => {
    const pick = [...view.querySelectorAll(".pick:checked")].map(c => c.value);
    const sel = latest.filter(f => pick.includes(f.uid));
    if (!sel.length) return toast("Tick at least one employee.", true);
    download(forecastExcel(sel, pLabel({ ...st, year: +st.year }), key));
  };
};

/* Excel: Total · Statistics · one tab per employee */
function forecastExcel(sel, period, key) {
  const X = window.XLSX, wb = X.utils.book_new();
  const devs = fcDevices();
  const qtyOf = (f, id) => f.accounts.reduce((s, a) => s + a.items.filter(i => i.id === id).reduce((y, i) => y + i.qty, 0), 0);
  const valOf = (f, id) => f.accounts.reduce((s, a) => s + a.items.filter(i => i.id === id).reduce((y, i) => y + (i.price || 0) * i.qty, 0), 0);
  const used = devs.filter(d => sel.some(f => qtyOf(f, d.id)));
  const bar = (v, max) => "█".repeat(Math.round((v / (max || 1)) * 30));
  const made = `Created ${dt(Date.now())} · DEKA Eagle Generator`;
  // Total
  const head = ["Device", ...sel.map(f => f.by), "Total qty", "Total value (SAR)"];
  const rows = used.map(d => [d.label, ...sel.map(f => qtyOf(f, d.id) || ""), sel.reduce((s, f) => s + qtyOf(f, d.id), 0),
    sel.reduce((s, f) => s + valOf(f, d.id), 0) || ""]);
  const totRow = ["TOTAL", ...sel.map(f => fcTotals(f).qty), sel.reduce((s, f) => s + fcTotals(f).qty, 0), sel.reduce((s, f) => s + fcTotals(f).value, 0) || ""];
  const ws1 = X.utils.aoa_to_sheet([[`Forecast – ${period}`], [made], [], head, ...rows, totRow]);
  ws1["!cols"] = [{ wch: 26 }, ...sel.map(() => ({ wch: 14 })), { wch: 11 }, { wch: 18 }];
  X.utils.book_append_sheet(wb, ws1, "Total");
  // Statistics
  const allQ = totRow[totRow.length - 2] || 0, maxD = Math.max(...rows.map(r => r[r.length - 2]), 1);
  const empRows = sel.map(f => { const t = fcTotals(f); return [f.by, f.accounts.length, t.qty, t.value || "", allQ ? Math.round(t.qty / allQ * 1000) / 10 + "%" : "", ""]; });
  const maxE = Math.max(...empRows.map(r => r[2]), 1); empRows.forEach(r => (r[5] = bar(r[2], maxE)));
  const devRows = rows.map(r => [r[0], r[r.length - 2], r[r.length - 1], allQ ? Math.round(r[r.length - 2] / allQ * 1000) / 10 + "%" : "", bar(r[r.length - 2], maxD)])
    .sort((a, b) => b[1] - a[1]);
  const accAll = new Set(sel.flatMap(f => f.accounts.map(a => acctKey(a.name)))).size;
  const ws2 = X.utils.aoa_to_sheet([[`Forecast statistics – ${period}`], [made], [],
    ["Employees", sel.length], ["Accounts", accAll], ["Devices", allQ], ["Value (SAR, where a price was given)", totRow[totRow.length - 1] || 0],
    ["Most expected device", devRows[0]?.[0] || ""], ["Top employee (devices)", [...empRows].sort((a, b) => b[2] - a[2])[0]?.[0] || ""], [],
    ["Devices", "Qty", "Value (SAR)", "Share", "Chart"], ...devRows, [],
    ["Employees", "Accounts", "Devices", "Value (SAR)", "Share", "Chart"], ...empRows]);
  ws2["!cols"] = [{ wch: 34 }, { wch: 10 }, { wch: 14 }, { wch: 14 }, { wch: 9 }, { wch: 34 }];
  X.utils.book_append_sheet(wb, ws2, "Statistics");
  // one tab per employee
  const usedNames = new Set(["Total", "Statistics"]);
  sel.forEach(f => {
    let n = (f.by || "Employee").replace(/[\[\]:*?/\\]/g, " ").slice(0, 28).trim() || "Employee", k = n, i = 2;
    while (usedNames.has(k)) k = `${n.slice(0, 25)} ${i++}`;
    usedNames.add(k);
    const lines = [[`${f.by}${f.empCode ? " (" + f.empCode + ")" : ""} – ${period}`], [`Last update: ${dt(f.createdAt)}${f.versions > 1 ? ` · ${f.versions} versions` : ""}`], [],
      ["Account", "Device", "Qty", "Unit price (SAR)", "Value (SAR)"]];
    f.accounts.forEach(a => {
      a.items.forEach((it, j) => lines.push([j ? "" : a.name, it.label, it.qty, it.price || "", it.price ? it.price * it.qty : ""]));
      const at = a.items.reduce((t, it) => ({ q: t.q + it.qty, v: t.v + (it.price || 0) * it.qty }), { q: 0, v: 0 });
      lines.push(["", `Total ${a.name}`, at.q, "", at.v || ""], []);
    });
    const t = fcTotals(f);
    lines.push(["TOTAL", "", t.qty, "", t.value || ""]);
    const ws = X.utils.aoa_to_sheet(lines);
    ws["!cols"] = [{ wch: 28 }, { wch: 26 }, { wch: 8 }, { wch: 16 }, { wch: 14 }];
    X.utils.book_append_sheet(wb, ws, k);
  });
  const out = X.write(wb, { bookType: "xlsx", type: "array" });
  return new File([out], `Forecast_${key}_${today()}.xlsx`, { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}

/* ═════════════════════════ USERS (admin) ═════════════════════════ */
screens.users = async () => {
  header("Users", () => go("home"));
  view.innerHTML = `<div class="center muted">Loading…</div>`;
  const users = (await B.listUsers()).sort((a, b) => (a.name || a.email).localeCompare(b.name || b.email));
  view.innerHTML = users.map(u => `<div class="card"><div class="user">
      <div><b>${esc(u.name || u.email)}</b> ${u.role === "admin" ? `<span class="pill">Admin</span>` : u.role === "manager" ? `<span class="pill p">Manager</span>` : ""} ${u.active === false ? `<span class="pill" style="background:#FFEBEE;color:#B71C1C">Blocked</span>` : ""}
      <div class="small muted">${esc(u.email)}${u.empCode ? " · " + esc(u.empCode) : ""}</div></div></div>
      ${u.uid !== me.uid ? `<div class="chips" style="margin-top:10px">
        <button class="chip" data-a="active" data-u="${u.uid}">${u.active === false ? "Unblock" : "Block"}</button>
        ${["user", "manager", "admin"].filter(r => r !== (u.role || "user")).map(r =>
          `<button class="chip" data-a="role" data-r="${r}" data-u="${u.uid}">${r === "admin" ? "Make admin" : r === "manager" ? "Make manager" : "Make user"}</button>`).join("")}
        <button class="chip" data-a="reset" data-u="${u.uid}">Send password reset</button></div>` : ""}</div>`).join("");
  view.onclick = async e => {
    const b = e.target.closest("[data-a]"); if (!b) return;
    const u = users.find(x => x.uid === b.dataset.u);
    try {
      if (b.dataset.a === "active") await B.updateProfile(u.uid, { active: u.active === false });
      if (b.dataset.a === "role") await B.updateProfile(u.uid, { role: b.dataset.r });
      if (b.dataset.a === "reset") { await B.resetPassword(u.email); toast("Reset link sent to " + u.email); return; }
      toast("Saved ✓"); screens.users();
    } catch (er) { toast(er.message, true); }
  };
  bar(`<button class="btn teal" id="add">＋ Add employee</button>`).querySelector("#add").onclick = () => go("adduser");
};

screens.adduser = () => {
  header("Add employee", () => go("users"));
  view.innerHTML = `<div class="card">
    <label>Full name</label><input id="nm">
    <label>E-mail (used to sign in)</label><input id="em" type="email" inputmode="email">
    <label>First password (they can change it)</label><input id="pw" type="text" value="${Math.random().toString(36).slice(2, 6)}${Math.floor(1000 + Math.random() * 9000)}">
    <div class="row"><div><label>Emp Code</label><input id="code" placeholder="e.g. AH"></div><div><label>Mobile</label><input id="ph" inputmode="tel"></div></div>
    <label>Role</label><div class="chips" id="role"></div>
    <p class="small muted" id="roleInfo"></p></div>
    <p class="small muted">Send the e-mail and first password to the employee (e.g. on WhatsApp) with the app link.</p>`;
  let role = "user";
  const info = { user: "Employee: own quotations, certificates and forecast.",
    manager: "Manager: like an employee + sees everyone's history (view only) and the team forecast. Cannot manage users.",
    admin: "Admin: everything, including users and clearing the history." };
  chips($("#role"), ["User", "Manager", "Admin"], "User", v => { role = v.toLowerCase(); $("#roleInfo").textContent = info[role]; });
  $("#roleInfo").textContent = info.user;
  bar(`<button class="btn teal" id="mk">Create account</button>`).querySelector("#mk").onclick = async () => {
    const em = $("#em").value.trim(), pw = $("#pw").value.trim(), nm = $("#nm").value.trim();
    if (!nm || !/@/.test(em)) return toast("Enter the name and a valid e-mail.", true);
    if (pw.length < 6) return toast("The password needs at least 6 characters.", true);
    busy(true, "Creating account…");
    try {
      await B.createUser(em, pw, { name: nm, empCode: $("#code").value.trim().toUpperCase(), phone: $("#ph").value.trim(), role });
      busy(false);
      const msg = `DEKA Eagle Generator (Version 17.0 Pro)\nLink: ${location.origin + location.pathname}\nE-mail: ${em}\nPassword: ${pw}\n(Change it in Profile after the first login.)`;
      view.innerHTML = `<div class="done"><div class="big">✅</div><h2 style="text-align:center">Account created</h2></div>
        <div class="card"><pre style="white-space:pre-wrap;margin:0;font:inherit">${esc(msg)}</pre></div>`;
      bar(`<button class="btn sec" id="b">Users</button><button class="btn green" id="s">Send to employee</button>`);
      $("#b").onclick = () => go("users");
      $("#s").onclick = async () => { try { await navigator.share({ text: msg }); } catch { await navigator.clipboard?.writeText(msg); toast("Copied – paste it in WhatsApp"); } };
    } catch (e) { busy(false); toast(e.message, true); }
  };
};

/* ═════════════════════════ START ═════════════════════════ */
(async () => {
  try { B = await getBackend(); }
  catch (e) { view.innerHTML = `<div class="note">Could not start: ${esc(e.message)}</div>`; return; }
  B.onAuth(async u => {
    busy(false);
    me = u; prof = null;
    if (!u) return go("login");
    busy(true, "Loading…");
    try {
      prof = await B.getProfile(u.uid);
      if (!prof) { await B.signOut(); busy(false); return toast("Your account is not set up yet – ask the admin.", true); }
      if (prof.active === false) { await B.signOut(); busy(false); return toast("Your account is blocked – contact the admin.", true); }
      L = await D.lists();
      busy(false); go("home");
    } catch (e) { busy(false); toast(e.message, true); view.innerHTML = `<div class="note">${esc(e.message)}</div>`; }
  });
  if ("serviceWorker" in navigator && !B.demo) navigator.serviceWorker.register("sw.js").catch(() => {});
})();
