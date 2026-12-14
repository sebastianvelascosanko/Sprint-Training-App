(() => {
"use strict";
const $ = id => document.getElementById(id);
const WD = ["Sunday","Monday","Tuesday","Wednesday","Thursday","Friday","Saturday"];
const MO = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
const MOL = ["January","February","March","April","May","June","July","August","September","October","November","December"];
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const parse = s => { const [y,m,d] = s.split("-").map(Number); return new Date(y, m-1, d); };
const iso = dt => `${dt.getFullYear()}-${String(dt.getMonth()+1).padStart(2,"0")}-${String(dt.getDate()).padStart(2,"0")}`;
const add = (s,n) => { const d = parse(s); d.setDate(d.getDate()+n); return iso(d); };
const monday = s => add(s, -((parse(s).getDay()+6)%7));
const fmt = s => { const d = parse(s); return `${WD[d.getDay()].slice(0,3)} ${d.getDate()} ${MO[d.getMonth()]}`; };
const fmtLong = s => { const d = parse(s); return `${d.getDate()} ${MOL[d.getMonth()]} ${d.getFullYear()}`; };
const now = iso(new Date());
const hash = s => { let h = 5381; for (let i = 0; i < s.length; i++) h = (h*33 ^ s.charCodeAt(i)) >>> 0; return h.toString(36); };

// ---------- storage ----------
const K = { plan: "to.plan.v1", me: "to.me.v1" };
const load = (k, f) => { try { const v = localStorage.getItem(k); return v ? JSON.parse(v) : f; } catch (e) { return f; } };
const save = (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { toast("Couldn't save on this phone. Storage may be full or blocked."); } };
let P = load(K.plan, null);           // {src:{kind,id,name,times}, data, checked, sig, seen:[]}
let ME = Object.assign({ group: null, edits: {}, own: [], done: {} }, load(K.me, {}));
const saveMe = () => save(K.me, ME);
const savePlan = () => save(K.plan, P);

// ---------- toast ----------
let tT = null;
function toast(text, btn, fn) {
  $("toastTxt").textContent = text;
  const b = $("toastBtn"); b.hidden = !btn; b.textContent = btn || "";
  b.onclick = () => { hideToast(); if (fn) fn(); };
  $("toast").hidden = false; clearTimeout(tT); tT = setTimeout(hideToast, btn ? 8000 : 4500);
}
function hideToast() { $("toast").hidden = true; }

// ---------- sheet loading ----------
let xP = null;
function loadX() {
  if (window.XLSX) return Promise.resolve(window.XLSX);
  return xP = xP || new Promise((ok, no) => {
    const sc = document.createElement("script"); sc.src = "vendor/xlsx.full.min.js";
    sc.onload = () => ok(window.XLSX); sc.onerror = () => { xP = null; no(new Error("Couldn't load the spreadsheet reader. Check the internet connection.")); };
    document.head.appendChild(sc);
  });
}
const sheetIdOf = u => { const s = String(u || "").trim(); const m = s.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]{20,})/); return m ? m[1] : (/^[a-zA-Z0-9_-]{30,}$/.test(s) ? s : ""); };
async function fetchSheet(id) {
  let res;
  try { res = await fetch(`https://docs.google.com/spreadsheets/d/${encodeURIComponent(id)}/export?format=xlsx`, { cache: "no-store" }); }
  catch (e) { throw new Error("Couldn't load the sheet. Check the internet connection, and that the sheet is shared as “Anyone with the link · Viewer”."); }
  const ct = res.headers.get("content-type") || "";
  if (!res.ok || /html/i.test(ct)) throw new Error("Google didn't hand out the sheet. It needs to be shared as “Anyone with the link · Viewer”.");
  const X = await loadX();
  return parsePlan(X.read(await res.arrayBuffer(), { type: "array" }), X, "");
}
async function readFile(f) { const X = await loadX(); return parsePlan(X.read(await f.arrayBuffer(), { type: "array" }), X, f.name); }

// compressed plan for links made from an uploaded file
const b64u = bytes => { let s = ""; for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000)); return btoa(s).replace(/\+/g,"-").replace(/\//g,"_").replace(/=+$/,""); };
const unb64u = s => { const b = atob(s.replace(/-/g,"+").replace(/_/g,"/")); const u = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) u[i] = b.charCodeAt(i); return u; };
async function pack(obj) {
  const slim = { v: 2, groups: obj.groups, days: obj.days, w: obj.w, ph: obj.ph };
  const st = new Blob([JSON.stringify(slim)]).stream().pipeThrough(new CompressionStream("deflate-raw"));
  return b64u(new Uint8Array(await new Response(st).arrayBuffer()));
}
async function unpack(s) {
  const st = new Blob([unb64u(s)]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
  return JSON.parse(await new Response(st).text());
}
const validPlan = x => x && Array.isArray(x.days) && x.days.length && Array.isArray(x.groups) && x.groups.length && x.w && typeof x.w === "object";
const sigOf = x => hash(JSON.stringify([x.groups, x.days, x.w, x.ph]));
const timesStr = t => Object.entries(t || {}).filter(([,v]) => v).map(([k,v]) => `${k}-${v.replace(":","")}`).join(",");
const timesParse = s => { const o = {}; for (const p of String(s || "").split(",")) { const m = p.match(/^([0-6])-(\d\d)(\d\d)$/); if (m) o[m[1]] = `${m[2]}:${m[3]}`; } return o; };

function setPlan(src, data, msg) {
  data.updated = data.updated || now;
  const seen = (P && P.seen) || [];
  P = { src, data, checked: new Date().toISOString(), sig: sigOf(data), seen };
  savePlan(); start(); if (msg) toast(msg);
}
async function refresh(quiet) {
  if (!P || P.src.kind !== "sheet") { if (!quiet) msgEl("mMsg", "This plan came from a file. Ask the coach for a new link to update it."); return; }
  if (!quiet) msgEl("mMsg", "Checking the coach's sheet…");
  try {
    const x = await fetchSheet(P.src.id);
    const changed = sigOf(x) !== P.sig;
    P.checked = new Date().toISOString();
    if (changed) { x.updated = now; P.data = x; P.sig = sigOf(x); savePlan(); start(); toast("The coach updated the plan. You're on the latest version."); }
    else savePlan();
    if (!quiet) msgEl("mMsg", changed ? "Updated to the coach's latest plan." : "You already have the latest plan.", "ok");
    renderSrc();
  } catch (e) { if (!quiet) msgEl("mMsg", e.message, "err"); }
}
function msgEl(id, t, kind) { const el = $(id); el.textContent = t || ""; el.className = "msg" + (kind ? " " + kind : ""); }

// ---------- views ----------
function view(v) {
  $("welcome").hidden = v !== "welcome"; $("app").hidden = v !== "app"; $("coach").hidden = v !== "coach";
  window.scrollTo(0, 0);
}

// ---------- calendar state ----------
let D = null, byDate = {}, first = "", last = "", G = {}, g = "", sel = now, LAST = "", editing = null;
function start() {
  D = P.data;
  byDate = Object.fromEntries(D.days.map(d => [d.d, d]));
  first = D.days[0].d; last = D.days[D.days.length-1].d;
  G = Object.fromEntries(D.groups);
  g = G[ME.group] ? ME.group : D.groups[0][0];
  if (sel < first || sel > last || !byDate[sel]) sel = now < first ? first : now > last ? last : (byDate[now] ? now : first);
  LAST = D.days.filter(d => { const p = (d.p && d.p[g]) || ""; return p && !/taper/i.test(p); }).map(d => d.d).pop() || last;
  $("groups").innerHTML = D.groups.map(([k,n]) => `<button data-g="${esc(k)}">${esc(n)}</button>`).join("");
  $("title").textContent = P.src.name || D.title || "Training plan";
  document.title = (P.src.name || D.title || "Training") + " · Training overview";
  $("pick").min = first; $("pick").max = last;
  editing = null;
  view("app"); render(); renderSrc();
}
const coachText = d => (d && d.p && d.p[g]) || "";
const ekey = s => `${g}|${s}`;
const prog = (d, s) => { const e = ME.edits[ekey(s || (d && d.d))]; return e ? e.text : coachText(d); };
const note = d => (d && d.n && d.n[g]) || "";
const comp = d => { const n = note(d), p = coachText(d); return n && (!p || /taper/i.test(p)) ? n : ""; };
const phase = w => (w != null && D.ph && D.ph[w]) || "";
const timeOf = (d, s) => { const t = coachText(d).trim(); if (!t || comp(d) || /^fri$|god jul/i.test(t)) return ""; return (P.src.times || {})[parse(s).getDay()] || ""; };
const ownOn = s => ME.own.filter(o => o.date === s || (o.weekly && s > o.date && parse(s).getDay() === parse(o.date).getDay() && !(o.skip || []).includes(s)));

function tags(d, s) {
  const t = prog(d, s), out = [];
  if (comp(d)) out.push(["Meet","c"]);
  if (/taper/i.test(t)) out.push(["Taper",""]);
  else if (/^fri$|god jul/i.test(t.trim())) out.push(["Off",""]);
  else {
    if (/test/i.test(t)) out.push(["Test",""]);
    const run = t.replace(/\+?\s*(easy )?weight\b/ig,"").replace(/vægt test/ig,"").replace(/mobility and/i,"").trim();
    if (/plyo/i.test(t)) out.push(["Plyo",""]);
    if (/mobility/i.test(t)) out.push(["Mob",""]);
    if (run && !/^(plyo|easy)?$/i.test(run) && !/sprint test/i.test(t)) out.push(["Track",""]);
    if (/weight/i.test(t)) out.push(["Lift",""]);
  }
  if (ownOn(s).length) out.push(["Own","o"]);
  if (!out.length) out.push([s > LAST ? "—" : "Rest",""]);
  return out;
}

const GL = [
 [/P\.\s?\d+\s*sek|P\.\d+\b|p\.\s?\d/i,"P.","Rest. P.1 is 1 min, P.10 is 10 min, P.30 sek is 30 seconds. With splits, the small P is the rest inside the split and the last P is between sets."],
 [/split/i,"Split","Run the first distance, rest briefly, then run the second. 300m (200m-100m P.30 sek) = 200m, 30 sec rest, 100m."],
 [/wicket/i,"Wickets","Mini-hurdles laid out to set stride length and rhythm."],
 [/fly/i,"30m fly (35+30m)","35m build-up, then 30m at top speed."],
 [/fartleg/i,"Fartleg","Fartlek: a continuous run with speed changes."],
 [/\bOS\b/,"OS","Overspeed — svingløb (running the bend)."],
 [/SFS/,"SFS","Speed – float – speed: fast, relax but keep the pace, fast again."],
 [/skip-skip/i,"Skip-skip hurdles","Skipping drill over hurdles."],
 [/rythme/i,"Rythme","Rhythm runs over wickets or hurdles at a steady stride pattern."],
 [/sled/i,"Sled","Sled pulls for acceleration."],
 [/medball/i,"Medballs","Medicine ball throws."],
 [/vægt test/i,"Vægt test","Weight test day: max-strength testing."],
 [/(<|\d)\s*65%|\(\d+-?\d*%\)|\(\d+%/,"%","Running effort as a share of your max speed."],
 [/\bfod\b/i,"Fod","Feet: the hurdle spacing to use."],
 [/^fri$/i,"Fri","Day off."]
];
function setsTxt(s) {
  if (/^\d+(\/\d+)+$/.test(s)) { const a = s.split("/"); return a.every(x => x === a[0]) ? `${a.length} × ${a[0]}` : a.join(", "); }
  return s.replace(/sek/,"sec").replace(/(\d)\s*x\s*/,"$1 × ");
}
function weights(d, s) {
  const t = prog(d, s), dow = parse(s).getDay(), W = D.w[String(dow)];
  if (!W || !/weight/i.test(t)) return "";
  const L = W[d.c] ? d.c : Object.keys(W)[0], S = W[L];
  const blocks = {}; S.ex.forEach(e => { const b = e[0].replace(/[A-Z]$/,""); (blocks[b] = blocks[b] || []).push(e); });
  const easy = /easy/i.test(t) ? `<p class="note">Today says “easy weight”: same exercises, keep it light.</p>` : "";
  const noL = d.c === L ? "" : `<p class="note">This week has no ${d.c ? esc(d.c) + " version" : "letter"} in the sheet, so version ${esc(L)} is shown.</p>`;
  return `<section><h3>${esc(WD[dow])} ${esc(L)} weights <small>${S.ex.length} exercises</small></h3>${easy}${noL}
  ${Object.entries(blocks).map(([n, ex]) => `<div class="blk">${ex.length > 1 ? `<div class="bl">Block ${esc(n)}: back to back</div>` : ""}
   ${ex.map(e => `<div class="ex"><span class="id">${esc(e[0])}</span><span class="nm">${esc(e[1])}</span><span class="rp">${esc(setsTxt(e[2]))}</span>
     ${(e[3]||e[4]||e[5]) ? `<span class="dt">${e[3] ? `<span class="ld">${esc(e[3])}</span>` : ""}${e[4] ? `<span>${esc(e[4])}</span>` : ""}${e[5] ? `<span>${esc(e[5])}</span>` : ""}</span>` : ""}</div>`).join("")}</div>`).join("")}
  </section>`;
}
function mobility(d, s) {
  const t = prog(d, s), dow = parse(s).getDay(), W = D.w[String(dow)];
  if (!W || !/weight|mobility|plyo/i.test(t) || /vægt test/i.test(t)) return "";
  const L = W[d.c] && W[d.c].mob.length ? d.c : Object.keys(W).find(k => W[k].mob.length);
  if (!L) return "";
  return `<section><h3>Mobility <small>from the ${esc(WD[dow])} tab</small></h3><div class="mob">${W[L].mob.map(m => `<span>${esc(m[0])}${m[1] ? " · " + esc(m[1]) + " reps" : ""}</span>`).join("")}</div></section>`;
}

function renderNext() {
  const up = D.days.filter(d => d.d >= now && comp(d)).filter((d,i,a) => !i || comp(a[i-1]) !== comp(d) || add(a[i-1].d,1) !== d.d);
  const el = $("next");
  if (!up.length) { el.hidden = true; return; }
  el.hidden = false; const n = up[0], days = Math.round((parse(n.d) - parse(now)) / 864e5);
  el.innerHTML = `Next meet<b>${esc(comp(n))}</b>${esc(fmt(n.d))} · ${days ? days + " days" : "today"}`;
}
function render() {
  document.querySelectorAll("#groups button").forEach(b => b.setAttribute("aria-pressed", b.dataset.g === g));
  $("sub").textContent = `${G[g]} · day by day`;
  const m = monday(sel), wd = byDate[sel] || byDate[m] || byDate[add(m,6)];
  $("wkTitle").textContent = wd && wd.w != null ? `Week ${wd.w}${wd.c ? " · " + wd.c + " week" : ""}` : "Week";
  $("wkSub").textContent = `${fmt(m)} – ${fmt(add(m,6))}${wd && phase(wd.w) ? " · " + phase(wd.w) : ""}`;
  $("prev").disabled = m <= first; $("nextW").disabled = add(m,7) > last; $("pick").value = sel;
  $("days").innerHTML = [0,1,2,3,4,5,6].map(i => {
    const s = add(m,i), d = byDate[s], dt = parse(s), tm = d ? timeOf(d,s) : "";
    return `<button class="day${s === now ? " today" : ""}" data-d="${s}" aria-pressed="${s === sel}" ${d ? "" : "disabled"} aria-label="${esc(WD[dt.getDay()] + " " + dt.getDate() + " " + MO[dt.getMonth()])}">
      ${ME.done[s] ? `<span class="chk" aria-label="done">✓</span>` : ""}
      <span class="dn">${WD[dt.getDay()].slice(0,3)}</span><span class="dd">${dt.getDate()}</span>${tm ? `<span class="tm">${tm}</span>` : ""}
      <span class="tg">${d ? tags(d,s).map(t => `<span class="pip ${t[1]}">${esc(t[0])}</span>`).join("") : ""}</span></button>`;
  }).join("");
  renderDetail(); renderNext(); renderFoot();
}

function ownCard(o, s) {
  if (editing && editing.kind === "own" && editing.id === o.id) return ownForm(o, s);
  return `<div class="own"><div class="ot"><b>${esc(o.title)}</b>${o.time ? `<span>${esc(o.time)}</span>` : ""}${o.weekly ? `<span>Every ${esc(WD[parse(o.date).getDay()])}</span>` : ""}</div>
    ${o.details ? `<p>${esc(o.details)}</p>` : ""}
    <div class="row"><button class="btn ghost sm" data-act="own-edit" data-id="${esc(o.id)}">Edit</button>
    ${o.weekly ? `<button class="btn ghost sm" data-act="own-skip" data-id="${esc(o.id)}">Remove this day</button><button class="btn ghost sm" data-act="own-del" data-id="${esc(o.id)}">Remove all weeks</button>`
               : `<button class="btn ghost sm" data-act="own-del" data-id="${esc(o.id)}">Remove</button>`}</div></div>`;
}
function ownForm(o, s) {
  o = o || { title: "", time: "", details: "", weekly: false };
  return `<form class="form" data-form="own" data-id="${esc(o.id || "")}">
    <label class="f">What<input name="title" required maxlength="80" value="${esc(o.title)}" placeholder="Gym: upper body"></label>
    <div class="grid2"><label class="f">Time (optional)<input name="time" type="time" value="${esc(o.time)}"></label>
    <label class="ck"><input name="weekly" type="checkbox" ${o.weekly ? "checked" : ""}> Repeat every ${esc(WD[parse(o.date || s).getDay()])}</label></div>
    <label class="f">Details (optional)<textarea name="details" maxlength="2000" placeholder="Exercises, sets, notes">${esc(o.details)}</textarea></label>
    <div class="row"><button class="btn" type="submit">Save</button><button class="btn ghost" type="button" data-act="cancel">Cancel</button></div></form>`;
}
function renderDetail() {
  const d = byDate[sel], dt = parse(sel), c = comp(d), ct = coachText(d), e = ME.edits[ekey(sel)], t = prog(d, sel);
  const nt = note(d) && !c ? note(d) : "";
  let run = t.replace(/\s*\+\s*weight\s*$/i,"").replace(/^weight$/i,"").replace(/^mobility and easy weight$/i,"Mobility").trim();
  if (/^god jul$/i.test(run)) run = "God jul: Christmas Eve, no session.";
  if (/^fri$/i.test(run)) run = "Fri: day off.";
  const gl = GL.filter(x => x[0].test(t + " " + nt));
  const w = weights(d, sel), mb = mobility(d, sel), own = ownOn(sel);
  let body = "";
  if (!ME.group && D.groups.length > 1) body += `<div class="comp"><b>Which group are you in?</b>Tap your group at the top. The app remembers it.</div>`;
  if (c) body += `<div class="comp"><b>${esc(c)}</b>Competition day</div>`;
  if (editing && editing.kind === "coach") {
    body += `<form class="form" data-form="coach"><label class="f">Your version of today's session<textarea name="text" maxlength="2000">${esc(t)}</textarea></label>
      <p class="note">Coach's version: ${esc(ct)}</p>
      <div class="row"><button class="btn" type="submit">Save</button><button class="btn ghost" type="button" data-act="cancel">Cancel</button></div></form>`;
  } else if (ct) {
    if (!run && !e) body += `<div class="row" style="margin-top:0"><button class="btn ghost sm" data-act="coach-edit">Edit today's session for me</button></div>`;
    else body += `<section><h3>${/warm up|sprint test|fartleg/i.test(t) ? "Track session" : "Session"}${e ? " <small>edited by you</small>" : ""}</h3>
      ${run ? `<div class="run${e ? " mine" : ""}">${esc(run)}</div>` : ""}
      ${e ? `<p class="note">Coach's version: ${esc(ct)}</p>` : ""}
      ${nt ? `<p class="note">Coach's note: ${esc(nt)}</p>` : ""}
      ${gl.length ? `<ul class="gl">${gl.map(x => `<li><b>${esc(x[1])}</b>: ${esc(x[2])}</li>`).join("")}</ul>` : ""}
      <div class="row"><button class="btn ghost sm" data-act="coach-edit">Edit for me</button>${e ? `<button class="btn ghost sm" data-act="coach-reset">Back to coach's version</button>` : ""}</div></section>`;
  }
  body += w + mb;
  if (own.length || (editing && editing.kind === "new")) {
    body += `<section><h3>My own training</h3><div style="display:grid;gap:10px">${own.map(o => ownCard(o, sel)).join("")}${editing && editing.kind === "new" ? ownForm({ date: sel }, sel) : ""}</div></section>`;
  }
  if (!ct && !w && !c && !own.length && !(editing && editing.kind === "new")) body += `<div class="empty">${sel > LAST ? `Nothing in the coach's sheet for this day yet. The plan is filled in through ${esc(fmtLong(LAST))}.` : "Rest day."}</div>`;
  if (!(editing && editing.kind === "new")) body += `<div class="row"><button class="btn" data-act="own-new">Add my own training</button></div>`;
  $("detail").innerHTML = `<div class="head"><h2>${esc(WD[dt.getDay()])} ${dt.getDate()} ${esc(MO[dt.getMonth()])}</h2>
    ${timeOf(d, sel) ? `<span class="time">${timeOf(d, sel)}</span>` : ""}<span class="meta">${esc(G[g])}${sel === now ? " · today" : ""}</span>
    <label class="ck done"><input type="checkbox" id="doneCk" ${ME.done[sel] ? "checked" : ""}> Done</label></div>${body}`;
  const f = $("detail").querySelector("form input, form textarea"); if (f && editing) f.focus();
}
function renderFoot() {
  $("foot").textContent = `${G[g]} is filled in through ${fmtLong(LAST)}. Your own changes are saved on this device.`;
}
function renderSrc() {
  if (!P) return;
  const when = P.checked ? new Date(P.checked) : null;
  $("srcInfo").textContent = P.src.kind === "sheet"
    ? `“${P.src.name || D.title || "Training plan"}” comes from the coach's Google Sheet and updates itself when the coach changes it.${when ? " Last checked " + when.toLocaleString() + "." : ""}`
    : `“${P.src.name || "Training plan"}” came as a file from the coach. A new link from the coach replaces it; your own changes stay.`;
  $("refresh").hidden = P.src.kind !== "sheet";
}

// ---------- events: calendar ----------
$("groups").addEventListener("click", e => { const b = e.target.closest("button"); if (!b) return; ME.group = b.dataset.g; saveMe(); start(); });
$("days").addEventListener("click", e => { const b = e.target.closest(".day"); if (!b || b.disabled) return; sel = b.dataset.d; editing = null; render(); });
$("prev").addEventListener("click", () => { sel = add(sel,-7); if (sel < first) sel = first; editing = null; render(); });
$("nextW").addEventListener("click", () => { sel = add(sel,7); if (sel > last) sel = last; editing = null; render(); });
$("todayBtn").addEventListener("click", () => { sel = now < first ? first : now > last ? last : now; editing = null; render(); });
$("pick").addEventListener("change", e => { const v = e.target.value; if (byDate[v]) { sel = v; editing = null; render(); } });
document.addEventListener("keydown", e => {
  if (/INPUT|TEXTAREA|SELECT/.test(e.target.tagName) || $("app").hidden) return;
  if (e.key === "ArrowLeft" || e.key === "ArrowRight") { const n = add(sel, e.key === "ArrowLeft" ? -1 : 1); if (byDate[n]) { sel = n; editing = null; render(); } }
});
$("detail").addEventListener("change", e => {
  if (e.target.id === "doneCk") { if (e.target.checked) ME.done[sel] = true; else delete ME.done[sel]; saveMe(); render(); }
});
$("detail").addEventListener("click", e => {
  const b = e.target.closest("[data-act]"); if (!b) return;
  const act = b.dataset.act, id = b.dataset.id, o = ME.own.find(x => x.id === id);
  if (act === "cancel") { editing = null; renderDetail(); }
  else if (act === "coach-edit") { editing = { kind: "coach" }; renderDetail(); }
  else if (act === "coach-reset") { const k = ekey(sel), old = ME.edits[k]; delete ME.edits[k]; saveMe(); render(); toast("Back to the coach's version.", "Undo", () => { ME.edits[k] = old; saveMe(); render(); }); }
  else if (act === "own-new") { editing = { kind: "new" }; renderDetail(); }
  else if (act === "own-edit" && o) { editing = { kind: "own", id }; renderDetail(); }
  else if (act === "own-del" && o) { const i = ME.own.indexOf(o); ME.own.splice(i,1); saveMe(); render(); toast(`Removed “${o.title}”.`, "Undo", () => { ME.own.splice(i,0,o); saveMe(); render(); }); }
  else if (act === "own-skip" && o) { o.skip = (o.skip || []).concat(sel); saveMe(); render(); toast("Removed for this day.", "Undo", () => { o.skip = o.skip.filter(x => x !== sel); saveMe(); render(); }); }
});
$("detail").addEventListener("submit", e => {
  e.preventDefault(); const f = e.target, fd = new FormData(f);
  if (f.dataset.form === "coach") {
    const text = String(fd.get("text") || "").trim(), k = ekey(sel);
    if (!text || text === coachText(byDate[sel])) delete ME.edits[k]; else ME.edits[k] = { text };
  } else if (f.dataset.form === "own") {
    const title = String(fd.get("title") || "").trim(); if (!title) return;
    const vals = { title, time: String(fd.get("time") || ""), details: String(fd.get("details") || "").trim(), weekly: !!fd.get("weekly") };
    const o = ME.own.find(x => x.id === f.dataset.id);
    if (o) Object.assign(o, vals); else ME.own.push(Object.assign({ id: Date.now().toString(36) + Math.random().toString(36).slice(2,6), date: sel, skip: [] }, vals));
  }
  editing = null; saveMe(); render();
});

// ---------- menu ----------
$("menuBtn").addEventListener("click", () => { const m = $("menu"), open = m.hidden; m.hidden = !open; $("menuBtn").setAttribute("aria-expanded", open); if (open) { renderSrc(); m.scrollIntoView({ behavior: "smooth", block: "start" }); } });
$("refresh").addEventListener("click", () => refresh(false));
$("openCoach").addEventListener("click", openCoach);
$("exportMe").addEventListener("click", async () => {
  const txt = JSON.stringify({ app: "training-overview", me: ME });
  try { await navigator.clipboard.writeText(txt); msgEl("meMsg", "Backup copied. Paste it somewhere safe, like a note or a message to yourself.", "ok"); }
  catch (e) { $("importBox").hidden = false; $("importTxt").value = txt; $("importTxt").select(); msgEl("meMsg", "Copy the text in the box and keep it somewhere safe."); }
});
$("importMe").addEventListener("click", () => { $("importBox").hidden = false; $("importTxt").value = ""; $("importTxt").focus(); });
$("importCancel").addEventListener("click", () => { $("importBox").hidden = true; });
$("importDo").addEventListener("click", () => {
  try { const x = JSON.parse($("importTxt").value); const me = x.me || x; if (!me || typeof me !== "object" || !Array.isArray(me.own)) throw 0;
    const old = ME; ME = Object.assign({ group: null, edits: {}, own: [], done: {} }, me); saveMe(); $("importBox").hidden = true; start();
    toast("Backup restored.", "Undo", () => { ME = old; saveMe(); start(); });
  } catch (e) { msgEl("meMsg", "That doesn't look like a backup from this app.", "err"); }
});
let installEvt = null;
window.addEventListener("beforeinstallprompt", e => { e.preventDefault(); installEvt = e; $("installBtn").hidden = false; });
$("installBtn").addEventListener("click", async () => { if (!installEvt) return; installEvt.prompt(); await installEvt.userChoice; installEvt = null; $("installBtn").hidden = true; });
if (matchMedia("(display-mode: standalone)").matches || navigator.standalone) $("installHelp").textContent = "You're using the installed app.";

// ---------- welcome ----------
$("wOpen").addEventListener("click", () => {
  const v = $("wLink").value.trim(); if (!v) return;
  let u = null; try { u = new URL(v); } catch (e) {}
  if (u && (u.searchParams.get("s") || u.searchParams.get("d"))) { location.href = location.pathname + u.search; return; }
  const id = sheetIdOf(v);
  if (id) { location.href = location.pathname + "?s=" + encodeURIComponent(id); return; }
  msgEl("wMsg", "That isn't a plan link. Copy the whole link your coach posted and paste it here.", "err");
});
$("wCoach").addEventListener("click", openCoach);

// ---------- coach ----------
let cPlan = null, cKind = "", cId = "";
function openCoach() {
  view("coach");
  const t = (P && P.src.times) || {};
  $("cTimes").innerHTML = [1,2,3,4,5,6,0].map(i => `<label>${WD[i]}<input type="time" data-dow="${i}" value="${esc(t[i] || "")}"></label>`).join("");
  if (P && P.src.kind === "sheet" && !$("cLink").value) $("cLink").value = `https://docs.google.com/spreadsheets/d/${P.src.id}/edit`;
}
$("coachClose").addEventListener("click", () => { if (P) { view("app"); } else view("welcome"); });
function showCoachPlan(x, kind, id, name) {
  cPlan = x; cKind = kind; cId = id;
  const wd = Object.keys(x.w).map(k => WD[+k]).join(", ") || "none";
  const lastP = x.days.filter(d => Object.values(d.p).some(p => p && !/taper/i.test(p))).map(d => d.d).pop() || x.days[x.days.length-1].d;
  const meets = [...new Set(x.days.flatMap(d => Object.entries(d.n).filter(([k]) => !d.p[k] || /taper/i.test(d.p[k])).map(e => e[1])))];
  $("cSum").innerHTML = `<b>Found</b><br>Groups: ${esc(x.groups.map(e => e[1]).join(", "))}<br>
    Dates: ${esc(fmtLong(x.days[0].d))} – ${esc(fmtLong(x.days[x.days.length-1].d))}, filled in through ${esc(fmtLong(lastP))}<br>
    Weights days: ${esc(wd)}<br>Meets: ${esc(meets.join(", ") || "none found")}`;
  if (!$("cName").value) $("cName").value = name || (P && P.src.name) || "Training plan";
  $("cStep2").hidden = false; $("cOut").hidden = true;
}
$("cLoad").addEventListener("click", async () => {
  const id = sheetIdOf($("cLink").value);
  if (!id) { msgEl("cMsg", "Paste the link of the Google Sheet (it contains /spreadsheets/d/…).", "err"); return; }
  msgEl("cMsg", "Loading the sheet…"); $("cLoad").disabled = true;
  try { const x = await fetchSheet(id); showCoachPlan(x, "sheet", id, ""); msgEl("cMsg", "Sheet loaded.", "ok"); }
  catch (e) { msgEl("cMsg", e.message, "err"); }
  $("cLoad").disabled = false;
});
$("cFile").addEventListener("change", async e => {
  const f = e.target.files[0]; e.target.value = ""; if (!f) return;
  msgEl("cMsg", "Reading " + f.name + "…");
  try { const x = await readFile(f); showCoachPlan(x, "data", "", x.title); msgEl("cMsg", "File read. Links made from a file don't update by themselves: share the Google Sheet link if you can.", "ok"); }
  catch (err) { msgEl("cMsg", "Couldn't read that file: " + (err && err.message || err), "err"); }
});
async function makeLink() {
  const times = {}; document.querySelectorAll("#cTimes input").forEach(i => { if (i.value) times[i.dataset.dow] = i.value; });
  const name = $("cName").value.trim();
  const base = location.origin + location.pathname;
  const q = new URLSearchParams();
  if (cKind === "sheet") q.set("s", cId); else q.set("d", await pack(cPlan));
  if (name) q.set("n", name);
  const ts = timesStr(times); if (ts) q.set("t", ts);
  return base + "?" + q.toString();
}
$("cMake").addEventListener("click", async () => {
  if (!cPlan) return;
  const url = await makeLink();
  $("cUrl").value = url; $("cOut").hidden = false;
  $("cShare").hidden = !navigator.share;
  $("cNote").textContent = cKind === "sheet"
    ? "This link stays the same. When you change the sheet, athletes' apps update when they next open with internet. Re-post it any time."
    : (url.length > 6000 ? "This link is long because the whole plan is inside it. If Facebook cuts it off, share the Google Sheet way instead." : "The whole plan is inside this link. When the plan changes, make and post a new link.");
});
$("cCopy").addEventListener("click", async () => {
  try { await navigator.clipboard.writeText($("cUrl").value); toast("Link copied. Paste it in your Facebook post or Messenger."); }
  catch (e) { $("cUrl").select(); toast("Select the link and copy it."); }
});
$("cShare").addEventListener("click", () => { navigator.share({ title: $("cName").value || "Training plan", text: "Our training plan", url: $("cUrl").value }).catch(() => {}); });
$("cTry").addEventListener("click", async () => { if (!cPlan) return; location.href = await makeLink(); });

// ---------- boot ----------
async function boot() {
  const q = new URLSearchParams(location.search);
  const s = q.get("s"), d = q.get("d"), n = q.get("n") || "", t = timesParse(q.get("t"));
  if (s || d) {
    const key = s ? "s:" + s : "d:" + hash(d);
    const src = s ? { kind: "sheet", id: s, name: n, times: t } : { kind: "data", name: n, times: t };
    if (P && validPlan(P.data) && P.src.kind === "sheet" && s && P.src.id === s) {
      P.src.name = n || P.src.name; if (q.has("t")) P.src.times = t; savePlan(); start(); refresh(true); return;
    }
    if (P && validPlan(P.data) && d && (P.seen || []).includes(key)) { start(); return; }
    view("welcome"); msgEl("wMsg", "Loading the plan from your coach…");
    try {
      const x = s ? await fetchSheet(s) : await unpack(d);
      if (!validPlan(x)) throw new Error("This link doesn't contain a plan.");
      const had = !!P;
      setPlan(src, x, had ? "Loaded the coach's plan. Your own changes are kept." : "");
      P.seen = (P.seen || []).concat(key).slice(-20); savePlan();
    } catch (e) {
      if (P && validPlan(P.data)) { start(); toast(e.message); }
      else msgEl("wMsg", e.message, "err");
    }
    return;
  }
  if (P && validPlan(P.data)) { start(); if (P.src.kind === "sheet") refresh(true); }
  else view("welcome");
}
boot();
if ("serviceWorker" in navigator && location.protocol === "https:") navigator.serviceWorker.register("sw.js").catch(() => {});
document.addEventListener("visibilitychange", () => {
  if (document.visibilityState === "visible" && P && P.src.kind === "sheet" && Date.now() - new Date(P.checked || 0) > 30 * 60e3) refresh(true);
});
})();
