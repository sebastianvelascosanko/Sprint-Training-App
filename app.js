(() => {
"use strict";
const $ = id => document.getElementById(id);
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const cap = s => s ? s.charAt(0).toUpperCase() + s.slice(1) : s;
const parse = s => { const [y,m,d] = s.split("-").map(Number); return new Date(y, m-1, d); };
const iso = dt => `${dt.getFullYear()}-${String(dt.getMonth()+1).padStart(2,"0")}-${String(dt.getDate()).padStart(2,"0")}`;
const add = (s,n) => { const d = parse(s); d.setDate(d.getDate()+n); return iso(d); };
const monday = s => add(s, -((parse(s).getDay()+6)%7));
const now = iso(new Date());
const hash = s => { let h = 5381; for (let i = 0; i < s.length; i++) h = (h*33 ^ s.charCodeAt(i)) >>> 0; return h.toString(36); };

// ---------- storage ----------
const K = { plan: "to.plan.v1", me: "to.me.v1", lang: "to.lang" };
const load = (k, f) => { try { const v = localStorage.getItem(k); return v ? JSON.parse(v) : f; } catch (e) { return f; } };
const save = (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { toast(T("tNoSave")); } };
let P = load(K.plan, null);           // {src:{kind,id,name,times}, data, checked, sig, seen:[]}
let ME = Object.assign({ group: null, edits: {}, own: [], done: {} }, load(K.me, {}));
const saveMe = () => save(K.me, ME);
const savePlan = () => save(K.plan, P);

// ---------- language ----------
let lang = load(K.lang, null) || (/^da\b|^da-|^nb|^no/i.test(navigator.language || "") ? "da" : "en");
if (!window.I18N[lang]) lang = "en";
function T(k, v) {
  const s = (window.I18N[lang] || {})[k] ?? window.I18N.en[k] ?? k;
  if (typeof s !== "string") return s;
  return s.replace(/\{(\w+)\}/g, (m, n) => n === "Wd" && v && v.wd != null ? cap(v.wd) : (v && v[n] != null ? v[n] : m));
}
const wdN = i => T("wd")[i];
const dayHead = s => { const d = parse(s); return T("dayHead", { wd: wdN(d.getDay()), d: d.getDate(), mo: T("mo")[d.getMonth()] }); };
const dayShort = s => { const d = parse(s); return T("dayShort", { wds: T("wds")[d.getDay()], d: d.getDate(), mo: T("mo")[d.getMonth()] }); };
const dateLong = s => { const d = parse(s); return T("dateLong", { d: d.getDate(), mol: T("mol")[d.getMonth()], y: d.getFullYear() }); };
const range = (a, b) => T("range", { a: dayShort(a), b: dayShort(b) });
function applyStatic() {
  document.documentElement.lang = lang;
  document.querySelectorAll("[data-t]").forEach(el => { el.textContent = T(el.dataset.t); });
  document.querySelectorAll("[data-th]").forEach(el => { el.innerHTML = T(el.dataset.th); }); // fixed, trusted text from i18n.js
  document.querySelectorAll("[data-ta]").forEach(el => { el.setAttribute("aria-label", T(el.dataset.ta)); });
  document.querySelectorAll("[data-lang]").forEach(b => b.setAttribute("aria-pressed", b.dataset.lang === lang));
  if (matchMedia("(display-mode: standalone)").matches || navigator.standalone) $("installHelp").textContent = T("installed");
}
function setLang(l) { if (!window.I18N[l]) return; lang = l; save(K.lang, l); applyStatic(); if (D && !$("app").hidden) { render(); renderSrc(); if (!$("season").hidden) renderSeason(); } if (!$("coach").hidden) coachTimes(); }
document.addEventListener("click", e => { const b = e.target.closest("[data-lang]"); if (b) setLang(b.dataset.lang); });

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
    sc.onload = () => ok(window.XLSX); sc.onerror = () => { xP = null; no(new Error(T("eReader"))); };
    document.head.appendChild(sc);
  });
}
const sheetIdOf = u => { const s = String(u || "").trim(); const m = s.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]{20,})/); return m ? m[1] : (/^[a-zA-Z0-9_-]{30,}$/.test(s) ? s : ""); };
async function fetchSheet(id) {
  let res;
  try { res = await fetch(`https://docs.google.com/spreadsheets/d/${encodeURIComponent(id)}/export?format=xlsx`, { cache: "no-store" }); }
  catch (e) { throw new Error(T("eFetch")); }
  const ct = res.headers.get("content-type") || "";
  if (!res.ok || /html/i.test(ct)) throw new Error(T("ePrivate"));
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
  if (!P || P.src.kind !== "sheet") { if (!quiet) msgEl("mMsg", T("rFile")); return; }
  if (!quiet) msgEl("mMsg", T("rChecking"));
  try {
    const x = await fetchSheet(P.src.id);
    const changed = sigOf(x) !== P.sig;
    P.checked = new Date().toISOString();
    if (changed) { x.updated = now; P.data = x; P.sig = sigOf(x); savePlan(); start(); toast(T("tUpdated")); }
    else savePlan();
    if (!quiet) msgEl("mMsg", changed ? T("rUpdated") : T("rLatest"), "ok");
    renderSrc();
  } catch (e) { if (!quiet) msgEl("mMsg", e.message, "err"); }
}
function msgEl(id, t, kind) { const el = $(id); el.textContent = t || ""; el.className = "msg" + (kind ? " " + kind : ""); }

// ---------- views ----------
function view(v) {
  $("welcome").hidden = v !== "welcome"; $("app").hidden = v !== "app"; $("coach").hidden = v !== "coach";
  window.scrollTo(0, 0);
}
function panel(id, open) {
  for (const p of ["menu", "season"]) {
    const on = p === id ? open : false;
    $(p).hidden = !on; $(p + "Btn").setAttribute("aria-expanded", on);
  }
  if (open && id === "season") renderSeason();
  if (open && id === "menu") renderSrc();
  if (open) $(id).scrollIntoView({ block: "start" });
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
  const gb = D.groups.map(([k,n]) => `<button class="chip" data-g="${esc(k)}">${esc(gName(k))}</button>`).join("");
  $("groups").innerHTML = gb; $("groups2").innerHTML = gb;
  $("pick").min = first; $("pick").max = last;
  editing = null;
  view("app"); render(); renderSrc();
  if (!$("season").hidden) renderSeason();
}
const gName = k => T("grp")[k] || G[k] || k;
const planName = () => P.src.name || D.title || T("planDefault");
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
  return out.map(([k, c]) => [T("tags")[k] || k, c]);
}

const GL = [
 [/P\.\s?\d+\s*sek|P\.\d+\b|p\.\s?\d/i,"P.","P"], [/split/i,"Split","split"], [/wicket/i,"Wickets","wicket"],
 [/fly/i,"30m fly (35+30m)","fly"], [/fartleg/i,"Fartleg","fartleg"], [/\bOS\b/,"OS","os"], [/SFS/,"SFS","sfs"],
 [/skip-skip/i,"Skip-skip","skip"], [/rythme/i,"Rythme","rythme"], [/sled/i,"Sled","sled"], [/medball/i,"Medballs","medball"],
 [/vægt test/i,"Vægt test","vtest"], [/(<|\d)\s*65%|\(\d+-?\d*%\)|\(\d+%/,"%","pct"], [/\bfod\b/i,"Fod","fod"], [/^fri$/i,"Fri","fri"]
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
  const easy = /easy/i.test(t) ? `<p class="note">${esc(T("easy"))}</p>` : "";
  const noL = d.c === L ? "" : `<p class="note">${esc(T("noLetter", { x: d.c ? T("lVersion", { l: d.c }) : T("letter"), l: L }))}</p>`;
  return `<section><h3>${esc(T("weights", { wd: wdN(dow), l: L }))} <small>${esc(T("nEx", { n: S.ex.length }))}</small></h3>${easy}${noL}
  ${Object.entries(blocks).map(([n, ex]) => `<div class="blk">${ex.length > 1 ? `<div class="bl">${esc(T("block", { n }))}</div>` : ""}
   ${ex.map(e => `<div class="ex"><span class="id">${esc(e[0])}</span><span class="nm">${esc(e[1])}</span><span class="rp">${esc(setsTxt(e[2]))}</span>
     ${(e[3]||e[4]||e[5]) ? `<span class="dt">${e[3] ? `<span class="ld">${esc(e[3])}</span>` : ""}${e[4] ? `<span>${esc(e[4])}</span>` : ""}${e[5] ? `<span>${esc(e[5])}</span>` : ""}</span>` : ""}</div>`).join("")}</div>`).join("")}
  </section>`;
}
function mobility(d, s) {
  const t = prog(d, s), dow = parse(s).getDay(), W = D.w[String(dow)];
  if (!W || !/weight|mobility|plyo/i.test(t) || /vægt test/i.test(t)) return "";
  const L = W[d.c] && W[d.c].mob.length ? d.c : Object.keys(W).find(k => W[k].mob.length);
  if (!L) return "";
  return `<section><h3>${esc(T("mobility"))} <small>${esc(T("fromTab", { wd: wdN(dow) }))}</small></h3><div class="mob">${W[L].mob.map(m => `<span>${esc(m[0])}${m[1] ? " · " + esc(T("reps", { n: m[1] })) : ""}</span>`).join("")}</div></section>`;
}

function nextMeet() {
  const up = D.days.filter(d => d.d >= now && comp(d)).filter((d,i,a) => !i || comp(a[i-1]) !== comp(d) || add(a[i-1].d,1) !== d.d);
  if (!up.length) return "";
  const n = up[0], days = Math.round((parse(n.d) - parse(now)) / 864e5);
  return T("nextMeet", { m: comp(n), n: days ? T("nDays", { n: days }) : T("isToday") });
}
function render() {
  document.querySelectorAll("[data-g]").forEach(b => b.setAttribute("aria-pressed", b.dataset.g === g));
  $("title").textContent = planName();
  document.title = planName() + " · " + T("appName");
  const nm = nextMeet();
  $("sub").innerHTML = `${esc(gName(g))}${nm ? `<span class="meet">${esc(nm)}</span>` : ""}`;
  $("pickBox").hidden = !!ME.group || D.groups.length < 2;
  const m = monday(sel), wd = byDate[sel] || byDate[m] || byDate[add(m,6)];
  $("wkTitle").textContent = wd && wd.w != null ? (wd.c ? T("weekL", { w: wd.w, l: wd.c }) : T("week", { w: wd.w })) : "";
  $("wkSub").textContent = `${range(m, add(m,6))}${wd && phase(wd.w) ? " · " + phase(wd.w) : ""}`;
  $("prev").disabled = m <= first; $("nextW").disabled = add(m,7) > last; $("pick").value = sel;
  $("days").innerHTML = [0,1,2,3,4,5,6].map(i => {
    const s = add(m,i), d = byDate[s], dt = parse(s), tm = d ? timeOf(d,s) : "";
    return `<button class="day${s === now ? " today" : ""}" data-d="${s}" aria-pressed="${s === sel}" ${d ? "" : "disabled"} aria-label="${esc(dayHead(s))}">
      ${ME.done[s] ? `<span class="chk" aria-hidden="true">✓</span>` : ""}
      <span class="dn">${esc(T("wds")[dt.getDay()])}</span><span class="dd">${dt.getDate()}</span>${tm ? `<span class="tm">${tm}</span>` : ""}
      <span class="tg">${d ? tags(d,s).map(t => `<span class="pip ${t[1]}">${esc(t[0])}</span>`).join("") : ""}</span></button>`;
  }).join("");
  renderDetail(); renderFoot();
}

function ownCard(o, s) {
  if (editing && editing.kind === "own" && editing.id === o.id) return ownForm(o, s);
  const owd = wdN(parse(o.date).getDay());
  return `<div class="own"><div class="ot"><b>${esc(o.title)}</b>${o.time ? `<span>${esc(o.time)}</span>` : ""}${o.weekly ? `<span>${esc(T("every", { wd: owd }))}</span>` : ""}</div>
    ${o.details ? `<p>${esc(o.details)}</p>` : ""}
    <div class="row"><button class="btn ghost sm" data-act="own-edit" data-id="${esc(o.id)}">${esc(T("edit"))}</button>
    ${o.weekly ? `<button class="btn ghost sm" data-act="own-skip" data-id="${esc(o.id)}">${esc(T("rmDay"))}</button><button class="btn ghost sm" data-act="own-del" data-id="${esc(o.id)}">${esc(T("rmAll"))}</button>`
               : `<button class="btn ghost sm" data-act="own-del" data-id="${esc(o.id)}">${esc(T("rm"))}</button>`}</div></div>`;
}
function ownForm(o, s) {
  o = o || { title: "", time: "", details: "", weekly: false };
  return `<form class="form" data-form="own" data-id="${esc(o.id || "")}">
    <label class="f">${esc(T("what"))}<input name="title" required maxlength="80" value="${esc(o.title || "")}" placeholder="${esc(T("whatPh"))}"></label>
    <div class="grid2"><label class="f">${esc(T("timeOpt"))}<input name="time" type="time" value="${esc(o.time || "")}"></label>
    <label class="ck"><input name="weekly" type="checkbox" ${o.weekly ? "checked" : ""}> ${esc(T("repeat", { wd: wdN(parse(o.date || s).getDay()) }))}</label></div>
    <label class="f">${esc(T("details"))}<textarea name="details" maxlength="2000" placeholder="${esc(T("detailsPh"))}">${esc(o.details || "")}</textarea></label>
    <div class="row"><button class="btn" type="submit">${esc(T("save"))}</button><button class="btn ghost" type="button" data-act="cancel">${esc(T("cancel"))}</button></div></form>`;
}
function renderDetail() {
  const d = byDate[sel], c = comp(d), ct = coachText(d), e = ME.edits[ekey(sel)], t = prog(d, sel);
  const nt = note(d) && !c ? note(d) : "";
  let run = t.replace(/\s*\+\s*weight\s*$/i,"").replace(/^weight$/i,"").replace(/^mobility and easy weight$/i,"Mobility").trim();
  if (/^god jul$/i.test(run)) run = T("xmas");
  if (/^fri$/i.test(run)) run = T("fri");
  const gl = GL.filter(x => x[0].test(t + " " + nt));
  const w = weights(d, sel), mb = mobility(d, sel), own = ownOn(sel), isNew = editing && editing.kind === "new";
  let body = "";
  if (c) body += `<div class="comp"><b>${esc(c)}</b>${esc(T("comp"))}</div>`;
  if (editing && editing.kind === "coach") {
    body += `<form class="form" data-form="coach"><label class="f">${esc(T("yourVer"))}<textarea name="text" maxlength="2000">${esc(t)}</textarea></label>
      <p class="note">${esc(T("coachVer", { t: ct }))}</p>
      <div class="row"><button class="btn" type="submit">${esc(T("save"))}</button><button class="btn ghost" type="button" data-act="cancel">${esc(T("cancel"))}</button></div></form>`;
  } else if (ct) {
    if (!run && !e) body += `<div class="row" style="margin-top:0"><button class="btn ghost sm" data-act="coach-edit">${esc(T("editToday"))}</button></div>`;
    else body += `<section><h3>${esc(/warm up|sprint test|fartleg/i.test(t) ? T("track") : T("session"))}${e ? ` <small>${esc(T("editedByYou"))}</small>` : ""}</h3>
      ${run ? `<div class="run${e ? " mine" : ""}">${esc(run)}</div>` : ""}
      ${e ? `<p class="note">${esc(T("coachVer", { t: ct }))}</p>` : ""}
      ${nt ? `<p class="note">${esc(T("coachNote", { t: nt }))}</p>` : ""}
      ${gl.length ? `<ul class="gl">${gl.map(x => `<li><b>${esc(x[1])}</b>: ${esc(T("gl")[x[2]])}</li>`).join("")}</ul>` : ""}
      <div class="row"><button class="btn ghost sm" data-act="coach-edit">${esc(T("editMe"))}</button>${e ? `<button class="btn ghost sm" data-act="coach-reset">${esc(T("backCoach"))}</button>` : ""}</div></section>`;
  }
  body += w + mb;
  if (own.length || isNew) body += `<section><h3>${esc(T("myOwn"))}</h3><div style="display:grid;gap:10px">${own.map(o => ownCard(o, sel)).join("")}${isNew ? ownForm({ date: sel }, sel) : ""}</div></section>`;
  if (!ct && !w && !c && !own.length && !isNew) body += `<div class="empty">${esc(sel > LAST ? T("emptyLater", { date: dateLong(LAST) }) : T("rest"))}</div>`;
  if (!isNew) body += `<div class="row"><button class="btn" data-act="own-new">${esc(T("addOwn"))}</button></div>`;
  const tm = timeOf(d, sel);
  $("detail").innerHTML = `<div class="head"><h2>${esc(cap(dayHead(sel)))}</h2>
    ${tm ? `<span class="time">${tm}</span>` : ""}<span class="meta">${esc(gName(g))}${sel === now ? " · " + esc(T("todayL")) : ""}</span>
    <label class="ck done"><input type="checkbox" id="doneCk" ${ME.done[sel] ? "checked" : ""}> ${esc(T("done"))}</label></div>${body}`;
  const f = $("detail").querySelector("form input, form textarea"); if (f && editing) f.focus();
}
function renderFoot() { $("foot").textContent = T("foot", { g: gName(g), date: dateLong(LAST) }); }
function renderSrc() {
  if (!P || !D) return;
  const when = P.checked ? new Date(P.checked).toLocaleString(lang === "da" ? "da-DK" : "en-GB", { dateStyle: "medium", timeStyle: "short" }) : "";
  $("srcInfo").textContent = P.src.kind === "sheet"
    ? T("srcSheet", { n: planName() }) + (when ? " " + T("lastChecked", { t: when }) : "")
    : T("srcData", { n: planName() });
  $("refresh").hidden = P.src.kind !== "sheet";
}

// ---------- season overview ----------
const PHC = ["#1f6f8b", "#c4412b", "#b07d12", "#6b5f5a", "#7a3e9d"];
function seasonWeeks() {
  const out = [];
  for (let m = monday(first); m <= last; m = add(m, 7)) {
    const ds = [0,1,2,3,4,5,6].map(i => add(m, i)).filter(s => byDate[s]), dd = ds.map(s => byDate[s]);
    if (!dd.length) continue;
    const wd = dd.find(d => d.w != null) || dd[0];
    const progs = ds.map(s => prog(byDate[s], s));
    out.push({ m, w: wd.w, c: (dd.find(d => d.c) || {}).c || "", ph: phase(wd.w),
      test: progs.some(p => /test/i.test(p)), taper: progs.some(p => /taper/i.test(p)),
      meets: [...new Set(dd.map(comp).filter(Boolean))],
      planned: ds.some((s, i) => s <= LAST && progs[i]), cur: now >= m && now <= add(m, 6) });
  }
  return out;
}
function renderSeason() {
  if (!D) return;
  const W = seasonWeeks(), phs = [...new Set(W.map(x => x.ph).filter(Boolean))];
  const col = p => p ? PHC[phs.indexOf(p) % PHC.length] : "#8a817c";
  // timeline: runs of the same phase
  const runs = []; for (const x of W) { const r = runs[runs.length-1]; if (r && r.ph === x.ph) r.n++; else runs.push({ ph: x.ph, n: 1 }); }
  const ci = W.findIndex(x => x.cur);
  $("tline").innerHTML = `<div class="bar">${runs.map(r => `<span style="flex:${r.n};background:${col(r.ph)}" title="${esc(r.ph || T("noPhase"))}">${esc(r.ph || "")}</span>`).join("")}</div>
    ${ci >= 0 ? `<div class="nowm" style="left:${((ci + .5) / W.length * 100).toFixed(2)}%"><i></i>${esc(T("thisWeek"))}</div>` : ""}`;
  let html = "", prev = null;
  for (const x of W) {
    if (x.ph !== prev) { if (prev !== null) html += `</div>`; html += `<h3 class="phh"><i style="background:${col(x.ph)}"></i>${esc(x.ph || T("noPhase"))}</h3><div class="wlist">`; prev = x.ph; }
    const chips = [];
    if (x.test) chips.push(`<span class="pip2">${esc(T("tags").Test)}</span>`);
    if (x.taper) chips.push(`<span class="pip2">${esc(T("tags").Taper)}</span>`);
    x.meets.forEach(mt => chips.push(`<span class="pip2 c">${esc(mt)}</span>`));
    if (!x.planned && !x.meets.length && !x.taper) chips.push(`<span class="pip2 dim">${esc(T("notPlanned"))}</span>`);
    html += `<button class="wrow${x.cur ? " cur" : ""}${add(x.m, 6) < now ? " past" : ""}" data-m="${x.m}" style="--pc:${col(x.ph)}">
      <span class="wn">${esc(x.w != null ? T("week", { w: x.w }) : "")}</span>${x.c ? `<span class="wl">${esc(x.c)}</span>` : `<span class="wl dim">–</span>`}
      <span class="wd">${esc(range(x.m, add(x.m, 6)))}${x.cur ? " · " + esc(T("thisWeek")) : ""}</span><span class="wc">${chips.join("")}</span></button>`;
  }
  if (prev !== null) html += `</div>`;
  $("weeks").innerHTML = html;
}
$("weeks").addEventListener("click", e => {
  const b = e.target.closest(".wrow"); if (!b) return;
  const m = b.dataset.m, days = [0,1,2,3,4,5,6].map(i => add(m, i)).filter(s => byDate[s]);
  sel = days.includes(now) ? now : days[0]; editing = null;
  panel("season", false); render(); $("hdr").scrollIntoView({ block: "start" });
});
$("seasonBtn").addEventListener("click", () => panel("season", $("season").hidden));
$("seasonClose").addEventListener("click", () => { panel("season", false); $("hdr").scrollIntoView({ block: "start" }); });

// ---------- events: calendar ----------
function pickGroup(k) { ME.group = k; saveMe(); start(); }
document.addEventListener("click", e => { const b = e.target.closest("[data-g]"); if (b) pickGroup(b.dataset.g); });
$("days").addEventListener("click", e => { const b = e.target.closest(".day"); if (!b || b.disabled) return; sel = b.dataset.d; editing = null; render(); });
function go(s) { if (byDate[s]) { sel = s; editing = null; render(); return true; } return false; }
$("prev").addEventListener("click", () => { sel = add(sel,-7); if (sel < first) sel = first; editing = null; render(); });
$("nextW").addEventListener("click", () => { sel = add(sel,7); if (sel > last) sel = last; editing = null; render(); });
$("todayBtn").addEventListener("click", () => { sel = now < first ? first : now > last ? last : now; editing = null; render(); });
$("pick").addEventListener("change", e => go(e.target.value));
document.addEventListener("keydown", e => {
  if (/INPUT|TEXTAREA|SELECT/.test(e.target.tagName) || $("app").hidden) return;
  if (e.key === "ArrowLeft" || e.key === "ArrowRight") go(add(sel, e.key === "ArrowLeft" ? -1 : 1));
});
// swipe left/right on the day to move between days
let sx = 0, sy = 0, st = 0;
$("main").addEventListener("touchstart", e => { if (e.touches.length !== 1) return; sx = e.touches[0].clientX; sy = e.touches[0].clientY; st = Date.now(); }, { passive: true });
$("main").addEventListener("touchend", e => {
  if (!st || editing) return; const t = e.changedTouches[0], dx = t.clientX - sx, dy = t.clientY - sy; const dt = Date.now() - st; st = 0;
  if (dt < 600 && Math.abs(dx) > 60 && Math.abs(dx) > Math.abs(dy) * 1.5 && !e.target.closest("input,textarea,.mob,pre")) go(add(sel, dx < 0 ? 1 : -1));
}, { passive: true });

$("detail").addEventListener("change", e => {
  if (e.target.id === "doneCk") { if (e.target.checked) ME.done[sel] = true; else delete ME.done[sel]; saveMe(); render(); }
});
$("detail").addEventListener("click", e => {
  const b = e.target.closest("[data-act]"); if (!b) return;
  const act = b.dataset.act, id = b.dataset.id, o = ME.own.find(x => x.id === id);
  if (act === "cancel") { editing = null; renderDetail(); }
  else if (act === "coach-edit") { editing = { kind: "coach" }; renderDetail(); }
  else if (act === "coach-reset") { const k = ekey(sel), old = ME.edits[k]; delete ME.edits[k]; saveMe(); render(); toast(T("tBack"), T("undo"), () => { ME.edits[k] = old; saveMe(); render(); }); }
  else if (act === "own-new") { editing = { kind: "new" }; renderDetail(); }
  else if (act === "own-edit" && o) { editing = { kind: "own", id }; renderDetail(); }
  else if (act === "own-del" && o) { const i = ME.own.indexOf(o); ME.own.splice(i,1); saveMe(); render(); toast(T("tRemoved", { t: o.title }), T("undo"), () => { ME.own.splice(i,0,o); saveMe(); render(); }); }
  else if (act === "own-skip" && o) { const day = sel; o.skip = (o.skip || []).concat(day); saveMe(); render(); toast(T("tRemovedDay"), T("undo"), () => { o.skip = o.skip.filter(x => x !== day); saveMe(); render(); }); }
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
$("menuBtn").addEventListener("click", () => panel("menu", $("menu").hidden));
$("menuClose").addEventListener("click", () => { panel("menu", false); $("hdr").scrollIntoView({ block: "start" }); });
$("refresh").addEventListener("click", () => refresh(false));
$("openCoach").addEventListener("click", openCoach);
$("exportMe").addEventListener("click", async () => {
  const txt = JSON.stringify({ app: "training-overview", me: ME });
  try { await navigator.clipboard.writeText(txt); msgEl("meMsg", T("bCopied"), "ok"); }
  catch (e) { $("importBox").hidden = false; $("importTxt").value = txt; $("importTxt").select(); msgEl("meMsg", T("bManual")); }
});
$("importMe").addEventListener("click", () => { $("importBox").hidden = false; $("importTxt").value = ""; $("importTxt").focus(); });
$("importCancel").addEventListener("click", () => { $("importBox").hidden = true; });
$("importDo").addEventListener("click", () => {
  try { const x = JSON.parse($("importTxt").value); const me = x.me || x; if (!me || typeof me !== "object" || !Array.isArray(me.own)) throw 0;
    const old = ME; ME = Object.assign({ group: null, edits: {}, own: [], done: {} }, me); saveMe(); $("importBox").hidden = true; start();
    toast(T("tRestored"), T("undo"), () => { ME = old; saveMe(); start(); });
  } catch (e) { msgEl("meMsg", T("bBad"), "err"); }
});
let installEvt = null;
window.addEventListener("beforeinstallprompt", e => { e.preventDefault(); installEvt = e; $("installBtn").hidden = false; });
$("installBtn").addEventListener("click", async () => { if (!installEvt) return; installEvt.prompt(); await installEvt.userChoice; installEvt = null; $("installBtn").hidden = true; });

// ---------- welcome ----------
$("wOpen").addEventListener("click", () => {
  const v = $("wLink").value.trim(); if (!v) return;
  let u = null; try { u = new URL(v); } catch (e) {}
  if (u && (u.searchParams.get("s") || u.searchParams.get("d"))) { location.href = location.pathname + u.search; return; }
  const id = sheetIdOf(v);
  if (id) { location.href = location.pathname + "?s=" + encodeURIComponent(id); return; }
  msgEl("wMsg", T("wBad"), "err");
});
$("wCoach").addEventListener("click", openCoach);

// ---------- coach ----------
let cPlan = null, cKind = "", cId = "", cTimesVal = null;
function coachTimes() {
  const t = cTimesVal || (P && P.src.times) || {};
  $("cTimes").innerHTML = [1,2,3,4,5,6,0].map(i => `<label>${esc(cap(wdN(i)))}<input type="time" data-dow="${i}" value="${esc(t[i] || "")}"></label>`).join("");
}
function readTimes() { const times = {}; document.querySelectorAll("#cTimes input").forEach(i => { if (i.value) times[i.dataset.dow] = i.value; }); return times; }
function openCoach() {
  view("coach"); coachTimes();
  if (P && P.src.kind === "sheet" && !$("cLink").value) $("cLink").value = `https://docs.google.com/spreadsheets/d/${P.src.id}/edit`;
}
$("cTimes").addEventListener("change", () => { cTimesVal = readTimes(); });
$("coachClose").addEventListener("click", () => { if (P && validPlan(P.data)) start(); else view("welcome"); });
function showCoachPlan(x, kind, id, name) {
  cPlan = x; cKind = kind; cId = id;
  const wd = Object.keys(x.w).map(k => cap(wdN(+k))).join(", ") || T("none");
  const lastP = x.days.filter(d => Object.values(d.p).some(p => p && !/taper/i.test(p))).map(d => d.d).pop() || x.days[x.days.length-1].d;
  const meets = [...new Set(x.days.flatMap(d => Object.entries(d.n).filter(([k]) => !d.p[k] || /taper/i.test(d.p[k])).map(e => e[1])))];
  $("cSum").innerHTML = `<b>${esc(T("found"))}</b><br>${esc(T("groups"))}: ${esc(x.groups.map(e => (T("grp")[e[0]] || e[1])).join(", "))}<br>
    ${esc(T("dates"))}: ${esc(dateLong(x.days[0].d))} – ${esc(dateLong(x.days[x.days.length-1].d))}, ${esc(T("filledThrough", { date: dateLong(lastP) }))}<br>
    ${esc(T("wDays"))}: ${esc(wd)}<br>${esc(T("meets"))}: ${esc(meets.join(", ") || T("noneFound"))}`;
  if (!$("cName").value) $("cName").value = name || (P && P.src.name) || T("planDefault");
  $("cStep2").hidden = false; $("cOut").hidden = true;
}
$("cLoad").addEventListener("click", async () => {
  const id = sheetIdOf($("cLink").value);
  if (!id) { msgEl("cMsg", T("cBadLink"), "err"); return; }
  msgEl("cMsg", T("cLoading")); $("cLoad").disabled = true;
  try { const x = await fetchSheet(id); showCoachPlan(x, "sheet", id, ""); msgEl("cMsg", T("cLoaded"), "ok"); }
  catch (e) { msgEl("cMsg", e.message, "err"); }
  $("cLoad").disabled = false;
});
$("cFile").addEventListener("change", async e => {
  const f = e.target.files[0]; e.target.value = ""; if (!f) return;
  msgEl("cMsg", T("cReading", { f: f.name }));
  try { const x = await readFile(f); showCoachPlan(x, "data", "", x.title); msgEl("cMsg", T("cFileRead"), "ok"); }
  catch (err) { msgEl("cMsg", T("cFileErr", { e: (err && err.message) || err }), "err"); }
});
async function makeLink() {
  const name = $("cName").value.trim(), base = location.origin + location.pathname, q = new URLSearchParams();
  if (cKind === "sheet") q.set("s", cId); else q.set("d", await pack(cPlan));
  if (name) q.set("n", name);
  const ts = timesStr(readTimes()); if (ts) q.set("t", ts);
  return base + "?" + q.toString();
}
$("cMake").addEventListener("click", async () => {
  if (!cPlan) return;
  const url = await makeLink();
  $("cUrl").value = url; $("cOut").hidden = false; $("cShare").hidden = !navigator.share;
  $("cNote").textContent = cKind === "sheet" ? T("cOutSheet") : (url.length > 6000 ? T("cOutLong") : T("cOutData"));
});
$("cCopy").addEventListener("click", async () => {
  try { await navigator.clipboard.writeText($("cUrl").value); toast(T("tCopied")); }
  catch (e) { $("cUrl").select(); toast(T("tSelect")); }
});
$("cShare").addEventListener("click", () => { navigator.share({ title: $("cName").value || T("planDefault"), text: T("shareText"), url: $("cUrl").value }).catch(() => {}); });
$("cTry").addEventListener("click", async () => { if (!cPlan) return; location.href = await makeLink(); });

// ---------- boot ----------
async function boot() {
  applyStatic();
  const q = new URLSearchParams(location.search);
  const s = q.get("s"), d = q.get("d"), n = q.get("n") || "", t = timesParse(q.get("t"));
  if (s || d) {
    const key = s ? "s:" + s : "d:" + hash(d);
    const src = s ? { kind: "sheet", id: s, name: n, times: t } : { kind: "data", name: n, times: t };
    if (P && validPlan(P.data) && P.src.kind === "sheet" && s && P.src.id === s) {
      P.src.name = n || P.src.name; if (q.has("t")) P.src.times = t; savePlan(); start(); refresh(true); return;
    }
    if (P && validPlan(P.data) && d && (P.seen || []).includes(key)) { start(); return; }
    view("welcome"); msgEl("wMsg", T("wLoading"));
    try {
      const x = s ? await fetchSheet(s) : await unpack(d);
      if (!validPlan(x)) throw new Error(T("eNoPlan"));
      const had = !!P;
      setPlan(src, x, had ? T("tLoaded") : "");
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
