import { initializeApp } from "firebase/app";
import { getAuth, signInAnonymously, onAuthStateChanged } from "firebase/auth";
import {
  initializeFirestore, persistentLocalCache, persistentMultipleTabManager,
  collection, doc, onSnapshot, setDoc, updateDoc, deleteDoc, getDoc, getDocs, writeBatch, query, where, Timestamp
} from "firebase/firestore";
import { jsPDF } from "jspdf";
import { utils as XU, write as xwrite } from "xlsx";
import { firebaseConfig } from "./config.js";

// ---------- Firebase ----------
const app = initializeApp(firebaseConfig);
const auth = getAuth(app);
const db = initializeFirestore(app, { localCache: persistentLocalCache({ tabManager: persistentMultipleTabManager() }) });

// ---------- Konstanten & Helfer ----------
const ROLES = { mitglied: "Mitglied", schrift: "Schriftführer", praes: "Präsident", kass: "Kassierer", admin: "Admin" };
const OFFICERS = ["schrift", "praes", "kass", "admin"];
const TOP = ["Pumpe", "Vorsagen", "Betrug", "Kugel bringen erfolgreich"];
const uid = () => Math.random().toString(36).slice(2, 10) + Date.now().toString(36).slice(-4);
const eur = c => (c / 100).toLocaleString("de-DE", { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + " €";
const toCents = s => Math.round(parseFloat(String(s).replace(",", ".")) * 100) || 0;
const fmtDate = d => { const [y, m, t] = d.split("-"); return `${t}.${m}.${y}`; };
const $ = s => document.querySelector(s);
const esc = t => String(t ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const today = () => new Date().toISOString().slice(0, 10);

// ---------- Zustand (Spiegel der Datenbank) ----------
const S = { members: [], catalog: [], settings: { beitrag: 1500, extra: 250, iban: "", bic: "" }, evenings: [], ledger: [], guests: {}, rounds: [], offices: [] };
let role = null, view = null, editEvening = null, loaded = {};
const UI = { mode: null, active: null, statYear: null };
let pending = false;
let isVertreter = false; try { isVertreter = localStorage.getItem("kk-vertr") === "1"; } catch (e) { }
let vList = [];

// ---------- Rechenlogik ----------
const memberName = m => `${m.last}, ${m.first}`;
const nick = m => (m.nick && m.nick.trim()) || m.first.split(" ")[0];
function personName(key) {
  if (key.startsWith("g:")) return (S.guests[key] || key.slice(2)) + " (Gast)";
  const m = S.members.find(x => x.id === key); return m ? nick(m) : "?";
}
function shortName(k) {
  if (k.startsWith("g:")) return (S.guests[k] || k.slice(2)) + " (Gast)";
  const m = S.members.find(x => x.id === k); return m ? nick(m) : "?";
}
const activeMembers = () => S.members.filter(m => m.active).sort((a, b) => nick(a).localeCompare(nick(b), "de"));
const balance = key => S.ledger.filter(e => e.key === key).reduce((a, e) => a + e.amount, 0);
const present = ev => activeMembers().filter(m => !ev.absent[m.id]).map(m => m.id).concat(ev.guests.map(g => g.key));
const strafSum = (ev, key) => ev.entries.filter(e => e.key === key).reduce((a, e) => a + e.amount, 0);
const maxStraf = ev => Math.max(0, ...present(ev).map(k => strafSum(ev, k)));
function eveningCharges(ev) {
  const mx = maxStraf(ev), b = S.settings.beitrag, out = [];
  activeMembers().forEach(m => {
    const abs = !!ev.absent[m.id], s = abs ? mx : strafSum(ev, m.id);
    out.push({ key: m.id, abs, straf: s, total: b + s });
  });
  ev.guests.forEach(g => out.push({ key: g.key, abs: false, straf: strafSum(ev, g.key), total: b + strafSum(ev, g.key) }));
  return out;
}
const cats = () => S.catalog.filter(c => !c.free);
const cnt = (ev, k, c) => ev.entries.filter(e => e.key === k && e.cat === c).length;
const freeSum = (ev, k) => ev.entries.filter(e => e.key === k && !cats().some(c => c.id === e.cat)).reduce((a, e) => a + e.amount, 0);
function freq(c) { let n = 0; S.evenings.forEach(ev => ev.entries.forEach(e => { if (e.cat === c.id) n++; })); return n + (TOP.includes(c.name) ? 3 : 0); }
const byId = id => S.evenings.find(e => e.id === id);

// ---------- Schreiben ----------
const evRef = id => doc(db, "evenings", id);
function w(p) { p.catch(err => { console.error(err); if (isVertreter && err.code === "permission-denied") return onErr(err); toast("Nicht gespeichert: keine Berechtigung"); }); }
const saveEntries = ev => w(updateDoc(evRef(ev.id), { entries: ev.entries }));

// ---------- UI-Helfer ----------
function toast(t) { const d = document.createElement("div"); d.className = "toast"; d.textContent = t; document.body.appendChild(d); setTimeout(() => d.remove(), 2400); }
function sheet(html) { $("#sheet").innerHTML = html ? `<div class="sheet" data-close="1"><div>${html}</div></div>` : ""; }
function closeSheet() { sheet(""); }
document.addEventListener("click", e => { if (e.target.dataset && e.target.dataset.close) closeSheet(); });
let confirmFn = null;
function confirmBox(text, okLabel, fn) {
  confirmFn = fn;
  sheet(`<h2>${esc(text)}</h2><div class="row" style="margin-top:12px"><button onclick="closeSheet()">Abbrechen</button><button class="pri" onclick="runConfirm()">${esc(okLabel)}</button></div>`);
}
function runConfirm() { closeSheet(); const f = confirmFn; confirmFn = null; f && f(); }
function buzz(ms) { try { navigator.vibrate && navigator.vibrate(ms); } catch (e) { } }

// ---------- Synchronisationsanzeige ----------
function syncBar() {
  const el = $("#sync"); if (!el) return;
  const online = navigator.onLine;
  if (!online) { el.className = "off"; el.textContent = "Offline – Eingaben werden gespeichert und später übertragen."; }
  else if (pending) { el.className = "off"; el.textContent = "Wird übertragen …"; }
  else { el.className = ""; el.textContent = "Alles gespeichert und synchronisiert."; }
}
addEventListener("online", syncBar); addEventListener("offline", syncBar);

// ---------- Anmeldung ----------
let pickedRole = null;
function openLogin() {
  sheet(`<h2>Anmelden</h2><p class="mut">Rolle wählen und PIN eingeben. Die erste Anmeldung auf einem Gerät braucht Internet, danach bleibt die Rolle gespeichert.</p>
  <div class="row" id="rsel">${Object.entries(ROLES).map(([k, r]) => `<button data-r="${k}" onclick="pickRole('${k}')">${r}</button>`).join("")}</div>
  <div class="row" style="margin-top:12px"><input id="pin" inputmode="numeric" type="password" placeholder="PIN" class="grow"><button class="pri" onclick="login()">Anmelden</button></div>
  ${role ? `<p><button onclick="logout()">Abmelden</button></p>` : ""}`);
}
function pickRole(k) { pickedRole = k; document.querySelectorAll("#rsel button").forEach(b => b.classList.toggle("sel", b.dataset.r === k)); $("#pin").focus(); }
async function login() {
  if (!pickedRole) return toast("Bitte Rolle wählen");
  const pin = $("#pin").value.trim(); if (!pin) return toast("Bitte PIN eingeben");
  await doLogin(pickedRole, pin, false);
}
async function doLogin(r, pin, vertr) {
  if (!navigator.onLine) return toast("Für die Anmeldung wird Internet gebraucht");
  try {
    if (!auth.currentUser) await signInAnonymously(auth);
    const p = setDoc(doc(db, "sessions", auth.currentUser.uid), { role: r, pin, at: Date.now() });
    await Promise.race([p, new Promise((_, rej) => setTimeout(() => rej(new Error("timeout")), 12000))]);
    role = r; isVertreter = vertr;
    try { localStorage.setItem("kk-role", role); localStorage.setItem("kk-vertr", vertr ? "1" : "0"); if (r === "mitglied") localStorage.setItem("kk-clubpin", pin); } catch (e) { }
    closeSheet(); view = null; startListeners(); render(); toast(vertr ? `Als Vertretung angemeldet: ${ROLES[role]}` : `Angemeldet als ${ROLES[role]}`);
  } catch (e) {
    console.error(e); toast(e.message === "timeout" ? "Keine Verbindung – bitte später erneut" : vertr ? "Vertretung ist abgelaufen oder beendet" : "PIN falsch");
  }
}
async function logout() {
  try { await deleteDoc(doc(db, "sessions", auth.currentUser.uid)); } catch (e) { }
  role = null; isVertreter = false; try { localStorage.removeItem("kk-role"); localStorage.removeItem("kk-vertr"); } catch (e) { }
  stopListeners(); closeSheet(); render();
}

// ---------- Live-Daten ----------
let unsubs = [];
function stopListeners() { unsubs.forEach(u => u()); unsubs = []; loaded = {}; }
function startListeners() {
  stopListeners();
  const opt = { includeMetadataChanges: true };
  const pend = {};
  const track = (name, snap) => { pend[name] = snap.metadata.hasPendingWrites; pending = Object.values(pend).some(Boolean); loaded[name] = true; syncBar(); };
  unsubs.push(onSnapshot(collection(db, "members"), opt, s => { S.members = s.docs.map(d => ({ id: d.id, ...d.data() })); track("members", s); renderSafe(); }, onErr));
  unsubs.push(onSnapshot(collection(db, "catalog"), opt, s => { S.catalog = s.docs.map(d => ({ id: d.id, ...d.data() })).sort((a, b) => (a.order ?? 0) - (b.order ?? 0)); track("catalog", s); renderSafe(); }, onErr));
  unsubs.push(onSnapshot(doc(db, "settings", "main"), opt, s => { if (s.exists()) S.settings = s.data(); track("settings", s); renderSafe(); }, onErr));
  unsubs.push(onSnapshot(collection(db, "guests"), opt, s => { S.guests = {}; s.docs.forEach(d => S.guests[d.id] = d.data().name); track("guests", s); renderSafe(); }, onErr));
  unsubs.push(onSnapshot(collection(db, "evenings"), opt, s => {
    S.evenings = s.docs.map(d => ({ id: d.id, absent: {}, guests: [], entries: [], ...d.data() })).sort((a, b) => (a.date + a.time + (a.created || 0)).localeCompare(b.date + b.time + (b.created || 0)));
    track("evenings", s); renderSafe();
  }, onErr));
  unsubs.push(onSnapshot(collection(db, "ledger"), opt, s => { S.ledger = s.docs.map(d => ({ id: d.id, ...d.data() })); track("ledger", s); renderSafe(); }, onErr));
  unsubs.push(onSnapshot(collection(db, "rounds"), opt, s => { S.rounds = s.docs.map(d => ({ id: d.id, ...d.data() })); loaded.rounds = true; autoRounds(); renderSafe(); }, e => console.warn("rounds", e)));
  unsubs.push(onSnapshot(collection(db, "offices"), opt, s => { S.offices = s.docs.map(d => ({ id: d.id, ...d.data() })); loaded.offices = true; renderSafe(); }, e => console.warn("offices", e)));
  if (!isVertreter && OFFICERS.includes(role)) {
    const q = (role === "praes" || role === "admin") ? query(collection(db, "pins"), where("vertretung", "==", true))
      : query(collection(db, "pins"), where("vertretung", "==", true), where("role", "==", role));
    unsubs.push(onSnapshot(q, s => { vList = s.docs.map(d => ({ pin: d.id, ...d.data() })); renderSafe(); }, e => console.warn(e)));
  }
}
function onErr(e) {
  console.error(e);
  if (e.code === "permission-denied") { const v = isVertreter; role = null; isVertreter = false; try { localStorage.removeItem("kk-role"); localStorage.removeItem("kk-vertr"); } catch (x) { } stopListeners(); render(); toast(v ? "Die Vertretung ist beendet – danke!" : "Bitte neu anmelden"); }
}

// ---------- Navigation ----------
function tabs() {
  const t = [];
  if (role === "schrift" || role === "admin") t.push(["abend", "Kegelabend"]);
  if (role === "praes" || role === "admin") t.push(["pruefen", "Prüfen & PDF"]);
  if (role === "kass" || role === "admin") t.push(["offen", "Offene Beträge"], ["katalog", "Katalog & Einstellungen"]);
  if (role === "admin") t.push(["mitglieder", "Mitglieder"]);
  t.push(["statistik", "Statistik"], ["chronik", "Ämter"]);
  if (!isVertreter && OFFICERS.includes(role)) t.push(["vertretung", "Vertretung"]);
  if (role === "admin") t.push(["admin", "PINs"]);
  return t;
}
function go(v) { view = v; editEvening = null; closeSheet(); render(); window.scrollTo(0, 0); }
const ICONS = { abend: "🎳", pruefen: "✅", offen: "💶", katalog: "⚙️", mitglieder: "👥", statistik: "📊", chronik: "🏛️", vertretung: "🔁", admin: "🔑" };
const SHORT = { abend: "Abend", pruefen: "Prüfen", offen: "Kasse", katalog: "Einstellungen", mitglieder: "Mitglieder", statistik: "Statistik", chronik: "Ämter", vertretung: "Vertretung", admin: "PINs" };
const PRIO = ["abend", "pruefen", "offen", "statistik", "mitglieder", "chronik", "katalog", "vertretung", "admin"];
function tabSplit(t) {
  if (t.length <= 5) return { main: t, more: [] };
  const keys = t.map(x => x[0]).sort((a, b) => PRIO.indexOf(a) - PRIO.indexOf(b));
  const main = keys.slice(0, 4);
  return { main: t.filter(x => main.includes(x[0])).sort((a, b) => PRIO.indexOf(a[0]) - PRIO.indexOf(b[0])), more: t.filter(x => !main.includes(x[0])) };
}
function tabBtn(k, l, sel, on) { return `<button class="${sel ? "sel" : ""}" onclick="${on}"><span class="ti">${ICONS[k] || "•"}</span><span class="tl">${l}</span></button>`; }
function renderTabbar(t) {
  const { main, more } = tabSplit(t);
  const inMore = more.some(x => x[0] === view);
  $("#tabbar").innerHTML = main.map(([k]) => tabBtn(k, SHORT[k], k === view, `go('${k}')`)).join("") + (more.length ? `<button class="${inMore ? "sel" : ""}" onclick="moreMenu()"><span class="ti">☰</span><span class="tl">${inMore ? SHORT[view] : "Mehr"}</span></button>` : "");
}
function moreMenu() {
  const { more } = tabSplit(tabs());
  sheet(`<h2>Mehr</h2><div class="morelist">${more.map(([k, l]) => `<button class="${k === view ? "sel" : ""}" onclick="go('${k}')"><span class="ti">${ICONS[k]}</span>${l}</button>`).join("")}</div>
  <p><button onclick="closeSheet()" style="width:100%">Schließen</button></p>`);
}
let wantRender = false;
function renderSafe() { if (lp) { wantRender = true; return; } render(); }
function render() {
  wantRender = false;
  $("#roleBtn").textContent = role ? ROLES[role] + " ▾" : "Anmelden";
  const t = tabs();
  if (!role) {
    $("#nav").innerHTML = ""; $("#tabbar").innerHTML = ""; $("#main").className = "";
    $("#main").innerHTML = `<div class="card"><h2>Kegelkasse KC Red Snapper</h2><p>Oben rechts mit Rolle und PIN anmelden.</p><p class="mut">Ablauf: Schriftführer erfasst den Abend und schließt ihn im Entwurf ab → Präsident prüft, schließt final ab und erstellt das PDF → Kassierer hakt Zahlungen ab.</p></div>`;
    return;
  }
  if (!loaded.evenings || !loaded.members) { $("#main").innerHTML = `<div class="card">Lade Daten …</div>`; return; }
  if (!view || !t.find(x => x[0] === view)) view = t[0][0];
  $("#nav").innerHTML = t.map(([k, l]) => `<button class="${k === view ? "sel" : ""}" onclick="go('${k}')">${l}</button>`).join("");
  renderTabbar(t);
  $("#main").className = ["statistik", "katalog", "admin", "vertretung", "offen"].includes(view) ? "cols" : "";
  ({ abend: vAbend, pruefen: vPruefen, offen: vOffen, katalog: vKatalog, mitglieder: vMitglieder, admin: vAdmin, vertretung: vVertretung, statistik: vStatistik, chronik: vChronik })[view]();
  if (isVertreter) $("#main").insertAdjacentHTML("afterbegin", `<div class="hi">Du bist als <b>Vertretung</b> für ${ROLES[role]} angemeldet. Der Zugang endet automatisch.</div>`);
}

// ---------- Schriftführer ----------
const currentEvening = () => S.evenings.find(e => e.status === "offen");
// Nächster Termin nach Rhythmus (Standard: alle 28 Tage ab Ankerdatum); bis 2 Tage nach dem Termin gilt noch dieser Termin
function nextDate() {
  const a = (S.settings.anchor || "2026-11-27").split("-").map(Number), r = S.settings.rhythm || 28;
  const anchor = Date.UTC(a[0], a[1] - 1, a[2]), day = 86400000;
  const n = new Date(), todayUtc = Date.UTC(n.getFullYear(), n.getMonth(), n.getDate());
  const k = Math.ceil((todayUtc - 2 * day - anchor) / (r * day));
  return new Date(anchor + k * r * day).toISOString().slice(0, 10);
}
const ICS = "thienchristoph.github.io/kegelkasse/kegeltermine.ics";
const calCard = () => `<div class="card"><h2>📅 Kegeltermine im eigenen Kalender</h2><p class="mut">Einmal abonnieren – die Termine erscheinen im Handykalender und passen sich bei Änderungen von selbst an.</p>
  <div class="row"><a href="webcal://${ICS}"><button class="pri">iPhone / Outlook</button></a><a href="https://calendar.google.com/calendar/render?cid=${encodeURIComponent("webcal://" + ICS)}" target="_blank" rel="noopener"><button>Google-Kalender</button></a><button onclick="copyCal()">Link kopieren</button></div></div>`;
const APP = "https://thienchristoph.github.io/kegelkasse/";
const wa = text => `https://wa.me/?text=${encodeURIComponent(text)}`;
const shareText = "Hier ist unsere Kegelkasse vom KC Red Snapper: " + APP + " – öffnen und im Browser-Menü „Zum Startbildschirm hinzufügen“. Anmelden mit der Rolle „Mitglied“ und unserer Club-PIN.";
const sharePinText = pin => "Hier ist unsere Kegelkasse vom KC Red Snapper. Einfach hier tippen, dann bist du direkt als Mitglied angemeldet: " + APP + "#login-mitglied-" + pin + " – danach im Browser-Menü „Zum Startbildschirm hinzufügen“. Bitte nur im Club weitergeben.";
function clubPin() { try { return localStorage.getItem("kk-clubpin"); } catch (e) { return null; } }
const shareCard = () => { const pin = role === "mitglied" ? clubPin() : null;
  return `<div class="card"><h2>📲 App teilen</h2><p class="mut">Schick die Kegelkasse per WhatsApp an andere Clubmitglieder.</p>
  <div class="row"><a href="${wa(shareText)}" target="_blank" rel="noopener"><button class="ok">Link per WhatsApp</button></a>${pin ? `<a href="${wa(sharePinText(pin))}" target="_blank" rel="noopener"><button>Mit direkter Anmeldung</button></a>` : ""}</div>
  ${pin ? `<p class="mut">„Mit direkter Anmeldung“ enthält die Club-PIN – nur an Clubmitglieder schicken.</p>` : ""}</div>`; };
async function copyCal() { try { await navigator.clipboard.writeText("https://" + ICS); toast("Kalender-Link kopiert"); } catch (e) { toast("https://" + ICS); } }
const fmtLong = d => new Date(d + "T12:00:00").toLocaleDateString("de-DE", { weekday: "long", day: "2-digit", month: "2-digit", year: "numeric" });
function vAbend() {
  const ev = currentEvening();
  if (!ev) {
    const d = nextDate(), t = S.settings.start || "20:00";
    $("#main").innerHTML = `<div class="card"><h2>Neuer Kegelabend</h2><p>Nächstes Kegeln: <b>${fmtLong(d)}, ${esc(t)} Uhr</b></p><div class="row"><input type="date" id="evd" value="${d}"><input type="time" id="evt" value="${t}"><button class="pri" onclick="newEvening()">Abend anlegen</button></div>
    <p class="mut">Datum und Uhrzeit sind nach dem Kegelrhythmus vorausgefüllt und lassen sich ändern.</p></div>${lastEvenings()}`; return;
  }
  renderEvening(ev);
}
function lastEvenings() {
  if (!S.evenings.length) return "";
  return `<div class="card"><h2>Bisherige Abende</h2><table>${S.evenings.slice().reverse().map(e => `<tr><td>${fmtDate(e.date)}</td><td><span class="pill ${e.status}">${e.status === "final" ? "final" : e.status === "entwurf" ? "Entwurf" : "offen"}</span></td></tr>`).join("")}</table></div>`;
}
function newEvening() {
  const id = uid();
  w(setDoc(evRef(id), { date: $("#evd").value, time: $("#evt").value, status: "offen", absent: {}, guests: [], entries: [], created: Date.now() }));
}
function setMode(m) { UI.mode = m; render(); }
function setActive(k) { UI.active = k; render(); }
function back() { editEvening = null; render(); }
function edit(id) { editEvening = id; render(); }
function renderEvening(ev) {
  const mx = maxStraf(ev), editable = ev.status !== "final";
  const pres = present(ev);
  const mode = UI.mode || (window.innerWidth >= 900 ? "raster" : "kegler");
  const gw0 = $(".gridwrap"), sl = gw0 ? gw0.scrollLeft : 0, sy = window.scrollY, st0 = $(".strip"), stl = st0 ? st0.scrollLeft : 0;
  const gname = $("#gname") ? $("#gname").value : "";
  $("#main").innerHTML = `<div class="card"><div class="row"><h2 class="grow" style="margin:0">Abend ${fmtDate(ev.date)} · ${esc(ev.time || "")}</h2><span class="pill ${ev.status}">${ev.status === "entwurf" ? "Entwurf" : ev.status}</span></div>
    <div class="hi">Höchststrafe heute: <b>${eur(mx)}</b> – zahlen alle Abwesenden zusätzlich zum Beitrag von ${eur(S.settings.beitrag)}.</div>
    <div class="seg"><button class="${mode === "raster" ? "sel" : ""}" onclick="setMode('raster')">Raster (Tablet)</button><button class="${mode === "kegler" ? "sel" : ""}" onclick="setMode('kegler')">Einzeln (Handy)</button></div>
    ${!pres.length ? '<p class="mut">Niemand anwesend.</p>' : mode === "raster" ? gridHtml(ev, pres, editable) : keglerHtml(ev, pres, editable)}
  </div>
  <div class="card"><h2>Anwesenheit</h2><p class="mut">Antippen schaltet um zwischen anwesend und abwesend.</p>
    <div class="row">${activeMembers().map(m => `<button class="${ev.absent[m.id] ? "" : "sel"}" ${editable ? "" : "disabled"} onclick="toggleAbs('${ev.id}','${m.id}')">${esc(nick(m))}</button>`).join("")}</div>
  </div>
  <div class="card"><h2>Gäste</h2><div class="row"><input id="gname" class="grow" placeholder="Name des Gastes" value="${esc(gname)}"><button onclick="addGuest('${ev.id}')" ${editable ? "" : "disabled"}>Gast hinzufügen</button></div>
    ${ev.guests.length ? `<ul class="entries">${ev.guests.map(g => `<li><span>${esc(S.guests[g.key] || g.key.slice(2))}</span>${editable && !ev.entries.some(e => e.key === g.key) ? `<button onclick="delGuest('${ev.id}','${g.key}')">Entfernen</button>` : ""}</li>`).join("")}</ul>` : ""}
  </div>
  ${summaryCard(ev)}
  ${(role === "schrift" || role === "admin") && loaded.rounds ? roundsCard(true, ev.id) : ""}
  <div class="card row">
    ${ev.status === "offen" ? `<button class="pri" onclick="toDraft('${ev.id}')">Im Entwurf abschließen</button>` : ""}
    ${editEvening ? `<button onclick="back()">Zurück</button>` : ""}
  </div>`;
  const gw = $(".gridwrap"); if (gw) gw.scrollLeft = sl;
  const st = $(".strip"); if (st) { st.scrollLeft = stl; const c = st.querySelector(".chip.sel"); if (c && (c.offsetLeft < st.scrollLeft || c.offsetLeft + c.offsetWidth > st.scrollLeft + st.clientWidth)) st.scrollLeft = c.offsetLeft - 12; }
  window.scrollTo(0, sy);
}
function toDraft(id) {
  confirmBox("Abend im Entwurf abschließen? Danach kann nur noch der Präsident ändern.", "Im Entwurf abschließen", () => { w(updateDoc(evRef(id), { status: "entwurf" })); toast("An Präsident übergeben"); });
}
function canPaid(ev) {
  if (ev.status === "final") return false;
  if (role === "schrift") return ev.status === "offen";
  return ["praes", "kass", "admin"].includes(role);
}
function summaryCard(ev, title) {
  const ch = eveningCharges(ev), sum = ch.reduce((a, c) => a + c.total, 0), paid = ev.paid || {}, ed = canPaid(ev);
  const anyPaid = ch.some(c => paid[c.key]), showCol = ed || anyPaid;
  const open = ch.filter(c => !paid[c.key]).reduce((a, c) => a + c.total, 0);
  return `<div class="card"><h2>${title || "Abrechnung des Abends"}</h2>${ed ? '<p class="mut">Wer schon bar bezahlt hat, mit „offen“ → „bar bezahlt“ markieren. Beim finalen Abschluss wird die Zahlung gleich mitgebucht.</p>' : ""}<div class="tbl"><table><tr><th>Name</th><th class="r">Beitrag</th><th class="r">Strafen</th><th class="r">Gesamt</th>${showCol ? '<th class="r">Bar</th>' : ""}</tr>
  ${ch.map(c => `<tr><td>${esc(personName(c.key))}${c.abs ? ' <span class="pill">abwesend</span>' : ""}</td><td class="r nw">${eur(S.settings.beitrag)}</td><td class="r nw">${eur(c.straf)}</td><td class="r nw"><b>${eur(c.total)}</b></td>${showCol ? `<td class="r">${ed ? `<button class="sm ${paid[c.key] ? "ok" : ""}" onclick="togglePaid('${ev.id}','${c.key}')">${paid[c.key] ? "✓ bezahlt" : "offen"}</button>` : paid[c.key] ? '<span class="pill final">bezahlt</span>' : ""}</td>` : ""}</tr>`).join("")}
  <tr class="tsum"><td>Summe</td><td></td><td></td><td class="r nw">${eur(sum)}</td>${showCol ? "<td></td>" : ""}</tr>
  ${anyPaid ? `<tr><td colspan="3" class="mut">davon noch offen</td><td class="r nw"><b>${eur(open)}</b></td>${showCol ? "<td></td>" : ""}</tr>` : ""}</table></div></div>`;
}
function togglePaid(evId, key) {
  const ev = byId(evId); if (!ev || !canPaid(ev)) return;
  const paid = { ...(ev.paid || {}) }; if (paid[key]) delete paid[key]; else paid[key] = true;
  ev.paid = paid; w(updateDoc(evRef(evId), { paid })); buzz(10); render();
}
const press = (evId, k, c) => `data-ev="${evId}" data-k="${k}" data-c="${c}" onpointerdown="pd(event)" oncontextmenu="return false"`;
function gridHtml(ev, pres, ed) {
  const C = cats();
  return `<p class="mut">Zelle antippen = +1 · lange drücken = −1</p><div class="gridwrap"><table class="grid"><thead><tr><th class="nm">Name</th>${C.map(c => `<th>${esc(c.name)}<small>${eur(c.amount)}</small></th>`).join("")}<th>Freitext / Ordnung</th><th>Summe</th></tr></thead><tbody>
  ${pres.map(k => `<tr><td class="nm">${esc(shortName(k))}</td>${C.map(c => { const n = cnt(ev, k, c.id); return `<td class="cell ${n ? "has" : ""}" ${ed ? press(ev.id, k, c.id) : ""}>${n || ""}</td>`; }).join("")}<td class="cell free ${freeSum(ev, k) ? "has" : ""}" ${ed ? `onclick="freeDlg('${ev.id}','${k}')"` : ""}>${freeSum(ev, k) ? eur(freeSum(ev, k)) : "+"}</td><td class="sum">${eur(strafSum(ev, k))}</td></tr>`).join("")}
  </tbody></table></div>`;
}
function keglerHtml(ev, pres, ed) {
  if (!UI.active || !pres.includes(UI.active)) UI.active = pres[0];
  const k = UI.active, C = cats().slice().sort((a, b) => freq(b) - freq(a)), big = C.slice(0, 4), rest = C.slice(4);
  const btn = c => { const n = cnt(ev, k, c.id); return `<button class="cat" ${ed ? press(ev.id, k, c.id) : "disabled"}>${esc(c.name)}<small>${eur(c.amount)}</small>${n ? `<span class="cnt">${n}</span>` : ""}</button>`; };
  const mine = ev.entries.filter(e => e.key === k);
  return `<div class="strip">${pres.map(p => `<button class="chip ${p === k ? "sel" : ""}" onclick="setActive('${p}')">${esc(shortName(p))}<small>${eur(strafSum(ev, p))}</small></button>`).join("")}</div>
  <div class="row" style="margin:12px 0 8px"><h2 class="grow" style="margin:0">${esc(personName(k))}</h2><b style="font-size:24px">${eur(strafSum(ev, k))}</b></div>
  <div class="cats big">${big.map(btn).join("")}</div>
  <div class="cats" style="margin-top:8px">${rest.map(btn).join("")}<button class="cat" ${ed ? `onclick="freeDlg('${ev.id}','${k}')"` : "disabled"}>Freitext / Ordnung<small>freier Betrag</small></button></div>
  <p class="mut">Oben antippen, wer gerade kegelt. Strafe antippen = +1 · lange drücken = −1.</p>
  ${mine.length ? `<details><summary class="mut">Erfasst für ${esc(shortName(k))} (${mine.length})</summary><ul class="entries">${mine.slice().reverse().map(e => `<li><span>${esc(e.text)}</span><span>${eur(e.amount)} ${ed ? `<button onclick="delE('${ev.id}','${e.id}')">Löschen</button>` : ""}</span></li>`).join("")}</ul></details>` : ""}`;
}
// Tippen (+1) und langes Drücken (−1); global abgefangen, damit ein Neuaufbau der Seite nichts verschluckt
let lp = null;
function pd(e) {
  const t = e.currentTarget; pc();
  lp = { evId: t.dataset.ev, key: t.dataset.k, catId: t.dataset.c, x: e.clientX, y: e.clientY, fired: false };
  lp.t = setTimeout(() => { if (!lp) return; lp.fired = true; const l = lp; lp = null; removeLast(l.evId, l.key, l.catId); }, 550);
}
function pu() { if (!lp) return; clearTimeout(lp.t); const l = lp; lp = null; if (!l.fired) addE(l.evId, l.key, l.catId); if (wantRender) render(); }
function pc() { if (lp) { clearTimeout(lp.t); lp = null; if (wantRender) render(); } }
document.addEventListener("pointerup", pu);
document.addEventListener("pointercancel", pc);
document.addEventListener("pointermove", e => { if (lp && (Math.abs(e.clientX - lp.x) > 12 || Math.abs(e.clientY - lp.y) > 12)) pc(); });
function addE(evId, key, catId) {
  const ev = byId(evId), c = S.catalog.find(x => x.id === catId); if (!ev || !c) return;
  const e = { id: uid(), key, cat: c.id, amount: c.amount, text: c.name };
  ev.entries = ev.entries.concat([e]); saveEntries(ev); buzz(15); render(); undoBar(ev, e);
}
function removeLast(evId, key, catId) {
  const ev = byId(evId); const i = ev.entries.map(e => e.key === key && e.cat === catId).lastIndexOf(true);
  if (i < 0) { render(); return; }
  const e = ev.entries[i]; ev.entries = ev.entries.filter((_, j) => j !== i); saveEntries(ev); buzz([20, 40, 20]); render(); toast(`${e.text} – ${shortName(key)} entfernt`);
}
function delE(evId, id) { const ev = byId(evId); ev.entries = ev.entries.filter(e => e.id !== id); saveEntries(ev); render(); const u = $("#undo"); if (u) u.remove(); }
let undoT = null;
function undoBar(ev, e) {
  let d = $("#undo"); if (!d) { d = document.createElement("div"); d.id = "undo"; document.body.appendChild(d); }
  d.innerHTML = `<span>${esc(e.text)} – ${esc(shortName(e.key))}</span><button onclick="delE('${ev.id}','${e.id}')">Rückgängig</button>`;
  clearTimeout(undoT); undoT = setTimeout(() => { const x = $("#undo"); if (x) x.remove(); }, 4000);
}
function freeDlg(evId, key) {
  sheet(`<h2>Freitext-Strafe – ${esc(personName(key))}</h2>
  <div class="row"><select id="ftcat"><option value="">Freitext</option>${S.catalog.filter(c => c.free).map(c => `<option value="${c.id}">${esc(c.name)}</option>`).join("")}</select>
  <input id="fttext" class="grow" placeholder="Text (z. B. Handy auf dem Tisch)"></div>
  <div class="row" style="margin-top:10px"><input id="ftamt" inputmode="decimal" placeholder="Betrag €" class="grow"><button onclick="closeSheet()">Abbrechen</button><button class="pri" onclick="addFreeE('${evId}','${key}')">Hinzufügen</button></div>`);
  setTimeout(() => { const a = $("#ftamt"); a && a.focus(); }, 50);
}
function addFreeE(evId, key) {
  const amt = toCents($("#ftamt").value); if (amt <= 0) return toast("Bitte Betrag eingeben");
  const catId = $("#ftcat").value, c = S.catalog.find(x => x.id === catId), t = $("#fttext").value.trim();
  const ev = byId(evId), e = { id: uid(), key, cat: catId || "free", amount: amt, text: (c ? c.name : "Freitext") + (t ? ": " + t : "") };
  ev.entries = ev.entries.concat([e]); saveEntries(ev); closeSheet(); buzz(15); render(); undoBar(ev, e);
}
function toggleAbs(evId, key) {
  const ev = byId(evId); if (ev.status === "final") return;
  const absent = { ...ev.absent };
  if (absent[key]) delete absent[key]; else { if (ev.entries.some(e => e.key === key)) return toast("Hat schon Strafen – erst löschen"); absent[key] = true; }
  w(updateDoc(evRef(evId), { absent }));
}
function addGuest(evId) {
  const n = $("#gname").value.trim(); if (!n) return;
  const key = "g:" + n.toLowerCase().replace(/[^a-z0-9äöüß]+/g, "-");
  const ev = byId(evId);
  w(setDoc(doc(db, "guests", key), { name: n }));
  if (!ev.guests.some(g => g.key === key)) w(updateDoc(evRef(evId), { guests: ev.guests.concat([{ key }]) }));
  $("#gname").value = "";
}
function delGuest(evId, key) { const ev = byId(evId); w(updateDoc(evRef(evId), { guests: ev.guests.filter(g => g.key !== key) })); }

// ---------- Runden (Geburtstag, Zeitung …) ----------
const openRounds = k => S.rounds.filter(r => r.key === k && !r.done);
const roundLabel = r => r.reason + (r.note ? ` (${r.note})` : "");
let autoDone = false;
function autoRounds() {
  if (autoDone || !loaded.rounds || !loaded.members || !["schrift", "praes", "admin"].includes(role) || isVertreter) return;
  autoDone = true;
  const since = S.settings.roundsSince || "2026-12-02", t = today();
  for (let y = +since.slice(0, 4); y <= +t.slice(0, 4); y++) S.members.filter(m => m.active && m.bday).forEach(m => {
    const d = `${y}-${m.bday}`, id = `bday-${m.id}-${y}`;
    if (d >= since && d <= t && !S.rounds.some(r => r.id === id)) setDoc(doc(db, "rounds", id), { key: m.id, reason: "Geburtstag", note: "", date: d, auto: true, done: false }).catch(e => console.warn(e));
  });
}
function roundsCard(forSchrift, evId) {
  const people = activeMembers().map(m => m.id).concat(Object.keys(S.guests)).map(k => [k, openRounds(k)]).filter(([, r]) => r.length);
  const list = people.length ? `<ul class="entries">${people.map(([k, rs]) => { const r = rs.slice().sort((a, b) => (a.date || "").localeCompare(b.date || ""))[0];
    return `<li><span><b>${esc(personName(k))}</b> – ${rs.length} offen <span class="mut">(${esc([...new Set(rs.map(roundLabel))].join(", "))})</span></span><span>${forSchrift ? `<button class="ok" onclick="roundDone('${r.id}','${evId || ""}')">Runde gegeben</button>` : `<button onclick="roundDel('${r.id}')">−1</button>`}</span></li>`; }).join("")}</ul>
    <p class="mut">Gesamt: ${people.reduce((a, [, rs]) => a + rs.length, 0)} offene Runden</p>` : '<p class="mut">Keine offenen Runden.</p>';
  const done = forSchrift && evId ? S.rounds.filter(r => r.done && r.doneEv === evId) : [];
  return `<div class="card"><h2>🍻 Offene Runden</h2>${list}${done.length ? `<p class="mut">Heute gegeben: ${done.map(r => `${esc(personName(r.key))} <button onclick="roundUndo('${r.id}')">Rückgängig</button>`).join(" · ")}</p>` : ""}
  ${!forSchrift ? `<div class="row" style="margin-top:10px"><select id="rk">${activeMembers().map(m => `<option value="${m.id}">${esc(nick(m))}</option>`).join("")}${Object.entries(S.guests).sort((a, b) => a[1].localeCompare(b[1], "de")).map(([k, n]) => `<option value="${k}">${esc(n)} (Gast)</option>`).join("")}</select><select id="rr"><option>Zeitung</option><option>Geburtstag</option><option>Sonstiges</option><option>Übertrag</option></select><input id="rn" class="grow" placeholder="Notiz (optional)"><input id="rc" inputmode="numeric" value="1" style="width:60px" aria-label="Anzahl"><button onclick="roundAdd()">Runde eintragen</button></div>
  <p class="mut">Geburtstags-Runden trägt die App automatisch ein.</p><p><button class="pri" onclick="makeRoundsPdf()">Runden-Liste als PDF</button></p>` : ""}</div>`;
}
function roundAdd() {
  const n = Math.max(1, Math.min(50, parseInt($("#rc").value, 10) || 1));
  for (let i = 0; i < n; i++) w(setDoc(doc(db, "rounds", uid()), { key: $("#rk").value, reason: $("#rr").value, note: $("#rn").value.trim(), date: today(), auto: false, done: false }));
  toast(n > 1 ? `${n} Runden eingetragen` : "Runde eingetragen"); $("#rc").value = "1";
}
function roundDone(id, evId) { w(updateDoc(doc(db, "rounds", id), { done: true, doneDate: today(), doneEv: evId || "" })); buzz(15); }
function roundUndo(id) { w(updateDoc(doc(db, "rounds", id), { done: false, doneDate: "", doneEv: "" })); }
function roundDel(id) { confirmBox("Eine offene Runde dieser Person löschen?", "Löschen", () => w(deleteDoc(doc(db, "rounds", id)))); }

// ---------- Präsident ----------
function vPruefen() {
  if (editEvening) { const ev = byId(editEvening); if (ev) return renderEvening(ev); editEvening = null; }
  const drafts = S.evenings.filter(e => e.status === "entwurf" || (role === "admin" && e.status === "offen")), finals = S.evenings.filter(e => e.status === "final");
  const last = finals.filter(e => !e.imported).slice(-1)[0];
  $("#main").innerHTML = `
  <div class="card"><h2>Zur Prüfung</h2>${drafts.length ? drafts.map(ev => `
    <div class="sub"><div class="row" style="justify-content:space-between"><b style="font-size:17px">Abend ${fmtDate(ev.date)} <span class="pill ${ev.status}">${ev.status === "entwurf" ? "Entwurf" : ev.status}</span></b>
    <div class="row"><button onclick="edit('${ev.id}')">Prüfen / korrigieren</button><button class="pri" onclick="askFinal('${ev.id}')">Final abschließen</button>${role === "admin" ? `<button onclick="askDelete('${ev.id}')">Löschen</button>` : ""}</div></div>
    ${summaryCard(ev)}</div>`).join("") : '<p class="mut">Kein Abend wartet auf Prüfung.</p>'}</div>
  ${loaded.rounds ? roundsCard(false) : ""}
  <div class="card"><h2>Abgeschlossene Abende</h2>${finals.length ? `<table>${finals.slice().reverse().map(ev => `<tr><td>${fmtDate(ev.date)}${ev.imported ? ' <span class="pill">Papierbogen</span>' : ""}</td><td class="r"><div class="row" style="justify-content:flex-end">${ev.imported ? (role === "admin" ? `<button onclick="askDelete('${ev.id}')">Löschen</button>` : "") : `<button class="pri" onclick="makePdf('${ev.date}')">PDF erstellen</button>`} ${ev === last ? `<button onclick="askUnfinal('${ev.id}')">Zurücknehmen</button>` : ""}</div></td></tr>`).join("")}</table>` : '<p class="mut">Noch keiner.</p>'}
  <p class="mut">Das PDF zeigt den offenen Stand je Person, so wie er gerade ist.</p></div>`;
}
function askFinal(id) {
  const ev = byId(id);
  confirmBox(`Abend ${fmtDate(ev.date)} final abschließen? Wer noch offene Beträge hat, bekommt die Extrastrafe von ${eur(S.settings.extra)}.`, "Final abschließen", () => finalize(ev));
}
function askDelete(id) {
  const ev = byId(id);
  confirmBox(`Abend ${fmtDate(ev.date)} komplett löschen? Alle erfassten Strafen dieses Abends gehen verloren.`, "Löschen", () => { w(deleteDoc(evRef(id))); toast("Abend gelöscht"); });
}
function finalize(ev) {
  const b = writeBatch(db);
  const keys = new Set(S.ledger.map(e => e.key));
  keys.forEach(k => { if (balance(k) > 0) b.set(doc(db, "ledger", uid()), { key: k, date: ev.date, type: "extra", amount: S.settings.extra, text: "Extrastrafe (nicht gezahlt)", ev: ev.id }); });
  const paid = ev.paid || {};
  eveningCharges(ev).forEach(c => {
    b.set(doc(db, "ledger", uid()), { key: c.key, date: ev.date, type: "abend", amount: c.total, text: c.abs ? "Abwesend: Beitrag + Höchststrafe" : "Beitrag + Strafen", ev: ev.id });
    if (paid[c.key]) b.set(doc(db, "ledger", uid()), { key: c.key, date: ev.date, type: "bar", amount: -c.total, text: "Bar bezahlt am Abend", ev: ev.id, at: Date.now() });
  });
  b.update(evRef(ev.id), { status: "final" });
  w(b.commit()); toast("Final abgeschlossen");
}
function askUnfinal(id) {
  const ev = byId(id);
  confirmBox(`Finalen Abschluss vom ${fmtDate(ev.date)} zurücknehmen? Der Abend geht zurück in den Entwurf.`, "Zurücknehmen", () => {
    const b = writeBatch(db);
    S.ledger.filter(e => e.ev === id).forEach(e => b.delete(doc(db, "ledger", e.id)));
    b.update(evRef(id), { status: "entwurf" }); w(b.commit());
  });
}
async function makePdf(date) {
  const pdf = new jsPDF({ unit: "mm", format: "a4" });
  pdf.setFont("helvetica", "bold"); pdf.setFontSize(15);
  pdf.text(`Ausstehende Kegelbeiträge zum ${fmtDate(date)}`, 20, 38);
  try { const img = await fetch("logo.png").then(r => r.blob()).then(b => new Promise(res => { const fr = new FileReader(); fr.onload = () => res(fr.result); fr.readAsDataURL(b); })); pdf.addImage(img, "PNG", 145, 18, 45, 35); } catch (e) { }
  const rows = activeMembers().slice().sort((a, b) => (a.last + a.first).localeCompare(b.last + b.first, "de")).map(m => [memberName(m), balance(m.id)])
    .concat(Object.keys(S.guests).filter(k => balance(k) > 0).map(k => [S.guests[k] + " (Gast)", balance(k)]));
  const x0 = 20, x1 = 115, x2 = 150, x3 = 190; let y = 60; const rh = 8.5;
  pdf.setFillColor(217, 217, 217); pdf.rect(x0, y, x3 - x0, 13, "F");
  pdf.setFontSize(12); pdf.text("Name", x0 + 1.5, y + 6); pdf.text("Ausstehende", x2 - 2, y + 5.5, { align: "right" }); pdf.text("Beiträge", x2 - 6, y + 11, { align: "right" }); pdf.text("Bezahlt?", (x2 + x3) / 2, y + 6, { align: "center" });
  pdf.setLineWidth(.4); pdf.rect(x0, y, x3 - x0, 13);
  [x1, x2].forEach(x => pdf.line(x, y, x, y + 13 + rows.length * rh));
  y += 13; pdf.setFont("helvetica", "normal"); pdf.setFontSize(11);
  rows.forEach(([n, b]) => { pdf.rect(x0, y, x3 - x0, rh); pdf.text(n, x0 + 1.5, y + 5.8); pdf.text(b > 0 ? eur(b) : "- €", x2 - 2, y + 5.8, { align: "right" }); pdf.rect((x2 + x3) / 2 - 1.6, y + 2.6, 3.2, 3.2); y += rh; });
  pdf.setFont("helvetica", "bold"); pdf.setFontSize(11);
  pdf.text(`IBAN: ${S.settings.iban}`, x0, y + 18); pdf.text(`BIC: ${S.settings.bic}`, x0, y + 24);
  const name = `${date.replace(/-/g, "_")}_Ausstehende_Kegelbeitraege.pdf`;
  const blob = pdf.output("blob"), file = new File([blob], name, { type: "application/pdf" });
  const url = URL.createObjectURL(blob);
  const canShare = navigator.canShare && navigator.canShare({ files: [file] });
  window._pdfFile = file;
  window._pdfUrl = url;
  sheet(`<div class="row"><h2 class="grow" style="margin:0">PDF ist fertig</h2><button onclick="closeSheet()">Schließen</button></div>
  <p class="mut">${esc(name)}</p>
  <div class="row" style="margin:10px 0">${canShare ? `<button class="pri" onclick="sharePdf()">Teilen (z. B. WhatsApp)</button>` : ""}<button onclick="openPdf()">Öffnen</button><a href="${url}" download="${esc(name)}"><button>Herunterladen</button></a></div>
  <div class="card"><h2>Ausstehende Kegelbeiträge zum ${fmtDate(date)}</h2><table><tr><th>Name</th><th class="r">Ausstehend</th></tr>${rows.map(([n, b]) => `<tr><td>${esc(n)}</td><td class="r">${b > 0 ? eur(b) : "- €"}</td></tr>`).join("")}</table>
  <p class="mut">IBAN: ${esc(S.settings.iban)} · BIC: ${esc(S.settings.bic)}</p></div>`);
}
function openPdf() { const a = document.createElement("a"); a.href = window._pdfUrl; a.target = "_blank"; a.rel = "noopener"; document.body.appendChild(a); a.click(); a.remove(); }
async function makeRoundsPdf() {
  const date = nextDate();
  const pdf = new jsPDF({ unit: "mm", format: "a4" });
  pdf.setFont("helvetica", "bold"); pdf.setFontSize(15);
  pdf.text(`Ausstehende Runden zum ${fmtDate(date)}`, 20, 38);
  try { const img = await fetch("logo.png").then(r => r.blob()).then(b => new Promise(res => { const fr = new FileReader(); fr.onload = () => res(fr.result); fr.readAsDataURL(b); })); pdf.addImage(img, "PNG", 145, 18, 45, 35); } catch (e) { }
  const rows = activeMembers().map(m => [memberName(m), openRounds(m.id).length])
    .concat(Object.entries(S.guests).filter(([k]) => openRounds(k).length).map(([k, n]) => [n, openRounds(k).length]))
    .sort((a, b) => a[0].localeCompare(b[0], "de"));
  const x0 = 20, x1 = 120, x2 = 160; let y = 60; const rh = 8.5;
  pdf.setFillColor(217, 217, 217); pdf.rect(x0, y, x2 - x0, 13, "F");
  pdf.setFontSize(12); pdf.text("Name", x0 + 1.5, y + 6); pdf.text("Runden", (x1 + x2) / 2, y + 6, { align: "center" });
  pdf.setLineWidth(.4); pdf.rect(x0, y, x2 - x0, 13); pdf.line(x1, y, x1, y + 13 + rows.length * rh);
  y += 13; pdf.setFont("helvetica", "normal"); pdf.setFontSize(11);
  rows.forEach(([n, c]) => { pdf.rect(x0, y, x2 - x0, rh); pdf.text(n, x0 + 1.5, y + 5.8); pdf.text(String(c), (x1 + x2) / 2, y + 6.2, { align: "center" }); y += rh; });
  pdf.text("Gesamt:", x0 + 1.5, y + 12); pdf.text(String(rows.reduce((a, r) => a + r[1], 0)), (x1 + x2) / 2, y + 12, { align: "center" });
  const name = `${date.replace(/-/g, "_")}_Ausstehende_Runden.pdf`;
  const blob = pdf.output("blob"), file = new File([blob], name, { type: "application/pdf" }), url = URL.createObjectURL(blob);
  const canShare = navigator.canShare && navigator.canShare({ files: [file] });
  window._pdfFile = file; window._pdfUrl = url;
  sheet(`<div class="row"><h2 class="grow" style="margin:0">Runden-Liste ist fertig</h2><button onclick="closeSheet()">Schließen</button></div><p class="mut">${esc(name)}</p>
  <div class="row" style="margin:10px 0">${canShare ? `<button class="pri" onclick="sharePdf()">Teilen (z. B. WhatsApp)</button>` : ""}<button onclick="openPdf()">Öffnen</button><a href="${url}" download="${esc(name)}"><button>Herunterladen</button></a></div>`);
}
async function sharePdf() { try { await navigator.share({ files: [window._pdfFile], title: window._pdfFile.name }); } catch (e) { } }

// ---------- Kassierer ----------
function vOffen() {
  const keys = activeMembers().map(m => m.id).concat(Object.keys(S.guests));
  const rows = keys.map(k => ({ k, b: balance(k), paid: S.ledger.filter(e => e.key === k && (e.type === "zahlung" || e.type === "bar")).sort((a, b) => (a.at || 0) - (b.at || 0)).slice(-1)[0] })).filter(r => r.b > 0 || r.paid);
  const total = rows.reduce((a, r) => a + Math.max(0, r.b), 0);
  const pend = S.evenings.filter(e => e.status === "entwurf");
  $("#main").innerHTML = `${pend.map(e => summaryCard(e, `Abend ${fmtDate(e.date)} – schon bar bezahlt?`)).join("")}<div class="card"><h2>Offene Beträge</h2><p class="mut">Nach Kontoauszug abhaken. Wer beim nächsten finalen Abschluss noch offen ist, bekommt die Extrastrafe (${eur(S.settings.extra)}).</p>
  <table><tr><th>Name</th><th class="r">Offen</th><th></th></tr>${rows.map(r => `<tr><td>${esc(personName(r.k))}</td><td class="r">${r.b > 0 ? eur(r.b) : "–"}</td>
  <td class="r">${r.b > 0 ? `<button class="ok" onclick="pay('${r.k}')">Bezahlt</button>` : r.paid.type === "bar" ? `<span class="mut">bar bezahlt ${eur(-r.paid.amount)}</span>` : `<span class="mut">bezahlt ${eur(-r.paid.amount)}</span> <button onclick="unpay('${r.paid.id}')">Rückgängig</button>`}</td></tr>`).join("")}
  <tr class="tsum"><td>Summe offen</td><td class="r nw">${eur(total)}</td><td></td></tr></table></div>
  <div class="card"><h2>Anfangssaldo / Korrektur</h2><p class="mut">Einmalig beim Start oder für Korrekturen. Positiv = schuldet, negativ = Guthaben.</p>
  <div class="row"><select id="sk">${activeMembers().map(m => `<option value="${m.id}">${esc(nick(m))} (${esc(memberName(m))})</option>`).join("")}</select><input id="sa" inputmode="decimal" placeholder="Betrag €" style="width:110px"><button onclick="addStart()">Buchen</button></div>
  ${S.ledger.filter(e => e.type === "start").length ? `<ul class="entries">${S.ledger.filter(e => e.type === "start").map(e => `<li><span>${esc(personName(e.key))} · ${fmtDate(e.date)}</span><span>${eur(e.amount)} <button onclick="unpay('${e.id}')">Löschen</button></span></li>`).join("")}</ul>` : ""}</div>`;
}
function pay(k) { w(setDoc(doc(db, "ledger", uid()), { key: k, date: today(), type: "zahlung", amount: -balance(k), text: "Zahlung", at: Date.now() })); }
function unpay(id) { w(deleteDoc(doc(db, "ledger", id))); }
function addStart() { const a = toCents($("#sa").value); if (!a) return; w(setDoc(doc(db, "ledger", uid()), { key: $("#sk").value, date: today(), type: "start", amount: a, text: "Anfangssaldo/Korrektur", at: Date.now() })); $("#sa").value = ""; toast("Gebucht"); }

function vKatalog() {
  const v = c => (c / 100).toFixed(2).replace(".", ",");
  $("#main").innerHTML = `<div class="card"><h2>Einstellungen</h2>
  <div class="fgrid"><label>Beitrag je Abend (€)<input id="sb" inputmode="decimal" value="${v(S.settings.beitrag)}"></label>
  <label>Extrastrafe (€)<input id="se" inputmode="decimal" value="${v(S.settings.extra)}"></label>
  <label class="wide">IBAN<input id="si" value="${esc(S.settings.iban)}"></label><label class="wide">BIC<input id="sc" value="${esc(S.settings.bic)}"></label>
  <label class="wide">Nächster Kegeltermin<input type="date" id="sd" value="${nextDate()}"></label><label>Beginn<input type="time" id="st" value="${esc(S.settings.start || "20:00")}"></label><label>Rhythmus (Tage)<input id="sr" inputmode="numeric" value="${S.settings.rhythm || 28}"></label></div>
  <p class="mut">Extrastrafe = Aufschlag für alle, die bis zum nächsten finalen Abschluss nicht gezahlt haben.</p>
  <button class="pri" onclick="saveSettings()">Speichern</button></div>
  <div class="card"><h2>Datensicherung</h2><p class="mut">Lädt alle Daten als Excel-Datei herunter: Mitglieder, Strafenkatalog, alle Abende mit jeder einzelnen Strafe, Buchungen und Einstellungen. Am besten nach jedem Kegelabend einmal sichern.</p><button onclick="exportXlsx()">Excel-Sicherung herunterladen</button></div>
  <div class="card"><h2>Strafenkatalog</h2><div class="list">
  ${S.catalog.map(c => `<div class="crow"><textarea class="nm" rows="${c.name.length > 20 ? 2 : 1}" onchange="catSet('${c.id}','name',this.value.replace(/\s+/g, ' ').trim())" aria-label="Strafe">${esc(c.name)}</textarea>${c.free ? '<span class="mut fr">frei</span>' : `<input class="amt" inputmode="decimal" value="${v(c.amount)}" onchange="catSet('${c.id}','amount',this.value)" aria-label="Betrag">`}<button class="x" onclick="catDel('${c.id}')" aria-label="Entfernen">✕</button></div>`).join("")}</div>
  <div class="row" style="margin-top:12px"><input id="cn" class="grow" placeholder="Neue Strafe"><input id="ca" inputmode="decimal" placeholder="€ (leer = frei)" style="width:130px"><button onclick="catAdd()">Hinzufügen</button></div></div>`;
}
function exportXlsx() {
  const d = n => (n / 100);
  const wb = XU.book_new();
  const add = (name, rows) => XU.book_append_sheet(wb, XU.json_to_sheet(rows.length ? rows : [{}]), name);
  add("Mitglieder", S.members.map(m => ({ Nachname: m.last, Vorname: m.first, Rufname: nick(m), Aktiv: m.active ? "ja" : "nein", Offen_EUR: d(balance(m.id)), ID: m.id })));
  add("Gäste", Object.entries(S.guests).map(([k, n]) => ({ Name: n, Offen_EUR: d(balance(k)), ID: k })));
  add("Strafenkatalog", S.catalog.map(c => ({ Strafe: c.name, Betrag_EUR: c.free ? "frei" : d(c.amount), ID: c.id })));
  add("Abende", S.evenings.map(e => ({ Datum: e.date, Uhrzeit: e.time, Status: e.status, Papierbogen: e.imported ? "ja" : "", Anwesend: present(e).length, Abwesend: Object.keys(e.absent || {}).map(personName).join(", "), Gäste: e.guests.map(g => personName(g.key)).join(", "), Strafen_EUR: d(e.entries.reduce((a, x) => a + x.amount, 0)), ID: e.id })));
  add("Strafen", S.evenings.flatMap(e => e.entries.map(x => ({ Datum: e.date, Name: personName(x.key), Strafe: x.text, Betrag_EUR: d(x.amount), Abend_ID: e.id }))));
  add("Buchungen", S.ledger.slice().sort((a, b) => (a.date || "").localeCompare(b.date || "")).map(l => ({ Datum: l.date, Name: personName(l.key), Art: l.type, Text: l.text, Betrag_EUR: d(l.amount), ID: l.id })));
  add("Einstellungen", [{ Beitrag_EUR: d(S.settings.beitrag), Extrastrafe_EUR: d(S.settings.extra), IBAN: S.settings.iban, BIC: S.settings.bic, Nächster_Termin: nextDate(), Rhythmus_Tage: S.settings.rhythm || 28, Beginn: S.settings.start || "20:00", Exportiert: new Date().toLocaleString("de-DE") }]);
  const blob = new Blob([xwrite(wb, { bookType: "xlsx", type: "array" })], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  const a = document.createElement("a"); a.href = URL.createObjectURL(blob); a.download = `${today().replace(/-/g, "_")}_Kegelkasse_Sicherung.xlsx`; document.body.appendChild(a); a.click(); a.remove();
  toast("Sicherung wird heruntergeladen");
}
function saveSettings() { w(setDoc(doc(db, "settings", "main"), { ...S.settings, beitrag: toCents($("#sb").value), extra: toCents($("#se").value), iban: $("#si").value.trim(), bic: $("#sc").value.trim(), anchor: $("#sd").value || S.settings.anchor || "2026-11-27", rhythm: parseInt($("#sr").value, 10) || 28, start: $("#st").value || "20:00" }));
  setDoc(doc(db, "public", "schedule"), { anchor: $("#sd").value || S.settings.anchor || "2026-11-27", rhythm: parseInt($("#sr").value, 10) || 28, start: $("#st").value || "20:00", updated: Date.now() }).catch(e => console.warn("Kalender-Freigabe", e));
  toast("Gespeichert – der Kalender aktualisiert sich innerhalb einiger Stunden"); }
function catSet(id, f, val) { w(updateDoc(doc(db, "catalog", id), { [f]: f === "amount" ? toCents(val) : val })); }
function catDel(id) { confirmBox("Strafe aus dem Katalog entfernen? Bereits erfasste Strafen bleiben.", "Entfernen", () => w(deleteDoc(doc(db, "catalog", id)))); }
function catAdd() {
  const n = $("#cn").value.trim(); if (!n) return; const a = $("#ca").value.trim();
  const order = Math.max(0, ...S.catalog.map(c => c.order || 0)) + 1;
  w(setDoc(doc(db, "catalog", uid()), { name: n, amount: a ? toCents(a) : 0, free: !a, order }));
}
function vMitglieder() {
  const bd = m => m.bday ? m.bday.split("-").reverse().join(".") + "." : "";
  $("#main").innerHTML = `<div class="card"><h2>Mitglieder</h2><div class="list">${S.members.slice().sort((a, b) => (a.last + a.first).localeCompare(b.last + b.first, "de")).map(m => `<div class="mrow">
    <div class="n">${esc(memberName(m))}${m.active ? "" : ' <span class="pill">inaktiv</span>'}</div>
    <label class="a">Rufname<input value="${esc(m.nick || "")}" placeholder="${esc(nick(m))}" onchange="setNick('${m.id}',this.value)"></label>
    <label class="b">Geburtstag${role === "admin" ? `<input value="${bd(m)}" placeholder="TT.MM." onchange="setBday('${m.id}',this.value)" inputmode="numeric">` : `<span style="color:var(--ink);font-size:16px;padding:10px 0">${m.bday ? "🎂 " + bd(m) : "–"}</span>`}</label>
    <div class="c"><button class="sm" onclick="toggleMem('${m.id}')">${m.active ? "Deaktivieren" : "Aktivieren"}</button>${role === "admin" ? `<button class="x" onclick="delMember('${m.id}')" aria-label="Löschen">✕</button>` : ""}</div></div>`).join("")}</div>
  <p class="mut">${role === "admin" ? "Geburtstag nur mit Tag und Monat – die App trägt am Geburtstag automatisch eine Runde ein. " : ""}Der Rufname wird überall in der App angezeigt (leer = erster Vorname). Im PDF steht weiterhin „Nachname, Vorname“. Deaktivierte Mitglieder erscheinen nicht mehr an neuen Abenden und nicht im PDF.</p></div>
  <div class="card"><h2>Mitglied hinzufügen</h2><div class="row"><input id="ml" placeholder="Nachname" class="grow"><input id="mf" placeholder="Vorname" class="grow"><button onclick="addMem()">Hinzufügen</button></div></div>`;
}
function setBday(id, v) {
  const m = v.trim().match(/^(\d{1,2})\.(\d{1,2})\.?$/);
  if (v.trim() && !m) return toast("Bitte als TT.MM. eingeben, z. B. 24.03.");
  w(updateDoc(doc(db, "members", id), { bday: m ? `${m[2].padStart(2, "0")}-${m[1].padStart(2, "0")}` : "" }));
}
function setNick(id, v) { w(updateDoc(doc(db, "members", id), { nick: v.trim() })); }
async function cleanGuests() {
  const used = k => S.ledger.some(l => l.key === k) || S.rounds.some(r => r.key === k) || S.evenings.some(e => e.guests.some(g => g.key === k) || e.entries.some(x => x.key === k));
  const del = Object.keys(S.guests).filter(k => !used(k));
  for (const k of del) await deleteDoc(doc(db, "guests", k));
  return del;
}
function delMember(id) {
  const used = S.ledger.some(l => l.key === id) || S.rounds.some(r => r.key === id) || S.evenings.some(e => e.entries.some(x => x.key === id) || (e.absent || {})[id]);
  if (used) return toast("Hat schon Einträge – bitte nur deaktivieren");
  confirmBox("Mitglied endgültig löschen?", "Löschen", () => w(deleteDoc(doc(db, "members", id))));
}
function toggleMem(id) { const m = S.members.find(x => x.id === id); w(updateDoc(doc(db, "members", id), { active: !m.active })); }
function addMem() { const l = $("#ml").value.trim(), f = $("#mf").value.trim(); if (!l) return; w(setDoc(doc(db, "members", uid()), { last: l, first: f, active: true })); }

// ---------- Statistik ----------
function setStatYear(y) { UI.statYear = y; render(); }
function bars(rows, fmt, max, zeroLabel, cls) {
  const m = max ?? Math.max(1, ...rows.map(r => r[1]));
  const nz = rows.filter(r => r[1] > 0), zero = rows.filter(r => !(r[1] > 0));
  const row = ([n, v, extra]) => `<div class="br"><span class="bn">${esc(n)}</span><div class="tr"><div class="fl" style="width:${Math.max(2, Math.round(v / m * 100))}%"></div></div><span class="bv"><b>${fmt(v)}</b>${extra ? `<small>${extra}</small>` : ""}</span></div>`;
  const N = nz.length > 8 ? 6 : 8;
  return `<div class="bars ${cls || ""}">${nz.slice(0, N).map(row).join("")}</div>
  ${nz.length > N ? `<details><summary class="mut">Alle ${nz.length} anzeigen</summary><div class="bars ${cls || ""}">${nz.slice(N).map(row).join("")}</div></details>` : ""}
  ${zero.length && zeroLabel ? `<p class="mut" style="margin:8px 0 0">${zeroLabel}: ${zero.map(r => esc(r[0])).join(", ")}</p>` : ""}`;
}
function vStatistik() {
  const years = [...new Set(S.evenings.filter(e => e.status === "final").map(e => e.date.slice(0, 4)))].sort().reverse();
  const cur = String(new Date().getFullYear());
  if (!UI.statYear) UI.statYear = years.includes(cur) ? cur : (years[0] || cur);
  const Y = UI.statYear;
  const evs = S.evenings.filter(e => e.status === "final" && (Y === "alle" || e.date.startsWith(Y)));
  const sel = `<div class="row" style="margin-bottom:12px">${years.map(y => `<button class="${y === Y ? "sel" : ""}" onclick="setStatYear('${y}')">${y}</button>`).join("")}<button class="${Y === "alle" ? "sel" : ""}" onclick="setStatYear('alle')">Gesamt</button></div>`;
  if (!evs.length) { $("#main").innerHTML = `<div class="hi">🎳 Nächstes Kegeln: <b>${fmtLong(nextDate())}, ${esc(S.settings.start || "20:00")} Uhr</b></div>${calCard()}${shareCard()}<div class="card full"><h2>Statistik</h2>${sel}<p class="mut">Noch keine abgeschlossenen Kegelabende in diesem Zeitraum. Die Statistik füllt sich nach dem ersten final abgeschlossenen Abend.</p></div>`; return; }
  const mem = S.members.slice();
  const P = {}; const get = k => P[k] || (P[k] = { straf: 0, abende: 0, fehlt: 0, fehltKosten: 0, best: 0, bestDate: "", cats: {} });
  const catTotals = {}; let strafSum = 0, beitragSum = 0, anwesendSum = 0;
  evs.forEach(ev => {
    const pres = mem.filter(m => !ev.absent[m.id]).map(m => m.id).concat(ev.guests.map(g => g.key));
    const mx = Math.max(0, ...pres.map(k => ev.entries.filter(e => e.key === k).reduce((a, e) => a + e.amount, 0)));
    anwesendSum += pres.length;
    pres.forEach(k => { const p = get(k); p.abende++; const s = ev.entries.filter(e => e.key === k).reduce((a, e) => a + e.amount, 0); p.straf += s; if (s > p.best) { p.best = s; p.bestDate = ev.date; } strafSum += s; beitragSum += S.settings.beitrag; });
    mem.filter(m => ev.absent[m.id]).forEach(m => { const p = get(m.id); p.fehlt++; p.fehltKosten += mx; strafSum += mx; beitragSum += S.settings.beitrag; });
    ev.entries.forEach(e => { const n = e.text.split(":")[0]; get(e.key).cats[n] = (get(e.key).cats[n] || 0) + 1; catTotals[n] = (catTotals[n] || 0) + 1; });
  });
  const extra = {}; S.ledger.filter(l => l.type === "extra" && (Y === "alle" || l.date.startsWith(Y))).forEach(l => extra[l.key] = (extra[l.key] || 0) + 1);
  const isMem = k => !k.startsWith("g:");
  const people = Object.entries(P).filter(([k]) => isMem(k) && S.members.some(m => m.id === k));
  const nm = k => shortName(k);
  const catCount = (k, needle) => Object.entries(P[k].cats).filter(([n]) => n.toLowerCase().includes(needle)).reduce((a, [, c]) => a + c, 0);
  const champ = (fn) => { let best = null; people.forEach(([k, p]) => { const v = fn(k, p); if (v > 0 && (!best || v > best.v)) best = { ks: [k], v }; else if (best && v === best.v) best.ks.push(k); }); return best; };
  const who = w => esc(nm(w.ks[0])) + (w.ks.length > 1 ? ` <span class="mut">und ${w.ks.length - 1} weitere</span>` : "");
  const titles = [];
  const add = (icon, title, w, txt) => { if (w) titles.push(`<div class="tile"><div class="ic">${icon}</div><div class="t">${title}</div><div class="w">${who(w)}</div><div class="mut">${txt(w.v)}</div></div>`); };
  add("💰", "Hauptsponsor der Kegeltour", champ((k, p) => p.straf), v => `${eur(v)} Strafen`);
  const wl = people.filter(([, p]) => p.abende >= Math.min(3, evs.length)).map(([k, p]) => ({ k, v: Math.round(p.straf / p.abende) })).sort((a, b) => a.v - b.v);
  if (wl.length) { const weiss = { ks: wl.filter(x => x.v === wl[0].v).map(x => x.k), v: wl[0].v };
    titles.push(`<div class="tile"><div class="ic">😇</div><div class="t">Weiße Weste</div><div class="w">${who(weiss)}</div><div class="mut">nur ${eur(weiss.v)} Strafen pro Abend</div></div>`); }
  add("🎳", "Pumpenkönig", champ(k => catCount(k, "pumpe")), v => `${v}× gepumpt`);
  add("🗣️", "Plaudertasche", champ(k => catCount(k, "vorsagen")), v => `${v}× vorgesagt`);
  add("🃏", "Betrüger vom Dienst", champ(k => catCount(k, "betrug")), v => `${v}× erwischt`);
  add("📦", "Kugel-Kurier", champ(k => catCount(k, "kugel bringen")), v => `${v}× Kugel gebracht`);
  add("🔔", "Klingelfee", champ(k => catCount(k, "klingel")), v => `${v}× am Klingelband`);
  add("🚶", "Bahnwanderer", champ(k => catCount(k, "betreten")), v => `${v}× unerlaubt auf der Bahn`);
  add("🙌", "Zwei-Hand-Akrobat", champ(k => catCount(k, "zwei händen")), v => `${v}× beidhändig`);
  add("🔥", "Rekordabend", champ((k, p) => p.best), v => { const w = people.find(([k, p]) => p.best === v); return `${eur(v)} an einem Abend (${fmtDate(w[1].bestDate)})`; });
  add("🛋️", "Teuerstes Fernbleiben", champ((k, p) => p.fehltKosten), v => `${eur(v)} Höchststrafe fürs Fehlen`);
  add("🏠", "Stammgast", champ((k, p) => p.abende), v => `${v} von ${evs.length} Abenden dabei`);
  add("⏰", "Zinszahler des Jahres", champ(k => extra[k] || 0), v => `${v}× Extrastrafe fürs Nichtzahlen`);
  const rc = {}; S.rounds.filter(r => r.done && (Y === "alle" || (r.doneDate || r.date || "").startsWith(Y))).forEach(r => rc[r.key] = (rc[r.key] || 0) + 1);
  add("🍻", "Rundenkönig", champ(k => rc[k] || 0), v => `${v}× eine Runde gegeben`);
  const avgStraf = Math.round(strafSum / evs.length);
  const bier = Math.floor(strafSum / 250);
  const ranking = people.map(([k, p]) => [nm(k), p.straf, p.abende ? `⌀ ${eur(Math.round(p.straf / p.abende))}` : ""]).sort((a, b) => b[1] - a[1]);
  const att = people.map(([k, p]) => [nm(k), Math.round(p.abende / evs.length * 100), `${p.abende}/${evs.length}`]).sort((a, b) => b[1] - a[1]);
  const topCats = Object.entries(catTotals).sort((a, b) => b[1] - a[1]).slice(0, 8);
  $("#main").innerHTML = `<div class="hi">🎳 Nächstes Kegeln: <b>${fmtLong(nextDate())}, ${esc(S.settings.start || "20:00")} Uhr</b></div>${calCard()}${shareCard()}<div class="card full"><h2>Statistik</h2>${sel}
    <div class="tiles">
      <div class="tile"><div class="k">Kegelabende</div><div class="v">${evs.length}</div></div>
      <div class="tile"><div class="k">Strafen gesamt</div><div class="v">${eur(strafSum)}</div></div>
      <div class="tile"><div class="k">⌀ Strafen pro Abend</div><div class="v">${eur(avgStraf)}</div></div>
      <div class="tile"><div class="k">Beiträge</div><div class="v">${eur(beitragSum)}</div></div>
      <div class="tile"><div class="k">⌀ Anwesende</div><div class="v">${(anwesendSum / evs.length).toFixed(1).replace(".", ",")}</div></div>
      <div class="tile"><div class="k">Das sind etwa</div><div class="v">🍺 ${bier}</div><div class="mut">Bier à 2,50 €</div></div>
    </div></div>
  <div class="card full"><h2>Ehrentitel</h2><div class="tiles">${titles.join("")}</div></div>
  <div class="card"><h2>Strafen pro Kegler</h2>${bars(ranking, eur, null, "Ohne Strafen")}</div>
  <div class="card"><h2>Anwesenheit</h2>${bars(att, v => v + " %", 100, "Nicht dabei")}</div>
  <div class="card"><h2>Häufigste Strafen</h2>${bars(topCats, v => v + "×", null, "", "w")}</div>
  <p class="mut">Grundlage: final abgeschlossene Abende, inkl. aus Papierbögen übernommener Abende. Abwesende zählen mit der Höchststrafe des Abends.</p>`;
}

// ---------- Vertretung ----------
const fmtDT = ms => new Date(ms).toLocaleString("de-DE", { weekday: "short", day: "2-digit", month: "2-digit", hour: "2-digit", minute: "2-digit" }) + " Uhr";
const vLink = v => `${location.origin}${location.pathname}#v-${v.role}-${v.pin}`;
const vText = v => `Hallo! Du vertrittst heute in der Kegelkasse KC Red Snapper als ${ROLES[v.role]} (gültig bis ${fmtDT(v.until.toMillis())}). Einfach hier tippen, dann bist du direkt angemeldet: ${vLink(v)}`;
function vVertretung() {
  const roles = (role === "praes" || role === "admin") ? ["schrift", "kass"] : [role];
  const now = Date.now();
  $("#main").innerHTML = roles.map(r => {
    const act = vList.filter(v => v.role === r && v.until && v.until.toMillis() > now);
    return `<div class="card"><h2>Vertretung ${ROLES[r]}</h2>${act.length ? act.map(v => `
      <p>Aktiv bis <b>${fmtDT(v.until.toMillis())}</b> · PIN <b>${esc(v.pin)}</b></p>
      <div class="row"><a href="https://wa.me/?text=${encodeURIComponent(vText(v))}" target="_blank" rel="noopener"><button class="ok">Per WhatsApp senden</button></a>
      <button onclick="shareV('${v.pin}')">Anders teilen</button><button onclick="endV('${v.pin}')">Vertretung beenden</button></div>`).join("")
      : `<p class="mut">Der Vertreter bekommt einen Link, mit dem er direkt angemeldet ist. Der Zugang gilt 24 Stunden und nur für diese Rolle.</p>
      <button class="pri" onclick="createV('${r}')">Vertretung einrichten</button>`}</div>`;
  }).join("");
}
async function createV(r) {
  if (!navigator.onLine) return toast("Dafür wird Internet gebraucht");
  for (let i = 0; i < 6; i++) {
    const pin = String(Math.floor(1000 + Math.random() * 9000));
    try {
      await setDoc(doc(db, "pins", pin), { role: r, vertretung: true, until: Timestamp.fromMillis(Date.now() + 24 * 3600 * 1000), by: auth.currentUser.uid });
      toast("Vertretung eingerichtet"); return;
    } catch (e) { console.warn(e); }
  }
  toast("Hat nicht geklappt – bitte erneut versuchen");
}
async function shareV(pin) {
  const v = vList.find(x => x.pin === pin); if (!v) return;
  try { if (navigator.share) await navigator.share({ text: vText(v) }); else { await navigator.clipboard.writeText(vText(v)); toast("Text kopiert"); } } catch (e) { }
}
function endV(pin) { confirmBox("Vertretung jetzt beenden? Der Vertreter wird sofort abgemeldet.", "Beenden", () => { w(deleteDoc(doc(db, "pins", pin))); toast("Vertretung beendet"); }); }

// ---------- Ämter-Chronik ----------
function vChronik() {
  if (!loaded.offices) { $("#main").innerHTML = `<div class="card">Lade …</div>`; return; }
  const ed = role === "admin";
  $("#main").innerHTML = `<div class="card"><h2>🏛️ Ämter-Chronik</h2><p class="mut">Präsident, Schriftführer und Kassierer werden jedes Jahr neu gewählt und sind ein Kalenderjahr im Amt.</p>${officesHtml(ed)}</div>
  ${ed ? `<div class="card"><h2>Eintrag hinzufügen</h2>
  <div class="fgrid f3"><label>Amt<input id="oa" list="amtlist"></label><datalist id="amtlist">${[...new Set(["Präsident", "Schriftführer", "Kassierer", ...S.offices.map(o => o.amt)])].map(a => `<option value="${esc(a)}">`).join("")}</datalist>
  <label>Name<input id="op" list="perslist" placeholder="Rufname"></label><datalist id="perslist">${S.members.map(m => `<option value="${esc(nick(m))}">`).join("")}</datalist>
  <label>Jahr<input id="of" inputmode="numeric" value="${new Date().getFullYear()}"></label></div>
  <button class="pri" onclick="officeAdd()">Eintragen</button>
  <p class="mut">Gleiches Amt und Jahr erneut eintragen = ersetzen.</p></div>` : ""}`;
}

// ---------- Admin: PINs ----------
async function vAdmin() {
  $("#main").innerHTML = `<div class="card"><h2>PINs ändern</h2><p class="mut">Neue PIN für eine Rolle setzen (mindestens 4 Ziffern). Die alte PIN wird sofort ungültig, wer damit angemeldet ist, wird abgemeldet.</p>
  <div class="row"><select id="pr">${Object.entries(ROLES).map(([k, r]) => `<option value="${k}">${r}</option>`).join("")}</select><input id="pn" inputmode="numeric" placeholder="Neue PIN" class="grow"><button class="pri" onclick="setPin()">Setzen</button></div></div>
  <div class="card"><h2>Per WhatsApp einladen</h2><p class="mut">Der Empfänger ist mit einem Tipp dauerhaft in der gewählten Rolle angemeldet. Der Link wirkt wie die PIN – Amtsträger-Einladungen nur direkt an die Person schicken, nicht in die Gruppe.</p>
  <div class="row"><select id="ir">${["mitglied", "schrift", "praes", "kass"].map(k => `<option value="${k}">${ROLES[k]}</option>`).join("")}</select><button class="ok" onclick="invite()">Einladung erstellen</button></div><div id="invout"></div></div>
  <div class="card"><h2>Alle Geräte abmelden</h2><p class="mut">Meldet alle Geräte ab, z. B. beim Ämterwechsel. Du bleibst angemeldet.</p><button onclick="kickAll()">Alle anderen abmelden</button></div>`;
}
async function setPin() {
  const r = $("#pr").value, p = $("#pn").value.trim();
  if (!/^\d{4,}$/.test(p)) return toast("Mindestens 4 Ziffern");
  try {
    const all = await getDocs(collection(db, "pins")); const b = writeBatch(db);
    all.docs.forEach(d => { if (d.data().role === r && !d.data().vertretung) b.delete(d.ref); });
    b.set(doc(db, "pins", p), { role: r }); await b.commit(); $("#pn").value = ""; toast(`PIN für ${ROLES[r]} geändert`);
  } catch (e) { console.error(e); toast("Fehler beim Speichern"); }
}
function offYear(o) { return String(o.year || o.from || ""); }
function officesHtml(edit) {
  if (!S.offices.length) return '<p class="mut">Noch keine Einträge.</p>';
  const order = ["Präsident", "Schriftführer", "Kassierer"], cy = String(new Date().getFullYear());
  const amts = [...new Set(S.offices.map(o => o.amt))].sort((a, b) => ((order.indexOf(a) + 1) || 99) - ((order.indexOf(b) + 1) || 99) || a.localeCompare(b, "de"));
  const years = [...new Set(S.offices.map(offYear).filter(Boolean))].sort().reverse();
  const cell = (a, y) => { const o = S.offices.find(x => x.amt === a && offYear(x) === y);
    if (!o) return '<span class="none">–</span>';
    return edit ? `<button class="del" onclick="officeDel('${o.id}')" title="Antippen zum Löschen">${esc(o.name)}</button>` : esc(o.name); };
  const short = a => ({ "Schriftführer": "Schriftf." })[a] || a;
  const cnt = {}; S.offices.forEach(o => { if (offYear(o) <= cy) cnt[o.name] = (cnt[o.name] || 0) + 1; });
  const top = Object.entries(cnt).sort((a, b) => b[1] - a[1]).slice(0, 3);
  return `<div class="tbl"><table class="chron"><tr><th>Jahr</th>${amts.map(a => `<th>${esc(short(a))}</th>`).join("")}</tr>
  ${years.map(y => `<tr class="${y === cy ? "cur" : y > cy ? "fut" : ""}"><td>${y}</td>${amts.map(a => `<td>${cell(a, y)}</td>`).join("")}</tr>`).join("")}</table></div>
  <div class="legend mut"><span><span class="pill final">${cy}</span> amtierender Vorstand</span>${years.some(y => y > cy) ? "<span>grau = bereits gewählt</span>" : ""}${edit ? "<span>Namen antippen = Eintrag löschen</span>" : ""}</div>
  ${!edit && top.length ? `<p class="mut" style="margin:10px 0 0">Meiste Amtsjahre: ${top.map(([n, c]) => `<b style="color:var(--ink)">${esc(n)}</b> ${c}×`).join(" · ")}</p>` : ""}`;
}
function officeAdd() {
  const amt = $("#oa").value.trim(), name = $("#op").value.trim(), year = $("#of").value.trim();
  if (!amt || !name) return toast("Amt und Name angeben");
  if (!/^\d{4}$/.test(year)) return toast("Jahr vierstellig angeben, z. B. 2026");
  const ex = S.offices.find(o => o.amt.toLowerCase() === amt.toLowerCase() && offYear(o) === year);
  w(setDoc(doc(db, "offices", ex ? ex.id : uid()), { amt: ex ? ex.amt : amt, name, year })); $("#op").value = "";
}
function officeDel(id) { confirmBox("Diesen Eintrag aus der Chronik löschen?", "Löschen", () => w(deleteDoc(doc(db, "offices", id)))); }
async function invite() {
  const r = $("#ir").value;
  try {
    const all = await getDocs(collection(db, "pins"));
    const p = all.docs.find(d => d.data().role === r && !d.data().vertretung);
    if (!p) return toast("Für diese Rolle ist keine PIN gesetzt");
    const link = APP + "#login-" + r + "-" + p.id;
    const text = r === "mitglied" ? sharePinText(p.id)
      : `Hallo! Du bist jetzt ${ROLES[r]} in unserer Kegelkasse vom KC Red Snapper. Einfach hier tippen, dann bist du direkt angemeldet: ${link} – danach im Browser-Menü „Zum Startbildschirm hinzufügen“. Bitte den Link nicht weiterleiten.`;
    $("#invout").innerHTML = `<div class="row" style="margin-top:10px"><a href="${wa(text)}" target="_blank" rel="noopener"><button class="pri">Einladung als ${ROLES[r]} per WhatsApp senden</button></a></div>`;
  } catch (e) { console.error(e); toast("Fehler beim Lesen der PINs"); }
}
async function kickAll() {
  try {
    const all = await getDocs(collection(db, "sessions")); const b = writeBatch(db);
    all.docs.forEach(d => { if (d.id !== auth.currentUser.uid) b.delete(d.ref); }); await b.commit(); toast(`${all.size - 1} Geräte abgemeldet`);
  } catch (e) { console.error(e); toast("Fehler"); }
}

// ---------- Import alter Papierbögen (nur Statistik, keine Buchungen) ----------
// data = { date, time, absent: [Nachname, ...], guests: [Name, ...], entries: [[Name, Strafe, Anzahl], ...] }
async function importSheet(data) {
  if (role !== "admin") throw new Error("nur Admin");
  const findKey = n => {
    const g = (data.guests || []).find(x => x.toLowerCase() === n.toLowerCase());
    if (g) return "g:" + g.toLowerCase().replace(/[^a-z0-9äöüß]+/g, "-");
    const hits = S.members.filter(m => memberName(m).toLowerCase().startsWith(n.toLowerCase()) || nick(m).toLowerCase() === n.toLowerCase());
    if (hits.length !== 1) throw new Error("Name nicht eindeutig: " + n);
    return hits[0].id;
  };
  const absent = {}; (data.absent || []).forEach(n => absent[findKey(n)] = true);
  const guests = (data.guests || []).map(n => ({ key: findKey(n) }));
  for (const n of data.guests || []) await setDoc(doc(db, "guests", findKey(n)), { name: n });
  const entries = [];
  data.entries.forEach(([n, catName, count]) => {
    if (catName === "Freitext") { entries.push({ id: uid(), key: findKey(n), cat: "free", amount: Math.round(count * 100), text: "Freitext (Papierbogen)" }); return; }
    const c = S.catalog.find(x => x.name.toLowerCase() === catName.toLowerCase()); if (!c) throw new Error("Strafe unbekannt: " + catName);
    const key = findKey(n); for (let i = 0; i < count; i++) entries.push({ id: uid(), key, cat: c.id, amount: c.amount, text: c.name });
  });
  const id = uid();
  await setDoc(evRef(id), { date: data.date, time: data.time || "", status: "offen", absent, guests, entries, created: Date.now(), imported: true });
  await updateDoc(evRef(id), { status: "final" });
  return { id, entries: entries.length, absent: Object.keys(absent).length };
}

// ---------- Ersteinrichtung (einmalig, nur bei offenen Regeln) ----------
async function setupSeed(pins) {
  if (!auth.currentUser) await signInAnonymously(auth);
  const names = [["Agnesens", "Jan Erik"], ["Bollmann", "Dominik"], ["Eckrodt", "Marius"], ["Frochte", "Julian Linus"], ["Krogbeumker", "Caspar Maria"], ["Ohlmeier", "Kai Henning"], ["Peters", "Christian"], ["Pöpsel", "Max"], ["Steinhoff", "Frederik"], ["Tadick", "Jens Günter"], ["Thien", "Christoph"], ["Thien", "Nicolas"], ["Wingen", "Malte"]];
  const cat = [["Ordnungsstrafe § 10 oder § 11", 0, true], ["Pumpe", 50], ["Stafette", 100], ["Klingelband berührt", 100], ["Hinterherlaufen erfolgreich", 150], ["Hinterherlaufen erfolglos", 150], ["Abkommen von der Bahn", 150], ["Kugel rollt zurück", 150], ["Kugel bleibt liegen", 150], ["Kugel bringen erfolgreich", 200], ["Kugel bringen erfolglos", 200], ["Unberechtigtes Betreten der Bahn", 100], ["Falsche Reihenfolge", 100], ["Vorsagen", 100], ["Betrug", 250], ["Mit zwei Händen kegeln", 50]];
  const b = writeBatch(db);
  names.forEach(([l, f]) => b.set(doc(db, "members", uid()), { last: l, first: f, active: true }));
  cat.forEach(([n, a, free], i) => b.set(doc(db, "catalog", uid()), { name: n, amount: a, free: !!free, order: i }));
  b.set(doc(db, "settings", "main"), { beitrag: 1500, extra: 250, iban: "DE67 4166 0124 0142 2061 07", bic: "GENODEM1LPS" });
  Object.entries(pins).forEach(([r, p]) => b.set(doc(db, "pins", p), { role: r }));
  await b.commit();
  return "ok";
}

// ---------- Start ----------
Object.assign(window, { togglePaid, moreMenu, closeSheet, runConfirm, pickRole, login, logout, go, newEvening, setMode, setActive, back, edit, toDraft, pd, delE, freeDlg, addFreeE, toggleAbs, addGuest, delGuest, askFinal, askUnfinal, makePdf, sharePdf, openPdf, askDelete, pay, unpay, addStart, saveSettings, catSet, catDel, catAdd, toggleMem, addMem, setPin, kickAll, setupSeed, createV, shareV, endV, setStatYear, importSheet, setNick, copyCal, exportXlsx, invite, roundAdd, roundDone, roundUndo, roundDel, makeRoundsPdf, setBday, officeAdd, officeDel, delMember, cleanGuests });
$("#roleBtn").onclick = openLogin;
let linkLogin = null;
{ const m = location.hash.match(/^#v-(schrift|kass)-(\d{4,})$/); if (m) { linkLogin = { r: m[1], pin: m[2], v: true }; history.replaceState(null, "", location.pathname); }
  const n = location.hash.match(/^#login-(mitglied|schrift|praes|kass)-(\d{4,})$/); if (n) { linkLogin = { r: n[1], pin: n[2], v: false }; history.replaceState(null, "", location.pathname); } }
try { role = localStorage.getItem("kk-role"); } catch (e) { }
onAuthStateChanged(auth, async u => {
  if (u && role) {
    try { const s = await getDoc(doc(db, "sessions", u.uid)); if (s.exists() && s.data().role === role) { startListeners(); } else if (s.exists()) { role = s.data().role; startListeners(); } else role = null; }
    catch (e) { startListeners(); } // offline: Rolle aus dem Gerätespeicher
  } else if (!u) role = null;
  syncBar(); render();
  if (linkLogin) { const l = linkLogin; linkLogin = null; await doLogin(l.r, l.pin, l.v); }
});
syncBar(); render();
