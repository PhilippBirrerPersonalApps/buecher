/* Bücher – liest und schreibt die Tabellen «tblGelesen» und «tblPromoted» in einer Excel-Datei auf OneDrive. */
(function () {
  "use strict";

  const VERSION = "1.1";
  const CFG = Object.assign({ clientId: "", authority: "https://login.microsoftonline.com/consumers" }, window.APP_CONFIG || {});
  const SCOPES = ["User.Read", "Files.ReadWrite"];
  const GRAPH = "https://graph.microsoft.com/v1.0";
  const DEMO = new URLSearchParams(location.search).has("demo");
  const GENRES = ["Krimi", "Thriller", "Science-Fiction", "Roman", "Klassiker", "Abenteuer", "Sachbuch", "Biografie/Erlebnisbericht", "Philosophie/Religion", "Business", "Humor"];
  const MEDIEN = ["Kindle", "Paper", "Hörbuch", "Hörbuch/Mel account"];
  const SPRACHEN = ["DE", "EN"];
  const $ = (id) => document.getElementById(id);

  // Spalten der Excel-Tabellen (Kopfzeile -> Feld)
  const KINDS = {
    g: { name: "Gelesen", table: "tblGelesen",
      cols: [["Datum", "datum"], ["Buchtitel", "titel"], ["Autor", "autor"], ["Genre", "genre"], ["Bewertung", "bewertung"], ["Bemerkung", "bemerkung"], ["Medium", "medium"], ["Sprache", "sprache"], ["ID", "id"]] },
    p: { name: "Promoted", table: "tblPromoted",
      cols: [["Buchtitel", "titel"], ["Autor", "autor"], ["Genre", "genre"], ["Leserbewertung", "leser"], ["Inhalt", "inhalt"], ["Stimmen", "stimmen"], ["Hinweis", "hinweis"], ["ID", "id"]] }
  };
  // bewertung: eigene Sterne 1–5; leser: Durchschnitt anderer Leser, z. B. 3.85
  const NUMBERS = ["bewertung", "leser"];
  const fields = (kind) => KINDS[kind].cols.map((c) => c[1]).filter((k) => k !== "id");

  // ---------- Hilfen ----------
  const norm = (s) => String(s).normalize("NFC").replace(/\s+/g, " ").trim().toLowerCase();
  // Für die Suche: Akzente und Umlaute dürfen fehlen
  const plain = (s) => norm(s).normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/ß/g, "ss");
  const text = (v) => String(v).replace(/\r\n?/g, "\n").trim();
  // Zahl von 1 bis 5 als Text («3.85»), alles andere wird leer
  function toStars(v) {
    const n = Number(String(v).trim().replace(",", "."));
    return n >= 1 && n <= 5 ? String(n) : "";
  }
  const EPOCH = Date.UTC(1899, 11, 30);
  function toIso(v) {
    if (v === "" || v == null) return "";
    if (typeof v === "number") return new Date(EPOCH + Math.floor(v) * 86400000).toISOString().slice(0, 10);
    const s = String(v).trim();
    let m = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})$/);
    if (m) return `${m[3]}-${m[2].padStart(2, "0")}-${m[1].padStart(2, "0")}`;
    m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
    return m ? m[0] : s;
  }
  function toSerial(iso) {
    const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})$/);
    return m ? (Date.UTC(+m[1], +m[2] - 1, +m[3]) - EPOCH) / 86400000 : iso || "";
  }
  const isDate = (s) => /^\d{4}-\d{2}-\d{2}$/.test(s);
  const fmtDate = (s) => (isDate(s) ? s.split("-").reverse().join(".") : s);
  function today() {
    const d = new Date();
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  }
  const newId = () => Date.now().toString(36) + "-" + Math.random().toString(36).slice(2, 7);

  function el(tag, props, ...kids) {
    const e = document.createElement(tag);
    for (const [k, v] of Object.entries(props || {})) {
      if (k === "class") e.className = v;
      else if (k.startsWith("on")) e.addEventListener(k.slice(2), v);
      else if (v !== false) e.setAttribute(k, v === true ? "" : v);
    }
    for (const k of kids) if (k != null && k !== "") e.append(k);
    return e;
  }
  function status(id, msg, kind) {
    const b = $(id);
    b.hidden = !msg; b.textContent = msg || ""; b.className = "status" + (kind ? " " + kind : "");
  }
  let busyCount = 0;
  function busy(on) { busyCount += on ? 1 : -1; $("busy").hidden = busyCount <= 0; }

  // ---------- Zustand ----------
  // editing: Eintrag im Formular; from: Promoted-Eintrag, der beim Sichern zu «Gelesen» wandert
  const state = { g: [], p: [], loaded: false, loadedAt: 0, tab: "g", genre: "", search: "", view: "list", editing: null, from: null };
  const take = (d) => Object.assign(state, { g: d.g, p: d.p, loaded: true, loadedAt: Date.now() });

  // ---------- Anmeldung bei Microsoft ----------
  let msalApp = null;
  let account = null;

  async function initAuth() {
    if (DEMO || !CFG.clientId) return;
    if (!window.msal) throw new Error("Die Anmeldung von Microsoft konnte nicht geladen werden. Internetverbindung prüfen.");
    msalApp = new msal.PublicClientApplication({
      auth: { clientId: CFG.clientId, authority: CFG.authority, redirectUri: location.origin + location.pathname },
      cache: { cacheLocation: "localStorage" }
    });
    await msalApp.initialize();
    // Andere Apps unter derselben Adresse teilen sich den Speicher: nur das Konto nehmen, das hier angemeldet wurde
    account = msalApp.getAllAccounts().find((a) => a.homeAccountId === localStorage.getItem("bu-account")) || null;
    const res = await msalApp.handleRedirectPromise();
    if (res && res.account) {
      account = res.account;
      localStorage.setItem("bu-account", account.homeAccountId);
      sessionStorage.removeItem("bu-redirect");
    }
  }
  const login = () => msalApp.loginRedirect({ scopes: SCOPES, prompt: "select_account" });
  function logout() {
    localStorage.removeItem("bu-account");
    return msalApp.logoutRedirect({ account, postLogoutRedirectUri: location.origin + location.pathname });
  }
  async function token() {
    if (!account) throw new Error("Bitte zuerst in den Einstellungen anmelden.");
    try {
      return (await msalApp.acquireTokenSilent({ scopes: SCOPES, account })).accessToken;
    } catch (e) {
      const expired = e instanceof msal.InteractionRequiredAuthError || e.errorCode === "monitor_window_timeout";
      if (!expired) throw e;
      // Schutz vor einer Endlosschleife, falls die Anmeldung immer wieder scheitert
      if (Date.now() - Number(sessionStorage.getItem("bu-redirect") || 0) < 60000)
        throw new Error("Die Anmeldung ist abgelaufen. Bitte in den Einstellungen ab- und wieder anmelden.");
      sessionStorage.setItem("bu-redirect", String(Date.now()));
      saveDraft();
      await msalApp.acquireTokenRedirect({ scopes: SCOPES, account });
      return new Promise(() => {}); // Die Seite wechselt jetzt zu Microsoft
    }
  }

  // ---------- Excel auf OneDrive ----------
  async function gfetch(path, opts, retry) {
    const o = opts || {};
    const res = await fetch(GRAPH + path, Object.assign({}, o, { headers: Object.assign({ Authorization: "Bearer " + (await token()) }, o.headers) }));
    if ([429, 503, 504].includes(res.status) && !retry) {
      await new Promise((r) => setTimeout(r, 1500));
      return gfetch(path, opts, true);
    }
    if (!res.ok) {
      let msg = "Fehler " + res.status;
      try { const j = await res.json(); if (j.error) msg = j.error.code + ": " + j.error.message; } catch (_) { /* keine Angaben */ }
      if (res.status === 404) msg = "Datei nicht gefunden. Bitte den Pfad in den Einstellungen prüfen.";
      if (res.status === 423) msg = "Die Datei ist gerade in Excel geöffnet. Bitte dort schliessen und nochmals versuchen.";
      throw Object.assign(new Error(msg), { status: res.status });
    }
    return res.json();
  }

  // Wandelt die beiden Excel-Tabellen in Einträge um
  function parse(file) {
    const out = { file, idx: {} };
    for (const kind of ["g", "p"]) {
      const table = file.table(KINDS[kind].table);
      if (!table) throw new Error(`Die Tabelle «${KINDS[kind].table}» fehlt in der Excel-Datei.`);
      const header = table.header();
      const idx = out.idx[kind] = {};
      for (const [col, key] of KINDS[kind].cols) {
        idx[key] = header.findIndex((h) => norm(h) === norm(col));
        if (idx[key] < 0) throw new Error(`In der Tabelle «${KINDS[kind].table}» fehlt die Spalte «${col}».`);
      }
      const seen = new Set();
      out[kind] = [];
      table.rows().forEach((v, i) => {
        if (v.every((c) => String(c).trim() === "")) return;
        const e = { _row: i };
        for (const [, key] of KINDS[kind].cols) e[key] = key === "datum" ? toIso(v[idx[key]]) : NUMBERS.includes(key) ? toStars(v[idx[key]]) : text(v[idx[key]]);
        // In Excel kopierte Zeilen haben dieselbe ID: nur die erste behält sie
        if (seen.has(e.id)) e.id = "";
        if (e.id) seen.add(e.id);
        out[kind].push(e);
      });
    }
    return out;
  }

  const same = (kind, a, b) => fields(kind).every((k) => a[k] === b[k]);
  const findIn = (list, kind, orig) => list.find((x) => (orig.id ? x.id === orig.id : !x.id && same(kind, x, orig)));

  const ExcelStore = {
    path() { return (localStorage.getItem("bu-path") || "").trim(); },
    async load() {
      if (!this.path()) throw new Error("Bitte in den Einstellungen den Pfad zur Excel-Datei eintragen.");
      const item = await gfetch("/me/drive/root:/" + this.path().split("/").map(encodeURIComponent).join("/"), { cache: "no-store" });
      const url = item["@microsoft.graph.downloadUrl"];
      if (!url) throw new Error("Der Pfad zeigt nicht auf eine Datei.");
      const res = await fetch(url, { cache: "no-store" });
      if (!res.ok) throw new Error("Die Excel-Datei konnte nicht geladen werden (" + res.status + ").");
      return Object.assign(parse(await ExcelFile.open(await res.arrayBuffer(), ["tblGelesen", "tblPromoted"])), { item });
    },
    // Lädt die neuste Datei, ändert den Eintrag und speichert.
    // orig = Stand, den die App anzeigt (null = neu); neu = null heisst löschen; from = Promoted-Eintrag, der dabei verschwindet
    async change(kind, orig, neu, from, again) {
      const f = await this.load();
      const table = f.file.table(KINDS[kind].table);
      const stale = () => Object.assign(new Error("Der Eintrag wurde inzwischen anderswo geändert oder gelöscht. Es wurde nichts überschrieben."), { stale: f });
      const values = {};
      if (neu) for (const [, key] of KINDS[kind].cols) values[f.idx[kind][key]] = key === "datum" ? toSerial(neu.datum) : NUMBERS.includes(key) && neu[key] ? Number(neu[key]) : neu[key];
      if (!orig) {
        // Beim zweiten Versuch kann der erste doch gespeichert haben: nicht doppelt erfassen
        if (f[kind].some((x) => x.id === neu.id)) return f;
        if (from) {
          const row = findIn(f.p, "p", from);
          if (!row || !same("p", row, from)) throw stale();
          f.file.table(KINDS.p.table).remove(row._row);
        }
        table.add(values);
      } else {
        const row = findIn(f[kind], kind, orig);
        if (!row && !neu && again) return f;
        if (row && neu && same(kind, row, neu) && row.id === neu.id) return f;
        if (!row || !same(kind, row, orig)) throw stale();
        if (neu) table.update(row._row, values); else table.remove(row._row);
      }
      const body = await f.file.save();
      try {
        await gfetch(`/drives/${f.item.parentReference.driveId}/items/${f.item.id}/content`, {
          method: "PUT", body,
          headers: { "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "If-Match": f.item.eTag }
        });
      } catch (e) {
        if (e.status === 412 && !again) return this.change(kind, orig, neu, from, true);
        if (e.status === 412) throw new Error("Die Datei wurde gleichzeitig geändert. Bitte nochmals versuchen.");
        throw e;
      }
      return parse(f.file);
    }
  };

  // ---------- Demo: Beispieldaten nur im Arbeitsspeicher ----------
  const DemoStore = {
    d: { g: [{ id: "1", datum: "2026-05-01", titel: "Beispielkrimi", autor: "Anna Muster", genre: "Krimi", bewertung: "4", bemerkung: "Spannend bis zum Schluss", medium: "Kindle", sprache: "DE" },
      { id: "2", datum: "", titel: "Beispielklassiker", autor: "Beat Beispiel", genre: "Klassiker", bewertung: "", bemerkung: "", medium: "", sprache: "" }],
    p: [{ id: "3", titel: "Beispieltipp", autor: "Anna Muster", genre: "Thriller", leser: "3.9", inhalt: "Worum es geht.", stimmen: "Leser sind begeistert.", hinweis: "Band 1" }] },
    async load() { return { g: [...this.d.g], p: [...this.d.p] }; },
    async change(kind, orig, neu, from) {
      const l = this.d[kind];
      if (from) this.d.p = this.d.p.filter((x) => x.id !== from.id);
      if (!orig) l.push(neu); else if (neu) l[l.findIndex((x) => x.id === orig.id)] = neu; else l.splice(l.findIndex((x) => x.id === orig.id), 1);
      return this.load();
    }
  };
  const store = DEMO ? DemoStore : ExcelStore;
  const okStatus = () => status("status-list", DEMO ? "Demo: Beispieldaten, nichts wird gespeichert." : "");

  async function reload() {
    busy(true);
    try { take(await store.load()); okStatus(); }
    catch (e) { status("status-list", "Laden fehlgeschlagen: " + e.message, "err"); }
    finally { busy(false); render(); }
  }
  // Gibt bei Erfolg "" zurück, sonst die Fehlermeldung
  async function change(kind, orig, neu, from) {
    busy(true);
    try { take(await store.change(kind, orig, neu, from)); okStatus(); return ""; }
    catch (e) { if (e.stale) take(e.stale); return e.message; }
    finally { busy(false); render(); }
  }

  // ---------- Liste ----------
  const wide = matchMedia("(min-width: 800px)");
  const matches = (kind) => {
    const words = plain(state.search).split(" ").filter(Boolean);
    return state[kind].filter((e) => { const t = plain(fields(kind).filter((k) => !NUMBERS.includes(k)).map((k) => (k === "datum" ? fmtDate(e[k]) : e[k])).join(" ")); return words.every((w) => t.includes(w)); });
  };
  const byTitle = (a, b) => a.titel.localeCompare(b.titel, "de");
  const sorted = (kind, list) => list.sort((a, b) => (kind === "g" ? b.datum.localeCompare(a.datum) : 0) || byTitle(a, b));

  // Auswahlliste füllen; bekannte Werte zuerst, danach weitere aus der Excel-Datei
  function options(select, values, value, empty) {
    select.replaceChildren(el("option", { value: "" }, empty), ...values.map(([v, label]) => el("option", { value: v }, label || v)));
    select.value = value;
  }
  function choices(base, key, value) {
    const seen = new Map(base.map((v) => [norm(v), v]));
    for (const e of [...state.g, ...state.p]) if (e[key] && !seen.has(norm(e[key]))) seen.set(norm(e[key]), e[key]);
    const list = [...seen.values()];
    if (value && !list.includes(value)) list.push(value);
    return list.map((v) => [v]);
  }

  function render() {
    const kind = state.tab;
    document.querySelectorAll("[data-tab]").forEach((b) => {
      const on = b.dataset.tab === kind;
      b.classList.toggle("on", on); b.setAttribute("aria-pressed", on);
      b.textContent = KINDS[b.dataset.tab].name + (state.loaded ? ` (${state[b.dataset.tab].length})` : "");
    });
    const found = matches(kind);
    const count = (g) => found.filter((e) => norm(e.genre) === norm(g)).length;
    options($("genre"), choices(GENRES, "genre", state.genre).filter(([g]) => count(g) || g === state.genre).map(([g]) => [g, `${g} (${count(g)})`]), state.genre, `Alle Genres (${found.length})`);
    const list = sorted(kind, found.filter((e) => !state.genre || norm(e.genre) === norm(state.genre)));

    const title = (e) => el("button", { type: "button", class: "open", onclick: () => openForm(kind, e) }, e.titel || "(ohne Titel)");
    const note = (e) => (kind === "g" ? e.bemerkung : [e.inhalt, e.hinweis].filter(Boolean).join("\n"));
    const badge = (t) => (t ? el("span", { class: "badge" }, t) : null);
    const stars = (e) => {
      const n = Math.round(Number(e.bewertung));
      return n ? el("span", { class: "stars", role: "img", "aria-label": n + " von 5 Sternen" }, "★".repeat(n), el("span", { class: "off" }, "★".repeat(5 - n))) : null;
    };
    const readers = (e) => (e.leser ? el("span", { class: "readers" }, el("span", { class: "stars" }, "★"), " " + e.leser.replace(".", ",") + " Leser") : null);
    const trash = (e) => el("button", { type: "button", class: "trash", "aria-label": "«" + e.titel + "» löschen", title: "Löschen", onclick: () => deleteFromList(kind, e) }, trashIcon());
    const date = (e) => (e.datum ? fmtDate(e.datum) : null);
    let node;
    if (!list.length) {
      node = state.loaded ? el("p", { class: "empty" }, state.search || state.genre ? "Keine Bücher gefunden." : "Noch keine Bücher.") : "";
    } else if (wide.matches) {
      const cols = kind === "g" ? [["Datum", "100px"], ["Buchtitel", "21%"], ["Autor", "13%"], ["Genre", "125px"], ["Bewertung", "95px"], ["Bemerkung", ""], ["Medium", "85px"], ["Sprache", "68px"], ["", "48px"]]
        : [["Buchtitel", "22%"], ["Autor", "15%"], ["Genre", "12%"], ["Leser", "90px"], ["Inhalt", ""], ["Hinweis", "20%"], ["", "48px"]];
      const cell = (t) => el("td", null, el("p", { class: "note" }, t));
      node = el("table", null, el("thead", null, el("tr", null, ...cols.map(([t, w]) => el("th", w ? { style: "width:" + w } : null, t)))),
        el("tbody", null, ...list.map((e) => el("tr", null, ...(kind === "g"
          ? [el("td", null, date(e)), el("td", null, title(e)), el("td", null, e.autor), el("td", null, e.genre), el("td", null, stars(e)), cell(e.bemerkung), cell(e.medium), cell(e.sprache), el("td", null, trash(e))]
          : [el("td", null, title(e)), el("td", null, e.autor), el("td", null, e.genre), el("td", null, readers(e)), cell(e.inhalt), cell(e.hinweis), el("td", null, trash(e))])))));
    } else {
      node = el("ul", { class: "entries" }, ...list.map((e) => el("li", null, el("div", { class: "head" }, title(e), trash(e)),
        e.autor ? el("p", { class: "author" }, e.autor) : null,
        el("div", { class: "meta" }, badge(e.genre), ...(kind === "g" ? [stars(e), date(e) && el("span", null, date(e)), e.medium && el("span", null, e.medium), e.sprache && el("span", null, e.sprache)] : [readers(e)])),
        note(e) ? el("p", { class: "note" }, note(e)) : null)));
    }
    $("list").replaceChildren(node);
    // Beim Suchen auf Treffer in der anderen Liste hinweisen
    const other = kind === "g" ? "p" : "g";
    const n = state.search.trim() ? matches(other).length : 0;
    $("more").hidden = !n;
    $("more").textContent = `${n} Treffer in «${KINDS[other].name}» anzeigen`;
  }

  function trashIcon() {
    const NS = "http://www.w3.org/2000/svg";
    const svg = document.createElementNS(NS, "svg");
    svg.setAttribute("viewBox", "0 0 24 24"); svg.setAttribute("aria-hidden", "true");
    const p = document.createElementNS(NS, "path");
    p.setAttribute("d", "M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13M10 11v5M14 11v5");
    svg.append(p);
    return svg;
  }
  // Gibt null zurück, wenn man die Rückfrage abbricht, sonst wie change()
  async function remove(kind, e) {
    if (busyCount > 0 || !confirm(`«${e.titel}» wirklich aus «${KINDS[kind].name}» löschen?`)) return null;
    return change(kind, e, null);
  }
  async function deleteFromList(kind, e) {
    const err = await remove(kind, e);
    if (err) { status("status-list", "Nicht gelöscht: " + err, "err"); window.scrollTo(0, 0); }
  }

  // ---------- Formular ----------
  // Sterne im Formular: nochmals auf denselben Stern tippen entfernt die Bewertung
  function setStars(v) {
    $("f-bewertung").value = v;
    const n = Math.round(Number(v));
    [...$("stars").children].forEach((b, i) => { b.classList.toggle("on", i < n); b.setAttribute("aria-pressed", i + 1 === n); });
  }
  function show(view) {
    state.view = view;
    for (const v of ["list", "form", "settings"]) $("view-" + v).hidden = v !== view;
    window.scrollTo(0, 0);
  }
  let scrollPos = 0;
  function backToList(keep) { show("list"); if (keep) window.scrollTo(0, scrollPos); }
  const formValues = () => Object.fromEntries(fields(state.tab).map((k) => [k, text($("f-" + k).value)]));

  function openForm(kind, e, values, from) {
    if (state.view === "list") scrollPos = window.scrollY;
    state.tab = kind;
    state.editing = e || null;
    state.from = from || null;
    render();
    const v = Object.assign(Object.fromEntries(fields(kind).map((k) => [k, ""])), values || e || (kind === "g" ? { datum: today(), sprache: "DE" } : {}));
    $("form-g").hidden = kind !== "g"; $("form-p").hidden = kind !== "p";
    options($("f-genre"), choices(GENRES, "genre", v.genre), "", "Bitte wählen");
    options($("f-medium"), choices(MEDIEN, "medium", v.medium), "", "–");
    options($("f-sprache"), choices(SPRACHEN, "sprache", v.sprache), "", "–");
    for (const k of fields(kind)) $("f-" + k).value = k === "leser" ? v[k].replace(".", ",") : v[k];
    if (kind === "g") setStars(v.bewertung);
    $("form-title").textContent = from ? "Gelesen" : e ? "Bearbeiten" : "Neu: " + KINDS[kind].name;
    $("btn-delete").hidden = !e;
    $("btn-read").hidden = kind !== "p" || !e;
    formError(""); $("sug").hidden = true;
    show("form");
    if (!e && !from && !values) $("f-titel").focus();
  }
  function formError(msg) { $("form-error").textContent = msg; $("form-error").hidden = !msg; }

  // Promoted -> Gelesen: Formular «Gelesen» vorausfüllen, gespeichert wird erst mit «Sichern»
  function markRead() {
    const v = formValues();
    openForm("g", null, { titel: v.titel, autor: v.autor, genre: v.genre, datum: today(), sprache: "DE" }, state.editing);
  }

  async function saveForm() {
    if (busyCount > 0) return;
    const kind = state.tab, old = state.editing, from = state.from;
    const v = formValues();
    v.titel = v.titel.replace(/\s+/g, " ");
    if (!v.titel) return formError("Bitte einen Buchtitel eingeben.");
    if (!v.genre && !(old && !old.genre)) return formError("Bitte ein Genre wählen.");
    if (v.leser) {
      v.leser = toStars(v.leser);
      if (!v.leser) return formError("Die Leserbewertung muss zwischen 1 und 5 liegen, zum Beispiel 3,9.");
    }
    if (!old) {
      const dup = ["g", "p"].find((k) => state[k].some((e) => e !== from && plain(e.titel) === plain(v.titel)));
      if (dup && !confirm(`«${v.titel}» steht schon in «${KINDS[dup].name}». Trotzdem erfassen?`)) return;
    }
    formError("");
    const neu = Object.assign({}, v, { id: (old || from || {}).id || newId() });
    const err = await change(kind, old, neu, from);
    if (err) return formError("Nicht gespeichert: " + err);
    const visible = matches(kind).some((e) => e.id === neu.id && (!state.genre || norm(e.genre) === norm(state.genre)));
    if (!visible) { state.search = $("search").value = ""; state.genre = ""; render(); }
    backToList(!!old);
  }
  async function deleteEntry() {
    const e = state.editing;
    const err = e ? await remove(state.tab, e) : null;
    if (err === null) return;
    if (err) return formError("Nicht gelöscht: " + err);
    backToList(true);
  }
  function cancel() {
    const from = state.from;
    if (from) { state.tab = "p"; render(); }
    backToList(true);
  }

  // Eingaben behalten, wenn mitten im Sichern eine neue Anmeldung nötig wird
  function saveDraft() {
    if (state.view === "form") localStorage.setItem("bu-draft", JSON.stringify({ kind: state.tab, values: formValues(), orig: state.editing, from: state.from, at: Date.now() }));
  }
  function restoreDraft() {
    let d = null;
    try { d = JSON.parse(localStorage.getItem("bu-draft")); } catch (_) { /* unlesbar */ }
    localStorage.removeItem("bu-draft");
    if (!d || Date.now() - d.at > 3600000) return;
    openForm(d.kind, d.orig, d.values, d.from);
    formError("Die Anmeldung wurde erneuert. Deine Eingaben sind noch da, bitte nochmals sichern.");
  }

  // ---------- Autoren-Vorschläge ----------
  function suggest() {
    const w = plain($("f-autor").value);
    const all = [...new Map([...state.g, ...state.p].filter((e) => e.autor).map((e) => [plain(e.autor), e.autor])).values()].sort((a, b) => a.localeCompare(b, "de"));
    const found = !w || all.some((k) => plain(k) === w) ? [] : all.filter((k) => plain(k).includes(w)).sort((a, b) => plain(b).startsWith(w) - plain(a).startsWith(w)).slice(0, 5);
    $("sug").replaceChildren(...found.map((k) => el("button", { type: "button", onclick: () => { $("f-autor").value = k; suggest(); $("f-autor").focus(); } }, k)));
    $("sug").hidden = !found.length;
    $("sug-info").textContent = found.length ? found.length + " Vorschläge, mit Pfeil nach unten auswählen" : "";
  }
  function sugKeys(ev) {
    const items = [...$("sug").children];
    if ($("sug").hidden) return;
    const i = items.indexOf(document.activeElement);
    if (ev.key === "ArrowDown") { ev.preventDefault(); items[Math.min(i + 1, items.length - 1)].focus(); }
    else if (ev.key === "ArrowUp") { ev.preventDefault(); (items[i - 1] || $("f-autor")).focus(); }
    else if (ev.key === "Escape") { $("sug").hidden = true; $("f-autor").focus(); }
  }

  // ---------- Einstellungen ----------
  function openSettings() {
    $("s-path").value = localStorage.getItem("bu-path") || "";
    $("app-version").textContent = "Version " + VERSION;
    const btn = $("btn-login");
    btn.hidden = !msalApp;
    btn.textContent = account ? "Abmelden" : "Anmelden";
    $("account-name").textContent = DEMO ? "Demo (keine Anmeldung)" : account ? account.username || account.name : "Nicht angemeldet";
    if (!DEMO && !CFG.clientId) status("status-settings", "Die App ist noch nicht eingerichtet: In config.js fehlt die Client-ID.", "err");
    show("settings");
  }
  async function testConnection() {
    const p = $("s-path").value.trim().replace(/\\/g, "/").replace(/^.*?\/OneDrive\//i, "").replace(/^\/+/, "");
    $("s-path").value = p;
    localStorage.setItem("bu-path", p);
    if (DEMO) return status("status-settings", "Demo: keine Verbindung nötig.", "ok");
    if (!account) return status("status-settings", "Pfad gespeichert. Bitte jetzt anmelden.", "err");
    busy(true);
    try {
      take(await ExcelStore.load());
      render();
      status("status-list");
      status("status-settings", `Verbunden: ${state.g.length} gelesene Bücher, ${state.p.length} Vorschläge.`, "ok");
    } catch (e) {
      status("status-settings", "Keine Verbindung: " + e.message, "err");
    } finally { busy(false); }
  }

  // ---------- Start ----------
  function wire() {
    document.querySelectorAll("[data-tab]").forEach((b) => b.addEventListener("click", () => { state.tab = b.dataset.tab; state.genre = ""; render(); }));
    $("genre").addEventListener("change", (e) => { state.genre = e.target.value; render(); });
    $("more").addEventListener("click", () => { state.tab = state.tab === "g" ? "p" : "g"; state.genre = ""; render(); window.scrollTo(0, 0); });
    $("search").addEventListener("input", (e) => { state.search = e.target.value; render(); });
    $("btn-new").addEventListener("click", () => openForm(state.tab, null));
    $("btn-reload").addEventListener("click", reload);
    $("btn-settings").addEventListener("click", openSettings);
    $("btn-back").addEventListener("click", () => show("list"));
    $("btn-cancel").addEventListener("click", cancel);
    [...$("stars").children].forEach((b, i) => b.addEventListener("click", () => setStars($("f-bewertung").value === String(i + 1) ? "" : String(i + 1))));
    $("btn-read").addEventListener("click", markRead);
    $("form").addEventListener("submit", (e) => { e.preventDefault(); saveForm(); });
    $("btn-delete").addEventListener("click", deleteEntry);
    $("f-autor").addEventListener("input", suggest);
    $("f-autor").addEventListener("keydown", sugKeys);
    $("sug").addEventListener("keydown", sugKeys);
    $("btn-test").addEventListener("click", testConnection);
    $("btn-login").addEventListener("click", () => (account ? logout() : login()).catch((e) => status("status-settings", "Anmeldung fehlgeschlagen: " + e.message, "err")));
    wide.addEventListener("change", render);
    // Zurück in der App: neusten Stand holen
    document.addEventListener("visibilitychange", () => {
      if (!document.hidden && state.loaded && state.view === "list" && busyCount === 0 && Date.now() - state.loadedAt > 60000) reload();
    });
  }

  async function start() {
    wire();
    render();
    try { await initAuth(); } catch (e) { status("status-settings", "Anmeldung fehlgeschlagen: " + e.message, "err"); }
    if (!DEMO && (!account || !ExcelStore.path())) return openSettings();
    await reload();
    restoreDraft();
  }
  start();
})();
