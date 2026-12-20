// THAETERless – Leseansicht für Handy und Tablet
// Anmeldung mit Microsoft-Konto, Zugriff nur über Microsoft Graph auf den freigegebenen OneDrive-Ordner.
// Die Seite speichert keine Dokumente; im Browser bleibt nur die Anmeldung (sessionStorage).
"use strict";
(() => {
  const C = window.TATORT_CONFIG || {};
  const GRAPH = "https://graph.microsoft.com/v1.0";
  const SCOPES = ["Files.ReadWrite.All", "User.Read"];
  const VERSTECKT = /^(Tatort Archiv Daten|desktop\.ini|thumbs\.db)$/i;
  const $ = s => document.querySelector(s);
  const el = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; };

  const St = { drive: "", rootId: "", rootName: "", scanId: "", pfad: [], index: null, user: null, seiten: [] };

  function toast(t, art = "ok", ms = 4000) {
    const x = $("#toast"); x.textContent = t; x.className = "toast " + art; x.hidden = false;
    clearTimeout(toast.t); toast.t = setTimeout(() => { x.hidden = true; }, ms);
  }

  // ---------- Anmeldung ----------
  const hatLink = C.ablageLink && !/HIER-/.test(C.ablageLink);
  const konfiguriert = C.clientId && !/HIER-/.test(C.clientId) && (hatLink || (C.driveId && C.ablagePfad));
  const msal = konfiguriert ? new window.msal.PublicClientApplication({
    auth: { clientId: C.clientId, authority: "https://login.microsoftonline.com/consumers", redirectUri: location.origin + location.pathname },
    cache: { cacheLocation: "localStorage" },
  }) : null;

  async function token() {
    const acc = msal.getActiveAccount() || msal.getAllAccounts()[0];
    if (!acc) throw new Error("nicht angemeldet");
    try { return (await msal.acquireTokenSilent({ scopes: SCOPES, account: acc })).accessToken; }
    catch (e) { await msal.acquireTokenRedirect({ scopes: SCOPES, account: acc }); throw e; }
  }
  async function g(pfad, opt = {}) {
    const url = pfad.startsWith("https://") ? pfad : GRAPH + pfad;
    const r = await fetch(url, { ...opt, headers: { Authorization: "Bearer " + await token(), ...(opt.headers || {}) } });
    if (!r.ok) {
      let m = r.status + ""; try { m = (await r.json()).error?.message || m; } catch {}
      const e = new Error(m); e.status = r.status; throw e;
    }
    return opt.roh ? r : r.status === 204 ? null : r.json();
  }
  const shareId = url => "u!" + btoa(unescape(encodeURIComponent(url))).replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
  const enc = p => p.split("/").map(encodeURIComponent).join("/");

  // ---------- Start ----------
  async function start() {
    if (!konfiguriert) { $("#anmelden").disabled = true; zeigeFehler("Die Leseansicht ist noch nicht eingerichtet (config.js)."); return; }
    await msal.initialize();
    const r = await msal.handleRedirectPromise().catch(e => { zeigeFehler("Anmeldung fehlgeschlagen: " + e.message); return null; });
    if (r?.account) msal.setActiveAccount(r.account);
    const acc = msal.getActiveAccount() || msal.getAllAccounts()[0];
    $("#anmelden").addEventListener("click", () => msal.loginRedirect({ scopes: SCOPES, prompt: "select_account" }));
    $("#abmelden").addEventListener("click", () => msal.logoutRedirect({ account: msal.getActiveAccount() }));
    if (!acc) return;
    msal.setActiveAccount(acc);
    try {
      St.user = acc;
      const it = await findeAblage();
      St.drive = it.parentReference.driveId; St.rootId = it.id; St.rootName = it.name;
      $("#start").hidden = true; $("#app").hidden = false; $("#abmelden").hidden = false; $("#scan-knopf").hidden = false;
      St.pfad = [{ id: St.rootId, name: St.rootName }];
      zeigeOrdner();
      ladeIndex();
      if (St.ablageId && St.ablageId !== C.itemId) { const f = document.createElement("p"); f.className = "meta ablage-id"; f.textContent = "Ablage-ID: " + St.ablageId; $("#app").append(f); }
    } catch (e) {
      zeigeFehler((e.status === 403 || e.status === 404 ? "Du hast keinen Zugriff auf die Ablage. Bitte Daniel, dich in OneDrive einzuladen, und melde dich mit genau diesem Konto an." : "Fehler.") + ` (${e.status || ""} ${e.message}, angemeldet als ${acc.username || acc.name || "?"})`);
      $("#abmelden").hidden = false;
    }
  }
  // Ablage finden: Freigabelink, eigenes Laufwerk (Daniel), Ordner-ID oder Einladung ("Für mich freigegeben")
  async function findeAblage() {
    const sel = "?$select=id,name,parentReference";
    if (hatLink) return g(`/shares/${shareId(C.ablageLink)}/driveItem${sel}`);
    const ziel = String(C.driveId).toLowerCase();
    const ich = await g("/me/drive?$select=id").catch(() => null);
    if (ich && String(ich.id).toLowerCase() === ziel) {
      const it = await g(`/me/drive/root:/${enc(C.ablagePfad)}${sel}`);
      if (it.id !== C.itemId) console.info("Ablage-ID:", it.id);
      St.ablageId = it.id;
      return it;
    }
    const name = C.ablagePfad.split("/").pop();
    const merk = localStorage.getItem("tatort-ablage");
    const versuche = [];
    if (C.itemId) versuche.push(() => g(`/drives/${C.driveId}/items/${C.itemId}${sel}`));
    if (merk && merk !== C.itemId) versuche.push(() => g(`/drives/${C.driveId}/items/${merk}${sel}`));
    if (C.freigabeLink) versuche.push(() => g(`/shares/${shareId(C.freigabeLink)}/driveItem${sel}`));
    versuche.push(async () => {
      const j = await g("/me/drive/sharedWithMe?$top=200");
      const r = (j.value || []).find(x => x.remoteItem && x.remoteItem.folder && x.name === name &&
        String(x.remoteItem.parentReference?.driveId || "").toLowerCase() === ziel);
      if (!r) { const e = new Error("nicht gefunden"); e.status = 404; throw e; }
      return g(`/drives/${r.remoteItem.parentReference.driveId}/items/${r.remoteItem.id}${sel}`);
    });
    versuche.push(() => g(`/drives/${C.driveId}/root:/${enc(C.ablagePfad)}${sel}`));
    let fehler;
    for (const v of versuche) {
      try { const it = await v(); localStorage.setItem("tatort-ablage", it.id); return it; }
      catch (e) { fehler = e; }
    }
    throw fehler;
  }
  function zeigeFehler(t) { const f = $("#start-fehler"); f.textContent = t; f.hidden = false; }

  // ---------- Ordner ----------
  async function kinder(id) {
    let url = `/drives/${St.drive}/items/${id}/children?$top=200&$select=id,name,folder,file,size,lastModifiedDateTime,webUrl`;
    const out = [];
    while (url) { const j = await g(url); out.push(...j.value); url = j["@odata.nextLink"] || ""; }
    return out.filter(x => !VERSTECKT.test(x.name));
  }
  function zeichnePfad() {
    const n = $("#pfad"); n.textContent = "";
    St.pfad.forEach((p, i) => {
      if (i) n.append(el("span", "trenner", "›"));
      const b = el("button", "text", i ? p.name : "Ablage"); b.disabled = i === St.pfad.length - 1;
      b.addEventListener("click", () => { St.pfad = St.pfad.slice(0, i + 1); zeigeOrdner(); });
      n.append(b);
    });
  }
  async function zeigeOrdner() {
    $("#q").value = ""; $("#q-weg").hidden = true;
    zeichnePfad();
    const l = $("#liste"); l.textContent = ""; l.append(el("p", "meta", "lädt …"));
    try {
      const items = await kinder(St.pfad.at(-1).id);
      const coll = new Intl.Collator("de", { numeric: true });
      const ordner = items.filter(x => x.folder).sort((a, b) => coll.compare(a.name, b.name));
      const dateien = items.filter(x => x.file).sort((a, b) => coll.compare(b.name, a.name));
      l.textContent = "";
      if (!items.length) l.append(el("p", "meta", "Dieser Ordner ist leer."));
      ordner.forEach(o => l.append(zeileOrdner(o)));
      dateien.forEach(d => l.append(zeileDatei(d)));
    } catch (e) { l.textContent = ""; l.append(el("p", "fehler", "Ordner lässt sich nicht laden: " + e.message)); }
  }
  function zeileOrdner(o) {
    const b = el("button", "zeile ordner");
    b.append(el("span", "symbol", "📁"), el("span", "name", o.name), el("span", "meta", (o.folder.childCount ?? "") + ""));
    b.addEventListener("click", () => { St.pfad.push({ id: o.id, name: o.name }); zeigeOrdner(); window.scrollTo(0, 0); });
    return b;
  }
  function zeileDatei(d, unter) {
    const b = el("button", "zeile datei");
    const t = el("span", "name", d.name);
    const sub = el("span", "meta", unter || [d.lastModifiedDateTime ? new Date(d.lastModifiedDateTime).toLocaleDateString("de-DE") : "", d.size ? groesse(d.size) : ""].filter(Boolean).join(" · "));
    const box = el("span", "text-box"); box.append(t, sub);
    b.append(el("span", "symbol", /\.pdf$/i.test(d.name) ? "📄" : /\.(jpe?g|png|heic)$/i.test(d.name) ? "🖼️" : "📎"), box);
    b.addEventListener("click", () => oeffne(d));
    return b;
  }
  const groesse = n => n > 1048576 ? (n / 1048576).toLocaleString("de-DE", { maximumFractionDigits: 1 }) + " MB" : Math.max(1, Math.round(n / 1024)) + " KB";

  // Datei öffnen: im OneDrive-Betrachter (webUrl). Fenster sofort öffnen, sonst blockt Safari.
  async function oeffne(d) {
    const w = window.open("", "_blank");
    try {
      const it = d.id ? d : await g(`/drives/${St.drive}/items/${St.rootId}:/${enc(d.pfad)}?$select=id,name,webUrl`);
      const url = it.webUrl || (await g(`/drives/${St.drive}/items/${it.id}?$select=webUrl`)).webUrl;
      if (w) { w.opener = null; w.location.href = url; } else location.href = url;
    } catch (e) { if (w) w.close(); toast("Datei lässt sich nicht öffnen: " + e.message, "err"); }
  }

  // ---------- Suche ----------
  // Bevorzugt den Suchindex, den die Tatort-Archiv-App auf dem Laptop schreibt (enthält erkannten Text).
  // ---------- Personendaten (Notfall) ----------
  $("#pd-knopf").addEventListener("click", async () => {
    $("#app").hidden = true; $("#scan-knopf").hidden = true; $("#personen").hidden = false; window.scrollTo(0, 0);
    const host = $("#pd-host");
    try {
      const r = await g(`/drives/${St.drive}/items/${St.rootId}:/${enc("Tatort Archiv Daten/Personendaten.json")}:/content`, { roh: true });
      const daten = await r.json();
      window.PDMatrix.render(host, daten, {
        drucken: () => window.print(),
        quelleOeffnen: async rel => {
          try { const it = await g(`/drives/${St.drive}/items/${St.rootId}:/${enc(rel.replace(/\\/g, "/"))}?$select=webUrl`); if (!window.open(it.webUrl, "_blank", "noopener")) location.href = it.webUrl; }
          catch (e) { toast("Datei nicht gefunden: " + e.message, "err"); }
        },
      });
    } catch (e) { host.textContent = ""; host.append(el("p", "fehler", e.status === 404 ? "Die Personendaten sind noch nicht angelegt. Daniel öffnet dafür einmal THAETERless am Laptop." : "Laden fehlgeschlagen: " + e.message)); }
  });
  $("#pd-zurueck").addEventListener("click", () => { $("#personen").hidden = true; $("#app").hidden = false; $("#scan-knopf").hidden = false; });

  async function ladeIndex() {
    try {
      const r = await g(`/drives/${St.drive}/items/${St.rootId}:/${enc("Tatort Archiv Daten/Lesen-Index.json")}:/content`, { roh: true });
      St.index = (await r.json()).dokumente || [];
    } catch { St.index = null; }
  }
  let qt = null;
  $("#q").addEventListener("input", e => { clearTimeout(qt); $("#q-weg").hidden = !e.target.value; qt = setTimeout(suche, 300); });
  $("#q-weg").addEventListener("click", () => { $("#q").value = ""; zeigeOrdner(); });
  async function suche() {
    const q = $("#q").value.trim().toLowerCase();
    if (q.length < 2) { zeigeOrdner(); return; }
    const l = $("#liste"); $("#pfad").textContent = "";
    const w = q.split(/\s+/).filter(Boolean);
    l.textContent = "";
    if (St.index) {
      const treffer = [];
      for (const d of St.index) {
        const kopf = (d.p + " " + (d.a || "") + " " + (d.k || "")).toLowerCase(), voll = kopf + " " + (d.t || "").toLowerCase();
        if (!w.every(x => voll.includes(x))) continue;
        treffer.push({ d, s: w.filter(x => kopf.includes(x)).length * 10 + (d.n || "").localeCompare("") });
      }
      treffer.sort((a, b) => b.s - a.s || String(b.d.n).localeCompare(String(a.d.n)));
      l.append(el("p", "meta", treffer.length ? `${treffer.length} Treffer` : "Nichts gefunden."));
      treffer.slice(0, 80).forEach(({ d }) => {
        const ordner = d.p.split("/").slice(0, -1).join(" › ");
        l.append(zeileDatei({ name: d.p.split("/").pop(), pfad: d.p }, ordner + (d.t && !d.p.toLowerCase().includes(w[0]) ? " · „" + auszug(d.t, w[0]) + "“" : "")));
      });
      return;
    }
    // Ohne Index: OneDrive-Suche
    l.append(el("p", "meta", "sucht …"));
    try {
      const j = await g(`/drives/${St.drive}/items/${St.rootId}/search(q='${encodeURIComponent(q.replace(/'/g, "''"))}')?$top=50&$select=id,name,file,folder,webUrl,parentReference,size,lastModifiedDateTime`);
      l.textContent = "";
      const res = j.value.filter(x => x.file);
      l.append(el("p", "meta", res.length ? `${res.length} Treffer` : "Nichts gefunden."));
      res.forEach(d => l.append(zeileDatei(d)));
    } catch (e) { l.textContent = ""; l.append(el("p", "fehler", "Suche fehlgeschlagen: " + e.message)); }
  }
  const auszug = (t, x) => { const i = t.toLowerCase().indexOf(x); if (i < 0) return t.slice(0, 60); return t.slice(Math.max(0, i - 25), i + 45).replace(/\s+/g, " ").trim(); };

  // ---------- Scannen ----------
  const SC = window.TatortScanner;
  const dlg = $("#scan");
  const kam = { stream: null, timer: 0, ecken: null, busy: false };
  const neueDatei = () => { St.seiten = []; $("#scan-titel").value = ""; $("#scan-info").textContent = ""; };
  $("#scan-knopf").addEventListener("click", () => { neueDatei(); kameraAuf(); });
  $("#weitere").addEventListener("click", () => { dlg.close(); kameraAuf(); });
  $("#foto").addEventListener("change", async e => { await nimm(e.target.files); e.target.value = ""; if (!dlg.open) dlg.showModal(); });
  $("#datei").addEventListener("change", async e => { await nimm(e.target.files); e.target.value = ""; });

  // Kamera direkt in der App
  async function kameraAuf() {
    if (!navigator.mediaDevices?.getUserMedia) { $("#foto").click(); return; }
    try {
      kam.stream = await navigator.mediaDevices.getUserMedia({ audio: false, video: { facingMode: { ideal: "environment" }, width: { ideal: 3264 }, height: { ideal: 2448 } } });
    } catch (e) {
      toast("Kamera nicht verfügbar. Bitte Zugriff erlauben oder ein Foto wählen.", "err", 6000);
      $("#foto").click(); return;
    }
    const v = $("#kam-video"); v.srcObject = kam.stream; await v.play().catch(() => {});
    $("#kamera").hidden = false; document.body.classList.add("ohne-scroll");
    kamStapel();
    clearInterval(kam.timer); kam.timer = setInterval(rahmen, 300);
  }
  function kameraZu() {
    clearInterval(kam.timer);
    kam.stream?.getTracks().forEach(t => t.stop()); kam.stream = null;
    $("#kam-video").srcObject = null; $("#kamera").hidden = true; document.body.classList.remove("ohne-scroll");
  }
  // Videobild -> Anzeigefläche (object-fit: contain)
  function anzeige() {
    const v = $("#kam-video"), r = v.getBoundingClientRect(), vw = v.videoWidth, vh = v.videoHeight;
    const k = Math.min(r.width / vw, r.height / vh);
    return { r, k, ox: (r.width - vw * k) / 2, oy: (r.height - vh * k) / 2 };
  }
  function rahmen() {
    const v = $("#kam-video"), c = $("#kam-rahmen");
    if (!v.videoWidth) return;
    const e = SC.erkenne(v);
    kam.ecken = e && e.sicher ? e.ecken : null;
    const a = anzeige(), dpr = window.devicePixelRatio || 1;
    c.width = a.r.width * dpr; c.height = a.r.height * dpr;
    const x = c.getContext("2d"); x.setTransform(dpr, 0, 0, dpr, 0, 0); x.clearRect(0, 0, a.r.width, a.r.height);
    $("#kam-hinweis").textContent = kam.ecken ? "Dokument erkannt" : "Dokument ins Bild halten";
    if (!kam.ecken) return;
    x.beginPath(); kam.ecken.forEach(([px, py], i) => x[i ? "lineTo" : "moveTo"](a.ox + px * a.k, a.oy + py * a.k)); x.closePath();
    x.fillStyle = "rgba(11,154,48,.18)"; x.fill(); x.lineWidth = 3; x.strokeStyle = "#0B9A30"; x.stroke();
  }
  $("#kam-zu").addEventListener("click", () => { kameraZu(); if (St.seiten.length) { zeichneSeiten(); dlg.showModal(); } });
  $("#kam-fertig").addEventListener("click", () => { kameraZu(); zeichneSeiten(); dlg.showModal(); });
  $("#kam-stapel").addEventListener("click", () => { if (!St.seiten.length) return; kameraZu(); zeichneSeiten(); dlg.showModal(); });
  $("#kam-ausloeser").addEventListener("click", async () => {
    const v = $("#kam-video"); if (!v.videoWidth || kam.busy) return;
    kam.busy = true;
    const bl = $("#kam-blitz"); bl.classList.remove("an"); void bl.offsetWidth; bl.classList.add("an");
    try {
      const c = document.createElement("canvas"); c.width = v.videoWidth; c.height = v.videoHeight;
      c.getContext("2d").drawImage(v, 0, 0);
      await neueSeite(c);
    } catch (e) { toast("Aufnahme fehlgeschlagen: " + e.message, "err"); }
    kam.busy = false;
  });
  function kamStapel() {
    const n = St.seiten.length, letzte = St.seiten[n - 1];
    $("#kam-zahl").textContent = n; $("#kam-fertig").disabled = !n;
    $("#kam-stapel").classList.toggle("leer", !n);
    if (letzte?.vorschau) $("#kam-letzte").src = letzte.vorschau; else $("#kam-letzte").removeAttribute("src");
  }

  // Seite aus Canvas (Kamera oder Foto): Original merken, Kanten finden, entzerren
  async function neueSeite(c) {
    const k = Math.min(1, 3000 / Math.max(c.width, c.height));
    let q = c;
    if (k < 1) { q = document.createElement("canvas"); q.width = Math.round(c.width * k); q.height = Math.round(c.height * k); q.getContext("2d").drawImage(c, 0, 0, q.width, q.height); }
    const e = SC.erkenne(q);
    const ganz = [[0, 0], [q.width, 0], [q.width, q.height], [0, q.height]];
    const p = { quelle: q, ecken: e ? e.ecken : ganz, pruefen: !(e && e.sicher), filter: "dokument", dreh: 0 };
    if (!e) p.ecken = ganz;
    St.seiten.push(p);
    await seiteRechnen(p);
    kamStapel();
    return p;
  }
  async function seiteRechnen(p) {
    let img = SC.entzerre(p.quelle, p.ecken, 2200);
    img = SC.filter(img, p.filter);
    let c = document.createElement("canvas"); c.width = img.width; c.height = img.height; c.getContext("2d").putImageData(img, 0, 0);
    if (p.dreh % 4) {
      const r = document.createElement("canvas"), quer = p.dreh % 2;
      r.width = quer ? c.height : c.width; r.height = quer ? c.width : c.height;
      const x = r.getContext("2d"); x.translate(r.width / 2, r.height / 2); x.rotate(p.dreh * Math.PI / 2); x.drawImage(c, -c.width / 2, -c.height / 2); c = r;
    }
    const blob = await new Promise(r => c.toBlob(r, "image/jpeg", 0.82));
    if (p.vorschau) URL.revokeObjectURL(p.vorschau);
    Object.assign(p, { jpg: blob, w: c.width, h: c.height, vorschau: URL.createObjectURL(blob) });
  }

  async function nimm(files) {
    for (const f of files) {
      if (f.type === "application/pdf" || /\.pdf$/i.test(f.name)) { St.seiten.push({ pdf: f, name: f.name }); continue; }
      try {
        const bmp = await createImageBitmap(f, { imageOrientation: "from-image" });
        const c = document.createElement("canvas"); c.width = bmp.width; c.height = bmp.height; c.getContext("2d").drawImage(bmp, 0, 0); bmp.close?.();
        await neueSeite(c);
      } catch { toast("Bild lässt sich nicht lesen.", "err"); }
    }
    zeichneSeiten();
  }
  function zeichneSeiten() {
    const s = $("#seiten"); s.textContent = "";
    St.seiten.forEach((p, i) => {
      const f = el("figure", "seite" + (p.pruefen ? " pruefen" : ""));
      if (p.vorschau) {
        const img = el("img"); img.src = p.vorschau; img.alt = "Seite " + (i + 1) + " bearbeiten"; f.append(img);
        f.tabIndex = 0; f.addEventListener("click", ev => { if (!ev.target.closest(".weg")) bearbeiten(i); });
      } else f.append(el("div", "pdf-seite", "PDF\n" + p.name));
      const x = el("button", "weg", "✕"); x.setAttribute("aria-label", "Seite entfernen"); x.addEventListener("click", () => { St.seiten.splice(i, 1); zeichneSeiten(); });
      f.append(el("figcaption", "", p.pruefen ? `${i + 1} · prüfen` : String(i + 1)), x); s.append(f);
    });
    $("#scan-speichern").disabled = !St.seiten.length;
  }

  // ---------- Zuschnitt bearbeiten ----------
  const ED = { i: -1, ecken: null, filter: "dokument", dreh: 0, k: 1, ox: 0, oy: 0, zieh: -1 };
  function bearbeiten(i) {
    const p = St.seiten[i]; if (!p?.quelle) return;
    Object.assign(ED, { i, ecken: p.ecken.map(e => e.slice()), filter: p.filter, dreh: p.dreh, zieh: -1 });
    dlg.close(); $("#bearbeiten").hidden = false; document.body.classList.add("ohne-scroll");
    edFilter(); requestAnimationFrame(edZeichne);
  }
  function edZu() { $("#bearbeiten").hidden = true; document.body.classList.remove("ohne-scroll"); zeichneSeiten(); dlg.showModal(); }
  function edFilter() { document.querySelectorAll("[data-filter]").forEach(b => b.classList.toggle("an", b.dataset.filter === ED.filter)); }
  function edZeichne() {
    const p = St.seiten[ED.i], c = $("#ed-canvas"), box = c.parentElement.getBoundingClientRect(), dpr = window.devicePixelRatio || 1;
    c.width = box.width * dpr; c.height = box.height * dpr; c.style.width = box.width + "px"; c.style.height = box.height + "px";
    const q = p.quelle, k = Math.min((box.width - 40) / q.width, (box.height - 40) / q.height);
    Object.assign(ED, { k, ox: (box.width - q.width * k) / 2, oy: (box.height - q.height * k) / 2 });
    const x = c.getContext("2d"); x.setTransform(dpr, 0, 0, dpr, 0, 0); x.clearRect(0, 0, box.width, box.height);
    x.drawImage(q, ED.ox, ED.oy, q.width * k, q.height * k);
    const pts = ED.ecken.map(([a, b]) => [ED.ox + a * k, ED.oy + b * k]);
    x.save(); x.beginPath(); x.rect(ED.ox, ED.oy, q.width * k, q.height * k); pts.forEach((pt, j) => x[j ? "lineTo" : "moveTo"](...pt)); x.closePath();
    x.fillStyle = "rgba(1,53,100,.45)"; x.fill("evenodd"); x.restore();
    x.beginPath(); pts.forEach((pt, j) => x[j ? "lineTo" : "moveTo"](...pt)); x.closePath(); x.lineWidth = 2.5; x.strokeStyle = "#0B9A30"; x.stroke();
    pts.forEach(([a, b], j) => { x.beginPath(); x.arc(a, b, ED.zieh === j ? 16 : 12, 0, Math.PI * 2); x.fillStyle = "rgba(255,255,255,.9)"; x.fill(); x.lineWidth = 3; x.strokeStyle = "#0B9A30"; x.stroke(); });
  }
  const edPunkt = ev => { const r = $("#ed-canvas").getBoundingClientRect(); return [ev.clientX - r.left, ev.clientY - r.top]; };
  $("#ed-canvas").addEventListener("pointerdown", ev => {
    const [mx, my] = edPunkt(ev); let best = -1, bd = 48;
    ED.ecken.forEach(([a, b], j) => { const d = Math.hypot(ED.ox + a * ED.k - mx, ED.oy + b * ED.k - my); if (d < bd) { bd = d; best = j; } });
    if (best < 0) return;
    ED.zieh = best; ev.target.setPointerCapture(ev.pointerId); ev.preventDefault(); edZeichne();
  });
  $("#ed-canvas").addEventListener("pointermove", ev => {
    if (ED.zieh < 0) return;
    const [mx, my] = edPunkt(ev), q = St.seiten[ED.i].quelle;
    ED.ecken[ED.zieh] = [Math.min(q.width, Math.max(0, (mx - ED.ox) / ED.k)), Math.min(q.height, Math.max(0, (my - ED.oy) / ED.k))];
    edZeichne();
  });
  ["pointerup", "pointercancel"].forEach(t => $("#ed-canvas").addEventListener(t, () => { if (ED.zieh >= 0) { ED.zieh = -1; edZeichne(); } }));
  document.querySelectorAll("[data-filter]").forEach(b => b.addEventListener("click", () => { ED.filter = b.dataset.filter; edFilter(); }));
  $("#ed-drehen").addEventListener("click", () => { ED.dreh = (ED.dreh + 1) % 4; toast(["Nicht gedreht", "Um 90° gedreht", "Um 180° gedreht", "Um 270° gedreht"][ED.dreh], "ok", 1500); });
  $("#ed-ganz").addEventListener("click", () => { const q = St.seiten[ED.i].quelle; ED.ecken = [[0, 0], [q.width, 0], [q.width, q.height], [0, q.height]]; edZeichne(); });
  $("#ed-weg").addEventListener("click", () => { St.seiten.splice(ED.i, 1); edZu(); });
  $("#ed-zu").addEventListener("click", edZu);
  $("#ed-ok").addEventListener("click", async () => {
    const p = St.seiten[ED.i], b = $("#ed-ok"); b.disabled = true;
    Object.assign(p, { ecken: SC.ordnen(ED.ecken), filter: ED.filter, dreh: ED.dreh, pruefen: false });
    try { await seiteRechnen(p); } catch (e) { toast("Fehler: " + e.message, "err"); }
    b.disabled = false; edZu();
  });
  window.addEventListener("resize", () => { if (!$("#bearbeiten").hidden) edZeichne(); });

  $("#scan-speichern").addEventListener("click", async () => {
    const b = $("#scan-speichern"); b.disabled = true; $("#scan-info").textContent = "PDF wird erstellt …";
    try {
      const { PDFDocument } = window.PDFLib;
      const doc = await PDFDocument.create();
      for (const p of St.seiten) {
        if (p.jpg) { const img = await doc.embedJpg(new Uint8Array(await p.jpg.arrayBuffer())); const A4 = [595.28, 841.89]; const quer = p.w > p.h; const [W, H] = quer ? [A4[1], A4[0]] : A4; const k = Math.min(W / p.w, H / p.h); const pg = doc.addPage([W, H]); pg.drawImage(img, { x: (W - p.w * k) / 2, y: (H - p.h * k) / 2, width: p.w * k, height: p.h * k }); }
        else { const src = await PDFDocument.load(new Uint8Array(await p.pdf.arrayBuffer()), { ignoreEncryption: true }); (await doc.copyPages(src, src.getPageIndices())).forEach(x => doc.addPage(x)); }
      }
      const bytes = await doc.save();
      const d = new Date(), z = n => String(n).padStart(2, "0");
      const vorname = (St.user?.name || "").split(/\s+/)[0] || "Familie";
      const titel = $("#scan-titel").value.replace(/[\\/:*?"<>|_]+/g, " ").replace(/\s+/g, " ").trim();
      const name = `${z(d.getFullYear() % 100)}${z(d.getMonth() + 1)}${z(d.getDate())} ${titel ? titel + " " : ""}Scan ${vorname} ${z(d.getHours())}${z(d.getMinutes())}.pdf`;
      $("#scan-info").textContent = "Wird hochgeladen …";
      await hochladen(name, bytes);
      St.seiten.forEach(p => p.vorschau && URL.revokeObjectURL(p.vorschau)); St.seiten = []; zeichneSeiten();
      dlg.close(); toast(`Gespeichert in „${C.scanOrdner || "Scan"}“: ${name}`, "ok", 6000);
    } catch (e) { $("#scan-info").textContent = "Speichern fehlgeschlagen: " + e.message; b.disabled = false; }
  });
  async function hochladen(name, bytes) {
    const ziel = `/drives/${St.drive}/items/${St.rootId}:/${enc((C.scanOrdner || "Scan") + "/" + name)}`;
    if (bytes.length < 3.5 * 1048576) {
      return g(`${ziel}:/content?@microsoft.graph.conflictBehavior=rename`, { method: "PUT", headers: { "Content-Type": "application/pdf" }, body: bytes });
    }
    // Große Dateien in Stücken
    const s = await g(`${ziel}:/createUploadSession`, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ item: { "@microsoft.graph.conflictBehavior": "rename" } }) });
    const STK = 320 * 1024 * 10;
    for (let i = 0; i < bytes.length; i += STK) {
      const teil = bytes.subarray(i, Math.min(i + STK, bytes.length));
      $("#scan-info").textContent = `Wird hochgeladen … ${Math.round(i / bytes.length * 100)} %`;
      const r = await fetch(s.uploadUrl, { method: "PUT", headers: { "Content-Range": `bytes ${i}-${i + teil.length - 1}/${bytes.length}` }, body: teil });
      if (!r.ok && r.status !== 202) throw new Error("Upload " + r.status);
    }
  }

  start();
})();
