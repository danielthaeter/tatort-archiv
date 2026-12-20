// Tatort Archiv – Leseansicht für Handy und Tablet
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
  const dlg = $("#scan");
  $("#scan-knopf").addEventListener("click", () => { St.seiten = []; $("#scan-titel").value = ""; $("#scan-info").textContent = ""; zeichneSeiten(); dlg.showModal(); });
  $("#foto").addEventListener("change", async e => { await nimm(e.target.files); e.target.value = ""; });
  $("#datei").addEventListener("change", async e => { await nimm(e.target.files); e.target.value = ""; });
  async function nimm(files) {
    for (const f of files) {
      if (f.type === "application/pdf" || /\.pdf$/i.test(f.name)) St.seiten.push({ pdf: f, name: f.name });
      else { try { St.seiten.push(await bildVerkleinern(f)); } catch { toast("Bild lässt sich nicht lesen.", "err"); } }
    }
    zeichneSeiten();
  }
  // Foto auf max. 2000 px, JPEG – lesbar und klein
  async function bildVerkleinern(f) {
    const bmp = await createImageBitmap(f, { imageOrientation: "from-image" });
    const k = Math.min(1, 2000 / Math.max(bmp.width, bmp.height));
    const c = document.createElement("canvas"); c.width = Math.round(bmp.width * k); c.height = Math.round(bmp.height * k);
    c.getContext("2d").drawImage(bmp, 0, 0, c.width, c.height); bmp.close?.();
    const blob = await new Promise(r => c.toBlob(r, "image/jpeg", 0.8));
    return { jpg: blob, w: c.width, h: c.height, vorschau: URL.createObjectURL(blob) };
  }
  function zeichneSeiten() {
    const s = $("#seiten"); s.textContent = "";
    St.seiten.forEach((p, i) => {
      const f = el("figure", "seite");
      if (p.vorschau) { const img = el("img"); img.src = p.vorschau; img.alt = "Seite " + (i + 1); f.append(img); } else f.append(el("div", "pdf-seite", "PDF\n" + p.name));
      const x = el("button", "weg", "✕"); x.setAttribute("aria-label", "Seite entfernen"); x.addEventListener("click", () => { St.seiten.splice(i, 1); zeichneSeiten(); });
      f.append(el("figcaption", "", String(i + 1)), x); s.append(f);
    });
    $("#scan-speichern").disabled = !St.seiten.length;
  }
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
      St.seiten.forEach(p => p.vorschau && URL.revokeObjectURL(p.vorschau)); St.seiten = [];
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
