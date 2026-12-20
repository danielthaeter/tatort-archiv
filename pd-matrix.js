// THAETERless – Personendaten (Notfall): Matrix Kategorien × Personen. Gemeinsam genutzt von Desktop-App und Leseansicht.
(function () {
  "use strict";
  const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));

  // Leeres Grundgerüst (falls noch keine Datei existiert)
  function standard() {
    const P = [["d", "Daniel", "Vater"], ["s", "Stefanie", "Mutter"], ["j", "Julia", "Tochter"], ["so", "Sophia", "Tochter"], ["e", "Emmy", "Hund"]];
    const z = k => ({ k, w: {} });
    return {
      version: 1, stand: new Date().toISOString().slice(0, 10),
      personen: P.map(([id, name, rolle]) => ({ id, name, rolle })),
      gruppen: [
        { titel: "Person", unter: [
          { titel: "Ausweise & Geburt", zeilen: ["Geburtsdatum", "Geburtsort · Geburtsname", "Staatsangehörigkeit", "Personalausweis-Nr. · gültig bis", "Reisepass-Nr. · gültig bis", "Führerschein-Nr. · Klassen", "Geburtsurkunde (Standesamt, Register-Nr.)"].map(z) },
          { titel: "Familie & Kontakt", zeilen: ["Heirat (Datum, Standesamt)", "Anschrift", "Handy", "E-Mail (Microsoft-Konto)"].map(z) }] },
        { titel: "Steuer & Behörden", unter: [
          { titel: "Steuer", zeilen: ["Steuer-Identifikationsnummer", "Steuernummer · Finanzamt", "Steuerberater", "Kindergeld (Familienkasse)"].map(z) },
          { titel: "Sonstige Ämter", zeilen: ["Rundfunkbeitrag-Nr.", "Hundesteuer-Marke"].map(z) }] },
        { titel: "Gesundheit", unter: [
          { titel: "Versicherung", zeilen: ["Krankenkasse · Versichertennr.", "Zahnzusatz · Vertrags-Nr.", "Tier-OP-Versicherung"].map(z) },
          { titel: "Ärzte & Notfallinfos", zeilen: ["Hausarzt / Kinderarzt / Tierarzt", "Zahnarzt", "Blutgruppe · Allergien · Medikamente", "Organspendeausweis · Patientenverfügung", "Impfpass / Heimtierausweis · Chip-Nr."].map(z) }] },
        { titel: "Rente & Arbeit", unter: [
          { titel: "Rente & Vorsorge", zeilen: ["Rentenversicherungsnr.", "Berufsunfähigkeit", "bAV / Pensionskasse", "Private Rente / Riester"].map(z) },
          { titel: "Arbeit & Schule", zeilen: ["Arbeitgeber · Personal-Nr.", "Agentur für Arbeit Kunden-Nr.", "Schule · Klasse"].map(z) }] },
        { titel: "Bank & Geld", unter: [
          { titel: "Konten", zeilen: ["Girokonto", "Eigenes Konto", "Tagesgeld / Sparen", "Depot", "Bausparvertrag", "Darlehen"].map(z) },
          { titel: "Karten & Online", zeilen: ["Kreditkarte (Bank · letzte 4)", "PayPal (E-Mail)"].map(z) }] },
        { titel: "Mitgliedschaften & Sonstiges", unter: [
          { titel: "Mitgliedschaften", zeilen: ["ADAC Mitglieds-Nr.", "BahnCard", "Vereine"].map(z) },
          { titel: "Digitales Erbe", zeilen: ["Passwortmanager / Notfallzugang", "Apple-ID / Google / Microsoft"].map(z) }] },
      ],
    };
  }

  // Zelle: "" = fehlt, "-" = trifft nicht zu, sonst Text. Zeile.gem = { p:[ids], t:"Text" } für gemeinsame Werte.
  function zellen(row, personen, sichtbar, opt) {
    const gem = row.gem && row.gem.p && row.gem.p.length ? row.gem : null;
    let h = "", i = 0;
    while (i < personen.length) {
      const p = personen[i];
      if (gem && gem.p.includes(p.id)) {
        // zusammenhängende sichtbare Spalten der Gruppe zählen
        let n = 0, j = i;
        while (j < personen.length && gem.p.includes(personen[j].id)) { if (sichtbar.has(personen[j].id)) n++; j++; }
        if (n) h += `<td class="pdm-gem" colspan="${n}" data-gem="1" ${opt.bearbeiten ? 'tabindex="0"' : ""}>${wert(gem.t, row.q?.gem, opt)}</td>`;
        i = j; continue;
      }
      if (sichtbar.has(p.id)) {
        const v = row.w?.[p.id] ?? "", q = row.q?.[p.id];
        h += `<td data-p="${esc(p.id)}" class="${v === "-" ? "pdm-na" : v === "" ? "pdm-fehlt" : ""}" ${opt.bearbeiten ? 'tabindex="0"' : ""}>${wert(v, q, opt)}</td>`;
      }
      i++;
    }
    return h;
  }
  function wert(v, q, opt = {}) {
    if (v === "-") return "–";
    if (v === "") return `<span class="pdm-leer">fehlt</span>`;
    const pruefen = /\(prüfen\)|\?$/.test(v);
    return `<span class="${pruefen ? "pdm-pruefen" : ""}">${esc(v)}</span>${q ? `<a class="pdm-quelle" href="#" data-quelle="${esc(q)}" title="Quelle: ${esc(q)}">Quelle</a>` : ""}`;
  }

  // host: Element. daten: Objekt. opt: { bearbeiten(pfad, personId|null, alterWert) , quelleOeffnen(rel), drucken() }
  function render(host, daten, opt = {}) {
    const personen = daten.personen || [];
    const merk = host._pdm || (host._pdm = { sichtbar: new Set(personen.map(p => p.id)), zu: new Set() });
    const sicht = merk.sichtbar;
    const anz = daten.gruppen.reduce((s, g) => s + g.unter.reduce((a, u) => a + u.zeilen.length, 0), 0);
    let fehlen = 0;
    daten.gruppen.forEach(g => g.unter.forEach(u => u.zeilen.forEach(r => personen.forEach(p => { if (!(r.gem?.p || []).includes(p.id) && (r.w?.[p.id] ?? "") === "") fehlen++; }))));
    let h = `<div class="pdm">
      <div class="pdm-leiste">
        <span class="pdm-label">Personen</span>
        ${personen.map(p => `<label class="pdm-pers"><input type="checkbox" data-pers="${esc(p.id)}" ${sicht.has(p.id) ? "checked" : ""}>${esc(p.name)}</label>`).join("")}
        <span class="pdm-label">Bereiche</span>
        <button type="button" class="pdm-knopf" data-aktion="auf">Alle aufklappen</button><button type="button" class="pdm-knopf" data-aktion="zu">Alle zuklappen</button>
        ${opt.drucken ? `<button type="button" class="pdm-knopf pdm-haupt" data-aktion="druck">Drucken</button>` : ""}
      </div>
      <p class="pdm-info">Stand ${esc(new Date(daten.stand || Date.now()).toLocaleDateString("de-DE"))} · ${anz} Angaben je Person · <span class="pdm-leer">fehlt</span> = noch nicht gefunden (${fehlen}) · <span class="pdm-pruefen">gelb</span> = bitte prüfen${opt.bearbeiten ? " · Zum Ändern auf ein Feld klicken" : ""}</p>
      <div class="pdm-druckkopf"><div><b>THAETERless · Notfall · Personendaten</b><span>Vertraulich, nur für die Familie. Stand ${esc(new Date(daten.stand || Date.now()).toLocaleDateString("de-DE"))}</span></div><span>N1 Personen &amp; Kennnummern</span></div>
      <table class="pdm-tab"><thead><tr><th class="pdm-k">Kategorie</th>${personen.filter(p => sicht.has(p.id)).map(p => `<th>${esc(p.name)}<small>${esc(p.rolle || "")}</small></th>`).join("")}</tr></thead>`;
    const spalten = 1 + personen.filter(p => sicht.has(p.id)).length;
    daten.gruppen.forEach((g, gi) => {
      const gz = merk.zu.has("g" + gi);
      h += `<tbody class="pdm-g ${gz ? "zu" : ""}"><tr class="pdm-gkopf" data-zu="g${gi}"><th colspan="${spalten}" tabindex="0" role="button" aria-expanded="${!gz}"><span class="pdm-pfeil"></span>${esc(g.titel)} <span class="pdm-anz">${g.unter.reduce((a, u) => a + u.zeilen.length, 0)} Angaben</span></th></tr></tbody>`;
      g.unter.forEach((u, ui) => {
        const uz = merk.zu.has(`g${gi}u${ui}`);
        h += `<tbody class="pdm-u ${gz ? "versteckt" : ""} ${uz ? "zu" : ""}"><tr class="pdm-ukopf" data-zu="g${gi}u${ui}"><th colspan="${spalten}" tabindex="0" role="button" aria-expanded="${!uz}"><span class="pdm-pfeil"></span>${esc(u.titel)}</th></tr>`;
        u.zeilen.forEach((r, ri) => { h += `<tr class="pdm-z" data-pfad="${gi}.${ui}.${ri}"><th class="pdm-k">${esc(r.k)}</th>${zellen(r, personen, sicht, opt)}</tr>`; });
        h += `</tbody>`;
      });
    });
    h += `</table><p class="pdm-fuss">Passwörter, PINs und Kartenprüfnummern stehen hier nie. Sie liegen im Passwortmanager bzw. im Notfallumschlag.</p></div>`;
    host.innerHTML = h;

    host.querySelectorAll("[data-pers]").forEach(c => c.addEventListener("change", () => { c.checked ? sicht.add(c.dataset.pers) : sicht.delete(c.dataset.pers); if (!sicht.size) { sicht.add(c.dataset.pers); c.checked = true; } render(host, daten, opt); }));
    const klapp = id => { merk.zu.has(id) ? merk.zu.delete(id) : merk.zu.add(id); render(host, daten, opt); };
    host.querySelectorAll("tr[data-zu] th").forEach(th => { th.addEventListener("click", () => klapp(th.parentElement.dataset.zu)); th.addEventListener("keydown", e => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); klapp(th.parentElement.dataset.zu); } }); });
    host.querySelector('[data-aktion="auf"]').addEventListener("click", () => { merk.zu.clear(); render(host, daten, opt); });
    host.querySelector('[data-aktion="zu"]').addEventListener("click", () => { daten.gruppen.forEach((g, gi) => merk.zu.add("g" + gi)); render(host, daten, opt); });
    host.querySelector('[data-aktion="druck"]')?.addEventListener("click", () => drucken(host, daten, opt));
    host.querySelectorAll("a[data-quelle]").forEach(a => a.addEventListener("click", e => { e.preventDefault(); e.stopPropagation(); opt.quelleOeffnen?.(a.dataset.quelle); }));
    if (opt.bearbeiten) host.querySelectorAll("tr.pdm-z td").forEach(td => {
      const los = () => { const [gi, ui, ri] = td.parentElement.dataset.pfad.split(".").map(Number); opt.bearbeiten({ gi, ui, ri }, td.dataset.gem ? null : td.dataset.p); };
      td.addEventListener("click", los); td.addEventListener("keydown", e => { if (e.key === "Enter") los(); });
    });
  }
  // Drucken: aufgeklappte Kopie direkt unter <body>, alles andere wird beim Druck ausgeblendet
  function drucken(host, daten, opt) {
    const merk = host._pdm, alt = new Set(merk.zu);
    merk.zu.clear(); render(host, daten, opt);
    const box = document.createElement("div"); box.id = "pdm-druckbox"; box.innerHTML = host.innerHTML;
    document.body.append(box); document.body.classList.add("pdm-druckt");
    merk.zu = alt; render(host, daten, opt);
    let weg = false;
    const fertig = () => { if (weg) return; weg = true; box.remove(); document.body.classList.remove("pdm-druckt"); window.removeEventListener("afterprint", fertig); };
    window.addEventListener("afterprint", fertig);
    setTimeout(() => { Promise.resolve(opt.drucken ? opt.drucken() : window.print()).finally(() => setTimeout(fertig, 800)); }, 60);
  }

  window.PDMatrix = { standard, render, esc };
})();
