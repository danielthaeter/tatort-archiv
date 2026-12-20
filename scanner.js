// Tatort Archiv – Dokumentscanner: Kanten finden, entzerren, aufhellen. Läuft komplett im Browser.
(function () {
  "use strict";

  // ---------- Hilfen ----------
  function grau(img) { // ImageData -> Float32Array Helligkeit, "Papierwert" (hell und wenig Farbe)
    const { data, width, height } = img, n = width * height;
    const g = new Float32Array(n), p = new Float32Array(n);
    for (let i = 0, j = 0; i < n; i++, j += 4) {
      const r = data[j], gg = data[j + 1], b = data[j + 2];
      const mx = Math.max(r, gg, b), mn = Math.min(r, gg, b);
      g[i] = 0.299 * r + 0.587 * gg + 0.114 * b;
      p[i] = mx - 1.2 * (mx - mn); // hell und unbunt -> hoch
    }
    return { g, p };
  }
  function boxBlur(src, w, h, r) {
    const tmp = new Float32Array(src.length), out = new Float32Array(src.length);
    for (let y = 0; y < h; y++) {
      let s = 0; const o = y * w;
      for (let x = -r; x <= r; x++) s += src[o + Math.min(w - 1, Math.max(0, x))];
      for (let x = 0; x < w; x++) {
        tmp[o + x] = s / (2 * r + 1);
        s += src[o + Math.min(w - 1, x + r + 1)] - src[o + Math.max(0, x - r)];
      }
    }
    for (let x = 0; x < w; x++) {
      let s = 0;
      for (let y = -r; y <= r; y++) s += tmp[Math.min(h - 1, Math.max(0, y)) * w + x];
      for (let y = 0; y < h; y++) {
        out[y * w + x] = s / (2 * r + 1);
        s += tmp[Math.min(h - 1, y + r + 1) * w + x] - tmp[Math.max(0, y - r) * w + x];
      }
    }
    return out;
  }
  function otsu(v) {
    let mn = Infinity, mx = -Infinity;
    for (const x of v) { if (x < mn) mn = x; if (x > mx) mx = x; }
    const hist = new Float64Array(256), sk = 255 / Math.max(1, mx - mn);
    for (const x of v) hist[Math.round((x - mn) * sk)]++;
    let sum = 0; for (let i = 0; i < 256; i++) sum += i * hist[i];
    let sB = 0, wB = 0, best = 0, t = 128;
    for (let i = 0; i < 256; i++) {
      wB += hist[i]; if (!wB) continue;
      const wF = v.length - wB; if (!wF) break;
      sB += i * hist[i];
      const mB = sB / wB, mF = (sum - sB) / wF, z = wB * wF * (mB - mF) ** 2;
      if (z > best) { best = z; t = i; }
    }
    // mittlere Helligkeit beider Klassen
    let a = 0, an = 0, c = 0, cn = 0;
    for (let i = 0; i < 256; i++) { if (i <= t) { a += i * hist[i]; an += hist[i]; } else { c += i * hist[i]; cn += hist[i]; } }
    return { t: mn + t / sk, unten: mn + (an ? a / an : t) / sk, oben: mn + (cn ? c / cn : t) / sk };
  }
  function huelle(pts) { // konvexe Hülle (monotone chain)
    pts.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
    const kreuz = (o, a, b) => (a[0] - o[0]) * (b[1] - o[1]) - (a[1] - o[1]) * (b[0] - o[0]);
    const lo = [], hi = [];
    for (const p of pts) { while (lo.length >= 2 && kreuz(lo[lo.length - 2], lo[lo.length - 1], p) <= 0) lo.pop(); lo.push(p); }
    for (let i = pts.length - 1; i >= 0; i--) { const p = pts[i]; while (hi.length >= 2 && kreuz(hi[hi.length - 2], hi[hi.length - 1], p) <= 0) hi.pop(); hi.push(p); }
    hi.pop(); lo.pop(); return lo.concat(hi);
  }
  const flaeche = q => { let a = 0; for (let i = 0; i < q.length; i++) { const p = q[i], n = q[(i + 1) % q.length]; a += p[0] * n[1] - n[0] * p[1]; } return Math.abs(a) / 2; };
  function aufVier(h) { // Hüllpolygon auf 4 Ecken reduzieren (kleinster Flächenverlust)
    h = h.slice();
    while (h.length > 4) {
      let bi = 0, bv = Infinity;
      for (let i = 0; i < h.length; i++) {
        const a = h[(i - 1 + h.length) % h.length], b = h[i], c = h[(i + 1) % h.length];
        const v = Math.abs((b[0] - a[0]) * (c[1] - a[1]) - (b[1] - a[1]) * (c[0] - a[0])) / 2;
        if (v < bv) { bv = v; bi = i; }
      }
      h.splice(bi, 1);
    }
    return h;
  }
  // Ecken sortieren: oben links, oben rechts, unten rechts, unten links
  function ordnen(q) {
    const c = [q.reduce((s, p) => s + p[0], 0) / 4, q.reduce((s, p) => s + p[1], 0) / 4];
    const s = q.slice().sort((a, b) => Math.atan2(a[1] - c[1], a[0] - c[0]) - Math.atan2(b[1] - c[1], b[0] - c[0]));
    let k = 0, m = Infinity; s.forEach((p, i) => { if (p[0] + p[1] < m) { m = p[0] + p[1]; k = i; } });
    return [0, 1, 2, 3].map(i => s[(k + i) % 4]);
  }

  // ---------- Kanten finden ----------
  // Größte zusammenhängende Fläche aus maske (1 = gehört dazu) -> Viereck
  function flaecheZuViereck(maske, w, h) {
    const lab = new Int32Array(w * h).fill(-1), stapel = new Int32Array(w * h);
    let bestId = -1, bestN = 0, id = 0;
    for (let i = 0; i < w * h; i++) {
      if (!maske[i] || lab[i] >= 0) continue;
      let sp = 0, n = 0; stapel[sp++] = i; lab[i] = id;
      while (sp) {
        const j = stapel[--sp]; n++;
        const xx = j % w, yy = (j / w) | 0;
        if (xx > 0 && lab[j - 1] < 0 && maske[j - 1]) { lab[j - 1] = id; stapel[sp++] = j - 1; }
        if (xx < w - 1 && lab[j + 1] < 0 && maske[j + 1]) { lab[j + 1] = id; stapel[sp++] = j + 1; }
        if (yy > 0 && lab[j - w] < 0 && maske[j - w]) { lab[j - w] = id; stapel[sp++] = j - w; }
        if (yy < h - 1 && lab[j + w] < 0 && maske[j + w]) { lab[j + w] = id; stapel[sp++] = j + w; }
      }
      if (n > bestN) { bestN = n; bestId = id; }
      id++;
    }
    if (bestId < 0 || bestN < w * h * 0.12) return null;
    const pts = [];
    for (let y = 0; y < h; y++) {
      let l = -1, r = -1;
      for (let xx = 0; xx < w; xx++) if (lab[y * w + xx] === bestId) { if (l < 0) l = xx; r = xx; }
      if (l >= 0) { pts.push([l, y]); pts.push([r + 1, y]); }
    }
    const hl = huelle(pts); if (hl.length < 4) return null;
    const q = ordnen(aufVier(hl)), a = flaeche(q);
    return { q, fuellung: Math.min(1, bestN / Math.max(1, a)), anteil: a / (w * h) };
  }

  // Weg 1: Hintergrund vom Bildrand aus füllen, Kanten (Papierrand) halten die Füllung auf
  function perKanten(g, w, h, T) {
    const n = w * h, kante = new Uint8Array(n);
    for (let y = 1; y < h - 1; y++) for (let x = 1; x < w - 1; x++) {
      const i = y * w + x;
      const gx = g[i + 1 - w] + 2 * g[i + 1] + g[i + 1 + w] - g[i - 1 - w] - 2 * g[i - 1] - g[i - 1 + w];
      const gy = g[i + w - 1] + 2 * g[i + w] + g[i + w + 1] - g[i - w - 1] - 2 * g[i - w] - g[i - w + 1];
      if (Math.abs(gx) + Math.abs(gy) > T) kante[i] = 1;
    }
    // Lücken schließen (1 px ausdehnen)
    const dick = new Uint8Array(n);
    for (let y = 1; y < h - 1; y++) for (let x = 1; x < w - 1; x++) { const i = y * w + x; if (kante[i] || kante[i - 1] || kante[i + 1] || kante[i - w] || kante[i + w]) dick[i] = 1; }
    const aussen = new Uint8Array(n), st = new Int32Array(n); let sp = 0;
    const rein = i => { if (!aussen[i] && !dick[i]) { aussen[i] = 1; st[sp++] = i; } };
    for (let x = 0; x < w; x++) { rein(x); rein((h - 1) * w + x); }
    for (let y = 0; y < h; y++) { rein(y * w); rein(y * w + w - 1); }
    while (sp) {
      const j = st[--sp], x = j % w, y = (j / w) | 0;
      if (x > 0) rein(j - 1); if (x < w - 1) rein(j + 1); if (y > 0) rein(j - w); if (y < h - 1) rein(j + w);
    }
    const maske = new Uint8Array(n); for (let i = 0; i < n; i++) maske[i] = aussen[i] ? 0 : 1;
    return flaecheZuViereck(maske, w, h);
  }
  // Weg 2: helle, unbunte Fläche (Papier auf dunklem Grund)
  function perHelligkeit(p, w, h) {
    const o = otsu(p), t = o.t - (o.t - o.unten) * 0.45, maske = new Uint8Array(w * h);
    for (let i = 0; i < w * h; i++) maske[i] = p[i] > t ? 1 : 0;
    return flaecheZuViereck(maske, w, h);
  }

  // quelle: Canvas/Bild/Video. Liefert 4 Ecken in Quell-Pixeln (oder null) und ob sicher erkannt.
  function erkenne(quelle, sw, sh) {
    const W = sw || quelle.videoWidth || quelle.naturalWidth || quelle.width, H = sh || quelle.videoHeight || quelle.naturalHeight || quelle.height;
    if (!W || !H) return null;
    const k = 280 / Math.max(W, H), w = Math.max(8, Math.round(W * k)), h = Math.max(8, Math.round(H * k));
    const c = erkenne.c || (erkenne.c = document.createElement("canvas")); c.width = w; c.height = h;
    const x = c.getContext("2d", { willReadFrequently: true }); x.drawImage(quelle, 0, 0, w, h);
    const { g, p } = grau(x.getImageData(0, 0, w, h));
    const gb = boxBlur(g, w, h, 1);
    const kandidaten = [];
    for (const T of [18, 28, 40, 60, 90, 130]) { const r = perKanten(gb, w, h, T); if (r) kandidaten.push(r); }
    const rh = perHelligkeit(boxBlur(p, w, h, 2), w, h); if (rh) kandidaten.push(rh);
    const gut = r => r.anteil > 0.15 && r.anteil < 0.97;
    let best = null;
    for (const r of kandidaten) if (gut(r) && (!best || r.fuellung > best.fuellung + 0.02 || (r.fuellung > best.fuellung - 0.02 && r.anteil > best.anteil))) best = r;
    if (!best) return null;
    // Kantenband ausgleichen: Ecken leicht zur Mitte ziehen
    const mx = best.q.reduce((s, q) => s + q[0], 0) / 4, my = best.q.reduce((s, q) => s + q[1], 0) / 4;
    const ein = ([px, py]) => { const d = Math.hypot(px - mx, py - my) || 1, z = Math.max(0, d - 2) / d; return [mx + (px - mx) * z, my + (py - my) * z]; };
    return { ecken: best.q.map(ein).map(([px, py]) => [Math.min(W, Math.max(0, px / k)), Math.min(H, Math.max(0, py / k))]), sicher: best.fuellung > 0.9 };
  }

  // ---------- Entzerren ----------
  function homographie(von, nach) { // löst 8 Unbekannte: nach -> von
    const A = [], B = [];
    for (let i = 0; i < 4; i++) {
      const [x, y] = nach[i], [u, v] = von[i];
      A.push([x, y, 1, 0, 0, 0, -u * x, -u * y]); B.push(u);
      A.push([0, 0, 0, x, y, 1, -v * x, -v * y]); B.push(v);
    }
    for (let c = 0; c < 8; c++) { // Gauß
      let m = c; for (let r = c + 1; r < 8; r++) if (Math.abs(A[r][c]) > Math.abs(A[m][c])) m = r;
      [A[c], A[m]] = [A[m], A[c]]; [B[c], B[m]] = [B[m], B[c]];
      for (let r = 0; r < 8; r++) if (r !== c) { const f = A[r][c] / A[c][c]; for (let k = c; k < 8; k++) A[r][k] -= f * A[c][k]; B[r] -= f * B[c]; }
    }
    return B.map((b, i) => b / A[i][i]).concat(1);
  }
  const dist = (a, b) => Math.hypot(a[0] - b[0], a[1] - b[1]);

  // quelle: Canvas mit voller Auflösung, ecken in deren Pixeln. maxSeite begrenzt das Ergebnis.
  function entzerre(quelle, ecken, maxSeite = 2200) {
    const [tl, tr, br, bl] = ecken;
    let ow = Math.max(dist(tl, tr), dist(bl, br)), oh = Math.max(dist(tl, bl), dist(tr, br));
    const s = Math.min(1, maxSeite / Math.max(ow, oh)); ow = Math.max(1, Math.round(ow * s)); oh = Math.max(1, Math.round(oh * s));
    const sw = quelle.width, sh = quelle.height;
    const src = quelle.getContext("2d", { willReadFrequently: true }).getImageData(0, 0, sw, sh).data;
    const out = new ImageData(ow, oh), d = out.data;
    const m = homographie(ecken, [[0, 0], [ow, 0], [ow, oh], [0, oh]]);
    for (let y = 0; y < oh; y++) {
      const yy = y + 0.5;
      for (let x = 0; x < ow; x++) {
        const xx = x + 0.5, z = m[6] * xx + m[7] * yy + 1;
        let u = (m[0] * xx + m[1] * yy + m[2]) / z - 0.5, v = (m[3] * xx + m[4] * yy + m[5]) / z - 0.5;
        if (u < 0) u = 0; else if (u > sw - 1.001) u = sw - 1.001;
        if (v < 0) v = 0; else if (v > sh - 1.001) v = sh - 1.001;
        const x0 = u | 0, y0 = v | 0, fx = u - x0, fy = v - y0;
        const i00 = (y0 * sw + x0) * 4, i10 = i00 + 4, i01 = i00 + sw * 4, i11 = i01 + 4, o = (y * ow + x) * 4;
        for (let c = 0; c < 3; c++) {
          const a = src[i00 + c] + (src[i10 + c] - src[i00 + c]) * fx, b = src[i01 + c] + (src[i11 + c] - src[i01 + c]) * fx;
          d[o + c] = a + (b - a) * fy;
        }
        d[o + 3] = 255;
      }
    }
    return out;
  }

  // ---------- Filter ----------
  // "dokument": Papier weiß, Schrift kräftig, Farben bleiben. "sw": schwarzweiß. "farbe": nur leicht kräftiger.
  function filter(img, art) {
    const { data, width: w, height: h } = img;
    if (art === "farbe") {
      for (let i = 0; i < data.length; i += 4) for (let c = 0; c < 3; c++) data[i + c] = Math.min(255, Math.max(0, (data[i + c] - 128) * 1.1 + 132));
      return img;
    }
    // Hintergrund (Papierhelligkeit) grob schätzen: kleines Raster mit Maximum, dann weichzeichnen
    const f = Math.max(1, Math.round(Math.max(w, h) / 60)), gw = Math.ceil(w / f), gh = Math.ceil(h / f);
    const bg = new Float32Array(gw * gh);
    for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) {
      const i = (y * w + x) * 4, l = 0.299 * data[i] + 0.587 * data[i + 1] + 0.114 * data[i + 2], j = ((y / f) | 0) * gw + ((x / f) | 0);
      if (l > bg[j]) bg[j] = l;
    }
    const bgb = boxBlur(boxBlur(bg, gw, gh, 2), gw, gh, 2);
    for (let y = 0; y < h; y++) {
      const gy = Math.min(gh - 1.001, Math.max(0, y / f - 0.5)), y0 = gy | 0, fy = gy - y0;
      for (let x = 0; x < w; x++) {
        const gx = Math.min(gw - 1.001, Math.max(0, x / f - 0.5)), x0 = gx | 0, fx = gx - x0;
        const a = bgb[y0 * gw + x0] + (bgb[y0 * gw + x0 + 1] - bgb[y0 * gw + x0]) * fx;
        const b = bgb[(y0 + 1) * gw + x0] + (bgb[(y0 + 1) * gw + x0 + 1] - bgb[(y0 + 1) * gw + x0]) * fx;
        const hg = Math.max(40, a + (b - a) * fy), i = (y * w + x) * 4;
        if (art === "sw") {
          const l = (0.299 * data[i] + 0.587 * data[i + 1] + 0.114 * data[i + 2]) / hg;
          const v = l > 0.82 ? 255 : l < 0.55 ? 0 : (l - 0.55) / 0.27 * 255;
          data[i] = data[i + 1] = data[i + 2] = v;
        } else {
          for (let c = 0; c < 3; c++) {
            let v = data[i + c] / hg; // 1 = Papier
            v = v >= 0.9 ? 1 : Math.pow(v / 0.9, 1.6);
            data[i + c] = v * 255;
          }
        }
      }
    }
    return img;
  }

  window.TatortScanner = { erkenne, entzerre, filter, ordnen };
})();
