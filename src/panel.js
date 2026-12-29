/* Slidekit – Funktionen des Seitenbereichs: Farben, Schriftgröße, Prüfsprache, Sticker. */
/* global PowerPoint, Office, JSZip */

const Panel = (() => {
  const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main";
  const supports = (v) => Office.context.requirements.isSetSupported("PowerPointApi", v);

  async function selectedShapes(context) {
    const shapes = context.presentation.getSelectedShapes();
    shapes.load("items/id,items/name");
    await context.sync();
    if (!shapes.items.length) throw new Error("Bitte mindestens eine Box markieren.");
    return shapes.items;
  }

  // Wendet fn auf jede markierte Form an; Formen, bei denen es nicht geht, werden übersprungen
  async function eachShape(context, fn) {
    let ok = 0;
    for (const s of await selectedShapes(context)) {
      try { await fn(s); await context.sync(); ok++; } catch (e) { console.warn("Slidekit:", e && e.message); }
    }
    if (!ok) throw new Error("Das geht bei der markierten Form nicht.");
    return ok;
  }

  // Markierter Text innerhalb einer Box, sonst null
  async function selectedText(context) {
    try {
      const r = context.presentation.getSelectedTextRangeOrNullObject();
      r.load("length");
      await context.sync();
      return !r.isNullObject && r.length > 0 ? r : null;
    } catch (e) { return null; }
  }

  // ---------- Farben ----------
  // target: "fill" | "line" | "text"; hex: "#RRGGBB" oder null (= keine)
  function setColor(target, hex) {
    return PowerPoint.run(async (context) => {
      if (target === "text") {
        const r = await selectedText(context);
        if (r) { r.font.color = hex; await context.sync(); return; }
      }
      await eachShape(context, (s) => {
        if (target === "fill") { if (hex) s.fill.setSolidColor(hex); else s.fill.clear(); }
        else if (target === "line") {
          if (hex) { s.lineFormat.visible = true; s.lineFormat.color = hex; } else s.lineFormat.visible = false;
        } else s.textFrame.textRange.font.color = hex;
      });
    });
  }

  const THEME_KEYS = [["Light1", "lt1"], ["Dark1", "dk1"], ["Light2", "lt2"], ["Dark2", "dk2"],
    ["Accent1", "accent1"], ["Accent2", "accent2"], ["Accent3", "accent3"],
    ["Accent4", "accent4"], ["Accent5", "accent5"], ["Accent6", "accent6"]];

  // Designfarben der aktuellen Präsentation
  function themeColors() {
    return PowerPoint.run(async (context) => {
      const slide = context.presentation.slides.getItemAt(0);
      if (supports("1.10")) {
        try {
          const res = THEME_KEYS.map(([k]) => slide.themeColorScheme.getThemeColor(k));
          await context.sync();
          return res.map((r) => (r.value[0] === "#" ? r.value : "#" + r.value).toUpperCase());
        } catch (e) { /* weiter mit Datei-Weg */ }
      }
      const b64 = slide.exportAsBase64();
      await context.sync();
      return themeFromZip(await JSZip.loadAsync(b64.value, { base64: true }));
    });
  }
  async function themeFromZip(zip) {
    const relName = Object.keys(zip.files).filter((n) => /^ppt\/slideMasters\/_rels\/.*\.rels$/.test(n)).sort()[0];
    const theme = /theme\/theme\d+\.xml/.exec(await zip.file(relName).async("string"))[0];
    const doc = new DOMParser().parseFromString(await zip.file("ppt/" + theme).async("string"), "text/xml");
    return THEME_KEYS.map(([, k]) => {
      const c = doc.getElementsByTagNameNS(NS_A, k)[0].firstElementChild;
      return "#" + (c.getAttribute("lastClr") || c.getAttribute("val")).toUpperCase();
    });
  }

  // Abstufungen wie in der PowerPoint-Palette (Helligkeit in HSL)
  function shades(hex) {
    const [r, g, b] = [1, 3, 5].map((i) => parseInt(hex.substr(i, 2), 16) / 255);
    const mx = Math.max(r, g, b), mn = Math.min(r, g, b), l = (mx + mn) / 2, d = mx - mn;
    const s = d ? d / (1 - Math.abs(2 * l - 1)) : 0;
    let h = 0;
    if (d) h = mx === r ? ((g - b) / d + 6) % 6 : mx === g ? (b - r) / d + 2 : (r - g) / d + 4;
    const out = (L) => {
      const c = (1 - Math.abs(2 * L - 1)) * s, x = c * (1 - Math.abs((h % 2) - 1)), m = L - c / 2;
      const p = [[c, x, 0], [x, c, 0], [0, c, x], [0, x, c], [x, 0, c], [c, 0, x]][Math.floor(h) % 6];
      return "#" + p.map((v) => Math.round((v + m) * 255).toString(16).padStart(2, "0")).join("").toUpperCase();
    };
    const lighter = (p) => out(l + (1 - l) * p), darker = (p) => out(l * (1 - p));
    if (l < 0.2) return [0.5, 0.35, 0.25, 0.15, 0.05].map(lighter);
    if (l > 0.8) return [0.05, 0.15, 0.25, 0.35, 0.5].map(darker);
    return [lighter(0.8), lighter(0.6), lighter(0.4), darker(0.25), darker(0.5)];
  }

  // ---------- Schriftgröße ----------
  const STEPS = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 88, 96];
  const step = (v, dir) => (dir > 0 ? STEPS.find((x) => x > v) || v + 10
    : [...STEPS].reverse().find((x) => x < v) || Math.max(1, v - 1));

  // change: Zahl (feste Größe) oder { step: 1 | -1 }
  function setFontSize(change) {
    return PowerPoint.run(async (context) => {
      const apply = async (font) => {
        if (typeof change === "number") { font.size = change; return; }
        font.load("size");
        await context.sync();
        if (!font.size) throw new Error("gemischte Schriftgrößen");
        font.size = step(font.size, change.step);
      };
      const r = await selectedText(context);
      if (r) {
        try { await apply(r.font); await context.sync(); return; }
        catch (e) { throw new Error("Der Text hat gemischte Größen. Bitte eine feste Größe eintippen."); }
      }
      try { await eachShape(context, (s) => apply(s.textFrame.textRange.font)); }
      catch (e) {
        throw new Error(typeof change === "number" || /markieren/.test(e.message) ? e.message
          : "Der Text hat gemischte Größen. Bitte eine feste Größe eintippen.");
      }
    });
  }
  function getFontSize() {
    return PowerPoint.run(async (context) => {
      const r = await selectedText(context);
      const font = r ? r.font : (await selectedShapes(context))[0].textFrame.textRange.font;
      font.load("size");
      await context.sync();
      return font.size || null;
    });
  }

  // ---------- Rechtschreibprüfung DE / EN ----------
  // Setzt die Prüfsprache nur in den genannten Formen. sel: [{id, name}]
  function setLangInXml(xml, sel, lang) {
    const doc = new DOMParser().parseFromString(xml, "text/xml");
    const props = [...doc.getElementsByTagNameNS(NS_P, "cNvPr")];
    for (const { id, name } of sel) {
      let hit = props.filter((p) => p.getAttribute("id") === String(id) && p.getAttribute("name") === name);
      if (hit.length !== 1) hit = props.filter((p) => p.getAttribute("name") === name);
      if (hit.length !== 1) throw new Error(`„${name}“ ließ sich nicht eindeutig zuordnen. Es wurde nichts geändert.`);
      const shape = hit[0].parentNode.parentNode;
      for (const tag of ["r", "br", "fld"]) {
        for (const run of [...shape.getElementsByTagNameNS(NS_A, tag)]) {
          if (![...run.children].some((c) => c.localName === "rPr")) {
            run.insertBefore(doc.createElementNS(NS_A, "a:rPr"), run.firstChild);
          }
        }
      }
      for (const tag of ["rPr", "endParaRPr"]) {
        for (const p of [...shape.getElementsByTagNameNS(NS_A, tag)]) {
          p.setAttribute("lang", lang);
          p.removeAttribute("err");       // alte Prüfergebnisse verwerfen
          p.setAttribute("dirty", "1");   // PowerPoint soll neu prüfen
        }
      }
    }
    return new XMLSerializer().serializeToString(doc);
  }

  // PowerPoint bietet Add-ins keinen direkten Zugriff auf die Prüfsprache. Deshalb:
  // Folie exportieren, Sprache in den markierten Boxen setzen, Folie an gleicher Stelle ersetzen.
  function setProofing(lang) {
    if (!supports("1.8")) throw new Error("Dafür ist deine PowerPoint-Version zu alt. Bitte aktualisieren.");
    return PowerPoint.run(async (context) => {
      const pres = context.presentation;
      const sel = (await selectedShapes(context)).map((s) => ({ id: s.id, name: s.name }));
      const cur = pres.getSelectedSlides();
      cur.load("items/id");
      pres.slides.load("items/id");
      await context.sync();
      if (cur.items.length !== 1) throw new Error("Bitte nur auf einer Folie arbeiten.");
      const old = cur.items[0], before = new Set(pres.slides.items.map((s) => s.id));

      const b64 = old.exportAsBase64();
      await context.sync();
      const zip = await JSZip.loadAsync(b64.value, { base64: true });
      const names = Object.keys(zip.files).filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n));
      if (names.length !== 1) throw new Error("Die Folie ließ sich nicht lesen. Es wurde nichts geändert.");
      zip.file(names[0], setLangInXml(await zip.file(names[0]).async("string"), sel, lang));
      const out = await zip.generateAsync({ type: "base64", compression: "DEFLATE" });

      pres.insertSlidesFromBase64(out, { formatting: "UseDestinationTheme", targetSlideId: old.id });
      await context.sync();
      pres.slides.load("items/id");
      await context.sync();
      // Original erst löschen, wenn die neue Folie sicher da ist
      const added = pres.slides.items.filter((s) => !before.has(s.id));
      if (added.length !== 1) throw new Error("Die Folie ließ sich nicht ersetzen. Das Original ist unverändert.");
      old.delete();
      await context.sync();
      try { pres.setSelectedSlides([added[0].id]); await context.sync(); } catch (e) { /* nur Komfort */ }
    });
  }

  // ---------- Gelber Feedback-Sticker ----------
  const STICKER = "Slidekit-Sticker";
  function addSticker() {
    return PowerPoint.run(async (context) => {
      const slides = context.presentation.getSelectedSlides();
      slides.load("items/id");
      await context.sync();
      if (!slides.items.length) throw new Error("Bitte zuerst eine Folie auswählen.");
      const slide = slides.items[0];
      slide.shapes.load("items/name");
      await context.sync();
      const n = slide.shapes.items.filter((s) => s.name.startsWith(STICKER)).length;
      const off = (n % 10) * 16; // weitere Sticker leicht versetzt
      const s = slide.shapes.addTextBox("Feedback: ", { left: 24 + off, top: 24 + off, width: 170, height: 70 });
      s.name = `${STICKER} ${n + 1}`;
      s.fill.setSolidColor("#FFEB3B");
      s.lineFormat.visible = true;
      s.lineFormat.color = "#E0C200";
      s.lineFormat.weight = 0.75;
      s.textFrame.wordWrap = true;
      s.textFrame.verticalAlignment = "Top";
      s.textFrame.textRange.font.color = "#000000";
      s.textFrame.textRange.font.size = 12;
      s.load("id");
      await context.sync();
      try { slide.setSelectedShapes([s.id]); await context.sync(); } catch (e) { /* nur Komfort */ }
    });
  }

  return { setColor, themeColors, themeFromZip, shades, setFontSize, getFontSize, setLangInXml, setProofing, addSticker };
})();
