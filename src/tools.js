/* Slidekit – Ausrichten, Verteilen, Größe, Andocken, Tauschen.
 * Alle Werte in Punkt (pt). Referenz für "Größe" = zuerst ausgewählte Form.
 */
/* global PowerPoint */

const Slidekit = (() => {
  const CM = 28.3465; // 1 cm in pt

  function getGapPt() {
    const v = parseFloat(localStorage.getItem("slidekit.gapCm") || "0");
    return isNaN(v) ? 0 : v * CM;
  }

  async function withShapes(min, fn) {
    return PowerPoint.run(async (context) => {
      const shapes = context.presentation.getSelectedShapes();
      shapes.load("items/id,items/name,items/left,items/top,items/width,items/height");
      await context.sync();
      const items = shapes.items;
      if (items.length < min) {
        throw new Error(`Bitte mindestens ${min} Formen auswählen (aktuell: ${items.length}).`);
      }
      // Arbeitskopie der Geometrie, damit Berechnungen nicht von Zwischenständen abhängen
      const g = items.map((s) => ({ s, l: s.left, t: s.top, w: s.width, h: s.height }));
      fn(g);
      await context.sync();
      return items.length;
    });
  }

  const right = (o) => o.l + o.w;
  const bottom = (o) => o.t + o.h;

  const actions = {
    // ---------- Ausrichten (am äußersten Element, wie PowerPoint) ----------
    alignLeft: () => withShapes(2, (g) => {
      const x = Math.min(...g.map((o) => o.l));
      g.forEach((o) => (o.s.left = x));
    }),
    alignRight: () => withShapes(2, (g) => {
      const x = Math.max(...g.map(right));
      g.forEach((o) => (o.s.left = x - o.w));
    }),
    alignCenter: () => withShapes(2, (g) => {
      const c = (Math.min(...g.map((o) => o.l)) + Math.max(...g.map(right))) / 2;
      g.forEach((o) => (o.s.left = c - o.w / 2));
    }),
    alignTop: () => withShapes(2, (g) => {
      const y = Math.min(...g.map((o) => o.t));
      g.forEach((o) => (o.s.top = y));
    }),
    alignBottom: () => withShapes(2, (g) => {
      const y = Math.max(...g.map(bottom));
      g.forEach((o) => (o.s.top = y - o.h));
    }),
    alignMiddle: () => withShapes(2, (g) => {
      const c = (Math.min(...g.map((o) => o.t)) + Math.max(...g.map(bottom))) / 2;
      g.forEach((o) => (o.s.top = c - o.h / 2));
    }),

    // ---------- Verteilen (gleiche Abstände zwischen den Formen) ----------
    distH: () => withShapes(3, (g) => {
      const a = [...g].sort((p, q) => p.l - q.l);
      const span = right(a[a.length - 1]) - a[0].l;
      const sum = a.reduce((n, o) => n + o.w, 0);
      const gap = (span - sum) / (a.length - 1);
      let x = a[0].l;
      a.forEach((o) => { o.s.left = x; x += o.w + gap; });
    }),
    distV: () => withShapes(3, (g) => {
      const a = [...g].sort((p, q) => p.t - q.t);
      const span = bottom(a[a.length - 1]) - a[0].t;
      const sum = a.reduce((n, o) => n + o.h, 0);
      const gap = (span - sum) / (a.length - 1);
      let y = a[0].t;
      a.forEach((o) => { o.s.top = y; y += o.h + gap; });
    }),

    // ---------- Position tauschen (genau 2 Formen) ----------
    swap: () => withShapes(2, (g) => {
      if (g.length !== 2) throw new Error("Zum Tauschen genau 2 Formen auswählen.");
      const [a, b] = g;
      a.s.left = b.l; a.s.top = b.t;
      b.s.left = a.l; b.s.top = a.t;
    }),

    // ---------- Größe angleichen (an die zuerst ausgewählte Form) ----------
    sameWidth: () => withShapes(2, (g) => g.slice(1).forEach((o) => (o.s.width = g[0].w))),
    sameHeight: () => withShapes(2, (g) => g.slice(1).forEach((o) => (o.s.height = g[0].h))),
    sameSize: () => withShapes(2, (g) => g.slice(1).forEach((o) => { o.s.width = g[0].w; o.s.height = g[0].h; })),

    // ---------- Andocken (lückenlos bzw. mit eingestelltem Abstand) ----------
    // Horizontal: von links nach rechts aneinanderreihen, linke Form bleibt stehen.
    dockH: () => withShapes(2, (g) => {
      const gap = getGapPt();
      const a = [...g].sort((p, q) => p.l - q.l);
      let x = right(a[0]) + gap;
      a.slice(1).forEach((o) => { o.s.left = x; x += o.w + gap; });
    }),
    // Vertikal: von oben nach unten stapeln, oberste Form bleibt stehen.
    dockV: () => withShapes(2, (g) => {
      const gap = getGapPt();
      const a = [...g].sort((p, q) => p.t - q.t);
      let y = bottom(a[0]) + gap;
      a.slice(1).forEach((o) => { o.s.top = y; y += o.h + gap; });
    }),
  };

  // ---------- Text-Innenabstand ----------
  const SIDES = ["leftMargin", "rightMargin", "topMargin", "bottomMargin"];

  // margins: { leftMargin: pt, ... } – nur gesetzte Seiten werden geändert
  async function setMargins(margins) {
    return PowerPoint.run(async (context) => {
      const shapes = context.presentation.getSelectedShapes();
      shapes.load("items/id");
      await context.sync();
      if (!shapes.items.length) throw new Error("Bitte mindestens eine Textbox/Form auswählen.");
      let ok = 0;
      for (const s of shapes.items) {
        try {
          const tf = s.textFrame;
          SIDES.forEach((k) => { if (margins[k] != null) tf[k] = margins[k]; });
          await context.sync();
          ok++;
        } catch (e) { /* Form ohne Text (z. B. Bild, Linie) überspringen */ }
      }
      if (!ok) throw new Error("Die Auswahl enthält keine Form mit Text.");
      return ok;
    });
  }

  // Liest den Innenabstand der ersten markierten Form (in pt)
  async function getMargins() {
    return PowerPoint.run(async (context) => {
      const shapes = context.presentation.getSelectedShapes();
      shapes.load("items/id");
      await context.sync();
      if (!shapes.items.length) throw new Error("Bitte eine Textbox/Form auswählen.");
      const tf = shapes.items[0].textFrame;
      tf.load(SIDES.join(","));
      await context.sync();
      const r = {}; SIDES.forEach((k) => (r[k] = tf[k])); return r;
    });
  }

  actions.marginZero = () => setMargins({ leftMargin: 0, rightMargin: 0, topMargin: 0, bottomMargin: 0 });
  // PowerPoint-Standard: links/rechts 0,25 cm, oben/unten 0,13 cm
  actions.marginDefault = () => setMargins({ leftMargin: 7.2, rightMargin: 7.2, topMargin: 3.6, bottomMargin: 3.6 });

  return { actions, CM, setMargins, getMargins };
})();
