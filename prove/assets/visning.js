/* Reiseregning – viser Excel-boken inne i appen, bare til å lese. Ingenting lastes ned, og boken på SharePoint blir ikke åpnet eller låst. */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.Visning = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";
  const tall = (v, min, maks) => v.toLocaleString("nb-NO", { minimumFractionDigits: min, maximumFractionDigits: maks });
  /* Det Excel ville vist i ruten */
  function tekst(v, fmt = "") {
    if (v && typeof v === "object" && !(v instanceof Date)) v = "result" in v || "formula" in v || "sharedFormula" in v ? v.result : v.richText ? v.richText.map(r => r.text).join("") : v.text;
    if (v == null || (typeof v === "object" && !(v instanceof Date))) return "";
    if (v instanceof Date) return [v.getUTCDate(), v.getUTCMonth() + 1].map(n => String(n).padStart(2, "0")).join(".") + "." + v.getUTCFullYear();
    if (typeof v !== "number") return String(v);
    if (!v && fmt.includes("–")) return "–";
    return fmt.includes("kr") ? tall(v, 2, 2) + " kr" : fmt.startsWith("#,##0.0") ? tall(v, 1, 1) : tall(v, 0, 2);
  }
  const farge = c => c && c.argb ? "#" + c.argb.slice(2) : "", STATUS = { "Utbetalt": ["#1B4F8F", "#fff"], "Til utbetaling": ["#FFC93C", "#1D2733"] };
  const trygg = a => /^(https:\/\/[\w.-]+\.sharepoint\.com\/|blob:https?:\/\/)/i.test(a || "");
  function tabell(ark, blaa, aapne) {
    const t = document.createElement("table"), kropp = t.createTBody(); let siste = 2;
    ark.eachRow(r => r.eachCell((c, k) => { if (!ark.getColumn(k).hidden && tekst(c.value, c.numFmt)) siste = Math.max(siste, k); }));
    const kol = []; for (let k = 2; k <= siste; k++) if (!ark.getColumn(k).hidden) kol.push(k);
    const cg = document.createElement("colgroup"); let bredde = 0; for (const k of kol) { const c = document.createElement("col"), b = Math.round((ark.getColumn(k).width || 10) * 7.6); c.style.width = b + "px"; bredde += b; cg.append(c); } t.prepend(cg); t.style.width = bredde + "px";
    for (let r = 2; r <= ark.rowCount; r++) {
      const rad = ark.getRow(r), tr = kropp.insertRow(); let noe = false;
      for (const k of kol) {
        const c = rad.getCell(k); if (c.isMerged && c.master.address !== c.address) continue;
        const td = tr.insertCell(), v = tekst(c.value, c.numFmt), f = c.font || {}, a = c.alignment || {}; if (v) noe = true;
        if (c.isMerged) { let kb = 0, hb = 1; for (const x of kol) if (rad.getCell(x).isMerged && rad.getCell(x).master.address === c.address) kb++; while (ark.getCell(r + hb, k).isMerged && ark.getCell(r + hb, k).master.address === c.address) hb++; td.colSpan = kb || 1; td.rowSpan = hb; }
        const pdf = /^app:(.+)$/.exec((c.value && c.value.hyperlink) || "");
        if (pdf && aapne) { const b = document.createElement("button"); b.type = "button"; b.className = "lenke"; b.textContent = v; b.onclick = () => aapne(decodeURIComponent(pdf[1]), v); td.append(b); }
        else if (c.value && c.value.hyperlink && trygg(c.value.hyperlink)) { const l = document.createElement("a"); l.href = c.value.hyperlink; l.target = "_blank"; l.rel = "noopener"; l.textContent = v; td.append(l); } else td.textContent = v;
        if (typeof c.value === "string" && !a.wrapText && !["right", "center"].includes(a.horizontal)) td.dataset.fri = "1";
        const bak = c.fill && c.fill.type === "pattern" && c.fill.pattern === "solid" ? farge(c.fill.fgColor) : "", st = STATUS[v];
        td.style.background = bak || (st ? st[0] === "#1B4F8F" ? blaa : st[0] : ""); td.style.color = !bak && st ? st[1] : farge(f.color);
        if (f.bold) td.style.fontWeight = "700"; if (f.italic) td.style.fontStyle = "italic"; if (f.size > 14) td.style.fontSize = Math.min(f.size * 1.1, 24) + "px";
        td.style.textAlign = { right: "right", center: "center" }[a.horizontal] || (typeof c.value === "number" ? "right" : "left"); if (c.border && c.border.bottom) td.style.borderBottom = "1px solid #D5DEEA";
      }
      [...tr.cells].forEach((td, i, alle) => { if (td.dataset.fri && (!alle[i + 1] || !alle[i + 1].textContent)) td.style.whiteSpace = "nowrap"; }); // som i Excel: teksten går ut over tomme ruter
      if (!noe) tr.className = "luft";
    }
    return t;
  }
  /* Fyller faner og ark. aapne(id, tekst) åpner PDF-en til et bilag. */
  function vis(bok, faner, plass, blaa, aapne) {
    const velg = i => { plass.replaceChildren(tabell(bok.worksheets[i], blaa, aapne)); plass.scrollTo(0, 0); [...faner.children].forEach((b, n) => b.setAttribute("aria-pressed", n === i)); };
    faner.replaceChildren(...bok.worksheets.map((w, i) => { const b = document.createElement("button"); b.type = "button"; b.className = "btn"; b.textContent = w.name; b.onclick = () => velg(i); return b; })); velg(0);
  }
  return { vis, tekst };
});
