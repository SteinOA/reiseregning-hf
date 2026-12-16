/* Reiseregning – skriver rett inn i en Excel-bok som er åpen hos noen. Microsoft lar ingen bytte ut filen da, men celler kan endres mens flere jobber i den.
   Appen lager boken ferdig som vanlig (bytes), sammenligner med det som står i den åpne boken, og endrer bare det som er forskjellig. Rader settes inn og slettes, så det andre holder på med, flytter seg med.
   Blokken «Legg til person» røres ikke: der kan noen holde på å skrive. Boken blir helt ny igjen neste gang noe skjer mens den er lukket. */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.AapenBok = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";
  const bokstav = n => { let s = ""; for (; n; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; };
  const kolonne = s => [...s].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
  const adr = (r1, k1, r2, k2) => `${bokstav(k1)}${r1}:${bokstav(k2)}${r2}`;
  const json = v => { if (typeof v === "string" && v[0] === "{") try { return JSON.parse(v); } catch { } return null; };

  // Apostrof foran betyr tekst i Excel. Trengs når noe ellers kan bli lest som tall, dato eller formel.
  const tekst = t => /^[a-zæøå][a-zæøå ]*$/i.test(t) && !/^(true|false|sann|usann)$/i.test(t) ? t : "'" + t;
  /* Excel tar ikke imot adresser over 255 tegn i HYPERLINK. Er den for lang, står bare teksten der til boken blir laget på nytt. */
  function lenke(tekst, adresse) {
    if (!/^(https:\/\/[\w.-]+\.sharepoint\.com\/|blob:https?:\/\/)/i.test(adresse || "")) return "'" + tekst; // bare lenker til SharePoint
    let a = adresse; if (a.length > 255) try { a = decodeURI(a); } catch { }
    const q = s => '"' + s.replaceAll('"', '""') + '"'; return a.length > 255 ? "'" + tekst : `=HYPERLINK(${q(a)},${q(tekst)})`;
  }
  const synlig = v => { const m = typeof v === "string" && /^=HYPERLINK\(.*,"((?:[^"]|"")*)"\)$/s.exec(v); return m ? m[1].replaceAll('""', '"') : v; };
  /* Verdien i en celle fra ExcelJS: v = til sammenligning, skriv = til Excel */
  function verdi(c) {
    const v = c.isMerged && c.master !== c ? null : c.value;
    if (v == null || v === "") return { v: "", skriv: "" };
    if (v instanceof Date) { const n = v.getTime() / 864e5 + 25569; return { v: n, skriv: n }; }
    if (typeof v === "object") {
      if (v.formula) return { v: "=" + v.formula, skriv: "=" + v.formula };
      const t = v.text ?? (v.richText || []).map(r => r.text).join(""); return { v: t, skriv: v.hyperlink ? lenke(t, v.hyperlink) : tekst(t) };
    }
    return typeof v === "string" ? { v, skriv: tekst(v) } : { v, skriv: v };
  }
  const lik = (a, b) => {
    b = synlig(b); if (a === b) return true; if (typeof a === "number" && typeof b === "number") return Math.abs(a - b) < 1e-6;
    const x = json(a), y = json(b); if (x && y) { delete x.bok; delete y.bok; return JSON.stringify(x) === JSON.stringify(y); }
    return typeof a === "string" && typeof b === "string" && a[0] === "=" && a.replace(/\s/g, "").toUpperCase() === b.replace(/\s/g, "").toUpperCase();
  };
  /* Hvem raden gjelder, så samme rad kjennes igjen selv om noe i den er endret. */
  const nokkel = rad => {
    for (const v of rad) { const j = json(v); if (j) return j.ny ? "ny" : "j" + (j.sak || j.id || j.aar); }
    const b = String(synlig(rad[2] ?? "")); return /^Sum \d/.test(b) ? b.replace(/\d+/, "") .replace(/(tur|turer|kvittering|kvitteringer)$/, m => m[0]) : b;
  };
  /* Hvilke rader står igjen (lengste felles rekke), og hva må settes inn og slettes. Gir [{ fra, gamle, nye, til }] for hvert hull. */
  function hull(a, b) {
    const L = Array.from({ length: a.length + 1 }, () => new Int32Array(b.length + 1));
    for (let i = a.length - 1; i >= 0; i--) for (let j = b.length - 1; j >= 0; j--) L[i][j] = a[i] === b[j] ? L[i + 1][j + 1] + 1 : Math.max(L[i + 1][j], L[i][j + 1]);
    const ut = []; let i = 0, j = 0, h = null;
    while (i < a.length || j < b.length) {
      if (i < a.length && j < b.length && a[i] === b[j]) { h = null; i++; j++; continue; }
      if (!h) ut.push(h = { fra: i, gamle: 0, til: j, nye: 0 });
      if (j >= b.length || (i < a.length && L[i + 1][j] >= L[i][j + 1])) { h.gamle++; i++; } else { h.nye++; j++; }
    }
    return ut;
  }
  const stil = c => {
    const f = c.font || {}, al = c.alignment || {}, fyll = c.fill && c.fill.type === "pattern" && c.fill.pattern === "solid" ? "#" + c.fill.fgColor.argb.slice(2) : "", r = c.border || {}, kant = k => k && k.style ? { style: "Continuous", weight: k.style === "medium" ? "Medium" : "Thin", color: "#" + (k.color?.argb || "FF000000").slice(2) } : { style: "None" };
    return { fill: fyll, font: { name: f.name || "Calibri", size: f.size || 11, bold: !!f.bold, italic: !!f.italic, underline: f.underline ? "Single" : "None", color: "#" + (f.color?.argb || "FF000000").slice(2) },
      "": { horizontalAlignment: { left: "Left", center: "Center", right: "Right" }[al.horizontal] || "General", verticalAlignment: "Center", wrapText: !!al.wrapText }, protection: { locked: c.protection?.locked !== false }, "borders('EdgeBottom')": kant(r.bottom), "borders('EdgeTop')": kant(r.top) };
  };

  return function aapenBok({ graf, hentExcel, vent = ms => new Promise(ok => setTimeout(ok, ms)) }) {
    /* Sender i rekkefølge, 20 om gangen, som er det Microsoft tar imot. */
    async function kjor(okt, rekke) {
      const svar = [];
      for (let i = 0, forsok = 0; i < rekke.length;) {
        const del = rekke.slice(i, i + 20), r = await graf("POST", "/$batch", { kropp: { requests: del.map(([method, url, body], n) => ({ id: String(n), method, url, ...(n ? { dependsOn: [String(n - 1)] } : {}), headers: { ...(okt ? { "workbook-session-id": okt } : {}), ...(body ? { "Content-Type": "application/json" } : {}) }, ...(body ? { body } : {}) })) } });
        const etter = new Map(r.responses.map(x => [+x.id, x])); let n = 0; while (n < del.length && etter.get(n)?.status < 300) svar.push(etter.get(n++).body);
        i += n; if (n === del.length) { forsok = 0; continue; }
        const f = etter.get(n); if (![409, 429, 500, 502, 503, 504].includes(f?.status) || ++forsok > 4) { const e = new Error("Excel svarte med feil " + f?.status + (f?.body?.error ? " (" + f.body.error.code + ")" : "") + "."); e.status = f?.status; throw e; }
        await vent(1000 * (Number(f.headers?.["Retry-After"]) || forsok));
      }
      return svar;
    }
    const ark = (bok, navn) => bok + "/worksheets('" + encodeURIComponent(navn) + "')", omr = (bok, navn, a) => ark(bok, navn) + "/range(address='" + a + "')";
    const matrise = r => { // rader[rad][kolonne], begge fra 1
      const [, k, rad] = /!\$?([A-Z]+)\$?(\d+)/.exec(r.address), forst = kolonne(k), ut = []; r.formulas.forEach((x, i) => { const R = ut[+rad + i] = []; x.forEach((v, j) => { R[forst + j] = v; }); }); for (let i = 1; i < ut.length; i++) ut[i] ||= []; return ut; };
    const lesArk = async (bok, okt, navn) => { const r = await kjor(okt, navn.map(n => ["GET", ark(bok, n) + "/usedRange?$select=address,formulas"])); return Object.fromEntries(navn.map((n, i) => [n, matrise(r[i])])); };

    /* Åpner boken og leser det som står i den akkurat nå, også det som ikke er lagret ennå. */
    async function aapne(filId, drev) {
      const bok = drev + "/items/" + filId + "/workbook", okt = (await graf("POST", bok + "/createSession", { kropp: { persistChanges: true } })).id;
      const navn = (await kjor(okt, [["GET", bok + "/worksheets?$select=name"]]))[0].value.map(x => x.name), rader = await lesArk(bok, okt, navn);
      // Samme form som ExcelJS, så Oversikt.endringer() kan lese den.
      const somBok = { worksheets: navn.map(n => ({ name: n, eachRow: f => rader[n].forEach((r, nr) => nr && f({ getCell: k => ({ value: synlig(r[k] ?? null) }) }, nr)) })), getWorksheet: n => somBok.worksheets.find(w => w.name === n) };
      return { somBok, skriv: bytes => skriv(bok, okt, navn, rader, bytes), lukk: () => kjor(okt, [["POST", bok + "/closeSession", {}]]).catch(() => {}) };
    }

    async function skriv(bok, okt, navn, lest, bytes) {
      const ExcelJS = await hentExcel(), ny = new ExcelJS.Workbook(); await ny.xlsx.load(bytes);
      if (ny.worksheets.map(w => w.name).join("|") !== navn.join("|")) throw new Error("Arkene i boken er ikke som ventet."); // laget av en eldre utgave: vent til den er lukket
      let endret = 0;
      for (const w of ny.worksheets) {
        const n = w.name, maal = []; for (let r = 1; r <= w.rowCount; r++) { const rad = maal[r] = []; for (let k = 1; k <= w.columnCount; k++) rad[k] = verdi(w.getCell(r, k)); }
        const trim = a => { let l = a.length; while (l > 1 && a[l - 1].every(v => (v?.v ?? v ?? "") === "")) l--; return l; }, B = maal.slice(1, trim(maal)), nye = B.map(r => nokkel(r.map(c => c?.v))), helt = new Set(); // helt: rader som skal ha utseendet også
        const flytting = A => {
          const rekke = []; for (const h of hull(A.slice(1, trim(A)).map(nokkel), nye).reverse()) {
            const par = Math.min(h.gamle, h.nye), fra = h.fra + par + 1; for (let i = 0; i < h.nye; i++) helt.add(h.til + i + 1);
            if (h.gamle > par) rekke.push(["POST", omr(bok, n, `${fra}:${h.fra + h.gamle}`) + "/delete", { shift: "Up" }]);
            if (h.nye > par) rekke.push(["POST", omr(bok, n, `${fra}:${h.fra + h.nye}`) + "/insert", { shift: "Down" }]);
          }
          return rekke; };
        const laas = ["POST", ark(bok, n) + "/protection/unprotect", {}], laasIgjen = ["POST", ark(bok, n) + "/protection/protect", { options: { allowAutoFilter: true, allowFormatColumns: true } }]; let aapent = false;
        try {
          // Arket leses på nytt etter flytting: summene følger med radene, og noen kan ha skrevet imens.
          let der = lest[n]; const paaPlass = () => nye.every((x, i) => helt.has(i + 1) || x === nokkel(der[i + 1] || []));
          for (let i = 0; ; i++) {
            helt.clear(); const rekke = flytting(der); if (!rekke.length) break;
            aapent = true; await kjor(okt, [laas, ...rekke]); der = (await lesArk(bok, okt, [n]))[n]; if (paaPlass()) break; if (i > 1) throw new Error("Radene i boken lot seg ikke ordne.");
          }
          const celler = [];
          B.forEach((rad, i) => { const r = i + 1; if (json(rad[13]?.v)?.ny) return; rad.forEach((c, k) => { if (k < 2) return; const ulik = !lik(c.v, der[r]?.[k] ?? ""); if (ulik || helt.has(r)) celler.push({ r, k, c, pynt: helt.has(r) || typeof c.v === "string" }); }); });
          if (!celler.length) continue;
          endret++; const ut = aapent ? [] : [laas]; aapent = true;
          const r1 = Math.min(...celler.map(x => x.r)), r2 = Math.max(...celler.map(x => x.r)), k1 = Math.min(...celler.map(x => x.k)), k2 = Math.max(...celler.map(x => x.k)), tom = () => Array.from({ length: r2 - r1 + 1 }, () => Array(k2 - k1 + 1).fill(null));
          for (const r of helt) { ut.push(["POST", omr(bok, n, adr(r, 2, r, w.columnCount)) + "/unmerge"]); if (w.getRow(r).height) ut.push(["PATCH", omr(bok, n, `${r}:${r}`) + "/format", { rowHeight: w.getRow(r).height }]); }
          const formulas = tom(), numberFormat = tom(); // null = la stå
          for (const x of celler) { formulas[x.r - r1][x.k - k1] = x.c.skriv; if (helt.has(x.r)) numberFormat[x.r - r1][x.k - k1] = w.getCell(x.r, x.k).numFmt || "General"; }
          if (helt.size) ut.push(["PATCH", omr(bok, n, adr(r1, k1, r2, k2)), { numberFormat }]);
          ut.push(["PATCH", omr(bok, n, adr(r1, k1, r2, k2)), { formulas }]);
          const pynt = celler.filter(x => x.pynt).map(x => ({ ...x, s: stil(w.getCell(x.r, x.k)) }));
          for (const del of ["fill", "font", "", "protection", "borders('EdgeBottom')", "borders('EdgeTop')"]) {
            const l = []; for (const x of pynt) { const s = JSON.stringify(x.s[del]), f = l.at(-1); if (f && f.r === x.r && f.til === x.k - 1 && f.s === s) f.til = x.k; else l.push({ r: x.r, fra: x.k, til: x.k, s, v: x.s[del] }); }
            for (const x of l) { const a = omr(bok, n, adr(x.r, x.fra, x.r, x.til)) + "/format" + (del && "/" + del); ut.push(del !== "fill" ? ["PATCH", a, x.v] : x.v ? ["PATCH", a, { color: x.v }] : ["POST", a + "/clear"]); }
          }
          for (const m of w.model.merges || []) { const [, a, r, b] = /^([A-Z]+)(\d+):([A-Z]+)\d+$/.exec(m); if (helt.has(+r)) ut.push(["POST", omr(bok, n, `${a}${r}:${b}${r}`) + "/merge", { across: false }]); }
          await kjor(okt, ut);
        } finally { if (aapent) await kjor(okt, [laasIgjen]); }
      }
      return endret;
    }
    return { aapne };
  };
});
