/* Reiseregning – hovedoversikten i Excel, for kassereren. Lages på nytt av appen hver gang, så ingen skal skrive i den. */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory(require("./beregning.js"));
  else root.Oversikt = factory(root.Beregning);
})(typeof self !== "undefined" ? self : this, function (B) {
  "use strict";
  // Feltene i arket Personer, i kolonne B og utover. Bare disse kan endres fra Excel, aldri roller eller annet.
  const PERSONFELT = ["navn", "konto", "telefon", "epost", "adresse", "postnr", "sted"];
  // egen = arket til den som har sendt inn: bare egne saker, ingenting å fylle ut
  // kopi = nedlastet eller sendt på e-post: helt låst, for endringer der kommer aldri inn i appen
  // logo = bytes (JPG), aar = året som summeres, oppdatert = tekst, perPerson = fra Samleliste
  async function excel(ExcelJS, lister, { lag, logo, aar, oppdatert, perPerson, folk, avstemming = {}, egen = false, kopi = false, tapt = false, farge = "#1B4F8F" }) {
  const BLAA = "FF" + farge.slice(1).toUpperCase(), LYS = "FFEDF3FB", GRAA = "FF5B6573", STREK = "FFD5DEEA", HVIT = "FFFFFFFF", MORK = "FF1D2733", PETROL = "FF1F7A8C", LILLA = "FF6A4C93", SOL = "FFFFC93C", RUST = "FFB85C1E";
  const lys = c => ({ [BLAA]: LYS, [PETROL]: "FFE6F3F5", [LILLA]: "FFF1ECF7", [RUST]: "FFFBEEE4" })[c];
  const kr = '#,##0.00" kr";-#,##0.00" kr";"–"', km = '#,##0.0;-#,##0.0;"–"', dato = "dd.mm.yyyy", FONT = "Calibri";
  const d = s => s ? new Date(s + "T00:00:00Z") : null, o = v => (v || 0) / 100, fyll = c => ({ type: "pattern", pattern: "solid", fgColor: { argb: c } });
  const strek = { style: "thin", color: { argb: STREK } };
  const bok = new ExcelJS.Workbook(); bok.creator = "Reiseregning";
  const alle = [...lister].sort((a, b) => b.innsendt.localeCompare(a.innsendt) || (b.klokken || "").localeCompare(a.klokken || "")), iAar = alle.filter(l => B.aar(l) === String(aar));
  const venter = alle.filter(l => !l.utbetalt && l.sum.sum), sum = (r, f) => r.reduce((s, x) => s + f(x), 0);

  function side(ark, tittel, bredder, liggende) {
    ark.views = [{ showGridLines: false }];
    ark.pageSetup = { paperSize: 9, orientation: liggende ? "landscape" : "portrait", fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: .4, right: .4, top: .5, bottom: .6, header: .2, footer: .3 } };
    ark.headerFooter = { oddFooter: "&L" + lag + " – " + tittel + "&RSide &P av &N" };
    ark.columns = [2, ...bredder].map((b, i) => ({ width: i ? Math.round(b * 1.12) : b }));
  }
  const sett = (ark, adr, v, f = {}, fmt) => { const c = ark.getCell(adr); c.value = v; c.font = { name: FONT, size: 13, color: { argb: MORK }, ...f }; if (fmt) c.numFmt = fmt; c.alignment = { vertical: "middle" }; return c; };
  const bokstav = n => bok.worksheets[0].getColumn(n).letter;

  // kol: [overskrift, format, "hoyre"|"midt"|undefined, summeres]. Gir første ledige rad etter tabellen.
  function tabell(ark, rad, kol, rader, { tom, filter, enlinje, farge = BLAA } = {}) {
    ark.getRow(rad).height = 32;
    kol.forEach(([t, , j], i) => { const c = ark.getCell(rad, i + 2); c.value = t; c.font = { name: FONT, size: 13, bold: true, color: { argb: HVIT } }; c.fill = fyll(farge); c.alignment = { vertical: "middle", horizontal: { hoyre: "right", midt: "center" }[j] || "left", wrapText: true, indent: j === "midt" ? 0 : 1 }; });
    if (!rader.length) { ark.mergeCells(rad + 1, 2, rad + 1, kol.length + 1); const c = ark.getCell(rad + 1, 2); c.value = tom; c.font = { name: FONT, size: 13, italic: true, color: { argb: GRAA } }; c.alignment = { indent: 1, vertical: "middle" }; ark.getRow(rad + 1).height = 30; return rad + 2; }
    rader.forEach((r, n) => {
      const R = ark.getRow(rad + 1 + n);
      // Excel øker ikke radhøyden selv i en ferdig fil, så lange tekster må regnes ut her.
      R.height = 10 + 18 * Math.max(1, ...r.map((v, i) => typeof v === "string" && !kol[i][2] && !enlinje ? Math.ceil(v.length / (ark.getColumn(i + 2).width - 2)) : 1));
      r.forEach((v, i) => {
        const c = R.getCell(i + 2), [, fmt, j] = kol[i]; c.value = v; if (fmt) c.numFmt = fmt;
        c.font = { name: FONT, size: 13, color: { argb: MORK } }; c.alignment = { vertical: "middle", horizontal: { hoyre: "right", midt: "center" }[j] || "left", indent: j === "midt" ? 0 : 1, wrapText: !j };
        c.border = { bottom: strek }; if (n % 2) c.fill = fyll(lys(farge));
        if (v && v.hyperlink) c.font = { name: FONT, size: 13, underline: true, color: { argb: BLAA } };
        if (v === "Til utbetaling") { c.fill = fyll(SOL); c.font = { name: FONT, size: 13, bold: true, color: { argb: MORK } }; }
        if (v === "Utbetalt") { c.fill = fyll(BLAA); c.font = { name: FONT, size: 13, bold: true, color: { argb: HVIT } }; }
        if (v === "Bare kvittering") c.font = { name: FONT, size: 13, color: { argb: GRAA } };
      });
    });
    const s = rad + 1 + rader.length; ark.getRow(s).height = 32;
    kol.forEach(([, fmt, j, med], i) => {
      const c = ark.getCell(s, i + 2), b = bokstav(i + 2);
      if (!i) c.value = "Sum"; else if (med) c.value = { formula: `SUBTOTAL(109,${b}${rad + 1}:${b}${s - 1})`, result: sum(rader, r => r[i] || 0) };
      if (fmt) c.numFmt = fmt; c.font = { name: FONT, size: 13, bold: true, color: { argb: farge } }; c.fill = fyll(lys(farge)); c.border = { top: { style: "medium", color: { argb: farge } } }; c.alignment = { vertical: "middle", horizontal: { hoyre: "right", midt: "center" }[j] || "left", indent: j === "midt" ? 0 : 1 };
    });
    if (filter) ark.autoFilter = { from: { row: rad, column: 2 }, to: { row: s - 1, column: kol.length + 1 } };
    return s + 1;
  }

  const baand = (ark, t, farge, size = 22) => { const n = ark.columns.length; ark.mergeCells(2, 2, 2, n); const c = ark.getCell(2, 2); c.value = t; c.fill = fyll(farge); c.font = { name: FONT, size, bold: true, color: { argb: HVIT } }; c.alignment = { vertical: "middle", indent: 1 }; };
  const hake = k => k ? "✓ " + B.visDato(k.dato) : "";
  // Adressen står i en fil i mappen som andre kan endre. Bare lenker til SharePoint blir lenker i boken.
  const lenke = (t, nr) => t.pdf && /^(https:\/\/[\w.-]+\.sharepoint\.com\/|blob:https?:\/\/)/i.test(t.pdf.adresse || "") ? { text: nr, hyperlink: t.pdf.adresse } : nr;

  /* 1 – det kassereren trenger først */
  const a = bok.addWorksheet("Oversikt", { properties: { tabColor: { argb: BLAA } } }); side(a, "Oversikt", [17, 17, 17, 17, 17, 17], false);
  const logoId = bok.addImage({ buffer: logo, extension: "jpeg" }); a.addImage(logoId, { tl: { col: 1, row: 0.3 }, ext: { width: 340, height: 72 } });
  a.getRow(1).height = 64; a.getRow(2).height = 46;
  baand(a, egen && folk[0] ? folk[0].navn + " – reiseregninger " + aar : "Reiseregninger og kvitteringer " + aar, BLAA, egen ? 20 : 24);
  sett(a, "B3", `Ikke skriv her. Alt på dette arket kommer fra appen. Oppdatert ${oppdatert}.`, { size: 11, color: { argb: GRAA } });
  const kort = [[egen ? "Du får utbetalt" : "Å betale nå", o(sum(venter, l => l.sum.sum)), kr, SOL, MORK], ["Utbetalt i " + aar, o(sum(alle.filter(l => (l.utbetalt || "").startsWith(String(aar))), l => l.sum.sum)), kr, BLAA, HVIT], ["Utbetales ikke", o(sum(iAar, l => l.sum.forening || 0)), kr, PETROL, HVIT]];
  const visKort = (a, kort) => { a.getRow(5).height = 32; a.getRow(6).height = 52; kort.forEach(([t, v, f, bg, fg], i) => { const k = 2 + i * 2;
    for (const r of [5, 6]) { a.mergeCells(r, k, r, k + 1); const c = a.getCell(r, k); c.value = r === 5 ? t : v; c.fill = fyll(bg); c.numFmt = r === 6 ? f : "@"; c.font = { name: FONT, size: r === 5 ? 14 : 26, bold: r === 6, color: { argb: fg } }; c.alignment = { horizontal: "center", vertical: "middle" };
      c.border = { left: { style: "thick", color: { argb: HVIT } }, right: { style: "thick", color: { argb: HVIT } } }; } }); };
  visKort(a, kort); const foerAar = [...new Set(venter.map(B.aar))].filter(x => x < String(aar)).sort(); // ubetalt fra tidligere år
  const bred = (rad, rader, kol, tom, farge) => { // tabell der navnet går over to kolonner
    const slutt = tabell(a, rad, [kol[0], [""], ...kol.slice(1)], rader.map(r => [r[0], "", ...r.slice(1)]), { tom, enlinje: true, farge });
    for (let r = rad; r < slutt; r++) if (rader.length || r === rad) a.mergeCells(r, 2, r, 3); return slutt; };
  sett(a, "B8", (egen ? "Dette venter på utbetaling" : "Dette skal betales") + (foerAar.length ? " – også fra " + foerAar.join(" og ") : ""), { size: 18, bold: true, color: { argb: BLAA } }); a.getRow(8).height = 28;
  let r = bred(9, perPerson(venter).map(p => [p.navn, p.konto, p.antall, p.km10 / 10, o(p.sum)]), [["Navn"], ["Kontonummer", "@", "midt"], ["Antall innsendt", "0", "midt", 1], ["Km", km, "hoyre", 1], ["Å betale", kr, "hoyre", 1]], "Ingenting venter på utbetaling.");
  sett(a, "B" + (r + 1), "Hva pengene går til i " + aar, { size: 18, bold: true, color: { argb: PETROL } }); a.getRow(r + 1).height = 28;
  const post = [["Kjøring", "kjoring"], ["Passasjertillegg", "passasjer"], ["Bompenger", "bom"], ["Parkering", "parkering"], ["Mat på turene", "mat"], ["Overnatting", "overnatting"], ["Annet på turene", "annet"], ["Utlegg som betales tilbake", "utlegg"], ...(tapt ? [["Tapt arbeidsfortjeneste", "tapt"]] : [])];
  const del = (f, n) => o(sum(iAar.filter(f), l => l.sum[n] || 0));
  r = bred(r + 2, post.map(([t, n]) => [t, "", del(l => !l.utbetalt, n), del(l => l.utbetalt, n), del(() => true, n)]), [["Type"], [""], ["Venter", kr, "hoyre", 1], ["Utbetalt", kr, "hoyre", 1], ["Til sammen", kr, "hoyre", 1]], "", PETROL);
  a.pageSetup.printArea = "A1:G" + r;

  const hode = (ark, t, u, farge = BLAA, frys = true) => { ark.properties.tabColor = { argb: farge }; ark.addImage(logoId, { tl: { col: 1, row: 0.1 }, ext: { width: 236, height: 50 } }); ark.getRow(1).height = 44; ark.getRow(2).height = 42; baand(ark, t, farge); sett(ark, "B3", u, { size: 11, color: { argb: GRAA } }); if (frys) { ark.views = [{ state: "frozen", ySplit: 5, showGridLines: false }]; ark.pageSetup.printTitlesRow = "5:5"; } };
  const under = (ark, rad, t, farge = BLAA) => { sett(ark, "B" + rad, t, { size: 18, bold: true, color: { argb: farge } }); ark.getRow(rad).height = 28; return rad + 1; };
  const MND = ["Januar", "Februar", "Mars", "April", "Mai", "Juni", "Juli", "August", "September", "Oktober", "November", "Desember"], mnd = l => l.innsendt.slice(0, 4) > B.aar(l) ? 11 : +l.innsendt.slice(5, 7) - 1; // sendt inn etter nyttår: desember
  // Beløp som kassereren har rettet: det gamle beløpet og grunnen står ved formålet.
  const rettet = (l, t) => (l.rettelser || []).filter(r => r.sak === t.id).map(r => `. Beløpet er rettet fra ${B.visKr(B.ore(r.fra))} til ${B.visKr(B.ore(r.til))} av ${r.av} ${B.visDato(r.dato)}: ${r.grunn}`).join("")
    + (B.avvist(l, t) ? `. IKKE GODKJENT av ${B.avvist(l, t).av} ${B.visDato(B.avvist(l, t).dato)}: ${B.avvist(l, t).grunn}` : "");
  const hos = new Map(folk.flatMap((f, n) => f.lister.map(l => [l.id ?? l, n]))), hvem = l => hos.get(l.id ?? l);
  const personer = folk.map((f, n) => ({ ...f, n }));

  /* Personene: det eneste arket man skriver i. De gule feltene leses av endringer() under neste gang appen lager boken, så de kommer med overalt.
     Den skjulte kolonnen M husker hvem raden gjelder og hva appen skrev, så bare det som er endret, hentes inn. */
  const pe = bok.addWorksheet("Personer"); side(pe, "Personer", [28, 18, 16, 34, 28, 15, 18, 11, 17, 19, 16, 4], true); hode(pe, "Personer " + aar, "Skriv bare i de gule feltene. Åpne Kasserer i appen etterpå, så fylles alle de andre arkene ut.", PETROL);
  pe.getColumn(13).hidden = true; pe.pageSetup.printArea = null;
  const apent = (rad, p) => { const verdi = {}; PERSONFELT.forEach((f, i) => {
    const c = pe.getCell(rad, i + 2); verdi[f] = c.value || ""; if (f !== "navn" && f !== "epost" && (p.egen || p.lister.length) && verdi[f]) return; // har sendt inn selv: retter det selv i appen
    c.protection = { locked: false }; c.fill = fyll(f === "konto" && p.konto && B.kontofeil(p.konto) ? "FFFFC9C2" : "FFFFF3C4"); c.numFmt = "@"; c.border = { bottom: strek, left: strek, right: strek }; });
    pe.getCell(rad, 13).value = JSON.stringify({ id: p.id, ny: p.ny, verdi }); pe.getCell(rad, 13).font = { size: 8, color: { argb: HVIT } }; };
  let pr = tabell(pe, 5, [["Navn"], ["Kontonummer", "@", "midt"], ["Telefon", "@", "midt"], ["E-post"], ["Adresse"], ["Postnummer", "@", "midt"], ["Sted"], ["Km", km, "hoyre", 1], ["Å betale", kr, "hoyre", 1], ["Utbetalt i " + aar, kr, "hoyre", 1], ["Sist utbetalt", dato, "midt"]],
    personer.map(p => { const bet = p.lister.filter(l => l.utbetalt && l.sum.sum); return [p.navn, p.konto || "", p.telefon || "", p.epost || "", p.adresse || "", ...B.postdeler(p.poststed), sum(p.lister.filter(l => B.aar(l) === String(aar)), l => l.sum.km10) / 10, o(sum(p.lister.filter(l => !l.utbetalt), l => l.sum.sum)), o(sum(bet.filter(l => l.utbetalt.startsWith(String(aar))), l => l.sum.sum)), d(bet.map(l => l.utbetalt).sort().at(-1))]; }), { tom: "Ingen personer ennå.", farge: PETROL });
  personer.forEach((p, i) => { if (p.id) apent(6 + i, p); });
  if (!kopi) {
  pr++; sett(pe, "B" + pr, "Legg til person", { size: 18, bold: true, color: { argb: RUST } }); pe.getRow(pr).height = 28; pr++;
  pe.getRow(pr).height = 32; ["Navn", "Kontonummer", "Telefon", "E-post", "Adresse", "Postnummer", "Sted"].forEach((t, i) => { const c = pe.getCell(pr, i + 2); c.value = t; c.fill = fyll(RUST); c.font = { name: FONT, size: 13, bold: true, color: { argb: HVIT } }; c.alignment = { vertical: "middle", wrapText: true, horizontal: [1, 2, 5].includes(i) ? "center" : "left", indent: [1, 2, 5].includes(i) ? 0 : 1 }; });
  for (let i = 0; i < 4; i++) { pr++; pe.getRow(pr).height = 30; apent(pr, { id: crypto.randomUUID(), ny: true, lister: [] }); for (let k = 2; k < 9; k++) { pe.getCell(pr, k).font = { name: FONT, size: 13, color: { argb: MORK } }; pe.getCell(pr, k).alignment = { vertical: "middle", horizontal: [3, 4, 7].includes(k) ? "center" : "left", indent: [3, 4, 7].includes(k) ? 0 : 1 }; } }
  }

  /* 2 – måned for måned */
  const m = bok.addWorksheet("Måned for måned"); side(m, "Måned for måned", [29, ...Array(12).fill(13), 15], true); hode(m, "Måned for måned " + aar, "Ikke skriv her. Alt kommer fra appen. Måneden er den da regningen ble sendt inn. Kvitteringer fra i fjor som ikke skal utbetales, står i desember.", PETROL, false);
  const maaned = (navn, f) => [navn, ...MND.map((_, i) => o(sum(iAar.filter(l => mnd(l) === i), f))), o(sum(iAar, f))], mKol = [[""], ...MND.map(t => [t.slice(0, 3), kr, "hoyre", 1]), ["Hele året", kr, "hoyre", 1]];
  let q = tabell(m, under(m, 5, "Hvem"), [["Navn"], ...mKol.slice(1)], personer.map(({ n, navn }) => maaned(navn, l => hvem(l) === n ? l.sum.sum : 0)), { tom: "Ingen personer ennå." });
  q = tabell(m, under(m, q + 1, "Hva", PETROL), [["Type"], ...mKol.slice(1)], post.map(([t, n]) => maaned(t, l => l.sum[n] || 0)), { enlinje: true, farge: PETROL });
  tabell(m, under(m, q + 1, "Er det betalt?", RUST), [["Status"], ...mKol.slice(1)], [maaned("Utbetalt", l => l.utbetalt ? l.sum.sum : 0), maaned("Venter", l => l.utbetalt ? 0 : l.sum.sum)], { enlinje: true, farge: RUST });

  /* Per person: hver tur med sin egen sum, og summen av dem. Én blokk for hver person, ikke ett ark. */
  const ppNavn = egen ? "Turer og kvitteringer" : "Per person", pp = bok.addWorksheet(ppNavn); side(pp, ppNavn, [17, 14, 17, 32, 38, 12, 18, 17, 17], true); hode(pp, ppNavn + " " + aar, egen ? "Ikke skriv her. Hver tur og hver kvittering med sin egen sum." : "Skriv bare i de gule feltene. Velg Status på den første linjen i en innsending, så følger resten. Velg Kontrollert på hver linje. En hake som er hentet inn, kan bare fjernes i appen. Åpne Kasserer i appen etterpå, så endres det overalt.", BLAA, false);
  pp.getColumn(11).width = 4; pp.getColumn(11).hidden = true; const bokId = crypto.randomUUID(), forste = new Map(); // innsending → raden der status velges
  const NB = 10; let y = 5; const FARGER = [BLAA, PETROL, LILLA, RUST];
  personer.forEach(({ n, navn, konto, telefon, epost, adresse, poststed }, pi) => {
    const egne = alle.filter(l => B.iBok(l, aar) && hvem(l) === n).flatMap(l => B.saker(l.turer).map((t, i) => ({ l, t, nr: B.bilag(l, i), b: B.beregnSak(l, t) }))).sort((p, q) => p.t.avreise.localeCompare(q.t.avreise));
    const farge = FARGER[pi % FARGER.length], total = o(sum(egne, x => x.b.sum)), celle = (k, v, f = {}, fmt, hor) => { const c = pp.getCell(y, k); c.value = v; c.font = { name: FONT, size: 13, color: { argb: MORK }, ...f }; if (fmt) c.numFmt = fmt; c.alignment = { vertical: "middle", horizontal: hor || "left", indent: hor === "center" ? 0 : 1, wrapText: k === 5 || k === 6 }; return c; };
    const rad = (hoyde, bg) => { pp.getRow(y).height = hoyde; if (bg) for (let k = 2; k <= NB; k++) pp.getCell(y, k).fill = fyll(bg); };
    rad(40, farge); celle(2, navn + (konto ? "   ·   konto " + konto : ""), { size: 18, bold: true, color: { argb: HVIT } }); pp.mergeCells(y, 2, y, 6); pp.mergeCells(y, 7, y, NB); celle(7, total, { size: 18, bold: true, color: { argb: HVIT } }, '"Til sammen "#,##0.00" kr"', "right"); y++;
    rad(28, lys(farge)); celle(2, [telefon && "Telefon " + telefon, epost && "E-post " + epost, [adresse, poststed].filter(Boolean).join(", ")].filter(Boolean).join("   ·   ") || "Telefon og e-post mangler", { color: { argb: farge } }); pp.mergeCells(y, 2, y, NB); y++;
    if (!egne.length) { rad(30); celle(2, "Ingen turer eller kvitteringer i " + aar + ".", { italic: true, color: { argb: GRAA } }); y++; }
    for (const [en, flere, f] of [["Tur", "turer", x => !B.erUtlegg(x.t)], ["Kvittering", "kvitteringer", x => B.erUtlegg(x.t) && !B.erTapt(x.t)], ["Krav", "krav", x => B.erTapt(x.t)]]) {
      const del = egne.filter(f); if (!del.length) continue; const fra = y + 1;
      rad(28, lys(farge)); [en === "Tur" ? "Kjøring" : en === "Krav" ? "Tapt arbeid" : "Kvitteringer", "Dato", "Bilag", "Hva", en === "Tur" ? "Rute" : "Formål", en === "Tur" ? "Km" : "", "Sum", "Status", "Kontrollert"].forEach((t, k) => celle(k + 2, t, { bold: true, color: { argb: farge } }, null, k === 5 || k === 6 ? "right" : k >= 7 ? "center" : "left")); y++;
      del.forEach(({ l, t, nr, b }, i) => {
        const rute = B.erUtlegg(t) ? t.formal + rettet(l, t) + (l.mottaker ? ". Utbetales til " + l.mottaker.navn + ", konto " + l.mottaker.konto : "") : `${t.fra} – ${t.til}${t.turRetur ? " – " + t.fra : ""}${rettet(l, t)}${l.mottaker ? ". Utbetales til " + l.mottaker.navn + ", konto " + l.mottaker.konto : ""}`, st = B.sakStatus(l, t, b), fast = st === "Bare kvittering" || st === "Ikke godkjent";
        rad(10 + 18 * Math.max(1, Math.ceil(t.arrangement.length / 33), Math.ceil(rute.length / 39)));
        celle(2, `${en} ${i + 1}`, { bold: true }); celle(3, d(t.avreise), {}, dato); const c = celle(4, lenke(t, nr)); if (c.value && c.value.hyperlink) c.font = { name: FONT, size: 13, underline: true, color: { argb: BLAA } };
        celle(5, t.arrangement); celle(6, rute); celle(7, B.erUtlegg(t) ? "" : b.km10 / 10, {}, km, "right"); celle(8, o(b.sum), { bold: true }, kr, "right");
        const s = celle(9, st, { bold: st !== "Bare kvittering", color: { argb: st === "Ikke godkjent" ? "FFB3122B" : st === "Bare kvittering" ? GRAA : MORK } }, null, "center");
        if (egen && !fast) { s.fill = fyll(st === "Utbetalt" ? BLAA : SOL); if (st === "Utbetalt") s.font = { ...s.font, color: { argb: HVIT } }; }
        else if (!fast && l.id) { // kan velges i Excel; fargen følger valget med én gang
          if (forste.has(l.id)) s.value = { formula: "$I$" + forste.get(l.id), result: st }; // følger den første linjen med en gang
          else { forste.set(l.id, y); s.protection = { locked: false }; }
        }
        const kt = (l.kontroll || {})[t.id], h = celle(10, hake(kt), { bold: true, color: { argb: BLAA } }, null, "center");
        if (l.id && !egen) {
          if (!kt) { h.protection = { locked: false }; h.fill = fyll("FFFFF3C4"); }
          const g = pp.getCell(y, 11); g.value = JSON.stringify({ liste: l.id, sak: t.id, kt: !!kt, dato: l.utbetalt || "", bok: bokId }); g.font = { size: 8, color: { argb: HVIT } };
        }
        for (let k = 2; k <= NB; k++) pp.getCell(y, k).border = { bottom: strek }; y++;
      });
      rad(28); celle(2, `Sum ${del.length} ${del.length === 1 ? en.toLowerCase() : flere}`, { bold: true, color: { argb: farge } });
      if (en === "Tur") celle(7, { formula: `SUM(G${fra}:G${y - 1})`, result: sum(del, x => x.b.km10) / 10 }, { bold: true, color: { argb: farge } }, km, "right");
      celle(8, { formula: `SUM(H${fra}:H${y - 1})`, result: o(sum(del, x => x.b.sum)) }, { bold: true, color: { argb: farge } }, kr, "right"); for (let k = 2; k <= NB; k++) pp.getCell(y, k).border = { top: { style: "medium", color: { argb: farge } } }; y++;
    }
    pp.getRow(y).height = 22; y++;
  });
  // Nedtrekk og farger gjelder hele kolonnen, så de også virker på rader som settes inn mens boken er åpen.
  if (!egen) {
    pp.dataValidations.add("I5:I3000", { type: "list", allowBlank: true, formulae: ['"Til utbetaling,Utbetalt"'], showInputMessage: true, promptTitle: "Er det betalt?", prompt: "Trykk på pilen på den første linjen i innsendingen, og velg Utbetalt eller Til utbetaling.", showErrorMessage: true, errorTitle: "Status", error: "Velg Til utbetaling eller Utbetalt." });
    pp.dataValidations.add("J5:J3000", { type: "list", allowBlank: true, formulae: ['"✓"'], showInputMessage: true, promptTitle: "Er bilaget kontrollert?", prompt: "Trykk på pilen og velg ✓. Haken kan bare fjernes i appen etterpå.", showErrorMessage: true, errorTitle: "Kontrollert", error: "Velg ✓ fra listen." });
    pp.addConditionalFormatting({ ref: "I5:I3000", rules: [["Utbetalt", BLAA, HVIT], ["Til utbetaling", SOL, MORK]].map(([t, bg, fg], k) => ({ type: "expression", priority: k + 1, formulae: [`$I5="${t}"`], style: { font: { color: { argb: fg } }, fill: { type: "pattern", pattern: "solid", bgColor: { argb: bg } } } })) });
  }
  if (y === 5) sett(pp, "B5", "Ingen har sendt inn ennå.", { italic: true, color: { argb: GRAA } });

  /* 3 – utbetalingene slik de står i banken: én linje per dato og person */
  const betalt = lister => { const g = new Map(); for (const l of lister.filter(l => l.utbetalt && l.sum.sum)) { const k = l.utbetalt + "|" + B.mottaker(l).navn + "|" + B.mottaker(l).konto; if (!g.has(k)) g.set(k, { l, nr: [], sum: 0 }); const x = g.get(k); x.nr.push(l); x.sum += l.sum.sum; } return [...g.values()].sort((x, y) => y.l.utbetalt.localeCompare(x.l.utbetalt)); };
  const ut = bok.addWorksheet("Utbetalinger"); side(ut, "Utbetalinger", [16, 26, 18, 24, 18], false); hode(ut, "Utbetalinger", "Ikke skriv her. Alt kommer fra appen. Nyeste øverst. Én linje per person og dato, så den er lett å finne igjen i banken.", RUST);
  tabell(ut, 5, [["Utbetalt", dato], ["Navn"], ["Kontonummer", "@", "midt"], ["Bilag"], ["Beløp", kr, "hoyre", 1]], betalt(alle).map(x => [d(x.l.utbetalt), B.mottaker(x.l).navn, B.mottaker(x.l).konto, B.bilagene(...x.nr), o(x.sum)]), { tom: "Ingenting er utbetalt ennå.", filter: true, farge: RUST });

  // Går pengene til et annet kontonummer, står det ved navnet, så kassereren ikke betaler til feil person.
  const hvemNavn = l => l.person.navn + (l.mottaker ? " (utbetales til " + l.mottaker.navn + ")" : "");
  /* 2 – alt som er sendt inn, nyeste først */
  const i = bok.addWorksheet("Innsendt"); side(i, "Innsendt", [22, 14, 11, 26, 13, 14, 18, 20, 18, 15, 14], true); hode(i, "Alt som er sendt inn", "Ikke skriv her. Alt kommer fra appen. Nyeste øverst. Bruk pilene i den blå raden til å velge for eksempel bare én person.");
  tabell(i, 5, [["Bilag"], ["Sendt", dato], ["Klokken", null, "midt"], ["Navn"], ["Kjøringer", "0", "midt", 1], [tapt ? "Kvitteringer og krav" : "Kvitteringer", "0", "midt", 1], ["Å betale", kr, "hoyre", 1], ["Utbetales ikke", kr, "hoyre", 1], ["Status", null, "midt"], ["Utbetalt", dato, "midt"], ["Dokument", null, "midt"]],
    alle.map(l => [B.bilagene(l), d(l.innsendt), l.klokken || "", hvemNavn(l), l.turer.filter(t => !B.erUtlegg(t)).length, l.turer.filter(B.erUtlegg).length, o(l.sum.sum), o(l.sum.forening), B.status(l), d(l.utbetalt), l.pdf && l.pdf.adresse ? { text: "Åpne PDF", hyperlink: l.pdf.adresse } : ""]), { tom: "Ingen har sendt inn ennå.", filter: true });

  /* 3 og 4 – hver kjøring og hver kvittering for seg, så ingen kolonner står tomme */
  const linjer = alle.flatMap(l => B.saker(l.turer).map((t, n) => ({ l, t, nr: lenke(t, B.bilag(l, n)), senere: (l.tillegg || []).filter(x => x.sak === t.id).map(x => x.nr).join(", "), b: B.beregnSak(l, t) }))).sort((x, y) => y.t.avreise.localeCompare(x.t.avreise)), status = (l, b, t) => B.sakStatus(l, t, b);
  const k = bok.addWorksheet("Kjøringer"); side(k, "Kjøringer", [14, 13, 22, 26, 26, 34, 10, 26, 17, 18, 17, 20], true); hode(k, "Alle kjøringer", "Ikke skriv her. Alt kommer fra appen. Sist kjørt øverst.", BLAA);
  tabell(k, 5, [["Bilag"], ["Dato", dato], ["Navn"], ["Arrangement"], ["Formål"], ["Rute"], ["Km", km, "hoyre", 1], ["Passasjerer"], ["Å betale", kr, "hoyre", 1], ["Status", null, "midt"], ["Kontrollert", null, "midt"], ["Lagt til senere"]],
    linjer.filter(x => !B.erUtlegg(x.t)).map(({ l, t, b, nr, senere }) => [nr, d(t.avreise), hvemNavn(l), t.arrangement, t.formal + rettet(l, t), `${t.fra} – ${t.til}${t.turRetur ? " – " + t.fra : ""}`, b.km10 / 10, t.passasjerer.map(p => p.navn).join(", "), o(b.sum), status(l, b, t), hake((l.kontroll || {})[t.id]), senere]), { tom: "Ingen kjøringer ennå.", filter: true });
  const u = bok.addWorksheet("Kvitteringer"); side(u, "Kvitteringer", [14, 13, 24, 32, 32, 22, 17, 20, 18, 17, 20], true); hode(u, "Alle kvitteringer", "Ikke skriv her. Alt kommer fra appen. Nyeste øverst. Er foreningens bankkort brukt, eller pengene allerede gitt, skal det ikke betales ut.", LILLA);
  tabell(u, 5, [["Bilag"], ["Dato", dato], ["Navn"], ["Hva"], ["Formål"], ["Betalt med"], ["Å betale", kr, "hoyre", 1], ["Utbetales ikke", kr, "hoyre", 1], ["Status", null, "midt"], ["Kontrollert", null, "midt"], ["Lagt til senere"]],
    linjer.filter(x => B.erUtlegg(x.t) && !B.erTapt(x.t)).map(({ l, t, b, nr, senere }) => [nr, d(t.avreise), hvemNavn(l), t.arrangement, t.formal + rettet(l, t), B.betaltMed(t), o(b.sum), o(b.forening), status(l, b, t), hake((l.kontroll || {})[t.id]), senere]), { tom: "Ingen kvitteringer ennå.", filter: true, farge: LILLA });

  if (tapt) {
    const ta = bok.addWorksheet("Tapt arbeidsfortjeneste"); side(ta, "Tapt arbeidsfortjeneste", [14, 13, 24, 30, 30, 11, 16, 17, 18, 17, 20], true); hode(ta, "Tapt arbeidsfortjeneste", "Nyeste øverst. Står for seg selv, så kassereren kan vurdere om det skal behandles som lønn.", RUST);
    tabell(ta, 5, [["Bilag"], ["Dato", dato], ["Navn"], ["Hva"], ["Formål"], ["Timer", "0.##", "hoyre", 1], ["Per time", kr, "hoyre"], ["Å betale", kr, "hoyre", 1], ["Status", null, "midt"], ["Kontrollert", null, "midt"], ["Lagt til senere"]],
      linjer.filter(x => B.erTapt(x.t)).map(({ l, t, b, nr, senere }) => [nr, d(t.avreise), hvemNavn(l), t.arrangement, t.formal + rettet(l, t), B.timer(t.timer) / 100, o(B.ore(t.timelonn)), o(b.sum), status(l, b, t), hake((l.kontroll || {})[t.id]), senere]), { tom: "Ingen krav ennå.", filter: true, farge: RUST });
  }

  /* Sist: året samlet, til avstemming. Kassereren har én bok for hvert år; den som sender inn, har ett ark for hvert år i sitt eget. Inngående + sendt inn − utbetalt skal bli det som faktisk står ubetalt, regnet ut hver for seg. */
  const aarene = !egen ? [String(aar)] : [...new Set([String(aar), ...alle.flatMap(l => [B.aar(l), (l.utbetalt || "").slice(0, 4)])])].filter(Boolean).sort().reverse();
  for (const ar of aarene) {
    const w = bok.addWorksheet("År " + ar); side(w, "År " + ar, [34, 12, 16, 16, 18, 18, 14, 18, 18, 18, 18], true); hode(w, "År " + ar, egen ? "Ikke skriv her. Alt for året samlet." : "Skriv bare i det gule feltet. Alt for året samlet, til avstemming. I det gule feltet skriver du summen som er betalt ut fra banken.", BLAA, false);
    w.getColumn(13).width = 4; w.getColumn(13).hidden = true;
    const inn = alle.filter(l => B.aar(l) === ar), bet = alle.filter(l => (l.utbetalt || "").startsWith(ar)), kr_ = r => o(sum(r, l => l.sum.sum)), start = ar + "-01-01", slutt = ar + "-12-31";
    const foer = alle.filter(l => B.aar(l) < ar && (!l.utbetalt || l.utbetalt >= start)), rest = alle.filter(l => B.aar(l) <= ar && (!l.utbetalt || l.utbetalt > slutt));
    let z = 4;
    if (!egen) {
    z = under(w, 5, "Avstemming");
    const linje = (t, v, f = {}) => { w.getRow(z).height = 30; w.mergeCells(z, 2, z, 4); w.mergeCells(z, 5, z, 6); for (const k of [2, 5]) { const c = w.getCell(z, k); c.value = k === 2 ? t : v; c.font = { name: FONT, size: 13, bold: !!f.fet, color: { argb: f.farge || MORK } }; c.alignment = { vertical: "middle", horizontal: k === 2 ? "left" : "right", indent: 1 }; if (k === 5) c.numFmt = '#,##0.00" kr";-#,##0.00" kr";0.00" kr"'; } for (let k = 2; k < 7; k++) { const c = w.getCell(z, k); c.border = { bottom: strek }; if (f.bg) c.fill = fyll(f.bg); } return "E" + z++; };
    const a1 = linje("Ubetalt fra før 1. januar", kr_(foer)), a2 = linje("+ Sendt inn i " + ar, kr_(inn)), a3 = linje("− Utbetalt i " + ar, kr_(bet));
    const a4 = linje("= Skal stå ubetalt 31. desember", { formula: `${a1}+${a2}-${a3}`, result: o(sum(foer, l => l.sum.sum) + sum(inn, l => l.sum.sum) - sum(bet, l => l.sum.sum)) }, { fet: true, bg: LYS, farge: BLAA }), a5 = linje("Ubetalt i følge listene", kr_(rest));
    const stemmer = (x, y, ok) => ({ formula: `IF(ROUND(${x}-${y},2)=0,"Stemmer","Stemmer ikke")`, result: ok ? "Stemmer" : "Stemmer ikke" }), regel = adr => w.addConditionalFormatting({ ref: adr, rules: [["Stemmer", "FFCFE0F5"], ["Stemmer ikke", "FFFFC9C2"]].map(([t, bg], k) => ({ type: "expression", priority: k + 1, formulae: [`$${adr.replace(/(\d)/, "$$$1")}="${t}"`], style: { fill: { type: "pattern", pattern: "solid", bgColor: { argb: bg } } } })) });
    regel(linje("Kontroll av listene", stemmer(a4, a5, sum(foer, l => l.sum.sum) + sum(inn, l => l.sum.sum) - sum(bet, l => l.sum.sum) === sum(rest, l => l.sum.sum)), { fet: true }));
    const bank = avstemming[ar] ?? null, bz = z, b1 = linje("Betalt ut i følge banken", bank); for (const k of [5, 6]) { const c = w.getCell(bz, k); c.fill = fyll("FFFFF3C4"); c.protection = { locked: false }; } w.getCell(bz, 13).value = JSON.stringify({ aar: ar, bank });
    linje("Forskjell mot Utbetalt i " + ar, { formula: `IF(${b1}="","",${b1}-${a3})`, result: bank == null ? "" : Math.round((bank - kr_(bet)) * 100) / 100 });
    regel(linje("Kontroll mot banken", { formula: `IF(${b1}="","Ikke fylt ut",IF(ROUND(${b1}-${a3},2)=0,"Stemmer","Stemmer ikke"))`, result: bank == null ? "Ikke fylt ut" : Math.abs(bank - kr_(bet)) < .005 ? "Stemmer" : "Stemmer ikke" }, { fet: true }));
    }
    const ni = ["Km", ...(tapt ? ["Kjøring og passasjerer"] : ["Kjøring", "Passasjerer"]), "Bom og parkering", "Mat og overnatting", "Annet", "Utlegg", ...(tapt ? ["Tapt arbeids-fortjeneste"] : []), "Sendt inn", "Utbetalt", "Venter nå"], kol = [["", null], ["Km", km, "hoyre", 1], ...ni.slice(1).map(t => [t, kr, "hoyre", 1])];
    const tall = (r, b) => [sum(r, l => l.sum.km10) / 10, ...(tapt ? [o(sum(r, l => l.sum.kjoring + l.sum.passasjer))] : [o(sum(r, l => l.sum.kjoring)), o(sum(r, l => l.sum.passasjer))]), o(sum(r, l => l.sum.bom + l.sum.parkering)), o(sum(r, l => (l.sum.mat || 0) + (l.sum.overnatting || 0))), o(sum(r, l => l.sum.annet || 0)), o(sum(r, l => l.sum.utlegg || 0)), ...(tapt ? [o(sum(r, l => l.sum.tapt || 0))] : []), kr_(r), kr_(b), kr_(r.filter(l => !l.utbetalt))];
    z = tabell(w, under(w, z + 1, "Måned for måned", PETROL), [["Måned"], ...kol.slice(1)], MND.map((t, i) => { const m = `${ar}-${String(i + 1).padStart(2, "0")}`; return [t, ...tall(inn.filter(l => mnd(l) === i), bet.filter(l => l.utbetalt.startsWith(m)))]; }), { enlinje: true, farge: PETROL });
    if (!egen) tabell(w, under(w, z + 1, "Person for person", LILLA), [["Navn"], ...kol.slice(1)], personer.map(({ n, navn }) => [navn, ...tall(inn.filter(l => hvem(l) === n), bet.filter(l => hvem(l) === n))]), { tom: "Ingen personer ennå.", farge: LILLA });
  }

  if (egen) for (const n of ["Personer", "Måned for måned"]) bok.removeWorksheet(bok.getWorksheet(n).id);
  if (kopi) for (const w of bok.worksheets) {
    w.eachRow(rad => rad.eachCell(c => { if (typeof c.value === "string" && c.value.startsWith("{")) c.value = null; if (c.protection?.locked === false) { c.protection = { locked: true }; if (c.fill?.fgColor?.argb === "FFFFF3C4") c.fill = { type: "pattern", pattern: "none" }; } }));
    w.dataValidations.model = {}; if (w !== a) w.getCell("B3").value = `Kopi fra ${oppdatert}. Vil du endre noe, må det gjøres i arket på SharePoint eller i appen.`;
  }
  // Låst uten passord: hindrer uhell, men filter, kopiering og utskrift virker.
  for (const w of bok.worksheets) await w.protect("", { selectLockedCells: true, selectUnlockedCells: true, autoFilter: true, sort: false, formatColumns: true });
  return bok.xlsx.writeBuffer();
}
  /* Det noen har endret siden appen lagde boken: personer [{ id, ny, felt: { konto: "…" } }], og status [{ liste, dato, bok, utbetalt }] fra «Per person», [{ hake: sak, i: liste }] for nye haker, og [{ aar, bank }] fra årsarkene */
  excel.endringer = async (ExcelJS, bytes, aapen) => { // aapen: boken slik den står åpen hos noen nå, fra aapenbok.js
    const bok = aapen || new ExcelJS.Workbook(); if (!aapen) await bok.xlsx.load(bytes); const ark = bok.getWorksheet("Personer"), pp = bok.getWorksheet("Per person"), ut = []; if (!ark) return ut;
    const tekst = v => String(v == null ? "" : v.text ?? (v.richText ? v.richText.map(r => r.text).join("") : v.result ?? v)).replace(/\s+/g, " ").trim();
    ark.eachRow((rad, nr) => {
      let m; for (const k of [13, 12, 11]) try { m ||= JSON.parse(tekst(rad.getCell(k).value)); } catch { } if (!m || !m.id || !m.verdi) return; // L og K i eldre bøker
      const felt = {}; PERSONFELT.forEach((f, i) => { if (!(f in m.verdi)) return; let v = tekst(rad.getCell(i + 2).value); if (f === "konto" && v && !B.kontofeil(v)) v = B.visKonto(v); if (f === "telefon") v = B.telefon(v) || v; if (v !== tekst(m.verdi[f])) felt[f] = v; });
      if ("postnr" in felt || "sted" in felt) { felt.poststed = [felt.postnr ?? m.verdi.postnr, felt.sted ?? m.verdi.sted].filter(Boolean).join(" "); delete felt.postnr; delete felt.sted; }
      if (m.ny ? felt.navn : Object.keys(felt).length && felt.navn !== "") ut.push({ id: m.id, ny: !!m.ny, felt });
    });
    for (const w of bok.worksheets.filter(w => /^År \d{4}$/.test(w.name))) w.eachRow(rad => {
      let m; for (const k of [13, 11]) try { m ||= JSON.parse(tekst(rad.getCell(k).value)); } catch { } if (!m || !m.aar) return;
      const v = rad.getCell(5).value, tall = typeof v === "number" ? v : tekst(v) ? (B.ore(tekst(v).replace(/kr/i, "").trim()) ?? NaN) / 100 : null; if (!Number.isNaN(tall) && tall !== m.bank) ut.push({ aar: m.aar, bank: tall });
    });
    const sett = new Set();
    if (pp) pp.eachRow(rad => {
      let m; for (const k of [11, 10]) try { m ||= JSON.parse(tekst(rad.getCell(k).value)); } catch { } const v = tekst(rad.getCell(9).value);
      if (m && m.sak && !m.kt && tekst(rad.getCell(10).value).startsWith("✓")) ut.push({ hake: m.sak, i: m.liste }); if (!m || !m.liste || sett.has(m.liste) || !["Utbetalt", "Til utbetaling"].includes(v)) return;
      if ((v === "Utbetalt") !== !!m.dato) { sett.add(m.liste); ut.push({ liste: m.liste, dato: m.dato, bok: m.bok, utbetalt: v === "Utbetalt" }); }
    });
    return ut;
  };
  return excel;
});
