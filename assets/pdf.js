/* Reiseregning – lager reiseregningen som PDF. Innholdet følger skattebetalingsforskriften § 5-6-12 (11). */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory(require("./pdf-lib.min.js"), require("./beregning.js"));
  else root.ReisePdf = factory(root.PDFLib, root.Beregning);
})(typeof self !== "undefined" ? self : this, function (PDFLib, B) {
  "use strict";
  const { PDFDocument, StandardFonts, rgb, degrees } = PDFLib;
  const A4 = [595.28, 841.89], M = 48, BREDDE = A4[0] - 2 * M;
  const SVART = rgb(0.11, 0.14, 0.19), GRA = rgb(0.26, 0.31, 0.37);

  // pdf-lib leser hele bufferen fra start, så bytes kopieres til en egen buffer først.
  const kopi = b => Uint8Array.from(b);

  /* data: {org, test, person:{navn,adresse,poststed,konto}, turer, logo(jpg-bytes), dato, klokken}. Hver tur har nr.
     kvittering: {type:"image/jpeg"|"application/pdf", bytes}
     bare utelatt: den samlede PDF-en. bare = en av turene: bilaget for akkurat den. */
  const hex = f => rgb(...[1, 3, 5].map(i => parseInt(f.slice(i, i + 2), 16) / 255));
  async function lag(data, bare) {
    const BLAA = hex(data.farge || "#1B4F8F");
    const doc = await PDFDocument.create();
    const samlet = B.bilagene(data); // tomt til kassererens app har gitt nummer
    doc.setTitle((samlet ? "Bilag " + (bare ? bare.nr : samlet) : "Reiseregning") + " " + data.person.navn); doc.setAuthor(data.person.navn); doc.setLanguage("nb-NO");
    const vanlig = await doc.embedFont(StandardFonts.Helvetica), fet = await doc.embedFont(StandardFonts.HelveticaBold);
    const tillatt = new Set(vanlig.getCharacterSet());
    const rens = t => [...String(t == null ? "" : t).normalize("NFC").replace(/\s+/g, " ")].map(c => tillatt.has(c.codePointAt(0)) ? c : "?").join("");

    let side, y;
    const nySide = () => {
      side = doc.addPage(A4); y = A4[1] - M;
      if (data.test) { side.drawText("TESTUTGAVE – ikke til utbetaling", { x: M, y: A4[1] - 28, size: 10, font: fet, color: rgb(0.7, 0.07, 0.17) }); }
    };
    const plass = h => { if (y - h < M) nySide(); };
    const bryt = (tekst, font, str, bredde) => {
      const ut = []; let linje = "";
      for (let ord of rens(tekst).split(" ")) {
        while (font.widthOfTextAtSize(ord, str) > bredde) { // svært lange ord deles
          let n = ord.length; while (font.widthOfTextAtSize(ord.slice(0, n), str) > bredde) n--;
          if (linje) { ut.push(linje); linje = ""; }
          ut.push(ord.slice(0, n)); ord = ord.slice(n);
        }
        const prov = linje ? linje + " " + ord : ord;
        if (font.widthOfTextAtSize(prov, str) <= bredde) linje = prov; else { ut.push(linje); linje = ord; }
      }
      if (linje) ut.push(linje);
      return ut.length ? ut : [""];
    };
    const tekst = (t, { str = 10.5, font = vanlig, farge = SVART, x = M, bredde = BREDDE, luft = 4 } = {}) => {
      for (const l of bryt(t, font, str, bredde)) { plass(str + luft); y -= str + luft; side.drawText(l, { x, y, size: str, font, color: farge }); }
    };
    const rad = (navn, verdi) => {
      const linjer = bryt(verdi, vanlig, 10.5, BREDDE - 130);
      linjer.forEach((l, i) => { plass(15); y -= 14.5;
        if (!i) side.drawText(navn, { x: M, y, size: 10.5, font: fet, color: GRA });
        side.drawText(l, { x: M + 130, y, size: 10.5, font: vanlig, color: SVART }); });
    };
    const belop = (navn, verdi, f = vanlig, str = 10.5) => {
      plass(str + 5); y -= str + 5;
      side.drawText(rens(navn), { x: M, y, size: str, font: f, color: SVART });
      const v = rens(verdi); side.drawText(v, { x: A4[0] - M - f.widthOfTextAtSize(v, str), y, size: str, font: f, color: SVART });
    };
    const strek = () => { plass(14); y -= 8; side.drawLine({ start: { x: M, y }, end: { x: A4[0] - M, y }, thickness: 0.8, color: rgb(0.75, 0.82, 0.9) }); y -= 4; };

    nySide();
    if (bare) tekst("Bilag " + bare.nr, { str: 26, font: fet, luft: 8 }), y -= 10;
    if (data.logo) { const im = await doc.embedJpg(kopi(data.logo)), w = 210, h = w * im.height / im.width; y -= h; side.drawImage(im, { x: M, y, width: w, height: h }); y -= 10; }
    const visesTapt = bare ? B.erTapt(bare) : data.turer.some(B.erTapt);
    tekst(visesTapt ? (bare || data.turer.every(B.erTapt) ? "Tapt arbeidsfortjeneste" : "Reiseregning og tapt arbeidsfortjeneste") : data.turer.every(B.erUtlegg) ? "Utlegg" : !bare && data.turer.some(B.erUtlegg) ? "Reiseregning og utlegg" : "Reiseregning – kjøregodtgjørelse", { str: 18, font: fet, farge: BLAA, luft: 6 });
    tekst(data.org, { str: 12, farge: GRA }); y -= 2; if (!bare && samlet) tekst("Bilag " + samlet, { str: 16, font: fet, luft: 6 }); y -= 6;
    rad("Navn", data.person.navn);
    rad("Adresse", data.person.adresse + ", " + data.person.poststed);
    if (data.mottaker) { rad("Utbetales til", data.mottaker.navn); rad("Kontonummer", data.mottaker.konto); } else rad("Kontonummer", data.person.konto);

    const turer = bare ? [bare] : B.saker(data.turer);
    for (const t of turer) {
      const b = B.beregnTur(t), n = t.kvitteringer.length, utlegg = B.erUtlegg(t);
      if (y < M + 190) nySide(); else strek();
      tekst((t.nr ? "Bilag " + B.medDato(t.nr, t.avreise) : B.visDato(t.avreise)) + " – " + B.slag(t) + ": " + t.arrangement, { str: 13, font: fet, farge: BLAA, luft: 6 });
      if (utlegg) { rad("Dato", B.visDato(t.avreise)); rad("Formål", t.formal); }
      else {
        rad("Avreise", B.visDato(t.avreise)); rad("Hjemkomst", B.visDato(t.hjemkomst)); rad("Formål", t.formal);
        rad("Rute", t.fra + " – " + t.til + (t.turRetur ? " – " + t.fra : ""));
        if (t.omkjoring) rad("Omkjøring/lokalt", t.omkjoring);
        rad("Kilometer", B.visKm(b.km10));
        for (const p of t.passasjerer) rad("Passasjer", p.navn + (String(p.km || "").trim() ? " (" + B.visKm(B.km(p.km)) + ")" : " (hele turen)"));
      }
      if (n) rad(B.erTapt(t) ? "Fra arbeidsgiver" : "Kvitteringer", n + " stk. ligger bak");
      if (B.erTapt(t)) rad("Beregning", B.visTimer(t.timer) + " x " + B.visKr(B.ore(t.timelonn)));
      else if (utlegg) rad("Betalt med", B.betaltMed(t));
      y -= 3;
      if (!utlegg) belop("Kjøring: " + B.visKm(b.km10) + " x " + B.visKr(b.sats.km), B.visKr(b.kjoring));
      if (b.passasjer) belop("Passasjertillegg: " + B.visKm(b.passKm10) + " x " + B.visKr(b.sats.passasjer), B.visKr(b.passasjer));
      for (const [n, v] of b.poster) belop(n === "Bom" ? "Bompenger" : n, B.visKr(v));
      belop(b.forening ? "Beløp, utbetales ikke" : (t.nr ? "Sum bilag " + t.nr : "Sum"), B.visKr(b.forening || b.sum), fet);
    }

    if (!bare) {
      const s = B.beregnListe(turer.filter(t => !(data.avvist || {})[t.id])); // det som ikke er godkjent, telles ikke
      plass(270); strek(); // sum og bekreftelse holdes samlet
      tekst("Sammendrag", { str: 13, font: fet, farge: BLAA, luft: 6 });
      belop("Kjøregodtgjørelse (" + B.visKm(s.km10) + ")", B.visKr(s.kjoring));
      belop("Passasjertillegg", B.visKr(s.passasjer));
      belop("Bompenger og parkering", B.visKr(s.bom + s.parkering));
      for (const [n, v] of [["Mat", s.mat], ["Overnatting", s.overnatting], ["Annet på turene", s.annet]]) if (v) belop(n, B.visKr(v));
      if (s.utlegg) belop("Andre utlegg", B.visKr(s.utlegg));
      if (s.tapt) belop("Tapt arbeidsfortjeneste", B.visKr(s.tapt));
      if (s.forening) belop("Kvitteringer som ikke skal utbetales", B.visKr(s.forening));
      belop("Totalt å utbetale", B.visKr(s.sum), fet, 13);
    } else if (y < M + 70) nySide();
    y -= 12;
    tekst((data.foertAv ? "Ført av kassereren (" + data.foertAv + ") for " + data.person.navn : "Sendt inn elektronisk av " + data.person.navn) + " " + B.visInnsendt({ innsendt: data.dato, klokken: data.klokken }) + ".");
    tekst("Innsenderen har bekreftet at opplysningene er riktige.", { farge: GRA });
    if (bare && data.turer.length > 1) tekst("Sendt sammen med bilag " + B.bilagene(data) + ".", { farge: GRA });
    if (!bare) { y -= 10; tekst("Fylles ut av kasserer:  Dato for utbetaling ____________   Signatur ______________________", { farge: GRA }); }
    // Beløp som kassereren har rettet etter innsending. Beløpene over er de riktige.
    for (const t of turer.filter(t => (data.avvist || {})[t.id])) { const a = data.avvist[t.id];
      y -= 4; tekst(`Bilag ${t.nr} er IKKE GODKJENT av ${a.av} ${B.visDato(a.dato)} og skal ikke utbetales. Grunn: ${a.grunn}`, { font: fet, farge: rgb(0.7, 0.07, 0.17) });
    }
    for (const r of (data.rettelser || []).filter(r => turer.some(t => t.id === r.sak))) {
      y -= 4; tekst(`Bilag ${turer.find(t => t.id === r.sak).nr}: ${B.rettetTekst(r)} av ${r.av} ${B.visDato(r.dato)}. Grunn: ${r.grunn}`, { font: fet, farge: rgb(0.7, 0.07, 0.17) });
    }

    doc.setSubject("forside " + doc.getPageCount()); // etter en rettelse må appen vite hvor kvitteringene begynner
    for (const t of turer) for (const [i, k] of t.kvitteringer.entries()) if (k.bytes) await leggVed(doc, fet, k, t.nr ? "Bilag " + t.nr : "Kvittering", `${B.visDato(t.avreise)} · kvittering ${i + 1} av ${t.kvitteringer.length}`);
    return doc.save();
  }

  /* Nummeret står øverst på hver side. vedleggene() i app.js finner sidene igjen på de to tekstene, så endres de, må begge steder endres. */
  async function leggVed(doc, font, k, merke, under) {
    // Er siden smal, gjøres teksten mindre, så hele merket står på siden. Appen finner kvitteringen igjen på «kvittering 1 av 2».
    const skriv = (p, x, y, grader = 0, plass = Infinity) => {
      const f = Math.min(1, (plass - 48) / (font.widthOfTextAtSize(merke, 18) + 14 + font.widthOfTextAtSize(under, 10)));
      const v = grader * Math.PI / 180, dx = (font.widthOfTextAtSize(merke, 18) + 14) * f, rotate = degrees(grader);
      p.drawText(merke, { x, y, size: 18 * f, font, color: SVART, rotate }); p.drawText(under, { x: x + dx * Math.cos(v), y: y + dx * Math.sin(v), size: 10 * f, font, color: GRA, rotate });
    };
    if (k.type === "application/pdf") {
      const kilde = await PDFDocument.load(kopi(k.bytes)), H = 40;
      for (const p of await doc.copyPages(kilde, kilde.getPageIndices())) {
        doc.addPage(p); const { x, y, width: w, height: h } = p.getCropBox(), g = ((p.getRotation().angle % 360) + 360) % 360;
        // Siden gjøres litt høyere, så nummeret aldri dekker noe. Er siden rotert, er «øverst» en annen kant.
        const [bx, by, bw, bh, sx, sy, sw, sh, tx, ty] = { 0: [x, y, w, h + H, x, y + h, w, H, x + 24, y + h + 13], 90: [x - H, y, w + H, h, x - H, y, H, h, x - 13, y + 24],
          180: [x, y - H, w, h + H, x, y - H, w, H, x + w - 24, y - 13], 270: [x, y, w + H, h, x + w, y, H, h, x + w + 13, y + h - 24] }[g] || [];
        p.setMediaBox(bx, by, bw, bh); p.setCropBox(bx, by, bw, bh);
        p.drawRectangle({ x: sx, y: sy, width: sw, height: sh, color: rgb(1, 1, 1) }); skriv(p, tx, ty, g, g % 180 ? h : w);
      }
    } else {
      const b = await doc.embedJpg(kopi(k.bytes)), p = doc.addPage(A4), f = Math.min((A4[0] - 48) / b.width, (A4[1] - 80) / b.height);
      skriv(p, 24, A4[1] - 36);
      p.drawImage(b, { x: (A4[0] - b.width * f) / 2, y: A4[1] - 52 - b.height * f, width: b.width * f, height: b.height * f });
    }
  }
  /* Et bilag som legges til etter innsending. Egen PDF, så den som alt er mottatt, aldri endres. */
  async function lagTillegg({ nr, dato, kvittering }) {
    const doc = await PDFDocument.create(); doc.setTitle("Bilag " + nr); doc.setLanguage("nb-NO");
    await leggVed(doc, await doc.embedFont(StandardFonts.HelveticaBold), kvittering, "Bilag " + nr, "lagt til " + B.visDato(dato));
    return doc.save();
  }
  /* Det kassereren skal betale i banken: navn, konto og sum for hver person, med bilagene under. personer kommer fra Samleliste.perPerson. */
  async function betalingsliste({ org, farge, test, dato, klokken, personer }) {
    const doc = await PDFDocument.create(), vanlig = await doc.embedFont(StandardFonts.Helvetica), fet = await doc.embedFont(StandardFonts.HelveticaBold), tillatt = new Set(vanlig.getCharacterSet()), BLAA = hex(farge || "#1B4F8F");
    doc.setTitle("Betalingsliste " + B.visDato(dato)); doc.setLanguage("nb-NO");
    const rens = t => [...String(t == null ? "" : t).normalize("NFC").replace(/\s+/g, " ")].map(c => tillatt.has(c.codePointAt(0)) ? c : "?").join("");
    let side, y; const nySide = () => { side = doc.addPage(A4); y = A4[1] - M; if (test) side.drawText("TESTUTGAVE – ikke til utbetaling", { x: M, y: A4[1] - 28, size: 10, font: fet, color: rgb(0.7, 0.07, 0.17) }); };
    // Teksten kuttes med … så den aldri går inn i beløpet til høyre.
    const skriv = (t, x, bredde, size, font = vanlig, color = SVART) => { t = rens(t); if (font.widthOfTextAtSize(t, size) > bredde) { while (t && font.widthOfTextAtSize(t + "…", size) > bredde) t = t.slice(0, -1); t += "…"; } side.drawText(t, { x, y, size, font, color }); };
    const hoyre = (t, size, font) => { t = rens(t); side.drawText(t, { x: A4[0] - M - font.widthOfTextAtSize(t, size), y, size, font, color: SVART }); };
    const strek = () => side.drawLine({ start: { x: M, y }, end: { x: A4[0] - M, y }, thickness: 0.8, color: rgb(0.75, 0.82, 0.9) });
    nySide(); y -= 20; skriv("Betalingsliste", M, BREDDE, 20, fet, BLAA); y -= 18; skriv(org, M, BREDDE, 12, vanlig, GRA); y -= 16; skriv("Laget " + B.visInnsendt({ innsendt: dato, klokken }) + ". Alt på listen er kontrollert og ikke utbetalt ennå.", M, BREDDE, 10.5, vanlig, GRA); y -= 14; strek();
    for (const p of personer) {
      const linjer = p.lister.flatMap(l => B.saker(l.turer).map((t, i) => ({ t, nr: B.bilag(l, i), sum: B.beregnSak(l, t).sum }))).filter(x => x.sum);
      if (y - 40 - Math.min(linjer.length, 3) * 15 < M) nySide();
      y -= 22; skriv(p.navn, M, 215, 13, fet); skriv("Konto " + p.konto, M + 225, 160, 12); hoyre(B.visKr(p.sum), 13, fet);
      for (const x of linjer) { if (y - 15 < M) nySide(); y -= 15; skriv(`Bilag ${x.nr} · ${B.slag(x.t)}: ${x.t.arrangement}`, M + 12, BREDDE - 110, 10, vanlig, GRA); hoyre(B.visKr(x.sum), 10, vanlig); }
      y -= 10; strek();
    }
    if (y - 70 < M) nySide();
    y -= 24; skriv(`Sum ${personer.length} ${personer.length === 1 ? "betaling" : "betalinger"}`, M, 300, 14, fet); hoyre(B.visKr(personer.reduce((s, p) => s + p.sum, 0)), 14, fet);
    y -= 34; skriv("Betalt i banken, dato ____________   Signatur ______________________", M, BREDDE, 10.5, vanlig, GRA);
    return doc.save();
  }
  return { lag, lagTillegg, betalingsliste };
});
