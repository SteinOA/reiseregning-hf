/* Reiseregning – e-postkvitteringen til den som sendte inn. Bare innholdet; sendes fra app.js. */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory(require("./beregning.js"));
  else root.Epost = factory(root.Beregning);
})(typeof self !== "undefined" ? self : this, function (B) {
  "use strict";
  // liste = innsendt liste, org = navnet på laget. PDF-en legges ved, derfor vises bare slutten av kontonummeret her.
  // lenke (en adresse, eller «app» for å vise til appen) brukes i stedet for vedlegg når PDF-en er for stor til å sendes.
  // app = adressen til appen. tilKasserer: samme innhold, skrevet til kassereren.
  const trygg = t => t.replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]);
  /* Samme tekst som HTML. Adresser vises aldri; de ligger bak en knapp (appen) eller en kort lenke (PDF-en). */
  function somHtml(linjer, app, lenke, farge = "#1B4F8F") {
    const knapp = t => `<a href="${trygg(app)}" style="display:inline-block;background:${farge};color:#ffffff;text-decoration:none;font-weight:bold;padding:14px 26px;border-radius:8px">${t}</a>`;
    return `<div style="font-family:'Segoe UI',Arial,sans-serif;font-size:16px;line-height:1.5;color:#1a1a1a">` + linjer.map(l =>
      app && l.endsWith(": " + app) ? knapp(trygg(l.slice(0, -app.length - 2))) : lenke && l.endsWith(": " + lenke) ? `${trygg(l.slice(0, -lenke.length - 2))}: <a href="${trygg(lenke)}">Åpne PDF-en</a>` : trygg(l)).join("<br>\n") + "</div>";
  }
  function lag(liste, org, kasserer, lenke, app, tilKasserer, farge) {
    const l = [...(tilKasserer ? ["Til kassereren", "", liste.person.navn + " sendte inn " + B.ord(liste.turer).navn + " " + B.visInnsendt(liste) + "."] : ["Hei, " + liste.person.navn + ".", "", "Vi har mottatt " + B.ord(liste.turer).din + " " + B.visInnsendt(liste) + "."]), ...(B.bilagene(liste) ? ["Bilagsnummer: " + B.bilagene(liste)] : []), ""], merke = t => t.nr ? "Bilag " + B.medDato(t.nr, t.avreise) + " – " : "";
    B.saker(liste.turer).forEach(t => {
      const b = B.beregnTur(t);
      if (B.erTapt(t)) { l.push(merke(t) + "Tapt arbeidsfortjeneste: " + t.arrangement, "Dato: " + B.visDato(t.avreise), "Formål: " + t.formal, "Timer: " + B.visTimer(t.timer) + " x " + B.visKr(B.ore(t.timelonn)), "Kvitteringer fra arbeidsgiver: " + t.kvitteringer.length, "Sum: " + B.visKr(b.sum), ""); return; }
      if (B.erUtlegg(t)) { l.push(merke(t) + "Kvittering: " + t.arrangement, "Dato: " + B.visDato(t.avreise), "Formål: " + t.formal, "Kvitteringer: " + t.kvitteringer.length, b.forening ? B.betaltMed(t) + ": " + B.visKr(b.forening) + " (utbetales ikke)" : "Sum: " + B.visKr(b.sum), ""); return; }
      l.push(merke(t) + "Kjøring: " + t.arrangement,
        "Dato: " + B.visDato(t.avreise) + (t.hjemkomst !== t.avreise ? " – " + B.visDato(t.hjemkomst) : ""),
        "Formål: " + t.formal,
        "Rute: " + t.fra + " – " + t.til + (t.turRetur ? " – " + t.fra : ""),
        "Kjørt: " + B.visKm(b.km10));
      if (t.omkjoring) l.push("Omkjøring: " + t.omkjoring);
      if (t.passasjerer.length) l.push("Passasjerer: " + t.passasjerer.map(p => p.navn + (p.km ? " (" + p.km + " km)" : "")).join(", "));
      for (const [n, v] of b.poster) l.push(n + ": " + B.visKr(v));
      l.push("Kvitteringer: " + (t.kvitteringer.length || "ingen"), "Sum: " + B.visKr(b.sum), "");
    });
    l.push(...(liste.sum.sum ? ["Totalt å utbetale: " + B.visKr(liste.sum.sum), "Utbetales til " + (liste.mottaker ? liste.mottaker.navn + ", " : "") + (tilKasserer ? "konto som slutter på " + B.mottaker(liste).konto.slice(-5) + "." : "konto " + B.mottaker(liste).konto + ". Stemmer ikke kontonummeret, si fra til kassereren med en gang.")] : ["Ingenting skal utbetales. Dette er bare kvitteringer."]), "",
      lenke === "app" ? "PDF-en er for stor til å legges ved. Du finner den i appen, under «Sendt inn»." : lenke ? "Alt som er sendt inn, ligger her: " + lenke : "Alt som er sendt inn, ligger ved som PDF.", ...(app ? ["", (tilKasserer ? "Åpne kassererdelen i appen: " : "Åpne appen: ") + app, ""] : []), ...(tilKasserer ? [] : ["Er noe feil? Ta kontakt med kassereren: " + [kasserer.navn, kasserer.telefon, kasserer.epost].filter(Boolean).join(", ") + ".", "", "Hilsen", org]));
    return { emne: (tilKasserer ? "Fra " + liste.person.navn + ": " : "Mottatt: ") + (B.bilagene(liste) ? "bilag " + B.bilagene(liste) + ", " : "") + B.ord(liste.turer).navn + " " + B.visDato(liste.innsendt) + ", " + (liste.sum.sum ? B.visKr(liste.sum.sum) : "utbetales ikke"), tekst: l.join("\n"), html: somHtml(l, app, lenke, farge), vedlegg: liste.filnavn };
  }
  /* Varsel til kassereren. Bare beskjed om at noe er kommet, ingen navn, beløp eller vedlegg. Alt annet ser kassereren i appen. */
  function varsel(org, app, farge) {
    const linjer = ["Til kassereren", "", "Det er kommet en ny reiseregning eller kvittering i appen.", "", "Du kan følge den opp både på PC og mobil. PC gir best oversikt.", "", "Åpne kassererdelen i appen: " + app, "", "Hilsen " + org];
    return { emne: "Ny innsending i appen for reiseregninger", tekst: linjer.join("\n"), html: somHtml(linjer, app, "", farge) };
  }
  /* Til den som sendte inn, når kassereren ikke godkjenner et bilag og velger å sende e-post. grunn er kassererens egen tekst. */
  function ikkeGodkjent(liste, t, grunn, fra, org, app, farge) {
    const linjer = ["Hei, " + liste.person.navn + ".", "", "Bilag " + t.nr + " er ikke godkjent og blir ikke betalt ut.", "", (B.erTapt(t) ? "Tapt arbeidsfortjeneste: " : B.erUtlegg(t) ? "Kvittering: " : "Kjøring: ") + t.arrangement, "Dato: " + B.visDato(t.avreise), "Beløp: " + B.visKr(B.beregnTur(t).sum || B.beregnTur(t).forening || 0), "", "Grunn:", grunn, "", "Er noe uklart, kan du svare på denne e-posten.", ...(app ? ["", "Åpne appen: " + app] : []), "", "Hilsen", fra || "Kassereren", org];
    return { emne: "Ikke godkjent: bilag " + t.nr, tekst: linjer.join("\n"), html: somHtml(linjer, app, "", farge) };
  }
  /* Til en utenforstående som kassereren har ført for, når kravet er kontrollert og satt til utbetaling. Er det utbetalt, blir det kvitteringen til den som sendte inn. Bare slutten av kontonummeret vises. vedlagt: PDF-en ligger ved. */
  function tilUtbetaling(liste, fra, org, vedlagt, farge) {
    const linjer = ["Hei, " + liste.person.navn + ".", "", liste.utbetalt ? "Kravet ditt er betalt fra banken " + B.visDato(liste.utbetalt) + ". Det kan ta en dag eller to før pengene er på konto." : "Kravet ditt er kontrollert og satt til utbetaling.", ""];
    for (const t of B.saker(liste.turer)) {
      const ikke = B.avvist(liste, t), b = B.beregnTur(t);
      linjer.push((t.nr ? "Bilag " + t.nr + " – " : "") + (B.erTapt(t) ? "Tapt arbeidsfortjeneste: " : B.erUtlegg(t) ? "Kvittering: " : "Kjøring: ") + t.arrangement, "Dato: " + B.visDato(t.avreise), ikke ? "Ikke godkjent: " + ikke.grunn : b.sum ? "Beløp: " + B.visKr(b.sum) : "Utbetales ikke: " + B.visKr(b.forening || 0), ...(liste.rettelser || []).filter(r => r.sak === t.id).map(r => B.rettetTekst(r) + ". Grunn: " + r.grunn), "");
    }
    linjer.push((liste.utbetalt ? "Betalt: " : liste.mottaker ? "Sum: " : "Du får: ") + B.visKr(liste.sum.sum), (liste.utbetalt ? "Betalt til " : "Utbetales til ") + (liste.mottaker ? liste.mottaker.navn + ", " : "") + "konto som slutter på " + B.mottaker(liste).konto.replace(/\D/g, "").slice(-5) + ".", "", vedlagt ? "Bilagene ligger ved som PDF." : "Bilagene er for store til å legges ved. Svar på denne e-posten hvis du vil ha dem.", "Er noe feil, svarer du på denne e-posten.", "", "Hilsen", fra || "Kassereren", org);
    return { emne: (liste.utbetalt ? "Utbetalt: " : "Satt til utbetaling: ") + B.visKr(liste.sum.sum), tekst: linjer.join("\n"), html: somHtml(linjer, "", "", farge) };
  }
  /* Innsendingen slik den kan sendes på e-post: bare slutten av kontonumrene. turer[].kortKonto skrives aldri ut i PDF-en og må være gyldig for at summen kan regnes ut. */
  function skjult(l) {
    const s = k => k && "slutter på " + String(k).replace(/\D/g, "").slice(-5);
    return { ...l, person: { ...l.person, konto: s(l.person.konto) }, ...(l.mottaker ? { mottaker: { ...l.mottaker, konto: s(l.mottaker.konto) } } : {}) };
  }
  return { lag, varsel, ikkeGodkjent, tilUtbetaling, skjult };
});
