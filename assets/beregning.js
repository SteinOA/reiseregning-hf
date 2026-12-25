/* Reiseregning – utregning. Alt regnes i hele øre og tideler av km, så det ikke blir avrundingsfeil. */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.Beregning = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  /* Skattefrie satser i øre per km. Turens avreisedato avgjør hvilket år som gjelder.
     2026: FOR-2025-11-07-2216 · 2027: FOR-2026-11-18-2405 */
  const SATSER = {
    2026: { km: 350, passasjer: 100 },
    2027: { km: 350, passasjer: 100 }
  };

  /* «1 234,5» med 1 desimal → 12345. Gir null når teksten ikke er et gyldig tall. */
  function tall(tekst, desimaler) {
    const t = String(tekst == null ? "" : tekst).replace(/\s/g, "").replace(".", ",");
    const m = new RegExp("^(\\d{1,6})(?:,(\\d{1," + desimaler + "}))?$").exec(t);
    if (!m) return null;
    return Number(m[1]) * 10 ** desimaler + Number((m[2] || "").padEnd(desimaler, "0"));
  }
  const km = t => tall(t, 1);      // tideler av km
  const ore = t => tall(t, 2);     // øre
  const valgfriOre = t => String(t || "").trim() === "" ? 0 : ore(t);

  /* Satser kassereren har lagt inn i appen: [{ fra: "2027-07-01", km: 370, passasjer: 100, lagt, av }]. Den nyeste som har begynt å gjelde på turens dato, brukes, og går foran satsene over.
     Hvert år må ha sin egen sats. Mangler den, bekrefter kassereren fjorårets eller legger inn en ny. Til det er gjort, kan ingen føre kjøring i det nye året, så alle får samme sats.
     En sats kan aldri gjelde fra en dato som er passert. Når en tur sendes inn, lagres satsen på turen (frysSats), så beløpet aldri endrer seg etterpå. */
  let egneSatser = [];
  const settSatser = liste => { egneSatser = [...liste || []].sort((a, b) => a.fra.localeCompare(b.fra)); };
  function sats(dato) {
    return satsI(egneSatser, dato);
  }
  function satsI(liste, dato) {
    const d = String(dato || ""), aar = d.slice(0, 4), egen = liste.filter(s => s.fra <= d).at(-1);
    return !egen ? SATSER[aar] || null : egen.fra.startsWith(aar) ? { km: egen.km, passasjer: egen.passasjer } : null;
  }
  const manglerSats = (liste, aar) => !satsI(liste, aar + "-01-01");
  /* Satsen som gjaldt sist før året begynte. */
  function forrigeSats(liste, aar) {
    const egen = liste.filter(s => s.fra < aar + "-01-01").at(-1), fast = Object.keys(SATSER).filter(a => a < aar).at(-1), s = egen || SATSER[fast];
    return s ? { km: s.km, passasjer: s.passasjer } : null;
  }
  const bekreftSats = (liste, aar) => manglerSats(liste, aar) ? [...liste, { fra: aar + "-01-01", ...forrigeSats(liste, aar) }].sort((a, b) => a.fra.localeCompare(b.fra)) : liste;
  const satsFor = t => t.sats && Number.isInteger(t.sats.km) && Number.isInteger(t.sats.passasjer) ? t.sats : sats(t.avreise);
  const frysSats = t => t.type === "utlegg" ? t : { ...t, sats: sats(t.avreise) };
  function nySats(liste, ny, idag) {
    if (!/^\d{4}-\d\d-\d\d$/.test(ny.fra || "")) throw new Error("Velg datoen satsen gjelder fra.");
    const aar = idag.slice(0, 4), nyttAar = ny.fra === aar + "-01-01" && manglerSats(liste, aar); // året har ingen sats ennå, så ingenting er regnet ut
    if (ny.fra < idag && !nyttAar) throw new Error("Datoen er passert. En ny sats kan bare gjelde fra i dag eller senere, så det som er kjørt før, ikke endrer seg.");
    if (!(ny.km > 0) || !(ny.passasjer >= 0) || ny.passasjer === null) throw new Error("Satsen er ikke gyldig. Skriv for eksempel 3,50.");
    return [...liste.filter(s => s.fra !== ny.fra), ny].sort((a, b) => a.fra.localeCompare(b.fra));
  }
  function utenSats(liste, fra, idag) {
    if (fra <= idag) throw new Error("Satsen gjelder allerede og kan ikke fjernes. Legg inn en ny sats i stedet.");
    return liste.filter(s => s.fra !== fra);
  }

  /* Et utlegg er en kvittering uten kjøring: { type: "utlegg", belop, arrangement: hva, formal, avreise: dato, kort: "eget" | "forening" | "betalt" | "annet" }.
     "annet" = et annet bankkort, for eksempel et annet lags kort. Da skal pengene til kortets eier: kortEier og kortKonto. Det blir en egen innsending med mottaker, se delOpp().
     "betalt" = har allerede fått pengene. Er det brukt, eller foreningens bankkort, skal ingenting utbetales: beløpet står i «forening», og sum er 0. Det ligger i samme liste som turene. */
  const BETALT = { eget: "Eget bankkort", forening: "Foreningens bankkort", betalt: "Har allerede fått pengene", annet: "Annet bankkort" }, betaltMed = t => erTapt(t) ? "Tapt arbeidsfortjeneste" : BETALT[t.kort] + (t.kort === "annet" && t.kortEier ? " (" + t.kortEier + ")" : "");
  const utbetales = t => t.kort === "eget" || t.kort === "annet";
  const erUtlegg = t => t.type === "utlegg";
  /* Tapt arbeidsfortjeneste er et utlegg med tapt: true, timer og timelonn i stedet for belop. Bilag er påkrevd. Egen sum hele veien, så kassereren kan behandle det som lønn. Bare i lag med tapt: true i oppsett.js. */
  const erTapt = t => t.tapt === true;
  const slag = t => erTapt(t) ? "Tapt arbeidsfortjeneste" : erUtlegg(t) ? "Kvittering" : "Kjøring";
  const timer = t => { const n = tall(t, 2); return n && n <= 2400 ? n : null; }; // hundredeler, høyst ett døgn
  const visTimer = t => String(t).replace(".", ",").trim() + " timer";
  function beregnTur(tur) {
    if (erTapt(tur)) {
      const t = timer(tur.timer), lonn = ore(tur.timelonn); if (!t) throw new Error("Antall timer mangler."); if (!lonn) throw new Error("Kroner per time mangler.");
      const v = Math.round(t * lonn / 100);
      return { km10: 0, passKm10: 0, kjoring: 0, passasjer: 0, bom: 0, parkering: 0, mat: 0, overnatting: 0, annet: 0, poster: [], utlegg: 0, forening: 0, tapt: v, sum: v };
    }
    if (erUtlegg(tur)) {
      const b = ore(tur.belop); if (!b) throw new Error("Beløpet på kvitteringen mangler.");
      if (!BETALT[tur.kort]) throw new Error("Velg hvordan det ble betalt.");
      if (tur.kort === "annet" && (!String(tur.kortEier || "").trim() || kontofeil(tur.kortKonto || ""))) throw new Error("Skriv hvem som eier kortet, og riktig kontonummer.");
      const eget = utbetales(tur) ? b : 0;
      return { km10: 0, passKm10: 0, kjoring: 0, passasjer: 0, bom: 0, parkering: 0, mat: 0, overnatting: 0, annet: 0, poster: [], utlegg: eget, forening: b - eget, sum: eget };
    }
    if (tur.annenKonto === true && (!String(tur.kortEier || "").trim() || kontofeil(tur.kortKonto || ""))) throw new Error("Skriv hvem kontoen tilhører, og riktig kontonummer.");
    const s = satsFor(tur);
    if (!s) throw new Error("Satsen for " + String(tur.avreise).slice(0, 4) + " er ikke lagt inn.");
    const lengde = km(tur.km);
    if (!lengde) throw new Error("Kilometer mangler.");
    let passKm = 0;
    for (const p of tur.passasjerer || []) {
      const k = String(p.km || "").trim() === "" ? lengde : km(p.km);
      if (!k || k > lengde) throw new Error("Passasjerens kilometer kan ikke være flere enn turens.");
      passKm += k;
    }
    /* Utgifter på turen. Annet 1 og 2 har egen tekst. poster = [["Bom", øre], …], bare det som er brukt. */
    const alle = [["Bom", tur.bom], ["Parkering", tur.parkering], ["Mat", tur.mat], ["Overnatting", tur.overnatting], [tur.annet1hva || "", tur.annet1], [tur.annet2hva || "", tur.annet2]].map(([t, v]) => [t.trim(), valgfriOre(v)]);
    for (const [t, v] of alle) { if (v === null) throw new Error("Beløpet for " + (t || "annet").toLowerCase() + " er ikke gyldig."); if (v && !t) throw new Error("Skriv hva beløpet under Annet gjelder."); }
    const [bom, parkering, mat, overnatting, a1, a2] = alle.map(x => x[1]), annet = a1 + a2;
    const kjoring = lengde * s.km / 10, passasjer = passKm * s.passasjer / 10;
    return { km10: lengde, passKm10: passKm, sats: s, kjoring, passasjer, bom, parkering, mat, overnatting, annet, poster: alle.filter(x => x[1]), utlegg: 0, forening: 0,
      sum: kjoring + passasjer + bom + parkering + mat + overnatting + annet };
  }

  /* Det kassereren kan rette på ett bilag, felt for felt. enhet: "kr", "km" eller "timer". Summen regnes alltid ut på nytt fra feltene. */
  function rettefelt(t) {
    const f = (felt, navn, enhet, verdi = t[felt]) => ({ felt, navn, enhet, verdi: String(verdi ?? "") });
    if (erTapt(t)) return [f("timer", "Timer", "timer"), f("timelonn", "Kroner per time", "kr")];
    if (erUtlegg(t)) return [f("belop", "Beløp", "kr")];
    return [f("km", "Kilometer", "km"), ...(t.passasjerer || []).map((p, i) => f("pass" + i, "Kilometer for " + p.navn, "km", String(p.km || "").trim() || t.km)), f("bom", "Bom", "kr"), f("parkering", "Parkering", "kr"), f("mat", "Mat", "kr"), f("overnatting", "Overnatting", "kr"),
      ...[1, 2].filter(n => String(t["annet" + n + "hva"] || "").trim()).map(n => f("annet" + n, t["annet" + n + "hva"].trim(), "kr"))];
  }
  const maal = (v, enhet) => enhet === "km" ? km(v) : enhet === "timer" ? timer(v) : valgfriOre(v); // null når det ikke er et gyldig tall
  /* endringer: { felt: ny verdi }. Gir { tur, rettet: [{ hva, enhet, fra, til }] }, bare med det som faktisk er endret. Kaster en feil når noe ikke er gyldig. */
  function rett(t, endringer) {
    const felter = rettefelt(t), ny = { ...t }, rettet = [], nyKm = km(String(endringer.km ?? t.km));
    for (const [navn, v] of Object.entries(endringer)) {
      const f = felter.find(f => f.felt === navn); if (!f) throw new Error("Dette kan ikke rettes på dette bilaget.");
      const til = String(v).trim(), m = maal(til, f.enhet); if (m === null) throw new Error(`«${f.navn}» er ikke et gyldig tall.`);
      const likt = m === maal(f.verdi, f.enhet);
      // Tomt felt betyr hele turen. Rettes turen mens passasjeren skal beholde sitt, må tallet skrives inn, ellers ville passasjeren fulgt med.
      if (/^pass\d+$/.test(navn)) ny.passasjerer = ny.passasjerer.map((p, i) => "pass" + i !== navn ? p : { ...p, km: String(p.km || "").trim() || m !== nyKm ? til : p.km }); else if (!likt) ny[navn] = til;
      if (likt) continue;
      rettet.push({ ...(navn === "belop" ? {} : { hva: f.navn, enhet: f.enhet }), fra: f.verdi, til });
    }
    beregnTur(ny); return { tur: ny, rettet };
  }
  const visMaal = (v, enhet = "kr") => enhet === "km" ? visKm(km(v)) : enhet === "timer" ? visTimer(v) : visKr(valgfriOre(v) || 0);
  const rettetTekst = r => `${r.hva || "Beløpet"} er rettet fra ${visMaal(r.fra, r.enhet)} til ${visMaal(r.til, r.enhet)}`;

  function beregnListe(turer) {
    const sum = { km10: 0, kjoring: 0, passasjer: 0, bom: 0, parkering: 0, mat: 0, overnatting: 0, annet: 0, utlegg: 0, forening: 0, tapt: 0, sum: 0 };
    for (const t of turer) {
      const b = beregnTur(t);
      for (const k in sum) sum[k] += b[k] || 0;
    }
    return sum;
  }

  /* De siste turene, nyeste først, uten gjentakelser. Bare det som er likt fra gang til gang: aldri dato, passasjerer, utgifter eller kvitteringer. */
  function tidligere(turer, maks = 4) {
    const m = new Map(), n = t => [t.arrangement, t.fra, t.til, t.turRetur, km(t.km)].join("|").toLowerCase();
    for (const t of turer.filter(x => !erUtlegg(x)).sort((a, b) => b.avreise.localeCompare(a.avreise))) {
      if (!m.has(n(t))) m.set(n(t), { arrangement: t.arrangement, formal: t.formal, fra: t.fra, til: t.til, turRetur: t.turRetur, km: t.km });
    }
    return [...m.values()].slice(0, maks);
  }

  /* Alltid norsk tid, uansett hvor telefonen er. */
  const naa = (t = new Date()) => ({ dato: t.toLocaleDateString("sv-SE", { timeZone: "Europe/Oslo" }), klokken: t.toLocaleTimeString("sv-SE", { timeZone: "Europe/Oslo", hour: "2-digit", minute: "2-digit" }).replace(":", ".") });
  const visInnsendt = l => visDato(l.innsendt) + (l.klokken ? " kl. " + l.klokken : "");
  /* Kontonummer: alt som ikke er siffer, fjernes først. Da går det bra å lime inn fra banken. kontofeil gir "" når nummeret er riktig. */
  const kontosiffer = t => String(t).replace(/\D/g, "");
  const visKonto = t => kontosiffer(t).replace(/^(\d{4})(\d{2})(\d{5})$/, "$1 $2 $3");
  function kontofeil(t) {
    const s = kontosiffer(t); if (!s) return "Skriv kontonummeret ditt. Det skal ha 11 siffer.";
    if (s.length !== 11) return "Kontonummeret skal ha 11 siffer. Du har skrevet " + s.length + ".";
    const sum = [5, 4, 3, 2, 7, 6, 5, 4, 3, 2].reduce((a, v, i) => a + v * s[i], 0); // kontrollsiffer, modulus 11
    return (11 - sum % 11) % 11 === Number(s[10]) ? "" : "Kontonummeret stemmer ikke. Sjekk at alle tallene er riktige.";
  }
  /* «1601 Fredrikstad». Gir "" når postnummeret eller stedet mangler. */
  const poststed = t => { const m = /^\s*(\d{4})[\s,]*(\p{L}.*?)\s*$/u.exec(t || ""); return m ? m[1] + " " + m[2] : ""; };
  /* Bilagsnummer. Hver kjøring og hver kvittering er ett bilag med eget nummer, t.nr = "0001-HD-2026" (HD = oppsett.js). Felles rekke for begge, ny hvert år. P foran = prøve.
     Sakene står alltid i rekkefølgen fra saker(): eldste dato først. Numrene tas i samme rekkefølge. */
  const saker = turer => [...turer].sort((a, b) => a.avreise.localeCompare(b.avreise));
  // Lister sendt i testen 13.12.2026 før dette: l.nr + saksnummer (P2026-001-2), eller ingen nummer.
  const bilag = (l, i) => saker(l.turer)[i].nr || (l.nr ? `${l.nr}-${i + 1}` : "");
  /* Bilagene en eller flere lister omfatter, kortest mulig: "0001–0003, 0005-HD-2026" */
  function bilagene(...lister) {
    const ut = [], nye = lister.flatMap(l => l.turer).map(t => /^(P?)(\d+)-((?:[A-ZÆØÅ]+-)?\d{4})$/.exec(t.nr || "")).filter(Boolean).map(([, p, n, aar]) => ({ rekke: p + aar, p, n: Number(n), aar }))
      .sort((a, b) => a.rekke.localeCompare(b.rekke) || a.n - b.n);
    for (const b of nye) { const s = ut.at(-1); if (s && s.rekke === b.rekke && s.til === b.n - 1) s.til = b.n; else ut.push({ ...b, til: b.n }); }
    const f = n => String(n).padStart(4, "0");
    return [...ut.map((s, i) => s.p + f(s.n) + (s.til > s.n ? "–" + f(s.til) : "") + (ut[i + 1]?.rekke === s.rekke ? "" : "-" + s.aar)), ...lister.map(l => l.nr).filter(Boolean)].join(", ");
  }
  /* «0001-HD-2026 2026 12 09 KV Kaffe og melk.pdf». KM = kjøring, KV = kvittering, TA = tapt arbeidsfortjeneste. Tegn som ikke kan være i filnavn, fjernes. */
  function bilagsfil(t, nr = t.nr) {
    let navn = t.arrangement.replace(/["*:<>?/\\|#%~&{}\p{Cc}]/gu, " ").replace(/\s+/g, " ").trim();
    if (navn.length > 60) navn = navn.slice(0, 61).replace(/\s+\S*$/, "").slice(0, 60);
    navn = navn.replace(/\p{Cs}/gu, ""); // et halvt tegn, for eksempel når en emoji er kuttet på midten
    return `${nr} ${t.avreise.replaceAll("-", " ")} ${erTapt(t) ? "TA" : erUtlegg(t) ? "KV" : "KM"} ${navn.replace(/[. ]+$/, "")}`.trim() + ".pdf";
  }
  /* "1601 Fredrikstad" → ["1601", "Fredrikstad"], også når en av delene mangler */
  const postdeler = t => { const m = /^\s*(\d{4}(?!\d))?[\s,]*(.*?)\s*$/.exec(t || ""); return [m[1] || "", m[2]]; };
  /* «45501098», «+47 455 01 098» → «45 50 10 98». Utenlandske numre beholdes som de er. "" hvis det ikke ligner et telefonnummer. */
  function telefon(t) {
    const r = String(t || "").replace(/[^\d+]/g, "").replace(/^(\+|00)47(?=\d{8}$)/, ""); if (/^\d{8}$/.test(r)) return r.replace(/(..)(?=.)/g, "$1 ");
    return /^(\+|00)\d{8,15}$/.test(r) ? r : "";
  }
  const medDato = (nr, dato) => nr + " · " + visDato(dato); // nummeret alene er fast, datoen står bare ved siden av
  /* Ordene følger det som sendes: bare kvitteringer, bare kjøring eller begge deler. */
  function ord(turer) {
    const k = turer.filter(erUtlegg).length, fl = k > 1;
    if (turer.some(erTapt)) return turer.every(erTapt) ? { knapp: "Send inn kravet", sendt: "Kravet er sendt inn.", din: "kravet ditt om tapt arbeidsfortjeneste", navn: "krav om tapt arbeidsfortjeneste" }
      : { knapp: "Send inn alt", sendt: "Alt er sendt inn.", din: "det du sendte inn", navn: "reiseregning med tapt arbeidsfortjeneste" };
    if (!k) return { knapp: "Send inn reiseregningen", sendt: "Reiseregningen er sendt inn.", din: "reiseregningen din", navn: "reiseregning" };
    if (k === turer.length) return { knapp: "Send inn kvittering" + (fl ? "ene" : "en"), sendt: "Kvittering" + (fl ? "ene" : "en") + " er sendt inn.", din: "kvittering" + (fl ? "ene dine" : "en din"), navn: fl ? "kvitteringer" : "kvittering" };
    return { knapp: "Send inn alt", sendt: "Alt er sendt inn.", din: "reiseregningen og kvittering" + (fl ? "ene dine" : "en din"), navn: "reiseregning og kvittering" + (fl ? "er" : "") };
  }
  /* Kassereren kan merke en tur eller kvittering som ikke godkjent. Den står igjen med bilagsnummer, men teller ikke i summene. */
  const merket = (o, id) => o && Object.hasOwn(o, id) ? o[id] : undefined; // aldri arvede navn, som «constructor»
  const avvist = (l, t) => merket(l.avvist, t.id);
  const godkjente = (l, turer = l.turer) => turer.filter(t => !avvist(l, t));
  const TOM = { km10: 0, passKm10: 0, kjoring: 0, passasjer: 0, bom: 0, parkering: 0, mat: 0, overnatting: 0, annet: 0, poster: [], utlegg: 0, forening: 0, sum: 0 };
  /* Kassererens gang: først kontrolleres alt i innsendingen (det som ikke er godkjent, trenger ingen hake), så er den klar til å betales, så er den ferdig. */
  const kontrollert = l => godkjente(l).every(t => merket(l.kontroll, t.id));
  const steg = l => l.utbetalt ? "ferdig" : !kontrollert(l) ? "kontroll" : l.sum.sum ? "betal" : "ferdig";
  const beregnSak = (l, t) => avvist(l, t) ? TOM : beregnTur(t);
  const status = l => l.utbetalt ? "Utbetalt" : l.sum.sum ? "Til utbetaling" : l.avvist && l.turer.length && !godkjente(l).length ? "Ikke godkjent" : "Bare kvittering";
  const sakStatus = (l, t, b) => avvist(l, t) ? "Ikke godkjent" : b.sum ? (l.utbetalt ? "Utbetalt" : "Til utbetaling") : "Bare kvittering";

  const gruppe = n => String(n).replace(/\B(?=(\d{3})+(?!\d))/g, " ");
  /* Summene til den som har sendt inn: det som venter, og det kassereren har merket som utbetalt i året. Samme tall på forsiden og i Excel. */
  const mineSummer = (lister, aar) => { const s = f => lister.filter(f).reduce((n, l) => n + l.sum.sum, 0), venter = s(l => !l.utbetalt), utbetalt = s(l => (l.utbetalt || "").startsWith(String(aar))); return { venter, utbetalt, sammen: venter + utbetalt }; };
  const visKr = o => gruppe(Math.floor(o / 100)) + "," + String(o % 100).padStart(2, "0") + " kr";
  const visKm = k => gruppe(Math.floor(k / 10)) + (k % 10 ? "," + (k % 10) : "") + " km";
  const visDato = d => d ? d.slice(8, 10) + "." + d.slice(5, 7) + "." + d.slice(0, 4) : "";

  /* Året et bilag hører til er året pengene går ut. Skal ingenting utbetales (foreningens kort, eller allerede fått pengene): datoen på kvitteringen. Skal noen ha penger: året det sendes inn.
     Alle bilagene i en liste er fra samme år, se aarsvis(). */
  const fastAar = (t, innsendt) => (t && t.type === "utlegg" && !utbetales(t) ? t.avreise : innsendt).slice(0, 4);
  /* År der kassereren har gjort regnskapet ferdig: { "2026": { dato, av } }. De er låst. Kommer en gammel kvittering etterpå, hører den til året den sendes inn, og det lagres på listen (bokaar). */
  let ferdige = {};
  const settFerdige = f => { ferdige = f || {}; };
  const bilagsaar = (t, innsendt) => { const a = fastAar(t, innsendt); return ferdige[a] ? innsendt.slice(0, 4) : a; };
  const medBokaar = l => { const a = bilagsaar(l.turer?.[0], l.innsendt); return a === aar(l) ? l : { ...l, bokaar: a }; };
  /* Året som låser listen, eller "". Både året den hører til, og året den ble betalt. */
  const laastAv = l => [aar(l), (l.utbetalt || "").slice(0, 4)].find(a => ferdige[a]) || "";
  /* Hvem pengene går til: kortets eier når et annet kort er brukt, ellers den som sendte inn. */
  const mottaker = l => l.mottaker || l.person;
  /* Kjøring: annenKonto = true, så går pengene til kortEier/kortKonto. */
  const annenMottaker = t => !!t && (t.type === "utlegg" ? t.kort === "annet" : t.annenKonto === true);
  const mottakerFor = t => annenMottaker(t) ? { navn: t.kortEier.trim(), konto: visKonto(t.kortKonto) } : null;
  const mottakerNokkel = x => x ? x.navn.toLowerCase() + "|" + x.konto : "";
  /* Store bunker deles, så hver innsending er grei å lese og hente. */
  const iBunker = turer => { const ut = [[]]; let bilder = 0, vekt = 0; for (const t of turer) { const k = t.kvitteringer || [], n = k.length, v = k.reduce((s, x) => s + (x.blob?.size || 0), 0); if (ut.at(-1).length >= 50 || (ut.at(-1).length && (bilder + n > 100 || vekt + v > 100 * 1048576))) { ut.push([]); bilder = vekt = 0; } ut.at(-1).push(t); bilder += n; vekt += v; } return ut; };
  /* Én innsending per år og per mottaker. */
  const delOpp = (turer, innsendt) => aarsvis(turer, innsendt).flatMap(del => { const m = new Map(); for (const t of del) { const x = mottakerFor(t), k = mottakerNokkel(x); if (!m.has(k)) m.set(k, { turer: [], mottaker: x }); m.get(k).turer.push(t); } return [...m.values()].sort((a, b) => !!a.mottaker - !!b.mottaker).flatMap(d => iBunker(d.turer).map(turer => ({ ...d, turer }))); });
  const aar = l => l.bokaar || fastAar(l.turer?.[0], l.innsendt);
  const aarsvis = (turer, innsendt) => [...new Set(turer.map(t => bilagsaar(t, innsendt)))].sort().map(a => turer.filter(t => bilagsaar(t, innsendt) === a));
  /* Hører listen til i Excel-boken for dette året? Alt fra det året, og det fra tidligere år som ikke var betalt da året begynte. */
  const iBok = (l, bok) => aar(l) === String(bok) || (aar(l) < String(bok) && (l.utbetalt ? l.utbetalt.slice(0, 4) >= String(bok) : !!l.sum.sum));

  /* Administratorer velges under Personer. Bare den med adresse hos forbundet, eller som har logget inn før, teller, ellers kunne alle bli stengt ute.
     Er ingen valgt, gjelder adressene i oppsettet. Er kontoen kjent, må den stemme; en endret e-postadresse gir da ingen tilgang. */
  const liten = t => String(t || "").trim().toLowerCase(), harAdresse = (p, domene) => { const d = liten(p.epost).split("@")[1] || ""; return !domene || d === domene || d.endsWith("." + domene); };
  const kanAdmin = (p, domene) => !!p.bruker || (!!p.epost && harAdresse(p, domene)), gyldigAdmin = (p, domene) => Array.isArray(p.roller) && p.roller.includes("Administrator") && kanAdmin(p, domene);
  const sammeBruker = (p, meg) => p.bruker ? p.bruker === meg.id : !!p.epost && liten(p.epost) === liten(meg.epost);
  const erAdmin = (alle, meg, { faste, domene }) => { const a = alle.filter(p => gyldigAdmin(p, domene)); return a.length ? a.some(p => sammeBruker(p, meg)) : faste.includes(liten(meg.epost)); };

  return { kanAdmin, gyldigAdmin, sammeBruker, erAdmin, SATSER, settSatser, frysSats, nySats, utenSats, manglerSats, forrigeSats, bekreftSats, avvist, godkjente, kontrollert, steg, beregnSak, sakStatus, betaltMed, utbetales, mottaker, mottakerFor, mottakerNokkel, delOpp, aar, aarsvis, iBok, km, ore, valgfriOre, sats, erUtlegg, erTapt, slag, timer, visTimer, beregnTur, beregnListe, rettefelt, rett, rettetTekst, tidligere, naa, visInnsendt, visKonto, kontofeil, poststed, postdeler, telefon, saker, bilagsaar, settFerdige, medBokaar, laastAv, bilag, bilagene, bilagsfil, medDato, ord, status, visKr, mineSummer, visKm, visDato };
});
