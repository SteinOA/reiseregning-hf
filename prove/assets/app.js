/* Reiseregning – skjermbildene. */
"use strict";
const B = Beregning, $ = id => document.getElementById(id);
const idag = () => B.naa().dato;
const el = (tag, egenskaper = {}, ...barn) => { const e = Object.assign(document.createElement(tag), egenskaper); e.append(...barn); return e; };
let meldTid; // vanlige meldinger forsvinner av seg selv, feil blir stående
const meld = (t, feil, angre) => { clearTimeout(meldTid); $("melding").textContent = t || ""; if (t && angre) $("melding").append(el("button", { type: "button", className: "btn", textContent: "Angre", onclick: angre })); $("melding").className = feil ? "feil" : ""; if (t && !feil) meldTid = setTimeout(meld, angre ? 20000 : 6000); };
const antall = (n, en, flere) => n + " " + (n === 1 ? en : flere);
let kassererIListen = false, adminIListen = null; // null: listen er ikke lest ennå
const ADMIN = { faste: OPPSETT.kasserere, domene: OPPSETT.kontoer }, meg_ = () => ({ id: M365.id(), epost: M365.epost(), navn: M365.navn() });
const erAdmin = () => adminIListen ?? M365.erKasserer(), erKasserer = () => erAdmin() || kassererIListen;
/* Roller under Personer. Bare administrator kan endre dem. Administrator: alt kassereren kan, og gir verv og tilgang. Kasserer: alt på kassererens side. Revisor har ikke tilgang, men får Excel-arket av kassereren.
   De andre rollene viser bare hvem som er hva, og gir ingen ekstra tilgang. */
const ROLLER = ["Leder", "Nestleder", "Kasserer", "Sekretær", "Styremedlem", "Varamedlem", "Medlem", "Administrator"];
const roller = p => (Array.isArray(p.roller) ? p.roller : p.rolle ? [p.rolle] : p.kasserer === true ? ["Kasserer"] : []).filter(r => ROLLER.includes(r)); // én person kan ha flere roller
const erKassRolle = p => roller(p).includes("Kasserer"), kanSe = () => erKasserer();
const erMeg = p => (p.epost || "").toLowerCase() === M365.epost();
/* ===== Føre for en utenforstående ===== Kassereren bruker de vanlige skjemaene, men alt havner i mappen til den utenforstående. Linjen øverst viser hvem det gjelder. */
let nyttLager, hovedLager, forPerson = null, senderInn = false;
const FOR = "forPerson", husk = v => { try { v ? sessionStorage.setItem(FOR, v) : sessionStorage.removeItem(FOR); } catch { /* uten lagring må man bare velge personen på nytt */ } };
const kanForesFor = p => !!p.id && erKasserer() && !(p.epost && harKonto(p.epost));
const manglerFor = p => [["adresse", p.adresse], ["postnummer og sted", B.poststed(p.poststed)], ["gyldig kontonummer", p.konto && !B.kontofeil(p.konto)]].filter(([, ok]) => !ok).map(([n]) => n);
function byttTil(p) {
  hovedLager ||= Lager; forPerson = p; Lager = nyttLager(p.ute, { navn: p.navn, adresse: p.adresse, poststed: p.poststed, telefon: p.telefon || "", konto: p.konto }); husk(p.id);
  $("forlinje").hidden = false; $("forTekst").textContent = "Du fører for " + p.navn + ". Legg ved kvitteringene og e-posten kravet kom i.";
}
function sluttFor() { if (!forPerson) return; Lager = hovedLager; forPerson = null; husk(); $("forlinje").hidden = true; }
async function forFor(p) {
  const m = manglerFor(p); if (m.length) { visPerson(p); $("folkFeil").textContent = "Fyll ut dette før du kan føre for personen: " + m.join(", ") + "."; return; }
  try { byttTil(await Lager.uteMappe(p.id)); gaTil("#/"); } catch (e) { meld(e.message, true); }
}
// Lastes siden på nytt midt i, fortsetter man med samme person, så ingenting føres på feil person.
async function fortsettFor() {
  let id; try { id = sessionStorage.getItem(FOR); } catch { return; } if (!id) return;
  const p = erKasserer() && (await Lager.personer().catch(() => [])).find(x => x.id === id); if (p && p.ute && kanForesFor(p) && !manglerFor(p).length) byttTil(p); else { husk(); if (/^#\/(tur|utlegg|tapt|send)/.test(location.hash)) history.replaceState(null, "", "#/"); }
}
$("forSlutt").onclick = () => { location.hash = "#/kasserer"; };
/* E-post som går av seg selv fra kassererens egen konto: til utenforstående når alt i innsendingen er kontrollert, og til alle når det er merket som betalt. PDF-en som legges ved, har bare slutten av kontonummeret. */
const skalVarsles = l => !!l && !!l.sum.sum && (!!l.utbetalt || (!!l.foertAv && B.steg(l) === "betal"));
// Er adressen til en utenforstående rettet i personlisten, gjelder den nye, også for krav som er ført fra før.
const medAdresse = async lister => { if (!lister.some(l => l?.foertAv)) return lister; const p = await Lager.personer(); return lister.map(l => l?.foertAv ? { ...l, epost: p.find(x => x.ute === l.eier)?.epost || l.epost } : l); };
async function varsle(lister, paaNytt) {
  const sendt = [], feil = [], vis = [];
  for (const l of await medAdresse(lister)) if (skalVarsles(l)) {
    const felt = l.utbetalt ? "kvittert" : "varslet", v = { dato: idag(), av: M365.epost(), til: l.epost, sum: l.sum.sum, ...(l.utbetalt ? { betalt: l.utbetalt } : {}) }; if (!paaNytt && l[felt]?.sum === v.sum && l[felt].betalt === v.betalt) continue;
    const navn = l.person.navn; if (!l.epost) { feil.push(navn + " har ingen e-postadresse. Gi beskjed på en annen måte."); continue; }
    if (!M365.harPost()) { feil.push(navn + " fikk ikke e-post, for kontoen din kan ikke sende fra appen."); continue; }
    let tatt; try {
      tatt = await Lager.settVarslet(l.id, v, paaNytt, felt); if (!tatt) continue;
      const b64 = await somVedlegg(await nyUtgavePdf(Epost.skjult(l), l, l.pdf)), e = Epost.tilUtbetaling(l, M365.navn(), OPPSETT.lag, !!b64, OPPSETT.farge);
      await M365.graf("POST", "/me/sendMail", { kropp: { saveToSentItems: true, message: { subject: e.emne, body: { contentType: "HTML", content: e.html }, toRecipients: [{ emailAddress: { address: l.epost } }], attachments: b64 ? [{ "@odata.type": "#microsoft.graph.fileAttachment", name: l.filnavn, contentType: "application/pdf", contentBytes: b64 }] : [] } } });
      sendt.push(navn); vis.push({ til: l.epost, e });
    } catch (x) { if (tatt) await Lager.settVarslet(l.id, null, false, felt).catch(() => {}); feil.push(`E-posten til ${navn} ble ikke sendt. Falt nettet ut, ser du i «Sendte elementer» i Outlook om den likevel gikk. Åpne ellers bilaget og trykk «Send e-posten». ${x.message}`); }
  }
  // Listen og detaljene ble tegnet før e-posten gikk. Uten dette står det «ikke sendt», og da kunne den blitt sendt to ganger.
  if (sendt.length && !$("kasserer").hidden) {
    await kasserer(true); const id = bred.matches ? vistId : $("sendtVindu").open && lister.length === 1 && lister[0].id, ny = id && lister.some(l => l && l.id === id) && (await Lager.lister()).find(l => l.id === id); if (ny) visSendt(ny);
  }
  if (M365.prove && vis.length) { const [{ til, e }, ...andre] = vis; await spor("Slik blir e-posten", `Dette er prøvesiden, så ingenting er sendt. I den ferdige appen går denne av seg selv til ${til}:\n\n${e.emne}\n\n${e.tekst}${andre.length ? "\n\nDet går én e-post for hver innsending, så det sendes også " + andre.length + " til: " + andre.map(x => x.e.emne + " (" + x.til + ")").join(", ") + "." : ""}`, "OK"); }
  if (feil.length) await spor("Ikke alle fikk e-post", feil.join("\n"), "OK");
  return sendt.length && !M365.prove ? "E-post er sendt til " + sendt.join(", ") + ". " : "";
}
let Lager, tur = null, endret = false, sisteHash = "#/", nesteMelding = "", nesteAngre = null, urler = [];
const blobUrl = b => { const u = URL.createObjectURL(b); urler.push(u); return u; };

$("logo").src = OPPSETT.logo.fil; $("logo").alt = OPPSETT.logo.tekst; document.title = OPPSETT.navn; document.querySelector('meta[name="apple-mobile-web-app-title"]').content = OPPSETT.kortnavn; $("testlinje").hidden = !OPPSETT.test; $("annetValg").hidden = $("tAnnenValg").hidden = !OPPSETT.annetKort;
if (OPPSETT.farge) { for (const [n, f] of Object.entries({ "--blaa": OPPSETT.farge, "--melding": OPPSETT.farge, ...OPPSETT.stil })) document.documentElement.style.setProperty(n, f); document.querySelector("meta[name=theme-color]").content = OPPSETT.farge; } // lagets egen hovedfarge
$("nyTapt").hidden = !OPPSETT.tapt; for (const id in OPPSETT.tekster || {}) $(id).textContent = OPPSETT.tekster[id]; // egne eksempler for laget

/* ===== Sider (egen adresse per side, så tilbakeknappen på mobilen virker) ===== */
async function vis() {
  const h = location.hash || "#/";
  if (senderInn && h !== sisteHash) { history.replaceState(null, "", sisteHash); return; } // midt i en innsending kan man ikke bytte side eller person
  if (endret && h !== sisteHash) {
    history.replaceState(null, "", sisteHash); // bli i skjemaet til spørsmålet er besvart
    const svar = await spor("Vil du lagre " + (/\/ny(\?|$)/.test(sisteHash) ? "det du har skrevet?" : "endringen?"), "", "Lagre", "Ikke lagre");
    if (svar === "ja") return lagre(h);
    if (svar === "nei") { endret = false; location.replace(h); }
    return;
  }
  if (forPerson && /^#\/(kasserer|meg|veiledning)/.test(h)) sluttFor();
  sisteHash = h; meld(nesteMelding || "Henter …"); const hilsen = nesteMelding, angre = nesteAngre; nesteMelding = ""; nesteAngre = null; let sagt = hilsen, forst = "";
  urler.forEach(u => URL.revokeObjectURL(u)); urler = [];
  const [side, id] = h.split("?")[0].slice(2).split("/"), fraLenke = new URLSearchParams(h.split("?")[1] || "");
  let navn = ["tur", "utlegg", "meg", "send", "kasserer", "veiledning"].includes(side) ? side : side === "tapt" && OPPSETT.tapt ? "utlegg" : "hjem";
  try {
    if (navn === "send" && !(await Lager.turer()).length) navn = "hjem";
    if (navn === "send" && !forPerson) { const p = await Lager.person(); if (!p || !B.poststed(p.poststed) || !B.telefon(p.telefon)) { navn = "meg"; sagt = ""; forst = p ? (B.poststed(p.poststed) ? "Telefonnummeret" : "Postnummeret") + " ditt mangler. Skriv det inn, så kan du sende inn." : "Fyll ut dette først. Så kan du sende inn."; } }
    if (["tur", "utlegg"].includes(navn) && !(await hentTur(id, side, fraLenke))) { navn = "hjem"; sagt = fraLenke.get("ref") ? "Denne turen er allerede sendt inn." : "Den finnes ikke lenger."; history.replaceState(null, "", "#/"); sisteHash = "#/"; }
    $("megForst").textContent = forst; // blir stående øverst til man har lagret
    await { hjem, tur: () => visTur(id, fraLenke), utlegg: () => visUtlegg(id), meg, send: visSend, kasserer, veiledning }[navn]();
    if (sisteHash !== (location.hash || "#/")) return; // brukeren har gått videre imens
    meld(sagt, false, sagt === hilsen ? angre : null);
  } catch (e) { meld(e.message, true); }
  for (const s of document.querySelectorAll("main>section")) s.hidden = s.id !== navn;
  for (const a of document.querySelectorAll("nav a")) {
    if (a.getAttribute("href") === "#/" + (navn === "hjem" ? "" : navn)) a.setAttribute("aria-current", "page"); else a.removeAttribute("aria-current");
  }
  scrollTo(0, 0); $(navn).querySelector("h1").focus({ preventScroll: true });
  if (navn === "hjem") { visUtbetalt(mineSendte); mineSendte = []; }
}
// Siden man kommer fra, byttes ut. Tilbakeknappen går da ikke til et skjema som alt er lagret eller slettet.
const gaTil = (h, melding = "", angre = null) => { senderInn = false; nesteMelding = melding; nesteAngre = angre; if ((location.hash || "#/") === h) vis(); else location.replace(h); };
/* Spørsmål i appens eget vindu. Gir "ja", "nei" eller null når man lukker uten å velge. */
let svarPaa = null;
function spor(tittel, tekst, ja, nei, farlig) {
  if (svarPaa) svarPaa(null);
  return new Promise(ok => {
    const d = $("sporsmal"), knapp = (t, svar, klasse) => el("button", { type: "button", className: "btn " + klasse, textContent: t, onclick: () => svarPaa(svar) });
    svarPaa = svar => { svarPaa = null; d.close(); ok(svar); };
    $("sporTittel").textContent = tittel; $("sporTekst").textContent = tekst;
    $("sporKnapper").replaceChildren(...(farlig ? [knapp(nei, "nei", "hoved"), knapp(ja, "ja", "fare")] : [knapp(ja, "ja", "hoved"), ...(nei ? [knapp(nei, "nei", "")] : [])]));
    d.showModal();
  });
}
$("sporsmal").addEventListener("cancel", e => { e.preventDefault(); svarPaa(null); });
addEventListener("beforeunload", e => { if (endret) e.preventDefault(); });

/* ===== Mine turer ===== */
function turRad(t, apnes) {
  const b = B.beregnTur(t), k = t.kvitteringer.length;
  const datoer = B.visDato(t.avreise) + (t.hjemkomst !== t.avreise ? "–" + B.visDato(t.hjemkomst) : "");
  const under = B.erTapt(t) ? [datoer, "Tapt arbeidsfortjeneste", B.visTimer(t.timer)] : B.erUtlegg(t) ? [datoer, t.formal] : [datoer, t.fra + " – " + t.til, B.visKm(b.km10)]; if (k) under.push(antall(k, "kvittering", "kvitteringer")); if (b.forening) under.push(B.betaltMed(t) + ", utbetales ikke"); if (t.kort === "annet" || t.annenKonto) under.push("Utbetales til " + t.kortEier); if (t.slettet) under.push("Slettet " + B.visDato(t.slettet));
  const inn = [el("div", { className: "mid" }, el("strong", { textContent: t.arrangement }), el("small", { textContent: under.join(" · ") })), el("span", { className: "belop", textContent: B.visKr(b.sum || b.forening) })];
  return el("li", {}, apnes ? el("button", { type: "button", className: "rad", onclick: () => visKladd(t) }, ...inn) : el("div", { className: "rad" }, ...inn));
}
const hentTurer = async () => (await Lager.turer()).sort((a, b) => b.avreise.localeCompare(a.avreise));
const innhold = l => { const k = l.turer.filter(B.erTapt).length, u = l.turer.filter(B.erUtlegg).length - k, t = l.turer.length - u - k; return [t && antall(t, "tur", "turer"), u && antall(u, "kvittering", "kvitteringer"), k && "tapt arbeidsfortjeneste", l.tillegg && l.tillegg.length + " lagt til senere"].filter(Boolean).join(", "); };
const merke = l => el("span", { className: "merke" + (l.utbetalt || !l.sum.sum ? " ok" : ""), textContent: B.status(l) + (l.utbetalt ? " " + B.visDato(l.utbetalt) : "") });
const seKnapp = l => el("button", { type: "button", className: "btn", textContent: "Se hva som er sendt", onclick: () => visSendt(l) });
/* Stort vindu oppå appen. Tilbake-knappen på telefonen lukker vinduet, ikke appen. */
/* Det som er sendt, vises som vanlig tekst fra listen. Kvitteringsbildene hentes ut av PDF-en, så de ikke må lagres to ganger.
   Vises i vinduet, eller ved siden av tabellen når kassereren sitter på PC. */
const minTittel = l => B.saker(l.turer).map(t => t.arrangement).join(", ") || "Sendt " + B.visInnsendt(l); // den som har sendt inn, kjenner igjen hva det var, ikke nummeret
const sendtTittel = l => $("kasserer").hidden ? minTittel(l) : B.bilagene(l) ? "Bilag " + B.bilagene(l) : "Sendt " + B.visInnsendt(l);
let vistId = ""; // innsendingen som vises til høyre, så raden er merket også når listen lages på nytt
function visSendt(l) {
  if (!$("kasserer").hidden && bred.matches && vistId !== l.id) { vistId = l.id; for (const r of document.querySelectorAll("#kassererdel .trykkbar, #innsendte tbody tr")) r.classList.toggle("valgt", !!r.saker?.includes(l.id)); } // bare merkingen, så haker som er satt, blir stående
  let pdf, bilder; const aapnede = [], aapne = (b, aapent) => { const v = vedleggene(b, aapent); aapnede.push(v); return v; }, hentPdf = () => pdf ||= Lager.hentPdf(l), kr = B.visKr, boks = $("kasserer").hidden || !bred.matches ? null : $("detalj");
  const hosKasserer = !$("kasserer").hidden, deler = [rader([["Sendt av", l.person.navn + (hosKasserer && l.epost ? " (" + l.epost + ")" : "")], ...(l.foertAv ? [["Ført av", l.foertAv + " for " + l.person.navn]] : []), ["Sendt", B.visInnsendt(l)], ["Status", B.status(l) + (l.utbetalt ? " " + B.visDato(l.utbetalt) : "")], ["Sum", kr(l.sum.sum)], ["Skal ikke utbetales", l.sum.forening && kr(l.sum.forening)]])];
  const pdfKnapper = () => [el("button", { type: "button", className: "btn", textContent: "Åpne PDF", onclick: () => bred.matches ? iNettleser(hentPdf()) : visStort(sendtTittel(l), [{ type: "application/pdf", hent: hentPdf }]) }),
    el("button", { type: "button", className: "btn", textContent: "Last ned PDF", onclick: async e => { const k = e.currentTarget; k.disabled = true; try { lastNed(new Blob([await hentPdf()], { type: "application/pdf" }), l.filnavn || "Reiseregning.pdf"); } catch (f) { await spor("PDF-en ble ikke lastet ned", f.message, "OK"); } finally { k.disabled = false; } } })], ensak = B.saker(l.turer).length === 1;
  if (!hosKasserer && B.bilagene(l)) deler.push(el("p", { className: "hint", textContent: "Nummer hos kassereren: " + B.bilagene(l) }));
  const mld = l.utbetalt ? l.kvittert : l.varslet, hvaMld = l.utbetalt ? "Kvittering på e-post" : "E-post om utbetaling";
  if (hosKasserer && skalVarsles(l) && erKasserer() && !B.laastAv(l) && (l.epost || l.foertAv)) deler.push(el("p", { className: "hint", textContent: mld ? `${hvaMld} er sendt til ${mld.til} ${B.visDato(mld.dato)}.` : `${hvaMld} er ikke sendt${l.epost ? " til " + l.epost : ""}.` }), el("div", { className: "handlinger" }, el("button", { type: "button", className: "btn", textContent: mld ? "Send e-posten på nytt" : "Send e-posten", onclick: async e => { e.currentTarget.disabled = true; const t = await varsle([l], true); await kasserer(true); const ny = (await Lager.lister()).find(x => x.id === l.id); if (ny) visSendt(ny); meld(t); } })));
  if (!ensak) deler.push(el("div", { className: "handlinger" }, ...pdfKnapper())); // flere bilag: PDF-knappene øverst
  if (B.laastAv(l) && !$("kasserer").hidden) deler.push(el("p", { className: "hint", textContent: `Regnskapet for ${B.laastAv(l)} er ferdig og låst, så dette kan ikke endres.` }));
  const venter = (sak, k) => ({ navn: k.navn, type: k.type, hent: async () => (await Lager.medFiler({ id: sak, kvitteringer: [{ ...k }] })).kvitteringer[0].blob });
  let nr = 0; // lister uten bilagsnummer har vedlegg 1, 2, 3 …
  B.saker(l.turer).forEach((t, i) => {
    const bilag = B.bilag(l, i), n = t.kvitteringer.length; deler.push(el("h3", { textContent: (hosKasserer && bilag ? B.medDato(bilag, t.avreise) + " · " : ensak ? "" : i + 1 + ". ") + B.slag(t) }), opplysninger(t, true));
    for (const r of (l.rettelser || []).filter(r => r.sak === t.id)) deler.push(el("p", { className: "rettet", textContent: `${B.rettetTekst(r)} av ${r.av} ${B.visDato(r.dato)}. Grunn: ${r.grunn}` }));
    const ikke = B.avvist(l, t); if (ikke) deler.push(el("p", { className: "rettet ikke", textContent: `Ikke godkjent av ${ikke.av} ${B.visDato(ikke.dato)}. Skal ikke utbetales. Grunn: ${ikke.grunn}` }));
    // Knappene står over kvitteringsbildet, to i bredden, så kassereren slipper å bla forbi bildet.
    const laast = B.laastAv(l), kass = !laast && !$("kasserer").hidden && erKasserer(), forst = [!laast && l.eier === M365.epost() && tilleggKnapp(l, t), kass && kontrollFelt(l, t)].filter(Boolean);
    if (forst.length) deler.push(el("div", { className: "handlinger" }, ...forst));
    const rad = [kass && !l.utbetalt && !ikke && rettFelt(l, t), kass && !l.utbetalt && avvisFelt(l, t), ...(ensak ? pdfKnapper() : [])].filter(Boolean); // Rett beløpet, Åpne PDF, Last ned PDF
    if (rad.length) deler.push(el("div", { className: "handlinger" }, ...rad));
    t.kvitteringer.forEach((k, j) => {
      if (k.fil && !t.nr) { if (n > 1) deler.push(el("p", { textContent: `Kvittering ${j + 1} av ${n}` })); return deler.push(venter(t.id, k)); } // ikke hentet av kassereren ennå: bildet slik det ble sendt inn
      const merke = t.nr ? `${t.nr}/${j + 1}` : bilag ? bilag + (n > 1 ? String.fromCharCode(97 + j) : "") : String(++nr); if (n > 1) deler.push(el("p", { textContent: `${B.erTapt(t) ? "Kvittering fra arbeidsgiver" : "Kvittering"} ${j + 1} av ${n}` }));
      deler.push({ navn: k.navn, sider: async aapent => (await (bilder ||= aapne(hentPdf(), aapent))).get(merke, k.type) });
    });
    for (const x of (l.tillegg || []).filter(x => x.sak === t.id)) deler.push(el("h3", { textContent: `${hosKasserer && x.nr ? x.nr + " · lagt" : "Lagt"} til ${B.visDato(x.dato)}` }),
      !x.nr ? venter(t.id, x) :      { navn: x.navn, sider: async aapent => (await aapne(Lager.hentPdf(x), aapent)).get(x.nr, x.type) });
  });
  const ferdig = boks ? fyll(boks, [el("h2", { textContent: sendtTittel(l) }), ...deler]) : visStort(sendtTittel(l), deler); if (boks) boks.scrollTop = 0;
  ferdig.then(async () => { for (const b of aapnede) (await b.catch(() => null))?.lukk(); });
}
function lastNed(blob, navn) { if (/pdf/.test(blob.type) || /\.pdf$/i.test(navn)) { blob = new Blob([blob], { type: "application/pdf" }); navn = String(navn).replace(/["*:<>?/\\|]/g, "-").replace(/(\.pdf)?$/i, ".pdf"); } const u = URL.createObjectURL(blob); el("a", { href: u, download: navn }).click(); setTimeout(() => URL.revokeObjectURL(u), 60000); }
// PC: nettleserens egen PDF-leser i ny fane. Fanen må åpnes i selve klikket, ellers stopper nettleseren den.
async function iNettleser(pdf) {
  const fane = open("", "_blank"); if (!fane) return spor("PDF-en ble ikke åpnet", "Nettleseren stoppet den nye fanen. Bruk «Last ned PDF».", "OK");
  try { const u = URL.createObjectURL(new Blob([await pdf], { type: "application/pdf" })); fane.location.replace(u); setTimeout(() => URL.revokeObjectURL(u), 600000); } catch (e) { fane.close(); await spor("PDF-en ble ikke åpnet", e.message, "OK"); }
}
/* Kassererens hake. Ett trykk setter den på; for å ta den bort må man svare på et spørsmål. */
function kontrollFelt(l, t) {
  const boks = el("div", { className: "kontroll" }), k = (l.kontroll || {})[t.id];
  const lagre = async paa => {
    for (const b of boks.querySelectorAll("button")) b.disabled = true;
    try { l = await Lager.settKontroll(l.id, t.id, paa, idag(), M365.epost()) || (await Lager.lister()).find(x => x.id === l.id); boks.replaceWith(kontrollFelt(l, t)); await kasserer(true); Lager.lagOversikt().catch(() => {}); if (paa) { const s = await varsle([l]); if (s) meld(s); } }
    catch (e) { for (const b of boks.querySelectorAll("button")) b.disabled = false; await spor("Haken ble ikke lagret", e.message, "OK"); }
  };
  if (!k) boks.append(el("button", { type: "button", className: "btn", textContent: "☐ Merk som kontrollert", onclick: () => lagre(true) }));
  else boks.append(el("strong", { textContent: `✓ Kontrollert ${B.visDato(k.dato)}` }), el("small", { textContent: k.av }),
    el("button", { type: "button", className: "lenke", textContent: "Fjern haken", onclick: async () => { if (await spor("Fjerne haken?", "Bilaget er merket som kontrollert. Det blir notert at haken er fjernet.", "Ja, fjern haken", "Nei, behold", true) === "ja") lagre(false); } }));
  return boks;
}
/* Kassereren retter det som er feil på ett bilag. Hvert bilag har sin egen knapp. På en kjøring rettes kilometer, bom og annet hver for seg, og summen regnes ut på nytt.
   Det gamle og grunnen blir stående, så revisor ser hva som er rettet. */
function rettFelt(l, t) {
  const hva = B.erTapt(t) ? "kravet" : B.erUtlegg(t) ? "beløpet" : "kjøringen";
  return el("button", { type: "button", className: "btn rett", textContent: "Rett " + hva, onclick: async () => {
    const felter = B.rettefelt(t).map(f => ({ ...f, inn: el("input", { inputMode: "decimal", autocomplete: "off", maxLength: 12, value: f.verdi, onfocus: e => e.target.select() }) })), grunn = el("input", { autocomplete: "off", maxLength: 300, placeholder: "For eksempel: lest feil på kvitteringen" });
    const sum = el("p", { className: "nySum" }), feil = el("p", { className: "advarsel" }), verdier = () => Object.fromEntries(felter.map(f => [f.felt, f.inn.value])), tall = x => { const b = B.beregnTur(x); return b.sum || b.forening; };
    feil.setAttribute("role", "alert"); sum.setAttribute("aria-live", "polite");
    const regn = () => { try { sum.textContent = "Sum: " + B.visKr(tall(t)) + " → " + B.visKr(tall(B.rett(t, verdier()).tur)); } catch (e) { sum.textContent = e.message; } };
    const rad = (navn, inn) => el("label", {}, el("span", { textContent: navn }), inn), boks = el("div", { className: "rettboks" }, ...felter.map(f => rad(f.enhet === "kr" && !f.navn.startsWith("Kroner") ? f.navn + " (kroner)" : f.navn, f.inn)), sum, rad("Grunnen til rettelsen", grunn), feil);
    // Var passasjeren med hele turen, følger kilometerne med når turen rettes, til de skrives for seg.
    const hele = felter.filter(f => /^pass/.test(f.felt) && !String(t.passasjerer[f.felt.slice(4)].km || "").trim());
    boks.oninput = e => { const km = felter.find(f => f.felt === "km"); if (km && e.target === km.inn) hele.forEach(f => { f.inn.value = km.inn.value; }); else if (hele.some(f => f.inn === e.target)) hele.splice(hele.findIndex(f => f.inn === e.target), 1); regn(); }; regn();
    for (;;) { // er noe feil, åpnes vinduet igjen med det som er skrevet
      const svar = spor("Rette " + hva + "?", `${t.nr ? "Bilag " + t.nr + ", " : ""}${t.arrangement}. Endre bare det som er feil. Det gamle og grunnen blir stående, så revisor ser hva som er rettet.`, "Lagre rettelsen", "Avbryt"); $("sporTekst").append(boks);
      if (await svar !== "ja") return;
      try { feil.textContent = !B.rett(t, verdier()).rettet.length ? "Ingenting er endret ennå." : !grunn.value.trim() ? "Skriv grunnen til rettelsen." : ""; } catch (e) { feil.textContent = e.message; }
      if (!feil.textContent) break;
    }
    try {
      const endret = Object.fromEntries(felter.filter(f => /^pass/.test(f.felt) || f.inn.value.trim() !== f.verdi.trim()).map(f => [f.felt, f.inn.value])), ny = await Lager.rettBelop(l.id, t.id, endret, grunn.value.trim(), idag(), M365.epost(), B.beregnListe);
      if (ny) await nyePdfer(ny, l, t.id).catch(f => spor("PDF-en ble ikke oppdatert", "Rettelsen er lagret i appen og i Excel, men PDF-en viser fortsatt det gamle. " + f.message, "OK"));
      Lager.lagOversikt().catch(() => {}); await kasserer(); if (ny) { visSendt(ny); await varsle([ny]); }
    } catch (e) { await spor("Rettelsen ble ikke lagret", e.message, "OK"); }
  } });
}
/* Kassereren merker en tur eller kvittering som ikke godkjent, med grunn. Den står igjen med bilagsnummer, men skal ikke betales. Kan angres. */
function avvisFelt(l, t) {
  const ikke = B.avvist(l, t), hva = B.erUtlegg(t) ? "kvitteringen" : "turen";
  return el("button", { type: "button", className: "btn " + (ikke ? "" : "ikke"), textContent: ikke ? "Godkjenn likevel" : "Ikke godkjent", onclick: async () => {
    let grunn = null, tilEpost = "";
    if (ikke) { if (await spor("Godkjenne likevel?", `${B.visKr(B.beregnTur(t).sum)} kommer tilbake under «Til utbetaling».`, "Ja, godkjenn", "Nei, avbryt") !== "ja") return; }
    else {
      const felt = el("textarea", { ariaLabel: "Grunnen", rows: 4, maxLength: 400, placeholder: "Skriv hvorfor, for eksempel: Dette er ikke foreningens utgift." });
      // Kassereren velger selv om det skal gå en e-post. Den sendes fra kassererens egen konto.
      const adr = M365.harPost() ? l.epost || "" : "", send = el("input", { type: "checkbox", checked: true }), valg = adr ? [el("label", { className: "epostvalg" }, send, el("span", { textContent: `Send forklaringen på e-post til ${l.person.navn} (${adr}). Den går fra din egen e-postkonto.` }))] : [];
      const svar = spor(`Er ${hva} ikke godkjent?`, `Den skal da ikke betales. Bilagsnummeret blir stående, og den som sendte inn, ser grunnen.\n`, "Ikke godkjent", "Avbryt", true); $("sporTekst").append(felt, ...valg);
      if (await svar !== "ja") return; grunn = felt.value.replace(/\s+/g, " ").trim(); if (adr && send.checked) tilEpost = adr; if (!grunn) return spor("Det ble ikke lagret", "Skriv grunnen.", "OK");
    }
    try {
      const ny = await Lager.avvis(l.id, t.id, grunn, idag(), M365.epost(), B.beregnListe);
      if (ny) await nyePdfer(ny, l, t.id).catch(f => spor("PDF-en ble ikke oppdatert", "Det er lagret i appen og i Excel, men PDF-en er ikke endret. " + f.message, "OK"));
      Lager.lagOversikt().catch(() => {}); await kasserer(); if (ny) visSendt(ny);
      if (ny && tilEpost) try {
        const e = Epost.ikkeGodkjent(l, t, grunn, M365.navn(), OPPSETT.lag, l.foertAv ? "" : location.origin + location.pathname, OPPSETT.farge);
        await M365.graf("POST", "/me/sendMail", { kropp: { saveToSentItems: true, message: { subject: e.emne, body: { contentType: "HTML", content: e.html }, toRecipients: [{ emailAddress: { address: tilEpost } }] } } });
        if (M365.prove) await spor("Slik blir e-posten", `Dette er prøvesiden, så ingenting er sendt. I den ferdige appen får ${l.person.navn} denne:\n\n${e.emne}\n\n${e.tekst.replace(/\nÅpne appen: .*\n/, "\n[Knapp: Åpne appen]\n")}`, "OK"); else meld(`Merket som ikke godkjent. ${l.person.navn} har fått e-post. Du finner den under «Sendte elementer» i Outlook.`);
      } catch (e) { await spor("E-posten ble ikke sendt", `Bilaget er merket som ikke godkjent, men ${l.person.navn} fikk ikke e-post. Gi beskjed på en annen måte. ` + e.message, "OK"); }
      if (ny) await varsle([ny]); // var resten kontrollert fra før, er den nå klar til å betales
    } catch (e) { await spor("Det ble ikke lagret", e.message, "OK"); }
  } });
}
/* Etter en rettelse lages PDF-ene på nytt med riktig beløp, og rettelsen står under «Fylles ut av kasserer».
   Sidene med kvitteringene kopieres fra den gamle PDF-en. Den gamle utgaven ligger i versjonsloggen i SharePoint. */
async function nyUtgavePdf(ny, gammel, ref, id) {
  const logo = await bytes(await (await fetch(OPPSETT.logo.fil)).blob()), D = PDFLib.PDFDocument;
  const data = l => ({ org: OPPSETT.lag, test: l.test, person: l.person, mottaker: l.mottaker, foertAv: l.foertAv, turer: l.turer, logo, dato: l.innsendt, klokken: l.klokken, rettelser: l.rettelser, avvist: l.avvist });
  const finn = l => id && l.turer.find(t => t.id === id), gml = await D.load(await (await Lager.hentPdf({ pdf: ref })).arrayBuffer());
  const forside = Number(/^forside (\d+)$/.exec(gml.getSubject() || "")?.[1]) || (await D.load(await ReisePdf.lag(data(gammel), finn(gammel)))).getPageCount(), doc = await D.load(await ReisePdf.lag(data(ny), finn(ny)));
  for (const p of await doc.copyPages(gml, gml.getPageIndices().slice(forside))) doc.addPage(p);
  return new Blob([await doc.save()], { type: "application/pdf" });
}
async function nyePdfer(ny, gammel, sak) {
  const lagNy = async (ref, id) => Lager.byttPdf(ref.id, await nyUtgavePdf(ny, gammel, ref, id), ny);
  await lagNy(ny.pdf);
  const t = ny.turer.find(t => t.id === sak); if (t.pdf) await lagNy(t.pdf, t.id);
}
/* Telefonen spør selv om det skal være kamera, bilder eller fil. */
function tilleggKnapp(l, t) {
  const bilag = t.arrangement, tekst = el("span", { textContent: "Legg til nytt bilag" }), felt = el("input", { type: "file", accept: "image/*,application/pdf,.pdf", ariaLabel: "Legg til nytt bilag på " + bilag });
  felt.onchange = async () => {
    const [fil] = felt.files; felt.value = ""; if (!fil) return;
    try {
      tekst.textContent = "Henter …"; const k = await lesFil(fil), vises = k.type === "image/jpeg" ? el("img", { src: blobUrl(k.blob), alt: "Det nye bilaget" }) : el("strong", { textContent: k.navn });
      const svar = spor(`Legge til dette på «${bilag}»?`, "Det du har sendt inn, endres ikke. Beløpet blir det samme.\n", "Ja, legg til", "Nei, avbryt"); $("sporTekst").append(vises);
      if (await svar !== "ja") return;
      tekst.textContent = "Legger til …"; felt.disabled = true; const { dato, klokken } = B.naa();
      const ny = await Lager.leggTilBilag(l.id, t.id, { navn: k.navn, type: k.type, dato, klokken, blob: k.blob });
      if (!$("hjem").hidden) hjem().catch(() => {}); if (!$("kasserer").hidden) await kasserer(true); if (tekst.isConnected) visSendt($("kasserer").hidden ? ny : (await Lager.lister()).find(x => x.id === l.id) || ny);
      await spor("Bilaget er lagt til", "Kassereren ser det neste gang appen åpnes der.", "OK");
    } catch (e) { await spor("Bilaget ble ikke lagt til", e.message, "OK"); }
    finally { tekst.textContent = "Legg til nytt bilag"; felt.disabled = false; }
  };
  return el("label", { className: "btn pick" }, tekst, felt);
}
/* Ren visning av noe som ikke er sendt inn. Bare «Endre» åpner skjemaet. */
function visKladd(t) {
  const filer = t.kvitteringer.map(k => ({ navn: k.navn, type: k.type, hent: async () => (await Lager.medFiler({ ...t, kvitteringer: [k] })).kvitteringer[0].blob }));
  const utlegg = B.erUtlegg(t), liste = opplysninger(t);
  // Skjemaet tar plassen til vinduet i historikken, så tilbake derfra går til forsiden.
  visStort(t.arrangement, utlegg ? [...filer, liste] : [liste, ...filer], t.slettet
    ? { tekst: "Hent tilbake", gjor: () => { history.back(); hentFram(t.id); } }
    : { tekst: "Endre", gjor: () => { lukkVindu(); location.replace((utlegg ? "#/utlegg/" : "#/tur/") + t.id); } });
}
const rader = r => el("dl", {}, ...r.filter(x => x[1]).map(([n, v]) => el("div", {}, el("dt", { textContent: n }), el("dd", { textContent: v }))));
function opplysninger(t, sendt) { // sendt: leses også av kassereren, derfor ikke «du» og «mitt»
  const b = B.beregnTur(t), kr = B.visKr; return rader(B.erTapt(t)
    ? [["Beløp", kr(b.sum)], ["Gjelder", "Tapt arbeidsfortjeneste"], ["Timer", B.visTimer(t.timer) + " x " + kr(B.ore(t.timelonn))], ["Dato", B.visDato(t.avreise)], ["Hva", t.arrangement], ["Formål", t.formal]]
    : B.erUtlegg(t)
    ? [["Beløp", kr(b.sum || b.forening)], ["Dato", B.visDato(t.avreise)], ["Hva", t.arrangement], ["Formål", t.formal], ["Betalt med", B.betaltMed(t) + (B.utbetales(t) ? "" : ". Utbetales ikke.")], ["Utbetales til", t.kort === "annet" ? t.kortEier + ", konto " + B.visKonto(t.kortKonto) : ""]]
    : [["Beløp", kr(b.sum)], ["Dato", B.visDato(t.avreise) + (t.hjemkomst !== t.avreise ? " – " + B.visDato(t.hjemkomst) : "")], ["Arrangement", t.arrangement], ["Formål", t.formal],
      ["Utbetales til", t.annenKonto ? t.kortEier + ", konto " + B.visKonto(t.kortKonto) : ""],
      ["Rute", [t.fra, t.til, t.turRetur && t.fra].filter(Boolean).join(" – ")], ["Omkjøring", t.omkjoring], ["Kilometer", B.visKm(b.km10) + " x " + kr(b.sats.km)],
      ["Passasjerer", t.passasjerer.map(p => p.navn + (p.km ? " (" + B.visKm(B.km(p.km)) + ")" : " (hele turen)")).join(", ")],
      ["Kjøring", kr(b.kjoring)], ["Tillegg for passasjerer", b.passasjer && kr(b.passasjer)], ...b.poster.map(([n, v]) => [n, kr(v)])]);
}
/* deler: ferdige elementer, eller filer { type, hent, navn } / { navn, sider } som hentes og tegnes etter tur. valg: knappen øverst, { tekst, gjor }. */
function visStort(tittel, deler, valg) {
  $("sendtTittel").textContent = tittel; $("storHint").hidden = deler.every(d => d instanceof Node);
  $("endreSendt").hidden = !valg; if (valg) { $("endreSendt").textContent = valg.tekst; $("endreSendt").onclick = valg.gjor; }
  const ferdig = fyll($("sider"), deler);
  if (!$("sendtVindu").open) { history.pushState({ vindu: 1 }, ""); $("sendtVindu").showModal(); laasZoom(true); } $("sider").scrollTop = 0; return ferdig;
}
const tom = boks => { boks.visning = (boks.visning || 0) + 1; boks.style.removeProperty("--zoom"); boks.replaceChildren(); return boks.visning; };
async function fyll(boks, deler) {
  const nr = tom(boks), aapent = () => nr === boks.visning, plasser = deler.map(d => d instanceof Node ? d : el("p", { textContent: "Henter …" })); boks.append(...plasser);
  for (const [i, d] of deler.entries()) {
    if (d instanceof Node) continue;
    const legg = n => { if (aapent()) plasser[i].before(n); };
    try {
      if (d.sider) for (const c of await d.sider(aapent)) { c.setAttribute("aria-label", d.navn); legg(c); }
      else await tegn(await d.hent(), d, legg, aapent);
    } catch (e) { legg(el("p", { textContent: "Dette kunne ikke vises nå. Prøv igjen litt senere." })); }
    if (!aapent()) return;
    plasser[i].remove();
  }
}
async function aapnePdf(blob) {
  const pdfjs = await import("./pdfjs.min.js"); pdfjs.GlobalWorkerOptions.workerSrc = "assets/pdfjs.worker.min.js";
  return { pdfjs, doc: await pdfjs.getDocument({ data: await blob.arrayBuffer(), isEvalSupported: false }).promise };
}
const lerret = (width, height) => { const c = el("canvas", { width, height }); c.setAttribute("role", "img"); return c; };
async function tegnSide(side) {
  const vp = side.getViewport({ scale: 2200 / side.getViewport({ scale: 1 }).width }), c = lerret(vp.width, vp.height);
  await side.render({ canvasContext: c.getContext("2d"), viewport: vp }).promise; return c;
}
async function tegn(blob, { type, navn }, legg, aapent) {
  if (type !== "application/pdf") {
    const bilde = el("img", { src: blobUrl(blob), alt: navn }); await bilde.decode(); return legg(bilde);
  }
  const { doc } = await aapnePdf(blob);
  for (let i = 1; i <= doc.numPages && aapent(); i++) { const c = await tegnSide(await doc.getPage(i)); c.setAttribute("aria-label", `Side ${i} av ${doc.numPages}`); legg(c); }
  doc.destroy();
}
/* Finner sidene til en kvittering på tekstene som leggVed() i pdf.js skriver: «Bilag 0001-HD-2026» og «… kvittering 1 av 2» eller «lagt til …».
   De to siste mønstrene er fra testen 13.12.2026. Et bilde hentes ut uten den hvite A4-kanten, så det fyller bredden. En PDF vises som hele sider. */
async function vedleggene(blob, aapent) {
  const { pdfjs, doc } = await aapnePdf(await blob), ut = new Map();
  for (let i = 1; i <= doc.numPages && aapent(); i++) {
    const side = await doc.getPage(i), tekst = (await side.getTextContent()).items.map(t => t.str), finn = m => tekst.map(t => m.exec(t)).findLast(Boolean);
    const nr = finn(/^Bilag (P?\d{4,}-(?:[A-ZÆØÅ]+-)?\d{4}(?:-T\d+)?)$/), kv = finn(/ · kvittering (\d+) av \d+$/), gammel = finn(/^(?:Vedlegg (\d+) – (?:tur|utlegg) \d+|Bilag (P\d{4}-\d{3}-\d+[a-z]*(?:-T\d+)?)(?: · .+)?)$/);
    const merke = nr && kv ? nr[1] + "/" + kv[1] : nr && finn(/^lagt til /) ? nr[1] : !nr && gammel ? gammel[1] || gammel[2] : ""; if (!merke) continue;
    ut.set(merke, [...ut.get(merke) || [], { bilde: await sidensBilde(side, pdfjs.OPS.paintImageXObject), side }]);
  }
  const tegnet = new Map(), get = async (merke, type) => { const c = []; for (const s of ut.get(merke)) c.push((type !== "application/pdf" && s.bilde) || await tegnSide(s.side)); return c; };
  return { get: (merke, type) => { if (!tegnet.has(merke)) tegnet.set(merke, get(merke, type)); return tegnet.get(merke); }, lukk: () => doc.destroy() };
}
async function sidensBilde(side, op) {
  const { fnArray, argsArray } = await side.getOperatorList(), treff = argsArray.filter((a, i) => fnArray[i] === op); if (treff.length !== 1) return null;
  const navn = treff[0][0], { bitmap } = await new Promise(ok => (navn.startsWith("g_") ? side.commonObjs : side.objs).get(navn, ok)) || {}; if (!bitmap) return null;
  const c = lerret(bitmap.width, bitmap.height); c.getContext("2d").drawImage(bitmap, 0, 0); return c;
}
/* Forstørring av bilder og PDF-sider. To fingre, eller ett trykk, endrer bare bildene. Uten dette zoomer telefonen hele appen.
   Punktet (x, y) på skjermen viser samme sted i bildet før og etter. Én finger flytter rundt med vanlig blaing. */
const STORST = 6, zoomNaa = s => Number(s.style.getPropertyValue("--zoom")) || 1;
function zoomTil(s, side, z, punkt, x = punkt.x, y = punkt.y) {
  s.style.setProperty("--zoom", Math.min(STORST, Math.max(1, z))); const n = side.getBoundingClientRect();
  s.scrollBy(n.left + punkt.fx * n.width - x, n.top + punkt.fy * n.height - y);
}
const punktI = (side, x, y) => { const f = side.getBoundingClientRect(); return { x, y, fx: (x - f.left) / f.width, fy: (y - f.top) / f.height }; };
// Har man alt forstørret hele appen, må to fingre få gjøre den liten igjen.
const appenErZoomet = () => !!window.visualViewport && visualViewport.scale > 1.01;
window.visualViewport?.addEventListener("resize", () => document.documentElement.classList.toggle("zoomet", appenErZoomet()));
for (const s of [$("sider"), $("detalj")]) {
  let grep = null;
  const midt = ([a, b]) => ({ x: (a.clientX + b.clientX) / 2, y: (a.clientY + b.clientY) / 2, avstand: Math.hypot(a.clientX - b.clientX, a.clientY - b.clientY) });
  s.onclick = e => {
    const side = e.target.closest("canvas,img"); if (!side) return; const r = s.getBoundingClientRect();
    zoomTil(s, side, zoomNaa(s) > 1 ? 1 : 2.5, punktI(side, e.clientX, e.clientY), r.left + r.width / 2, r.top + r.height / 2);
  };
  s.addEventListener("touchstart", e => {
    if (e.touches.length !== 2 || appenErZoomet()) { grep = null; return; }
    e.preventDefault(); const m = midt(e.touches), side = [e.touches[0].target, e.touches[1].target].map(t => t.closest?.("canvas,img")).find(Boolean);
    grep = side ? { side, punkt: punktI(side, m.x, m.y), avstand: m.avstand, zoom: zoomNaa(s) } : null;
  }, { passive: false });
  s.addEventListener("touchmove", e => {
    if (e.touches.length !== 2 || appenErZoomet()) return; if (e.cancelable) e.preventDefault();
    if (grep) { const m = midt(e.touches); zoomTil(s, grep.side, grep.zoom * m.avstand / grep.avstand, grep.punkt, m.x, m.y); }
  }, { passive: false });
  for (const n of ["touchend", "touchcancel"]) s.addEventListener(n, () => grep = null);
}
$("sendtVindu").addEventListener("gesturestart", e => { if (!appenErZoomet()) e.preventDefault(); }); // iPhone
$("lukkSendt").onclick = $("kryssSendt").onclick = () => history.back();
$("sendtVindu").addEventListener("cancel", e => { e.preventDefault(); history.back(); });
// Mens vinduet er åpent, er appen i normal størrelse. Er den forstørret fra før, setter telefonen den tilbake, så knappene alltid er synlige.
const laasZoom = paa => { document.querySelector("meta[name=viewport]").content = "width=device-width, initial-scale=1" + (paa ? ", maximum-scale=1" : ""); };
function lukkVindu() { laasZoom(false); $("sendtVindu").close(); tom($("sider")); }
addEventListener("popstate", () => { if ($("sendtVindu").open) lukkVindu(); });
const tomRad = t => [el("li", { textContent: t })];
/* Beskjed én gang når kassereren har krysset av. Appen vet ikke om pengene er på konto, derfor «merket som betalt». */
async function visUtbetalt(lister) {
  const nye = lister.filter(l => l.utbetalt && !l.utbetaltSett); if (forPerson || !nye.length || $("sporsmal").open || $("sendtVindu").open || $("hjem").hidden) return;
  const en = l => `Merket som betalt av kassereren ${B.visDato(l.utbetalt)}.`;
  await spor("Utbetalt: " + B.visKr(nye.reduce((s, l) => s + l.sum.sum, 0)), nye.length === 1 ? en(nye[0]) : nye.map(l => `${sendtTittel(l)}, ${B.visKr(l.sum.sum)}. ${en(l)}`).join("\n"), "OK");
  await Lager.merkSett(nye).catch(() => {}); // går det galt, vises den bare en gang til
}
let mineSendte = [];
async function hjem() {
  const turer = await hentTurer(), lister = (await Lager.mine()).reverse(), botte = await Lager.botte(idag()); mineSendte = lister;
  $("botte").hidden = !botte.length; if (!botte.length) $("botte").open = false; $("botteTittel").textContent = `Søppelbøtte (${botte.length})`; $("botteliste").replaceChildren(...botte.map(t => turRad(t, true)));
  $("turliste").replaceChildren(...(turer.length ? turer.map(t => turRad(t, true)) : tomRad("Ingenting ennå.")));
  $("klar").hidden = !turer.length; $("hjemSum").textContent = B.visKr(B.beregnListe(turer).sum);
  $("mineSummer").hidden = !lister.length; $("mittExcel").hidden = !lister.length || !!forPerson;
  const aar = idag().slice(0, 4), s = B.mineSummer(lister, aar); $("mineSummer").replaceChildren(...[["Venter på utbetaling", s.venter], ["Utbetalt i " + aar, s.utbetalt], ["Til sammen", s.sammen]].map(([t, v]) => el("div", {}, el("dt", { textContent: t }), el("dd", { textContent: B.visKr(v) }))));
  $("sendtliste").replaceChildren(...(lister.length ? lister.map(l => el("li", { className: "rad" },
    el("div", { className: "mid" }, el("strong", { textContent: minTittel(l) }), el("small", { textContent: "Sendt " + B.visInnsendt(l) + " · " + innhold(l) }), merke(l), seKnapp(l)),
    el("span", { className: "belop", textContent: B.visKr(l.sum.sum || l.sum.forening) }))) : tomRad("Ingenting er sendt inn ennå.")));
}

/* ===== En tur ===== */
const felt = ["avreise", "hjemkomst", "arrangement", "formal", "fra", "til", "km", "omkjoring", "bom", "parkering", "mat", "overnatting", "annet1hva", "annet1", "annet2hva", "annet2"];
let forslag = [];
/* En lenke utenfra, for eksempel fra en kjørebok-app, kan fylle ut en ny kjøring:
   #/tur/ny?ref=kjorebok-123&avreise=2026-12-10&hjemkomst=2026-12-10&fra=Fredrikstad&til=Sarpsborg&km=64&retur=1&arrangement=…&formal=…
   ref blir turens id, så samme tur ikke kan komme med to ganger. Ingenting lagres før brukeren lagrer. */
async function hentTur(id, side, lenke) {
  const r = lenke.get("ref") || "", ref = /^[\w-]{1,60}$/.test(r) && !(r in {}) ? r : "";
  if (id === "ny" && ref) {
    if ((await Lager.mine()).some(l => l.turer.some(t => t.id === ref))) return tur = undefined;
    if (tur = await Lager.tur(ref)) { forslag = []; return tur; }
  }
  if (side === "utlegg" || side === "tapt") return tur = id === "ny" ? { id: crypto.randomUUID(), type: "utlegg", ...(side === "tapt" ? { tapt: true } : {}), avreise: idag(), passasjerer: [], kvitteringer: [] } : await Lager.tur(id);
  forslag = id === "ny" && !ref ? B.tidligere([...await Lager.turer(), ...(await Lager.mine()).flatMap(l => l.turer)], 8) : [];
  tur = id === "ny" ? { id: ref || crypto.randomUUID(), avreise: idag(), hjemkomst: idag(), turRetur: true, passasjerer: [], kvitteringer: [] } : await Lager.tur(id);
  return tur;
}
/* Knappene nederst i skjemaet sier hva som faktisk blir sendt. Ligger det mer lagret fra før, blir det med. */
async function settKnapper(id, send, mer) {
  const andre = (await Lager.turer()).filter(t => t.id !== tur.id);
  $(send).textContent = andre.length ? "Send inn alt" : B.ord([tur]).knapp; $(mer).textContent = id === "ny" ? "Lagre og legg til mer" : "Lagre endringen";
}
async function visTur(id, lenke) {
  await settKnapper(id, "turSend", "turMer");
  for (const f of ["avreise", "hjemkomst", "arrangement", "formal", "fra", "til", "km"]) if (id === "ny" && lenke.get(f)) tur[f] = lenke.get(f).slice(0, $(f).maxLength > 0 ? $(f).maxLength : 20);
  if (id === "ny" && lenke.get("retur")) tur.turRetur = lenke.get("retur") === "1";
  $("turskjema").reset(); $("turTittel").textContent = id === "ny" ? "Ny kjøring" : "Endre kjøring"; $("slettTur").hidden = id === "ny";
  for (const f of felt) $(f).value = tur[f] || "";
  $("turRetur").checked = tur.turRetur; $("tAnnen").checked = tur.annenKonto === true; $("tEier").value = tur.kortEier || ""; $("tKonto").value = tur.kortKonto || ""; $("passasjerer").replaceChildren(); tur.passasjerer.forEach(passRad);
  visFiler(); sjekkTur(); endret = !!lenke.get("ref");
  $("forslag").hidden = !forslag.length; $("forslag").open = false;
  $("forslagliste").replaceChildren(...forslag.map(f => el("li", {}, el("button", { type: "button", className: "rad", onclick() { brukForslag(f); } },
    el("div", { className: "mid" }, el("strong", { textContent: f.arrangement }), el("small", { textContent: `${f.fra} – ${f.til}${f.turRetur ? " – " + f.fra : ""} · ${B.visKm(B.km(f.km))}` })), el("span", { className: "belop", textContent: "Velg" })))));
}
function brukForslag(f) {
  for (const n of ["arrangement", "formal", "fra", "til", "km"]) $(n).value = f[n];
  $("turRetur").checked = f.turRetur; $("forslag").hidden = true; endret = true; sjekkTur();
  meld("Turen er fylt ut. Sjekk dato og kilometer før du lagrer."); $("avreise").focus({ preventScroll: true }); $("avreise").scrollIntoView({ block: "center" });
}
let passTeller = 0;
function passRad(p = {}) {
  const n = ++passTeller;
  const rad = el("div", { className: "pass" },
    el("div", { className: "field" }, el("label", { htmlFor: "pn" + n, textContent: "Navn *" }), el("input", { id: "pn" + n, className: "pnavn", required: true, maxLength: 80, autocomplete: "off", value: p.navn || "" })),
    el("button", { type: "button", className: "ikon", textContent: "×", ariaLabel: "Fjern passasjer", onclick() { rad.remove(); endret = true; sjekkTur(); } }),
    el("label", { className: "sjekk" }, el("input", { type: "checkbox", className: "phele", checked: !p.km, onchange(e) { if (!e.target.checked) rad.querySelector(".pkm").focus(); } }), "Var med hele turen"),
    el("div", { className: "field pkmfelt", hidden: !p.km }, el("label", { htmlFor: "pk" + n, textContent: "Antall km passasjeren var med *" }), el("input", { id: "pk" + n, className: "pkm", inputMode: "decimal", autocomplete: "off", value: p.km || "" })),
    el("p", { className: "hint ptillegg" }));
  $("passasjerer").append(rad); return rad;
}
$("nyPass").onclick = () => { passRad().querySelector("input").focus(); endret = true; sjekkTur(); };
function lesTur() {
  const t = { ...tur, turRetur: $("turRetur").checked };
  for (const f of felt) t[f] = $(f).value.trim();
  t.passasjerer = [...document.querySelectorAll(".pass")].map(r => ({ navn: r.querySelector(".pnavn").value.trim(), km: r.querySelector(".phele").checked ? "" : r.querySelector(".pkm").value.trim() }));
  if ($("tAnnen").checked) { t.annenKonto = true; t.kortEier = $("tEier").value.trim(); t.kortKonto = B.visKonto($("tKonto").value) || $("tKonto").value.trim(); } else { delete t.annenKonto; delete t.kortEier; delete t.kortKonto; }
  return t;
}
const krav = (i, ok) => i.setCustomValidity(ok ? "" : "Sjekk feltet");
function sjekkTur() {
  const t = lesTur(), km = B.km(t.km); let mangler = false;
  krav($("avreise"), B.sats(t.avreise) && t.avreise <= idag());
  krav($("hjemkomst"), t.hjemkomst >= t.avreise && t.hjemkomst <= idag());
  krav($("km"), km > 0); for (const f of ["bom", "parkering", "mat", "overnatting"]) krav($(f), B.valgfriOre(t[f]) !== null);
  for (const f of ["annet1", "annet2"]) { const v = B.valgfriOre(t[f]); krav($(f), v !== null && (v || !t[f + "hva"])); krav($(f + "hva"), t[f + "hva"] || !v); }
  for (const f of ["arrangement", "formal", "fra", "til"]) krav($(f), t[f]);
  const annen = !!t.annenKonto; $("tAnnenFelt").hidden = !annen; $("tEier").required = $("tKonto").required = annen;
  krav($("tEier"), !annen || t.kortEier); const kf = annen ? B.kontofeil($("tKonto").value) : ""; krav($("tKonto"), !kf); $("tKontoErr").textContent = kf || "Skriv kontonummeret.";
  document.querySelectorAll(".pass").forEach((r, i) => {
    // Lagret format: tom km betyr hele turen. Er krysset tatt bort, må km derfor fylles ut.
    const p = t.passasjerer[i], hele = r.querySelector(".phele").checked, k = hele ? km : B.km(p.km), ok = k > 0 && (!km || k <= km), s = B.sats(t.avreise);
    r.querySelector(".pkmfelt").hidden = hele; if (!hele && !ok) mangler = true;
    krav(r.querySelector(".pnavn"), p.navn); krav(r.querySelector(".pkm"), hele || ok);
    r.querySelector(".ptillegg").textContent = ok && s ? "Tillegg: " + B.visKr(k * s.passasjer / 10) : "";
  });
  if (mangler) $("turSum").textContent = "–"; else try { $("turSum").textContent = B.visKr(B.beregnTur(t).sum); } catch { $("turSum").textContent = "–"; }
}
$("turskjema").addEventListener("input", e => {
  endret = true;
  if (e.target.id === "avreise" && $("hjemkomst").value < $("avreise").value) $("hjemkomst").value = $("avreise").value;
  sjekkTur();
});
/* ===== Lagre og slette ===== maal: "#/send" for å sende inn, "#/" for å legge til mer */
async function lagre(maal) {
  const utlegg = B.erUtlegg(tur); utlegg ? sjekkUtlegg() : sjekkTur();
  if (!gyldig($(utlegg ? "utleggskjema" : "turskjema"))) return;
  if (utlegg && !lesUtlegg().kort) { $("kortErr").classList.add("vis"); document.querySelector(".kortvalg").scrollIntoView({ block: "center" }); return meld("Velg hvordan det ble betalt.", true); }
  if (utlegg && !tur.kvitteringer.length) { document.querySelector("#utleggskjema .picks").scrollIntoView({ block: "center" }); return meld(tur.tapt ? "Du må legge ved kvittering fra arbeidsgiver på tapt lønn. Ta bilde av den eller last den opp først." : "Ta bilde av kvitteringen eller last den opp først.", true); }
  const knapper = ["turSend", "turMer", "uSend", "uMer"].map($); knapper.forEach(k => k.disabled = true); meld("Lagrer …");
  try { await Lager.lagreTur(utlegg ? lesUtlegg() : lesTur()); endret = false; gaTil(maal, maal === "#/send" ? "Lagret." : (tur.tapt ? "Kravet" : utlegg ? "Kvitteringen" : "Kjøringen") + " er lagret. Husk å sende inn."); }
  catch (f) { meld((tur.tapt ? "Kravet" : utlegg ? "Kvitteringen" : "Kjøringen") + " ble ikke lagret: " + f.message, true); } finally { knapper.forEach(k => k.disabled = false); }
}
for (const [skjema, mer] of [["turskjema", "turMer"], ["utleggskjema", "uMer"]]) {
  $(skjema).addEventListener("submit", e => { e.preventDefault(); lagre("#/send"); }); $(mer).onclick = () => lagre("#/");
}
async function hentFram(id) { try { await Lager.hentTilbake(id); gaTil("#/", "Den er hentet tilbake."); } catch (e) { meld("Ble ikke hentet tilbake: " + e.message, true); } }
$("slettTur").onclick = $("slettUtlegg").onclick = async () => {
  const id = tur.id, t = (await Lager.turer()).find(x => x.id === id); if (!t) return gaTil("#/", "Den finnes ikke lenger.");
  const b = B.beregnTur(t);
  if (await spor(`Slette ${t.arrangement}, ${B.visKr(b.sum || b.forening)}?`, "Du finner den i søppelbøtten i 30 dager.", "Ja, slett", "Nei, behold den", true) !== "ja") return;
  try { await Lager.kast(id, idag()); endret = false; gaTil("#/", "Den ligger i søppelbøtten.", () => hentFram(id)); } catch (e) { meld("Ble ikke slettet: " + e.message, true); }
};

/* ===== Kvittering uten kjøring ===== */
const U = { uDato: "avreise", uHva: "arrangement", uFormal: "formal" }, uFelt = () => tur.tapt ? { ...U, uTimer: "timer", uTimelonn: "timelonn" } : { ...U, uBelop: "belop" };
/* Samme skjema brukes til tapt arbeidsfortjeneste, med andre ord og timer i stedet for beløp. */
const TAPT = { uIntro: "Når du har tapt lønn fordi du var på oppdrag. Du må ha en kvittering fra arbeidsgiveren din som viser hva du er trukket i lønn.", uLegend: "Kvittering fra arbeidsgiver *", uDatoNavn: "Dato *", uDatoHint: "Dagen du tapte lønn. Gjelder det flere dager, lager du ett krav for hver dag.", uHvaNavn: "Hva var du på? *", uHvaErr: "Skriv hva du var på.", uHvaHint: "For eksempel «Styremøte».", uFormHint: "Skriv også prosjektnummer hvis du har et.", uFormErr: "Skriv hvorfor." }, KVITT = Object.fromEntries(Object.keys(TAPT).map(id => [id, $(id).textContent]));
const lesUtlegg = () => { const t = { ...tur }; for (const [f, n] of Object.entries(uFelt())) t[n] = $(f).value.trim(); t.hjemkomst = t.avreise; t.kort = t.tapt ? "eget" : $("utleggskjema").elements.kort.value;
  if (t.kort === "annet") { t.kortEier = $("uEier").value.trim(); t.kortKonto = B.visKonto($("uKonto").value) || $("uKonto").value.trim(); } else { delete t.kortEier; delete t.kortKonto; } return t; };
function sjekkUtlegg() {
  const t = lesUtlegg(); krav($("uDato"), t.avreise >= forsteAar && t.avreise <= idag()); if (t.tapt) { krav($("uTimer"), B.timer(t.timer)); krav($("uTimelonn"), B.ore(t.timelonn) > 0); try { $("uTaptSum").textContent = B.visKr(B.beregnTur(t).sum); } catch { $("uTaptSum").textContent = "–"; } } else krav($("uBelop"), B.ore(t.belop) > 0); krav($("uHva"), t.arrangement); krav($("uFormal"), t.formal);
  const annet = t.kort === "annet"; $("annetKort").hidden = !annet; $("uEier").required = $("uKonto").required = annet;
  krav($("uEier"), !annet || t.kortEier); const kf = annet ? B.kontofeil($("uKonto").value) : ""; krav($("uKonto"), !kf); $("uKontoErr").textContent = kf || "Skriv kontonummeret.";
}
async function visUtlegg(id) {
  await settKnapper(id, "uSend", "uMer");
  const tapt = !!tur.tapt; $("utleggskjema").reset(); $("utleggTittel").textContent = tapt ? "Tapt arbeidsfortjeneste" : id === "ny" ? "Ny kvittering (utlegg)" : "Endre kvittering"; $("slettUtlegg").hidden = id === "ny"; $("slettUtlegg").textContent = tapt ? "Slett kravet" : "Slett kvitteringen";
  for (const n in TAPT) $(n).textContent = (tapt ? TAPT : KVITT)[n];
  $("uTaptFelt").hidden = !tapt; $("uBelopFelt").hidden = $("uKortvalg").hidden = tapt; $("uTimer").disabled = $("uTimelonn").disabled = !tapt; $("uBelop").disabled = tapt; // skjulte felt skal ikke stoppe lagringen
  for (const [f, n] of Object.entries(uFelt())) $(f).value = tur[n] || "";
  $("utleggskjema").elements.kort.value = tur.kort || ""; $("kortErr").classList.remove("vis"); $("uEier").value = tur.kortEier || ""; $("uKonto").value = tur.kortKonto || "";
  visFiler(); sjekkUtlegg(); endret = false;
}
$("utleggskjema").addEventListener("input", () => { endret = true; sjekkUtlegg(); if (lesUtlegg().kort) $("kortErr").classList.remove("vis"); });

/* Feil vises først etter at feltet er brukt. aria-merkingen følger det som synes. */
function gyldig(skjema) {
  if (skjema.checkValidity()) return true;
  skjema.reportValidity();
  const f = skjema.querySelector("input:invalid"); f.focus(); f.scrollIntoView({ block: "center" });
  meld("Noe mangler. Se feltene som er røde.", true); return false;
}
const aria = i => {
  if (!i.matches || !i.matches("input:not([type=file],[type=checkbox])")) return;
  const feil = i.matches(":user-invalid"), id = i.dataset.err; i.setAttribute("aria-invalid", feil);
  if (!id) return;
  const ids = (i.getAttribute("aria-describedby") || "").split(" ").filter(x => x && x !== id); if (feil) ids.push(id);
  if (ids.length) i.setAttribute("aria-describedby", ids.join(" ")); else i.removeAttribute("aria-describedby");
};
for (const h of ["blur", "input", "change", "invalid"]) document.addEventListener(h, e => aria(e.target), true);
document.addEventListener("invalid", e => e.preventDefault(), true); // nettleserens boble dekker vår egen feiltekst
document.querySelectorAll("input").forEach(aria);

/* ===== Kvitteringer ===== */
async function tilJpeg(fil) {
  let b; try { b = await createImageBitmap(fil, { imageOrientation: "from-image" }); } catch { throw new Error("Kunne ikke lese «" + fil.name + "». Bruk et vanlig bilde eller en PDF."); }
  const k = Math.min(1, 2600 / Math.max(b.width, b.height)), c = el("canvas", { width: Math.round(b.width * k), height: Math.round(b.height * k) }), x = c.getContext("2d");
  x.imageSmoothingQuality = "high"; x.fillStyle = "#fff"; x.fillRect(0, 0, c.width, c.height); x.drawImage(b, 0, 0, c.width, c.height);
  return new Promise(ok => c.toBlob(ok, "image/jpeg", 0.85));
}
async function lesFil(f) {
  const pdf = f.type === "application/pdf" || /\.pdf$/i.test(f.name);
  if (pdf) await PDFLib.PDFDocument.load(await f.arrayBuffer()).catch(() => { throw new Error("Kunne ikke lese «" + f.name + "». Er den låst med passord?"); });
  return { navn: f.name, type: pdf ? "application/pdf" : "image/jpeg", blob: pdf ? f : await tilJpeg(f) };
}
async function leggTil(filer) {
  const denne = tur; let feil = "";
  for (const f of filer) {
    try { denne.kvitteringer.push(await lesFil(f)); endret = true; } catch (e) { feil = e.message; }
  }
  meld(feil, true); visFiler();
}
for (const id of ["kamera", "bilder", "opplast", "uKamera", "uBilder", "uOpplast"]) $(id).onchange = e => { const f = [...e.target.files]; e.target.value = ""; leggTil(f); };
/* På PC kan filer dras rett inn i skjemaet, for eksempel vedlegget fra e-posten. Slippes de utenfor, skal ikke nettleseren åpne dem og forlate siden. */
for (const h of ["dragover", "drop"]) document.addEventListener(h, e => { if (![...e.dataTransfer?.types || []].includes("Files")) return; e.preventDefault(); const f = e.target.closest?.("#turskjema,#utleggskjema"); document.querySelectorAll("form.slipp").forEach(x => x.classList.remove("slipp")); if (f && h === "dragover") f.classList.add("slipp"); if (f && h === "drop") leggTil([...e.dataTransfer.files]); });
document.addEventListener("dragleave", e => { if (!e.relatedTarget) document.querySelectorAll("form.slipp").forEach(x => x.classList.remove("slipp")); });
function visFiler() {
  $(B.erUtlegg(tur) ? "uFiler" : "filer").replaceChildren(...tur.kvitteringer.map((k, i) => el("li", {},
    el("button", { type: "button", className: "vis", ariaLabel: "Se kvittering stort: " + k.navn, onclick: () => visStort(k.navn, [{ ...k, hent: () => k.blob }]) },
      k.type === "image/jpeg" ? el("img", { src: blobUrl(k.blob), alt: "" }) : el("span", { className: "pdf", textContent: "PDF" }),
      el("span", { className: "navn" }, el("strong", { textContent: "Se stort" }), el("small", { textContent: k.navn }))),
    el("button", { type: "button", className: "ikon", textContent: "×", ariaLabel: "Fjern " + k.navn, onclick() {
      const denne = tur; denne.kvitteringer.splice(i, 1); endret = true; visFiler();
      meld("Kvitteringen er fjernet.", false, () => { if (tur !== denne) return; denne.kvitteringer.splice(i, 0, k); visFiler(); meld(""); });
    } }))));
}

/* ===== Om meg ===== */
// Feltene heter megA osv. i siden. Heter de «adresse», legger telefonen egne, bittesmå forslag over tastaturet.
const megFelt = { navn: "megA", adresse: "megB", postnr: "megP", sted: "megC", telefon: "megD" };
function sjekkMeg() {
  for (const f in megFelt) krav($(megFelt[f]), $(megFelt[f]).value.trim()); krav($("megP"), /^\d{4}$/.test($("megP").value.trim())); krav($("megC"), B.poststed("1601 " + $("megC").value)); krav($("megD"), B.telefon($("megD").value));
  const feil = B.kontofeil($("konto").value); krav($("konto"), !feil); $("kontoErr").textContent = feil;
}
$("konto").addEventListener("change", e => { e.target.value = B.visKonto(e.target.value) || e.target.value; sjekkMeg(); });
$("tKonto").addEventListener("change", e => { e.target.value = B.visKonto(e.target.value) || e.target.value; sjekkTur(); });
$("uKonto").addEventListener("change", e => { e.target.value = B.visKonto(e.target.value) || e.target.value; sjekkUtlegg(); });
async function meg() { const fraListe = await Lager.person() ? null : await Lager.forslag().catch(() => null); // første gang: det kassereren alt har lagt inn
  const p = await Lager.person() || (fraListe?.navn && { navn: fraListe.navn, adresse: fraListe.adresse || "", poststed: fraListe.poststed || "", telefon: fraListe.telefon || "", konto: fraListe.konto || "" }) || { navn: M365.navn().replace(/\s+/g, " ") }; $("megskjema").reset(); const [postnr, sted] = B.postdeler(p.poststed); for (const f in megFelt) $(megFelt[f]).value = { ...p, postnr, sted }[f] || ""; $("konto").value = p.konto || ""; sjekkMeg(); }
$("megskjema").addEventListener("input", sjekkMeg);
$("megskjema").addEventListener("submit", async e => {
  e.preventDefault(); sjekkMeg(); if (!gyldig(e.target)) return;
  const p = {}; for (const f in megFelt) p[f] = $(megFelt[f]).value.trim(); p.poststed = B.poststed(p.postnr + " " + p.sted); delete p.postnr; delete p.sted; p.telefon = B.telefon(p.telefon);
  p.konto = B.visKonto($("konto").value);
  try { await Lager.lagrePerson(p); gaTil(sisteHash === "#/send" ? "#/send" : "#/", "Opplysningene er lagret."); } catch (f) { meld("Ble ikke lagret: " + f.message, true); }
});

/* ===== Send inn ===== */
let visteIder = []; // bare det brukeren har sett på denne siden, blir sendt
async function visSend() {
  const turer = await hentTurer(); visteIder = turer.map(t => t.id); $("sendTittel").textContent = $("sendKnapp").textContent = B.ord(turer).knapp; $("sendTurer").replaceChildren(...turer.map(t => turRad(t)));
  const s = B.beregnListe(turer); $("sendSum").textContent = B.visKr(s.sum); $("sendKortSum").textContent = B.visKr(s.forening); $("sendKort").hidden = !s.forening;
  const uten = turer.filter(t => !B.erUtlegg(t) && B.beregnTur(t).poster.some(([n]) => n !== "Bom") && !t.kvitteringer.length).length;
  $("manglerKvitt").textContent = "Husk kvittering: " + antall(uten, "tur", "turer") + " har utgifter uten kvittering.";
  $("manglerKvitt").classList.toggle("vis", uten > 0);
  // Hele kontonummeret, så den som sender inn ser hvor pengene går før det sendes.
  const p = await Lager.person().catch(() => null), andre = [...new Map(turer.map(B.mottakerFor).filter(Boolean).map(m => [m.navn + m.konto, m])).values()];
  $("sendKonto").textContent = [p && p.konto && s.sum - s.forening > 0 ? "Utbetales til konto " + p.konto + "." : "", ...andre.map(m => "Kort som tilhører " + m.navn + ": utbetales til konto " + m.konto + ".")].filter(Boolean).join(" ");
}
const bytes = async b => new Uint8Array(await b.arrayBuffer());
async function lagPdfer(person, turer, dato, klokken, mottaker, foertAv) {
  const logo = await bytes(await (await fetch(OPPSETT.logo.fil)).blob()), klare = [], blob = b => new Blob([b], { type: "application/pdf" });
  for (const t of turer) klare.push({ ...t, kvitteringer: await Promise.all(t.kvitteringer.map(async k => ({ type: k.type, bytes: await bytes(k.blob) }))) });
  const data = { org: OPPSETT.lag, farge: OPPSETT.farge, test: OPPSETT.test, person, mottaker, foertAv, turer: klare, logo, dato, klokken }, bilag = [];
  if (klare.every(t => t.nr)) for (const t of klare) bilag.push({ nr: t.nr, filnavn: B.bilagsfil(t), pdf: blob(await ReisePdf.lag(data, t)) });
  return { bilag, samlet: { filnavn: `${dato.replaceAll("-", " ")} Samlet ${person.navn} ${B.bilagene({ turer })}`.trim() + ".pdf", pdf: blob(await ReisePdf.lag(data)) } };
}
const somVedlegg = async pdf => pdf.size > 2_900_000 ? "" : new Promise((ok, feil) => { const r = new FileReader(); r.onload = () => ok(r.result.split(",")[1]); r.onerror = () => feil(r.error); r.readAsDataURL(pdf); });
/* Sendes fra den som er logget inn: kvittering til en selv, og det samme til kassereren med lenke rett til kassererdelen. Microsoft tar bare imot små vedlegg her, så en stor PDF sendes som lenke. */
async function sendKvittering(liste, pdf) {
  const b64 = await somVedlegg(pdf);
  const app = location.origin + location.pathname, lenke = b64 ? "" : "app", meg = M365.epost();
  // Kassereren får bare et varsel uten personopplysninger. Det går til den eller dem som har rollen Kasserer under Personer, med adresse i laget. Ellers går det til adressen i oppsettet.
  const egen = a => a.endsWith("@" + OPPSETT.postDomene); // varselet går bare til adresser i laget
  const kass = await Lager.kontakt().then(alle => alle.map(p => (p.epost || "").toLowerCase()).filter(a => a && (!OPPSETT.postDomene || egen(a))), () => []);
  const andre = [...new Set(kass.length ? kass : OPPSETT.kopiTil)].filter(a => a !== meg);
  const send = (e, til) => M365.graf("POST", "/me/sendMail", { kropp: { saveToSentItems: false, message: { subject: e.emne, body: { contentType: "HTML", content: e.html },
    toRecipients: til.map(address => ({ emailAddress: { address } })),
    attachments: b64 ? [{ "@odata.type": "#microsoft.graph.fileAttachment", name: e.vedlegg, contentType: "application/pdf", contentBytes: b64 }] : [] } } });
  const sendVarsel = (e, til) => M365.graf("POST", "/me/sendMail", { kropp: { saveToSentItems: false, message: { subject: e.emne, body: { contentType: "HTML", content: e.html }, toRecipients: til.map(address => ({ emailAddress: { address } })) } } });
  const feil = []; await send(Epost.lag(liste, OPPSETT.lag, OPPSETT.kontakt, lenke, app, false, OPPSETT.farge), [meg]).catch(() => feil.push("E-postkvitteringen ble ikke sendt. Du finner PDF-en under «Sendt inn»."));
  if (andre.length) await sendVarsel(Epost.varsel(OPPSETT.lag, app + "#/kasserer", OPPSETT.farge), andre).catch(() => feil.push("Kassereren fikk ikke e-post, men ser innsendingen i appen."));
  return feil;
}
$("sendKnapp").onclick = async () => {
  $("sendKnapp").disabled = true; meld("Sender inn. Ikke lukk siden …"); clearTimeout(meldTid); const ute = forPerson, lager = Lager; senderInn = true;
  try {
    const person = await lager.person(), turer = await Promise.all(B.saker((await lager.turer()).filter(t => visteIder.includes(t.id))).map(lager.medFiler));
    if (!turer.length) return gaTil("#/", "Alt er allerede sendt inn.");
    // Satsene hentes på nytt. Er de endret siden siden ble vist, får den som sender inn, se den nye summen først.
    const foer = B.beregnListe(turer).sum; await Promise.all([lager.satser(), lager.ferdigeAar()]); if (B.beregnListe(turer).sum !== foer) { await visSend(); return meld("Kjøresatsen er endret. Se over den nye summen, og send inn på nytt.", true); }
    const { dato, klokken } = B.naa(), lister = [], feil = []; let stopp;
    // Er det kvitteringer fra i fjor som ikke skal utbetales, og noe skal betales ut i år, blir det én innsending for hvert år. Da havner alt i riktig mappe og Excel-bok.
    // Er et annet bankkort brukt, blir det en egen innsending, så pengene går til kortets eier.
    for (const { turer: del, mottaker } of B.delOpp(turer, dato)) try {
      let pdf; const liste = await lager.sendInn({ id: Date.now() + "-" + crypto.randomUUID(), innsendt: dato, klokken, person, ...(mottaker ? { mottaker } : {}), sum: B.beregnListe(del), utbetalt: "", test: OPPSETT.test, epost: ute ? ute.epost || "" : M365.epost(), ...(ute ? { foertAv: M365.epost() } : {}), turer: del },
        async del => { const p = await lagPdfer(person, del, dato, klokken, mottaker, ute ? M365.epost() : ""); pdf = p.samlet.pdf; return p; });
      lister.push(liste); // Herfra er den sendt inn. Feil under skal ikke se ut som om innsendingen gikk galt.
      if (!ute && M365.harPost()) feil.push(...await sendKvittering(liste, pdf).catch(() => ["E-postkvitteringen ble ikke sendt. Du finner PDF-en under «Sendt inn»."]));
    } catch (e) { stopp = e; break; }
    if (!lister.length) throw stopp;
    if (ute) { // kassereren har ført det selv, så det får bilagsnummer med en gang
      const m = await lager.motta({ tving: true }).catch(e => ({ feil: [e.message] })); if (m.nye) lager.lagOversikt().catch(() => {}); if (stopp) await spor("Bare en del ble ført", "Resten ligger fortsatt lagret for " + ute.navn + ". " + stopp.message, "OK");
      return gaTil("#/kasserer", m.feil?.length ? "Ført for " + ute.navn + ", men ikke alt fikk nummer ennå." : "Ført for " + ute.navn + ". Det ligger under «Til kontroll».");
    }
    if (!M365.harPost()) feil.push("Vil du ha kvittering, finner du PDF-en under «Sendt inn».");
    if (stopp) feil.unshift("Resten ble ikke sendt, og ligger fortsatt på forsiden: " + stopp.message);
    const sendt = lister.flatMap(l => l.turer), sum = lister.filter(l => !l.mottaker).reduce((s, l) => s + l.sum.sum, 0), andre = lister.filter(l => l.mottaker && l.sum.sum).map(l => B.visKr(l.sum.sum) + " utbetales til " + l.mottaker.navn + ".").join(" ");
    gaTil("#/");
    await spor(stopp ? "Bare en del er sendt inn." : B.ord(sendt).sendt, `Sendt inn ${B.visInnsendt(lister[0])}. ${sum ? "Sum: " + B.visKr(sum) + ". Kassereren kontrollerer og betaler ut." : andre ? "" : "Ingenting skal utbetales."} ${andre} ${feil.length ? [...new Set(feil)].join(" ") : "Du får en kvittering på e-post."}`, "Ferdig");
  } catch (e) { meld("Kunne ikke sende inn: " + e.message, true); } finally { senderInn = false; $("sendKnapp").disabled = false; }
};

/* ===== Kasserer ===== */
const visKontakt = k => ["hKontakt"].forEach(id => $(id).replaceChildren(el("strong", { textContent: k.navn }),
  ...(k.telefon ? [el("a", { className: "lenke", href: "tel:" + k.telefon.replace(/\s/g, ""), textContent: k.telefon })] : []),
  ...(k.epost ? [el("a", { className: "lenke liten", href: "mailto:" + k.epost, textContent: "Send e-post" })] : [])));
/* Tilgang: administratorene velges under Personer. Adressene i oppsettet gjelder bare til noen er valgt. Andre blir kasserer når en administrator krysser av for det.
   De som ikke er kasserer, ser ikke «Kasserer» i menyen. */
const visMeny = () => { $("navKasserer").hidden = !kanSe(); };
const settRoller = alle => { adminIListen = B.erAdmin(alle, meg_(), ADMIN); kassererIListen = alle.some(p => erKassRolle(p) && erMeg(p)); const k = alle.find(p => erKassRolle(p) && (!OPPSETT.postDomene || (p.epost || "").toLowerCase().endsWith("@" + OPPSETT.postDomene))); if (k) visKontakt(k); visMeny(); };
/* Bare kassereren og administrator kommer inn i mappen med personlisten. Andre får kontakten fra Felles. */
async function sjekkRolle() {
  settRoller(await Lager.personer().catch(e => { if (e.status === 403) return []; throw e; }));
  const k = await Lager.kontakt().catch(() => []), min = k.find(p => !OPPSETT.postDomene || p.epost.toLowerCase().endsWith("@" + OPPSETT.postDomene)); if (min) visKontakt(min);
}
/* Henter det som er sendt inn siden sist, gir bilagsnummer og oppdaterer Excel. */
async function hentNytt() {
  try {
    const m = await Lager.motta({ underveis: (n, av) => { meld(`Henter ${n} av ${av} nye innsendinger …`); clearTimeout(meldTid); } });
    if (m.nye) Lager.lagOversikt().catch(() => {}); if (m.rader) visIkkeHentet(m.rader); return m.nye;
  } catch (e) { visIkkeHentet([{ tekst: e.message }]); return 0; } // listen vises uansett, og beskjeden blir stående
}
/* Det som ikke ble hentet, står øverst hos kassereren til det er ordnet. Én dårlig fil stopper ikke resten. */
function visIkkeHentet(rader) {
  $("ikkeHentet").hidden = !rader.length; $("ikkeHentetListe").replaceChildren(...rader.map(r => el("li", {}, el("strong", { textContent: r.hvem || "Nye innsendinger" }), el("span", { textContent: r.tekst }), ...(r.fil ? [el("small", { textContent: "Fil: " + r.fil })] : []),
    ...(!erKasserer() ? [] : [el("button", { type: "button", className: "btn", textContent: "Prøv igjen", ariaLabel: "Prøv igjen å hente fra " + (r.hvem || "alle"), onclick: () => paaNytt(() => r.henter && Lager.provIgjen(r.henter)) })]),
    ...(erKasserer() && r.henter ? [el("button", { type: "button", className: "btn", textContent: "Legg til side", ariaLabel: "Legg til side filen fra " + r.hvem, onclick: async () => {
      if (await spor("Legge til side?", `Dette fra ${r.hvem} blir ikke hentet, og ikke betalt. Filen slettes ikke.\n\nPersonen ser i appen at det ikke ble hentet, men får ikke e-post. Si fra, så det kan føres og sendes inn på nytt.`, "Ja, legg til side", "Nei, avbryt", true) === "ja") await paaNytt(() => Lager.leggTilSide(r, idag(), M365.epost()));
    } })] : []))));
}
async function visTilSide() {
  const l = erKasserer() ? await Lager.lagtTilSide().catch(() => []) : []; $("tilSide").hidden = !l.length; $("tilSideTittel").textContent = `Lagt til side (${l.length})`;
  $("tilSideListe").replaceChildren(...l.map(r => el("li", {}, el("strong", { textContent: r.hvem }), el("small", { textContent: `Lagt til side ${B.visDato(r.dato)}. Fil: ${r.fil}` }), el("button", { type: "button", className: "btn", textContent: "Hent likevel", ariaLabel: "Hent likevel filen fra " + r.hvem, onclick: () => paaNytt(() => Lager.provIgjen(r.henter)) }))));
}
async function paaNytt(gjor) { try { await gjor(); const m = await Lager.motta({ tving: true }).catch(() => null); if (m?.nye) await Lager.lagOversikt().catch(() => {}); await kasserer(); } catch (e) { meld(e.message, true); } }
visKontakt(OPPSETT.kontakt);
// På PC: tabell med innholdet ved siden av. På telefonen: kort, og innholdet i eget vindu.
const bred = matchMedia("(min-width:1000px)"); bred.onchange = () => { if (!$("kasserer").hidden) kasserer(); };
async function kasserer(behold) { // behold: innholdet ved siden av blir stående
  const detaljFoer = $("detalj").firstChild; // åpner kassereren et bilag mens listen hentes, blir det stående
  settRoller(await Lager.personer().catch(e => { if (e.status === 403) return []; throw e; })); await Lager.ferdigeAar(); if (kanSe()) await hentNytt();
  $("kassererdel").hidden = !kanSe(); $("testdel").hidden = !OPPSETT.test; if (!kanSe()) return;
  $("nyPerson").hidden = !erKasserer(); await visTilSide();
  const lister = (await Lager.lister()).sort((a, b) => b.id.localeCompare(a.id)), kontroll = lister.filter(l => B.steg(l) === "kontroll").reverse(), klare = lister.filter(l => B.steg(l) === "betal"), pp = Samleliste.perPerson(klare); // det som har ventet lengst, står øverst
  // Haken for kontrollert og haken for betalt holdes hver for seg. Haker som er satt, men ikke lagret, blir stående når listen lages på nytt. Har en person fått noe nytt på listen, er summen en annen, og da må haken settes på nytt.
  const satt = { tilKontroll: avkrysset("tilKontroll"), personer: avkrysset("personer") }, rute = (hvor, verdi, navn) => erKasserer() ? [el("input", { type: "checkbox", className: "velg", value: verdi, checked: satt[hvor].includes(verdi), ariaLabel: navn, onchange: () => visValgt() })] : [];
  // Navnet er det man trykker på. Har en person flere innsendinger til betaling, er også numrene knapper, så alle kan åpnes.
  const navnKnapp = (navn, l) => el("button", { type: "button", className: "lenke navn", textContent: navn, ariaLabel: `${navn}, se ${B.bilagene(l) ? "bilag " + B.bilagene(l) : "bilaget"}`, onclick: () => visSendt(l) }), bilagTekst = l => el("small", { textContent: B.bilagene(l) ? "Bilag " + B.bilagene(l) : "" });
  // Skal ikke noe betales ut (foreningens kort, eller ikke godkjent), er beløpet grått, så ingen tror det skal betales.
  const belopFelt = l => l.sum.sum ? el("span", { className: "belop", textContent: B.visKr(l.sum.sum) }) : el("span", { className: "belop ikke" }, B.visKr(l.sum.forening), el("small", { textContent: "Skal ikke betales ut" }));
  // Hele boksen kan trykkes på. Avkryssingen og knappene inni gjør bare sitt eget.
  const heleRaden = (l, alle = [l]) => ({ saker: alle.map(x => x.id), className: "rad trykkbar" + (alle.some(x => x.id === vistId) ? " valgt" : ""), onclick: e => { if (e.target.closest("input,button,a")) return; visSendt(l); } });
  // Navnet skriver folk selv. Adressen er mappen det kom fra, og kan ikke endres av den som sender inn.
  const hvemFra = ll => [el("small", { textContent: "Fra " + [...new Set(ll.map(l => l.foertAv ? (l.epost || "utenforstående uten e-post") + ", ført av kassereren" : l.epost || l.eier))].join(", ") }), ...(ll.some(l => l.sum.sum && B.kontofeil(B.mottaker(l).konto)) ? [el("small", { className: "advarsel", textContent: "Kontonummeret er ikke gyldig. Sjekk det før du betaler." })] : [])];
  const bilagKnapp = l => el("button", { type: "button", className: "lenke", textContent: B.bilagene(l) ? "Bilag " + B.bilagene(l) : "Se bilaget", onclick: () => visSendt(l) });
  $("kontrollTittel").textContent = "1. Til kontroll: innsendte krav og bilag" + (kontroll.length ? ` (${kontroll.length})` : "");
  $("tilKontroll").replaceChildren(...(kontroll.length ? kontroll.map(l => el("li", heleRaden(l), ...rute("tilKontroll", l.id, "Kontrollert: " + l.person.navn + ", " + B.bilagene(l)),
    el("div", { className: "mid" }, navnKnapp(hvemNavn(l), l), el("small", { textContent: `Sendt ${B.visInnsendt(l)} · ${innhold(l)}` }), bilagTekst(l), ...hvemFra([l])), belopFelt(l))) : tomRad("Alt er kontrollert.")));
  $("personer").replaceChildren(...(pp.length ? pp.map(p => el("li", heleRaden(p.lister[0], p.lister), ...rute("personer", p.lister.map(l => l.id).sort().join(","), "Betalt: " + p.navn),
    el("div", { className: "mid" }, navnKnapp(p.navn, p.lister[0]), el("small", { textContent: "Konto " + p.konto }), ...hvemFra(p.lister), ...p.lister.map(p.lister.length > 1 ? bilagKnapp : bilagTekst)),
    el("span", { className: "belop", textContent: B.visKr(p.sum) }))) : tomRad("Ingenting er klart til å betales.")));
  betalSum = new Map(pp.map(p => [p.lister.map(l => l.id).sort().join(","), p.sum])); visValgt();
  $("kassSum").textContent = B.visKr(klare.reduce((s, l) => s + l.sum.sum, 0));
  $("kontroller").hidden = !erKasserer() || !kontroll.length; $("betalt").hidden = !erKasserer() || !klare.length; $("betalingsliste").hidden = !klare.length;
  const kryss = l => l.utbetalt ? [el("span", { className: "hake", textContent: "✓", ariaLabel: "Utbetalt" })] : [];
  if (!behold && detaljFoer === $("detalj").firstChild) { vistId = ""; for (const r of document.querySelectorAll("#kassererdel .valgt")) r.classList.remove("valgt"); fyll($("detalj"), [el("p", { textContent: "Trykk på en boks for å se bilagene her." })]); }
  // De 10 siste som er ferdige. Resten vises først når kassereren ber om det, så «Personer» ikke havner langt nede.
  const ferdige = lister.filter(l => B.steg(l) === "ferdig"), vist = visAlleSendt ? ferdige : ferdige.slice(0, 10);
  if (!ferdige.length) $("innsendte").replaceChildren(el("ul", { className: "kort" }, ...tomRad("Ingenting ennå.")));
  else if (bred.matches) $("innsendte").replaceChildren(el("table", {}, el("thead", {}, el("tr", {}, ...["Betalt", "Nummer", "Navn", "Sendt", "Beløp", "Status"].map(t => el("th", { scope: "col", textContent: t })))),
    el("tbody", {}, ...vist.map(l => {
      const aapne = () => visSendt(l);
      const rad = el("tr", { saker: [l.id], className: l.id === vistId ? "valgt" : "", onclick: e => { if (!e.target.closest("td:first-child")) aapne(); } }, el("td", {}, ...kryss(l)), el("td", { textContent: B.bilagene(l) }),
        el("td", {}, el("button", { type: "button", className: "lenke", textContent: hvemNavn(l), ariaLabel: `${hvemNavn(l)}, se bilag ${B.bilagene(l)}` })), el("td", { textContent: B.visInnsendt(l) }), el("td", {}, belopFelt(l)), el("td", {}, betalKnapp(l))); return rad;
    }))));
  else $("innsendte").replaceChildren(el("ul", { className: "kort" }, ...vist.map(l => el("li", heleRaden(l), ...kryss(l),
    el("div", { className: "mid" }, el("strong", { textContent: hvemNavn(l) }), el("small", { textContent: `${B.bilagene(l) ? "Bilag " + B.bilagene(l) + " · " : ""}Sendt ${B.visInnsendt(l)} · ${innhold(l)}` }), betalKnapp(l), seKnapp(l)),
    belopFelt(l)))));
  if (ferdige.length > 10) $("innsendte").append(el("button", { type: "button", className: "btn", id: "visAlleSendt", textContent: visAlleSendt ? "Vis bare de siste" : `Vis alle (${ferdige.length})`, onclick: () => { visAlleSendt = !visAlleSendt; kasserer(); } }));
  await visBank(lister); await visRegnskap(lister); await visSatser();
  Lager.oversiktAdresser().catch(() => []).then(b => ["aapneExcel", "aapneExcel2"].forEach((id, i) => { $(id).hidden = !b[i] || !/^https:\/\/[\w.-]+\.sharepoint\.com\//i.test(b[i].adresse); if (b[i]) { $(id).href = b[i].adresse; $(id).textContent = "Åpne Excel " + b[i].aar + " på SharePoint"; } }));
  // Mappen med Excel-bøkene og PDF-ene, for dem som vil se alt som ligger der.
  M365.graf("GET", "/drives/" + OPPSETT.driveId + "/items/" + OPPSETT.mappeId + "?$select=webUrl").then(m => { $("aapneMappe").href = m.webUrl; $("aapneMappe").hidden = false; }, () => {});
  synk();
  $("folk").replaceChildren(...(await (async () => { const alle = Samleliste.folk(lister, await Lager.personer()), fast = erAdmin() && !alle.some(p => B.gyldigAdmin(p, ADMIN.domene)); return alle.length ? alle.map(p => el("li", { className: "rad" },
    ...(p.id && erKasserer() ? [el("button", { type: "button", className: "btn endre", ariaLabel: "Endre navn og konto for " + p.navn, textContent: "Endre navn og konto", onclick: () => visPerson(p) })] : []),
    el("div", { className: "mid" }, el("strong", { textContent: p.navn + (erMeg(p) ? " (deg)" : "") + (B.gyldigAdmin(p, ADMIN.domene) || (fast && erMeg(p)) ? " · Administrator" : "") }), el("br"),
      el("small", { textContent: !p.konto ? "Kontonummer mangler" : (B.kontofeil(p.konto) ? "Sjekk kontonummeret: " : "Konto ") + p.konto }), ...(erKasserer() && !p.egen ? [el("small", { textContent: p.epost && !harKonto(p.epost) ? "Utenforstående. Kassereren fører for personen." : p.epost ? "Har ikke tatt appen i bruk ennå. Husk tilgang til mappen i SharePoint." : "E-post mangler. Kassereren kan føre for personen." })] : []), ...(p.nyInnehaver ? [el("small", { textContent: "Ny på denne adressen. Må fylle ut «Om meg» før noe kan sendes inn." })] : []), ...(kanForesFor(p) ? [el("button", { type: "button", className: "btn", textContent: "Før for personen", ariaLabel: "Før for " + p.navn, onclick: () => forFor(p) })] : [])),
    rolleFelt(p, fast && erMeg(p)))) : tomRad("Ingen personer ennå."); })()));
}
/* Rollen ved navnet: rullegardin for administrator, ellers bare tekst. */
let visAlleSendt = false; // kassereren ser bare de siste utbetalte til hen ber om alle
let aapenRolle = null; // gardinen holdes åpen mens man krysser av flere roller
// Den lukkes med «Ferdig», Esc eller et trykk utenfor.
const lukkRoller = () => { aapenRolle = null; for (const d of document.querySelectorAll("details.roller[open]")) d.open = false; };
document.addEventListener("click", e => { if (aapenRolle && !e.target.closest("details.roller")) lukkRoller(); });
document.addEventListener("keydown", e => { if (e.key === "Escape" && aapenRolle) lukkRoller(); });
function rolleFelt(p, fast) { // fast: administrator fra oppsettet, før noen er valgt
  const har = fast ? [...new Set([...roller(p), "Administrator"])] : roller(p), tekst = har.length ? har.join(", ") : "Ikke valgt";
  if (!p.id || !erAdmin()) return el("span", { className: "rolle", textContent: har.join(", ") });
  // Gardin med avkrysning: én person kan ha flere roller, for eksempel både leder og kasserer.
  const TILGANG = { Kasserer: "kan kontrollere, rette og merke som utbetalt, og får e-post når noen sender inn", Administrator: "kan alt kassereren kan, og kan gi andre verv og tilgang" }; // de andre rollene er bare verv
  const bokser = ROLLER.map(r => el("label", {}, el("input", { type: "checkbox", value: r, checked: har.includes(r) }), el("span", {}, r, ...(TILGANG[r] ? [el("small", { textContent: TILGANG[r] })] : []))));
  const gruppe = (navn, med) => [el("strong", { textContent: navn }), ...bokser.filter((b, i) => !!TILGANG[ROLLER[i]] === med)];
  const gardin = el("details", { className: "roller", open: aapenRolle === p.id, ontoggle: () => { if (!gardin.isConnected) return; if (gardin.open) { if (aapenRolle !== p.id) { aapenRolle = p.id; gardin.scrollIntoView({ block: "nearest" }); } } else if (aapenRolle === p.id) aapenRolle = null; } }, el("summary", { ariaLabel: "Verv og tilgang for " + p.navn + ": " + tekst }, el("span", {}, el("small", { textContent: "Verv og tilgang" }), tekst)), el("div", {}, ...gruppe("Verv", false), ...gruppe("Tilgang til kassererdelen", true), el("button", { type: "button", className: "btn hoved ferdig", textContent: "Ferdig", onclick: () => lukkRoller() })));
  for (const b of bokser) b.firstChild.onchange = async () => {
    const nye = ROLLER.filter((r, i) => bokser[i].firstChild.checked), ny = b.firstChild.value === "Administrator", paa = b.firstChild.checked;
    if (ny && await spor(paa ? `Gjøre ${p.navn} til administrator?` : `Fjerne ${p.navn} som administrator?`, paa ? "En administrator ser alt, kan betale ut som kassereren, og bestemmer hvem som får tilgang." : B.sammeBruker(p, meg_()) ? "Da kan du ikke lenger gi andre tilgang, og du kan ikke angre det selv." : "Da kan ikke personen gi andre tilgang lenger.", paa ? "Ja, gi tilgang" : "Ja, fjern", "Nei", !paa) !== "ja") { b.firstChild.checked = !paa; return; }
    lagreRoller(() => Lager.settRoller(p.id, nye, meg_(), ADMIN), nye.length ? p.navn + ": " + nye.join(", ").toLowerCase() + "." : "Rollene til " + p.navn + " er fjernet.");
  };
  return gardin;
}
async function lagreRoller(gjor, ferdig) {
  try { await gjor(); } catch (e) { await kasserer().catch(() => {}); return meld(e.message, true); }
  const feil = await Lager.lagOversikt().catch(e => e.message); await kasserer(); meld(ferdig + " " + (feil || ""), !!feil);
}
// Mangler året sats, sier skjemaet for kjøring hva det venter på. Kvitteringer trenger ingen sats.
const forsteAar = Object.keys(B.SATSER)[0];
const visSatsaar = liste => { const aar = idag().slice(0, 4), t = "Velg en dato fra og med " + forsteAar + ", ikke fram i tid."; $("uDatoErr").textContent = t; $("avreiseErr").textContent = t + (B.manglerSats(liste, aar) ? " Kjøring i " + aar + " kan føres når kassereren har bekreftet satsene for året." : ""); };
visSatsaar([]);
/* Kontroll mot banken: summen fra banken mot det som er merket som utbetalt i året. */
const betaltI = (lister, aar) => lister.filter(l => (l.utbetalt || "").startsWith(aar)).reduce((s, l) => s + l.sum.sum, 0);
async function visBank(lister) {
  const naa = idag().slice(0, 4), aarene = [naa, ...new Set(lister.map(l => (l.utbetalt || "").slice(0, 4)).filter(a => a && a < naa))].sort().reverse(), valgt = aarene.includes($("bankAar").value) ? $("bankAar").value : naa, alle = await Lager.avstemming();
  $("bankAar").replaceChildren(...aarene.map(a => el("option", { value: a, textContent: a }))); $("bankAar").value = valgt;
  const vis = () => { const aar = $("bankAar").value, i = betaltI(lister, aar), kr = alle[aar] ?? null, bank = kr == null ? null : Math.round(kr * 100), ulik = bank == null ? 0 : bank - i;
    if (!$("bankSum").dataset.rort) $("bankSum").value = bank == null ? "" : B.visKr(bank).replace(" kr", ""); $("bankSvar").className = bank == null ? "" : ulik ? "ulik" : "lik";
    $("bankSvar").textContent = `Merket som utbetalt i appen i ${aar}: ${B.visKr(i)}. ` + (bank == null ? "Summen fra banken er ikke fylt ut." : ulik ? `Stemmer ikke. Banken viser ${B.visKr(Math.abs(ulik))} ${ulik > 0 ? "mer" : "mindre"}.` : "Stemmer med banken."); };
  $("bankAar").onchange = () => { delete $("bankSum").dataset.rort; vis(); }; vis(); $("bankSkjema").hidden = !erKasserer();
  const ferdig = await Lager.ferdigeAar(), las = () => { $("bankSum").disabled = $("bankLagre").disabled = !!ferdig[$("bankAar").value]; }; las(); const bytt = $("bankAar").onchange; $("bankAar").onchange = () => { bytt(); las(); };
}
/* Regnskapet for et tidligere år: kassereren retter det som trengs, og merker det så som ferdig. Da låses året. */
async function visRegnskap(lister) {
  const naa = idag().slice(0, 4), aarene = [...new Set(lister.flatMap(l => [B.aar(l), (l.utbetalt || "").slice(0, 4)]))].filter(a => a && a < naa).sort().reverse(), ferdig = await Lager.ferdigeAar(), bank = await Lager.avstemming();
  $("regnTom").hidden = !!aarene.length; $("regnBoks").hidden = !aarene.length; $("regnTom").textContent = "Fra 1. januar " + (+naa + 1) + " kan du gjøre ferdig regnskapet for " + naa + " her.";
  if (!aarene.length) return;
  const valgt = aarene.includes($("regnAar").value) ? $("regnAar").value : aarene.find(a => !ferdig[a]) || aarene[0];
  $("regnAar").replaceChildren(...aarene.map(a => el("option", { value: a, textContent: a + (ferdig[a] ? " (ferdig)" : "") }))); $("regnAar").value = valgt;
  const vis = () => {
    const aar = $("regnAar").value, f = ferdig[aar], rest = Lager.gjenstaar(lister, aar), k = rest.filter(l => B.steg(l) === "kontroll").length, b = rest.length - k, sum = bank[aar], i = betaltI(lister, aar);
    const bankTekst = sum == null ? "Summen fra banken er ikke fylt ut." : Math.round(sum * 100) === i ? "Summen fra banken stemmer." : "Summen fra banken stemmer ikke.";
    $("regnStatus").textContent = f ? `Regnskapet for ${aar} ble gjort ferdig ${B.visDato(f.dato)} av ${f.av}. Alt i året er låst.` : `Regnskapet for ${aar} er åpent. Du kan fortsatt kontrollere, rette og merke som utbetalt. ` + (rest.length ? `Dette må gjøres først: ${[k && k + " til kontroll", b && b + " klar til å betale"].filter(Boolean).join(", ")}. ` : "Alt er behandlet. ") + bankTekst;
    $("regnArk").textContent = "Se på Excel-arket for " + aar; $("regnFerdig").textContent = "Merk regnskapet for " + aar + " som ferdig";
    $("regnFerdig").hidden = !!f || !erKasserer(); $("regnFerdig").disabled = !!rest.length; $("regnAapne").hidden = !f || !erAdmin();
    $("regnFerdig").onclick = async () => {
      if (await spor("Er regnskapet for " + aar + " ferdig?", (sum != null && Math.round(sum * 100) === i ? "" : bankTekst + "\n\n") + "Da låses året, og ingenting i det kan endres. Bare en administrator kan åpne det igjen.", "Ja, lås " + aar, "Nei, ikke ennå") !== "ja") return;
      $("regnFerdig").disabled = true; meld("Lager siste utgave av Excel-arket …");
      try { await Lager.gjorFerdig(aar, idag(), M365.epost()); await kasserer(); meld("Regnskapet for " + aar + " er ferdig og låst."); } catch (e) { await kasserer().catch(() => {}); meld("Året ble ikke låst: " + e.message, true); }
    };
  };
  $("regnAar").onchange = vis; vis();
}
$("regnArk").onclick = () => aapneArk($("regnAar").value);
$("regnAapne").onclick = async () => {
  const aar = $("regnAar").value; if (await spor("Åpne regnskapet for " + aar + " igjen?", "Da kan kassereren endre i året. Har revisor allerede fått arket, må revisor få det på nytt. Det blir notert hvem som åpnet det.", "Ja, åpne", "Nei, behold låst", true) !== "ja") return;
  try { await Lager.aapneAar(aar, idag(), M365.epost()); await kasserer(); meld("Regnskapet for " + aar + " er åpnet igjen."); } catch (e) { meld(e.message, true); }
};
$("bankSum").oninput = () => { $("bankSum").dataset.rort = "1"; }; // det som er skrevet, men ikke lagret, blir stående når listen oppdateres
$("bankSkjema").onsubmit = async e => {
  e.preventDefault(); const t = $("bankSum").value.replace(/kr/i, "").trim(), aar = $("bankAar").value; let ore = null; try { if (t) ore = B.ore(t); } catch { ore = NaN; } if (t && !Number.isFinite(ore)) return meld("Beløpet er ikke gyldig. Skriv for eksempel 12 450,00.", true);
  $("bankLagre").disabled = true; meld("Lagrer …");
  try { await Lager.settBank(aar, t ? ore / 100 : null, idag(), M365.epost()); delete $("bankSum").dataset.rort; await kasserer(true); const feil = await Lager.lagOversikt().catch(e => e.message); meld(feil || (t ? "Summen fra banken er lagret, og Excel-arket er oppdatert." : "Summen fra banken er fjernet."), !!feil); }
  catch (x) { meld(x.message, true); } finally { $("bankLagre").disabled = $("bankSum").disabled; }
};
/* Kjøresatser. En ny sats gjelder bare turer fra og med datoen, aldri bakover. */
const satsTekst = s => B.visKr(s.km) + " per km, og " + B.visKr(s.passasjer) + " per km for hver passasjer";
async function visSatser() {
  const liste = await Lager.satser(), dag = idag(), naa = B.sats(dag), kommer = liste.filter(s => s.fra > dag); visSatsaar(liste);
  $("satsNaa").textContent = naa ? "Nå gjelder: " + satsTekst(naa) + "." : "Satsene for i år er ikke bekreftet ennå.";
  $("satsKommer").replaceChildren(...kommer.map(s => el("li", { className: "rad" }, el("div", { className: "mid" }, el("strong", { textContent: "Fra " + B.visDato(s.fra) }), el("small", { textContent: satsTekst(s) })),
    ...(erKasserer() ? [el("button", { type: "button", className: "lenke", textContent: "Fjern", ariaLabel: "Fjern satsen fra " + B.visDato(s.fra), onclick: async () => {
      if (await spor("Fjerne satsen?", "Satsen fra " + B.visDato(s.fra) + " blir ikke tatt i bruk.", "Ja, fjern", "Nei") !== "ja") return;
      try { await Lager.fjernSats(s.fra, idag()); await visSatser(); meld("Satsen er fjernet."); } catch (e) { meld(e.message, true); } } })] : []))));
  const aar = dag.slice(0, 4), mangler = B.manglerSats(liste, aar), gammel = mangler && B.forrigeSats(liste, aar);
  $("satsFra").min = mangler ? aar + "-01-01" : dag; $("satsBoks").hidden = !erKasserer(); $("satsSporsmal").hidden = !mangler || !erKasserer();
  if (mangler) { $("satsSpor").textContent = "Er kjøresatsene de samme i " + aar + "?"; $("satsForrige").textContent = "I fjor: " + satsTekst(gammel) + "."; }
}
/* Nytt år: kassereren bekrefter med ett trykk, eller legger inn nye satser fra 1. januar. */
$("satsJa").onclick = async () => {
  const aar = idag().slice(0, 4); $("satsJa").disabled = true;
  try { await Lager.bekreftSats(aar, idag(), M365.epost()); await visSatser(); meld("Satsene er bekreftet for " + aar + "."); } catch (e) { meld(e.message, true); } finally { $("satsJa").disabled = false; }
};
$("satsEndre").onclick = () => { $("satsBoks").open = true; $("satsFra").value = idag().slice(0, 4) + "-01-01"; $("satsBoks").scrollIntoView({ block: "center" }); $("satsKm").focus({ preventScroll: true }); };
$("satsSkjema").onsubmit = async e => {
  e.preventDefault(); const les = id => { try { return B.ore($(id).value.replace(/kr/i, "").trim()); } catch { return null; } }, ny = { fra: $("satsFra").value, km: les("satsKm"), passasjer: les("satsPass") };
  try {
    B.nySats(await Lager.satser(), ny, idag());
    if (await spor("Legge inn ny sats?", `Fra ${B.visDato(ny.fra)}: ${satsTekst(ny)}. Turer før denne datoen, og alt som er sendt inn, beholder den gamle satsen.`, "Ja, legg inn", "Nei") !== "ja") return;
    await Lager.leggSats(ny, idag(), M365.epost()); $("satsSkjema").reset(); $("satsBoks").open = false; await visSatser(); meld("Den nye satsen er lagt inn. Den gjelder turer fra " + B.visDato(ny.fra) + ".");
  } catch (x) { meld(x.message, true); }
};
/* Den nye Excel-boken lages første gang kassereren åpner appen i et nytt år. */
let synker = null;
const synk = () => synker ||= (async () => {
  if (!kanSe()) return; const nye = await hentNytt();
  if (!await Lager.nyttAar()) { if (nye && !$("hjem").hidden && !document.querySelector("dialog[open]")) await hjem(); return; }
  const feil = await Lager.lagOversikt().catch(e => e.message); if (document.querySelector("dialog[open]")) return;
  if (!$("kasserer").hidden) { await kasserer(); meld(feil || "Ny Excel-bok for " + idag().slice(0, 4) + " er laget.", !!feil); }
  else if (!$("hjem").hidden) { await hjem(); visUtbetalt(mineSendte); }
})().catch(e => { if (!$("kasserer").hidden) meld("Excel-boken for det nye året ble ikke laget: " + e.message, true); }).finally(() => { synker = null; });
/* Personer som kassereren legger inn. De kommer rett inn i Excel-boken. */
let personen;
const harKonto = e => { const d = e.toLowerCase().split("@")[1] || ""; return d === OPPSETT.kontoer || d.endsWith("." + OPPSETT.kontoer); };
const FELT = { navn: "folkNavn", konto: "folkKonto", telefon: "folkTelefon", adresse: "folkAdresse", postnr: "folkPost", sted: "folkSted", epost: "folkEpost" };
function visPerson(p) {
  personen = p || null; const [postnr, sted] = B.postdeler(p?.poststed); for (const f in FELT) $(FELT[f]).value = { ...p, postnr, sted }[f] || ""; $("folkTittel").textContent = p ? "Endre person" : "Legg til person"; $("folkFjern").hidden = !p || !erAdmin(); /* kassereren kan legge til og endre, bare administrator kan fjerne */ $("folkFeil").textContent = ""; $("folkVindu").showModal();
}
$("nyPerson").onclick = () => visPerson(); $("folkAvbryt").onclick = () => $("folkVindu").close();
async function lagreFolk(gjor, ferdig) {
  for (const b of $("folkVindu").querySelectorAll("button")) b.disabled = true;
  try { await gjor(); $("folkVindu").close(); const feil = await Lager.lagOversikt().catch(e => e.message); await kasserer(); meld(ferdig + " " + (feil || "Excel-arket er oppdatert."), !!feil); }
  catch (e) { $("folkFeil").textContent = e.message; } finally { for (const b of $("folkVindu").querySelectorAll("button")) b.disabled = false; }
}
$("folkSkjema").onsubmit = async e => {
  e.preventDefault(); const v = {}; for (const f in FELT) v[f] = $(FELT[f]).value.replace(/\s+/g, " ").trim();
  const feil = !v.navn ? "Skriv navnet." : v.konto && B.kontofeil(v.konto) || (v.epost && !/^[\w.+-]+@[\w-]+(\.[\w-]+)+$/.test(v.epost) ? "E-postadressen ser ikke riktig ut." : v.telefon && !B.telefon(v.telefon) ? "Telefonnummeret skal ha 8 siffer." : v.postnr && !/^\d{4}$/.test(v.postnr) ? "Postnummeret skal ha 4 siffer." : ""); $("folkFeil").textContent = feil; if (feil) return;
  if (personen && roller(personen).includes("Administrator") && v.epost.toLowerCase() !== (personen.epost || "").toLowerCase() && (!erAdmin() || !B.kanAdmin({ ...personen, epost: v.epost }, ADMIN.domene))) { $("folkFeil").textContent = erAdmin() ? "En administrator må ha e-postadresse hos Hørselsforbundet." : "Bare en administrator kan endre e-postadressen til en administrator."; return; }
  if (v.konto) v.konto = B.visKonto(v.konto); v.telefon = B.telefon(v.telefon); v.poststed = [v.postnr, v.sted].filter(Boolean).join(" "); delete v.postnr; delete v.sted; const { lister, ...gammel } = personen || { id: crypto.randomUUID() };
  // Navnet er byttet på en adresse som er i bruk: er det en ny person, for eksempel en ny kasserer, skal ikke den forriges kontonummer bli stående.
  const byttet = gammel.egen && gammel.epost && gammel.epost.toLowerCase() === v.epost.toLowerCase() && gammel.navn !== v.navn && await spor("Har en ny person overtatt adressen?", `${gammel.navn} blir endret til ${v.navn}. Er det en ny person på ${v.epost}, tømmes de gamle opplysningene, og den nye må fylle ut «Om meg» før noe kan sendes inn. Det som er ført fra før, endres ikke.`, "Ja, ny person", "Nei, bare rettet navn"); if (byttet === null) return;
  lagreFolk(() => byttet === "ja" ? Lager.nyInnehaver({ ...gammel, ...v }) : Lager.lagrePersonen({ ...gammel, ...v }), v.navn + " er lagret." + (!personen && v.epost ? harKonto(v.epost) ? " Mappen er laget. Personen kan bruke appen når noen har gitt tilgang til mappen i SharePoint." : " Trykk «Før for personen» for å føre kjøring og kvitteringer." : ""));
};
$("folkFjern").onclick = async () => {
  if (!erAdmin()) return;
  const p = personen; $("folkVindu").close(); if (await spor(`Fjerne ${p.navn} fra listen?`, "Det personen har sendt inn, slettes ikke.", "Ja, fjern", "Nei, behold", true) !== "ja") return;
  try { await Lager.fjernPersonen(p.id, ADMIN.domene); const feil = await Lager.lagOversikt().catch(e => e.message); await kasserer(); meld(p.navn + " er fjernet. " + (feil || "")); } catch (e) { meld(e.message, true); }
};
const avkrysset = id => [...$(id).querySelectorAll("input.velg:checked")].map(i => i.value);
/* Knappene sier hva de gjelder, og følger med nederst på skjermen så lenge noe i listen er krysset av. */
let betalSum = new Map();
function visValgt() {
  const k = avkrysset("tilKontroll").length, b = avkrysset("personer"), kr = B.visKr(b.reduce((s, v) => s + (betalSum.get(v) || 0), 0));
  $("kontroller").textContent = k ? `Merk ${k} som kontrollert` : "Merk avkryssede som kontrollert"; $("betalt").textContent = b.length ? `Merk ${b.length} som utbetalt, ${kr}` : "Merk avkryssede som utbetalt";
  $("kontroller").parentElement.classList.toggle("aktiv", !!k); $("betalt").parentElement.classList.toggle("aktiv", !!b.length);
}
/* Steg 1: haken settes på alle bilagene i innsendingen. Steget sjekkes på nytt, for en annen kan ha gjort noe imens. */
$("kontroller").onclick = async () => {
  const ids = new Set(avkrysset("tilKontroll")); if (!ids.size) return meld("Sett hake ved det du har kontrollert.", true);
  $("kontroller").disabled = $("betalt").disabled = true; meld("Lagrer …");
  try {
    const valgt = (await Lager.lister()).filter(l => ids.has(l.id) && B.steg(l) === "kontroll");
    for (const l of valgt) for (const t of B.godkjente(l)) if (!(l.kontroll || {})[t.id]) await Lager.settKontroll(l.id, t.id, true, idag(), M365.epost());
    await kasserer(); const sum = valgt.reduce((s, l) => s + l.sum.sum, 0), tekst = antall(valgt.length, "innsending", "innsendinger") + " er kontrollert. " + (sum ? B.visKr(sum) + " er klart til å betales. " : "");
    meld(tekst); const post = await varsle((await Lager.lister()).filter(l => ids.has(l.id))); if (post) meld(tekst + post); const feil = await Lager.lagOversikt().catch(e => e.message); if (feil) meld(tekst + post + feil, true);
  } catch (e) { await kasserer().catch(() => {}); meld("Ikke alt ble merket: " + e.message, true); } finally { $("kontroller").disabled = $("betalt").disabled = false; }
};
/* Steg 2: betalingslisten åpnes ved siden av nettbanken. */
$("betalingsliste").onclick = () => {
  const lag = async () => { const { dato, klokken } = B.naa(); return ReisePdf.betalingsliste({ org: OPPSETT.lag, farge: OPPSETT.farge, test: OPPSETT.test, dato, klokken, personer: Samleliste.perPerson((await Lager.lister()).filter(l => B.steg(l) === "betal")) }); };
  if (bred.matches) iNettleser(lag()); else visStort("Betalingsliste", [{ type: "application/pdf", hent: lag }]);
};
$("betalt").onclick = async () => {
  const ids = new Set(avkrysset("personer").flatMap(v => v.split(","))); if (!ids.size) return meld("Sett hake ved dem du har betalt.", true);
  try {
    const valgt = (await Lager.lister()).filter(l => ids.has(l.id) && B.steg(l) === "betal"), pp = Samleliste.perPerson(valgt);
    if (valgt.length !== ids.size) { await kasserer(); return meld("Listen er endret av en annen. Se over og prøv igjen.", true); }
    // Datoen pengene gikk ut av banken. Er en utbetaling angret for å rette noe, foreslås den gamle datoen, så den ikke flytter seg til et nytt år.
    const min = valgt.map(l => l.innsendt).sort().at(-1), gamle = [...new Set(valgt.map(l => (l.statuslogg || []).filter(s => s.foer).at(-1)?.foer || ""))], felt = el("input", { type: "date", min, max: idag(), value: gamle.length === 1 && gamle[0] ? gamle[0] : idag(), ariaLabel: "Datoen det ble betalt i banken" });
    const svar = spor("Er det betalt?", pp.map(p => p.navn + ": " + B.visKr(p.sum)).join("\n") + (pp.length > 1 ? "\nTil sammen: " + B.visKr(pp.reduce((s, p) => s + p.sum, 0)) : "") + "\n\nDatoen det ble betalt i banken:\n", "Ja, utbetalt", "Nei, ikke ennå"); $("sporTekst").append(felt); if (await svar !== "ja") return;
    if (!felt.value || felt.value < min || felt.value > idag()) return meld("Ble ikke merket. Datoen må være fra " + B.visDato(min) + " til i dag.", true);
    await merkBetalt(valgt, felt.value);
  } catch (e) { meld("Ble ikke merket: " + e.message, true); }
};
// Går pengene til et annet kontonummer, står det ved navnet i kassererens liste.
const hvemNavn = l => l.person.navn + (l.mottaker ? " (utbetales til " + l.mottaker.navn + ")" : "");
/* Trykk på «Utbetalt» for å angre. */
const betalKnapp = l => !l.utbetalt || !l.sum.sum || !erKasserer() || B.laastAv(l) ? merke(l) : el("button", { type: "button", className: "merke ok trykk", textContent: merke(l).textContent, ariaLabel: `Endre utbetalingen til ${B.mottaker(l).navn}`,
  onclick: async e => { e.stopPropagation(); if (await spor("Vil du endre?", `${B.visKr(l.sum.sum)} til ${B.mottaker(l).navn} står som utbetalt ${B.visDato(l.utbetalt)}. Var det feil?`, "Ja, det er ikke betalt", "Nei, behold", true) !== "ja") return;
    try { meld("Lagrer …"); await Lager.angreUtbetalt(l.id, idag(), M365.epost()); await kasserer(); meld("Utbetalingen er angret. Excel-arket oppdateres …"); // lista først, Excel etterpå
      const feil = await Lager.lagOversikt().catch(x => x.message); meld("Utbetalingen er angret. " + (feil || "Excel-arket er oppdatert."), !!feil); } catch (x) { meld("Ble ikke endret: " + x.message, true); } } });
async function merkBetalt(valgt, dato) {
  const sum = B.visKr(valgt.reduce((s, l) => s + l.sum.sum, 0));
  $("betalt").disabled = true; meld("Lagrer …");
  try {
    const n = await Lager.merkUtbetalt(valgt.map(l => l.id), dato, M365.epost()); await kasserer(); // lista oppdateres med en gang, Excel etterpå
    const tekst = f => n === valgt.length ? sum + " er merket som utbetalt. " + f : `${n} av ${valgt.length} ble merket nå. Resten var allerede merket av en annen. ${f}`;
    meld(tekst("Excel-arket oppdateres …"), n !== valgt.length);
    const ids = new Set(valgt.map(l => l.id)), post = await varsle((await Lager.lister()).filter(l => ids.has(l.id) && l.utbetalt === dato)); // den som sendte inn, får kvittering
    const feil = await Lager.lagOversikt().catch(e => e.message); meld(tekst(post + (feil || "Excel-arket er oppdatert.")), n !== valgt.length || !!feil);
  } catch (e) { meld("Ikke alt ble merket: " + e.message, true); } finally { $("betalt").disabled = false; }
};
async function lagExcel(lister, register, avstemming, aar = idag().slice(0, 4), egen, kopi, bilag) {
  if (!egen) lister = lister.filter(l => B.iBok(l, aar));
  await hentExcel(); const { dato, klokken } = B.naa(), logo = await bytes(await (await fetch(OPPSETT.logo.fil)).blob());
  return Oversikt(ExcelJS, lister, { lag: OPPSETT.lag, logo, aar, oppdatert: B.visInnsendt({ innsendt: dato, klokken }), perPerson: Samleliste.perPerson, folk: Samleliste.folk(lister, register), avstemming, egen, kopi, bilag, tapt: OPPSETT.tapt, farge: OPPSETT.farge });
}
async function hentExcel() { if (!window.ExcelJS) await new Promise((ok, feil) => document.head.append(el("script", { src: "assets/exceljs.min.js", onload: ok, onerror: () => feil(new Error("Excel-delen ble ikke lastet.")) }))); }
/* Excel-arket: kassereren får alt, den som sender inn får bare sitt eget. Kan lastes ned eller sendes fra egen postkasse. */
const XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
async function excelFil(egen, aar = idag().slice(0, 4)) {
  const alle = await (egen ? Lager.mine() : Lager.lister()), navn = M365.navn().replace(/\s+/g, " ").trim();
  return { navn: `${egen ? "Reiseregninger og kvitteringer " + navn : "Kopi av reiseregninger og kvitteringer " + OPPSETT.bok + " " + aar} ${idag()}.xlsx`, blob: new Blob([egen ? await lagExcel(alle, [], {}, undefined, true) : await lagExcel(alle, await Lager.personer(), await Lager.avstemming(), aar, false, true)], { type: XLSX }) };
}
/* Til revisor: Excel-arket og alle bilagene i én fil. Bilagsnummeret i arket er lenke til bilaget. */
async function revisorFil(aar, underveis) {
  const lister = (await Lager.lister()).filter(l => B.iBok(l, aar)); if (!lister.length) throw new Error("Ingenting er sendt inn i " + aar + ".");
  const { filer, mangler } = await Lager.bilagsfiler(lister, underveis), ark = await lagExcel(lister, await Lager.personer(), await Lager.avstemming(), aar, false, true, pdf => { const f = filer.find(f => f.id === pdf.id); return f ? "Bilag/" + f.navn : ""; });
  const tekst = ["Reiseregninger og kvitteringer, " + OPPSETT.lag + " " + aar, "", "1. Pakk ut hele filen først. Høyreklikk på den og velg «Pakk ut alle».", "2. Åpne Excel-arket.", "3. Trykk på bilagsnummeret i arket for å åpne bilaget.", "", "Bilagene ligger i mappen «Bilag». Hvert bilag heter det samme som bilagsnummeret i arket.",
    "Er et bilag lagt til senere, står det T1, T2 og så videre bak nummeret.", ...(mangler.length ? ["", "Disse bilagene ble ikke funnet: " + mangler.join(", ")] : [])].join("\r\n");
  return { antall: filer.length, mangler, navn: `Til revisor ${OPPSETT.bok} ${aar}.zip`, blob: lagZip([{ navn: "Les dette først.txt", bytes: new TextEncoder().encode("\ufeff" + tekst) }, { navn: `Reiseregninger og kvitteringer ${OPPSETT.bok} ${aar}.xlsx`, bytes: new Uint8Array(ark) }, ...filer.map(f => ({ navn: "Bilag/" + f.navn, bytes: f.bytes }))]) };
}
const manglerTekst = f => f.mangler.length ? " Disse bilagene ble ikke funnet: " + f.mangler.join(", ") + "." : "";
const tidligereAar = async () => { const naa = idag().slice(0, 4); return [...new Set((await Lager.lister().catch(() => [])).flatMap(l => [B.aar(l), (l.utbetalt || "").slice(0, 4)]))].filter(a => a && a < naa).sort().reverse(); };
$("tilRevisor").ontoggle = async () => { if (!$("tilRevisor").open) return; const valgt = $("revAar").value, naa = idag().slice(0, 4); $("revAar").replaceChildren(...[naa, ...await tidligereAar()].map(a => el("option", { value: a, textContent: a + (a === naa ? " (i år)" : +a === naa - 1 ? " (i fjor)" : "") }))); if (valgt) $("revAar").value = valgt; };
const revAar = () => $("revAar").value || idag().slice(0, 4);
$("revLast").onclick = async () => {
  $("revLast").disabled = true; meld("Henter bilagene …");
  try { const f = await revisorFil(revAar(), (n, av) => meld(`Henter bilag ${n + 1} av ${av} …`)); lastNed(f.blob, f.navn); meld(`Arket er lastet ned med ${antall(f.antall, "bilag", "bilag")}, i én fil.${manglerTekst(f)}`, !!f.mangler.length); } catch (e) { meld(e.message, true); } finally { $("revLast").disabled = false; }
};
/* Se på arket i appen: samme bok som på SharePoint, men uten nedlasting og uten å åpne eller låse den. */
async function visArk(aar) {
  $("arkFaner").replaceChildren(); $("arkPlass").textContent = "Henter arket …";
  try {
    const alle = await Lager.lister(), bytes = await lagExcel(alle, await Lager.personer(), await Lager.avstemming(), aar, false, true, pdf => pdf.id ? "app:" + encodeURIComponent(pdf.id) : ""), bok = new ExcelJS.Workbook(); await bok.xlsx.load(bytes);
    const ferdig = (await Lager.ferdigeAar())[aar]; for (const w of bok.worksheets) w.getCell("B3").value = ferdig ? `Regnskapet for ${aar} er ferdig og låst ${B.visDato(ferdig.dato)}.` : "Bare til å lese. Alt kommer fra appen.";
    if ($("arkVindu").open && $("arkAar").value === aar) Visning.vis(bok, $("arkFaner"), $("arkPlass"), OPPSETT.farge, (id, navn) => { const hent = () => Lager.hentPdf({ pdf: { id } }); if (bred.matches) iNettleser(hent()); else visStort(navn === "Åpne PDF" ? "Bilag" : navn, [{ type: "application/pdf", hent }]); });
  } catch (e) { $("arkPlass").textContent = "Arket kunne ikke vises: " + e.message; }
}
$("seExcel").onclick = () => aapneArk(idag().slice(0, 4));
async function aapneArk(aar) {
  const naa = idag().slice(0, 4); $("arkAar").replaceChildren(el("option", { value: aar, textContent: aar })); $("arkVindu").showModal(); visArk(aar);
  const aarene = [naa, ...await tidligereAar()], valgt = $("arkAar").value;
  $("arkAar").replaceChildren(...aarene.map(a => el("option", { value: a, textContent: a }))); $("arkAar").value = valgt; $("arkAar").hidden = aarene.length < 2;
};
/* Brede ark: knapper for å bla sidelengs, for rullefeltet ligger helt nederst og er lett å overse. */
const arkBla = () => { const p = $("arkPlass"), maks = p.scrollWidth - p.clientWidth; $("arkBla").hidden = maks < 2; $("arkVenstre").disabled = p.scrollLeft < 2; $("arkHoyre").disabled = p.scrollLeft > maks - 2; };
$("arkVenstre").onclick = () => $("arkPlass").scrollBy({ left: -$("arkPlass").clientWidth * .7, behavior: "smooth" });
$("arkHoyre").onclick = () => $("arkPlass").scrollBy({ left: $("arkPlass").clientWidth * .7, behavior: "smooth" });
/* Bilaget til høyre fyller plassen fra der det begynner og ned til kanten av vinduet. Da kan det alltid rulles helt ned, uansett hvor langt ned listen til venstre er rullet. */
const detaljHoyde = () => { const d = $("detalj"); if (bred.matches && !$("kasserer").hidden) d.style.setProperty("--detaljTopp", Math.max(12, Math.round(d.getBoundingClientRect().top)) + "px"); };
/* Er ruten i bunn eller topp, ruller musehjulet hele siden. Nettleseren gjør det ikke selv når siden er forstørret, for da mangler en brøkdel av et punkt på bunnen. */
let ruteRullet = 0, sideMaal = 0, sideRullet = 0;
$("detalj").addEventListener("scroll", () => { ruteRullet = performance.now(); }, { passive: true });
$("detalj").addEventListener("wheel", e => {
  const d = $("detalj"), naa = performance.now(), y = e.deltaY * [1, 24, innerHeight][e.deltaMode]; if (!y || e.ctrlKey || e.shiftKey || Math.abs(e.deltaX) > Math.abs(e.deltaY)) return;
  if (y > 0 ? d.scrollTop + d.clientHeight < d.scrollHeight - 2 : d.scrollTop > 2) return;
  e.preventDefault(); if (naa - ruteRullet < 150 && naa - sideRullet > 150) { ruteRullet = naa; return; } // samme bevegelse som nettopp rullet ruten, skal ikke ta med seg siden
  sideMaal = Math.max(0, Math.min(document.documentElement.scrollHeight - innerHeight, (naa - sideRullet < 250 ? sideMaal : scrollY) + y)); sideRullet = naa; scrollTo({ top: sideMaal, behavior: Math.abs(y) < 50 ? "instant" : "smooth" });
}, { passive: false });
addEventListener("scroll", detaljHoyde, { passive: true }); addEventListener("resize", detaljHoyde); new ResizeObserver(detaljHoyde).observe($("kasserer"));
$("arkPlass").addEventListener("scroll", arkBla, { passive: true }); addEventListener("resize", arkBla); new MutationObserver(arkBla).observe($("arkPlass"), { childList: true });
$("arkAar").onchange = () => visArk($("arkAar").value);
$("arkLukk").onclick = () => $("arkVindu").close();
$("arkVindu").addEventListener("close", () => { $("arkFaner").replaceChildren(); $("arkPlass").replaceChildren(); });
const tilB64 = blob => new Promise((ok, feil) => { const r = new FileReader(); r.onload = () => ok(r.result.split(",")[1]); r.onerror = () => feil(r.error); r.readAsDataURL(blob); });
for (const [id, egen] of [["excel", false], ["mittLast", true]]) $(id).onclick = async () => {
  $(id).disabled = true; meld("Lager Excel-arket …");
  try { const f = await excelFil(egen, egen ? undefined : revAar()); lastNed(f.blob, f.navn); meld("Excel-arket er lastet ned."); } catch (e) { meld(e.message, true); } finally { $(id).disabled = false; }
};
let sendEgen = true, sendBilag = false;
for (const [id, egen, bilag] of [["revSend", false, true], ["arkSend", false, false], ["mittSend", true, false]]) $(id).onclick = () => {
  sendEgen = egen; sendBilag = bilag; $("excelTittel").textContent = bilag ? "Send arket med alle bilagene" : "Send Excel-arket på e-post"; if (!egen) $("excelTil").value = ""; else $("excelTil").value = M365.epost(); $("excelFeil").textContent = ""; $("excelTekst").textContent = egen ? "Arket inneholder det du har sendt inn, og kontonummeret ditt." : (bilag ? `Excel-arket og alle bilagene for ${revAar()} sendes i én fil.` : `Excel-arket for ${revAar()} sendes uten bilagene.`) + " Det inneholder navn, adresse og kontonummer til alle. Send det bare til noen som skal ha det, for eksempel revisor."; $("excelVindu").showModal();
};
$("excelAvbryt").onclick = () => $("excelVindu").close();
$("excelSkjema").onsubmit = async e => {
  e.preventDefault(); const til = $("excelTil").value.trim(); if (!/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(til)) { $("excelFeil").textContent = "E-postadressen ser ikke riktig ut."; return; }
  const knapper = $("excelVindu").querySelectorAll("button"); for (const b of knapper) b.disabled = true; $("excelFeil").textContent = "Sender …";
  try {
    const f = !sendBilag ? await excelFil(sendEgen, sendEgen ? undefined : revAar()) : await revisorFil(revAar(), (n, av) => { $("excelFeil").textContent = `Henter bilag ${n + 1} av ${av} …`; }); $("excelFeil").textContent = "Sender …";
    if (f.blob.size > 2_900_000) throw new Error(!sendBilag ? "Arket er for stort for e-post. Last det ned i stedet." : "Filen er for stor for e-post. Trykk «Last ned med bilagene», og gi den på en minnepenn eller del den fra SharePoint.");
    if (sendBilag && f.mangler.length && await spor("Noen bilag mangler", manglerTekst(f).trim() + " Vil du sende likevel?", "Ja, send", "Nei") !== "ja") { $("excelFeil").textContent = "Ikke sendt."; return; }
    await M365.graf("POST", "/me/sendMail", { kropp: { saveToSentItems: true, message: { subject: f.navn.replace(/\.(xlsx|zip)$/, ""), body: { contentType: "Text", content: `Hei\n\n${!sendBilag ? `Her er Excel-arket med reiseregninger og utlegg fra ${OPPSETT.lag}.` : `Her er reiseregninger og utlegg fra ${OPPSETT.lag} for ${revAar()}, med Excel-arket og alle bilagene i én fil. Lagre filen, høyreklikk på den og velg «Pakk ut alle». Trykk på bilagsnummeret i arket for å åpne bilaget.`}\n\nHilsen\n${M365.navn()}` },
      toRecipients: [{ emailAddress: { address: til } }], attachments: [{ "@odata.type": "#microsoft.graph.fileAttachment", name: f.navn, contentType: f.blob.type, contentBytes: await tilB64(f.blob) }] } } });
    $("excelVindu").close(); meld(M365.prove ? "Prøvesiden sender ikke e-post. I den ferdige appen ville dette blitt sendt til " + til + "." : (sendBilag ? "Arket med alle bilagene" : "Excel-arket") + " er sendt til " + til + ".");
  } catch (x) { $("excelFeil").textContent = "Ble ikke sendt: " + x.message; } finally { for (const b of knapper) b.disabled = false; }
};
$("slettProver").onclick = async () => {
  if (!confirm("Slette alle prøvelistene du har sendt inn?")) return;
  try { const n = await Lager.slettProver(); await Lager.lagOversikt(); await kasserer(); meld(antall(n, "prøveliste", "prøvelister") + " er slettet."); } catch (e) { meld(e.message, true); }
};

/* ===== Veiledning for første innlogging. Microsofts side åpnes i en ny fane, så veiledningen blir liggende her. ===== */
const SIKKERHET = "https://mysignins.microsoft.com/security-info";
const VEILEDNING = () => [
  ["Hva er en tilgangsnøkkel?", ["Slik setter du opp innloggingen på en ny telefon eller PC, med en tilgangsnøkkel.",
    "En tilgangsnøkkel er innlogging uten passord. På telefonen bruker du ansiktet, fingeren eller koden, som når du låser den opp.",
    "På PC bruker du det samme som når du låser opp PC-en: ansikt, finger eller PIN-kode i Windows, eller fingeren på en Mac. Du kan også bruke telefonen: PC-en viser en kode som du skanner med kameraet på telefonen.",
    "En tilgangsnøkkel er en av de sikreste måtene å logge inn på. Den følger en felles standard som Apple, Google og Microsoft står bak. Den virker bare på den ekte siden, så ingen kan lure den fra deg med en falsk e-post eller nettside.",
    "Bare du kan bruke den. Det trengs både telefonen eller PC-en din og ansiktet, fingeren eller koden din."],
    "Mister du telefonen, får den nye telefonen tilgangsnøkkelen når du logger inn med samme Apple- eller Google-konto."],
  ["Dette trenger du", ["Telefonen din.", "E-postadressen og passordet du har fått hos Hørselsforbundet.", "Omtrent fem minutter."],
    "Appen er bare for dem som har e-postadresse hos Hørselsforbundet og tilgang til SharePoint-siden for styret. Logg inn med den samme kontoen som du bruker der. Med jobbadresse eller privat adresse slipper du ikke inn."],
  ["Telefonen tar vare på tilgangsnøkkelen", ["Du trenger ingen ny app. iPhone lagrer tilgangsnøkkelen i Passord-appen, Android lagrer den hos Google.", "Telefonen må ha skjermlås med ansikt, fingeravtrykk eller kode.", "Har du flere enheter med samme Apple- eller Google-konto, får de tilgangsnøkkelen også."],
    "Vil du heller bruke appen Microsoft Authenticator, går det også. Velg den i steg 4."],
  ["Åpne Microsofts side", ["Trykk på knappen under. Microsofts side åpnes i en ny fane.", "Denne veiledningen blir liggende i fanen du er i nå. Er noe uklart, kan du gå tilbake hit og lese.", "Logg inn med e-postadressen din hos Hørselsforbundet og passordet ditt."], null, true],
  ["Legg til en tilgangsnøkkel", ["Trykk «Legg til påloggingsmetode».", "Velg «Tilgangsnøkkel». Noen steder heter den «Passnøkkel».", "Følg det Microsoft viser på skjermen.", "Når telefonen spør om du vil lagre tilgangsnøkkelen, trykker du «Fortsett».", "Sitter du på en PC, kan du velge å bruke telefonen. Da skanner du koden på skjermen med kameraet på telefonen."]],
  ["Ferdig", ["Gå tilbake til denne fanen.", "Trykk «Logg inn med Microsoft».", "Velg ansikt, fingeravtrykk eller PIN-kode.", "Spør Microsoft om du vil forbli pålogget? Svar «Ja». Da slipper du å logge inn hver gang."],
    "Står du fast? Ta kontakt med " + [OPPSETT.kontakt.navn.replace(/^Kassereren$/, "kassereren"), OPPSETT.kontakt.telefon].filter(Boolean).join(", ") + "."]
];
let veilNr = 0;
function visVeiledning() {
  const steg = VEILEDNING(), [tittel, punkter, merknad, lenke] = steg[veilNr];
  $("veilSteg").textContent = `Steg ${veilNr + 1} av ${steg.length}`; $("veilTittel").textContent = tittel;
  $("veilTekst").replaceChildren(...(veilNr === 0 ? punkter.map(p => el("p", { textContent: p })) : [el("ol", {}, ...punkter.map(p => el("li", { textContent: p })))]), // første steg er forklaring, ikke en liste å gjøre
    ...(lenke ? [el("a", { className: "btn hoved", href: SIKKERHET, target: "_blank", rel: "noopener", textContent: "Åpne Microsofts side i en ny fane" })] : []),
    ...[].concat(merknad || []).map(m => el("p", { className: "hint", textContent: m })));
  $("veilTilbake").hidden = veilNr === 0; $("veilNeste").textContent = veilNr === steg.length - 1 ? (innlogget ? "Til forsiden" : "Lukk veiledningen") : "Neste";
}
let innlogget = false;
// Boksen ligger under innloggingen. Er man logget inn, flyttes den til siden «Veiledning» i menyen.
const apneVeiledning = () => { $("veilBoks").hidden = false; $("visVeiledning").setAttribute("aria-expanded", true); veilNr = 0; visVeiledning(); };
const lukkVeiledning = () => { $("veilBoks").hidden = true; $("visVeiledning").setAttribute("aria-expanded", false); };
const veiledning = () => { $("veilPlass").append($("veilBoks")); apneVeiledning(); };
$("visVeiledning").onclick = () => { if ($("veilBoks").hidden) { apneVeiledning(); $("veilTittel").focus(); } else lukkVeiledning(); };
$("veilTilbake").onclick = () => { veilNr--; visVeiledning(); $("veilTittel").focus(); };
$("veilNeste").onclick = () => { if (veilNr === VEILEDNING().length - 1) { if (innlogget) location.hash = "#/"; else { lukkVeiledning(); $("loggInn").focus(); } return; } veilNr++; visVeiledning(); $("veilTittel").focus(); };

/* ===== Start ===== */
const loggInn = annen => M365.loggInn(annen).catch(e => meld("Innloggingen startet ikke: " + e.message, true));
$("loggInn").onclick = () => loggInn(false);
$("annenKonto").onclick = () => loggInn(true);
// Bare fra forsiden og kassererdelen, og ikke mens noe lagres. Da går ingenting tapt om siden går innom Microsoft.
/* Ny utgave av appen: siden lastes på nytt av seg selv, men bare når ingen holder på med noe (ingen skjema, vindu eller bilag åpent). */
const utgave = () => fetch("assets/app.js", { method: "HEAD", cache: "no-store" }).then(r => r.headers.get("etag") || r.headers.get("last-modified")).catch(() => null);
let denne = null; utgave().then(u => { denne = u; });
async function nyUtgave() {
  if (!denne || document.hidden || !kanForlate() || $("sporsmal").open || document.querySelector("#innsendte .valgt, details.roller[open], #satsBoks[open], #bankSum[data-rort]")) return;
  const u = await utgave(); if (u && u !== denne) return location.reload();
  if (location.hash === "#/kasserer") kasserer(true).catch(() => {}); // nye innsendinger kommer fram uten at kassereren må oppdatere
}
setInterval(nyUtgave, 3 * 60 * 1000); document.addEventListener("visibilitychange", nyUtgave);
const kanForlate = () => !endret && !$("folkVindu").open && !$("sendtVindu").open && /^(#\/(kasserer)?)?$/.test(location.hash) && !$("betalt").disabled;
addEventListener("pageshow", e => { if (e.persisted) location.reload(); }); // tilbake fra Microsofts side uten å logge inn
$("loggUt").onclick = () => M365.loggUt();
(async () => {
  let inne = false;
  try { inne = await M365.start(kanForlate); } catch (e) { meld(/AADSTS50105/.test(e.message) ? "Du har ikke tilgang til appen. Ta kontakt med " + OPPSETT.kontakt.navn + "." : "Innloggingen virket ikke. Prøv igjen. (" + (e.errorCode || e.message) + ")", true); }
  if (inne && !M365.slippInn()) { inne = false; meld("Du er logget inn som " + M365.epost() + ". Appen er bare for dem som har e-postadresse hos Hørselsforbundet. Trykk «Bruk en annen konto».", true); }
  if (!inne) { // Uten innlogging: menyen har bare «Veiledning», som åpner boksen under innloggingen
    $("annenKonto").hidden = !M365.sist(); $("inn").hidden = false; document.querySelector("nav").hidden = false; document.querySelectorAll("nav a.inne").forEach(a => a.hidden = true);
    const ute = () => { if (location.hash !== "#/veiledning") return; apneVeiledning(); $("veilBoks").scrollIntoView({ block: "start" }); $("veilTittel").focus(); history.replaceState(null, "", "#/"); };
    addEventListener("hashchange", ute); ute(); return;
  }
  innlogget = true;
  nyttLager = (bruker, person) => { const l = lagLager({ graf: M365.graf, hentFil: M365.hentFil, driveId: OPPSETT.driveId, mappeId: OPPSETT.mappeId, serie: OPPSETT.serie, bok: OPPSETT.bok, bruker, gyldig: harKonto, test: OPPSETT.test === true, excel: lagExcel,
    pdfer: (l, turer) => lagPdfer(l.person, turer, l.innsendt, l.klokken, l.mottaker, l.foertAv),
    tilleggPdf: async (nr, info, blob, t) => ({ filnavn: B.bilagsfil(t, nr), pdf: new Blob([await ReisePdf.lagTillegg({ nr, dato: info.dato, kvittering: { type: info.type, bytes: await bytes(blob) } })], { type: "application/pdf" }) }),
    aapen: AapenBok({ graf: M365.graf, hentExcel: async () => { await hentExcel(); return ExcelJS; } }), dagen: t => B.naa(t ? new Date(t) : new Date()).dato }); return person ? { ...l, person: async () => person } : l; };
  Lager = nyttLager(M365.epost());
  $("hvem").textContent = M365.navn() + " (" + M365.epost() + ")"; document.querySelector("nav").hidden = false; $("mittSend").hidden = $("revSend").hidden = $("arkSend").hidden = !M365.harPost();
  visMeny(); await sjekkRolle().catch(() => {});
  // Egen mappe: kassererens app lager den, og tilgangen settes i SharePoint. Kassereren selv får sin første gang.
  let mappe = await Lager.harMappe().catch(() => true); if (!mappe && kanSe()) mappe = await Lager.motta({ tving: true }).then(() => true, () => false);
  if (!mappe) { $("utenMappe").hidden = false; document.querySelectorAll("nav a.inne").forEach(a => a.hidden = true); meld(""); return; }
  await Lager.ferdigeAar().catch(() => {});
  await Lager.satser().then(visSatsaar).catch(() => meld("Kjøresatsene ble ikke hentet. Last siden på nytt.", true));
  await fortsettFor(); addEventListener("hashchange", vis); vis().then(synk);
  document.addEventListener("visibilitychange", () => { if (document.hidden || !kanForlate()) return; M365.forny(); synk();
    // Appen lå åpen i bakgrunnen: hent på nytt, så en utbetaling vises med én gang.
    if (!$("hjem").hidden && !$("sendtVindu").open && !$("sporsmal").open) hjem().then(() => visUtbetalt(mineSendte)).catch(() => {}); });
})();
