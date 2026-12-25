/* Reiseregning – lagring i SharePoint.
   Reiseregninger/<år>/<nummer> <dato> KM|KV <hva>.pdf     ett bilag per kjøring og kvittering
   Reiseregninger/<år>/Samlet/<reiseregning>.pdf          alt fra én innsending, det samme som sendes på e-post
   Reiseregninger/Reiseregninger og kvitteringer <lag> <år>.xlsx                én bok for hvert år, lages på nytt fra listene hver gang
   Reiseregninger/Appdata/innsendt/<id>.json              én fil per innsendt liste (fasiten)
   Reiseregninger/Appdata/kladder/<bruker>/               turer som ikke er sendt inn, kvitteringer og «Om meg»
   Reiseregninger/Appdata/nummer/<nummer>.json            én fil per bilagsnummer som er tatt, slettes ikke med listen
   Hver liste har sin egen fil, så to som sender inn samtidig, kan aldri skrive over hverandre. */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory(require("./beregning.js"));
  else root.lagLager = factory(root.Beregning);
})(typeof self !== "undefined" ? self : this, function (B) {
  "use strict";
  const JSONTYPE = "application/json";
  const XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
  const aarFor = B.aar;
  const filnavn = t => t.replace(/["*:<>?/\\|#%~&{}]/g, "-").replace(/\s+/g, " ").trim();

  /* graf(metode, sti, {kropp,type,hvis}), hentFil(adresse) → Blob, bruker = fast bruker-id, excel(lister, personer, avstemming, år) → bytes, dagen(tidspunkt) → norsk dato */
  return function lagLager({ graf, hentFil, driveId, mappeId, serie, bok, bruker, excel, aapen = null, dagen = t => (t || new Date().toISOString()).slice(0, 10), vent = ms => new Promise(ok => setTimeout(ok, ms)) }) {
    const drev = "/drives/" + driveId, kladder = "Appdata/kladder/" + bruker, innsendt = "Appdata/innsendt";
    const sti = s => drev + "/items/" + mappeId + ":/" + s.split("/").map(d => { if (!d || d === "." || d === "..") throw nekt(); return encodeURIComponent(d); }).join("/");
    // Navn og ID-er som står i filene i mappen, kan andre ha endret. De brukes bare når fila faktisk ligger der den skal.
    const nekt = () => Object.assign(new Error("Fila ligger ikke der den skal, og blir ikke brukt."), { status: 403 });
    const ellers = (verdi, ...koder) => e => { if (koder.includes(e.status)) return verdi; throw e; };
    const post = s => graf("GET", sti(s)).catch(ellers(null, 404));
    const slettId = id => graf("DELETE", drev + "/items/" + id).catch(ellers(null, 404));
    const lesJson = async p => JSON.parse(await (await hentFil(p["@microsoft.graph.downloadUrl"])).text());
    const skriv = (s, kropp, type, hvis, konflikt) => graf("PUT", sti(s) + ":/content" + (konflikt ? "?@microsoft.graph.conflictBehavior=" + konflikt : ""), { kropp, type, hvis });
    const skrivJson = (s, o, hvis, konflikt) => skriv(s, JSON.stringify(o), JSONTYPE, hvis, konflikt);

    async function filerI(s) {
      const ut = []; let neste = sti(s) + ":/children?$top=200";
      while (neste) { const r = await graf("GET", neste).catch(ellers({ value: [] }, 404)); ut.push(...r.value); neste = r["@odata.nextLink"]; }
      return ut;
    }
    const mappe = async s => (await filerI(s)).filter(p => /\.json$/.test(p.name));
    const lest = new Map(); // filer som ikke er endret siden sist, leses ikke på nytt
    async function lesAlle(poster) {
      const ut = [];
      for (let i = 0; i < poster.length; i += 8) ut.push(...await Promise.all(poster.slice(i, i + 8).map(async p => {
        const k = p.id + p.eTag; if (!lest.has(k)) lest.set(k, await lesJson(p)); return structuredClone(lest.get(k));
      })));
      return ut;
    }

    const lister = async () => (await lesAlle(await mappe(innsendt))).sort((a, b) => a.id.localeCompare(b.id));

    /* ===== Turer som ikke er sendt inn ===== */
    const turer = async () => (await kladdene()).filter(t => !t.slettet);
    async function kladdene() {
      const mine = await lesAlle((await mappe(kladder)).filter(p => p.name !== "person.json"));
      if (!mine.length) return mine;
      // Ble nettet borte rett etter innsending, kan en kladd ligge igjen. Den skal ikke kunne sendes to ganger.
      const sendt = new Set((await lister()).flatMap(l => l.turer.map(t => t.id)));
      return mine.filter(t => !sendt.has(t.id));
    }
    // Kvitteringene til en kladd ligger i brukerens egen kladdemappe og heter <tur-id>-<tilfeldig>.jpg/pdf.
    const finnVedlegg = (egne, turId, id) => { const p = egne.find(f => f.id === id && f.name.startsWith(turId + "-")); if (!p) throw nekt(); return p; };
    const slettVedlegg = async (turId, id) => { try { await slettId(finnVedlegg(await filerI(kladder), turId, id).id); } catch (e) { if (e.status !== 403) throw e; } };
    // PDF-ene ligger i årsmappene og i <år>/Samlet.
    async function pdfFil(id) {
      for (let a = 2025; a <= +iAar() + 1; a++) for (const s of [a + "", a + "/Samlet"]) { const p = (await filerI(s)).find(f => f.id === id && /\.pdf$/i.test(f.name)); if (p) return p; }
      throw nekt();
    }
    const medFiler = async t => { const egne = await filerI(kladder); return { ...t, kvitteringer: await Promise.all(t.kvitteringer.map(async k => {
      const p = finnVedlegg(egne, t.id, k.fil);
      return { ...k, blob: (await hentFil(p["@microsoft.graph.downloadUrl"])).slice(0, undefined, k.type) };
    })) }; };
    async function tur(id) { const t = (await turer()).find(x => x.id === id); return t && medFiler(t); }

    async function lagreTur(t) {
      const navn = kladder + "/" + t.id + ".json", gammel = await post(navn), forrige = gammel && await lesJson(gammel), for_ = gammel ? forrige.kvitteringer : [];
      for (const k of t.kvitteringer) {
        if (!k.fil) k.fil = (await skriv(kladder + "/" + t.id + "-" + crypto.randomUUID() + (k.type === "image/jpeg" ? ".jpg" : ".pdf"), k.blob, k.type)).id;
      }
      await skrivJson(navn, { ...t, kvitteringer: t.kvitteringer.map(({ navn, type, fil }) => ({ navn, type, fil })), ...(gammel && forrige.nr ? { nr: forrige.nr } : {}) });
      const beholdt = new Set(t.kvitteringer.map(k => k.fil));
      for (const k of for_) if (!beholdt.has(k.fil)) await slettVedlegg(t.id, k.fil);
    }
    async function slettTur(id) {
      const p = await post(kladder + "/" + id + ".json"); if (!p) return;
      const t = await lesJson(p); await slettId(p.id); for (const k of t.kvitteringer || []) await slettVedlegg(id, k.fil);
    }

    /* ===== Søppelbøtten ===== Det som kastes, blir liggende med bildene, men får datoen i «slettet». turer() hopper over det,
       så det kommer aldri med i sum eller innsending. Kladden har samme navn som turens id, så samme tur fra kjøreboken finnes bare én gang. */
    async function merk(id, slettet) {
      const navn = kladder + "/" + id + ".json", p = await post(navn); if (!p) throw new Error("Den finnes ikke lenger.");
      const { slettet: _, ...t } = await lesJson(p); await skrivJson(navn, slettet ? { ...t, slettet } : t, p.eTag);
    }
    const kast = (id, dato) => merk(id, dato), hentTilbake = id => merk(id);
    async function botte(dato) {
      const ut = [];
      for (const t of await kladdene()) if (t.slettet) {
        if (Date.parse(dato) - Date.parse(t.slettet) > 30 * 864e5) await slettTur(t.id).catch(() => {}); else ut.push(t);
      }
      return ut.sort((a, b) => b.slettet.localeCompare(a.slettet));
    }

    /* ===== Om meg ===== */
    const person = async () => { const p = await post(kladder + "/person.json"); return p && lesJson(p); };
    const lagrePerson = p => skrivJson(kladder + "/person.json", p);

    /* ===== Bilagsnummer ===== Et nummer tas ved å lage en fil med nummeret som navn, 0001-HD-2026.json. SharePoint lar bare én lage den,
       så to som sender samtidig, får hvert sitt. Filene slettes aldri, og da brukes ikke et nummer på nytt. Prøver har egen rekke (P0001-HD-2026).
       Nummeret skrives også på kladden. Stopper innsendingen, bruker neste forsøk de samme numrene. */
    const numre = "Appdata/nummer", siffer = n => String(n).padStart(4, "0");
    async function medNumre(turer, aarstall, prove) {
      const aar = (serie ? serie + "-" : "") + aarstall;
      const p = prove ? "P" : "", min = nr => new RegExp(`^${p}\\d{4,}-${aar}$`).test(nr || "");
      const ut = turer.map(t => min(t.nr) ? t : { ...t, nr: "" }); if (ut.every(t => t.nr)) return ut;
      const tatt = (await mappe(numre)).filter(f => min(f.name.slice(0, -5))).map(f => ({ f, n: parseInt(f.name.slice(p.length), 10) })).sort((a, b) => b.n - a.n);
      // Ble nettet borte rett etter at nummeret var tatt, står det ikke på kladden. Da finnes det blant de siste.
      const siste = await lesAlle(tatt.slice(0, 40).map(x => x.f)); let n = tatt.length ? tatt[0].n : 0;
      for (const t of ut) {
        if (t.nr) continue;
        const fra = siste.findIndex(x => x.sak === t.id && x.eier === bruker); if (fra >= 0) t.nr = p + siffer(tatt[fra].n) + "-" + aar;
        for (let i = 0; !t.nr; i++) {
          const nr = p + siffer(++n) + "-" + aar;
          try { await skrivJson(numre + "/" + nr + ".json", { sak: t.id, eier: bruker }, null, "fail"); t.nr = nr; }
          catch (e) { if ((e.status !== 409 && e.status !== 412) || i > 200) throw e; }
        }
        const navn = kladder + "/" + t.id + ".json", k = await post(navn); if (k) await skrivJson(navn, { ...await lesJson(k), nr: t.nr }, k.eTag);
      }
      return ut;
    }

    /* ===== Innsending ===== lag(turer med nr) gir { samlet: { pdf, filnavn }, bilag: [{ nr, pdf, filnavn }] }.
       Bilagene legges i årsmappen, den samlede i undermappen Samlet. Ingenting regnes som sendt før listen er lagret. */
    async function sendInn(liste, lag, si = () => {}) {
      await ferdigeAar(); liste = B.medBokaar(liste); // er året låst, havner den i året den sendes inn
      const aar = aarFor(liste), navn = innsendt + "/" + liste.id + ".json", hadde = liste.turer.some(t => t.nr);
      const turer = (await medNumre(liste.turer, aar, liste.test)).map(B.frysSats), laget = await lag(turer), lastet = [], feilet = async e => { for (const id of lastet) await slettId(id).catch(() => {}); throw e; };
      // Et avbrutt forsøk kan ha lagt igjen filer med de samme numrene, men andre navn.
      if (hadde) for (const f of await filerI(aar)) if (laget.bilag.some(b => f.name.startsWith(b.nr + " "))) await slettId(f.id);
      let samlet;
      try {
        for (const [i, b] of laget.bilag.entries()) {
          si(i + 1, laget.bilag.length); const f = await skriv(aar + "/" + filnavn(b.filnavn), b.pdf, "application/pdf"); lastet.push(f.id);
          const t = turer.find(t => t.nr === b.nr); turer[turer.indexOf(t)] = { ...t, pdf: { id: f.id, adresse: f.webUrl } };
        }
        samlet = await skriv(aar + "/Samlet/" + filnavn(laget.samlet.filnavn), laget.samlet.pdf, "application/pdf", null, "rename"); lastet.push(samlet.id);
      } catch (e) { await feilet(e); }
      const ferdig = { ...liste, turer: turer.map(t => ({ ...t, kvitteringer: t.kvitteringer.map(({ navn, type }) => ({ navn, type })) })), eier: bruker, filnavn: samlet.name, pdf: { id: samlet.id, adresse: samlet.webUrl } };
      // Når denne filen er skrevet, er reiseregningen sendt. Alt etterpå er rydding.
      try { await skrivJson(navn, ferdig, null, "fail"); }
      catch (e) {
        let finnes; try { finnes = await post(navn); } catch { throw e; } // vet ikke: la filene ligge
        if (!finnes) await feilet(e);
      }
      for (const t of liste.turer) await slettTur(t.id).catch(() => {});
      return ferdig;
    }


    /* ===== Hovedoversikten ===== */
    /* Personene kassereren har lagt inn. Ligger i SharePoint, aldri i koden. To kan endre samtidig uten at noe går tapt. */
    /* Hvem i personlisten er den som er logget inn? Først Microsoft-kontoen, så e-postadressen, så navnet hvis bare én har det.
       Har noen fått ny e-postadresse, finnes de da likevel, og adressen i listen og i Excel byttes. */
    const smaa = t => String(t || "").replace(/\s+/g, " ").trim().toLowerCase();
    const finnMeg = (alle, epost, id, navn) => {
      let i = id ? alle.findIndex(x => x.bruker === id) : -1; if (i >= 0) return i;
      i = alle.findIndex(x => smaa(x.epost) === smaa(epost)); if (i >= 0) return i;
      const like = alle.map((x, n) => [x, n]).filter(([x]) => navn && smaa(x.navn) === smaa(navn) && !(id && x.bruker && x.bruker !== id));
      return like.length === 1 ? like[0][1] : -1;
    };
    const PERSONER = "Appdata/personer.json", personer = async () => { const p = await post(PERSONER); return p ? lesJson(p) : []; };
    async function endrePersoner(endre) {
      for (let i = 0; i < 6; i++) {
        const p = await post(PERSONER), ny = endre(p ? await lesJson(p) : []);
        try { await skrivJson(PERSONER, ny, p && p.eTag, p ? null : "fail"); return ny; } catch (e) { if (e.status !== 409 && e.status !== 412) throw e; await vent(200 * i); }
      }
      throw new Error("Personen ble ikke lagret. Prøv igjen.");
    }
    const lagrePersonen = p => endrePersoner(alle => alle.some(x => x.id === p.id) ? alle.map(x => x.id === p.id ? p : x) : [...alle, p]), 
      /* «Om meg» i appen: det samme kommer i personlisten og i Excel. */
      lagreEgen = (epost, p, id) => endrePersoner(alle => { const i = finnMeg(alle, epost, id, p.navn), ny = { ...(alle[i] || { id: crypto.randomUUID() }), ...p, epost, ...(id ? { bruker: id } : {}), egen: true }; return i < 0 ? [...alle, ny] : alle.with(i, ny); }),
      /* Det kassereren alt har lagt inn om den som er logget inn. Brukes til å fylle ut «Om meg» første gang. */
      omMeg = async (epost, id, navn) => { const alle = await personer(), i = finnMeg(alle, epost, id, navn); return i < 0 ? null : alle[i]; },
      /* Det må alltid være en administrator igjen. */
      krevAdmin = (foer, etter, domene) => { if (foer.some(p => B.gyldigAdmin(p, domene)) && !etter.some(p => B.gyldigAdmin(p, domene))) throw new Error("Det må alltid være minst én administrator. Gi tilgangen til en annen først."); return etter; },
      fjernPersonen = (id, domene) => endrePersoner(alle => krevAdmin(alle, alle.filter(x => x.id !== id), domene)),
      /* Verv og tilgang. Sjekkes mot det som ligger lagret nå, ikke det som står på skjermen. Første gang noen velges, blir den som velger, også stående som administrator. */
      settRoller = (id, roller, meg, { faste, domene }) => endrePersoner(alle => {
        if (!B.erAdmin(alle, meg, { faste, domene })) throw new Error("Bare administrator kan gi verv og tilgang.");
        const p = alle.find(x => x.id === id); if (!p) throw new Error("Personen finnes ikke lenger.");
        if (roller.includes("Administrator") && !B.kanAdmin(p, domene)) throw new Error(p.navn + " må ha e-postadresse hos Hørselsforbundet for å være administrator. Legg den inn først.");
        const { rolle, ...rest } = p; let ut = alle.map(x => x.id === id ? { ...rest, roller, kasserer: roller.includes("Kasserer") } : x);
        if (!alle.some(x => B.gyldigAdmin(x, domene))) {
          if (B.sammeBruker(p, meg) && !roller.includes("Administrator")) throw new Error("Det må alltid være minst én administrator. Gi tilgangen til en annen først.");
          const i = ut.findIndex(x => B.sammeBruker(x, meg));
          if (i < 0) ut.push({ id: crypto.randomUUID(), navn: meg.navn, epost: meg.epost, bruker: meg.id, roller: ["Administrator"] }); else if (!(ut[i].roller || []).includes("Administrator")) ut = ut.with(i, { ...ut[i], roller: [...ut[i].roller || [], "Administrator"] });
        }
        return krevAdmin(alle, ut, domene);
      });

    /* ===== Ferdig regnskap ===== Kassereren merker et tidligere år som ferdig. Da kan ingenting i året endres, og Excel-boken lages ikke på nytt. En administrator kan åpne det igjen. */
    const FERDIG = "Appdata/ferdige-aar.json", ferdigeAar = async () => { const p = await post(FERDIG), f = p ? await lesJson(p) : {}; B.settFerdige(f); return f; };
    const laastFeil = aar => new Error("Regnskapet for " + aar + " er ferdig og låst. En administrator kan åpne det igjen.");
    const krevAapent = async (l, dato = "") => { const f = await ferdigeAar(), aar = B.laastAv(l) || (f[dato.slice(0, 4)] ? dato.slice(0, 4) : ""); if (aar) throw laastFeil(aar); };
    async function endreFerdige(endre) {
      for (let i = 0; i < 6; i++) {
        const p = await post(FERDIG), ny = endre(p ? await lesJson(p) : {});
        try { await skrivJson(FERDIG, ny, p && p.eTag, p ? null : "fail"); B.settFerdige(ny); return ny; } catch (e) { if (e.status !== 409 && e.status !== 412) throw e; await vent(200 * i); }
      }
      throw new Error("Det ble ikke lagret. Prøv igjen.");
    }
    const aapneAar = (aar, dato, av) => endreFerdige(({ [aar]: _, ...f }) => ({ ...f, logg: [...f.logg || [], { aar, dato, av, status: "Åpnet igjen" }] }));
    /* Det som må gjøres før året kan låses. */
    const gjenstaar = (alle, aar) => alle.filter(l => B.aar(l) <= aar && !B.laastAv(l) && B.steg(l) !== "ferdig");
    async function gjorFerdig(aar, dato, av) {
      if (!(aar < iAar())) throw new Error("Regnskapet kan gjøres ferdig når året er over.");
      const rest = async () => gjenstaar(await lister(), aar).length, mangler = n => new Error(n + (n === 1 ? " innsending" : " innsendinger") + " er ikke ferdig behandlet. Kontroller og betal først.");
      let n = await rest(); if (n) throw mangler(n);
      await lagOversikt(); // siste utgave av Excel-boken, før den låses
      const f = await endreFerdige(f => ({ ...f, [aar]: { dato, av }, logg: [...f.logg || [], { aar, dato, av, status: "Ferdig" }] }));
      n = await rest0(aar); if (n) { await aapneAar(aar, dato, av); throw mangler(n); } // noe kom inn akkurat da
      return f;
    }
    const rest0 = async aar => (await lister()).filter(l => B.aar(l) === aar && B.steg(l) !== "ferdig").length;

    /* Kassererens hake på ett bilag. Gir null når ingenting ble endret. */
    async function settKontroll(id, sak, paa, dato, av) {
      const navn = innsendt + "/" + id + ".json";
      for (let i = 0; i < 5; i++) {
        const p = await post(navn); if (!p) return null; const l = await lesJson(p), { [sak]: naa, ...resten } = l.kontroll || {}, logg = l.statuslogg || [];
        if (!!naa === paa || !l.turer.some(t => t.id === sak)) return null; await krevAapent(l);
        const ny = { ...l, kontroll: paa ? { ...resten, [sak]: { dato, av } } : resten, statuslogg: [...logg, { dato, hvem: av, sak, status: paa ? "Kontrollert" : "Hake fjernet" }] };
        try { await skrivJson(navn, ny, p.eTag); return ny; } catch (f) { if (f.status !== 412) throw f; }
      }
      throw new Error("Haken ble ikke lagret. Prøv igjen.");
    }
    /* Kassereren retter beløpet på en kvittering som er lest feil. Det gamle beløpet og grunnen blir stående i listen, så revisor ser hva som er rettet.
       regn: B.beregnListe, så summen for hele innsendingen blir riktig. */
    async function rettBelop(id, sak, belop, grunn, dato, av, regn) {
      const navn = innsendt + "/" + id + ".json";
      for (let i = 0; i < 5; i++) {
        const p = await post(navn); if (!p) return null; const l = await lesJson(p), t = l.turer.find(x => x.id === sak);
        await krevAapent(l); if (!t || t.type !== "utlegg") throw new Error("Bare beløpet på en kvittering kan rettes.");
        if (l.utbetalt) throw new Error("Dette er allerede utbetalt. Da kan ikke beløpet rettes.");
        const turer = l.turer.map(x => x === t ? { ...x, belop } : x);
        const ny = { ...l, turer, sum: regn(turer.filter(x => !(l.avvist || {})[x.id])), rettelser: [...l.rettelser || [], { sak, fra: t.belop, til: belop, grunn, dato, av }], statuslogg: [...l.statuslogg || [], { dato, hvem: av, sak, status: "Beløp rettet" }] };
        try { await skrivJson(navn, ny, p.eTag); return ny; } catch (f) { if (f.status !== 412) throw f; }
      }
      throw new Error("Rettelsen ble ikke lagret. Prøv igjen.");
    }
    /* Kassereren merker en tur eller kvittering som ikke godkjent (grunn), eller godkjenner den likevel (grunn = null). Bilaget står igjen, men teller ikke i summen. */
    async function avvis(id, sak, grunn, dato, av, regn) {
      const navn = innsendt + "/" + id + ".json";
      for (let i = 0; i < 5; i++) {
        const p = await post(navn); if (!p) return null; const l = await lesJson(p), { [sak]: naa, ...resten } = l.avvist || {};
        if (!l.turer.some(t => t.id === sak)) return null; await krevAapent(l);
        if (l.utbetalt) throw new Error("Dette er allerede utbetalt. Sett det til «Til utbetaling» først.");
        if (!!naa === !!grunn) return l;
        const avvist = grunn ? { ...resten, [sak]: { grunn, dato, av } } : resten;
        const ny = { ...l, avvist, sum: regn(l.turer.filter(t => !avvist[t.id])), statuslogg: [...l.statuslogg || [], { dato, hvem: av, sak, status: grunn ? "Ikke godkjent" : "Godkjent likevel", grunn: grunn || undefined }] };
        try { await skrivJson(navn, ny, p.eTag); return ny; } catch (f) { if (f.status !== 412) throw f; }
      }
      throw new Error("Det ble ikke lagret. Prøv igjen.");
    }
    // Beløp fra banken for hvert år, i kroner: { "2026": 1234.5, logg: [...] }. Fylles ut i appen.
    const AVSTEMMING = "Appdata/avstemming.json", avstemming = async () => { const p = await post(AVSTEMMING); return p ? lesJson(p) : {}; };
    async function settBank(aar, bank, dato, av) {
      if ((await ferdigeAar())[aar]) throw laastFeil(aar);
      for (let i = 0; i < 6; i++) {
        const p = await post(AVSTEMMING), naa = p ? await lesJson(p) : {}, ny = { ...naa, [aar]: bank, logg: [...naa.logg || [], { aar, bank, dato, av }] };
        try { await skrivJson(AVSTEMMING, ny, p && p.eTag, p ? null : "fail"); return ny; } catch (e) { if (e.status !== 409 && e.status !== 412) throw e; await vent(200 * i); }
      }
      throw new Error("Beløpet ble ikke lagret. Prøv igjen.");
    }
    // Kjøresatsene kassereren har lagt inn. Hentes når appen åpnes, og på nytt rett før noe sendes inn.
    const SATSFIL = "Appdata/satser.json", satser = async () => { const p = await post(SATSFIL), l = p ? await lesJson(p) : []; B.settSatser(l); return l; };
    async function endreSatser(endre) {
      for (let i = 0; i < 6; i++) {
        const p = await post(SATSFIL), ny = endre(p ? await lesJson(p) : []);
        try { await skrivJson(SATSFIL, ny, p && p.eTag, p ? null : "fail"); B.settSatser(ny); return ny; } catch (e) { if (e.status !== 409 && e.status !== 412) throw e; await vent(200 * i); }
      }
      throw new Error("Satsen ble ikke lagret. Prøv igjen.");
    }
    const leggSats = (ny, idag, av) => endreSatser(l => B.nySats(l, { ...ny, lagt: idag, av }, idag)), bekreftSats = (aar, idag, av) => endreSatser(l => B.bekreftSats(l, aar).map(s => s.lagt ? s : { ...s, lagt: idag, av })), fjernSats = (fra, idag) => endreSatser(l => B.utenSats(l, fra, idag));
    /* Én Excel-bok for hvert år. Årets bok og fjorårets lages på nytt hver gang. Ingenting leses fra dem. Eldre bøker lages bare på nytt når noe i dem ikke er betalt, eller er betalt i år. */
    const BOK = aar => `Reiseregninger og kvitteringer ${bok} ${aar}.xlsx`, iAar = () => dagen().slice(0, 4), aktuelle = () => [iAar(), String(iAar() - 1)];
    const oversiktAdresser = async () => (await Promise.all(aktuelle().map(async aar => ({ aar, adresse: (await post(BOK(aar)))?.webUrl })))).filter(b => b.adresse);
    /* Sant når året har skiftet og den nye boken ikke er laget. */
    const nyttAar = async () => { const [naa, foer] = aktuelle(); return !await post(BOK(naa)) && (!!await post(BOK(foer)) || (await lister()).length > 0); }; // også om et helt år er hoppet over

    /* Boken er åpen hos noen, så filen kan ikke byttes ut. Da skrives det nye rett inn i den. Bare én skriver om gangen; blir noen borte midt i, slipper neste til etter to minutter. */
    async function skrivIAapen(aar, fil) {
      const laas = "Appdata/skriver-" + aar + ".json"; let min;
      for (let i = 0; !min; i++) {
        try { min = await skrivJson(laas, { bruker }, null, "fail"); }
        catch (e) { if (e.status !== 409 || i > 15) throw e; const p = await post(laas); if (p && Date.now() - new Date(p.lastModifiedDateTime) > 120000) await slettId(p.id); else await vent(3000); }
      }
      let okt;
      try {
        okt = await aapen.aapne(fil.id, drev);
        const lister = (await lesAlle(await mappe(innsendt))).sort((a, b) => a.id.localeCompare(b.id));
        await okt.skriv(await excel(lister, await personer(), await avstemming(), aar));
      } finally { if (okt) await okt.lukk(); await slettId(min.id).catch(() => {}); }
    }

    const spor = poster => poster.map(p => p.id + p.eTag).sort().join();
    /* Lages alltid på nytt fra alle listene. Har en annen skrevet imens, eller kommet en ny liste, tas det en runde til. */
    async function lagOversikt() {
      const leses = new Set(aktuelle());
      for (let i = 0; i < 6; i++) {
        if (i) await vent(300 * i + Math.random() * 700);
        const gamle = {}; for (const aar of leses) gamle[aar] = await post(BOK(aar));
        const poster = await mappe(innsendt), lister = (await lesAlle(poster)).sort((a, b) => a.id.localeCompare(b.id)), aarene = new Set([iAar()]);
        for (const l of lister) { const aar = aarFor(l), fjor = aktuelle()[1]; if (aar < iAar() && (aar === fjor || l.innsendt >= fjor || (l.utbetalt ? l.utbetalt >= fjor : l.sum.sum))) aarene.add(aar); }
        if (gamle[aktuelle()[1]]) aarene.add(aktuelle()[1]); // også når siste liste i den er slettet
        const ferdig = await ferdigeAar(); for (const aar of aarene) if (ferdig[aar]) aarene.delete(aar); // låste år røres ikke
        const mangler = [...aarene].filter(aar => !leses.has(aar)); if (mangler.length) { mangler.forEach(aar => leses.add(aar)); i--; continue; }
        const folk = await personer(), bank = await avstemming(), aapne = []; let omigjen = false;
        for (const aar of aarene) {
          const gammel = gamle[aar], bytes = await excel(lister, folk, bank, aar);
          try { await skriv(BOK(aar), bytes, XLSX, gammel && gammel.eTag, gammel ? null : "fail"); }
          catch (e) { if (e.status === 409 || e.status === 412) omigjen = true; else if (e.status !== 423) throw e; else if (!aapen) aapne.push(aar); else try { await skrivIAapen(aar, gammel); } catch { aapne.push(aar); } }
        }
        if (omigjen || spor(await mappe(innsendt)) !== spor(poster)) continue;
        if (aapne.length) throw new Error(`Excel-boken for ${aapne.join(" og ")} er åpen hos noen. Den blir oppdatert neste gang noe sendes inn eller merkes.`);
        return;
      }
      throw new Error("Excel-boken ble ikke oppdatert nå. Den blir oppdatert neste gang noe sendes inn eller merkes.");
    }

    /* Merker lister som utbetalt. Er en liste merket av en annen i mellomtiden, beholdes den første datoen. Gir antall nye. */
    async function merkUtbetalt(ider, dato, av) {
      let nye = 0;
      for (const id of ider) for (let i = 0; ; i++) {
        const navn = innsendt + "/" + id + ".json", p = await post(navn); if (!p) break;
        const l = await lesJson(p); if (l.utbetalt) break; await krevAapent(l, dato);
        try { await skrivJson(navn, { ...l, utbetalt: dato, utbetaltAv: av }, p.eTag); nye++; break; }
        catch (e) { if (e.status !== 412 || i > 3) throw e; }
      }
      return nye;
    }

    /* Kassereren trykket feil: tilbake til «Til utbetaling». */
    async function angreUtbetalt(id, dato, av) {
      const navn = innsendt + "/" + id + ".json";
      for (let i = 0; ; i++) {
        const p = await post(navn); if (!p) return; const { utbetaltSett, ...l } = await lesJson(p); if (!l.utbetalt) return; await krevAapent(l);
        try { await skrivJson(navn, { ...l, utbetalt: "", utbetaltAv: "", statuslogg: [...l.statuslogg || [], { dato, hvem: av, status: "Til utbetaling", foer: l.utbetalt }] }, p.eTag); return; }
        catch (e) { if (e.status !== 412 || i > 3) throw e; }
      }
    }

    /* Eieren har sett beskjeden om utbetaling. Ligger på listen, så den vises én gang selv om man bruker både telefon og PC. */
    async function merkSett(ider) {
      for (const id of ider) { const navn = innsendt + "/" + id + ".json", p = await post(navn); if (p) await skrivJson(navn, { ...await lesJson(p), utbetaltSett: true }, p.eTag); }
    }

    /* Nytt bilag på noe som er sendt inn. Alt som er mottatt, står urørt: bilaget får egen PDF og nummeret til saken med T1, T2 … bak.
       lag(nr) gir { pdf, filnavn, info }. Endrer noen listen imens, tas det en runde til med nytt nummer. */
    async function leggTilBilag(id, sak, bilag, lag) {
      const navn = innsendt + "/" + id + ".json";
      for (let i = 0; i < 5; i++) {
        const p = await post(navn); if (!p) throw new Error("Innsendingen finnes ikke lenger.");
        const l = await lesJson(p), gamle = l.tillegg || []; if (l.eier !== bruker) throw new Error("Bare den som sendte inn, kan legge til bilag."); await krevAapent(l);
        const nr = bilag + "-T" + (gamle.filter(x => x.sak === sak).length + 1), { pdf, filnavn: n, info } = await lag(nr);
        const alt = await skriv(aarFor(l) + "/" + filnavn(n), pdf, "application/pdf", null, "rename"), ny = { ...l, tillegg: [...gamle, { ...info, nr, sak, pdf: { id: alt.id, adresse: alt.webUrl } }] };
        try { await skrivJson(navn, ny, p.eTag); return ny; }
        catch (e) {
          const naa = await post(navn).then(x => x && lesJson(x)); // svaret kan ha blitt borte etter at det ble lagret
          if (naa && (naa.tillegg || []).some(x => x.pdf.id === alt.id)) return naa;
          await slettId(alt.id).catch(() => {}); if (e.status !== 412) throw e;
        }
      }
      throw new Error("Bilaget ble ikke lagt til. Prøv igjen.");
    }

    /* Bare testutgaven: sletter egne prøvelister med PDF. Rører aldri lister som ikke er merket som test. */
    async function slettProver() {
      const poster = await mappe(innsendt); let n = 0;
      for (const p of poster) { const l = await lesJson(p); if (l.test !== true || l.eier !== bruker) continue; for (const x of [l, ...l.turer, ...l.tillegg || []]) if (x.pdf) await pdfFil(x.pdf.id).then(f => slettId(f.id), e => { if (e.status !== 403) throw e; }); await slettId(p.id); n++; }
      return n;
    }
    /* PDF-en til en liste eller et tillegg, til visning i appen. */
    // Ny utgave av en PDF etter en rettelse. SharePoint tar vare på den gamle i versjonsloggen.
    const byttPdf = async (id, blob) => graf("PUT", drev + "/items/" + (await pdfFil(id)).id + "/content", { kropp: blob, type: "application/pdf" });
    async function hentPdf(liste) { return hentFil((await pdfFil(liste.pdf.id))["@microsoft.graph.downloadUrl"]); }

    /* Bilagene til listene, hvert med bilagsnummeret som navn, til filen revisor får. mangler: numre der PDF-en ikke ligger i årsmappen lenger. */
    async function bilagsfiler(lister, underveis = () => {}) {
      const steder = []; for (let a = 2025; a <= +iAar() + 1; a++) steder.push(a + "", a + "/Samlet");
      const poster = new Map((await Promise.all(steder.map(filerI))).flat().filter(f => /\.pdf$/i.test(f.name)).map(f => [f.id, f]));
      const finnes = [], mangler = [], sett = new Set(), brukt = new Set();
      for (const l of lister) for (const [nr, pdf] of [...l.turer.filter(t => t.pdf).map(t => [t.nr, t.pdf]), ...(l.tillegg || []).map(x => [x.nr, x.pdf]), ...(l.turer.some(t => !t.pdf) ? [[B.bilagene(l) + "-samlet", l.pdf || {}]] : [])]) {
        if (pdf.id && sett.has(pdf.id)) continue; sett.add(pdf.id); const p = poster.get(pdf.id); if (!p) { mangler.push(nr); continue; }
        const grunn = String(nr).replace(/[^\w-]+/g, "-"); let navn = grunn; for (let n = 2; brukt.has(navn); n++) navn = grunn + "-" + n; brukt.add(navn); finnes.push({ id: pdf.id, navn: navn + ".pdf", p });
      }
      const filer = [];
      for (let i = 0; i < finnes.length; i += 6) { underveis(i, finnes.length); filer.push(...await Promise.all(finnes.slice(i, i + 6).map(async ({ id, navn, p }) => ({ id, navn, bytes: new Uint8Array(await (await hentFil(p["@microsoft.graph.downloadUrl"])).arrayBuffer()) })))); }
      return { filer, mangler };
    }

    return { hentPdf, bilagsfiler, byttPdf, turer, tur, medFiler, lagreTur, slettTur, kast, hentTilbake, botte, person, lagrePerson, lister, sendInn, lagOversikt, oversiktAdresser, merkUtbetalt, angreUtbetalt, merkSett, settKontroll, rettBelop, avvis, avstemming, settBank, ferdigeAar, gjorFerdig, aapneAar, gjenstaar, satser, leggSats, bekreftSats, fjernSats, personer, nyttAar, lagrePersonen, settRoller, lagreEgen, omMeg, fjernPersonen, leggTilBilag, slettProver };
  };
});
