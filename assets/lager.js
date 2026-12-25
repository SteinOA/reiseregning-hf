/* Reiseregning – lagring i SharePoint. Tilgangen settes på mappene i SharePoint, se TILGANG.md.
   Felles/                      alle som bruker appen: kjøresatser, hvilke år som er låst, og hvem kassereren er
   Personer/<e-postadresse>/    bare den ene personen, kassereren og administrator
     Bilag/<år>/                egen kopi av det som er sendt inn, med bilagsnummer
     Appdata/kladder|kvitteringer|sendt|tillegg|status/, person.json, sett.json
   Regnskap/                    bare kassereren og administrator
     <år>/<nummer> <dato> KM|KV <hva>.pdf, <år>/Samlet/, Reiseregninger og kvitteringer <lag> <år>.xlsx
     Appdata/innsendt/<id>.json (fasiten), nummer/, personer.json, avstemming.json
   Den som sender inn, skriver bare i sin egen mappe. Når kassereren åpner appen, henter motta() det nye, gir bilagsnummer, legger PDF-ene
   i årsmappen og legger en kopi med status tilbake hos den som sendte inn. Ingenting i personmappene brukes som fasit etter det. */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory(require("./beregning.js"));
  else root.lagLager = factory(root.Beregning);
})(typeof self !== "undefined" ? self : this, function (B) {
  "use strict";
  const JSONTYPE = "application/json";
  const XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
  const aarFor = B.aar;
  const filnavn = t => t.replace(/\p{Cs}/gu, "").replace(/["*:<>?/\\|#%~&{}]/g, "-").replace(/\s+/g, " ").trim();

  /* graf(metode, sti, {kropp,type,hvis}), hentFil(adresse) → Blob, bruker = e-postadressen, og navnet på mappen til den som er logget inn. pdfer(liste, turer) → { samlet, bilag }, tilleggPdf(nr, info, blob, tur) → { pdf, filnavn }, excel(lister, personer, avstemming, år) → bytes, dagen(tidspunkt) → norsk dato */
  return function lagLager({ graf, hentFil, driveId, mappeId, serie, bok, bruker, pdfer, tilleggPdf, gyldig = () => true, test, excel, aapen = null, dagen = t => (t || new Date().toISOString()).slice(0, 10), vent = ms => new Promise(ok => setTimeout(ok, ms)) }) {
    const drev = "/drives/" + driveId, R = "Regnskap/", FELLES = "Felles/", UTE = R + "Utenforstående", erUte = e => /^ute-[\w-]{1,90}$/.test(e || ""), M = e => (erUte(e) ? UTE : "Personer") + "/" + e + "/", P = e => M(e) + "Appdata/", MIN = P(bruker), kladder = MIN + "kladder", vedlegg = MIN + "kvitteringer", innsendt = R + "Appdata/innsendt";
    const sti = s => drev + "/items/" + mappeId + ":/" + s.split("/").map(d => { if (!d || d === "." || d === "..") throw nekt(); return encodeURIComponent(d); }).join("/");
    // Navn og ID-er som står i filene i mappen, kan andre ha endret. De brukes bare når fila faktisk ligger der den skal.
    const MB = 1048576, FORSTOR = MB * 25, MAKSSUM = MB * 150;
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

    /* ===== Det den innloggede selv har sendt inn ===== Leses bare fra egen mappe. Er det mottatt hos kassereren, gjelder utgaven i status/. */
    async function mine() {
      const side = await post(MIN + "tilside.json").then(p => p ? lesJson(p) : {}).catch(() => ({})), tilSide = [];
      const [sendt, status, tillegg, sett] = await Promise.all([mappe(MIN + "sendt").then(l => { const er = p => Object.hasOwn(side, p.name) && side[p.name]?.eTag === p.eTag; tilSide.push(...l.filter(er)); return lesAlle(l.filter(p => !er(p))); }), erUte(bruker) ? lister().then(alle => alle.filter(l => l.eier === bruker)) : mappe(MIN + "status").then(lesAlle), mappe(MIN + "tillegg").then(lesAlle), post(MIN + "sett.json").then(p => p ? lesJson(p) : [])]);
      const mottatt = new Map(status.map(x => [x.id, x])), brukt = new Set(status.flatMap(x => x.turer.map(t => t.id)));
      // Er samme tur sendt fra både telefon og PC, teller den én gang, slik kassererens app også gjør det.
      for (const x of sendt.sort((a, b) => a.id.localeCompare(b.id))) if (!mottatt.has(x.id)) { const turer = x.turer.filter(t => !brukt.has(t.id)); if (!turer.length) continue; for (const t of turer) brukt.add(t.id); mottatt.set(x.id, turer.length === x.turer.length ? x : { ...x, turer, sum: B.beregnListe(turer) }); }
      // Det kassereren har lagt til side, står som ikke godkjent og teller ikke med, så personen ser at det må sendes på nytt.
      for (const p of tilSide) { const [x] = await lesAlle([p]).catch(() => []), m = side[p.name]; if (x?.id && Array.isArray(x.turer) && x.person && !mottatt.has(x.id)) mottatt.set(x.id, { ...x, sum: B.beregnListe([]), avvist: Object.fromEntries(x.turer.map(t => [t.id, { grunn: "Ble ikke hentet. Før det og send det inn på nytt.", dato: m.dato, av: m.av }])) }); }
      return [...mottatt.values()].map(l => {
        const nye = tillegg.filter(x => x.liste === l.id && !(l.tillegg || []).some(y => y.id === x.id));
        return { ...l, eier: bruker, ...(nye.length ? { tillegg: [...l.tillegg || [], ...nye] } : {}), ...(l.utbetalt && sett.includes(l.id + " " + l.utbetalt) ? { utbetaltSett: true } : {}) };
      }).sort((a, b) => a.id.localeCompare(b.id));
    }
    /* Mappen lages av kassererens app, og tilgangen settes i SharePoint. Finnes den ikke, kan ikke personen bruke appen ennå. */
    const harMappe = async () => !!await graf("GET", sti("Personer/" + bruker)).catch(ellers(null, 404, 403));

    /* ===== Turer som ikke er sendt inn ===== */
    const turer = async () => (await kladdene()).filter(t => !t.slettet);
    async function kladdene() {
      const mine = await lesAlle(await mappe(kladder));
      if (!mine.length) return mine;
      // Ble nettet borte rett etter innsending, kan en kladd ligge igjen. Den skal ikke kunne sendes to ganger.
      const sendt = new Set((await lesAlle(await mappe(MIN + "sendt"))).flatMap(l => l.turer.map(t => t.id)));
      return mine.filter(t => !sendt.has(t.id));
    }
    // Kvitteringene til en kladd ligger i brukerens egen mappe og heter <tur-id>-<tilfeldig>.jpg/pdf.
    const finnVedlegg = (egne, turId, id) => { const p = egne.find(f => f.id === id && f.name.startsWith(turId + "-")); if (!p) throw nekt(); return p; };
    const slettVedlegg = async (turId, id) => { try { await slettId(finnVedlegg(await filerI(vedlegg), turId, id).id); } catch (e) { if (e.status !== 403) throw e; } };
    // PDF-ene ligger i egen mappe, og hos kassereren i årsmappene og <år>/Samlet.
    const aarene = () => Array.from({ length: +iAar() + 2 - 2025 }, (_, i) => 2025 + i + "");
    const egneSteder = e => [P(e) + "sendt", ...aarene().map(a => M(e) + "Bilag/" + a)], regnskapSteder = () => aarene().flatMap(a => [R + a, R + a + "/Samlet"]);
    async function pdfFil(id, steder = [...egneSteder(bruker), ...regnskapSteder()]) {
      for (const s of steder) { const p = (await filerI(s)).find(f => f.id === id && /\.pdf$/i.test(f.name)); if (p) return p; }
      throw nekt();
    }
    const medFiler = async (t, hvem = bruker) => { const egne = await filerI(P(hvem) + "kvitteringer"); return { ...t, kvitteringer: await Promise.all(t.kvitteringer.map(async k => {
      const p = finnVedlegg(egne, t.id, k.fil); if (p.size > FORSTOR) throw new Error("En kvittering er for stor.");
      return { ...k, blob: (await hentFil(p["@microsoft.graph.downloadUrl"])).slice(0, undefined, k.type) };
    })) }; };
    async function tur(id) { const t = (await turer()).find(x => x.id === id); return t && medFiler(t); }

    const krevStorrelse = b => { if (b?.size > FORSTOR) throw new Error("Filen er for stor. Den kan være høyst 25 MB."); };
    async function lagreTur(t) {
      if (t.kvitteringer.length > 30) throw new Error("Det kan være høyst 30 kvitteringer på én tur."); t.kvitteringer.forEach(k => krevStorrelse(k.blob));
      const navn = kladder + "/" + t.id + ".json", gammel = await post(navn), forrige = gammel && await lesJson(gammel), for_ = gammel ? forrige.kvitteringer : [];
      for (const k of t.kvitteringer) {
        if (!k.fil) k.fil = (await skriv(vedlegg + "/" + t.id + "-" + crypto.randomUUID() + (k.type === "image/jpeg" ? ".jpg" : ".pdf"), k.blob, k.type)).id;
      }
      await skrivJson(navn, { ...t, kvitteringer: t.kvitteringer.map(({ navn, type, fil }) => ({ navn, type, fil })) });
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
    /* Har en ny person overtatt adressen, for eksempel en ny kasserer, gjelder ikke det gamle før personen har fylt ut «Om meg» selv. Ellers kunne penger gått til den forrige. */
    const person = async () => { const p = await post(MIN + "person.json"); if (!p) return p; const [x, f] = await Promise.all([lesJson(p), forslag()]); return f?.forrige && f.forrige === p.eTag ? null : x; };
    const lagrePerson = async p => { await skrivJson(MIN + "person.json", p); sistMottatt = 0; };
    // Det kassereren alt har lagt inn om den som er logget inn. Fyller ut «Om meg» første gang.
    const forslag = async () => { const p = await post(MIN + "forslag.json"); return p && lesJson(p); };

    /* ===== Bilagsnummer ===== Et nummer tas ved å lage en fil med nummeret som navn, 0001-HD-2026.json. SharePoint lar bare én lage den,
       så to kasserere får aldri det samme. Filene slettes aldri, og da brukes ikke et nummer på nytt. Prøver har egen rekke (P0001-HD-2026).
       Stopper mottaket midt i, bruker neste forsøk de samme numrene. */
    const numre = R + "Appdata/nummer", siffer = n => String(n).padStart(4, "0");
    async function medNumre(turer, aarstall, prove, eier, brukte) {
      const aar = (serie ? serie + "-" : "") + aarstall;
      const p = prove ? "P" : "", min = nr => new RegExp(`^${p}\\d{4,}-${aar}$`).test(nr || "");
      const ut = turer.map(t => ({ ...t, nr: "" })); // nummeret kommer alltid herfra, aldri fra den som sendte inn
      const tatt = (await mappe(numre)).filter(f => min(f.name.slice(0, -5))).map(f => ({ f, n: parseInt(f.name.slice(p.length), 10) })).sort((a, b) => b.n - a.n);
      // Ble nettet borte rett etter at nummeret var tatt, finnes det blant numrene som ingen innsending har.
      const ledige = tatt.filter(x => !brukte.has(x.f.name.slice(0, -5))), siste = await lesAlle(ledige.map(x => x.f)); let n = tatt.length ? tatt[0].n : 0;
      for (const t of ut) {
        const fra = siste.findIndex(x => x.sak === t.id && x.eier === eier); if (fra >= 0) t.nr = p + siffer(ledige[fra].n) + "-" + aar;
        for (let i = 0; !t.nr; i++) {
          const nr = p + siffer(++n) + "-" + aar;
          try { await skrivJson(numre + "/" + nr + ".json", { sak: t.id, eier }, null, "fail"); t.nr = nr; }
          catch (e) { if ((e.status !== 409 && e.status !== 412) || i > 200) throw e; }
        }
      }
      return ut;
    }

    /* ===== Innsending ===== Alt legges i egen mappe. Når <id>.json er skrevet, er det sendt inn. lag(turer) gir { samlet: { pdf, filnavn } }.
       Kvitteringene blir liggende der de er, så kassererens app kan lage PDF-ene med bilagsnummer. */
    async function sendInn(liste, lag) {
      if (liste.turer.reduce((n, t) => n + t.kvitteringer.reduce((m, k) => m + (k.blob?.size || 0), 0), 0) > MAKSSUM) throw new Error("Kvitteringene er til sammen for store. Gjør PDF-ene mindre, eller slett noen og før dem på nytt etterpå.");
      const { samlet } = await lag(liste.turer), navn = MIN + "sendt/" + liste.id, pdf = await skriv(navn + ".pdf", samlet.pdf, "application/pdf");
      const ferdig = { ...liste, turer: liste.turer.map(({ nr, ...t }) => B.frysSats({ ...t, kvitteringer: t.kvitteringer.map(({ navn, type, fil }) => ({ navn, type, fil })) })), eier: bruker, filnavn: filnavn(samlet.filnavn), pdf: { id: pdf.id, adresse: pdf.webUrl } };
      // Alt etter denne er rydding.
      try { await skrivJson(navn + ".json", ferdig, null, "fail"); }
      catch (e) {
        let finnes; try { finnes = await post(navn + ".json"); } catch { throw e; } // vet ikke: la filene ligge
        if (!finnes) { await slettId(pdf.id).catch(() => {}); throw e; }
      }
      for (const t of liste.turer) await post(kladder + "/" + t.id + ".json").then(p => p && slettId(p.id)).catch(() => {});
      sistMottatt = 0; return ferdig;
    }

    /* ===== Mottak ===== Kjøres når kassereren åpner appen. Bare én om gangen, ellers kunne to ha tatt hvert sitt nummer til samme bilag.
       Det som ligger i en personmappe, kan personen selv ha endret. Derfor hentes bare kjente felt, eieren er alltid mappen det ligger i, og summen regnes på nytt. */
    let sistMottatt = 0, mottar = null, sisteRader = []; const dubletter = new Set();
    async function motta({ tving = false, underveis } = {}) {
      while (mottar) { const m = await mottar.catch(() => null); if (!tving && m) return { ...m, nye: 0 }; } // appen holder alt på: vent på den
      if (!tving && Date.now() - sistMottatt < 60000) return { nye: 0, feil: [], rader: sisteRader };
      mottar = hentInn(underveis, tving); try { return await mottar; } finally { mottar = null; }
    }
    /* Går nettleseren ned mens noe hentes, står det i sperren hva det var. Skjer det to ganger med det samme, hoppes det over i en uke, så resten kommer inn. */
    const STOPPET = R + "Appdata/stoppet.json", SKADET = "En innsending er skadet og ble ikke hentet.";
    async function endreStoppet(endre) {
      for (let i = 0; i < 6; i++) {
        const p = await post(STOPPET), ny = endre(p ? await lesJson(p) : {});
        try { await skrivJson(STOPPET, ny, p && p.eTag, p ? null : "fail"); return ny; } catch (e) { if (e.status !== 409 && e.status !== 412) throw e; await vent(200 * i); }
      }
      throw new Error("Det ble ikke lagret. Prøv igjen.");
    }
    /* Kassereren velger selv: prøve en fil på nytt, eller legge den til side. Filen blir liggende hos den som sendte den. Endres den, kommer den fram igjen. */
    const delHenter = h => { const [e, hva, ...n] = h.split("/"); return { e, hva, navn: n.join("/"), sti: P(e) + (hva === "meg" ? "" : hva + "/") + n.join("/") }; };
    /* Personen ser i sin egen liste at det ikke ble hentet. */
    async function merkTilSide(henter, verdi) {
      const { e, hva, navn } = delHenter(henter); if (hva !== "sendt") return; const s = P(e) + "tilside.json", p = await post(s), foer = p ? await lesJson(p).catch(() => ({})) : {}; if (!verdi && !p) return;
      const { [navn]: _, ...rest } = foer || {}; await skrivJson(s, verdi ? { ...rest, [navn]: verdi } : rest);
    }
    const provIgjen = async henter => { const { e } = delHenter(henter); await endreStoppet(x => Object.fromEntries(Object.entries(x).filter(([k, v]) => k !== henter && !(k.startsWith(e + "/") && v.n)))); await merkTilSide(henter); sistMottatt = 0; };
    const leggTilSide = async (rad, dato, av) => { await endreStoppet(x => ({ ...x, [rad.henter]: { tilSide: rad.eTag, dato, av } })); await merkTilSide(rad.henter, { eTag: rad.eTag, dato, av }); sistMottatt = 0; };
    /* Det som er lagt til side og fortsatt ligger der uendret, så et feiltrykk kan gjøres om. */
    async function lagtTilSide() {
      const s = await post(STOPPET), ut = []; for (const [henter, v] of Object.entries(s ? await lesJson(s) : {})) if (v.tilSide && (await post(delHenter(henter).sti))?.eTag === v.tilSide) ut.push({ henter, hvem: delHenter(henter).e, fil: delHenter(henter).navn, dato: v.dato });
      return ut;
    }
    async function hentInn(underveis = () => {}, tving) {
      const laas = R + "Appdata/mottar.json"; let min, avbrutt;
      for (let i = 0; !min; i++) {
        try { min = await skrivJson(laas, { bruker }, null, "fail"); }
        catch (e) {
          if (e.status !== 409) throw e; avbrutt = null; const p = await post(laas);
          if (p && Date.now() - new Date(p.lastModifiedDateTime) > 120000) { avbrutt = (await lesJson(p).catch(() => null))?.henter; await slettId(p.id); }
          else if (i > (tving ? 45 : 4)) throw Object.assign(new Error("Nye innsendinger hentes allerede i en annen fane eller av en annen. Prøv igjen om et par minutter."), { status: 409 });
          else await vent(3000);
        }
      }
      const rader = []; let nye = 0, henter, pust = Promise.resolve(), mistet;
      // Har maskinen sovet, kan en annen ha tatt over sperren. Da stopper vi, i stedet for å skrive den på nytt.
      const hold = () => pust = pust.then(async () => { if (mistet) return; const p = await post(laas); if (p?.id !== min.id) mistet = Object.assign(new Error("Hentingen ble avbrutt. Prøv igjen."), { status: 409 }); else await skrivJson(laas, { bruker, henter }, p.eTag); }).catch(() => {});
      // Sperren holdes i live mens noe stort hentes, så ingen andre tror at den er forlatt.
      const puls = setInterval(hold, 40000);
      try {
        const sp = await post(STOPPET); let stoppet = sp ? await lesJson(sp) : {};
        if (avbrutt) stoppet = await endreStoppet(x => ({ ...x, [avbrutt]: { ...x[avbrutt], n: (x[avbrutt]?.n || 0) + 1, dato: dagen() } }));
        const nokkel = (e, p, hva) => e + "/" + hva + "/" + p.name, borte = (e, p, hva) => stoppet[nokkel(e, p, hva)]?.tilSide === p.eTag || dubletter.has(p.id + p.eTag);
        const start = async (e, p, hva) => {
          const n = nokkel(e, p, hva); if (p.size > MB) throw new Error(SKADET); henter = n; await hold(); if (mistet) throw mistet; const [o] = await lesAlle([p]); if (!o || typeof o !== "object") throw new Error(SKADET); return o;
        };
        await ferdigeAar(); await satser(); await mapperTilAlle();
        const folk = (await filerI("Personer")).filter(f => f.folder && gyldigMappe(f.name)).map(f => f.name).concat((await filerI(UTE)).filter(f => f.folder && erUte(f.name)).map(f => f.name)), fasit = new Map((await lister()).map(l => [l.id, l])), ventende = [];
        // En skadet fil hos én person skal aldri stoppe de andre. Derfor tas hver person og hver fil for seg.
        const hver = async (e, gjor, p, hva, laaser = () => true) => { try { await gjor(); } catch (x) { if (mistet) throw mistet; rader.push({ hvem: e, tekst: x instanceof SyntaxError ? SKADET : x.message, laaser: laaser(), ...(p ? { fil: p.name, henter: nokkel(e, p, hva), eTag: p.eTag } : {}) }); } };
        const hoyst = (e, l) => { if (l.length > 200) rader.push({ hvem: e, tekst: "Har svært mange nye filer. Resten hentes neste gang.", laaser: true }); return l.slice(0, 200); };
        // Stoppet appen på noe fra en person, tas personen sist. Skjer det to ganger, venter alt fra personen, så mange dårlige filer ikke kan stoppe de andre én etter én.
        const stopp = e => Object.entries(stoppet).filter(([k, v]) => k.startsWith(e + "/") && v.n), sist = new Set(folk.filter(e => stopp(e).length)), venter = new Set(), rekke = [...folk.filter(e => !sist.has(e)), ...folk.filter(e => sist.has(e))];
        for (const e of sist) for (const [k, v] of stopp(e)) if (!venter.has(e) && v.n >= 2 && Date.parse(dagen()) - Date.parse(v.dato) < 7 * 864e5) {
          const d = delHenter(k), p = await post(d.sti); if (p && p.eTag !== v.tilSide) { venter.add(e); rader.push({ hvem: e, tekst: "Appen stoppet to ganger da dette ble hentet. Alt nytt fra personen venter til det er ordnet.", laaser: true, fil: d.navn, henter: k, eTag: p.eTag }); }
        }
        for (const e of rekke) if (!venter.has(e)) {
          const om = await post(P(e) + "person.json").catch(() => null); if (om && !borte(e, om, "meg")) await hver(e, () => taImotPerson(e, om, () => start(e, om, "meg")), om, "meg", () => false);
          await hver(e, async () => { for (const p of hoyst(e, (await mappe(P(e) + "sendt")).filter(p => fasit.get(p.name.slice(0, -5))?.eier !== e && !borte(e, p, "sendt")))) ventende.push({ e, p }); });
        }
        ventende.sort((a, b) => sist.has(a.e) - sist.has(b.e) || a.p.name.localeCompare(b.p.name)); // i den rekkefølgen de ble sendt inn
        for (const [i, { e, p }] of ventende.entries()) await hver(e, async () => {
          underveis(i + 1, ventende.length); const l = await taImot(e, await start(e, p, "sendt"), p, fasit); if (l) { fasit.set(l.id, l); nye++; } else dubletter.add(p.id + p.eTag);
        }, p, "sendt");
        for (const e of rekke) if (!venter.has(e)) await hver(e, async () => {
          const har = new Set([...fasit.values()].filter(l => l.eier === e).flatMap(l => (l.tillegg || []).map(y => y.id + ".json")));
          for (const p of hoyst(e, (await mappe(P(e) + "tillegg")).filter(p => !har.has(p.name) && !borte(e, p, "tillegg")))) { let l; await hver(e, async () => {
            const x = await start(e, p, "tillegg"); l = fasit.get(x.liste); if (x.id + ".json" !== p.name) throw new Error("Et ekstra bilag er skadet og ble ikke hentet."); if (l && l.eier === e) { fasit.set(l.id, await taImotTillegg(e, x)); nye++; }
          }, p, "tillegg", () => !l || (l.eier === e && !B.laastAv(l))); }
        });
        henter = undefined; await hold(); if (mistet) throw mistet; await speilAlle(); for (const e of folk) await ryddSendt(e, fasit).catch(() => {}); sistMottatt = Date.now(); sisteRader = rader;
      } finally { clearInterval(puls); await pust; await slettId(min.id).catch(() => {}); }
      return { nye, rader, feil: rader.map(r => r.hvem + ": " + r.tekst + (r.fil ? " (" + r.fil + ")" : "")) };
    }
    const gyldigMappe = e => !erUte(e) && /^[\w.+@-]+$/.test(e || "") && !/^\.+$/.test(e) && gyldig(e), DATO = /^\d{4}-\d\d-\d\d$/, erId = t => typeof t === "string" && /^[\w-]{1,120}$/.test(t) && !(t in {}), ekteDato = d => typeof d === "string" && DATO.test(d) && !Number.isNaN(Date.parse(d)) && new Date(d).toISOString().startsWith(d), tekst = (t, n = 200) => { const s = String(t ?? "").slice(0, n); return s.toWellFormed ? s.toWellFormed() : s; };
    const TEKSTER = ["hjemkomst", "arrangement", "formal", "fra", "til", "km", "omkjoring", "bom", "parkering", "mat", "overnatting", "annet1hva", "annet1", "annet2hva", "annet2", "belop", "kort", "kortEier", "kortKonto", "timer", "timelonn"];
    /* Bare feltene skjemaet har. Sats, nummer og PDF kommer aldri fra den som sender inn. */
    const rens = t => ({ id: t.id, ...(t.type === "utlegg" ? { type: "utlegg" } : {}), avreise: t.avreise, ...Object.fromEntries(TEKSTER.filter(f => t[f] !== undefined).map(f => [f, tekst(t[f], 500)])), ...(t.tapt === true ? { tapt: true } : {}), ...(t.annenKonto === true ? { annenKonto: true } : {}), ...(t.type === "utlegg" ? {} : { turRetur: t.turRetur === true }),
      passasjerer: (Array.isArray(t.passasjerer) ? t.passasjerer : []).slice(0, 20).map(p => ({ navn: tekst(p?.navn), km: tekst(p?.km, 20) })), kvitteringer: (Array.isArray(t.kvitteringer) ? t.kvitteringer : []).map(k => ({ navn: tekst(k?.navn), type: k?.type === "image/jpeg" ? "image/jpeg" : "application/pdf", fil: k?.fil })) });
    const epostadr = t => /^[\w.+-]{1,64}@[\w-]+(\.[\w-]+)+$/.test(t || "") && t.length <= 100 ? t : "";
    async function taImot(e, x, fil, fasit) {
      const id = fil.name.slice(0, -5), liste = Array.isArray(x.turer) ? x.turer : [], kv = liste.flatMap(t => Array.isArray(t?.kvitteringer) ? t.kvitteringer.map(k => k?.fil) : []);
      const dato = d => ekteDato(d) && d >= "2025" && d <= dagen();
      if (x.id !== id || !erId(id) || fasit.has(id) || !liste.length || liste.length > 200 || !dato(x.innsendt) || !liste.every(t => t && erId(t.id) && dato(t.avreise) && (!t.hjemkomst || ekteDato(t.hjemkomst)) && !(t.kvitteringer?.length > 30)) || new Set(liste.map(t => t.id)).size !== liste.length || new Set(kv).size !== kv.length || kv.length > 400) throw new Error(SKADET);
      const brukt = new Set([...fasit.values()].filter(l => l.eier === e).flatMap(l => l.turer.map(t => t.id))), turene = liste.filter(t => !brukt.has(t.id)).map(rens); if (!turene.length) return null; // samme tur sendt fra to enheter hentes bare én gang
      const person = Object.fromEntries(["navn", "adresse", "poststed", "telefon", "konto"].map(f => [f, tekst(x.person?.[f])]));
      // Datoen skal være den dagen filen kom til SharePoint, så ingen kan flytte noe til et annet år.
      const kom = fil.createdDateTime && dagen([fil.createdDateTime, fil.lastModifiedDateTime || ""].sort().at(-1)), innsendtDato = kom && Math.abs(Date.parse(kom) - Date.parse(x.innsendt)) > 864e5 ? kom : x.innsendt;
      const sum = B.beregnListe(turene), til = turene.map(B.mottakerFor), mottaker = til[0]; if (til.some(m => B.mottakerNokkel(m) !== B.mottakerNokkel(mottaker)) || !person.navn.trim() || turene.some(t => !t.arrangement?.trim())) throw new Error(SKADET); // én mottaker per innsending
      turene.forEach(t => B.bilagsfil(t, "0")); const brukes = new Set(kv), stort = kv.length ? (await filerI(P(e) + "kvitteringer")).filter(f => brukes.has(f.id)).reduce((n, f) => n + (f.size || 0), 0) : 0; if (stort > MAKSSUM) throw new Error("Kvitteringene er til sammen for store til å hentes.");
      const medBilder = []; for (const t of turene) medBilder.push(await medFiler(t, e));
      let l = B.medBokaar({ id, innsendt: innsendtDato, klokken: tekst(x.klokken, 5), person, ...(mottaker ? { mottaker } : {}), utbetalt: "", test: test ?? x.test === true, eier: e, epost: erUte(e) ? epostadr(x.epost) : e, ...(erUte(e) ? { foertAv: tekst(x.foertAv, 100) || "kassereren" } : {}), turer: medBilder.map(t => B.frysSats(t)) }); // er året låst, havner den i året den er sendt inn
      if (new Set(l.turer.map(t => B.bilagsaar(t, l.innsendt))).size > 1) l = { ...l, bokaar: l.innsendt.slice(0, 4) };
      if (B.laastAv(l)) l = { ...l, bokaar: iAar() }; // er også det året låst, havner den i året vi er i nå, ellers kunne den aldri bli betalt
      await pdfer(l, l.turer); // prøves først, så en kvittering som ikke kan leses, ikke bruker opp bilagsnumre
      const aar = aarFor(l), brukte = new Set([...fasit.values()].flatMap(y => y.turer.map(t => t.nr))); l = { ...l, sum, turer: await medNumre(l.turer, aar, l.test, e, brukte) };
      const laget = await pdfer(l, l.turer), pdf = {};
      for (const b of laget.bilag) { const f = await skriv(R + aar + "/" + filnavn(b.filnavn), b.pdf, "application/pdf"); pdf[b.nr] = { id: f.id, adresse: f.webUrl }; }
      const samlet = await skriv(R + aar + "/Samlet/" + filnavn(laget.samlet.filnavn), laget.samlet.pdf, "application/pdf");
      l = { ...l, turer: l.turer.map(t => ({ ...t, kvitteringer: t.kvitteringer.map(({ navn, type }) => ({ navn, type })), ...(pdf[t.nr] ? { pdf: pdf[t.nr] } : {}) })), filnavn: samlet.name, pdf: { id: samlet.id, adresse: samlet.webUrl } };
      try { await skrivJson(innsendt + "/" + id + ".json", l, null, "fail"); } catch (f) { const p = f.status === 409 && await post(innsendt + "/" + id + ".json"); if (!p) throw f; return lesJson(p); } // en annen kasserer rakk det først
      return l;
    }
    async function taImotTillegg(e, x) {
      const navn = innsendt + "/" + x.liste + ".json";
      for (let i = 0; i < 5; i++) {
        const p = await post(navn), l = await lesJson(p), sak = l.turer.find(t => t.id === x.sak); await krevAapent(l);
        if (!sak || !erId(x.id) || (l.tillegg || []).length >= 50) throw new Error("Et ekstra bilag er skadet og ble ikke hentet.");
        const { kvitteringer: [k] } = await medFiler({ id: sak.id, kvitteringer: [{ navn: tekst(x.navn), type: x.type, fil: x.fil }] }, e), nr = B.bilag(l, B.saker(l.turer).findIndex(t => t.id === sak.id)) + "-T" + ((l.tillegg || []).filter(y => y.sak === sak.id).length + 1);
        const info = { navn: k.navn, type: tekst(k.type), dato: ekteDato(x.dato) ? x.dato : dagen(), klokken: tekst(x.klokken, 5) }, laget = await tilleggPdf(nr, info, k.blob, sak), f = await skriv(R + aarFor(l) + "/" + filnavn(laget.filnavn), laget.pdf, "application/pdf");
        try { const ny = { ...l, tillegg: [...l.tillegg || [], { ...info, id: x.id, nr, sak: sak.id, pdf: { id: f.id, adresse: f.webUrl } }] }; await lagreInnsendt(navn, ny, p.eTag); return ny; } catch (f) { if (f.status !== 412) throw f; }
      }
      throw new Error("Et ekstra bilag ble ikke hentet. Prøv igjen.");
    }
    /* «Om meg» i personmappen kommer i personlisten når det er endret. Personen finnes bare på adressen mappen har, så ingen kan skrive over en annen eller gi seg selv tilgang. */
    async function taImotPerson(e, p, les) {
      const er = alle => alle.findIndex(x => smaa(x.epost) === smaa(e)), naa = await personer(); if (naa[er(naa)]?.merke === p.eTag) return;
      if (er(naa) < 0) { const f = await post(FJERNET); if (f && (await lesJson(f))[smaa(e)] === p.eTag) return; }
      const x = await les(), felt = Object.fromEntries(["navn", "adresse", "poststed", "telefon", "konto"].map(f => [f, tekst(x[f])])); if (!felt.navn) return;
      await endrePersoner(alle => { const i = er(alle), ny = { ...(alle[i] || { id: crypto.randomUUID() }), ...felt, epost: e, egen: true, merke: p.eTag, nyInnehaver: undefined }; return i < 0 ? [...alle, ny] : alle.with(i, ny); });
    }
    /* Alle med gyldig adresse i personlisten får en mappe. Den er stengt for andre enn kassereren til tilgangen er satt i SharePoint. */
    async function mapperTilAlle() {
      const finnes = new Set((await filerI("Personer")).map(f => f.name.toLowerCase())), alle = await personer();
      const adresser = new Map([[bruker.toLowerCase(), {}], ...alle.map(p => [smaa(p.epost), p])]);
      for (const [e, { navn = "", adresse = "", poststed = "", telefon = "", konto = "" }] of adresser) if (gyldigMappe(e) && !finnes.has(e)) await skrivJson(P(e) + "forslag.json", { navn, adresse, poststed, telefon, konto });
      if (!await post(KONTAKT)) await skrivJson(KONTAKT, kontakter(alle));
    }

    /* ===== Kopien hos den som sendte inn ===== Hver endring kassereren gjør, skrives til status/ i personens mappe. «merke» er utgaven den er laget av.
       Går det galt, rettes det neste gang kassereren åpner appen. */
    async function speil(l, merke) {
      if (!gyldigMappe(l.eier)) return; const navn = P(l.eier) + "status/" + l.id + ".json", p = await post(navn), foer = p && p.size > MB ? null : p && await lesJson(p).catch(e => { if (e instanceof SyntaxError) return null; throw e; }); if (foer?.merke === merke) return; // er filen ødelagt, skrives den på nytt
      const kopier = { ...foer?.kopier }, bilag = "Personer/" + l.eier + "/Bilag/" + aarFor(l) + "/";
      const kopi = async ref => { if (!ref?.id) return ref; if (!kopier[ref.id]) { const f = await pdfFil(ref.id, regnskapSteder()), ny = await skriv(bilag + f.name, await hentFil(f["@microsoft.graph.downloadUrl"]), "application/pdf"); kopier[ref.id] = { id: ny.id, adresse: ny.webUrl }; } return kopier[ref.id]; };
      const pdf = await kopi(l.pdf), tillegg = []; for (const x of l.tillegg || []) tillegg.push({ ...x, pdf: await kopi(x.pdf) });
      await skrivJson(navn, { ...l, pdf, turer: l.turer.map(t => t.pdf ? { ...t, pdf } : t), ...(l.tillegg ? { tillegg } : {}), kopier, merke }); // den samlede PDF-en har alle bilagene
    }
    async function speilAlle() {
      for (const p of await mappe(innsendt)) { const [l] = await lesAlle([p]); if (!speilet.has(p.id + p.eTag)) await speil(l, p.eTag).then(() => speilet.add(p.id + p.eTag), () => {}); }
    }
    /* PDF-en uten nummer slettes når den med nummer ligger i Bilag, så personen bare har én. Det som ble sendt inn, står fortsatt i sendt/<id>.json, med kvitteringsbildene. */
    async function ryddSendt(e, fasit) {
      const gamle = (await filerI(P(e) + "sendt")).filter(f => /\.pdf$/i.test(f.name) && fasit.get(f.name.slice(0, -4))?.eier === e); if (!gamle.length) return;
      if (erUte(e)) { for (const f of gamle) await slettId(f.id); return; } // den med nummer ligger i regnskapet
      const status = new Map((await lesAlle((await mappe(P(e) + "status")).filter(p => !(p.size > MB) && gamle.some(f => f.name.slice(0, -4) === p.name.slice(0, -5))))).map(l => [l?.id, l])), nye = new Set((await Promise.all(aarene().map(a => filerI(M(e) + "Bilag/" + a)))).flat().map(f => f.id));
      for (const f of gamle) if (nye.has(status.get(f.name.slice(0, -4))?.pdf?.id)) await slettId(f.id);
    }
    const speilet = new Set(); let speiling = Promise.resolve();
    /* Fasiten skrives først. Kopien kommer rett etter, uten at kassereren må vente. */
    async function lagreInnsendt(navn, ny, eTag) { const r = await skrivJson(navn, ny, eTag); speiling = speiling.then(() => speil(ny, r.eTag)).then(() => speilet.add(r.id + r.eTag), () => {}); return r; }
    const ferdigSpeilet = () => speiling;

    /* ===== Hovedoversikten ===== */
    /* Personene kassereren har lagt inn. Ligger i SharePoint, aldri i koden. To kan endre samtidig uten at noe går tapt. */
    const smaa = t => String(t || "").replace(/\s+/g, " ").trim().toLowerCase();
    /* Hvem kassereren er, ligger i Felles, så alle ser hvem de kan spørre, og varselet går til riktig adresse. Ikke noe annet fra personlisten ligger der. */
    const KONTAKT = FELLES + "kontakt.json", kontakter = alle => alle.filter(p => (p.roller || []).includes("Kasserer") || (!p.roller && p.kasserer === true)).map(p => ({ navn: p.navn, telefon: p.telefon || "", epost: p.epost || "" })), kontakt = async () => { const p = await post(KONTAKT); return p ? lesJson(p) : []; };
    const FJERNET = R + "Appdata/fjernet.json", PERSONER = R + "Appdata/personer.json", personer = async () => { const p = await post(PERSONER); return p ? lesJson(p) : []; };
    async function endrePersoner(endre) {
      for (let i = 0; i < 6; i++) {
        const p = await post(PERSONER), ny = endre(p ? await lesJson(p) : []);
        try { await skrivJson(PERSONER, ny, p && p.eTag, p ? null : "fail"); await skrivJson(KONTAKT, kontakter(ny)).catch(() => {}); sistMottatt = 0; return ny; } catch (e) { if (e.status !== 409 && e.status !== 412) throw e; await vent(200 * i); }
      }
      throw new Error("Personen ble ikke lagret. Prøv igjen.");
    }
    const lagrePersonen = p => endrePersoner(alle => { const annen = smaa(p.epost) && alle.find(x => x.id !== p.id && smaa(x.epost) === smaa(p.epost)); 
      // Personen sto i listen uten adresse, og har siden fylt ut «Om meg» selv. Er navnet likt, er det samme person, og de to slås sammen.
      const foer = alle.find(x => x.id === p.id); if (annen?.egen && foer && !foer.epost && smaa(annen.navn) === smaa(p.navn)) return alle.filter(x => x !== annen).map(x => x === foer ? { ...p, ...Object.fromEntries(["navn", "adresse", "poststed", "telefon", "konto"].filter(f => annen[f]).map(f => [f, annen[f]])), epost: annen.epost, egen: true, merke: annen.merke, ...(foer.ute ? { ute: foer.ute } : {}), ...(foer.roller || annen.roller ? { roller: [...new Set([...foer.roller || [], ...annen.roller || []])] } : {}), ...(annen.bruker ? { bruker: annen.bruker } : {}) } : x);
      if (annen) throw new Error(annen.navn + " har allerede denne e-postadressen." + (annen.egen && foer && !foer.epost ? " Er det samme person, skriver du navnet helt likt og lagrer på nytt." : "")); return alle.some(x => x.id === p.id) ? alle.map(x => x.id === p.id ? { ...p, ...(x.ute ? { ute: x.ute } : {}) } : x) : [...alle, p]; }), // mappen til en utenforstående følger alltid personen
      /* Det må alltid være en administrator igjen. */
      krevAdmin = (foer, etter, domene) => { if (foer.some(p => B.gyldigAdmin(p, domene)) && !etter.some(p => B.gyldigAdmin(p, domene))) throw new Error("Det må alltid være minst én administrator. Gi tilgangen til en annen først."); return etter; },
      /* Mappen til personen blir liggende. «Om meg»-utgaven som lå der, huskes, så personen ikke kommer tilbake av seg selv neste gang det hentes. */
      fjernPersonen = async (id, domene) => { let e; await endrePersoner(alle => { e = smaa(alle.find(x => x.id === id)?.epost); return krevAdmin(alle, alle.filter(x => x.id !== id), domene); });
        const p = gyldigMappe(e) && await post(P(e) + "person.json"); if (p) { const f = await post(FJERNET); await skrivJson(FJERNET, { ...(f ? await lesJson(f) : {}), [e]: p.eTag }); } },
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
    const FERDIG = FELLES + "ferdige-aar.json", ferdigeAar = async () => { const p = await post(FERDIG), f = p ? await lesJson(p) : {}; B.settFerdige(f); return f; };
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
      const m = await motta({ tving: true }); if (m.rader.some(r => r.laaser)) throw new Error("Året kan ikke låses ennå, for noe som er sendt inn, ble ikke hentet. Se «Ikke hentet» øverst på siden.\n" + m.feil.join("\n"));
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
        try { await lagreInnsendt(navn, ny, p.eTag); return ny; } catch (f) { if (f.status !== 412) throw f; }
      }
      throw new Error("Haken ble ikke lagret. Prøv igjen.");
    }
    /* Kassereren retter det som er feil på ett bilag: beløpet på en kvittering, eller kilometer, bom og annet på en kjøring. endringer: { felt: verdi } fra B.rettefelt, eller bare beløpet. Det gamle beløpet og grunnen blir stående i listen, så revisor ser hva som er rettet.
       regn: B.beregnListe, så summen for hele innsendingen blir riktig. */
    async function rettBelop(id, sak, endringer, grunn, dato, av, regn) {
      const navn = innsendt + "/" + id + ".json";
      for (let i = 0; i < 5; i++) {
        const p = await post(navn); if (!p) return null; const l = await lesJson(p), t = l.turer.find(x => x.id === sak);
        await krevAapent(l); if (!t) return null;
        if (l.utbetalt) throw new Error("Dette er allerede utbetalt. Da kan ikke beløpet rettes.");
        const { tur, rettet } = B.rett(t, typeof endringer === "string" ? { belop: endringer } : endringer); if (!rettet.length) return l; const turer = l.turer.map(x => x === t ? tur : x);
        const ny = { ...l, turer, sum: regn(turer.filter(x => !(l.avvist || {})[x.id])), rettelser: [...l.rettelser || [], ...rettet.map(r => ({ sak, ...r, grunn, dato, av }))], statuslogg: [...l.statuslogg || [], { dato, hvem: av, sak, status: "Beløp rettet" }] };
        try { await lagreInnsendt(navn, ny, p.eTag); return ny; } catch (f) { if (f.status !== 412) throw f; }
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
        try { await lagreInnsendt(navn, ny, p.eTag); return ny; } catch (f) { if (f.status !== 412) throw f; }
      }
      throw new Error("Det ble ikke lagret. Prøv igjen.");
    }
    /* Utenforstående har ingen tilgang. Kassereren fører for dem, og alt ligger i Regnskap/Utenforstående/<navn>. Navnet på mappen lages én gang og står i personlisten, så den er den samme selv om navnet eller adressen endres. */
    async function uteMappe(id) {
      const alle = await endrePersoner(l => l.map(p => { if (p.id !== id || erUte(p.ute)) return p; const navn = smaa(p.navn).replace(/æ/g, "ae").replace(/ø/g, "o").normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, "").slice(0, 40) || "person"; return { ...p, ute: "ute-" + navn + "-" + crypto.randomUUID().slice(0, 8) }; }));
      const p = alle.find(p => p.id === id); if (!p) throw new Error("Personen finnes ikke lenger."); return p;
    }
    /* E-postene om utbetaling. varslet: satt til utbetaling (bare utenforstående). kvittert: betalt (alle). Merkes før den sendes, så to kasserere ikke sender den samme. null når den alt er sendt for samme beløp og dato. v = null: den ble ikke sendt likevel. */
    async function settVarslet(id, v, paaNytt, felt = "varslet") {
      const navn = innsendt + "/" + id + ".json";
      for (let i = 0; i < 5; i++) {
        const p = await post(navn); if (!p) return null; const { [felt]: foer, ...l } = await lesJson(p); if ((felt === "varslet" ? !l.foertAv : v && !l.utbetalt) || (v && !paaNytt && foer?.sum === v.sum && foer.betalt === v.betalt)) return null; await krevAapent(l);
        const ny = v ? { ...l, [felt]: v } : l; try { await lagreInnsendt(navn, ny, p.eTag); return ny; } catch (f) { if (f.status !== 412) throw f; }
      }
      throw new Error("Det ble ikke lagret. Prøv igjen.");
    }
    /* En ny person har overtatt adressen til p. Det som ikke er skrevet på nytt, tømmes, og «Om meg» må fylles ut før noe kan sendes inn. */
    async function nyInnehaver(p) {
      const f = await post(P(p.epost) + "person.json"), gml = (await personer()).find(y => y.id === p.id) || {}, ny = { ...p, nyInnehaver: true, ...(f ? { merke: f.eTag } : {}) }; // merke: det den forrige skrev, hentes ikke inn igjen
      for (const k of ["adresse", "poststed", "telefon", "konto"]) if (ny[k] === gml[k]) ny[k] = "";
      if (f && gyldigMappe(p.epost)) await skrivJson(P(p.epost) + "forslag.json", { navn: ny.navn, adresse: ny.adresse, poststed: ny.poststed, telefon: ny.telefon, konto: ny.konto, forrige: f.eTag });
      return lagrePersonen(ny);
    }
    // Beløp fra banken for hvert år, i kroner: { "2026": 1234.5, logg: [...] }. Fylles ut i appen.
    const AVSTEMMING = R + "Appdata/avstemming.json", avstemming = async () => { const p = await post(AVSTEMMING); return p ? lesJson(p) : {}; };
    async function settBank(aar, bank, dato, av) {
      if ((await ferdigeAar())[aar]) throw laastFeil(aar);
      for (let i = 0; i < 6; i++) {
        const p = await post(AVSTEMMING), naa = p ? await lesJson(p) : {}, ny = { ...naa, [aar]: bank, logg: [...naa.logg || [], { aar, bank, dato, av }] };
        try { await skrivJson(AVSTEMMING, ny, p && p.eTag, p ? null : "fail"); return ny; } catch (e) { if (e.status !== 409 && e.status !== 412) throw e; await vent(200 * i); }
      }
      throw new Error("Beløpet ble ikke lagret. Prøv igjen.");
    }
    // Kjøresatsene kassereren har lagt inn. Hentes når appen åpnes, og på nytt rett før noe sendes inn.
    const SATSFIL = FELLES + "satser.json", satser = async () => { const p = await post(SATSFIL), l = p ? await lesJson(p) : []; B.settSatser(l); return l; };
    async function endreSatser(endre) {
      for (let i = 0; i < 6; i++) {
        const p = await post(SATSFIL), ny = endre(p ? await lesJson(p) : []);
        try { await skrivJson(SATSFIL, ny, p && p.eTag, p ? null : "fail"); B.settSatser(ny); return ny; } catch (e) { if (e.status !== 409 && e.status !== 412) throw e; await vent(200 * i); }
      }
      throw new Error("Satsen ble ikke lagret. Prøv igjen.");
    }
    const leggSats = (ny, idag, av) => endreSatser(l => B.nySats(l, { ...ny, lagt: idag, av }, idag)), bekreftSats = (aar, idag, av) => endreSatser(l => B.bekreftSats(l, aar).map(s => s.lagt ? s : { ...s, lagt: idag, av })), fjernSats = (fra, idag) => endreSatser(l => B.utenSats(l, fra, idag));
    /* Én Excel-bok for hvert år. Årets bok og fjorårets lages på nytt hver gang. Ingenting leses fra dem. Eldre bøker lages bare på nytt når noe i dem ikke er betalt, eller er betalt i år. */
    const BOK = aar => `${R}Reiseregninger og kvitteringer ${bok} ${aar}.xlsx`, iAar = () => dagen().slice(0, 4), aktuelle = () => [iAar(), String(iAar() - 1)];
    const oversiktAdresser = async () => (await Promise.all(aktuelle().map(async aar => ({ aar, adresse: (await post(BOK(aar)))?.webUrl })))).filter(b => b.adresse);
    /* Sant når året har skiftet og den nye boken ikke er laget. */
    const nyttAar = async () => { const [naa, foer] = aktuelle(); return !await post(BOK(naa)) && (!!await post(BOK(foer)) || (await lister()).length > 0); }; // også om et helt år er hoppet over

    /* Boken er åpen hos noen, så filen kan ikke byttes ut. Da skrives det nye rett inn i den. Bare én skriver om gangen; blir noen borte midt i, slipper neste til etter to minutter. */
    async function skrivIAapen(aar, fil) {
      const laas = R + "Appdata/skriver-" + aar + ".json"; let min;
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
        try { await lagreInnsendt(navn, { ...l, utbetalt: dato, utbetaltAv: av }, p.eTag); nye++; break; }
        catch (e) { if (e.status !== 412 || i > 3) throw e; }
      }
      return nye;
    }

    /* Kassereren trykket feil: tilbake til «Til utbetaling». */
    async function angreUtbetalt(id, dato, av) {
      const navn = innsendt + "/" + id + ".json";
      for (let i = 0; ; i++) {
        const p = await post(navn); if (!p) return; const l = await lesJson(p); if (!l.utbetalt) return; await krevAapent(l);
        try { await lagreInnsendt(navn, { ...l, utbetalt: "", utbetaltAv: "", statuslogg: [...l.statuslogg || [], { dato, hvem: av, status: "Til utbetaling", foer: l.utbetalt }] }, p.eTag); return; }
        catch (e) { if (e.status !== 412 || i > 3) throw e; }
      }
    }

    /* Eieren har sett beskjeden om utbetaling. Ligger i egen mappe, så den vises én gang selv om man bruker både telefon og PC. Angres utbetalingen og merkes på nytt, vises den igjen. */
    async function merkSett(lister) {
      const p = await post(MIN + "sett.json"), foer = p ? await lesJson(p) : []; await skrivJson(MIN + "sett.json", [...new Set([...foer, ...lister.map(l => l.id + " " + l.utbetalt)])]);
    }

    /* Nytt bilag på noe som er sendt inn. Det legges i egen mappe, og kassererens app gir det nummeret til saken med T1, T2 … bak. Alt som er sendt inn fra før, står urørt. */
    async function leggTilBilag(id, sak, { blob, ...info }) {
      const l = (krevStorrelse(blob), await mine()).find(x => x.id === id); if (!l || !l.turer.some(t => t.id === sak)) throw new Error("Bare den som sendte inn, kan legge til bilag."); await krevAapent(l);
      const nyId = crypto.randomUUID(), f = await skriv(vedlegg + "/" + sak + "-" + nyId + (info.type === "image/jpeg" ? ".jpg" : ".pdf"), blob, info.type);
      await skrivJson(MIN + "tillegg/" + nyId + ".json", { ...info, id: nyId, liste: id, sak, fil: f.id }, null, "fail"); sistMottatt = 0; return (await mine()).find(x => x.id === id);
    }

    /* Bare testutgaven: sletter egne prøvelister med PDF. Rører aldri lister som ikke er merket som test. */
    async function slettProver() {
      let n = 0; const slettPdf = (x, steder) => x?.id && pdfFil(x.id, steder).then(f => slettId(f.id), e => { if (e.status !== 403) throw e; });
      for (const p of await mappe(innsendt)) { const l = await lesJson(p); if (l.test !== true || l.eier !== bruker) continue; for (const x of [l, ...l.turer, ...l.tillegg || []]) await slettPdf(x.pdf, regnskapSteder()); await slettId(p.id); }
      for (const l of await mine()) if (l.test === true) { for (const x of [l, ...l.tillegg || []]) await slettPdf(x.pdf, egneSteder(bruker)); for (const m of ["sendt", "status"]) for (const t of [".json", ".pdf"]) await post(MIN + m + "/" + l.id + t).then(p => p && slettId(p.id)); n++; }
      return n;
    }
    /* PDF-en til en liste eller et tillegg, til visning i appen. */
    // Ny utgave av en PDF etter en rettelse. SharePoint tar vare på den gamle i versjonsloggen.
    const byttPdf = async (id, blob, l) => {
      const bytt = fil => graf("PUT", drev + "/items/" + fil.id + "/content", { kropp: blob, type: "application/pdf" }); await bytt(await pdfFil(id, regnskapSteder())); if (!l || !gyldigMappe(l.eier)) return;
      await speiling; const p = await post(P(l.eier) + "status/" + l.id + ".json"), kopi = p && !(p.size > MB) && (await lesJson(p).catch(() => null))?.kopier?.[id]; if (kopi) await bytt(await pdfFil(kopi.id, egneSteder(l.eier))); // kopien hos den som sendte inn
    };
    async function hentPdf(liste) {
      const hent = async id => hentFil((await pdfFil(id))["@microsoft.graph.downloadUrl"]);
      try { return await hent(liste.pdf.id); }
      catch (e) { // kassereren har åpnet appen mens siden sto oppe: den med nummer har tatt over
        const ny = e.status === 403 && liste.turer && liste.eier === bruker && (await mine()).find(l => l.id === liste.id); if (!ny || ny.pdf.id === liste.pdf.id) throw e; return hent(ny.pdf.id);
      }
    }

    /* Bilagene til listene, hvert med bilagsnummeret som navn, til filen revisor får. mangler: numre der PDF-en ikke ligger i årsmappen lenger. */
    async function bilagsfiler(lister, underveis = () => {}) {
      const poster = new Map((await Promise.all(regnskapSteder().map(filerI))).flat().filter(f => /\.pdf$/i.test(f.name)).map(f => [f.id, f]));
      const finnes = [], mangler = [], sett = new Set(), brukt = new Set();
      for (const l of lister) for (const [nr, pdf] of [...l.turer.filter(t => t.pdf).map(t => [t.nr, t.pdf]), ...(l.tillegg || []).map(x => [x.nr, x.pdf]), ...(l.turer.some(t => !t.pdf) ? [[B.bilagene(l) + "-samlet", l.pdf || {}]] : [])]) {
        if (pdf.id && sett.has(pdf.id)) continue; sett.add(pdf.id); const p = poster.get(pdf.id); if (!p) { mangler.push(nr); continue; }
        const grunn = String(nr).replace(/[^\w-]+/g, "-"); let navn = grunn; for (let n = 2; brukt.has(navn); n++) navn = grunn + "-" + n; brukt.add(navn); finnes.push({ id: pdf.id, navn: navn + ".pdf", p });
      }
      const filer = [];
      for (let i = 0; i < finnes.length; i += 6) { underveis(i, finnes.length); filer.push(...await Promise.all(finnes.slice(i, i + 6).map(async ({ id, navn, p }) => ({ id, navn, bytes: new Uint8Array(await (await hentFil(p["@microsoft.graph.downloadUrl"])).arrayBuffer()) })))); }
      return { filer, mangler };
    }

    return { hentPdf, bilagsfiler, byttPdf, turer, tur, medFiler: t => medFiler(t), /* appen leser bare fra egen mappe */ lagreTur, slettTur, kast, hentTilbake, botte, person, lagrePerson, forslag, harMappe, kontakt, lister, mine, sendInn, motta, provIgjen, leggTilSide, lagtTilSide, ferdigSpeilet, lagOversikt, oversiktAdresser, merkUtbetalt, angreUtbetalt, merkSett, settKontroll, rettBelop, avvis, uteMappe, settVarslet, nyInnehaver, avstemming, settBank, ferdigeAar, gjorFerdig, aapneAar, gjenstaar, satser, leggSats, bekreftSats, fjernSats, personer, nyttAar, lagrePersonen, settRoller, fjernPersonen, leggTilBilag, slettProver };
  };
});
