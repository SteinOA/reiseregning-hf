/* Reiseregning – innlogging og kall til Microsoft 365. Bruker Microsofts eget bibliotek (msal-browser 4.30.0). */
const M365 = (() => {
  "use strict";
  const TILGANGER = ["User.Read", "Sites.Selected", "Mail.Send"];
  const ROT = "https://graph.microsoft.com/v1.0";
  let app, konto, kanForlate = () => false;

  /* Husker bare hvilken e-postadresse som sist var logget inn, aldri nøkler. Microsoft lar nøklene vare høyst ett døgn i en nettapp.
     Etterpå går vi innom Microsoft med adressen; husker Microsoft brukeren, kommer man rett inn igjen uten å gjøre noe.
     FORSOKT sørger for bare ett automatisk forsøk, så det aldri går i ring. */
  const SIST = "reiseregning.sistInne", FORSOKT = "reiseregning.forsokt";
  const sist = () => localStorage.getItem(SIST);
  const maaInn = e => e instanceof msal.InteractionRequiredAuthError || ["invalid_grant", "timed_out", "monitor_window_timeout"].includes(e.errorCode);
  async function innomMicrosoft(adresse) {
    if (!adresse || !navigator.onLine || sessionStorage.getItem(FORSOKT)) return false;
    sessionStorage.setItem(FORSOKT, "1");
    await app.loginRedirect({ scopes: TILGANGER, loginHint: adresse });
    return true;
  }
  const paaVei = () => new Promise(() => {}); // siden er på vei til Microsoft, så ingenting mer skal skje her

  // Gir true når noen er logget inn. Må kjøres før siden leser adressen, for svaret fra Microsoft kommer i adressen.
  async function start(fri) {
    kanForlate = fri;
    app = new msal.PublicClientApplication({
      auth: { clientId: OPPSETT.klientId, authority: "https://login.microsoftonline.com/" + OPPSETT.tenantId, redirectUri: location.origin + location.pathname },
      cache: { cacheLocation: "localStorage" }
    });
    await app.initialize();
    const svar = await app.handleRedirectPromise();
    if (svar) app.setActiveAccount(svar.account);
    konto = app.getActiveAccount();
    if (!konto) return await innomMicrosoft(sist()) ? paaVei() : false;
    localStorage.setItem(SIST, konto.username);
    await forny();
    return true;
  }
  /* Fornyer mens ingenting holder på å fylles ut. Uten nett skjer ingenting her; da sier neste kall fra. */
  async function forny() {
    try {
      await app.acquireTokenSilent({ scopes: TILGANGER, account: konto, cacheLookupPolicy: msal.CacheLookupPolicy.AccessTokenAndRefreshToken });
      sessionStorage.removeItem(FORSOKT);
    } catch (e) { if (maaInn(e) && await innomMicrosoft(konto.username)) await paaVei(); }
  }
  const loggInn = annen => { const a = !annen && sist(); return app.loginRedirect({ scopes: TILGANGER, ...(a ? { loginHint: a } : { prompt: "select_account" }) }); };
  const loggUt = () => { localStorage.removeItem(SIST); return app.logoutRedirect({ account: konto }); };

  async function nokkel() {
    try { const n = (await app.acquireTokenSilent({ scopes: TILGANGER, account: konto })).accessToken; sessionStorage.removeItem(FORSOKT); return n; }
    catch (e) {
      if (!maaInn(e)) throw new Error("Får ikke kontakt med Microsoft. Sjekk nettet og prøv igjen.");
      if (kanForlate() && await innomMicrosoft(konto.username)) await paaVei();
      // Eget vindu, ikke ny side: da forsvinner ikke en tur som holder på å fylles ut.
      try { return (await app.acquireTokenPopup({ scopes: TILGANGER, account: konto })).accessToken; }
      catch { throw new Error("Innloggingen er gått ut. Trykk «Logg ut» og logg inn på nytt."); }
    }
  }

  const vent = ms => new Promise(ok => setTimeout(ok, ms));
  const FEIL = {
    403: "Appen kommer ikke inn i mappen for reiseregninger. Enten har ikke appen fått tilgang til området ennå, eller så har du ikke tilgang til det. Ta kontakt med " + (OPPSETT.kontakt.navn || "kassereren").replace(/^Kassereren$/, "kassereren") + ".",
    423: "Filen er åpen hos noen andre.", 507: "Det er ikke plass til mer i SharePoint."
  };
  /* Ett kall til Microsoft Graph. Feil får .status, så lageret kan skille «finnes ikke» fra «endret av andre». */
  async function graf(metode, sti, { kropp, type, hvis } = {}) {
    for (let forsok = 0; ; forsok++) {
      const h = { Authorization: "Bearer " + await nokkel() };
      if (kropp !== undefined) h["Content-Type"] = type || "application/json";
      if (hvis) h["If-Match"] = hvis;
      let r;
      try { r = await fetch(sti.startsWith("https://") ? sti : ROT + sti, { method: metode, headers: h, body: kropp === undefined || type ? kropp : JSON.stringify(kropp), cache: "no-store" }); }
      catch { throw new Error("Får ikke kontakt med Microsoft. Sjekk nettet og prøv igjen."); }
      if ([429, 503, ...(sti === "/me/sendMail" ? [] : [504])].includes(r.status) && forsok < 4) /* 504: e-posten kan alt være sendt */ { await vent(1000 * (Number(r.headers.get("Retry-After")) || 2 ** forsok)); continue; }
      if (r.ok) return r.status === 204 || r.status === 202 ? null : r.json();
      const f = await r.json().catch(() => ({})), e = new Error(FEIL[r.status] || "Microsoft svarte med feil " + r.status + (f.error ? " (" + f.error.code + ")" : "") + ".");
      e.status = r.status; throw e;
    }
  }
  // Microsoft gir en kortvarig adresse til selve filen. Den skal hentes uten innloggingsnøkkel.
  async function hentFil(adresse) {
    const r = await fetch(adresse, { cache: "no-store" }).catch(() => null);
    if (!r || !r.ok) throw new Error("Kunne ikke hente en fil fra SharePoint. Prøv igjen.");
    return r.blob();
  }

  const epost = () => konto.username.toLowerCase();
  // Bare kontoer med adresse hos Hørselsforbundet. Selve sperren er tilgangen til SharePoint-området; dette stopper gjester med privat adresse før appen åpnes.
  const slippInn = () => { const d = epost().split("@").pop(); return d === OPPSETT.kontoer || d.endsWith("." + OPPSETT.kontoer); };
  return { start, slippInn, forny, sist, loggInn, loggUt, graf, hentFil, epost, harPost: () => epost().endsWith("@" + OPPSETT.postDomene), navn: () => konto.name || "", id: () => konto.localAccountId,
    erKasserer: () => OPPSETT.kasserere.includes(epost()) };
})();
