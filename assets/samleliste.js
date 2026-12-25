/* Reiseregning – summer per person til kassereren. */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory(require("./beregning.js"));
  else root.Samleliste = factory(root.Beregning);
})(typeof self !== "undefined" ? self : this, function (B) {
  "use strict";
  /* Summerer lister per person. Kontonummeret er med i nøkkelen: to kontoer blir to utbetalinger. */
  function perPerson(lister) {
    const m = new Map();
    for (const l of lister) {
      const til = B.mottaker(l), n = til.navn.trim().toLowerCase() + "|" + til.konto.replace(/\D/g, "");
      if (!m.has(n)) m.set(n, { navn: til.navn, konto: til.konto, antall: 0, km10: 0, sum: 0, lister: [] });
      const p = m.get(n); p.antall++; p.lister.push(l); p.km10 += l.sum.km10; p.sum += l.sum.sum;
    }
    return [...m.values()].sort((a, b) => a.navn.localeCompare(b.navn, "nb"));
  }

  /* Alle personer: de kassereren har lagt inn, og de som har sendt inn noe. Kobles på e-post. Navnet brukes bare når ingen adresse finnes, ellers kunne noen skrive en annens navn og få sin konto inn på den andre. Det personen selv har skrevet i «Om meg» (egen) gjelder, ellers siste innsending. */
  function folk(lister, register = []) {
    const n = t => (t || "").replace(/\s+/g, " ").trim().toLowerCase(), ut = register.map(p => ({ ...p, lister: [] }));
    for (const l of [...lister].sort((a, b) => b.innsendt.localeCompare(a.innsendt) || (b.klokken || "").localeCompare(a.klokken || ""))) {
      let p = (l.eier && ut.find(p => p.ute === l.eier)) || ut.find(p => l.eier && p.lister.some(x => x.eier === l.eier)) || ut.find(p => p.epost && n(p.epost) === n(l.epost)) || (!l.eier && ut.find(p => n(p.navn) === n(l.person.navn) && !(p.epost && l.epost)));
      if (!p) ut.push(p = { ...l.person, epost: l.epost || "", lister: [] });
      if (!p.lister.length) for (const f of ["konto", "telefon", "adresse", "poststed"]) p[f] = p.nyInnehaver ? p[f] || "" : ((p.egen || p.ute) && p[f]) || l.person[f] || p[f]; // egen og ute: det som står i listen, gjelder foran gamle krav
      p.lister.push(l);
    }
    return ut.sort((a, b) => a.navn.localeCompare(b.navn, "nb"));
  }

  return { perPerson, folk };
});
