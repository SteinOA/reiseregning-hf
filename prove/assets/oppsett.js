/* Reiseregning – Hørselsforbundet Østfold. */
"use strict";
const OPPSETT = {
  lag: "Hørselsforbundet Østfold",
  serie: "HF", // står i bilagsnummeret: 0001-HF-2026. Bare store bokstaver. Ikke endre den midt i et år.
  bok: "Hørselsforbundet Østfold", // står i navnet på Excel-boken
  logo: { fil: "assets/logo.jpg", tekst: "Hørselsforbundet Østfold" }, // må være JPG, brukes også i PDF-en
  farge: "#134357", // Hørselsforbundets mørkeblå, fra merkevareguiden (a-vilddigital.vev.site). Brukes i appen, PDF, Excel og e-post
  // Fra samme guide: tekst i mørkeblå, lys blå flater, blå kanter, Georgia i vanlig tykkelse i titler og Avenir Next i teksten (guidens egne erstatninger for GT Super og Commuters Sans, som er kjøpefonter).
  // Avenir Next finnes på iPhone, iPad og Mac. Andre får sin egen systemfont
  stil: { "--ink": "#134357", "--soft": "#EBF7FF", "--meldingbunn": "#EBF7FF", "--kant": "#C7E7FF", "--tittel": "Georgia, serif", "--tittelvekt": "400", "--tekst": "\"Avenir Next\", system-ui, \"Segoe UI\", Roboto, Arial, sans-serif" },
  // Microsoft 365 hos Hørselsforbundet. Virker først når Hørselsforbundet sentralt har åpnet SharePoint-området for appen. Prøveserveren bytter ut disse med en mappe på PC-en.
  klientId: "1687150d-4347-4abe-a9e8-5596fe69038a", tenantId: "974a1eed-3fe2-4d12-aecf-59c52fd9db2a", driveId: "b!nwyFPVHGA0S8DaNuAnL8HhB8sQJljTFOlQAUrqFD1LMFxVr6GqtfTrc8SwkhQfOY", mappeId: "01WMVMJLC7E63F2J2LYZFJRAIRQ774EH2Q",
  kasserere: ["styre1@ostfold.horselsforbundet.no"], // første administrator. Gjelder bare til en administrator er valgt i appen, under Personer
  kopiTil: ["styre1@ostfold.horselsforbundet.no"],
  postDomene: "ostfold.horselsforbundet.no",
  kontoer: "horselsforbundet.no", // bare adresser her, og på underdomener som ostfold.horselsforbundet.no, slipper inn i appen
  kontakt: { navn: "Kassereren", telefon: "", epost: "kasserer@ostfold.horselsforbundet.no" }, // uten navn, for filen ligger åpent på nett
  navn: "Reiseregning og kvitteringer Hørselsforbundet Østfold", kortnavn: "Reise HF", // navnet på snarveien: kortnavn under ikonet på telefonen, navn ellers. Står også i manifest.webmanifest
  annetKort: true, // valget «Et annet bankkort» på kvitteringer: pengene går til kortets eier
  tapt: true, // tapt arbeidsfortjeneste, med krav om bilag
  // Egne tekster i skjemaene: id i index.html → tekst
  tekster: {
    uIntro: "For noe du har kjøpt til fylkeslaget, eller billett til buss og tog.",
    arrHint: "For eksempel «Styremøte i Sarpsborg».", formHint: "Skriv også prosjektnummer hvis du har et.",
    uHvaHint: "For eksempel «Porto», «Rekvisita», «Blomster» eller «Bussbillett».", uFormHint: "For eksempel «Styremøte i desember». Skriv også prosjektnummer hvis du har et."
  },
  test: false
};

// Prøvesiden: ingen ekte ID-er eller adresser i bruk
Object.assign(OPPSETT, { klientId: "", tenantId: "", driveId: "PROVE", mappeId: "ROT", kasserere: ["prove@example.com"], kopiTil: ["kasserer@example.com"], postDomene: "example.com", kontoer: "example.com", kontakt: { navn: "Kassereren", telefon: "", epost: "kasserer@example.com" }, test: true });
