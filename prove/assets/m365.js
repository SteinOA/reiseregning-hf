/* Prøvesiden: erstatter assets/m365.js. Ingen innlogging og ingen Microsoft. Alt ligger i minnet i nettleseren og nullstilles når siden lastes på nytt. */
const under = (alle, s) => [...new Set(alle.filter(k => k.startsWith(s + "/") && k.slice(s.length + 1).includes("/")).map(k => k.slice(s.length + 1).split("/")[0]))].map(name => ({ id: "mappe-" + name, name, folder: {} }));
const lagMinne = (base, nyAdresse) => {
  const filer = new Map(), dekod = decodeURIComponent, tilId = s => btoa(String.fromCharCode(...new TextEncoder().encode(s))).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
  const feil = s => Object.assign(new Error("Feil " + s), { status: s }); let teller = 0;
  const post = s => { const f = filer.get(s); return f && { id: tilId(s), name: s.split("/").pop(), eTag: f.eTag, webUrl: f.adresse, "@microsoft.graph.downloadUrl": "minne:" + s, lastModifiedDateTime: f.endret }; };
  const legg = (s, blob, adresse) => filer.set(s, { blob, adresse, eTag: "e" + ++teller, endret: new Date().toISOString() });
  async function graf(metode, adr, { kropp, type, hvis } = {}) {
    if (adr === "/me/sendMail") return null;
    const [sti, sp = ""] = adr.split("?"), m = /^\/drives\/PROVE\/items\/(?:ROT:\/(.+?)(?::\/(content|children))?|([\w-]+)(\/content)?)$/.exec(sti); if (!m) throw feil(501);
    if (m[3]) { const s = [...filer.keys()].find(k => tilId(k) === m[3]); if (!s) throw feil(404); if (m[4] && metode === "PUT") { const blob = new Blob([kropp], { type }); legg(s, blob, nyAdresse(s, blob, base)); return post(s); } if (metode === "DELETE") { filer.delete(s); return null; } return post(s); }
    let s = dekod(m[1]); if (m[2] === "children") return { value: [...filer.keys()].filter(k => k.startsWith(s + "/") && !k.slice(s.length + 1).includes("/")).map(post).concat(under([...filer.keys()], s)) };
    const f = post(s) || (metode === "GET" && [...filer.keys()].some(k => k.startsWith(s + "/")) ? { id: tilId(s), name: s.split("/").pop(), folder: {} } : undefined); if (metode === "GET") { if (!f) throw feil(404); return f; } if (metode !== "PUT") throw feil(405);
    if (hvis && f?.eTag !== hvis) throw feil(412); if (f && /=fail/.test(sp)) throw feil(409);
    if (/=rename/.test(sp)) for (let n = 1; filer.has(s); n++) s = dekod(m[1]).replace(/(\.\w+)$/, ` ${n}$1`);
    const blob = new Blob([kropp], { type }); legg(s, blob, nyAdresse(s, blob, base)); return post(s);
  }
  const hentFil = async a => { const f = filer.get(a.slice(6)); if (!f) throw new Error("Filen finnes ikke."); return f.blob ||= await (await fetch(f.adresse, { cache: "no-cache" })).blob(); };
  return { graf, hentFil, filer, legg };
};
const dataAdresse = (s, base) => base + "data/" + s.split("/").map(encodeURIComponent).join("/");
if (typeof module === "object" && module.exports) module.exports = { lagMinne, dataAdresse };
else window.M365 = (() => {
  const base = new URL("./", location.href.split("#")[0]).href, { graf, hentFil, legg } = lagMinne(base, (s, blob) => URL.createObjectURL(blob));
  return { start: async () => { for (const s of await (await fetch("data/filer.json", { cache: "no-store" })).json()) legg(s, null, dataAdresse(s, base)); return true; },
    slippInn: () => true, forny: async () => {}, sist: () => null, loggInn: async () => location.reload(), loggUt: () => location.reload(), graf, hentFil,
    prove: true, epost: () => "prove@example.com", harPost: () => true, navn: () => "Prøve Person", id: () => "prove", erKasserer: () => true };
})();
