/* Reiseregning – samler Excel-arket og bilagene i én zip-fil til revisor. Uten komprimering, for PDF-er blir nesten ikke mindre av det. */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.lagZip = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";
  const T = Uint32Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xEDB88320 ^ (n >>> 1) : n >>> 1; return n >>> 0; });
  const crc = b => { let c = ~0; for (let i = 0; i < b.length; i++) c = T[(c ^ b[i]) & 255] ^ (c >>> 8); return ~c >>> 0; };
  const felt = (...f) => { const v = new DataView(new ArrayBuffer(f.reduce((s, [n]) => s + n, 0))); let p = 0; for (const [n, x] of f) { n === 2 ? v.setUint16(p, x, true) : v.setUint32(p, x, true); p += n; } return new Uint8Array(v.buffer); };
  /* filer: [{ navn, bytes }]. Navnene er i UTF-8, så æ, ø og å blir riktige. */
  return function lagZip(filer, naa = new Date()) {
    const tid = naa.getHours() << 11 | naa.getMinutes() << 5 | naa.getSeconds() >> 1, dag = (naa.getFullYear() - 1980) << 9 | (naa.getMonth() + 1) << 5 | naa.getDate();
    const deler = [], katalog = []; let sted = 0;
    for (const { navn, bytes } of filer) {
      const n = new TextEncoder().encode(navn), info = [[2, 20], [2, 0x0800], [2, 0], [2, tid], [2, dag], [4, crc(bytes)], [4, bytes.length], [4, bytes.length], [2, n.length], [2, 0]];
      deler.push(felt([4, 0x04034b50], ...info), n, bytes);
      katalog.push(felt([4, 0x02014b50], [2, 20], ...info, [2, 0], [2, 0], [2, 0], [4, 0], [4, sted]), n); sted += 30 + n.length + bytes.length;
    }
    const lengde = katalog.reduce((s, b) => s + b.length, 0);
    return new Blob([...deler, ...katalog, felt([4, 0x06054b50], [2, 0], [2, 0], [2, filer.length], [2, filer.length], [4, lengde], [4, sted], [2, 0])], { type: "application/zip" });
  };
});
