/* Lecture et écriture minimales de fichiers zip (documents Word .docx) : méthodes « stocké » et « deflate » */
'use strict';
const zlib = require('zlib');

function entrees(buf) {
  let eocd = -1;
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 66000); i--) if (buf.readUInt32LE(i) === 0x06054b50) { eocd = i; break; }
  if (eocd < 0) throw new Error('fichier zip illisible (document Word attendu)');
  const n = buf.readUInt16LE(eocd + 10); let p = buf.readUInt32LE(eocd + 16);
  const out = [];
  for (let k = 0; k < n; k++) {
    if (buf.readUInt32LE(p) !== 0x02014b50) throw new Error('répertoire du zip corrompu');
    const method = buf.readUInt16LE(p + 10), csize = buf.readUInt32LE(p + 20), usize = buf.readUInt32LE(p + 24);
    const fl = buf.readUInt16LE(p + 28), el = buf.readUInt16LE(p + 30), cl = buf.readUInt16LE(p + 32), lho = buf.readUInt32LE(p + 42);
    out.push({ name: buf.toString('utf8', p + 46, p + 46 + fl).replace(/\\/g, '/'), method, csize, usize, lho });
    p += 46 + fl + el + cl;
  }
  return out;
}
function lire(buf, e) {
  if (buf.readUInt32LE(e.lho) !== 0x04034b50) throw new Error('entrée du zip corrompue');
  const start = e.lho + 30 + buf.readUInt16LE(e.lho + 26) + buf.readUInt16LE(e.lho + 28);
  const data = buf.subarray(start, start + e.csize);
  if (e.usize > 200 * 1048576) throw new Error('entrée du zip trop volumineuse');
  if (e.method === 0) return Buffer.from(data);
  if (e.method === 8) return zlib.inflateRawSync(data);
  throw new Error('méthode de compression non prise en charge (' + e.method + ')');
}
/* fichiers d'un zip : { nom: Buffer } (filtre facultatif sur le nom) */
function ouvrir(buf, filtre) {
  const r = {};
  for (const e of entrees(buf)) if (!e.name.endsWith('/') && (!filtre || filtre.test(e.name))) r[e.name] = lire(buf, e);
  return r;
}

const CRC = (() => { const t = new Int32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c; } return t; })();
function crc32(b) { let c = -1; for (let i = 0; i < b.length; i++) c = CRC[(c ^ b[i]) & 0xff] ^ (c >>> 8); return (c ^ -1) >>> 0; }
/* fichiers = [{ nom, data (Buffer ou texte) }] → Buffer du zip */
function creer(fichiers) {
  const locaux = [], central = []; let off = 0;
  const t = new Date(), dt = ((t.getFullYear() - 1980) << 25) | ((t.getMonth() + 1) << 21) | (t.getDate() << 16) | (t.getHours() << 11) | (t.getMinutes() << 5) | (t.getSeconds() >> 1);
  for (const f of fichiers) {
    const data = Buffer.isBuffer(f.data) ? f.data : Buffer.from(String(f.data), 'utf8');
    const comp = zlib.deflateRawSync(data, { level: 6 }), nom = Buffer.from(f.nom, 'utf8'), crc = crc32(data);
    const h = Buffer.alloc(30); h.writeUInt32LE(0x04034b50, 0); h.writeUInt16LE(20, 4); h.writeUInt16LE(0x0800, 6); h.writeUInt16LE(8, 8); h.writeUInt32LE(dt >>> 0, 10);
    h.writeUInt32LE(crc, 14); h.writeUInt32LE(comp.length, 18); h.writeUInt32LE(data.length, 22); h.writeUInt16LE(nom.length, 26); h.writeUInt16LE(0, 28);
    locaux.push(h, nom, comp);
    const c = Buffer.alloc(46); c.writeUInt32LE(0x02014b50, 0); c.writeUInt16LE(20, 4); c.writeUInt16LE(20, 6); c.writeUInt16LE(0x0800, 8); c.writeUInt16LE(8, 10); c.writeUInt32LE(dt >>> 0, 12);
    c.writeUInt32LE(crc, 16); c.writeUInt32LE(comp.length, 20); c.writeUInt32LE(data.length, 24); c.writeUInt16LE(nom.length, 28); c.writeUInt32LE(off, 42);
    central.push(c, nom);
    off += 30 + nom.length + comp.length;
  }
  const cd = Buffer.concat(central), e = Buffer.alloc(22);
  e.writeUInt32LE(0x06054b50, 0); e.writeUInt16LE(fichiers.length, 8); e.writeUInt16LE(fichiers.length, 10); e.writeUInt32LE(cd.length, 12); e.writeUInt32LE(off, 16);
  return Buffer.concat([...locaux, cd, e]);
}
module.exports = { entrees, lire, ouvrir, creer, crc32 };
