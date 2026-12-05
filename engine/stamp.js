// Menyisipkan teks (mis. ${ttd_pengirim}) di antara tulisan "Kepala" dan nama Kepala pada PDF Surat Tugas SIMKAH.
const {PDFDocument, StandardFonts, rgb} = require('pdf-lib');

async function loadPdfjs() {
  try { return require('pdfjs-dist/legacy/build/pdf.js'); } catch (e) { /* versi baru */ }
  return await import('pdfjs-dist/legacy/build/pdf.mjs').catch(() => import('pdfjs-dist/build/pdf.mjs'));
}

async function findKepala(buf) {
  const pdfjs = await loadPdfjs();
  const doc = await pdfjs.getDocument({data: new Uint8Array(buf), useSystemFonts: true, isEvalSupported: false, disableFontFace: true, verbosity: 0}).promise;
  let found = null;
  for (let p = doc.numPages; p >= 1 && !found; p--) {
    const page = await doc.getPage(p);
    const tc = await page.getTextContent();
    const items = tc.items.filter(i => i.str && i.str.trim()).map(i => ({s: i.str.trim(), x: i.transform[4], y: i.transform[5], h: i.height || 10}));
    const ks = items.filter(i => /^kepala$/i.test(i.s));
    if (!ks.length) continue;
    const k = ks[ks.length - 1];
    const below = items.filter(i => i.y < k.y - 8 && Math.abs(i.x - k.x) < 40).sort((a, b) => b.y - a.y)[0];
    found = {page: p - 1, x: k.x, y: k.y, nameY: below ? below.y : k.y - 60, size: 10};
  }
  try { await doc.destroy(); } catch (e) {}
  return found;
}

async function stampPdf(buf, text) {
  const pos = await findKepala(buf);
  if (!pos) throw new Error('Tulisan "Kepala" tidak ditemukan pada surat (tata letak SIMKAH berubah?).');
  const pdf = await PDFDocument.load(buf);
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const pg = pdf.getPage(pos.page);
  const y = (pos.y + pos.nameY) / 2 - 3;
  pg.drawText(text, {x: pos.x, y, size: pos.size, font, color: rgb(0, 0, 0)});
  return Buffer.from(await pdf.save());
}
module.exports = {stampPdf, findKepala};
