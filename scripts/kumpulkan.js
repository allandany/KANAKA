// Mengumpulkan berkas yang perlu diunggah ke tempat update (Cloudflare R2) ke folder "unggah".
const fs = require('fs'), path = require('path');
const dist = path.join(__dirname, '..', 'dist'), out = path.join(__dirname, '..', 'unggah');
if (!fs.existsSync(dist)) { console.log('Folder dist belum ada. Jalankan "npm run build" dulu.'); process.exit(1); }
fs.rmSync(out, {recursive: true, force: true}); fs.mkdirSync(out);
const files = fs.readdirSync(dist).filter(f => /\.exe$|\.exe\.blockmap$|^latest\.yml$/.test(f));
files.forEach(f => fs.copyFileSync(path.join(dist, f), path.join(out, f)));
console.log('Unggah ketiga berkas ini ke Cloudflare R2:\n - ' + files.join('\n - ') + '\n(folder: ' + out + ')');
