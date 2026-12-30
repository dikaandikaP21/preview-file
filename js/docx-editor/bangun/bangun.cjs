/**
 * Membangun js/docx-editor/<versi>/ dari paket npm: npm install, lalu npm run bangun.
 * Paket dicari di folder node_modules biasa atau lewat NODE_PATH.
 */
const fs = require('fs');
const path = require('path');
const esbuild = require('esbuild');

const cariPaket = (nama) => {
    const asal = [path.join(__dirname, 'node_modules')].concat((process.env.NODE_PATH || '').split(path.delimiter));
    for (const d of asal) {
        const f = d && path.join(d, nama);
        if (f && fs.existsSync(path.join(f, 'package.json'))) return f;
    }
    throw new Error('Paket tidak ditemukan: ' + nama);
};

const core = cariPaket('@docx-editor.dev/core');
const versi = require(path.join(core, 'package.json')).version;
const keluar = path.join(__dirname, '..', versi);
fs.mkdirSync(keluar, { recursive: true });

const hasil = esbuild.buildSync({
    absWorkingDir: __dirname,
    nodePaths: (process.env.NODE_PATH || '').split(path.delimiter).filter(Boolean),
    entryPoints: ['entry.js'],
    bundle: true,
    format: 'esm',
    minify: true,
    platform: 'browser',
    legalComments: 'eof',
    metafile: true,
    outfile: path.join(keluar, 'docx-editor.js')
});

fs.copyFileSync(path.join(core, 'dist', 'editor.css'), path.join(keluar, 'docx-editor.css'));
fs.copyFileSync(path.join(core, 'dist', 'harfbuzz.wasm'), path.join(keluar, 'harfbuzz.wasm'));

// Daftar lisensi diambil dari paket yang benar-benar ikut dibundel.
const folder = new Set();
for (const masuk of Object.keys(hasil.metafile.inputs)) {
    const cocok = /^(.*node_modules\/(?:@[^/]+\/)?[^/]+)\//.exec(masuk.replace(/\\/g, '/'));
    if (cocok) folder.add(path.resolve(__dirname, cocok[1]));
}

const garis = '='.repeat(72);
const bacaBerkas = (f) => {
    const daftar = fs.readdirSync(f).filter((n) => /^(licen[sc]e|copying|notice|third_party_notices)/i.test(n));
    return daftar.flatMap((n) => {
        const p = path.join(f, n);
        const isi = fs.statSync(p).isDirectory() ? fs.readdirSync(p).map((x) => path.join(p, x)) : [p];
        return isi.map((x) => '--- ' + path.relative(f, x).replace(/\\/g, '/') + ' ---\n' + fs.readFileSync(x, 'utf8').trim());
    });
};

const bagian = [...folder].map((f) => {
    const j = require(path.join(f, 'package.json'));
    const teks = bacaBerkas(f);
    return { nama: j.name, judul: j.name + ' ' + j.version + ' | ' + j.license,
        isi: teks.length ? teks.join('\n\n') : 'Paket ini tidak menyertakan berkas lisensi; lisensinya tercatat di package.json.' };
}).sort((a, b) => a.nama.localeCompare(b.nama));

fs.writeFileSync(path.join(keluar, 'LISENSI.txt'),
    'Lisensi @docx-editor.dev/core ' + versi + ' dan paket yang ikut di docx-editor.js, docx-editor.css, harfbuzz.wasm.\n' +
    'Kode sumber: https://github.com/eigenpal/docx-editor\nCara membangun ulang: js/docx-editor/bangun/bangun.cjs\n\n' +
    bagian.map((b) => garis + '\n' + b.judul + '\n' + garis + '\n' + b.isi).join('\n\n') + '\n');

console.log('Selesai: ' + keluar);
console.log(bagian.map((b) => b.judul).join('\n'));
