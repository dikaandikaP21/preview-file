/**
 * Menyiapkan DOCX untuk pratinjau: isi sisipan HTML (w:altChunk) diubah menjadi isi Word biasa,
 * dan XML hasil template yang keliru dirapikan.
 *
 * Pustaka pratinjau tidak membaca altChunk, jadi tanpa langkah ini isinya tidak tampil.
 * Aturan penerjemahan meniru hasil Microsoft Word ketika membuka HTML yang sama.
 * Berkas asli tidak diubah; hasilnya hanya dipakai untuk pratinjau.
 *
 * Pemakaian: const { isi, tersisa } = await ubahSisipan(uint8ArrayDocx);
 *   isi     : DOCX untuk ditampilkan (sama dengan masukan bila tidak ada sisipan)
 *   tersisa : jumlah bagian yang tetap tidak bisa ditampilkan (gambar, RTF, dan sebagainya)
 */

var enc = new TextEncoder();
var dec = new TextDecoder();

/* ---------- ZIP ---------- */

var tabelCrc = null;
function crc32(b) {
    var i, k, c;
    if (!tabelCrc) {
        tabelCrc = new Int32Array(256);
        for (i = 0; i < 256; i++) {
            for (c = i, k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
            tabelCrc[i] = c;
        }
    }
    for (c = -1, i = 0; i < b.length; i++) c = tabelCrc[(c ^ b[i]) & 255] ^ (c >>> 8);
    return (c ^ -1) >>> 0;
}

function bacaZip(isi) {
    var v = new DataView(isi.buffer, isi.byteOffset, isi.byteLength);
    var i, akhir = -1;
    for (i = isi.length - 22; i >= 0 && i >= isi.length - 65557; i--) {
        if (v.getUint32(i, true) === 0x06054b50) { akhir = i; break; }
    }
    if (akhir < 0) return null;
    var jumlah = v.getUint16(akhir + 10, true);
    var pos = v.getUint32(akhir + 16, true);
    var daftar = [];
    for (i = 0; i < jumlah; i++) {
        if (v.getUint32(pos, true) !== 0x02014b50) return null;
        var pn = v.getUint16(pos + 28, true);
        var awalLokal = v.getUint32(pos + 42, true);
        var ukuran = v.getUint32(pos + 20, true);
        if (awalLokal === 0xFFFFFFFF || ukuran === 0xFFFFFFFF) return null;   // ZIP64 tidak didukung
        var mulai = awalLokal + 30 + v.getUint16(awalLokal + 26, true) + v.getUint16(awalLokal + 28, true);
        daftar.push({
            nama: dec.decode(isi.subarray(pos + 46, pos + 46 + pn)),
            bendera: v.getUint16(pos + 8, true),
            cara: v.getUint16(pos + 10, true),
            crc: v.getUint32(pos + 16, true),
            asli: v.getUint32(pos + 24, true),
            data: isi.subarray(mulai, mulai + ukuran)
        });
        pos += 46 + pn + v.getUint16(pos + 30, true) + v.getUint16(pos + 32, true);
    }
    return daftar;
}

function teksEntri(e) {
    if (e.cara === 0) return Promise.resolve(dec.decode(e.data));
    var aliran = new Blob([e.data]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return new Response(aliran).text();
}

/** Entri yang tidak diubah disalin apa adanya (tetap terkompresi); yang diubah disimpan tanpa kompresi. */
function tulisZip(daftar) {
    var bagian = [], pusat = [], posisi = 0;
    var header = function (panjang) {
        var b = new Uint8Array(panjang);
        return { b: b, v: new DataView(b.buffer) };
    };
    daftar.forEach(function (e) {
        var nama = enc.encode(e.nama);
        var bendera = e.bendera & ~8;   // ukuran ditulis di header, bukan di data descriptor
        var l = header(30 + nama.length);
        l.v.setUint32(0, 0x04034b50, true);
        l.v.setUint16(4, 20, true);
        l.v.setUint16(6, bendera, true);
        l.v.setUint16(8, e.cara, true);
        l.v.setUint32(14, e.crc, true);
        l.v.setUint32(18, e.data.length, true);
        l.v.setUint32(22, e.asli, true);
        l.v.setUint16(26, nama.length, true);
        l.b.set(nama, 30);
        var c = header(46 + nama.length);
        c.v.setUint32(0, 0x02014b50, true);
        c.v.setUint16(4, 20, true);
        c.v.setUint16(6, 20, true);
        c.v.setUint16(8, bendera, true);
        c.v.setUint16(10, e.cara, true);
        c.v.setUint32(16, e.crc, true);
        c.v.setUint32(20, e.data.length, true);
        c.v.setUint32(24, e.asli, true);
        c.v.setUint16(28, nama.length, true);
        c.v.setUint32(42, posisi, true);
        c.b.set(nama, 46);
        pusat.push(c.b);
        bagian.push(l.b, e.data);
        posisi += l.b.length + e.data.length;
    });
    var ukuranPusat = pusat.reduce(function (n, b) { return n + b.length; }, 0);
    var a = header(22);
    a.v.setUint32(0, 0x06054b50, true);
    a.v.setUint16(8, daftar.length, true);
    a.v.setUint16(10, daftar.length, true);
    a.v.setUint32(12, ukuranPusat, true);
    a.v.setUint32(16, posisi, true);
    var semua = bagian.concat(pusat, [a.b]);
    var hasil = new Uint8Array(posisi + ukuranPusat + 22);
    semua.reduce(function (n, b) { hasil.set(b, n); return n + b.length; }, 0);
    return hasil;
}

/* ---------- Gaya CSS ---------- */

function gayaDari(el) {
    var g = {};
    (el.getAttribute('style') || '').split(';').forEach(function (baris) {
        var i = baris.indexOf(':');
        if (i > 0) g[baris.slice(0, i).trim().toLowerCase()] = baris.slice(i + 1).trim().replace(/\s*!important$/i, '');
    });
    return g;
}

var SATUAN = { pt: 20, px: 15, in: 1440, cm: 567, mm: 56.7, pc: 240, em: 240, rem: 240 };

/** Ukuran CSS menjadi twip (1/20 point); null bila tidak dikenali. */
function twip(nilai) {
    var m = /^(-?\d*\.?\d+)\s*([a-z]*)$/i.exec(String(nilai || '').trim());
    if (!m) return null;
    var faktor = SATUAN[(m[2] || 'px').toLowerCase()];
    return faktor ? Math.round(parseFloat(m[1]) * faktor) : null;
}

var NAMA_WARNA = {
    black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00',
    gray: '808080', grey: '808080', silver: 'C0C0C0', maroon: '800000', navy: '000080', purple: '800080',
    orange: 'FFA500', teal: '008080', olive: '808000', lime: '00FF00', aqua: '00FFFF', fuchsia: 'FF00FF'
};

function warna(nilai) {
    var s = String(nilai || '').trim().toLowerCase(), m;
    if ((m = /^#([0-9a-f]{6})$/.exec(s))) return m[1].toUpperCase();
    if ((m = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/.exec(s))) return (m[1] + m[1] + m[2] + m[2] + m[3] + m[3]).toUpperCase();
    if ((m = /^rgba?\(\s*(\d+)[\s,]+(\d+)[\s,]+(\d+)(?:[\s,/]+([\d.]+))?/.exec(s))) {
        if (m[4] !== undefined && parseFloat(m[4]) === 0) return null;
        return [m[1], m[2], m[3]].map(function (n) { return ('0' + Math.min(255, +n).toString(16)).slice(-2); }).join('').toUpperCase();
    }
    return NAMA_WARNA[s] || null;
}

/** Gaya huruf turunan untuk sebuah elemen. */
function gayaHuruf(el, induk) {
    var r = Object.assign({}, induk), g = gayaDari(el), t = el.localName, x;
    if (t === 'b' || t === 'strong' || t === 'th') r.b = true;
    if (t === 'i' || t === 'em') r.i = true;
    if (t === 'u' || t === 'ins') r.u = true;
    if (t === 's' || t === 'strike' || t === 'del') r.coret = true;
    if (t === 'sup') r.posisi = 'superscript';
    if (t === 'sub') r.posisi = 'subscript';
    if (t === 'a' && el.getAttribute('href')) { r.u = true; r.warna = '0563C1'; }
    if (t === 'code' || t === 'pre') r.font = 'Courier New';
    if (t === 'font') {
        if (el.getAttribute('face')) r.font = el.getAttribute('face').split(',')[0].replace(/["']/g, '').trim();
        if (warna(el.getAttribute('color'))) r.warna = warna(el.getAttribute('color'));
        x = [15, 20, 24, 27, 36, 48, 72][parseInt(el.getAttribute('size'), 10) - 1];
        if (x) r.sz = x;
    }
    if (g['font-family'] && g['font-family'] !== 'inherit') r.font = g['font-family'].split(',')[0].replace(/["']/g, '').trim();
    if (g['font-size']) {
        var persen = /^([\d.]+)\s*%$/.exec(g['font-size']);
        x = persen ? Math.round((r.sz || 24) * persen[1] / 100) : (twip(g['font-size']) || 0) / 10;
        if (x > 0) r.sz = Math.round(x);
    }
    if (g['font-weight']) r.b = /bold/.test(g['font-weight']) || parseInt(g['font-weight'], 10) >= 600;
    if (g['font-style']) r.i = /italic|oblique/.test(g['font-style']);
    var hias = (g['text-decoration'] || '') + ' ' + (g['text-decoration-line'] || '');
    if (/underline/.test(hias)) r.u = true;
    if (/line-through/.test(hias)) r.coret = true;
    if (warna(g.color)) r.warna = warna(g.color);
    x = warna(g['background-color'] || g.background);
    if (x && x !== 'FFFFFF') r.latar = x;
    if (g['vertical-align'] === 'super') r.posisi = 'superscript';
    if (g['vertical-align'] === 'sub') r.posisi = 'subscript';
    return r;
}

/** Gaya paragraf yang diwariskan ke isi sebuah elemen blok. */
function gayaParagraf(el, induk) {
    var p = Object.assign({}, induk), g = gayaDari(el);
    var rata = (g['text-align'] || el.getAttribute('align') || '').toLowerCase();
    var peta = { left: 'left', start: 'left', center: 'center', right: 'right', end: 'right', justify: 'both' };
    if (peta[rata]) p.jc = peta[rata];
    var tinggi = g['line-height'];
    if (tinggi && tinggi !== 'normal') {
        var persen = /^([\d.]+)\s*%$/.exec(tinggi);
        if (persen) p.baris = [Math.round(240 * persen[1] / 100), 'auto'];
        else if (/^[\d.]+$/.test(tinggi)) p.baris = [Math.round(240 * tinggi), 'auto'];
        else if (twip(tinggi) > 0) p.baris = [twip(tinggi), 'atLeast'];
    }
    return p;
}

/** Margin satu sisi dari properti tersendiri atau singkatan "margin". */
function margin(g, sisi) {
    if (g['margin-' + sisi] !== undefined) return twip(g['margin-' + sisi]);
    if (!g.margin) return null;
    var m = g.margin.split(/\s+/);
    var i = { top: 0, right: 1, bottom: 2, left: 3 }[sisi];
    return twip(m[i] !== undefined ? m[i] : (i === 3 && m[1] !== undefined ? m[1] : m[0]));
}

/* ---------- Penulisan OOXML ---------- */

function aman(s) {
    return String(s)
        .replace(/[^\u0009\u000A\u000D\u0020-\uD7FF\uE000-\uFFFD\uD800-\uDFFF]/g, '')
        .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function xmlHuruf(r) {
    var x = '';
    if (r.font) x += '<w:rFonts w:ascii="' + aman(r.font) + '" w:hAnsi="' + aman(r.font) + '" w:cs="' + aman(r.font) + '"/>';
    if (r.b) x += '<w:b/><w:bCs/>';
    if (r.i) x += '<w:i/><w:iCs/>';
    if (r.coret) x += '<w:strike/>';
    if (r.warna) x += '<w:color w:val="' + r.warna + '"/>';
    if (r.sz) x += '<w:sz w:val="' + r.sz + '"/><w:szCs w:val="' + r.sz + '"/>';
    if (r.u) x += '<w:u w:val="single"/>';
    if (r.latar) x += '<w:shd w:val="clear" w:color="auto" w:fill="' + r.latar + '"/>';
    if (r.posisi) x += '<w:vertAlign w:val="' + r.posisi + '"/>';
    return x ? '<w:rPr>' + x + '</w:rPr>' : '';
}

function xmlParagraf(b) {
    var p = b.p, x = '', s = '';
    if (p.gaya) x += '<w:pStyle w:val="' + p.gaya + '"/>';
    if (p.nomor) x += '<w:numPr><w:ilvl w:val="' + p.nomor.tingkat + '"/><w:numId w:val="' + p.nomor.id + '"/></w:numPr>';
    if (p.garisBawah) x += '<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="A0A0A0"/></w:pBdr>';
    if (p.sebelum !== undefined) s += ' w:before="' + p.sebelum + '" w:beforeAutospacing="' + (p.sebelumAuto ? 1 : 0) + '"';
    if (p.sesudah !== undefined) s += ' w:after="' + p.sesudah + '" w:afterAutospacing="' + (p.sesudahAuto ? 1 : 0) + '"';
    if (p.baris) s += ' w:line="' + p.baris[0] + '" w:lineRule="' + p.baris[1] + '"';
    if (s) x += '<w:spacing' + s + '/>';
    // Paragraf bernomor memakai indentasi dari definisi daftarnya, kecuali daftarnya digeser lewat CSS.
    if (p.nomor ? p.nomor.digeser : (p.kiri || p.kanan || p.gantung || p.awal)) {
        x += '<w:ind w:left="' + (p.kiri || 0) + '" w:right="' + (p.kanan || 0) + '"' +
            (p.gantung ? ' w:hanging="' + p.gantung + '"' : ' w:firstLine="' + (p.awal || 0) + '"') + '/>';
    }
    if (p.jc) x += '<w:jc w:val="' + p.jc + '"/>';

    var isi = b.potongan.map(function (k) {
        var dalam = k.br ? '<w:br/>' : k.tab ? '<w:tab/>' : '<w:t xml:space="preserve">' + aman(k.teks) + '</w:t>';
        return '<w:r>' + xmlHuruf(k.r) + dalam + '</w:r>';
    }).join('');
    return '<w:p>' + (x ? '<w:pPr>' + x + '</w:pPr>' : '') + isi + '</w:p>';
}

/* ---------- HTML menjadi daftar blok ---------- */

var LEWATI = { script: 1, style: 1, head: 1, title: 1, meta: 1, link: 1, template: 1, noscript: 1, iframe: 1, object: 1 };
var BLOK = {
    p: 1, div: 1, h1: 1, h2: 1, h3: 1, h4: 1, h5: 1, h6: 1, ul: 1, ol: 1, li: 1, table: 1, blockquote: 1, pre: 1,
    hr: 1, section: 1, article: 1, header: 1, footer: 1, center: 1, figure: 1, figcaption: 1, dl: 1, dt: 1, dd: 1, caption: 1
};
var UKURAN_JUDUL = { h1: 48, h2: 36, h3: 27, h4: 24, h5: 20, h6: 15 };

function otomatis(p) {
    p.sebelum = 100; p.sebelumAuto = true;
    p.sesudah = 100; p.sesudahAuto = true;
}

function Penerjemah(lebar, daftar) {
    this.lebar = lebar;   // lebar ruang isi dalam twip, untuk tabel
    this.semuaDaftar = daftar;   // definisi penomoran, dipakai bersama seluruh dokumen
    this.tersisa = 0;
}

/** Menerjemahkan anak-anak sebuah elemen menjadi blok. */
Penerjemah.prototype.blok = function (el, huruf, par) {
    var hasil = [], sekarang = null, self = this;

    function paragraf() {
        if (!sekarang) sekarang = { p: Object.assign({}, par), potongan: [] };
        return sekarang;
    }
    function tutup(paksa) {
        if (!sekarang) return;
        var k = sekarang.potongan;
        // Seperti Word: baris baru di ujung paragraf dibuang, dan bila lebih dari satu diganti jarak sesudahnya.
        var ujung = 0;
        while (k.length && k[k.length - 1].br) { k.pop(); ujung++; }
        var brSaja = ujung && !k.length;
        if (ujung > 1 && k.length) { sekarang.p.sesudah = 240 * (ujung - 1); sekarang.p.sesudahAuto = false; }
        var akhir = k[k.length - 1];
        if (akhir && akhir.teks) akhir.teks = akhir.teks.replace(/ +$/, '');
        if (paksa || brSaja || k.some(function (c) { return c.br || c.tab || c.teks; })) hasil.push(sekarang);
        sekarang = null;
    }
    function teks(isi, r) {
        if (!par.pre) isi = isi.replace(/[ \t\r\n\f]+/g, ' ');
        var k = sekarang && sekarang.potongan[sekarang.potongan.length - 1];
        if (!par.pre && isi.charAt(0) === ' ' && (!k || k.br || k.tab || / $/.test(k.teks || ''))) isi = isi.slice(1);
        if (!isi) return;
        if (par.pre) {
            isi.split('\n').forEach(function (baris, i) {
                if (i) paragraf().potongan.push({ br: true, r: r });
                if (baris) paragraf().potongan.push({ teks: baris, r: r });
            });
        } else {
            paragraf().potongan.push({ teks: isi, r: r });
        }
    }
    function telusuri(simpul, r) {
        if (simpul.nodeType === 3) { teks(simpul.nodeValue, r); return; }
        if (simpul.nodeType !== 1) return;
        var t = simpul.localName;
        if (LEWATI[t]) return;
        var g = gayaDari(simpul);
        if (g.display === 'none') return;
        if (t === 'br') { paragraf().potongan.push({ br: true, r: r }); return; }
        if (t === 'img' || t === 'svg' || t === 'canvas' || t === 'video') {
            self.tersisa++;
            teks('[gambar tidak ditampilkan]', Object.assign({}, r, { i: true, warna: '808080' }));
            return;
        }
        if (BLOK[t]) {
            tutup();
            self.elemenBlok(simpul, r, par).forEach(function (b) { hasil.push(b); });
            return;
        }
        var rr = gayaHuruf(simpul, r);
        for (var a = simpul.firstChild; a; a = a.nextSibling) telusuri(a, rr);
    }

    for (var a = el.firstChild; a; a = a.nextSibling) telusuri(a, huruf);
    tutup();
    return hasil;
};

Penerjemah.prototype.elemenBlok = function (el, huruf, par) {
    var t = el.localName, g = gayaDari(el);
    var r = gayaHuruf(el, huruf), p = gayaParagraf(el, par);
    // Word tidak meneruskan font yang ditulis pada div ke isinya.
    if (t === 'div') { r.font = huruf.font; r.sz = huruf.sz; }

    if (t === 'table') return this.tabel(el, r, p);
    if (t === 'ul' || t === 'ol') return this.daftar(el, r, p);
    if (t === 'hr') return [{ p: Object.assign({}, p, { garisBawah: true }), potongan: [] }];

    var judul = UKURAN_JUDUL[t];
    if (t === 'p' || judul) {
        // Word memberi <p class="MsoListParagraph"> gaya "List Paragraph", tanpa jarak otomatis.
        if (/(^|\s)MsoListParagraph/.test(el.className)) p.gaya = 'ListParagraph';
        else otomatis(p);
        // Word memberi <p> polos gaya "Normal (Web)" yang berspasi tunggal; <p class="Mso..."> mewarisi spasi dokumen.
        if (t === 'p' && !p.baris && !/(^|\s)Mso/.test(el.className)) p.baris = [240, 'auto'];
        if (!huruf.font && !r.font) r.font = 'Times New Roman';
        if (judul) {
            r.b = true;
            if (!gayaDari(el)['font-size']) r.sz = judul;
        }
    }
    if (t === 'blockquote' || t === 'dd') p.kiri = (p.kiri || 0) + 720;
    if (t === 'center') p.jc = 'center';
    if (t === 'pre') p.pre = true;

    // Margin dan indentasi yang ditulis pada elemen ini menimpa bawaan.
    var x;
    if ((x = margin(g, 'left')) !== null) p.kiri = (par.kiri || 0) + x;
    if ((x = margin(g, 'right')) !== null) p.kanan = (par.kanan || 0) + x;
    if ((x = twip(g['text-indent'])) !== null) {
        if (x < 0) { p.gantung = -x; p.awal = 0; } else { p.awal = x; p.gantung = 0; }
    }
    if ((x = margin(g, 'top')) !== null) { p.sebelum = Math.max(0, x); p.sebelumAuto = false; }
    if ((x = margin(g, 'bottom')) !== null) { p.sesudah = Math.max(0, x); p.sesudahAuto = false; }
    if (!p.gaya && g['mso-margin-top-alt'] === 'auto') { p.sebelum = 100; p.sebelumAuto = true; }
    if (!p.gaya && g['mso-margin-bottom-alt'] === 'auto') { p.sesudah = 100; p.sesudahAuto = true; }

    return this.blok(el, r, p);
};

Penerjemah.prototype.daftar = function (el, huruf, par) {
    var self = this, hasil = [], g = gayaDari(el);
    var tingkat = par.tingkat === undefined ? 0 : Math.min(par.tingkat + 1, 8);
    var berurut = el.localName === 'ol';
    var geser = (margin(g, 'left') || 0) + (twip(g['padding-left']) || 0);
    var kiri = (par.tingkat === undefined ? (par.kiri || 0) : par.kiri) + 720 + geser;
    var digeser = !!(geser || par.digeser || (par.tingkat === undefined && par.kiri));

    // Daftar bersarang meneruskan definisi induknya; tingkatnya diisi sesuai jenis ul atau ol.
    var def = par.def;
    if (!def) {
        def = { id: this.semuaDaftar.length + NOMOR_AWAL, tingkat: [] };
        this.semuaDaftar.push(def);
    }
    if (!def.tingkat[tingkat]) {
        var jenis = el.getAttribute('type');
        def.tingkat[tingkat] = berurut ? {
            format: { a: 'lowerLetter', A: 'upperLetter', i: 'lowerRoman', I: 'upperRoman', '1': 'decimal' }[jenis] ||
                ['decimal', 'lowerLetter', 'lowerRoman'][tingkat % 3],
            mulai: parseInt(el.getAttribute('start'), 10) || 1
        } : { format: 'bullet', mulai: 1 };
    }

    for (var a = el.firstElementChild; a; a = a.nextElementSibling) {
        var p = gayaParagraf(a, par);
        p.tingkat = tingkat;
        p.def = def;
        p.digeser = digeser;
        p.kiri = kiri;
        p.gantung = 0;
        p.awal = 0;
        delete p.nomor;
        otomatis(p);
        var r = gayaHuruf(a, huruf);
        if (a.localName !== 'li') {   // daftar bersarang tanpa pembungkus li
            self.elemenBlok(a, huruf, p).forEach(function (b) { hasil.push(b); });
            continue;
        }
        var isi = self.blok(a, r, p);
        if (!isi.length) isi = [{ p: p, potongan: [] }];
        var pertama = isi[0];
        if (!pertama.xml && pertama.p.tingkat === tingkat && !pertama.p.nomor) {
            pertama.p = Object.assign({}, pertama.p, { gantung: 360, nomor: { id: def.id, tingkat: tingkat, digeser: digeser } });
            // Word menulis butir daftar dari HTML berspasi tunggal.
            if (!pertama.p.baris) pertama.p.baris = [240, 'auto'];
        }
        isi.forEach(function (b) { hasil.push(b); });
    }

    return hasil;
};

Penerjemah.prototype.tabel = function (el, huruf, par) {
    var self = this, g = gayaDari(el);
    var baris = Array.prototype.filter.call(el.querySelectorAll('tr'), function (tr) { return tr.closest('table') === el; });
    if (!baris.length) return [];

    // Susun sel ke dalam grid dengan memperhitungkan colspan dan rowspan.
    var grid = [], jumlahKolom = 0;
    baris.forEach(function (tr, y) {
        grid[y] = grid[y] || [];
        var x = 0;
        Array.prototype.forEach.call(tr.children, function (td) {
            if (td.localName !== 'td' && td.localName !== 'th') return;
            while (grid[y][x]) x++;
            var cs = Math.min(Math.max(parseInt(td.getAttribute('colspan'), 10) || 1, 1), 63);
            var rs = Math.min(Math.max(parseInt(td.getAttribute('rowspan'), 10) || 1, 1), baris.length - y);
            var sel = { td: td, tr: tr, cs: cs, rs: rs, x: x, y: y };
            for (var j = 0; j < rs; j++) {
                grid[y + j] = grid[y + j] || [];
                for (var i = 0; i < cs; i++) grid[y + j][x + i] = sel;
            }
            x += cs;
        });
        jumlahKolom = Math.max(jumlahKolom, grid[y].length);
    });
    if (!jumlahKolom) return [];

    var ukur = function (e, penuh) {
        var s = String(gayaDari(e).width || e.getAttribute('width') || '').trim();
        var persen = /^([\d.]+)\s*%$/.exec(s);
        return persen ? Math.round(penuh * persen[1] / 100) : (twip(s) || 0);
    };
    var lebarTabel = Math.min(ukur(el, this.lebar) || this.lebar, this.lebar);
    var tetap = [], bobot = [];
    grid.forEach(function (b) {
        for (var x = 0; x < jumlahKolom; x++) {
            var s = b[x];
            var panjang = s ? Math.max.apply(null, s.td.textContent.trim().split(/\s*\n\s*/).map(function (z) { return z.length; })) / s.cs : 0;
            bobot[x] = Math.max(bobot[x] || 4, Math.min(panjang, 60));
            if (s && s.cs === 1 && ukur(s.td, lebarTabel)) tetap[x] = Math.max(tetap[x] || 0, ukur(s.td, lebarTabel));
        }
    });
    // Kolom tanpa lebar berbagi sisa ruang menurut panjang isinya, mendekati autofit Word.
    var terpakai = 0, totalBobot = 0, x;
    for (x = 0; x < jumlahKolom; x++) { if (tetap[x]) terpakai += tetap[x]; else totalBobot += bobot[x]; }
    var sisa = Math.max(lebarTabel - terpakai, 360 * jumlahKolom);
    var kolom = [];
    for (x = 0; x < jumlahKolom; x++) kolom[x] = tetap[x] || Math.round(sisa * bobot[x] / totalBobot);
    var total = kolom.reduce(function (a, b) { return a + b; }, 0);
    if (total > lebarTabel) kolom = kolom.map(function (k) { return Math.floor(k * lebarTabel / total); });

    var bergaris = parseInt(el.getAttribute('border'), 10) > 0 || /solid|double|dashed|dotted/.test(g.border || '') ||
        Array.prototype.some.call(el.querySelectorAll('td,th'), function (c) { return /solid|double|dashed|dotted/.test(c.getAttribute('style') || ''); });
    var garis = function (nama) {
        return '<w:' + nama + ' w:val="' + (bergaris ? 'single' : 'nil') + '"' + (bergaris ? ' w:sz="6" w:space="0" w:color="auto"' : '') + '/>';
    };

    var xml = '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>' +
        ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(garis).join('') +
        '</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar>' +
        ['top', 'left', 'bottom', 'right'].map(function (n) { return '<w:' + n + ' w:w="30" w:type="dxa"/>'; }).join('') +
        '</w:tblCellMar></w:tblPr><w:tblGrid>' +
        kolom.map(function (k) { return '<w:gridCol w:w="' + k + '"/>'; }).join('') + '</w:tblGrid>';

    grid.forEach(function (b, y) {
        xml += '<w:tr>';
        for (var x = 0; x < jumlahKolom; ) {
            var s = b[x];
            var cs = s ? s.cs : 1;
            var w = 0;
            for (var i = x; i < x + cs && i < jumlahKolom; i++) w += kolom[i];
            var sambungan = s && s.y !== y;
            var isi = '';
            var latar = null, tegak = 'center';
            if (s) {
                var cg = gayaDari(s.td);
                latar = warna(cg['background-color'] || cg.background || s.td.getAttribute('bgcolor') || gayaDari(s.tr)['background-color']);
                tegak = { top: 'top', bottom: 'bottom' }[cg['vertical-align'] || s.td.getAttribute('valign')] || 'center';
            }
            if (s && !sambungan) {
                var dalam = new Penerjemah(Math.max(w - 60, 360), self.semuaDaftar);
                var p = gayaParagraf(s.td, gayaParagraf(s.tr, { jc: s.td.localName === 'th' ? 'center' : par.jc }));
                var blok = dalam.blok(s.td, gayaHuruf(s.td, huruf), p);
                self.tersisa += dalam.tersisa;
                isi = keXml(blok);
            }
            xml += '<w:tc><w:tcPr><w:tcW w:w="' + w + '" w:type="dxa"/>' +
                (cs > 1 ? '<w:gridSpan w:val="' + cs + '"/>' : '') +
                (s && s.rs > 1 ? '<w:vMerge' + (sambungan ? '' : ' w:val="restart"') + '/>' : '') +
                (latar ? '<w:shd w:val="clear" w:color="auto" w:fill="' + latar + '"/>' : '') +
                '<w:vAlign w:val="' + tegak + '"/></w:tcPr>' + (isi || '<w:p/>') + '</w:tc>';
            x += cs;
        }
        xml += '</w:tr>';
    });
    return [{ xml: xml + '</w:tbl>', tabel: true }];
};

/** Blok menjadi OOXML. */
function keXml(blok) {
    var xml = blok.map(function (b) { return b.xml || xmlParagraf(b); }).join('');
    // Word selalu menaruh satu baris kosong sesudah tabel di akhir sisipan.
    if (blok.length && blok[blok.length - 1].tabel) xml += '<w:p/>';
    return xml;
}

/* ---------- Definisi penomoran ---------- */

var NOMOR_AWAL = 30000;   // jauh di atas nomor yang dipakai dokumen
var NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function xmlDefinisi(def) {
    // Tanda dan hurufnya sama dengan yang dibuat Word untuk daftar HTML.
    var butir = [['\uF0B7', 'Symbol'], ['o', 'Courier New'], ['\uF0A7', 'Wingdings']];
    var xml = '<w:abstractNum w:abstractNumId="' + def.id + '"><w:multiLevelType w:val="hybridMultilevel"/>';
    for (var i = 0; i < 9; i++) {
        var t = def.tingkat[i] || { format: 'bullet', mulai: 1 };
        var bulat = t.format === 'bullet';
        xml += '<w:lvl w:ilvl="' + i + '"><w:start w:val="' + t.mulai + '"/><w:numFmt w:val="' + t.format + '"/>' +
            '<w:lvlText w:val="' + (bulat ? butir[i % 3][0] : '%' + (i + 1) + '.') + '"/><w:lvlJc w:val="left"/>' +
            '<w:pPr><w:ind w:left="' + 720 * (i + 1) + '" w:hanging="360"/></w:pPr>' +
            (bulat ? '<w:rPr><w:rFonts w:ascii="' + butir[i % 3][1] + '" w:hAnsi="' + butir[i % 3][1] + '" w:hint="default"/><w:sz w:val="20"/></w:rPr>' : '') +
            '</w:lvl>';
    }
    return xml + '</w:abstractNum>';
}

/** Menambahkan definisi daftar ke word/numbering.xml, membuat berkasnya bila dokumen belum punya. */
async function simpanDaftar(semua, daftar, peta) {
    var abstrak = semua.map(xmlDefinisi).join('');
    var nomor = semua.map(function (d) { return '<w:num w:numId="' + d.id + '"><w:abstractNumId w:val="' + d.id + '"/></w:num>'; }).join('');
    var e = peta.get('word/numbering.xml');
    if (e) {
        var xml = await teksEntri(e);
        // Skema mensyaratkan semua abstractNum berada sebelum num.
        xml = xml.replace(/<w:numbering\b([^>]*)\/>/, '<w:numbering$1></w:numbering>');
        var akhir = function (pola) { var i = xml.search(pola); return i < 0 ? xml.lastIndexOf('</w:numbering>') : i; };
        var i = akhir(/<w:num[ >]/);
        xml = xml.slice(0, i) + abstrak + xml.slice(i);
        var j = akhir(/<w:numIdMacAtCleanup/);
        isiEntri(e, xml.slice(0, j) + nomor + xml.slice(j));
        return;
    }
    var baru = function (nama, teks) {
        var x = { nama: nama, bendera: 0x800 };
        isiEntri(x, teks);
        daftar.push(x);
    };
    baru('word/numbering.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="' + NS_W + '">' + abstrak + nomor + '</w:numbering>');
    var jenis = peta.get('[Content_Types].xml');
    isiEntri(jenis, (await teksEntri(jenis)).replace('</Types>',
        '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>'));
    var rel = peta.get('word/_rels/document.xml.rels');
    isiEntri(rel, (await teksEntri(rel)).replace('</Relationships>',
        '<Relationship Id="rIdItgNomor" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>'));
}

/* ---------- Dokumen ---------- */

function angka(xml, pola, bawaan) {
    var m = pola.exec(xml);
    return m ? parseInt(m[1], 10) : bawaan;
}

/** Lebar ruang isi (twip) untuk posisi tertentu: selebar sel bila di dalam tabel, selain itu selebar halaman. */
function lebarDi(xml, posisi) {
    var sebelum = xml.slice(0, posisi);
    var sel = Math.max(sebelum.lastIndexOf('<w:tc>'), sebelum.lastIndexOf('<w:tc '));
    if (sel > sebelum.lastIndexOf('</w:tc>')) {
        var m = /<w:tcW [^>]*w:w="(\d+)"[^>]*w:type="dxa"/.exec(sebelum.slice(sel));
        if (m) return Math.max(+m[1] - 216, 720);
    }
    var lebar = angka(xml, /<w:pgSz [^>]*w:w="(\d+)"/, 11906) -
        angka(xml, /<w:pgMar [^>]*w:left="(\d+)"/, 1440) - angka(xml, /<w:pgMar [^>]*w:right="(\d+)"/, 1440);
    return Math.max(lebar, 2880);
}

function jalurSasaran(bagian, sasaran) {
    if (sasaran.charAt(0) === '/') return sasaran.slice(1);
    var ruas = bagian.split('/').slice(0, -1);
    sasaran.split('/').forEach(function (s) {
        if (s === '..') ruas.pop(); else if (s !== '.') ruas.push(s);
    });
    return ruas.join('/');
}

/**
 * Memperbaiki XML hasil isian template yang keliru, tetapi masih dimaafkan Word:
 * ganti baris yang ditaruh di dalam elemen teks, dan huruf sisa di luar elemen teks.
 * Tanpa ini pustaka pratinjau membuang teksnya, bahkan gambar di paragraf yang sama (QR tanda tangan).
 */
function rapikan(xml) {
    return xml
        .replace(/<w:t(?: [^<>]*)?>[^<]*(?:<w:br\s*\/>[^<]*)+<\/w:t>/g, function (teks) {
            return teks.replace(/<w:br\s*\/>/g, '</w:t><w:br/><w:t xml:space="preserve">');
        })
        .replace(/(<\/w:(?:r|p|pPr|hyperlink)>)[^<]*[^<\s][^<]*(?=<)/g, '$1');
}

function isiEntri(e, teks) {
    var data = enc.encode(teks);
    e.cara = 0;
    e.data = data;
    e.asli = data.length;
    e.crc = crc32(data);
}

export async function ubahSisipan(isi) {
    var daftar = bacaZip(isi);
    if (!daftar) return { isi: isi, tersisa: 0 };
    var peta = new Map(daftar.map(function (e) { return [e.nama, e]; }));
    var bagian = daftar.filter(function (e) { return /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(e.nama); });

    // Browser lama tidak bisa membuka isi ZIP; nama berkas sisipan dipakai sebagai petunjuk.
    if (typeof DecompressionStream === 'undefined') {
        return { isi: isi, tersisa: daftar.some(function (e) { return /\.(html?|xhtml|mht|mhtml|rtf)$/i.test(e.nama); }) ? 1 : 0 };
    }

    var tersisa = 0, berubah = false, semuaDaftar = [];
    for (var n = 0; n < bagian.length; n++) {
        var e = bagian[n];
        var asal = await teksEntri(e);
        var xml = rapikan(asal);
        if (xml.indexOf('<w:altChunk') < 0) {
            if (xml !== asal) { isiEntri(e, xml); berubah = true; }
            continue;
        }

        var rel = peta.get(e.nama.replace(/([^/]+)$/, '_rels/$1.rels'));
        var sasaran = {};
        if (rel) {
            var dokRel = new DOMParser().parseFromString(await teksEntri(rel), 'application/xml');
            Array.prototype.forEach.call(dokRel.getElementsByTagName('Relationship'), function (x) {
                sasaran[x.getAttribute('Id')] = jalurSasaran(e.nama, x.getAttribute('Target') || '');
            });
        }

        var pola = /<w:altChunk\b[^>]*?\br:id="([^"]+)"[^>]*?(?:\/>|>[\s\S]*?<\/w:altChunk>)/g;
        var hasil = '', dari = 0, m;
        while ((m = pola.exec(xml))) {
            var berkas = peta.get(sasaran[m[1]]);
            if (!berkas || !/\.(html?|xhtml)$/i.test(berkas.nama)) { tersisa++; continue; }
            var dok = new DOMParser().parseFromString(await teksEntri(berkas), 'text/html');   // tidak menjalankan skrip, tidak memuat apa pun
            var penerjemah = new Penerjemah(lebarDi(xml, m.index), semuaDaftar);
            var blok = penerjemah.blok(dok.body, gayaHuruf(dok.body, {}), gayaParagraf(dok.body, {}));
            tersisa += penerjemah.tersisa;
            // Sisipan kosong tetap menyisakan satu baris kosong, seperti di Word.
            var baru = keXml(blok) || '<w:p/>';
            hasil += xml.slice(dari, m.index) + baru;
            dari = pola.lastIndex;
        }
        if (!dari && xml === asal) continue;
        isiEntri(e, hasil + xml.slice(dari));
        berubah = true;
    }
    if (semuaDaftar.length) await simpanDaftar(semuaDaftar, daftar, peta);
    return { isi: berubah ? tulisZip(daftar) : isi, tersisa: tersisa };
}
