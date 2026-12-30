/**
 * <itg-file-preview> — pratinjau file untuk Vue 2.
 *
 * Satu file    : <itg-file-preview :src="curFile.file_dst"></itg-file-preview>
 * Objek file   : <itg-file-preview :file="curFile"></itg-file-preview>
 * Banyak file  : <itg-file-preview :files="listFile"></itg-file-preview>
 *
 * Objek file memakai kunci file_dst/file_name/type (atau src/name/type), ditambah versi bila ada.
 * File yang dibuat ulang: isi versi (misalnya updated_at) atau panggil muatUlang() lewat ref.
 * Berkas ini diletakkan di js/, pustakanya (@docx-editor.dev/core, Apache-2.0) di js/docx-editor/2.46.0/.
 */
(function (Vue) {
    'use strict';

    var VERSI_PUSTAKA = '2.46.0';
    var BASIS = new URL('.', document.currentScript.src).href;
    var URL_PUSTAKA = BASIS + 'docx-editor/' + VERSI_PUSTAKA + '/';
    // Naikkan angkanya setiap kali itg-sisipan.js diubah agar browser tidak memakai salinan lama.
    var URL_SISIPAN = BASIS + 'docx-editor/itg-sisipan.js?v=1';
    var BATAS_EDITOR = 120000;
    var janjiPustaka = null;

    var JENIS = {
        pdf: 'pdf',
        jpg: 'gambar', jpeg: 'gambar', png: 'gambar', gif: 'gambar', webp: 'gambar', bmp: 'gambar', svg: 'gambar',
        docx: 'docx',
        doc: 'office', xls: 'office', xlsx: 'office', ppt: 'office', pptx: 'office'
    };
    var MIME = {
        'application/pdf': 'pdf',
        'image/jpeg': 'jpg',
        'image/jpg': 'jpg',
        'image/png': 'png',
        'image/gif': 'gif',
        'image/webp': 'webp',
        'image/bmp': 'bmp',
        'image/svg+xml': 'svg',
        'application/msword': 'doc',
        'application/vnd.ms-excel': 'xls',
        'application/vnd.ms-powerpoint': 'ppt',
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document': 'docx',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': 'xlsx',
        'application/vnd.openxmlformats-officedocument.presentationml.presentation': 'pptx'
    };

    var TAMPILAN = {
        docx: ['Dokumen Word', '#2b579a'], doc: ['Dokumen Word', '#2b579a'],
        xlsx: ['Lembar Excel', '#1e7b4f'], xls: ['Lembar Excel', '#1e7b4f'],
        pptx: ['Presentasi PowerPoint', '#c2571f'], ppt: ['Presentasi PowerPoint', '#c2571f'],
        pdf: ['Dokumen PDF', '#c0392b']
    };

    /** Angka polos (300 atau '300') menjadi px; satuan lain (%, vh, rem) dipakai apa adanya. */
    function ukuranCss(nilai) {
        if (nilai === '' || nilai === null || nilai === undefined) return '';
        return isNaN(nilai) ? String(nilai) : nilai + 'px';
    }

    function ukuranTeks(byte) {
        if (!byte) return '';
        if (byte < 1024) return byte + ' B';
        if (byte < 1048576) return Math.round(byte / 1024) + ' KB';
        return (byte / 1048576).toFixed(1).replace('.', ',') + ' MB';
    }

    function ekstensiDari(nama) {
        var bersih = String(nama || '').split('?')[0];
        var cocok = /\.([a-z0-9]{2,5})$/i.exec(bersih);
        var ext = cocok ? cocok[1].toLowerCase() : '';
        return JENIS[ext] ? ext : '';
    }

    function namaDari(alamat) {
        var bagian = String(alamat || '').split('?')[0].split('/').pop();
        try {
            return decodeURIComponent(bagian);
        } catch (e) {
            return bagian;
        }
    }

    /**
     * Nama file dari server boleh mengandung "#" atau "%" apa adanya, jadi keduanya disandikan dulu.
     * Skema selain http, https, blob, dan data ditolak agar tombol Unduh tidak bisa menjalankan skrip.
     */
    function alamatLengkap(src) {
        if (!src) return '';
        var aman = /^(blob|data):/i.test(src) ? src
            : String(src).replace(/%(?![0-9a-f]{2})/gi, '%25').replace(/#/g, '%23');
        try {
            var u = new URL(aman, document.baseURI);
            return /^(https?|blob|data):$/.test(u.protocol) ? u.href : '';
        } catch (e) {
            return '';
        }
    }

    /**
     * Menempelkan penanda versi agar browser, proxy, dan viewer Microsoft tidak memakai salinan lama.
     * Alamat blob dan data dibiarkan karena isinya melekat pada alamatnya.
     */
    function denganVersi(alamat, versi) {
        if (!/^https?:/i.test(alamat) || versi === '') return alamat;
        return alamat + (alamat.indexOf('?') > -1 ? '&' : '?') + '_v=' + encodeURIComponent(versi);
    }

    function namaDariHeader(header) {
        var cocok = /filename\*?=(?:UTF-8'')?"?([^";]+)"?/i.exec(header || '');
        return cocok ? namaDari(cocok[1]) : '';
    }

    function bacaTeks(blob) {
        return new Promise(function (resolve) {
            var pembaca = new FileReader();
            pembaca.onload = function () { resolve(String(pembaca.result)); };
            pembaca.onerror = function () { resolve(''); };
            pembaca.readAsText(blob, 'iso-8859-1');
        });
    }

    /**
     * DOCX, XLSX, dan PPTX sama-sama arsip ZIP. Daftar isi ZIP ada di ujung berkas dan tidak dimampatkan,
     * sehingga nama foldernya cukup untuk membedakan ketiganya.
     */
    function ekstensiDariZip(blob) {
        return bacaTeks(blob.slice(Math.max(0, blob.size - 65536))).then(function (isi) {
            return isi.indexOf('word/document') > -1 ? 'docx'
                : isi.indexOf('xl/workbook') > -1 ? 'xlsx'
                    : isi.indexOf('ppt/presentation') > -1 ? 'pptx' : '';
        });
    }

    /** Menebak ekstensi dari isi berkas, untuk file tanpa nama dan tanpa MIME yang jelas. */
    function ekstensiDariIsi(blob) {
        return new Promise(function (resolve) {
            var pembaca = new FileReader();
            pembaca.onload = function () {
                var b = new Uint8Array(pembaca.result);
                var awal = String.fromCharCode.apply(null, b);
                if (awal.indexOf('%PDF') === 0) return resolve('pdf');
                if (b[0] === 0x89 && awal.substr(1, 3) === 'PNG') return resolve('png');
                if (b[0] === 0xFF && b[1] === 0xD8) return resolve('jpg');
                if (awal.indexOf('GIF8') === 0) return resolve('gif');
                if (awal.indexOf('PK') === 0) return ekstensiDariZip(blob).then(resolve);
                resolve('');
            };
            pembaca.onerror = function () { resolve(''); };
            pembaca.readAsArrayBuffer(blob.slice(0, 8));
        });
    }

    function bacaIsi(blob) {
        return new Promise(function (resolve, reject) {
            var pembaca = new FileReader();
            pembaca.onload = function () { resolve(new Uint8Array(pembaca.result)); };
            pembaca.onerror = function () { reject(pembaca.error); };
            pembaca.readAsArrayBuffer(blob);
        });
    }

    /** Viewer Microsoft hanya bisa membaca file dari alamat publik, jadi alamat lokal dan intranet ditolak. */
    function bisaViewerMicrosoft(alamat) {
        var u = new URL(alamat);
        var h = u.hostname;
        var lokal = h === 'localhost' || h.indexOf('.') === -1 || /\.(test|local|localhost)$/i.test(h) ||
            /^(127\.|10\.|192\.168\.|169\.254\.|172\.(1[6-9]|2\d|3[01])\.)/.test(h) || h === '[::1]';
        return navigator.onLine && /^https?:$/.test(u.protocol) && !lokal;
    }

    /** Pustaka sekitar 6 MB hanya dimuat sekali, saat DOCX pertama tampil. */
    function muatPustaka() {
        if (!janjiPustaka) {
            var css = document.createElement('link');
            var gayaSiap = new Promise(function (resolve, reject) {
                css.onload = resolve;
                css.onerror = function () { reject(new Error('docx-editor.css tidak bisa dimuat')); };
            });
            css.rel = 'stylesheet';
            css.href = URL_PUSTAKA + 'docx-editor.css';
            document.head.appendChild(css);
            janjiPustaka = Promise.all([import(URL_PUSTAKA + 'docx-editor.js'), import(URL_SISIPAN), gayaSiap]).then(function (hasil) {
                return { buatEditor: hasil[0].createDocxEditor, ubahSisipan: hasil[1].ubahSisipan };
            }).catch(function (e) {
                janjiPustaka = null;
                document.head.removeChild(css);
                throw e;
            });
        }
        return janjiPustaka;
    }

    var gaya = document.createElement('style');
    gaya.textContent = [
        '.itg-fp__item{border:1px solid #e3e7ee;border-radius:12px;background:#fff;margin-bottom:1rem;overflow:hidden;box-shadow:0 1px 2px rgba(31,38,51,.05),0 8px 24px -16px rgba(31,38,51,.25);color:#1f2633;text-align:left}',
        '.itg-fp__item:last-child{margin-bottom:0}',
        '.itg-fp__kepala{display:flex;flex-wrap:wrap;align-items:center;padding:5px 8px 5px 10px;border-bottom:1px solid #e3e7ee;background:#fff;min-height:42px}',
        '.itg-fp__ikon{position:relative;flex:none;width:22px;height:26px;margin-right:9px;border-radius:4px;background:var(--fp-warna);color:#fff;display:flex;align-items:flex-end;justify-content:center;padding-bottom:4px;font-size:7px;font-weight:700;line-height:1;text-transform:uppercase}',
        '.itg-fp__ikon:after{content:"";position:absolute;top:0;right:0;border-style:solid;border-width:0 7px 7px 0;border-color:transparent #fff rgba(255,255,255,.45) transparent;border-bottom-left-radius:2px}',
        '.itg-fp__judul{flex:1 1 140px;min-width:0;display:flex;align-items:baseline;line-height:1.3}',
        '.itg-fp__nama,.itg-fp__info{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}',
        '.itg-fp__nama{flex:0 0 auto;max-width:100%;font-weight:600;font-size:13px}',
        '.itg-fp__info{flex:0 1000 auto;font-size:12px;color:#6b7385;margin-left:10px}',
        '.itg-fp__alat{flex:none;display:flex;align-items:center;margin-left:auto;padding-left:8px}',
        '.itg-fp__grup{display:flex;align-items:center}',
        '.itg-fp__grup+.itg-fp__grup{margin-left:6px;padding-left:6px;border-left:1px solid #e3e7ee}',
        '.itg-fp__hal{font-size:12px;color:#6b7385;white-space:nowrap;padding:0 4px;font-variant-numeric:tabular-nums}',
        '.itg-fp .itg-fp__tombol{display:inline-flex;align-items:center;justify-content:center;width:30px;height:30px;padding:0;margin:0;border:0;border-radius:7px;background:transparent;color:#465067;cursor:pointer;text-decoration:none;transition:background-color .15s,color .15s}',
        '.itg-fp .itg-fp__tombol:hover{background:#eef1f5;color:var(--fp-warna)}',
        '.itg-fp .itg-fp__tombol:focus-visible{outline:2px solid var(--fp-warna);outline-offset:-2px}',
        '.itg-fp .itg-fp__tombol:disabled{opacity:.35;cursor:default;background:transparent;color:#465067}',
        '.itg-fp .itg-fp__persen{width:auto;min-width:46px;padding:0 4px;font-size:12px;font-weight:600;font-variant-numeric:tabular-nums}',
        '.itg-fp__tombol svg{width:17px;height:17px}',
        '.itg-fp__item:fullscreen{display:flex;flex-direction:column;margin:0;border:0;border-radius:0}',
        '.itg-fp__item:fullscreen .itg-fp__badan{flex:1;height:auto!important}',
        '.itg-fp__badan{position:relative;overflow:auto;background:#eef1f5;scrollbar-width:thin;scrollbar-color:#c3cad6 transparent}',
        '.itg-fp__badan--docx{overflow:hidden}',
        '.itg-fp__peringatan{margin:0;padding:7px 12px;font-size:12px;line-height:1.4;background:#fff4d6;color:#6b4a00;border-bottom:1px solid #f0dca0}',
        '.itg-fp__badan iframe{display:block;width:100%;height:100%;border:0;background:#fff}',
        '.itg-fp__item.itg-fp__item--gambar{border:0;border-radius:0;background:none;box-shadow:none}',
        '.itg-fp__item--gambar .itg-fp__badan{overflow:visible;background:none}',
        '.itg-fp__gambar{display:block;max-width:100%;height:auto;margin:0 auto;object-fit:contain;cursor:zoom-in}',
        '.itg-fp__gambar:focus:not(:focus-visible){outline:0}',
        '.itg-fp__lihat{position:fixed;top:0;right:0;bottom:0;left:0;z-index:2000;display:flex;align-items:center;justify-content:center;padding:56px 16px 16px;background:rgba(14,16,20,.94);cursor:zoom-out}',
        '.itg-fp__lihat img{width:100%;height:100%;object-fit:contain}',
        '.itg-fp__lihat-alat{position:absolute;top:10px;right:12px;display:flex}',
        '.itg-fp__lihat-alat>*{display:inline-flex;align-items:center;justify-content:center;width:38px;height:38px;margin-left:8px;padding:0;border:0;border-radius:50%;background:rgba(255,255,255,.12);color:#fff;cursor:pointer}',
        '.itg-fp__lihat-alat>*:hover{background:rgba(255,255,255,.24);color:#fff}',
        '.itg-fp__lihat-alat svg{width:19px;height:19px}',
        // Kotak ini yang menggulir; elemen di dalamnya diberi lebar dan tinggi oleh pustaka, jadi cukup ditengahkan.
        '.itg-fp__docx{height:100%;overflow:auto;scrollbar-width:thin;scrollbar-color:#c3cad6 transparent}',
        '.itg-fp__docx .docx-paginated-surface{margin:16px auto}',
        '.itg-fp__docx .docx-paginated-surface .docx-page{box-shadow:0 1px 3px rgba(31,38,51,.14),0 6px 20px -8px rgba(31,38,51,.22)}',
        '.itg-fp__pesan{position:absolute;top:0;right:0;bottom:0;left:0;display:flex;flex-direction:column;align-items:center;justify-content:center;text-align:center;padding:1rem;color:#6b7385;background:#eef1f5}',
        '.itg-fp__pesan p{margin:0;max-width:36ch}',
        '.itg-fp__pesan svg{width:40px;height:40px;margin-bottom:12px;color:#9aa4b5}',
        '.itg-fp__putar{width:28px;height:28px;margin-bottom:12px;border-radius:50%;border:3px solid #d5dbe5;border-top-color:var(--fp-warna);animation:itg-fp-putar .8s linear infinite}',
        '@keyframes itg-fp-putar{to{transform:rotate(360deg)}}',
        '@media (prefers-reduced-motion:reduce){.itg-fp__putar{animation-duration:2.4s}}',
        '@media (max-width:576px){.itg-fp__info,.itg-fp__persen,.itg-fp__grup--hal{display:none!important}.itg-fp__grup--hal+.itg-fp__grup{margin:0;padding:0;border:0}.itg-fp .itg-fp__tombol{width:28px}}',
        '.itg-fp__kosong{padding:2rem 1rem;border:1px dashed #d5dbe5;border-radius:12px;color:#6b7385;text-align:center}'
    ].join('');
    document.head.appendChild(gaya);

    var Item = {
        props: {
            src: { type: String, default: '' },
            name: { type: String, default: '' },
            type: { type: String, default: '' },
            versi: { type: [String, Number], default: '' },
            height: { type: [String, Number], default: '70vh' },
            // Ukuran khusus gambar; angka dibaca sebagai px.
            imageWidth: { type: [String, Number], default: '' },
            imageHeight: { type: [String, Number], default: '' },
            officeOnline: { type: Boolean, default: true },
            // Matikan untuk alamat bertanda tangan (signed URL) yang menolak parameter tambahan.
            antiCache: { type: Boolean, default: true }
        },
        data: function () {
            return { status: 'menunggu', jenis: '', pesan: '', alasan: '', alamatTampil: '', namaServer: '', ext: '', ukuran: 0,
                cap: '', tidakLengkap: false, zoom: 0, halaman: 1, jumlahHalaman: 0, penuh: false, bisaPenuh: !!document.fullscreenEnabled };
        },
        computed: {
            alamat: function () {
                var alamat = alamatLengkap(this.src);
                if (!this.antiCache) return alamat;
                // Tanpa versi dari aplikasi, waktu muat dipakai sehingga setiap pratinjau mengambil file terbaru.
                return denganVersi(alamat, this.versi !== '' ? this.versi : this.cap);
            },
            bisaZoom: function () {
                return this.status === 'siap' && this.zoom > 0 && this.jenis === 'docx';
            },
            polos: function () {
                return this.status === 'siap' && this.jenis === 'gambar';
            },
            tinggiArea: function () {
                return ukuranCss(this.height);
            },
            gayaGambar: function () {
                var lebar = ukuranCss(this.imageWidth);
                var tinggi = ukuranCss(this.imageHeight);
                if (!lebar && !tinggi) return { maxHeight: ukuranCss(this.height) };
                return { width: lebar || 'auto', height: tinggi || 'auto', maxHeight: 'none' };
            },
            bisaUnduh: function () {
                return !!this.alamat && ['tidak-ditemukan', 'ditolak', 'kosong', 'server', 'protokol'].indexOf(this.alasan) === -1;
            },
            judul: function () {
                return this.name || this.namaServer || namaDari(this.src) || 'Dokumen';
            },
            extTampil: function () {
                return this.ext || ekstensiDari(this.name) || ekstensiDari(this.src) || MIME[this.type.toLowerCase()] || '';
            },
            warna: function () {
                if (TAMPILAN[this.extTampil]) return TAMPILAN[this.extTampil][1];
                return JENIS[this.extTampil] === 'gambar' ? '#6c4fb3' : '#64748b';
            },
            info: function () {
                var jenis = TAMPILAN[this.extTampil] ? TAMPILAN[this.extTampil][0]
                    : (JENIS[this.extTampil] === 'gambar' ? 'Gambar' : 'Berkas');
                var ukuran = ukuranTeks(this.ukuran);
                return ukuran ? jenis + ', ' + ukuran : jenis;
            },
            kunci: function () {
                return [this.src, this.name, this.type, this.versi].join('|');
            }
        },
        watch: {
            kunci: function () {
                this.muatUlang();
            }
        },
        mounted: function () {
            var self = this;
            this.urutan = this.urutan || 0;
            this.saatPenuh = function () { self.penuh = document.fullscreenElement === self.$el; };
            document.addEventListener('fullscreenchange', this.saatPenuh);
            this.amati();
        },
        // Halaman yang disimpan <keep-alive> tidak dihancurkan, jadi tampilan penuhnya ditutup di sini.
        deactivated: function () {
            this.tutupGambar();
        },
        beforeDestroy: function () {
            document.removeEventListener('fullscreenchange', this.saatPenuh);
            this.reset();
        },
        methods: {
            /** Menunggu kotak preview terlihat, supaya file di modal tertutup atau di bawah layar belum dimuat. */
            amati: function () {
                var self = this;
                if (!this.src) {
                    this.gagal('Belum ada file untuk ditampilkan.', 'kosong');
                    return;
                }
                // Browser melarang halaman file:// membaca berkas lain, jadi preview hanya jalan lewat server.
                if (window.location.protocol === 'file:') {
                    this.gagal('Halaman ini dibuka lewat file://. Buka lewat server, misalnya http://localhost/.', 'protokol');
                    return;
                }
                if (!this.alamat) {
                    this.gagal('Alamat file tidak valid.', 'tidak-ditemukan');
                    return;
                }
                if (!window.IntersectionObserver) {
                    this.muat();
                    return;
                }
                this.pengamat = new IntersectionObserver(function (daftar) {
                    if (daftar.some(function (d) { return d.isIntersecting; })) {
                        self.pengamat.disconnect();
                        self.muat();
                    }
                }, { rootMargin: '200px' });
                this.pengamat.observe(this.$el);
            },
            /** Mengambil ulang file dari server, dipakai saat file dibuat ulang dengan nama yang sama. */
            muatUlang: function () {
                var self = this;
                this.reset();
                var urutan = this.urutan;
                this.$nextTick(function () {
                    if (urutan === self.urutan) self.amati();
                });
            },
            reset: function () {
                this.urutan++;
                if (this.pengamat) this.pengamat.disconnect();
                if (this.pembatal) this.pembatal.abort();
                clearTimeout(this.batasWaktu);
                clearTimeout(this.jedaUkur);
                this.jedaUkur = null;
                this.hancurkanEditor();
                if (this.urlBlob) {
                    URL.revokeObjectURL(this.urlBlob);
                    this.urlBlob = null;
                }
                this.status = 'menunggu';
                this.jenis = '';
                this.pesan = '';
                this.alasan = '';
                this.alamatTampil = '';
                this.namaServer = '';
                this.ext = '';
                this.ukuran = 0;
                this.cap = '';
                this.tidakLengkap = false;
                this.zoom = 0;
                this.tutupGambar();
                this.halaman = 1;
                this.jumlahHalaman = 0;
                if (this.$refs.badan) this.$refs.badan.scrollTop = 0;
            },
            /** Tombol minus dan plus: naik turun per kelipatan 10 persen. */
            ubahZoom: function (arah) {
                var baru = arah > 0 ? Math.floor(this.zoom / 10) * 10 + 10 : Math.ceil(this.zoom / 10) * 10 - 10;
                this.aturZoom(Math.max(30, Math.min(200, baru)));
            },
            aturZoom: function (persen) {
                this.pas = false;
                this.pakaiZoom(persen);
            },
            pakaiZoom: function (persen) {
                if (!this.editor) return;
                this.editor.setZoom(persen / 100);
                this.zoom = persen;
                this.$nextTick(this.cekHalaman);
            },
            /** Klik pada angka persen mengembalikan ukuran pas lebar kotak. */
            pasLebar: function () {
                this.pas = true;
                this.hitungPas();
            },
            /**
             * Halaman mengecil bila kotaknya lebih sempit daripada kertas, tidak pernah diperbesar.
             * Dihitung di sini karena mode pas-lebar bawaan pustaka mengukur elemen yang lebarnya ia tetapkan sendiri.
             */
            hitungPas: function () {
                if (!this.editor) return;
                var lebar = Math.max.apply(null, this.editor.getPageGeometry().map(function (h) { return h.box.width; }));
                var ruang = this.$refs.docx.clientWidth - 16;
                if (!(lebar > 0) || ruang <= 0) return;
                var persen = Math.max(30, Math.min(100, Math.floor(ruang / lebar * 100)));
                if (persen !== this.zoom || Math.round(this.editor.getZoom() * 100) !== persen) this.pakaiZoom(persen);
            },
            /** Halaman aktif adalah halaman yang melewati garis tengah kotak pratinjau. */
            cekHalaman: function () {
                if (this.status !== 'siap' || this.jenis !== 'docx' || !this.editor) return;
                this.jumlahHalaman = this.editor.getTotalPages();
                var kotak = this.$refs.docx.getBoundingClientRect();
                var tengah = kotak.top + kotak.height / 2;
                var halaman = this.$refs.docx.querySelectorAll('.docx-page');
                var aktif = 1;
                for (var i = 0; i < halaman.length; i++) {
                    if (halaman[i].getBoundingClientRect().top <= tengah) {
                        aktif = Number(halaman[i].getAttribute('data-page-index')) + 1;
                    }
                }
                this.halaman = aktif;
            },
            layarPenuh: function () {
                if (this.penuh) {
                    document.exitFullscreen();
                } else {
                    this.$el.requestFullscreen().catch(function (e) {
                        if (window.console) console.warn(e);
                    });
                }
            },
            /**
             * Gambar memenuhi layar. Elemennya ditaruh di body supaya tidak terpotong oleh modal atau kotak induk.
             */
            bukaGambar: function () {
                if (this.lapisan) return;
                var self = this;
                var asal = document.activeElement;
                var lapisan = document.createElement('div');
                lapisan.className = 'itg-fp__lihat';
                lapisan.setAttribute('role', 'dialog');
                lapisan.setAttribute('aria-label', this.judul);
                lapisan.innerHTML = '<div class="itg-fp__lihat-alat">' +
                    '<a title="Unduh" aria-label="Unduh" target="_blank" rel="noopener"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 3v12M7 10l5 5 5-5M4 20h16"/></svg></a>' +
                    '<button type="button" title="Tutup" aria-label="Tutup"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M6 6l12 12M18 6L6 18"/></svg></button>' +
                    '</div><img alt="">';
                var unduh = lapisan.querySelector('a');
                unduh.href = this.alamat;
                unduh.download = this.judul;
                unduh.onclick = function (e) { e.stopPropagation(); };
                var gambar = lapisan.querySelector('img');
                gambar.src = this.alamatTampil;
                gambar.alt = this.judul;
                // Dipasang di window tahap capture agar Esc tidak ikut menutup modal di belakangnya.
                var tombol = function (e) {
                    // Tab berputar di antara Unduh dan Tutup, tidak lari ke halaman di belakang.
                    if (e.key === 'Tab') {
                        e.preventDefault();
                        (document.activeElement === unduh ? lapisan.querySelector('button') : unduh).focus();
                        return;
                    }
                    if (e.key !== 'Escape' && e.key !== 'Esc') return;
                    e.stopPropagation();
                    e.preventDefault();
                    self.tutupGambar();
                };
                lapisan.onclick = function () { self.tutupGambar(); };
                lapisan.addEventListener('wheel', function (e) { e.preventDefault(); }, { passive: false });
                window.addEventListener('keydown', tombol, true);
                // Di dalam modal Bootstrap elemennya harus menjadi anak modal; bila di body, modal merebut fokusnya.
                (this.$el.closest('.modal') || document.body).appendChild(lapisan);
                this.lapisan = { el: lapisan, tombol: tombol, asal: asal };
                lapisan.querySelector('button').focus();
            },
            tutupGambar: function () {
                var l = this.lapisan;
                if (!l) return;
                this.lapisan = null;
                window.removeEventListener('keydown', l.tombol, true);
                if (l.el.parentNode) l.el.parentNode.removeChild(l.el);
                if (l.asal && l.asal.focus) l.asal.focus();
            },
            hancurkanEditor: function () {
                if (this.pengubah) {
                    this.pengubah.disconnect();
                    this.pengubah = null;
                }
                if (this.pengukur) {
                    this.pengukur.disconnect();
                    this.pengukur = null;
                }
                if (this.editor) {
                    try { this.editor.destroy(); } catch (e) { /* editor belum selesai dibuat */ }
                    this.editor = null;
                }
                if (this.$refs.docx) this.$refs.docx.innerHTML = '';
            },
            gagal: function (pesan, alasan) {
                this.status = 'gagal';
                this.pesan = pesan;
                this.alasan = alasan;
                this.$emit('error', { src: this.src, alasan: alasan, pesan: pesan });
            },
            selesai: function () {
                this.status = 'siap';
                this.$emit('loaded', { src: this.src, jenis: this.jenis, tidakLengkap: this.tidakLengkap });
            },
            muat: function () {
                var self = this;
                var urutan = this.urutan;
                var basi = function () { return urutan !== self.urutan; };
                this.status = 'memuat';
                this.cap = Date.now();
                this.pembatal = window.AbortController ? new AbortController() : null;

                fetch(this.alamat, {
                    credentials: 'same-origin',
                    cache: 'no-cache',
                    signal: this.pembatal ? this.pembatal.signal : undefined
                }).then(function (jawab) {
                    if (basi()) return;
                    if (jawab.status === 404 || jawab.status === 410) {
                        return self.gagal('File tidak ditemukan di server.', 'tidak-ditemukan');
                    }
                    if (jawab.status === 401 || jawab.status === 403) {
                        return self.gagal('Anda tidak punya akses ke file ini. Coba masuk ulang.', 'ditolak');
                    }
                    if (!jawab.ok) {
                        return self.gagal('Server gagal mengirim file (kode ' + jawab.status + ').', 'server');
                    }
                    var mime = (jawab.headers.get('Content-Type') || '').split(';')[0].trim().toLowerCase();
                    // File hilang sering dijawab halaman aplikasi atau JSON berstatus 200, tetapi skrip PHP
                    // juga bisa mengirim file asli dengan Content-Type text/html. Isinya yang menentukan.
                    var meragukan = mime === 'text/html' || mime === 'application/json';
                    var disposisi = jawab.headers.get('Content-Disposition');
                    self.namaServer = namaDariHeader(disposisi);
                    var extNama = ekstensiDari(self.name) || ekstensiDari(self.src) || ekstensiDari(self.namaServer) ||
                        MIME[self.type.toLowerCase()] || MIME[mime] || '';

                    // Format yang tidak dirender di sini tidak perlu diunduh penuh.
                    if (JENIS[extNama] === 'office' && !meragukan) {
                        var kosong = jawab.headers.get('Content-Length') === '0';
                        self.ukuran = Number(jawab.headers.get('Content-Length')) || 0;
                        if (self.pembatal) self.pembatal.abort();
                        if (kosong) return self.gagal('File kosong.', 'kosong');
                        return self.tampilkan(extNama, null, urutan);
                    }
                    var lampiran = /^\s*attachment/i.test(disposisi || '');
                    return jawab.blob().then(function (blob) {
                        if (basi()) return;
                        if (!blob.size) {
                            return self.gagal('File kosong.', 'kosong');
                        }
                        if (!meragukan) self.ukuran = blob.size;
                        return ekstensiDariIsi(blob).then(function (extIsi) {
                            if (basi()) return;
                            if (meragukan && !extIsi) {
                                return self.gagal('File tidak ditemukan atau sesi Anda sudah berakhir.', 'tidak-ditemukan');
                            }
                            // Alamat asli dipakai untuk PDF agar penampilnya menunjukkan nama file yang benar.
                            self.pdfLangsung = mime === 'application/pdf' && !lampiran;
                            self.ukuran = blob.size;
                            return self.tampilkan(extNama || extIsi, blob, urutan);
                        });
                    });
                }).catch(function (e) {
                    if (basi()) return;
                    if (window.console) console.error(e);
                    self.gagal('File tidak bisa diambil. Periksa koneksi atau alamat file.', 'jaringan');
                });
            },
            tampilkan: function (ext, blob, urutan) {
                this.ext = ext;
                this.jenis = JENIS[ext] || 'lain';
                var self = this;
                if (this.jenis === 'pdf') {
                    return bacaTeks(blob.slice(0, 1024)).then(function (awal) {
                        if (urutan !== self.urutan) return;
                        if (awal.indexOf('%PDF') === -1) {
                            return self.gagal('PDF tidak bisa dibuka. File mungkin rusak.', 'rusak');
                        }
                        if (navigator.pdfViewerEnabled === false) {
                            return self.gagal('Browser ini tidak bisa menampilkan PDF. Silakan unduh file.', 'format');
                        }
                        if (!self.pdfLangsung) {
                            self.urlBlob = URL.createObjectURL(new Blob([blob], { type: 'application/pdf' }));
                        }
                        self.alamatTampil = self.urlBlob || self.alamat;
                        self.selesai();
                    });
                } else if (this.jenis === 'gambar') {
                    this.urlBlob = URL.createObjectURL(ext === 'svg' ? new Blob([blob], { type: 'image/svg+xml' }) : blob);
                    this.alamatTampil = this.urlBlob;
                    this.selesai();
                } else if (this.jenis === 'docx') {
                    return this.tampilkanDocx(blob, urutan);
                } else if (this.jenis === 'office' && this.officeOnline && bisaViewerMicrosoft(this.alamat)) {
                    this.alamatTampil = 'https://view.officeapps.live.com/op/embed.aspx?src=' + encodeURIComponent(this.alamat);
                    this.selesai();
                } else {
                    this.gagal('Pratinjau tidak tersedia untuk format ' + (ext ? '.' + ext : 'file ini') +
                        '. Silakan unduh file.', 'format');
                }
            },
            tampilkanDocx: function (blob, urutan) {
                var self = this;
                var basi = function () { return urutan !== self.urutan; };
                var rusak = function (e) {
                    if (basi() || self.status !== 'memuat') return;
                    clearTimeout(self.batasWaktu);
                    if (window.console) console.error(e);
                    self.hancurkanEditor();
                    self.gagal('Dokumen tidak bisa dibuka. File mungkin rusak atau bukan DOCX.', 'rusak');
                };
                // Berkas DOCX adalah arsip ZIP, selalu diawali "PK".
                return bacaTeks(blob.slice(0, 2)).then(function (awal) {
                    if (awal !== 'PK') throw new Error('Bukan berkas DOCX');
                    return muatPustaka().catch(function (e) {
                        if (window.console) console.error(e);
                        if (!basi()) self.gagal('Penampil DOCX tidak bisa dimuat. Periksa folder js/docx-editor.', 'pustaka');
                        return null;
                    });
                }).then(function (pustaka) {
                    if (!pustaka || basi()) return;
                    return bacaIsi(blob).then(function (isi) {
                        if (basi()) return;
                        // Isi sisipan HTML diubah menjadi isi Word dulu, karena pustaka tidak membacanya.
                        return pustaka.ubahSisipan(isi).catch(function (e) {
                            if (window.console) console.error(e);
                            return { isi: isi, tersisa: 1 };
                        }).then(function (hasil) {
                            if (basi()) return;
                            self.tidakLengkap = hasil.tersisa > 0;
                            self.pasangEditor(pustaka.buatEditor, hasil.isi, urutan, rusak);
                        });
                    });
                }).catch(rusak);
            },
            pasangEditor: function (buatEditor, isi, urutan, rusak) {
                var self = this;
                var basi = function () { return urutan !== self.urutan; };
                var wadah = document.createElement('div');
                wadah.className = 'docx-paginated-surface';
                this.$refs.docx.innerHTML = '';
                this.$refs.docx.appendChild(wadah);
                var editor = buatEditor({
                    container: wadah,
                    document: isi,
                    mode: 'view',
                    // Memakai font yang terpasang di komputer pembaca.
                    fonts: []
                });
                this.editor = editor;
                editor.on('error', function (e) { rusak(e); });
                var mulai = Date.now();
                (function tunggu() {
                    if (basi()) return;
                    var keadaan = editor.snapshot();
                    if (keadaan.parseError) return rusak(new Error(keadaan.parseError));
                    if (keadaan.isOpening || keadaan.isLoading || !editor.getTotalPages()) {
                        if (Date.now() - mulai > BATAS_EDITOR) return rusak(new Error('Waktu muat habis'));
                        self.batasWaktu = setTimeout(tunggu, 100);
                        return;
                    }
                    self.selesai();
                    self.pas = true;
                    self.hitungPas();
                    // Halaman masih disusun setelah dokumen tampil dan pustaka tidak memberi tahu kapan selesai,
                    // jadi jumlah halaman dan ukuran dibaca ulang setiap kali isi atau kotaknya berubah.
                    var segarkan = function () {
                        if (self.jedaUkur) return;
                        self.jedaUkur = setTimeout(function () {
                            self.jedaUkur = null;
                            if (basi()) return;
                            if (self.pas) self.hitungPas();
                            self.cekHalaman();
                        }, 150);
                    };
                    self.pengubah = new MutationObserver(segarkan);
                    self.pengubah.observe(wadah, { childList: true, subtree: true });
                    if (window.ResizeObserver) {
                        self.pengukur = new ResizeObserver(segarkan);
                        self.pengukur.observe(self.$refs.docx);
                    }
                    segarkan();
                })();
            }
        },
        template:
            '<div class="itg-fp__item" :class="{ \'itg-fp__item--gambar\': polos }" :style="{ \'--fp-warna\': warna }">' +
            '  <div v-if="!polos" class="itg-fp__kepala">' +
            '    <span class="itg-fp__ikon" aria-hidden="true">{{ extTampil.slice(0, 4) }}</span>' +
            '    <span class="itg-fp__judul">' +
            '      <span class="itg-fp__nama" :title="judul">{{ judul }}</span>' +
            '      <span class="itg-fp__info">{{ info }}</span>' +
            '    </span>' +
            '    <div class="itg-fp__alat">' +
            '      <div v-if="status === \'siap\' && jumlahHalaman" class="itg-fp__grup itg-fp__grup--hal">' +
            '        <span class="itg-fp__hal" title="Halaman">{{ halaman }} / {{ jumlahHalaman }}</span>' +
            '      </div>' +
            '      <div v-if="bisaZoom" class="itg-fp__grup">' +
            '        <button type="button" class="itg-fp__tombol" title="Perkecil" aria-label="Perkecil" :disabled="zoom <= 30" @click="ubahZoom(-1)"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M5 12h14"/></svg></button>' +
            '        <button type="button" class="itg-fp__tombol itg-fp__persen" title="Pas lebar" @click="pasLebar">{{ zoom }}%</button>' +
            '        <button type="button" class="itg-fp__tombol" title="Perbesar" aria-label="Perbesar" :disabled="zoom >= 200" @click="ubahZoom(1)"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 5v14M5 12h14"/></svg></button>' +
            '      </div>' +
            '      <div class="itg-fp__grup">' +
            '        <button v-if="bisaPenuh && status === \'siap\'" type="button" class="itg-fp__tombol" :title="penuh ? \'Keluar layar penuh\' : \'Layar penuh\'" :aria-label="penuh ? \'Keluar layar penuh\' : \'Layar penuh\'" @click="layarPenuh">' +
            '          <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path :d="penuh ? \'M9 4v5H4M15 4v5h5M9 20v-5H4M15 20v-5h5\' : \'M4 9V4h5M20 9V4h-5M4 15v5h5M20 15v5h-5\'"/></svg>' +
            '        </button>' +
            '        <a v-if="bisaUnduh" class="itg-fp__tombol itg-fp__unduh" :href="alamat" :download="judul" target="_blank" rel="noopener" title="Unduh" :aria-label="\'Unduh \' + judul"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 3v12M7 10l5 5 5-5M4 20h16"/></svg></a>' +
            '      </div>' +
            '    </div>' +
            '  </div>' +
            '  <p v-if="tidakLengkap && status === \'siap\'" class="itg-fp__peringatan" role="alert">Sebagian isi dokumen ini tidak bisa ditampilkan di pratinjau. Unduh berkas dan buka di Microsoft Word untuk melihat isi lengkapnya.</p>' +
            '  <div ref="badan" class="itg-fp__badan" :class="{ \'itg-fp__badan--docx\': jenis === \'docx\' }" :style="{ height: polos ? null : tinggiArea }">' +
            '    <div v-show="jenis === \'docx\'" ref="docx" class="itg-fp__docx" @scroll.passive="cekHalaman"></div>' +
            '    <iframe v-if="status === \'siap\' && (jenis === \'pdf\' || jenis === \'office\')" :src="alamatTampil" :title="judul"></iframe>' +
            '    <img v-if="status === \'siap\' && jenis === \'gambar\'" class="itg-fp__gambar" :style="gayaGambar" tabindex="0" role="button" title="Klik untuk memperbesar" @click="bukaGambar" @keydown.enter="bukaGambar" @keydown.space.prevent="bukaGambar" :src="alamatTampil" :alt="judul" @error="gagal(\'Gambar tidak bisa dibuka. File mungkin rusak.\', \'rusak\')">' +
            '    <div v-if="status !== \'siap\'" class="itg-fp__pesan" role="status">' +
            '      <svg v-if="status === \'gagal\'" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M14 3H6a1 1 0 0 0-1 1v16a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1V8z"/><path d="M14 3v5h5M12 11v4M12 18h.01"/></svg>' +
            '      <span v-else class="itg-fp__putar" aria-hidden="true"></span>' +
            '      <p v-if="status === \'gagal\'">{{ pesan }}</p>' +
            '      <p v-else>Memuat pratinjau…</p>' +
            '    </div>' +
            '  </div>' +
            '</div>'
    };

    Vue.component('itg-file-preview', {
        components: { 'itg-file-preview-item': Item },
        props: {
            src: { type: String, default: '' },
            name: { type: String, default: '' },
            type: { type: String, default: '' },
            file: { type: [Object, String], default: null },
            files: { type: Array, default: null },
            versi: { type: [String, Number], default: '' },
            height: { type: [String, Number], default: '70vh' },
            // Ukuran khusus gambar; angka dibaca sebagai px.
            imageWidth: { type: [String, Number], default: '' },
            imageHeight: { type: [String, Number], default: '' },
            officeOnline: { type: Boolean, default: true },
            // Matikan untuk alamat bertanda tangan (signed URL) yang menolak parameter tambahan.
            antiCache: { type: Boolean, default: true }
        },
        computed: {
            daftar: function () {
                var sumber = this.files || [this.file || { src: this.src, name: this.name, type: this.type }];
                var dipakai = {};
                return sumber.map(function (f) {
                    if (typeof f === 'string') f = { src: f };
                    f = f || {};
                    var src = f.src || f.file_dst || '';
                    // Kunci mengikuti alamat, bukan posisi, agar menambah atau menghapus file tidak memuat ulang yang lain.
                    dipakai[src] = (dipakai[src] || 0) + 1;
                    return {
                        kunci: src + '#' + dipakai[src],
                        src: src,
                        name: f.name || f.file_name || '',
                        type: f.type || '',
                        versi: f.versi || this.versi
                    };
                }, this);
            }
        },
        methods: {
            muatUlang: function () {
                this.$children.forEach(function (item) { item.muatUlang(); });
            }
        },
        template:
            '<div class="itg-fp">' +
            '  <itg-file-preview-item v-for="f in daftar" :key="f.kunci"' +
            '    :src="f.src" :name="f.name" :type="f.type" :versi="f.versi" :anti-cache="antiCache" :height="height" :image-width="imageWidth" :image-height="imageHeight" :office-online="officeOnline"' +
            '    @loaded="$emit(\'loaded\', $event)" @error="$emit(\'error\', $event)"></itg-file-preview-item>' +
            '  <div v-if="!daftar.length" class="itg-fp__kosong">Belum ada file untuk ditampilkan.</div>' +
            '</div>'
    });
})(window.Vue);
