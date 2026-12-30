# component-itg-preview

Komponen Vue 2 untuk pratinjau file: DOCX, PDF, dan gambar tampil di server sendiri, termasuk di lokal.

## Kebutuhan

- Vue 2 yang tersedia sebagai `window.Vue` (dikembangkan dengan 2.7.14), dimuat sebelum skrip komponen. Vue 3 tidak didukung.
- Browser modern yang mendukung `fetch` dan `import()`. Internet Explorer tidak didukung. Tanpa `DecompressionStream` komponen tetap jalan, tetapi isian HTML pada DOCX hasil template tidak diubah dan muncul peringatan.
- Halaman dibuka lewat server (`http` atau `https`), bukan `file://`.
- Tidak perlu jQuery, Bootstrap, atau berkas CSS tambahan; gaya komponen disisipkan oleh skripnya.
- Tidak perlu koneksi internet, kecuali untuk viewer Microsoft (DOC, Excel, PowerPoint).

## Pasang di proyek

Struktur foldernya sama dengan proyek Integra, jadi cukup disalin ke root proyek:

```text
js/itg-file-preview.js
js/docx-editor/2.46.0/   docx-editor.js, docx-editor.css, harfbuzz.wasm, LISENSI.txt
js/docx-editor/itg-sisipan.js   menyiapkan DOCX hasil template sebelum ditampilkan
js/docx-editor/bangun/   sumber untuk membangun ulang pustaka (tidak perlu ikut ke server)
```

Folder `demo/` tidak perlu disalin.

Tambahkan satu baris di `views/main.html` (dan `views/main-dev.html` bila ada), sesudah `js/core3.js`:

```html
<script src="js/itg-file-preview.js?v={{BUILD_VERSION}}"></script>
```

Muat dengan tag `<script src>` seperti di atas. Lokasi folder `docx-editor/` dihitung dari alamat skrip ini, jadi isinya tidak boleh digabung ke berkas lain (concat atau bundler), dan folder `docx-editor/` harus berada di sebelahnya.

### Wajib bila proyek dirilis dengan gulp

`jsRun` memperkecil semua `.js`. Pemerkecil lama tidak mengenal `import()` dan modul ESM, sehingga file bisa rusak atau hilang dari hasil build. Kecualikan keduanya, lalu salin apa adanya (polanya sama dengan `js/v-calendar`):

```js
// di jsRun(), tambahkan ke daftar files
'!js/itg-file-preview.js',
'!js/docx-editor/**',

// di cssRun(), tambahkan ke daftar files
'!js/docx-editor/**',

// di copy(), tambahkan SESUDAH baris '!**/*.{js,css,html,php}'
'js/itg-file-preview.js',
'js/docx-editor/**/*',
'!js/docx-editor/bangun/**',
```

Pengecualian di atas wajib: diuji dengan `gulpme` pada salinan, tanpa pengecualian build gagal di `jsRun` dan file komponen tidak ikut ke hasil. Sesudah build, pastikan file komponen dan pustaka ada di folder hasil dengan ukuran yang sama.

Bila proyek memakai `build.json` dan menyalin `js/` apa adanya, cukup tambahkan `js/docx-editor/bangun/**` ke daftar `ignore` pekerjaan `copy` (belum diuji).

## Pakai

```html
<!-- objek file Integra: file_dst, file_name, type -->
<itg-file-preview :file="curFile" height="calc(100vh - 145px)"></itg-file-preview>

<!-- alamat saja -->
<itg-file-preview :src="curFile.file_dst"></itg-file-preview>

<!-- banyak file sekaligus -->
<itg-file-preview :files="listFile" height="420px"></itg-file-preview>
```

Komponen ini menggantikan seluruh blok `v-if` PDF, gambar, dan iframe Microsoft yang lama.

Komponen mendaftarkan dirinya secara global, jadi tidak perlu `components: {...}` di modul.

### Bentuk objek file

| Kunci | Bisa juga | Arti |
|---|---|---|
| `src` | `file_dst` | alamat file (wajib) |
| `name` | `file_name` | nama yang ditampilkan dan dipakai saat unduh |
| `type` | | MIME file |
| `versi` | | penanda versi file itu |

Alamat boleh relatif, `http`, `https`, `blob:`, atau `data:`; skema lain ditolak. Karakter `#` di nama file disandikan otomatis. Bila beberapa cara diisi sekaligus, urutan yang dipakai: `files`, lalu `file`, lalu `src`.

### Prop

| Prop | Bawaan | Arti |
|---|---|---|
| `file` | | satu objek file atau alamat |
| `files` | | daftar objek file atau alamat |
| `src`, `name`, `type` | | alamat, nama, dan MIME bila tidak memakai objek |
| `height` | `70vh` | tinggi area isi tiap pratinjau (teks CSS atau angka px), di luar bilah atas; untuk gambar menjadi tinggi maksimum |
| `image-width`, `image-height` | | ukuran khusus gambar; angka berarti px, bisa juga `50%` atau `40vh` |
| `versi` | | penanda versi file, misalnya `updated_at`; bila berubah, pratinjau dimuat ulang |
| `anti-cache` | `true` | menambahkan `?_v=...` pada alamat file; matikan untuk signed URL |
| `office-online` | `true` | izinkan viewer Microsoft untuk DOC, Excel, dan PowerPoint |

Ukuran gambar diatur terpisah dari `height` dan bisa di-bind:

```html
<itg-file-preview :files="listFile" :image-width="300"></itg-file-preview>
<itg-file-preview :file="curFile" :image-width="lebarGambar" :image-height="tinggiGambar"></itg-file-preview>
```

Isi salah satu saja agar sisi lainnya mengikuti proporsi. Bila keduanya diisi, gambar dimuat utuh di dalam ukuran itu tanpa terdistorsi. Lebar tidak pernah melebihi area. Begitu `image-width` atau `image-height` diisi, batas tinggi dari `height` tidak berlaku lagi untuk gambar. Dengan `:files`, ukuran yang sama dipakai untuk semua gambar; bila tiap gambar perlu ukuran sendiri, pakai satu `<itg-file-preview>` per gambar.

### Event dan method

| Event | Isi | Kapan |
|---|---|---|
| `loaded` | `{src, jenis, tidakLengkap}` | pratinjau tampil; `jenis` berisi `docx`, `pdf`, `gambar`, atau `office` |
| `error` | `{src, alasan, pesan}` | pratinjau gagal |

Dengan `:files`, kedua event dipancarkan sekali untuk tiap file.

| `alasan` | Penyebab |
|---|---|
| `kosong` | alamat tidak diisi, atau file berukuran 0 |
| `tidak-ditemukan` | alamat tidak valid, server menjawab 404 atau 410, atau yang dikirim halaman HTML atau JSON |
| `ditolak` | server menjawab 401 atau 403 |
| `server` | jawaban gagal lainnya, misalnya 500 |
| `jaringan` | file tidak bisa diambil (koneksi putus atau CORS) |
| `format` | format tidak bisa ditampilkan |
| `rusak` | isi file tidak bisa dibuka, atau DOCX belum selesai dibuka dalam 2 menit |
| `protokol` | halaman dibuka lewat `file://` |
| `pustaka` | folder `js/docx-editor/` tidak bisa dimuat |

Satu method bisa dipanggil lewat `ref`: `muatUlang()`, yang mengambil ulang semua file di komponen itu.

## Perilaku pemuatan

- File baru diambil saat kotak pratinjaunya terlihat (atau berjarak 200 px dari layar). Pratinjau di tab atau modal yang tertutup, atau jauh di bawah halaman, belum dimuat dan belum memancarkan event.
- Mengubah `src`, `name`, `type`, atau `versi` memuat ulang pratinjau. Dengan `:files`, menambah atau menghapus satu file tidak memuat ulang file lain.
- File diambil dengan cookie sesi hanya untuk alamat di domain yang sama.

## Toolbar

Bilah di atas dokumen berisi nama file dan alat berikut.

| Alat | Muncul untuk |
|---|---|
| Nomor halaman (misalnya 2 / 5) | DOCX |
| Perkecil, persen (klik untuk pas lebar), perbesar | DOCX (30–200%, per 10%) |
| Layar penuh (Esc untuk keluar) | semua format yang tampil, bila browser mengizinkan |
| Unduh | semua file yang bisa diambil |

Gambar tampil polos, tanpa bingkai dan bilah, tanpa tombol zoom. Klik gambar untuk membukanya memenuhi layar, dengan tombol unduh dan tutup; tutup juga bisa dengan Esc atau klik di mana saja. Di dalam modal Bootstrap, Esc hanya menutup gambar, modalnya tetap terbuka.

DOCX pertama kali tampil selebar kotaknya, paling besar 100%.

PDF memakai toolbar bawaan browser untuk zoom dan nomor halaman. Di layar selebar ponsel, nomor halaman, angka persen, dan info file disembunyikan.

## Format

| Format | Cara tampil |
|---|---|
| DOCX | `@docx-editor.dev/core` 2.46.0, hanya baca |
| PDF, JPG, PNG, GIF, WEBP, BMP, SVG | penampil bawaan browser |
| DOC, XLS, XLSX, PPT, PPTX | viewer Microsoft, hanya bila situsnya beralamat publik; selain itu tombol unduh |

Jenis file dikenali berurutan dari: ekstensi `name`, ekstensi alamat, nama di header `Content-Disposition`, MIME `type`, MIME jawaban server, lalu isi file.

- Browser tanpa penampil PDF bawaan (umumnya Chrome di Android) menampilkan pesan dan tombol unduh.
- PDF dimuat di dalam `iframe`. Server yang mengirim `X-Frame-Options: DENY` untuk file itu membuat browser memblokirnya.
- Viewer Microsoft mengambil sendiri file dari server Anda tanpa sesi login, jadi file harus bisa diunduh tanpa login. Alamat `localhost`, IP privat, nama host tanpa titik, serta `.test` dan `.local` tidak dikirim ke viewer.
- Format lain (misalnya TXT, ODT, atau ZIP) hanya menampilkan pesan dan tombol unduh.

## File yang dibuat ulang

Alamat file diberi tambahan `?_v=...` (dipakai untuk pratinjau, tombol Unduh, dan viewer Microsoft), sehingga salinan lama di cache tidak terpakai. Tanpa `versi`, nilainya waktu file dimuat.

Komponen tidak bisa tahu bahwa isi file di server berubah. Bila file dibuat ulang dengan nama yang sama sementara komponennya masih ada di halaman (termasuk di modal Bootstrap yang hanya disembunyikan lalu dibuka lagi), pilih salah satu:

```html
<!-- versi berubah, pratinjau memuat ulang sendiri -->
<itg-file-preview :src="curFile.file_dst" :versi="curFile.updated_at"></itg-file-preview>

<!-- atau dipanggil setelah proses generate selesai -->
<itg-file-preview ref="preview" :src="curFile.file_dst"></itg-file-preview>
```

```js
this.$refs.preview.muatUlang();
```

Untuk `:files`, tiap objek boleh punya kunci `versi` sendiri.

Untuk signed URL, pasang `:anti-cache="false"`, karena tambahan `?_v=` bisa membuat tanda tangannya ditolak.

## Yang perlu diketahui

- **Isian HTML pada DOCX hasil template (`altChunk`) diubah dulu menjadi isi Word** oleh `js/docx-editor/itg-sisipan.js`, di browser, tanpa mengubah berkas aslinya. Yang didukung: paragraf, judul, daftar `ul`/`ol`, tabel (termasuk `colspan`, `rowspan`, tabel bersarang), huruf tebal, miring, garis bawah, coret, warna, ukuran, font, perataan, dan indentasi. Gambar di dalam HTML, sisipan RTF atau dokumen lain, serta browser tanpa `DecompressionStream` tidak didukung; untuk itu muncul peringatan kuning dan event `loaded` membawa `tidakLengkap: true`. Tata letak meniru Word, tetapi tidak dijamin sama persis.
- Modul yang sama juga merapikan XML keliru hasil template (ganti baris di dalam elemen teks, huruf sisa di luar elemen teks) yang membuat teks atau gambar QR tanda tangan hilang di pratinjau.
- Bila `itg-sisipan.js` diubah, naikkan angka `?v=` pada `URL_SISIPAN` di `itg-file-preview.js`.
- Tautan di dalam dokumen tidak bisa diklik.
- Dokumen ratusan halaman: tampil cepat, tetapi setiap kali zoom browser bisa berhenti beberapa detik.
- Pakai `:office-online="false"` untuk dokumen rahasia: viewer Microsoft mengunduh file dari server Anda.
- File harus bisa diambil lewat `fetch`. Alamat di domain lain butuh izin CORS.
- Pustaka penampil DOCX sekitar 7 MB, dimuat hanya saat DOCX pertama tampil. Aktifkan gzip di server produksi: `.htaccess` proyek biasanya hanya memampatkan `application/javascript`, padahal Apache baru mengirim `.js` sebagai `text/javascript`, jadi tambahkan tipe itu.
- Dokumen dengan tracked changes ditampilkan sebagai hasil akhirnya, tanpa tanda revisi dan komentar.
- Dokumen yang mencampur halaman tegak dan lanskap bisa perlu digeser ke samping di layar sempit.
- Pembagian halaman tidak selalu sama persis dengan Microsoft Word.
- Lisensi: penampil DOCX memakai `@docx-editor.dev/core` (Apache-2.0); paket ikutannya MIT, Apache-2.0, dan Zlib. Tabel kecil dari standar ECMA-376 memakai pemberitahuan hak cipta Ecma. Rinciannya di `js/docx-editor/2.46.0/LISENSI.txt`. Paket `@docx-editor.dev/pro` berbayar dan tidak dipakai.
- Teks DOCX diukur dengan font yang terpasang di komputer pembaca. Di perangkat tanpa font dokumennya (umumnya ponsel dan Linux), pembagian baris dan halaman bisa bergeser.
- Server harus mengirim `harfbuzz.wasm` sebagai `application/wasm` (bawaan Apache); hanya dipakai untuk dokumen dengan font tertanam.

## Status pengujian

- Diuji di halaman uji lokal dengan browser berbasis Chromium.
- Pengubah isian HTML: pada 161 dokumen, 158 sama jumlah halamannya dengan Microsoft Word dan 3 lebih pendek 1–2 halaman.
- Belum diuji: aplikasi asli dengan login, Firefox, Safari, dan perangkat ponsel fisik.

## Membangun ulang pustaka

Hanya perlu bila versi `@docx-editor.dev/core` diganti. Ubah versinya di `js/docx-editor/bangun/package.json`, lalu jalankan di folder `js/docx-editor/bangun/`:

```powershell
npm install
npm run bangun
```

Hasilnya masuk ke `js/docx-editor/<versi>/`, termasuk `LISENSI.txt`. Sesudah itu ubah `VERSI_PUSTAKA` di `itg-file-preview.js`, periksa lisensi paket yang ikut (hanya lisensi permisif), dan uji ulang dengan dokumen Anda. Hapus folder `node_modules` sebelum menyalin proyek.

## Lisensi

Kode komponen berlisensi MIT, lihat [LICENSE](LICENSE). Berkas pihak ketiga tetap memakai lisensinya sendiri: penampil DOCX di `js/docx-editor/` (Apache-2.0 beserta paket ikutannya, rinciannya di `js/docx-editor/2.46.0/LISENSI.txt`) dan `demo/vue.min.js` (Vue, MIT).

## Demo

File di `demo/contoh/` adalah berkas dummy (Lorem Ipsum) dan berkas yang sengaja kosong atau rusak untuk menguji pesan gagal.

Buka `http://localhost/component-itg-preview/demo/index.html` (Laragon). Jangan dibuka dengan klik dua kali (`file://`): browser melarang halaman semacam itu membaca file, sehingga semua pratinjau gagal.
