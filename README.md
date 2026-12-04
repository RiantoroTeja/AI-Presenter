# AI Presenter (Android)

Aplikasi Android tempat Claude membawakan slide PPTX/PDF dengan suara dan menjawab pertanyaan audiens lewat mikrofon.

- **Claude** dipanggil langsung lewat Claude API memakai API key Anthropic milikmu (diisi di menu Pengaturan, tersimpan hanya di HP).
- **Suara** memakai text-to-speech bawaan Android.
- **Mikrofon** memakai speech recognition bawaan Android.
- **Slide PPTX** dirender berwarna seperti aslinya oleh `www/pptx-render.js`. PDF juga didukung.

---

## Cara 1: Build APK otomatis di GitHub (tanpa install apa pun)

1. **Buat akun GitHub** di github.com (gratis), lalu login.
2. **Buat repository baru**: klik **New** → beri nama, misalnya `ai-presenter` → pilih **Private** → **Create repository**.
3. **Upload isi folder ini**: di halaman repo, klik **uploading an existing file**, lalu tarik (drag) **semua isi** folder `ai-presenter-android` ke sana, termasuk folder `.github`. Klik **Commit changes**.
   - Kalau folder `.github` tidak ikut terupload (beberapa komputer menyembunyikan folder berawalan titik): klik **Add file → Create new file**, ketik nama `.github/workflows/build-apk.yml`, lalu salin isi file tersebut dari folder ini.
4. **Tunggu build selesai**: buka tab **Actions**. Workflow **Build APK** akan berjalan otomatis (sekitar 5–10 menit). Kalau tidak jalan sendiri, pilih **Build APK** → **Run workflow**.
5. **Unduh APK**: klik hasil build yang bertanda centang hijau → di bagian **Artifacts**, unduh **AI-Presenter-apk** (file zip). Ekstrak, di dalamnya ada `AI-Presenter.apk`.
6. **Install di HP Android**: kirim file APK ke HP (WhatsApp, Google Drive, atau kabel USB) → buka file → izinkan **Install aplikasi tidak dikenal** bila diminta → **Install**.

> Jika build gagal (tanda silang merah), buka langkah yang merah, salin pesan error-nya, dan kirim ke Claude untuk diperbaiki.

## Cara 2: Build sendiri di komputer (Android Studio)

Butuh: Node.js 20+, Android Studio (dengan Android SDK), dan Java 21 (sudah ikut Android Studio terbaru).

```bash
npm install
npm run vendor
npx cap add android
node scripts/patch-android.js
npx @capacitor/assets generate --android --iconBackgroundColor '#C8371E'   # opsional, ikon aplikasi
npx cap sync android
npx cap open android      # lalu di Android Studio: Build → Build APK(s)
```

Atau langsung dari terminal: `cd android && ./gradlew assembleDebug` → APK ada di `android/app/build/outputs/apk/debug/app-debug.apk`.

Setiap kali mengubah file di `www/`, jalankan ulang `npx cap sync android` sebelum build.

---

## Pertama kali membuka aplikasi

1. Aplikasi langsung membuka **Pengaturan**.
2. Buat API key di **console.anthropic.com → API Keys**, salin, lalu tempel di kolom **API key Anthropic**.
3. Pilih model: **Sonnet 5.5** (disarankan), **Haiku 5.5** (lebih cepat dan hemat), atau **Opus 5.5** (paling cerdas).
4. Tekan **Tes koneksi**. Kalau berhasil, tekan **Simpan**.

Pemakaian Claude API ditagih terpisah dari langganan claude.ai (bayar sesuai pemakaian di console Anthropic).

## Memakai aplikasi

1. **Deck**: ketuk kotak upload, pilih file `.pptx` atau `.pdf`. Untuk tampilan 100% persis, pilih PPTX dan PDF-nya sekaligus.
2. **Pengaturan presenter**: bahasa, suara (daftar suara Android di HP), kecepatan, panjang narasi, audiens, nama host, dan materi FAQ.
3. **Siapkan naskah**: Claude menulis naskah tiap slide. Periksa dan edit sebelum tampil.
4. **Mulai presentasi**: tekan tombol putar. Claude membacakan naskah dan slide pindah otomatis (bisa dimatikan lewat **Auto**).
5. **Tanya jawab**: tekan **Tanya**, audiens bicara, lalu Claude menjawab dengan suara. Moderator juga bisa mengetik pertanyaan.

Tombol **Kembali** di Android menutup panel atau keluar dari mode panggung. Layar dijaga tetap menyala selama di mode panggung.

## Tips

- Sambungkan HP ke proyektor/TV (kabel HDMI, Miracast, atau Chromecast) dan ke speaker supaya audiens bisa melihat dan mendengar.
- Mic HP paling bagus kalau penanya bicara dekat HP, atau moderator mengulang/mengetik pertanyaan.
- Kalau suara Bahasa Indonesia tidak tersedia, pasang lewat **Setelan Android → Bahasa & input → Output text-to-speech** (Google Speech Services).
- Speech recognition Android biasanya berhenti otomatis setelah penanya diam sebentar, lalu Claude langsung menjawab.

## Keamanan API key

- Key disimpan di penyimpanan aplikasi pada HP ini saja dan dikirim langsung ke `api.anthropic.com`.
- Jangan membagikan HP atau APK yang sudah berisi key kamu. Kalau key bocor, hapus key tersebut di console Anthropic lalu buat yang baru.
- Untuk dipakai banyak orang, sebaiknya gunakan server perantara supaya key tidak berada di perangkat pengguna.

## Struktur proyek

```
www/index.html            Aplikasi (tampilan + logika, JavaScript biasa)
www/pptx-render.js        Renderer PPTX → HTML/SVG
scripts/vendor.js         Menyalin JSZip, pdf.js, html2canvas, capacitor.js ke www/vendor
scripts/patch-android.js  Menambah izin mikrofon & <queries> TTS/speech ke AndroidManifest
assets/logo.png           Logo untuk ikon aplikasi
.github/workflows/build-apk.yml   Build APK otomatis di GitHub Actions
capacitor.config.json     ID & nama aplikasi (com.aipresenter.app, "AI Presenter")
```

APK hasil build adalah **debug build**, cocok untuk dipasang langsung (sideload) dan uji coba. Untuk Google Play diperlukan build rilis yang ditandatangani.
