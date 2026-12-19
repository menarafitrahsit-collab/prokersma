# Program Kerja Sekolah

Aplikasi web untuk mengelola program kerja, laporan kegiatan, evaluasi, RAB, dan keuangan sekolah.
Data disimpan di Google Sheets, backend berjalan di Google Apps Script, tampilan dapat dipublikasikan lewat GitHub Pages.

## Struktur
```
apps-script/   Code.gs, WebApp.gs, Index.html, appsscript.json  (backend, tempel/push ke Apps Script)
docs/          index.html + config.js                            (tampilan untuk GitHub Pages)
```

## 1. Siapkan backend (Apps Script)
1. Buka Google Sheets milik sekolah, lalu Ekstensi > Apps Script.
2. Salin isi `Code.gs`, `WebApp.gs`, dan `Index.html` dari folder `apps-script/`.
3. Jalankan menu **Web App** di Sheets: Siapkan Struktur Sheet, lalu Buat Akun Awal.
4. Deploy > Deployment baru > jenis **Aplikasi web**. Jalankan sebagai: Saya. Akses: Siapa saja.
5. Salin URL yang berakhiran `/exec`.

Setiap kali kode `.gs` diubah: Deploy > Kelola deployment > Edit > **Versi baru**.

## 2. Publikasikan tampilan di GitHub Pages
1. Edit `docs/config.js`, isi `window.API_URL` dengan URL `/exec` tadi.
2. Buat repositori di GitHub, lalu unggah proyek ini:
```
git init
git add .
git commit -m "Versi awal"
git branch -M main
git remote add origin https://github.com/USERNAME/program-kerja-sekolah.git
git push -u origin main
```
3. Di GitHub: Settings > Pages > Source: **Deploy from a branch**, Branch: `main`, folder `/docs`, lalu Save.
4. Alamat situs: `https://USERNAME.github.io/program-kerja-sekolah/`

## Opsional: sinkron dengan clasp
```
npm i -g @google/clasp
clasp login
cp .clasp.json.example .clasp.json   # isi scriptId
clasp push
```

## Catatan keamanan
- Data sekolah tidak ada di repositori. Hanya kode dan logo.
- URL `/exec` pada `config.js` bersifat publik. Akses data dilindungi login email dan PIN (PIN di-hash, ada pembatasan percobaan gagal).
- Jangan menaruh kata sandi, token, atau ID folder pribadi di repositori.
