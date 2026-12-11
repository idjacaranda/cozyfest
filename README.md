# CozyKos Creative Fest 2027

Landing page dan formulir pendaftaran CozyKos Creative Fest 2027. Halaman ini situs statis yang di-deploy ke Cloudflare Workers (static assets). Setiap push ke branch `main` otomatis memicu deploy ulang.

## Isi repo

| Path | Fungsi |
| --- | --- |
| `public/index.html` | Seluruh halaman: tampilan depan, kategori, halaman per kategori, dan form |
| `public/_headers` | Header keamanan dasar untuk Cloudflare |
| `wrangler.jsonc` | Konfigurasi Cloudflare, menyajikan folder `public/` |
| `apps-script/Code.gs` | Script Google Apps Script penerima form (dipasang di Google Sheets, tidak ikut di-deploy ke Cloudflare) |

## Pengaturan yang sering diubah

Semua ada di blok `CONFIG` di bagian bawah `public/index.html`:

- `endpoint`: URL Web App Apps Script (berakhiran `/exec`). Kalau kosong, form berjalan dalam mode demo dan data tidak disimpan.
- `whatsapp`: nomor admin, contoh `6281234567890`.
- `instagram`: username akun event tanpa `@`.
- `docs`: link guidebook per kategori, T&C, fact sheet, asset kit, form pre-screening, dan form final submission.
- Tanggal buka, tutup registrasi, tutup submission, dan pengumuman.

Ubah file, commit, lalu push ke `main`. Cloudflare men-deploy versi baru dalam satu sampai dua menit.

## Menyambungkan ke Cloudflare (sekali saja)

1. Buka dashboard Cloudflare, masuk ke **Workers & Pages**, pilih **Create application**, lalu pilih **GitHub**.
2. Kalau diminta, izinkan dan pasang aplikasi Cloudflare di akun GitHub, dengan akses ke repo ini.
3. Pilih repo ini. Biarkan **Build command** kosong. **Deploy command** tetap `npx wrangler deploy`.
4. Klik **Save and Deploy**. Situs tayang di `cozykos-creative-fest.<subdomain-akun>.workers.dev`.
5. Untuk domain sendiri (misalnya `lomba.cozykos.id`), buka Worker tersebut, tab **Domains**, lalu tambahkan custom domain. Domain `cozykos.id` perlu dikelola DNS-nya di Cloudflare.

## Menyambungkan form ke Google Sheets

Ikuti petunjuk di bagian atas `apps-script/Code.gs`. Setelah Web App di-deploy, tempel URL `/exec` ke `CONFIG.endpoint`, lalu push.
