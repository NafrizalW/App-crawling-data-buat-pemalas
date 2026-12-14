# App crawling data buat pemalas
Biar gacor PTIK

📖 Panduan Penggunaan (Step-by-Step)
Aplikasi ini dibagi menjadi 5 Tab yang mengikuti alur kerja pengumpulan data dari web:

1️⃣ Tab 1 — Cek Etika & robots.txt
Masukkan domain atau URL situs target (contoh: https://en.wikipedia.org/).

Klik Cek robots.txt untuk melihat aturan crawling situs.

Pastikan poin pada Checklist Etika terpenuhi (data bersifat publik, bukan data pribadi/sensitif, dan memberi jeda antar permintaan).

2️⃣ Tab 2 — Scraping Tabel (IMPORTHTML Style)
Cocok untuk halaman statis yang memiliki tabel HTML seperti Wikipedia:

Masukkan URL halaman (contoh: https://id.wikipedia.org/wiki/Daftar_provinsi_di_Indonesia).

Klik Cari Semua Tabel di URL.

Pilih indeks tabel yang diinginkan, cek pratinjaunya, lalu klik Gunakan Tabel Ini untuk Dibersihkan ➡️.
3️⃣ Tab 3 — Scraping Elemen (XPath, CSS Selector, & JSON)
Cocok untuk mengambil data terstruktur dari katalog, daftar artikel, atau API publik:

Mode Preset: Pilih Books to Scrape atau Quotes to Scrape, atur jumlah halaman (misal 5 halaman untuk 100 buku), lalu klik Mulai Crawling Data 🚀.

Mode Custom Selector (XPath / CSS):

Pilih sintaks XPath atau CSS.

Masukkan URL Target (gunakan {} pada bagian nomor halaman jika ingin crawling multi-halaman, contoh: https://quotes.toscrape.com/page/{}/).

Atur Jumlah Kolom Custom (1–10 kolom), lalu isi Nama Kolom, Selektor, dan Atribut CSS (jika ingin mengambil isi atribut seperti href, title, atau src).

Klik Mulai Crawling Data 🚀.

Mode JSON Endpoint: Masukkan URL JSON publik untuk langsung mengubahnya menjadi tabel.

4️⃣ Tab 4 — Pembersihan Data, Kamus Data & Export
Semua data dari Tab 2, Tab 3, atau Tab 5 akan bermuara di sini:

Pilih kolom yang ingin dipertahankan dan buang baris pengganggu (seperti baris total atau catatan kaki) menggunakan filter kata kunci.

Gunakan tombol Hapus Baris Duplikat dan Hapus Baris Kosong agar dataset bersih.

Periksa indikator Validasi Syarat Tugas Mandiri (minimal 100 baris & 4 kolom) serta tabel Kamus Data yang dibuat otomatis.

Klik 📊 Download Excel Rapi (.XLSX) - 3 Sheet Lengkap (atau 📥 Download CSV Excel Indonesia (.CSV)) untuk mengunduh hasil akhir.

5️⃣ Tab 5 — Lowongan Pekerjaan (Multi-Sumber)
Gunakan tab ini untuk mengumpulkan dan menstandarisasi data lowongan kerja menjadi kolom seragam (Posisi, Perusahaan, Wilayah, Sistem_Kerja, Info_Gaji, Sumber_Platform):

Opsi A: Crawl halaman/direktori lowongan publik memakai XPath atau CSS Selector.

Opsi B: Tempelkan salinan teks postingan lowongan (pisahkan antar postingan dengan 1 baris kosong) untuk diparsing otomatis.

Opsi C: Impor file dataset lowongan (.csv, .xlsx, atau .json) untuk dinormalisasi.

📂 Struktur Output Excel (.xlsx)
Setiap file Excel yang diunduh dari Tab 4 otomatis berisi 3 sheet terstruktur:

Data_Bersih: Dataset utama yang sudah dirapikan, diformat angkanya, diberi filter, dan siap diunggah ke Google Sheets atau Google Looker Studio.

Kamus_Data: Dokumentasi nama kolom, tipe data, contoh nilai, sumber URL, dan waktu pengambilan.

P1_Etika: Catatan kepatuhan etika pengumpulan data untuk setiap sumber.

⚠️ Catatan Etika Penggunaan
Gunakan aplikasi ini secara bertanggung jawab hanya untuk mengambil data publik guna keperluan pembelajaran dan analisis data. Hindari melakukan scraping pada halaman yang memerlukan login, melewati paywall, atau mengumpulkan informasi pribadi tanpa izin.
