# pptx-neuron

Skill Claude untuk membuat presentasi PowerPoint (.pptx) dengan **desain resmi Neuron** yang konsisten, mengikuti deck resmi "Sosialisasi Pembuatan Laporan Evaluasi RL 1" (Desember 2026): huruf Lato (ditanam ke berkas), palet biru, logo "neuron · make it easy" di kanan atas, garis merah pendek di bawah judul, pola titik + logo "3.0 Start to Lead" di kiri bawah, sampul biru bergelombang, dan penutup "THANK YOU". Judul slide isi berupa kalimat kesimpulan.

Desain resmi sudah tertanam di skill (token warna, skala huruf, tata letak, aset resmi di `assets/resmi/`, huruf di `assets/fonts/`); skill tidak membutuhkan file template eksternal apa pun. Dokumen Word memakai skill terpisah `docx-neuron`.

## Jenis slide

| | Jenis | Kapan dipakai |
|---|---|---|
| 1 | Sampul | Halaman pertama: jenis dokumen, judul, penyusun, klasifikasi |
| 2 | Agenda | Daftar bahasan; bisa diulang dengan butir aktif disorot |
| 3 | Isi poin | Kesimpulan + 3–5 alasan, panel "Inti" opsional |
| 4 | Dua kolom | Perbandingan (sekarang vs usulan, opsi A vs B) |
| 5 | Tabel | Data atau atribut yang dibandingkan |
| 6 | Grafik | Kolom, batang, garis, donat, tumpuk 100%, kolom + target (grafik asli PowerPoint, bisa diedit) |
| 7 | Gambar + keterangan | Tangkapan layar, foto, diagram |
| 8 | Angka penting | 1–4 angka besar beserta artinya, dengan ikon opsional |
| 9 | Penutup | "THANK YOU" di latar biru bergelombang (langkah berikutnya & kontak ditulis sebagai slide isi sebelumnya) |

Seperti deck resmi, tidak ada slide pembatas bab: `section()` hanya mengelompokkan slide di panel PowerPoint.

Ditambah visualisasi (semuanya bentuk asli PowerPoint, bisa diedit):

| Kelompok | Jenis |
|---|---|
| Diagram proses | alur langkah, pita fase, siklus, linimasa tonggak, jadwal fase (Gantt ringkas), struktur organisasi |
| Infografis | angka besar + ikon, sebelum/sesudah, matriks prioritas 2×2, piramida konsep, corong data |
| Diagram teknis | arsitektur konteks & kontainer (notasi C4), alur data |

Aturannya satu: hanya satu hal yang disorot biru tua per slide — yang disebut di judul — sisanya biru muda dan pucat. Merah hanya untuk garis pendek di bawah judul. Contoh lengkap semua jenis: `node scripts/example.js`.

## Prasyarat (preinstalled)

**Yang wajib hanya satu: Node.js 18 atau lebih baru.** Pustaka pembuat .pptx (`pptxgenjs`) sudah dibundel di dalam skill (`scripts/vendor/`), jadi tidak perlu `npm install`.

| Komponen | Status | Fungsi | Pasang |
|---|---|---|---|
| Node.js 18+ | **wajib** | menjalankan skrip pembuat presentasi | `bash scripts/setup.sh` |
| pustaka `pptxgenjs` | sudah bawaan skill | membuat file .pptx | tidak perlu dipasang |
| Python 3 | opsional (biasanya sudah ada) | membaca isi presentasi (`read_pptx.py`) | bawaan macOS / `setup.sh --full` |
| Python `defusedxml`, `lxml` | opsional | validasi dan edit presentasi yang sudah ada | `bash scripts/setup.sh --full` |
| Python `python-pptx`, `Pillow` | opsional | baca lengkap dan grid gambar slide | `bash scripts/setup.sh --full` |
| LibreOffice | opsional | pratinjau visual (.pptx ke PDF) | `bash scripts/setup.sh --full` |
| Poppler | opsional | PDF ke gambar per slide | `bash scripts/setup.sh --full` |

Tanpa komponen opsional, presentasi baru tetap terbuat dengan desain yang sama; yang hilang hanya pratinjau visual dan alat edit presentasi lama.

### Pemasangan untuk karyawan (satu perintah)

macOS, buka Terminal lalu jalankan:

```bash
bash ~/.claude/skills/pptx-neuron/scripts/setup.sh
```

- Jika Node.js sudah ada, skrip hanya melapor siap pakai.
- Jika belum ada dan Homebrew tersedia, Node.js dipasang otomatis.
- Jika Homebrew tidak ada, skrip menampilkan tautan pemasang Node.js LTS (https://nodejs.org, klik-klik biasa) lalu jalankan skrip lagi.
- Tambahkan `--full` untuk pratinjau visual dan alat edit (LibreOffice, Poppler, modul Python `defusedxml`, `lxml`, `python-pptx`, `Pillow`; sekitar 750 MB).

Windows: pasang Node.js dengan `winget install OpenJS.NodeJS.LTS` (skrip `setup.sh` ditulis untuk macOS dan belum diuji di Windows). Di lingkungan sandbox Claude/Cowork, Node.js biasanya sudah tersedia.

Cek kapan saja:

```bash
bash ~/.claude/skills/pptx-neuron/scripts/check_prereqs.sh
```

## Instalasi skill

Folder master: `~/Documents/Neuron/ai-agent/pptx-neuron` (repo git lokal; belum ada repo GitHub). Salin ke Claude dengan:

```bash
bash ~/Documents/Neuron/ai-agent/pptx-neuron/scripts/sync.sh
```

Skrip menyalin skill ke `~/.claude/skills/pptx-neuron` (tanpa `.git`, `tests/`, dan `.DS_Store`). Skill terdeteksi di sesi Claude berikutnya. Letakkan di luar folder `synced/` karena isi `synced/` dikelola aplikasi.

**Satu sumber kebenaran:** edit hanya di folder master, uji (`bash tests/uji.sh`), commit, lalu jalankan `sync.sh` lagi. Jangan mengedit salinan di `~/.claude/skills` langsung, agar keduanya tidak menyimpang.

## Isi folder

```
pptx-neuron/
├── README.md               ← berkas ini
├── SKILL.md                ← instruksi dan aturan desain untuk Claude
├── LICENSE.txt
├── THIRD_PARTY_NOTICES.txt ← lisensi pustaka open-source yang dibundel
├── assets/resmi/           ← aset resmi dari deck acuan: logo neuron (855x162), logo 3.0, latar sampul & isi, pola titik, pesawat kertas
├── assets/fonts/           ← huruf Lato 2.015 biasa & tebal (SIL OFL 1.1, OFL.txt), ditanam ke setiap deck
├── assets/icons/lucide.json ← subset ikon Lucide (lisensi ISC)
├── scripts/
│   ├── neuron_theme.js     ← modul desain Neuron (createDeck: cover, agenda, bullets, ..., closing)
│   ├── example.js          ← contoh presentasi lengkap: semua jenis slide + semua visualisasi (titik awal presentasi baru)
│   ├── neuron_visuals.js   ← diagram proses, infografis, diagram teknis (dipakai neuron_theme.js)
│   ├── neuron_icons.js     ← ikon garis Lucide sebagai bentuk asli PowerPoint
│   ├── read_pptx.py        ← baca isi presentasi tanpa modul Python tambahan
│   ├── render.sh           ← pratinjau: .pptx -> PDF -> JPEG per slide (memakai Lato dari assets/fonts)
│   ├── setup.sh            ← pemasang satu perintah (Node.js; --full untuk pratinjau & alat edit)
│   ├── check_prereqs.sh    ← pengecek prasyarat
│   ├── sync.sh             ← salin master ke ~/.claude/skills/pptx-neuron
│   ├── vendor/pptxgenjs.bundle.cjs ← pustaka pptxgenjs dibundel (lisensi: THIRD_PARTY_NOTICES.txt)
│   └── office/, add_slide.py, clean.py, slide_text.py, thumbnail.py  ← alat bawaan skill pptx (edit & validasi)
└── tests/                  ← uji.sh (menyeluruh), tepi.js (input tepi & regresi), ikon.js (ikon)
```

## Pemakaian singkat

Minta Claude: "buat presentasi Neuron tentang ..." atau "buat slide dengan pptx-neuron untuk ...". Untuk jenis presentasi lain (proposal, laporan, pelatihan) yang berubah hanya label jenis di sampul dan isi. Logo tema tahunan "3.0" bisa dimatikan dengan `createDeck({ tema30: false })`. Aturan desain lengkap dan contoh kode ada di `SKILL.md`.

## Tips agar optimal

- Selalu buat presentasi baru lewat `neuron_theme.js`; jangan menulis gaya dari nol.
- Coba dulu: `node scripts/example.js` menghasilkan `contoh-neuron.pptx` berisi semua jenis slide dan visualisasi.
- Periksa visual setelah membuat presentasi: `bash scripts/render.sh file.pptx render/`.
- Tulis judul slide sebagai kesimpulan ("Selisih stok turun 83%"), bukan topik ("Selisih stok").
- Satu pesan per slide, maksimal 5 poin; penjelasan panjang masuk catatan pembicara.
- Teks **tebal** ditulis `**seperti ini**`. Sumber data selalu dicantumkan di slide.
- Jangan ubah logo, warna, atau ukuran huruf per presentasi; ubah di `neuron_theme.js` (di master), lalu `sync.sh`, agar semua presentasi berikutnya ikut konsisten.
