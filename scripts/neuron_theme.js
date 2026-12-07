// Desain presentasi Neuron (PowerPoint 16:9) — mengikuti template resmi Neuron (acuan: deck "Sosialisasi Pembuatan
// Laporan Evaluasi RL 1", 2026-12): huruf Lato, palet biru, logo "neuron · make it easy" kanan atas, garis merah pendek di
// bawah judul, pola titik + logo 3.0 kiri bawah, sampul & penutup biru bergelombang. Hanya DESAIN; isi selalu dari pemanggil.
// Posisi elemen resmi diambil dari deck acuan (kanvas 13,33") dan diskalakan x0,75 ke kanvas 10".
//
// Jenis slide: cover, agenda, bullets, twoColumn, table, chart, image, stats, closing (+ visual di neuron_visuals.js).
// Template resmi tanpa slide pembatas bab: section() hanya mengelompokkan slide di panel PowerPoint.
const fs = require('fs');
const path = require('path');
// pptxgenjs dibundel di scripts/vendor (tanpa npm install). Bila bundel hilang, jatuh ke paket terpasang.
const loadPptx = () => { try { return require('./vendor/pptxgenjs.bundle.cjs'); } catch (e) { return require('pptxgenjs'); } };
const PptxGenJS = loadPptx();
// jszip ikut di bundel (PptxGenJS.JSZip); pada paket npm biasa, ambil jszip yang terpasang di samping pptxgenjs.
const JSZip = PptxGenJS.JSZip || require(require.resolve('jszip', { paths: [require.resolve('pptxgenjs')] }));

// ---------- aset resmi (assets/resmi, diambil apa adanya dari deck acuan; jangan diregangkan) ----------
const ASSET = (...p) => path.join(__dirname, '..', 'assets', ...p);
const LOGO_PATH = ASSET('resmi', 'logo-neuron.png');          // "neuron · make it easy", latar transparan, 855x162
const LOGO_RATIO = 855 / 162;
const RESMI = {
  latarSampul: ASSET('resmi', 'latar-sampul.png'),   // biru bergelombang: sampul (penuh) dan penutup (bagian atas)
  latarIsi: ASSET('resmi', 'latar-isi.png'),         // gradasi biru lembut di bagian atas slide isi
  polaTitik: ASSET('resmi', 'pola-titik.png'),       // pola titik pucat kiri bawah slide isi
  logo30: ASSET('resmi', 'logo-30.png'),             // "3.0 START TO LEAD" kiri bawah slide isi (1987x577)
  logo30Putih: ASSET('resmi', 'logo-30-putih.png'),  // "3.0 NEURON START TO LEAD" putih di sampul (1080x210)
  logo30Lengkap: ASSET('resmi', 'logo-30-lengkap.png'), // versi berwarna di pita putih penutup (2048x378)
  pesawat: ASSET('resmi', 'pesawat-kertas.xml'),     // ikon pesawat kertas penutup (bentuk native, disisipkan saat save)
};
// Huruf Lato (SIL OFL 1.1, assets/fonts/OFL.txt) ditanam ke berkas saat save agar tampil sama di komputer tanpa Lato.
const FONT_FILES = [{ file: ASSET('fonts', 'Lato-Regular.ttf'), tag: 'regular' }, { file: ASSET('fonts', 'Lato-Bold.ttf'), tag: 'bold' }];

// ---------- token desain (warna dari deck acuan) ----------
const ACC = '2F5496';       // biru sorotan: SATU hal yang disorot per slide (data, langkah aktif), header tabel, kartu
const RED = 'FF0000';       // garis aksen pendek di bawah judul — satu-satunya merah di slide isi
const TITLE = '000000';     // judul slide isi (hitam tebal, seperti deck acuan)
const INK = '183653';       // biru tua: subjudul, angka besar, simpul diagram, seri netral
const MUTED = '455A6C';     // sekunder: sumber, keterangan, nomor slide
const TEXT = '263746';      // teks isi
const RULE = 'BACBD8';      // garis tabel/pemisah
const HEAD_FILL = ACC;      // header tabel
const ZEBRA = 'EEF3F8';     // baris selang-seling, panel
const LIGHT = '58A1C7';     // biru muda: seri/batang pembanding (deck acuan: batang "30 menit")
const GREY = '9EBACF';      // biru pucat: garis penghubung diagram, bentuk netral, seri ke-3 (nama lama dipertahankan)
const PEACH = 'FBE5D6';     // subjudul sampul (deck acuan: accent2 20%)
const SNOW = 'F2F2F2';      // judul sampul & penutup (putih 95%)
const WHITE = 'FFFFFF';
const FONT = 'Lato';
const LANG = 'id-ID';
// Urutan warna seri grafik, model "sorot + netral": fokus biru tua, sisanya biru muda → pucat → abu-biru (maks. 4 seri).
const SERIES = [ACC, LIGHT, GREY, MUTED];
const NEUTRAL = [INK, LIGHT, GREY];   // multi-seri tanpa fokus
const LIGHTS = [LIGHT, GREY, RULE];   // isian terang: teks di atasnya gelap (INK), bukan putih

// Tema PowerPoint (pemilih warna di PowerPoint menampilkan palet Neuron).
const THEME = {
  name: 'Neuron', headFontFace: FONT, bodyFontFace: FONT,
  colors: { dk1: TEXT, lt1: WHITE, dk2: INK, lt2: ZEBRA, accent1: ACC, accent2: LIGHT, accent3: GREY, accent4: MUTED,
    accent5: INK, accent6: RED, hlink: ACC, folHlink: MUTED },
};

// ---------- grid (inci, kanvas 10 x 5,625) ----------
const M = 0.5, W = 9.0, GAP = 0.3;
// Judul slide isi menempel ke bawah kotaknya (0,08–0,66") sehingga garis merah selalu di posisi tetap (0,82"),
// baik judul 1 maupun 2 baris; lebar judul berhenti sebelum logo kanan atas.
const Z = { titleY: 0.08, titleH: 0.58, titleW: 7.35, redY: 0.82, bodyY: 1.3, bodyEnd: 4.75, sourceY: 4.78, footerY: 5.25 };
// Skala huruf (pt) pada kanvas 10" (= deck acuan x0,75): judul slide isi 18 (acuan 24), isi 14, sampul 40 (acuan 54).
const TYPE = { coverTitle: 40, coverSub: 24, coverType: 11, closing: 66, title: 18, stat: 40, statOne: 54, keyValue: 32,
  subhead: 15, body: 14, key: 14, table: 12, tableDense: 11, small: 11, chart: 10, label: 10,
  meta: 12, source: 9, footer: 9,
  // visualisasi (V3): nama simpul/langkah 12, deskripsi/label 10, tag/label garis 9, nomor lingkaran 11, pita fase 11
  v: { node: 12, desc: 10, tag: 9, num: 11, ribbon: 11, kpi: 24, compare: 24 } };
const col = (n) => n * 0.475 + (n - 1) * 0.3;          // lebar n kolom dari grid 12 kolom
const colX = (start) => M + start * (0.475 + 0.3);      // x awal kolom ke-start (0..11)

// ---------- helper teks ----------
// Angka tidak dipisah dari satuannya di akhir baris ("Rp 101 jt", "14 bln"): spasi diganti spasi tak-putus.
const nb = (s) => String(s).replace(/\bRp (?=\d)/g, 'Rp\u00A0')
  .replace(/(\d) (?=(jt|juta|M|miliar|T|triliun|rb|ribu|bln|bulan|hari|minggu|menit|jam|tahun|thn|unit|orang|%)(?![\p{L}]))/gu, '$1\u00A0')
  .replace(/\b(tahap|langkah|bab|tabel|gambar|slide|fase|Q|kuartal|triwulan|semester) (?=\d)/giu, '$1\u00A0');
// Cegah satu kata yatim di baris terakhir judul: dua kata terakhir disatukan dengan spasi tak-putus.
const noOrphan = (s) => { const str = String(s); const k = str.lastIndexOf(' '); return k > 0 && str.split(' ').length >= 4 && str.length - k <= 14 ? `${str.slice(0, k)}\u00A0${str.slice(k + 1)}` : str; };
// rich('teks **tebal** biasa', o): '**...**' menjadi tebal (sama seperti docx-neuron).
const rich = (s, o = {}) => nb(s).split('**').map((seg, k) => [seg, k % 2 === 1]).filter(([seg]) => seg !== '')
  .map(([seg, bold]) => ({ text: seg, options: { ...o, bold: o.bold || bold } }));
const plain = (s) => String(s).replace(/\*\*/g, '');
const base = (o = {}) => ({ fontFace: FONT, lang: LANG, isTextBox: true, margin: 0, ...o });

// Perkiraan kasar jumlah baris (lebar rata-rata huruf 0,5 em; tebal 0,55 em — Lato rata-rata 0,46/0,47 em, jadi sedikit
// konservatif). Hanya untuk PERINGATAN
// teks meluap — verifikasi akhir tetap lewat render.
const lines = (s, wIn, pt, bold = false) => Math.max(1, Math.ceil((plain(s).length * pt * (bold ? 0.55 : 0.5)) / 72 / wIn));
const warn = (msg) => console.warn(`[neuron_theme] ${msg}`);
function checkFit(kind, texts, wIn, pt, hIn, { spacing = 1.15, paraAfterPt = 8, bold = false } = {}) {
  const n = texts.reduce((a, t) => a + lines(t, wIn, pt, bold), 0);
  const need = (n * pt * 1.2 * spacing + Math.max(0, texts.length - 1) * paraAfterPt) / 72;
  if (need > hIn) warn(`${kind}: teks diperkirakan ${need.toFixed(2)}" tinggi, ruang ${hIn.toFixed(2)}" — persingkat atau pecah slide.`);
}
const textH = (t, wIn, pt, { spacing = 1.15, bold = false } = {}) => (lines(t, wIn, pt, bold) * pt * 1.2 * spacing) / 72;
// Judul: baris dihitung tepat (pembungkusan per kata dengan lebar huruf Lato), karena posisi & pemecahannya terlihat.
const { wrapLines } = require('./neuron_visuals.js');
const tlines = (s, wIn, pt) => wrapLines(plain(s), wIn, pt, true);
// Pecah judul 2 baris secara seimbang (hindari satu kata yatim di baris kedua).
function balance(t, wIn, pt) {
  const str = plain(t);
  if (str.includes('\n') || tlines(str, wIn, pt) !== 2) return t;
  const words = String(t).split(' ');
  let best = null;
  for (let k = 1; k < words.length; k++) {
    const a = words.slice(0, k).join(' '), b = words.slice(k).join(' ');
    if (tlines(a, wIn, pt) > 1 || tlines(b, wIn, pt) > 1) continue;
    const d = Math.abs(plain(a).length - plain(b).length);
    if (!best || d < best.d) best = { d, t: `${a}\n${b}` };
  }
  return best ? best.t : t;
}
function checkTitle(kind, t) {
  if (tlines(t, Z.titleW, TYPE.title) > 2) warn(`${kind}: judul "${plain(t).slice(0, 40)}…" lebih dari 2 baris — persingkat (± 130 karakter).`);
  if (/\.\s*$/.test(plain(t))) warn(`${kind}: judul diakhiri titik — hapus titiknya.`);
}

// Bullet: satu paragraf per poin. pptxgenjs memulai paragraf baru pada run ber-bullet, jadi hanya run pertama
// poin yang membawa bullet; run terakhir menutup baris.
const bulletRuns = (items, o = {}) => items.flatMap((b, i) => rich(b, o).map((r, k, arr) => ({ text: r.text,
  options: { ...r.options, ...(k === 0 ? { bullet: { indent: 16 } } : {}), ...(k === arr.length - 1 && i < items.length - 1 ? { breakLine: true } : {}) } })));

// Ukuran piksel gambar PNG atau JPEG (dibaca dari header berkas).
function imageInfo(buf, file) {
  if (buf.length > 24 && buf.readUInt32BE(0) === 0x89504e47) return { type: 'png', w: buf.readUInt32BE(16), h: buf.readUInt32BE(20) };
  if (buf.length > 4 && buf[0] === 0xff && buf[1] === 0xd8) {
    for (let i = 2; i + 9 < buf.length;) {
      if (buf[i] !== 0xff) { i++; continue; }
      const m = buf[i + 1];
      if (m === 0xff) { i++; continue; }   // byte pengisi sebelum penanda
      if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) return { type: 'jpg', h: buf.readUInt16BE(i + 5), w: buf.readUInt16BE(i + 7) };
      i += 2 + buf.readUInt16BE(i + 2);
    }
  }
  throw new Error(`[neuron_theme] image: ${file} bukan PNG/JPEG yang valid.`);
}

// ---------- huruf tertanam ----------
// PowerPoint menyimpan huruf tertanam sebagai ppt/fonts/*.fntdata berformat EOT (Embedded OpenType). Di sini dibuat EOT
// versi 0x00020001 tanpa kompresi dan tanpa subset: header (metadata dari tabel OS/2, head, name) + TTF utuh.
const eotCache = new Map();
function eotFor(file) {
  if (eotCache.has(file)) return eotCache.get(file);
  const ttf = fs.readFileSync(file);
  const tab = {};
  for (let i = 0; i < ttf.readUInt16BE(4); i++) { const o = 12 + i * 16; tab[ttf.toString('latin1', o, o + 4)] = ttf.readUInt32BE(o + 8); }
  if (!tab['OS/2'] || !tab.head || !tab.name) throw new Error(`[neuron_theme] huruf ${file} bukan TrueType yang lengkap.`);
  const os2 = tab['OS/2'], nm = tab.name, strBase = nm + ttf.readUInt16BE(nm + 4), names = {};
  for (let i = 0; i < ttf.readUInt16BE(nm + 2); i++) {
    const r = nm + 6 + i * 12, [pid, eid, lid, nid, len, off] = [0, 2, 4, 6, 8, 10].map((k) => ttf.readUInt16BE(r + k));
    if (pid === 3 && eid === 1 && lid === 0x409 && [1, 2, 4, 5].includes(nid) && !names[nid]) names[nid] = Buffer.from(ttf.subarray(strBase + off, strBase + off + len)).swap16();   // UTF-16BE → LE
  }
  const u16 = (v) => { const b = Buffer.alloc(2); b.writeUInt16LE(v); return b; };
  const sized = (b = Buffer.alloc(0)) => Buffer.concat([u16(b.length), b]);
  const fixed = Buffer.alloc(82);   // EOTSize … Reserved4 + Padding1
  fixed.writeUInt32LE(ttf.length, 4); fixed.writeUInt32LE(0x00020001, 8); fixed.writeUInt32LE(0, 12);
  ttf.copy(fixed, 16, os2 + 32, os2 + 42);                          // PANOSE
  fixed[26] = 1;                                                     // DEFAULT_CHARSET
  fixed[27] = ttf.readUInt16BE(os2 + 62) & 1 ? 1 : 0;                // miring (fsSelection bit 0)
  fixed.writeUInt32LE(ttf.readUInt16BE(os2 + 4), 28);                // usWeightClass
  fixed.writeUInt16LE(ttf.readUInt16BE(os2 + 8), 32);                // fsType (Lato: 0 = boleh ditanam)
  fixed.writeUInt16LE(0x504c, 34);                                   // MagicNumber
  for (let k = 0; k < 4; k++) fixed.writeUInt32LE(ttf.readUInt32BE(os2 + 42 + 4 * k), 36 + 4 * k);   // ulUnicodeRange1–4
  for (let k = 0; k < 2; k++) fixed.writeUInt32LE(ttf.readUInt32BE(os2 + 78 + 4 * k), 52 + 4 * k);   // ulCodePageRange1–2
  fixed.writeUInt32LE(ttf.readUInt32BE(tab.head + 8), 60);           // checkSumAdjustment
  const pad = u16(0);
  const out = Buffer.concat([fixed, sized(names[1]), pad, sized(names[2]), pad, sized(names[5]), pad, sized(names[4]), pad, u16(0), ttf]);
  out.writeUInt32LE(out.length, 0);
  eotCache.set(file, out);
  return out;
}

// Pesawat kertas penutup: penanda bernama "pesawat-kertas" diganti grup bentuk resmi (assets/resmi/pesawat-kertas.xml)
// dengan posisi & ukuran penanda (koordinat anak grup tetap, jadi bentuknya ikut terskala).
function insertPlane(xml) {
  const at = xml.indexOf('name="pesawat-kertas"');
  const a = xml.lastIndexOf('<p:sp>', at), b = xml.indexOf('</p:sp>', at) + '</p:sp>'.length;
  const pos = /<a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(xml.slice(a, b));
  if (a < 0 || !pos) throw new Error('[neuron_theme] penanda pesawat-kertas rusak.');
  let k = 0;
  const grp = fs.readFileSync(RESMI.pesawat, 'utf8').trim()
    .replace(/<a:off x="-?\d+" y="-?\d+"\/><a:ext cx="\d+" cy="\d+"\/>/, `<a:off x="${pos[1]}" y="${pos[2]}"/><a:ext cx="${pos[3]}" cy="${pos[4]}"/>`)
    .replace(/(<p:cNvPr id="\d+" name=")[^"]*(")/g, (m, p, q) => `${p}pesawat-kertas${k++ ? `-${k - 1}` : ''}${q}`);
  return xml.slice(0, a) + grp + xml.slice(b);
}

// Penyelesaian berkas setelah pptxgenjs menulis (satu kali buka-tutup zip):
// 1. pptxgenjs 4.0.1 menulis <a:pPr> untuk SETIAP run, sehingga paragraf ber-run banyak (mis. '**tebal**' di tengah
//    kalimat) berisi <a:pPr> di tengah paragraf: tidak sah menurut skema dan run berikutnya membawa <a:buNone/> yang
//    menghapus bullet. pPr hanya boleh menjadi anak pertama <a:p>: buang setiap pPr yang mengikuti run/br/fld.
// 2. ID shape (<p:cNvPr id>) dinomori ulang per slide/layout: pptxgenjs bisa memberi id ganda (nomor slide vs objek ke-24).
// 3. Format angka grafik diberi penanda bahasa Indonesia [$-421] agar desimal/ribuan tampil "4,8" / "1.410".
// 3b. Ikon (shape bernama "ikon-…") diberi ujung & sambungan garis bulat seperti Lucide.
// 4. Tema: palet warna, nama tema, dan nama skema huruf Neuron ditulis ke ppt/theme/theme*.xml
//    (pptxgenjs hanya menulis huruf; tanpa ini warna skema = palet Office).
// 5. Penanda "pesawat-kertas" di slide penutup diganti grup bentuk resmi (insertPlane).
// 6. Huruf Lato biasa & tebal ditanam (ppt/fonts/*.fntdata + <p:embeddedFontLst>), kecuali embedFonts: false.
const SLOTS = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
async function finalize(file, { embedFonts = true } = {}) {
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  const pPr = /(<\/a:r>|<a:br\/>|<\/a:fld>)<a:pPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:pPr>)/g;
  const edit = async (name, fn) => { const xml = await zip.file(name).async('string'); const out = fn(xml); if (out !== xml) zip.file(name, out); };
  for (const name of Object.keys(zip.files)) {
    if (/^ppt\/(slides|slideLayouts|slideMasters)\/[^/]+\.xml$/.test(name)) {
      await edit(name, (xml) => {
        let x = xml.includes('name="pesawat-kertas"') ? insertPlane(xml) : xml, prev;
        do { prev = x; x = x.replace(pPr, '$1'); } while (x !== prev);
        let id = 0;
        x = x.replace(/(<p:cNvPr\b[^>]*?\bid=")\d+(")/g, (m, a, b) => `${a}${++id}${b}`);
        // ikon Lucide: ujung & sambungan garis bulat (pptxgenjs tidak punya opsinya)
        return x.includes('name="ikon-') ? loadIcons().roundIconLines(x) : x;
      });
    } else if (/^ppt\/charts\/chart\d+\.xml$/.test(name)) {
      await edit(name, (xml) => {
        let x = xml.replace(/formatCode="(?!General")(?!\[\$-)([^"]*)"/g, 'formatCode="[$-421]$1"');
        // donat: pptxgenjs memaksa nama kategori + persen di tingkat seri (ditimpa per titik) → matikan langsung
        if (/<c:doughnutChart>/.test(x)) x = x.replace(/<c:showCatName val="1"\/>/g, '<c:showCatName val="0"/>').replace(/<c:showPercent val="1"\/>/g, '<c:showPercent val="0"/>');
        return x;
      });
    } else if (/^ppt\/theme\/theme\d+\.xml$/.test(name)) {
      await edit(name, (xml) => {
        const clr = SLOTS.map((k) => `<a:${k}><a:srgbClr val="${THEME.colors[k]}"/></a:${k}>`).join('');
        if (!/<a:clrScheme\b/.test(xml)) throw new Error(`[neuron_theme] ${name} tanpa <a:clrScheme>; tema tidak bisa ditulis.`);
        return xml.replace(/<a:clrScheme\b[^>]*>[\s\S]*?<\/a:clrScheme>/, `<a:clrScheme name="${THEME.name}">${clr}</a:clrScheme>`)
          .replace(/(<a:theme\b[^>]*?\bname=")[^"]*(")/, `$1${THEME.name}$2`)
          .replace(/(<a:fontScheme\b[^>]*?\bname=")[^"]*(")/, `$1${THEME.name}$2`);
      });
    }
  }
  if (embedFonts) {
    const ids = FONT_FILES.map((f, i) => {
      zip.file(`ppt/fonts/neuron-lato-${f.tag}.fntdata`, eotFor(f.file));
      return `rIdNeuronFont${i + 1}`;
    });
    await edit('ppt/_rels/presentation.xml.rels', (xml) => xml.replace('</Relationships>', FONT_FILES.map((f, i) =>
      `<Relationship Id="${ids[i]}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/neuron-lato-${f.tag}.fntdata"/>`).join('') + '</Relationships>'));
    await edit('[Content_Types].xml', (xml) => (/Extension="fntdata"/.test(xml) ? xml
      : xml.replace('<Default ', '<Default Extension="fntdata" ContentType="application/x-fontdata"/><Default ')));
    await edit('ppt/presentation.xml', (xml) => {
      if (!/<p:notesSz\b[^>]*\/>/.test(xml)) throw new Error('[neuron_theme] presentation.xml tanpa <p:notesSz>; huruf tidak bisa ditanam.');
      const lst = `<p:embeddedFontLst><p:embeddedFont><p:font typeface="${FONT}" panose="020F0502020204030203" pitchFamily="34" charset="0"/>`
        + `<p:regular r:id="${ids[0]}"/><p:bold r:id="${ids[1]}"/></p:embeddedFont></p:embeddedFontLst>`;
      return xml.replace(/<p:presentation\b(?![^>]*embedTrueTypeFonts)/, '<p:presentation embedTrueTypeFonts="1"').replace(/(<p:notesSz\b[^>]*\/>)/, `$1${lst}`);
    });
  }
  fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
}
const xmlEsc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const need = (v, what) => { if (v === undefined || v === null || String(v).trim() === '') throw new Error(`[neuron_theme] ${what} wajib diisi.`); return v; };

// Skala sumbu "bagus" (1/2/2,5/5 × 10^n), ± 5 garis bantu.
function niceScale(lo, hi) {
  if (!(hi > lo)) hi = lo + 1;
  const raw = (hi - lo) / 5, p = 10 ** Math.floor(Math.log10(raw));
  const step = [1, 2, 2.5, 5, 10].map((m) => m * p).find((v) => v >= raw);
  return { min: Math.floor(lo / step) * step, max: Math.ceil(hi / step) * step, step };
}
// Angka untuk teks di luar grafik (label ujung, panel) gaya Indonesia, mengikuti jumlah desimal & akhiran "…" numFmt.
// Mendukung bentuk umum: '#,##0', '0.0', '0.0%' (×100), '"Rp "#,##0.0" jt"' (awalan/akhiran literal), '0.0"%"'.
function formatNum(v, numFmt = '#,##0') {
  const f = String(numFmt).replace(/^\[\$-[0-9A-Fa-f]+\]/, '').split(';')[0];
  const prefix = (/^"([^"]*)"/.exec(f) || [, ''])[1];
  const suffix = (/"([^"]*)"\s*$/.exec(f) || [, ''])[1];
  const core = f.replace(/"[^"]*"/g, '');
  const pct = core.includes('%');
  const dec = (/0\.(0+)/.exec(core) || [, ''])[1].length;
  if (!/[0#]/.test(core)) warn(`format angka "${numFmt}" tidak dikenali — label di luar grafik memakai #,##0.`);
  const n = new Intl.NumberFormat('id-ID', { minimumFractionDigits: dec, maximumFractionDigits: dec, useGrouping: core.includes(',') || !/^0+(\.0+)?%?$/.test(core) })
    .format(pct ? v * 100 : v);
  return `${prefix}${n.replace(/^-/, '−')}${pct ? '%' : ''}${suffix}`;   // tanda minus tipografis
}

// Ikon Lucide sebagai bentuk native (scripts/neuron_icons.js). Dimuat saat dipakai; bila modul tidak ada, ikon dilewati.
let iconsMod;
function loadIcons() {
  if (iconsMod === undefined) {
    try { iconsMod = require('./neuron_icons.js'); } catch (e) { iconsMod = null; warn('ikon: scripts/neuron_icons.js tidak ditemukan — ikon dilewati.'); }
  }
  return iconsMod;
}

// ---------- deck ----------
// tema30: tampilkan logo "3.0 Start to Lead" (kiri bawah slide isi, sampul, penutup). Bila tema 3.0 berakhir, cukup
// createDeck({ tema30: false }) — atau ubah bawaannya di sini — dan logo utama neuron dipakai di sampul & penutup.
// embedFonts: tanam huruf Lato ke berkas (bawaan; menambah ± 1,3 MB).
function createDeck({ title = 'Presentasi Neuron', author = 'Neuronworks Indonesia', company = 'Neuronworks Indonesia',
  footerLabel = '', tema30 = true, embedFonts = true } = {}) {
  const pres = new PptxGenJS();
  pres.layout = 'LAYOUT_16x9';
  pres.title = title; pres.author = author;
  pres.company = xmlEsc(company);   // ditulis tanpa escape oleh pptxgenjs
  pres.theme = { headFontFace: FONT, bodyFontFace: FONT };
  if (footerLabel) warn('createDeck: footerLabel tidak lagi ditampilkan — template resmi tanpa label dokumen di footer.');

  const titlePh = (o) => ({ placeholder: { options: { name: 'title', type: 'title', fontFace: FONT, bold: true, color: TITLE,
    valign: 'bottom', align: 'left', margin: 0, lang: LANG, lineSpacingMultiple: 0.9, ...o }, text: '' } });
  const img = (p, x, y, w, h, alt = '') => ({ image: { path: p, x, y, w, h, altText: alt } });
  const slideNo = { x: 9.0, y: Z.footerY, w: 0.6, h: 0.2, fontFace: FONT, fontSize: TYPE.footer, color: MUTED, align: 'right' };

  // Layout (pptxgenjs menyebutnya "slide master"; di PowerPoint menjadi layout di bawah satu master).
  // Sampul: latar biru bergelombang penuh; judul, subjudul, garis, dan logo ditaruh per slide oleh cover().
  pres.defineSlideMaster({ title: 'NEURON_SAMPUL', background: { color: '4381BC' },
    objects: [img(RESMI.latarSampul, 0, 0, 10, 5.625), titlePh({ x: 0.38, y: 1.36, w: 8.1, h: 1.2, fontSize: TYPE.coverTitle, color: SNOW })] });
  // Isi: gradasi atas, logo neuron kanan atas, pola titik (+ logo 3.0) kiri bawah, nomor slide kanan bawah.
  pres.defineSlideMaster({ title: 'NEURON_ISI', background: { color: WHITE }, margin: [0.5, 0.5, 0.75, 0.5], slideNumber: slideNo,
    objects: [img(RESMI.latarIsi, 0, 0, 10, 2.5675), img(RESMI.polaTitik, -0.275, 4.147, 1.895, 1.516),
      ...(tema30 ? [img(RESMI.logo30, 0.118, 5.016, 1.605, 0.466, 'Logo 3.0 Start to Lead')] : []),
      img(LOGO_PATH, 8.027, 0.191, 1.724, 1.724 / LOGO_RATIO, 'Logo Neuron'),
      titlePh({ x: M, y: Z.titleY, w: Z.titleW, h: Z.titleH, fontSize: TYPE.title })] });
  // Penutup: latar biru bergelombang di atas, pita putih berlogo di bawah.
  pres.defineSlideMaster({ title: 'NEURON_PENUTUP', background: { color: WHITE },
    objects: [img(RESMI.latarSampul, 0, 0, 10, 3.935),
      tema30 ? img(RESMI.logo30Lengkap, 2.966, 4.601, 4.192, 4.192 * 378 / 2048, 'Logo Neuron 3.0 Start to Lead')
        : img(LOGO_PATH, 3.7, 4.72, 2.6, 2.6 / LOGO_RATIO, 'Logo Neuron')] });

  // Bagian PowerPoint (sections): slide pertama masuk "Pembuka"; section() membuka bagian baru; closing() "Penutup".
  // pptxgenjs menaruh slide tanpa sectionTitle di section baru "Default-N", jadi judul section aktif selalu diteruskan.
  // Judul section harus unik (pptxgenjs mencari menurut judul): judul kembar diberi akhiran " (2)", " (3)", …
  const sectionNames = new Set();
  let current = null, pending = null;
  const openSection = (t) => {
    let name = plain(t).trim() || 'Bagian', k = 1;
    while (sectionNames.has(name)) name = `${plain(t).trim() || 'Bagian'} (${++k})`;
    sectionNames.add(name); pres.addSection({ title: name }); current = name;
  };
  const add = (masterName, notes) => {
    if (pending !== null) { openSection(pending); pending = null; }   // section() tanpa slide tidak membuat bagian kosong
    if (!current) openSection('Pembuka');
    const s = pres.addSlide({ masterName, sectionTitle: current });
    if (notes) s.addNotes(notes);
    return s;
  };
  // Kepala slide isi: judul aksi di placeholder judul + garis merah pendek di bawahnya (posisi tetap).
  // chapter diterima demi kompatibilitas tetapi tidak ditampilkan (template resmi tanpa label bab).
  const head = (s, kind, chapter, t) => {
    need(t, `${kind}: title`);
    checkTitle(kind, t);
    s.addText(noOrphan(nb(balance(t, Z.titleW, TYPE.title))), { placeholder: 'title' });
    s.addShape('flowChartTerminator', { x: M, y: Z.redY, w: 0.394, h: 0.074, fill: { color: RED }, line: { type: 'none' }, objectName: 'aksen-judul' });
  };
  const finish = (s) => s;
  const source = (s, text, y = Z.sourceY) => {
    if (text) s.addText(text, base({ x: M, y, w: W, h: 0.2, fontSize: TYPE.source, color: MUTED, valign: 'top', objectName: 'sumber' }));
  };
  const bottomOf = (src) => (src ? Z.sourceY - 0.2 : Z.bodyEnd);
  const bulletBox = (s, kind, items, x, y, w, h, o = {}) => {
    if (items.length > 5) warn(`${kind}: ${items.length} poin; maksimal 5 per blok — pecah slide.`);
    checkFit(kind, items, w - 0.25, o.fontSize || TYPE.body, h, { paraAfterPt: o.paraSpaceAfter ?? 8 });
    s.addText(bulletRuns(items), base({ x, y, w, h, fontSize: TYPE.body, color: TEXT, valign: 'top', paraSpaceAfter: 8,
      lineSpacingMultiple: 1.15, ...o }));
  };

  const visuals = require('./neuron_visuals.js').build({ add, head, finish, source, bottomOf, base, rich, nb, plain, lines, textH, warn, need, bulletBox,
    T: { ACC, INK, MUTED, TEXT, RULE, ZEBRA, GREY, LIGHT, WHITE }, TYPE, M, W, Z, GAP, col, colX, formatNum });
  const api = {
    pres,
    // 1. Sampul — "Apa ini, untuk siapa, dari siapa?" Biru bergelombang: judul putih tebal, subjudul peach, garis putih,
    // logo 3.0 putih (atau logo neuron di pelat putih bila tema30: false). type/meta/classification opsional.
    cover({ type = '', title: t, subtitle = '', meta = '', classification = '', notes } = {}) {
      need(t, 'cover: title');
      const s = add('NEURON_SAMPUL', notes);
      if (tlines(t, 8.1, TYPE.coverTitle) > 2) warn(`cover: judul lebih dari 2 baris — persingkat.`);
      if (subtitle && lines(subtitle, 8.1, TYPE.coverSub) > 1) warn(`cover: subjudul lebih dari 1 baris — persingkat (± 50 karakter).`);
      const shadow = { type: 'outer', blur: 4.5, offset: 1.5, angle: 90, color: '000000', opacity: 0.49 };
      if (type) s.addText(String(type).toUpperCase(), base({ x: M, y: 1.05, w: 8.1, h: 0.25, fontSize: TYPE.coverType, bold: true, color: PEACH, charSpacing: 1.5, valign: 'middle', objectName: 'jenis-dokumen' }));
      s.addText(nb(balance(t, 8.1, TYPE.coverTitle)), { placeholder: 'title', shadow });
      if (subtitle) s.addText(nb(subtitle), base({ x: M, y: 2.62, w: 8.1, h: 0.5, fontSize: TYPE.coverSub, color: PEACH, valign: 'bottom', shadow, objectName: 'subjudul' }));
      s.addShape('rect', { x: M, y: 3.25, w: 2.64, h: 0.0104, fill: { color: WHITE }, line: { type: 'none' }, objectName: 'garis-sampul' });
      if (tema30) s.addImage({ path: RESMI.logo30Putih, x: M, y: 3.5, w: 2.487, h: 2.487 * 210 / 1080, altText: 'Logo Neuron 3.0 Start to Lead', objectName: 'logo-sampul' });
      else {
        s.addShape('roundRect', { x: M, y: 3.45, w: 2.2, h: 0.56, rectRadius: 0.08, fill: { color: WHITE }, line: { type: 'none' }, objectName: 'pelat-logo' });
        s.addImage({ path: LOGO_PATH, x: M + 0.15, y: 3.45 + (0.56 - 1.9 / LOGO_RATIO) / 2, w: 1.9, h: 1.9 / LOGO_RATIO, altText: 'Logo Neuron', objectName: 'logo-sampul' });
      }
      if (meta) s.addText(meta, base({ x: M, y: 4.55, w: 8.1, h: 0.25, fontSize: TYPE.meta, color: WHITE, valign: 'top', objectName: 'penyusun' }));
      if (classification) s.addText(classification, base({ x: M, y: 4.85, w: 8.1, h: 0.22, fontSize: TYPE.source, color: PEACH, valign: 'top', objectName: 'klasifikasi' }));
      return s;
    },

    // 2. Agenda — "Apa saja yang dibahas dan sekarang di mana?" items: string | { text, note }; active: indeks butir aktif.
    agenda({ chapter, title: t = 'Yang akan dibahas', items = [], active, notes } = {}) {
      if (items.length > 6) warn(`agenda: ${items.length} butir; maksimal 6.`);
      const s = add('NEURON_ISI', notes);
      head(s, 'agenda', chapter, t);
      const rowH = 0.46;
      items.forEach((it, i) => {
        const { text, note } = typeof it === 'string' ? { text: it } : it || {};
        need(text, `agenda: items[${i}].text`);
        if (lines(text, 6.2, TYPE.body, true) > 1) warn(`agenda: butir ${i + 1} lebih dari 1 baris — persingkat.`);
        const y = Z.bodyY + i * rowH, on = active === i, dim = active !== undefined && active !== null && !on;
        // nomor dalam lingkaran (seperti urutan di deck acuan): aktif biru sorotan, lainnya biru tua / pucat
        s.addShape('ellipse', { x: M, y: y + (rowH - 0.34) / 2, w: 0.34, h: 0.34, fill: { color: on ? ACC : dim ? GREY : INK }, line: { type: 'none' }, objectName: `agenda-lingkaran-${i + 1}` });
        s.addText(String(i + 1), base({ x: M, y, w: 0.34, h: rowH, fontSize: TYPE.v.num, bold: true, color: WHITE, align: 'center', valign: 'middle', objectName: `agenda-no-${i + 1}` }));
        s.addText(plain(text), base({ x: M + 0.6, y, w: 6.6, h: rowH, fontSize: TYPE.body, bold: on, color: dim ? MUTED : TEXT, valign: 'middle', objectName: `agenda-${i + 1}` }));
        if (note) s.addText(note, base({ x: M + 7.3, y, w: 1.7, h: rowH, fontSize: TYPE.small, color: MUTED, align: 'right', valign: 'middle', objectName: `agenda-ket-${i + 1}` }));
      });
      return finish(s);
    },

    // 3. Kelompok slide — template resmi tanpa slide pembatas bab: section() TIDAK membuat slide, hanya membuka bagian
    // (section) PowerPoint untuk slide berikutnya. number/description diabaikan.
    section({ title: t } = {}) {
      need(t, 'section: title');
      pending = t;
      return null;
    },

    // 4. Isi poin — "Apa kesimpulannya dan apa 3–5 alasannya?" Panel Inti kanan opsional.
    bullets({ chapter, title: t, bullets = [], keyPoint, source: src, notes } = {}) {
      const s = add('NEURON_ISI', notes);
      head(s, 'bullets', chapter, t);
      const bottom = bottomOf(src);
      bulletBox(s, 'bullets', bullets, M, Z.bodyY, keyPoint ? col(8) : W, bottom - Z.bodyY, { objectName: 'poin' });
      if (keyPoint) {
        const px = colX(8), pw = col(4);
        checkFit('bullets.keyPoint', [keyPoint], pw - 0.44, TYPE.key, bottom - Z.bodyY - 0.75, { bold: true });
        // tinggi panel mengikuti isi terpanjang (poin atau Inti), minimal 1,6", agar tidak menyisakan rongga
        const estB = bullets.reduce((a, b) => a + textH(b, col(8) - 0.25, TYPE.body) + 8 / 72, 0);
        const estK = 0.44 + 0.3 + textH(keyPoint, pw - 0.44, TYPE.key, { bold: true });
        const ph = Math.min(bottom - Z.bodyY, Math.max(1.6, estB, estK));
        s.addShape('rect', { x: px, y: Z.bodyY, w: pw, h: ph, fill: { color: ZEBRA }, line: { type: 'none' }, objectName: 'panel-inti' });
        s.addText([{ text: 'Inti', options: { fontSize: TYPE.label, bold: true, color: MUTED, breakLine: true } },
          ...rich(keyPoint, { fontSize: TYPE.key, bold: true, color: INK })],
          base({ x: px + 0.22, y: Z.bodyY + 0.22, w: pw - 0.44, h: ph - 0.44, valign: 'top', paraSpaceAfter: 6, lineSpacingMultiple: 1.15, objectName: 'inti' }));
      }
      source(s, src);
      return finish(s);
    },

    // 5. Dua kolom — "Apa bedanya A dan B?" left/right: { heading, bullets }; recommend: 'left' | 'right'.
    twoColumn({ chapter, title: t, left = {}, right = {}, recommend, source: src, notes } = {}) {
      const s = add('NEURON_ISI', notes);
      head(s, 'twoColumn', chapter, t);
      const bottom = bottomOf(src), cw = col(6);
      [['left', left, M], ['right', right, colX(6)]].forEach(([side, c, x]) => {
        const rec = recommend === side, pad = rec ? 0.22 : 0;
        if (rec) s.addShape('rect', { x, y: Z.bodyY, w: cw, h: bottom - Z.bodyY, fill: { color: ZEBRA }, line: { type: 'none' }, objectName: `panel-${side}` });
        if (rec) s.addText('Rekomendasi', base({ x: x + pad, y: Z.bodyY + 0.22, w: cw - 2 * pad, h: 0.2, fontSize: TYPE.label, bold: true, color: ACC, valign: 'middle', objectName: `rekomendasi-${side}` }));
        // subjudul kedua kolom sejajar: kolom tanpa panel ikut turun setinggi label "Rekomendasi"
        let y = Z.bodyY + (recommend ? 0.48 : 0);
        if (c.heading) { s.addText(c.heading, base({ x: x + pad, y, w: cw - 2 * pad, h: 0.3, fontSize: TYPE.subhead, bold: true, color: INK, valign: 'top', objectName: `subjudul-${side}` })); y += 0.45; }
        bulletBox(s, `twoColumn.${side}`, c.bullets || [], x + pad, y, cw - 2 * pad, bottom - y - pad, { objectName: `poin-${side}` });
      });
      source(s, src);
      return finish(s);
    },

    // 6. Tabel — "Bagaimana perbandingan angka/atribut ini?" Header 2B3440, zebra F4F5F7, garis horizontal saja.
    table({ chapter, title: t, caption, head: hd, rows = [], align = [], widths, source: src, notes } = {}) {
      const maxRows = caption ? 7 : 8;
      if (rows.length > maxRows) warn(`table: ${rows.length} baris; maksimal ${maxRows} per slide — pecah ke slide "(lanjutan)" dengan header yang sama.`);
      if (widths && Math.abs(widths.reduce((a, b) => a + b, 0) - W) > 0.01) warn(`table: jumlah lebar kolom ${widths.reduce((a, b) => a + b, 0)}", seharusnya ${W}".`);
      if (!Array.isArray(hd) || !hd.length) throw new Error('[neuron_theme] table: head wajib diisi.');
      if (widths && widths.length !== hd.length) throw new Error(`[neuron_theme] table: ${hd.length} kolom header tetapi ${widths.length} lebar.`);
      rows.forEach((r, i) => { if (!Array.isArray(r) || r.length !== hd.length) throw new Error(`[neuron_theme] table: baris ${i + 1} berisi ${Array.isArray(r) ? r.length : 0} sel, header ${hd.length} kolom.`); });
      const s = add('NEURON_ISI', notes);
      head(s, 'table', chapter, t);
      let y = Z.bodyY;
      if (caption) {
        const [label, ...rest] = String(caption).split(' · ');
        s.addText([{ text: label + (rest.length ? ' · ' : ''), options: { bold: true } }, { text: rest.join(' · ') }],
          base({ x: M, y, w: W, h: 0.22, fontSize: TYPE.label, color: INK, valign: 'middle', objectName: 'judul-tabel' }));
        y += 0.3;
      }
      const fsz = hd.length > 5 || rows.length > 6 ? TYPE.tableDense : TYPE.table;
      const hair = { type: 'solid', pt: 0.5, color: RULE }, none = { type: 'none' };
      const al = (i) => (align[i] === 'r' ? 'right' : align[i] === 'c' ? 'center' : 'left');
      const cell = (txt, i, isHead, zebra) => ({
        text: isHead ? plain(txt) : rich(txt, {}),
        options: { fontFace: FONT, lang: LANG, fontSize: fsz, bold: isHead, color: isHead ? WHITE : TEXT, align: al(i),
          valign: 'middle', fill: { color: isHead ? HEAD_FILL : zebra ? ZEBRA : WHITE }, margin: [0, 0.1, 0, 0.1],
          border: [isHead ? none : hair, none, hair, none] },
      });
      const rowH = 0.32, colW = widths || hd.map(() => W / hd.length);
      // tinggi perkiraan tiap baris (sel yang membungkus menambah tinggi) → peringatan meluap + letak sumber
      const estRow = (r, bold) => Math.max(rowH, ...r.map((c, i) => textH(String(c ?? ''), colW[i] - 0.2, fsz, { spacing: 1, bold }) + 0.1));
      const tableH = estRow(hd, true) + rows.reduce((a, r) => a + estRow(r, false), 0);
      if (y + tableH > bottomOf(src) + 0.01) warn(`table: tabel diperkirakan ${tableH.toFixed(2)}" tinggi, ruang ${(bottomOf(src) - y).toFixed(2)}" — kurangi baris/teks sel atau pecah slide.`);
      s.addTable([hd.map((h, i) => cell(h, i, true)), ...rows.map((r, ri) => r.map((c, i) => cell(c ?? '', i, false, ri % 2 === 1)))],
        { x: M, y, w: W, colW, rowH, autoPage: false, objectName: 'tabel' });
      source(s, src, Math.min(Z.sourceY, y + tableH + 0.12));   // sumber menempel di bawah tabel
      return finish(s);
    },

    // 7. Grafik — "Tren/perbandingan apa yang harus dilihat?" Grafik native (bisa diedit di PowerPoint).
    // type: 'column' | 'bar' | 'line' | 'doughnut' | 'stacked100'. Model "sorot + netral": satu merah per slide.
    // series: [{ name, values, dashed?, target? }]; focus: indeks seri merah (bawaan seri 0 bila > 1 seri; -1 = tanpa sorotan);
    // highlight (satu seri batang/kolom): indeks KATEGORI merah (yang disebut di judul), batang lain abu.
    // column + seri { target: true } = kolom + garis target putus-putus berlabel (satu sumbu, satuan sama).
    // keyValue/keyText: panel angka kanan (column/bar/line). numFmt: format angka (tampil gaya Indonesia).
    chart({ chapter, title: t, type = 'column', labels = [], series = [], focus, highlight, keyValue, keyText, numFmt = '#,##0',
      showValue = true, source: src, notes } = {}) {
      const TYPES = ['column', 'bar', 'line', 'doughnut', 'stacked100'];
      if (!TYPES.includes(type)) throw new Error(`[neuron_theme] chart: type '${type}' tidak dikenal (${TYPES.join(', ')}).`);
      if (!Array.isArray(series) || !series.length) throw new Error('[neuron_theme] chart: series wajib berisi minimal 1 seri.');
      series.forEach((sr, i) => { if (!sr || !Array.isArray(sr.values) || sr.values.length !== labels.length) throw new Error(`[neuron_theme] chart: series[${i}].values harus berisi ${labels.length} nilai (sejumlah labels).`); });
      const targets = type === 'column' ? series.filter((sr) => sr.target) : [];
      const main = series.filter((sr) => !targets.includes(sr));
      // focus = indeks seri; untuk donat = indeks irisan (kategori)
      const fMax = type === 'doughnut' ? labels.length : main.length;
      if (focus !== undefined && focus !== -1 && !(Number.isInteger(focus) && focus >= 0 && focus < fMax))
        throw new Error(`[neuron_theme] chart: focus ${focus} di luar rentang 0..${fMax - 1} (atau -1 tanpa sorotan).`);
      if (main.length > 4) warn(`chart: ${main.length} seri; maksimal 4 — gabung ke "Lainnya" atau pecah grafik.`);
      if (type === 'column' && main.length > 3) warn(`chart: kolom berkelompok ${main.length} seri; maksimal 3.`);
      const s = add('NEURON_ISI', notes);
      head(s, 'chart', chapter, t);
      const bottom = bottomOf(src);
      const fmt = (v) => formatNum(v, numFmt);
      const axis = { color: MUTED, fontFace: FONT, fontSize: TYPE.chart };
      const common = {
        objectName: 'grafik', altText: plain(t),
        catAxisLabelColor: axis.color, catAxisLabelFontFace: axis.fontFace, catAxisLabelFontSize: axis.fontSize,
        valAxisLabelColor: axis.color, valAxisLabelFontFace: axis.fontFace, valAxisLabelFontSize: axis.fontSize,
        catAxisLineShow: true, catAxisLineColor: RULE, catAxisLineSize: 0.75, valAxisLineShow: false, valAxisLabelFormatCode: numFmt,
        valGridLine: { color: RULE, size: 0.5 }, catGridLine: { style: 'none' },
        catAxisMajorTickMark: 'none', valAxisMajorTickMark: 'none', catAxisMinorTickMark: 'none', valAxisMinorTickMark: 'none',
        showLegend: false, legendFontFace: FONT, legendFontSize: TYPE.chart, legendColor: MUTED, legendPos: 't',
        dataLabelFormatCode: numFmt, dataLabelColor: INK, dataLabelFontFace: FONT, dataLabelFontSize: TYPE.chart,
      };
      // legenda manual (kotak 0,12" + nama) — urutannya pasti sama dengan urutan seri
      const legend = (items, y) => {
        let x = M;
        items.forEach(([name, color], i) => {
          s.addShape('rect', { x, y: y + 0.05, w: 0.12, h: 0.12, fill: { color }, line: { type: 'none' }, objectName: `grafik-legenda-${i + 1}` });
          s.addText(plain(name), base({ x: x + 0.18, y, w: 2.5, h: 0.22, fontSize: TYPE.chart, color: MUTED, valign: 'middle', objectName: `grafik-legenda-${i + 1}-teks` }));
          x += 0.18 + plain(name).length * 0.07 + 0.3;
        });
      };

      // --- donat: 2–3 bagian, irisan fokus merah mulai jam 12, persen fokus di tengah, daftar label di kanan ---
      if (type === 'doughnut') {
        const vals = main[0].values, total = vals.reduce((a, b) => a + b, 0);
        if (labels.length > 3) warn(`chart: donat ${labels.length} bagian; maksimal 3 — gabung "Lainnya" atau pakai batang.`);
        if (!(total > 0)) throw new Error('[neuron_theme] chart: donat butuh nilai positif.');
        const fi = focus === -1 ? -1 : focus !== undefined ? focus : 0;
        const order = labels.map((_, i) => i).sort((a, b) => (a === fi ? -1 : b === fi ? 1 : vals[b] - vals[a]));   // fokus pertama, lalu besar→kecil
        const col3 = fi >= 0 ? { [order[0]]: ACC, [order[1]]: LIGHT, [order[2]]: GREY } : { [order[0]]: INK, [order[1]]: LIGHT, [order[2]]: GREY };
        const ci = fi >= 0 ? fi : order[0];   // angka tengah: irisan fokus, atau irisan terbesar bila tanpa sorotan
        const d = Math.min(2.6, bottom - Z.bodyY - 0.1), cx = M + 0.3, cy = Z.bodyY + 0.05;
        s.addChart('doughnut', [{ name: main[0].name, labels: order.map((i) => labels[i]), values: order.map((i) => vals[i]) }], {
          ...common, x: cx, y: cy, w: d, h: d, holeSize: 65, firstSliceAng: 0, showValue: false, showPercent: false, showLabel: false,
          chartColors: order.map((i) => col3[i] || MUTED), dataBorder: { pt: 1, color: 'FFFFFF' } });
        const pct = (v) => `${formatNum((v / total) * 100, '0')}%`;
        s.addText(pct(vals[ci]), base({ x: cx + d * 0.2, y: cy + d / 2 - 0.25, w: d * 0.6, h: 0.5, fontSize: TYPE.v.kpi, bold: true, color: fi >= 0 ? ACC : INK, align: 'center', valign: 'middle', objectName: 'grafik-donat-tengah' }));
        const lx = cx + d + 0.5;
        order.forEach((i, k) => {
          const y = cy + 0.35 + k * 0.4;
          s.addShape('rect', { x: lx, y: y + 0.06, w: 0.12, h: 0.12, fill: { color: col3[i] || MUTED }, line: { type: 'none' }, objectName: `grafik-donat-kunci-${k + 1}` });
          s.addText([{ text: plain(labels[i]), options: { bold: i === ci } }], base({ x: lx + 0.22, y, w: 2.4, h: 0.24, fontSize: TYPE.v.node, color: TEXT, valign: 'middle', objectName: `grafik-donat-label-${k + 1}` }));
          s.addText(pct(vals[i]), base({ x: lx + 2.6, y, w: 0.7, h: 0.24, fontSize: TYPE.v.node, bold: i === ci, color: TEXT, align: 'right', valign: 'middle', objectName: `grafik-donat-persen-${k + 1}` }));
        });
        if (keyText) {
          const ky = cy + 0.35 + order.length * 0.4 + 0.25, kw = M + W - lx;
          checkFit('chart.keyText', [keyText], kw, TYPE.body, bottom - ky);
          s.addText(rich(keyText), base({ x: lx, y: ky, w: kw, h: bottom - ky, fontSize: TYPE.body, color: TEXT, valign: 'top', lineSpacingMultiple: 1.15, objectName: 'penjelasan' }));
        }
        source(s, src);
        return finish(s);
      }

      // --- tumpuk 100% horizontal: segmen fokus menempel kiri, label % di dalam segmen, legenda atas ---
      if (type === 'stacked100') {
        if (labels.length > 5) warn(`chart: tumpuk 100% ${labels.length} batang; maksimal 5.`);
        const fi = focus === -1 ? -1 : focus !== undefined ? focus : 0;
        if (fi > 0) warn('chart: tumpuk 100% — letakkan segmen fokus sebagai seri pertama (menempel sumbu kiri).');
        if (fi < 0 && main.length > 4) warn('chart: tumpuk 100% maks. 4 segmen — gabung "Lainnya".');
        const segCol = main.map((_, i) => (i === fi ? ACC : fi >= 0 ? [LIGHT, GREY, MUTED][(i > fi ? i - 1 : i) % 3] : [INK, LIGHT, GREY, MUTED][i % 4]));
        legend(main.map((sr, i) => [sr.name, segCol[i]]), Z.bodyY);
        const box = { x: M, y: Z.bodyY + 0.35, w: W, h: bottom - Z.bodyY - 0.35 };
        const layout = { x: 1.5 / W, y: 0.02, w: 1 - 1.5 / W - 0.01, h: 0.96 };
        s.addChart('bar', main.map((sr) => ({ name: sr.name, labels: [...labels].reverse(), values: [...sr.values].reverse() })), {
          ...common, ...box, layout, barDir: 'bar', barGrouping: 'percentStacked', barGapWidthPct: 50, chartColors: segCol,
          valAxisHidden: true, valGridLine: { style: 'none' }, catAxisLineShow: false, showValue: false, dataBorder: { pt: 1, color: 'FFFFFF' } });
        // label % manual (warna per segmen: putih di biru tua/abu-biru, biru tua di isian terang — kontras ≥ 4,5)
        const px = box.x + layout.x * box.w, pw = layout.w * box.w, band = (layout.h * box.h) / labels.length, py = box.y + layout.y * box.h;
        labels.forEach((_, r) => {
          const sum = main.reduce((a, sr) => a + (sr.values[r] || 0), 0);
          let acc = 0;
          main.forEach((sr, i) => {
            const p = sum ? (sr.values[r] || 0) / sum : 0, w = p * pw;
            // di atas isian terang teks biru tua minimal 12 pt tebal (kontras teks besar); segmen lain 10 pt putih
            if (p >= 0.08 && w >= 0.45) s.addText(`${formatNum(p * 100, '0')}%`, base({ x: px + acc * pw, y: py + r * band, w, h: band, fontSize: LIGHTS.includes(segCol[i]) ? 12 : TYPE.chart, bold: true,
              color: LIGHTS.includes(segCol[i]) ? INK : WHITE, align: 'center', valign: 'middle', objectName: `grafik-segmen-${r + 1}-${i + 1}` }));
            acc += p;
          });
        });
        source(s, src);
        return finish(s);
      }

      // --- kolom / batang / garis ---
      const panel = keyValue !== undefined || keyText;
      const cw = panel ? col(8) : W;
      const f = focus !== undefined ? focus : main.length > 1 ? 0 : -1;
      const pointHi = highlight !== undefined && highlight !== -1 && main.length === 1 && (type === 'column' || type === 'bar');
      if (highlight !== undefined && highlight !== -1 && !pointHi) warn('chart: highlight hanya untuk grafik batang/kolom satu seri; pakai focus untuk menyorot seri.');
      if (highlight === undefined && main.length === 1 && (type === 'column' || type === 'bar')) warn('chart: batang/kolom satu seri tanpa highlight — sorot kategori yang disebut judul (highlight: i) atau tulis highlight: -1.');
      if (pointHi && !(Number.isInteger(highlight) && highlight >= 0 && highlight < labels.length)) throw new Error(`[neuron_theme] chart: highlight ${highlight} di luar rentang kategori.`);
      // warna: seri fokus biru sorotan, lainnya biru muda berurutan; satu seri tanpa fokus = biru tua; satu seri + highlight = biru muda + 1 sorotan
      const colors = f >= 0 ? main.map((_, i) => (i === f ? ACC : SERIES.slice(1)[(i > f ? i - 1 : i) % 3]))
        : main.length === 1 ? [INK] : main.map((_, i) => NEUTRAL[i % 3]);
      const redInChart = pointHi || f >= 0;   // satu sorotan per slide → angka panel biru tua bila grafik sudah menyorot
      // batang horizontal: kategori pertama digambar di bawah → dibalik agar urutan baca atas→bawah sama dengan data
      const rev = type === 'bar';
      const lab = rev ? [...labels].reverse() : labels;
      const data = main.map((sr) => ({ name: sr.name, labels: lab, values: rev ? [...sr.values].reverse() : sr.values }));
      const all = series.flatMap((sr) => sr.values.filter((v) => typeof v === 'number'));
      const scale = niceScale(Math.min(0, ...all), Math.max(0, ...all));
      const lockLabels = type === 'line' || targets.length > 0;   // label ujung (garis / target) butuh area plot terkunci
      const multiLegend = type !== 'line' && main.length > 1;
      if (multiLegend) legend(main.map((sr, i) => [sr.name, colors[i]]), Z.bodyY);
      const box = { x: M, y: Z.bodyY + (multiLegend ? 0.35 : 0), w: cw, h: bottom - Z.bodyY - (multiLegend ? 0.35 : 0) };
      const layout = lockLabels ? { x: 0.08, y: 0.06, w: Math.max(0.5, (cw - 1.3) / cw - 0.08), h: 0.82 } : undefined;
      const manyBars = labels.length * main.length > 12;
      const opts = {
        ...common, ...box, ...(layout ? { layout } : {}),
        valAxisMinVal: scale.min, valAxisMaxVal: scale.max, valAxisMajorUnit: scale.step, lineDataSymbol: 'none',
      };
      const barOpts = {
        barDir: type === 'bar' ? 'bar' : 'col', barGapWidthPct: 60, catAxisLabelPos: 'low',   // label kategori tidak tertimpa batang negatif
        chartColors: pointHi ? lab.map((_, i) => (i === (rev ? labels.length - 1 - highlight : highlight) ? ACC : LIGHT)) : colors,
        // label nilai di ujung batang; sumbu nilai disembunyikan agar tidak dobel (kecuali batang terlalu banyak)
        showValue: showValue && !manyBars, dataLabelPosition: 'outEnd',
      };
      const hideAxis = barOpts.showValue;
      if (type === 'line') {
        // garis: satu tipe per seri (combo) agar tebal/putus-putus per seri — fokus 2,25 pt, lainnya 1,5 pt, dashed (target) 1 pt
        s.addChart(main.map((sr, i) => ({ type: 'line', data: [data[i]], options: { chartColors: [sr.dashed ? MUTED : colors[i]],
          lineSize: i === f ? 2.25 : sr.dashed ? 1 : 1.5, lineDash: sr.dashed ? 'dash' : 'solid', lineDataSymbol: 'none' } })), opts);
        visuals.lineEndLabels(s, { ...box, layout, min: scale.min, max: scale.max, series: main, focus: f, fmt });
      } else if (targets.length) {
        // garis target digambar lebih dulu (di belakang batang); sumbu nilai disembunyikan; nilai batang ditulis manual
        // di atas batang, kecuali yang akan bertabrakan dengan garis target (batang sorotan tetap berlabel, di dalam batang bila perlu)
        s.addChart([...targets.map((tg) => ({ type: 'line', data: [{ name: tg.name, labels: lab, values: tg.values }], options: { chartColors: [MUTED], lineSize: 1, lineDash: 'dash', lineDataSymbol: 'none' } })),
          { type: 'bar', data, options: { ...barOpts, showValue: false } }],
          { ...opts, valAxisHidden: true, valGridLine: { style: 'none' } });
        visuals.lineEndLabels(s, { ...box, layout, min: scale.min, max: scale.max, series: targets, focus: -1, fmt });
        const ppx = box.x + layout.x * box.w, ppw = layout.w * box.w, ppy = box.y + layout.y * box.h, pph = layout.h * box.h, band = ppw / labels.length;
        const yOf = (v) => ppy + (1 - (v - scale.min) / (scale.max - scale.min)) * pph;
        main[0].values.forEach((v, k) => {
          if (typeof v !== 'number') return;
          const top = yOf(v), hit = targets.some((tg) => Math.abs(yOf(tg.values[k]) - (top - 0.12)) < 0.16), hi = pointHi && k === highlight;
          if (hit && !hi) return;
          const inside = hit && hi;
          s.addText(fmt(v), base({ x: ppx + k * band, y: inside ? top + 0.04 : top - 0.24, w: band, h: 0.2, fontSize: TYPE.chart, bold: hi,
            color: inside ? WHITE : INK, align: 'center', valign: inside ? 'top' : 'bottom', objectName: `grafik-nilai-${k + 1}` }));
        });
      } else {
        s.addChart('bar', data, { ...opts, ...barOpts, valAxisHidden: hideAxis, ...(hideAxis ? { valGridLine: { style: 'none' } } : {}) });
      }
      if (panel) {
        const px = colX(8) + 0.1, pw = col(4) - 0.1;
        if (keyValue !== undefined) s.addText(nb(keyValue), base({ x: px, y: Z.bodyY + 0.1, w: pw, h: 0.6, fontSize: TYPE.keyValue, bold: true, color: redInChart ? INK : ACC, valign: 'top', objectName: 'angka-kunci' }));
        if (keyText) {
          checkFit('chart.keyText', [keyText], pw, TYPE.body, bottom - Z.bodyY - 0.85);
          s.addText(rich(keyText), base({ x: px, y: Z.bodyY + 0.85, w: pw, h: bottom - Z.bodyY - 0.85, fontSize: TYPE.body, color: TEXT, valign: 'top', lineSpacingMultiple: 1.15, objectName: 'penjelasan' }));
        }
      }
      source(s, src);
      return finish(s);
    },

    // 8. Gambar + keterangan — "Seperti apa wujudnya?" Rasio gambar dijaga; keterangan "Gambar N · …" di bawah.
    // wide: true → gambar 8 kolom + teks 4 kolom (tangkapan layar lebar); bawaan 7 + 5.
    image({ chapter, title: t, image, alt, caption, bullets = [], wide = false, source: src, notes } = {}) {
      if (!alt) warn('image: alt (teks alternatif) wajib diisi untuk aksesibilitas.');
      const buf = fs.readFileSync(image);
      const info = imageInfo(buf, image);
      const s = add('NEURON_ISI', notes);
      head(s, 'image', chapter, t);
      const bottom = bottomOf(src);
      const boxW = col(wide ? 8 : 7), boxH = bottom - Z.bodyY - (caption ? 0.35 : 0);
      const scale = Math.min(boxW / info.w, boxH / info.h);
      const iw = info.w * scale, ih = info.h * scale;
      s.addImage({ data: `image/${info.type === 'jpg' ? 'jpeg' : 'png'};base64,${buf.toString('base64')}`, x: M, y: Z.bodyY, w: iw, h: ih,
        altText: alt || '', objectName: 'gambar' });
      if (caption) {
        const [label, ...rest] = String(caption).split(' · ');
        s.addText([{ text: label + (rest.length ? ' · ' : ''), options: { bold: true } }, { text: rest.join(' · ') }],
          base({ x: M, y: Z.bodyY + ih + 0.1, w: Math.max(iw, 3), h: 0.22, fontSize: TYPE.label, color: MUTED, valign: 'top', objectName: 'keterangan-gambar' }));
      }
      if (bullets.length) {
        if (bullets.length > 3) warn(`image: ${bullets.length} poin; maksimal 3 di samping gambar.`);
        const tx = M + boxW + GAP;
        bulletBox(s, 'image', bullets, tx, Z.bodyY, M + W - tx, bottom - Z.bodyY, { objectName: 'poin' });
      }
      source(s, src);
      return finish(s);
    },

    // 9. Angka penting — "Berapa angkanya dan apa artinya?" stats: [{ value, label, note }]; highlight: indeks merah.
    stats({ chapter, title: t, stats = [], highlight = 0, explanation, source: src, notes } = {}) {
      if (stats.length > 4) warn(`stats: ${stats.length} angka; maksimal 4 per slide (3 bila tanpa ikon).`);
      const n = stats.length, one = n === 1, four = n >= 4;
      if (highlight !== -1 && n && !(Number.isInteger(highlight) && highlight >= 0 && highlight < n)) throw new Error(`[neuron_theme] stats: highlight ${highlight} di luar rentang 0..${n - 1} (atau -1 tanpa sorotan).`);
      stats.forEach((st, i) => need(st && st.value, `stats: stats[${i}].value`));
      const s = add('NEURON_ISI', notes);
      head(s, 'stats', chapter, t);
      // hierarki angka (V3): 1 angka 54 pt · 2–3 angka 40 pt · 4 angka 32 pt; satu ukuran & satu angka merah per slide
      const cw = one ? col(6) : four ? col(3) : col(4);
      const big = one ? TYPE.statOne : four ? TYPE.keyValue : TYPE.stat, vh = big / 72 * 1.25;
      const hasIcon = stats.some((st) => st && st.icon), iconS = 0.4, ih = hasIcon ? iconS + 0.15 : 0;
      const icons = hasIcon ? loadIcons() : null;
      // blok (ikon + angka + label + keterangan) di tengah vertikal zona isi
      const blockH = ih + vh + 0.12 + 0.36 + Math.max(0, ...stats.map((st) => (st && st.note ? textH(st.note, cw, TYPE.small) : 0)));
      const top = Z.bodyY + Math.max(0, (bottomOf(src) - Z.bodyY - blockH) / 2 - 0.1);
      stats.forEach((st, i) => {
        need(st && st.value, `stats: stats[${i}].value`);
        const x = one ? M : colX(i * (four ? 3 : 4));
        if (st.label && lines(st.label, cw, TYPE.body, true) > 1) warn(`stats: label angka ${i + 1} lebih dari 1 baris — persingkat.`);
        if (lines(st.value, cw, big, true) > 1) warn(`stats: angka ${i + 1} ("${st.value}") terlalu lebar untuk kolomnya — persingkat (mis. "Rp 1,2 M").`);
        if (st.icon && icons) icons.icon(s, st.icon, { x, y: top, size: iconS, color: INK, objectName: `ikon-angka-${i + 1}` });
        const vy = top + ih;
        s.addText(nb(st.value), base({ x, y: vy, w: cw, h: vh, fontSize: big, bold: true, color: i === highlight ? ACC : INK, valign: 'bottom', objectName: `angka-${i + 1}` }));
        let y = vy + vh + 0.12;
        if (st.label) { s.addText(rich(st.label), base({ x, y, w: cw, h: 0.3, fontSize: TYPE.body, bold: true, color: INK, valign: 'top', objectName: `label-angka-${i + 1}` })); y += 0.36; }
        if (st.note) s.addText(rich(st.note), base({ x, y, w: cw, h: 0.6, fontSize: TYPE.small, color: MUTED, valign: 'top', lineSpacingMultiple: 1.15, objectName: `ket-angka-${i + 1}` }));
      });
      if (one && explanation) {
        const x = colX(6);
        checkFit('stats.explanation', [explanation], col(6), TYPE.body, bottomOf(src) - Z.bodyY - 0.2);
        s.addText(rich(explanation), base({ x, y: Z.bodyY + 0.2, w: col(6), h: bottomOf(src) - Z.bodyY - 0.2, fontSize: TYPE.body, color: TEXT, valign: 'top', lineSpacingMultiple: 1.2, objectName: 'penjelasan' }));
      }
      source(s, src);
      return finish(s);
    },

    // 10. Penutup — "THANK YOU" di latar biru bergelombang, pesawat kertas, garis biru muda, pita putih berlogo.
    // title bawaan 'THANK YOU' (boleh 'TERIMA KASIH'). Langkah berikutnya & kontak ditulis sebagai slide isi sebelumnya.
    closing({ title: t = 'THANK YOU', steps, contact, notes } = {}) {
      if ((steps && steps.length) || contact) warn('closing: langkah & kontak tidak ditampilkan di penutup resmi — tulis sebagai slide bullets sebelum penutup.');
      if (lines(t, 5.74, TYPE.closing) > 1) warn('closing: judul penutup lebih dari 1 baris — persingkat.');
      pending = null;
      openSection('Penutup');
      const s = add('NEURON_PENUTUP', notes);
      s.addText(nb(t), base({ x: 3.01, y: 1.6, w: 6.6, h: 0.76, fontSize: TYPE.closing, color: SNOW, valign: 'middle', lineSpacingMultiple: 0.8,
        shadow: { type: 'outer', blur: 4.5, offset: 1.5, angle: 90, color: '000000', opacity: 0.49 }, objectName: 'judul-penutup' }));
      // garis: ruas tebal biru muda (ujung bulat) + garis tipis memanjang, seperti deck acuan
      s.addShape('rect', { x: 3.346, y: 2.532, w: 3.44, h: 0.0078, fill: { color: '98D6F9' }, line: { type: 'none' }, objectName: 'garis-penutup' });
      s.addShape('roundRect', { x: 3.224, y: 2.51, w: 0.955, h: 0.052, rectRadius: 0.026, fill: { color: '55BCF5' }, line: { type: 'none' }, objectName: 'garis-penutup-tebal' });
      // penanda posisi pesawat kertas: diganti bentuk resmi saat save()
      s.addShape('rect', { x: 1.527, y: 1.524, w: 1.309, h: 1.2, fill: { type: 'none' }, line: { type: 'none' }, objectName: 'pesawat-kertas' });
      return s;
    },

    // Visualisasi (neuron_visuals.js): diagram proses, matriks 2×2, arsitektur C4 — lihat SKILL.md.
    process: visuals.process, cycle: visuals.cycle, timeline: visuals.timeline, orgChart: visuals.orgChart,
    compare: visuals.compare, pyramid: visuals.pyramid, funnel: visuals.funnel, matrix: visuals.matrix, architecture: visuals.architecture,
    // Ikon garis (Lucide, bentuk native) pada slide hasil fungsi tema: deck.icon(slide, 'users', { x, y, size, color }).
    icon(slide, name, opts) { const m = loadIcons(); if (!m) throw new Error('[neuron_theme] ikon tidak tersedia (scripts/neuron_icons.js hilang).'); return m.icon(slide, name, opts); },

    // Menulis berkas, merapikan XML, menerapkan tema Neuron. Mengembalikan path berkas (pptxgenjs menambah .pptx bila tidak ada).
    async save(out) {
      const file = await pres.writeFile({ fileName: out });
      await finalize(file, { embedFonts });
      return file;
    },
  };
  return api;
}

module.exports = { createDeck, THEME, TYPE, SERIES, NEUTRAL, niceScale, formatNum, ACC, RED, TITLE, INK, MUTED, TEXT, RULE, HEAD_FILL, ZEBRA,
  LIGHT, GREY, PEACH, FONT, FONT_FILES, RESMI, LOGO_PATH, LOGO_RATIO, imageInfo, eotFor };
