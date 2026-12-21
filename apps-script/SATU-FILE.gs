/**
 * i.hahihuheho Studio — mesin otomasi konten.
 * SATU FILE: hapus semua isi Code.gs, tempel seluruh file ini, simpan. Tidak perlu file lain.
 *
 * Rahasia TIDAK ditulis di sini. Semuanya disimpan di Setelan project > Properti skrip:
 *   META_TOKEN    Page access token (jangka panjang)
 *   IG_USER_ID    17841473251636900
 *   GEMINI_KEY    API key dari Google AI Studio
 *   GITHUB_TOKEN  Fine-grained token, akses Contents read/write ke repo ihahi-media saja
 *   GITHUB_REPO   yuliusfarchan/ihahi-media
 */

// Pastikan DriveApp ikut diberi izin untuk ekspor PNG: DriveApp.getRootFolder()

// ====================== KONSTANTA ======================

var KOLOM = ['id', 'siklus', 'tipe', 'pilar', 'ekspresi', 'bentuk', 'quote', 'caption', 'tagar',
  'sound_id', 'sound_judul', 'sound_artis', 'sound_preview', 'png_url', 'mp4_url', 'jadwal',
  'status', 'komentar_revisi', 'creation_id', 'ig_media_id', 'permalink', 'error', 'diperbarui', 'sound_opsi', 'insight'];
var EKSPRESI = ['HAHAHA', 'HIHIHI', 'HUHUHU', 'HEHEHE', 'HOHOHO'];
var PILAR = ['Anak', 'Kakak/Adik', 'Pasangan', 'Mahasiswa & First Jobber', 'Diri Sendiri'];
var BENTUK = ['dialog', 'di_mulut_vs_di_hati', 'momen_kecil', 'daftar'];
var TZ = 'Asia/Jakarta';

// Tata letak teks di template (px pada kanvas 1080x1350). Space Mono = huruf selebar sama.
var TEKS = { ukuranPt: 26, maksKarakter: 27, jarakPunchPt: 27 };

// ====================== UTILITAS ======================

function ss_() { return SpreadsheetApp.getActive(); }
function sheet_(nama) { return ss_().getSheetByName(nama); }
function rahasia_(k) {
  var v = PropertiesService.getScriptProperties().getProperty(k);
  if (!v) throw new Error('Properti skrip ' + k + ' belum diisi.');
  return v;
}
function sekarang_() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd HH:mm"); }

function log_(fungsi, level, pesan) {
  sheet_('Log').appendRow([sekarang_(), fungsi, level, String(pesan).slice(0, 5000)]);
}

/** Baca tab Pengaturan jadi objek {kunci: nilai}. */
function pengaturan_() {
  var v = sheet_('Pengaturan').getDataRange().getDisplayValues();
  var o = {};
  for (var i = 1; i < v.length; i++) if (v[i][0]) o[v[i][0]] = v[i][1];
  return o;
}

/** Baca tab Pedoman jadi teks utuh untuk prompt, plus versinya. */
function pedoman_() {
  var v = sheet_('Pedoman').getDataRange().getDisplayValues();
  var teks = [], versi = '';
  for (var i = 1; i < v.length; i++) {
    if (!v[i][0]) continue;
    teks.push('[' + v[i][0] + ']\n' + v[i][1]);
    if (v[i][2]) versi = v[i][2];
  }
  return { teks: teks.join('\n\n'), versi: versi };
}

/** Semua baris Konten sebagai objek, dengan nomor baris sheet di _baris. */
function kontenSemua_() {
  var v = sheet_('Konten').getDataRange().getValues();
  var out = [];
  for (var i = 1; i < v.length; i++) {
    if (!v[i][0]) continue;
    var o = { _baris: i + 1 };
    KOLOM.forEach(function (k, j) { o[k] = v[i][j]; });
    out.push(o);
  }
  return out;
}

function kontenById_(id) {
  var semua = kontenSemua_();
  for (var i = 0; i < semua.length; i++) if (semua[i].id === id) return semua[i];
  throw new Error('Konten ' + id + ' tidak ditemukan.');
}

/** Ubah beberapa kolom satu baris konten. */
function setKonten_(baris, perubahan) {
  var sh = sheet_('Konten');
  perubahan.diperbarui = sekarang_();
  Object.keys(perubahan).forEach(function (k) {
    var j = KOLOM.indexOf(k);
    if (j >= 0) sh.getRange(baris, j + 1).setValue(teksId_(k, perubahan[k]));
  });
}

/** ID Meta panjang disimpan sebagai teks supaya tidak berubah jadi 1,61E+15. */
function teksId_(kolom, v) {
  return (['sound_id', 'creation_id', 'ig_media_id'].indexOf(kolom) >= 0 && v !== '' && v !== null && v !== undefined) ? "'" + String(v) : v;
}

function tambahKonten_(o) {
  var row = KOLOM.map(function (k) { return o[k] !== undefined ? teksId_(k, o[k]) : ''; });
  sheet_('Konten').appendRow(row);
}

function idBaru_(prefix) {
  return prefix + '-' + Utilities.formatDate(new Date(), TZ, 'yyMMdd') + '-' +
    Utilities.getUuid().slice(0, 4);
}

function awalSiklus_() {
  var m = String(pengaturan_().mulai_siklus || '2026-12-14');
  return new Date(m.slice(0, 10) + 'T00:00:00+07:00');
}

/** Nomor minggu (siklus mingguan Senin–Minggu), dihitung dari Pengaturan mulai_siklus (sebuah hari Senin). */
function siklusSekarang_() {
  var awal = awalSiklus_();
  var hari = Math.floor((new Date() - awal) / 86400000);
  return 'M' + (Math.floor(hari / 7) + 1);
}

function emailNotif_(judul, isi) {
  var to = pengaturan_().email_notifikasi;
  if (!to) return;
  var url = ScriptApp.getService().getUrl();
  MailApp.sendEmail(to, '[i.hahihuheho] ' + judul, isi + (url ? '\n\nBuka dashboard: ' + url : ''));
}

// ====================== GEMINI ======================

var PESAN_KUOTA_HABIS = 'Kuota Gemini harian habis (reset jam 15.00 WIB). Isi model_cadangan di Pengaturan biar ada jatah kedua.';

function kuotaHabis_(model) {
  var s = PropertiesService.getScriptProperties().getProperty('GEMINI_HABIS_' + model);
  return s && Date.now() < Number(s);
}

/** Tandai kuota harian model habis sampai reset berikutnya (00.00 waktu Pasifik = 08.00 UTC). */
function tandaiKuotaHabis_(model) {
  var reset = new Date(); reset.setUTCHours(8, 0, 0, 0);
  if (reset.getTime() <= Date.now()) reset.setUTCDate(reset.getUTCDate() + 1);
  PropertiesService.getScriptProperties().setProperty('GEMINI_HABIS_' + model, String(reset.getTime()));
  log_('gemini_', 'WARN', 'Kuota harian ' + model + ' habis, dilewati sampai ' + Utilities.formatDate(reset, TZ, 'yyyy-MM-dd HH:mm') + ' WIB');
}

function gemini_(prompt, jsonSchema, sekali, tools, gambar) {
  var p = pengaturan_();
  var model = p.model_gemini || 'gemini-4-hydrogen';
  var url = 'https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent';
  var body = {
    contents: [{ role: 'user', parts: [{ text: prompt }] }],
    generationConfig: { temperature: 1.0 }
  };
  (gambar || []).forEach(function (g) { body.contents[0].parts.push({ inline_data: { mime_type: g.mime, data: g.data } }); });
  if (tools) body.tools = tools;
  if (jsonSchema) {
    body.generationConfig.responseMimeType = 'application/json';
    body.generationConfig.responseSchema = jsonSchema;
  }
  // Model yang kuota hariannya sudah habis dilewati sampai kuota reset (tengah malam waktu Pasifik = 15.00 WIB),
  // supaya percobaan ulang nggak ngabisin jatah dan nggak nunggu sia-sia.
  // model_cadangan boleh lebih dari satu, dipisah koma (dicoba berurutan).
  var cadangan = String(p.model_cadangan || '').split(',').map(function (x) { return x.trim(); }).filter(String);
  var models = [model].concat(cadangan).filter(function (m) { return !kuotaHabis_(m); });
  if (!models.length) throw new Error(PESAN_KUOTA_HABIS);
  var res, tunggu = sekali ? [0, 4000] : [0, 5000, 15000, 30000];
  for (var t = 0; t < tunggu.length; t++) {
    if (!models.length) throw new Error(PESAN_KUOTA_HABIS);
    if (tunggu[t]) Utilities.sleep(tunggu[t]);
    var m = models[Math.min(sekali ? t : Math.floor(t / 2), models.length - 1)];
    res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + m + ':generateContent', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { 'x-goog-api-key': rahasia_('GEMINI_KEY') },
      payload: JSON.stringify(body)
    });
    var kode = res.getResponseCode();
    if (kode === 429 && /per ?day|PerDay|requests per day/i.test(res.getContentText())) {
      tandaiKuotaHabis_(m);
      models = models.filter(function (x) { return x !== m; });
      t--; tunggu[t + 1] = 0;   // langsung coba model berikutnya tanpa menunggu
      continue;
    }
    if (kode === 404 || kode === 400 && /not found|not supported|model name/i.test(res.getContentText())) {
      // Nama model salah / nggak tersedia: catat, lalu coba model berikutnya.
      log_('gemini_', 'WARN', 'Model ' + m + ' nggak dikenali Gemini (' + kode + '), dilewati.');
      models = models.filter(function (x) { return x !== m; });
      if (!models.length) break;
      t--; tunggu[t + 1] = 0; continue;
    }
    if (kode !== 503 && kode !== 429 && kode !== 500) break; // selain sibuk/limit, jangan diulang
  }
  if (!res) throw new Error(PESAN_KUOTA_HABIS);
  if (res.getResponseCode() !== 200) throw new Error('Gemini ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 500));
  var j = JSON.parse(res.getContentText());
  var teks = j.candidates[0].content.parts.map(function (x) { return x.text || ''; }).join('');
  return jsonSchema ? JSON.parse(teks) : teks;
}

var SKEMA_KONTEN = {
  type: 'ARRAY',
  items: {
    type: 'OBJECT',
    properties: {
      pilar: { type: 'STRING', enum: PILAR },
      ekspresi: { type: 'STRING', enum: EKSPRESI },
      bentuk: { type: 'STRING', enum: BENTUK },
      quote: { type: 'STRING', description: 'Baris setup dipisah \\n, lalu satu baris kosong, lalu punch.' },
      caption: { type: 'STRING' },
      tagar: { type: 'STRING', description: 'Satu tagar, contoh #HidupKadangHEHEHE' },
      mood_sound: { type: 'STRING', description: '2-4 kata kunci suasana lagu, bahasa Inggris' },
      insight: { type: 'STRING', description: 'Kenapa konsep ini dibikin, satu kalimat pendek. Contoh: "Orang lagi banyak ngomongin putus pas akhir tahun."' },
      topik: { type: 'STRING', description: 'Topik dari daftar BAHAN TREN yang dipakai, ditulis persis sama. Kosongkan kalau tidak pakai bahan tren.' }
    },
    required: ['pilar', 'ekspresi', 'bentuk', 'quote', 'caption', 'tagar', 'mood_sound', 'insight', 'topik']
  }
};

var BENTUK_RUMUS = {
  dialog: 'Percakapan 2-4 baris bergantian dengan nama pembicara ("Ibu: ...", "Gua: ..."), satu baris kosong, lalu punch: satu kalimat pendek tentang apa yang sebenarnya dirasa. Boleh bergaya chat (balasan pendek huruf kecil) kalau ceritanya lewat HP.',
  di_mulut_vs_di_hati: 'Satu orang, dua lapis, dengan label persis: baris "Di mulut: ..." lalu baris "Di hati: ..." (boleh dua pasang). Tanpa percakapan dengan orang lain. Baris "Di hati" adalah punch-nya.',
  momen_kecil: 'TANPA dialog dan tanpa label. Narasi satu adegan kecil (tindakan atau benda sehari-hari), 2-3 kalimat, satu baris kosong, lalu punch pendek yang membuka rasa di baliknya.',
  daftar: 'Satu baris judul berakhir titik dua, contoh "Tanda lo capek tapi bilang gapapa:", lalu tepat 3 poin bernomor "1) ...", "2) ...", "3) ..." yang pendek. Poin ketiga paling menusuk. Tanpa percakapan.'
};

function promptKonten_(jumlah, tipe, bahanTren, syarat) {
  var p = pengaturan_();
  var ped = pedoman_();
  var contohKinerja = ringkasKinerja_(5);
  var lalu = kontenSemua_().slice(-30).map(function (k) { return '- ' + String(k.quote).replace(/\n+/g, ' / '); }).join('\n');
  return [
    'Kamu penulis untuk akun Instagram i.hahihuheho: quote Gen Z Indonesia tentang hidup sehari-hari,',
    'dikelompokkan ke lima ekspresi tawa (HAHAHA, HIHIHI, HUHUHU, HEHEHE, HOHOHO) dan lima pilar.',
    '',
    'PEDOMAN GAYA (versi ' + ped.versi + ', wajib diikuti):',
    ped.teks,
    '',
    'TUGAS: tulis ' + jumlah + ' konten.',
    'Tiap konten HARUS berangkat dari hal yang lagi banyak dibahas orang (lihat BAHAN TREN di bawah kalau ada), lalu dibawa ke momen sehari-hari yang relatable di salah satu pilar.',
    'Jangan bikin konten yang cuma ngerti kalau orang ngikutin beritanya: trennya jadi pemicu rasa, bukan bahan lelucon tentang beritanya.',
    'Isi "insight" dengan alasan singkat kenapa konsep ini relevan sekarang (apa yang lagi dirasain/diomongin orang).',
    'RUMUS TIAP BENTUK (kolom bentuk harus cocok dengan format quote-nya):\n' + BENTUK.map(function (b) { return '- ' + b + ': ' + BENTUK_RUMUS[b]; }).join('\n'),
    'TUJUAN: konten yang bikin orang mau share/repost dan like, bukan memancing komentar. Jangan akhiri dengan pertanyaan ke penonton.',
    'Porsi bentuk dialog sekitar ' + Math.round(Number(String(p.rasio_dialog).replace(',', '.')) * 100) + '%, sisanya bentuk lain.',
    'Sebar pilar dan ekspresi serata mungkin. Quote maksimal 4 baris setup + 1 punch. Tiap baris (termasuk nama pembicara dan tanda kutip) maksimal ' + hurufPerBaris_(ukuranHuruf_()) + ' huruf supaya muat satu baris di gambar.',
    'Caption 1-2 kalimat santai yang melengkapi, bukan mengulang quote. Tagar persis satu.',
    'Kalau temanya menyentuh depresi atau keinginan menyakiti diri, ikuti aturan tema_depresi di pedoman.',
    syarat ? '\nPERMINTAAN KHUSUS DARI PEMILIK AKUN (WAJIB diikuti): ' + [syarat.ekspresi && ('ekspresi ' + syarat.ekspresi), syarat.konteks && ('pilar/konteks ' + syarat.konteks), syarat.bentuk && ('bentuk ' + syarat.bentuk + ' (ikuti rumus bentuk itu persis, jangan ditulis sebagai dialog biasa)')].filter(String).join(', ') + '.' : '',
    syarat && syarat.hindari ? '\nIDE DAN INSIGHT HARUS BEDA TOTAL dari konsep ini (yang sama cukup ekspresi, konteks, dan bentuknya):\n' + syarat.hindari : '',
    bahanTren ? '\nBAHAN TREN (topik — apa yang dibahas orang — sudut ide). Pakai sebagai pemicu ide, jangan menjiplak:\n' + bahanTren : '',
    contohKinerja ? '\nKONTEN YANG PALING PERFORM SEJAUH INI:\n' + contohKinerja : '',
    lalu ? '\nJANGAN mengulang ide konten yang sudah ada ini:\n' + lalu : ''
  ].join('\n');
}

// ====================== PEMBUATAN KONTEN ======================

/** Bahan tren yang masih segar (10 hari terakhir), yang belum dipakai didahulukan. */
function bahanTren_() {
  var batas = Utilities.formatDate(new Date(Date.now() - 10 * 86400000), TZ, 'yyyy-MM-dd');
  var v = sheet_('Riset').getDataRange().getDisplayValues().slice(1)
    .filter(function (r) { return r[0] && r[2] && String(r[0]).slice(0, 10) >= batas; });
  // Yang disimpan atau dibuang nggak dipakai otomatis. Yang belum dipakai didahulukan.
  v = v.filter(function (r) { return !/^(disimpan|dibuang)/.test(String(r[5])); });
  return v.filter(function (r) { return !r[5]; }).concat(v.filter(function (r) { return r[5]; })).slice(0, 15);
}

/** Bikin n draf konsep. Semua konsep berangkat dari tren/obrolan terkini (tab Riset, diisi AI + manual). */
function buatDraf(n, barisTren, syarat) {
  var p = pengaturan_();
  if (!n) {   // jatah mingguan: isi daftar konsep sampai pas 7 (posting_per_minggu), nggak numpuk
    var ada = kontenSemua_().filter(function (k) { return k.status === 'Draft' || k.status === 'Revisi'; }).length;
    n = Math.max(0, (+p.posting_per_minggu || 7) - ada);
    if (!n) { log_('buatDraf', 'INFO', 'Konsep udah ' + ada + ', nggak perlu nambah.'); return; }
  }
  var bahan = barisTren
    ? [sheet_('Riset').getRange(barisTren, 1, 1, 6).getDisplayValues()[0]]   // diajukan satu tren khusus
    : bahanTren_();
  if (!bahan.length) { try { cariTren(); } catch (e) { log_('buatDraf', 'WARN', 'Cari tren gagal: ' + e.message); } bahan = bahanTren_(); }
  var teksBahan = bahan.map(function (r) { return '- ' + r[2] + ' — ' + r[3] + (r[4] ? ' — sudut: ' + r[4] : ''); }).join('\n');
  var jadi = 0, dipakai = {}, tertaut = {};
  while (jadi < n) {                       // per 3 konsep supaya permintaan kecil dan hasil parsial tetap tersimpan
    var ambil = Math.min(3, n - jadi);
    var hasil = gemini_(promptKonten_(ambil, 'konsep', teksBahan, syarat), SKEMA_KONTEN);
    if (syarat) hasil.forEach(function (c) { if (syarat.ekspresi) c.ekspresi = syarat.ekspresi; if (syarat.konteks) c.pilar = syarat.konteks; if (syarat.bentuk) c.bentuk = syarat.bentuk; });
    simpanDraf_(hasil).forEach(function (c) {
      if (c.topik) { dipakai[c.topik] = 1; (tertaut[c.topik] = tertaut[c.topik] || []).push(c.id); }
      else if (barisTren) (tertaut['#baris'] = tertaut['#baris'] || []).push(c.id);
    });
    jadi += hasil.length;
  }
  var sh = sheet_('Riset'), v = sh.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) {
    var kunci = String(v[i][2]).trim().toLowerCase();
    var ids = (tertaut[kunci] || []).concat(barisTren && i + 1 === barisTren ? (tertaut['#baris'] || []) : []);
    if (!v[i][5] && (dipakai[kunci] || (barisTren && i + 1 === barisTren))) sh.getRange(i + 1, 6).setValue('dipakai ' + sekarang_());
    if (ids.length) sh.getRange(i + 1, 7).setValue([String(v[i][6] || '')].concat(ids).filter(String).join(','));   // konten yang lahir dari tren ini
  }
  if (n > 1) emailNotif_('Draf konsep siap dicek', n + ' konsep baru menunggu persetujuan.');
}
// Nama lama tetap ada supaya pemicu/antrian lama nggak error.
function buatEvergreen() { buatDraf(); }
function buatTren() { buatDraf(3); }

/** Cari tren otomatis: Google Trends Indonesia + Gemini (cari di Google), hasilnya masuk tab Riset dengan sumber "AI". */
function cariTren() {
  var trends = [];
  var baru = sheet_('Riset').getDataRange().getDisplayValues().slice(1).filter(function (r) { return r[0] && !r[5]; }).length;
  if (baru >= 12) { log_('cariTren', 'INFO', 'Tren yang belum dipakai udah ' + baru + ', cari baru dilewati.'); return 0; }
  try {
    var xml = UrlFetchApp.fetch('https://trends.google.com/trending/rss?geo=ID', { muteHttpExceptions: true }).getContentText();
    var items = XmlService.parse(xml).getRootElement().getChild('channel').getChildren('item');
    trends = items.slice(0, 25).map(function (it) { return it.getChildText('title'); });
  } catch (e) { log_('cariTren', 'WARN', 'Google Trends nggak kebaca: ' + e.message); }
  var prompt = [
    'Kamu periset tren untuk akun Instagram quote Gen Z Indonesia tentang hidup sehari-hari',
    '(pilar: ' + PILAR.join(', ') + ').',
    'Cari apa yang LAGI BANYAK DIBAHAS orang Indonesia, terutama Gen Z, dalam 7 hari terakhir: obrolan di X/TikTok/Instagram, momen musiman, berita yang bikin orang curhat.',
    trends.length ? 'Pencarian Google Trends Indonesia hari ini: ' + trends.join(', ') + '.' : '',
    'Pilih 4 topik yang bisa jadi bahan quote relatable soal hubungan, keluarga, kerja/kuliah, uang, atau diri sendiri.',
    'Hindari: politik praktis dan nama pejabat/politisi, SARA, bencana atau korban, gosip yang nyerang orang tertentu, hal yang cuma dimengerti fans.',
    'Topik harus sesuatu yang memang lagi rame minggu ini (spesifik, ada momennya), bukan tema umum yang selalu ada.',
    'Balas HANYA JSON array tanpa teks lain: [{"topik":"...","insight":"apa yang orang rasain/omongin, 1 kalimat","sudut":"ide sudut pandang relatable, 1 kalimat","sumber":"dari mana tahu, singkat"}]'
  ].filter(String).join('\n');
  var teks, pakaiSearch = true;
  var pr = PropertiesService.getScriptProperties();
  var lewatSearch = pr.getProperty('CARI_GOOGLE_GAGAL') && Date.now() - Number(pr.getProperty('CARI_GOOGLE_GAGAL')) < 7 * 86400000;
  try { if (lewatSearch) throw new Error('Google Search lagi dilewati (gagal minggu ini)'); teks = gemini_(prompt, null, true, [{ google_search: {} }]); }
  catch (e) {
    if (e.message === PESAN_KUOTA_HABIS) throw e;
    if (!lewatSearch) pr.setProperty('CARI_GOOGLE_GAGAL', String(Date.now()));   // jangan buang jatah Gemini tiap hari, coba lagi seminggu kemudian
    log_('cariTren', 'WARN', 'Cari pakai Google Search gagal, pakai Google Trends aja: ' + e.message.slice(0, 200));
    pakaiSearch = false;
    teks = gemini_(prompt, null, true);
  }
  var m = String(teks).match(/\[[\s\S]*\]/);
  if (!m) throw new Error('Hasil cari tren nggak kebaca: ' + String(teks).slice(0, 200));
  var hasil = JSON.parse(m[0]);
  var sh = sheet_('Riset');
  var ada = {}; sh.getDataRange().getDisplayValues().slice(1).slice(-60).forEach(function (r) { ada[String(r[2]).trim().toLowerCase()] = 1; });
  var baru = 0;
  hasil.forEach(function (h) {
    var t = String(h.topik || '').trim();
    if (!t || ada[t.toLowerCase()]) return;
    sh.appendRow([sekarang_(), 'AI' + (pakaiSearch ? ' · Google' : ' · Trends'), t, h.insight || '', (h.sudut || '') + (h.sumber ? ' (' + h.sumber + ')' : ''), '', '']);
    baru++;
  });
  log_('cariTren', 'INFO', baru + ' tren baru' + (pakaiSearch ? ' (pakai Google Search)' : ' (tanpa Google Search)'));
  return baru;
}

function simpanDraf_(hasil) {
  var siklus = siklusSekarang_(), dibuat = [];
  hasil.forEach(function (h) {
    var tipe = h.topik ? 'tren' : 'evergreen';   // cuma buat laporan, nggak dibedain di dashboard
    var o = {
      id: idBaru_(tipe === 'tren' ? 'T' : 'E'), siklus: siklus, tipe: tipe,
      pilar: h.pilar, ekspresi: h.ekspresi, bentuk: h.bentuk,
      // Kadang AI ngirim "\n" sebagai teks biasa, bukan baris baru: dirapikan di sini.
      quote: String(h.quote || '').replace(/\\n/g, '\n'), caption: h.caption, tagar: String(h.tagar || '').trim(), status: 'Draft',
      insight: h.insight || ''
    };
    // Sound dipilih saat visual dibuat (opsiSound_), berdasarkan isi quote.
    o.diperbarui = sekarang_();
    tambahKonten_(o);
    dibuat.push({ id: o.id, topik: String(h.topik || '').trim().toLowerCase() });
  });
  return dibuat;
}

/** Revisi satu konsep sesuai komentar (dipanggil dari dashboard). */
function revisiKonsep_(id, komentar, bentuk) {   // bentuk: nama bentuk, atau objek {ekspresi, konteks, bentuk}
  var k = kontenById_(id);
  var sy = (bentuk && typeof bentuk === 'object') ? bentuk : (bentuk ? { bentuk: bentuk } : null);
  var prompt = promptKonten_(1, 'konsep', '', sy) + (k.insight ? '\nInsight awal: ' + k.insight : '') + '\n\nREVISI konten ini:\n' + k.quote +
    '\nCaption: ' + k.caption + '\nPilar: ' + k.pilar + ', ekspresi: ' + k.ekspresi +
    '\n\nKomentar dari pemilik akun: ' + komentar + '\nPertahankan pilar dan ekspresi kecuali komentar meminta lain.';
  var h = gemini_(prompt, SKEMA_KONTEN)[0];
  if (sy && sy.pertahankanInsight && k.insight) h.insight = k.insight;
  if (sy) { if (sy.ekspresi) h.ekspresi = sy.ekspresi; if (sy.konteks) h.pilar = sy.konteks; if (sy.bentuk) h.bentuk = sy.bentuk; }
  var ubah = { pilar: h.pilar, ekspresi: h.ekspresi, bentuk: h.bentuk, quote: String(h.quote || '').replace(/\\n/g, '\n'), caption: h.caption,
    tagar: h.tagar, status: 'Draft', komentar_revisi: komentar, insight: h.insight || k.insight, png_url: '', mp4_url: '',
    sound_id: '', sound_judul: '', sound_artis: '', sound_preview: '', sound_opsi: '' };
  setKonten_(k._baris, ubah);
}

// ====================== SOUND (Meta Audio API) ======================

function graph_(path, params, method) {
  var p = pengaturan_();
  var base = 'https://graph.facebook.com/' + (p.versi_graph_api || 'v27.0') + '/';
  params = params || {};
  params.access_token = rahasia_('META_TOKEN');
  var opt = { method: method || 'get', muteHttpExceptions: true };
  var url = base + path;
  if (opt.method === 'get') {
    url += '?' + Object.keys(params).map(function (k) { return k + '=' + encodeURIComponent(params[k]); }).join('&');
  } else {
    opt.payload = params;
  }
  var res = UrlFetchApp.fetch(url, opt);
  var j = JSON.parse(res.getContentText() || '{}');
  if (j.error) throw new Error('Graph ' + path + ': ' + j.error.message);
  return j;
}

function daftarAudio_(j) {
  if (Array.isArray(j.audio)) return j.audio;
  return j.data || j.audios || j.results || [];
}

function normalSound_(a, asal) {
  return {
    id: a.id || a.audio_id,
    judul: a.title || a.name || '',
    artis: a.display_artist || a.artist || a.artist_name || '',
    durasi: a.duration_in_ms || a.duration || '',
    preview: a.on_platform_audio_preview_link || a.preview_url || a.audio_asset_uri || a.permalink || '',
    asal: asal
  };
}

/** Tarik daftar sound tren (tanpa kata kunci): lagu (music) dan potongan viral (original_sound). Simpan ke tab Sound. */
function tarikSoundTren() {
  var sh = sheet_('Sound'), tgl = sekarang_(), total = 0;
  [['music', 'tren'], ['original_sound', 'tren-potongan']].forEach(function (jenis) {
    try {
      var j = graph_('ig_audio', { audio_type: jenis[0], ig_user_id: rahasia_('IG_USER_ID') });
      var daftar = daftarAudio_(j);
      if (!daftar.length) log_('tarikSoundTren', 'WARN', jenis[0] + ' kosong: ' + JSON.stringify(j).slice(0, 500));
      daftar.forEach(function (a) {
        var s = normalSound_(a, jenis[1]);
        sh.appendRow([tgl, "'" + String(s.id), s.judul, s.artis, s.durasi, s.preview, s.asal]);
      });
      total += daftar.length;
    } catch (e) { log_('tarikSoundTren', 'WARN', jenis[0] + ': ' + e.message); }
  });
  return total;
}

/** Sound tren 7 hari terakhir (tarik ulang kalau belum ada), tanpa yang baru dipakai. */
function soundTren_() {
  var batas = Utilities.formatDate(new Date(Date.now() - 7 * 86400000), TZ, 'yyyy-MM-dd');
  var ambil = function () {
    return sheet_('Sound').getDataRange().getDisplayValues().slice(1)
      .filter(function (r) { return String(r[6]).indexOf('tren') === 0 && r[0] >= batas; });
  };
  var tren = ambil();
  if (!tren.some(function (r) { return r[6] === 'tren-potongan'; })) { try { tarikSoundTren(); } catch (e) { log_('tarikSoundTren', 'WARN', e.message); } tren = ambil(); }
  // Hindari lagu yang baru dipakai post lain (10 terakhir yang sudah dijadwalkan/tayang).
  var dipakai = kontenSemua_().filter(function (k) { return k.status === 'Tayang' || k.status === 'Siap tayang'; })
    .slice(-10).map(function (k) { return String(k.sound_id); });
  var lihat = {}, out = [];
  tren.forEach(function (r) {
    var m = String(r[5]).match(/audio\/(\d+)/);          // ID asli dari link (aman dari format angka)
    var id = m ? m[1] : String(r[1]);
    if (lihat[id] || dipakai.indexOf(id) >= 0) return;
    lihat[id] = 1;
    var dtk = Math.round(Number(String(r[4]).replace(/[^\d]/g, '')) / 1000) || 0;
    // Meta kadang nggak ngasih link dengar; link halaman audio IG bisa dibentuk dari ID-nya.
    out.push({ id: id, judul: r[2], artis: r[3], preview: r[5] || (id ? 'https://www.instagram.com/reels/audio/' + id + '/' : ''), jenis: r[6] === 'tren-potongan' ? 'potongan' : 'lagu', detik: dtk });
  });
  return out;
}

/**
 * 3 pilihan sound untuk satu konten. Hanya dari daftar sound TREN akun (bukan musik stok),
 * diurutkan Gemini berdasarkan konteks quote. Kalau Gemini gagal: 3 tren teratas.
 */
function opsiSound_(k, kecuali, petunjuk) {
  var tren = soundTren_().filter(function (t) { return (kecuali || []).indexOf(String(t.id)) < 0; });
  if (!tren.length) return [];
  try {
    tren = tren.filter(function (t) { return t.jenis === 'potongan'; }).concat(tren.filter(function (t) { return t.jenis !== 'potongan'; }));
    var daftar = tren.slice(0, 50).map(function (t, i) {
      return i + '. ' + t.judul + ' - ' + t.artis + ' [' + (t.jenis === 'potongan' ? 'potongan viral' : 'lagu penuh') + (t.detik ? ', ' + t.detik + ' dtk' : '') + ']';
    }).join('\n');
    var prompt = 'Kamu kurator sound Reels Instagram Indonesia untuk akun quote Gen Z "i.hahihuheho".\n' +
      'Konten:\nQuote: ' + k.quote + '\nCaption: ' + k.caption + '\nPilar: ' + k.pilar + '\nEkspresi: ' + k.ekspresi +
      ' (HAHAHA lucu lepas, HIHIHI gemes/salting, HUHUHU sedih/haru, HEHEHE canggung, HOHOHO licik/sok)\n\n' +
      'Daftar sound yang sedang tren di Instagram:\n' + daftar + '\n\n' +
      'PENTING: videonya cuma 6 detik dan Instagram selalu memutar sound dari DETIK PERTAMA. ' +
      'Jadi utamakan [potongan viral] (biasanya sudah dipotong di bagian paling nendang) dan yang durasinya pendek. ' +
      'Pilih [lagu penuh] hanya kalau lagu itu langsung masuk ke bagian yang dikenal tanpa intro panjang.\n' +
      'Pilih 3 nomor yang paling pas dengan suasana dan konteks quote. Utamakan lagu yang dikenal luas di Indonesia ' +
      'dan yang judul/liriknya nyambung dengan cerita. Hindari musik stok/instrumental generik kecuali tidak ada pilihan lain. ' +
      (petunjuk ? 'Permintaan khusus dari pemilik akun untuk pilihan kali ini: ' + petunjuk + '\n' : '') +
      'Alasan maksimal 12 kata, bahasa Indonesia santai.';
    var skema = { type: 'ARRAY', items: { type: 'OBJECT', properties: {
      nomor: { type: 'INTEGER' }, alasan: { type: 'STRING' } }, required: ['nomor', 'alasan'] } };
    var hasil = gemini_(prompt, skema, true), out = [], pakai = {};
    hasil.forEach(function (h) {
      var t = tren[h.nomor];
      if (t && !pakai[t.id] && out.length < 3) { pakai[t.id] = 1; t.alasan = h.alasan; out.push(t); }
    });
    if (out.length) return out;
    log_('opsiSound_', 'WARN', (k.id || '') + ': jawaban Gemini tidak terpakai, pakai 3 tren teratas: ' + JSON.stringify(hasil).slice(0, 300));
  } catch (e) { log_('opsiSound_', 'WARN', (k.id || '') + ': Gemini gagal, pakai 3 tren teratas: ' + e.message); }
  return tren.slice(0, 3).map(function (t) {
    t.alasan = 'AI lagi nggak bisa dipakai, ini cuma urutan tren (belum dicocokin sama isi quote' + (petunjuk ? ' dan arahan lo' : '') + ')';
    t.tanpaAI = true; return t;
  });
}

/** Isi sound_opsi dan pasang pilihan pertama sebagai sound default. */
function pasangOpsiSound_(k, kecuali, petunjuk) {
  var opsi = opsiSound_(k, kecuali, petunjuk);
  if (!opsi.length) { log_('opsiSound_', 'WARN', k.id + ': tidak ada sound tren'); return null; }
  var s = opsi[0];
  var ubah = { sound_opsi: JSON.stringify(opsi), sound_id: s.id, sound_judul: s.judul, sound_artis: s.artis, sound_preview: s.preview };
  setKonten_(k._baris, ubah);
  return ubah;
}

// ====================== RENDER VISUAL ======================

/** Bungkus teks per baris maksimal N karakter, tanpa kata yatim di baris terakhir. */
function bungkus_(teks, maks) {
  // Nama pembicara ("Manajer:") selalu satu baris dengan kata pertama kalimatnya.
  var asli = String(teks).split(/\s+/).filter(String), kata = [];
  for (var i = 0; i < asli.length; i++) {
    if (/:$/.test(asli[i]) && i + 1 < asli.length) { kata.push(asli[i] + ' ' + asli[i + 1]); i++; } else kata.push(asli[i]);
  }
  var utuh = kata.join(' ');
  if (utuh.length <= maks) return utuh;
  // Cukup dua baris: cari titik patah yang bikin dua baris sepanjang mungkin sama (rapi, nggak ada kata yatim).
  if (utuh.length <= 2 * maks) {
    var terbaik = null;
    for (var t = 1; t < kata.length; t++) {
      var a = kata.slice(0, t).join(' '), b = kata.slice(t).join(' ');
      if (a.length > maks || b.length > maks) continue;
      var skor = Math.max(a.length, b.length);
      if (!terbaik || skor < terbaik.skor) terbaik = { skor: skor, teks: a + '\u000b' + b };
    }
    if (terbaik) return terbaik.teks;
  }
  // Lebih dari dua baris: isi tiap baris sepenuh mungkin.
  var baris = [], cur = '';
  kata.forEach(function (w) {
    var c = cur ? cur + ' ' + w : w;
    if (c.length <= maks) cur = c; else { if (cur) baris.push(cur); cur = w; }
  });
  if (cur) baris.push(cur);
  return baris.join('\u000b'); // \u000b = ganti baris tanpa paragraf baru di Slides
}

/** Dialog: sedapat mungkin satu baris; kalau kepanjangan, lanjut ke baris berikutnya (nama pembicara tetap sebaris dengan kata pertamanya). */
function bungkusDialog_(l, maks) {
  return l.length <= maks ? l : bungkus_(l, maks);
}

/** Ukuran huruf quote: sama untuk semua posting (Pengaturan "ukuran_huruf", default 26pt). */
function ukuranHuruf_() {
  var u = Number(pengaturan_().ukuran_huruf);
  return (u >= 18 && u <= 40) ? u : TEKS.ukuranPt;
}

/** Berapa huruf muat satu baris di kotak quote (lebar 88% halaman 810pt, Space Mono ~0,62 em per huruf). */
function hurufPerBaris_(ukuran, lebarKotakPt) {
  return Math.floor(((lebarKotakPt || 810 * 0.88) - 14.4) / (0.62 * ukuran));
}

/** Bikin PNG 1080x1350 untuk satu konten, simpan ke Drive, kirim ke GitHub. */

function renderVisual_(id) {
  var k = kontenById_(id);
  var p = pengaturan_();
  log_('renderVisual_', 'INFO', id + ': mulai, pilih sound');
  // Pilihan lagu cukup dibuat sekali; bikin ulang gambar tidak perlu nunggu Gemini lagi.
  if (!k.sound_opsi) { try { pasangOpsiSound_(k); } catch (e) { log_('opsiSound_', 'WARN', e.message); } }
  log_('renderVisual_', 'INFO', id + ': sound beres, bikin gambar');
  var idx = EKSPRESI.indexOf(k.ekspresi);
  if (idx < 0) throw new Error('Ekspresi tidak dikenal: ' + k.ekspresi);

  var folder = folderRender_();
  var salinan = DriveApp.getFileById(p.template_slides_id).makeCopy('render-' + id, folder);
  var pres = SlidesApp.openById(salinan.getId());
  var slides = pres.getSlides();
  for (var i = slides.length - 1; i >= 0; i--) if (i !== idx) slides[i].remove();
  var slide = pres.getSlides()[0];

  // Kotak quote = kotak teks yang paling tinggi di slide
  var kotak = slide.getShapes().filter(function (s) { return s.getShapeType() === SlidesApp.ShapeType.TEXT_BOX; })
    .sort(function (a, b) { return b.getHeight() - a.getHeight(); })[0];

  var bagian = String(k.quote).replace(/"([^"\n]*)"/g, '\u201C$1\u201D').split(/\n\s*\n/);
  var setup = bagian.length > 1 ? bagian.slice(0, -1).join('\n') : '';
  var punch = bagian[bagian.length - 1];
  // Lebarkan kotak teks: margin kiri-kanan 6% (masih aman untuk potongan grid profil 3:4 yang ~3% per sisi).
  var lebarHal = pres.getPageWidth();
  kotak.setLeft(lebarHal * 0.06).setWidth(lebarHal * 0.88);
  // Ukuran huruf selalu sama; kapasitas huruf per baris dihitung dari lebar kotak.
  var ukuran = ukuranHuruf_();
  var maks = hurufPerBaris_(ukuran, kotak.getWidth());
  var barisSetup = setup ? setup.split('\n').map(function (l) { return l.trim(); }).filter(String) : [];
  var paraSetup = barisSetup.map(function (l) { return bungkusDialog_(l, maks); });
  // Punch: tiap baris sesuai penulisan di konsep tetap baris sendiri; hanya yang kepanjangan yang dipatah.
  var paraPunch = punch.split('\n').map(function (l) { return l.trim(); }).filter(String)
    .map(function (l) { return bungkus_(l, maks); }).join('\u000b');

  // Blok teks diletakkan di tengah: lebar kotak = baris terpanjang, jarak kiri = jarak kanan.
  var semuaBaris = paraSetup.concat([paraPunch]).join('\n').split(/[\n\u000b]/);
  var terpanjang = Math.max.apply(null, semuaBaris.map(function (l) { return l.length; }));
  var lebarBlok = Math.min(terpanjang * 0.62 * ukuran + 14.4 + 6, lebarHal * 0.88);
  // +15pt: kotak sengaja sedikit lebih lebar dari teks (biar nggak patah sendiri), jadi geser kanan supaya ruang kiri = kanan (diukur dari hasil render).
  kotak.setLeft((lebarHal - lebarBlok) / 2 + 15).setWidth(lebarBlok);

  var tr = kotak.getText();
  tr.setText(paraSetup.concat([paraPunch]).join('\n'));
  tr.getTextStyle().setFontFamily(p.font || 'Space Mono').setFontSize(ukuran).setBold(false)
    .setForegroundColor(p.warna_teks || '#F3EFE7');
  var paras = tr.getParagraphs();
  var akhir = paras[paras.length - 1];
  akhir.getRange().getTextStyle().setBold(true);
  paras.forEach(function (pr) { pr.getRange().getParagraphStyle().setSpaceAbove(0); });
  if (paras.length > 1) akhir.getRange().getParagraphStyle().setSpaceAbove(TEKS.jarakPunchPt);
  pres.saveAndClose();

  // Ekspor PNG lewat thumbnail Slides (lebar 1600px, nanti diskalakan ffmpeg ke 1080)
  var pageId = SlidesApp.openById(salinan.getId()).getSlides()[0].getObjectId();
  var png = UrlFetchApp.fetch('https://docs.google.com/presentation/d/' + salinan.getId() +
    '/export/png?pageid=' + pageId, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } })
    .getBlob().setName(id + '.png');
  var filePng = folder.createFile(png);
  salinan.setTrashed(true);

  // Gambar dulu dicek di dashboard ("Cek gambar"); video baru dibikin setelah gambar disetujui.
  var masih = kontenById_(id).status === 'Antre visual';   // kalau dibatalkan selagi diproses, jangan timpa
  setKonten_(k._baris, masih ? { png_url: filePng.getUrl(), mp4_url: '', status: 'Cek gambar', error: '' }
    : { png_url: filePng.getUrl(), mp4_url: '' });
  log_('renderVisual_', 'INFO', id + ': gambar jadi, menunggu dicek');
  return filePng.getId();
}

/** Gambar disetujui: langsung ke "Visual siap" (pilih lagu & jadwal). Tidak ada yang naik ke GitHub dulu. */
function kirimVideo_(id) {
  var k = kontenById_(id);
  if (!String(k.png_url).match(/[-\w]{25,}/)) throw new Error('Gambar belum ada');
  setKonten_(k._baris, { mp4_url: '', status: 'Visual siap', error: '' });
}

/** Naikkan PNG ke GitHub supaya dirender jadi video. Dipanggil mepet jam tayang saja (privasi: file publik sesingkat mungkin). */
function kirimVideoGithub_(k) {
  var m = String(k.png_url).match(/[-\w]{25,}/);
  if (!m) throw new Error('Gambar belum ada');
  var bytes = DriveApp.getFileById(m[0]).getBlob().getBytes();
  var berkas = k.id + '-' + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss');
  kirimKeGithub_('png/' + berkas + '.png', bytes, 'png ' + berkas);
  var repo = rahasia_('GITHUB_REPO').split('/');
  var mp4 = 'https://' + repo[0].toLowerCase() + '.github.io/' + repo[1] + '/mp4/' + berkas + '.mp4';
  setKonten_(k._baris, { mp4_url: mp4 });
  k.mp4_url = mp4;
  return mp4;
}

/** "Siap tayang" yang jadwalnya <= 45 menit lagi: naikkan file ke GitHub sekarang (sebelumnya tidak ada di sana). */
function siapkanVideoTayang_() {
  kontenSemua_().forEach(function (k) {
    if (k.status !== 'Siap tayang' || k.mp4_url) return;
    var w = waktuJadwal_(k.jadwal);
    if (!w || w.getTime() - Date.now() > 45 * 60000) return;
    try { kirimVideoGithub_(k); log_('siapkanVideoTayang_', 'INFO', k.id + ' naik ke GitHub untuk dirender'); }
    catch (e) { log_('siapkanVideoTayang_', 'WARN', k.id + ': ' + e.message); }
  });
}

/** Pastikan video bisa diakses Instagram sebelum terbit; kalau belum ada, naikkan dan tunggu maks ~3 menit. */
function pastikanVideo_(k) {
  if (!k.mp4_url) kirimVideoGithub_(k);
  for (var i = 0; i < 9; i++) {
    var r = UrlFetchApp.fetch(k.mp4_url, { method: 'get', muteHttpExceptions: true, followRedirects: true, headers: { Range: 'bytes=0-1' } });
    if (r.getResponseCode() === 200 || r.getResponseCode() === 206) return;
    Utilities.sleep(20000);
  }
  throw new Error('Video belum siap di GitHub (render belum selesai).');
}

/** Cek video lebih sering (tiap 2 menit, maks 10x) setelah gambar dikirim, tanpa nunggu siklus 15 menit. */
function jadwalkanCekVideo_(menit) {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'cekVideoSegera') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('cekVideoSegera').timeBased().after(menit * 60 * 1000).create();
}

function cekVideoSegera() {
  var pr = PropertiesService.getScriptProperties();
  var sisa = Number(pr.getProperty('CEK_VIDEO_SISA') || 0) - 1;
  cekVideo();
  var masihAda = kontenSemua_().some(function (k) { return k.status === 'Konsep OK'; });
  if (masihAda && sisa > 0) { pr.setProperty('CEK_VIDEO_SISA', String(sisa)); jadwalkanCekVideo_(2); }
  else {
    pr.deleteProperty('CEK_VIDEO_SISA');
    ScriptApp.getProjectTriggers().forEach(function (t) {
      if (t.getHandlerFunction() === 'cekVideoSegera') ScriptApp.deleteTrigger(t);
    });
  }
}

/** Folder utama di Drive: "i.hahihuheho Studio" berisi Sistem, Gambar/bulan, Video/bulan, Laporan. */
function subFolder_(induk, nama) {
  var it = induk.getFoldersByName(nama);
  return it.hasNext() ? it.next() : induk.createFolder(nama);
}
function folderStudio_() {
  var pr = PropertiesService.getScriptProperties();
  var id = pr.getProperty('FOLDER_STUDIO');
  if (id) { try { var f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  var f2 = subFolder_(DriveApp.getRootFolder(), 'i.hahihuheho Studio');
  pr.setProperty('FOLDER_STUDIO', f2.getId());
  return f2;
}
function folderBulan_(jenis, tanggal) {
  var bln = Utilities.formatDate(tanggal || new Date(), TZ, 'yyyy-MM');
  return subFolder_(subFolder_(folderStudio_(), jenis), bln);
}
function folderRender_() { return folderBulan_('Gambar'); }

/** Sekali jalan: kumpulkan Sheet, template, gambar lama ke folder Studio. */
function rapikanDrive_() {
  var pr = PropertiesService.getScriptProperties();
  if (pr.getProperty('DRIVE_RAPI') === '1') return;
  var studio = folderStudio_();
  var sistem = subFolder_(studio, 'Sistem');
  subFolder_(studio, 'Laporan'); subFolder_(studio, 'Video');
  DriveApp.getFileById(SpreadsheetApp.getActiveSpreadsheet().getId()).moveTo(sistem);
  var tpl = DriveApp.getFileById(pengaturan_().template_slides_id);
  var induk = tpl.getParents().next();
  tpl.moveTo(sistem);
  var it = induk.getFoldersByName('render'), n = 0;
  while (it.hasNext()) {
    var fr = it.next(), fs = fr.getFiles();
    while (fs.hasNext()) { var f = fs.next(); f.moveTo(folderBulan_('Gambar', f.getDateCreated())); n++; }
    fr.setTrashed(true);
  }
  pr.setProperty('DRIVE_RAPI', '1');
  log_('rapikanDrive_', 'INFO', 'Drive dirapikan: Sheet, template, ' + n + ' gambar lama dipindah ke i.hahihuheho Studio');
}

/** Simpan salinan video ke Drive (Video/bulan) sebelum file GitHub dihapus. true kalau sudah tersimpan. */
function arsipVideo_(k, url) {
  var folder = folderBulan_('Video');
  var nama = k.id + '.mp4';
  if (folder.getFilesByName(nama).hasNext()) return true;
  var r = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
  if (r.getResponseCode() !== 200) return false;
  folder.createFile(r.getBlob().setName(nama));
  return true;
}

function kirimKeGithub_(path, bytes, pesan) {
  var repo = rahasia_('GITHUB_REPO');
  var url = 'https://api.github.com/repos/' + repo + '/contents/' + path;
  var head = { Authorization: 'Bearer ' + rahasia_('GITHUB_TOKEN'), Accept: 'application/vnd.github+json' };
  var galat;
  // Apps Script kadang gagal konek sesaat ("Address unavailable"): coba sampai 4x.
  for (var i = 0; i < 4; i++) {
    if (i) Utilities.sleep(2000 * i);
    try {
      var sha;
      var cek = UrlFetchApp.fetch(url, { headers: head, muteHttpExceptions: true });
      if (cek.getResponseCode() === 200) sha = JSON.parse(cek.getContentText()).sha;
      var body = { message: pesan, content: Utilities.base64Encode(bytes) };
      if (sha) body.sha = sha;
      var res = UrlFetchApp.fetch(url, { method: 'put', headers: head, contentType: 'application/json',
        payload: JSON.stringify(body), muteHttpExceptions: true });
      if (res.getResponseCode() < 300) return;
      galat = new Error('GitHub ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 300));
      if (res.getResponseCode() < 500) throw galat;   // salah permintaan: jangan diulang
    } catch (e) { galat = e; if (/GitHub 4\d\d/.test(String(e.message))) throw e; }
  }
  throw galat;
}

/** Cek apakah MP4 sudah bisa diakses publik; kalau sudah, konten pindah ke Gate 2. */
function cekVideo() {
  kontenSemua_().forEach(function (k) {
    if (k.status !== 'Konsep OK' || !k.mp4_url) return;
    var r = UrlFetchApp.fetch(k.mp4_url, { method: 'get', muteHttpExceptions: true, followRedirects: true,
      headers: { Range: 'bytes=0-1' } });
    if (r.getResponseCode() === 200 || r.getResponseCode() === 206) {
      setKonten_(k._baris, { status: 'Visual siap' });
      emailNotif_('Visual siap dicek', 'Video untuk ' + k.id + ' sudah jadi dan menunggu persetujuan (Gate 2).');
    }
  });
}

// ====================== JADWAL & PUBLISH ======================

/** Cari tanggal kosong berikutnya mulai besok, satu posting per hari, di jam_tayang. */
function jadwalBerikut_() {
  var p = pengaturan_();
  var jam = (p.jam_tayang || '19:00').split(':');
  var terpakai = {};
  kontenSemua_().forEach(function (k) {
    if (k.jadwal && ['Siap tayang', 'Tayang'].indexOf(k.status) >= 0)
      { var w = waktuJadwal_(k.jadwal); if (w) terpakai[Utilities.formatDate(w, TZ, 'yyyy-MM-dd')] = 1; }
  });
  for (var d = 1; d < 60; d++) {
    var t = new Date(Date.now() + d * 86400000);
    var kunci = Utilities.formatDate(t, TZ, 'yyyy-MM-dd');
    if (!terpakai[kunci]) return kunci + ' ' + jam[0] + ':' + jam[1];
  }
  throw new Error('Tidak ada slot jadwal kosong 60 hari ke depan.');
}

function waktuJadwal_(teks) {
  if (teks instanceof Date) return teks;
  var m = String(teks).match(/(\d{4})-(\d{1,2})-(\d{1,2})[ T](\d{1,2}):(\d{2})/);
  if (!m) return null;
  var dua = function (x) { return ('0' + x).slice(-2); };
  return new Date(m[1] + '-' + dua(m[2]) + '-' + dua(m[3]) + 'T' + dua(m[4]) + ':' + m[5] + ':00+07:00');
}

/** Masukkan pekerjaan bikin draf ke antrian; dikerjakan di belakang dan diulang sampai berhasil. */
function antre_(jenis) {
  var pr = PropertiesService.getScriptProperties();
  pr.setProperty('ANTRIAN_' + jenis, '0');
  ScriptApp.newTrigger('kerjakanAntrian').timeBased().after(60 * 1000).create();
}

function kerjakanAntrian() {
  var pr = PropertiesService.getScriptProperties();
  ['draf', 'drafKecil', 'draf1', 'evergreen', 'tren'].forEach(function (jenis) {
    var coba = pr.getProperty('ANTRIAN_' + jenis);
    if (coba === null) return;
    try {
      if (jenis === 'draf') buatDraf(); else if (jenis === 'drafKecil') buatDraf(3); else if (jenis === 'draf1') buatDraf(1); else if (jenis === 'evergreen') buatEvergreen(); else buatTren();
      pr.deleteProperty('ANTRIAN_' + jenis);
    } catch (e) {
      if (e.message === PESAN_KUOTA_HABIS) return;   // tunggu kuota reset, jangan dihitung percobaan gagal
      var n = Number(coba) + 1;
      log_('kerjakanAntrian', 'WARN', jenis + ' percobaan ' + n + ': ' + e.message);
      if (n >= 8) { pr.deleteProperty('ANTRIAN_' + jenis); emailNotif_('Draf ' + jenis + ' gagal dibuat', 'Sudah dicoba 8 kali selama ~2 jam. Error terakhir: ' + e.message); }
      else pr.setProperty('ANTRIAN_' + jenis, String(n));
    }
  });
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'kerjakanAntrian' && t.getTriggerSource() === ScriptApp.TriggerSource.CLOCK &&
        pr.getProperty('ANTRIAN_draf') === null && pr.getProperty('ANTRIAN_drafKecil') === null && pr.getProperty('ANTRIAN_draf1') === null && pr.getProperty('ANTRIAN_evergreen') === null && pr.getProperty('ANTRIAN_tren') === null) ScriptApp.deleteTrigger(t);
  });
}

/** Kerjakan konsep berstatus "Antre visual" di belakang layar (dipanggil pemicu sekali jalan + cekTayang). */
function kerjakanVisual() {
  var kunci = LockService.getScriptLock();
  if (!kunci.tryLock(1000)) return;
  var mulai = Date.now();
  try {
    kontenSemua_().forEach(function (k) {
      if (k.status !== 'Antre visual' || Date.now() - mulai > 240000) return;
      try { renderVisual_(k.id); }
      catch (e) {
        setKonten_(k._baris, { status: 'Draft', error: 'Visual gagal: ' + e.message });
        log_('kerjakanVisual', 'ERROR', k.id + ': ' + e.message);
        emailNotif_('Visual gagal dibuat', k.id + ': ' + e.message);
      }
    });
  } finally {
    kunci.releaseLock();
    ScriptApp.getProjectTriggers().forEach(function (t) {
      if (t.getHandlerFunction() === 'kerjakanVisual') ScriptApp.deleteTrigger(t);
    });
  }
}

/** Jalan tiap 15 menit: terbitkan konten yang jadwalnya sudah lewat. */
/** Hapus file video/gambar di GitHub 15 menit setelah postingan tayang (Instagram sudah punya salinannya). Semua versi lama konten itu ikut dihapus. */
function bersihkanFileTayang_() {
  var repo = rahasia_('GITHUB_REPO');
  var head = { Authorization: 'Bearer ' + rahasia_('GITHUB_TOKEN'), Accept: 'application/vnd.github+json' };
  var peta = {};
  kontenSemua_().forEach(function (k) { peta[k.id] = k; });
  var tahan = { 'Siap tayang': 1, 'Konsep OK': 1, 'Gagal': 1 };   // masih dibutuhkan untuk terbit / coba lagi
  var dihapus = {}, gagal = false;
  ['png', 'mp4'].forEach(function (f) {
    var r = UrlFetchApp.fetch('https://api.github.com/repos/' + repo + '/contents/' + f, { headers: head, muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) return;
    JSON.parse(r.getContentText()).forEach(function (x) {
      var nama = x.name.replace(/\.(png|mp4)$/, '');
      var k = peta[nama] || peta[nama.replace(/-\d{12}$/, '')];
      if (!k || tahan[k.status]) return;
      var w = waktuJadwal_(k.diperbarui);
      if (!w || Date.now() - w.getTime() < 15 * 60 * 1000) return;   // jeda 15 menit
      if (f === 'mp4' && k.status === 'Tayang') {   // simpan salinan di Drive dulu
        var aman = false;
        try { aman = arsipVideo_(k, x.download_url || ('https://raw.githubusercontent.com/' + repo + '/main/mp4/' + x.name)); } catch (e) { log_('arsipVideo_', 'WARN', k.id + ': ' + e.message); }
        if (!aman) { gagal = true; return; }
      }
      var d = UrlFetchApp.fetch('https://api.github.com/repos/' + repo + '/contents/' + f + '/' + x.name, {
        method: 'delete', headers: head, contentType: 'application/json', muteHttpExceptions: true,
        payload: JSON.stringify({ message: 'hapus file ' + k.id + ' (' + k.status + ')', sha: x.sha }) });
      if (d.getResponseCode() < 300 || d.getResponseCode() === 404) dihapus[k.id] = (dihapus[k.id] || 0) + 1; else gagal = true;
    });
  });
  Object.keys(dihapus).forEach(function (id) {
    var k = peta[id];
    if (k.status !== 'Tayang' && k.mp4_url) setKonten_(k._baris, { mp4_url: '' });
    log_('bersihkanFileTayang_', 'INFO', id + ': ' + dihapus[id] + ' file dihapus dari GitHub (' + k.status + ')');
  });
  if (gagal) log_('bersihkanFileTayang_', 'WARN', 'sebagian file gagal dihapus, dicoba lagi nanti');
}

function cekTayang() {
  // Terbitkan dulu yang sudah jatuh tempo, baru kerjaan lain yang lama (bikin draf, render).
  try { siapkanVideoTayang_(); } catch (e) { log_('siapkanVideoTayang_', 'WARN', e.message); }
  terbitkanJatuhTempo_(0);
  var pr = PropertiesService.getScriptProperties();
  if (pr.getProperty('ANTRIAN_draf') !== null || pr.getProperty('ANTRIAN_drafKecil') !== null || pr.getProperty('ANTRIAN_draf1') !== null || pr.getProperty('ANTRIAN_evergreen') !== null || pr.getProperty('ANTRIAN_tren') !== null) kerjakanAntrian();
  if (kontenSemua_().some(function (k) { return k.status === 'Antre visual'; })) kerjakanVisual();
  cekVideo();
  terbitkanJatuhTempo_(0);
  try { rapikanDrive_(); } catch (e) { log_('rapikanDrive_', 'WARN', e.message); }
  try { bersihkanFileTayang_(); } catch (e) { log_('bersihkanFileTayang_', 'WARN', e.message); }
  pasangPemicuTayang_();
}

/** Dipanggil pemicu sekali jalan, 3 menit sebelum jadwal, supaya posting naik tepat waktu. */
function tayangTepat() {
  try { siapkanVideoTayang_(); } catch (e) { log_('siapkanVideoTayang_', 'WARN', e.message); }
  terbitkanJatuhTempo_(4);
  pasangPemicuTayang_();
}

var MAJU_MENIT = 3;   // container IG disiapkan 3 menit sebelum jadwal

/** Pasang satu pemicu untuk jadwal "Siap tayang" terdekat (kalau sudah lewat: 1 menit lagi). */
function pasangPemicuTayang_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'tayangTepat') ScriptApp.deleteTrigger(t);
  });
  var kini = Date.now(), terdekat = null;
  kontenSemua_().forEach(function (k) {
    if (k.status !== 'Siap tayang') return;
    var w = waktuJadwal_(k.jadwal);
    if (w && (!terdekat || w < terdekat)) terdekat = w;
  });
  if (!terdekat) return;
  var kapan = Math.max(terdekat.getTime() - MAJU_MENIT * 60000, kini + 60000);
  ScriptApp.newTrigger('tayangTepat').timeBased().at(new Date(kapan)).create();
}

/** Terbitkan semua "Siap tayang" yang jadwalnya sudah lewat atau tinggal <= majuMenit menit lagi. */
function terbitkanJatuhTempo_(majuMenit) {
  var kunci = LockService.getScriptLock();
  if (!kunci.tryLock(5000)) return;   // ada proses lain yang lagi menerbitkan
  try {
    var batas = new Date(Date.now() + majuMenit * 60000);
    kontenSemua_().forEach(function (k) {
      if (k.status !== 'Siap tayang') return;
      var w = waktuJadwal_(k.jadwal);
      if (!w || w > batas) return;
      try { terbitkan_(k, w); }
      catch (e) {
        setKonten_(k._baris, { status: 'Gagal', error: e.message });
        log_('terbitkan_', 'ERROR', k.id + ': ' + e.message);
        emailNotif_('Posting gagal', k.id + ' gagal terbit: ' + e.message);
      }
    });
  } finally { kunci.releaseLock(); }
}

function terbitkan_(k, waktu) {
  pastikanVideo_(k);
  var p = pengaturan_();
  var ig = rahasia_('IG_USER_ID');
  var caption = k.caption + (k.tagar ? '\n\n' + k.tagar : '');
  var params = { media_type: 'REELS', video_url: k.mp4_url, caption: caption,
    share_to_feed: String(p.share_to_feed).toUpperCase() === 'TRUE' ? 'true' : 'false' };
  if (k.sound_id) params.audio_configuration = JSON.stringify({ audio_id: String(k.sound_id),
    audio_volume: Number(p.volume_sound || 100), video_volume: Number(p.volume_video || 0) });
  var c = graph_(ig + '/media', params, 'post');
  setKonten_(k._baris, { creation_id: c.id });

  // Tunggu container selesai diproses (maksimal ~5 menit, cek tiap 30 detik)
  var status = '';
  for (var i = 0; i < 10; i++) {
    Utilities.sleep(30000);
    status = graph_(c.id, { fields: 'status_code,status' }).status_code;
    if (status === 'FINISHED') break;
    if (status === 'ERROR' || status === 'EXPIRED') throw new Error('Container ' + status);
  }
  if (status !== 'FINISHED') throw new Error('Container belum selesai setelah 5 menit (' + status + ')');
  // Video sudah siap duluan: tunggu sampai menit jadwal biar naiknya pas.
  if (waktu) { var sisa = waktu.getTime() - Date.now(); if (sisa > 0) Utilities.sleep(Math.min(sisa, 4 * 60000)); }

  var m = graph_(ig + '/media_publish', { creation_id: c.id }, 'post');
  var info = graph_(m.id, { fields: 'permalink' });
  setKonten_(k._baris, { status: 'Tayang', ig_media_id: m.id, permalink: info.permalink || '', error: '' });
  log_('terbitkan_', 'INFO', k.id + ' tayang ' + (info.permalink || m.id));
}

// ====================== PERFORMA ======================

/** Tiap Senin: tarik insight semua konten yang sudah tayang + jumlah follower. */
function tarikPerforma() {
  var tgl = sekarang_(), sh = sheet_('Performa');
  var metrik = 'views,reach,likes,comments,shares,saved,reposts';
  kontenSemua_().forEach(function (k) {
    if (k.status !== 'Tayang' || !k.ig_media_id) return;
    try {
      var j = graph_(k.ig_media_id + '/insights', { metric: metrik });
      var nilai = {};
      (j.data || []).forEach(function (d) { nilai[d.name] = d.values && d.values[0] ? d.values[0].value : (d.total_value ? d.total_value.value : ''); });
      sh.appendRow([tgl, k.id, k.ig_media_id, k.ekspresi, k.pilar, k.tipe, k.bentuk].concat(
        metrik.split(',').map(function (m) { return nilai[m] !== undefined ? nilai[m] : ''; })));
    } catch (e) { log_('tarikPerforma', 'WARN', k.id + ': ' + e.message); }
  });
  var f = graph_(rahasia_('IG_USER_ID'), { fields: 'followers_count' });
  sheet_('Follower').appendRow([Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), f.followers_count]);
}

/** Data performa terbaru per konten (baris tarikan terakhir). */
function performaTerakhir_() {
  var v = sheet_('Performa').getDataRange().getValues().slice(1);
  var o = {};
  v.forEach(function (r) {
    if (!r[1]) return;
    o[r[1]] = { id: r[1], ekspresi: r[3], pilar: r[4], tipe: r[5], bentuk: r[6], views: +r[7] || 0, reach: +r[8] || 0,
      likes: +r[9] || 0, comments: +r[10] || 0, shares: +r[11] || 0, saved: +r[12] || 0, reposts: +r[13] || 0 };
  });
  return Object.keys(o).map(function (k) { return o[k]; });
}

function ringkasKinerja_(n) {
  var data = performaTerakhir_();
  if (!data.length) return '';
  var peta = {};
  kontenSemua_().forEach(function (k) { peta[k.id] = k; });
  return data.sort(function (a, b) { return (b.shares + b.saved) - (a.shares + a.saved); }).slice(0, n)
    .map(function (d) { var k = peta[d.id] || {}; return '- ' + String(k.quote || '').replace(/\n+/g, ' / ') +
      ' (share ' + d.shares + ', save ' + d.saved + ')'; }).join('\n');
}

// ====================== LAPORAN DUA MINGGUAN ======================

function rata_(arr, f) { return arr.length ? arr.reduce(function (s, x) { return s + f(x); }, 0) / arr.length : 0; }

function kelompok_(data, kunci, daftar) {
  return daftar.map(function (nama) {
    var g = data.filter(function (d) { return d[kunci] === nama; });
    return { nama: nama, n: g.length, views: Math.round(rata_(g, function (x) { return x.views; })),
      ss: Math.round(rata_(g, function (x) { return x.shares + x.saved; })) };
  });
}

/** Bikin laporan Slides 6 halaman untuk siklus yang baru selesai. */
function buatLaporan() {
  var data = performaTerakhir_();
  if (!data.length) { log_('buatLaporan', 'INFO', 'Belum ada data performa.'); return; }
  var peta = {}; kontenSemua_().forEach(function (k) { peta[k.id] = k; });
  var fol = sheet_('Follower').getDataRange().getValues().slice(1);
  var delta = fol.length > 1 ? fol[fol.length - 1][1] - fol[Math.max(0, fol.length - 3)][1] : 0;

  var top = data.slice().sort(function (a, b) { return (b.shares + b.saved) - (a.shares + a.saved); }).slice(0, 5);
  var eks = kelompok_(data, 'ekspresi', EKSPRESI);
  var pil = kelompok_(data, 'pilar', PILAR);
  var tip = kelompok_(data, 'tipe', ['evergreen', 'tren']);
  var total = { posting: data.length, views: data.reduce(function (s, x) { return s + x.views; }, 0),
    ss: data.reduce(function (s, x) { return s + x.shares + x.saved; }, 0) };

  var angka = JSON.stringify({ total: total, follower_bertambah: delta, top: top.map(function (t) {
    return { quote: (peta[t.id] || {}).quote, shares: t.shares, saved: t.saved, views: t.views }; }),
    ekspresi: eks, pilar: pil, tipe: tip });
  var analisa = gemini_('Kamu analis konten Instagram untuk akun quote Gen Z i.hahihuheho. Dari angka berikut, tulis ' +
    'analisa singkat bahasa Indonesia santai. Angka ini sudah dihitung, jangan mengarang angka lain.\n' + angka,
    { type: 'OBJECT', properties: {
      ringkasan: { type: 'STRING' }, top: { type: 'STRING' }, ekspresi: { type: 'STRING' },
      pilar: { type: 'STRING' }, tipe: { type: 'STRING' },
      rekomendasi: { type: 'ARRAY', items: { type: 'STRING' } } },
      required: ['ringkasan', 'top', 'ekspresi', 'pilar', 'tipe', 'rekomendasi'] });

  var pres = SlidesApp.create('Laporan i.hahihuheho ' + siklusSekarang_() + ' (' + Utilities.formatDate(new Date(), TZ, 'd MMM yyyy') + ')');
  var halaman = [
    ['Ringkasan siklus', total.posting + ' posting · ' + total.views + ' views · ' + total.ss + ' share+save · follower +' + delta + '\n\n' + analisa.ringkasan],
    ['Top 5 (share + save)', top.map(function (t, i) { return (i + 1) + '. ' + String((peta[t.id] || {}).quote || t.id).replace(/\n+/g, ' / ') + '  —  ' + t.shares + ' share, ' + t.saved + ' save'; }).join('\n') + '\n\n' + analisa.top],
    ['5 pilar', eks.map(function (e) { return e.nama + ': ' + e.n + ' posting, rata-rata ' + e.views + ' views, ' + e.ss + ' share+save'; }).join('\n') + '\n\n' + analisa.ekspresi],
    ['5 konteks', pil.map(function (e) { return e.nama + ': ' + e.n + ' posting, rata-rata ' + e.views + ' views, ' + e.ss + ' share+save'; }).join('\n') + '\n\n' + analisa.pilar],
    ['Evergreen vs tren', tip.map(function (e) { return e.nama + ': ' + e.n + ' posting, rata-rata ' + e.views + ' views, ' + e.ss + ' share+save'; }).join('\n') + '\n\n' + analisa.tipe],
    ['3 rekomendasi', analisa.rekomendasi.slice(0, 3).map(function (r, i) { return (i + 1) + '. ' + r; }).join('\n\n')]
  ];
  pres.getSlides()[0].remove();
  halaman.forEach(function (h) {
    var s = pres.appendSlide(SlidesApp.PredefinedLayout.TITLE_AND_BODY);
    s.getPlaceholder(SlidesApp.PlaceholderType.TITLE).asShape().getText().setText(h[0]);
    s.getPlaceholder(SlidesApp.PlaceholderType.BODY).asShape().getText().setText(h[1]);
  });
  pres.saveAndClose();
  DriveApp.getFileById(pres.getId()).moveTo(folderBulan_('Laporan'));
  emailNotif_('Laporan dua mingguan siap', 'Laporan: ' + pres.getUrl());
  return pres.getUrl();
}

// ====================== JADWAL OTOMATIS ======================

/** Jalan tiap pagi jam 07:00. */
function jalanHarian() {
  var p = pengaturan_();
  var hari = Utilities.formatDate(new Date(), TZ, 'u'); // 1 = Senin
  var namaHari = ['', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu', 'Minggu'][+hari];
  var hariDraf = p.hari_draf || 'Sabtu';
  try {
    // Performa per post = angka lifetime (total sejak tayang) dari Meta, diperbarui tiap N hari.
    var tiap = Math.max(1, +p.interval_performa_hari || 3);
    if (Math.floor(Date.now() / 86400000) % tiap === 0 || namaHari === hariDraf) tarikPerforma();
    try { graph_(rahasia_('IG_USER_ID'), { fields: 'id' }); }   // cek token Meta masih hidup
    catch (e) { emailNotif_('Token Meta bermasalah', 'Posting otomatis bakal gagal sampai token diganti. Error: ' + e.message.slice(0, 300)); log_('jalanHarian', 'ERROR', 'Token Meta: ' + e.message.slice(0, 300)); }
    try { cariTren(); } catch (e) { log_('jalanHarian', 'WARN', 'cariTren: ' + e.message); }   // tren diperbarui tiap pagi
    // Siklus mingguan: tiap Sabtu pagi draf seminggu ke depan dibikin, approval Sabtu–Minggu, tayang Senin–Minggu.
    if (namaHari === hariDraf) {
      try { tarikSoundTren(); } catch (e) { log_('jalanHarian', 'WARN', 'tarikSoundTren: ' + e.message); }
      try { buatLaporan(); } catch (e) { log_('jalanHarian', 'WARN', 'buatLaporan: ' + e.message); }
      antre_('draf');
    }
    if (namaHari === 'Minggu') ingatkanSlotKosong_();
  } catch (e) {
    log_('jalanHarian', 'ERROR', e.message);
    emailNotif_('Ada error di jalan harian', e.message);
  }
}

/** Minggu pagi: kabari kalau jadwal Senin–Minggu depan masih ada yang kosong. */
function ingatkanSlotKosong_() {
  var n = +pengaturan_().posting_per_minggu || 7, isi = {};
  var senin = new Date(Date.now() + 86400000), minggu = new Date(Date.now() + 7 * 86400000);
  var a = Utilities.formatDate(senin, TZ, 'yyyy-MM-dd'), b = Utilities.formatDate(minggu, TZ, 'yyyy-MM-dd');
  kontenSemua_().forEach(function (k) {
    if (['Siap tayang', 'Tayang'].indexOf(k.status) < 0 || !k.jadwal) return;
    var w = waktuJadwal_(k.jadwal); if (!w) return;
    var t = Utilities.formatDate(w, TZ, 'yyyy-MM-dd'); if (t >= a && t <= b) isi[t] = 1;
  });
  var kurang = n - Object.keys(isi).length;
  if (kurang > 0) emailNotif_('Minggu depan masih kosong ' + kurang + ' slot', 'Jadwal ' + a + ' s/d ' + b + ' baru terisi ' + Object.keys(isi).length + ' dari ' + n + '. Buka dashboard buat approve konsep yang tersisa hari ini.');
}

/** Jalankan SEKALI setelah script dipasang: bikin semua pemicu waktu. */
function pasangPemicu() {
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('jalanHarian').timeBased().atHour(7).everyDays(1).inTimezone(TZ).create();
  ScriptApp.newTrigger('cekTayang').timeBased().everyMinutes(15).create();
  log_('pasangPemicu', 'INFO', 'Pemicu terpasang');
}

/** Tes koneksi tanpa posting apa pun. Lihat hasilnya di tab Log. */
function tesKoneksi() {
  var hasil = [];
  try { var a = graph_(rahasia_('IG_USER_ID'), { fields: 'username,followers_count' }); hasil.push('Meta OK: @' + a.username + ', ' + a.followers_count + ' follower'); }
  catch (e) { hasil.push('Meta GAGAL: ' + e.message); }
  try { hasil.push('Sound OK: ' + tarikSoundTren() + ' lagu tren'); } catch (e) { hasil.push('Sound GAGAL: ' + e.message); }
  try { gemini_('Balas satu kata: siap'); hasil.push('Gemini OK'); } catch (e) { hasil.push('Gemini GAGAL: ' + e.message); }
  try {
    var r = UrlFetchApp.fetch('https://api.github.com/repos/' + rahasia_('GITHUB_REPO'),
      { headers: { Authorization: 'Bearer ' + rahasia_('GITHUB_TOKEN') }, muteHttpExceptions: true });
    hasil.push(r.getResponseCode() === 200 ? 'GitHub OK' : 'GitHub GAGAL: ' + r.getResponseCode());
  } catch (e) { hasil.push('GitHub GAGAL: ' + e.message); }
  hasil.forEach(function (h) { log_('tesKoneksi', h.indexOf('GAGAL') >= 0 ? 'ERROR' : 'INFO', h); });
  return hasil.join('\n');
}

// ====================== DASHBOARD (WEB APP) ======================

function doGet() {
  return HtmlService.createHtmlOutput(HTML_DASHBOARD)
    .setTitle('y.u.s.')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Data untuk dashboard. */
function apiData() {
  var semua = kontenSemua_().map(function (k) {
    var o = {};
    KOLOM.forEach(function (c) { o[c] = k[c] instanceof Date ? Utilities.formatDate(k[c], TZ, 'yyyy-MM-dd HH:mm') : String(k[c]); });
    return o;
  });
  var ped = sheet_('Pedoman').getDataRange().getDisplayValues().slice(1).filter(function (r) { return r[0]; });
  var set = sheet_('Pengaturan').getDataRange().getDisplayValues().slice(1).filter(function (r) { return r[0]; });
  var riset = [];
  sheet_('Riset').getDataRange().getDisplayValues().forEach(function (r, i) {
    if (i === 0 || !r[0] || /^dibuang/.test(r[5])) return;
    riset.push([r[0], r[1], r[2], r[3], r[4], r[5], r[6] || '', i + 1]);   // [6] = id konten hasil tren ini, [7] = nomor baris di sheet
  });
  riset = riset.slice(-60);
  var log = sheet_('Log').getDataRange().getDisplayValues().slice(1).slice(-30).reverse();
  var saran = ''; try { saran = jadwalBerikut_(); } catch (e) {}
  var perf = sheet_('Performa').getDataRange().getDisplayValues().slice(1).filter(function (r) { return r[1]; });
  var fol = sheet_('Follower').getDataRange().getDisplayValues().slice(1).filter(function (r) { return r[0]; });
  return { konten: semua, pedoman: ped, pengaturan: set, riset: riset, log: log, siklus: siklusSekarang_(), saranJadwal: saran,
    hurufPerBaris: hurufPerBaris_(ukuranHuruf_()), performa: perf, follower: fol, pilar: PILAR,
    driveUrl: (function () { var i = PropertiesService.getScriptProperties().getProperty('FOLDER_STUDIO'); return i ? 'https://drive.google.com/drive/folders/' + i : ''; })(),
    sheetUrl: SpreadsheetApp.getActiveSpreadsheet().getUrl() };
}

/** Gambar PNG sebagai data URI untuk pratinjau Gate 2. */
function apiGambar(id) {
  var k = kontenById_(id);
  var m = String(k.png_url).match(/[-\w]{25,}/);
  if (!m) return '';
  var b = DriveApp.getFileById(m[0]).getBlob();
  return 'data:image/png;base64,' + Utilities.base64Encode(b.getBytes());
}

/** Aksi dari dashboard. */
function apiAksi(aksi, id, isi) {
  try { return apiAksi_(aksi, id, isi); }
  catch (e) { log_('apiAksi ' + aksi, 'ERROR', (id ? id + ': ' : '') + e.message); throw e; }
}

/** Aksi di menu Tren. baris = nomor baris di tab Riset. */
function aksiTren_(aksi, baris) {
  var sh = sheet_('Riset');
  if (aksi === 'trenSimpan') { sh.getRange(baris, 6).setValue('disimpan'); return 'Disimpan. Nggak dipakai otomatis, tapi bisa lo ajuin kapan aja.'; }
  if (aksi === 'trenBuang') { sh.getRange(baris, 6).setValue('dibuang ' + sekarang_()); return 'Tren dibuang.'; }
  if (aksi === 'trenPulihkan') { sh.getRange(baris, 6).setValue(''); return 'Balik ke tren baru.'; }
  if (aksi === 'trenAjukan') {
    try { buatDraf(1, baris); return 'Satu konsep dari tren ini udah masuk ke Kreatif > Konsep.'; }
    catch (e) { if (e.message === PESAN_KUOTA_HABIS) return PESAN_KUOTA_HABIS; throw e; }
  }
  throw new Error('Aksi tren tidak dikenal: ' + aksi);
}

function apiAksi_(aksi, id, isi) {
  if (/^tren/.test(aksi)) return aksiTren_(aksi, +id);
  var k = id ? kontenById_(id) : null;
  switch (aksi) {
    case 'setujuKonsep':      // Gate 1 / Gate 3
      setKonten_(k._baris, { status: 'Antre visual', error: '' });
      ScriptApp.newTrigger('kerjakanVisual').timeBased().after(10 * 1000).create();
      return 'Oke, visual lagi dibikin di belakang (pilih sound, gambar, video). Sekitar 5–15 menit, halaman ini nggak perlu ditungguin.';
    case 'ubahBentuk':
      if (BENTUK.indexOf(isi) < 0) throw new Error('Bentuk tidak dikenal.');
      revisiKonsep_(id, 'Tulis ulang ide yang sama dalam bentuk ' + isi + '. Pertahankan pilar, ekspresi, dan konteks.', isi);
      return 'Konsep ditulis ulang dalam bentuk ' + isi.replace(/_/g, ' ') + '.';
    case 'ubahMatrix': {   // tulis ulang ide yang sama dengan pilar / konteks / bentuk pilihan
      var m = JSON.parse(isi || '{}');
      if (m.ekspresi && EKSPRESI.indexOf(m.ekspresi) < 0) throw new Error('Pilar tidak dikenal.');
      if (m.konteks && PILAR.indexOf(m.konteks) < 0) throw new Error('Konteks tidak dikenal.');
      if (m.bentuk && BENTUK.indexOf(m.bentuk) < 0) throw new Error('Bentuk tidak dikenal.');
      var bagian = [m.ekspresi && ('ekspresi ' + m.ekspresi), m.konteks && ('konteks ' + m.konteks), m.bentuk && ('bentuk ' + m.bentuk)].filter(String);
      revisiKonsep_(id, 'Tulis ulang ide yang sama' + (bagian.length ? ' dengan ' + bagian.join(', ') : '') + '. Insight-nya WAJIB tetap sama persis. Yang tidak disebut boleh kamu pilih bebas yang paling cocok.',
        { ekspresi: m.ekspresi || '', konteks: m.konteks || '', bentuk: m.bentuk || '', pertahankanInsight: true });
      return 'Konsep ditulis ulang' + (bagian.length ? ': ' + bagian.join(', ').replace(/_/g, ' ') : '') + '.';
    }
    case 'revisiKonsep':
      revisiKonsep_(id, isi); return 'Konsep sudah ditulis ulang.';
    case 'setujuVisual':      // Gate 2
      var pv = {}; try { pv = JSON.parse(isi); } catch (e) { pv = { jadwal: isi }; }
      var ubahV = { status: 'Siap tayang', jadwal: pv.jadwal || jadwalBerikut_() };
      var opsiV = []; try { opsiV = JSON.parse(k.sound_opsi || '[]'); } catch (e) {}
      var pilih = opsiV.filter(function (o) { return String(o.id) === String(pv.sound_id); })[0];
      if (pilih) { ubahV.sound_id = pilih.id; ubahV.sound_judul = pilih.judul; ubahV.sound_artis = pilih.artis; ubahV.sound_preview = pilih.preview; }
      else if (!k.sound_id) {
        try { var sv = pasangOpsiSound_(k); if (sv) ubahV.sound_judul = sv.sound_judul; }
        catch (e) { log_('opsiSound_', 'WARN', e.message); }
      }
      setKonten_(k._baris, ubahV);
      pasangPemicuTayang_();
      var judulV = ubahV.sound_judul || k.sound_judul;
      return 'Dijadwalkan ' + ubahV.jadwal + (judulV ? ' dengan sound ' + judulV : ' (tanpa sound)') + '.';
    case 'ulangSound':        // cari 3 lagu lain, tanpa menyentuh teks/gambar/video
      var prS = PropertiesService.getScriptProperties(), kunciS = 'SOUND_DILIHAT_' + k.id;
      var lama = []; try { lama = JSON.parse(prS.getProperty(kunciS) || '[]'); } catch (e) {}
      try { JSON.parse(k.sound_opsi || '[]').forEach(function (o) { if (lama.indexOf(String(o.id)) < 0) lama.push(String(o.id)); }); } catch (e) {}
      var hasilS = pasangOpsiSound_(k, lama, isi);
      if (!hasilS && lama.length) { lama = []; hasilS = pasangOpsiSound_(k, lama, isi); }   // semua udah pernah muncul: mulai dari awal
      if (!hasilS) return 'Belum ada lagu tren lain yang bisa dipilih. Coba lagi setelah daftar tren diperbarui.';
      prS.setProperty(kunciS, JSON.stringify(lama));
      var opsiBaru = []; try { opsiBaru = JSON.parse(hasilS.sound_opsi); } catch (e) {}
      if (opsiBaru.length && opsiBaru[0].tanpaAI) return 'AI lagi nggak bisa dipakai (kuota Gemini habis), jadi ini cuma 3 lagu tren berikutnya, belum disesuaiin sama arahan lo. Videonya tidak berubah.';
      return 'Dapat 3 pilihan lagu baru' + (isi ? ' sesuai arahan lo' : '') + '. Videonya tidak berubah.';
    case 'revisiVisual':
      setKonten_(k._baris, { status: 'Revisi', komentar_revisi: isi }); return 'Ditandai revisi.';
    case 'tolak':
      setKonten_(k._baris, { status: 'Manual', komentar_revisi: isi || 'ditolak' }); return 'Dibuang.';
    case 'simpanNanti':   // keep: disimpan dulu, nggak dipakai minggu ini
      setKonten_(k._baris, { status: 'Disimpan' }); return 'Disimpan buat nanti.';
    case 'pakaiLagi':
      setKonten_(k._baris, { status: 'Draft' }); return 'Balik ke daftar konsep.';
    case 'gantiKonsep': {   // buang yang ini, bikin ide baru dengan pilar, konteks, dan bentuk yang sama
      var sg = { ekspresi: EKSPRESI.indexOf(k.ekspresi) >= 0 ? k.ekspresi : '', konteks: PILAR.indexOf(k.pilar) >= 0 ? k.pilar : '',
        bentuk: BENTUK.indexOf(k.bentuk) >= 0 ? k.bentuk : '', hindari: (k.insight ? 'Insight: ' + k.insight + '\n' : '') + k.quote };
      setKonten_(k._baris, { status: 'Manual', komentar_revisi: 'diganti' });
      try { buatDraf(1, 0, sg); return 'Konsep baru masuk, pilar, konteks, dan bentuknya sama.'; }
      catch (e) { antre_('draf1'); return 'AI lagi sibuk, konsep pengganti dibikin di belakang.'; }
    }
    case 'drafKhusus': {   // 1 konsep sesuai pilihan: ekspresi, konteks, tren, bentuk
      var sy = JSON.parse(isi || '{}');
      if (sy.ekspresi && EKSPRESI.indexOf(sy.ekspresi) < 0) throw new Error('Pilar tidak dikenal.');
      if (sy.konteks && PILAR.indexOf(sy.konteks) < 0) throw new Error('Konteks tidak dikenal.');
      if (sy.bentuk && BENTUK.indexOf(sy.bentuk) < 0) throw new Error('Bentuk tidak dikenal.');
      buatDraf(1, sy.baris ? +sy.baris : 0, { ekspresi: sy.ekspresi || '', konteks: sy.konteks || '', bentuk: sy.bentuk || '' });
      return 'Konsep sesuai permintaan udah masuk.';
    }
    case 'drafSatu':
      try { buatDraf(1); return 'Satu konsep baru udah masuk.'; }
      catch (e) { antre_('draf1'); return 'AI lagi sibuk, konsepnya dibikin di belakang.'; }
    case 'ubahTeks':
      var d = JSON.parse(isi);
      setKonten_(k._baris, { quote: d.quote, caption: d.caption, tagar: d.tagar }); return 'Teks disimpan.';
    case 'setujuGambar':      // gambar oke -> bikin video
      try { kirimVideo_(id); }
      catch (e) { setKonten_(k._baris, { error: 'Gagal kirim ke GitHub: ' + e.message + ' (coba klik lagi)' }); throw e; }
      setKonten_(k._baris, { error: '' });
      return 'Gambar oke. Sekarang pilih lagu dan jadwal di tab Video & lagu.';
    case 'ulangGambar':       // bikin ulang gambar dengan teks yang sama
      setKonten_(k._baris, { status: 'Antre visual', error: '' });
      ScriptApp.newTrigger('kerjakanVisual').timeBased().after(10 * 1000).create();
      return 'Gambar lagi dibikin ulang, sekitar 1–2 menit.';
    case 'batal':             // tombol "Batalkan": balik ke tahap sebelumnya
      if (k.status === 'Antre visual' || k.status === 'Konsep OK' || k.status === 'Cek gambar') {
        setKonten_(k._baris, { status: k.komentar_revisi ? 'Revisi' : 'Draft' }); return 'Dibatalkan. Konsep balik ke Cek konsep.'; }
      if (k.status === 'Siap tayang') { setKonten_(k._baris, { status: 'Visual siap', jadwal: '' }); return 'Jadwal dibatalkan. Balik ke Cek visual.'; }
      if (k.status === 'Revisi' || k.status === 'Manual') { setKonten_(k._baris, { status: k.png_url ? 'Visual siap' : 'Draft' }); return 'Dibatalkan.'; }
      return 'Status ' + k.status + ' tidak bisa dibatalkan.';
    case 'aturJadwal': {      // ubah jam tayang yang sudah terjadwal
      if (k.status !== 'Siap tayang') throw new Error('Hanya yang masih terjadwal yang bisa diatur ulang.');
      var jb = String(isi || '').replace('T', ' ').slice(0, 16);
      if (!/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/.test(jb)) throw new Error('Format jadwal tidak dikenal.');
      var wb = waktuJadwal_(jb);
      if (!wb || wb.getTime() < Date.now() + 5 * 60 * 1000) throw new Error('Jadwal harus minimal 5 menit dari sekarang.');
      setKonten_(k._baris, { jadwal: jb, error: '' });
      pasangPemicuTayang_();
      return 'Jadwal diubah ke ' + jb + '.';
    }
    case 'ulangTerbit':
      setKonten_(k._baris, { status: 'Siap tayang', jadwal: jadwalBerikut_(), error: '' }); pasangPemicuTayang_(); return 'Dijadwalkan ulang.';
    case 'bikinDraf': antre_('drafKecil'); return 'Oke, 3 draf tambahan lagi dibikin di belakang dari tren terbaru. Lo dapet email kalau udah jadi.';
    case 'cariTren': return cariTren() + ' tren baru masuk.';
    case 'bikinEvergreen': antre_('evergreen'); return 'Oke, draf evergreen lagi dibikin di belakang. Lo bakal dapet email kalau udah jadi, nggak usah ditungguin.';
    case 'bikinTren': antre_('tren'); return 'Oke, draf tren lagi dibikin di belakang. Lo bakal dapet email kalau udah jadi.';
    case 'laporan': return 'Laporan: ' + buatLaporan();
    case 'tarikPerforma': tarikPerforma(); return 'Data performa terbaru udah ditarik.';
    case 'tes': return tesKoneksi();
  }
  throw new Error('Aksi tidak dikenal: ' + aksi);
}

/** Simpan Pedoman: [[bagian, isi]], versi naik 0.1. */
function apiSimpanPedoman(baris) {
  var sh = sheet_('Pedoman');
  var lama = sh.getRange(2, 3).getDisplayValue() || 'v0.1';
  var n = (parseFloat(lama.replace('v', '')) + 0.1).toFixed(1);
  var arsip = ss_().getSheetByName('Pedoman_arsip') || ss_().insertSheet('Pedoman_arsip');
  var lamaData = sh.getDataRange().getDisplayValues().slice(1);
  lamaData.forEach(function (r) { arsip.appendRow([sekarang_()].concat(r)); });
  sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 3).clearContent();
  var data = baris.filter(function (r) { return r[0]; }).map(function (r) { return [r[0], r[1], 'v' + n]; });
  if (data.length) sh.getRange(2, 1, data.length, 3).setValues(data);
  return 'Pedoman tersimpan sebagai v' + n;
}

/** Simpan Pengaturan: [[kunci, nilai]]. */
function apiSimpanPengaturan(baris) {
  var sh = sheet_('Pengaturan');
  var v = sh.getDataRange().getDisplayValues();
  baris.forEach(function (b) {
    for (var i = 1; i < v.length; i++) if (v[i][0] === b[0]) { sh.getRange(i + 1, 2).setValue(b[1]); return; }
  });
  return 'Pengaturan tersimpan.';
}

/** Baca screenshot/foto (tren, komentar, postingan) jadi topik + apa yang orang omongin. Hasilnya cuma diisikan ke form untuk dicek. */
function apiBacaFoto(daftar) {
  var g = (daftar || []).slice(0, 4).map(function (x) {
    var m = String(x).match(/^data:(image\/[\w+.-]+);base64,(.+)$/);
    if (!m) throw new Error('File bukan gambar.');
    return { mime: m[1], data: m[2] };
  });
  if (!g.length) throw new Error('Pilih foto dulu.');
  var h = gemini_('Ini screenshot atau foto dari media sosial (tren, komentar, atau postingan). Rangkum untuk bahan konten akun quote Gen Z. ' +
    'topik: satu kalimat pendek bahasa Indonesia santai tentang apa yang lagi dibahas. ' +
    'omongan: apa yang orang-orang bilang atau rasakan, dua kalimat maksimal. Jangan mengarang hal yang tidak terlihat di gambar.',
    { type: 'OBJECT', properties: { topik: { type: 'STRING' }, omongan: { type: 'STRING' } }, required: ['topik', 'omongan'] },
    true, null, g);
  return h;
}

function apiTambahRiset(sumber, isi, catatan) {
  sheet_('Riset').appendRow([sekarang_(), sumber, isi, catatan, '', '']);
  return 'Bahan tren ditambahkan.';
}


// ====================== TAMPILAN DASHBOARD ======================
// (HTML dashboard disimpan sebagai teks supaya cukup satu file)
var HTML_DASHBOARD = "<!DOCTYPE html>\n<html>\n<head>\n<base target=\"_top\">\n<link href=\"https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700&family=Space+Mono:wght@400;700&display=swap\" rel=\"stylesheet\">\n<style>\n  :root { /* Skala rasio emas (φ ≈ 1,618): teks 12px, tinggi baris 1,6 → satuan jarak 19px, turunannya 12, 7, 4,5, 3; huruf besar 15px (12×√φ). */\n    --luar:#0B0B0B; --bg:#141414; --kartu:#1A1A1A; --kartu2:#222; --garis:#2B2B2B; --teks:#E9E5DD; --redup:#9A968F; --aksen:#F2B53C;\n    --HAHAHA:#F2B53C; --HIHIHI:#F08A6C; --HUHUHU:#7FA3C7; --HEHEHE:#B7AED6; --HOHOHO:#8DB38B; }\n  * { box-sizing:border-box; }\n  body { margin:0; background:var(--luar); color:var(--teks); font-family:'Plus Jakarta Sans',system-ui,sans-serif; font-size:12px; line-height:1.6; -webkit-font-smoothing:antialiased; }\n  .app { display:grid; grid-template-columns:172px 1fr; gap:7px; padding:7px; min-height:100vh; }\n  aside { background:var(--bg); border-radius:19px; padding:12px 7px; position:sticky; top:7px; height:calc(100vh - 14px); display:flex; flex-direction:column; }\n  .merek { display:flex; align-items:center; gap:12px; font-weight:700; font-size:12px; padding:4.5px 7px 19px; color:var(--aksen); }\n  .lipat { margin-left:auto; background:none; border:none; color:var(--redup); cursor:pointer; padding:4.5px; border-radius:4.5px; display:flex; }\n  .lipat:hover { color:var(--teks); background:var(--kartu); }\n  .merek .logo { flex:none; width:31px; height:31px; border-radius:7px; background:var(--aksen); color:#141414; display:flex; align-items:center; justify-content:center; font-size:12px; font-weight:700; }\n  .grup { font-size:12px; letter-spacing:.08em; color:var(--redup); padding:7px 12px 7px; }\n  nav { display:flex; flex-direction:column; gap:4.5px; }\n  nav button { display:flex; align-items:center; gap:12px; background:none; border:none; color:var(--teks); opacity:.82; padding:7px 7px; border-radius:7px; cursor:pointer; font:inherit; font-size:12px; text-align:left; }\n  nav button:hover { background:var(--kartu); opacity:1; }\n  nav button.aktif { color:var(--aksen); opacity:1; font-weight:600; background:var(--kartu); }\n  main { background:var(--bg); border-radius:19px; padding:12px 19px 31px; min-width:0; }\n  h1 { font-size:14px; font-weight:600; margin:0 0 12px; }\n  h3 { font-size:12px; font-weight:400; color:var(--redup); margin:-7px 0 12px; }\n  .kartu { background:var(--kartu); border:1px solid var(--garis); border-radius:12px; padding:12px 12px; margin-bottom:12px; }\n  .meta { color:var(--redup); font-size:12px; margin-bottom:7px; display:flex; gap:7px; flex-wrap:wrap; align-items:center; }\n  .chip { padding:4.5px 7px; border-radius:4.5px; color:#141414; font-weight:600; font-size:12px; letter-spacing:0; }\n  .quote { white-space:pre-wrap; font-size:12px; line-height:1.6; margin:4.5px 0 7px; }\n  .quote .punch { font-weight:600; }\n  textarea, input, select { width:100%; background:var(--luar); color:var(--teks); border:1px solid var(--garis); border-radius:7px; padding:7px 12px; font:inherit; }\n  textarea { min-height:81px; }\n  .tombol { display:flex; gap:7px; margin-top:7px; flex-wrap:wrap; }\n  .tombol button { padding:7px 12px; border-radius:7px; border:1px solid var(--garis); background:none; color:var(--teks); cursor:pointer; font:inherit; }\n  .tombol button:hover { background:var(--kartu2); }\n  .tombol button.utama { background:var(--teks); color:#141414; border-color:var(--teks); font-weight:600; }\n  .grid2 { display:grid; grid-template-columns:212px 1fr; gap:12px; }\n  img.prev, video.prev { width:100%; border-radius:12px; border:1px solid var(--garis); display:block; }\n  .kosong { color:var(--redup); text-align:center; padding:31px; }\n  table { width:100%; border-collapse:collapse; font-size:12px; }\n  th { color:var(--redup); font-weight:500; background:var(--kartu2); }\n  th:first-child { border-radius:7px 0 0 7px; } th:last-child { border-radius:0 7px 7px 0; }\n  td, th { border-bottom:1px solid var(--garis); padding:12px 7px; text-align:left; vertical-align:top; }\n  #toast { position:fixed; bottom:19px; left:50%; transform:translateX(-50%); background:var(--teks); color:#141414; padding:12px 19px; border-radius:7px; display:none; max-width:90%; white-space:pre-wrap; z-index:9; }\n  .redup { color:var(--redup); font-size:12px; }\n  .tahap { display:grid; grid-template-columns:repeat(auto-fit,minmax(131px,1fr)); gap:7px; margin-bottom:12px; }\n  .tahap button { background:var(--kartu); border:1px solid var(--garis); color:var(--teks); padding:7px 12px; border-radius:12px; cursor:pointer; font:inherit; text-align:left; display:flex; flex-direction:row; justify-content:space-between; align-items:center; gap:7px; }\n  .tahap button .lbl { display:flex; align-items:center; gap:7px; color:var(--redup); font-size:12px; }\n  .tahap button .n { font-size:14px; font-weight:600; line-height:1; }\n  .tahap button.aktif { border-color:var(--aksen); }\n  .tahap button.aktif .lbl { color:var(--aksen); }\n  .tutup { display:none; margin-top:12px; }\n  .tutup.buka { display:block; }\n  .opsi { display:flex; gap:7px; align-items:flex-start; padding:7px 12px; border:1px solid var(--garis); border-radius:7px; margin:4.5px 0; cursor:pointer; }\n  .opsi:has(input:checked) { border-color:var(--aksen); background:rgba(242,181,60,.06); }\n  .opsi input { width:auto; margin-top:4.5px; accent-color:var(--aksen); }\n  .proses { display:flex; gap:12px; align-items:center; padding:12px 0; border-bottom:1px solid var(--garis); }\n  .proses:last-child { border-bottom:none; }\n  .proses .q { flex:1; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }\n  .ikon { width:15px; height:15px; fill:none; stroke:currentColor; stroke-width:1.8; stroke-linecap:round; stroke-linejoin:round; vertical-align:middle; flex:none; }\n  [data-tip] { position:relative; }\n  .app:not(.mini) nav [data-tip]:hover::after { display:none; }\n  [data-tip]:hover::after { content:attr(data-tip); position:absolute; top:calc(100% + 7px); left:50%; transform:translateX(-50%); background:var(--teks); color:#141414; font-size:12px; font-weight:400; padding:4.5px 7px; border-radius:4.5px; white-space:nowrap; z-index:5; pointer-events:none; }\n  .ib { width:31px; height:31px; display:inline-flex !important; align-items:center; justify-content:center; padding:0 !important; border-radius:12px !important; }\n  .ib.utama { width:auto; padding:0 19px !important; gap:7px; }\n  .ib.teks { width:auto; padding:0 12px !important; gap:7px; }\n  .ib.bahaya:hover { color:#F08A6C; border-color:#F08A6C !important; }\n  .muter .ikon { animation:putar 1s linear infinite; }\n  @keyframes putar { to { transform:rotate(360deg); } }\n  .aksi-bawah { margin-top:auto; display:flex; flex-direction:column; gap:4.5px; border-top:1px solid var(--garis); padding-top:12px; }\n  .app.mini { grid-template-columns:50px 1fr; }\n  .app.mini .merek { flex-direction:column; gap:12px; padding:4.5px 0 12px; }\n  .app.mini .merek span, .app.mini .grup, .app.mini nav button span { display:none; }\n  .app.mini .lipat { margin:0; }\n  .app.mini nav button { justify-content:center; padding:7px 0; }\n  .app.mini nav button[data-tip]:hover::after { top:50%; left:calc(100% + 7px); transform:translateY(-50%); }\n  .ubin { display:grid; grid-template-columns:repeat(auto-fit,minmax(131px,1fr)); gap:7px; margin-bottom:12px; }\n  .ubin .kartu { margin:0; padding:7px 12px; }\n  .ubin .lbl { color:var(--redup); font-size:12px; }\n  .ubin .n { font-size:14px; font-weight:600; margin-top:7px; }\n  .judul-k { font-weight:600; font-size:12px; margin-bottom:7px; display:flex; justify-content:space-between; align-items:center; }\n  .grafik svg { width:100%; height:auto; max-height:212px; display:block; }\n  .grafik .tt { font-size:12px; }\n  td.ang, th.ang { text-align:right; font-variant-numeric:tabular-nums; }\n  .daftar { display:grid; grid-template-columns:repeat(auto-fill,minmax(280px,1fr)); gap:12px; align-items:stretch; }\n  .daftar.lebar { grid-template-columns:repeat(auto-fill,minmax(400px,1fr)); }\n  .daftar > .kartu { margin:0; display:flex; flex-direction:column; }\n  .daftar > .kartu:not(.grid2) > .tombol:last-child { margin-top:auto; padding-top:7px; }\n  .daftar .grid2 { display:grid; grid-template-columns:131px 1fr; }\n  .daftar .grid2 video.prev, .daftar .grid2 img.prev { max-height:212px; object-fit:contain; background:#000; }\n  .insight { display:flex; gap:7px; align-items:flex-start; background:rgba(242,181,60,.07); color:#E9D3A3; border-radius:7px; padding:4.5px 7px; font-size:12px; margin-bottom:4.5px; }\n  .insight .ikon { color:var(--aksen); margin-top:4.5px; width:12px; height:12px; }\n  .tren .topik { font-weight:600; font-size:12px; margin-bottom:4.5px; }\n  .tren .sudut { color:var(--redup); font-size:12px; margin-top:7px; }\n  .turunan { margin:7px 0 4.5px; border-top:1px solid var(--garis); }\n  .trn { display:flex; justify-content:space-between; gap:12px; padding:7px 0; border-bottom:1px solid var(--garis); }\n  .trn .q { overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }\n  .galeri { display:grid; grid-template-columns:repeat(auto-fill,minmax(212px,1fr)); gap:12px; }\n  .foto { background:var(--kartu); border:1px solid var(--garis); border-radius:12px; overflow:hidden; display:flex; flex-direction:column; }\n  .foto .bingkai { aspect-ratio:4/5; background:var(--luar); display:flex; align-items:center; justify-content:center; }\n  .foto img.prev { width:100%; height:100%; object-fit:cover; border:none; border-radius:0; }\n  .foto .ket { padding:7px 12px 12px; }\n  .foto .baris { display:flex; justify-content:space-between; font-weight:600; }\n  .foto .q { color:var(--redup); margin-top:4.5px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }\n  .tautan { color:var(--teks); text-decoration:underline; }\n  .tren .kaki { display:flex; justify-content:space-between; color:var(--redup); font-size:12px; margin-top:auto; padding-top:12px; }\n  @media (max-width:760px){\n    .app { grid-template-columns:50px 1fr; padding:7px; gap:7px; }\n    aside { padding:12px 7px; } .merek span, .grup, nav button span { display:none; } .merek { padding:4.5px 4.5px 19px; }\n    nav button { justify-content:center; padding:12px 0; } main { padding:19px 12px 50px; }\n    .grid2, .daftar .grid2 { grid-template-columns:1fr; } .daftar, .daftar.lebar { grid-template-columns:1fr; }\n  }\n.pp-baris{display:grid;grid-template-columns:repeat(3,1fr);gap:12px}.pp img{width:100%;border-radius:7px;display:block}.pp a{display:block}.pp-m{margin-top:7px}.pp-n{display:flex;justify-content:space-between;gap:7px;margin-top:4.5px}.pp-h{font-size:14px;font-weight:600;line-height:1.6}.pp-t{font-weight:600;margin:12px 0 7px}.pp-m b{font-weight:600}\n.ped{grid-template-columns:1fr 1fr;align-items:start}.ped-g{display:grid;grid-template-columns:1fr 1fr;gap:0 19px}.ped-e{display:flex;gap:7px;align-items:center;margin-bottom:4.5px}.ped-w{display:flex;flex-wrap:wrap;gap:4.5px}.ped-p{padding:4.5px 7px;border:1px solid var(--garis);border-radius:4.5px}.ped-ol{margin:0;padding-left:19px}.ped-ol li{margin-bottom:4.5px}.ped-i{color:var(--redup);margin-bottom:4.5px}.alat{margin:0 0 12px;align-items:center}.set-b{display:grid;grid-template-columns:1fr 1fr;gap:7px;align-items:center;margin-bottom:4.5px}.set-b span{color:var(--redup)}.set-b input{padding:4.5px 7px}\n.pd-hero{display:flex;gap:19px;align-items:stretch;background:linear-gradient(135deg,#1F1E1C,#1A1A1A 60%);padding:19px}\n.pd-hero-i{flex:1;display:flex;flex-direction:column;justify-content:center;gap:7px}\n.pd-faces{display:flex;gap:7px}.pd-faces .wajah:nth-child(even){transform:translateY(4.5px)}\n.pd-nama{font-size:18px;font-weight:700;letter-spacing:-.01em;line-height:1.6;margin-top:7px}\n.pd-pil{display:flex;flex-wrap:wrap;gap:7px;margin-top:7px}.pd-pil span{display:inline-flex;align-items:center;gap:7px;padding:4.5px 12px;border:1px solid var(--garis);border-radius:19px;background:var(--bg)}.pd-pil .ikon{color:var(--aksen)}\n.pd-post{width:131px;aspect-ratio:4/5;flex:none;background:#1F1E1C;border:1px solid var(--garis);border-radius:7px;padding:12px;display:flex;flex-direction:column;justify-content:center;font-family:'Space Mono',monospace;color:#F3EFE7;box-shadow:0 12px 31px rgba(0,0,0,.4)}\n.pd-post-t{font-size:7px;line-height:1.6}.pd-post-f{display:flex;align-items:center;gap:4.5px;margin-top:12px;font-size:7px;opacity:.6}\n.pd-h{display:flex;align-items:center;gap:7px;font-size:14px;font-weight:600;margin-bottom:12px}.pd-h .ikon{color:var(--aksen)}\n.pd-h.merah .ikon,.merah{color:#F08A6C}.pd-h.hijau .ikon,.hijau{color:#8DB38B}\n.pd-2{grid-template-columns:1fr 1fr;align-items:stretch}.pd-2>.kartu{margin-bottom:12px}\n.pd-alur{display:flex;align-items:center;gap:7px}.pd-step{flex:1;display:flex;flex-direction:column;align-items:center;text-align:center;gap:4.5px;padding:12px 7px;background:var(--bg);border-radius:12px}\n.pd-panah{color:var(--redup)}.pd-ik{width:31px;height:31px;border-radius:12px;background:rgba(242,181,60,.12);color:var(--aksen);display:inline-flex;align-items:center;justify-content:center;flex:none}\n.pd-ik.kecil{width:19px;height:19px;border-radius:4.5px;background:none}\n.pd-5{display:grid;grid-template-columns:repeat(5,1fr);gap:7px}\n.pd-eks{display:flex;flex-direction:column;align-items:center;text-align:center;gap:4.5px;padding:12px 7px;border-radius:12px;border:1px solid color-mix(in srgb,var(--w) 40%,transparent);background:color-mix(in srgb,var(--w) 9%,transparent)}\n.pd-eks b{color:var(--w)}.pd-eks span{color:var(--redup)}\n.pd-pilar{display:flex;flex-direction:column;align-items:center;text-align:center;gap:7px;padding:12px 4.5px;border-radius:12px;background:var(--bg)}\n.pd-atur{display:grid;grid-template-columns:repeat(auto-fill,minmax(212px,1fr));gap:7px}\n.pd-a{display:grid;grid-template-columns:auto auto 1fr;gap:7px;align-items:start;padding:12px;background:var(--bg);border-radius:12px}\n.pd-no{font-family:'Space Mono',monospace;font-weight:700;color:var(--aksen)}\n.pd-li{display:flex;gap:7px;align-items:flex-start;padding:4.5px 0;border-bottom:1px solid var(--garis)}.pd-li:last-of-type{border-bottom:none}.pd-li .ikon{margin-top:4.5px}\n.pd-call{display:flex;gap:7px;align-items:flex-start;margin-top:12px;padding:7px 12px;border-radius:7px;background:rgba(127,163,199,.1);color:#B9CDE2}.pd-call .ikon{margin-top:4.5px;flex:none}\n.pd-cth{font-family:'Space Mono',monospace;padding:7px 12px;background:var(--bg);border-radius:7px;margin-bottom:7px;border-left:3px solid var(--garis)}\n.pd-ok .pd-cth{border-left-color:#8DB38B}.pd-no2 .pd-cth{border-left-color:#F08A6C}\n.pd-tag{display:block;font-family:'Plus Jakarta Sans',sans-serif;color:var(--redup);margin-top:4.5px}\n@media (max-width:760px){.pd-5{grid-template-columns:repeat(2,1fr)}.pd-hero{flex-direction:column}.pd-alur{flex-direction:column}}\n\n/* ===== Tampilan v3: napas lebih lega, hierarki jelas (skala 12 / 14 / 18 / 23 / 37, jarak 4,5 / 7 / 12 / 19 / 31) ===== */\n:root{ --redup:#B6B1A8; --garis:#262626; }\nbody{ font-size:14px; }\n.app{ grid-template-columns:212px 1fr; gap:12px; padding:12px; }\n.app.mini{ grid-template-columns:50px 1fr; }\naside{ border-radius:19px; padding:19px 12px; top:12px; height:calc(100vh - 24px); }\n.merek{ font-size:14px; padding:4.5px 7px 19px; }\n.grup{ font-size:12px; padding:7px 12px; }\nnav{ gap:4.5px; }\nnav button{ font-size:14px; padding:12px; gap:12px; border-radius:12px; }\nmain{ border-radius:19px; padding:31px 31px 50px; }\nh1{ font-size:23px; margin-bottom:19px; }\nh3{ font-size:12px; margin:-12px 0 19px; }\n.kartu{ border:none; border-radius:12px; padding:19px; margin-bottom:19px; }\n.grid2{ gap:19px; }\n.daftar,.daftar.lebar{ gap:19px; }\n.tombol{ gap:12px; margin-top:12px; }\n.tombol.alat{ margin:0 0 19px; }\n.tombol button{ padding:12px 19px; border-radius:12px; }\n.ib{ width:37px; height:37px; border-radius:12px !important; }\n.ib.utama,.ib.teks{ width:auto; padding:0 19px !important; gap:7px; }\n.ikon{ width:18px; height:18px; }\n.ib .ikon{ width:18px; height:18px; }\n.chip{ font-size:12px; padding:4.5px 12px; border-radius:7px; }\n.meta{ font-size:12px; margin-bottom:12px; }\n.quote{ font-size:14px; margin:7px 0 12px; }\n.redup{ font-size:12px; }\n.judul-k{ font-size:14px; margin-bottom:12px; }\ntextarea,input,select{ font-size:14px; padding:12px; border:none; background:var(--bg); border-radius:12px; }\ntd,th{ padding:12px; border-bottom-color:#262626; }\ntable{ font-size:14px; } th{ font-size:12px; }\n.tahap{ gap:12px; margin-bottom:19px; }\n.tahap button{ border:none; padding:12px 19px; border-radius:12px; }\n.tahap button .lbl{ font-size:14px; }\n.tahap button .n{ font-size:23px; font-weight:700; }\n.tahap button.aktif{ background:#2A2417; box-shadow:inset 0 -2px 0 var(--aksen); }\n.ubin{ gap:19px; margin-bottom:19px; grid-template-columns:repeat(auto-fit,minmax(131px,1fr)); }\n.ubin .kartu{ padding:19px; margin:0; }\n.ubin .lbl{ font-size:12px; }\n.ubin .n{ font-size:37px; font-weight:700; line-height:1.2; margin-top:7px; color:var(--aksen); letter-spacing:-.02em; }\n.opsi{ border:none; background:var(--bg); padding:12px 19px; border-radius:12px; margin:7px 0; }\n.opsi:has(input:checked){ background:rgba(242,181,60,.1); box-shadow:inset 0 0 0 1px var(--aksen); }\n.proses{ padding:12px 0; border-bottom-color:#262626; }\n.insight{ font-size:12px; padding:7px 12px; margin-bottom:7px; }\n.tren .topik{ font-size:14px; margin-bottom:7px; }\n.tren .sudut,.tren .kaki{ font-size:12px; }\n.pp-h,.pd-h{ font-size:18px; }\n.pd-hero{ padding:31px; }\n.pd-nama{ font-size:23px; }\n.pd-step,.pd-pilar,.pd-a,.pd-cth{ border:none; }\n.pd-eks{ padding:19px 12px; }\n.set-b{ gap:12px; margin-bottom:7px; }\n.set-b input{ padding:7px 12px; }\n.foto{ border:none; }\n.foto .ket{ padding:12px 19px 19px; }\n.galeri{ gap:19px; }\nimg.prev,video.prev{ border:none; }\n.pp-baris{ gap:19px; }\n.pp-t{ font-size:12px; font-weight:600; color:var(--redup); margin:19px 0 12px; }\n.pp-n{ margin-top:7px; }\n#toast{ font-size:14px; }\n/* ---- HP: menu melayang di atas, selalu ada ---- */\n@media (max-width:760px){\n  .app,.app.mini{ display:block; padding:0; }\n  aside,.app.mini aside{ position:fixed; top:12px; left:12px; right:12px; height:auto; width:auto; z-index:20; flex-direction:row; align-items:center; padding:7px; border-radius:19px; background:rgba(26,26,26,.94); backdrop-filter:blur(12px); -webkit-backdrop-filter:blur(12px); box-shadow:0 7px 31px rgba(0,0,0,.55); }\n  .merek,.grup,.aksi-bawah,.lipat{ display:none !important; }\n  nav#nav{ flex-direction:row; flex:1; justify-content:space-between; gap:0; }\n  nav#nav button{ flex:1; justify-content:center; padding:12px 0; border-radius:12px; }\n  nav#nav button span{ display:none !important; }\n  nav#nav button.aktif{ background:#2A2417; }\n  nav [data-tip]:hover::after{ display:none !important; }\n  main{ border-radius:0; padding:81px 12px 50px; background:var(--luar); }\n  .kartu{ padding:12px; margin-bottom:12px; }\n  .grid2,.daftar .grid2,.pd-2{ grid-template-columns:1fr !important; gap:12px; }\n  .daftar,.daftar.lebar{ grid-template-columns:1fr; gap:12px; }\n  .ubin{ grid-template-columns:repeat(2,1fr); gap:12px; }\n  .ubin .n{ font-size:23px; }\n  .tahap{ grid-template-columns:repeat(2,1fr); gap:7px; }\n  .tahap button{ padding:12px; }\n  .galeri{ grid-template-columns:repeat(2,1fr); gap:12px; }\n  .pp-baris{ gap:7px; }\n  .pd-5{ grid-template-columns:repeat(2,1fr); }\n  .pd-hero{ flex-direction:column; padding:19px; }\n  .pd-post{ width:100%; aspect-ratio:auto; min-height:131px; }\n  .pd-alur{ flex-direction:column; }\n  .pd-panah{ transform:rotate(90deg); }\n  .pd-atur{ grid-template-columns:1fr; }\n  .ib{ width:50px; height:50px; }\n  .tombol{ gap:7px; }\n  table{ display:block; overflow-x:auto; white-space:nowrap; }\n  h1{ font-size:18px; }\n  .set-b{ grid-template-columns:1fr; gap:4.5px; }\n}\n\n/* ===== Tema terang: konten krem, kartu putih, sidebar tetap gelap ===== */\n:root{ --aksen-t:#F2B53C; }\n.grafik line{ stroke:var(--garis); } .grafik text{ fill:var(--redup); } .grafik circle[r=\"4\"]{ stroke:var(--kartu); }\n.ubin .n{ color:var(--aksen-t); }\nbody.terang{ --luar:#E9E5DC; --bg:#F6F3EC; --kartu:#FFFFFF; --kartu2:#F1EEE7; --garis:#E6E1D7; --teks:#1F1E1C; --redup:#6E6A62; --aksen-t:#A86F00; }\nbody.terang aside{ --bg:#18181B; --kartu:#26262B; --kartu2:#2E2E34; --garis:#303036; --teks:#EDE9E1; --redup:#A9A49B; --aksen-t:#F2B53C; background:var(--bg); color:var(--teks); }\nbody.terang .kartu{ box-shadow:0 1px 2px rgba(31,30,28,.06),0 4.5px 19px rgba(31,30,28,.05); }\nbody.terang aside .kartu{ box-shadow:none; }\nbody.terang .tombol button.utama,body.terang .ib.utama{ background:#1F1E1C; color:#fff; border-color:#1F1E1C; }\nbody.terang .tombol button:hover{ background:var(--kartu2); }\nbody.terang #toast,body.terang [data-tip]:hover::after{ background:#1F1E1C; color:#fff; }\nbody.terang .tahap button.aktif{ background:#FFF3D6; box-shadow:inset 0 -2px 0 #E0A21F; }\nbody.terang .tahap button.aktif .lbl{ color:#8A5A00; }\nbody.terang .insight{ background:rgba(242,181,60,.2); color:#6B4A00; }\nbody.terang .insight .ikon{ color:#A86F00; }\nbody.terang .pd-h .ikon,body.terang .pd-pil .ikon{ color:#A86F00; }\nbody.terang .pd-ik{ background:rgba(242,181,60,.22); color:#8A5A00; }\nbody.terang .pd-hero{ --bg:#18181B; --kartu:#26262B; --garis:#303036; --teks:#EDE9E1; --redup:#A9A49B; background:linear-gradient(135deg,#1F1E1C,#18181B 60%); color:var(--teks); }\nbody.terang .pd-hero .ikon{ color:#F2B53C; }\nbody.terang .pd-eks b{ color:#1F1E1C; }\nbody.terang .pd-call{ background:rgba(127,163,199,.18); color:#2F4C6B; }\nbody.terang .opsi:has(input:checked){ background:rgba(242,181,60,.18); }\nbody.terang .pd-no{ color:#A86F00; }\nbody.terang .pp img,body.terang img.prev{ box-shadow:0 1px 2px rgba(31,30,28,.12); }\nbody.terang .tren .topik{ color:var(--teks); }\nbody.terang th{ background:var(--kartu2); }\nbody.terang textarea,body.terang input,body.terang select{ background:var(--kartu2); color:var(--teks); }\nbody.terang .ubin .lbl{ color:var(--redup); }\nbody.terang .pd-nama{ color:#F5F1E8; }\nbody.terang .pd-pil span{ background:#26262B; border-color:#303036; }\nbody.terang .proses{ border-bottom-color:var(--garis); }\nbody.terang .merah,body.terang .pd-h.merah .ikon{ color:#C2543A; } body.terang .hijau,body.terang .pd-h.hijau .ikon{ color:#4F8450; }\n@media (max-width:760px){ body.terang main{ background:var(--luar); } }\n\n.daftar{ grid-template-columns:repeat(auto-fill,minmax(343px,1fr)); }\n.daftar .tombol{ gap:7px; }\n.daftar .tombol .ib:not(.utama):not(.teks){ width:31px; height:31px; border:none; background:var(--kartu2); }\n.daftar .tombol .ib .ikon{ width:15px; height:15px; }\n/* tab tahap gaya pil: aktif bergaris aksen */\n.tahap button.aktif{ box-shadow:inset 0 0 0 1.5px var(--aksen); }\nbody.terang .tahap button.aktif{ background:#FFFFFF; box-shadow:inset 0 0 0 1.5px #E0A21F; }\n@media (max-width:760px){ .daftar{ grid-template-columns:1fr; } .daftar .tombol .ib:not(.utama):not(.teks){ width:37px; height:37px; } }\n\n/* kartu gambar / video & lagu: pratinjau besar */\n.daftar.lebar{ grid-template-columns:repeat(auto-fill,minmax(440px,1fr)); }\n.daftar .grid2{ grid-template-columns:176px 1fr; gap:12px; }\n.daftar .grid2 video.prev,.daftar .grid2 img.prev{ max-height:none; object-fit:contain; background:var(--bg); }\ninput[type=\"datetime-local\"]{ color-scheme:dark; }\n.tombol:has(input){ flex-wrap:nowrap; }\n.tombol input{ min-width:0; }\n.daftar .grid2>div{ min-width:0; }\n.daftar .grid2 input[type=\"datetime-local\"]{ min-width:0; width:100%; font-size:12px; padding:12px 7px 12px 12px; }\n.tombol:has(input) .ib{ flex:none; }\nbody.terang input[type=\"datetime-local\"]{ color-scheme:light; }\n@media (max-width:760px){ .daftar.lebar{ grid-template-columns:1fr; } .daftar .grid2{ grid-template-columns:1fr; } .daftar .grid2 img.prev{ max-width:263px; margin:0 auto; } }\n.pp-bar{display:flex;justify-content:space-between;align-items:center;gap:7px}\n.pd-bentuk{display:grid;grid-template-columns:repeat(4,1fr);gap:12px}.pd-bt{display:flex;flex-direction:column;gap:7px;align-items:flex-start;padding:12px;background:var(--bg);border-radius:12px}.pd-persen{margin-left:7px;padding:4.5px 7px;border-radius:7px;background:rgba(242,181,60,.22);color:#8A5A00;font-weight:600;font-size:12px}.pd-cth2{font-family:'Space Mono',monospace;font-size:12px;margin-top:7px;padding:7px 12px;background:var(--kartu);border-radius:7px;border-left:3px solid #E0A21F}\n@media (max-width:760px){.pd-bentuk{grid-template-columns:1fr}}\n.kiri .tombol.rapat{margin-top:12px;gap:7px;flex-wrap:nowrap}.jadwal-b{display:flex;align-items:center;gap:7px;margin-top:12px;color:var(--redup)}.jadwal-b input{flex:1;min-width:0;width:100%;font-size:12px;padding:12px 7px 12px 12px}.kiri .ib.utama{padding:0 12px !important}\n\n/* rapikan v4: kartu Gambar / Video & lagu satu baris penuh */\n.daftar.lebar{grid-template-columns:1fr !important;gap:19px}\n.daftar.lebar .grid2{grid-template-columns:212px 1fr;gap:19px;align-items:start;padding:19px}\n.daftar.lebar .kiri{display:flex;flex-direction:column;gap:12px}\n.daftar.lebar .kiri img.prev{width:100%;height:auto;border-radius:12px;display:block}\n.daftar.lebar .kiri .jadwal-b,.daftar.lebar .kiri .tombol.rapat{margin-top:0}\n.daftar.lebar .kiri .tombol.rapat .ib.utama{flex:1;justify-content:center}\n.daftar.lebar .kiri .jadwal-b>span{display:none}.daftar.lebar .kiri .jadwal-b input{padding:12px}\n.daftar.lebar .grid2>div:last-child{display:flex;flex-direction:column;gap:12px}\n.daftar.lebar .grid2>div:last-child>*{margin:0 !important}\n@media (max-width:760px){.daftar.lebar .grid2{grid-template-columns:1fr}.daftar.lebar .kiri img.prev{max-width:212px;margin:0 auto}}\n\n/* kotak revisi: tombol kirim di dalam kotak, pojok kanan bawah */\n.rev-box{position:relative;margin-top:12px}\n.rev-box textarea{width:100%;min-height:81px;padding:12px 50px 12px 12px;box-sizing:border-box;resize:none}\n.rev-box .rev-kirim{position:absolute;right:7px;bottom:7px;margin:0}\n.rev-box .rev-kirim .ib{width:37px;height:37px;padding:0 !important;border-radius:50%}\n.pt-link{display:flex !important;flex-direction:row !important;justify-content:flex-start !important;gap:12px;align-items:center;text-decoration:none;color:inherit;padding:19px}.pt-link .pd-ik{flex:none}\n.fk-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:12px}.fk{display:flex;flex-direction:column;gap:4.5px}.fk select{width:100%}@media (max-width:760px){.fk-grid{grid-template-columns:1fr 1fr}}\n.st-pil{padding:4.5px 12px;border-radius:19px;font-size:12px;font-weight:600}.st-jadwal{background:rgba(242,181,60,.25);color:#8A5A00}.st-tayang{background:rgba(94,170,110,.22);color:#2E6B3E}.foto .jadwal-b input{flex:1;min-width:0;width:100%;font-size:12px;padding:12px}.foto .tombol.rapat .ib.utama{flex:1;justify-content:center}\n.kartu.bintang{padding:19px}.bt-dua{display:grid;grid-template-columns:1fr 1fr;gap:12px;margin-top:12px}.bt-r{display:flex;gap:12px;align-items:flex-start}.bt-s{flex:none;width:37px;height:37px;border-radius:50%;display:flex;align-items:center;justify-content:center}.bt-s svg{width:19px;height:19px}.bt-s.kuning{background:rgba(242,181,60,.28)}.bt-s.kuning svg{fill:#F2B53C;stroke:#C98A00}.bt-s.ungu{background:rgba(138,99,210,.22)}.bt-s.ungu svg{fill:#8A63D2;stroke:#5B3BA6}.bt-n{font-size:23px;margin:4.5px 0}.bt-baris{margin-bottom:19px}\n.bt-k{display:inline-flex;width:14px;height:14px}.bt-k svg{width:14px;height:14px}.bt-k.kuning svg{fill:#F2B53C;stroke:#C98A00}.bt-k.ungu svg{fill:#8A63D2;stroke:#5B3BA6}\n.daftar{grid-template-columns:repeat(auto-fill,minmax(380px,1fr))}\n.daftar .kartu>.tombol{flex-wrap:nowrap;gap:4.5px}\n.daftar .kartu>.tombol .ib:not(.utama):not(.teks){width:31px;height:31px;border-radius:7px !important}\n.daftar .kartu>.tombol .ib.utama{height:31px;padding:0 12px !important}\n.foto .tombol .ib{height:31px}.foto .tombol .ib:not(.utama){width:31px}.foto .tombol .ib.utama{padding:0 12px !important}\n.foto .jadwal-b input{padding:7px 12px;font-size:12px}\n@media (max-width:760px){.daftar{grid-template-columns:1fr}.daftar .kartu>.tombol{flex-wrap:wrap}}\n\n/* tab Status: kecil, sebaris dengan dropdown bulan. Jarak ikut skala emas 4,5 / 7 / 12 / 19 */\n.tab-baris{display:flex;align-items:center;flex-wrap:wrap;gap:12px;margin:0 0 19px}\n.tab-st{display:inline-flex;gap:4.5px;margin:0;padding:4.5px;border-radius:12px;background:var(--kartu);grid-template-columns:none}\n.tab-st button{display:inline-flex;align-items:center;gap:7px;padding:7px 12px;border:none;border-radius:7px;background:none !important;box-shadow:none !important;font-size:12px;line-height:1.6}\n.tab-st button .lbl{font-size:12px;color:var(--redup)}\n.tab-st button .n{font-size:12px;font-weight:600;line-height:1;color:var(--teks)}\n.tab-st button.aktif,body.terang .tab-st button.aktif{background:#F2B53C !important;box-shadow:none !important}\n.tab-st button.aktif .lbl,.tab-st button.aktif .n,body.terang .tab-st button.aktif .lbl{color:#141414 !important;font-weight:600}\n.tab-baris select{font-size:12px;padding:12px 19px !important;background:var(--kartu);border-radius:12px}\n.daftar .kartu .tombol .ib.teks{height:31px;padding:0 12px !important;border-radius:7px !important}.ft .tombol .ib.utama{height:31px;padding:0 12px !important}.ft{margin-top:12px}.ft .fk-grid{grid-template-columns:repeat(3,1fr);gap:7px}.ft select{font-size:12px;padding:7px 12px}.ft .tombol{margin-top:12px}\n@media (max-width:760px){.ft .fk-grid{grid-template-columns:1fr}}\n.pp-kepala{display:flex;justify-content:space-between;align-items:flex-start;gap:12px}.jr{display:grid;grid-template-columns:auto auto;column-gap:12px;row-gap:4.5px;align-items:center;flex:none;margin:0;padding:7px 12px;background:var(--bg);border-radius:12px;font-size:12px;line-height:1.6}.jr .bt-s{width:31px;height:31px;grid-row:span 2}.jr-i .redup{min-width:50px}.jr .bt-s svg{width:14px;height:14px}.jr-t{font-weight:600;font-size:14px}.jr-i{display:inline-flex;align-items:center;gap:7px}.jr-i b{font-size:14px;font-weight:600}.pp-bar{flex-direction:column;align-items:flex-start;gap:4.5px}.pp-bar .redup{white-space:nowrap}.pp-m{margin-top:12px}.pp-n{flex-direction:column;gap:0;margin-top:12px}.pp-n span{white-space:nowrap}\n.sb-r{display:grid;grid-template-columns:minmax(0,1.618fr) minmax(0,1fr) 19px 94px;gap:12px;align-items:center;padding:7px 0;border-bottom:1px solid var(--garis)}.sb-r:last-child{border-bottom:none}.sb-l{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.sb-bar{height:7px;border-radius:4.5px;background:var(--kartu2);overflow:hidden}.sb-bar i{display:block;height:100%;border-radius:4.5px}.sb-n{text-align:right;font-variant-numeric:tabular-nums}.sb-v{text-align:right;white-space:nowrap}\n@media (max-width:760px){.sb-r{grid-template-columns:110px 1fr 31px}.sb-v{display:none}}\n.sb-t td,.sb-t th{padding:7px 12px}.sb-t tr:last-child td{border-bottom:none}.sb-t .sb-0 td{color:var(--redup)}.sb-t .sb-0 .chip{opacity:.5}\n.sk-g{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:12px}.sk{position:relative;display:flex;flex-direction:column;gap:12px;padding:19px;border-radius:12px;background:color-mix(in srgb,var(--w) 12%,var(--kartu));box-shadow:inset 0 0 0 1px color-mix(in srgb,var(--w) 30%,transparent)}.sk.nol{opacity:.5}.sk-h{display:flex;gap:12px;align-items:center;min-width:0}.sk-h b{font-size:14px;font-weight:600;display:block;line-height:1.3}.sk-h .redup{font-size:12px;line-height:1.3}.sk-ik{flex:none;width:37px;height:37px;border-radius:50%;display:flex;align-items:center;justify-content:center;background:color-mix(in srgb,var(--w) 28%,transparent)}.sk-n{display:flex;align-items:baseline;gap:7px;margin-top:auto}.sk-big{font-size:37px;font-weight:700;line-height:1;letter-spacing:-.02em}.sk-st{display:grid;grid-template-columns:1fr 1fr;gap:7px}.sk-st div{display:flex;flex-direction:column}.sk-st b,.sk-er b{font-size:14px;font-weight:600;font-variant-numeric:tabular-nums}.sk-st .redup,.sk-er .redup{font-size:12px}.sk-er{display:flex;justify-content:space-between;align-items:baseline}.sk-bar{height:4.5px;border-radius:4.5px;background:color-mix(in srgb,var(--w) 20%,transparent);overflow:hidden;margin-top:4.5px}.sk-bar i{display:block;height:100%;background:var(--w);border-radius:4.5px}.sk-top{margin-left:auto;align-self:center;white-space:nowrap;font-size:12px;font-weight:600;line-height:1.6;padding:0 7px;border-radius:7px;background:var(--w);color:#141414}\n.pr-list{display:flex;flex-direction:column}.pr{display:grid;grid-template-columns:19px 50px minmax(0,1fr) 61px 61px;gap:12px;align-items:center;padding:7px;margin:0 -7px;border-radius:12px;color:inherit;text-decoration:none}a.pr:hover{background:var(--bg)}.pr-no{font-family:'Space Mono',monospace;font-weight:700;font-size:12px;color:var(--redup);text-align:center}.pr-img{width:50px;aspect-ratio:4/5;border-radius:7px;overflow:hidden;background:#222;display:flex;align-items:center;justify-content:center}.pr-img img.prev{width:100%;height:100%;object-fit:cover;border-radius:0;box-shadow:none !important}.pr-img .redup{font-size:12px}.pr-i{display:flex;flex-direction:column;gap:4.5px;min-width:0}.pr-t{display:flex;align-items:center;gap:7px}.pr-t .chip{font-size:12px;padding:0 7px;line-height:1.6}.pr-t .redup{font-size:12px;white-space:nowrap}.pr-q{font-size:12px;color:var(--redup);overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.pr-m{display:flex;flex-direction:column;align-items:flex-end;line-height:1.3}.pr-m b{font-size:14px;font-weight:600;font-variant-numeric:tabular-nums}.pr-m .redup{font-size:12px}\n.pr-grup{--g:#5EAA6E;margin-top:19px;padding:7px 12px;border-radius:12px;background:color-mix(in srgb,var(--g) 8%,transparent);box-shadow:inset 0 0 0 1px color-mix(in srgb,var(--g) 25%,transparent)}.pr-grup.turun{--g:#E0715A}.pr-kepala{display:grid;grid-template-columns:19px 50px minmax(0,1fr) 61px 61px;gap:12px;align-items:center;padding:4.5px 0 7px}.pr-lbl{grid-column:1/4;justify-self:start;font-size:12px;font-weight:600;line-height:1.6;padding:0 7px;border-radius:7px;background:var(--g);color:#fff}.pr-kol{font-size:12px;color:var(--redup);text-align:right}.pr-grup .pr{margin:0;padding:7px 0;border-radius:0;border-top:1px solid color-mix(in srgb,var(--g) 18%,transparent)}.pr-grup a.pr:hover{background:color-mix(in srgb,var(--g) 10%,transparent)}.pr-grup .pr-no{color:var(--g)}\n.po{margin-top:19px;display:flex;flex-direction:column;gap:12px}.po a{color:inherit;text-decoration:none}.po-atas{display:grid;grid-template-columns:minmax(0,1.618fr) minmax(0,1fr);gap:12px}.po-hero{display:grid;grid-template-columns:94px minmax(0,1fr);gap:12px;padding:12px;border-radius:12px;background:var(--bg);box-shadow:inset 0 0 0 1.5px var(--teks)}.po-img{position:relative;aspect-ratio:4/5;border-radius:7px;overflow:hidden;background:#222;display:flex;align-items:center;justify-content:center}.po-img img.prev,.po-img3 img.prev{width:100%;height:100%;object-fit:cover;border-radius:0;box-shadow:none !important}.po-no{position:absolute;top:4.5px;left:4.5px;height:19px;padding:0 7px;border-radius:12px;background:var(--teks);color:var(--kartu);font-size:12px;font-weight:700;display:flex;align-items:center;gap:4.5px;box-shadow:0 1px 4.5px rgba(0,0,0,.25)}.po-no svg{width:12px;height:12px}.po-no.n1{background:#F2B53C;color:#3a2a05}.po-no.n2{background:#D3D6DC;color:#2b2e33}.po-no.n3{background:#CD8A4E;color:#2e1a08}.po-no.lm{background:#E0705F;color:#fff}.po-isi{display:flex;flex-direction:column;gap:4.5px;min-width:0}.po-q{font-size:12px;color:var(--redup);overflow:hidden;text-overflow:ellipsis;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical}.po-m{display:grid;grid-template-columns:1fr 1fr;gap:12px;margin-top:auto}.po-m>span{display:flex;flex-direction:column}.po-m .redup{font-size:12px}.po-m b{font-size:23px;font-weight:700;line-height:1.2;font-variant-numeric:tabular-nums}.po-bar{display:block;height:4.5px;border-radius:4.5px;background:color-mix(in srgb,var(--teks) 10%,transparent);overflow:hidden;margin-top:4.5px}.po-bar i{display:block;height:100%;border-radius:4.5px;background:var(--teks)}.po-kanan{display:flex;flex-direction:column;gap:12px}.po-sisi{flex:1;display:grid;grid-template-columns:37px minmax(0,1fr);gap:12px;align-items:center;padding:12px;border-radius:12px;background:var(--bg)}.po-sisi .pr-img{width:37px}.po-m3{display:grid;grid-template-columns:1fr 1fr;gap:7px}.po-m3>span{display:flex;flex-direction:column;line-height:1.3}.po-m3 b{font-size:14px;font-weight:600;font-variant-numeric:tabular-nums}.po-m3 i{font-style:normal;font-size:12px;color:var(--redup)}.po-no2{font-family:'Space Mono',monospace;font-weight:700;font-size:12px;color:var(--redup)}.po-m2{font-size:12px;color:var(--redup);overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.po-m2 b{color:var(--teks);font-size:14px}.po-bawah{display:flex;align-items:center;gap:12px;padding:7px 12px;border-radius:12px;box-shadow:inset 0 0 0 1px var(--garis)}.po-wl{flex:none;font-size:12px;font-weight:600;color:var(--redup)}.po-wg{flex:1;display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:7px}.po-lemah{display:flex;align-items:center;gap:7px;min-width:0;opacity:.7}.po-lemah .chip{font-size:12px;padding:0 7px;line-height:1.6;align-self:flex-start}.po-img3{flex:none;width:31px;aspect-ratio:4/5;border-radius:4.5px;overflow:hidden;background:#222;display:flex;align-items:center;justify-content:center}.po-img3 .redup{display:none}@media (max-width:1100px){.po-atas{grid-template-columns:1fr}.po-wg{grid-template-columns:1fr}}\n.po-lbl{font-size:12px;font-weight:600;color:var(--redup);margin-top:7px}.po-best{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px;align-items:start}.po-weak{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px;align-items:start}.po-t .pr-t{justify-content:space-between;gap:7px}.po-ks{font-size:12px;font-weight:600;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.po-t{display:flex;flex-direction:column;gap:7px;min-width:0;padding:7px;border-radius:12px}a.po-t:hover{background:var(--bg)}.po-gb{position:relative;display:flex;align-items:center;justify-content:center;aspect-ratio:4/5;border-radius:7px;overflow:hidden;background:#222}.po-gb img.prev{width:100%;height:100%;object-fit:cover;border:none;border-radius:0;box-shadow:none !important}.po-gb .po-no{position:absolute;top:7px;left:7px}.po-m4{display:grid;grid-template-columns:1fr 1fr;gap:7px}.po-m4>span{display:flex;flex-direction:column;line-height:1.3}.po-m4 b{font-size:14px;font-weight:600;font-variant-numeric:tabular-nums}.po-m4 i{font-style:normal;font-size:12px;color:var(--redup)}/* Kerjaan: tab tahap ringkas + kartu gambar/video besar */.tab-baris .tahap.tab-st{display:inline-flex;margin:0}.tab-baris .tab-st{max-width:100%;overflow-x:auto;scrollbar-width:none}.tab-baris .tab-st button{flex:none;white-space:nowrap;padding:7px 12px}.tab-baris .tab-st{padding:7px;gap:7px;border-radius:19px}.tab-baris .tab-st button{height:37px;padding:0 19px;border-radius:12px;gap:7px}.tab-baris .tab-st button .lbl,.tab-baris .tab-st button .n{font-size:14px}.tab-baris .tab-st button .lbl{gap:7px}.tab-baris .tab-st button .lbl .ikon{width:18px;height:18px}.tab-baris .ib{height:50px !important;min-width:50px;padding:0 19px !important;border-radius:19px !important;font-size:14px !important;gap:7px;justify-content:center}.tab-baris .ib .ikon{width:18px;height:18px}.tab-baris .ib:not(:has(span)){padding:0 !important;width:50px}.tab-baris .tombol{gap:12px}.tab-baris select{height:50px;font-size:14px !important;padding:0 50px 0 19px !important;border-radius:19px;-webkit-appearance:none;-moz-appearance:none;appearance:none;background-image:url(\"data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='%23999' stroke-width='2.4' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpath d='M6 9l6 6 6-6'/%3E%3C/svg%3E\") !important;background-repeat:no-repeat !important;background-position:right 19px center !important;background-size:14px 14px !important;width:auto}.tab-baris>.redup,.tab-baris>span{font-size:14px}.tab-st button .lbl .ikon{width:14px;height:14px}.daftar.lebar{grid-template-columns:repeat(auto-fill,minmax(min(100%,263px),1fr)) !important;gap:19px;align-items:start}.daftar.lebar .grid2{display:flex !important;flex-direction:column;gap:12px;padding:12px !important}.daftar.lebar .kiri{display:contents}.daftar.lebar .kiri img.prev,.daftar.lebar .kiri video.prev{width:100% !important;max-width:none !important;height:auto;aspect-ratio:4/5;object-fit:cover;border-radius:7px;margin:0 !important;order:0}.daftar.lebar .kiri>.redup{order:0;aspect-ratio:4/5;display:flex;align-items:center;justify-content:center;background:var(--bg);border-radius:7px}.daftar.lebar .grid2>div:last-child{order:1;padding:0 7px;gap:7px !important}.daftar.lebar .kiri .jadwal-b{order:2;margin:0 7px !important}.daftar.lebar .kiri .tombol.rapat{order:3;margin:0 7px 7px !important}/* Tugas */\n.tg-atas{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1.618fr);gap:19px;margin-bottom:19px}\n.tg-atas>.kartu{margin:0}\n.tg-hero{padding:31px;display:flex;flex-direction:column;gap:12px;justify-content:center}\n.tg-big{display:flex;align-items:baseline;gap:12px;flex-wrap:wrap}\n.tg-big b{font-size:37px;font-weight:700;line-height:1;letter-spacing:-.02em}\n.tg-big span{font-size:18px;font-weight:600}\n.tg-ok{display:inline-flex !important;align-items:center;justify-content:center;width:37px;height:37px;border-radius:50%;background:var(--aksen);color:#141414}\n.tg-ok svg{width:18px;height:18px}\n.tg-bar{display:flex;gap:4.5px;height:12px}\n.tg-bar i{background:var(--aksen);border-radius:7px;min-width:12px}\n.tg-leg{display:flex;flex-wrap:wrap;gap:7px 19px;font-size:12px;color:var(--redup)}\n.tg-leg span{display:inline-flex;align-items:center;gap:7px}\n.tg-leg i{width:7px;height:7px;border-radius:50%;background:var(--aksen)}\n.tg-leg b{color:var(--teks);font-weight:600}\n.tg-hari{display:grid;grid-template-columns:repeat(7,minmax(0,1fr));gap:7px}\n.tg-d{display:flex;flex-direction:column;align-items:center;gap:4.5px;padding:12px 0;border:none;border-radius:12px;background:var(--bg);color:var(--teks);font:inherit;cursor:pointer;min-width:0}\n.tg-d>span.redup{font-size:12px}\n.tg-d b{font-size:14px;font-weight:600}\n.tg-d.ini{box-shadow:inset 0 0 0 1.5px var(--aksen)}\n.tg-m{display:inline-flex;align-items:center;justify-content:center;width:19px;height:19px;border-radius:50%;background:var(--aksen);color:#141414;font-size:12px;font-weight:700}\n.tg-d.kos .tg-m{background:none;border:1.5px dashed var(--redup);color:var(--redup)}\n.tg-d.kos .tg-m svg{width:12px;height:12px}\n.tg-d:hover{background:var(--kartu2)}\n.tg-jr{margin:0 0 12px}\n.tg-peran{display:grid;grid-template-columns:repeat(auto-fit,minmax(343px,1fr));gap:12px;margin-bottom:19px;align-items:stretch}\n.tg-p{margin:0;padding:19px;display:flex;flex-direction:column;gap:12px}\n.tg-ph{display:flex;align-items:center;gap:12px}\n.tg-ph>div{flex:1;min-width:0}\n.tg-pi{display:inline-flex;align-items:center;justify-content:center;width:37px;height:37px;border-radius:12px;background:var(--aksen);color:#141414;flex:none}\n.tg-pi svg{width:18px;height:18px}\n.tg-pn2{font-size:18px;font-weight:600;line-height:1.3}\n.tg-pj{display:inline-flex;align-items:center;justify-content:center;min-width:31px;height:31px;padding:0 7px;border-radius:19px;background:var(--aksen);color:#141414;font-size:14px;font-weight:700;flex:none}\n.tg-pj.nol{background:var(--bg);color:var(--redup)}\n.tg-pj svg{width:14px;height:14px}\n.tg-pb{display:flex;flex-direction:column;gap:7px}\n.tg-r{display:flex;align-items:center;gap:12px;padding:12px;border:none;border-radius:12px;background:var(--bg);color:var(--teks);font:inherit;text-align:left;cursor:pointer;width:100%}\n.tg-r:hover{background:var(--kartu2)}\n.tg-i{display:inline-flex;align-items:center;justify-content:center;width:31px;height:31px;border-radius:50%;background:rgba(242,181,60,.18);color:var(--aksen);flex:none}\n.tg-i svg{width:14px;height:14px}\n.tg-r.merah .tg-i{background:rgba(224,113,90,.18);color:#E0715A}\n.tg-rt{display:flex;flex-direction:column;flex:1;min-width:0}\n.tg-rt b{font-size:14px;font-weight:600}\n.tg-rt .redup{font-size:12px}\n.tg-n2{font-size:23px;font-weight:700;line-height:1;flex:none}\n.tg-sel{display:inline-flex;color:var(--redup);flex:none}\n.tg-sel svg{width:18px;height:18px}\n.tg-pn{display:inline-flex;color:var(--redup);flex:none}\n.tg-pn svg{width:14px;height:14px}\n.tg-sor{display:grid;grid-template-columns:repeat(auto-fit,minmax(212px,1fr));gap:12px}\n.tg-s{display:flex;gap:12px;align-items:flex-start;padding:12px;border-radius:12px;background:var(--bg)}\n.tg-s>div{display:flex;flex-direction:column;gap:4.5px;align-items:flex-start;min-width:0}\n@media (max-width:760px){.tg-atas{grid-template-columns:1fr}.tg-hero{padding:19px}}\n/* Pilih akun */\n.akun-p{margin:0 7px 12px;display:flex;flex-direction:column;gap:4.5px}\n.akun-p select{width:100%;height:37px;font-size:12px;padding:0 31px 0 12px;border-radius:12px;-webkit-appearance:none;appearance:none;background-image:url(\"data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='%23999' stroke-width='2.4' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpath d='M6 9l6 6 6-6'/%3E%3C/svg%3E\");background-repeat:no-repeat;background-position:right 12px center;background-size:12px 12px}\n.app.mini .akun-p{display:none}\n.akun-kosong{text-align:center;padding:50px 19px}\n.akun-kosong h3{font-size:18px;margin:0 0 7px}\n.tab-st button.gg:not(.aktif) .n{color:#E0715A !important}.tab-st button.gg.aktif,body.terang .tab-st button.gg.aktif{background:#E0715A !important}.tab-st button.gg.aktif .lbl,.tab-st button.gg.aktif .n{color:#fff !important}.tg-r.merah .tg-n2{color:#E0715A}.tg-r.merah .tg-rt b{color:#E0715A}.tab-st button.gg:not(.aktif) .lbl{color:#E0715A}.tab-st button.gg0 .lbl,.tab-st button.gg0 .n{color:var(--redup) !important;font-weight:400}.tab-st button.gg0.aktif,body.terang .tab-st button.gg0.aktif{background:var(--kartu2) !important}.tg-r.nol .tg-i{background:var(--kartu);color:var(--redup)}.tg-r.nol .tg-rt b{color:var(--redup);font-weight:600}.spin-k{display:inline-flex;width:31px;height:31px;align-items:center;justify-content:center;color:var(--aksen)}.spin-k svg{width:18px;height:18px;animation:putar 1s linear infinite}@keyframes putar{to{transform:rotate(360deg)}}\n</style>\n</head>\n<body class=\"terang\">\n<div class=\"app\" id=\"app\">\n<aside>\n  <div class=\"merek\"><div class=\"logo\">Y</div><span>Y.UUS</span><button class=\"lipat\" title=\"Sembunyikan / tampilkan menu\" onclick=\"lipat()\"><svg class=\"ikon\" viewBox=\"0 0 24 24\"><rect x=\"3\" y=\"3\" width=\"18\" height=\"18\" rx=\"2\"/><path d=\"M9 3v18\"/></svg></button></div>\n  <div class=\"akun-p\"><span class=\"redup\" style=\"font-size:12px\">AKUN</span><select id=\"akunPilih\" onchange=\"gantiAkun(this.value)\"></select></div>\n  <div class=\"grup\">MENU</div>\n  <nav id=\"nav\"></nav>\n  <nav class=\"aksi-bawah\" id=\"aksiBawah\"></nav>\n</aside>\n<main id=\"isi\"><div class=\"kosong\">Memuat…</div></main>\n</div>\n<div id=\"toast\"></div>\n\n<script>\nvar DATA = null, DATA_ASLI = null, HAL = 'tugas';\nvar AKUN_UTAMA = 'i.hahihuheho', AKUN = AKUN_UTAMA, DAFTAR_AKUN = [AKUN_UTAMA,'Akun B'];\nfunction saringAkun(d){\n  if(!d || AKUN===AKUN_UTAMA) return d;\n  var c = {}; Object.keys(d).forEach(function(x){ c[x]=d[x]; });\n  ['konten','riset','performa','follower','log'].forEach(function(x){ if(c[x]) c[x]=[]; });\n  return c;\n}\nfunction gantiAkun(a){ AKUN=a; JUARA=null; DATA = saringAkun(DATA_ASLI); HAL='tugas'; gambar(); }\nfunction pilihAkun(){ var e=document.getElementById('akunPilih'); if(e) e.innerHTML = DAFTAR_AKUN.map(function(a){ return '<option'+(a===AKUN?' selected':'')+'>'+esc(a)+'</option>'; }).join(''); }\nvar HALAMAN = [['tugas','Tugas'],['tren','Insight'],['antrian','Kreatif'],['jadwal','Status'],['performa','Performa'],['pedoman','Pedoman'],['pengaturan','Pengaturan'],['log','Log']];\nvar TAHAP = null;\nfunction ganti(){ document.body.classList.toggle('terang'); try{ localStorage.setItem('tema', document.body.classList.contains('terang')?'terang':'gelap'); }catch(e){} nav(); gambar(); }\nfunction lipat(){ var a=document.getElementById('app'); a.classList.toggle('mini'); try{ localStorage.setItem('menuMini', a.classList.contains('mini')?'1':''); }catch(e){} }\ndocument.addEventListener('DOMContentLoaded', function(){ try{ if(localStorage.getItem('tema')==='gelap') document.body.classList.remove('terang'); if(localStorage.getItem('menuMini')) document.getElementById('app').classList.add('mini'); }catch(e){} });\n// Ikon garis (gaya Lucide). Label muncul pas kursor diarahkan (data-tip).\nvar IKON = {\n  tambah:'<path d=\"M12 5v14M5 12h14\"/>',\n  bookmark:'<path d=\"m19 21-7-4-7 4V5a2 2 0 0 1 2-2h10a2 2 0 0 1 2 2z\"/>',\n  acak:'<path d=\"M2 18h1.4c1.3 0 2.5-.6 3.3-1.7l6.1-8.6c.7-1.1 2-1.7 3.3-1.7H22\"/><path d=\"m18 2 4 4-4 4\"/><path d=\"M2 6h1.9c1.5 0 2.9.9 3.6 2.2\"/><path d=\"M22 18h-5.9c-1.3 0-2.6-.7-3.3-1.8l-.5-.8\"/><path d=\"m18 14 4 4-4 4\"/>',\n  ide:'<path d=\"M9 18h6M10 22h4\"/><path d=\"M12 2a7 7 0 0 0-4 12.7c.6.5 1 1.3 1 2.1V17h6v-.2c0-.8.4-1.6 1-2.1A7 7 0 0 0 12 2z\"/>',\n  performa:'<path d=\"M3 3v18h18\"/><path d=\"M7 16v-4M12 16V8M17 16v-7\"/>',\n  tugas:'<path d=\"m3 17 2 2 4-4\"/><path d=\"m3 7 2 2 4-4\"/><path d=\"M13 6h8M13 12h8M13 18h8\"/>',\n  antrian:'<path d=\"M22 12h-6l-2 3h-4l-2-3H2\"/><path d=\"M5.45 5.11 2 12v6a2 2 0 0 0 2 2h16a2 2 0 0 0 2-2v-6l-3.45-6.89A2 2 0 0 0 16.76 4H7.24a2 2 0 0 0-1.79 1.11z\"/>',\n  jadwal:'<rect x=\"3\" y=\"4\" width=\"18\" height=\"18\" rx=\"2\"/><path d=\"M16 2v4M8 2v4M3 10h18\"/>',\n  tren:'<path d=\"M22 7 13.5 15.5 8.5 10.5 2 17\"/><path d=\"M16 7h6v6\"/>',\n  pedoman:'<path d=\"M2 3h6a4 4 0 0 1 4 4v14a3 3 0 0 0-3-3H2z\"/><path d=\"M22 3h-6a4 4 0 0 0-4 4v14a3 3 0 0 1 3-3h7z\"/>',\n  pengaturan:'<path d=\"M4 21v-7M4 10V3M12 21v-9M12 8V3M20 21v-5M20 12V3M1 14h6M9 8h6M17 16h6\"/>',\n  log:'<path d=\"M8 6h13M8 12h13M8 18h13M3 6h.01M3 12h.01M3 18h.01\"/>',\n  konsep:'<path d=\"M12 20h9\"/><path d=\"M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4z\"/>',\n  bintang:'<path d=\"m12 3 2.7 5.6 6.1.8-4.5 4.2 1.1 6.1L12 16.8 6.6 19.7l1.1-6.1L3.2 9.4l6.1-.8z\"/>',\n  gambar:'<rect x=\"3\" y=\"3\" width=\"18\" height=\"18\" rx=\"2\"/><circle cx=\"9\" cy=\"9\" r=\"2\"/><path d=\"m21 15-3.1-3.1a2 2 0 0 0-2.8 0L6 21\"/>',\n  video:'<path d=\"m22 8-6 4 6 4V8z\"/><rect x=\"2\" y=\"6\" width=\"14\" height=\"12\" rx=\"2\"/>',\n  proses:'<path d=\"M21 12a9 9 0 1 1-6.2-8.6\"/>',\n  gagal:'<circle cx=\"12\" cy=\"12\" r=\"10\"/><path d=\"M12 8v4M12 16h.01\"/>',\n  cek:'<path d=\"M20 6 9 17l-5-5\"/>',\n  edit:'<path d=\"M12 20h9\"/><path d=\"M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4z\"/>',\n  revisi:'<path d=\"M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z\"/>',\n  buang:'<path d=\"M3 6h18M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6M8 6V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2\"/>',\n  batal:'<path d=\"M9 14 4 9l5-5\"/><path d=\"M4 9h11a5 5 0 0 1 0 10h-4\"/>',\n  ulang:'<path d=\"M3 12a9 9 0 0 1 15-6.7L21 8\"/><path d=\"M21 3v5h-5\"/><path d=\"M21 12a9 9 0 0 1-15 6.7L3 16\"/><path d=\"M3 21v-5h5\"/>',\n  musik:'<path d=\"M9 18V5l12-2v13\"/><circle cx=\"6\" cy=\"18\" r=\"3\"/><circle cx=\"18\" cy=\"16\" r=\"3\"/>',\n  dengar:'<path d=\"M11 5 6 9H2v6h4l5 4V5z\"/><path d=\"M15.5 8.5a5 5 0 0 1 0 7M19 5a10 10 0 0 1 0 14\"/>',\n  simpan:'<path d=\"M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z\"/><path d=\"M17 21v-8H7v8M7 3v5h8\"/>',\n  kirim:'<path d=\"m22 2-7 20-4-9-9-4z\"/><path d=\"M22 2 11 13\"/>',\n  daun:'<path d=\"M11 20A7 7 0 0 1 9.8 6.1C15.5 5 17 4.5 19 2c1 2 2 4.2 2 8 0 5.5-4.8 10-10 10z\"/><path d=\"M2 21c0-3 1.9-5.4 5.2-6.1\"/>',\n  api:'<path d=\"M8.5 14.5A2.5 2.5 0 0 0 11 12c0-1.4-.5-2-1-3-1.1-2.1-.2-4 2-6 .5 2.5 2 4.9 4 6.5 2 1.6 3 3.5 3 5.5a7 7 0 1 1-14 0c0-1.2.4-2.3 1-3.3.3 1.7 1.4 2.8 2.5 2.8z\"/>',\n  rumah:'<path d=\"m3 10 9-7 9 7v10a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z\"/><path d=\"M9 22V12h6v10\"/>',\n  duaorang:'<circle cx=\"9\" cy=\"7\" r=\"4\"/><path d=\"M2 21v-2a4 4 0 0 1 4-4h6a4 4 0 0 1 4 4v2\"/><path d=\"M16 3.1a4 4 0 0 1 0 7.8M22 21v-2a4 4 0 0 0-3-3.9\"/>',\n  hati:'<path d=\"M19 14c1.5-1.5 3-3.2 3-5.5A5.5 5.5 0 0 0 16.5 3c-1.8 0-3 .5-4.5 2-1.5-1.5-2.7-2-4.5-2A5.5 5.5 0 0 0 2 8.5c0 2.3 1.5 4 3 5.5l7 7z\"/>',\n  tas:'<rect x=\"2\" y=\"7\" width=\"20\" height=\"14\" rx=\"2\"/><path d=\"M16 21V5a2 2 0 0 0-2-2h-4a2 2 0 0 0-2 2v16\"/>',\n  orang:'<circle cx=\"12\" cy=\"8\" r=\"5\"/><path d=\"M20 21a8 8 0 0 0-16 0\"/>',\n  target:'<circle cx=\"12\" cy=\"12\" r=\"10\"/><circle cx=\"12\" cy=\"12\" r=\"6\"/><circle cx=\"12\" cy=\"12\" r=\"2\"/>',\n  gunting:'<circle cx=\"6\" cy=\"6\" r=\"3\"/><circle cx=\"6\" cy=\"18\" r=\"3\"/><path d=\"M20 4 8.1 15.9M14.5 14.5 20 20M8.1 8.1 12 12\"/>',\n  kutip:'<path d=\"M3 21c3 0 7-1 7-8V5c0-1.2-.8-2-2-2H4c-1.2 0-2 .8-2 2v6c0 1.2.8 2 2 2h3c0 4-2 6-4 6z\"/><path d=\"M15 21c3 0 7-1 7-8V5c0-1.2-.8-2-2-2h-4c-1.2 0-2 .8-2 2v6c0 1.2.8 2 2 2h3c0 4-2 6-4 6z\"/>',\n  mata:'<path d=\"M2 12s3-7 10-7 10 7 10 7-3 7-10 7-10-7-10-7z\"/><circle cx=\"12\" cy=\"12\" r=\"3\"/>',\n  koin:'<circle cx=\"8\" cy=\"8\" r=\"6\"/><path d=\"M18.1 10.4A6 6 0 1 1 10.3 18M7 6h1v4\"/>',\n  petir:'<path d=\"M13 2 3 14h9l-1 8 10-12h-9z\"/>',\n  chat:'<path d=\"M7.9 20A9 9 0 1 0 4 16.1L2 22z\"/>',\n  senyum:'<circle cx=\"12\" cy=\"12\" r=\"10\"/><path d=\"M8 14s1.5 2 4 2 4-2 4-2M9 9h.01M15 9h.01\"/>',\n  silang:'<path d=\"M18 6 6 18M6 6l12 12\"/>',\n  perisai:'<path d=\"M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z\"/>',\n  jam:'<circle cx=\"12\" cy=\"12\" r=\"10\"/><path d=\"M12 6v6l4 2\"/>',\n  panah:'<path d=\"M5 12h14M12 5l7 7-7 7\"/>',\n  matahari:'<circle cx=\"12\" cy=\"12\" r=\"4\"/><path d=\"M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4\"/>',\n  bulan:'<path d=\"M21 12.8A9 9 0 1 1 11.2 3a7 7 0 0 0 9.8 9.8z\"/>',\n  sinyal:'<path d=\"M5 12.6a10 10 0 0 1 14 0M8.5 16.1a5 5 0 0 1 7 0M2 8.8a15 15 0 0 1 20 0M12 20h.01\"/>'\n};\nfunction I(n){ return '<svg class=\"ikon\" viewBox=\"0 0 24 24\">'+(IKON[n]||'')+'</svg>'; }\n/** Tombol ikon bulat. tip = label pas disorot. kelas 'utama' = tombol isi dengan teks pendek. */\nfunction ib(ikon, tip, klik, kelas, teks){\n  return '<button class=\"ib '+(kelas||'')+'\" data-tip=\"'+tip+'\" onclick=\"'+klik+'\">'+I(ikon)+(teks?'<span>'+teks+'</span>':'')+'</button>';\n}\n\nfunction toast(t){ var e=document.getElementById('toast'); e.textContent=t; e.style.display='block'; e.onclick=function(){e.style.display='none';}; clearTimeout(window._tt); window._tt=setTimeout(function(){e.style.display='none';}, 15000); }\nfunction esc(s){ return String(s||'').replace(/[&<>\"]/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','\"':'&quot;'}[c];}); }\nfunction muat(){ google.script.run.withSuccessHandler(function(d){ DATA_ASLI=d; DATA=saringAkun(d); JUARA=null; gambar(); jagaSegar(); }).withFailureHandler(gagal).apiData(); }\n// Selama ada yang diproses, halaman ngecek sendiri tiap 30 detik (kecuali lagi ngetik).\nfunction jagaSegar(){\n  clearTimeout(window._segar);\n  var ada = DATA.konten.some(function(x){ return x.status==='Antre visual' || x.status==='Konsep OK'; });\n  if(ada) window._segar = setTimeout(function(){\n    var a=document.activeElement; if(a && (a.tagName==='TEXTAREA'||a.tagName==='INPUT') && a.value){ jagaSegar(); return; }\n    if(HAL==='antrian' || HAL==='tugas') muat(); else jagaSegar(); }, 30000);\n}\nfunction gagal(e){ toast('Error: '+(e.message||e)); }\n// Aksi yang makan waktu (nulis ulang lewat AI): kartunya dipindah ke tab Diproses sampai selesai.\nvar PROSES_LABEL = {revisiKonsep:'nulis ulang konsep', ubahMatrix:'ubah pilar/konteks/bentuk', ubahBentuk:'ganti bentuk', gantiKonsep:'bikin konsep pengganti', ulangSound:'cari lagu lain'};\nvar SEDANG = {};\nfunction aksi(a,id,isi,tombol){\n  if(PROSES_LABEL[a] && id){ SEDANG[id]=PROSES_LABEL[a]; tombol=null; if(HAL==='antrian') gambar(); toast('Lagi diproses. Kartunya ada di tab Diproses sampai selesai.'); }\n  if(tombol){ tombol.disabled=true; tombol.classList.add('muter'); tombol.innerHTML=I('proses'); }\n  google.script.run.withSuccessHandler(function(m){ delete SEDANG[id]; toast(m); muat(); }).withFailureHandler(function(e){ delete SEDANG[id]; gagal(e); muat(); }).apiAksi(a,id,isi||'');\n}\nfunction nav(){\n  document.getElementById('nav').innerHTML = HALAMAN.map(function(h){\n    return '<button class=\"'+(HAL===h[0]?'aktif':'')+'\" data-tip=\"'+h[1]+'\" onclick=\"HAL=\\''+h[0]+'\\';gambar()\">'+I(h[0])+'<span>'+h[1]+'</span></button>'; }).join('');\n  document.getElementById('aksiBawah').innerHTML =\n\n    '<button onclick=\"ganti()\" data-tip=\"Ganti tema\">'+I(document.body.classList.contains('terang')?'bulan':'matahari')+'<span>'+(document.body.classList.contains('terang')?'Mode gelap':'Mode terang')+'</span></button>'+\n    '<button onclick=\"aksi(\\'tes\\',\\'\\',\\'\\',this)\" data-tip=\"Tes koneksi\">'+I('sinyal')+'<span>Tes koneksi</span></button>';\n}\nfunction chip(e){ return '<span class=\"chip\" style=\"background:var(--'+e+')\">'+e+'</span>'; }\nfunction quoteHtml(q){\n  var b=String(q).split(/\\n\\s*\\n/); var punch=b.pop();\n  return '<div class=\"quote\">'+esc(b.join('\\n'))+(b.length?'\\n\\n':'')+'<span class=\"punch\">'+esc(punch)+'</span></div>';\n}\nfunction sound(k){\n  if(!k.sound_judul) return '';\n  return '<div class=\"redup\">Sound: '+esc(k.sound_judul)+' — '+esc(k.sound_artis)+((k.sound_preview||k.sound_id)?' · <a style=\"color:inherit\" target=\"_blank\" href=\"'+esc(k.sound_preview||('https://www.instagram.com/reels/audio/'+String(k.sound_id).replace(/^'/,'')+'/'))+'\">dengar</a>':'')+'</div>';\n}\nfunction pilihanSound(x){\n  var opsi=[]; try{ opsi=JSON.parse(x.sound_opsi||'[]'); }catch(e){}\n  if(!opsi.length) return sound(x);\n  return '<div style=\"margin-top:12px\">'+opsi.map(function(o,i){\n    var cek = String(o.id)===String(x.sound_id) || (!x.sound_id && i===0);\n    var link = o.preview||('https://www.instagram.com/reels/audio/'+o.id+'/');\n    return '<label class=\"opsi\"><input type=\"radio\" name=\"s-'+x.id+'\" value=\"'+esc(o.id)+'\"'+(cek?' checked':'')+'><div style=\"flex:1\"><b>'+esc(o.judul)+'</b>'+(o.artis?' <span class=\"redup\">'+esc(o.artis)+'</span>':'')+\n      (o.alasan?'<div class=\"redup\">'+esc(o.alasan)+'</div>':'')+'</div><a class=\"redup\" data-tip=\"Dengar\" style=\"color:inherit\" target=\"_blank\" href=\"'+esc(link)+'\">'+I('dengar')+'</a></label>';\n  }).join('')+'</div>';\n}\nfunction setujuVisual(id,b){\n  var r=document.querySelector('input[name=\"s-'+id+'\"]:checked');\n  aksi('setujuVisual',id,JSON.stringify({jadwal:document.getElementById('j-'+id).value, sound_id:r?r.value:''}),b);\n}\n\nfunction gambar(){\n  nav(); pilihAkun();\n  if(AKUN!==AKUN_UTAMA && HAL!=='tugas'){\n    document.getElementById('isi').innerHTML = '<h1>'+HALAMAN.filter(function(h){ return h[0]===HAL; })[0][1]+'</h1><div class=\"kartu akun-kosong\"><h3>'+esc(AKUN)+' belum tersambung</h3><div class=\"redup\">Akun ini masih kerangka percobaan. Sheet, Pedoman, template, dan folder Drive akan dibuat saat akun diaktifkan.</div></div>';\n    return;\n  }\n  var f = {tugas:hTugas, antrian:hAntrian, jadwal:hJadwal, performa:hPerforma, tren:hTren, pedoman:hPedoman, pengaturan:hPengaturan, log:hLog}[HAL];\n  var judul = HALAMAN.filter(function(h){ return h[0]===HAL; })[0][1];\n  document.getElementById('isi').innerHTML = '<h1>'+judul+'</h1>'+f();\n  if(HAL==='antrian' || HAL==='jadwal' || HAL==='performa') muatGambar();\n}\n\n// ---------- TUGAS ----------\n// Ringkasan apa yang menunggu keputusan, dikelompokkan per peran (Tim Konsep, Tim Visual, Tim Strat).\n// Saat ini seluruh peran diakses satu akun; pengelompokan ini hanya gambaran pembagian kerja.\nfunction pindah(e){\n  HAL = e.getAttribute('data-h'); var t = e.getAttribute('data-t');\n  if(t){ if(HAL==='tren') TAB_TREN = t; else TAHAP = t; }\n  gambar();\n}\nfunction hTugas(){\n  var k = DATA.konten, n = function(st){ return k.filter(function(x){ return !SEDANG[x.id] && st.indexOf(x.status)>=0; }).length; };\n  var baru = DATA.riset.filter(function(r){ return !String(r[5]||'').length; }).length;\n  // 14 hari ke depan: mana yang sudah ada konten, mana yang masih kosong\n  var HARI = ['Min','Sen','Sel','Rab','Kam','Jum','Sab'], p2 = function(x){ return (x<10?'0':'')+x; };\n  var kosong = 0, hari = '';\n  for(var i=0;i<14;i++){\n    var d = new Date(); d.setDate(d.getDate()+i);\n    var kunci = d.getFullYear()+'-'+p2(d.getMonth()+1)+'-'+p2(d.getDate());\n    var ada = k.filter(function(x){ return (x.status==='Siap tayang' || x.status==='Tayang') && x.jadwal && String(x.jadwal).slice(0,10)===kunci; }).length;\n    if(!ada) kosong++;\n    hari += '<button class=\"tg-d'+(i?'':' ini')+(ada?'':' kos')+'\" data-h=\"antrian\" data-t=\"konsep\" onclick=\"pindah(this)\" data-tip=\"'+d.getDate()+' '+NAMA_BULAN[d.getMonth()]+': '+(ada?ada+' konten':'belum ada konten')+'\"><span class=\"redup\">'+HARI[d.getDay()]+'</span><b>'+d.getDate()+'</b><span class=\"tg-m\">'+(ada?ada:I('tambah'))+'</span></button>';\n  }\n  // daftar tugas: [kunci, judul, keterangan, jumlah, halaman, tab, ikon]\n  var T = {\n    konsep:['konsep','Konsep menunggu','Tinjau, revisi, atau setujui',n(['Draft','Revisi']),'antrian','konsep','konsep'],\n    gambar:['gambar','Tinjau gambar','Pastikan teks dan tata letak sudah tepat',n(['Cek gambar']),'antrian','gambar','gambar'],\n    video:['video','Suarakan & Jadwalkan','Pilih lagu dan jam tayang',n(['Visual siap']),'antrian','video','video'],\n    gagal:['gagal','Gagal tayang','Jadwalkan ulang',n(['Gagal']),'antrian','gagal','gagal'],\n    tren:['tren','Tren baru','Belum diolah menjadi konten',baru,'tren','baru','tren'],\n    kosong:['kosong','Hari belum terisi','Dalam 2 minggu ke depan',kosong,'antrian','konsep','jadwal']\n  };\n  var utama = [T.konsep,T.gambar,T.video,T.gagal,T.tren];\n  var total = utama.reduce(function(s,t){ return s+t[3]; },0);\n  var ada0 = utama.filter(function(t){ return t[3]>0; });\n  var op = [1,.75,.55,.4,.28];\n  var bar = ada0.map(function(t,i){ return '<i style=\"flex:'+t[3]+';'+(t[0]==='gagal'?'background:#E0715A;opacity:1':'opacity:'+op[i])+'\" data-tip=\"'+esc(t[1])+': '+t[3]+'\"></i>'; }).join('');\n  var legenda = ada0.map(function(t,i){ return '<span><i style=\"'+(t[0]==='gagal'?'background:#E0715A;opacity:1':'opacity:'+op[i])+'\"></i>'+esc(t[1].split(' ')[0].replace(':',''))+' <b>'+t[3]+'</b></span>'; }).join('');\n  var hero = '<div class=\"kartu tg-hero\"><div class=\"redup\">Selesaikan tumpukan tugas</div>'+(total\n    ? '<div class=\"tg-big\"><b>'+total+'</b><span>tugas menunggu penyelesaian</span></div><div class=\"tg-bar\">'+bar+'</div><div class=\"tg-leg\">'+legenda+'</div>'\n    : '<div class=\"tg-big\"><span class=\"tg-ok\">'+I('cek')+'</span><span>Seluruh tugas telah selesai.</span></div>')+'</div>';\n  var minggu = '<div class=\"kartu tg-mg\"><div class=\"judul-k\">2 minggu ke depan<span class=\"redup\">'+(kosong?kosong+' hari belum terisi':'Seluruh hari sudah terisi')+'</span></div><div class=\"tg-hari\">'+hari+'</div></div>';\n  // pembagian per peran\n  var PERAN = [\n    ['Pastikan','Dibuka oleh Tim Strat','tren',[T.tren,T.kosong]],\n    ['Pikirkan','Dibuka oleh Tim Konsep','ide',[T.konsep]],\n    ['Eksekusikan','Dibuka oleh Tim Visual','gambar',[T.gambar]],\n    ['Putuskan','Dibuka bersama','duaorang',[T.video,T.gagal]]\n  ];\n  var baris = function(t){\n    var nol = !t[3];\n    return '<button class=\"tg-r'+(nol?' nol':'')+(t[0]==='gagal'&&!nol?' merah':'')+'\" data-h=\"'+t[4]+'\" data-t=\"'+t[5]+'\" onclick=\"pindah(this)\">'+\n      '<span class=\"tg-i\">'+I(t[6])+'</span><span class=\"tg-rt\"><b>'+esc(t[1])+'</b><span class=\"redup\">'+esc(t[2])+'</span></span>'+\n      (nol?'<span class=\"tg-sel\">'+I('cek')+'</span>':'<span class=\"tg-n2\">'+t[3]+'</span>')+'<span class=\"tg-pn\">'+I('panah')+'</span></button>'; };\n  var peran = PERAN.map(function(p){\n    var isi = p[3].slice().sort(function(a,b){ return (b[3]>0)-(a[3]>0); });\n    var jml = p[3].reduce(function(s,t){ return s+t[3]; },0);\n    return '<div class=\"kartu tg-p\"><div class=\"tg-ph\"><span class=\"tg-pi\">'+I(p[2])+'</span><div><div class=\"tg-pn2\">'+p[0]+'</div><div class=\"redup\">'+p[1]+'</div></div>'+\n      '<span class=\"tg-pj'+(jml?'':' nol')+'\">'+(jml?jml:I('cek'))+'</span></div><div class=\"tg-pb\">'+isi.map(baris).join('')+'</div></div>'; }).join('');\n  return '<div class=\"tg-atas\">'+hero+minggu+'</div><div class=\"judul-k tg-jr\">Klasifikasi penugasan<span class=\"redup\">Saat ini seluruh tahap diakses satu akun</span></div><div class=\"tg-peran\">'+peran+'</div>';\n}\n\n// ---------- ANTRIAN ----------\n// Satu tahap tampil sekali waktu; tiap kartu cuma nunjukin yang perlu diputusin.\nfunction hAntrian(){\n  var k = DATA.konten, by = function(f){ return k.filter(function(x){ return !SEDANG[x.id] && f(x); }); };\n  var t = [\n    ['konsep','Konsep', by(function(x){ return x.status==='Draft' || x.status==='Revisi'; }), kartuKonsep],\n    ['gambar','Gambar', by(function(x){ return x.status==='Cek gambar'; }), kartuGambar],\n    ['video','Video & lagu', by(function(x){ return x.status==='Visual siap'; }), kartuVisual],\n    ['proses','Diproses', k.filter(function(x){ return SEDANG[x.id] || x.status==='Konsep OK' || x.status==='Antre visual'; }), null],\n    ['gagal','Gagal', by(function(x){ return x.status==='Gagal'; }), kartuGagal]\n  ];\n  if(!TAHAP || !t.some(function(s){ return s[0]===TAHAP; })){\n    var isi = t.filter(function(s){ return s[2].length && s[0]!=='proses'; })[0]; TAHAP = isi ? isi[0] : 'konsep';\n  }\n  var h = '<div class=\"tab-baris\"><div class=\"tahap tab-st\">'+t.map(function(s){\n    return '<button class=\"'+(TAHAP===s[0]?'aktif':'')+(s[0]==='gagal'?(s[2].length?' gg':' gg0'):'')+'\" onclick=\"TAHAP=\\''+s[0]+'\\';gambar()\"><span class=\"lbl\">'+I(s[0])+s[1]+'</span><span class=\"n\">'+s[2].length+'</span></button>'; }).join('')+'</div>'+(TAHAP==='konsep'?'':'</div>');\n  var s = t.filter(function(x){ return x[0]===TAHAP; })[0];\n  if(TAHAP==='konsep'){\n    var simpan = by(function(x){ return x.status==='Disimpan'; });\n    h += '<div class=\"tombol alat\" style=\"margin:0\">'+ib('tambah','Minta 1 konsep baru','aksi(\\'drafSatu\\',\\'\\',\\'\\',this)','utama','1 konsep')+ib('tambah','Minta 3 konsep baru','aksi(\\'bikinDraf\\',\\'\\',\\'\\',this)','','3')+ib('konsep','Minta 1 konsep dengan pilihan sendiri','buka(\\'draf-khusus\\')','teks','Atur sendiri')+\n      (simpan.length?'<button class=\"ib utama\" style=\"background:none;color:var(--teks);border-color:var(--garis)\" onclick=\"buka(\\'disimpan\\')\">'+I('bookmark')+'<span>Disimpan '+simpan.length+'</span></button>':'')+'</div></div>'+\n formKhusus()+\n      (simpan.length?'<div class=\"tutup\" id=\"disimpan\" style=\"margin-bottom:19px\"><div class=\"daftar\">'+simpan.map(kartuSimpan).join('')+'</div></div>':'');\n  }\n  if(!s[2].length) h += '<div class=\"kartu kosong\">'+(s[0]==='gagal'?'Tidak ada yang gagal tayang.':'Kosong.')+'</div>';\n  else if(s[0]==='proses') h += '<div class=\"kartu\">'+s[2].map(function(x){ return '<div class=\"proses\">'+chip(x.ekspresi)+'<span class=\"q\">'+esc(String(x.quote).split('\\n')[0])+'</span><span class=\"redup\">'+(SEDANG[x.id]||(x.status==='Antre visual'?'bikin gambar':'bikin video'))+'</span><span class=\"tombol\" style=\"margin:0\">'+(SEDANG[x.id]?'<span class=\"spin-k\">'+I('proses')+'</span>':ib('batal','Batalkan','aksi(\\'batal\\',\\''+x.id+'\\',\\'\\',this)'))+'</span></div>'; }).join('')+'</div>';\n  else h += '<div class=\"daftar '+(s[0]==='video'||s[0]==='gambar'?'lebar':'')+'\">'+s[2].map(s[3]).join('')+'</div>';\n  return h;\n}\nfunction buka(id){ document.getElementById(id).classList.toggle('buka'); }\n/** Peringatan kalau ada baris yang kepanjangan sehingga di gambar bakal turun ke baris berikutnya. */\nfunction barisPanjang(q){\n  var maks=DATA.hurufPerBaris||40;\n  var lebih=String(q||'').split('\\n').map(function(l){return l.trim();}).filter(function(l){return l.length>maks;});\n  return '';\n}\nfunction insight(x){\n  return x.insight&&x.insight!=='undefined' ? '<div class=\"insight\">'+I('ide')+'<span>'+esc(x.insight)+'</span></div>' : '';\n}\nfunction meta(x){\n  return '<div class=\"meta\">'+chip(x.ekspresi)+bintangKecil('pilar',x.ekspresi)+'<span>'+esc(x.pilar)+'</span>'+bintangKecil('konteks',x.pilar)+(x.status==='Revisi'?'<span style=\"color:#F08A6C\">· revisi: '+esc(x.komentar_revisi)+'</span>':'')+'</div>'+\n    (x.error?'<div class=\"redup\" style=\"color:#F08A6C\">'+esc(x.error)+'</div>':'');\n}\nvar BENTUK_PILIH = [['dialog','Dialog'],['di_mulut_vs_di_hati','Di mulut vs di hati'],['momen_kecil','Momen kecil'],['daftar','Daftar tanda-tanda']];\nfunction formKhusus(){\n  var opsi = function(arr, bebas){ return '<option value=\"\">'+bebas+'</option>'+arr.map(function(x){ var v=Array.isArray(x)?x[0]:x, t=Array.isArray(x)?x[1]:x; return '<option value=\"'+esc(v)+'\">'+esc(t)+'</option>'; }).join(''); };\n  var tren = DATA.riset.map(function(r){ return {r:r,baris:r[7]}; }).filter(function(x){ return !String(x.r[5]||'').length; }).reverse();\n  var sel = function(id, judul, isi){ return '<label class=\"fk\"><span class=\"redup\">'+judul+'</span><select id=\"'+id+'\">'+isi+'</select></label>'; };\n  return '<div class=\"tutup kartu\" id=\"draf-khusus\"><div class=\"fk-grid\">'+\n    sel('fk-e','Pilar',opsi(['HAHAHA','HIHIHI','HUHUHU','HEHEHE','HOHOHO'],'Bebas'))+\n    sel('fk-k','Konteks',opsi(DATA.pilar||[],'Bebas'))+\n    sel('fk-b','Bentuk',opsi(BENTUK_PILIH,'Sesuai pedoman'))+\n    sel('fk-t','Tren',opsi(tren.map(function(x){ return [x.baris,String(x.r[2]).slice(0,60)]; }),'Otomatis'))+\n    '</div><div class=\"tombol\" style=\"margin-top:12px\">'+ib('cek','Bikin 1 konsep','bikinKhusus(this)','utama','Bikin')+'</div></div>';\n}\nfunction bikinKhusus(b){\n  var v=function(i){ return document.getElementById(i).value; };\n  aksi('drafKhusus','',JSON.stringify({ekspresi:v('fk-e'),konteks:v('fk-k'),bentuk:v('fk-b'),baris:v('fk-t')}),b);\n}\nfunction kotakRevisi(x, aksiNama){\n  return '<div class=\"tutup rev-box\" id=\"rv-'+x.id+'\"><textarea id=\"k-'+x.id+'\" placeholder=\"Mau diubah gimana?\"></textarea>'+\n    '<div class=\"rev-kirim\">'+ib('kirim','Kirim revisi','revisi(\\''+aksiNama+'\\',\\''+x.id+'\\',this)','utama')+'</div></div>';\n}\n/** Ubah matrix satu konsep: pilar, konteks, bentuk. Kosong = tetap. */\nfunction formMatrix(x){\n  var o = function(arr, kini){ return '<option value=\"\">Bebas</option>'+arr.map(function(a){ var v=Array.isArray(a)?a[0]:a, t=Array.isArray(a)?a[1]:a; return '<option value=\"'+esc(v)+'\"'+(v===kini?' selected':'')+'>'+esc(t)+'</option>'; }).join(''); };\n  var sel = function(k, judul, isi){ return '<label class=\"fk\"><span class=\"redup\">'+judul+'</span><select id=\"m'+k+'-'+x.id+'\">'+isi+'</select></label>'; };\n  return '<div class=\"tutup ft\" id=\"bt-'+x.id+'\"><div class=\"fk-grid\">'+\n    sel('e','Pilar',o(['HAHAHA','HIHIHI','HUHUHU','HEHEHE','HOHOHO'],x.ekspresi))+sel('k','Konteks',o(DATA.pilar||[],x.pilar))+sel('b','Bentuk',o(BENTUK_PILIH,x.bentuk))+\n    '</div><div class=\"tombol\">'+ib('cek','Tulis ulang konsep ini','ubahMatrix(\\''+x.id+'\\',this)','utama','Tulis ulang')+'</div></div>';\n}\nfunction ubahMatrix(id,b){\n  var v=function(k){ return document.getElementById('m'+k+'-'+id).value; };\n  var d={ekspresi:v('e'),konteks:v('k'),bentuk:v('b')};\n  aksi('ubahMatrix',id,JSON.stringify(d),b);\n}\nfunction kartuKonsep(x){\n  return '<div class=\"kartu\">'+meta(x)+insight(x)+quoteHtml(x.quote)+barisPanjang(x.quote)+'<div class=\"redup\">'+esc(x.caption)+' '+esc(x.tagar)+'</div>'+\n    '<div class=\"tutup\" id=\"ed-'+x.id+'\"><textarea id=\"q-'+x.id+'\">'+esc(x.quote)+'</textarea><input id=\"c-'+x.id+'\" value=\"'+esc(x.caption)+'\" style=\"margin-top:7px\"><input id=\"t-'+x.id+'\" value=\"'+esc(x.tagar)+'\" style=\"margin-top:7px\">'+\n    '<div class=\"tombol\">'+ib('gambar','Simpan & bikin gambar','simpanTeks(\\''+x.id+'\\',this,true)','utama','Simpan')+ib('simpan','Simpan aja','simpanTeks(\\''+x.id+'\\',this,false)')+'</div></div>'+\n    kotakRevisi(x,'revisiKonsep')+\n    formMatrix(x)+\n    '<div class=\"tombol\">'+ib('cek','Setuju, bikin gambar','aksi(\\'setujuKonsep\\',\\''+x.id+'\\',\\'\\',this)','utama','Oke')+\n    ib('edit','Edit sendiri','buka(\\'ed-'+x.id+'\\')')+ib('revisi','Minta AI revisi','buka(\\'rv-'+x.id+'\\')')+\n    ib('pengaturan','Ubah pilar/konteks/bentuk, insight tetap','buka(\\'bt-'+x.id+'\\')')+ib('acak','Ide baru, pilar/konteks/bentuk sama','aksi(\\'gantiKonsep\\',\\''+x.id+'\\',\\'\\',this)')+ib('bookmark','Simpan buat nanti','aksi(\\'simpanNanti\\',\\''+x.id+'\\',\\'\\',this)')+\n    ib('buang','Buang','aksi(\\'tolak\\',\\''+x.id+'\\',\\'ditolak\\',this)','bahaya')+'</div></div>';\n}\nfunction kartuSimpan(x){\n  return '<div class=\"kartu\">'+meta(x)+insight(x)+quoteHtml(x.quote)+'<div class=\"tombol\">'+ib('batal','Pakai lagi','aksi(\\'pakaiLagi\\',\\''+x.id+'\\',\\'\\',this)','utama','Pakai')+\n    ib('buang','Buang','aksi(\\'tolak\\',\\''+x.id+'\\',\\'ditolak\\',this)','bahaya')+'</div></div>';\n}\nfunction kartuGambar(x){\n  return '<div class=\"kartu grid2\"><div class=\"kiri\"><img class=\"prev\" data-id=\"'+x.id+'\" style=\"display:none\"><div class=\"redup\">Memuat gambar…</div>'+\n    '<div class=\"tombol rapat\">'+ib('cek','Gambar oke, bikin video','aksi(\\'setujuGambar\\',\\''+x.id+'\\',\\'\\',this)','utama','Oke')+\n    ib('revisi','Revisi teks','buka(\\'rv-'+x.id+'\\')')+ib('batal','Balik ke konsep','aksi(\\'batal\\',\\''+x.id+'\\',\\'\\',this)')+'</div></div>'+\n    '<div>'+meta(x)+'<div class=\"redup\">'+esc(x.caption)+' '+esc(x.tagar)+'</div>'+kotakRevisi(x,'revisiVisual')+'</div></div>';\n}\nfunction kartuVisual(x){\n  var saran = esc(String(DATA.saranJadwal||'').replace(' ','T').replace(/T(\\d):/,'T0$1:'));\n  return '<div class=\"kartu grid2\"><div class=\"kiri\"><img class=\"prev\" data-id=\"'+x.id+'\" style=\"display:none\"><div class=\"redup\">Memuat gambar…</div>'+\n    '<div class=\"jadwal-b\"><span data-tip=\"Jadwal tayang\">'+I('jadwal')+'</span><input id=\"j-'+x.id+'\" type=\"datetime-local\" step=\"300\" value=\"'+saran+'\"></div>'+\n    '<div class=\"tombol rapat\">'+ib('cek','Setuju, jadwalkan','setujuVisual(\\''+x.id+'\\',this)','utama','Jadwalkan')+ib('revisi','Revisi teks','buka(\\'rv-'+x.id+'\\')')+'</div></div>'+\n    '<div>'+meta(x)+'<div class=\"redup\">'+esc(x.caption)+' '+esc(x.tagar)+'</div>'+pilihanSound(x)+\n    '<div class=\"tombol\" style=\"margin-top:7px;align-items:center\"><input id=\"sh-'+x.id+'\" placeholder=\"Mau lagu yang gimana?\" style=\"flex:1;width:auto\">'+ib('ulang','Cari lagu lain','aksi(\\'ulangSound\\',\\''+x.id+'\\',document.getElementById(\\'sh-'+x.id+'\\').value,this)')+'</div>'+\n    kotakRevisi(x,'revisiVisual')+'</div></div>';\n}\nfunction kartuGagal(x){\n  return '<div class=\"kartu\">'+meta(x)+quoteHtml(x.quote)+'<div class=\"tombol\">'+ib('ulang','Jadwalkan ulang','aksi(\\'ulangTerbit\\',\\''+x.id+'\\',\\'\\',this)','utama','Ulang')+'</div></div>';\n}\nfunction muatGambar(){\n  document.querySelectorAll('img.prev').forEach(function(img){\n    var id = img.getAttribute('data-id');\n    var pasang = function(u){ if(u){ img.src=u; img.style.display='block'; var n=img.nextElementSibling; if(n&&/redup/.test(n.className)) n.style.display='none'; } };\n    if(CACHE_GAMBAR[id]){ pasang(CACHE_GAMBAR[id]); return; }\n    google.script.run.withSuccessHandler(function(u){ CACHE_GAMBAR[id]=u; pasang(u); }).apiGambar(id);\n  });\n}\nfunction revisi(a,id,b){ var k=document.getElementById('k-'+id).value; if(!k){ toast('Tulis dulu mau diubah gimana.'); return; } aksi(a,id,k,b); }\nfunction simpanTeks(id,b,lanjut){\n  b.disabled=true; b.classList.add('muter'); b.innerHTML=I('proses');\n  var isi=JSON.stringify({quote:document.getElementById('q-'+id).value,caption:document.getElementById('c-'+id).value,tagar:document.getElementById('t-'+id).value});\n  google.script.run.withSuccessHandler(function(m){\n    if(!lanjut){ toast(m); muat(); return; }\n    google.script.run.withSuccessHandler(function(m2){ toast('Teks disimpan. '+m2); muat(); }).withFailureHandler(function(e){ gagal(e); muat(); }).apiAksi('setujuKonsep',id,'');\n  }).withFailureHandler(function(e){ gagal(e); muat(); }).apiAksi('ubahTeks',id,isi);\n}\n\n// ---------- JADWAL ----------\nvar BULAN_STATUS = null, CACHE_GAMBAR = {}, GAYA_BW = 'podium';\nvar TAB_STATUS = 'terjadwal';\nfunction aturJadwal(id,b){\n  var v=document.getElementById('rj-'+id).value; if(!v){ toast('Pilih tanggal dan jam dulu.'); return; }\n  aksi('aturJadwal',id,v,b);\n}\nfunction hJadwal(){\n  var semua = DATA.konten.filter(function(x){ return (x.status==='Siap tayang' || x.status==='Tayang') && x.jadwal; });\n  var nJ = semua.filter(function(x){ return x.status==='Siap tayang'; }).length, nT = semua.length-nJ;\n  var bulan = {}; semua.forEach(function(x){ bulan[x.jadwal.slice(0,7)] = 1; });\n  var daftar = Object.keys(bulan).sort().reverse();\n  if(BULAN_STATUS===null || (BULAN_STATUS && daftar.indexOf(BULAN_STATUS)<0)) BULAN_STATUS = '';\n  var tab = [['semua','Semua',semua.length],['tayang','Sudah tayang',nT],['terjadwal','Terjadwal',nJ]];\n  var tabH = '<div class=\"tahap tab-st\">'+tab.map(function(t){ return '<button class=\"'+(TAB_STATUS===t[0]?'aktif':'')+'\" onclick=\"TAB_STATUS=\\''+t[0]+'\\';gambar()\"><span class=\"lbl\">'+t[1]+'</span><span class=\"n\">'+t[2]+'</span></button>'; }).join('')+'</div>';\n  var k = semua.filter(function(x){\n    if(TAB_STATUS==='terjadwal' && x.status!=='Siap tayang') return false;\n    if(TAB_STATUS==='tayang' && x.status!=='Tayang') return false;\n    return !BULAN_STATUS || x.jadwal.slice(0,7)===BULAN_STATUS; });\n  k.sort(function(a,b){ return TAB_STATUS==='terjadwal' ? (a.jadwal>b.jadwal?1:-1) : (a.jadwal<b.jadwal?1:-1); });\n  var pilih = '<select onchange=\"BULAN_STATUS=this.value;gambar()\" style=\"width:auto;padding:7px 12px\">'+\n    '<option value=\"\">Semua bulan</option>'+daftar.map(function(b){ return '<option value=\"'+b+'\"'+(b===BULAN_STATUS?' selected':'')+'>'+labelBulan(b)+'</option>'; }).join('')+'</select>';\n  var h = '<div class=\"tab-baris\">'+tabH+pilih+'<span class=\"redup\">'+k.length+' posting</span></div>';\n  if(!k.length) return h+'<div class=\"kartu kosong\">'+(TAB_STATUS==='terjadwal'?'Belum ada yang terjadwal.':'Belum ada.')+'</div>';\n  return h+'<div class=\"galeri\">'+k.map(function(x){\n    var tayang = x.status==='Tayang';\n    var tgl = x.jadwal.slice(8,10)+' '+NAMA_BULAN[+x.jadwal.slice(5,7)-1]+' · '+x.jadwal.slice(11,16);\n    var nilai = String(x.jadwal).replace(' ','T').slice(0,16);\n    var aksiJ = tayang ? (x.permalink?'<div class=\"tombol\" style=\"margin-top:7px\"><a class=\"tautan\" target=\"_blank\" href=\"'+esc(x.permalink)+'\">Buka di IG ↗</a></div>':'')\n      : '<div class=\"jadwal-b\" style=\"margin-top:12px\"><input id=\"rj-'+x.id+'\" type=\"datetime-local\" step=\"300\" value=\"'+esc(nilai)+'\"></div>'+\n        '<div class=\"tombol rapat\" style=\"margin-top:7px;flex-wrap:nowrap\">'+ib('jadwal','Simpan jadwal baru','aturJadwal(\\''+x.id+'\\',this)','utama','Atur ulang')+ib('batal','Batalkan jadwal','aksi(\\'batal\\',\\''+x.id+'\\',\\'\\',this)')+'</div>';\n    return '<div class=\"foto\"><div class=\"bingkai\"><img class=\"prev\" data-id=\"'+x.id+'\" style=\"display:none\"><div class=\"redup mem\">…</div></div>'+\n      '<div class=\"ket\"><div class=\"baris\"><span>'+tgl+'</span><span class=\"st-pil '+(tayang?'st-tayang':'st-jadwal')+'\">'+(tayang?'Tayang':'Terjadwal')+'</span></div>'+\n      '<div class=\"q\">'+esc(String(x.quote).split('\\n')[0])+'</div>'+aksiJ+'</div></div>'; }).join('')+'</div>';\n}\n\n// ---------- BAHAN TREN ----------\nvar TAB_TREN = 'baru';\n/** Daftar konten yang lahir dari satu tren: kutipan pertama + statusnya. */\nfunction kontenDariTren(ids){\n  var daftar = String(ids||'').split(',').filter(String).map(function(id){ return DATA.konten.filter(function(k){ return k.id===id; })[0]; }).filter(Boolean);\n  if(!daftar.length) return '<div class=\"sudut redup\">Konten dari tren ini nggak tercatat.</div>';\n  var label = {'Draft':'konsep','Revisi':'konsep','Disimpan':'disimpan','Manual':'dibuang','Antre visual':'diproses','Cek gambar':'cek gambar','Konsep OK':'diproses','Visual siap':'cek video','Siap tayang':'terjadwal','Tayang':'tayang','Gagal':'gagal'};\n  return '<div class=\"turunan\">'+daftar.map(function(k){ var st=(k.status==='Draft'||k.status==='Revisi')?'':' · '+(label[k.status]||esc(k.status)); return '<div class=\"trn\">'+chip(k.ekspresi)+'<span class=\"q\">'+esc(String(k.quote).split('\\n')[0])+'</span><span class=\"redup\">'+esc(k.pilar||'')+st+'</span></div>'; }).join('')+'</div>';\n}\nfunction hTren(){\n  var rs = DATA.riset.slice().reverse();\n  var st = function(r){ var s=String(r[5]||''); return /^dipakai/.test(s)?'dipakai':/^disimpan/.test(s)?'disimpan':'baru'; };\n  var hit = {baru:0,dipakai:0,disimpan:0}; rs.forEach(function(r){ hit[st(r)]++; });\n  var tab = [['baru','Baru'],['dipakai','Sudah jadi konten'],['disimpan','Disimpan']];\n  var h = '<div class=\"tab-baris\"><div class=\"tahap tab-st\">'+tab.map(function(t){ return '<button class=\"'+(TAB_TREN===t[0]?'aktif':'')+'\" onclick=\"TAB_TREN=\\''+t[0]+'\\';gambar()\"><span class=\"lbl\">'+t[1]+'</span><span class=\"n\">'+hit[t[0]]+'</span></button>'; }).join('')+'</div><div class=\"tombol\" style=\"margin:0\">'+ib('ulang','Cari tren sekarang','aksi(\\'cariTren\\',\\'\\',\\'\\',this)','utama','Cari tren')+ib('tambah','Tambah sendiri','buka(\\'tren-baru\\')')+'</div></div>'+\n    '<div class=\"tutup kartu\" id=\"tren-baru\"><input id=\"r-i\" placeholder=\"Topik atau link (misal: banyak yang putus jelang tahun baru)\"><input id=\"r-c\" placeholder=\"Apa yang orang omongin (opsional)\" style=\"margin-top:7px\"><input id=\"r-s\" type=\"hidden\" value=\"Manual\">'+\n    '<div class=\"tombol\" style=\"margin-top:7px;align-items:center\"><label class=\"ib\" data-tip=\"Isi otomatis dari foto atau screenshot\" style=\"width:auto;padding:0 12px;gap:7px;cursor:pointer\">'+I('gambar')+'<span class=\"lbl\">Dari foto</span><input id=\"r-f\" type=\"file\" accept=\"image/*\" multiple style=\"display:none\" onchange=\"bacaFoto(this)\"></label><span class=\"redup\" id=\"r-fs\"></span></div>'+\n    '<div class=\"tombol\">'+ib('cek','Simpan','tambahRiset(this)','utama','Simpan')+'</div></div>';\n  var tampil = rs.filter(function(r){ return st(r)===TAB_TREN; });\n  if(!tampil.length) return h+'<div class=\"kartu kosong\">Kosong.</div>';\n  return h+'<div class=\"daftar\">'+tampil.map(function(r){\n    var baris=r[7];\n    var btn = TAB_TREN==='baru'\n      ? ib('konsep','Ajukan jadi konten (bikin 1 konsep)','aksi(\\'trenAjukan\\',\\''+baris+'\\',\\'\\',this)','utama','Jadikan konten')+ib('pengaturan','Atur sendiri: pilih pilar, konteks, bentuk','buka(\\'ft-'+baris+'\\')')+ib('bookmark','Simpan dulu','aksi(\\'trenSimpan\\',\\''+baris+'\\',\\'\\',this)')+ib('buang','Buang','aksi(\\'trenBuang\\',\\''+baris+'\\',\\'\\',this)','bahaya')\n      : TAB_TREN==='disimpan'\n      ? ib('konsep','Ajukan jadi konten (bikin 1 konsep)','aksi(\\'trenAjukan\\',\\''+baris+'\\',\\'\\',this)','utama','Jadikan konten')+ib('pengaturan','Atur sendiri: pilih pilar, konteks, bentuk','buka(\\'ft-'+baris+'\\')')+ib('batal','Balik ke baru','aksi(\\'trenPulihkan\\',\\''+baris+'\\',\\'\\',this)')+ib('buang','Buang','aksi(\\'trenBuang\\',\\''+baris+'\\',\\'\\',this)','bahaya')\n      : ib('konsep','Bikin 1 konsep lagi dari tren ini','aksi(\\'trenAjukan\\',\\''+baris+'\\',\\'\\',this)','utama','Bikin lagi')+ib('pengaturan','Atur sendiri: pilih pilar, konteks, bentuk','buka(\\'ft-'+baris+'\\')');\n    return '<div class=\"kartu tren\"><div class=\"topik\">'+esc(r[2])+'</div><div>'+esc(r[3])+'</div>'+(r[4]?'<div class=\"sudut\">'+esc(r[4])+'</div>':'')+\n      (TAB_TREN==='dipakai'?kontenDariTren(r[6]):'')+'<div class=\"kaki\"><span>'+esc(r[1])+' · '+esc(String(r[0]).slice(0,10))+'</span></div>'+formTren(baris)+'<div class=\"tombol\">'+btn+'</div></div>'; }).join('')+'</div>';\n}\n/** Form Atur sendiri di kartu tren: tren sudah pasti, pilar/konteks/bentuk dipilih sendiri. */\nfunction formTren(baris){\n  var o = function(arr, bebas){ return '<option value=\"\">'+bebas+'</option>'+arr.map(function(x){ var v=Array.isArray(x)?x[0]:x, t=Array.isArray(x)?x[1]:x; return '<option value=\"'+esc(v)+'\">'+esc(t)+'</option>'; }).join(''); };\n  var sel = function(id, judul, isi){ return '<label class=\"fk\"><span class=\"redup\">'+judul+'</span><select id=\"'+id+'-'+baris+'\">'+isi+'</select></label>'; };\n  return '<div class=\"tutup ft\" id=\"ft-'+baris+'\"><div class=\"fk-grid\">'+\n    sel('ft-e','Pilar',o(['HAHAHA','HIHIHI','HUHUHU','HEHEHE','HOHOHO'],'Bebas'))+sel('ft-k','Konteks',o(DATA.pilar||[],'Bebas'))+sel('ft-b','Bentuk',o(BENTUK_PILIH,'Sesuai pedoman'))+\n    '</div><div class=\"tombol\">'+ib('cek','Bikin 1 konsep dari tren ini','bikinTren(\\''+baris+'\\',this)','utama','Bikin')+'</div></div>';\n}\nfunction bikinTren(baris,b){\n  var v=function(i){ return document.getElementById(i+'-'+baris).value; };\n  aksi('drafKhusus','',JSON.stringify({ekspresi:v('ft-e'),konteks:v('ft-k'),bentuk:v('ft-b'),baris:baris}),b);\n}\nfunction kecilkan(file){ return new Promise(function(ok,tidak){ var fr=new FileReader(); fr.onerror=function(){tidak(new Error('Gagal baca file'));};\n  fr.onload=function(){ var im=new Image(); im.onerror=function(){tidak(new Error('Bukan gambar'));}; im.onload=function(){ var r=Math.min(1,1280/Math.max(im.width,im.height)); var c=document.createElement('canvas'); c.width=Math.round(im.width*r); c.height=Math.round(im.height*r); c.getContext('2d').drawImage(im,0,0,c.width,c.height); ok(c.toDataURL('image/jpeg',0.82)); }; im.src=fr.result; }; fr.readAsDataURL(file); }); }\nfunction bacaFoto(el){\n  var fs=Array.prototype.slice.call(el.files||[],0,4); if(!fs.length) return;\n  var st=document.getElementById('r-fs'); st.textContent='Membaca foto…';\n  Promise.all(fs.map(kecilkan)).then(function(arr){\n    google.script.run.withSuccessHandler(function(h){ document.getElementById('r-i').value=h.topik||''; document.getElementById('r-c').value=h.omongan||''; document.getElementById('r-s').value='Manual · foto'; st.textContent='Sudah diisi, cek dulu lalu Simpan.'; el.value=''; })\n      .withFailureHandler(function(e){ st.textContent=''; gagal(e); el.value=''; }).apiBacaFoto(arr);\n  }).catch(function(e){ st.textContent=''; gagal(e); });\n}\nfunction tambahRiset(b){ b.disabled=true;\n  google.script.run.withSuccessHandler(function(m){ toast(m); muat(); }).withFailureHandler(gagal)\n    .apiTambahRiset(document.getElementById('r-s').value, document.getElementById('r-i').value, document.getElementById('r-c').value); }\n\n// ---------- PEDOMAN ----------\nvar NAMA_PED = {status:'Status',rumus:'Rumus',karakter_ekspresi:'Karakter ekspresi',dilarang:'Dilarang',bentuk_lain:'Bentuk lain',tema_depresi:'Tema depresi',contoh_disukai:'Contoh yang lo suka',contoh_ditolak:'Contoh yang lo tolak'};\nvar ARTI_EKS = {HAHAHA:'capek lalu ketawa',HIHIHI:'senang tapi ditahan',HUHUHU:'berharap tanpa minta',HEHEHE:'bohong sopan',HOHOHO:'menang diam-diam'};\nvar IKON_PILAR = {'Anak':'rumah','Kakak/Adik':'duaorang','Pasangan':'hati','Mahasiswa & First Jobber':'tas','Diri Sendiri':'orang'};\nvar IKON_ATURAN = ['target','gunting','kutip','mata','koin','petir','chat'];\n/** Wajah kecil per ekspresi (lingkaran warna + mata & mulut). */\nfunction wajah(e, ukuran){\n  var m = {\n    HAHAHA:'<path d=\"M7 10q1.5-2 3 0M14 10q1.5-2 3 0\"/><path d=\"M7 14h10q-1 5-5 5t-5-5z\" fill=\"#141414\"/>',\n    HIHIHI:'<circle cx=\"8.5\" cy=\"10\" r=\"1\" fill=\"#141414\"/><circle cx=\"15.5\" cy=\"10\" r=\"1\" fill=\"#141414\"/><path d=\"M9 15q3 2 6 0\"/><circle cx=\"6.5\" cy=\"13.5\" r=\"1.3\" fill=\"#141414\" opacity=\".25\" stroke=\"none\"/><circle cx=\"17.5\" cy=\"13.5\" r=\"1.3\" fill=\"#141414\" opacity=\".25\" stroke=\"none\"/>',\n    HUHUHU:'<path d=\"M7 10l3-1.2M17 10l-3-1.2\"/><circle cx=\"9\" cy=\"12\" r=\"1\" fill=\"#141414\"/><circle cx=\"15\" cy=\"12\" r=\"1\" fill=\"#141414\"/><path d=\"M9 17q3-2.5 6 0\"/>',\n    HEHEHE:'<path d=\"M7.5 10.5h3M13.5 10.5h3\"/><path d=\"M8 15h8\"/><path d=\"M18.5 5.5q1 1.6 0 2.4q-1-.8 0-2.4z\" fill=\"#141414\" stroke=\"none\"/>',\n    HOHOHO:'<path d=\"M7 10.5q1.5 1 3 0M14 10.5q1.5 1 3 0\"/><path d=\"M9 15q3 1.5 6-1\"/>'\n  }[e]||'';\n  return '<svg class=\"wajah\" width=\"'+(ukuran||31)+'\" height=\"'+(ukuran||31)+'\" viewBox=\"0 0 24 24\"><circle cx=\"12\" cy=\"12\" r=\"11\" fill=\"var(--'+e+')\"/><g fill=\"none\" stroke=\"#141414\" stroke-width=\"1.5\" stroke-linecap=\"round\" stroke-linejoin=\"round\">'+m+'</g></svg>';\n}\nfunction ped(k){ var r=DATA.pedoman.filter(function(x){ return x[0]===k; })[0]; return r?r[1]:''; }\nfunction hPedoman(){\n  var versi = DATA.pedoman.length ? DATA.pedoman[0][2] : '';\n  var EKS = ['HAHAHA','HIHIHI','HUHUHU','HEHEHE','HOHOHO'];\n  var eksTeks = ped('karakter_ekspresi'), arti = {};\n  EKS.forEach(function(e){ var m=eksTeks.match(new RegExp(e+'\\\\s+([^.]+)')); arti[e]=m?m[1]:ARTI_EKS[e]; });\n  var jam = cari('jam_tayang')||'19:00';\n  // contoh post: ambil dari contoh_disukai, buang catatan dalam kurung\n  var contoh = String(ped('contoh_disukai')||'Ibu nanya \"kerjaan lancar?\" Gua jawab \"lancar, Bu.\"').split(' | ')[0].replace(/\\s*\\([^)]*\\)\\s*$/,'');\n  var ekContoh = (String(ped('contoh_disukai')).match(/HAHAHA|HIHIHI|HUHUHU|HEHEHE|HOHOHO/)||['HEHEHE'])[0];\n  var kal = contoh.replace(/([.?!\"”])\\s+/g,'$1\\n').split('\\n'), punch = kal.pop();\n  var mock = '<div class=\"pd-post\"><div class=\"pd-post-t\">'+kal.map(esc).join('<br>')+'<br><b>'+esc(punch)+'</b></div><div class=\"pd-post-f\">'+wajah(ekContoh,19)+'<span>'+esc(cari('watermark')||'i.hahihuheho')+'</span></div></div>';\n  var hero = '<div class=\"kartu pd-hero\"><div class=\"pd-hero-i\">'+\n      '<div class=\"pd-faces\">'+EKS.map(function(e){ return wajah(e,31); }).join('')+'</div>'+\n      '<div class=\"pd-nama\">i.hahihuheho</div><div class=\"redup\">Quote keseharian Gen Z. Yang diucapin beda sama yang dirasa.</div>'+\n      '<div class=\"pd-pil\">'+\n        '<span>'+I('jadwal')+esc(cari('posting_per_minggu')||7)+' post / minggu</span>'+\n        '<span>'+I('jam')+'Tayang '+esc(jam)+'</span>'+\n        '<span>'+I('cek')+'Approval '+esc(cari('hari_draf')||'Sabtu')+'–'+esc(cari('hari_tenggat')||'Minggu')+'</span>'+\n        '<span>'+I('video')+'Reels '+esc(cari('durasi_video_detik')||6)+' dtk · 4:5</span>'+\n      '</div></div>'+mock+'</div>';\n  // 4 bentuk konten: rumus tiap bentuk (penjelasan, bukan contoh).\n  var BENTUK_INFO = [\n    ['dialog','chat','Dialog','Dua suara saling bicara, lalu satu kalimat punch tentang yang sebenarnya dirasa.','Ibu: \"Udah makan?\" / Gua: \"Udah, Bu.\" / punch'],\n    ['di_mulut_vs_di_hati','senyum','Di mulut vs di hati','Satu orang, dua lapis: yang diucapin, lalu yang dirasa. Baris \"Di hati\" jadi punch.','Di mulut: \"Santai, Pak.\" / Di hati: punch'],\n    ['momen_kecil','tas','Momen kecil','Tanpa dialog. Satu adegan atau benda sehari-hari, lalu punch yang membuka rasanya.','2-3 kalimat narasi / punch'],\n    ['daftar','petir','Daftar tanda-tanda','Judul lalu tepat 3 poin bernomor, poin ketiga paling menusuk. Gampang di-save dan di-share.','Tanda lo ...: 1) 2) 3)']\n  ];\n  var rasioD = Math.round(Number(String(cari('rasio_dialog')||'0.6').replace(',','.'))*100);\n  var rumus = '<div class=\"kartu\"><div class=\"pd-h\">'+I('petir')+'4 bentuk konten</div>'+\n    '<div class=\"redup\" style=\"margin-bottom:12px\">Tujuan: orang share, repost, dan like. Pukulan selalu ada di jarak antara yang diucapin dan yang dirasa.</div>'+\n    '<div class=\"pd-bentuk\">'+BENTUK_INFO.map(function(x){\n      return '<div class=\"pd-bt\"><span class=\"pd-ik\">'+I(x[1])+'</span><div><div><b>'+x[2]+'</b>'+(x[0]==='dialog'?'<span class=\"pd-persen\">'+rasioD+'%</span>':'')+'</div><div class=\"redup\">'+x[3]+'</div>'+\n        '<div class=\"pd-cth2\">'+esc(x[4])+'</div></div></div>'; }).join('')+'</div>'+\n    '<div class=\"redup\" style=\"margin-top:12px\">Sisa '+(100-rasioD)+'% dibagi ke 3 bentuk lainnya. '+esc(ped('status')||'')+'</div></div>';\n  var ekspresi = '<div class=\"kartu\"><div class=\"pd-h\">'+I('senyum')+'5 pilar</div><div class=\"pd-5\">'+EKS.map(function(e){\n      return '<div class=\"pd-eks\" style=\"--w:var(--'+e+')\">'+wajah(e,31)+'<b>'+e+'</b><span>'+esc(arti[e])+'</span></div>'; }).join('')+'</div></div>';\n  var pilar = '<div class=\"kartu\"><div class=\"pd-h\">'+I('target')+'5 konteks</div><div class=\"pd-5\">'+(DATA.pilar||[]).map(function(p){\n      return '<div class=\"pd-pilar\"><span class=\"pd-ik\">'+I(IKON_PILAR[p]||'orang')+'</span><b>'+esc(p)+'</b></div>'; }).join('')+'</div></div>';\n  var atur = DATA.pedoman.filter(function(r){ return /^aturan_/.test(r[0]); });\n  var aturan = '<div class=\"kartu\"><div class=\"pd-h\">'+I('konsep')+'Aturan nulis</div><div class=\"pd-atur\">'+atur.map(function(r,i){\n      return '<div class=\"pd-a\"><span class=\"pd-no\">'+('0'+(i+1)).slice(-2)+'</span><span class=\"pd-ik kecil\">'+I(IKON_ATURAN[i]||'cek')+'</span><span>'+esc(r[1])+'</span></div>'; }).join('')+'</div></div>';\n  var jangan = String(ped('dilarang')).split(/\\.\\s*/).filter(String);\n  var bentuk = String(ped('bentuk_lain')).replace(/^Selain dialog:\\s*/,'').split(/\\.\\s*/)[0].split(/,\\s*/).filter(String);\n  var dd = '<div class=\"grid2 pd-2\">'+\n      '<div class=\"kartu\"><div class=\"pd-h merah\">'+I('silang')+'Jangan</div>'+jangan.map(function(x){ return '<div class=\"pd-li\"><span class=\"merah\">'+I('silang')+'</span>'+esc(x)+'</div>'; }).join('')+\n        (ped('tema_depresi')?'<div class=\"pd-call\">'+I('perisai')+'<span>'+esc(ped('tema_depresi'))+'</span></div>':'')+'</div>'+\n      '<div class=\"kartu\"><div class=\"pd-h\">'+I('kutip')+'Selain dialog, boleh</div>'+bentuk.map(function(x){ return '<div class=\"pd-li\"><span class=\"hijau\">'+I('cek')+'</span>'+esc(x)+'</div>'; }).join('')+\n        '<div class=\"redup\" style=\"margin-top:7px\">Porsi dialog sekitar '+Math.round(Number(String(cari('rasio_dialog')||'0.6').replace(',','.'))*100)+'%.</div></div></div>';\n  var suka = String(ped('contoh_disukai')).split(' | ').filter(String), tolak = String(ped('contoh_ditolak')).split(' | ').filter(String);\n  var pisah = function(x){ var m=x.match(/^(.*?)\\s*\\(([^)]*)\\)\\s*$/); return m?[m[1],m[2]]:[x,'']; };\n  var contohH = '<div class=\"grid2 pd-2\">'+\n      '<div class=\"kartu pd-ok\"><div class=\"pd-h hijau\">'+I('cek')+'Yang lo suka</div>'+suka.map(function(x){ var p=pisah(x); return '<div class=\"pd-cth\">'+esc(p[0])+(p[1]?'<span class=\"pd-tag\">'+esc(p[1])+'</span>':'')+'</div>'; }).join('')+'</div>'+\n      '<div class=\"kartu pd-no2\"><div class=\"pd-h merah\">'+I('silang')+'Yang lo tolak</div>'+tolak.map(function(x){ var p=pisah(x); return '<div class=\"pd-cth\">'+esc(p[0])+(p[1]?'<span class=\"pd-tag\">'+esc(p[1])+'</span>':'')+'</div>'; }).join('')+'</div></div>';\n  return '<div class=\"tombol alat\"><span class=\"redup\">Versi '+esc(versi)+' · dipakai AI tiap bikin konsep · diedit di Pengaturan</span></div>'+\n    hero+rumus+'<div class=\"grid2 pd-2\">'+pilar+ekspresi+'</div>'+aturan+dd+contohH;\n}\nfunction editPedoman(){\n  return '<div class=\"tutup\" id=\"ped-edit\">'+DATA.pedoman.map(function(r){ return '<div class=\"kartu\"><input class=\"pb\" value=\"'+esc(r[0])+'\"><textarea class=\"pi\" style=\"margin-top:7px\">'+esc(r[1])+'</textarea></div>'; }).join('')+\n    '<div class=\"kartu\"><input class=\"pb\" placeholder=\"Bagian baru (misal: aturan_8)\"><textarea class=\"pi\" style=\"margin-top:7px\" placeholder=\"Isi\"></textarea></div>'+\n    '<div class=\"tombol\"><button class=\"utama\" onclick=\"simpanPedoman(this)\">Simpan pedoman</button></div></div>';\n}\nfunction simpanPedoman(b){ b.disabled=true;\n  var bs=document.querySelectorAll('.pb'), is=document.querySelectorAll('.pi'), rows=[];\n  for(var i=0;i<bs.length;i++) rows.push([bs[i].value, is[i].value]);\n  google.script.run.withSuccessHandler(function(m){ toast(m); muat(); }).withFailureHandler(gagal).apiSimpanPedoman(rows); }\n\n// ---------- PENGATURAN ----------\nfunction cari(k){ var r=DATA.pengaturan.filter(function(x){return x[0]===k;})[0]; return r?r[1]:''; }\nvar GRUP_SET = [\n  ['Jadwal','jadwal', [['jam_tayang','Jam tayang'],['hari_draf','Hari bikin konsep'],['hari_tenggat','Batas approval'],['posting_per_minggu','Posting / minggu'],['mulai_siklus','Mulai minggu 1']]],\n  ['Konten','konsep', [['rasio_dialog','Porsi dialog (0–1)'],['durasi_video_detik','Durasi video (detik)'],['ukuran_huruf','Ukuran huruf (pt)'],['watermark','Watermark']]],\n  ['Lagu & Instagram','musik', [['volume_sound','Volume lagu'],['volume_video','Volume video'],['share_to_feed','Juga di Feed']]],\n  ['AI & data','api', [['mode_ai','Mode AI'],['model_gemini','Model utama'],['model_cadangan','Model cadangan'],['interval_performa_hari','Tarik performa tiap (hari)'],['email_notifikasi','Email notifikasi']]]\n];\nfunction hPengaturan(){\n  var dipakai = {};\n  var baris = function(k, nama, ket){ dipakai[k]=1; return '<label class=\"set-b\" data-tip=\"'+esc(ket)+'\"><span>'+esc(nama)+'</span><input class=\"set\" data-k=\"'+esc(k)+'\" value=\"'+esc(cari(k))+'\"></label>'; };\n  var ket = function(k){ var r=DATA.pengaturan.filter(function(x){return x[0]===k;})[0]; return r?String(r[2]).slice(0,60):''; };\n  var grup = '<div class=\"daftar\">'+GRUP_SET.map(function(g){\n    return '<div class=\"kartu\"><div class=\"pd-h\"><span class=\"pd-ik\">'+I(g[1])+'</span>'+g[0]+'</div>'+g[2].filter(function(x){ return DATA.pengaturan.some(function(r){ return r[0]===x[0]; }); }).map(function(x){ return baris(x[0],x[1],ket(x[0])); }).join('')+'</div>'; }).join('')+'</div>';\n  var sisa = DATA.pengaturan.filter(function(r){ return !dipakai[r[0]]; });\n  var tautan = function(url, ikon, judul, ket){ return url ? '<a class=\"kartu pt-link\" href=\"'+esc(url)+'\" target=\"_blank\" rel=\"noopener\"><span class=\"pd-ik\">'+I(ikon)+'</span><span><b>'+judul+'</b><br><span class=\"redup\">'+ket+'</span></span></a>' : '<div class=\"kartu pt-link\"><span class=\"pd-ik\">'+I(ikon)+'</span><span><b>'+judul+'</b><br><span class=\"redup\">'+ket+'</span></span></div>'; };\n  var h = '<div class=\"daftar\">'+\n    tautan(DATA.driveUrl,'gambar','Folder Drive','Gambar, video, laporan. '+(DATA.driveUrl?'Klik untuk buka.':'Muncul setelah deploy terbaru jalan (maks 15 menit).'))+\n    tautan(DATA.sheetUrl,'pedoman','Google Sheet','Database semua konten dan pengaturan.')+'</div>'+\n    '<div class=\"tombol alat\" style=\"margin-top:19px\">'+ib('revisi','Edit isi Pedoman: rumus, aturan, contoh','buka(\\'ped-edit\\')','teks','Edit Pedoman')+ib('pengaturan','Semua pengaturan teknis, jarang diganti','buka(\\'set-lanjut\\')','teks','Pengaturan teknis')+'</div>'+editPedoman()+\n    '<div class=\"tutup\" id=\"set-lanjut\"><div class=\"redup\" style=\"margin-bottom:12px\">Jarang diganti. Ubah cuma kalau tahu efeknya.</div>'+grup+\n    '<div class=\"kartu\" style=\"margin-top:12px\"><div class=\"judul-k\">Lainnya</div>'+sisa.map(function(r){ return baris(r[0], r[0], String(r[2]).slice(0,60)); }).join('')+'</div>'+\n    '<div class=\"tombol alat\" style=\"margin-top:12px\">'+ib('cek','Simpan pengaturan','simpanSet(this)','utama','Simpan')+'</div></div>';\n  return h;\n}\nfunction simpanSet(b){ b.disabled=true;\n  var rows=[]; document.querySelectorAll('.set').forEach(function(e){ rows.push([e.getAttribute('data-k'), e.value]); });\n  google.script.run.withSuccessHandler(function(m){ toast(m); muat(); }).withFailureHandler(gagal).apiSimpanPengaturan(rows); }\n\n\n// ---------- PERFORMA ----------\n// Angka per posting = total sejak tayang (lifetime) dari Instagram, ditarik ulang tiap beberapa hari.\nvar BULAN = '';\nfunction tglPendek(t){ var m=String(t||'').match(/(\\d{4})-(\\d{2})-(\\d{2})/); return m ? (+m[3])+' '+NAMA_BULAN[+m[2]-1]+' '+m[1].slice(2) : ''; }\nvar NAMA_BULAN = ['Jan','Feb','Mar','Apr','Mei','Jun','Jul','Agu','Sep','Okt','Nov','Des'];\nfunction labelBulan(b){ return NAMA_BULAN[+b.slice(5,7)-1]+' '+b.slice(0,4); }\nfunction fmt(n){ return Number(n||0).toLocaleString('id-ID'); }\nfunction hPerforma(){\n  var rows = DATA.performa||[], fol = DATA.follower||[];\n  var peta = {}; DATA.konten.forEach(function(k){ peta[k.id]=k; });\n  var tombol = '<div class=\"tombol alat\">'+ib('ulang','Tarik data terbaru','aksi(\\'tarikPerforma\\',\\'\\',\\'\\',this)','','')+ib('pedoman','Bikin laporan Slides','aksi(\\'laporan\\',\\'\\',\\'\\',this)','','')+'</div>';\n  if(!rows.length) return tombol+'<div class=\"kartu kosong\">Belum ada data.</div>';\n  // posting -> tarikan terakhir\n  var akhir = {}; rows.forEach(function(r){ akhir[r[1]] = r; });\n  var posts = Object.keys(akhir).map(function(id){ var r=akhir[id], k=peta[id]||{};\n    return { id:id, eks:r[3], quote:String(k.quote||id).split('\\n')[0], tayang:k.jadwal||'', views:+r[7]||0, reach:+r[8]||0, likes:+r[9]||0, comments:+r[10]||0, shares:+r[11]||0, saved:+r[12]||0, tarik:r[0] }; });\n  var daftarBulan = {}; posts.forEach(function(p){ if(p.tayang) daftarBulan[p.tayang.slice(0,7)] = 1; });\n  daftarBulan = Object.keys(daftarBulan).sort().reverse();\n  if(BULAN && daftarBulan.indexOf(BULAN)<0) BULAN='';\n  if(BULAN){ posts = posts.filter(function(p){ return p.tayang.slice(0,7)===BULAN; });\n    var idOk = {}; posts.forEach(function(p){ idOk[p.id]=1; }); rows = rows.filter(function(r){ return idOk[r[1]]; });\n    fol = fol.filter(function(r){ return String(r[0]).slice(0,7)===BULAN; }); }\n  var pilih = '<select onchange=\"BULAN=this.value;gambar()\" style=\"width:auto;padding:7px 12px\">'+\n    '<option value=\"\">Semua (lifetime)</option>'+daftarBulan.map(function(b){ return '<option value=\"'+b+'\"'+(b===BULAN?' selected':'')+'>'+labelBulan(b)+'</option>'; }).join('')+'</select>';\n  tombol = '<div class=\"tab-baris\"><div class=\"tombol alat\" style=\"margin:0\">'+pilih+tombol.replace('<div class=\"tombol alat\">','')+'</div>';\n  var jum = function(f){ return posts.reduce(function(s,p){ return s+f(p); },0); };\n  var folAkhir = fol.length ? +fol[fol.length-1][1] : 0;\n  var tarikTerakhir = rows.length ? rows[rows.length-1][0] : '';\n  var h = '<h3>'+(BULAN?'Posting yang tayang '+labelBulan(BULAN)+', total sejak tayang':'Semua posting, total sejak tayang')+(tarikTerakhir?' · data per '+esc(tarikTerakhir):'')+'</h3>'+tombol;\n  if(!posts.length) return h+'<div class=\"kartu kosong\">Nggak ada posting di bulan ini.</div>';\n  h += '<div class=\"ubin\">'+[['Posting',posts.length],['Views',jum(function(p){return p.views;})],['Reach',jum(function(p){return p.reach;})],\n    ['Likes',jum(function(p){return p.likes;})],['Share + save',jum(function(p){return p.shares+p.saved;})],['Follower',folAkhir]]\n    .map(function(t){ return '<div class=\"kartu\"><div class=\"lbl\">'+t[0]+'</div><div class=\"n\">'+fmt(t[1])+'</div></div>'; }).join('')+'</div>';\n  // Best & weak post, dipisah: awareness (reach + views) dan engagement (total engagement + ER/reach)\n  posts.forEach(function(p){ p.eng=p.likes+p.comments+p.shares+p.saved; p.er=p.reach?p.eng/p.reach:0; p.link=(peta[p.id]||{}).permalink||''; });\n  var n = posts.length, jml = Math.min(3, Math.floor(n/2)) || 1;\n  var rank = function(f){ var u=posts.slice().sort(function(a,b){ return f(b)-f(a); }), m={}; u.forEach(function(p,i){ m[p.id]=i; }); return m; };\n  var kartuP = function(p, m1, m2, no){ var g='<img class=\"prev\" data-id=\"'+p.id+'\" style=\"display:none\"><div class=\"redup\">…</div>';\n    var isi='<span class=\"pr-no\">'+no+'</span><span class=\"pr-img\">'+g+'</span><span class=\"pr-i\"><span class=\"pr-t\">'+chip(p.eks)+'<span class=\"redup\">'+tglPendek(p.tayang)+'</span></span><span class=\"pr-q\">'+esc(p.quote)+'</span></span>'+\n      '<span class=\"pr-m\"><b>'+m1[1]+'</b></span><span class=\"pr-m\"><b>'+m2[1]+'</b></span>';\n    return p.link?'<a class=\"pr\" href=\"'+esc(p.link)+'\" target=\"_blank\" rel=\"noopener\">'+isi+'</a>':'<div class=\"pr\">'+isi+'</div>'; };\n  var blok = function(judul, ket, f1, f2, m1, m2, samping){\n    var r1=rank(f1), r2=rank(f2);\n    var urut = posts.slice().sort(function(a,b){ return (r1[a.id]+r2[a.id])-(r1[b.id]+r2[b.id]); });\n    var nb = Math.min(3, Math.ceil(n/2)), best = urut.slice(0,nb), weak = urut.slice(nb).slice(-3).reverse();\n    var baris = function(t, arr){ var naik = t==='Best', c = arr.length ? [m1(arr[0])[0], m2(arr[0])[0]] : ['',''];\n      return '<div class=\"pr-grup '+(naik?'naik':'turun')+'\"><div class=\"pr-kepala\"><span class=\"pr-lbl\">'+(naik?'↑ ':'↓ ')+t+'</span><span class=\"pr-kol\">'+c[0]+'</span><span class=\"pr-kol\">'+c[1]+'</span></div>'+\n        (arr.length?arr.map(function(p,i){ return kartuP(p, m1(p), m2(p), i+1); }).join(''):'<div class=\"redup\" style=\"padding:12px 0\">Belum cukup posting.</div>')+'</div>'; };\n    var kepala = '<div class=\"pp-kepala\"><div><div class=\"pp-h\">'+judul+'</div><div class=\"redup\">'+ket+'</div></div>'+samping+'</div>';\n    if(GAYA_BW==='podium') return '<div class=\"kartu\">'+kepala+podium(best, weak, f1, f2, m1, m2)+'</div>';\n    return '<div class=\"kartu\">'+kepala+baris('Best',best)+baris('Weak',weak)+'</div>'; };\n  var IKON_MAHKOTA = '<svg viewBox=\"0 0 24 24\"><path d=\"M3 7l4.5 4L12 4l4.5 7L21 7l-2 12H5z\" fill=\"currentColor\"/></svg>';\n  var IKON_TURUN = '<svg viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2.6\" stroke-linecap=\"round\" stroke-linejoin=\"round\"><path d=\"M3 7l6 6 4-4 8 8M21 11v6h-6\"/></svg>';\n  var podium = function(best, weak, f1, f2, m1, m2){\n    var tile = function(p, no, kelas){ var a=m1(p), b=m2(p);\n      var isi = '<span class=\"po-gb\"><img class=\"prev\" data-id=\"'+p.id+'\" style=\"display:none\"><span class=\"redup\">…</span><span class=\"po-no '+(kelas=='lemah'?'lm':'n'+no)+'\">'+(kelas=='lemah'?IKON_TURUN:IKON_MAHKOTA)+no+'</span></span>'+\n        '<span class=\"pr-t\">'+chip(p.eks)+'<span class=\"redup\">'+tglPendek(p.tayang)+'</span></span><span class=\"po-ks\">'+esc((peta[p.id]||{}).pilar||'')+'</span>'+\n        '<span class=\"po-m4\"><span><b>'+a[1]+'</b><i>'+a[0]+'</i></span><span><b>'+b[1]+'</b><i>'+b[0]+'</i></span></span>';\n      return p.link?'<a class=\"po-t '+kelas+'\" href=\"'+esc(p.link)+'\" target=\"_blank\" rel=\"noopener\">'+isi+'</a>':'<div class=\"po-t '+kelas+'\">'+isi+'</div>'; };\n    if(!best.length) return '<div class=\"redup\" style=\"margin-top:19px\">Belum cukup posting.</div>';\n    return '<div class=\"po\"><div class=\"po-lbl\">↑ Best</div><div class=\"po-best\">'+best.map(function(p,i){ return tile(p, i+1, ''); }).join('')+'</div>'+\n      (weak.length?'<div class=\"po-lbl\">↓ Weak</div><div class=\"po-weak\">'+weak.map(function(p,i){ return tile(p, i+1, 'lemah'); }).join('')+'</div>':'')+'</div>'; };\n  h += '<div class=\"grid2\" style=\"grid-template-columns:1fr 1fr;align-items:start\">'+\n    blok('Awareness','Reach + views', function(p){return p.reach;}, function(p){return p.views;}, function(p){return ['Reach',fmt(p.reach)];}, function(p){return ['Views',fmt(p.views)];}, juaraSamping('v','kuning','views'))+\n    blok('Engagement','Total engagement + ER/reach', function(p){return p.eng;}, function(p){return p.er;}, function(p){return ['Engage',fmt(p.eng)];}, function(p){return ['ER',(p.er*100).toFixed(1)+'%'];}, juaraSamping('e','ungu','engagement'))+'</div>';\n  h += '<div class=\"redup\" style=\"margin:0 0 19px\">Klik baris postingan buat buka di Instagram. Engagement = like + komen + share + save, ER = engagement ÷ reach. Bintang kuning = juara views, ungu = juara engagement, dari posting 7 hari terakhir. Bintang kecil yang sama muncul di kartu konsep.</div>';\n  h += sebaranKonten(posts);\n  // Garis waktu: total views per tarikan, dan follower\n  var perTgl = {}; rows.forEach(function(r){ var t=String(r[0]).slice(0,10), e=(+r[9]||0)+(+r[10]||0)+(+r[11]||0)+(+r[12]||0); (perTgl[t]=perTgl[t]||{})[r[1]] = [+r[7]||0, e]; });\n  var tgl = Object.keys(perTgl).sort(), jalan = {};\n  var titik2 = tgl.map(function(t){ Object.keys(perTgl[t]).forEach(function(id){ jalan[id]=perTgl[t][id]; }); var v=0, e=0; Object.keys(jalan).forEach(function(id){ v+=jalan[id][0]; e+=jalan[id][1]; }); return [t, v, e]; });\n  var titikFol = fol.map(function(r){ return [String(r[0]).slice(0,10), +r[1]||0]; });\n  // Lifetime: per bulan (nilai terakhir tiap bulan). Filter bulan: per tanggal. Kalau baru ada 1 bulan data, tetap per tanggal.\n  var nBulan = {}; titik2.concat(titikFol).forEach(function(x){ nBulan[x[0].slice(0,7)] = 1; });\n  var perBulan = !BULAN && Object.keys(nBulan).length > 1;\n  var bulanan = function(arr){ var m = {}; arr.forEach(function(x){ m[x[0].slice(0,7)] = x; }); return Object.keys(m).sort().map(function(b){ var x = m[b].slice(); x[0] = labelBulan(b); return x; }); };\n  var A = perBulan ? bulanan(titik2) : titik2, F = perBulan ? bulanan(titikFol) : titikFol;\n  var grafik = function(judul, t){ return '<div class=\"kartu grafik\"><div class=\"judul-k\">'+judul+'<span class=\"redup\">'+(perBulan?'per bulan':'per tanggal')+'</span></div>'+garis(t)+'</div>'; };\n  h += '<div class=\"grid2\" style=\"grid-template-columns:repeat(3,minmax(0,1fr))\">'+\n    grafik('Total views', A.map(function(x){ return [x[0], x[1]]; }))+grafik('Total engagement', A.map(function(x){ return [x[0], x[2]]; }))+grafik('Follower', F)+'</div>';\n  // Tabel lengkap\n  h += '<div class=\"kartu\"><div class=\"judul-k\">Detail per posting</div><table><tr><th>Posting</th><th>Tayang</th><th class=\"ang\">Views</th><th class=\"ang\">Reach</th><th class=\"ang\">Like</th><th class=\"ang\">Komen</th><th class=\"ang\">Share</th><th class=\"ang\">Save</th></tr>'+\n    posts.map(function(p){ return '<tr><td>'+chip(p.eks)+' '+esc(p.quote)+'</td><td>'+esc(p.tayang)+'</td>'+[p.views,p.reach,p.likes,p.comments,p.shares,p.saved].map(function(v){ return '<td class=\"ang\">'+fmt(v)+'</td>'; }).join('')+'</tr>'; }).join('')+'</table></div>';\n  return h;\n}\n/** Performa per pilar dan per konteks: kartu skor (post, views, engage, ER/views), ikut filter bulan. */\nfunction sebaranKonten(posts){\n  var pm = {}; posts.forEach(function(p){ pm[p.id]=p; });\n  var tayang = DATA.konten.filter(function(k){ return k.status==='Tayang' && (!BULAN || String(k.jadwal).slice(0,7)===BULAN); });\n  var kartu = function(judul, ket, ambil, daftar, isPilar){\n    var g = {}; daftar.forEach(function(n){ g[n]={n:0,v:0,e:0}; });\n    tayang.forEach(function(k){ var n=ambil(k); if(!n) return; var o=g[n]=g[n]||{n:0,v:0,e:0}; o.n++; var p=pm[k.id]; if(p){ o.v+=p.views; o.e+=p.likes+p.comments+p.shares+p.saved; } });\n    var nama = Object.keys(g).sort(function(a,b){ return g[b].n-g[a].n || g[b].v-g[a].v; });\n    var er = function(o){ return o.v ? o.e/o.v : 0; }, mx = Math.max.apply(null, nama.map(function(n){ return er(g[n]); }).concat([0.0001]));\n    var top = nama.filter(function(n){ return g[n].v; }).sort(function(a,b){ return er(g[b])-er(g[a]); })[0];\n    return '<div class=\"kartu\"><div class=\"judul-k\">'+judul+'<span class=\"redup\">'+ket+'</span></div><div class=\"sk-g\">'+nama.map(function(n){ var o=g[n];\n      var kepala = isPilar ? wajah(n,37)+'<div><b>'+esc(n)+'</b><div class=\"redup\">'+esc(ARTI_EKS[n]||'')+'</div></div>'\n        : '<span class=\"sk-ik\">'+I(IKON_PILAR[n]||'orang')+'</span><div><b>'+esc(n)+'</b></div>';\n      return '<div class=\"sk'+(o.n?'':' nol')+'\" style=\"--w:'+(isPilar?'var(--'+n+')':'var(--aksen)')+'\">'+\n        '<div class=\"sk-h\">'+kepala+'</div><div class=\"sk-n\"><span class=\"sk-big\">'+o.n+'</span><span class=\"redup\">post</span>'+(n===top&&nama.length>1?'<span class=\"sk-top\" data-tip=\"ER/views tertinggi\">ER teratas</span>':'')+'</div>'+\n        '<div class=\"sk-st\"><div><span class=\"redup\">Views</span><b>'+fmt(o.v)+'</b></div><div><span class=\"redup\">Engage</span><b>'+fmt(o.e)+'</b></div></div>'+\n        '<div><div class=\"sk-er\"><span class=\"redup\">ER/views</span><b>'+(o.v?(er(o)*100).toFixed(1)+'%':'–')+'</b></div><div class=\"sk-bar\"><i style=\"width:'+(er(o)/mx*100)+'%\"></i></div></div></div>'; }).join('')+'</div></div>'; };\n  return kartu('Performa Pilar', tayang.length+' tayang', function(k){ return k.ekspresi; }, ['HAHAHA','HIHIHI','HUHUHU','HEHEHE','HOHOHO'], true)+\n    kartu('Performa Konteks', tayang.length+' tayang', function(k){ return k.pilar; }, DATA.pilar||[], false);\n}\n/** Juara 7 hari terakhir: pilar (ekspresi) dan konteks, dari views dan engagement total per posting. */\nvar JUARA = null;\nfunction juaraMinggu(){\n  if(JUARA) return JUARA;\n  var peta = {}; DATA.konten.forEach(function(k){ peta[k.id]=k; });\n  var akhir = {}; (DATA.performa||[]).forEach(function(r){ akhir[r[1]] = r; });\n  var batas = Date.now()-7*86400000, grup = {pilar:{}, konteks:{}};\n  Object.keys(akhir).forEach(function(id){\n    var r=akhir[id], k=peta[id]||{}, t=String(k.jadwal||'').replace(' ','T');\n    var w = t ? new Date(t+':00+07:00').getTime() : 0;\n    if(!w || w<batas || w>Date.now()) return;\n    var v=+r[7]||0, e=(+r[9]||0)+(+r[10]||0)+(+r[11]||0)+(+r[12]||0);\n    [['pilar',r[3]],['konteks',k.pilar]].forEach(function(g){ if(!g[1]) return; var o=grup[g[0]][g[1]]=grup[g[0]][g[1]]||{n:0,v:0,e:0}; o.n++; o.v+=v; o.e+=e; });\n  });\n  var pilih = function(o,f){ var b=null; Object.keys(o).forEach(function(n){ var x=o[n][f]/o[n].n; if(!b||x>b.x) b={nama:n,x:x,n:o[n].n}; }); return b; };\n  JUARA = {pilar:{v:pilih(grup.pilar,'v'), e:pilih(grup.pilar,'e')}, konteks:{v:pilih(grup.konteks,'v'), e:pilih(grup.konteks,'e')}};\n  return JUARA;\n}\n/** Bintang kecil di samping chip pilar / nama konteks kalau dia juara minggu ini. */\nfunction bintangKecil(jenis, nama){\n  var j = juaraMinggu()[jenis], s='';\n  if(j.v && j.v.nama===nama) s+='<span class=\"bt-k kuning\" data-tip=\"Juara views 7 hari terakhir\">'+I('bintang')+'</span>';\n  if(j.e && j.e.nama===nama) s+='<span class=\"bt-k ungu\" data-tip=\"Juara engagement 7 hari terakhir\">'+I('bintang')+'</span>';\n  return s;\n}\n/** Panel juara 7 hari di kanan kartu Awareness (f='v') / Engagement (f='e'). */\nfunction juaraSamping(f, warna, label){\n  var J = juaraMinggu();\n  var item = function(judul, b, isChip){ return '<span class=\"jr-i\"'+(b?' data-tip=\"rata-rata '+fmt(Math.round(b.x))+' · '+b.n+' posting\"':'')+'><span class=\"redup\">'+judul+'</span>'+(b?(isChip?chip(b.nama):'<b>'+esc(b.nama)+'</b>'):'<span class=\"redup\">belum cukup data</span>')+'</span>'; };\n  return '<div class=\"jr\"><span class=\"bt-s '+warna+'\" data-tip=\"Juara '+label+', 7 hari terakhir\">'+I('bintang')+'</span>'+\n    item('Pilar', J.pilar[f], true)+item('Konteks', J.konteks[f], false)+'</div>';\n}\n/** Grafik garis kecil (SVG). titik = [[label, angka], ...]. */\nfunction garis(titik){\n  if(titik.length<2) return '<div class=\"redup\" style=\"padding:19px 0;text-align:center\">'+(titik.length?fmt(titik[0][1])+' per '+esc(titik[0][0])+'. Grafik muncul setelah tarikan kedua.':'Belum ada data.')+'</div>';\n  var W=420,H=160,pl=36,pr=12,pt=12,pb=24, vs=titik.map(function(t){return t[1];});\n  var mx=Math.max.apply(null,vs), mn=Math.min(0,Math.min.apply(null,vs)); if(mx===mn) mx=mn+1;\n  var x=function(i){ return pl+i*(W-pl-pr)/(titik.length-1); }, y=function(v){ return pt+(1-(v-mn)/(mx-mn))*(H-pt-pb); };\n  var s='<svg viewBox=\"0 0 '+W+' '+H+'\" preserveAspectRatio=\"xMidYMid meet\">';\n  (mx-mn<2?[mn,mx]:[mn,(mn+mx)/2,mx]).forEach(function(g){ s+='<line x1=\"'+pl+'\" x2=\"'+(W-pr)+'\" y1=\"'+y(g)+'\" y2=\"'+y(g)+'\" stroke=\"#2B2B2B\"/><text x=\"'+(pl-6)+'\" y=\"'+(y(g)+4)+'\" fill=\"#9A968F\" font-size=\"12\" text-anchor=\"end\">'+fmt(Math.round(g))+'</text>'; });\n  s+='<polyline fill=\"none\" stroke=\"#F2B53C\" stroke-width=\"2\" stroke-linejoin=\"round\" points=\"'+titik.map(function(t,i){ return x(i)+','+y(t[1]); }).join(' ')+'\"/>';\n  titik.forEach(function(t,i){ s+='<g><circle cx=\"'+x(i)+'\" cy=\"'+y(t[1])+'\" r=\"10\" fill=\"transparent\"><title>'+esc(t[0])+': '+fmt(t[1])+'</title></circle><circle cx=\"'+x(i)+'\" cy=\"'+y(t[1])+'\" r=\"4\" fill=\"#F2B53C\" stroke=\"#1A1A1A\" stroke-width=\"2\" pointer-events=\"none\"/></g>'; });\n  [0,titik.length-1].forEach(function(i){ s+='<text x=\"'+x(i)+'\" y=\"'+(H-6)+'\" fill=\"#9A968F\" font-size=\"12\" text-anchor=\"'+(i?'end':'start')+'\">'+esc(/^\\d{4}-\\d{2}-\\d{2}/.test(titik[i][0])?String(titik[i][0]).slice(5,10):String(titik[i][0]))+'</text>'; });\n  return s+'</svg>';\n}\n\n// ---------- LOG ----------\nfunction hLog(){\n  return '<div class=\"kartu\"><table>'+DATA.log.map(function(r){ return '<tr><td>'+esc(r[0])+'</td><td>'+esc(r[1])+'</td><td>'+esc(r[2])+'</td><td>'+esc(r[3])+'</td></tr>'; }).join('')+'</table>'+\n    '<div class=\"tombol\"><button onclick=\"aksi(\\'laporan\\',\\'\\',\\'\\',this)\">Bikin laporan sekarang</button></div></div>';\n}\n\nmuat();\n</script>\n</body>\n</html>\n";
