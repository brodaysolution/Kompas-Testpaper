// Code.gs penuh (project Apps Script TestpaperKelas2027)
// - Borang pendaftaran kelas (JSON + secret) -> tab "Pendaftaran"
// - Borang tempahan halatuju.testpaper.com (jenis=temujanji) -> tab "Temu Janji"
// - GET ?action=slots -> bilangan tempahan setiap slot (untuk tutup slot penuh)
// Selepas edit: Deploy > Manage deployments > edit > Version: New version > Deploy
const SHEET_ID = "1FsuXEtCoxeoUb-iZJkAhoUIx9t9UKHV_pSyeDhWIBmA";
const SHEET_NAME = "Pendaftaran";
const WEBHOOK_SECRET = "testpaperKelas2027";
const TJ_SHEET = "Temu Janji";
const KAPASITI = 5; // perunding setiap slot

function doPost(e) {
  if (e && e.parameter && e.parameter.jenis === "temujanji") {
    return handleTemuJanji(e);
  }
  if (e && e.parameter && e.parameter.jenis === "survey") {
    return handleSurvey(e);
  }
  if (e && e.parameter && e.parameter.jenis === "scan") {
    return handleScan(e);
  }
  if (e && e.parameter && e.parameter.jenis === "review") {
    return handleReview(e);
  }
  if (e && e.parameter && e.parameter.jenis === "soalanAdmin") {
    return response(adminSoalan(e.parameter));
  }
  if (e && e.parameter && e.parameter.jenis === "soalan") {
    return handleSoalan(e);
  }
  if (e && e.parameter && e.parameter.jenis === "megadeals") {
    return handleMegadeals(e);
  }
  if (e && e.parameter && e.parameter.jenis === "tebus") {
    return handleTebus(e);
  }
  try {
    const data = JSON.parse(e.postData.contents || "{}");
    if (data.secret !== WEBHOOK_SECRET) {
      return response({ ok: false, error: "Unauthorized" });
    }
    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(SHEET_NAME);
    sheet.appendRow([
      new Date(),
      data.parentName || "",
      data.phone || "",
      data.studentName || "",
      data.studentLevel || "",
      data.className || "",
      data.consent ? "Ya" : "Tidak",
      data.email || "",
    ]);
    return response({ ok: true });
  } catch (error) {
    return response({ ok: false, error: error.message });
  }
}

function handleTemuJanji(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const p = e.parameter;
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sh = ss.getSheetByName(TJ_SHEET) || ss.insertSheet(TJ_SHEET);
    if (sh.getLastRow() === 0) {
      sh.appendRow(["Masa", "Nama Ibu/Bapa", "WhatsApp", "Emel", "Nama Anak", "Tahap",
        "Bil. Anak", "Sekolah Sasaran", "Khidmat", "Tarikh", "Slot Masa", "Catatan",
        "Lokasi", "utm_source", "utm_medium", "utm_campaign", "fbclid", "Kod Agent", "Status", "utm_term (Ad Set)", "utm_content (Iklan)"]);
    }
    const full = (slotCounts()[(p.tarikh || "") + " " + (p.masa || "")] || 0) >= KAPASITI;
    sh.appendRow([
      new Date(), p.nama || "", "'" + (p.wa || ""), p.emel || "", p.anak || "", p.tahap || "",
      "'" + (p.pax || ""), p.sasaran || "", p.servis || "", "'" + (p.tarikh || ""), "'" + (p.masa || ""),
      p.catatan || "", p.lokasi || "", p.utm_source || "", p.utm_medium || "", p.utm_campaign || "",
      p.fbclid || "", p.agent || "", full ? "SLOT PENUH - hubungi" : "Belum disahkan",
      p.utm_term || "", p.utm_content || "",
    ]);
    try { notifyTelegram(p, full); } catch (err) { console.error("Telegram gagal: " + err); }
    return response({ ok: true, full: full });
  } catch (error) {
    return response({ ok: false, error: error.message });
  } finally {
    lock.releaseLock();
  }
}

// Survey di kompas.testpaper.com.my/survey -> tab "Survey"
function handleSurvey(e) {
  try {
    const p = e.parameter;
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sh = ss.getSheetByName("Survey") || ss.insertSheet("Survey");
    if (sh.getLastRow() === 0) {
      sh.appendRow(["Masa", "Kod", "Kategori", "Nama", "No. Telefon", "Emel",
        "Tahun Lahir", "S1 (Cabaran / Subjek)", "S2 (Sokongan / Kerjaya)", "Hadiah", "Status Tebus", "Sumber", "Sosial Media"]);
    }
    sh.appendRow([new Date(), p.kod || "", p.kategori || "", p.nama || "", "'" + (p.wa || ""), p.emel || "",
      p.q1 || "", p.q2 || "", p.q3 || "", p.hadiah || "", "Belum tebus", p.src || "Terus", p.sosial || ""]);
    return response({ ok: true });
  } catch (error) {
    return response({ ok: false, error: error.message });
  }
}

// Imbasan QR -> tab "Scan QR"
function handleScan(e) {
  try {
    const p = e.parameter;
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sh = ss.getSheetByName("Scan QR") || ss.insertSheet("Scan QR");
    if (sh.getLastRow() === 0) sh.appendRow(["Masa", "Sumber", "Peranti Unik", "Peranti"]);
    const ua = String(p.ua || "");
    const dev = /iPhone|iPad/.test(ua) ? "iPhone/iPad" : /Android/.test(ua) ? "Android" : "Lain-lain";
    sh.appendRow([new Date(), p.src || "", p.unik || "", dev]);
    return response({ ok: true });
  } catch (error) {
    return response({ ok: false, error: error.message });
  }
}

// Kira tempahan setiap "YYYY-MM-DD HH:MM" (tak kira baris berstatus Batal)
function slotCounts() {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(TJ_SHEET);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 19).getDisplayValues();
  rows.forEach(function (r) {
    if (/batal/i.test(r[18])) return;
    const k = String(r[9]).replace(/^'/, "") + " " + String(r[10]).replace(/^'/, "");
    out[k] = (out[k] || 0) + 1;
  });
  return out;
}

function doGet(e) {
  if (e && e.parameter && e.parameter.action === "slots") {
    return response({ ok: true, slots: slotCounts() });
  }
  if (e && e.parameter && e.parameter.action === "soalan") {
    return response(senaraiSoalan(e.parameter.key));
  }
  if (e && e.parameter && e.parameter.action === "voucher") {
    return response(semakVoucher(e.parameter));
  }
  return response({ ok: true, message: "Testpaper registration webhook aktif." });
}

function response(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

// Uji dalam editor: pilih testTempahan > Run
function testTempahan() {
  const r = doPost({ parameter: {
    jenis: "temujanji", nama: "TEST - boleh padam", wa: "0123456789", emel: "test@test.com",
    anak: "Anak Test", tahap: "Tahun 6", pax: "1", servis: "Saringan RIASEC",
    tarikh: "2026-11-28", masa: "09:00", lokasi: "Booth Testpaper Lot No 4",
  }});
  Logger.log(r.getContent());
}

// ===== Notifikasi Telegram =====
// Simpan di Project Settings > Script Properties:
//   TG_TOKEN = token bot dari @BotFather
//   TG_CHAT  = chat id (orang/group yang terima noti)
function notifyTelegram(p, full) {
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty("TG_TOKEN"), chat = props.getProperty("TG_CHAT");
  if (!token || !chat) return;
  const wa = String(p.wa || "").replace(/\D/g, "").replace(/^0/, "60");
  const text = [
    full ? "⚠️ <b>TEMPAHAN BARU (SLOT PENUH)</b>" : "🔔 <b>TEMPAHAN BARU</b>",
    "",
    "👤 " + esc(p.nama) + " (" + esc(p.anak) + ", " + esc(p.tahap) + ")",
    "📱 <a href=\"https://wa.me/" + wa + "\">" + esc(p.wa) + "</a>",
    "✉️ " + esc(p.emel),
    "🎯 " + esc(p.servis),
    "📅 " + esc(p.tarikh) + " ⏰ " + esc(p.masa),
    p.sasaran ? "🏫 " + esc(p.sasaran) : "",
    p.catatan ? "📝 " + esc(p.catatan) : "",
  ].filter(String).join("\n");
  UrlFetchApp.fetch("https://api.telegram.org/bot" + token + "/sendMessage", {
    method: "post", contentType: "application/json", muteHttpExceptions: true,
    payload: JSON.stringify({ chat_id: chat, text: text, parse_mode: "HTML", disable_web_page_preview: true }),
  });
}

function esc(v) {
  return String(v || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

// Uji noti: pilih testTelegram > Run
function testTelegram() {
  notifyTelegram({ nama: "TEST", anak: "Anak Test", tahap: "Tahun 6", wa: "0123456789", emel: "test@test.com",
    servis: "Saringan RIASEC", tarikh: "2026-11-28", masa: "09:00" }, false);
}

// Semak setup bot Telegram: pilih semakTelegram > Run, kemudian lihat Execution log
function semakTelegram() {
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty("TG_TOKEN"), chat = props.getProperty("TG_CHAT");
  Logger.log("TG_TOKEN: " + (token ? "ADA (" + token.slice(0, 6) + "…)" : "TIADA ❌ — tambah dalam Project Settings > Script Properties"));
  Logger.log("TG_CHAT : " + (chat ? "ADA (" + chat + ")" : "TIADA ❌ — tambah dalam Project Settings > Script Properties"));
  if (!token || !chat) return;
  const me = JSON.parse(UrlFetchApp.fetch("https://api.telegram.org/bot" + token + "/getMe", { muteHttpExceptions: true }).getContentText());
  Logger.log(me.ok ? "Bot: @" + me.result.username + " ✅" : "Token tidak sah ❌: " + me.description);
  if (!me.ok) return;
  const r = JSON.parse(UrlFetchApp.fetch("https://api.telegram.org/bot" + token + "/sendMessage", {
    method: "post", contentType: "application/json", muteHttpExceptions: true,
    payload: JSON.stringify({ chat_id: chat, text: "✅ Ujian bot Testpaper berjaya! Notifikasi Megadeals & Soalan LIVE akan masuk ke sini." }),
  }).getContentText());
  Logger.log(r.ok ? "Mesej ujian dihantar ✅ — semak Telegram" :
    "Gagal hantar ❌: " + r.description + " (pastikan TG_CHAT betul & anda/group dah tekan Start pada bot / bot dah dimasukkan ke group)");
}

// ===== Review & Voucher RM5 (kompas.testpaper.com.my/share-review) =====
// Aliran (Cara C): customer hantar review + screenshot -> kod diambil ikut urutan dari tab "Kod Voucher" (status "Menunggu Semakan")
// -> admin semak dalam 48 jam: tukar lajur Status ke "Lulus" atau "Ditolak" dalam tab "Review Voucher"
// -> trigger onEditReview isi Tarikh Aktif & Tamat (tarikh tetap TAMAT_VOUCHER) & emel customer. Voucher: RM5, tiada minimum belian, sekali guna.
// Tebus (sekali guna, automatik): customer tekan "Tebus Voucher" -> status jadi "Ditebus" + masa,
// kemudian WhatsApp Admin (0127976184) dengan link semak. Admin buka link: masa tebus mesti baru sahaja.
// Script Properties tambahan:
//   REVIEW_FOLDER = ID folder screenshot (dicipta automatik oleh setupReview)
// PENTING: selepas tambah kod ini, jalankan setupReview() sekali (Run) untuk beri kebenaran Drive & Gmail
// dan pasang trigger onEditReview.
const RV_SHEET = "Review Voucher";
const RV_HEAD = ["Masa", "Kod Voucher", "Nama", "WhatsApp", "Emel", "Platform Review",
  "Link Review", "Screenshot", "Hash Gambar", "Status", "Tarikh Aktif", "Tamat", "Ditebus Pada", "Catatan Admin", "Negeri", "Tahun Lahir Anak"];
const RV_CATATAN = 14; // lajur Catatan Admin (1-based)
const RV = { kod: 1, nama: 2, wa: 3, emel: 4, hash: 8, status: 9, aktif: 10, tamat: 11, tebus: 12 }; // index 0-based
const WA_ADMIN = "60127976184";
// Langkah tebus dalam emel "Lulus"
const SHOP_URL = "https://shop.testpaper.com.my";
const LANGKAH_TEBUS = [
  "Salin Kod Baucar untuk tebus rebat RM5.",
  "Layari Pautan <a href=\"https://shop.testpaper.com.my\">shop.testpaper.com.my</a> untuk carian produk &amp; Add to cart",
  "Klik butang <b>In Cart</b>",
  "Isi details anda : <b>Nama,Email &amp; No.Tel</b> whatsapp dengan betul.",
  "Masukkan Kod Baucar di \"<b>Enter Code Voucher</b>\"",
  "Klik butang <b>Checkout</b> untuk bayaran.",
  "Selepas pembayaran berjaya, layari <a href=\"https://shop.testpaper.com.my/login\">https://shop.testpaper.com.my/login</a> untuk akses atau muat turun bahan pembelian.",
];
const EMEL_DARI = "testpaper.edu@gmail.com";
// Tarikh tamat kod voucher (mesti sama dengan end date kupon di shop.testpaper.com.my).
// Tuntutan baru ditutup selepas tarikh ini. Tukar di sini jika kempen dilanjutkan.
const TAMAT_VOUCHER = new Date("2027-01-31T23:59:59+08:00");

function rvSheet() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(RV_SHEET);
  if (!sh) {
    sh = ss.insertSheet(RV_SHEET);
    sh.appendRow(RV_HEAD);
    sh.setFrozenRows(1);
    const rule = SpreadsheetApp.newDataValidation()
      .requireValueInList(["Menunggu Semakan", "Lulus", "Ditolak", "Ditebus"], true).build();
    sh.getRange("J2:J").setDataValidation(rule);
  }
  if (sh.getLastColumn() < RV_HEAD.length) sh.getRange(1, 1, 1, RV_HEAD.length).setValues([RV_HEAD]);
  return sh;
}

function rvRows(sh) {
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, RV_HEAD.length).getValues();
}

function normWa(v) {
  let d = String(v || "").replace(/\D/g, "");
  if (d.indexOf("60") === 0) d = d.slice(1);
  return d; // cth 0123456789
}
function normEmel(v) { return String(v || "").trim().toLowerCase(); }

// ===== Stok kod voucher (tab "Kod Voucher") =====
// Team sistem tampal kod (dicipta di website) dalam lajur A mulai baris 2. Sistem ambil ikut urutan
// dari atas: baris pertama yang lajur B (Status) kosong. Selepas diberi, B = "Diberi", C-E diisi.
const KV_SHEET = "Kod Voucher";
const KV_AMARAN = 10; // noti Telegram bila baki kod <= nilai ini

function kvSheet() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(KV_SHEET);
  if (!sh) {
    sh = ss.insertSheet(KV_SHEET);
    sh.appendRow(["Kod Voucher", "Status", "Diberi Kepada", "WhatsApp", "Masa Diberi"]);
    sh.setFrozenRows(1);
  }
  return sh;
}

// Pulangkan { row, kod, baki } untuk kod pertama yang belum diberi, atau null jika habis
function kodSeterusnya() {
  const sh = kvSheet();
  if (sh.getLastRow() < 2) return null;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
  let first = null, baki = 0;
  for (let i = 0; i < v.length; i++) {
    if (String(v[i][0]).trim() && !String(v[i][1]).trim()) {
      baki++;
      if (!first) first = { row: i + 2, kod: String(v[i][0]).trim() };
    }
  }
  if (first) first.baki = baki - 1;
  return first;
}

// Run sekali (atau bila stok rendah): tambah kod baru di hujung senarai, format SCORE5-XXXXX
// (huruf/nombor tanpa 0/O/1/I/L supaya tak keliru). Kemudian team sistem import lajur A ke website.
function janaKodVoucher() {
  const BILANGAN = 300;
  const A = "ABCDEFGHJKMNPQRSTUVWXYZ23456789";
  const sh = kvSheet();
  const ada = {};
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues()
    .forEach(function (r) { ada[String(r[0]).trim().toUpperCase()] = 1; });
  const out = [];
  while (out.length < BILANGAN) {
    let k = "SCORE5-";
    for (let i = 0; i < 5; i++) k += A.charAt(Math.floor(Math.random() * A.length));
    if (!ada[k]) { ada[k] = 1; out.push([k]); }
  }
  sh.getRange(sh.getLastRow() + 1, 1, out.length, 1).setValues(out);
  Logger.log(BILANGAN + " kod ditambah. Jumlah dalam senarai: " + (sh.getLastRow() - 1));
}

function tandaKodDiberi(k, nama, wa) {
  kvSheet().getRange(k.row, 2, 1, 4).setValues([["Diberi", nama, "'" + wa, new Date()]]);
}

function notifyStok(baki) {
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty("TG_TOKEN"), chat = props.getProperty("TG_CHAT");
  if (!token || !chat) return;
  const text = baki <= 0
    ? "🚨 <b>KOD VOUCHER HABIS!</b>\nCustomer tidak dapat menuntut voucher. Sila tambah kod dalam tab \"" + KV_SHEET + "\" segera."
    : "⚠️ <b>Stok kod voucher tinggal " + baki + "</b>\nSila tambah kod dalam tab \"" + KV_SHEET + "\".";
  UrlFetchApp.fetch("https://api.telegram.org/bot" + token + "/sendMessage", {
    method: "post", contentType: "application/json", muteHttpExceptions: true,
    payload: JSON.stringify({ chat_id: chat, text: text, parse_mode: "HTML" }),
  });
}

function handleReview(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const p = e.parameter;
    const wa = normWa(p.wa), emel = normEmel(p.emel);
    if (!p.nama || wa.length < 9 || !/^\S+@\S+\.\S+$/.test(emel) || !p.platform || !p.img) {
      return response({ ok: false, error: "Sila lengkapkan semua maklumat." });
    }
    if (new Date() > TAMAT_VOUCHER) {
      return response({ ok: false, error: "Maaf, kempen Voucher RM5 telah tamat. Terima kasih atas sokongan anda!" });
    }
    const sh = rvSheet(), rows = rvRows(sh);
    const blob = Utilities.newBlob(Utilities.base64Decode(String(p.img).replace(/^data:[^,]+,/, "")),
      "image/jpeg", wa + "_" + Date.now() + ".jpg");
    const hash = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, blob.getBytes())
      .map(function (b) { return ((b + 256) % 256).toString(16).padStart(2, "0"); }).join("");
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      if (/ditolak/i.test(r[RV.status])) continue;
      if (normWa(r[RV.wa]) === wa) return response({ ok: false, dup: true,
        error: "Nombor WhatsApp ini sudah menuntut voucher. Kod akan dihantar ke emel selepas review disahkan." });
      if (normEmel(r[RV.emel]) === emel) return response({ ok: false, dup: true,
        error: "Emel ini sudah menuntut voucher. Kod akan dihantar ke emel selepas review disahkan." });
      if (r[RV.hash] === hash) return response({ ok: false,
        error: "Screenshot ini sudah pernah dihantar. Sila guna screenshot review anda sendiri." });
    }
    const folderId = PropertiesService.getScriptProperties().getProperty("REVIEW_FOLDER");
    const folder = folderId ? DriveApp.getFolderById(folderId) : DriveApp.getRootFolder();
    const file = folder.createFile(blob);
    sh.appendRow([new Date(), "", p.nama, "'" + wa, emel, p.platform,
      p.link || "", file.getUrl(), hash, "Menunggu Semakan", "", "", "", "", p.negeri || "", "'" + (p.anak || "")]);
    try { emelVoucher(emel, p.nama, "", "terima"); } catch (err) { console.error(err); }
    try { notifyReview(p, wa, file.getUrl()); } catch (err) { console.error(err); }
    return response({ ok: true, status: "Menunggu Semakan" });
  } catch (error) {
    return response({ ok: false, error: error.message });
  } finally {
    lock.releaseLock();
  }
}

function fmtTarikh(d) { return d instanceof Date ? Utilities.formatDate(d, "Asia/Kuala_Lumpur", "dd/MM/yyyy") : String(d || ""); }

function rvStatus(r) {
  let s = String(r[RV.status] || "Menunggu Semakan");
  if (/^lulus$/i.test(s) && r[RV.tamat] instanceof Date && new Date() > r[RV.tamat]) s = "Tamat Tempoh";
  return s;
}

// GET ?action=voucher&kod=SCORE5-XXXXX
function semakVoucher(p) {
  const rows = rvRows(rvSheet());
  const kod = String(p.kod || "").toUpperCase().trim();
  if (!kod) return { ok: false, error: "Masukkan kod voucher." };
  const out = [];
  rows.forEach(function (r) {
    if (String(r[RV.kod]).trim().toUpperCase() === kod) {
      out.push({ kod: r[RV.kod], nama: String(r[2]).split(" ")[0], status: rvStatus(r),
        aktif: fmtTarikh(r[RV.aktif]), tamat: fmtTarikh(r[RV.tamat]),
        tebus: r[RV.tebus] instanceof Date ? Utilities.formatDate(r[RV.tebus], "Asia/Kuala_Lumpur", "dd/MM/yyyy h:mm a") : "" });
    }
  });
  if (!out.length) return { ok: false, error: "Voucher tidak dijumpai." };
  return { ok: true, voucher: out };
}

// POST jenis=tebus&kod=...  (sekali guna)
function handleTebus(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const sh = rvSheet(), rows = rvRows(sh), kod = String(e.parameter.kod || "").toUpperCase().trim();
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][RV.kod]).trim().toUpperCase() !== kod) continue;
      const st = rvStatus(rows[i]);
      if (st !== "Lulus") return response({ ok: false, status: st, error: "Voucher tidak boleh ditebus (status: " + st + ")." });
      sh.getRange(i + 2, RV.status + 1).setValue("Ditebus");
      sh.getRange(i + 2, RV.tebus + 1).setValue(new Date());
      return response({ ok: true });
    }
    return response({ ok: false, error: "Voucher tidak dijumpai." });
  } catch (error) {
    return response({ ok: false, error: error.message });
  } finally {
    lock.releaseLock();
  }
}

// Trigger boleh-pasang (dipasang oleh setupReview): bila admin tukar Status ke "Lulus"
// -> isi Tarikh Aktif & Tamat (TAMAT_VOUCHER) & emel customer
function onEditReview(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== RV_SHEET || e.range.getRow() < 2 || e.range.getNumRows() > 1) return;
  // Admin tukar tarikh dalam lajur "Tamat" untuk voucher yang sudah Lulus -> emel makluman lanjutan
  if (e.range.getColumn() === RV.tamat + 1) {
    const rr = sh.getRange(e.range.getRow(), 1, 1, RV_HEAD.length).getValues()[0];
    const baru = rr[RV.tamat];
    if (/^lulus$/i.test(String(rr[RV.status])) && rr[RV.kod] && baru instanceof Date) {
      baru.setHours(23, 59, 59);
      sh.getRange(e.range.getRow(), RV.tamat + 1).setValue(baru);
      try { emelVoucher(rr[RV.emel], rr[RV.nama], rr[RV.kod], "lanjut", baru); } catch (err) { console.error(err); }
      sh.getRange(e.range.getRow(), RV_CATATAN).setValue("Dilanjutkan ke " + fmtTarikh(baru) + " (emel dihantar " + fmtTarikh(new Date()) + ")");
    }
    return;
  }
  if (e.range.getColumn() !== RV.status + 1) return;
  const row = e.range.getRow();
  const r = sh.getRange(row, 1, 1, RV_HEAD.length).getValues()[0];
  if (/^lulus$/i.test(String(e.value || "")) && !r[RV.aktif]) {
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      let kod = String(r[RV.kod] || "").trim();
      if (!kod) {
        const k = kodSeterusnya();
        if (!k) {
          sh.getRange(row, RV.status + 1).setValue("Menunggu Semakan");
          sh.getRange(row, RV_CATATAN).setValue("STOK KOD HABIS - tambah kod dalam tab " + KV_SHEET + ", kemudian tukar ke Lulus semula");
          try { notifyStok(0); } catch (err) { console.error(err); }
          return;
        }
        kod = k.kod;
        tandaKodDiberi(k, r[RV.nama], normWa(r[RV.wa]));
        sh.getRange(row, RV.kod + 1).setValue(kod);
        if (k.baki <= KV_AMARAN) { try { notifyStok(k.baki); } catch (err) { console.error(err); } }
      }
      const now = new Date(), tamat = TAMAT_VOUCHER;
      sh.getRange(row, RV.aktif + 1, 1, 2).setValues([[now, tamat]]);
      try { emelVoucher(r[RV.emel], r[RV.nama], kod, "lulus", tamat); } catch (err) { console.error(err); }
    } finally {
      lock.releaseLock();
    }
  } else if (/^ditolak$/i.test(String(e.value || ""))) {
    try { emelVoucher(r[RV.emel], r[RV.nama], "", "tolak"); } catch (err) { console.error(err); }
  }
}

function emelVoucher(emel, nama, kod, jenis, tamat) {
  if (!emel) return;
  const box = '<div style="border:3px dashed #15803d;border-radius:16px;padding:16px;text-align:center;background:#f0fdf4;margin:16px 0">'
    + '<div style="font-size:36px;font-weight:700;color:#0b5d2a">RM5</div>'
    + '<div style="font:700 24px monospace;letter-spacing:2px;margin:8px 0">' + kod + '</div></div>';
  const btn = function (href, t) { return '<p style="text-align:center"><a href="' + href + '" style="display:inline-block;background:#16a34a;color:#fff;padding:12px 24px;border-radius:99px;text-decoration:none;font-weight:700">' + t + '</a></p>'; };
  let subj, body;
  if (jenis === "terima") {
    subj = "Tuntutan Voucher RM5 Testpaper diterima";
    body = "<p>Hai " + esc(nama) + ",</p><p>Terima kasih kerana berkongsi review! Tuntutan Voucher RM5 anda telah kami terima.</p>"
      + "<p>Review anda akan disemak dalam tempoh <b>48 jam</b>. Selepas disahkan, kami akan emel <b>kod voucher</b> beserta cara menggunakannya.</p>";
  } else if (jenis === "lulus") {
    subj = "Voucher RM5 Testpaper anda sudah AKTIF";
    body = "<p>Salam Hai " + esc(nama) + ",</p><p>Voucher anda kini aktif:</p>" + box
      + "<p>Sah sehingga " + fmtTarikh(tamat) + ". Tiada minimum belian untuk semua produk di Testpaper</p>"
      + "<p><b>Untuk tebus Kod Baucar, boleh ikuti langkah² seperti dibawah ya.</b></p><ol style=\"padding-left:20px\">"
      + LANGKAH_TEBUS.map(function (l) { return "<li style=\"margin-bottom:8px\">" + l + "</li>"; }).join("")
      + "</ol>" + btn(SHOP_URL, "Tebus Baucar RM5 sekarang");
  } else if (jenis === "lanjut") {
    subj = "Tempoh Voucher RM5 Testpaper anda telah dilanjutkan";
    body = "<p>Salam Hai " + esc(nama) + ",</p><p>Tempoh sah Voucher RM5 anda telah <b>dilanjutkan</b>:</p>" + box
      + "<p>Kini sah sehingga <b>" + fmtTarikh(tamat) + "</b>. Tiada minimum belian untuk semua produk di Testpaper.</p>"
      + "<p>Cara tebus masih sama: masukkan kod di \"<b>Enter Code Voucher</b>\" semasa checkout di shop.testpaper.com.my.</p>"
      + btn(SHOP_URL, "Tebus Baucar RM5 sekarang");
  } else {
    subj = "Tuntutan Voucher RM5 Testpaper";
    body = "<p>Hai " + esc(nama) + ",</p><p>Maaf, tuntutan Voucher RM5 anda tidak dapat diluluskan kerana review tidak dapat disahkan.</p>"
      + btn("https://wa.me/" + WA_ADMIN, "WhatsApp Admin Testpaper");
  }
  body = '<div style="font-family:Arial,sans-serif;max-width:520px;margin:auto;color:#0f2e1b">' + body
    + '<p style="font-size:12px;color:#4b5d52">Perlu bantuan? WhatsApp Admin Testpaper 012-797 6184.<br>Lebih SCORE dengan Testpaper!</p></div>';
  // Hantar dari testpaper.edu@gmail.com jika ia alias "Send mail as" dalam Gmail akaun ini;
  // jika belum, hantar dari akaun ini tetapi balasan pergi ke testpaper.edu.
  if (GmailApp.getAliases().indexOf(EMEL_DARI) >= 0) {
    GmailApp.sendEmail(emel, subj, "", { htmlBody: body, name: "Testpaper", from: EMEL_DARI, replyTo: EMEL_DARI });
  } else {
    MailApp.sendEmail({ to: emel, subject: subj, htmlBody: body, name: "Testpaper", replyTo: EMEL_DARI });
  }
}

function notifyReview(p, wa, url) {
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty("TG_TOKEN"), chat = props.getProperty("TG_CHAT");
  if (!token || !chat) return;
  const text = ["⭐ <b>REVIEW BARU - PERLU SEMAK</b>", "",
    "👤 " + esc(p.nama), "📱 <a href=\"https://wa.me/6" + wa + "\">" + esc(wa) + "</a>",
    "✉️ " + esc(p.emel), "🌐 " + esc(p.platform),
    "📍 " + esc(p.negeri) + "  👶 Tahun lahir anak: " + esc(p.anak),
    p.link ? "🔗 " + esc(p.link) : "", "🖼 <a href=\"" + url + "\">Screenshot</a>",
    "", "Tukar Status ke <b>Lulus</b> / <b>Ditolak</b> dalam tab \"" + RV_SHEET + "\" (dalam 48 jam)."
  ].filter(String).join("\n");
  UrlFetchApp.fetch("https://api.telegram.org/bot" + token + "/sendMessage", {
    method: "post", contentType: "application/json", muteHttpExceptions: true,
    payload: JSON.stringify({ chat_id: chat, text: text, parse_mode: "HTML", disable_web_page_preview: true }),
  });
}

// Run sekali: cipta tab, minta kebenaran Drive/Gmail & pasang trigger onEditReview
function setupReview() {
  rvSheet();
  kvSheet();
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty("REVIEW_FOLDER")) {
    const f = DriveApp.createFolder("Screenshot Review Voucher");
    props.setProperty("REVIEW_FOLDER", f.getId());
    Logger.log("Folder screenshot: " + f.getUrl());
  }
  MailApp.getRemainingDailyQuota();
  GmailApp.getAliases();
  Logger.log("Alias Gmail: " + GmailApp.getAliases().join(", "));
  const ada = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === "onEditReview"; });
  if (!ada) ScriptApp.newTrigger("onEditReview").forSpreadsheet(SHEET_ID).onEdit().create();
  Logger.log("Tab '" + RV_SHEET + "' sedia.");
}


// ============ MEGADEALS 2.0 (kompas.testpaper.com.my/event/megadeals-2026) ============
const MD_SHEET = "Megadeals 2026";
const MD_HEAD = ["Masa", "Nama", "WhatsApp", "Emel", "Peranan", "Tahun Lahir Anak", "Negeri",
  "Minat Offer", "Platform LIVE", "Daftar Berulang?", "utm_source", "utm_medium", "utm_campaign", "utm_content", "fbclid", "Kod Agent"];

function handleMegadeals(e) {
  const p = e.parameter, out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
  const nama = String(p.nama || "").trim().slice(0, 100);
  let wa = String(p.wa || "").replace(/\D/g, "");
  if (wa.indexOf("0") === 0) wa = "6" + wa;
  if (!nama || wa.length < 10) return out({ ok: false, error: "Maklumat tidak lengkap" });
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    let sh = ss.getSheetByName(MD_SHEET);
    if (!sh) { sh = ss.insertSheet(MD_SHEET); sh.appendRow(MD_HEAD); sh.setFrozenRows(1); sh.getRange(1, 1, 1, MD_HEAD.length).setFontWeight("bold"); }
    if (sh.getRange(1, MD_HEAD.length).getValue() !== "Kod Agent") sh.getRange(1, MD_HEAD.length).setValue("Kod Agent").setFontWeight("bold");
    const last = sh.getLastRow();
    const ulang = last > 1 && sh.getRange(2, 3, last - 1, 1).getValues().some(r => String(r[0]).replace(/\D/g, "") === wa);
    const c = v => String(v || "").slice(0, 300);
    sh.appendRow([new Date(), nama, "'" + wa, c(p.emel), c(p.peranan), c(p.anak), c(p.negeri), c(p.minat), c(p.platform),
      ulang ? "Ya" : "", c(p.utm_source), c(p.utm_medium), c(p.utm_campaign), c(p.utm_content), c(p.fbclid), c(p.agent)]);
    if (!ulang) notifyMegadeals(sh.getLastRow() - 1, nama, p);
    return out({ ok: true });
  } finally { lock.releaseLock(); }
}

function notifyMegadeals(bil, nama, p) {
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty("TG_TOKEN"), chat = props.getProperty("TG_CHAT");
  if (!token || !chat) return;
  const esc = s => String(s || "-").replace(/[<>&]/g, m => ({ "<": "&lt;", ">": "&gt;", "&": "&amp;" }[m]));
  const text = "🎉 <b>Daftar MEGADEALS 2.0 #" + bil + "</b>\n" + esc(nama) + " (" + esc(p.peranan) + ", " + esc(p.negeri) + ")\nMinat: " + esc(p.minat) + (p.agent ? "\nAgent: " + esc(p.agent) : "");
  try {
    UrlFetchApp.fetch("https://api.telegram.org/bot" + token + "/sendMessage", {
      method: "post", contentType: "application/json", muteHttpExceptions: true,
      payload: JSON.stringify({ chat_id: chat, text: text, parse_mode: "HTML" }),
    });
  } catch (err) {}
}


// ============ SOALAN LIVE MEGADEALS (borang di page event, jawapan di /event/megadeals-2026/q&a) ============
// Admin: isi lajur "Jawapan" & tukar Status ke "Dijawab" -> keluar automatik di page Q&A.
// Semua soalan dipaparkan (label Belum/Dijawab). Status "Sembunyi" = tidak dipaparkan.
// Admin tanda soalan terus dari page Q&A melalui link ?admin=<ADMIN_KEY> (dicetak oleh setupSoalan). Nama dipaparkan nama pertama sahaja; WhatsApp tidak pernah dipaparkan.
const SQ_SHEET = "Soalan LIVE";
const SQ_HEAD = ["Masa", "Nama", "Peranan", "Topik", "Soalan", "WhatsApp", "Kod Agent", "Status", "Jawapan", "Dijawab Pada"];

function sqSheet() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(SQ_SHEET);
  if (!sh) {
    sh = ss.insertSheet(SQ_SHEET); sh.appendRow(SQ_HEAD); sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, SQ_HEAD.length).setFontWeight("bold");
    sh.getRange("H2:H").setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList(["Belum", "Dijawab", "Sembunyi"], true).build());
    sh.setColumnWidth(5, 380); sh.setColumnWidth(9, 380);
  }
  return sh;
}

function handleSoalan(e) {
  const p = e.parameter, out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
  const nama = String(p.nama || "").trim().slice(0, 80), soalan = String(p.soalan || "").trim().slice(0, 1000);
  if (!nama || soalan.length < 5) return out({ ok: false, error: "Sila isi nama & soalan." });
  let wa = String(p.wa || "").replace(/\D/g, ""); if (wa.indexOf("0") === 0) wa = "6" + wa;
  const c = v => String(v || "").slice(0, 100);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = sqSheet();
    sh.appendRow([new Date(), nama, c(p.peranan), c(p.topik), soalan, wa ? "'" + wa : "", c(p.agent), "Belum", "", ""]);
    notifySoalan(sh.getLastRow() - 1, nama, p, soalan);
    return out({ ok: true });
  } finally { lock.releaseLock(); }
}

function adminKeyOk(key) {
  const k = PropertiesService.getScriptProperties().getProperty("ADMIN_KEY");
  return !!k && String(key || "") === k;
}

// Semua soalan (kecuali "Sembunyi") untuk page Q&A. Nama pertama sahaja; WhatsApp tidak dihantar.
function senaraiSoalan(key) {
  const admin = adminKeyOk(key);
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(SQ_SHEET);
  if (!sh || sh.getLastRow() < 2) return { ok: true, admin: admin, items: [] };
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, SQ_HEAD.length).getValues();
  const items = [];
  rows.forEach((r, i) => {
    const st = String(r[7]).trim();
    if (st === "Sembunyi" || !String(r[4]).trim()) return;
    items.push({
      id: i + 2, t: r[0] instanceof Date ? r[0].getTime() : 0, j: r[9] instanceof Date ? r[9].getTime() : 0,
      n: String(r[1]).trim().split(/\s+/)[0].slice(0, 20), r: String(r[2]), k: String(r[3]), q: String(r[4]),
      a: String(r[8]), s: st === "Dijawab" ? "Dijawab" : "Belum",
    });
  });
  return { ok: true, admin: admin, items: items };
}

// POST jenis=soalanAdmin&key=..&id=<baris>&q=<soalan asal>&aksi=jawab|belum|sembunyi[&jawapan=..]
function adminSoalan(p) {
  if (!adminKeyOk(p.key)) return { ok: false, error: "Kunci admin tidak sah" };
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(SQ_SHEET), row = Number(p.id);
  if (!sh || !(row >= 2) || row > sh.getLastRow()) return { ok: false, error: "Soalan tidak dijumpai" };
  if (String(sh.getRange(row, 5).getValue()) !== String(p.q || "")) return { ok: false, error: "Senarai berubah — sila refresh" };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    if (p.aksi === "jawab") {
      if (p.jawapan !== undefined) sh.getRange(row, 9).setValue(String(p.jawapan).slice(0, 2000));
      sh.getRange(row, 8).setValue("Dijawab");
      if (!sh.getRange(row, 10).getValue()) sh.getRange(row, 10).setValue(new Date());
    } else if (p.aksi === "belum") {
      sh.getRange(row, 8).setValue("Belum"); sh.getRange(row, 10).setValue("");
    } else if (p.aksi === "sembunyi") {
      sh.getRange(row, 8).setValue("Sembunyi");
    } else return { ok: false, error: "Aksi tidak sah" };
    return { ok: true };
  } finally { lock.releaseLock(); }
}

// Pasang sekali (Run) — isi "Dijawab Pada" automatik bila Status ditukar ke Dijawab
function setupSoalan() {
  sqSheet();
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty("ADMIN_KEY");
  if (!key) { key = Utilities.getUuid().replace(/-/g, "").slice(0, 16); props.setProperty("ADMIN_KEY", key); }
  Logger.log("LINK ADMIN Q&A (rahsia, jangan kongsi): https://kompas.testpaper.com.my/event/megadeals-2026/qna/?admin=" + key);
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === "onEditSoalan").forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("onEditSoalan").forSpreadsheet(SHEET_ID).onEdit().create();
}

function onEditSoalan(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== SQ_SHEET || e.range.getRow() < 2) return;
  const col = e.range.getColumn();
  if (col !== 8 && col !== 9) return;
  const row = e.range.getRow(), st = sh.getRange(row, 8).getValue();
  if (col === 9 && String(e.range.getValue()).trim() && st !== "Sembunyi") sh.getRange(row, 8).setValue("Dijawab");
  if (sh.getRange(row, 8).getValue() === "Dijawab" && !sh.getRange(row, 10).getValue()) sh.getRange(row, 10).setValue(new Date());
}

function notifySoalan(bil, nama, p, soalan) {
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty("TG_TOKEN"), chat = props.getProperty("TG_CHAT");
  if (!token || !chat) return;
  const esc = s => String(s || "-").replace(/[<>&]/g, m => ({ "<": "&lt;", ">": "&gt;", "&": "&amp;" }[m]));
  const text = "🙋 <b>Soalan LIVE #" + bil + "</b> · " + esc(p.topik) + "\n" + esc(nama) + " (" + esc(p.peranan) + ")\n\n" + esc(soalan);
  try {
    UrlFetchApp.fetch("https://api.telegram.org/bot" + token + "/sendMessage", {
      method: "post", contentType: "application/json", muteHttpExceptions: true,
      payload: JSON.stringify({ chat_id: chat, text: text, parse_mode: "HTML" }),
    });
  } catch (err) {}
}
