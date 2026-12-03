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

// ===== Review & Voucher RM5 (kompas.testpaper.com.my/share-review) =====
// Aliran (Cara C): customer hantar review + screenshot -> kod unik dijana terus (status "Menunggu Semakan")
// -> admin semak dalam 48 jam: tukar lajur Status ke "Lulus" atau "Ditolak" dalam tab "Review Voucher"
// -> onEdit isi Tarikh Aktif & Tamat (30 hari). Voucher: RM5, min belanja RM20, sekali guna.
// Script Properties tambahan:
//   REVIEW_FOLDER = ID folder Google Drive untuk simpan screenshot (pilihan; kalau kosong guna root Drive)
//   STAFF_PIN     = PIN staf untuk tebus voucher di page /share-review (tab Staf)
// PENTING: selepas tambah kod ini, jalankan setupReview() sekali (Run) untuk beri kebenaran Drive.
const RV_SHEET = "Review Voucher";
const RV_HEAD = ["Masa", "Kod Voucher", "Nama", "WhatsApp", "Emel", "No. Order", "Platform Review",
  "Link Review", "Screenshot", "Hash Gambar", "Status", "Tarikh Aktif", "Tamat", "Ditebus Pada", "Order Tebus", "Catatan Admin"];
const RV = { kod: 1, wa: 3, order: 5, hash: 9, status: 10, aktif: 11, tamat: 12, tebus: 13, orderTebus: 14 }; // index 0-based
const RV_HARI = 30;

function rvSheet() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(RV_SHEET);
  if (!sh) {
    sh = ss.insertSheet(RV_SHEET);
    sh.appendRow(RV_HEAD);
    sh.setFrozenRows(1);
    const rule = SpreadsheetApp.newDataValidation()
      .requireValueInList(["Menunggu Semakan", "Lulus", "Ditolak", "Ditebus"], true).build();
    sh.getRange("K2:K").setDataValidation(rule);
  }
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
function normOrder(v) { return String(v || "").toUpperCase().replace(/[^A-Z0-9]/g, ""); }

function genKod(existing) {
  const A = "ABCDEFGHJKMNPQRSTUVWXYZ23456789"; // tiada 0/O/1/I/L
  for (let n = 0; n < 50; n++) {
    let k = "";
    for (let i = 0; i < 8; i++) k += A.charAt(Math.floor(Math.random() * A.length));
    k = "KMP-" + k.slice(0, 4) + "-" + k.slice(4);
    if (!existing[k]) return k;
  }
  throw new Error("Gagal jana kod");
}

function handleReview(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const p = e.parameter;
    const wa = normWa(p.wa), order = normOrder(p.order);
    if (!p.nama || wa.length < 9 || !order || !p.platform || !p.img) {
      return response({ ok: false, error: "Sila lengkapkan semua maklumat." });
    }
    const sh = rvSheet(), rows = rvRows(sh);
    const blob = Utilities.newBlob(Utilities.base64Decode(String(p.img).replace(/^data:[^,]+,/, "")),
      "image/jpeg", order + "_" + wa + ".jpg");
    const hash = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, blob.getBytes())
      .map(function (b) { return ((b + 256) % 256).toString(16).padStart(2, "0"); }).join("");
    const kods = {};
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      kods[r[RV.kod]] = 1;
      if (/ditolak/i.test(r[RV.status])) continue;
      if (normWa(r[RV.wa]) === wa) return response({ ok: false, dup: true, kod: r[RV.kod],
        error: "Nombor WhatsApp ini sudah menuntut voucher." });
      if (normOrder(r[RV.order]) === order) return response({ ok: false, dup: true,
        error: "No. Order ini sudah digunakan untuk menuntut voucher." });
      if (r[RV.hash] === hash) return response({ ok: false,
        error: "Screenshot ini sudah pernah dihantar. Sila guna screenshot review anda sendiri." });
    }
    const folderId = PropertiesService.getScriptProperties().getProperty("REVIEW_FOLDER");
    const folder = folderId ? DriveApp.getFolderById(folderId) : DriveApp.getRootFolder();
    const file = folder.createFile(blob);
    const kod = genKod(kods);
    sh.appendRow([new Date(), kod, p.nama, "'" + wa, p.emel || "", "'" + order, p.platform,
      p.link || "", file.getUrl(), hash, "Menunggu Semakan", "", "", "", "", ""]);
    try { notifyReview(p, kod, wa, file.getUrl()); } catch (err) { console.error(err); }
    return response({ ok: true, kod: kod, status: "Menunggu Semakan" });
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

// GET ?action=voucher&kod=KMP-XXXX-XXXX  atau  &wa=0123456789
function semakVoucher(p) {
  const rows = rvRows(rvSheet());
  const kod = String(p.kod || "").toUpperCase().trim(), wa = normWa(p.wa);
  if (!kod && wa.length < 9) return { ok: false, error: "Masukkan kod voucher atau no. WhatsApp." };
  const out = [];
  rows.forEach(function (r) {
    if ((kod && r[RV.kod] === kod) || (!kod && normWa(r[RV.wa]) === wa)) {
      out.push({ kod: r[RV.kod], nama: String(r[2]).split(" ")[0], status: rvStatus(r),
        aktif: fmtTarikh(r[RV.aktif]), tamat: fmtTarikh(r[RV.tamat]), tebus: fmtTarikh(r[RV.tebus]) });
    }
  });
  if (!out.length) return { ok: false, error: "Voucher tidak dijumpai." };
  return { ok: true, voucher: out };
}

// POST jenis=tebus&pin=...&kod=...&order=...  (staf tanda voucher sudah diguna)
function handleTebus(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const p = e.parameter;
    const pin = PropertiesService.getScriptProperties().getProperty("STAFF_PIN");
    if (!pin || String(p.pin) !== pin) return response({ ok: false, error: "PIN staf salah." });
    const sh = rvSheet(), rows = rvRows(sh), kod = String(p.kod || "").toUpperCase().trim();
    for (let i = 0; i < rows.length; i++) {
      if (rows[i][RV.kod] !== kod) continue;
      const s = rvStatus(rows[i]);
      if (s !== "Lulus") return response({ ok: false, error: "Voucher tidak boleh ditebus (status: " + s + ")." });
      sh.getRange(i + 2, RV.status + 1).setValue("Ditebus");
      sh.getRange(i + 2, RV.tebus + 1).setValue(new Date());
      sh.getRange(i + 2, RV.orderTebus + 1).setValue("'" + (p.order || ""));
      return response({ ok: true, kod: kod });
    }
    return response({ ok: false, error: "Voucher tidak dijumpai." });
  } catch (error) {
    return response({ ok: false, error: error.message });
  } finally {
    lock.releaseLock();
  }
}

// Bila admin tukar Status ke "Lulus" -> isi Tarikh Aktif & Tamat (+30 hari)
function onEdit(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== RV_SHEET || e.range.getColumn() !== RV.status + 1 || e.range.getRow() < 2) return;
  if (/^lulus$/i.test(String(e.value || ""))) {
    const row = e.range.getRow();
    if (!sh.getRange(row, RV.aktif + 1).getValue()) {
      const now = new Date();
      sh.getRange(row, RV.aktif + 1).setValue(now);
      sh.getRange(row, RV.tamat + 1).setValue(new Date(now.getTime() + RV_HARI * 864e5));
    }
  }
}

function notifyReview(p, kod, wa, url) {
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty("TG_TOKEN"), chat = props.getProperty("TG_CHAT");
  if (!token || !chat) return;
  const text = ["⭐ <b>REVIEW BARU - PERLU SEMAK</b>", "",
    "👤 " + esc(p.nama), "📱 <a href=\"https://wa.me/6" + wa + "\">" + esc(wa) + "</a>",
    "🧾 Order: " + esc(p.order), "🌐 " + esc(p.platform),
    p.link ? "🔗 " + esc(p.link) : "", "🖼 <a href=\"" + url + "\">Screenshot</a>",
    "🎟 " + kod, "", "Tukar Status ke <b>Lulus</b> / <b>Ditolak</b> dalam tab \"" + RV_SHEET + "\" (dalam 48 jam)."
  ].filter(String).join("\n");
  UrlFetchApp.fetch("https://api.telegram.org/bot" + token + "/sendMessage", {
    method: "post", contentType: "application/json", muteHttpExceptions: true,
    payload: JSON.stringify({ chat_id: chat, text: text, parse_mode: "HTML", disable_web_page_preview: true }),
  });
}

// Run sekali: cipta tab & minta kebenaran Drive
function setupReview() {
  rvSheet();
  DriveApp.getRootFolder();
  Logger.log("Tab '" + RV_SHEET + "' sedia.");
}
