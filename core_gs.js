/**
 * ============================================================================
 * SISTEM e-RPH PRASEKOLAH KPM (KURIKULUM PRASEKOLAH 2026)
 * Seni Bina: GitHub + Cloudflare Pages + Google Apps Script
 * ============================================================================
 */

const PRA_CONFIG = {
  CLOUDFLARE_UI_URL: "https://erph-prasekolah.pages.dev/ui_sidebar.html", // Gantikan dengan domain Cloudflare Pages anda
  VERSION_URL: "https://erph-prasekolah.pages.dev/version.json",
  SITE_URL: "https://sites.google.com/moe.gov.my/erph-prasekolah",
  VIDEO_PANDUAN_1: "https://www.youtube.com/",
  VIDEO_PANDUAN_2: "https://www.youtube.com/",

  // Pemetaan Lajur Google Sheets Prasekolah (1 = A, 2 = B, ...)
  START_ROW: 7,
  COL_HARI: 1,       // A: Hari & Tarikh (cth: AHAD \n 12/01/2026)
  COL_MASA_SLOT: 2,  // B: Masa & Slot (cth: 08:20 - 08:50 \n Aktiviti Fizikal)
  COL_BIDANG: 3,     // C: Bidang Pembelajaran KP2026 / Pendekatan
  COL_SK_SP: 4,      // D: Standard Kandungan & Standard Pembelajaran (Utama + Kesepaduan)
  COL_OBJEKTIF: 5,   // E: Objektif Pembelajaran & Kriteria Kejayaan
  COL_AKTIVITI: 6,   // F: Aktiviti PdP & BBM
  COL_REFLEKSI: 7,   // G: Pentaksiran / Impak & Refleksi

  CELL_TEMA: "C4",   // Sel Tema Mingguan pada helaian mingguan
  SHEET_RUJUKAN: "DATA_KP2026" // Nama tab rujukan dropdown KP2026 (jika ada)
};

const BIDANG_KP2026 = [
  "Sosioemosi",
  "Fizikal dan Kesejahteraan Diri",
  "Kerohanian, Nilai dan Kewarganegaraan",
  "Bahasa dan Literasi",
  "Kognitif",
  "Kreativiti dan Estetika",
  "Rutin Harian (Perbualan Awal / Rehat / Penutup)",
  "Main Bebas"
];

/**
 * Menu Utama Google Sheets
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("🧸 e-RPH PRASEKOLAH")
    .addItem("🚀 Buka Panel Kawalan Prasekolah", "showSidebar")
    .addSeparator()
    .addItem("✨ Auto-Isi Rutin Harian", "autoIsiRutinPrasekolah")
    .addItem("🧠 Baiki Dropdown KP2026", "AutoBaikiAllRPH_Fixed")
    .addItem("🙈 Sembunyi Slot Kosong", "autoKesanDanHideHarian")
    .addItem("📖 Papar Semua Slot", "paparSemua7Hari")
    .addToUi();
}

/**
 * Papar Sidebar (Muat turun UI terkini dari Cloudflare Pages dengan fallback fail tempatan)
 */
function showSidebar() {
  let htmlContent = "";
  try {
    const resp = UrlFetchApp.fetch(PRA_CONFIG.CLOUDFLARE_UI_URL, { muteHttpExceptions: true });
    if (resp.getResponseCode() === 200 && resp.getContentText().indexOf("</html>") > -1) {
      htmlContent = resp.getContentText();
    }
  } catch (e) {
    Logger.log("Fallback ke ui_sidebar tempatan: " + e.message);
  }

  const output = htmlContent
    ? HtmlService.createHtmlOutput(htmlContent)
    : HtmlService.createHtmlOutputFromFile("ui_sidebar");

  output.setTitle("e-RPH Prasekolah KPM").setWidth(330);
  SpreadsheetApp.getUi().showSidebar(output);
}

/**
 * 1. IMBAS SLOT RPH PRASEKOLAH PADA HELAIAN AKTIF
 */
function scanRPH() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastRow = sheet.getLastRow();
  const items = [];
  let hariIniCount = 0;
  let semingguCount = 0;
  let currentHari = "";

  const namaHariIni = getNamaHariMelayu(new Date());
  const tema = String(sheet.getRange(PRA_CONFIG.CELL_TEMA).getValue() || "").trim();

  if (lastRow < PRA_CONFIG.START_ROW) {
    return { ahadCount: 0, semingguCount: 0, tema: tema, items: [] };
  }

  const data = sheet.getRange(PRA_CONFIG.START_ROW, 1, lastRow - PRA_CONFIG.START_ROW + 1, 7).getDisplayValues();

  for (let i = 0; i < data.length; i++) {
    const rowNum = PRA_CONFIG.START_ROW + i;
    const rawHari = String(data[i][PRA_CONFIG.COL_HARI - 1] || "").trim();
    const rawMasaSlot = String(data[i][PRA_CONFIG.COL_MASA_SLOT - 1] || "").trim();
    const bidang = String(data[i][PRA_CONFIG.COL_BIDANG - 1] || "").trim();
    const sksp = String(data[i][PRA_CONFIG.COL_SK_SP - 1] || "").trim();

    if (rawHari) {
      currentHari = rawHari.split("\n")[0].trim().toUpperCase();
    }
    if (!currentHari || !rawMasaSlot) continue;

    // Abaikan baris header berulang jika ada
    if (rawMasaSlot.toUpperCase().indexOf("MASA") === 0) continue;

    const parts = rawMasaSlot.split("\n");
    const masa = parts[0] ? parts[0].trim() : "Slot";
    const namaSlot = parts[1] ? parts[1].trim() : masa;
    const labelPaparan = bidang ? `${namaSlot} — ${bidang}` : namaSlot;

    const adaSP = sksp.length > 0 || bidang.toLowerCase().indexOf("rutin") > -1 || namaSlot.toLowerCase().indexOf("main bebas") > -1;
    if (adaSP) {
      semingguCount++;
      if (currentHari.indexOf(namaHariIni) > -1) hariIniCount++;
    }

    items.push({
      hari: currentHari,
      slot: String(rowNum),
      masa: masa,
      subjek: labelPaparan,
      checked: sksp.length > 0
    });
  }

  return {
    ahadCount: hariIniCount,
    semingguCount: semingguCount,
    tema: tema,
    items: items
  };
}

/**
 * 2. JANA ARAHAN PROMPT AI KHUSUS PRASEKOLAH (KP2026)
 */
function generatePromptsStrict(bilObjektif, notaTambahan, temaInput, selectedSlots) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const temaSemasa = temaInput || String(sheet.getRange(PRA_CONFIG.CELL_TEMA).getValue() || "Umum").trim();

  if (temaInput) {
    sheet.getRange(PRA_CONFIG.CELL_TEMA).setValue(temaInput);
  }

  if (!selectedSlots || selectedSlots.length === 0) {
    throw new Error("Tiada slot prasekolah dipilih.");
  }

  let senaraiSlotTeks = "";
  selectedSlots.forEach((id, idx) => {
    const [hari, rowStr] = id.split("|");
    const r = parseInt(rowStr, 10);
    const masaSlot = String(sheet.getRange(r, PRA_CONFIG.COL_MASA_SLOT).getDisplayValue()).replace(/\n/g, " ");
    const bidang = String(sheet.getRange(r, PRA_CONFIG.COL_BIDANG).getDisplayValue()).replace(/\n/g, " ");
    const sksp = String(sheet.getRange(r, PRA_CONFIG.COL_SK_SP).getDisplayValue()).replace(/\n/g, " | ");

    senaraiSlotTeks += `${idx + 1}. ID_BARIS: ${r} | HARI: ${hari} | SLOT: ${masaSlot} | BIDANG: ${bidang || "Umum"} | SK & SP: ${sksp || "Rutin / Aktiviti Bersepadu"}\n`;
  });

  const prompt = `Anda ialah Pakar Pedagogi Pendidikan Awal Kanak-kanak & Kurikulum Prasekolah 2026 (KP2026) KPM Malaysia.
Sila bina Rancangan Pengajaran Harian (RPH) Prasekolah yang lengkap, mesra kanak-kanak (umur 4–6 tahun), berpusatkan murid, dan berasaskan pendekatan **Belajar Melalui Bermain**.

MAKLUMAT MINGGUAN:
- Tema Mingguan: ${temaSemasa}
- Bilangan Objektif setiap slot: ${bilObjektif} objektif eksplisit (boleh diukur melalui pemerhatian)
${notaTambahan ? `- Arahan / Pendekatan Khas Guru: ${notaTambahan}` : ""}

SENARAI SLOT UNTUK DIJANA:
${senaraiSlotTeks}

ARAHAN FORMAT OUTPUT (WAJIB PATUH SEPENUHNYA UNTUK AUTO-IMPORT):
Gunakan penanda blok tepat seperti di bawah bagi setiap slot. Jangan ubah nombor ID_BARIS.

===MULA_RPH===
ID_BARIS: [Nombor baris dari senarai di atas]
OBJEKTIF:
Pada akhir pembelajaran, murid dapat:
1. [Objektif 1 selaras SP & Tema]
${bilObjektif >= 2 ? "2. [Objektif 2]\n" : ""}${bilObjektif >= 3 ? "3. [Objektif 3]\n" : ""}Kriteria Kejayaan: Murid berjaya [tindakan/evidens pemerhatian].
AKTIVITI:
Set Induksi / Permulaan (5 minit):
- [Aktiviti rangsangan deria/lagu/soal jawab bertema]
Perkembangan / Aktiviti Bermain (Langkah demi langkah):
- [Aktiviti hands-on / penerokaan / pusat pembelajaran]
- [Bimbingan guru & pembezaan murid 4, 5 & 6 tahun]
Penutup (5 minit):
- [Rumusan, pujian & refleksi bersama murid]
BBM: [Senarai bahan maujud / kad imbas / alatan]
===TAMAT_RPH===`;

  return prompt;
}

/**
 * 3. IMPORT JAWAPAN AI KE DALAM GOOGLE SHEETS PRASEKOLAH
 */
function importRPHStrict(teksJawapan) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const blokRegex = /===MULA_RPH===([\s\S]*?)===TAMAT_RPH===/g;
  let match;
  let berjaya = 0;

  while ((match = blokRegex.exec(teksJawapan)) !== null) {
    const kandungan = match[1];
    const idMatch = kandungan.match(/ID_BARIS:\s*(\d+)/i);
    const objMatch = kandungan.match(/OBJEKTIF:\s*([\s\S]*?)(?=AKTIVITI:)/i);
    const aktMatch = kandungan.match(/AKTIVITI:\s*([\s\S]*?)(?=BBM:|$)/i);
    const bbmMatch = kandungan.match(/BBM:\s*([\s\S]*?)$/i);

    if (idMatch) {
      const rowNum = parseInt(idMatch[1], 10);
      const teksObj = objMatch ? objMatch[1].trim() : "";
      const teksAkt = aktMatch ? aktMatch[1].trim() : "";
      const teksBbm = bbmMatch ? bbmMatch[1].trim() : "";

      const gabunganAktivitiBBM = teksBbm ? `${teksAkt}\n\nBBM: ${teksBbm}` : teksAkt;

      if (teksObj) sheet.getRange(rowNum, PRA_CONFIG.COL_OBJEKTIF).setValue(teksObj);
      if (gabunganAktivitiBBM) sheet.getRange(rowNum, PRA_CONFIG.COL_AKTIVITI).setValue(gabunganAktivitiBBM);

      // Pastikan baris dipaparkan & dibalut teks
      sheet.showRows(rowNum);
      sheet.getRange(rowNum, PRA_CONFIG.COL_OBJEKTIF, 1, 2).setWrap(true).setVerticalAlignment("top");
      berjaya++;
    }
  }

  if (berjaya === 0) {
    throw new Error("Format blok ===MULA_RPH=== tidak dijumpai. Pastikan anda menyalin keseluruhan jawapan AI.");
  }

  return `Berjaya mengimport ${berjaya} slot RPH Prasekolah ke dalam helaian!`;
}

/**
 * 4. AUTO-ISI RUTIN HARIAN PRASEKOLAH (PERBUALAN AWAL, REHAT & PENUTUP)
 */
function autoIsiRutinPrasekolah() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastRow = sheet.getLastRow();
  let dikemaskini = 0;

  for (let r = PRA_CONFIG.START_ROW; r <= lastRow; r++) {
    const slotText = String(sheet.getRange(r, PRA_CONFIG.COL_MASA_SLOT).getDisplayValue()).toLowerCase();
    const objCell = sheet.getRange(r, PRA_CONFIG.COL_OBJEKTIF);
    const aktCell = sheet.getRange(r, PRA_CONFIG.COL_AKTIVITI);

    if (String(aktCell.getValue()).trim() !== "") continue;

    if (slotText.indexOf("perbualan awal") > -1) {
      sheet.getRange(r, PRA_CONFIG.COL_BIDANG).setValue("Rutin Harian (Perbualan Awal / Rehat / Penutup)");
      objCell.setValue("Murid dapat berinteraksi secara sopan, menyatakan perasaan, tarikh, cuaca serta bersedia mengikuti aktiviti harian.");
      aktCell.setValue("1. Ucapan selamat, bacaan doa, nyanyian lagu Negaraku & lagu negeri.\n2. Semakan kehadiran, kalendar, cuaca dan perbualan ringkas mengikut tema mingguan.\n3. Senaman ringan / regangan pagi.");
      dikemaskini++;
    } else if (slotText.indexOf("rehat") > -1) {
      sheet.getRange(r, PRA_CONFIG.COL_BIDANG).setValue("Rutin Harian (Perbualan Awal / Rehat / Penutup)");
      objCell.setValue("Murid dapat mengamalkan adab makan, kebersihan diri dan pengurusan diri dengan tertib.");
      aktCell.setValue("1. Beratur dan mencuci tangan dengan sabun.\n2. Membaca doa sebelum makan dan makan dengan tertib.\n3. Mengemas peralatan makan, menggosok gigi dan membaca doa selepas makan.");
      dikemaskini++;
    } else if (slotText.indexOf("penutup") > -1) {
      sheet.getRange(r, PRA_CONFIG.COL_BIDANG).setValue("Rutin Harian (Perbualan Awal / Rehat / Penutup)");
      objCell.setValue("Murid dapat menceritakan semula pengalaman pembelajaran hari ini dan mengamalkan nilai murni sebelum pulang.");
      aktCell.setValue("1. Mengemas ruang belajar dan alatan permainan.\n2. Refleksi bersama guru tentang aktiviti yang telah dijalankan.\n3. Pesanan keselamatan, bacaan doa pulang dan bersalaman.");
      dikemaskini++;
    }
  }

  return `Selesai! ${dikemaskini} slot rutin prasekolah telah diisi secara automatik.`;
}

/**
 * 5. PADAM KANDUNGAN SLOT TERPILIH
 */
function padamRPHTerpilih(selectedIds, jenis) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  let count = 0;

  selectedIds.forEach(id => {
    const rowNum = parseInt(id.split("|")[1], 10);
    if (!rowNum) return;

    if (jenis === "semua") {
      sheet.getRange(rowNum, PRA_CONFIG.COL_BIDANG, 1, 5).clearContent();
    } else if (jenis === "sksp") {
      sheet.getRange(rowNum, PRA_CONFIG.COL_BIDANG, 1, 2).clearContent();
    } else if (jenis === "obj_akt") {
      sheet.getRange(rowNum, PRA_CONFIG.COL_OBJEKTIF, 1, 2).clearContent();
    } else if (jenis === "akt") {
      sheet.getRange(rowNum, PRA_CONFIG.COL_AKTIVITI).clearContent();
    }
    count++;
  });

  return `Berjaya memadam bahagian terpilih bagi ${count} slot RPH Prasekolah.`;
}

/**
 * 6. PAPAR & SEMBUNYI SLOT KOSONG
 */
function autoKesanDanHideHarian() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastRow = sheet.getLastRow();
  let hiddenCount = 0;

  for (let r = PRA_CONFIG.START_ROW; r <= lastRow; r++) {
    const slotVal = String(sheet.getRange(r, PRA_CONFIG.COL_MASA_SLOT).getValue()).trim();
    const bidangVal = String(sheet.getRange(r, PRA_CONFIG.COL_BIDANG).getValue()).trim();
    const aktVal = String(sheet.getRange(r, PRA_CONFIG.COL_AKTIVITI).getValue()).trim();

    if (slotVal && !bidangVal && !aktVal) {
      sheet.hideRows(r);
      hiddenCount++;
    }
  }
  return `✅ ${hiddenCount} baris slot kosong telah disembunyikan.`;
}

function paparSemua7Hari() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow >= PRA_CONFIG.START_ROW) {
    sheet.showRows(PRA_CONFIG.START_ROW, lastRow - PRA_CONFIG.START_ROW + 1);
  }
  return "✅ Semua slot harian prasekolah telah dipaparkan semula.";
}

/**
 * 7. BAIKI DROPDOWN KP2026 & JANA HARI KUMPULAN A / B
 */
function AutoBaikiAllRPH_Fixed() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow < PRA_CONFIG.START_ROW) return "Tiada baris RPH.";

  const ruleBidang = SpreadsheetApp.newDataValidation()
    .requireValueInList(BIDANG_KP2026, true)
    .setAllowInvalid(true)
    .build();

  const rangeBidang = sheet.getRange(PRA_CONFIG.START_ROW, PRA_CONFIG.COL_BIDANG, lastRow - PRA_CONFIG.START_ROW + 1, 1);
  rangeBidang.setDataValidation(ruleBidang);

  const fullRange = sheet.getRange(PRA_CONFIG.START_ROW, 1, lastRow - PRA_CONFIG.START_ROW + 1, 7);
  fullRange.setBorder(true, true, true, true, true, true, "#cbd5e1", SpreadsheetApp.BorderStyle.SOLID)
           .setWrap(true)
           .setVerticalAlignment("top");

  return "✅ Dropdown 6 Bidang Pembelajaran KP2026 dan sempadan jadual telah dibaiki!";
}

function generateKumpA() {
  return kemaskiniHariMingguan(["AHAD", "ISNIN", "SELASA", "RABU", "KHAMIS"]);
}

function generateKumpB() {
  return kemaskiniHariMingguan(["ISNIN", "SELASA", "RABU", "KHAMIS", "JUMAAT"]);
}

function kemaskiniHariMingguan(senaraiHari) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastRow = sheet.getLastRow();
  let hariIdx = -1;

  for (let r = PRA_CONFIG.START_ROW; r <= lastRow; r++) {
    const valHari = String(sheet.getRange(r, PRA_CONFIG.COL_HARI).getValue()).trim();
    if (valHari) {
      hariIdx++;
      if (hariIdx < senaraiHari.length) {
        const barisTarikh = valHari.split("\n")[1] ? "\n" + valHari.split("\n")[1] : "";
        sheet.getRange(r, PRA_CONFIG.COL_HARI).setValue(senaraiHari[hariIdx] + barisTarikh);
      }
    }
  }
  return `✅ Susunan hari dikemas kini kepada ${senaraiHari[0]} – ${senaraiHari[senaraiHari.length - 1]}.`;
}

/**
 * 8. EKSPORT PDF SLOT TERPILIH
 */
function janaCetakanPDF(selectedIds) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const lastRow = sheet.getLastRow();
  const selectedRows = new Set(selectedIds.map(id => parseInt(id.split("|")[1], 10)));

  // Simpan status asal baris
  const hiddenStates = [];
  for (let r = PRA_CONFIG.START_ROW; r <= lastRow; r++) {
    hiddenStates.push({ row: r, hidden: sheet.isRowHiddenByUser(r) });
    if (!selectedRows.has(r)) {
      sheet.hideRows(r);
    } else {
      sheet.showRows(r);
    }
  }

  SpreadsheetApp.flush();

  const url = ss.getUrl().replace(/edit$/, "") +
    "export?exportFormat=pdf&format=pdf&size=A4&portrait=false&fitw=true" +
    "&sheetnames=false&printtitle=false&pagenumbers=true&gridlines=true" +
    "&gid=" + sheet.getSheetId();

  const token = ScriptApp.getOAuthToken();
  const response = UrlFetchApp.fetch(url, { headers: { Authorization: "Bearer " + token } });
  const namaFail = `eRPH_Prasekolah_${sheet.getName()}_${Utilities.formatDate(new Date(), "Asia/Kuala_Lumpur", "yyyyMMdd_HHmm")}.pdf`;
  const file = DriveApp.createFile(response.getBlob().setName(namaFail));

  // Pulihkan semula paparan baris asal
  hiddenStates.forEach(st => {
    if (st.hidden) sheet.hideRows(st.row);
    else sheet.showRows(st.row);
  });

  return file.getUrl();
}

/**
 * 9. MODUL GOOGLE CLASSROOM PRASEKOLAH (SENARAI KELAS, TOPIK & JANA SETAHUN)
 */
function getTeacherCourses() {
  const response = Classroom.Courses.list({
    teacherId: "me",
    courseStates: ["ACTIVE"]
  });
  return (response.courses || []).map(c => ({ id: c.id, name: c.name }));
}

function getClassroomTopics(courseId) {
  const response = Classroom.Courses.Topics.list(courseId);
  return (response.topic || []).map(t => ({ id: t.topicId, name: t.name }));
}

function janaAssignmentSetahun(courseId, topicOption, newTopicName) {
  let topicId = topicOption;

  if (topicOption === "NEW") {
    const createdTopic = Classroom.Courses.Topics.create({ name: newTopicName }, courseId);
    topicId = createdTopic.topicId;
  }

  // Jana 42 minggu penghantaran e-RPH Prasekolah berjadual (bermula Isnin hadapan)
  const tarikhMula = getIsninBerikutnya(new Date());
  let berjaya = 0;

  for (let minggu = 1; minggu <= 42; minggu++) {
    const tarikhMinggu = new Date(tarikhMula.getTime() + (minggu - 1) * 7 * 24 * 60 * 60 * 1000);
    const labelTarikh = Utilities.formatDate(tarikhMinggu, "Asia/Kuala_Lumpur", "dd/MM/yyyy");
    const scheduledIso = new Date(tarikhMinggu.getTime() - 24 * 60 * 60 * 1000).toISOString();

    const courseWork = {
      title: `e-RPH Prasekolah Minggu ${minggu} (${labelTarikh})`,
      description: `Sila muat naik fail PDF / pautan e-RPH Prasekolah (KP2026) bagi Minggu ${minggu} untuk semakan pentadbir.`,
      workType: "ASSIGNMENT",
      state: "DRAFT",
      scheduledTime: scheduledIso,
      topicId: topicId
    };

    try {
      Classroom.Courses.CourseWork.create(courseWork, courseId);
      berjaya++;
    } catch (e) {
      // Jika tarikh jadual telah lepas, cipta sebagai DRAFT biasa
      delete courseWork.scheduledTime;
      Classroom.Courses.CourseWork.create(courseWork, courseId);
      berjaya++;
    }
  }

  return `✅ Berjaya menjana ${berjaya} tugasan e-RPH Prasekolah berjadual di Google Classroom!`;
}

/**
 * 10. PAUTAN INFO & PANDUAN
 */
function infoLink() { bukaUrlDialog(PRA_CONFIG.SITE_URL, "Portal e-RPH Prasekolah"); }
function PanduanCaraBina01() { bukaUrlDialog(PRA_CONFIG.VIDEO_PANDUAN_1, "Panduan KP2026"); }
function PanduanCaraBina02() { bukaUrlDialog(PRA_CONFIG.VIDEO_PANDUAN_2, "Panduan Sistem e-RPHKPM"); }

function bukaUrlDialog(url, tajuk) {
  const html = HtmlService.createHtmlOutput(`<script>window.open("${url}", "_blank");google.script.host.close();</script>`)
    .setWidth(200).setHeight(50);
  SpreadsheetApp.getUi().showModalDialog(html, tajuk);
}

function getNamaHariMelayu(dateObj) {
  const hariList = ["AHAD", "ISNIN", "SELASA", "RABU", "KHAMIS", "JUMAAT", "SABTU"];
  return hariList[dateObj.getDay()];
}

function getIsninBerikutnya(dateObj) {
  const d = new Date(dateObj);
  const day = d.getDay();
  const diff = (day === 0 ? 1 : 8 - day);
  d.setDate(d.getDate() + diff);
  d.setHours(8, 0, 0, 0);
  return d;
}
