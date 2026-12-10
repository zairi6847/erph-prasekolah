// ====================================================================
// e-RPH PRASEKOLAH KPM — PENJANA AI GEMINI (GITHUB MASTER v1.0.4 PRA)
// Semua paparan Sidebar & semakan versi ditarik terus daripada GitHub.
// Semua bacaan sel & koordinat mengikut aturan PRASEKOLAH (20 baris/slot).
// ====================================================================

var GITHUB_USER   = "zairi6847";               // Tukar jika guna akaun GitHub lain
var GITHUB_REPO   = "erph-prasekolah-master";  // Nama repositori GitHub anda
var GITHUB_BRANCH = "main";                    // Cabang utama (main)
var PRA_VERSION   = "v1.0.4";

var PRA_DAYS = ["AHAD", "ISNIN", "SELASA", "RABU", "KHAMIS", "JUMAAT", "SABTU"];
var PRA_SLOT_STARTS = [8, 28, 48, 68, 88, 108, 128, 148, 168, 188];
var PRA_ROWS_PER_SLOT = 20;

// ====================================================================
// 1. FUNGSI UTAMA MENU, PEMUAT GITHUB & SEGERAK SEMULA
// ====================================================================
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('⭐ eRPHKPM_PRA')
    .addItem('🚀 Buka Penjana AI e-RPH PRA', 'showDialogStrict')
    .addSeparator()
    .addItem('🔄 Segerak Paparan Terkini (GitHub)', 'segerakSemulaGitHub')
    .addToUi();
}

function getGithubRawUrl_(filename, bustCache) {
  var base = "https://raw.githubusercontent.com/" + GITHUB_USER + "/" + GITHUB_REPO + "/" + GITHUB_BRANCH + "/" + filename;
  return bustCache ? (base + "?t=" + Date.now()) : base;
}

function fetchGithubFile_(filename, bustCache) {
  var url = getGithubRawUrl_(filename, bustCache);
  var options = { muteHttpExceptions: true };

  // Sokongan automatik jika repositori GitHub ditetapkan sebagai Private:
  // Simpan Personal Access Token di Project Settings > Script Properties > GITHUB_TOKEN
  var token = PropertiesService.getScriptProperties().getProperty("GITHUB_TOKEN");
  if (token && token.trim() !== "") {
    options.headers = { "Authorization": "token " + token.trim() };
  }

  var resp = UrlFetchApp.fetch(url, options);
  if (resp.getResponseCode() !== 200) {
    throw new Error("Gagal memuat turun " + filename + " dari GitHub (Kod " + resp.getResponseCode() + "). Pastikan repo Public atau GITHUB_TOKEN ditetapkan.");
  }
  return resp.getContentText();
}

function showDialogStrict() {
  var cache = CacheService.getScriptCache();
  var htmlContent = cache.get("PRA_SIDEBAR_HTML");

  if (!htmlContent) {
    try {
      htmlContent = fetchGithubFile_("sidebar.html", false);
      // Simpan dalam cache 6 jam (21600 saat) supaya pembukaan seterusnya sangat laju
      if (htmlContent && htmlContent.length < 95000) {
        cache.put("PRA_SIDEBAR_HTML", htmlContent, 21600);
      }
    } catch (err) {
      // Sandaran jika tiada sambungan GitHub atau fail tempatan wujud
      try {
        var fallbackHtml = HtmlService.createHtmlOutputFromFile('dialogPromptStrict')
          .setTitle('Penjana AI e-RPH PRA')
          .setWidth(320);
        SpreadsheetApp.getUi().showSidebar(fallbackHtml);
        return;
      } catch (e2) {
        SpreadsheetApp.getUi().alert("❌ Ralat Muatan GitHub:\n" + err.message);
        return;
      }
    }
  }

  var output = HtmlService.createHtmlOutput(htmlContent)
    .setTitle('Penjana AI e-RPH PRA')
    .setWidth(320);
  SpreadsheetApp.getUi().showSidebar(output);
}

function segerakSemulaGitHub() {
  var cache = CacheService.getScriptCache();
  cache.remove("PRA_SIDEBAR_HTML");
  cache.remove("PRA_VERSION_JSON");

  var freshHtml = fetchGithubFile_("sidebar.html", true);
  if (freshHtml && freshHtml.length < 95000) {
    cache.put("PRA_SIDEBAR_HTML", freshHtml, 21600);
  }
  var verInfo = semakVersiSistem(true);

  var output = HtmlService.createHtmlOutput(freshHtml)
    .setTitle('Penjana AI e-RPH PRA')
    .setWidth(320);
  SpreadsheetApp.getUi().showSidebar(output);
  return "✅ Segerak GitHub berjaya! Versi Master: " + verInfo.masterVersion;
}

function semakVersiSistem(forceRefresh) {
  var cache = CacheService.getScriptCache();
  var cached = !forceRefresh ? cache.get("PRA_VERSION_JSON") : null;
  var meta = null;

  if (cached) {
    try { meta = JSON.parse(cached); } catch (e) {}
  }

  if (!meta) {
    try {
      var raw = fetchGithubFile_("version.json", true);
      meta = JSON.parse(raw);
      cache.put("PRA_VERSION_JSON", raw, 3600);
    } catch (e) {
      meta = { version: PRA_VERSION, notes: "Mod luar talian / ralat capaian GitHub." };
    }
  }

  var masterVer = (meta && meta.version) ? meta.version : PRA_VERSION;
  return {
    localVersion: PRA_VERSION,
    masterVersion: masterVer,
    isLatest: PRA_VERSION === masterVer,
    notes: (meta && meta.notes) ? meta.notes : "",
    portal: (meta && meta.portal_url) ? meta.portal_url : "https://bit.ly/siteerphkpm",
    video1: (meta && meta.video1_url) ? meta.video1_url : "https://youtu.be/DeYjEHWWnAg",
    video2: (meta && meta.video2_url) ? meta.video2_url : "https://youtu.be/u51ixWLp6Qg"
  };
}

function getPortalLinks() {
  var v = semakVersiSistem(false);
  return { portal: v.portal, video1: v.video1, video2: v.video2 };
}

// ====================================================================
// 2. IMBAS RPH PRASEKOLAH (SEMAK B12:I16 KESELURUHAN TAB 7 HARI)
// ====================================================================
function scanRPH() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var items = [];
  var semingguCount = 0;
  var activeSheetName = ss.getActiveSheet().getName().toUpperCase();
  var hariIniCount = 0;

  PRA_DAYS.forEach(function(hari) {
    var sheet = ss.getSheetByName(hari);
    if (!sheet) return;

    var maxR = sheet.getMaxRows();
    for (var i = 0; i < 10; i++) {
      var startRow = 8 + (i * 20);
      var rowSKSP = 12 + (i * 20);
      if (maxR < rowSKSP + 4) continue;

      var rangeSKSP = sheet.getRange(rowSKSP, 2, 5, 8).getValues(); // B12:I16 (PRA)
      var adaIsi = rangeSKSP.some(function(row) {
        return row.some(function(sel) {
          return sel !== null && sel !== undefined && sel.toString().trim() !== "";
        });
      });

      if (adaIsi) {
        var subjekB9 = sheet.getRange(startRow + 1, 2).getValue().toString().trim();
        var subjekB10 = sheet.getRange(startRow + 2, 2).getValue().toString().trim();
        var tajukC10 = sheet.getRange(startRow + 2, 3).getValue().toString().trim();
        var labelTunjang = subjekB9 || subjekB10 || tajukC10 || "TIDAK DINAMAKAN";
        var objVal = sheet.getRange(18 + (i * 20), 2).getValue().toString().trim();

        items.push({
          id: hari + "|" + (i + 1),
          hari: hari,
          slot: i + 1,
          label: "RPH " + (i + 1) + " : " + labelTunjang.toUpperCase(),
          subjek: labelTunjang,
          hasObj: objVal !== "",
          checked: false
        });

        semingguCount++;
        if (hari === activeSheetName) hariIniCount++;
      }
    }
  });

  return {
    items: items,
    hariIniCount: hariIniCount,
    semingguCount: semingguCount,
    activeSheet: activeSheetName,
    version: PRA_VERSION
  };
}

// ====================================================================
// 3. JANA ARAHAN GEMINI (IKUT PILIHAN RPH & ATURAN PRASEKOLAH SAHAJA)
// ====================================================================
function generatePromptsStrict(bilObjektif, notaTambahan, selectedIds) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var prompts = [];
  var teksNota = (notaTambahan && notaTambahan.trim() !== "") ? notaTambahan.trim() : "Tiada";
  var jumlahObj = parseInt(bilObjektif, 10) || 1;

  var filterMap = null;
  if (Array.isArray(selectedIds) && selectedIds.length > 0) {
    filterMap = {};
    selectedIds.forEach(function(id) { filterMap[id] = true; });
  }

  var globalInstruction =
    "BERTINDAK SEBAGAI GURU PAKAR PRASEKOLAH KPM. Sila jana kandungan RPH untuk murid berumur 4 hingga 6 tahun berdasarkan Kurikulum Standard Prasekolah Kebangsaan (KSPK). Fokuskan kepada pendekatan Belajar Melalui Bermain, hands-on, dan bersesuaian dengan tahap perkembangan kanak-kanak.\n" +
    "PENTING: DILARANG menggunakan simbol bold (**). Rapatkan perenggan.\n" +
    "Kekalkan format tag '=== DATA UNTUK HARI: [HARI] ===' diikuti '=== RPH [NO] ===' pada setiap permulaan RPH.\n\n";

  PRA_DAYS.forEach(function(namaHari) {
    var sheet = ss.getSheetByName(namaHari);
    if (!sheet) return;

    var maxR = sheet.getMaxRows();
    for (var i = 0; i < 10; i++) {
      var rphLabel = i + 1;
      var slotKey = namaHari + "|" + rphLabel;
      if (filterMap && !filterMap[slotKey]) continue;

      var startRow = 8 + (i * 20);
      var rowSKSP = 12 + (i * 20);
      if (maxR < rowSKSP + 4) continue;

      var rangeSKSP = sheet.getRange(rowSKSP, 2, 5, 8).getValues();
      var adaIsi = rangeSKSP.some(function(row) {
        return row.some(function(sel) {
          return sel !== null && sel !== undefined && sel.toString().trim() !== "";
        });
      });

      if (adaIsi) {
        var tema = sheet.getRange(6, 8).getValue() || "-";             // H6
        var tajuk = sheet.getRange(startRow + 2, 3).getValue() || "-"; // C10, C30...
        var sk = sheet.getRange(startRow + 3, 3).getValue() || "-";    // C11, C31...
        var sp = sheet.getRange(startRow + 5, 3).getValue() || "-";    // C13, C33...

        var teksGabung = tema + " " + tajuk + " " + sk + " " + sp;
        var bahasaIsi = "Bahasa Melayu";
        var arahanStrict = "STRICT: Gunakan Bahasa Melayu standard sepenuhnya.\n";
        var langkahLabel = "Langkah";

        if (/(english|cefr|language awareness|main skill|complementary skill|word of|world of)/i.test(teksGabung)) {
          bahasaIsi = "English Language";
          arahanStrict = "STRICT: Generate all descriptions under headings in natural Preschool English.\n";
          langkahLabel = "Step";
        } else if (/[\u0600-\u06FF]/.test(teksGabung)) {
          bahasaIsi = "Bahasa Arab / Tulisan Jawi";
          arahanStrict = "STRICT: Gunakan Tulisan Jawi/Bahasa Arab sepenuhnya.\n";
          langkahLabel = "Langkah";
        }

        prompts.push(
"=== DATA UNTUK HARI: " + namaHari + " ===\n" +
"=== RPH " + rphLabel + " ===\n" +
"TUNJANG/TEMA: " + tema + " " + tajuk + "\n" +
"SK: " + sk + "\n" +
"SP: " + sp + "\n" +
"BAHASA ISI: " + bahasaIsi + "\n" +
"NOTA: " + teksNota + "\n\n" +
"ARAHAN PENTING:\n" +
"- AMARAN: Jika mesej terpotong, tekan butang \"Continue generating\". JANGAN hilangkan struktur \"=== DATA UNTUK HARI: [HARI] ===\" pada RPH seterusnya.\n" +
"- Output mesti bermula dengan === DATA UNTUK HARI: " + namaHari + " === diikuti === RPH " + rphLabel + " ===.\n" +
"- Ikut format ini 100% tanpa ubah susunan.\n" +
"- PENTING: Heading/Tajuk Utama seperti (OBJEKTIF, SET INDUKSI, LANGKAH, PENUTUP) MESTI dikekalkan ejaannya dalam RUMI/Bahasa Melayu sepenuhnya. JANGAN terjemah heading ini walau apa pun bahasa isi.\n" +
"- HANYA huraian isi di bawah heading sahaja yang wajib dijana dalam " + bahasaIsi + ".\n" +
arahanStrict + "\n" +
"FORMAT WAJIB:\n" +
"OBJEKTIF:\n" +
"• [Tulis " + jumlahObj + " objektif pembelajaran yang sesuai dengan tahap kanak-kanak 4-6 tahun]\n\n" +
"SET INDUKSI:\n" +
"• [Tulis aktiviti menarik minat murid bersesuaian umur 4-6 tahun seperti nyanyian, puppet, atau soal jawab interaktif]\n\n" +
"LANGKAH:\n" +
"• " + langkahLabel + " 1: [Aktiviti rangsangan / penerangan mudah berpusatkan murid]\n" +
"• " + langkahLabel + " 2: [Aktiviti penerokaan / bermain sambil belajar / tugasan kumpulan hands-on]\n" +
"• " + langkahLabel + " 3: [Pengukuhan kemahiran asas fizikal, kognitif, atau sosioemosi]\n\n" +
"PENUTUP:\n" +
"• [Tulis aktiviti rumusan mudah, peneguhan positif/pujian, atau imbas kembali bersama kanak-kanak]"
        );
      }
    }
  });

  if (prompts.length === 0) {
    throw new Error("Tiada RPH dipilih atau tiada pengisian SK/SP dijumpai (julat PRA B12:I16).");
  }

  return {
    prompt: globalInstruction + prompts.join("\n\n---\n\n"),
    count: prompts.length
  };
}

// ====================================================================
// 4. IMPORT HASIL GEMINI KE TAB HARIAN PRASEKOLAH
// ====================================================================
function importRPHStrict(content) {
  if (!content || typeof content !== "string" || content.trim() === "") {
    throw new Error("Tiada jawapan Gemini ditampal untuk diimport.");
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  content = content.replace(/```[a-z]*/gi, "").replace(/```/g, "");
  content = content.replace(/\*\*/g, "").replace(/__/g, "");
  content = content.replace(/^#+\s*/gm, "");
  content = content.replace(/^.{0,10}RPH\s*(\d+).{0,10}$/gmi, "=== RPH $1 ===");

  var rawBlocks = content.split(/===\s*RPH\s*(\d+)\s*===/i);
  var currentDay = "";
  var rphDitemui = 0;

  if (rawBlocks.length <= 1) {
    throw new Error("Gagal mengesan label 'RPH X'. Pastikan jawapan Gemini mengandungi '=== RPH 1 ===', dsb.");
  }

  for (var i = 1; i < rawBlocks.length; i += 2) {
    var rphNum = parseInt(rawBlocks[i], 10);
    var blockContent = rawBlocks[i + 1];
    var preamble = rawBlocks[i - 1];

    var dayMatch = preamble.match(/DATA UNTUK HARI:\s*([A-Z]+)/i);
    if (dayMatch) currentDay = dayMatch[1].toUpperCase().trim();
    if (!currentDay) currentDay = ss.getActiveSheet().getName().toUpperCase();

    var sheet = ss.getSheetByName(currentDay);
    if (!sheet) continue;

    var slotIndex = rphNum - 1;
    if (slotIndex < 0 || slotIndex > 9) continue;

    var rowObj = 18 + (slotIndex * 20);
    var rowAct = 22 + (slotIndex * 20);
    var objRange = sheet.getRange(rowObj, 2, 1, 10);
    var actRange = sheet.getRange(rowAct, 2);

    var parsed = parseRPHStrict(blockContent);
    rphDitemui++;

    if (blockContent.indexOf("KOSONGKAN SEMUA") > -1 || !parsed.obj) {
      objRange.clearContent();
      actRange.clearContent();
    } else {
      objRange.setValue(parsed.obj.replace(/\n\s*\n+/g, '\n').trim());
      var fullText =
        "SET INDUKSI:\n" + parsed.induksi.trim() +
        "\n\nLANGKAH:\n" + parsed.langkah.trim() +
        "\n\nPENUTUP:\n" + parsed.penutup.trim();
      actRange.setValue(fullText.replace(/\n\s*\n+/g, '\n').trim());
    }
  }

  if (rphDitemui === 0) throw new Error("Gagal mengesan data RPH yang sah untuk diimport.");
  SpreadsheetApp.flush();
  return "✅ Berjaya! " + rphDitemui + " slot RPH Prasekolah telah diimport.";
}

function parseRPHStrict(text) {
  var lines = text.split(/\r?\n/);
  var res = { obj: "", kj: "", induksi: "", langkah: "", penutup: "" };
  var currentSection = null;

  lines.forEach(function(l) {
    var line = l.trim();
    if (!line) return;
    if (line.indexOf("--") === 0 || line.indexOf("==") === 0 || line.indexOf("DATA UNTUK HARI:") > -1) return;

    var cleanLine = line.replace(/^[•●○◦o]\s*/, "").replace(/^[:\s\-*#]+/, "").trim();
    if (/^OBJEKTIF\s*:?$/i.test(cleanLine) || /^اوبجيكتيف$/.test(cleanLine) || /^هدف$/.test(cleanLine)) { currentSection = "obj"; return; }
    if (/^KRITERIA\s*:?$/i.test(cleanLine) || /^كريتيريا$/.test(cleanLine) || /^معايير$/.test(cleanLine)) { currentSection = "kj"; return; }
    if (/^SET\s*INDUKSI\s*:?$/i.test(cleanLine) || /^سيت اندوكسي$/.test(cleanLine) || /^المقدمة$/.test(cleanLine)) { currentSection = "induksi"; return; }
    if (/^(LANGKAH|STEP)\s*:?$/i.test(cleanLine) || /^لڠكه$/.test(cleanLine) || /^الخطوة$/.test(cleanLine)) { currentSection = "langkah"; return; }
    if (/^PENUTUP\s*:?$/i.test(cleanLine) || /^ڤنوتوڤ$/.test(cleanLine) || /^الخاتمة$/.test(cleanLine)) { currentSection = "penutup"; return; }

    if (currentSection) {
      var formattedLine = line;
      if (!/^[•●○◦]\s*/.test(formattedLine)) formattedLine = "• " + formattedLine.replace(/^[-*]\s*/, "");
      res[currentSection] += (res[currentSection] ? "\n" : "") + formattedLine;
    }
  });
  return res;
}

// ====================================================================
// 5. ALATAN PRASEKOLAH (PADAM, KUMP A/B, PAPAR BARIS, JAJARAN, BAIK PULIH)
// ====================================================================
function padamRPHTerpilih(selectedIds, jenisPadam) {
  if (!selectedIds || selectedIds.length === 0) throw new Error("Sila tandakan sekurang-kurangnya satu RPH untuk dipadam.");
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var count = 0;

  selectedIds.forEach(function(idString) {
    var parts = idString.split("|");
    var sheet = ss.getSheetByName(parts[0]);
    var slotIdx = parseInt(parts[1], 10) - 1;
    if (!sheet || slotIdx < 0 || slotIdx > 9) return;

    var startRow = 10 + (slotIdx * 20);
    if (jenisPadam === "semua") {
      sheet.getRange(startRow, 2, 7, 10).clearContent();
      sheet.getRange(startRow + 8, 2, 9, 10).clearContent();
    } else if (jenisPadam === "sksp") {
      sheet.getRange(startRow, 2, 7, 10).clearContent();
    } else if (jenisPadam === "obj_akt") {
      sheet.getRange(startRow + 8, 2, 9, 10).clearContent();
    } else if (jenisPadam === "akt") {
      sheet.getRange(startRow + 12, 2, 5, 10).clearContent();
    }
    count++;
  });

  SpreadsheetApp.flush();
  return "✅ Berjaya memadam " + count + " slot RPH Prasekolah terpilih.";
}

function autoKesanDanHideHarian() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  PRA_DAYS.forEach(function(dayName) {
    var sheet = ss.getSheetByName(dayName);
    if (!sheet) return;
    var maxR = sheet.getMaxRows();
    if (maxR >= 8) sheet.showRows(8, maxR - 7);

    var dataI = sheet.getRange("I1:I5").getValues();
    var dataK = sheet.getRange("K1:K5").getValues();
    var subjects = [].concat.apply([], dataI).concat([].concat.apply([], dataK));

    subjects.forEach(function(sub, idx) {
      var subName = sub.toString().trim().toUpperCase();
      if (subName === "" || subName === "TIADA" || subName === "-" || subName === "0") {
        var startR = PRA_SLOT_STARTS[idx];
        if (maxR >= startR) sheet.hideRows(startR, Math.min(PRA_ROWS_PER_SLOT, maxR - startR + 1));
      }
    });
    if (maxR >= 208) sheet.hideRows(208, Math.min(2900, maxR - 207));
  });

  SpreadsheetApp.flush();
  try { ss.getActiveSheet().getRange("A6").activate(); } catch (e) {}
  return "✅ RPH Kosong Prasekolah telah disembunyikan.";
}

function paparSemua7Hari() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  PRA_DAYS.forEach(function(day) {
    var sheet = ss.getSheetByName(day);
    if (!sheet) return;
    var maxR = sheet.getMaxRows();
    if (maxR >= 8) sheet.showRows(8, Math.min(200, maxR - 7));
    if (maxR >= 208) sheet.hideRows(208, Math.min(2900, maxR - 207));
  });

  SpreadsheetApp.flush();
  try { ss.getActiveSheet().getRange("A6").activate(); } catch (e) {}
  return "✅ Semua 10 slot RPH Prasekolah dipaparkan.";
}

function setJajaranTulisanPra(arah, selectedIds) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var align = (arah === "kanan") ? "right" : "left";
  var count = 0;

  if (Array.isArray(selectedIds) && selectedIds.length > 0) {
    selectedIds.forEach(function(idString) {
      var parts = idString.split("|");
      var sheet = ss.getSheetByName(parts[0]);
      var slotIdx = parseInt(parts[1], 10) - 1;
      if (!sheet || slotIdx < 0 || slotIdx > 9) return;
      var startRow = 10 + (slotIdx * 20);
      sheet.getRange(startRow, 2, 7, 10).setHorizontalAlignment(align);
      sheet.getRange(startRow + 8, 2, 9, 10).setHorizontalAlignment(align);
      count++;
    });
    SpreadsheetApp.flush();
    return "✅ Jajaran " + (align === "right" ? "Kanan (Jawi/Arab)" : "Kiri (BM/BI)") + " ditetapkan untuk " + count + " slot terpilih.";
  }

  var active = ss.getActiveSheet();
  if (PRA_DAYS.indexOf(active.getName().toUpperCase()) === -1) {
    throw new Error("Sila buka tab hari (AHAD–SABTU) atau tandakan RPH di atas dahulu.");
  }
  for (var i = 0; i < 10; i++) {
    var sr = 10 + (i * 20);
    active.getRange(sr, 2, 7, 10).setHorizontalAlignment(align);
    active.getRange(sr + 8, 2, 9, 10).setHorizontalAlignment(align);
  }
  SpreadsheetApp.flush();
  return "✅ Jajaran " + (align === "right" ? "Kanan (Jawi/Arab)" : "Kiri (BM/BI)") + " ditetapkan untuk tab " + active.getName() + ".";
}

function generateKumpA() {
  var menu = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("MENU");
  if (!menu) throw new Error("Tab MENU tidak dijumpai.");
  var tarikh = menu.getRange("H5").getValue();
  if (!(tarikh instanceof Date) || tarikh.getDay() !== 0) throw new Error("Mesti pilih tarikh hari AHAD di sel MENU!H5 dahulu.");
  renameHari(["AHAD", "ISNIN", "SELASA", "RABU", "KHAMIS"]);
  return "✅ Tab Kumpulan A (Ahad–Khamis) berjaya dijana.";
}

function generateKumpB() {
  var menu = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("MENU");
  if (!menu) throw new Error("Tab MENU tidak dijumpai.");
  var tarikh = menu.getRange("H5").getValue();
  if (!(tarikh instanceof Date) || tarikh.getDay() !== 1) throw new Error("Mesti pilih tarikh hari ISNIN di sel MENU!H5 dahulu.");
  renameHari(["ISNIN", "SELASA", "RABU", "KHAMIS", "JUMAAT"]);
  return "✅ Tab Kumpulan B (Isnin–Jumaat) berjaya dijana.";
}

function renameHari(targetNames) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hariSheets = ss.getSheets().filter(function(s) {
    return ["AHAD", "ISNIN", "SELASA", "RABU", "KHAMIS", "JUMAAT"].indexOf(s.getName().toUpperCase()) > -1;
  });
  hariSheets.forEach(function(s) { s.setName("TEMP_" + s.getName()); });
  ss.getSheets().filter(function(s) { return s.getName().indexOf("TEMP_") === 0; }).forEach(function(s, i) {
    if (i < targetNames.length) s.setName(targetNames[i]);
  });
}

function urusBaris(bil) {
  var ss = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var n = parseInt(bil, 10);
  ss.showRows(7, 201);
  if (n === 0) ss.hideRows(7, 201);
  else {
    var startH = 7 + (n * 20) + 1;
    if ((207 - startH + 1) > 0) ss.hideRows(startH, 207 - startH + 1);
  }
  try { ss.getRange('E7').activate(); } catch (e) {}
  return "✅ Paparan ditetapkan kepada " + n + " slot RPH pada tab " + ss.getName() + ".";
}

function AutoBaikiAllRPH_Fixed() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getActiveSheet();
  if (PRA_DAYS.indexOf(sheet.getName().toUpperCase()) === -1) {
    throw new Error("Sila buka mana-mana tab hari (AHAD–SABTU) sebelum membaik pulih dropdown PRA.");
  }
  var RPHConfig = [
    { startRow: 10,  sourceCols: ["O","P","Q","R","S","T","U","V","W","X","Y","Z"] },
    { startRow: 30,  sourceCols: ["AA","AB","AC","AD","AE","AF","AG","AH","AI","AJ","AK","AL"] },
    { startRow: 50,  sourceCols: ["AM","AN","AO","AP","AQ","AR","AS","AT","AU","AV","AW","AX"] },
    { startRow: 70,  sourceCols: ["AY","AZ","BA","BB","BC","BD","BE","BF","BG","BH","BI","BJ"] },
    { startRow: 90,  sourceCols: ["BK","BL","BM","BN","BO","BP","BQ","BR","BS","BT","BU","BV"] },
    { startRow: 110, sourceCols: ["BW","BX","BY","BZ","CA","CB","CC","CD","CE","CF","CG","CH"] },
    { startRow: 130, sourceCols: ["CI","CJ","CK","CL","CM","CN","CO","CP","CQ","CR","CS","CT"] },
    { startRow: 150, sourceCols: ["CU","CV","CW","CX","CY","CZ","DA","DB","DC","DD","DE","DF"] },
    { startRow: 170, sourceCols: ["DG","DH","DI","DJ","DK","DL","DM","DN","DO","DP","DQ","DR"] },
    { startRow: 190, sourceCols: ["DS","DT","DU","DV","DW","DX","DY","DZ","EA","EB","EC","ED"] }
  ];
  var targetCols = ["B", "E", "I"];
  RPHConfig.forEach(function(rph) {
    for (var r = 0; r < 7; r++) {
      targetCols.forEach(function(col, i) {
        var sourceIndex = (r === 3) ? (6 + i) : ((r >= 4 && r <= 6) ? (9 + i) : ((r * 3) + i));
        var sourceCol = rph.sourceCols[sourceIndex];
        if (sourceCol) {
          var rule = SpreadsheetApp.newDataValidation().requireValueInRange(sheet.getRange(sourceCol + "7:" + sourceCol), true).setAllowInvalid(true).build();
          sheet.getRange(col + (rph.startRow + r)).setDataValidation(rule);
        }
      });
    }
  });
  SpreadsheetApp.flush();
  return "✅ Semua Dropdown Tapak RPH Prasekolah (" + sheet.getName() + ") berjaya diperbaiki.";
}

// ====================================================================
// 6. HANTAR e-RPH, SALINAN MINGGU BAHARU & ANALISA CLASSROOM
// ====================================================================
function binaSalinanMingguBaharu(namaBaharu, kosongkanIsi) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var fileAsal = DriveApp.getFileById(ss.getId());
  var namaCadangan = (namaBaharu && namaBaharu.trim() !== "") ? namaBaharu.trim() : autoNamaMingguSeterusnya_(ss.getName());
  var parents = fileAsal.getParents();
  var copyFile = parents.hasNext() ? fileAsal.makeCopy(namaCadangan, parents.next()) : fileAsal.makeCopy(namaCadangan);

  if (kosongkanIsi !== false) {
    var newSS = SpreadsheetApp.openById(copyFile.getId());
    PRA_DAYS.forEach(function(day) {
      var sh = newSS.getSheetByName(day);
      if (!sh) return;
      for (var i = 0; i < 10; i++) {
        var sr = 10 + (i * 20);
        sh.getRange(sr, 2, 7, 10).clearContent();
        sh.getRange(sr + 8, 2, 9, 10).clearContent();
      }
    });
  }
  return { name: copyFile.getName(), url: copyFile.getUrl() };
}

function autoNamaMingguSeterusnya_(namaAsal) {
  var m = namaAsal.match(/(M|MINGGU\s*)(\d+)/i);
  if (m) return namaAsal.replace(m[0], m[1] + (parseInt(m[2], 10) + 1));
  return namaAsal + " - Minggu Baharu";
}

function getAnalisaPenghantaran() {
  var props = PropertiesService.getUserProperties();
  var savedCourseId = props.getProperty("PRA_CR_COURSE_ID") || "";
  var savedTopicName = props.getProperty("PRA_CR_TOPIC_NAME") || "Penghantaran e-RPH Prasekolah";

  if (typeof Classroom !== "undefined" && savedCourseId) {
    try {
      var course = Classroom.Courses.get(savedCourseId);
      var cwResp = Classroom.Courses.CourseWork.list(savedCourseId, { pageSize: 100 });
      var works = (cwResp && cwResp.courseWork) ? cwResp.courseWork : [];
      var jumlah = 0, hantar = 0, belumList = [];

      works.forEach(function(w) {
        if (!/^M\d+|MINGGU/i.test(w.title || "")) return;
        jumlah++;
        var subResp = Classroom.Courses.CourseWork.StudentSubmissions.list(savedCourseId, w.id, { userId: "me" });
        var sub = (subResp && subResp.studentSubmissions && subResp.studentSubmissions[0]) ? subResp.studentSubmissions[0] : null;
        if (sub && (sub.state === "TURNED_IN" || sub.state === "RETURNED")) {
          hantar++;
        } else {
          var mCode = (w.title.match(/M\s*\d+/i) || [w.title.slice(0, 6)])[0].replace(/\s+/g, "").toUpperCase();
          belumList.push({ id: w.id, code: mCode, title: w.title, link: w.alternateLink || "" });
        }
      });

      var belum = jumlah - hantar;
      return {
        connected: true, courseName: course.name, topicName: savedTopicName,
        courseLink: course.alternateLink || "https://classroom.google.com",
        jumlah: jumlah, hantar: hantar, belum: belum,
        pct: jumlah > 0 ? Math.round((hantar / jumlah) * 100) : 0,
        belumList: belumList
      };
    } catch (e) {
      return { connected: false, error: e.message, courseLink: "https://classroom.google.com", jumlah: 0, hantar: 0, belum: 0, pct: 0, belumList: [] };
    }
  }

  return {
    connected: false, classroomAvailable: (typeof Classroom !== "undefined"),
    courseName: "Google Classroom belum dipautkan", topicName: savedTopicName,
    courseLink: "https://classroom.google.com", jumlah: 0, hantar: 0, belum: 0, pct: 0, belumList: []
  };
}

function getSenaraiKursusClassroom() {
  if (typeof Classroom === "undefined") throw new Error("Aktifkan 'Google Classroom API' di menu Services (+) Apps Script dahulu.");
  var resp = Classroom.Courses.list({ courseStates: ["ACTIVE"], pageSize: 50 });
  return (resp && resp.courses ? resp.courses : []).map(function(c) {
    return { id: c.id, name: c.name, section: c.section || "", link: c.alternateLink || "" };
  });
}

function simpanTetapanClassroom(courseId, topicName) {
  var props = PropertiesService.getUserProperties();
  props.setProperty("PRA_CR_COURSE_ID", String(courseId || "").trim());
  if (topicName) props.setProperty("PRA_CR_TOPIC_NAME", String(topicName).trim());
  return "✅ Tetapan Google Classroom disimpan.";
}

function hantarERPHKeClassroom(courseWorkId) {
  if (typeof Classroom === "undefined") throw new Error("Aktifkan 'Google Classroom API' di menu Services (+) Apps Script dahulu.");
  var courseId = PropertiesService.getUserProperties().getProperty("PRA_CR_COURSE_ID");
  if (!courseId) throw new Error("Sila pilih kelas di 'Admin Google Classroom' dahulu.");

  var cwId = courseWorkId;
  if (!cwId) {
    var analisa = getAnalisaPenghantaran();
    if (!analisa.belumList || analisa.belumList.length === 0) throw new Error("Semua tugasan minggu sudah dihantar atau tiada tugasan dijumpai.");
    cwId = analisa.belumList[0].id;
  }

  var ssId = SpreadsheetApp.getActiveSpreadsheet().getId();
  var subs = Classroom.Courses.CourseWork.StudentSubmissions.list(courseId, cwId, { userId: "me" });
  if (!subs || !subs.studentSubmissions || !subs.studentSubmissions.length) throw new Error("Tiada rekod tugasan ditemui untuk akaun anda.");
  var subId = subs.studentSubmissions[0].id;

  Classroom.Courses.CourseWork.StudentSubmissions.modifyAttachments({ addAttachments: [{ driveFile: { id: ssId } }] }, courseId, cwId, subId);
  Classroom.Courses.CourseWork.StudentSubmissions.turnIn({}, courseId, cwId, subId);
  return "✅ Fail e-RPH Prasekolah berjaya dihantar ke Google Classroom!";
}

// ====================================================================
// 7. CETAK PDF PRASEKOLAH
// ====================================================================
function janaCetakanPDF(selectedIds) {
  if (!selectedIds || selectedIds.length === 0) throw new Error("Sila tandakan RPH yang ingin dicetak terlebih dahulu.");
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tempFile = DriveApp.getFileById(ss.getId()).makeCopy("Temp_eRPH_PRA_Cetak");
  var tempSSId = tempFile.getId();
  var tempSS = SpreadsheetApp.openById(tempSSId);
  var selectedByDay = {};

  selectedIds.forEach(function(idString) {
    var parts = idString.split("|");
    var day = parts[0], slotIdx = parseInt(parts[1], 10) - 1;
    if (!selectedByDay[day]) selectedByDay[day] = [];
    selectedByDay[day].push(slotIdx);
  });

  var firstSheet = tempSS.getSheetByName(Object.keys(selectedByDay)[0]);
  if (firstSheet) firstSheet.activate();

  tempSS.getSheets().forEach(function(sheet) {
    var name = sheet.getName();
    if (PRA_DAYS.indexOf(name) > -1 && selectedByDay[name]) {
      var maxR = sheet.getMaxRows();
      sheet.getDataRange().clearNote();
      if (maxR >= 8) sheet.hideRows(8, maxR - 7);
      selectedByDay[name].forEach(function(slotIdx) {
        var startR = 8 + (slotIdx * 20);
        if (maxR >= startR) sheet.showRows(startR, Math.min(20, maxR - startR + 1));
      });
    } else {
      sheet.hideSheet();
    }
  });

  SpreadsheetApp.flush();
  Utilities.sleep(1800);

  var url = "https://docs.google.com/spreadsheets/d/" + tempSSId + "/export?exportFormat=pdf&format=pdf" +
            "&size=A4&portrait=true&fitw=true&top_margin=0.5&bottom_margin=0.5&left_margin=0.5&right_margin=0.5" +
            "&sheetnames=false&printtitle=false&pagenumbers=false&gridlines=false&fzr=false&printnotes=false";

  var response;
  try {
    response = UrlFetchApp.fetch(url, { headers: { 'Authorization': 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  } catch (error) {
    tempFile.setTrashed(true);
    throw new Error("Ralat penjanaan PDF: " + error.message);
  }
  if (response.getResponseCode() !== 200) {
    tempFile.setTrashed(true);
    throw new Error("Gagal memuat turun PDF dari pelayan Google.");
  }

  var pdfBlob = response.getBlob();
  pdfBlob.setName("Cetakan_eRPH_PRA_" + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "ddMMyyyy_HHmmss") + ".pdf");
  var failPDFBaru = DriveApp.createFile(pdfBlob);
  tempFile.setTrashed(true);
  return failPDFBaru.getUrl();
}
