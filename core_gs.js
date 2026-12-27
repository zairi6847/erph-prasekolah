// e-RPH PRA v1.0.10 | GitHub: zairi6847/erph-prasekolah
const VERSI_PRA='1.0.11';
const BARIS_IMBAS_PRA=[12,32,52,72,92,112,132,152,172,192];
function onOpen(){
  SpreadsheetApp.getUi().createMenu('⭐ e-RPH')
    .addItem('🚀 Buka e-RPH','showDialogStrict')
    .addItem('🔄 Semak Kemas Kini Versi','semakKemasKiniPRA')
    .addToUi();
}
function showDialogStrict(){
  const html=HtmlService.createHtmlOutputFromFile('dialogPromptStrict').setTitle('\u200B');
  SpreadsheetApp.getUi().showSidebar(html);
}
function semakKemasKiniPRA(){
  const v=versiPRA(true);
  SpreadsheetApp.getUi().alert('e-RPH PRA v'+v.localVersion+'\n'+v.message+(v.url?'\n'+v.url:''));
}
// Sumber pilihan: fail JSON di Drive atau pemuat MASTER khusus PRA sedia ada.
function versiPRA(manual){
  const result={ok:false,localVersion:VERSI_PRA,hasUpdate:false};
  try{
    const props=PropertiesService.getScriptProperties();
    const id=props.getProperty('PRA_RELEASE_FILE_ID');
    let r;
    if(id){
      const data=JSON.parse(DriveApp.getFileById(id).getBlob().getDataAsString());
      if(data.product!=='eRPH_PRA')throw Error('Sumber ini bukan keluaran PRA.');
      r={masterVersion:data.version,changelog:data.notes,masterDate:data.date};
      if(data.fileId)result.url=DriveApp.getFileById(data.fileId).getUrl();
    }else if(props.getProperty('PRA_USE_LOADER')==='true' && typeof semakVersiMaster==='function'){
      r=semakVersiMaster(Boolean(manual));
      if(!r||!r.ok)throw Error(r&&r.error||'Semakan MASTER gagal.');
      if(r.localVersion)result.localVersion=String(r.localVersion).replace(/^v/i,'');
      result.canInstall=typeof kemasKiniDariMaster==='function';
    }else{
      const sources=['https://erph-prasekolah.g-47392957.workers.dev/version.json','https://zairi6847.github.io/erph-prasekolah/version.json',
        'https://raw.githubusercontent.com/zairi6847/erph-prasekolah/main/version.json'];
      for(const url of sources){
        try{
          const response=UrlFetchApp.fetch(url,{muteHttpExceptions:true});
          if(response.getResponseCode()!==200)continue;
          const data=JSON.parse(response.getContentText());
          if(data.product!=='eRPH_PRA'||!data.version)continue;
          r={masterVersion:data.version,masterDate:data.date||data.updated_at,changelog:data.changelog||data.notes};
          result.url='https://github.com/zairi6847/erph-prasekolah';
          break;
        }catch(e){}
      }
      if(!r)return {...result,localOnly:true,message:'Versi GitHub PRA belum dapat disahkan.'};
    }
    const latest=String(r.masterVersion).replace(/^v/i,'');
    const parts=v=>{if(!/^\d+(\.\d+){0,3}$/.test(v))throw Error('Nombor versi tidak sah.');return v.split('.').map(Number);};
    const a=parts(latest),b=parts(result.localVersion);
    let diff=0;
    for(let i=0;i<4&&!diff;i++)diff=(a[i]||0)-(b[i]||0);
    return {...result,ok:true,hasUpdate:diff>0,masterVersion:latest,changelog:String(r.changelog||''),masterDate:String(r.masterDate||''),
      message:'MASTER PRA v'+latest+'. '+(diff>0?'Kemas kini tersedia.':diff<0?'Versi terpasang lebih baharu.':'Versi terpasang adalah terkini.')};
  }catch(e){return {...result,message:'Semakan gagal. '+e.message};}
}
function pasangVersiPRA(){
  const v=versiPRA(true);
  if(!v.ok||!v.hasUpdate||!v.canInstall)throw Error('Tiada kemas kini PRA yang boleh dipasang.');
  return kemasKiniDariMaster(false);
}
// e-RPH PRA | 10 slot, 20 baris setiap slot. Tetapan sumberIndukPRA_ dan PRA_TS25 di bawah.
function autoKesanDanHideHarian() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var days = ["AHAD", "ISNIN", "SELASA", "RABU", "KHAMIS", "JUMAAT", "SABTU"]; 
  
  var slotStartRows = [8, 28, 48, 68, 88, 108, 128, 148, 168, 188];
  var rowsPerSlot = 20;

  days.forEach(function(dayName) {
    var sheet = ss.getSheetByName(dayName);
    if (!sheet) return;

    var maxR = sheet.getMaxRows();

    if (maxR >= 8) {
      sheet.showRows(8, maxR - 7);
    }

    var dataI = sheet.getRange("I1:I5").getValues(); 
    var dataK = sheet.getRange("K1:K5").getValues();
    var subjects = [...dataI.flat(), ...dataK.flat()];

    subjects.forEach(function(sub, idx) {
      var subName = sub.toString().trim().toUpperCase();
      if (subName === "" || subName === "TIADA" || subName === "-" || subName === "0") {
        var startR = slotStartRows[idx];
        if (maxR >= startR) {
          var hideCount = Math.min(rowsPerSlot, maxR - startR + 1);
          sheet.hideRows(startR, hideCount);
        }
      }
    });

    if (maxR >= 208) {
      var numRowsToHide = Math.min(2900, maxR - 207);
      sheet.hideRows(208, numRowsToHide);
    }
  });

  SpreadsheetApp.flush();
  if(statusTS25()) kawalanTS25("sembunyi");
  try { ss.getActiveSheet().getRange("A6").activate(); } catch(e){}
  return "✅ RPH Kosong telah berjaya disembunyikan.";
}

/**
 * 2. FUNGSI PAPAR SEMUA RPH (PRASEKOLAH)
 */
function paparSemua7Hari() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var days = ["AHAD", "ISNIN", "SELASA", "RABU", "KHAMIS", "JUMAAT", "SABTU"];

  days.forEach(function(day) {
    var sheet = ss.getSheetByName(day);
    if (!sheet) return;

    var maxR = sheet.getMaxRows();

    if (maxR >= 8) {
      sheet.showRows(8, Math.min(200, maxR - 7));
    }

    if (maxR >= 208) {
      var numRowsToHide = Math.min(2900, maxR - 207);
      sheet.hideRows(208, numRowsToHide);
    }
  });

  SpreadsheetApp.flush();
  if(statusTS25()) kawalanTS25("sembunyi");
  try { ss.getActiveSheet().getRange("A6").activate(); } catch(e){}
  return "✅ Semua RPH dipaparkan.";
}


// ====================================================================
// 2. IMPORT HASIL AI KE SEMUA TAB HARIAN SECARA AUTOMATIK
// ====================================================================

function barisObjektifPRA_(text,bil,id){
  const n=Number(bil||0);
  if(![0,1,2,3].includes(n))throw Error('Pilih 1, 2 atau 3 objektif.');
  let lines=text.replace(/[•●○◦]/g,'\n').split(/\r?\n/).map(x=>x.trim()).filter(Boolean);
  if(lines.length===1 && n!==1 && /^1[.)]\s+/.test(lines[0])){
    lines=lines[0].split(/\s+(?=[23][.)]\s+)/);
  }
  if(n>1 && lines.length===1){
    const separated=lines[0].split(/\s*;\s*|[ \t]+(?=Murid (?:dapat|boleh)\b)/i);
    if(separated.length===n)lines=separated;
  }
  lines=lines.map(x=>x.replace(/^[1-3][.)]\s+/,'').trim()).filter(Boolean);
  if(lines.length>3)throw Error(id+' melebihi tiga objektif. Semak semula jawapan AI.');
  if(!lines.length || (n && lines.length!==n))
    throw Error(id+' memerlukan '+(n||1)+' baris objektif. Dikesan '+lines.length+'. Letakkan satu objektif pada setiap baris dan semak pilihan Obj. Tiada data diubah.');
  return lines.map(x=>'• '+x);
}

function semakBarisObjPRA_(sheet,first){
  const range=sheet.getRange(first,2,3,1);
  if(range.getMergedRanges().some(m=>m.getNumRows()>1 || m.getColumn()!==2))
    throw Error(sheet.getName()+' B'+first+' hingga B'+(first+2)+' mesti berasingan mengikut baris. Cantuman mendatar B:K dibenarkan.');
  if(range.getFormulas().flat().some(Boolean))throw Error('Formula dikesan pada ruang objektif '+sheet.getName()+' B'+first+' hingga B'+(first+2)+'. Semak templat dahulu.');
}
function tulisObjPRA_(sheet,first,lines){
  for(let i=0;i<3;i++){
    const row=first+i,cell=sheet.getRange(row,2);
    if(!lines[i]){cell.clearContent();continue;}
    cell.setValue(lines[i]);
    cell.setWrap(true);
  }
  rapatkanSlotPRA_(sheet,first);
}
// Tinggi asas satu baris. Benarkan Sheets melaras jika teks berbalut.
function rapatkanSlotPRA_(sheet,first){
  sheet.setRowHeights(first,3,22);
}
function rapatkanObjektifPRA(){
  const sheet=helaianPRA_();
  if(sheet.getMaxRows()<200)throw Error('Tab PRA perlu mempunyai sekurang-kurangnya 200 baris.');
  for(let i=0;i<10;i++)rapatkanSlotPRA_(sheet,18+20*i);
  return 'Baris objektif dirapatkan pada tab '+sheet.getName()+'.';
}
// Betulkan objektif berbulet versi lama pada tab harian aktif sahaja.
function asingObjLamaPRA(){
  const sheet=helaianPRA_(),ui=SpreadsheetApp.getUi();
  let count=0,skipped=0;
  for(let i=0;i<10;i++){
    const first=18+20*i;
    const [a,b,c]=sheet.getRange(first,2,3,1).getValues().flat();
    const lines=String(a).split(/\r?\n/).map(v=>v.trim()).filter(Boolean);
    if(lines.length<2)continue;
    if(lines.length>3||b!==''||c!==''||!lines.every(v=>/^[•●○◦]\s*\S/.test(v))){skipped++;continue;}
    try{semakBarisObjPRA_(sheet,first);}catch(e){skipped++;continue;}
    tulisObjPRA_(sheet,first,lines);
    count++;
  }
  ui.alert(sheet.getName()+' — '+count+' slot diasingkan. '+skipped+' slot perlu disemak secara manual.');
}

function importRPHStrict(content,bilObjektif) {
  if (!content || typeof content !== "string") {
    throw new Error("Tiada kandungan untuk diimport.");
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  
  content = content.replace(/```[a-z]*/gi, "").replace(/```/g, "");
  content = content.replace(/\*\*/g, "").replace(/__/g, "");
  content = content.replace(/^#+\s*/gm, ""); 
  
  content = content.replace(/^\s*===\s*([A-Z]+)\s*\|\s*RPH\s*(\d+)\s*===\s*$/gmi,'=== DATA UNTUK HARI: $1 ===\n=== RPH $2 ===');
  const blocks = content.split(/^[ \t]*(?:=+ *)?(?:DATA UNTUK HARI:\s*([A-Z]+)|RPH\s*(\d+)) *(?:=+)?[ \t]*\r?$/gmi);
  let day=ss.getActiveSheet().getName();
  const plans=[], seen=new Set();
  for(let i=1;i<blocks.length;i+=3){
    if(blocks[i]) { day=blocks[i].toUpperCase(); continue; }
    const slot=Number(blocks[i+1]), id=day+'|'+slot;
    sahPRA_([id]);
    if(seen.has(id)) throw Error('RPH berulang untuk '+id);
    seen.add(id);
    const body=blocks[i+2].trim(), parsed=parseRPHStrict(body);
    const kosong=body==='KOSONGKAN SEMUA';
    if(!kosong && !(parsed.obj && parsed.induksi && parsed.langkah && parsed.penutup))
      throw Error('Jawapan tidak lengkap untuk '+id+'. Tiada data diubah.');
    if(!kosong)parsed.obj=barisObjektifPRA_(parsed.obj,bilObjektif,id);
    plans.push({sheet:ss.getSheetByName(day), offset:20*(slot-1), parsed, kosong});
  }
  if(!plans.length) throw Error('Label hari dan RPH tidak dijumpai.');
  plans.forEach(({sheet,offset})=>semakBarisObjPRA_(sheet,18+offset));
  plans.forEach(({sheet,offset,parsed,kosong})=>{
    const act=sheet.getRange(22+offset,2);
    tulisObjPRA_(sheet,18+offset,kosong?[]:parsed.obj);
    if(kosong){act.clearContent();return;}
    act.setValue('SET INDUKSI:\n'+parsed.induksi+'\nLANGKAH:\n'+parsed.langkah+'\nPENUTUP:\n'+parsed.penutup);
  });
  return plans.length+' slot RPH dikemas kini.';
}

function parseRPHStrict(text) {
  var lines = text.split(/\r?\n/);

  var res = {
    obj: "",
    induksi: "",
    langkah: "",
    penutup: ""
  };

  var currentSection = null;

  lines.forEach(function(l) {
    var line = l.trim();

    if (!line) return;

    if (
      line.startsWith("--") ||
      line.startsWith("==") ||
      line.includes("DATA UNTUK HARI:")
    ) return;

    // Bersihkan simbol bullet di hadapan ayat
    var cleanLine = line
      .replace(/^[•●○◦o]\s*/, "")
      .replace(/^[:\s\-*#]+/, "")
      .trim();

    // Kenal pasti TAJUK bahagian sahaja
    if (/^OBJEKTIF\s*:?$/i.test(cleanLine) ||
        /^اوبجيكتيف$/.test(cleanLine) ||
        /^هدف$/.test(cleanLine)) {
      currentSection = "obj";
      return;
    }

    // Abaikan bahagian tambahan daripada jawapan AI versi terdahulu.
    if (/^(?:\d+[.)]\s*)?(?:KR[IE]TERIA(?:\s+KEJAYAAN)?|SUCCESS CRITERIA|كريتيريا|معايير)\s*(?:[:：].*|$)/i.test(cleanLine)) {
      currentSection = null;
      return;
    }

    if (/^SET\s*INDUKSI\s*:?$/i.test(cleanLine) ||
        /^سيت اندوكسي$/.test(cleanLine) ||
        /^المقدمة$/.test(cleanLine)) {
      currentSection = "induksi";
      return;
    }

    // PENTING: Tajuk LANGKAH sahaja dikesan.
    // Langkah 1, Langkah 2 dan Langkah 3 tidak akan dibuang.
    if (/^(LANGKAH|STEP)\s*:?$/i.test(cleanLine) ||
        /^لڠكه$/.test(cleanLine) ||
        /^الخطوة$/.test(cleanLine)) {
      currentSection = "langkah";
      return;
    }

    if (/^PENUTUP\s*:?$/i.test(cleanLine) ||
        /^ڤنوتوڤ$/.test(cleanLine) ||
        /^الخاتمة$/.test(cleanLine)) {
      currentSection = "penutup";
      return;
    }

    // Simpan semua kandungan mengikut bahagian
    if (currentSection) {

      var formattedLine = line;

      if (!/^[•●○◦]\s*/.test(formattedLine)) {
        formattedLine = "• " + formattedLine.replace(/^[-*]\s*/, "");
      }

      res[currentSection] +=
        (res[currentSection] ? "\n" : "") + formattedLine;
    }
  });

  return res;
}


// ====================================================================
// 4. UTILITI & DROPDOWN (AUTO BAIKI & KAWALAN BARIS)
// ====================================================================

function AutoBaikiAllRPH_Fixed(){return dropdownPRA_(helaianPRA_());}
function dropdownPRA_(sheet) {
  const RPHConfig = [
    { startRow: 10,  sourceCols: ["O","P","Q","R","S","T","U","V","W","X","Y","Z"] },        
    { startRow: 30,  sourceCols: ["AA","AB","AC","AD","AE","AF","AG","AH","AI","AJ","AK","AL"] }, 
    { startRow: 50,  sourceCols: ["AM","AN","AO","AP","AQ","AR","AS","AT","AU","AV","AW","AX"] }, 
    { startRow: 70,  sourceCols: ["AY","AZ","BA","BB","BC","BD","BE","BF","BG","BH","BI","BJ"] }, 
    { startRow: 90,  sourceCols: ["BK","BL","BM","BN","BO","BP","BQ","BR","BS","BT","BU","BV"] }, 
    { startRow: 110, sourceCols: ["BW","BX","BY","BZ","CA","CB","CC","CD","CE","CF","CG","CH"] }, 
    { startRow: 130, sourceCols: ["CI","CJ","CK","CL","CM","CN","CO","CP","CQ","CR","CS","CT"] }, 
    { startRow: 150, sourceCols: ["CU","CV","CW","CX","CY","CZ","DA","DB","DC","DD","DE","DF"] }, 
    { startRow: 170, sourceCols: ["DG","DH","DI","DJ","DK","DL","DM","DN","DO","DP","DQ","DR"] }, 
    { startRow: 190, sourceCols: ["DS","DT","DU","DV","DW","DX","DY","DZ","EA","EB","EC","ED"] }, 
  ];
  const range=sheet.getRange('B10:I196'), rules=range.getDataValidations();
  RPHConfig.forEach(({startRow,sourceCols})=>{
    const src=sourceCols.map(col=>SpreadsheetApp.newDataValidation().requireValueInRange(sheet.getRange(col+'7:'+col),true).setAllowInvalid(true).build());
    [0,3,6,6,9,9,9].forEach((base,r)=>[0,3,7].forEach((c,i)=>rules[startRow-10+r][c]=src[base+i]));
  });
  range.setDataValidations(rules);
  return "Dropdown 10 slot dipulihkan pada tab "+sheet.getName();
}

function PadamRPH(){return padamERPHHariIni();}
function padamERPHHariIni() {
  const sheet = helaianPRA_();
  const ui = SpreadsheetApp.getUi();
  
  if (ui.alert("⚠️ Padam Content?", "Sahkan padam data RPH 1-10 hari ini?", ui.ButtonSet.YES_NO) == ui.Button.YES) {
    for (let i = 0; i < 10; i++) {
      let start = 10 + (i * 20);
      
      sheet.getRange(`B${start}:K${start + 6}`).clearContent();
      
      sheet.getRange(`B${start + 8}:K${start + 16}`).clearContent();
    }
    ui.alert("✅ Padam berjaya. Baris tajuk objektif (Baris 17) kekal ditayangkan.");
  }
}

function padamRPHTerpilih(selectedIds, jenisPadam) {
  sahPRA_(selectedIds);
  if (!selectedIds || selectedIds.length === 0) {
    throw new Error("Tiada RPH dipilih.");
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var count = 0;

  selectedIds.forEach(function(idString) {
    var parts = idString.split("|");
    var day = parts[0];
    var slotNo = parseInt(parts[1], 10);
    var slotIdx = slotNo - 1; 

    var sheet = ss.getSheetByName(day);
    if (!sheet) return;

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

  return "Berjaya memadam " + count + " slot RPH terpilih.";
}


function urusBaris(bil) {
  var ss = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  ss.showRows(7, 201); 
  if (bil === 0) { ss.hideRows(7, 201); } 
  else {
    var startH = 7 + (bil * 20) + 1;
    if ((207 - startH + 1) > 0) ss.hideRows(startH, 207 - startH + 1);
  }
  ss.getRange('E7').activate();
}

function RPH_0() { urusBaris(0); } function RPH_1() { urusBaris(1); }
function RPH_2() { urusBaris(2); } function RPH_3() { urusBaris(3); }
function RPH_4() { urusBaris(4); } function RPH_5() { urusBaris(5); }
function RPH_6() { urusBaris(6); } function RPH_7() { urusBaris(7); }
function RPH_8() { urusBaris(8); } function RPH_9() { urusBaris(9); }
function RPH_10() { urusBaris(10); }

// ====================================================================
// 5. TETAPAN MINGGU SEKOLAH & INFO
// ====================================================================

function generateKumpA() {
  const tarikh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("MENU").getRange("H5").getValue();
  if (!(tarikh instanceof Date) || tarikh.getDay() !== 0) {
    throw Error("❌ Mesti pilih tarikh di sheet MENU hari AHAD sebelum jana");
  }
  return renameHari(["AHAD","ISNIN","SELASA","RABU","KHAMIS"]);
}

function generateKumpB() {
  const tarikh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("MENU").getRange("H5").getValue();
  if (!(tarikh instanceof Date) || tarikh.getDay() !== 1) {
    throw Error("❌ Mesti pilih tarikh di sheet MENU hari ISNIN sebelum jana");
  }
  return renameHari(["ISNIN","SELASA","RABU","KHAMIS","JUMAAT"]);
}

function renameHari(targetNames) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hariSheets = ss.getSheets().filter(s => ["AHAD","ISNIN","SELASA","RABU","KHAMIS","JUMAAT"].includes(s.getName().toUpperCase()));
  if(hariSheets.length!==5) throw Error('Penukaran kumpulan memerlukan tepat lima tab harian Ahad hingga Jumaat.');
  const prefix='PRA_'+Utilities.getUuid()+'_';
  hariSheets.forEach((s,i)=>s.setName(prefix+i));
  hariSheets.forEach((s,i)=>s.setName(targetNames[i]));
  return 'Nama hari dikemas kini.';
}

function infoLink() {
  var url = "https://sites.google.com/moe-dl.edu.my/erph-kpmv1/menu";
  var html = HtmlService.createHtmlOutput('<script>window.open("' + url + '", "_blank");google.script.host.close();</script>')
    .setWidth(10).setHeight(10);
  SpreadsheetApp.getUi().showModelessDialog(html, "Membuka Site...");
}

function PanduanCaraBina02() {
  var url = "https://www.youtube.com/watch?v=DeYjEHWWnAg";
  var html = HtmlService.createHtmlOutput('<script>window.open("' + url + '", "_blank");google.script.host.close();</script>')
    .setWidth(10).setHeight(10);
  SpreadsheetApp.getUi().showModelessDialog(html, "Membuka YouTube...");
}

function PanduanCaraBina01() {
  var url = "https://www.youtube.com/watch?v=sEiTNOkOFBI";
  var html = HtmlService.createHtmlOutput('<script>window.open("' + url + '", "_blank");google.script.host.close();</script>')
    .setWidth(10).setHeight(10);
  SpreadsheetApp.getUi().showModelessDialog(html, "Membuka YouTube...");
}

/**
 * 9. FUNGSI PENJANAAN PROMPT (STRICT MODE)
 */
function scanRPH(){
  const ss=SpreadsheetApp.getActiveSpreadsheet(),items=[];
  const active=ss.getActiveSheet().getName();
  let found=0;
  PRA_DAYS.forEach(hari=>{
    const sheet=ss.getSheetByName(hari);
    if(!sheet)return;
    found++;
    if(sheet.getMaxColumns()<9||sheet.getMaxRows()<196)
      throw Error('Tab '+hari+' tidak lengkap. Imbasan PRA memerlukan sekurang-kurangnya I196.');
    // Satu bacaan setiap hari. Hanya lima baris B:I setiap slot menentukan status.
    const rows=sheet.getRange(9,2,188,8).getValues();
    BARIS_IMBAS_PRA.forEach((row,i)=>{
      const pos=row-9;
      if(!rows.slice(pos,pos+5).some(r=>r.some(value=>String(value).trim()!=='')))return;
      const nama=String(rows[pos-3][0]).trim()||String(rows[pos-2][0]).trim()||'TIDAK DINAMAKAN';
      items.push({hari,slot:i+1,subjek:'RPH '+(i+1)+' : '+nama,checked:true});
    });
  });
  if(!found)throw Error('Tiada tab harian PRA ditemui. Semak nama AHAD hingga SABTU.');
  return {items,ahadCount:items.filter(x=>x.hari===active).length,semingguCount:items.length};
}

function janaCetakanPDF(selectedIds) {
  if (!selectedIds || selectedIds.length === 0) {
    throw new Error("Sila tandakan RPH yang ingin dicetak terlebih dahulu.");
  }
  
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  sahPRA_(selectedIds);
  var tempFile = DriveApp.getFileById(ss.getId()).makeCopy("Temp_eRPH_Cetak");
  try {
  var tempSSId = tempFile.getId();
  var tempSS = SpreadsheetApp.openById(tempSSId);
  var days = ["AHAD", "ISNIN", "SELASA", "RABU", "KHAMIS", "JUMAAT", "SABTU"];
  var selectedByDay = {};
  
  selectedIds.forEach(function(idString) {
    var parts = idString.split("|");
    var day = parts[0], slotIdx = parseInt(parts[1]) - 1;
    if (!selectedByDay[day]) selectedByDay[day] = [];
    selectedByDay[day].push(slotIdx);
  });

  var firstDayKey = Object.keys(selectedByDay)[0];
  var firstSheet = tempSS.getSheetByName(firstDayKey);
  firstSheet.showSheet().activate();

  tempSS.getSheets().forEach(function(sheet) {
    var name = sheet.getName();
    
    if (days.indexOf(name) > -1 && selectedByDay[name]) {
      sheet.showSheet();
      var maxR = sheet.getMaxRows();
      
      sheet.getDataRange().clearNote();
      
      if (maxR >= 8) {
        sheet.hideRows(8, maxR - 7); 
      }
      
      selectedByDay[name].forEach(function(slotIdx) {
        var startR = 8 + (slotIdx * 20); 
        if (maxR >= startR) {
          var showCount = Math.min(20, maxR - startR + 1);
          sheet.showRows(startR, showCount);
        }
      });
      
    } else {
      sheet.hideSheet();
    }
  });

  SpreadsheetApp.flush(); 
  Utilities.sleep(2000); 
  
  var url = "https://docs.google.com/spreadsheets/d/" + tempSSId + "/export?exportFormat=pdf&format=pdf" +
            "&size=A4&portrait=true&fitw=true&top_margin=0.5&bottom_margin=0.5&left_margin=0.5&right_margin=0.5" +
            "&sheetnames=false&printtitle=false&pagenumbers=false&gridlines=false&fzr=false&printnotes=false";

  var token = ScriptApp.getOAuthToken();
  const response=UrlFetchApp.fetch(url,{headers:{Authorization:'Bearer '+token},muteHttpExceptions:true});
  if(response.getResponseCode()!==200 || !/pdf/i.test(response.getBlob().getContentType())) throw Error('Eksport PDF gagal.');
  return Utilities.base64Encode(response.getBlob().getBytes());
  } finally { tempFile.setTrashed(true); }
}
function getCurrentSheetUrl() {
  return SpreadsheetApp.getActiveSpreadsheet().getUrl();
}
function getTeacherCourses() {
  try {
    var allCourses = [];
    var pageToken = null;
    do {
      var response = Classroom.Courses.list({
        teacherId: 'me',
        courseStates: ['ACTIVE'],
        pageToken: pageToken
      });
      if (response.courses) allCourses = allCourses.concat(response.courses);
      pageToken = response.nextPageToken;
    } while (pageToken);

    return allCourses.map(function(c) {
      return { id: c.id, name: c.name + (c.section ? ' (' + c.section + ')' : '') };
    });
  } catch (e) {
    throw new Error("Gagal mengambil senarai kelas: " + e.message);
  }
}

function getClassroomTopics(courseId) {
  try {
    var topics = [];
    var pageToken = null;
    do {
      var response = Classroom.Courses.Topics.list(courseId, { pageToken: pageToken });
      if (response.topic) topics = topics.concat(response.topic);
      pageToken = response.nextPageToken;
    } while (pageToken);

    return topics.map(function(t) { return { id: t.topicId, name: t.name }; });
  } catch (e) {
    return [];
  }
}

function getStudentCourses() {
  try {
    var allCourses = [];
    var pageToken = null;
    do {
      var response = Classroom.Courses.list({
        studentId: 'me',
        courseStates: ['ACTIVE'],
        pageToken: pageToken
      });
      if (response.courses) allCourses = allCourses.concat(response.courses);
      pageToken = response.nextPageToken;
    } while (pageToken);

    return allCourses.map(function(c) {
      return {
        id: c.id,
        name: c.name + (c.section ? ' (' + c.section + ')' : ''),
        alternateLink: c.alternateLink || '',
        rawName: c.name || '',
        section: c.section || ''
      };
    });
  } catch (e) {
    throw new Error("Gagal mengambil senarai kelas (Murid): " + e.message);
  }
}

function aksesPelajarPRA_(){
  try{
    const info=ScriptApp.getAuthorizationInfo(ScriptApp.AuthMode.FULL,
      ['classroom.courses.readonly','classroom.topics.readonly','classroom.coursework.me.readonly'].map(s=>'https://www.googleapis.com/auth/'+s));
    if(info.getAuthorizationStatus()===ScriptApp.AuthorizationStatus.REQUIRED)
      return {url:info.getAuthorizationUrl()||'',message:'Benarkan akses bacaan Classroom untuk akaun peserta, kemudian cuba lagi.'};
    return {url:'',message:'Semak akaun yang menyertai kelas. Jika kelas boleh dibuka di Classroom, minta pentadbir domain menyemak akses aplikasi.'};
  }catch(e){
    return {url:'',message:'Semak oauthScopes dalam appsscript.json v1.0.10 dan benarkan semula akses Classroom.'};
  }
}
function getStudentTopicsAndWork(courseId) {
  if(!courseId)throw Error('Pilih kelas dahulu.');
  const issues=[];
  let denied=false;
  function load(label,key,fetchPage){
    const all=[];
    let token;
    try{
      do{
        const page=fetchPage(token);
        if(page[key])all.push(...page[key]);
        token=page.nextPageToken;
      }while(token);
      return all;
    }catch(e){
      const msg=String(e.message||e);
      const auth=/permission|forbidden|access denied|authorization|oauth|403|kebenaran/i.test(msg);
      denied=denied||auth;
      issues.push(label+(auth?' tidak dapat dibaca kerana akses ditolak.':' gagal dimuatkan. '+msg));
      return null;
    }
  }
  const raw=load('Topik','topic',pageToken=>Classroom.Courses.Topics.list(courseId,{pageToken}));
  const work=load('Tugasan','courseWork',pageToken=>Classroom.Courses.CourseWork.list(courseId,{courseWorkStates:['PUBLISHED'],pageToken}));
  const submissions=work&&work.length?load('Status penghantaran','studentSubmissions',pageToken=>
    Classroom.Courses.CourseWork.StudentSubmissions.list(courseId,'-',{userId:'me',pageToken})):[];
  const states=new Map((submissions||[]).map(s=>[String(s.courseWorkId),s]));
  const topics=(raw||[]).map(t=>({id:String(t.topicId),name:t.name}));
  const known=new Set(topics.map(t=>t.id));
  const assignments=(work||[]).map(cw=>{
    const sub=states.get(String(cw.id));
    let topicId=String(cw.topicId||'NO_TOPIC');
    if(!raw)topicId='ALL_WORK';
    else if(!known.has(topicId))topicId='NO_TOPIC';
    return {id:String(cw.id),title:cw.title,topicId,alternateLink:cw.alternateLink||'',
      submissionId:sub&&sub.id||'',state:sub&&sub.state||'UNKNOWN'};
  });
  if(!raw&&assignments.length)topics.push({id:'ALL_WORK',name:'Semua tugasan yang boleh dibaca'});
  const access=denied?aksesPelajarPRA_():{url:'',message:''};
  if(access.message)issues.push(access.message);
  return {topics,assignments,workUnavailable:work===null,warning:issues.join(' '),authUrl:access.url};
}

function simpanPilihanGCUser(courseId, topicId) {
  var uProps = PropertiesService.getUserProperties();
  var batch = {};
  if (typeof courseId === 'string') batch.ERPH_LAST_STU_COURSE = courseId;
  if (typeof topicId === 'string') batch.ERPH_LAST_STU_TOPIC = topicId;
  if (Object.keys(batch).length > 0) uProps.setProperties(batch);
  return { ok: true };
}

function dapatkanPilihanGCUser() {
  var uProps = PropertiesService.getUserProperties();
  return {
    courseId: uProps.getProperty('ERPH_LAST_STU_COURSE') || '',
    topicId: uProps.getProperty('ERPH_LAST_STU_TOPIC') || '',
    customFolderId: uProps.getProperty('ERPH_CUSTOM_FOLDER_ID') || ''
  };
}

function dapatkanFolderClassroomStudent_(rawName, section, autoCreate) {
  var root = DriveApp.getRootFolder();
  var classroomRoot = null;

  var cIter = root.getFoldersByName('Classroom');
  if (cIter.hasNext()) {
    classroomRoot = cIter.next();
  } else if (autoCreate) {
    classroomRoot = root.createFolder('Classroom');
  }

  var cleanRaw = String(rawName || '').trim();
  var cleanSec = String(section || '').trim();
  var calonNama = [];
  if (cleanRaw && cleanSec) {
    calonNama.push(cleanRaw + ' ' + cleanSec);
    calonNama.push(cleanRaw + ' (' + cleanSec + ')');
  }
  if (cleanRaw) calonNama.push(cleanRaw);

  if (classroomRoot && calonNama.length > 0) {
    for (var i = 0; i < calonNama.length; i++) {
      var subIter = classroomRoot.getFoldersByName(calonNama[i]);
      if (subIter.hasNext()) {
        var f = subIter.next();
        return {
          id: f.getId(),
          name: f.getName(),
          pathLabel: 'Classroom / ' + f.getName(),
          url: f.getUrl(),
          isClassroom: true,
          exists: true
        };
      }
    }

    var targetLower = cleanRaw.toLowerCase();
    var allSub = classroomRoot.getFolders();
    while (allSub.hasNext()) {
      var sf = allSub.next();
      if (sf.getName().toLowerCase().indexOf(targetLower) !== -1) {
        return {
          id: sf.getId(),
          name: sf.getName(),
          pathLabel: 'Classroom / ' + sf.getName(),
          url: sf.getUrl(),
          isClassroom: true,
          exists: true
        };
      }
    }

    if (autoCreate) {
      var created = classroomRoot.createFolder(calonNama[0]);
      return {
        id: created.getId(),
        name: created.getName(),
        pathLabel: 'Classroom / ' + created.getName(),
        url: created.getUrl(),
        isClassroom: true,
        exists: true
      };
    }

    return {
      id: '__DEFAULT_CLASSROOM__',
      name: calonNama[0],
      pathLabel: 'Classroom / ' + calonNama[0],
      url: classroomRoot.getUrl(),
      isClassroom: true,
      exists: false
    };
  }

  if (classroomRoot) {
    return {
      id: classroomRoot.getId(),
      name: classroomRoot.getName(),
      pathLabel: 'Classroom',
      url: classroomRoot.getUrl(),
      isClassroom: true,
      exists: true
    };
  }

  if (calonNama.length > 0) {
    return {
      id: '__DEFAULT_CLASSROOM__',
      name: calonNama[0],
      pathLabel: 'Classroom / ' + calonNama[0],
      url: root.getUrl(),
      isClassroom: true,
      exists: false
    };
  }

  return {
    id: root.getId(),
    name: root.getName() || 'My Drive',
    pathLabel: 'My Drive',
    url: root.getUrl(),
    isClassroom: false,
    exists: true
  };
}

function dapatkanInfoFailDanLokasi(opts) {
  opts = opts || {};
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var file = DriveApp.getFileById(ss.getId());
  var uProps = PropertiesService.getUserProperties();

  var lokasiSemasa = { id: '', name: 'My Drive', url: '' };
  var parents = file.getParents();
  if (parents.hasNext()) {
    var pf = parents.next();
    lokasiSemasa = { id: pf.getId(), name: pf.getName(), url: pf.getUrl() };
  }

  var gcFolder = dapatkanFolderClassroomStudent_(opts.rawName, opts.section, false);
  var activeFolder = gcFolder;

  var customFolderId = uProps.getProperty('ERPH_CUSTOM_FOLDER_ID');
  if (customFolderId && customFolderId !== '__DEFAULT_CLASSROOM__') {
    try {
      var cf = DriveApp.getFolderById(customFolderId);
      if (!cf.isTrashed()) {
        activeFolder = {
          id: cf.getId(),
          name: cf.getName(),
          pathLabel: cf.getName(),
          url: cf.getUrl(),
          isClassroom: (cf.getId() === gcFolder.id),
          exists: true
        };
      }
    } catch (e) {
      uProps.deleteProperty('ERPH_CUSTOM_FOLDER_ID');
    }
  }

  return {
    ok: true,
    fileId: ss.getId(),
    fileName: ss.getName(),
    fileUrl: ss.getUrl(),
    currentParent: lokasiSemasa,
    classroomFolder: gcFolder,
    saveFolder: activeFolder
  };
}

function senaraiFolderSimpanan(opts) {
  opts = opts || {};
  var list = [];
  var seen = {};

  var gcFolder = dapatkanFolderClassroomStudent_(opts.rawName, opts.section, false);
  var gcValue = gcFolder.exists ? gcFolder.id : '__DEFAULT_CLASSROOM__';
  list.push({
    id: gcValue,
    name: gcFolder.name,
    pathLabel: gcFolder.pathLabel,
    url: gcFolder.url,
    isClassroom: true,
    label: '⭐ ' + gcFolder.pathLabel + ' (Lalai Classroom)'
  });
  seen[gcValue] = true;
  if (gcFolder.id) seen[gcFolder.id] = true;

  var root = DriveApp.getRootFolder();
  if (!seen[root.getId()]) {
    list.push({
      id: root.getId(),
      name: 'My Drive',
      pathLabel: 'My Drive',
      url: root.getUrl(),
      isClassroom: false,
      label: '📁 My Drive (Utama)'
    });
    seen[root.getId()] = true;
  }

  var cIter = root.getFoldersByName('Classroom');
  if (cIter.hasNext()) {
    var cRoot = cIter.next();
    var cSub = cRoot.getFolders();
    var cHad = 0;
    while (cSub.hasNext() && cHad < 15) {
      var sf = cSub.next();
      if (!seen[sf.getId()]) {
        list.push({
          id: sf.getId(),
          name: sf.getName(),
          pathLabel: 'Classroom / ' + sf.getName(),
          url: sf.getUrl(),
          isClassroom: true,
          label: '🎓 Classroom / ' + sf.getName()
        });
        seen[sf.getId()] = true;
        cHad++;
      }
    }
  }

  var iter = root.getFolders();
  var had = 0;
  while (iter.hasNext() && had < 20) {
    var f = iter.next();
    if (!seen[f.getId()] && f.getName() !== 'Classroom') {
      list.push({
        id: f.getId(),
        name: f.getName(),
        pathLabel: 'My Drive / ' + f.getName(),
        url: f.getUrl(),
        isClassroom: false,
        label: '📁 My Drive / ' + f.getName()
      });
      seen[f.getId()] = true;
      had++;
    }
  }

  return list;
}

function namakanFailSemasa(namaBaharu) {
  var bersih = String(namaBaharu || '').trim();
  if (!bersih) throw new Error("Nama fail tidak boleh kosong.");
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.rename(bersih);
  return {
    ok: true,
    fileName: ss.getName(),
    fileUrl: ss.getUrl()
  };
}

function tetapkanDanPindahLokasi(opts) {
  opts = opts || {};
  var targetId = opts.targetFolderId || '__DEFAULT_CLASSROOM__';
  var uProps = PropertiesService.getUserProperties();
  var folderObj;
  var isClassroom = false;
  var pathLabel = '';

  if (targetId === '__DEFAULT_CLASSROOM__' || opts.useDefaultClassroom) {
    var gcInfo = dapatkanFolderClassroomStudent_(opts.rawName, opts.section, true);
    folderObj = DriveApp.getFolderById(gcInfo.id);
    uProps.deleteProperty('ERPH_CUSTOM_FOLDER_ID');
    isClassroom = true;
    pathLabel = gcInfo.pathLabel;
  } else {
    folderObj = DriveApp.getFolderById(targetId);
    uProps.setProperty('ERPH_CUSTOM_FOLDER_ID', folderObj.getId());
    pathLabel = folderObj.getName();
    try {
      var gcCheck = dapatkanFolderClassroomStudent_(opts.rawName, opts.section, false);
      if (gcCheck.id === folderObj.getId()) {
        isClassroom = true;
        pathLabel = gcCheck.pathLabel;
        uProps.deleteProperty('ERPH_CUSTOM_FOLDER_ID');
      }
    } catch (e) {}
  }

  if (opts.moveCurrentFile !== false) {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    DriveApp.getFileById(ss.getId()).moveTo(folderObj);
  }

  return {
    ok: true,
    moved: opts.moveCurrentFile !== false,
    folder: {
      id: folderObj.getId(),
      name: folderObj.getName(),
      pathLabel: pathLabel,
      url: folderObj.getUrl(),
      isClassroom: isClassroom,
      exists: true
    }
  };
}

function binaSalinanMingguSeterusnya(opts) {
  opts = opts || {};
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var fileAsal = DriveApp.getFileById(ss.getId());

  var namaSalinan = String(opts.exactName || '').trim();

  if (!namaSalinan) {
    var namaAsas = String(opts.baseName || ss.getName()).trim() || ss.getName();
    if (/(minggu\s*)(\d+)/i.test(namaAsas)) {
      namaSalinan = namaAsas.replace(/(minggu\s*)(\d+)/i, function(_, prefix, numStr) {
        var nextNum = parseInt(numStr, 10) + 1;
        var padded = numStr.length > 1 ? String(nextNum).padStart(numStr.length, '0') : String(nextNum);
        return prefix + padded;
      });
    } else if (/(\b[MW])(\d+)\b/i.test(namaAsas)) {
      namaSalinan = namaAsas.replace(/(\b[MW])(\d+)\b/i, function(_, prefix, numStr) {
        var nextNum = parseInt(numStr, 10) + 1;
        var padded = numStr.length > 1 ? String(nextNum).padStart(numStr.length, '0') : String(nextNum);
        return prefix + padded;
      });
    } else {
      namaSalinan = namaAsas + ' - Minggu Seterusnya';
    }
  }

  var folderTujuan;
  var pathLabel = '';
  var targetId = opts.targetFolderId || '';
  var gcCheck = dapatkanFolderClassroomStudent_(opts.rawName, opts.section, false);

  if (targetId && targetId !== '__DEFAULT_CLASSROOM__') {
    folderTujuan = DriveApp.getFolderById(targetId);
    pathLabel = folderTujuan.getName();
    if (gcCheck.id === folderTujuan.getId()) {
      pathLabel = gcCheck.pathLabel;
      PropertiesService.getUserProperties().deleteProperty('ERPH_CUSTOM_FOLDER_ID');
    } else if (opts.savePreferredFolder) {
      PropertiesService.getUserProperties().setProperty('ERPH_CUSTOM_FOLDER_ID', folderTujuan.getId());
    }
  } else {
    var gcFolder = dapatkanFolderClassroomStudent_(opts.rawName, opts.section, true);
    folderTujuan = DriveApp.getFolderById(gcFolder.id);
    pathLabel = gcFolder.pathLabel;
    PropertiesService.getUserProperties().deleteProperty('ERPH_CUSTOM_FOLDER_ID');
  }

  var failBaharu = fileAsal.makeCopy(namaSalinan, folderTujuan);

  return {
    ok: true,
    fileId: failBaharu.getId(),
    fileName: failBaharu.getName(),
    fileUrl: failBaharu.getUrl(),
    folderId: folderTujuan.getId(),
    folderName: folderTujuan.getName(),
    pathLabel: pathLabel,
    folderUrl: folderTujuan.getUrl(),
    isClassroom: (pathLabel.indexOf('Classroom') === 0)
  };
}

function janaAssignmentSetahun(courseId, topicOption, newTopicName) {
  var SHEET_NAME = "DATA";
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) throw new Error('Tab bernama "' + SHEET_NAME + '" tidak dijumpai.');

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return "Tiada data untuk diproses.";

  var data = sheet.getRange(2, 1, lastRow - 1, 26).getValues();
  var senaraiMinggu = [];
  var masaKini = new Date();

  data.forEach(function(row) {
    var dateVal = row[22];
    var titleVal = "";

    for (var c = 0; c < row.length; c++) {
      if (typeof row[c] === 'string' && row[c].match(/M\d+/i)) {
        var match = row[c].match(/M(\d+)/i);
        var num = parseInt(match[1], 10);
        titleVal = "M" + String(num).padStart(2, '0');
        break;
      }
    }

    var baseDate = urusTarikhSheet(dateVal);

    if (titleVal && baseDate && !senaraiMinggu.some(x=>x.mingguKey===titleVal)) {
      var tarikhTamatMinggu = new Date(baseDate.getTime());
      tarikhTamatMinggu.setDate(tarikhTamatMinggu.getDate() + 4);
      tarikhTamatMinggu.setHours(23, 59, 59, 999);

      if (tarikhTamatMinggu >= masaKini) {
        senaraiMinggu.push({
          mingguKey: titleVal,
          tarikhMula: baseDate,
          tajukFormat: titleVal + " (" + formatTarikh5Hari(baseDate) + ")"
        });
      }
    }
  });

  if (senaraiMinggu.length === 0) return "Semua tarikh dari data telah melepasi hari ini.";

  var finalTopicId = null;
  if (topicOption === 'NEW' && newTopicName) {
    var newTopic = Classroom.Courses.Topics.create({ name: newTopicName }, courseId);
    finalTopicId = newTopic.topicId;
  } else if (topicOption) {
    finalTopicId = topicOption;
  }

  var existingCW = [];
  var cwToken = null;
  do {
    var cwResponse = Classroom.Courses.CourseWork.list(courseId, {
      pageToken: cwToken,
      courseWorkStates: ['PUBLISHED', 'DRAFT']
    });
    if (cwResponse.courseWork) existingCW = existingCW.concat(cwResponse.courseWork);
    cwToken = cwResponse.nextPageToken;
  } while (cwToken);

  var rekodDikemaskini = 0;
  var rekodBaharu = 0;
  var rekodDipadam = 0;
  var ralatLog = [];
  var amaranManual = [];

  var mapTugasan = {};
  existingCW.forEach(function(cw) {
    if (String(cw.topicId||"") !== String(finalTopicId||"")) return;
    var titleBiasa = cw.title.toLowerCase().replace(/[^a-z0-9]/g, '');
    var match = titleBiasa.match(/^(?:m|minggu)0*(\d+)/);
    if (match) {
      var numKey = "M" + parseInt(match[1], 10);
      if (!mapTugasan[numKey]) mapTugasan[numKey] = [];
      mapTugasan[numKey].push(cw);
    }
  });

  // Kekalkan tugasan pendua dan draf guru.
  senaraiMinggu.forEach(function(item) {
    var numOnly = parseInt(item.mingguKey.replace("M", ""), 10);
    var kunciCarian = "M" + numOnly;
    var matchedCWs = mapTugasan[kunciCarian] || [];
    var matchedCW = matchedCWs.length > 0 ? matchedCWs[0] : null;

    if (matchedCW) {
      try {
        var updatePayload = { title: item.tajukFormat };
        var mask = 'title';
        if (finalTopicId) {
          updatePayload.topicId = finalTopicId;
          mask += ',topicId';
        }
        Classroom.Courses.CourseWork.patch(updatePayload, courseId, matchedCW.id, { updateMask: mask });
        rekodDikemaskini++;
      } catch (e) {
        if (!e.message.includes("ProjectPermissionDenied")) {
          ralatLog.push("Gagal RENAME " + item.mingguKey + ": " + e.message);
        }
      }
    } else {
      var tugasanBaru = {
        title: item.tajukFormat,
        description: "Sila hantar fail e-RPH anda di sini.",
        workType: 'ASSIGNMENT',
        maxPoints: 1
      };
      if (finalTopicId) tugasanBaru.topicId = finalTopicId;

      var masaJadual = new Date(item.tarikhMula.getTime());
      masaJadual.setDate(masaJadual.getDate() + 4);
      masaJadual.setHours(8, 0, 0, 0);

      if (masaJadual > masaKini) {
        tugasanBaru.state = 'DRAFT';
        tugasanBaru.scheduledTime = masaJadual.toISOString();
      } else {
        tugasanBaru.state = 'PUBLISHED';
      }

      try {
        Classroom.Courses.CourseWork.create(tugasanBaru, courseId);
        rekodBaharu++;
      } catch (e) {
        ralatLog.push("Gagal BINA " + item.mingguKey + ": " + e.message);
      }
    }
  });

  var finalMessage = "Proses Selesai!\nTugasan dipadam: " + rekodDipadam +
                     "\n✅ Tajuk Tugasan Sedia Ada Dikemaskini: " + rekodDikemaskini +
                     "\n✨ Tugasan Baharu (Tanpa Due Date) Dijadualkan: " + rekodBaharu;

  if (amaranManual.length > 0) finalMessage += "\n\n🛑 TINDAKAN MANUAL DIPERLUKAN:\n- " + amaranManual.join("\n- ");
  if (ralatLog.length > 0) finalMessage += "\n\n⚠️ Terdapat Ralat (Error):\n" + ralatLog.join("\n");
  return finalMessage;
}

function urusTarikhSheet(nilai) {
  if (!nilai) return null;
  if (Object.prototype.toString.call(nilai) === '[object Date]') return new Date(nilai.getTime());

  if (typeof nilai === 'string') {
    var padanan = nilai.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
    if (padanan) {
      var hari = parseInt(padanan[1], 10);
      var bulan = parseInt(padanan[2], 10) - 1;
      var tahun = parseInt(padanan[3], 10);
      if (tahun < 100) tahun += 2000;
      return new Date(tahun, bulan, hari);
    }
  }

  var d = new Date(nilai);
  return isNaN(d.getTime()) ? null : d;
}

function formatTarikh5Hari(dateObj) {
  var bulan = ["Jan", "Feb", "Mac", "Apr", "Mei", "Jun", "Jul", "Ogos", "Sep", "Okt", "Nov", "Dis"];
  var d1 = dateObj.getDate();
  var m1 = bulan[dateObj.getMonth()];
  var endDate = new Date(dateObj.getTime());
  endDate.setDate(endDate.getDate() + 4);
  var d2 = endDate.getDate();
  var m2 = bulan[endDate.getMonth()];
  var y2 = endDate.getFullYear();
  return d1 + " " + m1 + "-" + d2 + " " + m2 + " " + y2;
}

// Tetapan khusus PRA. TS25 ialah [baris mula, baris akhir] dalam slot pertama.
// ID hanya disimpan pada pemuat yang terikat pada Google Sheets.
function sumberIndukPRA_(){
  const id=typeof idIndukPRA_==='function'?idIndukPRA_():PropertiesService.getScriptProperties().getProperty('PRA_MASTER_ID');
  if(!id)throw Error('Pemuat PRA belum dipasang. Semak tetapan PRA_MASTER_ID.');
  let master;
  try{master=SpreadsheetApp.openById(id);}
  catch(e){throw Error('Mastercopy PRA tidak dapat dibuka. Semak akses bacaan akaun Google anda.');}
  if(!master.getSheetByName('MENU')||!master.getSheetByName('DATA'))throw Error('Tab MENU atau DATA tiada dalam Mastercopy PRA.');
  const tabs=PRA_DAYS.slice(0,5).map(day=>{
    const s=master.getSheetByName(day);
    if(!s||s.getMaxRows()<207||s.getMaxColumns()<134)throw Error('Semak tab '+day+' hingga ED207 dalam Mastercopy PRA.');
    const merged=new Set(s.getRange('B18:K202').getMergedRanges().map(m=>m.getA1Notation()));
    for(let i=0;i<10;i++)for(const r of [18,19,20,22]){
      const n=r+20*i;
      if(!merged.has('B'+n+':K'+n))throw Error('Susun atur Mastercopy PRA berubah pada '+day+' baris '+n+'.');
    }
    return s;
  });
  return {master,tabs};
}
function semakMastercopyPRA(){
  const {master,tabs}=sumberIndukPRA_();
  const induk=master.getId()===SpreadsheetApp.getActiveSpreadsheet().getId();
  return master.getName()+'\n'+tabs.length+' tab harian × 10 slot PRA disahkan.\n'+
    (induk?'Ini fail induk. Baik pulih hanya pada salinan guru.':'Sambungan Mastercopy PRA berjaya. Tiada sel diubah.');
}

var PRA_TS25=[];
var PRA_DAYS=['AHAD','ISNIN','SELASA','RABU','KHAMIS','JUMAAT','SABTU'];
function helaianPRA_(){
  const s=SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  if(!PRA_DAYS.includes(s.getName())) throw Error('Buka tab harian PRA dahulu.');
  return s;
}
function sahPRA_(ids){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  if(!Array.isArray(ids)||!ids.length) throw Error('Pilih slot RPH.');
  ids.forEach(id=>{
    const [day,n]=String(id).split('|');
    if(!PRA_DAYS.includes(day)||!/^([1-9]|10)$/.test(n)||id!==day+'|'+n||!ss.getSheetByName(day)) throw Error('Slot PRA tidak sah: '+id);
  });
}
function getRPHStatus(){
  const list=scanRPH().items.map(x=>({id:x.hari+'|'+x.slot,day:x.hari,label:x.subjek}));
  const todayName=PRA_DAYS[new Date().getDay()];
  return {list,todayName,countToday:list.filter(x=>x.day===todayName).length,countTotal:list.length};
}
function padamRPHKhas(ids,jenis){
  if(jenis==='tajuk'){
    sahPRA_(ids);
    ids.forEach(id=>{const [day,n]=id.split('|');SpreadsheetApp.getActiveSpreadsheet().getSheetByName(day).getRange(10+20*(n-1),2,1,10).clearContent();});
    return ids.length;
  }
  const mode={semua:'semua',sk_sp:'sksp',hasil:'obj_akt',ai_sahaja:'obj_akt',Aktiviti:'akt'}[jenis];
  if(!mode) throw Error('Pilihan padam tidak sah.');
  padamRPHTerpilih(ids,mode);
  return ids.length;
}
function KIRI(){return jajaranPRA_('left');}
function KANAN(){return jajaranPRA_('right');}
function jajaranPRA_(arah){
  const s=helaianPRA_();
  s.hideColumns(arah==='left'?12:1);
  s.showColumns(arah==='left'?1:12);
  s.getRange('B7:K207').setHorizontalAlignment(arah);
  s.getRange('E7').activate();
  return 'Jajaran dikemas kini.';
}
function statusTS25(){
  return PRA_TS25.length===2 && PRA_TS25.every(Number.isInteger) && PRA_TS25[0]>=8 && PRA_TS25[1]<=27 && PRA_TS25[1]>=PRA_TS25[0];
}
function kawalanTS25(tindakan){
  if(!statusTS25())throw Error('Tetapkan baris TS25 PRA dahulu.');
  const ss=SpreadsheetApp.getActiveSpreadsheet(),[a,b]=PRA_TS25;
  PRA_DAYS.forEach(day=>{
    const s=ss.getSheetByName(day);
    if(!s)return;
    const subjects=s.getRange('I1:I5').getValues().concat(s.getRange('K1:K5').getValues()).flat();
    subjects.forEach((v,i)=>{
      if(tindakan==='sembunyi')s.hideRows(a+i*20,b-a+1);
      else if(!/^(TIADA|-|0)?$/i.test(String(v).trim()))s.showRows(a+i*20,b-a+1);
    });
  });
  return 'Paparan TS25 dikemas kini.';
}
function generatePromptsSelected(selectedIds, notaCikgu, bilObjektif) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  sahPRA_(selectedIds);
  var allPrompts = [];
  var jumlahObjektif = Number(bilObjektif || 3);
  if(![1,2,3].includes(jumlahObjektif))throw Error('Pilih 1, 2 atau 3 objektif.');

  selectedIds.forEach(function(idString) {
    var parts = idString.split("|");
    var day = parts[0];
    var slotIdx = parseInt(parts[1], 10) - 1;
    var sheet = ss.getSheetByName(day);
    if (!sheet) return;

    var start=BARIS_IMBAS_PRA[slotIdx]-4;
    var ada=sheet.getRange(BARIS_IMBAS_PRA[slotIdx],2,5,8).getValues().flat().some(v=>String(v).trim());
    if(!ada)return;
    var tema=sheet.getRange(6,8).getValue()||"-";
    var tajuk=sheet.getRange(start+2,3).getValue()||sheet.getRange(start+2,2).getValue()||"-";
    var sk=sheet.getRange(start+3,3).getValue()||sheet.getRange(start+3,2).getValue()||"-";
    var sp=sheet.getRange(start+5,3).getValue()||sheet.getRange(start+5,2).getValue()||"-";
    var valSubjek=String(sheet.getRange(start+1,2).getValue()).trim()||sheet.getRange(start+2,2).getValue();
    var namaSubjekUpper = valSubjek ? valSubjek.toString().toUpperCase().trim() : "";
    var teksGabung = tema+" "+tajuk + " " + sk + " " + sp;

    var bahasaIsi = "";
    var labelAktiviti = "";
    var labelInduksi = "SET INDUKSI";
    var labelPenutup = "PENUTUP";
    var arahanBahasa = "";
    var arahanTambahan = "";
    var arahanObjektif = "terus bermula dengan \"Murid dapat...\" tanpa frasa \"Pada akhir pembelajaran,\"";

    if (["ڤنديديقن اسلام", "ISLAM", "PAI", "AGAMA", "TASMIK", "تسميع"].some(k => namaSubjekUpper.includes(k))) {
      bahasaIsi = "Tulisan Jawi Melayu";
      labelAktiviti = "لڠكه";
      labelInduksi = "سيت اندوكسي";
      labelPenutup = "ڤنوتوڤ";
      arahanObjektif = "terus bermula dengan perbuatan tanpa frasa awalan";
      arahanBahasa = "STRICT: Gunakan Bahasa Melayu yang ditukarkan kepada TULISAN JAWI sepenuhnya. Jangan guna Rumi.";
    } else if (namaSubjekUpper.includes("اللغة العربية") || ["الأدب والنصوص", "البلاغة", "التجويد", "حفظ القرأن", "التفسير وعلومه", "مهارات القرءan", "مناهج العلوم الإسلامية", "العروض والقافية", "تراث الدراسات اسلامية", "تراث اللغة العربية", "تراث القرأن والسنة", "المواد الدينية", "الفقه", "المطالعة الأزهرية", "الحديث و المصطلح", "النحو والصرف", "TAJWID", "HIFZ AL-QURAN", "NAHU", "SORF", "BALAGHAH", "FIQH", "MIRATH", "HADIS", "TAFSIR", "TAUHID", "MANTIQ", "INSYA", "MUTHALAAH", "ADAB DAN NUSUS"].some(k => namaSubjekUpper.includes(k))) {
      bahasaIsi = "Bahasa Arab (Modern Standard Arabic)";
      labelAktiviti = "الخطوة";
      labelInduksi = "المقدمة";
      labelPenutup = "الخاتمة";
      arahanObjektif = "terus bermula dengan perbuatan tanpa frasa awalan";
      arahanBahasa = "STRICT: Jana kepada tulisan Arab.";
    } else if (/[\u0600-\u06FF]/.test(teksGabung)) {
      bahasaIsi = "Tulisan Jawi Melayu";
      labelAktiviti = "لڠكه";
      labelInduksi = "سيت اندوكسي";
      labelPenutup = "ڤنوتوڤ";
      arahanObjektif = "terus bermula dengan perbuatan tanpa frasa awalan";
      arahanBahasa = "STRICT: Gunakan Bahasa Melayu yang ditukarkan kepada TULISAN JAWI sepenuhnya. Jangan guna Rumi.";
    } else if (["BIOLOGY", "ENGLISH", "BITE", "ICT", "CHEMISTRY", "ADDITIONAL MATHEMATICS", "MATHEMATICS", "SCIENCE", "PHYSICS", "FIZIK DLP", "MATEMATIK TEKNIKAL", "LITERATURE", "MANAGEMENT MATHEMATICS", "LADIES GARMENT", "DLP"].some(k => namaSubjekUpper.includes(k)) || namaSubjekUpper.includes("CEFR") || /english|cefr|language awareness|main skill|complementary skill|word of|world of/i.test(teksGabung)) {
      bahasaIsi = "English Language";
      labelAktiviti = "Step";
      labelInduksi = "SET INDUCTION";
      labelPenutup = "CLOSURE";
      arahanObjektif = "start directly with \"Students will be able to...\" without \"By the end of the lesson,\"";
    } else if (/[\u4E00-\u9FFF]/.test(teksGabung) || namaSubjekUpper.includes("CINA") || namaSubjekUpper.includes("BC")) {
      bahasaIsi = "Bahasa Cina";
      labelAktiviti = "步骤";
      labelInduksi = "导入";
      labelPenutup = "结语";
      arahanObjektif = "terus bermula dengan perbuatan tanpa frasa awalan";
    } else if (/[\u0B80-\u0BFF]/.test(teksGabung) || namaSubjekUpper.includes("TAMIL")) {
      bahasaIsi = "Bahasa Tamil";
      labelAktiviti = "படி";
      labelInduksi = "அறிமுகம்";
      labelPenutup = "முடிவுரை";
      arahanObjektif = "terus bermula dengan perbuatan tanpa frasa awalan";
    } else if (namaSubjekUpper.includes("PERANCIS") || /[\u00C0-\u00FF]/.test(teksGabung)) {
      bahasaIsi = "French Language";
      labelAktiviti = "Étape";
      labelInduksi = "INTRODUCTION";
      labelPenutup = "CLÔTURE";
      arahanObjektif = "terus bermula dengan perbuatan tanpa frasa awalan";
    } else if (/[\u3040-\u30FF]/.test(teksGabung) || namaSubjekUpper.includes("JEPUN")) {
      bahasaIsi = "Japanese Language";
      labelAktiviti = "ステップ";
      labelInduksi = "導入";
      labelPenutup = "まとめ";
      arahanObjektif = "terus bermula dengan perbuatan tanpa frasa awalan";
    } else if (namaSubjekUpper.includes("IBAN")) {
      bahasaIsi = "Bahasa Iban";
      labelAktiviti = "Singkang";
      labelInduksi = "SET INDUKSI";
      labelPenutup = "PENUTUP";
    } else if (namaSubjekUpper.includes("KADAZANDUSUN") || namaSubjekUpper.includes("BKD")) {
      bahasaIsi = "Bahasa Kadazandusun";
      labelAktiviti = "Kosimbahan";
      labelInduksi = "SET INDUKSI";
      labelPenutup = "PENUTUP";
      arahanTambahan = "Gunakan istilah 'STANDARD PAMBALAJALAN' untuk objektif.";
    } else {
      bahasaIsi = "Bahasa Melayu";
      labelAktiviti = "Langkah";
      labelInduksi = "SET INDUKSI";
      labelPenutup = "PENUTUP";
      arahanObjektif = "terus bermula dengan \"Murid dapat...\" tanpa frasa \"Pada akhir pembelajaran,\"";
      arahanBahasa = "STRICT: Gunakan Bahasa Melayu standard sepenuhnya.";
    }

    var promptBody = `=== DATA UNTUK HARI: ${day} ===
=== RPH ${slotIdx + 1} ===
TUNJANG/TEMA: ${tema}
TAJUK: ${tajuk}
SK: ${sk}
SP: ${sp}
BAHASA ISI: ${bahasaIsi}
NOTA: ${notaCikgu || "Tiada"}

ARAHAN PENTING:
- Rancang pembelajaran prasekolah untuk umur 4 hingga 6 tahun melalui bermain dan aktiviti amali.
- AMARAN: Jika mesej terpotong, tekan butang "Continue generating". JANGAN hilangkan struktur "=== DATA UNTUK HARI: [HARI] ===" pada RPH seterusnya.
- Output mesti bermula dengan === DATA UNTUK HARI: ${day} === diikuti === RPH ${slotIdx + 1} ===.
- Ikut format ini 100% tanpa ubah susunan.
- PENTING: Heading/Tajuk Utama seperti (OBJEKTIF, SET INDUKSI, LANGKAH, PENUTUP) MESTI dikekalkan ejaannya dalam RUMI/Bahasa Melayu sepenuhnya supaya sistem dapat memprosesnya. JANGAN terjemah heading utama ini.
- HANYA huraian isi di bawah heading sahaja yang wajib dijana dalam ${bahasaIsi}.
${arahanBahasa}
${arahanTambahan}

- Tulis tepat ${jumlahObjektif} objektif pada ${jumlahObjektif} baris berasingan. Mulakan setiap baris dengan • dan tulis satu objektif sahaja pada baris itu. Jangan gabungkan objektif dalam satu perenggan.

FORMAT WAJIB:
OBJEKTIF:
${Array.from({length:jumlahObjektif},(_,i)=>'• [Tulis objektif pembelajaran '+(i+1)+' '+arahanObjektif+']').join('\n')}

SET INDUKSI:
• ${labelInduksi}: [Tulis aktiviti]

LANGKAH:
• ${labelAktiviti} 1: [Tulis aktiviti]
• ${labelAktiviti} 2: [Tulis aktiviti]
• ${labelAktiviti} 3: [Tulis aktiviti]

PENUTUP:
• ${labelPenutup}: [Tulis aktiviti]`;

    allPrompts.push(promptBody);
  });

  return allPrompts.join("\n\n---\n\n") || "⚠ Tiada RPH lengkap (SK/SP diisi) dikesan untuk dijana.";
}


// Nama fungsi MASTER dikekalkan bagi keserasian dengan execCore.
function AutoBaikiSemua8RPH_Menengah_Final(){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  const days=PRA_DAYS.map(day=>ss.getSheetByName(day)).filter(Boolean);
  if(!days.length)throw Error('Tiada tab harian.');
  const {master,tabs}=sumberIndukPRA_();
  if(master && master.getId()===ss.getId())throw Error('Pilih Mastercopy PRA yang berasingan.');
  const shifted=!ss.getSheetByName('AHAD')&&!!ss.getSheetByName('JUMAAT');
  const jobs=days.map(s=>{
    const idx=PRA_DAYS.indexOf(s.getName())-(shifted?1:0);
    const ref=tabs[idx];
    if(!ref)throw Error('Tiada tab induk sepadan untuk '+s.getName()+'. Semak pilihan Kumpulan A atau B.');
    const exact=s.getName()===ref.getName();
    [s,ref].filter(Boolean).forEach(x=>{
      if(x.getMaxRows()<207||x.getMaxColumns()<134)throw Error('Semak saiz tab PRA '+x.getName()+' hingga ED207.');
    });
    return {s,ref,first:exact?1:7};
  });
  const active=ss.getActiveSheet();
  try{
    jobs.forEach(({s,ref,first})=>{
      if(ref){
        const dest=s.getRange(1,1,207,12), right=s.getRange('B7').getHorizontalAlignment()==='right';
        const merged=ref.getRange(1,1,207,12).getMergedRanges();
        const wanted=new Set(merged.map(m=>m.getA1Notation()));
        const current=dest.getMergedRanges(), existing=new Set(current.map(m=>m.getA1Notation()));
        const vals=dest.getValues(), forms=dest.getFormulas();
        merged.concat(current).forEach(m=>{if(m.getLastRow()>207||m.getLastColumn()>12)throw Error('Cantuman di luar A1:L207. Semak templat PRA.');});
        const missing=merged.filter(m=>!existing.has(m.getA1Notation()));
        missing.forEach(m=>{
          for(let r=m.getRow();r<=m.getLastRow();r++)for(let c=m.getColumn();c<=m.getLastColumn();c++){
            if((r!==m.getRow()||c!==m.getColumn())&&(vals[r-1][c-1]!==''||forms[r-1][c-1]))throw Error('Cantuman bertindih dengan isi guru di '+s.getName()+' '+m.getA1Notation());
          }
        });
        const temp=ref.copyTo(ss);
        try{
          temp.hideSheet();
          current.filter(m=>!wanted.has(m.getA1Notation())).forEach(m=>m.breakApart());
          temp.getRange(1,1,207,12).copyTo(dest,SpreadsheetApp.CopyPasteType.PASTE_FORMAT,false);
          missing.forEach(m=>{const range=s.getRange(m.getA1Notation());if(!range.isPartOfMerge())range.merge();});
          if(right)s.getRange('B7:K207').setHorizontalAlignment('right');
        }finally{ss.deleteSheet(temp);}
        const source=ref.getRange(first,1,208-first,134).getFormulas();
        const target=s.getRange(first,1,208-first,134), old=target.getFormulas(), content=target.getValues();
        source.forEach((row,r)=>row.forEach((f,c)=>{
          if(f&&old[r][c]!==f&&(old[r][c]||content[r][c]===''))s.getRange(first+r,c+1).setFormula(f);
        }));
      }
      dropdownPRA_(s);
    });
    SpreadsheetApp.flush();
  } finally {active.activate();}
  return 'Format, cantuman, formula dan dropdown PRA dipulihkan'+' ('+days.length+' hari).';
}

function panggilPRA(nama,args){
  const fungsi={
    semakMastercopyPRA,
    AutoBaikiSemua8RPH_Menengah_Final,
    KANAN,
    KIRI,
    PanduanCaraBina01,
    PanduanCaraBina02,
    autoKesanDanHideHarian,
    binaSalinanMingguSeterusnya,
    dapatkanInfoFailDanLokasi,
    dapatkanPilihanGCUser,
    generateKumpA,
    generateKumpB,
    generatePromptsSelected,
    getClassroomTopics,
    getCurrentSheetUrl,
    getRPHStatus,
    getStudentCourses,
    getStudentTopicsAndWork,
    getTeacherCourses,
    importRPHStrict,
    infoLink,
    janaAssignmentSetahun,
    janaCetakanPDF,
    kawalanTS25,
    padamRPHKhas,
    paparSemua7Hari,
    urusBaris,
    rapatkanObjektifPRA,
    senaraiFolderSimpanan,
    simpanPilihanGCUser
  };
  if(!Object.prototype.hasOwnProperty.call(fungsi,nama)||!Array.isArray(args))throw Error('Permintaan PRA tidak sah.');
  return fungsi[nama].apply(null,args);
}
