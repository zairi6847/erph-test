/**
 * =================================================================
 * TERAS SKRIP e-RPH (GABUNGAN AI e-RPH + GOOGLE CLASSROOM)
 * =================================================================
 */
var MASTER_TEMPLATE_ID = "1eDtrypcDM9LCfQmGdm22XS_OFZlde9FROkskuoD4gys";

function getCurrentSheetUrl() {
  return SpreadsheetApp.getActiveSpreadsheet().getUrl();
}

/**
 * 1. FUNGSI SEMBUNYI KOSONG & TS25 (DINAMIK & SELAMAT)
 */
function autoKesanDanHideHarian() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var days = ["AHAD", "ISNIN", "SELASA", "RABU", "KHAMIS", "JUMAAT", "SABTU"];
  var slotStartRows = [7, 38, 69, 100, 131, 162, 193, 224];
  var ts25Rows = [26, 57, 88, 119, 150, 181, 212, 243];

  days.forEach(function(dayName) {
    var sheet = ss.getSheetByName(dayName);
    if (!sheet) return;

    var maxR = sheet.getMaxRows();

    if (maxR >= 7) {
      sheet.showRows(7, maxR - 6);
    }

    ts25Rows.forEach(function(row) {
      if (maxR >= row + 2) {
        sheet.hideRows(row, 3);
      }
    });

    var dataI = sheet.getRange("I1:I4").getValues();
    var dataK = sheet.getRange("K1:K4").getValues();
    var subjects = [...dataI.flat(), ...dataK.flat()];

    subjects.forEach(function(sub, idx) {
      var subName = sub.toString().trim().toUpperCase();
      if (subName === "" || subName === "TIADA" || subName === "-" || subName === "0") {
        var startR = slotStartRows[idx];
        if (maxR >= startR) {
          var hideCount = Math.min(31, maxR - startR + 1);
          sheet.hideRows(startR, hideCount);
        }
      }
    });

    if (maxR >= 255) {
      var numRowsToHide = Math.min(2930, maxR - 254);
      sheet.hideRows(255, numRowsToHide);
    }
  });

  SpreadsheetApp.flush();
  try { ss.getActiveSheet().getRange("A5").activate(); } catch (e) {}
  return "✅ RPH Kosong dan ruangan TS25 telah berjaya disembunyikan.";
}

/**
 * 2. FUNGSI PAPAR SEMUA RPH
 */
function paparSemua7Hari() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var days = ["AHAD", "ISNIN", "SELASA", "RABU", "KHAMIS", "JUMAAT", "SABTU"];
  var ts25Rows = [26, 57, 88, 119, 150, 181, 212, 243];

  days.forEach(function(day) {
    var sheet = ss.getSheetByName(day);
    if (!sheet) return;

    var maxR = sheet.getMaxRows();

    if (maxR >= 7) {
      sheet.showRows(7, Math.min(248, maxR - 6));
    }

    ts25Rows.forEach(function(row) {
      if (maxR >= row + 2) {
        sheet.hideRows(row, 3);
      }
    });

    if (maxR >= 255) {
      var numRowsToHide = Math.min(2930, maxR - 254);
      sheet.hideRows(255, numRowsToHide);
    }
  });

  SpreadsheetApp.flush();
  try { ss.getActiveSheet().getRange("A5").activate(); } catch (e) {}
  return "✅ Semua RPH dipaparkan (Ruangan TS25 kekal disembunyikan).";
}

/**
 * 3. FUNGSI KAWALAN TS25 (TOGGLE)
 */
function kawalanTS25(tindakan) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var days = ["AHAD", "ISNIN", "SELASA", "RABU", "KHAMIS", "JUMAAT", "SABTU"];
  var ts25Rows = [26, 57, 88, 119, 150, 181, 212, 243];

  days.forEach(function(dayName) {
    var sheet = ss.getSheetByName(dayName);
    if (!sheet) return;

    var maxR = sheet.getMaxRows();
    var dataI = sheet.getRange("I1:I4").getValues();
    var dataK = sheet.getRange("K1:K4").getValues();
    var subjects = [...dataI.flat(), ...dataK.flat()];

    subjects.forEach(function(sub, idx) {
      var subName = sub.toString().trim().toUpperCase();
      var startRowTS = ts25Rows[idx];

      if (maxR >= startRowTS + 2) {
        if (tindakan === "sembunyi") {
          sheet.hideRows(startRowTS, 3);
        } else if (tindakan === "papar") {
          if (subName !== "" && subName !== "TIADA" && subName !== "-" && subName !== "0") {
            sheet.showRows(startRowTS, 3);
          }
        }
      }
    });
  });

  SpreadsheetApp.flush();
  return tindakan === "sembunyi" ? "✅ TS25 Disembunyikan." : "✅ TS25 Dipaparkan untuk RPH aktif.";
}

/**
 * 4. LOGIK AUTO-SCAN LAJU (BATCH READ)
 */
function getRPHStatus() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var days = ["AHAD", "ISNIN", "SELASA", "RABU", "KHAMIS", "JUMAAT", "SABTU"];
  var todayIdx = new Date().getDay();
  var todayName = days[todayIdx];

  var activeRPH = [];
  var countToday = 0;
  var countTotal = 0;

  days.forEach(function(day) {
    var sheet = ss.getSheetByName(day);
    if (sheet) {
      var maxR = sheet.getMaxRows();
      if (maxR < 231) return;

      var data = sheet.getRange("B7:K231").getValues();
      var slotOffsets = [0, 31, 62, 93, 124, 155, 186, 217];

      slotOffsets.forEach(function(offset, index) {
        var subjek = data[offset][8];
        var namaKelas = data[offset][0];

        var skRow1 = data[offset + 7] ? data[offset + 7].join("").trim() : "";
        var skRow2 = data[offset + 8] ? data[offset + 8].join("").trim() : "";
        var skGabung = skRow1 + skRow2;

        if (subjek && subjek.toString().trim() !== "" && subjek.toString().toUpperCase() !== "TIADA" && skGabung !== "") {
          countTotal++;
          if (day === todayName) countToday++;
          var labelText = "RPH " + (index + 1) + " : " + subjek.toString().toUpperCase();
          if (namaKelas) labelText += " (" + namaKelas.toString().toUpperCase() + ")";
          activeRPH.push({ day: day, label: labelText, id: day + "|" + (index + 1) });
        }
      });
    }
  });

  return { list: activeRPH, todayName: todayName, countToday: countToday, countTotal: countTotal };
}

/**
 * 5. FUNGSI IMPORT RPH DARI AI KE SHEET
 */
function importRPHStrict(content) {
  content = content.replace(/```[a-z]*/gi, "").replace(/```/g, "");
  content = content.replace(/\*\*/g, "").replace(/__/g, "");
  content = content.replace(/^#+\s*/gm, "");

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var positions = {
    1: { objStart: 22, kjStart: 26, act: "B29", ranges: ['B22:K25', 'B26:K28', 'B29:K31'] },
    2: { objStart: 53, kjStart: 57, act: "B60", ranges: ['B53:K56', 'B57:K59', 'B60:K62'] },
    3: { objStart: 84, kjStart: 88, act: "B91", ranges: ['B84:K87', 'B88:K90', 'B91:K93'] },
    4: { objStart: 115, kjStart: 119, act: "B122", ranges: ['B115:K118', 'B119:K121', 'B122:K124'] },
    5: { objStart: 146, kjStart: 150, act: "B153", ranges: ['B146:K149', 'B150:K152', 'B153:K155'] },
    6: { objStart: 177, kjStart: 181, act: "B184", ranges: ['B177:K180', 'B181:K183', 'B184:K186'] },
    7: { objStart: 208, kjStart: 212, act: "B215", ranges: ['B208:K211', 'B212:K214', 'B215:K217'] },
    8: { objStart: 239, kjStart: 243, act: "B246", ranges: ['B239:K242', 'B243:K245', 'B246:K248'] }
  };

  var rawBlocks = content.split(/===\s*RPH\s*(\d+)\s*===/i);
  var currentDay = "";

  if (rawBlocks.length <= 1) {
    throw new Error("Gagal mengecam struktur RPH. Sila pastikan format '=== RPH X ===' wujud.");
  }

  for (var i = 1; i < rawBlocks.length; i += 2) {
    var rphNum = parseInt(rawBlocks[i], 10);
    var blockContent = rawBlocks[i + 1];
    var preamble = rawBlocks[i - 1];

    var dayMatch = preamble.match(/DATA UNTUK HARI:\s*([A-Z]+)/i);
    if (dayMatch) { currentDay = dayMatch[1].toUpperCase().trim(); }
    if (!currentDay) { currentDay = ss.getActiveSheet().getName(); }

    var sheet = ss.getSheetByName(currentDay);
    if (!sheet) continue;
    var pos = positions[rphNum];
    if (!pos) continue;

    sheet.getRangeList(pos.ranges).clearContent();
    var parsed = parseRPHStrict(blockContent);

    if (parsed.obj) {
      var objLines = parsed.obj.split("\n").filter(String);
      objLines.slice(0, 4).forEach(function(line, idx) { sheet.getRange("B" + (pos.objStart + idx)).setValue(line.trim()); });
    }
    if (parsed.kj) {
      var kjLines = parsed.kj.split("\n").filter(String);
      kjLines.slice(0, 3).forEach(function(line, idx) { sheet.getRange("B" + (pos.kjStart + idx)).setValue(line.trim()); });
    }

    var activityParts = [parsed.induksi, parsed.langkah, parsed.penutup].filter(Boolean);
    var activityText = activityParts.join("\n").trim();
    if (activityText) { sheet.getRange(pos.act).setValue(activityText); }
  }
}

function parseRPHStrict(text) {
  var lines = text.split(/\n/);
  var res = { obj: "", kj: "", induksi: "", langkah: "", penutup: "" };
  var currentSection = null;

  lines.forEach(function(l) {
    var line = l.trim();
    if (!line) return;
    if (line.startsWith("--") || line.startsWith("==") || line.includes("DATA UNTUK HARI:")) return;

    var cleanLine = line.replace(/[\u200B-\u200D\uFEFF]/g, '').replace(/^[\s•\*\-\–\—\#\◦\○\▪\▫\‣\⁃]+/, "").replace(/^o\s+/i, "").trim();
    if (!cleanLine) return;

    var keyCheck = cleanLine.toUpperCase().replace(/[^A-Z]/g, '');
    if (keyCheck === "LANGKAH" || keyCheck === "LANGKAHLANGKAH" || keyCheck === "AKTIVITI" || keyCheck === "STEPS" || keyCheck === "STEP" || keyCheck === "PROCEDURE" || keyCheck === "PROCEDURES") {
      currentSection = "langkah";
      return;
    }
    if (cleanLine === "لڠكه" || cleanLine === "لڠكه:" || cleanLine === "الخطوة" || cleanLine === "الخطوة:" || cleanLine === "步骤" || cleanLine === "步骤:" || cleanLine === "படி" || cleanLine === "படி:") {
      currentSection = "langkah";
      return;
    }

    var headerCheck = cleanLine.replace(/:\s*$/, "").trim();

    if (/^(OBJEKTIF(\s+PEMBELAJARAN)?|STANDARD\s+PAMBALAJALAN|اوبجيكتيف|هدف|OBJECTIVES?|LEARNING\s+OBJECTIVES?)$/i.test(headerCheck)) {
      currentSection = "obj"; return;
    }
    if (/^(KRITERIA(\s+KEJAYAAN)?|كريتيريا|معايير|SUCCESS\s+CRITERIA)$/i.test(headerCheck)) {
      currentSection = "kj"; return;
    }
    if (/^(SET\s*INDUKSI|INDUKSI|سيت اندوكسي|المقدمة|SET\s*INDUCTION|INTRODUCTION|PRE-LESSON|PRE\s*LESSON|导入|அறிமுகம்)$/i.test(headerCheck)) {
      currentSection = "induksi"; return;
    }
    if (/^(PENUTUP|ڤنوتوڤ|الخاتمة|CLOSURE|CONCLUSION|POST-LESSON|POST\s*LESSON|结语|முடிவுரை)$/i.test(headerCheck)) {
      currentSection = "penutup"; return;
    }

    if (/^(SET\s*INDUKSI|INDUKSI|سيت اندوكسي|المقدمة|SET\s*INDUCTION|INTRODUCTION|PRE-LESSON|PRE\s*LESSON|导入|அறிமுகம்)\s*:/i.test(cleanLine)) {
      currentSection = "induksi";
    } else if (/^(Langkah|Step|لڠكه|الخطوة|步骤|படி|Étape|ステップ|Singkang|Kosimbahan)\s*[\d١٢٣٤٥٦٧٨٩٠]+/i.test(cleanLine)) {
      currentSection = "langkah";
    } else if (/^(PENUTUP|ڤنوتوڤ|الخاتمة|CLOSURE|CONCLUSION|POST-LESSON|POST\s*LESSON|结语|முடிவுரை)\s*:/i.test(cleanLine)) {
      currentSection = "penutup";
    }

    if (currentSection) {
      if (currentSection === "obj") {
        cleanLine = cleanLine.replace(/^(?:Pada|Di|By\s+the|At\s+the)\s+(?:akhir|end)\s+(?:pembelajaran|pengajaran.*?|pdpc|pdp|pelajaran|sesi.*?|of\s+the\s+lesson)\s*,?\s*/i, "").trim();
        if (cleanLine.length > 0) cleanLine = cleanLine.charAt(0).toUpperCase() + cleanLine.slice(1);
      }

      if (currentSection === "induksi") {
        cleanLine = cleanLine.replace(/^(?:SET\s*INDUKSI|INDUKSI|سيت اندوكسي|المقدمة|SET\s*INDUCTION|INTRODUCTION|PRE-LESSON|PRE\s*LESSON|导入|அறிமுகம்)\s*[:-]?\s*/i, "").trim();
        if (cleanLine.length > 0) cleanLine = cleanLine.charAt(0).toUpperCase() + cleanLine.slice(1);
      } else if (currentSection === "penutup") {
        cleanLine = cleanLine.replace(/^(?:PENUTUP|ڤنوتوڤ|الخاتمة|CLOSURE|CONCLUSION|POST-LESSON|POST\s*LESSON|结语|முடிவுரை)\s*[:-]?\s*/i, "").trim();
        if (cleanLine.length > 0) cleanLine = cleanLine.charAt(0).toUpperCase() + cleanLine.slice(1);
      }

      if (res[currentSection] && /:\s*$/.test(res[currentSection])) {
        res[currentSection] = res[currentSection].replace(/:\s*$/, ": ") + cleanLine;
        return;
      }

      if (cleanLine.length === 0) return;

      var formattedLine = "• " + cleanLine;
      res[currentSection] += (res[currentSection] ? "\n" : "") + formattedLine;
    }
  });
  return res;
}

/**
 * 6. FUNGSI PADAM KANDUNGAN RPH
 */
function padamRPHKhas(selectedIds, jenisPemadaman) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var countPadam = 0;

  selectedIds.forEach(function(idString) {
    var parts = idString.split("|");
    var day = parts[0];
    var slotIdx = parseInt(parts[1], 10) - 1;
    var sheet = ss.getSheetByName(day);
    if (!sheet) return;

    var offset = slotIdx * 31;
    var rangesToClear = [];
    var rTajuk = "B" + (9 + offset) + ":K" + (11 + offset);
    var rSK_SP = "B" + (13 + offset) + ":K" + (20 + offset);
    var rHasil = "B" + (22 + offset) + ":K" + (31 + offset);
    var rAktiviti = "B" + (29 + offset) + ":K" + (31 + offset);

    if (jenisPemadaman === "semua") { rangesToClear.push(rTajuk, rSK_SP, rHasil); }
    else if (jenisPemadaman === "ai_sahaja" || jenisPemadaman === "hasil") { rangesToClear.push(rHasil); }
    else if (jenisPemadaman === "sk_sp") { rangesToClear.push(rSK_SP); }
    else if (jenisPemadaman === "tajuk") { rangesToClear.push(rTajuk); }
    else if (jenisPemadaman === "Aktiviti") { rangesToClear.push(rAktiviti); }

    if (rangesToClear.length > 0) {
      sheet.getRangeList(rangesToClear).clearContent();
      countPadam++;
    }
  });
  return countPadam;
}

function PadamRPH() {
  var s = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var ranges = ['B9:K11','B13:K20','B22:K31','B40:K42','B44:K51','B53:K62','B71:K73','B75:K82','B84:K93','B102:K104','B106:K113','B115:K124','B133:K135','B137:K144','B146:K155','B164:K166','B168:K175','B177:K186','B195:K197','B199:K206','B208:K217','B226:K228','B230:K237','B239:K248'];
  s.getRangeList(ranges).clearContent();
}

/**
 * 7. FUNGSI CETAK PDF
 */
function janaCetakanPDF(selectedIds) {
  if (!selectedIds || selectedIds.length === 0) {
    throw new Error("Sila tandakan RPH untuk dijana.");
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ssId = ss.getId();

  var tempFile = DriveApp.getFileById(ssId).makeCopy("Temp_eRPH_Cetak");
  var tempSSId = tempFile.getId();
  var tempSS = SpreadsheetApp.openById(tempSSId);

  var days = ["AHAD", "ISNIN", "SELASA", "RABU", "KHAMIS", "JUMAAT", "SABTU"];
  var selectedByDay = {};

  selectedIds.forEach(function(idString) {
    var parts = idString.split("|");
    var day = parts[0], slotIdx = parseInt(parts[1], 10) - 1;
    if (!selectedByDay[day]) selectedByDay[day] = [];
    selectedByDay[day].push(slotIdx);
  });

  var firstSelectedDayName = Object.keys(selectedByDay)[0];
  if (firstSelectedDayName) tempSS.getSheetByName(firstSelectedDayName).activate();

  var allSheets = tempSS.getSheets();
  allSheets.forEach(function(sheet) {
    var name = sheet.getName();

    if (days.indexOf(name) > -1 && selectedByDay[name]) {
      var maxR = sheet.getMaxRows();
      if (maxR >= 7) sheet.hideRows(7, maxR - 6);

      if (maxR >= 255) {
        sheet.deleteRows(255, maxR - 254);
      }

      selectedByDay[name].forEach(function(slotIdx) {
        var startR = 7 + (slotIdx * 31);
        if (maxR >= startR) {
          var showCount = Math.min(31, maxR - startR + 1);
          sheet.showRows(startR, showCount);
        }
      });
    } else {
      sheet.hideSheet();
    }
  });

  SpreadsheetApp.flush();

  var url = "https://docs.google.com/spreadsheets/d/" + tempSSId + "/export?exportFormat=pdf&format=pdf" +
            "&size=A4&portrait=true&fitw=true&top_margin=0.5&bottom_margin=0.5&left_margin=0.5&right_margin=0.5" +
            "&sheetnames=false&printtitle=false&pagenumbers=false&gridlines=false&fzr=false&printnotes=false";

  var token = ScriptApp.getOAuthToken();
  var response;

  try {
    response = UrlFetchApp.fetch(url, {
      headers: { 'Authorization': 'Bearer ' + token },
      muteHttpExceptions: true
    });
  } catch (error) {
    tempFile.setTrashed(true);
    throw new Error("Ralat penjanaan PDF: " + error.message);
  }

  tempFile.setTrashed(true);

  if (response.getResponseCode() !== 200) {
    throw new Error("Gagal memuat turun PDF dari pelayan Google.");
  }

  return Utilities.base64Encode(response.getBlob().getBytes());
}

/**
 * 8. FUNGSI JAJARAN & PAUTAN PANDUAN
 */
function KIRI() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  sheet.hideColumns(12);
  sheet.showColumns(1);
  sheet.getRange('B7:K254').setHorizontalAlignment('left');
  sheet.getRange('E7').activate();
  return "✅ Jajaran BM / BI diatur ke sebelah Kiri.";
}

function KANAN() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  sheet.hideColumns(1);
  sheet.showColumns(12);
  sheet.getRange('B7:K254').setHorizontalAlignment('right');
  sheet.getRange('E7').activate();
  return "✅ Jajaran Jawi / Arab diatur ke sebelah Kanan.";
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
function generatePromptsSelected(selectedIds, notaCikgu, bilObjektif) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var allPrompts = [];
  var jumlahObjektif = bilObjektif || "3";

  selectedIds.forEach(function(idString) {
    var parts = idString.split("|");
    var day = parts[0];
    var slotIdx = parseInt(parts[1], 10) - 1;
    var sheet = ss.getSheetByName(day);
    if (!sheet) return;

    var rphBlocks = [
      { tajuk: "B9:K13",    sk: "B14:K15",   sp: "B16:K20",   barisSubjek: 7 },
      { tajuk: "B40:K44",   sk: "B45:K46",   sp: "B47:K51",   barisSubjek: 38 },
      { tajuk: "B71:K75",   sk: "B76:K77",   sp: "B78:K82",   barisSubjek: 69 },
      { tajuk: "B102:K106", sk: "B107:K108", sp: "B109:K113", barisSubjek: 100 },
      { tajuk: "B133:K137", sk: "B138:K139", sp: "B140:K144", barisSubjek: 131 },
      { tajuk: "B164:K168", sk: "B169:K170", sp: "B171:K175", barisSubjek: 162 },
      { tajuk: "B195:K199", sk: "B200:K201", sp: "B202:K206", barisSubjek: 193 },
      { tajuk: "B226:K230", sk: "B231:K232", sp: "B233:K237", barisSubjek: 224 }
    ];

    var rph = rphBlocks[slotIdx];
    var tajuk = sheet.getRange(rph.tajuk).getValues().flat().filter(String).join(" ");
    var sk    = sheet.getRange(rph.sk).getValues().flat().filter(String).join(" ");
    var sp    = sheet.getRange(rph.sp).getValues().flat().filter(String).join(" ");

    if (!sk && !sp) return;

    var valSubjek = sheet.getRange("J" + rph.barisSubjek).getValue();
    var namaSubjekUpper = valSubjek ? valSubjek.toString().toUpperCase().trim() : "";
    var teksGabung = tajuk + " " + sk + " " + sp;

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
    } else if (["BIOLOGY", "ENGLISH", "BITE", "ICT", "CHEMISTRY", "ADDITIONAL MATHEMATICS", "MATHEMATICS", "SCIENCE", "PHYSICS", "FIZIK DLP", "MATEMATIK TEKNIKAL", "LITERATURE", "MANAGEMENT MATHEMATICS", "LADIES GARMENT", "DLP"].some(k => namaSubjekUpper.includes(k)) || namaSubjekUpper.includes("CEFR")) {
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
TAJUK: ${tajuk}
SK: ${sk}
SP: ${sp}
BAHASA ISI: ${bahasaIsi}
NOTA: ${notaCikgu || "Tiada"}

ARAHAN PENTING:
- AMARAN: Jika mesej terpotong, tekan butang "Continue generating". JANGAN hilangkan struktur "=== DATA UNTUK HARI: [HARI] ===" pada RPH seterusnya.
- Output mesti bermula dengan === DATA UNTUK HARI: ${day} === diikuti === RPH ${slotIdx + 1} ===.
- Ikut format ini 100% tanpa ubah susunan.
- PENTING: Heading/Tajuk Utama seperti (OBJEKTIF, KRITERIA KEJAYAAN, SET INDUKSI, LANGKAH, PENUTUP) MESTI dikekalkan ejaannya dalam RUMI/Bahasa Melayu sepenuhnya supaya sistem dapat memprosesnya. JANGAN terjemah heading utama ini.
- HANYA huraian isi di bawah heading sahaja yang wajib dijana dalam ${bahasaIsi}.
${arahanBahasa}
${arahanTambahan}

FORMAT WAJIB:
OBJEKTIF:
• [Tulis ${jumlahObjektif} objektif pembelajaran ${arahanObjektif}]

KRITERIA KEJAYAAN:
• [Tulis kriteria kejayaan pertama - Aras Rendah]
• [Tulis kriteria kejayaan kedua - Aras Sederhana]
• [Tulis kriteria kejayaan ketiga - Aras Tinggi]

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

/**
 * 10. BAIK PULIH PENUH TAPAK RPH (FORMAT GARISAN + MERGE CELL + FORMULA + DROPDOWN)
 *     - Tidak memadam teks/isi RPH yang telah ditaip oleh guru.
 */
function AutoBaikiSemua8RPH_Menengah_Final() {
  if (!MASTER_TEMPLATE_ID) {
    throw new Error("ID Mastercopy belum ditetapkan dalam core_gs.js (MASTER_TEMPLATE_ID).");
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var activeSheetBefore = ss.getActiveSheet();
  var masterSS;
  try {
    masterSS = SpreadsheetApp.openById(MASTER_TEMPLATE_ID);
  } catch (e) {
    throw new Error("Gagal membuka fail Mastercopy. Pastikan ID tepat dan dikongsi sebagai Viewer. (" + e.message + ")");
  }

  var senaraiHari = ["AHAD", "ISNIN", "SELASA", "RABU", "KHAMIS", "JUMAAT", "SABTU"];
  var targetColOffsets = [
    { key: "B", offset: 0 },
    { key: "E", offset: 3 },
    { key: "I", offset: 7 }
  ];

  var RPHConfig = [
    { startRow: 7,   sourceCols: ["P","Q","R","S","T","U","V","W","X","Y","Z","AA","AB","AC","AD","AE","AF","AG"] },
    { startRow: 38,  sourceCols: ["AI","AJ","AK","AL","AM","AN","AO","AP","AQ","AR","AS","AT","AU","AV","AW","AX","AY","AZ"] },
    { startRow: 69,  sourceCols: ["BB","BC","BD","BE","BF","BG","BH","BI","BJ","BK","BL","BM","BN","BO","BP","BQ","BR","BS"] },
    { startRow: 100, sourceCols: ["BU","BV","BW","BX","BY","BZ","CA","CB","CC","CD","CE","CF","CG","CH","CI","CJ","CK","CL"] },
    { startRow: 131, sourceCols: ["CN","CO","CP","CQ","CR","CS","CT","CU","CV","CW","CX","CY","CZ","DA","DB","DC","DD","DE"] },
    { startRow: 162, sourceCols: ["DG","DH","DI","DJ","DK","DL","DM","DN","DO","DP","DQ","DR","DS","DT","DU","DV","DW","DX"] },
    { startRow: 193, sourceCols: ["DZ","EA","EB","EC","ED","EE","EF","EG","EH","EI","EJ","EK","EL","EM","EN","EO","EP","EQ"] },
    { startRow: 224, sourceCols: ["ES","ET","EU","EV","EW","EX","EY","EZ","FA","FB","FC","FD","FE","FF","FG","FH","FI","FJ"] }
  ];

  var mapping = [
    { row: 9,  src: { B: 0,  E: 0,  I: 0  } },
    { row: 10, src: { B: 8,  E: 8,  I: 8  } },
    { row: 11, src: { B: 9,  E: 9,  I: 9  } },
    { row: 13, src: { B: 1,  E: 1,  I: 1  } },
    { row: 14, src: { B: 2,  E: 3,  I: 4  } },
    { row: 15, src: { B: 2,  E: 3,  I: 4  } },
    { row: 16, src: { B: 5,  E: 6,  I: 7  } },
    { row: 17, src: { B: 5,  E: 6,  I: 7  } },
    { row: 18, src: { B: 5,  E: 6,  I: 7  } },
    { row: 19, src: { B: 10, E: 10, I: 10 } },
    { row: 20, src: { B: 11, E: 11, I: 11 } },
    { row: 22, src: { B: 12, E: 12, I: 12 } },
    { row: 23, src: { B: 13, E: 13, I: 13 } },
    { row: 24, src: { B: 14, E: 14, I: 14 } },
    { row: 25, src: { B: 15, E: 15, I: 15 } },
    { row: 29, src: { B: 16, E: 16, I: 16 } },
    { row: 30, src: { B: 17, E: 17, I: 17 } },
    { row: 31, src: { B: 17, E: 17, I: 17 } }
  ];

  var fallbackMasterSheet = null;
  for (var i = 0; i < senaraiHari.length; i++) {
    var s = masterSS.getSheetByName(senaraiHari[i]);
    if (s) {
      fallbackMasterSheet = s;
      break;
    }
  }
  if (!fallbackMasterSheet) {
    throw new Error("Tiada helaian harian (AHAD-SABTU) ditemui dalam fail Mastercopy.");
  }

  var kiraanSheet = 0;
  var jumlahMergeDibaiki = 0;
  var jumlahFormulaDibaiki = 0;

  // Salin 1 helaian Mastercopy sementara (tersembunyi) untuk menyalin format garisan/warna/fon/merge melalui PASTE_FORMAT
  var tempFormatSheet = null;
  try {
    tempFormatSheet = fallbackMasterSheet.copyTo(ss);
    tempFormatSheet.hideSheet();

    var formatMaxRow = Math.min(tempFormatSheet.getMaxRows(), 254);
    var tempFormatRange = tempFormatSheet.getRange(1, 1, formatMaxRow, 12);
    var masterFormatMerges = tempFormatRange.getMergedRanges();
    var masterMergeMap = {};
    masterFormatMerges.forEach(function(m) { masterMergeMap[m.getA1Notation()] = true; });

    senaraiHari.forEach(function(hari) {
      var sheet = ss.getSheetByName(hari);
      if (!sheet) return;
      kiraanSheet++;

      var exactMaster = masterSS.getSheetByName(hari);
      var isExactDay = Boolean(exactMaster);
      var masterSheet = exactMaster || fallbackMasterSheet;

      var targetMaxRow = Math.min(masterSheet.getMaxRows(), formatMaxRow);
      if (sheet.getMaxRows() < targetMaxRow) {
        sheet.insertRowsAfter(sheet.getMaxRows(), targetMaxRow - sheet.getMaxRows());
      }

      // Kesan jika helaian ini sedang menggunakan jajaran kanan (Jawi / Arab)
      var isJawiRight = (sheet.getRange("B7").getHorizontalAlignment() === "right");

      // A. BAIK PULIH FORMAT GARISAN, WARNA, FON & MERGE CELL (KOLUM A:L) TANPA PADAM ISI GURU
      var userFullVisRange = sheet.getRange(1, 1, targetMaxRow, 12);
      var userMerges = userFullVisRange.getMergedRanges();
      var userMergeMap = {};

      // Leraikan merge yang rosak dahulu supaya PASTE_FORMAT tidak bertindih
      userMerges.forEach(function(m) {
        var a1 = m.getA1Notation();
        userMergeMap[a1] = true;
        if (!masterMergeMap[a1]) {
          m.breakApart();
          jumlahMergeDibaiki++;
        }
      });

      masterFormatMerges.forEach(function(m) {
        var a1 = m.getA1Notation();
        if (!userMergeMap[a1]) jumlahMergeDibaiki++;
      });

      // Tampal format asal Mastercopy (garisan border, warna latar, fon, wrap & merge cell)
      tempFormatSheet.getRange(1, 1, targetMaxRow, 12)
        .copyTo(userFullVisRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);

      // Kekalkan jajaran kanan bagi subjek Jawi / Arab jika sudah diaktifkan sebelum ini
      if (isJawiRight && targetMaxRow >= 254) {
        sheet.getRange("B7:K254").setHorizontalAlignment("right");
      }

      // B. BAIK PULIH FORMULA PAPARAN RPH (KOLUM A:L) TANPA PADAM ISI GURU
      var startRow = isExactDay ? 1 : 7;
      var rowCount = targetMaxRow - startRow + 1;
      var masterVisRange = masterSheet.getRange(startRow, 1, rowCount, 12);
      var userVisRange = sheet.getRange(startRow, 1, rowCount, 12);

      var masterVisForms = masterVisRange.getFormulas();
      var userVisForms = userVisRange.getFormulas();

      for (var r = 0; r < rowCount; r++) {
        var c = 0;
        while (c < 12) {
          if (masterVisForms[r][c] && userVisForms[r][c] !== masterVisForms[r][c]) {
            var runStart = c;
            var runForms = [];
            while (c < 12 && masterVisForms[r][c] && userVisForms[r][c] !== masterVisForms[r][c]) {
              runForms.push(masterVisForms[r][c]);
              c++;
            }
            sheet.getRange(startRow + r, runStart + 1, 1, runForms.length).setFormulas([runForms]);
            jumlahFormulaDibaiki += runForms.length;
          } else {
            c++;
          }
        }
      }

      // C. BAIK PULIH FORMULA KOLUM PEMBANTU DROPDOWN (KOLUM M HINGGA FJ)
      var maxCol = Math.min(sheet.getMaxColumns(), masterSheet.getMaxColumns());
      if (maxCol >= 13) {
        var helperWidth = maxCol - 12;
        var masterHelpRange = masterSheet.getRange(startRow, 13, rowCount, helperWidth);
        var userHelpRange = sheet.getRange(startRow, 13, rowCount, helperWidth);

        var mHelpForms = masterHelpRange.getFormulas();
        var uHelpForms = userHelpRange.getFormulas();
        var uHelpDisp = userHelpRange.getDisplayValues();

        for (var colIdx = 0; colIdx < helperWidth; colIdx++) {
          var firstFormulaRow = -1;
          var perluBaikiKolum = false;

          for (var rr = 0; rr < rowCount; rr++) {
            var mf = mHelpForms[rr][colIdx];
            var uf = uHelpForms[rr][colIdx];
            if (mf && firstFormulaRow === -1) firstFormulaRow = rr;
            if (mf !== uf) perluBaikiKolum = true;
            if (uHelpDisp[rr][colIdx] === "#REF!" || uHelpDisp[rr][colIdx] === "#NAME?") {
              perluBaikiKolum = true;
            }
          }

          if (firstFormulaRow !== -1 && perluBaikiKolum) {
            var colNum = 13 + colIdx;
            var patchStartRow = startRow + firstFormulaRow;
            var patchCount = rowCount - firstFormulaRow;
            var colForms2D = [];

            for (var rp = firstFormulaRow; rp < rowCount; rp++) {
              colForms2D.push([mHelpForms[rp][colIdx]]);
              if (mHelpForms[rp][colIdx]) jumlahFormulaDibaiki++;
            }

            var colRange = sheet.getRange(patchStartRow, colNum, patchCount, 1);
            colRange.clearContent();
            colRange.setFormulas(colForms2D);
          }
        }
      }

      // D. BAIK PULIH DROPDOWN (DATA VALIDATION B7:I254 SECARA BATCH)
      if (sheet.getMaxRows() >= 254) {
        var dvRange = sheet.getRange(7, 2, 248, 8);
        var validations = dvRange.getDataValidations();
        var ruleCache = {};

        RPHConfig.forEach(function(rph) {
          mapping.forEach(function(item) {
            var actualRow = rph.startRow + (item.row - 7);
            var rowIdx = actualRow - 7;
            if (rowIdx < 0 || rowIdx >= 248) return;

            targetColOffsets.forEach(function(colObj) {
              var srcIdx = item.src[colObj.key];
              var sourceColName = rph.sourceCols[srcIdx];
              if (!sourceColName) return;

              if (!ruleCache[sourceColName]) {
                var rangeSource = sheet.getRange(sourceColName + "6:" + sourceColName);
                ruleCache[sourceColName] = SpreadsheetApp.newDataValidation()
                  .requireValueInRange(rangeSource, true)
                  .setAllowInvalid(true)
                  .build();
              }
              validations[rowIdx][colObj.offset] = ruleCache[sourceColName];
            });
          });
        });

        dvRange.setDataValidations(validations);
      }
    });

    SpreadsheetApp.flush();
  } finally {
    // Padam helaian rujukan sementara & kembali ke tab asal guru
    if (tempFormatSheet) {
      try { ss.deleteSheet(tempFormatSheet); } catch (e) {}
    }
    if (activeSheetBefore) {
      try { activeSheetBefore.activate(); } catch (e) {}
    }
  }

  return "✅ Baik pulih selesai (" + kiraanSheet + " hari): format garisan, " +
         jumlahMergeDibaiki + " merge cell, " + jumlahFormulaDibaiki + " formula & dropdown dipulihkan.";
}

function generateKumpA() {
  var sheetMenu = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("MENU");
  if (!sheetMenu) {
    SpreadsheetApp.getUi().alert("❌ Ralat: Sheet bernama 'MENU' tidak dijumpai.");
    return;
  }

  var tarikh = sheetMenu.getRange("I6").getValue();
  if (!(tarikh instanceof Date) || tarikh.getDay() !== 0) {
    SpreadsheetApp.getUi().alert("❌ Sila pilih tarikh di (MENU) AHAD sebelum menjana Kumpulan A.");
    return;
  }

  renameHari(["AHAD", "ISNIN", "SELASA", "RABU", "KHAMIS"]);
}

function generateKumpB() {
  var sheetMenu = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("MENU");
  if (!sheetMenu) {
    SpreadsheetApp.getUi().alert("❌ Ralat: Sheet bernama 'MENU' tidak dijumpai.");
    return;
  }

  var tarikh = sheetMenu.getRange("I6").getValue();
  if (!(tarikh instanceof Date) || tarikh.getDay() !== 1) {
    SpreadsheetApp.getUi().alert("❌ Sila pilih tarikh di (MENU) ISNIN sebelum menjana Kumpulan B.");
    return;
  }

  renameHari(["ISNIN", "SELASA", "RABU", "KHAMIS", "JUMAAT"]);
}

function renameHari(targetNames) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var senaraiHari = ["AHAD", "ISNIN", "SELASA", "RABU", "KHAMIS", "JUMAAT", "SABTU"];

  var hariSheets = ss.getSheets().filter(function(s) {
    return senaraiHari.indexOf(s.getName().toUpperCase()) > -1;
  });

  hariSheets.forEach(function(s) { s.setName("TEMP_" + s.getName()); });

  var tempSheets = ss.getSheets().filter(function(s) {
    return s.getName().indexOf("TEMP_") === 0;
  });

  tempSheets.forEach(function(s, i) {
    if (i < targetNames.length) {
      s.setName(targetNames[i]);
    } else {
      s.setName("LEBIHAN_HARI_" + (i + 1));
      s.hideSheet();
    }
  });

  SpreadsheetApp.getUi().alert("✔️ Nama Tab harian berjaya dijana mengikut kumpulan yang dipilih.");
}

/**
 * =================================================================
 * 11. GOOGLE CLASSROOM (ADMIN & PENGHANTARAN MURID)
 * =================================================================
 */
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
        rawName: c.name || '',
        section: c.section || ''
      };
    });
  } catch (e) {
    throw new Error("Gagal mengambil senarai kelas (Murid): " + e.message);
  }
}

function getStudentTopicsAndWork(courseId) {
  try {
    var topics = [];
    var tToken = null;
    do {
      var tRes = Classroom.Courses.Topics.list(courseId, { pageToken: tToken });
      if (tRes.topic) topics = topics.concat(tRes.topic);
      tToken = tRes.nextPageToken;
    } while (tToken);

    var courseWork = [];
    var cwToken = null;
    do {
      var cwRes = Classroom.Courses.CourseWork.list(courseId, {
        courseWorkStates: ['PUBLISHED'],
        pageToken: cwToken
      });
      if (cwRes.courseWork) courseWork = courseWork.concat(cwRes.courseWork);
      cwToken = cwRes.nextPageToken;
    } while (cwToken);

    var subMap = {};
    var sToken = null;
    do {
      var sRes = Classroom.Courses.CourseWork.StudentSubmissions.list(courseId, '-', {
        userId: 'me',
        pageToken: sToken
      });
      if (sRes.studentSubmissions) {
        sRes.studentSubmissions.forEach(function(sub) {
          subMap[sub.courseWorkId] = { id: sub.id, state: sub.state };
        });
      }
      sToken = sRes.nextPageToken;
    } while (sToken);

    return {
      topics: topics.map(function(t) { return { id: t.topicId, name: t.name }; }),
      assignments: courseWork.map(function(cw) {
        var sub = subMap[cw.id] || {};
        return {
          id: cw.id,
          title: cw.title,
          topicId: cw.topicId || 'NO_TOPIC',
          alternateLink: cw.alternateLink || '',
          submissionId: sub.id || '',
          state: sub.state || 'NEW'
        };
      })
    };
  } catch (e) {
    throw new Error("Gagal memuatkan topik & tugasan: " + e.message);
  }
}

/**
 * =================================================================
 * 12. PENGURUSAN FAIL, FOLDER CLASSROOM (STUDENT) & SALINAN MINGGU
 * =================================================================
 */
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

    if (titleVal && baseDate) {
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
    var titleBiasa = cw.title.toLowerCase().replace(/[^a-z0-9]/g, '');
    var match = titleBiasa.match(/(?:m|minggu)0*(\d+)/);
    if (match) {
      var numKey = "M" + parseInt(match[1], 10);
      if (!mapTugasan[numKey]) mapTugasan[numKey] = [];
      mapTugasan[numKey].push(cw);
    }
  });

  Object.keys(mapTugasan).forEach(function(kunciMinggu) {
    var senaraiCW = mapTugasan[kunciMinggu];
    if (senaraiCW.length > 1) {
      senaraiCW.sort(function(a, b) {
        if (a.state === 'PUBLISHED' && b.state !== 'PUBLISHED') return -1;
        if (a.state !== 'PUBLISHED' && b.state === 'PUBLISHED') return 1;
        return 0;
      });

      var validItems = [senaraiCW[0]];
      for (var i = 1; i < senaraiCW.length; i++) {
        try {
          Classroom.Courses.CourseWork.remove(courseId, senaraiCW[i].id);
          rekodDipadam++;
        } catch (e) {
          if (e.message.includes("ProjectPermissionDenied")) {
            amaranManual.push("Sila padam secara manual: " + senaraiCW[i].title);
            validItems.push(senaraiCW[i]);
          }
        }
      }
      mapTugasan[kunciMinggu] = validItems;
    }
  });

  senaraiMinggu.forEach(function(item) {
    var numOnly = parseInt(item.mingguKey.replace("M", ""), 10);
    var kunciCarian = "M" + numOnly;
    var matchedCWs = mapTugasan[kunciCarian] || [];
    var matchedCW = matchedCWs.length > 0 ? matchedCWs[0] : null;

    if (matchedCW && matchedCW.state === 'DRAFT') {
      try {
        Classroom.Courses.CourseWork.remove(courseId, matchedCW.id);
        matchedCW = null;
        rekodDipadam++;
      } catch (e) {}
    }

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

  var finalMessage = "Proses Selesai!\n🗑️ Tugasan Lama / Duplicate Dipadam: " + rekodDipadam +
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
