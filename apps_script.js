// ============================================================
//  APPS SCRIPT COMPLET — Experiment Percepcio Sonora ESMUC
//  Copia TOT aquest contingut i enganxa'l a l'editor d'Apps Script
//  Despres: Implementa > Nova implementacio > App web
// ============================================================

function doPost(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var data = JSON.parse(e.postData.contents);

    // Nomes acceptar dades de tests completats
    if (!data.completed || !data.results || data.results.length === 0) {
      return ContentService.createTextOutput(JSON.stringify({status: "ignored", message: "Test no completat"})).setMimeType(ContentService.MimeType.JSON);
    }

    // ---- FULLA RESULTATS (detall pregunta per pregunta) ----
    var sheet = ss.getSheetByName("Resultats");
    if (!sheet) {
      sheet = ss.insertSheet("Resultats");
      setupHeaders(sheet);
    }

    var results = data.results;
    for (var i = 0; i < results.length; i++) {
      var r = results[i];
      var newRow = sheet.getLastRow() + 1;
      sheet.getRange(newRow, 1, 1, 11).setValues([[
        r.participantId,
        r.name,
        r.age,
        r.experience,
        r.waveform,
        r.frequency,
        r.deltaDB,
        r.louderPosition,
        r.participantChoice,
        r.correct,
        r.timestamp
      ]]);
      formatRow(sheet, newRow, r.correct);
    }

    // ---- FULLA RESUM (una fila per participant) ----
    addParticipantSummary(ss, data.participant, results);

    return ContentService.createTextOutput(JSON.stringify({status: "ok"})).setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({status: "error", message: error.toString()})).setMimeType(ContentService.MimeType.JSON);
  }
}

// ============================================================
//  FULLA RESUM — Una fila per participant
// ============================================================

function addParticipantSummary(ss, participant, results) {
  var summarySheet = ss.getSheetByName("Resum");
  if (!summarySheet) {
    summarySheet = ss.insertSheet("Resum");
    setupSummaryHeaders(summarySheet);
  }

  var totalTrials = results.length;
  var totalCorrect = 0;
  for (var i = 0; i < results.length; i++) {
    if (results[i].correct === true || results[i].correct === "true") {
      totalCorrect++;
    }
  }
  var percentCorrect = Math.round((totalCorrect / totalTrials) * 1000) / 10;

  // Calcular % correcte per waveform i frequencia
  var stats = {};
  for (var i = 0; i < results.length; i++) {
    var r = results[i];
    var waveKey = r.waveform;
    if (!stats[waveKey]) stats[waveKey] = {total: 0, correct: 0};
    stats[waveKey].total++;
    if (r.correct === true || r.correct === "true") stats[waveKey].correct++;

    var freqKey = r.frequency + " Hz";
    if (!stats[freqKey]) stats[freqKey] = {total: 0, correct: 0};
    stats[freqKey].total++;
    if (r.correct === true || r.correct === "true") stats[freqKey].correct++;
  }

  var pctSine = stats["sine"] ? Math.round((stats["sine"].correct / stats["sine"].total) * 1000) / 10 : "N/A";
  var pctSawtooth = stats["sawtooth"] ? Math.round((stats["sawtooth"].correct / stats["sawtooth"].total) * 1000) / 10 : "N/A";
  var pct500 = stats["500 Hz"] ? Math.round((stats["500 Hz"].correct / stats["500 Hz"].total) * 1000) / 10 : "N/A";
  var pct1000 = stats["1000 Hz"] ? Math.round((stats["1000 Hz"].correct / stats["1000 Hz"].total) * 1000) / 10 : "N/A";
  var pct2000 = stats["2000 Hz"] ? Math.round((stats["2000 Hz"].correct / stats["2000 Hz"].total) * 1000) / 10 : "N/A";
  var pct4000 = stats["4000 Hz"] ? Math.round((stats["4000 Hz"].correct / stats["4000 Hz"].total) * 1000) / 10 : "N/A";

  // JND estimat (delta mes petit amb >=75% correcte, excloent delta=0)
  var deltaStats = {};
  for (var i = 0; i < results.length; i++) {
    var r = results[i];
    if (r.deltaDB === 0) continue;
    var dk = r.deltaDB;
    if (!deltaStats[dk]) deltaStats[dk] = {total: 0, correct: 0};
    deltaStats[dk].total++;
    if (r.correct === true || r.correct === "true") deltaStats[dk].correct++;
  }
  var jnd = "N/A";
  var sortedDeltas = Object.keys(deltaStats).map(Number).sort(function(a, b) { return a - b; });
  for (var i = 0; i < sortedDeltas.length; i++) {
    var d = sortedDeltas[i];
    var pct = (deltaStats[d].correct / deltaStats[d].total) * 100;
    if (pct >= 75) {
      jnd = d;
      break;
    }
  }

  var newRow = summarySheet.getLastRow() + 1;
  summarySheet.getRange(newRow, 1, 1, 14).setValues([[
    participant.id,
    participant.name,
    participant.age,
    participant.experience,
    totalTrials,
    totalCorrect,
    percentCorrect + "%",
    pctSine === "N/A" ? pctSine : pctSine + "%",
    pctSawtooth === "N/A" ? pctSawtooth : pctSawtooth + "%",
    pct500 === "N/A" ? pct500 : pct500 + "%",
    pct1000 === "N/A" ? pct1000 : pct1000 + "%",
    pct2000 === "N/A" ? pct2000 : pct2000 + "%",
    pct4000 === "N/A" ? pct4000 : pct4000 + "%",
    jnd === "N/A" ? jnd : jnd + " dB"
  ]]);
  formatSummaryRow(summarySheet, newRow);
}

function setupSummaryHeaders(sheet) {
  var headers = [
    "ID Participant", "Nom", "Edat", "Exp. Musical",
    "Total Proves", "Encerts", "% Correcte",
    "% Sine", "% Sawtooth",
    "% 500 Hz", "% 1000 Hz", "% 2000 Hz", "% 4000 Hz",
    "JND Estimat"
  ];
  sheet.getRange(1, 1, 1, 14).setValues([headers]);
  sheet.getRange(1, 1, 1, 14)
    .setFontWeight("bold").setFontSize(10)
    .setBackground("#2c5f8a").setFontColor("#ffffff")
    .setHorizontalAlignment("center")
    .setBorder(true, true, true, true, true, true, "#999999", SpreadsheetApp.BorderStyle.SOLID);
  sheet.setFrozenRows(1);
  var widths = [160,140,60,120,90,80,100,80,100,80,90,90,90,100];
  for (var i = 0; i < widths.length; i++) {
    sheet.setColumnWidth(i + 1, widths[i]);
  }
}

function formatSummaryRow(sheet, row) {
  var range = sheet.getRange(row, 1, 1, 14);
  range.setFontSize(10).setHorizontalAlignment("center");
  range.setBorder(true, true, true, true, true, true, "#cccccc", SpreadsheetApp.BorderStyle.SOLID);
  range.setBackground(row % 2 === 0 ? "#f0f4f8" : "#ffffff");
}

// ============================================================
//  FULLA RESULTATS — Headers i format
// ============================================================

function setupHeaders(sheet) {
  var headers = [
    "ID Participant", "Nom", "Edat", "Exp. Musical",
    "Tipus Ona", "Freq. (Hz)", "Delta dB",
    "Posicio Fort", "Resposta", "Correcte", "Timestamp"
  ];
  sheet.getRange(1, 1, 1, 11).setValues([headers]);
  sheet.getRange(1, 1, 1, 11)
    .setFontWeight("bold").setFontSize(10)
    .setBackground("#2c5f8a").setFontColor("#ffffff")
    .setHorizontalAlignment("center")
    .setBorder(true, true, true, true, true, true, "#999999", SpreadsheetApp.BorderStyle.SOLID);
  sheet.setFrozenRows(1);
  var widths = [160,140,60,120,100,90,80,100,80,80,180];
  for (var i = 0; i < widths.length; i++) {
    sheet.setColumnWidth(i + 1, widths[i]);
  }
}

function formatRow(sheet, row, correct) {
  var range = sheet.getRange(row, 1, 1, 11);
  range.setFontSize(10).setHorizontalAlignment("center");
  range.setBorder(true, true, true, true, true, true, "#cccccc", SpreadsheetApp.BorderStyle.SOLID);
  range.setBackground(row % 2 === 0 ? "#f0f4f8" : "#ffffff");
  var correctCell = sheet.getRange(row, 10);
  if (correct === true || correct === "true") {
    correctCell.setBackground("#c8e6c9").setFontColor("#2e7d32");
  } else {
    correctCell.setBackground("#ffcdd2").setFontColor("#c62828");
  }
}

// ============================================================
//  MENU PERSONALITZAT
// ============================================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Experiment")
    .addItem("Formatar taula Resultats", "reformatAll")
    .addItem("Calcular JND", "calculateJND")
    .addSeparator()
    .addItem("Generar Estadistiques i Grafics", "generateStatistics")
    .addToUi();
}

function reformatAll() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Resultats");
  if (!sheet || sheet.getLastRow() < 2) {
    SpreadsheetApp.getUi().alert("No hi ha dades per formatar.");
    return;
  }
  setupHeaders(sheet);
  for (var r = 2; r <= sheet.getLastRow(); r++) {
    var correct = sheet.getRange(r, 10).getValue();
    formatRow(sheet, r, correct);
  }
  SpreadsheetApp.getUi().alert("Taula formatada correctament!");
}

// ============================================================
//  CALCULAR JND (fulla separada)
// ============================================================

function calculateJND() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dataSheet = ss.getSheetByName("Resultats");
  if (!dataSheet || dataSheet.getLastRow() < 2) {
    SpreadsheetApp.getUi().alert("No hi ha dades per analitzar.");
    return;
  }
  var data = dataSheet.getDataRange().getValues();
  var rows = data.slice(1);
  var groups = {};
  rows.forEach(function(row) {
    var key = row[4] + "|" + row[5] + "|" + row[6];
    if (!groups[key]) {
      groups[key] = {waveform: row[4], frequency: row[5], deltaDB: row[6], total: 0, correct: 0};
    }
    groups[key].total++;
    if (row[9] === true || row[9] === "true" || row[9] === "TRUE") groups[key].correct++;
  });
  var conditions = {};
  Object.keys(groups).forEach(function(key) {
    var g = groups[key];
    g.percentCorrect = (g.correct / g.total) * 100;
    var condKey = g.waveform + "|" + g.frequency;
    if (!conditions[condKey]) conditions[condKey] = [];
    conditions[condKey].push(g);
  });
  var jndSheet = ss.getSheetByName("JND_Resultats");
  if (jndSheet) { jndSheet.clear(); } else { jndSheet = ss.insertSheet("JND_Resultats"); }

  var jndHeaders = ["Tipus Ona", "Freq. (Hz)", "Delta dB", "Total Trials", "% Correcte", "JND"];
  jndSheet.getRange(1, 1, 1, 6).setValues([jndHeaders]);
  jndSheet.getRange(1, 1, 1, 6)
    .setFontWeight("bold").setFontSize(10)
    .setBackground("#2c5f8a").setFontColor("#ffffff").setHorizontalAlignment("center");
  jndSheet.setFrozenRows(1);
  var r = 2;
  Object.keys(conditions).sort().forEach(function(condKey) {
    var entries = conditions[condKey].sort(function(a, b) { return a.deltaDB - b.deltaDB; });
    var jnd = findJND(entries);
    entries.forEach(function(entry) {
      jndSheet.getRange(r, 1, 1, 6).setValues([[
        entry.waveform, entry.frequency, entry.deltaDB,
        entry.total, Math.round(entry.percentCorrect * 10) / 10, ""
      ]]);
      jndSheet.getRange(r, 1, 1, 6).setHorizontalAlignment("center");
      if (r % 2 === 0) jndSheet.getRange(r, 1, 1, 6).setBackground("#f0f4f8");
      r++;
    });
    jndSheet.getRange(r, 1, 1, 6).setValues([["JND -->", entries[0].waveform + " " + entries[0].frequency + " Hz", jnd + " dB", "", "", "75%"]]);
    jndSheet.getRange(r, 1, 1, 6).setFontWeight("bold").setBackground("#c8e6c9").setHorizontalAlignment("center");
    r += 2;
  });
  SpreadsheetApp.getUi().alert("JND calculat! Mira el full JND_Resultats.");
}

function findJND(entries) {
  var target = 75;
  var best = null;
  var bestDiff = Infinity;
  entries.forEach(function(entry) {
    if (entry.deltaDB === 0) return;
    var diff = Math.abs(entry.percentCorrect - target);
    if (diff < bestDiff) { bestDiff = diff; best = entry.deltaDB; }
  });
  return best || "N/A";
}

// ============================================================
//  GENERAR ESTADISTIQUES I GRAFICS
//  Crea la fulla "Estadistiques" amb taules resum i grafics
// ============================================================

function generateStatistics() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dataSheet = ss.getSheetByName("Resultats");
  if (!dataSheet || dataSheet.getLastRow() < 2) {
    SpreadsheetApp.getUi().alert("No hi ha dades per analitzar. Necessites almenys un participant complet.");
    return;
  }

  var allData = dataSheet.getDataRange().getValues();
  var rows = allData.slice(1);

  // Eliminar fulla antiga si existeix
  var statsSheet = ss.getSheetByName("Estadistiques");
  if (statsSheet) {
    // Eliminar grafics existents
    var existingCharts = statsSheet.getCharts();
    for (var c = 0; c < existingCharts.length; c++) {
      statsSheet.removeChart(existingCharts[c]);
    }
    statsSheet.clear();
  } else {
    statsSheet = ss.insertSheet("Estadistiques");
  }

  // ============================================================
  //  TAULA 1: Funcio Psicometrica — % Correcte vs Delta dB
  //  (separada per tipus d'ona)
  // ============================================================
  var currentRow = 1;

  statsSheet.getRange(currentRow, 1).setValue("TAULA 1: Funcio Psicometrica (% Correcte vs Delta dB)")
    .setFontWeight("bold").setFontSize(12).setFontColor("#2c5f8a");
  currentRow += 1;

  var deltas = [0, 0.5, 1, 2, 3, 5];
  var waveforms = ["sine", "sawtooth"];

  // Recollir dades
  var psychData = {};
  waveforms.forEach(function(w) {
    psychData[w] = {};
    deltas.forEach(function(d) {
      psychData[w][d] = {total: 0, correct: 0};
    });
  });

  rows.forEach(function(row) {
    var w = row[4];
    var d = row[6];
    var correct = row[9];
    if (psychData[w] && psychData[w][d] !== undefined) {
      psychData[w][d].total++;
      if (correct === true || correct === "true" || correct === "TRUE") psychData[w][d].correct++;
    }
  });

  // Escriure headers taula
  var t1Headers = ["Delta dB", "% Sine", "N Sine", "% Sawtooth", "N Sawtooth", "% Global"];
  statsSheet.getRange(currentRow, 1, 1, 6).setValues([t1Headers]);
  statsSheet.getRange(currentRow, 1, 1, 6)
    .setFontWeight("bold").setFontSize(10)
    .setBackground("#2c5f8a").setFontColor("#ffffff").setHorizontalAlignment("center");
  currentRow++;

  var t1StartRow = currentRow;
  deltas.forEach(function(d) {
    var sinePct = psychData["sine"][d].total > 0
      ? Math.round((psychData["sine"][d].correct / psychData["sine"][d].total) * 1000) / 10 : 0;
    var sawPct = psychData["sawtooth"][d].total > 0
      ? Math.round((psychData["sawtooth"][d].correct / psychData["sawtooth"][d].total) * 1000) / 10 : 0;
    var totalAll = psychData["sine"][d].total + psychData["sawtooth"][d].total;
    var correctAll = psychData["sine"][d].correct + psychData["sawtooth"][d].correct;
    var globalPct = totalAll > 0 ? Math.round((correctAll / totalAll) * 1000) / 10 : 0;

    statsSheet.getRange(currentRow, 1, 1, 6).setValues([[
      d, sinePct, psychData["sine"][d].total, sawPct, psychData["sawtooth"][d].total, globalPct
    ]]);
    statsSheet.getRange(currentRow, 1, 1, 6).setHorizontalAlignment("center");
    if (currentRow % 2 === 0) statsSheet.getRange(currentRow, 1, 1, 6).setBackground("#f0f4f8");
    currentRow++;
  });
  var t1EndRow = currentRow - 1;

  // Linia 75% referencia
  currentRow++;
  statsSheet.getRange(currentRow, 1).setValue("Linia de referencia: 75% = llindar JND")
    .setFontStyle("italic").setFontColor("#666666");
  currentRow += 2;

  // --- GRAFIC 1: Funcio Psicometrica (linies) ---
  var chart1 = statsSheet.newChart()
    .setChartType(Charts.ChartType.LINE)
    .addRange(statsSheet.getRange(t1StartRow - 1, 1, deltas.length + 1, 1)) // Delta dB
    .addRange(statsSheet.getRange(t1StartRow - 1, 2, deltas.length + 1, 1)) // % Sine
    .addRange(statsSheet.getRange(t1StartRow - 1, 4, deltas.length + 1, 1)) // % Sawtooth
    .addRange(statsSheet.getRange(t1StartRow - 1, 6, deltas.length + 1, 1)) // % Global
    .setMergeStrategy(Charts.ChartMergeStrategy.MERGE_COLUMNS)
    .setPosition(t1StartRow - 1, 8, 0, 0)
    .setOption('title', 'Funcio Psicometrica: % Correcte vs Delta dB')
    .setOption('hAxis.title', 'Diferencia d\'intensitat (dB)')
    .setOption('vAxis.title', '% Respostes Correctes')
    .setOption('vAxis.minValue', 0)
    .setOption('vAxis.maxValue', 100)
    .setOption('width', 600)
    .setOption('height', 380)
    .setOption('legend.position', 'bottom')
    .setOption('curveType', 'function')
    .setOption('pointSize', 6)
    .setOption('colors', ['#1565C0', '#E65100', '#2E7D32'])
    .build();
  statsSheet.insertChart(chart1);

  // ============================================================
  //  TAULA 2: % Correcte per Frequencia
  // ============================================================

  statsSheet.getRange(currentRow, 1).setValue("TAULA 2: % Correcte per Frequencia")
    .setFontWeight("bold").setFontSize(12).setFontColor("#2c5f8a");
  currentRow += 1;

  var frequencies = [500, 1000, 2000, 4000];
  var freqData = {};
  frequencies.forEach(function(f) {
    freqData[f] = {};
    waveforms.forEach(function(w) {
      freqData[f][w] = {total: 0, correct: 0};
    });
    freqData[f]["global"] = {total: 0, correct: 0};
  });

  rows.forEach(function(row) {
    var f = row[5];
    var w = row[4];
    var correct = row[9];
    if (freqData[f]) {
      freqData[f][w].total++;
      freqData[f]["global"].total++;
      if (correct === true || correct === "true" || correct === "TRUE") {
        freqData[f][w].correct++;
        freqData[f]["global"].correct++;
      }
    }
  });

  var t2Headers = ["Frequencia (Hz)", "% Sine", "% Sawtooth", "% Global"];
  statsSheet.getRange(currentRow, 1, 1, 4).setValues([t2Headers]);
  statsSheet.getRange(currentRow, 1, 1, 4)
    .setFontWeight("bold").setFontSize(10)
    .setBackground("#2c5f8a").setFontColor("#ffffff").setHorizontalAlignment("center");
  currentRow++;

  var t2StartRow = currentRow;
  frequencies.forEach(function(f) {
    var sinePct = freqData[f]["sine"].total > 0
      ? Math.round((freqData[f]["sine"].correct / freqData[f]["sine"].total) * 1000) / 10 : 0;
    var sawPct = freqData[f]["sawtooth"].total > 0
      ? Math.round((freqData[f]["sawtooth"].correct / freqData[f]["sawtooth"].total) * 1000) / 10 : 0;
    var globPct = freqData[f]["global"].total > 0
      ? Math.round((freqData[f]["global"].correct / freqData[f]["global"].total) * 1000) / 10 : 0;

    statsSheet.getRange(currentRow, 1, 1, 4).setValues([[f, sinePct, sawPct, globPct]]);
    statsSheet.getRange(currentRow, 1, 1, 4).setHorizontalAlignment("center");
    if (currentRow % 2 === 0) statsSheet.getRange(currentRow, 1, 1, 4).setBackground("#f0f4f8");
    currentRow++;
  });
  var t2EndRow = currentRow - 1;
  currentRow += 2;

  // --- GRAFIC 2: Barres per Frequencia ---
  var chart2 = statsSheet.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(statsSheet.getRange(t2StartRow - 1, 1, frequencies.length + 1, 4))
    .setPosition(t2StartRow - 1, 6, 0, 0)
    .setOption('title', '% Correcte per Frequencia')
    .setOption('hAxis.title', 'Frequencia (Hz)')
    .setOption('vAxis.title', '% Correcte')
    .setOption('vAxis.minValue', 0)
    .setOption('vAxis.maxValue', 100)
    .setOption('width', 550)
    .setOption('height', 350)
    .setOption('legend.position', 'bottom')
    .setOption('colors', ['#1565C0', '#E65100', '#2E7D32'])
    .build();
  statsSheet.insertChart(chart2);

  // ============================================================
  //  TAULA 3: Rendiment per Experiencia Musical
  // ============================================================

  statsSheet.getRange(currentRow, 1).setValue("TAULA 3: Rendiment per Experiencia Musical")
    .setFontWeight("bold").setFontSize(12).setFontColor("#2c5f8a");
  currentRow += 1;

  var expLevels = ["cap", "amateur", "estudiant", "professional"];
  var expLabels = {"cap": "Cap experiencia", "amateur": "Amateur", "estudiant": "Estudiant", "professional": "Professional"};
  var expData = {};
  expLevels.forEach(function(exp) {
    expData[exp] = {total: 0, correct: 0, participants: {}};
  });

  rows.forEach(function(row) {
    var exp = row[3];
    var correct = row[9];
    var pid = row[0];
    if (expData[exp]) {
      expData[exp].total++;
      expData[exp].participants[pid] = true;
      if (correct === true || correct === "true" || correct === "TRUE") expData[exp].correct++;
    }
  });

  var t3Headers = ["Experiencia Musical", "N Participants", "Total Proves", "% Correcte"];
  statsSheet.getRange(currentRow, 1, 1, 4).setValues([t3Headers]);
  statsSheet.getRange(currentRow, 1, 1, 4)
    .setFontWeight("bold").setFontSize(10)
    .setBackground("#2c5f8a").setFontColor("#ffffff").setHorizontalAlignment("center");
  currentRow++;

  var t3StartRow = currentRow;
  expLevels.forEach(function(exp) {
    var nParticipants = Object.keys(expData[exp].participants).length;
    var pct = expData[exp].total > 0
      ? Math.round((expData[exp].correct / expData[exp].total) * 1000) / 10 : 0;
    statsSheet.getRange(currentRow, 1, 1, 4).setValues([[
      expLabels[exp], nParticipants, expData[exp].total, pct
    ]]);
    statsSheet.getRange(currentRow, 1, 1, 4).setHorizontalAlignment("center");
    if (currentRow % 2 === 0) statsSheet.getRange(currentRow, 1, 1, 4).setBackground("#f0f4f8");
    currentRow++;
  });
  var t3EndRow = currentRow - 1;
  currentRow += 2;

  // --- GRAFIC 3: Barres per Experiencia ---
  var chart3 = statsSheet.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(statsSheet.getRange(t3StartRow - 1, 1, expLevels.length + 1, 1))
    .addRange(statsSheet.getRange(t3StartRow - 1, 4, expLevels.length + 1, 1))
    .setPosition(t3StartRow - 1, 6, 0, 0)
    .setOption('title', '% Correcte per Experiencia Musical')
    .setOption('hAxis.title', 'Nivell d\'experiencia')
    .setOption('vAxis.title', '% Correcte')
    .setOption('vAxis.minValue', 0)
    .setOption('vAxis.maxValue', 100)
    .setOption('width', 550)
    .setOption('height', 350)
    .setOption('legend.position', 'none')
    .setOption('colors', ['#7B1FA2'])
    .build();
  statsSheet.insertChart(chart3);

  // ============================================================
  //  TAULA 4: Funcio Psicometrica per Frequencia (totes les ones)
  // ============================================================

  statsSheet.getRange(currentRow, 1).setValue("TAULA 4: Funcio Psicometrica per Frequencia")
    .setFontWeight("bold").setFontSize(12).setFontColor("#2c5f8a");
  currentRow += 1;

  var freqDeltaData = {};
  frequencies.forEach(function(f) {
    freqDeltaData[f] = {};
    deltas.forEach(function(d) {
      freqDeltaData[f][d] = {total: 0, correct: 0};
    });
  });

  rows.forEach(function(row) {
    var f = row[5];
    var d = row[6];
    var correct = row[9];
    if (freqDeltaData[f] && freqDeltaData[f][d] !== undefined) {
      freqDeltaData[f][d].total++;
      if (correct === true || correct === "true" || correct === "TRUE") freqDeltaData[f][d].correct++;
    }
  });

  var t4Headers = ["Delta dB", "% 500 Hz", "% 1000 Hz", "% 2000 Hz", "% 4000 Hz"];
  statsSheet.getRange(currentRow, 1, 1, 5).setValues([t4Headers]);
  statsSheet.getRange(currentRow, 1, 1, 5)
    .setFontWeight("bold").setFontSize(10)
    .setBackground("#2c5f8a").setFontColor("#ffffff").setHorizontalAlignment("center");
  currentRow++;

  var t4StartRow = currentRow;
  deltas.forEach(function(d) {
    var vals = [d];
    frequencies.forEach(function(f) {
      var pct = freqDeltaData[f][d].total > 0
        ? Math.round((freqDeltaData[f][d].correct / freqDeltaData[f][d].total) * 1000) / 10 : 0;
      vals.push(pct);
    });
    statsSheet.getRange(currentRow, 1, 1, 5).setValues([vals]);
    statsSheet.getRange(currentRow, 1, 1, 5).setHorizontalAlignment("center");
    if (currentRow % 2 === 0) statsSheet.getRange(currentRow, 1, 1, 5).setBackground("#f0f4f8");
    currentRow++;
  });
  var t4EndRow = currentRow - 1;
  currentRow += 2;

  // --- GRAFIC 4: Linies psicometriques per frequencia ---
  var chart4 = statsSheet.newChart()
    .setChartType(Charts.ChartType.LINE)
    .addRange(statsSheet.getRange(t4StartRow - 1, 1, deltas.length + 1, 5))
    .setPosition(t4StartRow - 1, 7, 0, 0)
    .setOption('title', 'Funcio Psicometrica per Frequencia')
    .setOption('hAxis.title', 'Delta dB')
    .setOption('vAxis.title', '% Correcte')
    .setOption('vAxis.minValue', 0)
    .setOption('vAxis.maxValue', 100)
    .setOption('width', 600)
    .setOption('height', 380)
    .setOption('legend.position', 'bottom')
    .setOption('curveType', 'function')
    .setOption('pointSize', 6)
    .setOption('colors', ['#D32F2F', '#1565C0', '#2E7D32', '#F57F17'])
    .build();
  statsSheet.insertChart(chart4);

  // ============================================================
  //  TAULA 5: Comparacio Sine vs Sawtooth (global)
  // ============================================================

  statsSheet.getRange(currentRow, 1).setValue("TAULA 5: Comparacio Sine vs Sawtooth")
    .setFontWeight("bold").setFontSize(12).setFontColor("#2c5f8a");
  currentRow += 1;

  var waveGlobal = {"sine": {total: 0, correct: 0}, "sawtooth": {total: 0, correct: 0}};
  rows.forEach(function(row) {
    var w = row[4];
    var correct = row[9];
    if (waveGlobal[w]) {
      waveGlobal[w].total++;
      if (correct === true || correct === "true" || correct === "TRUE") waveGlobal[w].correct++;
    }
  });

  var t5Headers = ["Tipus Ona", "Total Proves", "Encerts", "% Correcte"];
  statsSheet.getRange(currentRow, 1, 1, 4).setValues([t5Headers]);
  statsSheet.getRange(currentRow, 1, 1, 4)
    .setFontWeight("bold").setFontSize(10)
    .setBackground("#2c5f8a").setFontColor("#ffffff").setHorizontalAlignment("center");
  currentRow++;

  var t5StartRow = currentRow;
  ["sine", "sawtooth"].forEach(function(w) {
    var pct = waveGlobal[w].total > 0
      ? Math.round((waveGlobal[w].correct / waveGlobal[w].total) * 1000) / 10 : 0;
    statsSheet.getRange(currentRow, 1, 1, 4).setValues([[
      w === "sine" ? "Sinusoidal" : "Dent de serra",
      waveGlobal[w].total, waveGlobal[w].correct, pct
    ]]);
    statsSheet.getRange(currentRow, 1, 1, 4).setHorizontalAlignment("center");
    if (currentRow % 2 === 0) statsSheet.getRange(currentRow, 1, 1, 4).setBackground("#f0f4f8");
    currentRow++;
  });
  var t5EndRow = currentRow - 1;
  currentRow += 2;

  // --- GRAFIC 5: Pastis Sine vs Sawtooth ---
  var chart5 = statsSheet.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(statsSheet.getRange(t5StartRow - 1, 1, 3, 1))
    .addRange(statsSheet.getRange(t5StartRow - 1, 4, 3, 1))
    .setPosition(t5StartRow - 1, 6, 0, 0)
    .setOption('title', 'Comparacio: Sine vs Sawtooth')
    .setOption('vAxis.title', '% Correcte')
    .setOption('vAxis.minValue', 0)
    .setOption('vAxis.maxValue', 100)
    .setOption('width', 450)
    .setOption('height', 300)
    .setOption('legend.position', 'none')
    .setOption('colors', ['#1565C0', '#E65100'])
    .build();
  statsSheet.insertChart(chart5);

  // ============================================================
  //  TAULA 6: Resum per Participant (ranking)
  // ============================================================

  statsSheet.getRange(currentRow, 1).setValue("TAULA 6: Ranking de Participants")
    .setFontWeight("bold").setFontSize(12).setFontColor("#2c5f8a");
  currentRow += 1;

  var participantData = {};
  rows.forEach(function(row) {
    var pid = row[0];
    var name = row[1];
    var exp = row[3];
    var correct = row[9];
    if (!participantData[pid]) {
      participantData[pid] = {name: name, experience: exp, total: 0, correct: 0};
    }
    participantData[pid].total++;
    if (correct === true || correct === "true" || correct === "TRUE") participantData[pid].correct++;
  });

  // Ordenar per % correcte descendent
  var sortedParticipants = Object.keys(participantData).map(function(pid) {
    var p = participantData[pid];
    return {
      name: p.name,
      experience: p.experience,
      total: p.total,
      correct: p.correct,
      pct: Math.round((p.correct / p.total) * 1000) / 10
    };
  }).sort(function(a, b) { return b.pct - a.pct; });

  var t6Headers = ["Posicio", "Nom", "Exp. Musical", "Proves", "Encerts", "% Correcte"];
  statsSheet.getRange(currentRow, 1, 1, 6).setValues([t6Headers]);
  statsSheet.getRange(currentRow, 1, 1, 6)
    .setFontWeight("bold").setFontSize(10)
    .setBackground("#2c5f8a").setFontColor("#ffffff").setHorizontalAlignment("center");
  currentRow++;

  var t6StartRow = currentRow;
  sortedParticipants.forEach(function(p, idx) {
    statsSheet.getRange(currentRow, 1, 1, 6).setValues([[
      idx + 1, p.name, p.experience, p.total, p.correct, p.pct
    ]]);
    statsSheet.getRange(currentRow, 1, 1, 6).setHorizontalAlignment("center");
    if (currentRow % 2 === 0) statsSheet.getRange(currentRow, 1, 1, 6).setBackground("#f0f4f8");
    // Top 3 en verd
    if (idx < 3) {
      statsSheet.getRange(currentRow, 6).setBackground("#c8e6c9").setFontWeight("bold");
    }
    currentRow++;
  });
  var t6EndRow = currentRow - 1;
  currentRow += 2;

  // --- GRAFIC 6: Barres de rendiment per participant ---
  if (sortedParticipants.length > 1) {
    var chart6 = statsSheet.newChart()
      .setChartType(Charts.ChartType.BAR)
      .addRange(statsSheet.getRange(t6StartRow - 1, 2, sortedParticipants.length + 1, 1))
      .addRange(statsSheet.getRange(t6StartRow - 1, 6, sortedParticipants.length + 1, 1))
      .setPosition(t6StartRow - 1, 8, 0, 0)
      .setOption('title', 'Rendiment per Participant')
      .setOption('hAxis.title', '% Correcte')
      .setOption('hAxis.minValue', 0)
      .setOption('hAxis.maxValue', 100)
      .setOption('width', 600)
      .setOption('height', Math.max(300, sortedParticipants.length * 40 + 100))
      .setOption('legend.position', 'none')
      .setOption('colors', ['#1565C0'])
      .build();
    statsSheet.insertChart(chart6);
  }

  // ============================================================
  //  TAULA 7: Estadistiques descriptives globals
  // ============================================================

  statsSheet.getRange(currentRow, 1).setValue("TAULA 7: Estadistiques Descriptives Globals")
    .setFontWeight("bold").setFontSize(12).setFontColor("#2c5f8a");
  currentRow += 1;

  var allPcts = sortedParticipants.map(function(p) { return p.pct; });
  var mean = allPcts.reduce(function(a, b) { return a + b; }, 0) / allPcts.length;
  var sortedPcts = allPcts.slice().sort(function(a, b) { return a - b; });
  var median = sortedPcts.length % 2 === 0
    ? (sortedPcts[sortedPcts.length / 2 - 1] + sortedPcts[sortedPcts.length / 2]) / 2
    : sortedPcts[Math.floor(sortedPcts.length / 2)];
  var variance = allPcts.reduce(function(sum, val) { return sum + Math.pow(val - mean, 2); }, 0) / allPcts.length;
  var stdDev = Math.sqrt(variance);
  var minPct = sortedPcts[0];
  var maxPct = sortedPcts[sortedPcts.length - 1];

  var descriptiveData = [
    ["Nombre de participants", allPcts.length],
    ["Total proves (totes)", rows.length],
    ["Mitjana % correcte", Math.round(mean * 10) / 10 + "%"],
    ["Mediana % correcte", Math.round(median * 10) / 10 + "%"],
    ["Desviacio estandard", Math.round(stdDev * 10) / 10 + "%"],
    ["Minim % correcte", Math.round(minPct * 10) / 10 + "%"],
    ["Maxim % correcte", Math.round(maxPct * 10) / 10 + "%"],
    ["Rang", Math.round((maxPct - minPct) * 10) / 10 + "%"]
  ];

  var t7Headers = ["Estadistica", "Valor"];
  statsSheet.getRange(currentRow, 1, 1, 2).setValues([t7Headers]);
  statsSheet.getRange(currentRow, 1, 1, 2)
    .setFontWeight("bold").setFontSize(10)
    .setBackground("#2c5f8a").setFontColor("#ffffff").setHorizontalAlignment("center");
  currentRow++;

  descriptiveData.forEach(function(row) {
    statsSheet.getRange(currentRow, 1, 1, 2).setValues([row]);
    statsSheet.getRange(currentRow, 1).setFontWeight("bold").setHorizontalAlignment("left");
    statsSheet.getRange(currentRow, 2).setHorizontalAlignment("center");
    if (currentRow % 2 === 0) statsSheet.getRange(currentRow, 1, 1, 2).setBackground("#f0f4f8");
    currentRow++;
  });

  // ---- Format global de la fulla ----
  statsSheet.setColumnWidth(1, 200);
  statsSheet.setColumnWidth(2, 120);
  statsSheet.setColumnWidth(3, 120);
  statsSheet.setColumnWidth(4, 120);
  statsSheet.setColumnWidth(5, 120);
  statsSheet.setColumnWidth(6, 120);

  SpreadsheetApp.getUi().alert(
    "Estadistiques generades!\n\n" +
    "La fulla 'Estadistiques' conte:\n" +
    "- Taula 1: Funcio psicometrica (% vs Delta dB)\n" +
    "- Taula 2: % Correcte per frequencia\n" +
    "- Taula 3: Rendiment per experiencia musical\n" +
    "- Taula 4: Psicometrica per frequencia\n" +
    "- Taula 5: Sine vs Sawtooth\n" +
    "- Taula 6: Ranking de participants\n" +
    "- Taula 7: Estadistiques descriptives\n" +
    "- 6 grafics automatics"
  );
}
