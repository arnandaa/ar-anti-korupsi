/**
 * Google Apps Script — Rekap Skor & Analisa Game AR Anti Korupsi
 * Mendukung pemain Solo maupun Duel 1 vs 1 (Zona Waktu: WIB / Asia/Jakarta).
 */

const SHEET_NAME = 'RekapSkorAR';
const RANK_SHEET_NAME = 'PapanPeringkat';
const TIMEZONE_ID = 'Asia/Jakarta';

function formatWibTimestamp_(val) {
  if (!val) {
    return Utilities.formatDate(new Date(), TIMEZONE_ID, 'yyyy-MM-dd HH:mm:ss') + ' WIB';
  }
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, TIMEZONE_ID, 'yyyy-MM-dd HH:mm:ss') + ' WIB';
  }
  const str = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2} WIB$/.test(str)) {
    return str;
  }
  const parsed = new Date(str);
  if (!isNaN(parsed.getTime())) {
    return Utilities.formatDate(parsed, TIMEZONE_ID, 'yyyy-MM-dd HH:mm:ss') + ' WIB';
  }
  return str.replace(/Waktu Indochina|Indochina Time/gi, 'WIB');
}

function formatDurationMmSs_(ms) {
  const totalSec = Math.max(0, Math.floor(Number(ms || 0) / 1000));
  const mins = Math.floor(totalSec / 60);
  const secs = totalSec % 60;
  return (mins < 10 ? '0' : '') + mins + ':' + (secs < 10 ? '0' : '') + secs;
}

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getSpreadsheetTimeZone() !== TIMEZONE_ID) {
    ss.setSpreadsheetTimeZone(TIMEZONE_ID);
  }
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    const headers = [
      'Waktu Main (WIB)',
      'ID Sesi',
      'Nama Pemain',
      'Kelas',
      'Mode Permainan',
      'Kategori',
      'Skor',
      'Benar',
      'Salah',
      'Total Soal',
      'Akurasi (%)',
      'Waktu (ms)',
      'Waktu Selesai',
      'Rata-rata (dtk/soal)',
      'Ringkasan Nilai',
      'Detail Salah'
    ];
    sheet.appendRow(headers);
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange
      .setFontWeight('bold')
      .setBackground('#0f3d3e')
      .setFontColor('#ffffff')
      .setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
    sheet.setColumnWidths(1, 4, 165);
    sheet.setColumnWidth(5, 160);
    sheet.setColumnWidth(6, 95);
    sheet.setColumnWidths(7, 8, 105);
    sheet.setColumnWidths(15, 2, 260);
  }
  return sheet;
}

function updateLeaderboardTab_(rawSheet) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let rankSheet = ss.getSheetByName(RANK_SHEET_NAME);
  if (!rankSheet) {
    rankSheet = ss.insertSheet(RANK_SHEET_NAME);
  }
  const lastRow = rawSheet.getLastRow();
  rankSheet.clearContents();

  const headers = [
    'Peringkat',
    'Nama Pemain',
    'Kelas',
    'Kategori',
    'Mode Permainan',
    'Skor',
    'Benar',
    'Salah',
    'Akurasi (%)',
    'Waktu Selesai',
    'Lebih Bagus Dari (%)'
  ];
  rankSheet.appendRow(headers);
  rankSheet.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setBackground('#065f46')
    .setFontColor('#ffffff')
    .setHorizontalAlignment('center');
  rankSheet.setFrozenRows(1);

  if (lastRow <= 1) return;

  const rows = rawSheet.getRange(2, 1, lastRow - 1, 16).getValues();
  rows.sort(function (a, b) {
    const scoreDiff = Number(b[6] || 0) - Number(a[6] || 0);
    if (scoreDiff !== 0) return scoreDiff;
    return Number(a[11] || 0) - Number(b[11] || 0);
  });

  const total = rows.length;
  const out = rows.map(function (r, idx) {
    const rank = idx + 1;
    const betterPct = total <= 1 ? 100 : Math.round(((total - rank) / (total - 1)) * 100);
    return [
      rank,
      r[2],
      r[3],
      r[5],
      r[4],
      Number(r[6] || 0),
      Number(r[7] || 0),
      Number(r[8] || 0),
      Number(r[10] || 0),
      formatDurationMmSs_(r[11]),
      betterPct + '%'
    ];
  });

  rankSheet.getRange(2, 10, out.length, 1).setNumberFormat('@');
  rankSheet.getRange(2, 1, out.length, headers.length).setValues(out);
  rankSheet.autoResizeColumns(1, headers.length);
}

function setupSpreadsheetFormat() {
  const sheet = getOrCreateSheet_();
  sheet.getRange(1, 1).setValue('Waktu Main (WIB)');
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    const timeRange = sheet.getRange(2, 1, lastRow - 1, 1);
    const fixedTimes = timeRange.getValues().map(function (row) {
      return [formatWibTimestamp_(row[0])];
    });
    timeRange.setNumberFormat('@');
    timeRange.setValues(fixedTimes);

    // Fix column M (Waktu Selesai) to plain text mm:ss computed from column L (Waktu ms)
    const msValues = sheet.getRange(2, 12, lastRow - 1, 1).getValues();
    const durRange = sheet.getRange(2, 13, lastRow - 1, 1);
    const fixedDurs = msValues.map(function (row) {
      return [formatDurationMmSs_(row[0])];
    });
    durRange.setNumberFormat('@');
    durRange.setValues(fixedDurs);
  }
  updateLeaderboardTab_(sheet);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(raw);
    const sheet = getOrCreateSheet_();

    const modeName = String(data.gameMode || 'AR');
    const category = modeName.indexOf('1v1') >= 0 ? '1 vs 1' : 'Solo';

    const valueSummary = data.valueBreakdown
      ? Object.keys(data.valueBreakdown)
          .map(function (k) {
            const v = data.valueBreakdown[k];
            return k + ': ' + v.correct + '/' + v.total;
          })
          .join(' | ')
      : '';

    const wrongSummary = Array.isArray(data.wrongDetails) && data.wrongDetails.length
      ? data.wrongDetails
          .map(function (w, i) {
            return (i + 1) + '. [' + w.value + '] Pilih: "' + w.chosen + '" (Benar: "' + w.correctAnswer + '")';
          })
          .join(' || ')
      : 'Semua benar';

    const nextRow = sheet.getLastRow() + 1;
    sheet.getRange(nextRow, 1).setNumberFormat('@');
    sheet.getRange(nextRow, 13).setNumberFormat('@');
    sheet.appendRow([
      formatWibTimestamp_(data.playedAt),
      data.id || '',
      data.playerName || 'Tanpa Nama',
      data.playerClass || '-',
      modeName,
      category,
      Number(data.score || 0),
      Number(data.correctCount || 0),
      Number(data.wrongCount || 0),
      Number(data.totalQuestions || 10),
      Number(data.accuracyPercent || 0),
      Number(data.durationMs || 0),
      formatDurationMmSs_(data.durationMs),
      Number(data.avgQuestionSec || 0),
      valueSummary,
      wrongSummary
    ]);

    updateLeaderboardTab_(sheet);

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  try {
    const sheet = getOrCreateSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return ContentService
        .createTextOutput(JSON.stringify({ ok: true, records: [] }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const rows = sheet.getRange(2, 1, lastRow - 1, 16).getValues();
    const records = rows.map(function (r) {
      return {
        playedAt: formatWibTimestamp_(r[0]),
        id: String(r[1] || ''),
        playerName: String(r[2] || 'Tanpa Nama'),
        playerClass: String(r[3] || '-'),
        gameMode: String(r[4] || 'AR'),
        category: String(r[5] || 'Solo'),
        score: Number(r[6] || 0),
        correctCount: Number(r[7] || 0),
        wrongCount: Number(r[8] || 0),
        totalQuestions: Number(r[9] || 10),
        accuracyPercent: Number(r[10] || 0),
        durationMs: Number(r[11] || 0),
        durationFormatted: formatDurationMmSs_(r[11]),
        avgQuestionSec: Number(r[13] || 0),
        valueSummary: String(r[14] || '')
      };
    });

    records.sort(function (a, b) {
      if (b.score !== a.score) return b.score - a.score;
      return a.durationMs - b.durationMs;
    });

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, records: records }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err), records: [] }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
