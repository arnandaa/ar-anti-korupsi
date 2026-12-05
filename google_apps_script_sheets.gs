/**
 * Google Apps Script — Rekap Skor Game AR Anti Korupsi
 *
 * Cara pasang (1 menit):
 * 1. Buka Google Sheets baru -> menu Extensions (Ekstensi) -> Apps Script.
 * 2. Hapus kode bawaan, tempel seluruh isi file ini, lalu klik Save.
 * 3. Klik Deploy -> New deployment -> pilih Type: Web app.
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. Klik Deploy -> Authorize access -> salin Web app URL.
 * 5. Tempel URL tersebut ke tombol "Link Google Sheets" di Papan Skor game
 *    (atau ke konstanta DEFAULT_SHEETS_URL di dalam index.html sebelum upload ke Blogger).
 */

const SHEET_NAME = 'RekapSkorAR';

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'Timestamp',
      'ID Sesi',
      'Nama',
      'Kelas',
      'Skor',
      'Benar',
      'Salah',
      'Total Soal',
      'Akurasi (%)',
      'Waktu (ms)',
      'Waktu',
      'Rata-rata (dtk/soal)',
      'Ringkasan Nilai',
      'Detail Salah'
    ]);
    sheet.getRange(1, 1, 1, 14).setFontWeight('bold');
  }
  return sheet;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(raw);
    const sheet = getOrCreateSheet_();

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

    sheet.appendRow([
      data.playedAt || new Date().toISOString(),
      data.id || '',
      data.playerName || 'Tanpa Nama',
      data.playerClass || '-',
      Number(data.score || 0),
      Number(data.correctCount || 0),
      Number(data.wrongCount || 0),
      Number(data.totalQuestions || 10),
      Number(data.accuracyPercent || 0),
      Number(data.durationMs || 0),
      data.durationFormatted || '00:00',
      Number(data.avgQuestionSec || 0),
      valueSummary,
      wrongSummary
    ]);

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

    const rows = sheet.getRange(2, 1, lastRow - 1, 14).getValues();
    const records = rows.map(function (r) {
      return {
        playedAt: String(r[0] || ''),
        id: String(r[1] || ''),
        playerName: String(r[2] || 'Tanpa Nama'),
        playerClass: String(r[3] || '-'),
        score: Number(r[4] || 0),
        correctCount: Number(r[5] || 0),
        wrongCount: Number(r[6] || 0),
        totalQuestions: Number(r[7] || 10),
        accuracyPercent: Number(r[8] || 0),
        durationMs: Number(r[9] || 0),
        durationFormatted: String(r[10] || '00:00'),
        avgQuestionSec: Number(r[11] || 0),
        valueSummary: String(r[12] || '')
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
