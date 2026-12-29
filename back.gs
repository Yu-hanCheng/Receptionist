const SHEET_LOGINS = 'logins';
const SHEET_SCORES = 'scores';

function getOrCreateSheet(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
  } else if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
  }
  return sheet;
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents || '{}');
    const action = data.action || 'scores';
    const now = new Date();
    const tz = Session.getScriptTimeZone() || 'Asia/Taipei';
    const safeMonthKey =
      data.monthKey || Utilities.formatDate(now, tz, 'yyyy-MM');
    const formattedTime = Utilities.formatDate(
      now,
      tz,
      'yyyy-MM-dd HH:mm:ss'
    );

    if (action === 'login') {
      const sheet = getOrCreateSheet(SHEET_LOGINS, [
        '月份',
        '時間',
        'userId',
        '佛堂',
        '研究班',
        '暱稱'
      ]);
      sheet.appendRow([
        String(safeMonthKey),
        formattedTime,
        String(data.userId || ''),
        String(data.temple || ''),
        String(data.studyClass || ''),
        String(data.nickname || '')
      ]);
      return jsonResponse({ ok: true, action: 'login', monthKey: safeMonthKey });
    }

    const sheet = getOrCreateSheet(SHEET_SCORES, [
      '月份',
      '時間',
      'userId',
      'temple',
      'studyClass',
      'nickname',
      'theme',
      'categoryId',
      'score',
      'maxScore',
      'correctCount',
      'total'
    ]);

    sheet.appendRow([
      String(safeMonthKey),
      formattedTime,
      String(data.userId || ''),
      String(data.temple || ''),
      String(data.studyClass || ''),
      String(data.nickname || ''),
      String(data.theme || ''),
      String(data.categoryId || ''),
      Number(data.score || 0),
      Number(data.maxScore || 0),
      Number(data.correctCount || 0),
      Number(data.total || 0)
    ]);

    return jsonResponse({ ok: true, action: 'scores', monthKey: safeMonthKey });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

function doGet(e) {
  try {
    const action = (e.parameter && e.parameter.action) || 'leaderboard';
    const now = new Date();
    const tz = Session.getScriptTimeZone() || 'Asia/Taipei';
    const defaultMonth = Utilities.formatDate(now, tz, 'yyyy-MM');
    const targetMonth =
      (e.parameter && (e.parameter.monthKey || e.parameter.month)) || defaultMonth;

    const sheet = getOrCreateSheet(SHEET_SCORES, [
      '月份',
      '時間',
      'userId',
      'temple',
      'studyClass',
      'nickname',
      'theme',
      'categoryId',
      'score',
      'maxScore',
      'correctCount',
      'total'
    ]);

    const values = sheet.getDataRange().getValues();
    const rows = values.slice(1);
    const monthsSet = new Set([defaultMonth]);
    const map = new Map();

    rows.forEach((r) => {
      const m = String(r[0] || '');
      if (m) monthsSet.add(m);
      if (m !== targetMonth) return;

      const temple = String(r[3] || '');
      const studyClass = String(r[4] || '');
      const nickname = String(r[5] || '匿名道親');
      const userId = String(r[2] || `${temple}_${studyClass}_${nickname}`);
      const pts = Number(r[8] || 0);

      if (!map.has(userId)) {
        map.set(userId, { userId, temple, studyClass, nickname, totalScore: 0, quizCount: 0 });
      }
      const entry = map.get(userId);
      entry.totalScore += pts;
      entry.quizCount += 1;
    });

    const leaderboard = Array.from(map.values()).sort(
      (a, b) => b.totalScore - a.totalScore || b.quizCount - a.quizCount
    );

    return jsonResponse({
      ok: true,
      action,
      month: targetMonth,
      months: Array.from(monthsSet).sort().reverse(),
      leaderboard
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON
  );
}