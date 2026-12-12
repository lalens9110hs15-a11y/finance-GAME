/**
 * 發薪日生存戰：Google 試算表排行榜後台
 * 使用方式：在 Google 試算表「擴充功能 > Apps Script」貼上本程式。
 */
const SHEET_NAME = '遊戲成績';

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['提交時間', '玩家暱稱', '最終淨資產（分數）', '模式', '月份']);
    sheet.setFrozenRows(1);
    sheet.getRange('A:A').setNumberFormat('yyyy/mm/dd hh:mm:ss');
    sheet.getRange('C:C').setNumberFormat('#,##0;[Red]-#,##0');
  }
  return '設定完成：' + ss.getUrl();
}

function doGet(e) {
  const action = e && e.parameter && e.parameter.action;
  if (action !== 'leaderboard') return output({ ok: true, message: 'Payday Survival leaderboard API' });
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return output({ ok: true, rows: [] });
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues();
  const rows = values
    .filter(r => r[3] === 'full' && Number(r[4]) === 4 && Number.isFinite(Number(r[2])))
    .map(r => ({
      timestamp: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
      nickname: String(r[1]),
      score: Number(r[2])
    }))
    .sort((a, b) => b.score - a.score || new Date(a.timestamp) - new Date(b.timestamp))
    .slice(0, 100);
  return output({ ok: true, rows: rows });
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents || '{}');
    const nickname = String(data.nickname || '').trim().replace(/[<>]/g, '').slice(0, 20);
    const score = Number(data.score);
    if (!nickname) throw new Error('請提供玩家暱稱');
    if (!Number.isFinite(score) || score < -100000000 || score > 100000000) throw new Error('分數格式不正確');
    if (data.mode !== 'full' || Number(data.months) !== 4) throw new Error('只有完整四個月挑戰可以提交成績');

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
      if (!sheet) throw new Error('找不到成績工作表，請先執行 setup()');
      sheet.appendRow([new Date(), nickname, Math.round(score), 'full', 4]);
    } finally {
      lock.releaseLock();
    }
    return output({ ok: true });
  } catch (err) {
    return output({ ok: false, error: err.message });
  }
}

function output(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
