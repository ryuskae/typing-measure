// 타이핑 측정 기록 시트에 붙여 넣는 앱스 스크립트
// 시트 메뉴: 확장 프로그램 > Apps Script 에 이 코드를 붙여 넣고
// 배포 > 새 배포 > 유형: 웹 앱, 실행 사용자: 나, 액세스 권한: 모든 사용자 로 배포합니다.
const SHEETS = { scale: '스케일측정', sentence: '문장측정', practice: '연습', raw: '원자료' };

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEETS[d.kind]);
    if (!sh || !Array.isArray(d.row)) return out({ ok: false, error: 'bad request' });
    // 같은 기록이 두 번 들어오지 않게 최근 50줄의 측정시각을 확인
    const last = sh.getLastRow();
    if (last > 1) {
      const n = Math.min(50, last - 1);
      const key = v => String(v).split(/\D+/).filter(x => x).map(Number).join('-');
      const seen = sh.getRange(last - n + 1, 1, n, 1).getDisplayValues().map(r => key(r[0]));
      if (seen.indexOf(key(d.row[0])) >= 0) return out({ ok: true, dup: true });
    }
    sh.appendRow(d.row);
    if (d.raw) {
      ss.getSheetByName(SHEETS.raw).appendRow([d.row[0], d.kind, JSON.stringify(d.raw).slice(0, 49000)]);
    }
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const data = {};
  ['scale', 'sentence', 'practice'].forEach(k => {
    const v = ss.getSheetByName(SHEETS[k]).getDataRange().getDisplayValues();
    data[k] = v.slice(Math.max(1, v.length - 300));
  });
  return out({ ok: true, data });
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
