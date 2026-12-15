/**
 * 다수사상자 KTAS 트리아지 — 결과 수집용 Apps Script
 * 구글 시트에서 [확장 프로그램 → Apps Script]를 열고 이 코드 전체를 붙여 넣는다.
 * 배포: [배포 → 새 배포 → 웹 앱], 실행 계정 "나", 액세스 권한 "모든 사용자".
 */
const SHEET = '결과';
const PTS = ['P1', 'P2', 'P3', 'P4', 'P5', 'P6', 'P7', 'P8'];
const RES = ['P2', 'P3', 'P7'];
const ZN = { R: '소생실', S: '중증구역', G: '일반구역', W: '대기구역' };

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(['제출시각', '분반', '이름', '기기ID']
      .concat(PTS.map(p => p + ' KTAS'), PTS.map(p => p + ' 배치'),
              RES.map(p => p + ' 재평가 KTAS'), RES.map(p => p + ' 재평가 배치'),
              ['초기분류(초)', '재평가(초)', '원자료']));
    sh.setFrozenRows(1);
  }
  return sh;
}

// 시트 수식으로 해석되지 않도록 텍스트를 정리한다
function txt_(v) {
  const s = String(v == null ? '' : v).slice(0, 40);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
function pick_(obj, id) {
  const v = obj && obj[id];
  const k = Array.isArray(v) && Number.isInteger(v[0]) && v[0] >= 1 && v[0] <= 5 ? v[0] : null;
  const z = Array.isArray(v) && ZN[v[1]] ? v[1] : null;
  return [k, z];
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    const id = txt_(d.id), cls = txt_(d.cls);
    const a = {}, b = {};
    PTS.forEach(p => a[p] = pick_(d.a, p));
    RES.forEach(p => b[p] = pick_(d.b, p));
    const t1 = Math.max(0, Math.round(Number(d.t1) || 0));
    const t2 = Math.max(0, Math.round(Number(d.t2) || 0));
    const row = [new Date(), cls, txt_(d.name), id]
      .concat(PTS.map(p => a[p][0]), PTS.map(p => ZN[a[p][1]] || ''),
              RES.map(p => b[p][0]), RES.map(p => ZN[b[p][1]] || ''),
              [t1, t2, JSON.stringify({ a: a, b: b, t1: t1, t2: t2 })]);
    const sh = sheet_();
    const last = sh.getLastRow();
    let target = -1;
    if (last > 1) {
      const keys = sh.getRange(2, 2, last - 1, 3).getValues(); // 분반, 이름, 기기ID
      for (let i = 0; i < keys.length; i++) {
        const k = s => String(s).replace(/^'/, '');
        if (k(keys[i][2]) === k(id) && k(keys[i][0]) === k(cls)) { target = i + 2; break; }
      }
    }
    if (target > 0) sh.getRange(target, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  const cls = String((e.parameter && e.parameter.cls) || '').slice(0, 40);
  const sh = sheet_();
  const last = sh.getLastRow();
  const rows = [];
  if (last > 1) {
    const width = sh.getLastColumn();
    const vals = sh.getRange(2, 1, last - 1, width).getValues();
    vals.forEach(r => {
      if (cls && String(r[1]).replace(/^'/, '') !== cls) return;
      try { rows.push(JSON.parse(r[width - 1])); } catch (err) {}
    });
  }
  return json_({ rows: rows });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
