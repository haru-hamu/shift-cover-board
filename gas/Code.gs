// 代行表のサーバー側（Google Apps Script）。ウェブアプリとしてデプロイし、そのURLを index.html の GAS_URL に入れる。
//
// 使うシート（1つのスプレッドシートの中）
//   マスター  … 曜日ごとの固定シフト。列：曜日 / 枠ID / 時間 / 休憩 / 名前
//   当日調整  … その日だけの変更。上書きせず1行ずつ追記し、同じ枠IDのいちばん新しい行を使う
//   代行募集  … 代行の募集と決定。列：日付 / 募集ID / 枠ID / 頼んだ人 / 時間 / 状態（募集中・決定） / 代わりに入る人
//
// 管理者パスワードとスプレッドシートのIDはコードに書かず、スクリプト プロパティ ADMIN_PASSWORD・SS_ID に入れる。
const PROPS = PropertiesService.getScriptProperties();
const PASSWORD = PROPS.getProperty('ADMIN_PASSWORD');
const SS_ID = PROPS.getProperty('SS_ID');

// パスワードが未設定のときは、誰も管理者として通さない
function isAdmin(pass) {
  return !!PASSWORD && String(pass) === String(PASSWORD);
}

// time列を必ずテキスト形式で書き込む（9-11などが数式解釈されるのを防ぐ）
function appendDailyRow(sheet, date, id, time, brk, name) {
  const row = sheet.getLastRow() + 1;
  sheet.getRange(row, 1).setValue(date);
  sheet.getRange(row, 2).setValue(String(id));
  sheet.getRange(row, 3).setNumberFormat('@').setValue(String(time));
  sheet.getRange(row, 4).setNumberFormat('@').setValue(String(brk || ''));
  sheet.getRange(row, 5).setValue(String(name));
}

// 読み取り：?mode=allMaster（固定シフト）／?mode=daiko&month=YYYY/MM（代行）／?date=YYYY/MM/DD（その日のシフト）
function doGet(e) {
  const ss = SpreadsheetApp.openById(SS_ID);
  const masterSheet = ss.getSheetByName('マスター');
  const dailySheet  = ss.getSheetByName('当日調整');

  if (e.parameter.mode === 'allMaster') {
    const data = masterSheet.getDataRange().getValues().slice(1);
    const result = data.map((r, i) => ({
      day:  r[0],
      id:   r[1],
      time: r[2],
      brk:  r[3] || '',
      name: r[4] || r[3],
      row:  i + 2
    }));
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  }

  if (e.parameter.mode === 'daiko') {
    const sheet = ss.getSheetByName('代行募集');
    const month = e.parameter.month;
    const data = sheet.getDataRange().getValues().slice(1);
    const result = data
      .filter(r => {
        if (!r[0]) return false;
        return Utilities.formatDate(new Date(r[0]), 'JST', 'yyyy/MM') === month;
      })
      .map(r => ({
        id:            String(r[1]),
        shiftId:       String(r[2]),
        requesterName: r[3],
        time:          String(r[4]),
        status:        r[5],
        applicantName: r[6] || '',
        date:          Utilities.formatDate(new Date(r[0]), 'JST', 'yyyy/MM/dd')
      }));
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const dateParam  = e.parameter.date;
  const targetDate = dateParam
    ? new Date(dateParam.replace(/\//g, '-') + 'T00:00:00+09:00')
    : new Date();

  const dayOfWeek = ['日','月','火','水','木','金','土'][targetDate.getDay()];
  const dateStr   = Utilities.formatDate(targetDate, 'JST', 'yyyy/MM/dd');
  const todayStr  = Utilities.formatDate(new Date(), 'JST', 'yyyy/MM/dd');

  // 過去データパージ（昨日までの「当日調整」は読み込みのたびに消す）
  const dailyRows = dailySheet.getDataRange().getValues();
  for (let i = dailyRows.length - 1; i >= 1; i--) {
    if (dailyRows[i][0]) {
      const d = Utilities.formatDate(new Date(dailyRows[i][0]), 'JST', 'yyyy/MM/dd');
      if (d < todayStr) dailySheet.deleteRow(i + 1);
    }
  }

  const masterData = masterSheet.getDataRange().getValues().slice(1)
    .filter(r => r[0] === dayOfWeek);

  const currentDaily = dailySheet.getDataRange().getValues().slice(1).filter(d => {
    if (!d[0]) return false;
    return Utilities.formatDate(new Date(d[0]), 'JST', 'yyyy/MM/dd') === dateStr;
  });

  // 名前が __DEL__ の行は「その日だけこの枠を消す」印
  const deletedIds = new Set(
    currentDaily
      .filter(d => (d[4] || d[3]) === '__DEL__')
      .map(d => String(d[1]))
  );
  const masterIds = new Set(masterData.map(m => String(m[1])));

  // 固定シフトに、その日の変更（同じ枠IDの最新の行）を重ねる
  const result = masterData
    .filter(m => !deletedIds.has(String(m[1])))
    .map(m => {
      const entries = currentDaily.filter(d =>
        String(d[1]) === String(m[1]) && (d[4] || d[3]) !== '__DEL__'
      );
      const latest = entries[entries.length - 1];
      return {
        id:          m[1],
        time:        latest ? latest[2] : m[2],
        brk:         latest ? (latest[3] || '') : (m[3] || ''),
        name:        latest ? (latest[4] || latest[3]) : (m[4] || m[3]),
        isChanged:   entries.length > 0,
        isTodayOnly: false
      };
    });

  // 固定シフトに無い枠＝その日だけ追加した枠
  const seenIds = new Set();
  const todayOnly = [];
  currentDaily.forEach(d => {
    const id   = String(d[1]);
    const name = d[4] || d[3];
    if (!masterIds.has(id) && !deletedIds.has(id) && !seenIds.has(id) && name !== '__DEL__') {
      todayOnly.push({ id, time: d[2], brk: d[3] || '', name: d[4] || d[3], isChanged: false, isTodayOnly: true });
      seenIds.add(id);
    }
  });

  return ContentService.createTextOutput(JSON.stringify([...result, ...todayOnly]))
    .setMimeType(ContentService.MimeType.JSON);
}

// 書き込み：本文のJSONの type で処理を分ける。固定シフト（マスター）を変える処理だけパスワードが要る
function doPost(e) {
  const p  = JSON.parse(e.postData.contents);
  const ss = SpreadsheetApp.openById(SS_ID);

  if (p.type === 'verify') {
    return ContentService.createTextOutput(
      isAdmin(p.pass) ? 'success' : 'auth_error'
    );
  }

  const targetDate = p.date
    ? new Date(p.date.replace(/\//g, '-') + 'T00:00:00+09:00')
    : new Date();

  if (p.type === 'directMaster') {
    if (!isAdmin(p.pass)) return ContentService.createTextOutput('auth_error');
    ss.getSheetByName('マスター').getRange(p.row, 3, 1, 3).setValues([[p.time, p.brk || '', p.name]]);
  }
  else if (p.type === 'deleteMasterRow') {
    if (!isAdmin(p.pass)) return ContentService.createTextOutput('auth_error');
    const rowNum = Number(p.row);
    if (rowNum >= 2) {
      ss.getSheetByName('マスター').deleteRow(rowNum);
    }
  }
  else if (p.type === 'addMaster') {
    if (!isAdmin(p.pass)) return ContentService.createTextOutput('auth_error');
    const sheet = ss.getSheetByName('マスター');
    const data  = sheet.getDataRange().getValues();
    let maxId = 0;
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === p.day) {
        const n = Number(data[i][1]);
        if (!isNaN(n) && n > maxId) maxId = n;
      }
    }
    sheet.appendRow([p.day, maxId + 1, p.time, p.brk || '', p.name]);
  }
  else if (p.type === 'daily') {
    appendDailyRow(ss.getSheetByName('当日調整'), targetDate, p.id, p.time, p.brk, p.name);
  }
  else if (p.type === 'dailyBulk') {
    const sheet = ss.getSheetByName('当日調整');
    p.items.forEach(item => {
      appendDailyRow(sheet, targetDate, item.id, item.time, item.brk, item.name);
    });
  }
  else if (p.type === 'addDaily') {
    const newId = 'T_' + new Date().getTime();
    appendDailyRow(ss.getSheetByName('当日調整'), targetDate, newId, p.time, p.brk, p.name);
  }
  else if (p.type === 'deleteDaily') {
    appendDailyRow(ss.getSheetByName('当日調整'), targetDate, p.id, '', '', '__DEL__');
  }
  else if (p.type === 'createDaiko') {
    const sheet = ss.getSheetByName('代行募集');
    const newId = 'D_' + new Date().getTime();
    const date  = new Date(p.date.replace(/\//g, '-') + 'T00:00:00+09:00');
    // time を文字列として明示的に保存（スプレッドシートが日付解釈しないよう先頭にスペース回避）
    sheet.appendRow([date, newId, String(p.shiftId), p.requesterName, String(p.time), '募集中', '']);
  }
  else if (p.type === 'applyDaiko') {
    const daikoSheet = ss.getSheetByName('代行募集');
    const dailySheet = ss.getSheetByName('当日調整');
    const rows = daikoSheet.getDataRange().getValues();

    // 代行募集シートを「決定」に更新
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][1]) === String(p.id)) {
        daikoSheet.getRange(i + 1, 6).setValue('決定');
        daikoSheet.getRange(i + 1, 7).setValue(p.applicantName);
        break;
      }
    }

    // フロントから受け取った値を直接当日調整シートに書き込む
    // （シートから読み直すと時刻型に変換されて壊れるため）
    // → その日のシフトの名前が、代わりに入る人に置き換わる
    const daikoDate = new Date(p.date.replace(/\//g, '-') + 'T00:00:00+09:00');
    appendDailyRow(dailySheet, daikoDate, p.shiftId, p.time, '', p.applicantName);

    return ContentService.createTextOutput(JSON.stringify({ result: 'success', affectedDate: p.date }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  return ContentService.createTextOutput('success');
}
