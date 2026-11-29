/**
 * 介護記録アプリ 専用の受け口（「介護記録アプリ（連携用）」のApps Script、または script.google.com の単独プロジェクトに貼る）
 *
 * 管理アプリのスプレッドシートとコードには書き込みません。
 *  1. 連絡帳PDFを、今の連絡帳フォルダに「YYYYMMDD/連絡帳YYYYMMDD_名前様.pdf」で保存する
 *     → 管理アプリの5分ごとの同期が今まで通り拾い、ご家族のページに出る
 *  2. 毎日16時に、その日に保存した連絡帳のご家族へLINEでお知らせする（このスプレッドシートで送信済みを管理）
 *     ご家族のLINE ID は管理アプリの「利用者リスト」を読むだけ（書き込まない）
 *  3. 経過記録PDFはマイドライブの「介護記録_経過記録PDF / YYYY-MM」に保存する
 *
 * スクリプト プロパティ
 *  ADMIN_KEY  : 介護記録アプリと共通の合言葉（空のあいだは誰でも使える）
 *  LINE_TOKEN : 公式アカウントのチャネルアクセストークン（管理アプリの mypage の1行目と同じもの）。空なら16時の通知はしない
 *
 * 最初に1回だけ：関数「setup」を選んで実行 → 承認 → ウェブアプリとしてデプロイ
 */

var DATA_SHEET_ID     = '1WTGc92lHdtT4wCwyjnGHUaL6XGOWVrCBF_eubR5pjQI';  // 介護記録アプリ（連携用）
var KANRI_SHEET_ID    = '1ZZTTcEyho9sXGW_3FvT-FFJ80uM-eKfFbtxAcFsWvhw';  // 管理アプリのスプレッドシート（読むだけ）
var RENRAKU_FOLDER_ID = '1iWqFJBU4u_JghiSIzyerSZPCQ0owZFGZ';             // 今の連絡帳フォルダ
var FAMILY_PAGE_URL   = 'https://script.google.com/macros/s/AKfycbwLCwQI3A2k08zaF-Xx_lGqsanJoLxq7TYw6DMGXrIuIOxHVPjGX4qkCuTzRHIRIfQDnQ/exec'; // ご家族のページ
var PDF_ROOT          = '介護記録_経過記録PDF';
var NOTIFY_HOUR       = 16;

/* ===== 最初に1回だけ実行 ===== */
function setup(){
  sheet_('連絡帳送信', ['保存日時','日付','利用者名','ファイルID','通知済み']);
  sheet_('介護記録_名簿', ['名前']);
  ScriptApp.getProjectTriggers().forEach(function(t){ if (t.getHandlerFunction() === 'notifyToday') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('notifyToday').timeBased().atHour(NOTIFY_HOUR).everyDays(1).inTimezone('Asia/Tokyo').create();
  DriveApp.getFolderById(RENRAKU_FOLDER_ID).getName();                       // 承認のため
  SpreadsheetApp.openById(KANRI_SHEET_ID).getSheetByName('利用者リスト').getLastRow();
  Logger.log('準備できました。次に「デプロイ」→「新しいデプロイ」→ ウェブアプリ で公開してください');
}

/* ===== 共通 ===== */
function json_(o){ o.ok = o.status === 'ok'; return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function deny_(key){
  var k = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY') || '';
  return (!k || key === k) ? null : json_({status:'error', message:'合言葉が違います'});
}
function sheet_(name, header){
  var ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(DATA_SHEET_ID), sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(header); sh.setFrozenRows(1); }
  return sh;
}
function folder_(parent, name){ var it = parent.getFoldersByName(name); return it.hasNext() ? it.next() : parent.createFolder(name); }
function today_(){ return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd'); }
function ymdOf_(v){ return v instanceof Date ? Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy-MM-dd') : String(v).replace(/\//g, '-'); }

/* ===== GET ===== */
function doGet(e){
  var p = e.parameter || {};
  var d = deny_(p.key); if (d) return d;
  if (p.action === 'ping') return json_({status:'ok', group:'未使用', line: PropertiesService.getScriptProperties().getProperty('LINE_TOKEN') ? '通知あり' : '通知なし'});
  if (p.action === 'photos') return json_({status:'ok', photos: []});      // LINEの写真取り込みは今は使わない
  if (p.action === 'plan') return json_(getPlan_(p.ym));
  return json_({status:'error', message:'不明な操作です'});
}

/* ===== POST ===== */
function doPost(e){
  var b; try { b = JSON.parse(e.postData.contents); } catch (err) { return json_({status:'error', message:'形式が違います'}); }
  var d = deny_(b.key); if (d) return d;
  try {
    if (b.action === 'savePlan') return json_(savePlan_(b.ym, b.plan));
    if (b.action === 'uploadPdf') return json_(b.kind === '連絡帳' ? uploadReport_(b) : uploadOther_(b));
    if (b.action === 'roster') {
      var sh = sheet_('介護記録_名簿', ['名前']);
      if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 1).clearContent();
      var names = b.names || [];
      if (names.length) sh.getRange(2, 1, names.length, 1).setValues(names.map(function(n){ return [n]; }));
      return json_({status:'ok', count: names.length});
    }
  } catch (err) { return json_({status:'error', message: String(err)}); }
  return json_({status:'error', message:'不明な操作です'});
}

/* ===== 月間予定表（1か月1行。A:年月 B:予定のJSON C:更新日時）。パソコンで読み込んだ予定をiPadが取ってくる ===== */
function planSheet_(){ return sheet_('介護記録_予定', ['年月','予定（JSON・介護記録アプリが書き込み）','更新日時']); }
function getPlan_(ym){
  if (!/^\d{4}-\d{2}$/.test(String(ym || ''))) return {status:'error', message:'年月がありません'};
  var rows = planSheet_().getDataRange().getDisplayValues();
  for (var i = 1; i < rows.length; i++) if (rows[i][0] === ym) return {status:'ok', plan: JSON.parse(rows[i][1]), at: rows[i][2]};
  return {status:'ok', plan: null};
}
function savePlan_(ym, plan){
  if (!/^\d{4}-\d{2}$/.test(String(ym || '')) || !plan || !plan.people || !plan.people.length) return {status:'error', message:'予定表が空です'};
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = planSheet_(), rows = sh.getDataRange().getDisplayValues(), row = 0;
    for (var i = 1; i < rows.length; i++) if (rows[i][0] === ym) { row = i + 1; break; }
    if (!row) row = sh.getLastRow() + 1;
    var at = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
    sh.getRange(row, 1, 1, 3).setNumberFormat('@').setValues([[ym, JSON.stringify({y: plan.y, m: plan.m, people: plan.people}), at]]);
    return {status:'ok', at: at};
  } finally { lock.releaseLock(); }
}

// 連絡帳PDF：自動アップロードツールと同じ置き場所・名前（名前は空白だけ取る。（障）・髙はそのまま）
function uploadReport_(b){
  var date = String(b.date || today_()), ymd = date.replace(/-/g, '');
  var name = String(b.name || '').replace(/[\s　]/g, '');
  if (!name) return {status:'error', message:'名前がありません'};
  var folder = folder_(DriveApp.getFolderById(RENRAKU_FOLDER_ID), ymd);
  var fname = '連絡帳' + ymd + '_' + name + '様.pdf', n = 1;
  while (folder.getFilesByName(fname).hasNext()) fname = '連絡帳' + ymd + '_' + name + '様_' + (n++) + '.pdf';
  var file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(b.data), 'application/pdf', fname));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  sheet_('連絡帳送信', ['保存日時','日付','利用者名','ファイルID','通知済み'])
    .appendRow([Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss'), date, name, file.getId(), false]);
  return {status:'ok', fileId: file.getId(), name: fname};
}
// 経過記録など：マイドライブ / 介護記録_経過記録PDF / YYYY-MM（同じ名前は置き換え）
function uploadOther_(b){
  var root = folder_(DriveApp.getRootFolder(), PDF_ROOT);
  var folder = folder_(root, String(b.date || today_()).slice(0, 7));
  var name = String(b.filename || '記録.pdf');
  var old = folder.getFilesByName(name); while (old.hasNext()) old.next().setTrashed(true);
  var file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(b.data), 'application/pdf', name));
  return {status:'ok', fileId: file.getId(), name: name};
}

/* ===== 毎日16時：その日の連絡帳だけ、ご家族1組につき1通 ===== */
function notifyToday(){
  var token = PropertiesService.getScriptProperties().getProperty('LINE_TOKEN');
  if (!token) return;
  var sh = sheet_('連絡帳送信', ['保存日時','日付','利用者名','ファイルID','通知済み']);
  var rows = sh.getDataRange().getValues();
  var users = SpreadsheetApp.openById(KANRI_SHEET_ID).getSheetByName('利用者リスト').getDataRange().getValues();
  var today = today_(), sent = {};
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][4] === true || ymdOf_(rows[i][1]) !== today) continue;
    for (var j = 1; j < users.length; j++) {
      var u = users[j];
      if (String(u[0]).replace(/[\s　]/g, '') !== rows[i][2] || !u[1] || u[5] === false || sent[u[1]]) continue;
      pushLine_(token, u[1], '【連絡帳の更新】\n' + u[0] + ' 様\n\n' +
        Utilities.formatDate(new Date(), 'Asia/Tokyo', 'M月d日') + 'の連絡帳が更新されました。\n以下のURLからご確認ください。\n\n' + FAMILY_PAGE_URL + '?token=' + u[2]);
      sent[u[1]] = true; Utilities.sleep(500);
    }
    sh.getRange(i + 1, 5).setValue(true);
  }
}
function pushLine_(token, to, text){
  UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: {Authorization: 'Bearer ' + token},
    payload: JSON.stringify({to: to, messages: [{type: 'text', text: text}]})
  });
}
