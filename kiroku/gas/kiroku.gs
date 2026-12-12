/**
 * 介護記録アプリ ⇔ シャイン管理アプリ 連携（管理アプリのApps Scriptに「kiroku」という名前のファイルで追加する）
 *
 * できること
 *  1. 介護記録アプリの連絡帳PDFを、今の連絡帳フォルダに「YYYYMMDD/連絡帳YYYYMMDD_名前様.pdf」で保存し、
 *     「連絡帳」シートにも1行足す（ご家族のページにはすぐ出る。LINEのお知らせは管理アプリの16時の通知でまとめて送る）
 *  2. 公式アカウントをスタッフのグループLINEに入れておくと、「名前」→「写真」で写真をドライブに保存し、
 *     介護記録アプリの連絡帳に取り込めるようにする
 *  3. 合言葉（スクリプト プロパティ ADMIN_KEY）を入れると、管理用の機能を合言葉なしでは使えなくする
 *  4. パソコンで読み込んだナーシングネットの月間予定表を「介護記録_予定」シートに置き、
 *     ほかの端末（iPad）は開いたときにそこから予定を取ってくる
 *  6. 写真やスキャンのレク予定・献立表を、Googleドライブの文字認識で読む（kOcr。一時ファイルはすぐ消す）
 *  5. 介護記録アプリの記録・連絡帳・名簿をこのスプレッドシートに保存する（iPadには残さない）
 *       介護記録_設定      … 利用者名簿・記録者・マイテンプレート・LINE写真の取り込み済み印
 *       介護記録_YYYY-MM   … その月の記録・本日の利用者・連絡帳（1件1行）
 *     連絡帳の写真は マイドライブ/介護記録_連絡帳写真/日付 に保存する
 *     ※ 利用者の情報を扱うので、合言葉（ADMIN_KEY）を設定するまでは使えない
 *
 * 使う設定（スクリプト プロパティ）
 *  ADMIN_KEY : 管理アプリ・介護記録アプリと共通の合言葉。空のあいだは今まで通り誰でも使える状態
 */

var KIROKU_PHOTO_ROOT = '介護記録_連絡帳写真';   // マイドライブ直下に自動で作るフォルダ名
var KIROKU_PDF_ROOT   = '介護記録_経過記録PDF';
var KIROKU_PHOTO_MIN  = 10;                    // 名前を送ってから何分間の写真をその人の分にするか

/* ===== 共通 ===== */
function kirokuJson_(o){ o.ok = o.status === 'ok'; return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function adminDeny_(key){
  var k = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY') || '';
  if (!k || key === k) return null;           // 合言葉が未設定なら今まで通り
  return kirokuJson_({status:'error', message:'合言葉が違います'});
}
function kirokuSheet_(name, header){
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(header); sh.setFrozenRows(1); }
  return sh;
}
function kirokuFolder_(parent, name){ var it = parent.getFoldersByName(name); return it.hasNext() ? it.next() : parent.createFolder(name); }
function kirokuRoot_(name){ var it = DriveApp.getRootFolder().getFoldersByName(name); return it.hasNext() ? it.next() : DriveApp.getRootFolder().createFolder(name); }
function kirokuToday_(){ return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd'); }
function kirokuKey_(s){ return String(s||'').replace(/[\s　]/g,'').replace(/(様|さま|さん)$/,'').replace(/^（障）/,'').replace(/髙/g,'高').replace(/﨑/g,'崎'); }

/* ===== GET（管理アプリの doGet から呼ばれる。介護記録用でなければ null） ===== */
function kirokuGet_(e){
  var p = e.parameter;
  if (['ping','photos','photo','plan'].indexOf(p.action) >= 0) { var deny = adminDeny_(p.key); if (deny) return deny; }
  if (p.action === 'plan') return kirokuJson_(kirokuGetPlan_(p.ym));
  if (p.action === 'kConfig' || p.action === 'kDays') {
    var need = kirokuNeedKey_(p.key); if (need) return need;
    return kirokuJson_(p.action === 'kConfig' ? kirokuConfig_() : kirokuDays_(p.from, p.to));
  }
  if (p.action === 'ping') return kirokuJson_({status:'ok', group: PropertiesService.getScriptProperties().getProperty('KIROKU_GROUP_ID') ? '登録済み' : '未登録'});
  if (p.action === 'photos') {
    var rows = kirokuSheet_('連絡帳写真', ['受信日時','日付','利用者名','ファイルID','送信者']).getDataRange().getValues().slice(1);
    var list = rows.filter(function(r){
      var d = r[1] instanceof Date ? Utilities.formatDate(r[1],'Asia/Tokyo','yyyy-MM-dd') : String(r[1]);
      return d === p.date;
    }).map(function(r){ return {at: String(r[0]), name: r[2], id: r[3]}; });
    return kirokuJson_({status:'ok', photos: list});
  }
  if (p.action === 'photo') {
    var blob = DriveApp.getFileById(p.id).getBlob();
    return kirokuJson_({status:'ok', type: blob.getContentType(), data: Utilities.base64Encode(blob.getBytes())});
  }
  return null;
}

/* ===== POST（管理アプリの doPost から呼ばれる。介護記録用でなければ null） ===== */
function kirokuPost_(json){
  if (['uploadPdf','roster','savePlan'].indexOf(json.action) >= 0) { var deny = adminDeny_(json.key); if (deny) return deny; }
  if (json.action === 'kSync' || json.action === 'kPhoto') {
    var need = kirokuNeedKey_(json.key); if (need) return need;
    var lock = LockService.getScriptLock(); lock.waitLock(25000);
    try { return kirokuJson_(json.action === 'kSync' ? kirokuSync_(json.ops || [], json.who) : kirokuSavePhoto_(json)); }
    catch (err) { return kirokuJson_({status:'error', message: String(err)}); }
    finally { lock.releaseLock(); }
  }
  if (json.action === 'kAbsUndo') {
    var needA = kirokuNeedKey_(json.key); if (needA) return needA;
    var lockA = LockService.getScriptLock(); lockA.waitLock(25000);
    try { return kirokuJson_(kirokuAbsUndo_(String(json.uid || ''), String(json.d || ''))); }
    catch (err) { return kirokuJson_({status:'error', message: String(err)}); }
    finally { lockA.releaseLock(); }
  }
  if (json.action === 'kOcr') {
    var needO = kirokuNeedKey_(json.key); if (needO) return needO;
    try { return kirokuJson_(kirokuOcr_(json)); }
    catch (err) { return kirokuJson_({status:'error', message: String(err)}); }
  }
  if (json.action === 'kStt') {
    var needS = kirokuNeedKey_(json.key); if (needS) return needS;
    try { return kirokuJson_(kirokuStt_(json)); }
    catch (err) { return kirokuJson_({status:'error', message: String(err)}); }
  }
  if (json.action === 'savePlan') {
    try { return kirokuJson_(kirokuSavePlan_(json.ym, json.plan)); }
    catch (err) { return kirokuJson_({status:'error', message: String(err)}); }
  }
  if (json.action === 'uploadPdf') {
    try { return kirokuJson_(json.kind === '連絡帳' ? kirokuUploadReport_(json) : kirokuUploadOther_(json)); }
    catch (err) { return kirokuJson_({status:'error', message: String(err)}); }
  }
  if (json.action === 'roster') {
    var sh = kirokuSheet_('介護記録_名簿', ['名前']);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 1).clearContent();
    var names = json.names || [];
    if (names.length) sh.getRange(2, 1, names.length, 1).setValues(names.map(function(n){ return [n]; }));
    return kirokuJson_({status:'ok', count: names.length});
  }
  return null;
}

/* ===== 記録の保存（1件1行。A:キー B:種類 C:日付 D:中身のJSON E:更新日時） =====
   種類 e=記録 a=本日の利用者 r=連絡帳（月ごとのシート） / u=利用者 c=設定 l=LINE写真の取り込み済み（設定シート） */
function kirokuNeedKey_(key){
  var k = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY') || '';
  if (!k) return kirokuJson_({status:'error', message:'管理アプリに合言葉（ADMIN_KEY）が設定されていません'});
  if (key !== k) return kirokuJson_({status:'error', message:'合言葉が違います'});
  return null;
}
var KIROKU_HEAD = ['キー','種類','日付','内容（JSON・介護記録アプリが書き込み）','更新日時'];
function kirokuDataSheet_(t, d){
  var name = (t === 'e' || t === 'a' || t === 'r') ? '介護記録_' + String(d).slice(0, 7) : '介護記録_設定';
  var sh = kirokuSheet_(name, KIROKU_HEAD);
  if (sh.getRange(1, 1).getNumberFormat() !== '@') sh.getRange('A:C').setNumberFormat('@');
  return sh;
}
function kirokuRows_(sh){
  var n = sh.getLastRow(); if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, 5).getDisplayValues();
}
function kirokuConfig_(){
  var rows = kirokuRows_(kirokuDataSheet_('c')), out = {status:'ok', users:[], conf:{}, line:[]};
  rows.forEach(function(r){
    var v; try { v = JSON.parse(r[3]); } catch (e) { return; }
    if (r[1] === 'u') out.users.push(v);
    else if (r[1] === 'c') out.conf[r[0].slice(2)] = v;
    else if (r[1] === 'l') out.line.push(r[0].slice(2));
  });
  return out;
}
function kirokuDays_(from, to){
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(from)) || !/^\d{4}-\d{2}-\d{2}$/.test(String(to))) return {status:'error', message:'日付がありません'};
  var abs = [];
  try { abs = kirokuAbsence_(from, to); } catch (e) { abs = []; }   // 先にお休みを反映してから読む
  var ss = SpreadsheetApp.getActiveSpreadsheet(), out = [], months = {};
  var y = +from.slice(0, 4), m = +from.slice(5, 7), ym;
  while ((ym = y + '-' + ('0' + m).slice(-2)) <= to.slice(0, 7) && Object.keys(months).length < 13) { months[ym] = true; if (++m > 12) { m = 1; y++; } }
  Object.keys(months).forEach(function(ym){
    var sh = ss.getSheetByName('介護記録_' + ym); if (!sh) return;
    kirokuRows_(sh).forEach(function(r){
      if (r[2] < from || r[2] > to) return;
      try { out.push({t: r[1], k: r[0].slice(2), d: r[2], v: JSON.parse(r[3])}); } catch (e) {}
    });
  });
  return {status:'ok', rows: out, abs: abs.filter(function(a){ return a.k !== 'add'; }), add: abs.filter(function(a){ return a.k === 'add'; })};
}

/* ===== 申し送りボードの「お休み・キャンセル」を介護記録に反映 =====
   申し送りボードのスプレッドシートIDはスクリプトプロパティ MOUSHI_SS_ID に入れる（公開リポジトリには書かない）。
   区分「欠席・変更」で、内容に お休み／欠席／キャンセル／入院／中止 がある申し送りが対象（ほかの区分でも「お休みです」などはっきりした文なら対象）。
   今日以降の日だけ、その日の「本日の利用者」から1回だけ外す（後でスタッフが戻した場合はそのまま）。
   間違いで申し送りを消した（または区分・内容を直した）ときは、外した人をその日の利用者に戻す。 */
var KIROKU_ABS_RE = /休み|お休|欠席|キャンセル|入院|中止|来られない|来所なし|利用なし/;
// 区分が「欠席・変更」以外（その他など）でも、はっきりお休みと分かる文は対象にする（入浴・昼寝の「お休み」は除く）
var KIROKU_ABS_STRONG = /お?休み(です|になります|になる|の連絡|します|させ|とのこと|との連絡)|欠席|キャンセル|入院|来られない|来所なし|利用なし/;
var KIROKU_ABS_NOT = /入浴|風呂|シャワー|清拭|午睡|昼寝|休憩|休まれ|休んで|休息|ベッド|横にな|食後|少し|しばらく|ソファ/;
var KIROKU_ADD_RE = /追加|振替|振り替え/;
function kirokuIsAbs_(cat, text){
  cat = String(cat); text = String(text);
  if (cat === '欠席・変更') return KIROKU_ABS_RE.test(text);
  return KIROKU_ABS_STRONG.test(text) && !KIROKU_ABS_NOT.test(text);
}
function kirokuYmd_(dt){ return Utilities.formatDate(dt, 'Asia/Tokyo', 'yyyy-MM-dd'); }
function kirokuAddDays_(ymd, n){ var p = ymd.split('-'); return kirokuYmd_(new Date(+p[0], +p[1] - 1, +p[2] + n, 12)); }
// 月・日 → 日付（登録日の近く。過ぎた日付なら来年／来月）
function kirokuMd_(ref, m, d){
  var y = +ref.slice(0, 4), s = function(yy){ return yy + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2); };
  if (m < 1 || m > 12 || d < 1 || d > 31) return '';
  return s(y) < kirokuAddDays_(ref, -60) ? s(y + 1) : s(y);
}
function kirokuDayOnly_(ref, d){
  var y = +ref.slice(0, 4), m = +ref.slice(5, 7);
  if (d < 1 || d > 31) return '';
  if (d < +ref.slice(8, 10) - 3) { if (++m > 12) { m = 1; y++; } }
  return y + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2);
}
// 申し送り1件 → [{d: 日付, k: 'abs'(お休み) | 'add'(追加・振替)}]
// 文の中の日付（本日・明日・12/14・25日・12/14〜22日）を読み、文の内容でお休みか追加かを決める
function kirokuMoushiDays_(cat, text, base, reg){
  text = String(text || '').replace(/[０-９]/g, function(c){ return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); }).replace(/／/g, '/');
  var absOk = kirokuIsAbs_(cat, text), out = {}, put = function(d, k){ if (d) out[d + '|' + k] = {d: d, k: k}; };
  var sens = text.split(/[。\n！!]+/), anyTok = /本日|今日|明日|\d{1,2}\s*([\/月]\s*\d{1,2}|日)|\d{1,2}(?=\s*(が|は)\s*(お?休|欠席|キャンセル))/.test(text);
  sens.forEach(function(sen){
    if (!sen.trim()) return;
    var isAbs = absOk && KIROKU_ABS_RE.test(sen) && !(cat !== '欠席・変更' && KIROKU_ABS_NOT.test(sen));
    var isAdd = KIROKU_ADD_RE.test(sen) || /に(利用)?変更/.test(sen);
    if (/ても|場合|ないように|受け付け|かもしれ|予定は未定/.test(sen)) return;   // 「休みの連絡があっても〜」など、決まったことではない文
    if (!isAbs && !isAdd) return;
    var toks = [], re = /(本日|今日)|(明後日)|(明日)|(\d{1,2})\s*[\/月]\s*(\d{1,2})\s*日?|(\d{1,2})\s*日|(\d{1,2})(?=\s*(?:が|は)\s*(?:お?休|欠席|キャンセル))/g, mt;
    while ((mt = re.exec(sen))) {
      var d = mt[1] ? base : mt[2] ? kirokuAddDays_(reg, 2) : mt[3] ? kirokuAddDays_(reg, 1)
        : mt[4] ? kirokuMd_(reg, +mt[4], +mt[5]) : kirokuDayOnly_(reg, +(mt[6] || mt[7]));
      toks.push({d: d, s: mt.index, e: mt.index + mt[0].length});
    }
    // 「12/14〜22日」は間の日もすべて
    for (var i = 0; i + 1 < toks.length; i++) {
      var mid = sen.slice(toks[i].e, toks[i + 1].s);
      if (/^\s*(\([^)]*\)|（[^）]*）)?\s*[〜~～\-ー]\s*$/.test(mid) && toks[i].d && toks[i + 1].d > toks[i].d) {
        var x = toks[i].d, n = 0; toks[i].range = [];
        while ((x = kirokuAddDays_(x, 1)) < toks[i + 1].d && n++ < 31) toks[i].range.push(x);
      }
    }
    if (!toks.length) {   // 日付が書いていない文は、文全体にも日付がないときだけ「対象日」のこととする
      if (anyTok) return;
      if (isAbs && !isAdd && /休み|お休|欠席|キャンセル|中止|来られない|来所なし|利用なし|入院(の|す|し|に|と|中|予定)/.test(sen)) put(base, 'abs');
      else if (isAdd && !isAbs && /追加/.test(sen) && !/毎週|毎月|より|から|以降/.test(text)) put(base, 'add');   // 「1月より毎週」などは予定表で
      return;
    }
    toks.forEach(function(t){
      var after = sen.slice(t.e, t.e + 8), k;
      if (/^\s*(\([^)]*\)|（[^）]*）)?\s*(の\s*(ご)?利用)?\s*を/.test(after)) k = 'abs';                         // 26日を25日に変更 → 26日はお休み
      else if (/^\s*(\([^)]*\)|（[^）]*）)?\s*の\s*振/.test(after)) k = 'abs';                // 18日の振替として → 18日はお休み
      else if (isAdd && (/^\s*(\([^)]*\)|（[^）]*）)?\s*に(利用)?変更/.test(after) || /振替|振り替え/.test(sen.slice(0, t.s)) || /追加/.test(sen))) k = 'add';
      else if (isAbs) k = 'abs';
      if (!k) return;
      put(t.d, k); (t.range || []).forEach(function(x){ put(x, k); });
    });
  });
  return Object.keys(out).map(function(k){ return out[k]; });
}
function kirokuAbsence_(from, to){
  var id = PropertiesService.getScriptProperties().getProperty('MOUSHI_SS_ID');
  if (!id) return [];
  var cache = CacheService.getScriptCache(), ck = 'kabs_' + from + '_' + to, hit = cache.get(ck);
  if (hit) return JSON.parse(hit);
  var sh = SpreadsheetApp.openById(id).getSheetByName('申し送り');
  if (!sh) return [];   // シートが読めないときは何も変えない（全員を戻してしまわないように）
  var tz = 'Asia/Tokyo', today = kirokuToday_(), all = [], alive = {};
  if (sh.getLastRow() >= 2) sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues().forEach(function(r){
    if (!r[0] || !r[3] || String(r[3]).trim() === '全体') return;
    var reg = r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'yyyy-MM-dd') : String(r[1]).trim().slice(0, 10).replace(/\//g, '-').replace(/-(\d)(?=-|$)/g, '-0$1');
    var base = r[2] instanceof Date ? Utilities.formatDate(r[2], tz, 'yyyy-MM-dd') : String(r[2]).trim();
    if (!/^\d{4}-\d{2}-\d{2}$/.test(reg)) reg = /^\d{4}-\d{2}-\d{2}$/.test(base) ? base : today;
    if (!/^\d{4}-\d{2}-\d{2}$/.test(base)) base = reg;
    var days = kirokuMoushiDays_(r[4], r[5], base, reg);
    if (!days.length) return;
    alive[String(r[0])] = 1;
    days.forEach(function(x){ all.push({id: String(r[0]), d: x.d, k: x.k, name: String(r[3]).trim(), text: String(r[5]).trim()}); });
  });
  var users = {}, cx = kirokuAbsCx_();
  if (all.length) kirokuConfig_().users.forEach(function(u){ users[kirokuKey_(u.n)] = u.id; });
  all.forEach(function(it){ it.uid = users[kirokuKey_(it.name)] || ''; });
  all = all.filter(function(it){ return !(it.k === 'abs' && cx[it.uid + '|' + it.d]); });   // 記録アプリの「取り消し」で戻した人・日はお休みにしない
  kirokuApplyAbsence_(all.filter(function(it){ return it.uid && it.d >= today && it.d >= from && it.d <= to; }), alive, today);
  var items = all.filter(function(it){ return it.d >= from && it.d <= to; });
  cache.put(ck, JSON.stringify(items), 20);
  return items;
}
function kirokuAbsCx_(){
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('KIROKU_ABS_CX') || '{}'); } catch (e) { return {}; }
}
// 記録アプリの「↩ 取り消し」：申し送りのお休みを、記録アプリの中だけ取り消して利用者に戻す（申し送りボードはそのまま）
function kirokuAbsUndo_(uid, d){
  if (!uid || !/^\d{4}-\d{2}-\d{2}$/.test(d || '')) return {status:'error', message:'利用者または日付がありません'};
  var cx = kirokuAbsCx_(), keys;
  cx[uid + '|' + d] = 1;
  keys = Object.keys(cx);
  if (keys.length > 400) { var keep = {}; keys.slice(-400).forEach(function(k){ keep[k] = 1; }); cx = keep; }
  PropertiesService.getScriptProperties().setProperty('KIROKU_ABS_CX', JSON.stringify(cx));
  var r = kirokuAttEdit_(d, uid, true);
  CacheService.getScriptCache().remove('kabs_' + d + '_' + d);
  return {status:'ok', added: r === true};
}
// その日の「本日の利用者」から外す／戻す。戻り値：実際に変えたか
function kirokuAttEdit_(d, uid, add){
  var sh = kirokuDataSheet_('a', d), rows = kirokuRows_(sh), row = -1;
  rows.forEach(function(r, i){ if (r[0] === 'a:' + d) row = i + 2; });
  if (row < 0) return null;   // その日がまだ作られていない
  var ids; try { ids = JSON.parse(rows[row - 2][3]); } catch (e) { return null; }
  var has = ids.indexOf(uid) >= 0;
  if (add ? has : !has) return false;
  var nx = add ? ids.concat([uid]) : ids.filter(function(x){ return x !== uid; });
  sh.getRange(row, 1, 1, 5).setValues([['a:' + d, 'a', d, JSON.stringify(nx), Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss')]]);
  return true;
}
// KIROKU_ABS_DONE = {'申し送りID|利用者ID|日付|abs/add': {d: 日付, rm: 実際に変えたか, k: 'abs'/'add'}}（古い形 '申し送りID|利用者ID' も読む）
function kirokuApplyAbsence_(items, alive, today){
  var props = PropertiesService.getScriptProperties(), done = {};
  try { var o = JSON.parse(props.getProperty('KIROKU_ABS_DONE') || '{}'); if (!Array.isArray(o)) done = o; } catch (e) {}
  var keyOf = function(it){ return it.id + '|' + it.uid + '|' + it.d + '|' + it.k; };
  var isDone = function(it){ var old = done[it.id + '|' + it.uid]; return !!done[keyOf(it)] || !!(old && old.d === it.d && it.k === 'abs'); };
  var todo = items.filter(function(it){ return !isDone(it); });
  var gone = Object.keys(done).filter(function(k){ return !alive[k.split('|')[0]]; });
  if (!todo.length && !gone.length) return;
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    todo.forEach(function(it){
      var r = kirokuAttEdit_(it.d, it.uid, it.k === 'add');
      if (r !== null) done[keyOf(it)] = {d: it.d, rm: r, k: it.k};
    });
    gone.forEach(function(k){
      var x = done[k] || {}, uid = k.split('|')[1], kind = x.k || 'abs';
      // 同じ人・同じ日・同じ種類の申し送りがまだ別にあれば、そちらに引き継ぐ
      var other = items.filter(function(it){ return it.uid === uid && it.d === x.d && it.k === kind && done[keyOf(it)]; })[0];
      if (other) { if (x.rm) done[keyOf(other)].rm = true; }
      else if (x.rm && x.d && x.d >= today) kirokuAttEdit_(x.d, uid, kind !== 'add');   // 申し送りを消した → 元に戻す
      delete done[k];
    });
    var keys = Object.keys(done), keep = {};
    keys.slice(-600).forEach(function(k){ keep[k] = done[k]; });
    props.setProperty('KIROKU_ABS_DONE', JSON.stringify(keep));
  } finally { lock.releaseLock(); }
}
// ops: [{t, k, d, v}]。v が null なら消す
function kirokuSync_(ops, who){
  var groups = {};
  ops.forEach(function(o){
    if (!/^[eaurcl]$/.test(o.t) || !o.k) return;
    if (/^[ear]$/.test(o.t) && !/^\d{4}-\d{2}-\d{2}$/.test(String(o.d))) return;
    var sh = kirokuDataSheet_(o.t, o.d), name = sh.getName();
    (groups[name] = groups[name] || {sh: sh, ops: []}).ops.push(o);
  });
  var at = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss'), n = 0, logs = [];
  Object.keys(groups).forEach(function(name){
    var g = groups[name], sh = g.sh, rows = kirokuRows_(sh), rowOf = {}, oldOf = {}, add = [], del = [];
    rows.forEach(function(r, i){ rowOf[r[0]] = i + 2; oldOf[r[0]] = r[3]; });
    g.ops.forEach(function(o){
      var key = o.t + ':' + o.k, row = rowOf[key], before = row ? oldOf[key] : '';
      if (o.v === null || o.v === undefined) {
        if (row) { del.push(row); delete rowOf[key]; logs.push(kirokuLogRow_(at, who, o, '削除', before, '')); }
      } else {
        var after = JSON.stringify(o.v), vals = [[key, o.t, o.d || '', after, at]];
        if (row) { if (before !== after) logs.push(kirokuLogRow_(at, who, o, '変更', before, after)); sh.getRange(row, 1, 1, 5).setValues(vals); oldOf[key] = after; }
        else { add.push(vals[0]); rowOf[key] = -1; logs.push(kirokuLogRow_(at, who, o, '新規', '', after)); }
      }
      n++;
    });
    if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 5).setValues(add);
    del.sort(function(a, b){ return b - a; }).forEach(function(r){ sh.deleteRow(r); });
  });
  try { kirokuWriteLog_(logs); } catch (e) {}   // 変更ログが書けなくても記録の保存は止めない
  try { kirokuAccSave_(ops, who, at); } catch (e) {}   // 事故・ヒヤリハットをドライブにためる（失敗しても保存は止めない）
  return {status:'ok', count: n, at: at};
}

/* ===== 事故・ヒヤリハットをドライブの「事故、苦情処理・虐待防止委員会」にためる =====
   スクリプトのプロパティ
   ・KIROKU_ACC_FOLDER  … 事故報告-振興局 フォルダのID。事故は 利用者名のフォルダ に報告書（スプレッドシート）＋一覧シート「事故記録一覧（介護記録アプリ）」
   ・KIROKU_HIYARI_FORM  … 「ヒヤリハット報告フォーム」のID。ヒヤリハットはフォームの回答として送る（フォームの集計にも出る）
     アプリで直すと前の回答を消して送り直し、消すと回答を消す。
   ・KIROKU_HIYARI_SHEET … 「ヒヤリハット報告フォーム（回答）」スプレッドシートのID。回答を消したときにこのシートの行も消す
     （KIROKU_HIYARI_FORM が無いときは、このシートに同じ列で直接1行入れる） */
var KIROKU_ACC_HEAD = ['記録ID','発生日','時刻','利用者','区分','何が起きたか','場所','状況','けがの程度','その場の処置・対応','連絡した先','連絡の時刻・相手','再発防止（原因と対策）','記録者','報告書','更新日時','状態'];
function kirokuAccSave_(ops, who, at){
  var props = PropertiesService.getScriptProperties();
  var fAcc = props.getProperty('KIROKU_ACC_FOLDER'), sHiy = props.getProperty('KIROKU_HIYARI_SHEET'), fmHiy = props.getProperty('KIROKU_HIYARI_FORM');
  if (!fAcc && !sHiy && !fmHiy) return;
  var list = ops.filter(function(o){ return o.t === 'e' && (o.v ? o.v.kind === 'acc' : true); });
  if (!list.length) return;
  var docs = JSON.parse(props.getProperty('KIROKU_ACC_DOCS') || '{}'), names = null, changed = false;
  var nameOf = function(uid){ if (!names) { names = {}; kirokuConfig_().users.forEach(function(u){ names[u.id] = String(u.n || ''); }); } return (names[uid] || '').replace(/^（障）/, ''); };
  var drop = function(id, prev){                 // 前に入れた先から外す
    if (prev.f === 'fr') kirokuHiyariForm_(fmHiy, sHiy, null, '', '', prev);
    else if (prev.f === 'form') kirokuHiyariRow_(sHiy, null, '', '', prev.ts);
    else { kirokuAccRow_(prev.f, prev.type, id, null, '', '', at); try { DriveApp.getFileById(prev.doc).setTrashed(true); } catch (e) {} }
  };
  list.forEach(function(o){
    var id = String(o.k), prev = docs[id];
    if (prev && prev.f !== 'form' && prev.f !== 'fr' && prev.type === 'ヒヤリハット') prev = null;   // 前の版（ヒヤリハット フォルダ）に入れたものは見ない
    if (!o.v) {                                  // 削除
      if (!prev) return;
      if (prev.f === 'fr' || prev.f === 'form') drop(id, prev); else kirokuAccRow_(prev.f, prev.type, id, null, '', '', at);
      delete docs[id]; changed = true; return;
    }
    var x = o.v.data || {}, type = x.type === 'ヒヤリハット' ? 'ヒヤリハット' : '事故';
    var nm = nameOf(o.v.uid) || '', by = o.v.by || who || '';
    if (type === 'ヒヤリハット') {
      if (fmHiy) {                               // フォームの回答として送る
        if (prev && prev.f !== 'fr') { drop(id, prev); prev = null; }
        var fr = kirokuHiyariForm_(fmHiy, sHiy, o.v, nm, by, prev);
        docs[id] = {f: 'fr', type: type, rid: fr.rid, ts: fr.ts}; changed = true;
        return;
      }
      if (!sHiy) return;
      if (prev && prev.f !== 'form') { drop(id, prev); prev = null; }
      docs[id] = {f: 'form', type: type, ts: kirokuHiyariRow_(sHiy, o.v, nm, by, prev && prev.ts)}; changed = true;
      return;
    }
    if (!fAcc) return;
    if (prev && prev.f !== fAcc) { drop(id, prev); prev = null; }
    var docId = kirokuAccDoc_(fAcc, type, nm || '（利用者不明）', o.v, x, by, prev && prev.doc);
    kirokuAccRow_(fAcc, type, id, o.v, nm || '（利用者不明）', by, at, docId);
    docs[id] = {f: fAcc, type: type, doc: docId}; changed = true;
  });
  if (changed) props.setProperty('KIROKU_ACC_DOCS', JSON.stringify(docs));
}
/* ヒヤリハット報告フォームの回答シートに1行（列：タイムスタンプ・報告日・報告者名・報告者の所属・発生日時・利用者名・発生場所・発生状況・発生後どうしましたか？・連絡の有無・今後の対応） */
var KIROKU_HIYARI_PLACE = {'ホール':'食堂兼機能訓練室', '脱衣所':'脱衣場兼洗濯室', '送迎車':'送迎車内'};
var KIROKU_HIYARI_TELL = {'ご家族':'利用者の家族等（関係者）へ連絡した。', 'ケアマネジャー':'ケアマネージャーへ連絡した。', '主治医':'病院へ連絡した。',
  '管理者':'施設へ連絡した。', '市町村（事故報告）':'市役所等（長寿福祉課、県南局等）へ連絡した。'};
function kirokuHiyariRow_(sid, v, nm, by, ts){
  var ss = SpreadsheetApp.openById(sid), sh = ss.getSheetByName('フォームの回答 1') || ss.getSheets()[0];
  var last = sh.getLastRow(), row = 0;
  if (ts && last > 1) {
    var a = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < a.length; i++) if (a[i][0] instanceof Date && a[i][0].getTime() === ts) { row = i + 2; break; }
  }
  if (!v) { if (row) sh.deleteRow(row); return 0; }
  var x = v.data || {}, d = String(v.d || ''), tm = String(v.time || '').match(/(\d{1,2}):(\d{2})/);
  var ymd = d.split('-').map(Number), when = new Date(ymd[0], ymd[1] - 1, ymd[2], tm ? +tm[1] : 0, tm ? +tm[2] : 0);
  var norm = function(s){ return String(s || '').replace(/[\s　]/g, ''); }, team = '';
  if (last > 1) {                                // 所属：同じ人が前にフォームで答えた所属
    var cd = sh.getRange(2, 3, last - 1, 2).getValues();
    for (var j = cd.length - 1; j >= 0; j--) if (norm(cd[j][0]) && norm(cd[j][0]) === norm(by)) { team = cd[j][1]; break; }
  }
  var tell = String(x.tell || '').split('・').filter(String).map(function(t){ return KIROKU_HIYARI_TELL[t] || t; });
  if (!tell.length) tell = ['連絡はしていない。'];
  var tellTxt = tell.join(', ') + (x.tellAt ? '（' + x.tellAt + '）' : '');
  var what = (x.cat ? '【' + x.cat + '】' : '') + (x.what || '');
  var after = (x.act || '') + (x.hurt ? (x.act ? '\n' : '') + 'けがの程度：' + x.hurt : '');
  var stamp = row ? sh.getRange(row, 1).getValue() : new Date();
  var vals = [[stamp, new Date(ymd[0], ymd[1] - 1, ymd[2]), by, team, when, nm, KIROKU_HIYARI_PLACE[x.place] || x.place || '', what, after, tellTxt, x.prevent || '']];
  if (!row) row = last + 1;
  sh.getRange(row, 1, 1, vals[0].length).setValues(vals);
  return stamp.getTime();
}
/* ヒヤリハット報告フォームに回答として送る（直すときは前の回答と回答シートの行を消してから送り直す） */
function kirokuHiyariVals_(sid, v, by){         // フォームの各質問に入れる値（回答シートと同じ中身）
  var x = v.data || {}, d = String(v.d || ''), tm = String(v.time || '').match(/(\d{1,2}):(\d{2})/);
  var ymd = d.split('-').map(Number), norm = function(s){ return String(s || '').replace(/[\s　]/g, ''); }, team = '';
  if (sid) { try {
    var sh = SpreadsheetApp.openById(sid).getSheetByName('フォームの回答 1'), last = sh ? sh.getLastRow() : 0;
    if (last > 1) { var cd = sh.getRange(2, 3, last - 1, 2).getValues();
      for (var j = cd.length - 1; j >= 0; j--) if (norm(cd[j][0]) && norm(cd[j][0]) === norm(by)) { team = cd[j][1]; break; } }
  } catch (e) {} }
  var tell = String(x.tell || '').split('・').filter(String).map(function(t){ return KIROKU_HIYARI_TELL[t] || t; });
  if (!tell.length) tell = ['連絡はしていない。'];
  var after = (x.act || '') + (x.hurt ? (x.act ? '\n' : '') + 'けがの程度：' + x.hurt : '') + (x.tellAt ? '\n連絡：' + x.tellAt : '');
  // フォームの日付・日時はUTCの値で入るので、UTCで組み立てる（日本時間で作ると9時間ずれる）
  return {day: new Date(Date.UTC(ymd[0], ymd[1] - 1, ymd[2])), when: new Date(Date.UTC(ymd[0], ymd[1] - 1, ymd[2], tm ? +tm[1] : 0, tm ? +tm[2] : 0)), team: team, tell: tell,
    place: KIROKU_HIYARI_PLACE[x.place] || x.place || 'その他', what: (x.cat ? '【' + x.cat + '】' : '') + (x.what || ''), after: after, prevent: x.prevent || ''};
}
function kirokuHiyariForm_(fid, sid, v, nm, by, prev){
  var form = FormApp.openById(fid);
  if (prev && prev.rid) {
    try { form.deleteResponse(prev.rid); } catch (e) {}
    if (sid && prev.ts) { try {                  // 回答シートの行も消す（タイムスタンプの秒で見分ける）
      var sh = SpreadsheetApp.openById(sid).getSheetByName('フォームの回答 1'), last = sh ? sh.getLastRow() : 0;
      if (last > 1) { var a = sh.getRange(2, 1, last - 1, 1).getValues();
        for (var i = a.length - 1; i >= 0; i--) if (a[i][0] instanceof Date && Math.abs(Math.floor(a[i][0].getTime() / 1000) - prev.ts) <= 1) { sh.deleteRow(i + 2); break; } }
    } catch (e) {} }
  }
  if (!v) return null;
  var q = kirokuHiyariVals_(sid, v, by), items = {}, r = form.createResponse();
  form.getItems().forEach(function(it){ items[it.getTitle()] = it; });
  var put = function(title, f){ var it = items[title]; if (!it) return; try { r.withItemResponse(f(it)); } catch (e) {} };
  var orNone = function(s){ return String(s || '').trim() || '（記入なし）'; };
  put('報告日', function(it){ return it.asDateItem().createResponse(q.day); });
  put('報告者名', function(it){ return it.asTextItem().createResponse(orNone(by)); });
  put('報告者の所属', function(it){ return it.asMultipleChoiceItem().createResponse(q.team || '（未登録）'); });
  put('ヒヤリハット発生日時', function(it){ return it.asDateTimeItem().createResponse(q.when); });
  if (nm) put('利用者名', function(it){ return it.asTextItem().createResponse(nm); });
  put('発生場所', function(it){ return it.asMultipleChoiceItem().createResponse(q.place); });
  put('発生状況', function(it){ return it.asParagraphTextItem().createResponse(orNone(q.what)); });
  put('発生後どうしましたか？', function(it){ return it.asParagraphTextItem().createResponse(orNone(q.after)); });
  put('連絡の有無', function(it){ return it.asCheckboxItem().createResponse(q.tell); });
  put('今後の対応', function(it){ return it.asParagraphTextItem().createResponse(orNone(q.prevent)); });
  var res = r.submit();
  return {rid: res.getId(), ts: Math.floor(res.getTimestamp().getTime() / 1000)};
}
/* ヒヤリハット報告フォームを使えるようにする（エディタで1回実行して、Googleの承認を押す。フォームの質問が読めるかを確かめるだけで、回答は送らない） */
function 介護記録_ヒヤリフォームを使えるようにする(){
  var fid = PropertiesService.getScriptProperties().getProperty('KIROKU_HIYARI_FORM');
  if (!fid) { Logger.log('スクリプトのプロパティ KIROKU_HIYARI_FORM が空です'); return; }
  var titles = FormApp.openById(fid).getItems().map(function(it){ return it.getTitle(); });
  Logger.log('フォームの質問 ' + titles.length + '件：' + titles.join(' / '));
}
function kirokuAccRow_(fid, type, id, v, nm, by, at, docId){
  var folder = DriveApp.getFolderById(fid), title = type === '事故' ? '事故記録一覧（介護記録アプリ）' : 'ヒヤリハット記録一覧（介護記録アプリ）';
  var it = folder.getFilesByName(title), ss;
  if (it.hasNext()) ss = SpreadsheetApp.open(it.next());
  else { ss = SpreadsheetApp.create(title); DriveApp.getFileById(ss.getId()).moveTo(folder); ss.getSheets()[0].appendRow(KIROKU_ACC_HEAD); ss.getSheets()[0].setFrozenRows(1); }
  var sh = ss.getSheets()[0], last = sh.getLastRow(), ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(function(r){ return String(r[0]); }) : [];
  var row = ids.indexOf(id) + 2;
  if (!v) { if (row > 1) sh.getRange(row, 16, 1, 2).setValues([[at, '削除']]); return; }
  var x = v.data || {};
  var vals = [[id, v.d || '', v.time || '', nm, type, x.cat || '', x.place || '', x.what || '', x.hurt || '', x.act || '', x.tell || '', x.tellAt || '', x.prevent || '', by,
    docId ? 'https://docs.google.com/spreadsheets/d/' + docId + '/edit' : '', at, '']];
  if (row > 1) sh.getRange(row, 1, 1, vals[0].length).setValues(vals);
  else sh.getRange(last + 1, 1, 1, vals[0].length).setValues(vals);
}
function kirokuAccDoc_(fid, type, nm, v, x, by, oldId){   // 報告書は1件1ファイルのスプレッドシート（新しい権限の承認がいらないように）
  var d = String(v.d || ''), title = '【' + nm + '様】' + d.replace(/-/g, '.') + ' ' + (type === '事故' ? '事故報告' : 'ヒヤリハット報告') + '（介護記録アプリ）';
  var ss = null;
  if (oldId) { try { ss = SpreadsheetApp.openById(oldId); ss.rename(title); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create(title);
    var parent = DriveApp.getFolderById(fid), dest = type === '事故' ? kirokuFolder_(parent, nm) : parent;
    DriveApp.getFileById(ss.getId()).moveTo(dest);
  }
  var sh = ss.getSheets()[0]; sh.clear(); sh.setName(type === '事故' ? '事故報告書' : 'ヒヤリハット報告書');
  var rows = [['利用者', nm + ' 様'], ['発生日時', d + ' ' + (v.time || '')], ['区分', type], ['何が起きたか', x.cat || ''], ['場所', x.place || ''],
    ['状況（いつ・どこで・どのように）', x.what || ''], ['けがの程度', x.hurt || ''], ['その場でした処置・対応', x.act || ''],
    ['連絡した先', x.tell || ''], ['連絡の時刻・相手', x.tellAt || ''], ['再発防止のために（原因と対策）', x.prevent || ''], ['記録者', by]];
  sh.getRange(1, 1).setValue(type === '事故' ? '事故報告書' : 'ヒヤリハット報告書').setFontSize(16).setFontWeight('bold');
  sh.getRange(3, 1, rows.length, 2).setValues(rows).setVerticalAlignment('top').setWrap(true).setBorder(true, true, true, true, true, true);
  sh.getRange(3, 1, rows.length, 1).setBackground('#f1f3f4').setFontWeight('bold');
  sh.setColumnWidth(1, 230); sh.setColumnWidth(2, 560);
  sh.getRange(rows.length + 4, 1).setValue('介護記録アプリで記録した内容から自動で作成しました。アプリで直すと、この報告書も書きかわります。').setFontSize(9).setFontColor('#777777');
  return ss.getId();
}

/* ===== 変更ログ（運営指導対策：誰が・いつ・何を直したか／消したかを残す。画面には出さない） =====
   シート「介護記録_変更ログ_YYYY-MM」（記録した月ごと）。A:日時 B:操作した人 C:操作 D:種類 E:対象日 F:利用者ID G:キー H:記録者欄 I:変更前 J:変更後
   記録・本日の利用者・連絡帳・利用者情報が対象（設定やテンプレートは対象外）。
   連絡帳の入力中のように同じ人が同じ記録を続けて直したときは、2分以内なら1行にまとめ（変更前は最初のまま、変更後だけ新しくする） */
var KIROKU_LOG_HEAD = ['日時','操作した人（端末の記録者）','操作','種類','対象日','利用者ID','キー','記録者欄','変更前','変更後'];
var KIROKU_LOG_KIND = {e:'記録', a:'本日の利用者', r:'連絡帳', u:'利用者情報'};
function kirokuLogRow_(at, who, o, op, before, after){
  var v = o.v || {}, b = {}; try { b = before ? JSON.parse(before) : {}; } catch (e) {}
  return {t: o.t, key: o.t + ':' + o.k, row: [at, String(who || ''), op, KIROKU_LOG_KIND[o.t] || o.t, o.d || '',
    v.uid || b.uid || (o.t === 'r' ? String(o.k).split('|')[1] || '' : o.t === 'u' ? o.k : ''), o.t + ':' + o.k,
    v.by || b.by || '', String(before).slice(0, 45000), String(after).slice(0, 45000)]};
}
function kirokuWriteLog_(logs){
  logs = logs.filter(function(l){ return KIROKU_LOG_KIND[l.t]; });
  if (!logs.length) return;
  var name = '介護記録_変更ログ_' + logs[0].row[0].slice(0, 7).replace('/', '-');
  var sh = kirokuSheet_(name, KIROKU_LOG_HEAD), cache = CacheService.getScriptCache(), add = [];
  if (sh.getRange(1, 5).getNumberFormat() !== '@') sh.getRange('A:J').setNumberFormat('@');
  logs.forEach(function(l){
    var ck = 'klog|' + name + '|' + l.key + '|' + l.row[1], hit = l.row[2] === '変更' ? cache.get(ck) : null;
    if (hit) {   // 2分以内の続けての変更（入力中の打ち直し） → 同じ行の「日時」と「変更後」だけ更新
      var r = +hit;
      if (r >= 2 && r <= sh.getLastRow() && sh.getRange(r, 7).getValue() === l.key) {
        sh.getRange(r, 1).setValue(l.row[0]); sh.getRange(r, 10).setValue(l.row[9]); cache.put(ck, String(r), 120); return;
      }
    }
    add.push({ck: l.row[2] === '削除' ? '' : ck, row: l.row});
  });
  if (!add.length) return;
  var start = sh.getLastRow() + 1;
  sh.getRange(start, 1, add.length, KIROKU_LOG_HEAD.length).setValues(add.map(function(a){ return a.row; }));
  add.forEach(function(a, i){ if (a.ck) cache.put(a.ck, String(start + i), 120); });
}

/* ===== 毎月の自動バックアップ（毎月1日 3時ごろ。前の月の記録・変更ログ・設定を別のスプレッドシートに写し、PDFではなく丸ごとコピーで残す） =====
   置き場所：マイドライブ / 介護記録_バックアップ / 介護記録_バックアップ_YYYY-MM（前月）
   最初に1回だけ「介護記録_毎月バックアップをONにする」を実行する */
var KIROKU_BACKUP_ROOT = '介護記録_バックアップ';
function kirokuBackupMonth_(ym){
  var ss = SpreadsheetApp.getActiveSpreadsheet(), names = ['介護記録_' + ym, '介護記録_変更ログ_' + ym, '介護記録_設定', '介護記録_予定'];
  var folder = kirokuRoot_(KIROKU_BACKUP_ROOT), title = '介護記録_バックアップ_' + ym;
  var old = folder.getFilesByName(title); while (old.hasNext()) old.next().setTrashed(true);   // 同じ月を作り直すときは古い方をゴミ箱へ
  var bk = SpreadsheetApp.create(title), first = bk.getSheets()[0], n = 0;
  names.forEach(function(nm){
    var sh = ss.getSheetByName(nm); if (!sh) return;
    var c = sh.copyTo(bk); c.setName(nm); n++;
  });
  if (n) bk.deleteSheet(first); else first.getRange(1, 1).setValue(ym + ' の記録はありませんでした');
  DriveApp.getFileById(bk.getId()).moveTo(folder);
  return {status:'ok', name: title, sheets: n, id: bk.getId()};
}
function kirokuBackupMonthly(){
  var d = new Date(); d.setDate(1); d.setMonth(d.getMonth() - 1);
  kirokuBackupMonth_(Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM'));
}
function 介護記録_毎月バックアップをONにする(){
  ScriptApp.getProjectTriggers().forEach(function(t){ if (t.getHandlerFunction() === 'kirokuBackupMonthly') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('kirokuBackupMonthly').timeBased().onMonthDay(1).atHour(3).inTimezone('Asia/Tokyo').create();
  kirokuBackupMonth_(Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM'));   // 動くか確かめるため、今月分を1回作る
}
function kirokuSavePhoto_(b){
  var d = /^\d{4}-\d{2}-\d{2}$/.test(String(b.date)) ? b.date : kirokuToday_();
  var folder = kirokuFolder_(kirokuRoot_(KIROKU_PHOTO_ROOT), d);
  var file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(b.data), 'image/jpeg', d + '_' + String(b.name || '写真').replace(/[\s　\/]/g, '') + '_' + Date.now() + '.jpg'));
  return {status:'ok', id: file.getId()};
}

/* ===== 月間予定表（1か月1行。A:年月 B:予定のJSON C:更新日時） ===== */
function kirokuPlanSheet_(){ return kirokuSheet_('介護記録_予定', ['年月','予定（JSON・介護記録アプリが書き込み）','更新日時']); }
function kirokuGetPlan_(ym){
  if (!/^\d{4}-\d{2}$/.test(String(ym || ''))) return {status:'error', message:'年月がありません'};
  var rows = kirokuPlanSheet_().getDataRange().getDisplayValues();
  for (var i = 1; i < rows.length; i++) if (rows[i][0] === ym) return {status:'ok', plan: JSON.parse(rows[i][1]), at: rows[i][2]};
  return {status:'ok', plan: null};
}
function kirokuSavePlan_(ym, plan){
  if (!/^\d{4}-\d{2}$/.test(String(ym || '')) || !plan || !plan.people || !plan.people.length) return {status:'error', message:'予定表が空です'};
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = kirokuPlanSheet_(), rows = sh.getDataRange().getDisplayValues(), row = 0;
    for (var i = 1; i < rows.length; i++) if (rows[i][0] === ym) { row = i + 1; break; }
    if (!row) row = sh.getLastRow() + 1;
    var at = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
    sh.getRange(row, 1, 1, 3).setNumberFormat('@').setValues([[ym, JSON.stringify({y: plan.y, m: plan.m, people: plan.people}), at]]);
    return {status:'ok', at: at};
  } finally { lock.releaseLock(); }
}

// 連絡帳PDF：今の自動アップロードツールと同じ置き場所・名前。シートにもすぐ登録する
function kirokuUploadReport_(b){
  var ymd  = String(b.date || kirokuToday_()).replace(/-/g, '');
  var name = String(b.name || '').replace(/[\s　]/g, '');       // 空白だけ取る（（障）・髙はそのまま）
  if (!name) return {status:'error', message:'名前がありません'};
  var folder = kirokuFolder_(DriveApp.getFolderById(FOLDER_RENNRAKUCHO), ymd);
  var fname = '連絡帳' + ymd + '_' + name + '様.pdf', bytes = Utilities.base64Decode(b.data), file = null;
  var same = folder.getFilesByName(fname);
  while (same.hasNext()) { var f = same.next(); if (!f.isTrashed()) { file = f; break; } }
  if (file) {
    // 同じ日・同じ人の連絡帳はファイルを増やさず中身だけ差し替える（ファイルIDもご家族のURLもそのまま）
    UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files/' + file.getId() + '?uploadType=media', {
      method:'patch', contentType:'application/pdf', payload: bytes,
      headers:{Authorization:'Bearer ' + ScriptApp.getOAuthToken()}, muteHttpExceptions:false });
  } else {
    file = folder.createFile(Utilities.newBlob(bytes, 'application/pdf', fname));
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  }
  var id = file.getId(), d = ymd.substring(0,4) + '/' + ymd.substring(4,6) + '/' + ymd.substring(6,8);
  var rep = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('連絡帳'), ids = rep.getRange(1, 3, Math.max(rep.getLastRow(), 1), 1).getValues(), has = false;
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) { has = true; break; }
  if (!has) rep.appendRow([name, d, id, false]);
  kirokuMarkReport_(id);                                             // 16時の通知はアプリから入れた分だけ                     // 5分ごとの同期を待たずに登録（通知は16時にまとめて）
  return {status:'ok', fileId: id, name: fname};
}
// 経過記録など：介護記録_経過記録PDF / YYYY-MM / ファイル名（同じ名前は上書き）
function kirokuUploadOther_(b){
  var folder = kirokuFolder_(kirokuRoot_(KIROKU_PDF_ROOT), String(b.date || kirokuToday_()).slice(0, 7));
  var name = String(b.filename || '記録.pdf');
  var old = folder.getFilesByName(name); while (old.hasNext()) old.next().setTrashed(true);
  var file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(b.data), 'application/pdf', name));
  return {status:'ok', fileId: file.getId(), name: name};
}

/* ===== 写真・スキャンの予定表から文字を読む（Googleドライブの文字認識を使う） =====
   画像を一時的にGoogleドキュメントとして取り込み、文字だけ取り出してすぐ消す */
function kirokuOcr_(b){
  if (!b.data) return {status:'error', message:'画像がありません'};
  var token = ScriptApp.getOAuthToken(), bd = 'kiroku' + Date.now();
  var meta = JSON.stringify({name:'介護記録_読み取り用（自動で消えます）', mimeType:'application/vnd.google-apps.document'});
  var head = Utilities.newBlob('--' + bd + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + meta + '\r\n--' + bd + '\r\nContent-Type: ' + (b.mime || 'image/jpeg') + '\r\n\r\n').getBytes();
  var tail = Utilities.newBlob('\r\n--' + bd + '--').getBytes();
  var body = head.concat(Utilities.base64Decode(b.data), tail);
  var res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&ocrLanguage=ja&fields=id', {
    method:'post', contentType:'multipart/related; boundary=' + bd, payload: body,
    headers:{Authorization:'Bearer ' + token}, muteHttpExceptions:true});
  if (res.getResponseCode() >= 300) return {status:'error', message:'文字の読み取りに失敗しました（' + res.getResponseCode() + '）' + res.getContentText().slice(0, 300)};
  var id = JSON.parse(res.getContentText()).id;
  try {
    var t = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id + '/export?mimeType=text/plain', {headers:{Authorization:'Bearer ' + token}, muteHttpExceptions:true});
    if (t.getResponseCode() >= 300) return {status:'error', message:'文字の読み取りに失敗しました（' + t.getResponseCode() + '）'};
    return {status:'ok', text: t.getContentText('UTF-8')};
  } finally {
    try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {}
  }
}

/* ===== グループLINE（管理アプリの processEvent の先頭から呼ばれる） ===== */
// ご家族との1対1トーク以外（グループ・複数人トーク）はすべてここで処理し、利用者登録には進ませない
function kirokuGroupEvent_(event){
  var src = event.source || {};
  if (event.type !== 'message') return;
  var props = PropertiesService.getScriptProperties();
  var gid = src.groupId || src.roomId;
  var registered = props.getProperty('KIROKU_GROUP_ID');
  if (!registered) props.setProperty('KIROKU_GROUP_ID', gid);   // 最初に話しかけられたグループを写真用に登録
  else if (registered !== gid) return;                          // それ以外のグループは無視

  var cache = CacheService.getScriptCache();
  var ck = 'kiroku_' + gid + '_' + (src.userId || '');
  var m = event.message;

  if (m.type === 'text') {
    var hit = kirokuFindName_(m.text);
    if (hit) {
      cache.put(ck, hit, KIROKU_PHOTO_MIN * 60);
      kirokuReply_(event.replyToken, hit + ' 様ですね。続けて写真を送ってください（' + KIROKU_PHOTO_MIN + '分間）');
    }
    return;                                                     // ふだんの会話には反応しない
  }
  if (m.type === 'image') {
    var who = cache.get(ck);
    var set = m.imageSet;
    var isLast = !set || set.index === set.total;
    if (!who) { if (isLast) kirokuReply_(event.replyToken, '先に利用者さんの名前だけを送ってから、写真を送ってください'); return; }
    var res = UrlFetchApp.fetch('https://api-data.line.me/v2/bot/message/' + m.id + '/content', {headers: {Authorization: 'Bearer ' + LINE_TOKEN}});
    var d = kirokuToday_();
    var file = kirokuFolder_(kirokuRoot_(KIROKU_PHOTO_ROOT), d).createFile(res.getBlob().setName(d + '_' + who + '_' + m.id + '.jpg'));
    kirokuSheet_('連絡帳写真', ['受信日時','日付','利用者名','ファイルID','送信者'])
      .appendRow([Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss'), d, who, file.getId(), src.userId || '']);
    cache.put(ck, who, KIROKU_PHOTO_MIN * 60);
    if (isLast) kirokuReply_(event.replyToken, who + ' 様の連絡帳に写真を入れました' + (set ? '（' + set.total + '枚）' : ''));
  }
}
// 名前だけのメッセージかどうか。介護記録アプリの名簿・利用者リスト・連絡帳シートの名前と照合
function kirokuFindName_(text){
  var t = kirokuKey_(text);
  if (!t || t.length > 12) return '';
  var ss = SpreadsheetApp.getActiveSpreadsheet(), names = {};
  var add = function(n){ n = String(n||'').trim(); if (n && n.length <= 14 && n.indexOf('\n') < 0) names[n] = true; };
  var roster = ss.getSheetByName('介護記録_名簿');
  if (roster) roster.getDataRange().getValues().slice(1).forEach(function(r){ add(r[0]); });
  ss.getSheetByName('利用者リスト').getDataRange().getValues().slice(1).forEach(function(r){ add(r[0]); });
  var rep = ss.getSheetByName('連絡帳'), last = rep.getLastRow();
  if (last > 1) rep.getRange(Math.max(2, last - 800), 1, Math.min(800, last - 1), 1).getValues().forEach(function(r){ add(r[0]); });
  var hits = {};
  Object.keys(names).forEach(function(n){ if (kirokuKey_(n) === t) hits[kirokuKey_(n)] = n.replace(/[\s　]/g, ''); });
  var keys = Object.keys(hits);
  return keys.length === 1 ? hits[keys[0]] : '';
}
function kirokuReply_(token, text){   // 返信（reply）はLINEの無料通数に数えられない
  if (!token) return;
  UrlFetchApp.fetch('https://api.line.me/v2/bot/message/reply', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: {Authorization: 'Bearer ' + LINE_TOKEN},
    payload: JSON.stringify({replyToken: token, messages: [{type: 'text', text: text}]})
  });
}


/* ===== 16時の連絡帳LINE通知（介護記録アプリから入れた連絡帳だけ） =====
   ナーシングネット／リネームツール経由の連絡帳や、今の管理アプリの通知には一切さわらない */
function kirokuMarkReport_(id){
  var p = PropertiesService.getScriptProperties(), a = JSON.parse(p.getProperty('KIROKU_REPORT_IDS') || '[]');
  if (a.indexOf(id) < 0) a.push(id);
  if (a.length > 1000) a = a.slice(-1000);
  p.setProperty('KIROKU_REPORT_IDS', JSON.stringify(a));
}
function kirokuNotify16(){
  var p = PropertiesService.getScriptProperties(), ids = JSON.parse(p.getProperty('KIROKU_REPORT_IDS') || '[]');
  if (!ids.length) return;
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName('連絡帳');
  var reports = sh.getDataRange().getValues(), users = ss.getSheetByName('利用者リスト').getDataRange().getValues();
  var clean = function(s){ return String(s).replace(/[\s　]/g, ''); }, left = [];
  for (var i = 1; i < reports.length; i++) {
    var id = String(reports[i][2]);
    if (ids.indexOf(id) < 0 || reports[i][3] === true) continue;
    var user = null;
    for (var j = 1; j < users.length; j++) if (clean(users[j][0]) === clean(reports[i][0])) { user = users[j]; break; }
    if (!user || !user[1] || !user[2] || user[5] === false) continue;   // LINE未登録・通知対象外は送らない
    var date = Utilities.formatDate(new Date(reports[i][1]), 'Asia/Tokyo', 'M月d日');
    sendLineMessage(user[1], '【連絡帳の更新】\n' + user[0] + ' 様\n\n' + date + 'の連絡帳が更新されました。\n以下のURLからご確認ください。\n\n' + BASE_URL + '?token=' + user[2]);
    sh.getRange(i + 1, 4).setValue(true);
    Utilities.sleep(500);
  }
  for (var r = 1; r < reports.length; r++) { var x = String(reports[r][2]); if (ids.indexOf(x) >= 0 && sh.getRange(r + 1, 4).getValue() !== true) left.push(x); }
  p.setProperty('KIROKU_REPORT_IDS', JSON.stringify(left));             // 送れた分はリストから外す
}
// エディタでこの関数を選んで「実行」を1回押すと、毎日16時の通知がONになる
function 介護記録_16時通知をONにする(){
  ScriptApp.getProjectTriggers().forEach(function(t){ if (t.getHandlerFunction() === 'kirokuNotify16') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('kirokuNotify16').timeBased().atHour(16).everyDays(1).inTimezone('Asia/Tokyo').create();
}
function 介護記録_16時通知をOFFにする(){
  ScriptApp.getProjectTriggers().forEach(function(t){ if (t.getHandlerFunction() === 'kirokuNotify16') ScriptApp.deleteTrigger(t); });
}

/* ===== 音声入力（Google Cloud Speech-to-Text）=====
 * iPadのChromeなど、ブラウザの音声認識が使えない端末から、録音（16kHz・LINEAR16）を受け取って文字にする。
 * スクリプト プロパティ SPEECH_API_KEY に、Speech-to-Text API を有効にしたGoogle CloudプロジェクトのAPIキーを入れる。
 * 音声はこの変換にだけ使い、保存しない。 */
function kirokuStt_(b){
  var key = PropertiesService.getScriptProperties().getProperty('SPEECH_API_KEY') || '';
  if (!key) return {status:'error', code:'nokey', message:'音声認識のAPIキー（SPEECH_API_KEY）が設定されていません'};
  if (!b.audio) return {status:'error', message:'音声がありません'};
  var req = {config:{encoding:'LINEAR16', sampleRateHertz: Number(b.rate) || 16000, languageCode:'ja-JP', enableAutomaticPunctuation:true}, audio:{content:b.audio}};
  var res = UrlFetchApp.fetch('https://speech.googleapis.com/v1/speech:recognize?key=' + encodeURIComponent(key), {
    method:'post', contentType:'application/json', payload: JSON.stringify(req), muteHttpExceptions:true});
  if (res.getResponseCode() >= 300) return {status:'error', message:'音声認識に失敗しました（' + res.getResponseCode() + '）' + res.getContentText().slice(0, 300)};
  var r = JSON.parse(res.getContentText() || '{}');
  var text = (r.results || []).map(function(x){ return (x.alternatives && x.alternatives[0] && x.alternatives[0].transcript) || ''; }).join('');
  return {status:'ok', text: text};
}

/* これまでの事故・ヒヤリハットの記録を、まとめてドライブに入れ直す（エディタで1回実行） */
function 介護記録_事故ヒヤリをまとめて保存する(){
  var ops = [];
  SpreadsheetApp.getActiveSpreadsheet().getSheets().forEach(function(sh){
    if (!/^介護記録_\d{4}-\d{2}$/.test(sh.getName())) return;
    kirokuRows_(sh).forEach(function(r){ if (r[1] !== 'e') return; var v; try { v = JSON.parse(r[3]); } catch (e) { return; }
      if (v && v.kind === 'acc') ops.push({t:'e', k: String(r[0]).slice(2), d: r[2], v: v}); });
  });
  kirokuAccSave_(ops, '', Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss'));
  Logger.log(ops.length + '件をドライブに保存しました');
}
