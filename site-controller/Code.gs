/**
 * TOPPURI 在庫台帳ボット（自前サイトコントローラー・クラウド側）
 * - 予約/キャンセル通知メール（info@・admin@ から Gmail へ転送）を1分ごとに読み、台帳に記入
 * - 各日×タイプの「残り＝2−予約合計」を計算し、変わった日を「反映待ち」に積む
 * - スタッフLINE「宿泊予約確認」へ即時通知（Messaging API broadcast）
 * - Claude は doGet(?api=queue) で反映待ちを読み、反映後 ?api=done で消す
 * - Airbnb/Vrbo 用に ?ics=<部屋キー> で空き状況カレンダーを公開
 * - お客様メール・OTAメッセージの問い合わせ通知（ボタンで担当・対応済み）、LINEからの質問・指示の受付（doPost）
 * 設定はスクリプトプロパティ: SHEET_ID, LINE_TOKEN, API_KEY, WEBHOOK_KEY, REMIND_ON(1で再通知), SHARE_TAKE(0で担当の全員共有を止める)
 */

var TOTAL = 2;
var TYPES = ['ドーム', 'セミスイート', 'スイート'];
var LABEL_DONE = 'TOPPURI/処理済';
var LABEL_ERR = 'TOPPURI/読めない';

// 送り主ごとの読み分け（件名で予約/キャンセルを判定）
var SOURCES = [
  // じゃらんはGmailを「携帯メール」で登録（送信元 jalan-yoyakutsutsi@jalan.net、件名の形が違う可能性があるため件名で絞らない）
  { ch: 'じゃらん', q: 'from:jalan.net -subject:(送信テスト OR 認証)', parse: parseJalan_ },
  { ch: '楽天', q: 'from:mail.travel.rakuten.co.jp subject:(予約通知 OR キャンセル通知 OR 変更通知 OR 日程短縮通知) -subject:送信先設定', parse: parseRakuten_ }
  ,{ ch: 'Expedia', q: 'from:(expedia.com OR expediapartnercentral.com OR expediagroup.com) subject:(予約 OR キャンセル OR 変更 OR reservation OR booking OR cancellation OR modification)', parse: parseExpedia_ }
  ,{ ch: 'Agoda', q: 'from:agoda subject:(予約 OR キャンセル OR 変更 OR booking OR reservation OR cancellation OR amendment OR modification) -subject:(審査 OR 認証 OR パスコード OR verification OR passcode OR 契約)', parse: parseAgoda_ }
  ,{ ch: 'Trip.com', q: 'from:(trip.com OR ctrip.com) subject:(予約 OR キャンセル OR 変更 OR booking OR reservation OR cancellation OR modification OR order) -subject:(審査 OR 認証 OR verification OR 契約)', parse: parseTrip_ }
  // Booking.com・CHILLNN・一休ほかは通知メールの実物を確認してから追加する（Expediaも実物が来たら書式を確認して直す）
];

function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k); }
var SHEET_ID = '1LkC8-sIqzq-GfUqQzwfsmMUau6vGJJ8I3bApgy2VIk0';
function ss_() { return SpreadsheetApp.openById(prop_('SHEET_ID') || SHEET_ID); }
function sheet_(name, header) {
  var ss = ss_(), sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); if (header) sh.appendRow(header); sh.setFrozenRows(1); }
  return sh;
}
function fmt_(d) { return Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM-dd'); }
function now_() { return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm'); }

var H_RSV = ['チャネル', '予約番号', '状態', '部屋タイプ', 'チェックイン', 'チェックアウト', '室数', '人数', '合計金額', '受信日時', 'メール件名', 'メッセージID'];
var H_INV = ['宿泊日', '部屋タイプ', '実棟数', '予約合計', '残り', '内訳', '更新日時'];
var H_Q = ['登録日時', '宿泊日', '部屋タイプ', 'あるべき販売数', '理由', '状態', '処理日時', 'メモ'];
var H_LOG = ['日時', '種類', '内容'];

function log_(kind, msg) { sheet_('ログ', H_LOG).appendRow([now_(), kind, msg]); }

// ---------- 読み分け ----------
function typeOf_(s) {
  s = String(s || '');
  // Expedia の客室名: ラグジュアリー テント=ドーム / デラックス ヴィラ=セミスイート / ラグジュアリー ヴィラ=スイート
  if (/テント|tent/i.test(s)) return 'ドーム';
  // Agoda の客室名: デラックス バンガロー=ドーム（「デラックス」判定より先に見る）/ デラックス ヴィラ=セミスイート / スイート ヴィラ=スイート
  if (/バンガロー|bungalow/i.test(s)) return 'ドーム';
  if (/デラックス\s*ヴィラ|deluxe\s*villa/i.test(s)) return 'セミスイート';
  if (/ラグジュアリー\s*ヴィラ|luxury\s*villa/i.test(s)) return 'スイート';
  if (/semisuite|セミスイート|デラックス/i.test(s)) return 'セミスイート';
  if (/suite|スイート|YURAFU/i.test(s)) return 'スイート';
  if (/dome|ドーム/i.test(s)) return 'ドーム';
  return '';
}
function field_(body, labelRe) {
  var m = body.match(new RegExp('^[\\s　]*' + labelRe + '[\\s　]*[：:][\\s　]*(.+)$', 'mi'));
  return m ? m[1].trim() : '';
}
function ymd_(s) {
  var m = String(s).match(/(\d{4})[年\-\/](\d{1,2})[月\-\/](\d{1,2})/);
  if (!m) return '';
  return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
}
function addDays_(ymd, n) {
  var p = ymd.split('-'); var d = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2] + n));
  return d.toISOString().slice(0, 10);
}
function kindOf_(subject, body) {
  if (/キャンセル|取消|ＣＸＬ|CXL|cancel/i.test(subject)) return 'キャンセル';
  if (/変更|modif|change/i.test(subject)) return '変更';
  return '予約';
}

function parseJalan_(subject, body) {
  var id = field_(body, '予約番号');
  var inD = ymd_(field_(body, '宿泊日時'));
  var nights = parseInt((field_(body, '泊数').match(/\d+/) || [1])[0], 10);
  var rooms = parseInt((field_(body, '部屋数').match(/\d+/) || [1])[0], 10);
  return { id: id, kind: kindOf_(subject, body), type: typeOf_(field_(body, '部屋タイプ')),
    in: inD, out: inD ? addDays_(inD, nights) : '', rooms: rooms,
    people: field_(body, '(?:人数|利用人数|大人)'), total: (body.match(/合計[：:]\s*([\d,]+円)/) || ['', ''])[1] };
}

function parseRakuten_(subject, body) {
  var id = field_(body, '予約番号');
  var inD = ymd_(field_(body, 'チェックイン日時'));
  var outD = ymd_(field_(body, 'チェックアウト日時?'));
  var rm = field_(body, '(?:部屋数|室数)');
  return { id: id, kind: kindOf_(subject, body), type: typeOf_(field_(body, '部屋タイプ')),
    in: inD, out: outD || (inD ? addDays_(inD, parseInt((field_(body, '泊数').match(/\d+/) || [1])[0], 10)) : ''),
    rooms: rm ? parseInt((rm.match(/\d+/) || [1])[0], 10) : 1,
    people: field_(body, '人数'), total: (field_(body, '合計\\(A\\)') || '') };
}

// Expedia（実物未確認のため日本語・英語の両方のラベルを試す）
function parseExpedia_(subject, body) {
  var id = field_(body, '(?:予約番号|予約 ID|予約ID|旅程番号|Reservation ID|Confirmation number|Itinerary(?: number)?)');
  var inD = ymd_(field_(body, '(?:チェックイン(?:日)?|Check-?in(?: date)?)').replace(/(\w{3}) (\d{1,2}), (\d{4})/, function (a, mo, d, y) { return y + '-' + ('JanFebMarAprMayJunJulAugSepOctNovDec'.indexOf(mo) / 3 + 1) + '-' + d; }));
  var outD = ymd_(field_(body, '(?:チェックアウト(?:日)?|Check-?out(?: date)?)').replace(/(\w{3}) (\d{1,2}), (\d{4})/, function (a, mo, d, y) { return y + '-' + ('JanFebMarAprMayJunJulAugSepOctNovDec'.indexOf(mo) / 3 + 1) + '-' + d; }));
  var rm = field_(body, '(?:客室数|部屋数|Rooms?)');
  return { id: id, kind: kindOf_(subject, body), type: typeOf_(field_(body, '(?:客室タイプ|客室|部屋タイプ|Room type|Room)')),
    in: inD, out: outD, rooms: rm ? parseInt((rm.match(/\d+/) || [1])[0], 10) : 1,
    people: field_(body, '(?:人数|大人|Adults|Guests)'), total: '' };
}

// Trip.com（実物未確認。eBookingの通知メールで使われそうな日本語・英語ラベルを試す）
function parseTrip_(subject, body) {
  var r = parseExpedia_(subject, body);
  if (!r.id) r.id = field_(body, '(?:予約ID|注文番号|オーダー番号|Booking (?:No\\.?|number|ID)|Order (?:No\\.?|number|ID)|Trip\\.com (?:booking|order) (?:no\\.?|number))');
  if (!r.type) r.type = typeOf_(field_(body, '(?:部屋タイプ名|客室タイプ名|ルームタイプ|Room (?:type|name))'));
  if (!r.in) r.in = ymd_(field_(body, '(?:到着日|宿泊日|Arrival(?: date)?)'));
  if (!r.out) r.out = ymd_(field_(body, '(?:出発日|Departure(?: date)?)'));
  if (r.in && !r.out) r.out = addDays_(r.in, parseInt((field_(body, '(?:泊数|Nights?)').match(/\d+/) || [1])[0], 10));
  return r;
}

// Agoda（実物未確認。YCSの通知メールで使われそうなラベルを試す。「20 Dec 2026」「December 20, 2026」形式も読む）
function parseAgoda_(subject, body) {
  var b = String(body).replace(/(\d{1,2})\s+(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+(\d{4})/g, function (a, d, mo, y) { return y + '-' + ('JanFebMarAprMayJunJulAugSepOctNovDec'.indexOf(mo) / 3 + 1) + '-' + d; })
    .replace(/(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+(\d{1,2}),?\s+(\d{4})/g, function (a, mo, d, y) { return y + '-' + ('JanFebMarAprMayJunJulAugSepOctNovDec'.indexOf(mo) / 3 + 1) + '-' + d; });
  var r = parseTrip_(subject, b);
  if (!r.id) r.id = field_(b, '(?:予約番号|Booking ID|Booking reference|Agoda booking ID)');
  if (!r.type) r.type = typeOf_(field_(b, '(?:客室タイプ|部屋の種類|Room Type)'));
  return r;
}

// ---------- メイン（1分ごと） ----------
function processMail() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    var done = GmailApp.getUserLabelByName(LABEL_DONE) || GmailApp.createLabel(LABEL_DONE);
    var err = GmailApp.getUserLabelByName(LABEL_ERR) || GmailApp.createLabel(LABEL_ERR);
    var rsv = sheet_('予約', H_RSV);
    var seen = {};
    rsv.getDataRange().getValues().slice(1).forEach(function (r) { seen[r[11]] = true; });
    var touched = {}, notes = [];
    SOURCES.forEach(function (src) {
      var threads = GmailApp.search(src.q + ' -label:' + LABEL_DONE.replace('/', '-') + ' newer_than:14d', 0, 30);
      threads.forEach(function (th) {
        th.getMessages().forEach(function (m) {
          var mid = m.getId();
          if (seen[mid]) return;
          var r = src.parse(m.getSubject(), m.getPlainBody());
          if (/テスト|送信先設定|認証/.test(m.getSubject())) { seen[mid] = true; return; }
          if (r.in && r.in < addDays_(fmt_(new Date()), -3)) { seen[mid] = true; log_('過去日のため無視', src.ch + ' ' + m.getSubject()); return; }
          if (!r.id || !r.type || !r.in) { th.addLabel(err); log_('読めない', src.ch + ' ' + m.getSubject()); return; }
          // 同じ通知がGmail直送とinfo@転送の2通で届くので、同じ予約番号・同じ種類は1回だけ処理する
          var dupKey = src.ch + '|' + r.id + '|' + r.kind + '|' + r.in + '|' + r.out;
          if (seen[dupKey] || isDupRsv_(rsv, src.ch, r)) { seen[mid] = true; log_('重複通知を無視', src.ch + ' ' + r.id + ' ' + r.kind); return; }
          seen[dupKey] = true;
          applyRsv_(rsv, src.ch, r, m);
          seen[mid] = true;
          for (var d = r.in; d < r.out; d = addDays_(d, 1)) touched[d + '|' + r.type] = true;
          notes.push(lineText_(src.ch, r));
        });
        th.addLabel(done);
      });
    });
    if (Object.keys(touched).length) recompute_(Object.keys(touched), notes.join(' / '));
    if (notes.length) lineBroadcast_(notes.join('\n\n') + '\n\n他サイトの在庫はClaudeが数分以内に反映します。');
    try { scanInquiryMail_(); } catch (e2) { log_('問い合わせ検知エラー', String(e2).slice(0, 200)); }
  } finally { lock.releaseLock(); }
}

function isDupRsv_(sh, ch, r) {
  var rows = sh.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0] !== ch || String(rows[i][1]) !== String(r.id)) continue;
    if (r.kind === '予約' && rows[i][2] === '有効' && fmtCell_(rows[i][4]) === r.in && fmtCell_(rows[i][5]) === r.out) return true;
    if (r.kind === 'キャンセル' && rows[i][2] === 'キャンセル通知' && fmtCell_(rows[i][4]) === r.in) return true;
  }
  return false;
}
function applyRsv_(sh, ch, r, m) {
  var rows = sh.getDataRange().getValues();
  if (r.kind === 'キャンセル') {
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === ch && String(rows[i][1]) === r.id && rows[i][2] === '有効') sh.getRange(i + 1, 3).setValue('キャンセル');
    }
    sh.appendRow([ch, r.id, 'キャンセル通知', r.type, r.in, r.out, r.rooms, r.people, r.total, now_(), m.getSubject(), m.getId()]);
    return;
  }
  if (r.kind === '変更') {
    for (var j = 1; j < rows.length; j++) {
      if (rows[j][0] === ch && String(rows[j][1]) === r.id && rows[j][2] === '有効') sh.getRange(j + 1, 3).setValue('変更前');
    }
  }
  sh.appendRow([ch, r.id, '有効', r.type, r.in, r.out, r.rooms, r.people, r.total, now_(), m.getSubject(), m.getId()]);
}

// 台帳から指定の日×タイプの残りを計算し直し、変わった所を反映待ちへ
function recompute_(keys, reason, noQueue) {
  var rsv = sheet_('予約', H_RSV).getDataRange().getValues().slice(1).filter(function (r) { return r[2] === '有効'; });
  var inv = sheet_('在庫', H_INV), q = sheet_('反映待ち', H_Q);
  var invRows = inv.getDataRange().getValues(), idx = {};
  for (var i = 1; i < invRows.length; i++) idx[fmtCell_(invRows[i][0]) + '|' + invRows[i][1]] = i + 1;
  keys.forEach(function (k) {
    var p = k.split('|'), d = p[0], t = p[1], sum = 0, parts = [];
    rsv.forEach(function (r) {
      if (r[3] === t && fmtCell_(r[4]) <= d && d < fmtCell_(r[5])) { sum += Number(r[6]) || 1; parts.push(r[0] + ' ' + r[1]); }
    });
    var rest = Math.max(0, TOTAL - sum);
    var row = [d, t, TOTAL, sum, rest, parts.join(', '), now_()];
    if (idx[k]) inv.getRange(idx[k], 1, 1, 7).setValues([row]); else inv.appendRow(row);
    if (!noQueue) q.appendRow([now_(), d, t, rest, reason, '待ち', '', sum > TOTAL ? '予約合計が実棟数を超過（ダブルブッキングの疑い）' : '']);
    if (sum > TOTAL && !noQueue) lineBroadcast_('【要確認】' + d + ' ' + t + ' の予約が' + sum + '件で実棟数' + TOTAL + 'を超えています。ダブルブッキングの可能性があります。');
  });
}
function fmtCell_(v) { return v instanceof Date ? fmt_(v) : String(v); }

function lineText_(ch, r) {
  var head = r.kind === 'キャンセル' ? '【キャンセル】' : r.kind === '変更' ? '【予約変更】' : '【新規予約】';
  return head + ch + '\n' + r.type + ' ' + r.in + '〜' + r.out + '（' + r.rooms + '室）' + (r.people ? '\n人数 ' + r.people : '') + '\n予約番号 ' + r.id;
}

function lineBroadcast_(text) {
  var token = prop_('LINE_TOKEN');
  if (!token) { log_('LINE未設定', text); return; }
  var res = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/broadcast', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify({ messages: [{ type: 'text', text: text.slice(0, 4900) }] })
  });
  log_('LINE', res.getResponseCode() + ' ' + text.slice(0, 80));
}

// ---------- Claude 用の受け口 ----------
function doGet(e) {
  var p = e.parameter || {};
  if (p.ics) return ics_(p.ics);
  if (p.key !== prop_('API_KEY')) return json_({ error: 'key' });
  if (p.api === 'queue') {
    var v = sheet_('反映待ち', H_Q).getDataRange().getValues();
    var out = [];
    for (var i = 1; i < v.length; i++) if (v[i][5] === '待ち') out.push({ row: i + 1, date: fmtCell_(v[i][1]), type: v[i][2], target: v[i][3], reason: v[i][4], memo: v[i][7] });
    return json_({ now: now_(), queue: out });
  }
  if (p.api === 'done') {   // ?api=done&rows=3,4&memo=...
    var q = sheet_('反映待ち', H_Q);
    String(p.rows || '').split(',').filter(String).forEach(function (r) {
      q.getRange(+r, 6, 1, 3).setValues([[p.status || '反映済', now_(), p.memo || '']]);
    });
    return json_({ ok: true });
  }
  if (p.api === 'add') {   // 見回りで見つけた予約（CHILLNN等）を登録: ?api=add&ch=&id=&type=&in=&out=&rooms=&kind=予約|キャンセル
    var r = { id: p.id, kind: p.kind || '予約', type: typeOf_(p.type) || p.type, in: p['in'], out: p.out, rooms: +(p.rooms || 1), people: p.people || '', total: '' };
    var sh = sheet_('予約', H_RSV), rows = sh.getDataRange().getValues();
    for (var k = 1; k < rows.length; k++) if (rows[k][0] === p.ch && String(rows[k][1]) === r.id && rows[k][2] === '有効' && r.kind === '予約') return json_({ ok: true, dup: true });
    applyRsv_(sh, p.ch, r, { getSubject: function () { return '見回りで登録'; }, getId: function () { return 'patrol-' + p.ch + '-' + r.id + '-' + r.kind; } });
    var keys = []; for (var d = r.in; d < r.out; d = addDays_(d, 1)) keys.push(d + '|' + r.type);
    recompute_(keys, '見回り ' + p.ch + ' ' + r.id);
    return json_({ ok: true });
  }
  if (p.api === 'line') {   // Claude からスタッフLINEへ速報: ?api=line&text=...
    lineBroadcast_(String(p.text || '').slice(0, 1000));
    return json_({ ok: true });
  }
  var r2 = inqApi_(p);
  if (r2) return r2;
  if (p.api === 'inventory') {
    return json_({ now: now_(), rows: sheet_('在庫', H_INV).getDataRange().getValues().slice(1).map(function (r) { return [fmtCell_(r[0]), r[1], r[3], r[4], r[5]]; }) });
  }
  return json_({ error: 'api' });
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// Airbnb・Vrbo 用: ?ics=ドーム1 など。予約合計が棟番号以上の日を「埋まり」として出す
function ics_(key) {
  var t = typeOf_(key) || key.replace(/\d+$/, ''), n = parseInt((key.match(/\d+$/) || [1])[0], 10);
  var rows = sheet_('在庫', H_INV).getDataRange().getValues().slice(1);
  var lines = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//TOPPURI//inventory//JA', 'CALSCALE:GREGORIAN'];
  rows.forEach(function (r) {
    if (r[1] !== t || Number(r[3]) < n) return;
    var d = fmtCell_(r[0]).replace(/-/g, ''), d2 = addDays_(fmtCell_(r[0]), 1).replace(/-/g, '');
    lines.push('BEGIN:VEVENT', 'UID:' + d + '-' + encodeURIComponent(key) + '@toppuri', 'DTSTAMP:' + d + 'T000000Z',
      'DTSTART;VALUE=DATE:' + d, 'DTEND;VALUE=DATE:' + d2, 'SUMMARY:Not available', 'END:VEVENT');
  });
  lines.push('END:VCALENDAR');
  return ContentService.createTextOutput(lines.join('\r\n')).setMimeType(ContentService.MimeType.ICAL);
}

// ---------- 初期設定 ----------
function setup() {
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('processMail').timeBased().everyMinutes(1).create();
  var ss = ss_();
  if (!ss.getSheetByName('予約')) ss.getSheets()[0].setName('予約');
  ['予約', '在庫', '反映待ち', 'ログ'].forEach(function (n, i) { sheet_(n, [H_RSV, H_INV, H_Q, H_LOG][i]); });
  if (!prop_('API_KEY')) PropertiesService.getScriptProperties().setProperty('API_KEY', Utilities.getUuid());
  rebuildInventory();
  log_('設定', 'トリガー作成・在庫を全件計算');
}

// 台帳の有効な予約から在庫タブを作り直す（反映待ちには積まない）
function rebuildInventory() {
  var keys = {};
  sheet_('予約', H_RSV).getDataRange().getValues().slice(1).forEach(function (r) {
    if (r[2] !== '有効') return;
    for (var d = fmtCell_(r[4]); d < fmtCell_(r[5]); d = addDays_(d, 1)) keys[d + '|' + r[3]] = true;
  });
  recompute_(Object.keys(keys).sort(), '初期計算', true);
}

// LINE速報のテスト（手動実行用）
function testLine() {
  lineBroadcast_('【テスト】在庫台帳ボットからの予約速報テストです。予約が入るとこの形で届きます。');
}

// 初回だけ: 最初のシートに入れた初期データを「予約」タブへ移して在庫を計算し直す（手動実行用）
function migrateSeed() {
  var ss = ss_(), rsv = sheet_('予約', H_RSV);
  ss.getSheets().forEach(function (sh) {
    if (['予約', '在庫', '反映待ち', 'ログ'].indexOf(sh.getName()) >= 0) return;
    var v = sh.getDataRange().getValues();
    if (v.length < 2 || v[0][0] !== 'チャネル') return;
    var have = {};
    rsv.getDataRange().getValues().slice(1).forEach(function (r) { have[r[11]] = true; });
    var add = v.slice(1).filter(function (r) { return r[0] && !have[r[11]]; });
    if (add.length) rsv.getRange(rsv.getLastRow() + 1, 1, add.length, add[0].length).setValues(add);
    log_('設定', sh.getName() + ' から ' + add.length + ' 件を予約タブへ移行');
    ss.deleteSheet(sh);
  });
  rebuildInventory();
}

// =====================================================================
// お客様問い合わせ通知（メール・OTAメッセージ）と LINE からの質問・指示
// =====================================================================
var H_INQ = ['番号', '登録日時', '種類', '差出人', '件名', '要約', '期限', '急ぎ度', '状態', '担当', '対応日時', '最終通知', '通知回数', '期限前通知', '元メールID', 'メモ'];
var H_STAFF = ['userId', '表示名', '役割', '登録日時', '最終利用'];
var H_CMD = ['番号', '受付日時', 'userId', '表示名', '役割', '種類', '内容', '状態', '結果', '処理日時'];
var OPS_RE = /在庫|料金|価格|値段|値上げ|値下げ|売り止め|売止|販売停止|手仕舞|閉め|開け|開放|増室|減室|OTA|じゃらん|楽天|Booking|ブッキング|Expedia|エクスペディア|Agoda|アゴダ|Trip|CHILLNN|チルン|Airbnb|プラン|掲載/i;

function lineApi_(path, body, method) {
  var token = prop_('LINE_TOKEN');
  if (!token) return { code: 0, text: 'no token' };
  var opt = { method: method || 'post', muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + token } };
  if (body) { opt.contentType = 'application/json'; opt.payload = JSON.stringify(body); }
  var res = UrlFetchApp.fetch('https://api.line.me/v2/bot/' + path, opt);
  return { code: res.getResponseCode(), text: res.getContentText() };
}
function reply_(token, messages) {
  if (!token) return;
  var r = lineApi_('message/reply', { replyToken: token, messages: [].concat(messages).map(function (m) { return typeof m === 'string' ? { type: 'text', text: m.slice(0, 4900) } : m; }) });
  if (r.code !== 200) log_('LINE返信失敗', r.code + ' ' + r.text.slice(0, 120));
}
function push_(to, text) {
  var r = lineApi_('message/push', { to: to, messages: [{ type: 'text', text: String(text).slice(0, 4900) }] });
  log_('LINE個別', r.code + ' ' + String(text).slice(0, 60));
  return r.code;
}
function broadcastMsgs_(messages, note) {
  var r = lineApi_('message/broadcast', { messages: messages });
  log_('LINE', r.code + ' ' + (note || '').slice(0, 80));
  return r.code;
}

// ---- 問い合わせの登録と通知 ----
function inqFlex_(row, head) {
  var id = row[0], lines = [
    { type: 'text', text: head + '  #' + id, weight: 'bold', size: 'md', wrap: true },
    { type: 'text', text: '急ぎ度：' + (row[7] || '中') + (row[6] ? '　期限：' + fmtTime_(row[6]) : ''), size: 'sm', color: row[7] === '高' ? '#c0392b' : '#6b6760', wrap: true },
    { type: 'separator', margin: 'md' },
    { type: 'text', text: '差出人：' + row[3], size: 'sm', wrap: true, margin: 'md' },
    { type: 'text', text: '種類：' + row[2] + (row[4] ? '／件名：' + row[4] : ''), size: 'xs', color: '#6b6760', wrap: true },
    { type: 'text', text: String(row[5]).slice(0, 1500), size: 'sm', wrap: true, margin: 'md' }
  ];
  if (row[9]) lines.push({ type: 'text', text: '担当：' + row[9] + '（' + row[8] + '）', size: 'sm', color: '#2f6f8f', wrap: true, margin: 'md' });
  return {
    type: 'flex', altText: (head + ' #' + id + ' ' + row[3] + '：' + String(row[5])).slice(0, 380),
    contents: { type: 'bubble', body: { type: 'box', layout: 'vertical', spacing: 'xs', contents: lines },
      footer: { type: 'box', layout: 'horizontal', spacing: 'sm', contents: [
        { type: 'button', style: 'primary', color: '#2f6f8f', height: 'sm', action: { type: 'postback', label: '対応します', data: 'inq=take&id=' + id, displayText: '#' + id + ' 対応します' } },
        { type: 'button', style: 'secondary', height: 'sm', action: { type: 'postback', label: '対応済み', data: 'inq=done&id=' + id, displayText: '#' + id + ' 対応済み' } }
      ] } }
  };
}
function inqFind_(id) {
  var sh = sheet_('問い合わせ', H_INQ), v = sh.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) if (String(v[i][0]) === String(id)) return { sh: sh, row: i + 1, v: v[i] };
  return null;
}
function inqAdd_(p) {
  var sh = sheet_('問い合わせ', H_INQ), v = sh.getDataRange().getValues();
  if (p.mid) for (var i = 1; i < v.length; i++) if (String(v[i][14]) === String(p.mid)) return { ok: true, dup: true, id: v[i][0] };
  var id = 1; for (var j = 1; j < v.length; j++) id = Math.max(id, (Number(v[j][0]) || 0) + 1);
  var row = [id, now_(), p.src || 'メール', p.from || '', p.subject || '', p.summary || '', p.deadline || '', p.urgency || '中', '未対応', '', '', now_(), 1, '', p.mid || '', p.memo || ''];
  sh.appendRow(row);
  var code = p.silent === '1' ? 0 : broadcastMsgs_([inqFlex_(row, '【お客様からの連絡】')], '問い合わせ#' + id + ' ' + row[3]);
  return { ok: true, id: id, line: code };
}
function inqSet_(id, status, who, memo) {
  var f = inqFind_(id);
  if (!f) return null;
  var v = f.v;
  if (status === '対応済み' || v[8] !== '対応済み') {
    f.sh.getRange(f.row, 9, 1, 3).setValues([[status, who || v[9], now_()]]);
    if (memo) f.sh.getRange(f.row, 16).setValue(memo);
  }
  return inqFind_(id).v;
}

// ---- 再通知（T2）: REMIND_ON=1 のときだけ動く（通数節約のため初期値は停止） ----
function remindInquiries() {
  if (prop_('REMIND_ON') !== '1') return;
  var sh = sheet_('問い合わせ', H_INQ), v = sh.getDataRange().getValues(), now = new Date();
  var h = +Utilities.formatDate(now, 'Asia/Tokyo', 'H'), quiet = h >= 22 || h < 7;
  for (var i = 1; i < v.length; i++) {
    var r = v[i]; if (r[8] === '対応済み') continue;
    // 期限の30分前リマインド（担当が決まっていても送る）
    if (r[6] && !r[13]) {
      var dl = parseJst_(fmtTime_(r[6]));
      if (dl && dl - now <= 30 * 60000 && dl - now > -60 * 60000 && !quiet) {
        broadcastMsgs_([inqFlex_(r, '【まもなく期限】')], '期限前#' + r[0]); sh.getRange(i + 1, 14).setValue(now_()); continue;
      }
    }
    if (r[8] !== '未対応' || quiet) continue;
    var last = parseJst_(fmtTime_(r[11])), n = Number(r[12]) || 1;
    var wait = n <= 1 ? 30 : 60;
    if (h === 7 && last && Utilities.formatDate(last, 'Asia/Tokyo', 'yyyy-MM-dd') !== Utilities.formatDate(now, 'Asia/Tokyo', 'yyyy-MM-dd')) wait = 0; // 朝7時に夜間分をまとめて
    if (last && (now - last) / 60000 >= wait) {
      broadcastMsgs_([inqFlex_(r, '【未対応・再通知' + n + '回目】')], '再通知#' + r[0]);
      sh.getRange(i + 1, 12, 1, 2).setValues([[now_(), n + 1]]);
    }
  }
}
// シートは文字列の日時を自動で日付に変えて「シートのタイムゾーン」で解釈するので、同じタイムゾーンで戻す
var SS_TZ_;
function fmtTime_(v) { if (!(v instanceof Date)) return String(v || ''); SS_TZ_ = SS_TZ_ || ss_().getSpreadsheetTimeZone(); return Utilities.formatDate(v, SS_TZ_, 'yyyy-MM-dd HH:mm'); }
function parseJst_(s) {
  var m = String(s).match(/(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}):(\d{2}))?/);
  if (!m) return null;
  return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3], (+(m[4] || 9)) - 9, +(m[5] || 0)));
}

// ---- スタッフ名簿 ----
function staffOf_(userId) {
  var sh = sheet_('スタッフ', H_STAFF), v = sh.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) if (v[i][0] === userId) { sh.getRange(i + 1, 5).setValue(now_()); return { name: v[i][1], role: v[i][2] }; }
  var name = '';
  var pr = lineApi_('profile/' + userId, null, 'get');
  if (pr.code === 200) name = JSON.parse(pr.text).displayName || '';
  sh.appendRow([userId, name, 'スタッフ', now_(), now_()]);
  return { name: name, role: 'スタッフ' };
}

// ---- 空室の即答（C2） ----
function parseDates_(t) {
  t = String(t).replace(/[０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); }).replace(/[／]/g, '/').replace(/[〜～]/g, '-');
  var today = fmt_(new Date()), y0 = +today.slice(0, 4), m0 = +today.slice(5, 7);
  var re = /(?:(\d{4})[\/年])?(\d{1,2})[\/月](\d{1,2})日?/g, m, ds = [];
  while ((m = re.exec(t))) {
    var y = m[1] ? +m[1] : (+m[2] < m0 ? y0 + 1 : y0);
    ds.push(y + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2));
  }
  if (!ds.length) { if (/今日|本日/.test(t)) ds.push(today); else if (/明日/.test(t)) ds.push(addDays_(today, 1)); }
  if (!ds.length) return [];
  var start = ds[0], end = ds[0];
  var nm = t.match(/(\d+)\s*泊/);
  if (ds.length >= 2 && ds[1] > ds[0]) end = addDays_(ds[1], -1);           // 12/20-12/22 = 20,21泊
  else if (/\d-\s*(\d{1,2})日?/.test(t) && ds.length === 1) {               // 12/20-22
    var d2 = +t.match(/\d-\s*(\d{1,2})日?/)[1]; var e = start.slice(0, 8) + ('0' + d2).slice(-2); if (e > start) end = addDays_(e, -1);
  }
  if (nm) end = addDays_(start, +nm[1] - 1);
  var out = []; for (var d = start; d <= end && out.length < 14; d = addDays_(d, 1)) out.push(d);
  return out;
}
function availText_(dates) {
  var inv = {}; sheet_('在庫', H_INV).getDataRange().getValues().slice(1).forEach(function (r) { inv[fmtCell_(r[0]) + '|' + r[1]] = r; });
  var wd = ['日', '月', '火', '水', '木', '金', '土'];
  var lines = dates.map(function (d) {
    var w = wd[new Date(d + 'T00:00:00+09:00').getUTCDay()];
    return (+d.slice(5, 7)) + '/' + (+d.slice(8)) + '（' + w + '） ' + TYPES.map(function (t) {
      var r = inv[d + '|' + t]; var rest = r ? Number(r[4]) : TOTAL; return t + (rest > 0 ? ' 空' + rest : ' 満');
    }).join('／');
  });
  return '【空室】（各タイプ' + TOTAL + '棟、泊まる日ごと）\n' + lines.join('\n') + '\n\n台帳の数字です（各OTAの予約はClaudeが随時反映）。';
}

// ---- LINE の受け口（Webhook） ----
function doPost(e) {
  if (!e || (e.parameter || {}).wk !== prop_('WEBHOOK_KEY')) return ContentService.createTextOutput('ng');
  var body = {}; try { body = JSON.parse(e.postData.contents); } catch (x) { }
  (body.events || []).forEach(function (ev) {
    try { handleEvent_(ev); } catch (err) { log_('Webhookエラー', String(err).slice(0, 200)); }
  });
  return ContentService.createTextOutput('ok');
}
function handleEvent_(ev) {
  var uid = ev.source && ev.source.userId;
  if (!uid || (ev.source.type && ev.source.type !== 'user')) return;
  if (ev.type === 'follow') { staffOf_(uid); reply_(ev.replyToken, '登録しました。予約やお客様からの連絡をここでお知らせします。\n空室は「12/20空いてる？」のように送るとすぐ答えます。'); return; }
  var me = staffOf_(uid), who = me.name || 'スタッフ';
  if (ev.type === 'postback') {
    var q = {}; String(ev.postback.data).split('&').forEach(function (kv) { var a = kv.split('='); q[a[0]] = decodeURIComponent(a[1] || ''); });
    if (q.inq) return inqAction_(ev.replyToken, q.inq === 'done' ? '対応済み' : '対応中', q.id, who);
    return;
  }
  if (ev.type !== 'message' || ev.message.type !== 'text') return;
  var t = String(ev.message.text).trim();
  var m = t.match(/^#?\s*(\d+)\s*(対応します|対応中|担当|対応済み?|済み?|完了)$/) || t.match(/^(対応します|対応済み?|完了)\s*#?\s*(\d+)$/);
  if (m) {
    var id = /^\d/.test(m[1]) ? m[1] : m[2], word = /^\d/.test(m[1]) ? m[2] : m[1];
    return inqAction_(ev.replyToken, /済|完了/.test(word) ? '対応済み' : '対応中', id, who);
  }
  if (/^(未対応|問い合わせ)(一覧)?$/.test(t)) return reply_(ev.replyToken, openInqText_());
  var dates = parseDates_(t);
  if (dates.length && /空|あい|満|残/.test(t) && !OPS_RE.test(t)) return reply_(ev.replyToken, availText_(dates));
  // それ以外は Claude への指示・質問として保存（10分ごとの回で実行し、結果を個別に返す）
  var kind = OPS_RE.test(t) && /変|して|にする|下げ|上げ|止め|閉め|開け|増や|減ら|出して|載せ/.test(t) ? '操作' : '質問';
  if (kind === '操作' && me.role !== 'オーナー') return reply_(ev.replyToken, '在庫・料金・OTAの変更はオーナーだけが指示できます。オーナーに伝えてください。');
  var sh = sheet_('指示', H_CMD), v = sh.getDataRange().getValues(), id2 = 1;
  for (var i = 1; i < v.length; i++) id2 = Math.max(id2, (Number(v[i][0]) || 0) + 1);
  sh.appendRow([id2, now_(), uid, who, me.role, kind, t, '待ち', '', '']);
  reply_(ev.replyToken, '受け付けました（指示' + id2 + '）。10分以内にClaudeが対応して、ここに返信します。');
}
function inqAction_(token, status, id, who) {
  var f = inqFind_(id);
  if (!f) return reply_(token, '#' + id + ' の問い合わせが見つかりません。');
  if (f.v[8] === '対応済み') return reply_(token, '#' + id + ' は ' + f.v[9] + ' さんが対応済みにしています。');
  if (status === '対応中' && f.v[8] === '対応中' && f.v[9] && f.v[9] !== who) return reply_(token, '#' + id + ' はすでに ' + f.v[9] + ' さんが対応中です。');
  var row = inqSet_(id, status, who);
  reply_(token, '#' + id + '（' + row[3] + '）を「' + status + '」にしました。' + (status === '対応中' ? '終わったら「対応済み」を押してください。' : 'ありがとうございます。'));
  if (status === '対応中' && prop_('SHARE_TAKE') !== '0') broadcastMsgs_([{ type: 'text', text: '#' + id + '（' + row[3] + '）は ' + who + ' さんが対応します。' }], '担当共有#' + id);
}
function openInqText_() {
  var v = sheet_('問い合わせ', H_INQ).getDataRange().getValues().slice(1).filter(function (r) { return r[8] !== '対応済み'; });
  if (!v.length) return '未対応の問い合わせはありません。';
  return '【対応が終わっていない問い合わせ】\n' + v.map(function (r) { return '#' + r[0] + ' ' + r[8] + (r[9] ? '（' + r[9] + '）' : '') + ' ' + r[3] + '：' + String(r[5]).slice(0, 60) + (r[6] ? '　期限 ' + fmtTime_(r[6]) : ''); }).join('\n');
}

// ---- Claude 用の受け口（doGet から呼ぶ） ----
function inqApi_(p) {
  if (p.api === 'inq_add') return json_(inqAdd_(p));          // &src=&from=&subject=&summary=&deadline=YYYY-MM-DD HH:mm&urgency=高|中|低&mid=
  if (p.api === 'inq_list') return json_({ now: now_(), rows: sheet_('問い合わせ', H_INQ).getDataRange().getValues().slice(1).filter(function (r) { return p.all || r[8] !== '対応済み'; }).map(function (r) { return { id: r[0], at: fmtTime_(r[1]), src: r[2], from: r[3], summary: r[5], deadline: fmtTime_(r[6]), urgency: r[7], status: r[8], who: r[9], mid: r[14] }; }) });
  if (p.api === 'inq_set') return json_({ ok: !!inqSet_(p.id, p.status || '対応済み', p.who || 'Claude', p.memo) });
  if (p.api === 'cmd_list') {
    var v = sheet_('指示', H_CMD).getDataRange().getValues(), out = [];
    for (var i = 1; i < v.length; i++) if (v[i][7] === '待ち' || v[i][7] === '処理中') out.push({ id: v[i][0], at: fmtTime_(v[i][1]), name: v[i][3], role: v[i][4], kind: v[i][5], text: v[i][6], status: v[i][7] });
    return json_({ now: now_(), cmds: out });
  }
  if (p.api === 'cmd_set') {   // &id=&status=処理中|完了|保留&result=（完了・保留は依頼者へLINEで個別返信）
    var sh = sheet_('指示', H_CMD), w = sh.getDataRange().getValues();
    for (var j = 1; j < w.length; j++) if (String(w[j][0]) === String(p.id)) {
      sh.getRange(j + 1, 8, 1, 3).setValues([[p.status || '完了', p.result || '', now_()]]);
      var code = (p.status !== '処理中' && p.result) ? push_(w[j][2], '【指示' + p.id + 'の結果】\n' + p.result) : 0;
      return json_({ ok: true, line: code });
    }
    return json_({ error: 'id' });
  }
  if (p.api === 'staff') return json_({ rows: sheet_('スタッフ', H_STAFF).getDataRange().getValues().slice(1).map(function (r) { return { userId: r[0], name: r[1], role: r[2], last: fmtTime_(r[4]) }; }) });
  if (p.api === 'staff_role') {   // &userId=&role=オーナー|スタッフ
    var s2 = sheet_('スタッフ', H_STAFF), x = s2.getDataRange().getValues();
    for (var k = 1; k < x.length; k++) if (x[k][0] === p.userId) { s2.getRange(k + 1, 3).setValue(p.role); return json_({ ok: true }); }
    return json_({ error: 'userId' });
  }
  if (p.api === 'avail') return json_({ text: availText_(parseDates_(p.q || '')) });
  return null;
}

// 初回だけ（手動実行）: 問い合わせ・スタッフ・指示タブ、WEBHOOK_KEY、再通知トリガー（10分ごと）を用意する。既存のトリガーは消さない
function setupInquiry() {
  sheet_('問い合わせ', H_INQ); sheet_('スタッフ', H_STAFF); sheet_('指示', H_CMD);
  var P = PropertiesService.getScriptProperties();
  if (!P.getProperty('WEBHOOK_KEY')) P.setProperty('WEBHOOK_KEY', Utilities.getUuid().replace(/-/g, ''));
  if (P.getProperty('REMIND_ON') === null) P.setProperty('REMIND_ON', '0');
  if (!ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'remindInquiries'; }))
    ScriptApp.newTrigger('remindInquiries').timeBased().everyMinutes(10).create();
  log_('設定', '問い合わせ通知・LINE受付を用意（再通知は REMIND_ON=' + P.getProperty('REMIND_ON') + '）');
}

// 手動実行: LINE の Webhook URL をこのウェブアプリ（?wk=WEBHOOK_KEY 付き）に設定し、疎通テストする
var WEBAPP_URL = 'https://script.google.com/macros/s/AKfycbzIwsSBNHHjntLYSWEy4Fj5Gt9j9CjSwhP8b2VJ52bCtYIz9LAppGGi18N86MB0Dm_E/exec';
function setLineWebhook() {
  var url = WEBAPP_URL + '?wk=' + prop_('WEBHOOK_KEY');
  var a = lineApi_('channel/webhook/endpoint', { endpoint: url }, 'put');
  var b = lineApi_('channel/webhook/test', { endpoint: url });
  var c = lineApi_('channel/webhook/endpoint', null, 'get');
  log_('設定', 'Webhook設定 ' + a.code + ' / テスト ' + b.code + ' ' + b.text.slice(0, 150) + ' / 状態 ' + c.text.replace(/wk=\w+/, 'wk=***').slice(0, 200));
}

// ---- info@ から転送されたお客様メール・OTAメッセージを1分ごとに検知（M3）。INQ_MAIL_ON=1 のときだけ動く ----
var LABEL_INQ = 'TOPPURI/問い合わせ確認済';
var NOT_GUEST_FROM = /jalan\.net|recruit\.co\.jp|rakuten|booking\.com|expedia|agoda|trip\.com|ctrip|chillnn|airbnb|ikyu|yahoo|relux|onamae|gmo|google|youtube|line\.me|linecorp|lycorp|line-|amazon|apple\.com|facebook|instagram|meta|microsoft|mailer-daemon|postmaster|toppuri\.(jp|com)|xserver|paypal|stripe|square|docomo|softbank|kddi|notice|newsletter|magazine|marketing|no-?reply|do-?not-?reply/i;
var OTA_FROM = /jalan|rakuten|booking\.com|expedia|agoda|trip\.com|ctrip|chillnn|airbnb|ikyu|yahoo/i;
var OTA_MSG_SUBJ = /メッセージ|質問|問い合わせ|問合せ|お問合わせ|ゲストから|お客様から|message|inquiry|question/i;
var SKIP_SUBJ = /認証|確認コード|パスコード|パスワード|セキュリティコード|ワンタイム|請求|領収|明細|メルマガ|ニュースレター|セミナー|ウェビナー|キャンペーン|広告|審査|契約|掲載開始|予約通知|キャンセル通知|変更通知|予約確認|新規予約|予約が入りました|verification|passcode|invoice|receipt|newsletter|webinar|reservation confirmed|new booking|cancellation/i;
function scanInquiryMail_() {
  if (prop_('INQ_MAIL_ON') !== '1') return;
  var lab = GmailApp.getUserLabelByName(LABEL_INQ) || GmailApp.createLabel(LABEL_INQ);
  var threads = GmailApp.search('(to:info@toppuri.jp OR cc:info@toppuri.jp OR deliveredto:info@toppuri.jp) newer_than:2d -label:' + LABEL_INQ.replace('/', '-'), 0, 20);
  threads.forEach(function (th) {
    th.getMessages().forEach(function (m) {
      if (m.getDate() < new Date(Date.now() - 2 * 86400000)) return;
      var from = m.getFrom(), subj = m.getSubject() || '', addr = (from.match(/<([^>]+)>/) || [, from])[1];
      var isOta = OTA_FROM.test(addr) && OTA_MSG_SUBJ.test(subj) && !/予約通知|キャンセル通知/.test(subj);
      if (!isOta && (NOT_GUEST_FROM.test(addr) || SKIP_SUBJ.test(subj))) return;
      var body = String(m.getPlainBody() || '');
      body = body.split(/\n.*(?:のメール:|wrote:|-----Original Message|―――+|^>)/m)[0];
      body = body.replace(/^>.*$/mg, '').replace(/[ \t\u3000]+/g, ' ').replace(/\n{2,}/g, '\n').trim();
      var name = from.replace(/<[^>]+>/, '').replace(/"/g, '').trim() || addr;
      var urg = /今日|本日|明日|至急|急ぎ|大至急|クレーム|苦情|怪我|けが|体調|事故|到着.*遅|迷って|today|urgent/i.test(subj + body) ? '高' : (/忘れ|キャンセル|変更|予約したい|空いて|空き|料金|見積|相談/.test(subj + body) ? '中' : '中');
      inqAdd_({ src: isOta ? 'OTAメッセージ（' + (addr.split('@')[1] || '') + '）' : 'メール（info@）', from: name + '様 <' + addr + '>', subject: subj,
        summary: body.slice(0, 400) + (body.length > 400 ? '…' : ''), deadline: '', urgency: urg, mid: 'gm-' + m.getId() });
    });
    th.addLabel(lab);
  });
}
