/**
 * TOPPURI 在庫台帳ボット（自前サイトコントローラー・クラウド側）
 * - 予約/キャンセル通知メール（info@・admin@ から Gmail へ転送）を1分ごとに読み、台帳に記入
 * - 各日×タイプの「残り＝2−予約合計」を計算し、変わった日を「反映待ち」に積む
 * - スタッフLINE「宿泊予約確認」へ即時通知（Messaging API broadcast）
 * - Claude は doGet(?api=queue) で反映待ちを読み、反映後 ?api=done で消す
 * - Airbnb/Vrbo 用に ?ics=<部屋キー> で空き状況カレンダーを公開
 * 設定はスクリプトプロパティ: SHEET_ID, LINE_TOKEN, API_KEY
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
  } finally { lock.releaseLock(); }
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
