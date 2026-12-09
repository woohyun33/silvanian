/**
 * 우리집 실바니안 장부 — 구글 시트 연결 스크립트
 *
 * 사용법 (자세한 건 설치안내.md)
 * 1) 새 구글 시트 → (시트 화면 위쪽 메뉴) 확장 프로그램 → Apps Script → 이 내용을 통째로 붙여넣고 저장
 * 2) 위쪽 함수 목록에서 setup 을 골라 ▶실행 → 권한 허용 (Gmail·드라이브·외부 사진 가져오기 권한)
 *    실행 로그에 나오는 "비밀키"를 메모해 두세요
 * 3) 배포 → 새 배포 → 유형: 웹 앱 / 실행: 나 / 액세스 권한: 모든 사용자 → 배포
 *    나오는 웹 앱 주소(…/exec)와 비밀키를 장부 앱의 설정에 넣으면 끝
 */

var SHEET_DEFS = {
  items: ['id', 'name', 'family', 'source', 'buyDate', 'currency', 'price', 'ship', 'rate', 'fwd', 'tax', 'cost', 'status', 'photo', 'memo', 'createdAt', 'mailId', 'link'],
  sales: ['id', 'itemId', 'name', 'platform', 'saleDate', 'salePrice', 'fee', 'shipping', 'cost', 'profit', 'shot', 'memo', 'createdAt']
};
var SHEET_TITLES = { items: '구입·소장품', sales: '판매' };
var HEADER_KO = {
  items: ['ID', '상품명', '분류', '구입처', '구입일', '통화', '현지가격', '현지배송비', '환율', '배대지·국제배송', '관세', '원가(원)', '상태', '사진', '메모', '등록시각', '메일ID', '상품링크'],
  sales: ['ID', '소장품ID', '상품명', '판매처', '판매일', '판매가', '수수료', '택배비', '원가', '순이익', '캡처', '메모', '등록시각']
};
var TEXT_COLS = ['id', 'itemId', 'buyDate', 'saleDate', 'createdAt', 'photo', 'shot', 'name', 'memo', 'mailId', 'link'];
var FOLDER_NAME = '실바니안 장부 사진';

/** 처음 한 번 실행: 시트·사진 폴더·비밀키 만들기 */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEET_DEFS).forEach(function (key) {
    var sh = ss.getSheetByName(SHEET_TITLES[key]) || ss.insertSheet(SHEET_TITLES[key]);
    var cols = SHEET_DEFS[key];
    sh.getRange(1, 1, 1, cols.length).setValues([HEADER_KO[key]]).setFontWeight('bold').setBackground('#E3EEDD');
    sh.setFrozenRows(1);
    cols.forEach(function (c, i) { if (TEXT_COLS.indexOf(c) >= 0) sh.getRange(2, i + 1, sh.getMaxRows() - 1, 1).setNumberFormat('@'); });
  });
  var first = ss.getSheetByName('시트1') || ss.getSheetByName('Sheet1');
  if (first && ss.getSheets().length > 2 && first.getLastRow() === 0) ss.deleteSheet(first);

  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('KEY')) props.setProperty('KEY', Utilities.getUuid().slice(0, 8));
  if (!props.getProperty('FOLDER')) props.setProperty('FOLDER', DriveApp.createFolder(FOLDER_NAME).getId());
  try { GmailApp.getInboxUnreadCount(); } catch (e) { Logger.log('Gmail 권한 확인 실패: ' + e); }
  try { UrlFetchApp.fetch('https://www.google.com', { muteHttpExceptions: true }); } catch (e) {}
  Logger.log('비밀키: ' + props.getProperty('KEY'));
  Logger.log('처음이면: 배포 → 새 배포 → 웹 앱(실행: 나, 액세스: 모든 사용자)');
  Logger.log('업데이트면: 배포 → 배포 관리 → 연필 → 버전: 새 버전 → 배포 (주소는 그대로)');
}

/** 비밀키를 잊었을 때 실행 */
function showKey() { Logger.log('비밀키: ' + PropertiesService.getScriptProperties().getProperty('KEY')); }

function doGet() {
  return json({ ok: true, msg: '실바니안 장부 시트가 연결돼 있어요. 앱 설정에 이 주소를 넣어 주세요.' });
}

function doPost(e) {
  try {
    var req = JSON.parse(e.postData.contents);
    var key = PropertiesService.getScriptProperties().getProperty('KEY');
    if (!key) return json({ ok: false, error: '시트에서 setup 을 먼저 실행해 주세요' });
    if (req.key !== key) return json({ ok: false, error: '비밀키가 맞지 않아요' });
    if (req.action === 'list') return json({ ok: true, data: { items: readAll('items'), sales: readAll('sales') } });
    if (req.action === 'upload') return json({ ok: true, url: saveImage(req.data, req.mime, req.name) });
    if (req.action === 'gmail') return json({ ok: true, mails: scanGmail(Number(req.days) || 7) });
    if (req.action === 'fetchImage') return json({ ok: true, url: saveImageFromUrl(req.url, req.name) });

    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      if (req.action === 'upsert') { checkSheet(req.sheet); upsert(req.sheet, req.row || {}); return json({ ok: true }); }
      if (req.action === 'delete') { checkSheet(req.sheet); removeRow(req.sheet, req.id); return json({ ok: true }); }
    } finally { lock.releaseLock(); }
    return json({ ok: false, error: '알 수 없는 요청: ' + req.action });
  } catch (err) {
    return json({ ok: false, error: String(err && err.message || err) });
  }
}

function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function checkSheet(key) { if (!SHEET_DEFS[key]) throw new Error('없는 시트: ' + key); }
function sheetOf(key) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_TITLES[key]);
  if (!sh) throw new Error('시트가 없어요. setup 을 실행해 주세요');
  return sh;
}

function readAll(key) {
  var sh = sheetOf(key), cols = SHEET_DEFS[key], last = sh.getLastRow();
  if (last < 2) return [];
  var tz = Session.getScriptTimeZone();
  return sh.getRange(2, 1, last - 1, cols.length).getValues().filter(function (r) { return r[0] !== ''; }).map(function (r) {
    var o = {};
    cols.forEach(function (c, i) {
      var v = r[i];
      if (v instanceof Date) v = Utilities.formatDate(v, tz, c === 'createdAt' ? "yyyy-MM-dd'T'HH:mm:ss" : 'yyyy-MM-dd');
      o[c] = v;
    });
    return o;
  });
}

function upsert(key, row) {
  if (!row.id) throw new Error('id 가 없어요');
  var sh = sheetOf(key), cols = SHEET_DEFS[key];
  var values = [cols.map(function (c) { var v = row[c]; return v === undefined || v === null ? '' : v; })];
  var idx = findRow(sh, row.id);
  if (idx > 0) sh.getRange(idx, 1, 1, cols.length).setValues(values);
  else sh.getRange(sh.getLastRow() + 1, 1, 1, cols.length).setValues(values);
}

function removeRow(key, id) {
  var sh = sheetOf(key), idx = findRow(sh, id);
  if (idx > 0) sh.deleteRow(idx);
}

function findRow(sh, id) {
  var last = sh.getLastRow();
  if (last < 2) return -1;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

function saveImage(b64, mime, name) {
  if (!b64) throw new Error('사진 내용이 비어 있어요');
  var props = PropertiesService.getScriptProperties();
  var folder;
  try { folder = DriveApp.getFolderById(props.getProperty('FOLDER')); }
  catch (e) { folder = DriveApp.createFolder(FOLDER_NAME); props.setProperty('FOLDER', folder.getId()); }
  var blob = Utilities.newBlob(Utilities.base64Decode(b64), mime || 'image/jpeg', name || ('shot-' + Date.now() + '.jpg'));
  var file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1000';
}

/* ===================== 낙찰 메일 읽기 ===================== */
var MAIL_QUERY = '(from:ebay OR from:auction-master@mail.yahoo.co.jp OR from:yahoo-auction OR from:buyee OR subject:落札 OR subject:낙찰 OR subject:실바낙찰 OR subject:"you won")';

function scanGmail(days) {
  days = Math.min(Math.max(days, 1), 60);
  var threads = GmailApp.search(MAIL_QUERY + ' newer_than:' + days + 'd', 0, 40);
  var tz = Session.getScriptTimeZone(), out = [];
  threads.forEach(function (t) {
    t.getMessages().forEach(function (m) {
      var r = parseMail({
        id: m.getId(), subject: m.getSubject(), from: m.getFrom(),
        plain: m.getPlainBody(), html: m.getBody(),
        date: Utilities.formatDate(m.getDate(), tz, 'yyyy-MM-dd')
      });
      if (r) out.push(r);
    });
  });
  out.sort(function (a, b) { return a.date < b.date ? 1 : -1; });
  return out.slice(0, 40);
}

function saveImageFromUrl(url, name) {
  if (!/^https:\/\//.test(String(url))) throw new Error('사진 주소가 올바르지 않아요');
  var res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
  if (res.getResponseCode() !== 200) throw new Error('제품 사진을 가져오지 못했어요 (' + res.getResponseCode() + ')');
  var blob = res.getBlob();
  var b64 = Utilities.base64Encode(blob.getBytes());
  return saveImage(b64, blob.getContentType() || 'image/jpeg', name || ('item-' + Date.now() + '.jpg'));
}

// MAIL-PARSE-START
function parseMail(m) {
  var subject = String(m.subject || ''), from = String(m.from || '');
  var html = String(m.html || '');
  var text = String(m.plain || '');
  if (!text && html) text = html.replace(/<style[\s\S]*?<\/style>/gi, ' ').replace(/<br\s*\/?>|<\/(p|div|tr|li|h\d)>/gi, '\n').replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&pound;/g, '£').replace(/&euro;/g, '€').replace(/&yen;/g, '¥');
  var all = subject + '\n' + text;
  var out = { id: m.id, date: m.date, from: from.replace(/<.*>/, '').replace(/"/g, '').trim(), subject: subject,
    source: '', currency: '', title: '', price: null, ship: null, link: '', image: '', kind: '' };

  // 1) 자동입찰 확장프로그램 결과 메일 (정해진 형식)
  if (/\[?실바낙찰\]?/.test(all)) {
    var g = function (label) { var mm = all.match(new RegExp(label + '\\s*[:：]\\s*(.+)')); return mm ? mm[1].trim() : ''; };
    if (/결과\s*[:：]\s*(실패|낙찰\s*실패|패찰)/.test(all)) return null;
    out.kind = '자동입찰';
    out.title = g('상품');
    var pm = g('낙찰가').match(/(GBP|EUR|JPY|£|€|¥)?\s*([0-9.,]+)\s*(GBP|EUR|JPY|円)?/);
    if (pm) { out.currency = curOf((pm[1] || '') + (pm[3] || '')); out.price = money(pm[2], out.currency); }
    var sm = g('배송비').match(/([0-9.,]+)/); if (sm) out.ship = money(sm[1], out.currency);
    out.link = g('링크'); out.image = g('사진');
    var d = g('종료').match(/(\d{4})-(\d{2})-(\d{2})/); if (d) out.date = d[1] + '-' + d[2] + '-' + d[3];
    out.source = out.currency === 'JPY' ? '야후옥션' : out.currency === 'EUR' ? '이베이 유럽' : '이베이 UK';
    return out.price ? out : null;
  }

  var isYahoo = /yahoo|ヤフオク|落札/i.test(from + subject);
  var isEbay = /ebay/i.test(from + subject + html.slice(0, 5000));
  if (!isYahoo && !isEbay) return null;

  // 낙찰·구매 확정 메일만 (입찰·상회·관심 알림 제외)
  var winRe = /you won|you've won|you have won|congratulations|order confirmed|your order|order is confirmed|purchase|you bought|落札しました|落札されました|落札者|낙찰|구매 완료|결제 완료/i;
  var notRe = /outbid|didn't win|did not win|not won|bid (?:placed|received)|you placed a bid|ending soon|watch(?:ed|ing)|price drop|offer|入札しました|入札されました|高値更新|終了間近|ウォッチ/i;
  if (!winRe.test(subject) && !winRe.test(text.slice(0, 1500))) return null;
  if (notRe.test(subject)) return null;
  out.kind = '낙찰 메일';

  if (isYahoo) {
    out.source = '야후옥션'; out.currency = 'JPY';
    var t = text.match(/(?:商品名|オークション名|タイトル)\s*[:：]?\s*(.+)/);
    if (t) out.title = t[1].trim();
    if (!out.title) { var q = subject.match(/[「【]([^」】]+)[」】]/g); if (q) out.title = q[q.length - 1].replace(/[「」【】]/g, ''); }
    var p = text.match(/(?:落札価格|落札金額|落札額)\s*[:：]?\s*[¥￥]?\s*([0-9,]+)\s*円?/);
    if (p) out.price = money(p[1], 'JPY');
    var s = text.match(/送料\s*[:：]?\s*[¥￥]?\s*([0-9,]+)\s*円?/); if (s) out.ship = money(s[1], 'JPY');
    var im = html.match(/<img[^>]+src=["'](https:\/\/[^"']*(?:auctions\.c\.yimg\.jp|yimg\.jp\/images\/auc)[^"']+)["']/i);
    if (im) out.image = im[1];
    var lk = (html + text).match(/https:\/\/(?:page\.)?auctions\.yahoo\.co\.jp\/jp\/auction\/[A-Za-z0-9]+/);
    if (lk) out.link = lk[0];
  } else {
    out.currency = /€|EUR/.test(all) && !/£|GBP/.test(all) ? 'EUR' : 'GBP';
    out.source = out.currency === 'EUR' ? '이베이 유럽' : '이베이 UK';
    var tm = subject.match(/(?:you(?:'ve| have)? won|gewonnen|ersteigert|remporté|order confirmed|you bought|purchased)\s*[:\-–]\s*(.+)$/i);
    var title = (tm ? tm[1] : subject).replace(/^(re:|fwd?:)\s*/i, '')
      .replace(/^(congratulations[,!]?\s*)?(you(?:'ve| have)? won|you bought|order confirmed|your order is confirmed|your order|thanks for your (?:order|purchase))\s*(:|-|–|for|!)?\s*/i, '')
      .replace(/^ebay\s*[:\-]\s*/i, '').replace(/\s*[!.]+$/, '').replace(/\s*\(?#?\d{9,14}\)?\s*$/, '').trim();
    if (/^(congratulations|you won|order)/i.test(title) || title.length < 4) title = '';
    out.title = title;
    var lines = text.split(/\r?\n/).map(function (x) { return x.trim(); }).filter(Boolean);
    var sym = out.currency === 'EUR' ? '(?:€|EUR)' : '(?:£|GBP)';
    var amt = new RegExp(sym + '\\s?([0-9]{1,3}(?:[.,][0-9]{3})*(?:[.,][0-9]{1,2})?)|([0-9]{1,3}(?:[.,][0-9]{3})*(?:[.,][0-9]{1,2})?)\\s?' + sym);
    var findAmt = function (re) {
      for (var i = 0; i < lines.length; i++) {
        if (!re.test(lines[i])) continue;
        var a = lines[i].match(amt) || (lines[i + 1] || '').match(amt);
        if (a) return money(a[1] || a[2], out.currency);
        if (/free|무료|kostenlos|gratuit|gratis/i.test(lines[i] + ' ' + (lines[i + 1] || ''))) return 0;
      }
      return null;
    };
    out.price = findAmt(/winning bid|sold for|item price|you paid|bid amount|^price|price\s*:|subtotal|낙찰가/i);
    out.ship = findAmt(/postage|shipping|delivery|배송/i);
    if (out.price === null) { var a2 = text.match(amt); if (a2) out.price = money(a2[1] || a2[2], out.currency); }
    if (!out.title) {
      for (var j = 0; j < lines.length; j++) if (/sylvanian|calico|critters|epoch/i.test(lines[j]) && lines[j].length < 140) { out.title = lines[j]; break; }
    }
    var im2 = html.match(/<img[^>]+src=["'](https:\/\/i\.ebayimg\.com\/[^"']+)["']/i);
    if (im2) out.image = im2[1].replace(/s-l\d+\.(jpg|webp|png)/i, 's-l500.$1');
    var lk2 = (html + text).match(/https:\/\/(?:www\.)?ebay\.[a-z.]+\/itm\/(?:[^\s"'<>]*\/)?\d{9,14}/i);
    if (lk2) out.link = lk2[0];
  }
  if (out.price === null && !out.title) return null;
  return out;
}
function curOf(s) { s = String(s); return /JPY|¥|円/.test(s) ? 'JPY' : /EUR|€/.test(s) ? 'EUR' : 'GBP'; }
function money(v, cur) {
  v = String(v).trim();
  if (cur === 'JPY') return Number(v.replace(/[^0-9]/g, ''));
  if (/,\d{1,2}$/.test(v)) v = v.replace(/\./g, '').replace(',', '.');
  else v = v.replace(/,/g, '');
  var n = Number(v); return isFinite(n) ? n : null;
}
// MAIL-PARSE-END
