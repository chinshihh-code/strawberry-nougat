/**
 * 克克甜｜減糖版草莓夏威夷豆軟Q糖 新春團購 — Google Apps Script 後端
 *
 * 1. 開一個新的 Google 試算表 → 擴充功能 → Apps Script，貼上這整份、儲存。
 * 2. 函式選「setup」→ 執行（第一次要授權），會建立「訂單」「設定」分頁。
 * 3. 到「設定」分頁填銀行名稱、銀行代碼、帳號、戶名、官方 LINE 連結。
 * 4. LINE 通知：專案設定 → 指令碼屬性，新增 LINE_TOKEN、LINE_USER_ID（和聖誕團購用同一組），執行 testLine 測試。
 * 5. 部署 → 新增部署作業 → 網頁應用程式；執行身分「我」，存取權「所有人」→ 複製網址。
 */

const ORDER_SHEET = '訂單';
const SETTING_SHEET = '設定';
const TZ = 'Asia/Taipei';

const HEADERS = ['訂單編號', '下單時間', '姓名', '手機', 'LINE暱稱', '小包數量', '大包數量', '商品小計', '折扣',
  '箱數', '運費', '總金額', '收件人', '收件人手機', '7-11門市', '門市店號', '備註',
  '付款狀態', '帳號後五碼', '匯款金額', '匯款時間', '回報時間', '訂單狀態', '管理備註'];
const C = {};
HEADERS.forEach((h, i) => C[h] = i);

const RULES = {
  shipFee: 60, disc1: 2500, disc2: 3500, rate: 0.95,
  open: '2027-01-04 00:00', close: '2027-01-10 23:59'
};
const PAY = ['未付款', '已回報匯款', '已確認收款'];
const STATUS = ['備貨中', '已出貨', '已取消'];

/* ================= 初始化 ================= */
function setup() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TZ);
  const sh = ss.getSheetByName(ORDER_SHEET) || ss.insertSheet(ORDER_SHEET, 0);
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
    .setFontWeight('bold').setBackground('#c8202f').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  const n = sh.getMaxRows() - 1;
  ['訂單編號', '下單時間', '手機', '收件人手機', '門市店號', '帳號後五碼', '匯款時間', '回報時間']
    .forEach(h => sh.getRange(2, C[h] + 1, n, 1).setNumberFormat('@'));
  sh.getRange(2, C['付款狀態'] + 1, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(PAY, true).build());
  sh.getRange(2, C['訂單狀態'] + 1, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(STATUS, true).build());
  const payCol = sh.getRange(2, C['付款狀態'] + 1, n, 1), stCol = sh.getRange(2, C['訂單狀態'] + 1, n, 1);
  const rule = (r, t, bg) => SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(t).setBackground(bg).setRanges([r]).build();
  sh.setConditionalFormatRules([
    rule(payCol, '未付款', '#fde4e1'), rule(payCol, '已回報匯款', '#fff1cc'), rule(payCol, '已確認收款', '#dff0e3'),
    rule(stCol, '已出貨', '#e3edf7'), rule(stCol, '已取消', '#eeeeee')
  ]);

  if (!ss.getSheetByName(SETTING_SHEET)) {
    const st = ss.insertSheet(SETTING_SHEET);
    const col = h => colLetter(C[h] + 1);
    const notCancel = `${ORDER_SHEET}!${col('訂單狀態')}:${col('訂單狀態')},"<>已取消"`;
    st.getRange(1, 1, 15, 3).setValues([
      ['項目', '內容', '說明'],
      ['開放訂購', '自動', '自動＝依 1/4 開團、1/10 23:59 收單；是＝強制開放（可先測試）；否＝停止接單'],
      ['小包價格', 260, '130g'],
      ['大包價格', 500, '260g'],
      ['銀行名稱', '', '例：國泰世華'],
      ['銀行代碼', '', '例：013'],
      ['帳號', '', '訂購人下單後才會在網頁上看到'],
      ['戶名', '', ''],
      ['官方LINE連結', '', '例：https://lin.ee/xxxxxx（可留空）'],
      ['', '', ''],
      ['小包總數', `=SUMIFS(${ORDER_SHEET}!${col('小包數量')}:${col('小包數量')},${notCancel})`, '自動計算，不含已取消'],
      ['大包總數', `=SUMIFS(${ORDER_SHEET}!${col('大包數量')}:${col('大包數量')},${notCancel})`, '自動計算，不含已取消'],
      ['訂單數', `=COUNTIFS(${ORDER_SHEET}!${col('訂單編號')}:${col('訂單編號')},"SN-*",${notCancel})`, '自動計算，不含已取消'],
      ['應收總額', `=SUMIFS(${ORDER_SHEET}!${col('總金額')}:${col('總金額')},${notCancel})`, '自動計算，不含已取消'],
      ['已收款金額', `=SUMIFS(${ORDER_SHEET}!${col('總金額')}:${col('總金額')},${ORDER_SHEET}!${col('付款狀態')}:${col('付款狀態')},"已確認收款")`, '自動計算']
    ]);
    st.getRange('A1:C1').setFontWeight('bold').setBackground('#e2566b').setFontColor('#ffffff');
    st.getRange('B2:B9').setBackground('#fff8e1');
    st.getRange('B6:B7').setNumberFormat('@');
    st.getRange('B2').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['自動', '是', '否'], true).build());
    st.setColumnWidth(1, 120); st.setColumnWidth(2, 240); st.setColumnWidth(3, 420);
  }
  ss.toast('設定完成！請到「設定」分頁填寫匯款資料。');
}

/* ================= 入口 ================= */
function doGet(e) {
  try {
    const a = (e && e.parameter && e.parameter.action) || 'status';
    if (a === 'status') return out(getStatus());
    if (a === 'query') return out(queryOrders(e.parameter.phone));
    return out(fail('未知的動作'));
  } catch (err) { return out(fail('系統錯誤：' + (err.message || err))); }
}
function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'order') return out(createOrder(d));
    if (d.action === 'report') return out(reportPayment(d));
    return out(fail('未知的動作'));
  } catch (err) { return out(fail('系統錯誤：' + (err.message || err))); }
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ================= 狀態與計價 ================= */
function price(s) { return { A: Number(s['小包價格']) || 260, B: Number(s['大包價格']) || 500 }; }
function phase(s) {
  const m = s['開放訂購'] || '自動';
  if (m === '是') return 'open';
  if (m === '否') return 'closed';
  const n = nowStr();
  return n < RULES.open ? 'before' : n > RULES.close ? 'closed' : 'open';
}
function getStatus() {
  const s = getSettings();
  return { ok: true, mode: s['開放訂購'] || '自動', now: nowStr(), price: price(s), lineUrl: s['官方LINE連結'] || '' };
}
// 一箱最多 20 包，其中大包最多 10 包
function boxes(a, b) { return a + b === 0 ? 0 : Math.max(Math.ceil(b / 10), Math.ceil((a + b) / 20)); }
function calc(a, b, p) {
  const sub = a * p.A + b * p.B, box = boxes(a, b);
  const discounted = sub >= RULES.disc1 ? Math.floor(sub * RULES.rate) : sub;
  const ship = sub >= RULES.disc2 ? 0 : box * RULES.shipFee;
  return { sub: sub, disc: sub - discounted, box: box, ship: ship, total: discounted + ship };
}

/* ================= 下單 ================= */
function createOrder(d) {
  const t = v => safe(String(v || '').trim().slice(0, 200));
  const a = parseInt(d.qtyA, 10) || 0, b = parseInt(d.qtyB, 10) || 0;
  const phone = cleanPhone(d.phone), rPhone = cleanPhone(d.rPhone);
  if (a < 0 || b < 0 || a + b < 1) return fail('至少選 1 包');
  if (a + b > 500) return fail('數量太多，請私訊我們討論');
  if (!t(d.name)) return fail('請填寫姓名');
  if (!/^09\d{8}$/.test(phone)) return fail('手機格式不正確');
  if (!t(d.recipient)) return fail('請填寫收件人姓名');
  if (!/^09\d{8}$/.test(rPhone)) return fail('收件人手機格式不正確');
  if (!t(d.store)) return fail('請填寫 7-11 門市名稱');
  if (!/^\d{5,6}$/.test(t(d.storeCode))) return fail('門市店號格式不正確');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const s = getSettings(), ph = phase(s);
    if (ph === 'before') return fail('1/4 開團後才能下單，敬請期待 🍓');
    if (ph === 'closed') return fail('本次團購已收單，謝謝你的支持 🧧');
    const c = calc(a, b, price(s));
    const sh = SpreadsheetApp.getActive().getSheetByName(ORDER_SHEET);
    const id = nextId(sh);
    const row = new Array(HEADERS.length).fill('');
    const set = (h, v) => row[C[h]] = v;
    set('訂單編號', id); set('下單時間', nowStr()); set('姓名', t(d.name)); set('手機', phone); set('LINE暱稱', t(d.lineName));
    set('小包數量', a); set('大包數量', b); set('商品小計', c.sub); set('折扣', c.disc); set('箱數', c.box); set('運費', c.ship); set('總金額', c.total);
    set('收件人', t(d.recipient)); set('收件人手機', rPhone); set('7-11門市', t(d.store)); set('門市店號', t(d.storeCode)); set('備註', t(d.note));
    set('付款狀態', '未付款'); set('訂單狀態', '備貨中');
    sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setValues([row]);
    SpreadsheetApp.flush();

    notifyLine('🍓 新訂單 ' + id + '\n訂購人：' + t(d.name) + '（' + phone + '）' + (t(d.lineName) ? '\nLINE：' + t(d.lineName) : '') +
      '\n' + [a ? '小包 ' + a : '', b ? '大包 ' + b : ''].filter(String).join('、') + '（' + c.box + ' 箱）' +
      '\n應付：' + c.total + ' 元' + (c.disc ? '（95 折 −' + c.disc + '）' : '') + (c.ship ? '' : '｜免運') +
      '\n7-11 ' + t(d.store) + (t(d.note) ? '\n備註：' + t(d.note) : ''));

    return {
      ok: true,
      order: { id: id, qtyA: a, qtyB: b, sub: c.sub, disc: c.disc, box: c.box, ship: c.ship, total: c.total },
      bank: { bank: s['銀行名稱'] || '', code: String(s['銀行代碼'] || ''), account: String(s['帳號'] || ''), name: s['戶名'] || '' }
    };
  } finally { lock.releaseLock(); }
}

/* ================= 回報匯款 ================= */
function reportPayment(d) {
  const id = String(d.id || '').trim().toUpperCase(), phone = cleanPhone(d.phone);
  const last5 = String(d.last5 || '').trim(), amount = Number(d.amount);
  if (!/^SN-\d{3,}$/.test(id)) return fail('訂單編號格式不正確');
  if (!/^\d{5}$/.test(last5)) return fail('帳號後五碼需為 5 位數字');
  if (!(amount > 0)) return fail('請填寫匯款金額');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(ORDER_SHEET);
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][C['訂單編號']]).trim().toUpperCase() !== id) continue;
      if (cleanPhone(data[i][C['手機']]) !== phone) return fail('手機號碼和訂單不符');
      if (data[i][C['訂單狀態']] === '已取消') return fail('這筆訂單已取消，請私訊確認');
      if (data[i][C['付款狀態']] === '已確認收款') return { ok: true, msg: '這筆訂單已經確認收款囉，謝謝你！' };
      const r = i + 1;
      sh.getRange(r, C['付款狀態'] + 1).setValue('已回報匯款');
      sh.getRange(r, C['帳號後五碼'] + 1, 1, 4).setValues([[last5, amount, String(d.time || '').slice(0, 20), nowStr()]]);
      const due = Number(data[i][C['總金額']]);
      notifyLine('💰 匯款回報 ' + id + '\n' + data[i][C['姓名']] + '｜後五碼 ' + last5 + '\n金額 ' + amount + ' 元' +
        (amount !== due ? '（⚠️ 應付 ' + due + ' 元）' : '') + '\n時間 ' + (d.time || ''));
      return { ok: true, msg: '已收到你的匯款回報，確認入帳後會更新訂單狀態 🧧' };
    }
    return fail('找不到這個訂單編號');
  } finally { lock.releaseLock(); }
}

/* ================= 查詢 ================= */
function queryOrders(phoneIn) {
  const phone = cleanPhone(phoneIn);
  if (!/^09\d{8}$/.test(phone)) return fail('手機格式不正確');
  const data = SpreadsheetApp.getActive().getSheetByName(ORDER_SHEET).getDataRange().getValues();
  const list = [];
  for (let i = data.length - 1; i >= 1; i--) {
    const r = data[i];
    if (cleanPhone(r[C['手機']]) !== phone) continue;
    list.push({ id: r[C['訂單編號']], time: String(r[C['下單時間']]), qtyA: r[C['小包數量']], qtyB: r[C['大包數量']],
      total: r[C['總金額']], ship: r[C['運費']], store: r[C['7-11門市']], pay: r[C['付款狀態']] || '未付款', status: r[C['訂單狀態']] || '備貨中' });
  }
  return { ok: true, orders: list };
}

/* ================= LINE 通知 ================= */
// 讀取時自動清掉空格、換行、引號與看不到的符號
function lineKeys() {
  const p = PropertiesService.getScriptProperties();
  const token = String(p.getProperty('LINE_TOKEN') || '').replace(/[^A-Za-z0-9+\/=]/g, '');
  const to = String(p.getProperty('LINE_USER_ID') || '').replace(/[^A-Za-z0-9]/g, '');
  return { token: token, to: to };
}
function pushLine(text) {
  const k = lineKeys();
  if (!k.token || !k.to) return null;
  return UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + k.token },
    payload: JSON.stringify({ to: k.to, messages: [{ type: 'text', text: text.slice(0, 4900) }] })
  });
}
function notifyLine(text) {
  try { pushLine(text); } catch (e) { console.log('LINE 通知失敗：' + e); }
}
/** 設定好 LINE_TOKEN、LINE_USER_ID 後執行這個測試 */
function testLine() {
  const k = lineKeys();
  if (!k.token || !k.to) throw new Error('請先在「專案設定 → 指令碼屬性」新增 LINE_TOKEN 和 LINE_USER_ID');
  const res = pushLine('🍓 草莓軟Q糖團購通知測試成功！');
  console.log(res.getResponseCode() + ' ' + res.getContentText());
}
/** 檢查兩個值的格式（不會顯示內容） */
function checkLine() {
  const p = PropertiesService.getScriptProperties();
  const raw = String(p.getProperty('LINE_TOKEN') || ''), rawId = String(p.getProperty('LINE_USER_ID') || '');
  const k = lineKeys();
  console.log('LINE_TOKEN：原本 ' + raw.length + ' 字，清理後 ' + k.token.length + ' 字（正常約 170 字）' +
    (raw.length !== k.token.length ? '，已自動刪掉 ' + (raw.length - k.token.length) + ' 個多餘符號' : ''));
  console.log('LINE_USER_ID：清理後 ' + k.to.length + ' 字（正常 33 字）、開頭' + (k.to[0] === 'U' ? '是 U ✔' : '不是 U ✘'));
  if (k.token.length < 100 && k.to.length > 100) console.log('⚠️ 兩個值好像放反了');
}

/** 找出 LINE_TOKEN 裡的特殊字元（只顯示位置和代碼，不顯示內容） */
function whichChar() {
  const r = String(PropertiesService.getScriptProperties().getProperty('LINE_TOKEN') || '');
  let found = 0;
  for (let i = 0; i < r.length; i++) {
    if (!/[A-Za-z0-9+\/=]/.test(r[i])) { found++; console.log('第 ' + (i + 1) + ' 個字，字元代碼 ' + r.charCodeAt(i)); }
  }
  console.log('總長 ' + r.length + '，特殊字元 ' + found + ' 個');
}

/* ================= 工具 ================= */
function fail(msg) { return { ok: false, msg: msg }; }
function safe(s) { return /^[=+\-@]/.test(s) ? "'" + s : s; }
function nextId(sh) {
  let max = 0;
  if (sh.getLastRow() > 1) sh.getRange(2, C['訂單編號'] + 1, sh.getLastRow() - 1, 1).getValues()
    .forEach(r => { const m = String(r[0]).match(/SN-(\d+)/); if (m) max = Math.max(max, Number(m[1])); });
  return 'SN-' + ('00' + (max + 1)).slice(-3);
}
function getSettings() {
  const st = SpreadsheetApp.getActive().getSheetByName(SETTING_SHEET), o = {};
  if (!st) return o;
  st.getRange(1, 1, st.getLastRow(), 2).getValues().forEach(r => { if (r[0]) o[String(r[0]).trim()] = typeof r[1] === 'string' ? r[1].trim() : r[1]; });
  return o;
}
function cleanPhone(v) { let s = String(v || '').replace(/\D/g, ''); if (s.length === 9 && s[0] === '9') s = '0' + s; return s; }
function colLetter(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
function nowStr() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
