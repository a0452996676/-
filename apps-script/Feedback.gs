/**
 * 東浪工作室｜服務回饋問卷 後端（Google Apps Script，獨立專案）
 *
 * feedback.html 送出的每一份回饋 → 試算表「東浪服務回饋」多一列，並寄一封通知信（方便 24 小時內發點）。
 * 試算表最後有「點數已發」勾選框，發完點數就勾起來。
 *
 * 想讓回覆也出現在 Google 表單的「回覆」統計圖：把 FORM_ID 填成那份表單的 ID
 * （表單編輯網址 /forms/d/ 和 /edit 中間那串）。填了之後回覆改寫進表單，不再寫自己的試算表。
 *
 * 部署：以「我」的身分執行，存取權「所有人」。
 */
const FB_CONFIG = {
  SHEET_NAME: '東浪服務回饋',
  FOLDER_ID: '1CWVizvicpfRxUXwGQR7rvdi_oq-V0wS_', // 東浪工作室｜成品總整理（找不到就留在雲端硬碟根目錄）
  FORM_ID: '',          // 留空 = 寫進自己的試算表（建議）
  NOTIFY_EMAIL: '',     // 留空 = 寄給部署帳號；不想收信填 'none'
  TZ: 'Asia/Taipei',
  MAX_PER_DAY: 100
};
const FB_HEADERS = ['填寫時間', '貴姓', '手機末三碼', '服務日期', '地點', '方案', '整體滿意度(1-10)', '力道',
  '環境(1-5星)', '最喜歡', '想改進', '會推薦朋友', '下次想體驗', '點數已發', '裝置'];

function authorize() { FB_CONFIG.FORM_ID ? FormApp.openById(FB_CONFIG.FORM_ID) : sheet_(); MailApp.getRemainingDailyQuota(); }

function doGet() { return out_({ ok: true, service: 'eastwave-feedback' }); }

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad_request' }); }
  const s = (v, n) => String(v == null ? '' : v).trim().slice(0, n);
  const pick = (v, list) => (list.indexOf(v) >= 0 ? v : '');
  const d = {
    name: s(b.name, 10), tail: s(b.tail, 3), date: s(b.date, 10), loc: s(b.loc, 30), plan: s(b.plan, 30),
    score: parseInt(b.score, 10), force: pick(b.force, ['太輕', '剛好', '太重']), env: parseInt(b.env, 10),
    fav: (Array.isArray(b.fav) ? b.fav : []).slice(0, 8).map(x => s(x, 30)).filter(String),
    improve: s(b.improve, 300), recommend: pick(b.recommend, ['會', '可能', '不會']), next: s(b.next, 30), ua: s(b.ua, 200)
  };
  if (!d.name) return out_({ ok: false, error: 'name' });
  if (!/^\d{3}$/.test(d.tail)) return out_({ ok: false, error: 'tail' });
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d.date)) return out_({ ok: false, error: 'date' });
  if (!d.loc || !d.plan || !d.force || !d.recommend) return out_({ ok: false, error: 'missing' });
  if (!(d.score >= 1 && d.score <= 10) || !(d.env >= 1 && d.env <= 5)) return out_({ ok: false, error: 'score' });

  const cache = CacheService.getScriptCache();
  const key = 'fb' + Utilities.base64EncodeWebSafe(d.name + d.tail + d.date);
  if (cache.get(key)) return out_({ ok: false, error: 'rate' }); // 同一人同一天 3 分鐘內重送

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return out_({ ok: false, error: 'busy_server' });
  try {
    const props = PropertiesService.getScriptProperties();
    const now = new Date();
    const dayKey = 'fb' + Utilities.formatDate(now, FB_CONFIG.TZ, 'yyyyMMdd');
    const count = parseInt(props.getProperty(dayKey) || '0', 10);
    if (count >= FB_CONFIG.MAX_PER_DAY) return out_({ ok: false, error: 'rate' });

    const stamp = Utilities.formatDate(now, FB_CONFIG.TZ, 'yyyy/MM/dd HH:mm');
    let where;
    if (FB_CONFIG.FORM_ID) {
      where = toForm_(d);
    } else {
      const sh = sheet_();
      sh.appendRow([stamp, d.name, "'" + d.tail, d.date, d.loc, d.plan, d.score, d.force, d.env,
        d.fav.join('、'), d.improve, d.recommend, d.next, false, d.ua]);
      sh.getRange(sh.getLastRow(), 14).insertCheckboxes();
      where = sh.getParent().getUrl();
    }
    props.setProperty(dayKey, String(count + 1));
    cache.put(key, '1', 180);

    const to = FB_CONFIG.NOTIFY_EMAIL || Session.getEffectiveUser().getEmail();
    if (to !== 'none') {
      MailApp.sendEmail(to, '東浪回饋 ' + d.name + ' ' + d.tail + '｜' + d.loc + ' ' + d.plan + '｜要發點',
        '填寫時間：' + stamp + '\n貴姓：' + d.name + '（末三碼 ' + d.tail + '）\n服務日期：' + d.date + '　地點：' + d.loc +
        '\n方案：' + d.plan + '\n滿意度：' + d.score + '/10　力道：' + d.force + '　環境：' + d.env + '/5' +
        '\n最喜歡：' + (d.fav.join('、') || '—') + '\n想改進：' + (d.improve || '—') +
        '\n推薦朋友：' + d.recommend + '　下次方案：' + (d.next || '—') +
        '\n\n記得 24 小時內發浪點卡點數。\n全部回饋：' + where);
    }
    return out_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

/** 第一次會自動建立試算表，之後都用同一份 */
function sheet_() {
  const props = PropertiesService.getScriptProperties();
  let ss;
  try { ss = SpreadsheetApp.openById(props.getProperty('fbSheetId')); } catch (err) {
    ss = SpreadsheetApp.create(FB_CONFIG.SHEET_NAME);
    try { DriveApp.getFileById(ss.getId()).moveTo(DriveApp.getFolderById(FB_CONFIG.FOLDER_ID)); } catch (e2) {}
    const sh = ss.getSheets()[0];
    sh.appendRow(FB_HEADERS); sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, FB_HEADERS.length).setFontWeight('bold').setBackground('#123552').setFontColor('#ffffff');
    props.setProperty('fbSheetId', ss.getId());
  }
  return ss.getSheets()[0];
}

/** FORM_ID 有填時：依題目名稱把回覆送進 Google 表單（對應 建立回饋問卷.gs 的題目） */
function toForm_(d) {
  const form = FormApp.openById(FB_CONFIG.FORM_ID);
  const parts = d.date.split('-');
  const byTitle = {
    '你的貴姓＋手機末三碼': d.name + ' ' + d.tail,
    '今天的服務日期': new Date(+parts[0], +parts[1] - 1, +parts[2]),
    '今天的服務地點': d.loc,
    '今天做的方案': d.plan,
    '整體滿意度': d.score,
    '力道感覺如何？': d.force,
    '環境的舒適與乾淨程度': d.env,
    '最喜歡今天的哪個部分？': d.fav,
    '有沒有想改進的地方？': d.improve,
    '你會推薦朋友來嗎？': d.recommend,
    '下次想體驗的方案？': d.next
  };
  const r = form.createResponse();
  form.getItems().forEach(function (it) {
    const v = byTitle[it.getTitle()];
    if (v === undefined || v === '' || (Array.isArray(v) && !v.length)) return;
    const T = FormApp.ItemType;
    switch (it.getType()) {
      case T.TEXT: r.withItemResponse(it.asTextItem().createResponse(String(v))); break;
      case T.PARAGRAPH_TEXT: r.withItemResponse(it.asParagraphTextItem().createResponse(String(v))); break;
      case T.DATE: r.withItemResponse(it.asDateItem().createResponse(v)); break;
      case T.MULTIPLE_CHOICE: r.withItemResponse(it.asMultipleChoiceItem().createResponse(String(v))); break;
      case T.CHECKBOX: r.withItemResponse(it.asCheckboxItem().createResponse(v)); break;
      case T.SCALE: r.withItemResponse(it.asScaleItem().createResponse(Number(v))); break;
      case T.RATING: r.withItemResponse(it.asRatingItem().createResponse(Number(v))); break;
    }
  });
  r.submit();
  return form.getEditUrl().replace(/\/edit.*$/, '/edit#responses');
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
