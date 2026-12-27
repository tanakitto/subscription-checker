/**
 * Subscription Checker: finds subscriptions in your Gmail receipts.
 * Runs inside your own Google account. It has two permissions only:
 *   1. read Gmail (it cannot send, change or delete email)
 *   2. edit this one spreadsheet
 * It has no permission to contact any website or server, so nothing can leave your account.
 */
const COLS = 14; // the last column is a hidden Id
/** Thai when this is the Thai copy of the sheet (it has a tab named เริ่มต้น or ค่าสมาชิก), English otherwise. */
function text_() {
  const ss = SpreadsheetApp.getActive();
  return ss.getSheetByName(TEXT.th.start) || ss.getSheetByName(TEXT.th.tab) ? TEXT.th : TEXT.en;
}
const TOP = 6; // header row; the summary sits above it
const RECENT_DAYS = 100; // every billing email this new is looked at; older ones only if they mention a yearly plan
const MAX_RECENT = 300, MAX_OLDER = 40, MAX_FULL = 54;
const STOP_AFTER = 240000; // Google stops scripts at 6 minutes
const BILLS = '-category:promotions -category:social -in:chats {subject:receipt subject:invoice subject:payment subject:subscription '
  + 'subject:membership subject:renewal subject:renew subject:renews subject:renewed subject:trial subject:charged subject:billing '
  + 'subject:"your plan" subject:"new price" subject:"price change" subject:ใบเสร็จ subject:ใบกำกับภาษี subject:ชำระเงิน subject:ต่ออายุ subject:สมาชิก subject:ทดลองใช้}';
const QUERY_RECENT = 'newer_than:' + RECENT_DAYS + 'd ' + BILLS;
const QUERY_OLDER = 'older_than:' + RECENT_DAYS + 'd newer_than:400d ' + BILLS
  + ' {annual annually yearly "per year" "1 year" "12 months" "one year" รายปี "1 ปี"}';

function onOpen() {
  const T = text_();
  SpreadsheetApp.getUi().createMenu(T.menu)
    .addItem(T.find, 'scan')
    .addToUi();
}

/** The one button. It scans and shows the list. */
function scan() {
  const ui = SpreadsheetApp.getUi(), ss = SpreadsheetApp.getActive(), T = text_();
  // One scan at a time: two at once would write over each other.
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(1000)) {
    ui.alert(T.busyTitle, T.busyBody, ui.ButtonSet.OK);
    return;
  }
  ss.toast(T.waitBody, T.waitTitle, -1);
  let r;
  try { r = runScan_(T); SpreadsheetApp.flush(); } catch (err) {
    lock.releaseLock();
    ss.toast('', '', 1);
    ui.alert(T.failTitle, (BUSY.test(err.message) ? T.gmailBusy : '') + T.failBody + String(err.message).slice(0, 200), ui.ButtonSet.OK);
    return;
  }
  lock.releaseLock();
  ss.toast('', '', 1);
  ss.setActiveSheet(ss.getSheetByName(T.tab));
  ui.alert(T.done, (r.found ? T.found(r.found) : T.none) + (r.partial ? T.partial : ''), ui.ButtonSet.OK);
}

function runScan_(T) {
  const got = fetchMails_();
  const subs = findSubscriptions_(got.mails, Date.now());
  writeSheet_(subs, Date.now(), T || text_());
  return { read: got.mails.length, partial: got.partial, found: subs.filter(s => s.state === 'active').length };
}

/** Gmail allows only about 100 full emails a minute, so read short previews first and open just the ones that matter. */
function fetchMails_() {
  const start = Date.now(), late = () => Date.now() - start > STOP_AFTER;
  const mails = [], seen = {};
  const preview = id => {
    if (seen[id]) return;
    seen[id] = true;
    const m = gmail_(() => Gmail.Users.Messages.get('me', id, { format: 'metadata', metadataHeaders: ['From', 'Subject'] }));
    const h = name => ((m.payload.headers || []).find(x => x.name.toLowerCase() === name) || {}).value || '';
    mails.push({ id, date: Number(m.internalDate), from: h('from'), subject: h('subject'), body: stripHtml_(m.snippet || '') });
  };
  // Newest first, 100 at a time. In a very busy mailbox, senders that are clearly not subscriptions
  // (bank alerts, ride receipts) are left out so the scan can still reach back far enough.
  let partial = false, noisy = [], before = '';
  while (true) {
    const page = listIds_(QUERY_RECENT + before + noisy.map(a => ' -from:' + a).join(''), 100);
    const fresh = page.ids.filter(id => !seen[id]);
    for (const id of fresh) { if (late() || mails.length >= MAX_RECENT) break; preview(id); }
    if (!page.more || !fresh.length) break;
    if (late() || mails.length >= MAX_RECENT) { partial = true; break; }
    const oldest = Math.min.apply(null, mails.map(m => m.date));
    // Only leave senders out when the mailbox is too busy to reach RECENT_DAYS otherwise.
    const expected = mails.length / Math.max((Date.now() - oldest) / 86400000, 1) * RECENT_DAYS;
    noisy = expected > MAX_RECENT ? noisySenders_(mails) : [];
    before = ' before:' + (Math.floor(oldest / 1000) + 1);
  }
  const reach = mails.length ? Math.round((Date.now() - Math.min.apply(null, mails.map(m => m.date))) / 86400000) : 0;
  const older = listIds_(QUERY_OLDER, MAX_OLDER);
  for (const id of older.ids) { if (late()) { partial = true; break; } preview(id); }
  let opened = 0;
  const wanted = worthReading_(mails);
  for (const mail of wanted) {
    if (opened >= MAX_FULL || late()) break;
    const body = bodyOf_(gmail_(() => Gmail.Users.Messages.get('me', mail.id, { format: 'full' })).payload);
    if (body) mail.body = body;
    mail.full = true;
    opened++;
  }
  console.log('previews ' + mails.length + ', opened ' + opened + ' of ' + wanted.length + ', senders left out ' + noisy.length + ', days reached ' + reach
    + ', seconds ' + Math.round((Date.now() - start) / 1000)); // counts only, nothing from the emails
  return { mails, partial };
}

function listIds_(query, max) {
  const ids = [];
  let page = null;
  do {
    const res = gmail_(() => Gmail.Users.Messages.list('me', { q: query, maxResults: Math.min(100, max), pageToken: page || undefined }));
    (res.messages || []).forEach(m => ids.push(m.id));
    page = res.nextPageToken;
  } while (page && ids.length < max);
  return { ids: ids.slice(0, max), more: !!page || ids.length > max };
}

/** Gmail limits how fast email can be read. When it says slow down, wait and try again. */
const BUSY = /quota|rate limit|too many|try again|backend error|timed out|service unavailable/i;
function gmail_(call) {
  for (let tries = 0, wait = 5000; ; tries++, wait *= 2) {
    try { return call(); } catch (err) {
      if (tries >= 4 || !BUSY.test(err.message)) throw err;
      Utilities.sleep(wait);
    }
  }
}

function bodyOf_(payload) {
  let plain = '', html = '';
  (function walk(p) {
    if (p.body && p.body.data && !p.filename) {
      if (p.mimeType === 'text/plain') plain += decode_(p.body.data) + '\n';
      else if (p.mimeType === 'text/html') html += decode_(p.body.data) + '\n';
    }
    (p.parts || []).forEach(walk);
  })(payload);
  return (amounts_(plain).length ? plain : stripHtml_(html) || plain).slice(0, 20000);
}

function decode_(data) {
  const bytes = typeof data === 'string' ? Utilities.base64DecodeWebSafe(data) : data; // Apps Script may already return bytes
  return Utilities.newBlob(bytes).getDataAsString('UTF-8');
}

function stripHtml_(h) {
  return h.replace(/<(style|script|head)[\s\S]*?<\/\1>/gi, '').replace(/<(br|\/p|\/div|\/tr|\/h\d|\/li)[^>]*>/gi, '\n').replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;|&#160;/g, ' ').replace(/&amp;/g, '&').replace(/&#36;/g, '$').replace(/&euro;/g, '€').replace(/&pound;/g, '£').replace(/&#3647;/g, '฿')
    .replace(/[ \t]+/g, ' ').replace(/ ?\n[ \n]*/g, '\n').trim();
}

function link_(url, label) { return url ? '=HYPERLINK("' + url + '","' + label + '")' : ''; }

/** Text from an email must never run as a formula. */
function safe_(s) { s = String(s == null ? '' : s); return /^[=+\-@]/.test(s) ? "'" + s : s; }

function writeSheet_(subs, now, T) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(T.tab) || ss.insertSheet(T.tab, 0);
  const kept = {}, manual = [];
  if (sh.getLastRow() > TOP) {
    sh.getRange(TOP + 1, 1, sh.getLastRow() - TOP, COLS).getValues().forEach(r => {
      if (r[13]) kept[r[13]] = r[1]; else if (r[0]) manual.push(r); // rows without an Id were typed by the user
    });
  }
  const rank = { active: 0, cancelled: 1, ended: 2 };
  const rows = subs.map(s => ({ s, why: reasons_(s, subs, kept[s.key], now, T) }))
    .sort((a, b) => rank[a.s.state] - rank[b.s.state] || b.why.length - a.why.length || (perYear_(b.s.amount, b.s.every) || 0) - (perYear_(a.s.amount, a.s.every) || 0))
    .map(({ s, why }) => [safe_(s.unclear && s.via && T !== TEXT.en ? fill_(T.payment, s.via) : s.service + (s.via && !s.service.startsWith(s.via) ? fill_(T.via, s.via) : '')), kept[s.key] || '', why.join('; '),
      s.amount || '', s.currency, T.every[s.every] || '', s.sameAs ? '' : perYear_(s.amount, s.every) || '', s.last ? new Date(s.last) : '', s.next && s.state === 'active' ? new Date(s.next) : '',
      s.trial && s.state === 'active' ? T.status.trial : T.status[s.state], link_(s.cancel, T.cancel), link_(remindLink_(s, now, T), T.remind), link_('https://mail.google.com/mail/u/0/#all/' + s.mailId, T.receipt), s.key])
    .concat(manual);

  sh.clearContents();
  if (sh.getMaxRows() > TOP) sh.getRange(TOP + 1, 1, sh.getMaxRows() - TOP, COLS).setBackground(null);
  sh.getRange(TOP, 1, 1, COLS).setValues([T.head]).setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff');
  if (rows.length) {
    sh.getRange(TOP + 1, 1, rows.length, COLS).setValues(rows);
    rows.forEach((r, i) => { if (r[2]) sh.getRange(TOP + 1 + i, 1, 1, 3).setBackground('#fff3cd'); });
    sh.getRange(TOP + 1, 8, rows.length, 2).setNumberFormat('yyyy-mm-dd');
    sh.getRange(TOP + 1, 4, rows.length, 1).setNumberFormat('#,##0.00');
    sh.getRange(TOP + 1, 7, rows.length, 1).setNumberFormat('#,##0.00');
  }
  sh.getRange(TOP + 1, 2, Math.max(rows.length, 1) + 50, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(T.answers, true).build());
  sh.setFrozenRows(TOP);
  sh.hideColumns(14);
  [210, 120, 330].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.getRange(TOP + 1, 1, Math.max(rows.length, 1), 3).setWrap(true).setVerticalAlignment('top');
  writeSummary_(sh, rows, T);
}

/** Totals stay separate for each currency; no exchange rates are guessed. */
function totals_(rows) {
  const all = {}, save = {};
  rows.forEach(r => {
    if (!r[6] || (r[9] && !isActive_(r[9]))) return;
    all[r[4]] = (all[r[4]] || 0) + Number(r[6]);
    if (isNo_(r[1])) save[r[4]] = (save[r[4]] || 0) + Number(r[6]);
  });
  const show = o => Object.keys(o).sort().map(c => c + ' ' + o[c].toLocaleString('en-US', { maximumFractionDigits: 0 })).join(' + ') || '0';
  return { all: show(all), save: show(save) };
}

function writeSummary_(sh, rows, T) {
  T = T || text_();
  const n = sh.getLastRow() - TOP;
  const t = totals_(rows || (n > 0 ? sh.getRange(TOP + 1, 1, n, COLS).getValues() : []));
  sh.getRange(1, 1, 4, 2).setValues([[T.title, ''], [T.perYear, t.all], [T.save, t.save], [T.hint, '']]);
  sh.getRange(1, 1).setFontSize(16).setFontWeight('bold');
  sh.getRange(2, 1, 2, 2).setFontWeight('bold');
}

/** Updates the savings as soon as "Still using it?" changes. */
function onEdit(e) {
  const sh = e.range.getSheet();
  const name = sh.getName();
  if ((name === TEXT.en.tab || name === TEXT.th.tab) && e.range.getRow() > TOP) writeSummary_(sh);
}

/** For the maker only: builds the Start tab once, before the sheet is shared as a copy link. */
function prepareTemplate() { startTab_(TEXT.en); }
function prepareTemplateThai() { startTab_(TEXT.th); }
function startTab_(T) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(T.start) || ss.insertSheet(T.start, 0);
  const heads = T.startHeads, lines = T.startLines;
  sh.clear();
  sh.getRange(1, 1, lines.length, 1).setValues(lines.map(l => [l])).setFontSize(12).setWrap(true);
  sh.setColumnWidth(1, 760);
  sh.setHiddenGridlines(true);
  sh.getRange(1, 1).setFontSize(20).setFontWeight('bold');
  lines.forEach((l, i) => { if (heads.indexOf(l) >= 0) sh.getRange(i + 1, 1).setFontSize(14).setFontWeight('bold'); });
}

/**
 * Detection rules. Plain functions with no Google calls, so they can be tested anywhere.
 * An email becomes { service, kind, amount, currency, every, date, id }.
 */
const DAY = 86400000;

/** Every word shown on screen, in English and Thai. The Thai copy of the sheet is the one with a tab named เริ่มต้น. */
const TEXT = {
  en: {
    tab: 'Subscriptions', start: 'Start', menu: '▶ Subscription Checker', find: 'Find my subscriptions',
    head: ['Service', 'Still using it?', 'Why check it', 'Cost', 'Currency', 'Every', 'Cost per year', 'Last charged',
      'Next charge (estimate)', 'Status', 'How to cancel', 'Reminder', 'Receipt', 'Id'],
    answers: ['Yes', 'No', 'Not sure'],
    every: { week: 'week', month: 'month', year: 'year' },
    status: { active: 'Active', cancelled: 'Cancelled', ended: 'Probably ended', trial: 'Free trial' },
    via: ' (via {0})', payment: '{0} payment', cancel: 'How to cancel', remind: 'Add to my calendar', receipt: 'See receipt',
    title: 'Subscription Checker', perYear: 'You pay per year', save: 'You can save per year',
    hint: 'Only finds services that email you a receipt. Add others by hand below the list.',
    busyTitle: 'A scan is already running', busyBody: 'Please wait for it to finish. It takes a minute or two.',
    waitTitle: 'Please wait', waitBody: 'Reading your receipts. This takes a minute or two.',
    failTitle: 'The scan did not finish', gmailBusy: 'Gmail is busy right now. ',
    failBody: 'Please try again in a few minutes. Nothing in your Gmail was changed.\n\nDetails: ',
    done: 'Done',
    found: n => 'Found ' + n + ' subscription' + (n === 1 ? '' : 's') + '. Choose Yes or No in "Still using it?" to see what you can save.',
    none: 'No subscriptions found in your receipts. You can add them by hand in the list.',
    partial: '\n\nYou have a lot of billing emails, so some older ones were skipped.',
    why: { no: 'You said you do not use it: cancel', trial: 'Free trial: check when it starts charging',
      notice: 'Renewal notice received: it will charge soon', unclear: 'Could not tell which service this is: open the receipt to check',
      same: 'May be the same payment as {0}: open the receipt to check', often: 'Could not tell how often it charges',
      up: 'Price went up from {0} to {1}', change: 'Price change announced', failed: 'Last payment failed',
      soon: 'Charges again in about {0} days', twins: 'Same type as {0} ({1})' },
    groups: {},
    calTitle: 'Keep or cancel {0}?', calBody: 'It should charge again around {0}. Decide before then.',
    startHeads: ['Why you can trust it', 'Check it yourself', 'Good to know'],
    startLines: ['Find the subscriptions you forgot about', '',
      '1.  At the top of this page, click  ▶ Subscription Checker  >  Find my subscriptions.',
      '     The menu appears a few seconds after the page opens.',
      '2.  Google asks for permission. Choose your account.',
      '     If you see "Google hasn\'t verified this app", click Advanced, then "Go to Subscription Checker". Then click Allow.',
      '     You see this warning because this is your own private copy, not an app from a store.',
      '3.  If nothing happens after you allow it, click  Find my subscriptions  once more.',
      '4.  Your list opens. Choose Yes or No for each one, then use the "How to cancel" link.', '',
      'Why you can trust it',
      'It asks for two permissions only: read your Gmail, and edit this one sheet.',
      'It cannot send email. It cannot change or delete anything in Gmail. It cannot open your other files.',
      'It has no permission to contact any website or server, so your data has nowhere to go. The maker never sees it.',
      'It never cancels anything, and it never opens links from your emails.', '',
      'Check it yourself',
      'See every line of the code: click Extensions > Apps Script. You can paste it into any AI assistant and ask "is this safe?"',
      'See the permissions: in that same window, click Project Settings and tick "Show appsscript.json". The whole list is two lines.',
      'Remove its access whenever you like: myaccount.google.com/connections', '',
      'Good to know',
      'It only finds services that email you a receipt. Add the others by hand under the list.',
      'Costs and dates are estimates. Check the receipt before you decide.'],
  },
  th: {
    tab: 'ค่าสมาชิก', start: 'เริ่มต้น', menu: '▶ Subscription Checker', find: 'หาค่าสมาชิกของฉัน',
    head: ['บริการ', 'ยังใช้อยู่ไหม', 'ทำไมควรดู', 'ราคา', 'สกุลเงิน', 'รอบจ่าย', 'ราคาต่อปี', 'ตัดเงินล่าสุด',
      'ตัดเงินครั้งหน้า (ประมาณ)', 'สถานะ', 'วิธียกเลิก', 'เตือนความจำ', 'ใบเสร็จ', 'Id'],
    answers: ['ยังใช้', 'ไม่ใช้', 'ไม่แน่ใจ'],
    every: { week: 'รายสัปดาห์', month: 'รายเดือน', year: 'รายปี' },
    status: { active: 'ใช้งานอยู่', cancelled: 'ยกเลิกแล้ว', ended: 'น่าจะหยุดแล้ว', trial: 'ทดลองใช้ฟรี' },
    via: ' (ผ่าน {0})', payment: 'จ่ายผ่าน {0}', cancel: 'วิธียกเลิก', remind: 'เพิ่มในปฏิทิน', receipt: 'ดูใบเสร็จ',
    title: 'Subscription Checker', perYear: 'จ่ายรวมต่อปี', save: 'ประหยัดได้ต่อปี',
    hint: 'เจอเฉพาะบริการที่ส่งใบเสร็จเข้าอีเมล บริการอื่นพิมพ์เพิ่มเองใต้รายการได้',
    busyTitle: 'กำลังสแกนอยู่แล้ว', busyBody: 'รอให้เสร็จก่อน ใช้เวลา 1–2 นาที',
    waitTitle: 'รอสักครู่', waitBody: 'กำลังอ่านใบเสร็จ ใช้เวลา 1–2 นาที',
    failTitle: 'สแกนไม่สำเร็จ', gmailBusy: 'ตอนนี้ Gmail ไม่ว่าง ',
    failBody: 'ลองใหม่ในอีกไม่กี่นาที ไม่มีอะไรใน Gmail ของคุณถูกแก้ไข\n\nรายละเอียด: ',
    done: 'เสร็จแล้ว',
    found: n => 'เจอค่าสมาชิก ' + n + ' รายการ เลือก "ยังใช้" หรือ "ไม่ใช้" ในช่อง "ยังใช้อยู่ไหม" เพื่อดูว่าประหยัดได้เท่าไร',
    none: 'ไม่เจอค่าสมาชิกในใบเสร็จของคุณ พิมพ์เพิ่มเองในรายการได้',
    partial: '\n\nคุณมีอีเมลเรียกเก็บเงินเยอะ อีเมลเก่าบางฉบับจึงถูกข้ามไป',
    why: { no: 'คุณตอบว่าไม่ใช้แล้ว: ยกเลิกได้เลย', trial: 'ทดลองใช้ฟรี: เช็กว่าจะเริ่มเก็บเงินวันไหน',
      notice: 'มีอีเมลแจ้งต่ออายุ: ใกล้จะตัดเงิน', unclear: 'ไม่รู้ว่าเป็นบริการอะไร: เปิดใบเสร็จดู',
      same: 'อาจเป็นการจ่ายเดียวกับ {0}: เปิดใบเสร็จดู', often: 'ไม่รู้ว่าตัดเงินบ่อยแค่ไหน',
      up: 'ราคาขึ้นจาก {0} เป็น {1}', change: 'มีประกาศเปลี่ยนราคา', failed: 'การจ่ายครั้งล่าสุดไม่สำเร็จ',
      soon: 'จะตัดเงินอีกในราว {0} วัน', twins: 'ประเภทเดียวกับ {0} ({1})' },
    groups: { 'Video streaming': 'ดูหนังและซีรีส์', 'Music': 'ฟังเพลง', 'AI assistant': 'ผู้ช่วย AI', 'Cloud storage': 'พื้นที่เก็บไฟล์', 'Design': 'งานออกแบบ' },
    calTitle: 'จะใช้ {0} ต่อหรือยกเลิก?', calBody: 'น่าจะตัดเงินอีกครั้งราววันที่ {0} ตัดสินใจก่อนวันนั้น',
    startHeads: ['ทำไมไว้ใจได้', 'ตรวจเองได้', 'ควรรู้'],
    startLines: ['หาค่าสมาชิกที่ลืมยกเลิก', '',
      '1.  ที่แถบเมนูด้านบน กด  ▶ Subscription Checker  >  หาค่าสมาชิกของฉัน',
      '     เมนูจะขึ้นหลังเปิดหน้านี้ไม่กี่วินาที ใช้บนคอมพิวเตอร์ เมนูไม่ขึ้นในแอปมือถือ',
      '2.  Google จะขออนุญาต เลือกบัญชีของคุณ',
      '     ถ้าเจอ "Google ยังไม่ได้ยืนยันแอปนี้" กด ขั้นสูง (Advanced) แล้วกด "ไปที่ Subscription Checker" จากนั้นกด อนุญาต (Allow)',
      '     ที่มีคำเตือนนี้ เพราะไฟล์นี้เป็นสำเนาส่วนตัวของคุณ ไม่ใช่แอปจากสโตร์',
      '3.  ถ้าอนุญาตแล้วไม่มีอะไรเกิดขึ้น กด  หาค่าสมาชิกของฉัน  อีกครั้ง',
      '4.  รายการจะขึ้นมา เลือก ยังใช้ หรือ ไม่ใช้ ในแต่ละแถว แล้วกดลิงก์ "วิธียกเลิก"', '',
      'ทำไมไว้ใจได้',
      'ขอสิทธิ์แค่ 2 อย่าง: อ่าน Gmail ของคุณ และแก้ไฟล์นี้ไฟล์เดียว',
      'ส่งอีเมลไม่ได้ แก้หรือลบอะไรใน Gmail ไม่ได้ เปิดไฟล์อื่นของคุณไม่ได้',
      'ไม่มีสิทธิ์ติดต่อเว็บไซต์หรือเซิร์ฟเวอร์ใด ข้อมูลของคุณจึงไม่มีทางออกไปไหน คนทำไม่เห็นข้อมูลของคุณ',
      'ไม่ยกเลิกอะไรแทนคุณ และไม่เปิดลิงก์จากอีเมลของคุณ', '',
      'ตรวจเองได้',
      'ดูโค้ดทุกบรรทัด: กด ส่วนขยาย (Extensions) > Apps Script จะคัดลอกไปถาม AI ตัวไหนก็ได้ว่า "โค้ดนี้ปลอดภัยไหม"',
      'ดูรายการสิทธิ์: ในหน้าต่างเดียวกัน กด การตั้งค่าโปรเจ็กต์ (Project Settings) แล้วติ๊ก "Show appsscript.json" ทั้งรายการมี 2 บรรทัด',
      'ถอนสิทธิ์ได้ทุกเมื่อที่ myaccount.google.com/connections', '',
      'ควรรู้',
      'เจอเฉพาะบริการที่ส่งใบเสร็จเข้าอีเมล บริการอื่นพิมพ์เพิ่มเองใต้รายการได้',
      'ราคาและวันที่เป็นค่าประมาณ เปิดใบเสร็จดูก่อนตัดสินใจ'],
  },
};
function fill_(s, a, b) { return s.split('{0}').join(a).split('{1}').join(b); }
function isNo_(v) { return v === TEXT.en.answers[1] || v === TEXT.th.answers[1]; }
function isActive_(v) { return v === TEXT.en.status.active || v === TEXT.th.status.active; }

// Billing senders that charge on behalf of many services.
const RESELLERS = [
  { test: /apple\.com$/, name: 'Apple' },
  { test: /google\.com$/, name: 'Google Play' },
  { test: /paypal\.[a-z.]+$/, name: 'PayPal' },
  { test: /stripe\.com$/, name: 'Stripe' },
  { test: /paddle\.(com|net)$/, name: 'Paddle' },
];

const GROUPS = {
  'Video streaming': /netflix|disney|hbo|\bmax\b|prime video|youtube premium|viu|wetv|iqiyi|crunchyroll|apple tv/i,
  'Music': /spotify|apple music|youtube music|tidal|joox|deezer/i,
  'AI assistant': /chatgpt|openai|claude|anthropic|gemini|perplexity|copilot/i,
  'Cloud storage': /icloud|google one|dropbox|onedrive/i,
  'Design': /canva|adobe|figma/i,
};

// Fixed addresses only. Links found inside emails are never used, because they can be fake.
const CANCEL_PAGES = [
  [/netflix/i, 'https://www.netflix.com/cancelplan'],
  [/spotify/i, 'https://www.spotify.com/account/subscription/'],
  [/youtube/i, 'https://www.youtube.com/paid_memberships'],
  [/adobe/i, 'https://account.adobe.com/plans'],
  [/claude|anthropic/i, 'https://claude.ai/settings/billing'],
  [/microsoft|xbox/i, 'https://account.microsoft.com/services'],
  [/github/i, 'https://github.com/settings/billing'],
];

function cancelPage_(service, via) {
  if (via === 'Apple') return 'https://apps.apple.com/account/subscriptions';
  if (via === 'Google Play') return 'https://play.google.com/store/account/subscriptions';
  if (via === 'PayPal') return 'https://www.paypal.com/myaccount/autopay/';
  const hit = CANCEL_PAGES.find(p => p[0].test(service));
  return hit ? hit[1] : 'https://www.google.com/search?q=' + encodeURIComponent('how to cancel ' + service + ' subscription');
}

// "unsubscribe" is in the footer of almost every email, so it must not count.
const SUB_WORDS = /(?<!un)subscri|renew|membership|recurring|auto-?pay|billing period|per month|per year|\/\s?(month|mo|year|yr)\b|monthly plan|annual plan|yearly plan|สมาชิก|ต่ออายุ|รายเดือน|รายปี|\/\s?(เดือน|ปี)/i;

function kindOf_(subject, body) {
  const s = subject;
  if (/cancel+(ed|ation|led)|subscription (has )?ended|ยกเลิก.*(แล้ว|สำเร็จ)/i.test(s) && !/order|booking|flight/i.test(s)) return 'cancelled';
  if (/trial/i.test(s) && /end|expir|start|begin|soon|remind|over/i.test(s) && !/fund|bonus|coupon|voucher|reward|prize/i.test(s)) return 'trial';
  if (/ทดลองใช้/.test(s)) return 'trial';
  if (/price (change|increase|update)|new price|ปรับราคา/i.test(s)) return 'price';
  if (/(fail|declin|unsuccessful|problem|update your payment|could not|couldn.t|ไม่สำเร็จ)/i.test(s)) return 'failed';
  if (/refund|คืนเงิน/i.test(s)) return null;
  if (/(will|is about to|about to|upcoming|soon|remind).*(renew|charge|payment|bill)|renew(s|al)? (soon|reminder|notice|on)|กำลังจะต่ออายุ/i.test(s)) return 'upcoming';
  if (/receipt|invoice|payment|you paid|charged|renewed|billing statement|ใบเสร็จ|ใบกำกับ|ชำระเงิน|ต่ออายุ/i.test(s)) return 'charge';
  if (/your (subscription|membership|plan)|subscription confirm/i.test(s) && SUB_WORDS.test(body) && amountOf_(body)) return 'charge';
  return null;
}

const CUR = { '$': 'USD', 'US$': 'USD', '฿': 'THB', 'บาท': 'THB', '€': 'EUR', '£': 'GBP', '¥': 'JPY', '円': 'JPY' };
const NUM = '(\\d{1,3}(?:,\\d{3})+(?:\\.\\d{1,2})?|\\d+(?:\\.\\d{1,2})?)';
const SYM = '(US\\$|[$฿€£¥]|\\b(?:USD|THB|EUR|GBP|JPY|SGD|AUD|CAD)\\b)';

function amounts_(text) {
  const out = [];
  const re = new RegExp(SYM + '\\s?' + NUM + '|' + NUM + '\\s?(บาท|円|\\b(?:USD|THB|EUR|GBP|JPY|SGD|AUD|CAD)\\b)', 'g');
  let m;
  while ((m = re.exec(text))) {
    const cur = m[1] || m[4];
    out.push({ value: Number((m[2] || m[3]).replace(/,/g, '')), currency: CUR[cur] || cur, at: m.index });
  }
  return out;
}

function amountOf_(text) {
  const all = amounts_(text).filter(a => a.value > 0);
  if (!all.length) return null;
  const label = /(?:^|[^a-z-])(total|amount paid|amount charged|amount due|you paid|charged|ยอดรวม|รวมทั้งสิ้น|ยอดชำระ|จำนวนเงิน)/gi;
  let m, best = null;
  while ((m = label.exec(text))) {
    const next = all.find(a => a.at >= m.index && a.at - m.index < 60);
    if (next) best = next; // the last total on a receipt is the final one
  }
  return best || all[0];
}

function everyOf_(text) {
  if (/annual|yearly|per year|\/\s?(year|yr)\b|12[- ]months?|\b1[- ]year\b|รายปี|\/\s?ปี|ต่อปี/i.test(text)) return 'year';
  if (/monthly|per month|\/\s?(month|mo)\b|every month|\b1[- ]month\b|รายเดือน|\/\s?เดือน|ต่อเดือน/i.test(text)) return 'month';
  if (/weekly|per week|\/\s?week\b|รายสัปดาห์/i.test(text)) return 'week';
  return '';
}

function tidy_(name) {
  return String(name).replace(/["<>]/g, '').replace(/\s*\((monthly|yearly|annual|weekly|by [^)]*)\)/gi, '').replace(/\s+-\s+(monthly|yearly|annual)\s*$/i, '').replace(/[,.]?\s*\b(inc|llc|ltd|limited|pbc|gmbh|co|ab|pte)\b\.?/gi, '')
    .replace(/^(the )?(team|billing|receipts?|invoices?) (at|from) /i, '')
    .replace(/\s+(team|billing|receipts?|invoices?|payments?|support|no-?reply|accounts?|notifications?)$/i, '')
    .replace(/\s+/g, ' ').trim();
}

/** The product name on an app-store receipt: the line next to the price per month or the renewal date. */
function itemOf_(body) {
  const lines = body.split('\n').map(l => l.trim()).filter(Boolean);
  const ok = l => l.length >= 3 && l.length <= 60 && !/https?:|www\.|\.com\b|[?=@]/i.test(l) && !amounts_(l).length
    && !/^(monthly|yearly|annual|weekly|renews\b|receipt|invoice|total|subtotal|order|date|billed to|apple account|document|item|price|payment|tax|vat)\b/i.test(l);
  for (let i = 0; i < lines.length; i++) {
    const per = /^(.*?)\s*(?:US\$|[$฿€£¥])\s?[\d.,]+\s?\/\s?(?:month|year|mo|yr|เดือน|ปี)/i.exec(lines[i]);
    if (per && ok(per[1].trim())) return per[1].trim();
    if (per || /\bRenews\b/i.test(lines[i])) for (let j = i - 1; j >= Math.max(0, i - 3); j--) if (ok(lines[j])) return lines[j];
  }
  return '';
}

function serviceOf_(mail) {
  const m = /^(.*?)\s*<?([^<\s@]+@([^>\s]+))>?\s*$/.exec(mail.from) || [];
  const domain = (m[3] || '').toLowerCase();
  const display = tidy_(m[1] || '');
  const reseller = RESELLERS.find(r => r.test.test(domain));
  if (reseller) {
    const to = /(?:receipt|invoice|payment|payments|subscription)\b.*?\b(?:from|to|for)\s+(.+?)(?:\s*(?:#|\(|\[|-\s|receipt|is\b|has\b|was\b|will\b).*)?$/i.exec(mail.subject);
    const item = itemOf_(mail.body);
    if (/Apple|Google Play/.test(reseller.name)) {
      if (item) return { service: tidy_(item), via: reseller.name };
      return { service: reseller.name + ' purchase', via: reseller.name, unclear: true };
    }
    if (to) return { service: tidy_(to[1]), via: reseller.name };
    // Stripe puts the seller's name in the display name.
    if (display && !/paypal|stripe|paddle/i.test(display)) return { service: display, via: reseller.name };
    return { service: reseller.name + ' payment', via: reseller.name, unclear: true };
  }
  const parts = domain.split('.');
  const two = /^(co|com|ac|or|go|in)$/.test(parts[parts.length - 2] || '') && parts.length > 2;
  const root = parts[parts.length - (two ? 3 : 2)] || domain;
  const generic = !display || /@|^(no-?reply|info|billing|support|account|notification|hello|mail)/i.test(display);
  return { service: generic ? root.charAt(0).toUpperCase() + root.slice(1) : display, via: '', domain: root };
}

function keyOf_(name) { return String(name).toLowerCase().replace(/[^a-z0-9\u0E00-\u0E7F]+/g, ''); }

/**
 * Apple puts several purchases on one receipt, so the receipt total is not the price of a subscription.
 * This reads each subscription line with its own price, and skips one-off purchases.
 */
function appleItems_(body) {
  const lines = body.split('\n').map(l => l.trim()).filter(Boolean), out = [];
  const clean = x => (x || '').replace(/^[\s:]+/, '').trim();
  const label = /^(subscription|content provider|date of purchase|renewal price|details)\b/i;
  // "Your Subscription is Confirmed": a table of Subscription / Content Provider / Date of Purchase / Renewal Price.
  // The value is on the label's line or the next one, and a heading such as "Subscription Confirmed" comes first.
  const at = name => lines.findIndex(l => l.toLowerCase().indexOf(name) === 0);
  const value = i => i < 0 ? '' : clean(lines[i].replace(label, '')) || (label.test(lines[i + 1] || '') ? '' : clean(lines[i + 1]));
  const priceAt = at('renewal price'), price = priceAt < 0 ? null : amounts_(value(priceAt))[0];
  if (price) {
    let subAt = -1;
    for (let i = priceAt - 1; i >= 0 && subAt < 0; i--) if (/^subscription\b/i.test(lines[i])) subAt = i;
    const sub = tidy_(value(subAt)), by = tidy_(value(at('content provider'))).replace(/,?\s+(inc|llc|ltd|limited|pte|gmbh)\.?.*$/i, '');
    if (!sub || /^(is )?confirmed\b/i.test(sub)) return [];
    return [{ plan: sub, name: sub + (by && !/^apple$/i.test(by) ? ' (' + by + ')' : ''), amount: price.value, currency: price.currency,
      every: everyOf_(value(priceAt)), renews: null, note: true, trial: /free trial/i.test(body) }];
  }
  // "Your receipt from Apple": app name, plan name, "Renews <date>". The price sits beside the app name
  // in newer receipts and under the renewal date in older ones. Dates can be in the Buddhist era (BE 2570).
  const plain = l => !!l && l.length <= 70 && !amounts_(l).length && !/https?:|[?=@]|^(report a problem|in-app purchase|renews|total|subtotal)\b/i.test(l);
  lines.forEach((l, i) => {
    const m = /^Renews\s+(.+)$/i.exec(l);
    if (!m || !plain(lines[i - 1])) return;
    const head = lines[i - 2] || '', beside = amounts_(head)[0], app = beside ? head.slice(0, beside.at).trim() : head;
    const p = tidy_(lines[i - 1]), a = plain(app) ? tidy_(app) : '';
    const cost = beside && a ? beside : lines.slice(i + 1, i + 4).filter(x => !/^(total|subtotal)\b/i.test(x)).map(x => amounts_(x)[0]).filter(Boolean)[0];
    const inside = (x, y) => x.toLowerCase().indexOf(y.toLowerCase()) >= 0;
    const when = Date.parse(m[1].replace(/\bBE\s*(\d{4})/i, (_, y) => String(y - 543)));
    const vague = /^(annual|yearly|monthly|weekly|premium|pro|plus|basic|standard|individual|family)$/i.test(p); // a plan name that says nothing alone
    out.push({ plan: vague && a ? a : p, name: !a || inside(p, a) ? p : inside(a, p) ? a : vague ? a + ' (' + p + ')' : p + ' (' + a + ')', amount: cost ? cost.value : null,
      currency: cost ? cost.currency : '', every: everyOf_(lines[i - 1]), renews: isNaN(when) ? null : when });
  });
  return out;
}

/** One email becomes a list of findings: usually one, but an Apple receipt can hold several subscriptions. */
function readMail_(mail) {
  const kind = kindOf_(mail.subject, mail.body);
  if (!kind) return [];
  const text = mail.subject + '\n' + mail.body;
  const who = serviceOf_(mail);
  const base = { id: mail.id, date: mail.date, kind, via: who.via, full: !!mail.full, unclear: false, subWords: SUB_WORDS.test(text), loud: SUB_WORDS.test(mail.subject) };
  if (who.via === 'Apple') {
    if (!mail.full) return []; // the items are in the part of the email that was not read
    return appleItems_(mail.body).map(it => Object.assign({}, base, { kind: it.trial ? 'trial' : 'charge', note: !!it.note, service: it.name, key: keyOf_(it.plan),
      amount: it.amount, currency: it.currency, every: it.every, renews: it.renews, subWords: true }));
  }
  if (who.unclear && !mail.full) return [];
  const a = amountOf_(mail.body) || amountOf_(mail.subject);
  return [Object.assign(base, { service: who.service, unclear: !!who.unclear, key: keyOf_(who.domain || who.service),
    amount: a ? a.value : null, currency: a ? a.currency : '', every: everyOf_(text) })];
}

/** Senders that email almost daily and never mention a subscription (bank alerts, ride receipts). Leaving them out lets the scan reach further back. */
function noisySenders_(mails) {
  const by = {};
  mails.forEach(m => {
    const addr = ((/([^<\s@]+@[^>\s]+)>?\s*$/.exec(m.from) || [])[1] || '').toLowerCase();
    if (!/^[\w.+-]+@[\w.-]+$/.test(addr) || RESELLERS.some(r => r.test.test(addr.split('@')[1]))) return;
    const g = by[addr] = by[addr] || { n: 0, quiet: true, first: m.date, last: m.date };
    g.n++; g.first = Math.min(g.first, m.date); g.last = Math.max(g.last, m.date);
    if (SUB_WORDS.test(m.subject + ' ' + m.body) || /trial/i.test(m.subject)) g.quiet = false;
  });
  return Object.keys(by).filter(a => by[a].n >= 6 && by[a].quiet && (by[a].last - by[a].first) / DAY / (by[a].n - 1) < 6).slice(0, 15);
}

/**
 * Reading a whole email is slow, so every email is first read as a short preview.
 * This picks the few that are worth reading in full, most useful first:
 * the newest receipt of each service, then its oldest (to spot a price rise).
 */
function worthReading_(mails) {
  const by = {}, a = [], b = [], c = [], stores = {};
  mails.forEach(m => {
    const who = serviceOf_(m);
    if (who.unclear || /Apple|Google Play/.test(who.via)) { if (kindOf_(m.subject, m.body)) (stores[who.via] = stores[who.via] || []).push(m); return; }
    const e = readMail_(m)[0];
    if (e) (by[e.key] = by[e.key] || []).push({ m, e });
  });
  const newest = (x, y) => y.date - x.date;
  // App-store receipts name the product only inside, so the newest of each store are always opened.
  // On Google Play, those whose preview already says "subscription" go first.
  const first = (x, y) => SUB_WORDS.test(y.subject + ' ' + y.body) - SUB_WORDS.test(x.subject + ' ' + x.body) || newest(x, y);
  // Apple's receipts all look alike from outside, so there the newest simply go first.
  Object.keys(stores).forEach(v => stores[v].sort(v === 'Apple' ? newest : first).forEach((m, i) => (i < (v === 'Apple' ? 16 : 8) ? a : c).push(m)));
  Object.keys(by).forEach(k => {
    const g = by[k].sort((x, y) => y.e.date - x.e.date);
    const charges = g.filter(x => x.e.kind === 'charge');
    const note = g.find(x => /trial|upcoming/.test(x.e.kind));
    if (!(charges.length >= 2 || note || g.some(x => x.e.subWords))) { if (charges[0]) c.push(charges[0].m); return; }
    if (charges[0]) a.push(charges[0].m);
    if (charges.length > 1) b.push(charges[charges.length - 1].m);
    if (note) b.push(note.m);
  });
  return a.sort(newest).concat(b.sort(newest), c.sort(newest));
}

function addPeriod_(ms, every, n) {
  const d = new Date(ms);
  if (every === 'week') return ms + 7 * DAY * n;
  const day = d.getDate();
  d.setDate(1);
  if (every === 'year') d.setFullYear(d.getFullYear() + n); else d.setMonth(d.getMonth() + n);
  d.setDate(Math.min(day, new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate()));
  return d.getTime();
}

function rhythm_(charges) {
  const gaps = [];
  for (let i = 1; i < charges.length; i++) gaps.push((charges[i].date - charges[i - 1].date) / DAY);
  if (!gaps.length) return '';
  gaps.sort((a, b) => a - b);
  const mid = gaps[Math.floor(gaps.length / 2)];
  if (mid >= 6 && mid <= 8) return 'week';
  if (mid >= 26 && mid <= 35) return 'month';
  if (mid >= 350 && mid <= 380) return 'year';
  return '';
}

/** Turns all billing emails into one row per subscription. */
function findSubscriptions_(mails, now) {
  const by = {};
  mails.forEach(m => readMail_(m).forEach(e => { (by[e.key] = by[e.key] || []).push(e); }));
  const out = [];
  Object.keys(by).forEach(key => {
    const all = by[key].sort((a, b) => a.date - b.date);
    // One payment often sends two emails (receipt and invoice): count it once, keeping the better-read one.
    const charges = [];
    all.filter(e => e.kind === 'charge').forEach(e => {
      const p = charges[charges.length - 1];
      const twin = p && e.date - p.date < 3 * DAY && (!p.amount || !e.amount || p.amount === e.amount);
      if (!twin) charges.push(e);
      else if ((e.full && !p.full) || (e.amount && !p.amount)) charges[charges.length - 1] = Object.assign({}, e, { date: p.date });
    });
    const lastC = charges[charges.length - 1];
    const priced = charges.filter(c => c.amount), exact = priced.filter(c => c.full);
    const paid = (exact.length ? exact : priced).slice(-1)[0];
    const newest = kind => all.filter(e => e.kind === kind).pop();
    const trial = newest('trial'), notice = newest('upcoming'), cancelled = newest('cancelled'), price = newest('price'), failed = newest('failed');
    const beat = rhythm_(charges);
    const sums = priced.map(c => c.amount);
    const steady = beat && charges.length >= 2 && (sums.length < 2 || Math.min(...sums) / Math.max(...sums) >= 0.4);
    let every = beat || all.map(e => e.every).filter(Boolean).pop() || '';
    if (!every && lastC && lastC.renews) { // the receipt states the renewal date
      const gap = (lastC.renews - lastC.date) / DAY;
      every = gap > 300 ? 'year' : gap > 20 && gap < 40 ? 'month' : gap > 5 && gap < 9 ? 'week' : '';
    }
    const said = all.some(e => e.subWords), loud = all.some(e => e.loud);
    // A trial or renewal notice counts only while no charge has followed it.
    const pending = [trial, notice].filter(e => e && (!lastC || e.date > lastC.date) && (e.amount || e.subWords)).pop();
    // Keep it only with real evidence: a steady rhythm, or a receipt that says it is a subscription.
    if (!(steady || (lastC && said && (every || loud)) || pending)) return;
    if (all[0].unclear && !steady) return;

    const lastDate = lastC ? lastC.date : pending.date;
    const next = lastC && lastC.renews > lastC.date ? lastC.renews : lastC && every ? addPeriod_(lastC.date, every, 1) : null;
    if (!lastC && now - pending.date > 45 * DAY) return; // an old notice that never turned into a charge
    let state = 'active';
    if (cancelled && cancelled.date >= lastDate - DAY) state = 'cancelled';
    else if (next && now - next > (every === 'year' ? 45 : 15) * DAY) state = 'ended';
    else if (!every && now - lastDate > 60 * DAY) state = 'ended';

    // Only compare amounts read from the full receipt, so a subtotal is never mistaken for a lower price.
    const prev = paid && paid.full ? exact.slice(0, -1).filter(c => c.currency === paid.currency && c.amount < paid.amount * 0.98).pop() : null;
    const src = lastC || pending, named = paid || src;
    out.push({
      key, service: named.service, via: named.via, state,
      amount: paid ? paid.amount : (pending && pending.amount) || null, currency: (paid || pending || {}).currency || '',
      every, last: lastC ? lastC.date : null, next, charges: charges.length, mailId: src.id,
      unclear: !!all[0].unclear, onlyNote: all.every(e => e.note),
      trial: !!(trial && !lastC), notice: !!(notice && pending === notice), was: prev && beat ? prev.amount : null,
      priceNotice: !!(price && price.date >= lastDate), failed: !!(failed && failed.date > lastDate),
      group: Object.keys(GROUPS).find(g => GROUPS[g].test(named.service)) || '',
      cancel: cancelPage_(named.service, named.via),
    });
  });
  // The same payment can arrive from two senders (the service and its payment company).
  out.forEach(s => {
    if (s.state !== 'active' || !s.amount || !s.last) return;
    const twin = out.find(o => o !== s && !o.sameAs && o.state === 'active' && o.amount === s.amount && o.currency === s.currency
      && o.last && Math.abs(o.last - s.last) < 2 * DAY
      && (s.onlyNote !== o.onlyNote ? s.onlyNote : o.charges > s.charges || (o.charges === s.charges && o.key < s.key)));
    if (!twin) return;
    s.sameAs = twin.service;
    s.drop = s.via === 'Apple' && twin.via === 'Apple'; // Apple's confirmation email and its receipt: surely one payment
  });
  return out.filter(s => !s.drop);
}

function ymd_(ms) {
  const d = new Date(ms), two = n => String(n).padStart(2, '0');
  return d.getFullYear() + two(d.getMonth() + 1) + two(d.getDate());
}

/** A ready-made Google Calendar event three days before the next charge. The user saves it; no permission needed. */
function remindLink_(sub, now, T) {
  T = T || TEXT.en;
  const y = ymd_(sub.next || now);
  if (sub.state !== 'active' || !sub.next || sub.next < now) return '';
  const when = Math.max(sub.next - 3 * DAY, now);
  return 'https://calendar.google.com/calendar/render?action=TEMPLATE&text=' + encodeURIComponent(fill_(T.calTitle, sub.service))
    + '&dates=' + ymd_(when) + '/' + ymd_(when + DAY)
    + '&details=' + encodeURIComponent(fill_(T.calBody, T === TEXT.en ? new Date(sub.next).toDateString() : y.slice(6, 8) + '/' + y.slice(4, 6) + '/' + y.slice(0, 4)));
}

function perYear_(amount, every) {
  return !amount || !every ? null : Math.round(amount * { week: 52, month: 12, year: 1 }[every] * 100) / 100;
}

/** Reasons to look at a subscription, most urgent first. */
function reasons_(sub, all, using, now, T) {
  if (sub.state !== 'active') return [];
  const r = [], W = (T = T || TEXT.en).why;
  const days = sub.next ? Math.ceil((sub.next - now) / DAY) : null;
  if (isNo_(using)) r.push(W.no);
  if (sub.trial) r.push(W.trial);
  if (sub.notice) r.push(W.notice);
  if (sub.unclear) r.push(W.unclear);
  if (sub.sameAs) r.push(fill_(W.same, sub.sameAs));
  else if (!sub.every && !sub.trial) r.push(W.often);
  if (sub.was) r.push(fill_(W.up, sub.was, sub.amount));
  if (sub.priceNotice) r.push(W.change);
  if (sub.failed) r.push(W.failed);
  if (days !== null && days >= 0 && days <= (sub.every === 'year' ? 30 : 7)) r.push(fill_(W.soon, days));
  const twins = sub.group ? all.filter(o => o !== sub && o.state === 'active' && o.group === sub.group) : [];
  if (twins.length) r.push(fill_(W.twins, twins.map(t => t.service).join(', '), T.groups[sub.group] || sub.group.toLowerCase()));
  return r;
}
