/**
 * Subscription Checker: finds subscriptions in your Gmail receipts.
 * Runs inside your own Google account. It has two permissions only:
 *   1. read Gmail (it cannot send, change or delete email)
 *   2. edit this one spreadsheet
 * It has no permission to contact any website or server, so nothing can leave your account.
 */
const TAB = 'Subscriptions';
const HEAD = ['Service', 'Still using it?', 'Why check it', 'Cost', 'Currency', 'Every', 'Cost per year', 'Last charged',
  'Next charge (estimate)', 'Status', 'How to cancel', 'Reminder', 'Receipt', 'Id'];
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
  SpreadsheetApp.getUi().createMenu('▶ Subscription Checker')
    .addItem('Find my subscriptions', 'scan')
    .addToUi();
}

/** The one button. It scans and shows the list. */
function scan() {
  const ui = SpreadsheetApp.getUi(), ss = SpreadsheetApp.getActive();
  // One scan at a time: two at once would write over each other.
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(1000)) {
    ui.alert('A scan is already running', 'Please wait for it to finish. It takes a minute or two.', ui.ButtonSet.OK);
    return;
  }
  ss.toast('Reading your receipts. This takes a minute or two.', 'Please wait', -1);
  let r;
  try { r = runScan_(); SpreadsheetApp.flush(); } catch (err) {
    lock.releaseLock();
    ss.toast('', '', 1);
    ui.alert('The scan did not finish', (BUSY.test(err.message) ? 'Gmail is busy right now. ' : '') + 'Please try again in a few minutes. Nothing in your Gmail was changed.\n\nDetails: ' + String(err.message).slice(0, 200), ui.ButtonSet.OK);
    return;
  }
  lock.releaseLock();
  ss.toast('', '', 1);
  ss.setActiveSheet(ss.getSheetByName(TAB));
  const found = r.found ? 'Found ' + r.found + ' subscription' + (r.found === 1 ? '' : 's') + '. Choose Yes or No in "Still using it?" to see what you can save.'
    : 'No subscriptions found in your receipts. You can add them by hand in the list.';
  const note = r.partial ? '\n\nYou have a lot of billing emails, so some older ones were skipped.' : '';
  ui.alert('Done', found + note, ui.ButtonSet.OK);
}

function runScan_() {
  const got = fetchMails_();
  const subs = findSubscriptions_(got.mails, Date.now());
  writeSheet_(subs, Date.now());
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

function writeSheet_(subs, now) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(TAB) || ss.insertSheet(TAB, 0);
  const kept = {}, manual = [];
  if (sh.getLastRow() > TOP) {
    sh.getRange(TOP + 1, 1, sh.getLastRow() - TOP, HEAD.length).getValues().forEach(r => {
      if (r[13]) kept[r[13]] = r[1]; else if (r[0]) manual.push(r); // rows without an Id were typed by the user
    });
  }
  const rank = { active: 0, cancelled: 1, ended: 2 };
  const rows = subs.map(s => ({ s, why: reasons_(s, subs, kept[s.key], now) }))
    .sort((a, b) => rank[a.s.state] - rank[b.s.state] || b.why.length - a.why.length || (perYear_(b.s.amount, b.s.every) || 0) - (perYear_(a.s.amount, a.s.every) || 0))
    .map(({ s, why }) => [safe_(s.service + (s.via && !s.service.startsWith(s.via) ? ' (via ' + s.via + ')' : '')), kept[s.key] || '', why.join('; '),
      s.amount || '', s.currency, s.every, s.sameAs ? '' : perYear_(s.amount, s.every) || '', s.last ? new Date(s.last) : '', s.next && s.state === 'active' ? new Date(s.next) : '',
      s.trial && s.state === 'active' ? 'Free trial' : { active: 'Active', cancelled: 'Cancelled', ended: 'Probably ended' }[s.state], '=HYPERLINK("' + s.cancel + '","How to cancel")', link_(remindLink_(s, now), 'Add to my calendar'), '=HYPERLINK("https://mail.google.com/mail/u/0/#all/' + s.mailId + '","See receipt")', s.key])
    .concat(manual);

  sh.clearContents();
  if (sh.getMaxRows() > TOP) sh.getRange(TOP + 1, 1, sh.getMaxRows() - TOP, HEAD.length).setBackground(null);
  sh.getRange(TOP, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff');
  if (rows.length) {
    sh.getRange(TOP + 1, 1, rows.length, HEAD.length).setValues(rows);
    rows.forEach((r, i) => { if (r[2]) sh.getRange(TOP + 1 + i, 1, 1, 3).setBackground('#fff3cd'); });
    sh.getRange(TOP + 1, 8, rows.length, 2).setNumberFormat('yyyy-mm-dd');
    sh.getRange(TOP + 1, 4, rows.length, 1).setNumberFormat('#,##0.00');
    sh.getRange(TOP + 1, 7, rows.length, 1).setNumberFormat('#,##0.00');
  }
  sh.getRange(TOP + 1, 2, Math.max(rows.length, 1) + 50, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['Yes', 'No', 'Not sure'], true).build());
  sh.setFrozenRows(TOP);
  sh.hideColumns(14);
  [210, 120, 330].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.getRange(TOP + 1, 1, Math.max(rows.length, 1), 3).setWrap(true).setVerticalAlignment('top');
  writeSummary_(sh, rows);
}

/** Totals stay separate for each currency; no exchange rates are guessed. */
function totals_(rows) {
  const all = {}, save = {};
  rows.forEach(r => {
    if (!r[6] || (r[9] && r[9] !== 'Active')) return;
    all[r[4]] = (all[r[4]] || 0) + Number(r[6]);
    if (r[1] === 'No') save[r[4]] = (save[r[4]] || 0) + Number(r[6]);
  });
  const show = o => Object.keys(o).sort().map(c => c + ' ' + o[c].toLocaleString('en-US', { maximumFractionDigits: 0 })).join(' + ') || '0';
  return { all: show(all), save: show(save) };
}

function writeSummary_(sh, rows) {
  const n = sh.getLastRow() - TOP;
  const t = totals_(rows || (n > 0 ? sh.getRange(TOP + 1, 1, n, HEAD.length).getValues() : []));
  sh.getRange(1, 1, 4, 2).setValues([['Subscription Checker', ''], ['You pay per year', t.all], ['You can save per year', t.save],
    ['Only finds services that email you a receipt. Add others by hand below the list.', '']]);
  sh.getRange(1, 1).setFontSize(16).setFontWeight('bold');
  sh.getRange(2, 1, 2, 2).setFontWeight('bold');
}

/** Updates the savings as soon as "Still using it?" changes. */
function onEdit(e) {
  const sh = e.range.getSheet();
  if (sh.getName() === TAB && e.range.getRow() > TOP) writeSummary_(sh);
}

/** For the maker only: builds the Start tab once, before the sheet is shared as a copy link. */
function prepareTemplate() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName('Start') || ss.insertSheet('Start', 0);
  const heads = ['Why you can trust it', 'Check it yourself', 'Good to know'];
  const lines = ['Find the subscriptions you forgot about', '',
    '1.  At the top of this page, click  ▶ Subscription Checker  >  Find my subscriptions.',
    '     The menu appears a few seconds after the page opens.',
    '2.  Google asks for permission. Choose your account.',
    '     If you see "Google hasn\'t verified this app", click Advanced, then "Go to Subscription Checker". Then click Allow.',
    '     You see this warning because this is your own private copy, not an app from a store.',
    '3.  If nothing happens after you allow it, click  Find my subscriptions  once more.',
    '4.  Your list opens. Choose Yes or No for each one, then use the "How to cancel" link.', '',
    heads[0],
    'It asks for two permissions only: read your Gmail, and edit this one sheet.',
    'It cannot send email. It cannot change or delete anything in Gmail. It cannot open your other files.',
    'It has no permission to contact any website or server, so your data has nowhere to go. The maker never sees it.',
    'It never cancels anything, and it never opens links from your emails.', '',
    heads[1],
    'See every line of the code: click Extensions > Apps Script. You can paste it into any AI assistant and ask "is this safe?"',
    'See the permissions: in that same window, click Project Settings and tick "Show appsscript.json". The whole list is two lines.',
    'Remove its access whenever you like: myaccount.google.com/connections', '',
    heads[2],
    'It only finds services that email you a receipt. Add the others by hand under the list.',
    'Costs and dates are estimates. Check the receipt before you decide.'];
  sh.clear();
  sh.getRange(1, 1, lines.length, 1).setValues(lines.map(l => [l])).setFontSize(12).setWrap(true);
  sh.setColumnWidth(1, 760);
  sh.setHiddenGridlines(true);
  sh.getRange(1, 1).setFontSize(20).setFontWeight('bold');
  lines.forEach((l, i) => { if (heads.indexOf(l) >= 0) sh.getRange(i + 1, 1).setFontSize(14).setFontWeight('bold'); });
}
