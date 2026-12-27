/**
 * Detection rules. Plain functions with no Google calls, so they can be tested anywhere.
 * An email becomes { service, kind, amount, currency, every, date, id }.
 */
const DAY = 86400000;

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
function remindLink_(sub, now) {
  if (sub.state !== 'active' || !sub.next || sub.next < now) return '';
  const when = Math.max(sub.next - 3 * DAY, now);
  return 'https://calendar.google.com/calendar/render?action=TEMPLATE&text=' + encodeURIComponent('Keep or cancel ' + sub.service + '?')
    + '&dates=' + ymd_(when) + '/' + ymd_(when + DAY)
    + '&details=' + encodeURIComponent('It should charge again around ' + new Date(sub.next).toDateString() + '. Decide before then.');
}

function perYear_(amount, every) {
  return !amount || !every ? null : Math.round(amount * { week: 52, month: 12, year: 1 }[every] * 100) / 100;
}

/** Reasons to look at a subscription, most urgent first. */
function reasons_(sub, all, using, now) {
  if (sub.state !== 'active') return [];
  const r = [];
  const days = sub.next ? Math.ceil((sub.next - now) / DAY) : null;
  if (using === 'No') r.push('You said you do not use it: cancel');
  if (sub.trial) r.push('Free trial: check when it starts charging');
  if (sub.notice) r.push('Renewal notice received: it will charge soon');
  if (sub.unclear) r.push('Could not tell which service this is: open the receipt to check');
  if (sub.sameAs) r.push('May be the same payment as ' + sub.sameAs + ': open the receipt to check');
  else if (!sub.every && !sub.trial) r.push('Could not tell how often it charges');
  if (sub.was) r.push('Price went up from ' + sub.was + ' to ' + sub.amount);
  if (sub.priceNotice) r.push('Price change announced');
  if (sub.failed) r.push('Last payment failed');
  if (days !== null && days >= 0 && days <= (sub.every === 'year' ? 30 : 7)) r.push('Charges again in about ' + days + ' days');
  const twins = sub.group ? all.filter(o => o !== sub && o.state === 'active' && o.group === sub.group) : [];
  if (twins.length) r.push('Same type as ' + twins.map(t => t.service).join(', ') + ' (' + sub.group.toLowerCase() + ')');
  return r;
}
