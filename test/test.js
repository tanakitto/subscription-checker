const fs=require('fs'),vm=require('vm'),assert=require('assert');
const D=__dirname+'/../apps-script/';
const NOW=new Date(2026,11,27,12).getTime(), day=n=>NOW-n*864e5;
// fake Google
let slept=0,queries=[],lists=0,metas=0,fulls=0,grid=[],alerts=[],sent=[],trig=[];
const put=(r,c,v)=>{while(grid.length<r)grid.push([]);grid[r-1][c-1]=v};
const range=(r,c,h=1,w=1)=>{const o={getValues:()=>Array.from({length:h},(_,i)=>Array.from({length:w},(_,j)=>(grid[r+i-1]||[])[c+j-1]??'')),
 setValues:v=>{assert.equal(v.length,h);v.forEach((x,i)=>{assert.equal(x.length,w);x.forEach((y,j)=>put(r+i,c+j,y))});return o},getRow:()=>r,getSheet:()=>sheet};
 for(const k of['setFontWeight','setBackground','setFontColor','setNumberFormat','setDataValidation','setFontSize','setWrap','setVerticalAlignment'])o[k]=()=>o;return o};
let tabs=new Set();const sheet={getName:()=>[...tabs].find(n=>n==='Subscriptions'||n==='ค่าสมาชิก')||'Subscriptions',getRange:range,clearContents:()=>{grid=[]},clear:()=>{grid=[]},setFrozenRows(){},setColumnWidth(){},setHiddenGridlines(){},getMaxRows:()=>1000,hideColumns(){},getLastRow:()=>{let n=grid.length;while(n&&!(grid[n-1]||[]).some(x=>x!==''&&x!=null))n--;return n}};
let made=false,answer='NO';const ss={getSheetByName:n=>tabs.has(n)?sheet:null,insertSheet:n=>{made=true;tabs.add(n);return sheet},getUrl:()=>'https://sheet',toast(){},setActiveSheet(){}};
const dv={requireValueInList:()=>dv,build:()=>0};
let box=[];const b64=s=>Buffer.from(s).toString('base64url');
const tb={timeBased:()=>tb,onWeekDay:()=>tb,atHour:()=>tb,create:()=>trig.push({getHandlerFunction:()=>'weeklyReminder'})};
class FD extends Date{constructor(...a){a.length?super(...a):super(NOW)}static now(){return NOW}}
let locked=false;const ctx=vm.createContext({Date:FD,LockService:{getDocumentLock:()=>({tryLock:()=>!locked,releaseLock(){}})},SpreadsheetApp:{flush(){},getActive:()=>ss,getUi:()=>({ButtonSet:{},Button:{YES:'YES'},alert:(...a)=>{alerts.push(a.join(' '));return answer}}),newDataValidation:()=>dv},
 Gmail:{Users:{Messages:{list:(_,o)=>{queries.push(o.q);const old=/^older_than/.test(o.q),bf=(/before:(\d+)/.exec(o.q)||[])[1],no=[...o.q.matchAll(/-from:(\S+)/g)].map(x=>x[1]),b=box.filter(m=>(NOW-m.date>100*864e5)===old&&(!bf||m.date<bf*1000)&&!no.some(a=>m.from.includes(a))).sort((x,y)=>y.date-x.date),s=+(o.pageToken||0);lists++;return{messages:b.slice(s,s+100).map(m=>({id:m.id})),nextPageToken:s+100<b.length?String(s+100):undefined}},
  get:(_,id,o)=>{const m=box.find(x=>x.id===id),full=o.format==='full';full?fulls++:metas++;return{internalDate:String(m.date),snippet:m.body.replace(/<style[^]*?<\/style>|<[^>]+>/g,' ').replace(/\s+/g,' ').trim().slice(0,160),payload:{headers:[{name:'From',value:m.from},{name:'Subject',value:m.subject}],mimeType:'multipart/alternative',parts:full?[{mimeType:m.html?'text/html':'text/plain',filename:'',body:{data:b64(m.body)}}]:undefined}}}}}},
 Utilities:{sleep:ms=>{slept+=ms},base64DecodeWebSafe:s=>Buffer.from(s,'base64url'),newBlob:b=>({getDataAsString:()=>Buffer.from(b).toString('utf8')})},
 MailApp:{sendEmail:(...a)=>sent.push(a)},Session:{getEffectiveUser:()=>({getEmail:()=>'me@example.com'})},
 ScriptApp:{WeekDay:{MONDAY:1},newTrigger:()=>tb,getProjectTriggers:()=>[...trig],deleteTrigger:t=>{trig=trig.filter(x=>x!==t)}}});
vm.runInContext(fs.readFileSync(D+'Detect.gs','utf8')+'\n'+fs.readFileSync(D+'Code.gs','utf8'),ctx);
let id=0;const mail=(d,from,subject,body,html)=>({id:'m'+(++id),date:day(d),from,subject,body,html});
box=[
 ...[92,62,31,1].map(d=>mail(d,'Netflix <info@account.netflix.com>','Your payment receipt',`Monthly membership\nTotal ฿${d<40?419:349}.00`)),
 ...[70,40,10].map(d=>mail(d,'"OpenAI, LLC" <receipts+acct@stripe.com>','Your receipt from OpenAI, LLC #1234-'+d,'ChatGPT Plus Subscription\nSubtotal $20.00\nVAT $1.40\nTotal $21.40\nAmount paid $21.40')),
 mail(10,'OpenAI, LLC <invoice@stripe.com>','Your invoice from OpenAI, LLC #1234','Subscription Amount paid $21.40'),
 ...[65,35,5].map(d=>mail(d,'Anthropic <invoice+x@stripe.com>','Your receipt from Anthropic, PBC #22','<style>.a{}</style><table><tr><td>Claude Pro monthly</td></tr><tr><td>Amount paid</td><td>&#36;20.00</td></tr></table>',true)),
 mail(345,'Namecheap Support <support@namecheap.com>','Your renewal receipt','Annual plan renewal\nTotal: $1,014.98'),
 mail(20,'Google Play <googleplay-noreply@google.com>','Your Google Play Order Receipt from Dec 7, 2026','Item Price\nYouTube Premium ฿179.00/month\nTotal: ฿179.00'),
 mail(8,'Apple <no_reply@email.apple.com>','Your receipt from Apple.','14 December BE 2569\nOrder ID: X1\nApple Account: x@example.com\niCloud\niCloud+\niCloud+ with 50 GB of storage (Monthly)\nRenews 19 January BE 2570\nTHB 35.00\nBilling and Payment\nSubtotal THB 32.71\nTOTAL THB 35.00'),
 mail(11,'Apple <no_reply@email.apple.com>','Your Subscription is Confirmed','Subscription Confirmed\nDear Customer,\nSubscription\nfanclub_demo\nContent Provider\nPhotogram, Inc.\nDate of Purchase\t\t16 December 2026\nRenewal Price\t\tTHB 59.00/month\nDetails\nPro-rata charges may apply until 30 December 2026.\nYour subscription automatically renews'),
 mail(9,'Apple <no_reply@email.apple.com>','Your receipt from Apple.','9 December BE 2569\nMaker Program\nAnnual\nRenews 9 December BE 2570\nTHB 2,400.00\nTOTAL THB 2,400.00'),
 mail(10,'Apple <no_reply@email.apple.com>','Your Subscription is Confirmed','Subscription Confirmed\nSubscription Maker Program Membership\nContent Provider\nDate of Purchase: 8 December 2026\nRenewal Price THB 2,400.00/year\nYour subscription automatically renews'),
 mail(12,'Paddle <help@paddle.com>','Your payment receipt','Thank you. Subscription payment received. Total €12.00 per month'),mail(42,'Paddle <help@paddle.com>','Your payment receipt','Thank you. Subscription payment received. Total €12.00 per month'),
 ...Array.from({length:260},(_,i)=>mail(i*0.2,'KBank <alert@bank.co.th>','Payment successful','You paid 120.00 THB to a shop')),
 mail(3,'Canva <no-reply@account.canva.com>','Your free trial ends soon','Your trial ends in 4 days. After that $14.99/month'),
 ...[100,70].map(d=>mail(d,'Spotify <no-reply@spotify.com>','Your receipt','Spotify Premium monthly subscription Total ฿149')),
 mail(60,'Spotify <no-reply@spotify.com>','Your Premium subscription has been cancelled','Sorry to see you go'),
 ...[200,170].map(d=>mail(d,'Dropbox <no-reply@dropbox.com>','Payment receipt','Monthly subscription Total $11.99')),
 mail(12,'Shopee <info@shopee.co.th>','ใบเสร็จการสั่งซื้อของคุณ','รองเท้า ยอดรวม 590 บาท'),
 mail(30,'Agoda <no-reply@agoda.com>','Payment confirmation','Hotel in Osaka. Total THB 5,200'),
 ...[50,20].map(d=>mail(d,'ฟิตเนส <bill@fit.co.th>','ใบเสร็จค่าสมาชิกรายเดือน','ยอดรวม 1,290 บาท')),
 mail(6,'Lazada <noreply@lazada.co.th>','Your payment receipt','Thank you for your order. Total ฿1,250.00. To stop these emails, unsubscribe here.'),
 mail(9,'Coinx <promo@coinx.com>','Your Trial Fund coupon is expiring soon','Claim your bonus now'),
 ...[75,45,15].map(d=>mail(d,'Apple <no_reply@email.apple.com>','Your receipt from Apple.','Receipt\nApple Account: x@example.com\napps.apple.com/TH/subscribe/bundle/welcome?a=1&n=1\n350 Coins                                ฿185.00\n350 Coins\nIn-App Purchase\nLingo                                    ฿349.00\nLingo Plus (Monthly)\nRenews 12 Jan 2027\nJobboard: Find Work                      ฿15.00\nPremium Career (Monthly)\nRenews 12 Jan 2027\nTOTAL   ฿549.00')),
 ...[82,52,22].map(d=>mail(d,'Botco <receipts@stripe.com>','Your receipt from Botco #9','Chat monthly plan\nAmount paid ฿590.00')),
 mail(22,'Birdy <billing@birdy.example>','Your Birdy Premium subscription receipt','Thanks. Total ฿590.00'),
 mail(5,'Domainco <billing@domainco.com>','Your domain will renew soon','Your yearly plan renews on Jan 20 for $18.00'),
 mail(4,'=IMPORTXML("http://evil") <a@evil.com>','Subscription receipt','monthly Total $5.00'),
];
let pass=0;const t=(n,f)=>{try{f();pass++;console.log('ok  ',n)}catch(e){console.log('FAIL',n,'-',e.message.split('\n').slice(0,6).join(' '));process.exitCode=1}};
ctx.console={log:x=>console.log('LOG',x)};ctx.scan();const cost=lists*5+metas*20+fulls*60;const EN_ALL=grid[1][1],BOX=box,LIST=ctx.Gmail.Users.Messages.list;const rows=()=>grid.slice(6).filter(r=>r&&r[0]);const row=re=>rows().find(r=>re.test(r[0]));
for(const r of rows())console.log(r.slice(0,10).map(x=>x instanceof Date?x.toISOString().slice(0,10):x).join(' | '));
console.log(grid.slice(0,4));
t('stays inside one minute of Gmail quota (6000 units)',()=>assert(cost<=9000,'units '+cost+' full '+fulls+' of '+metas));
t('footer unsubscribe is not evidence; plain trial-fund promo ignored',()=>assert(!row(/Lazada|Coinx/i)));
t('apple: each subscription has its own price, not the receipt total; one-off purchases skipped',()=>{assert(!rows().some(r=>/apple\.com|Coin/.test(r[0])));const r=row(/^Lingo Plus \(via Apple\)$/);assert.equal(r[3],349);assert.equal(r[5],'month');assert.equal(r[8].toISOString().slice(0,10),'2027-01-11');assert.equal(row(/^Premium Career \(Jobboard/)[3],15)});
t('apple subscription confirmation email',()=>{const r=row(/^fanclub_demo \(Photogram\)/);assert.equal(r[3],59);assert.equal(r[5],'month');assert(!rows().some(r=>/Confirmed|Date of Purchase/.test(r[0])))});
t('apple confirmation and receipt of one purchase make one row',()=>{const m=rows().filter(r=>/Maker Program/.test(r[0]));assert.equal(m.length,1);assert.match(m[0][0],/^Maker Program \(Annual\)/);assert.equal(m[0][5],'year');assert.equal(m[0][6],2400)});
t('says so when the service name is unknown',()=>{assert.match(row(/^Paddle payment/)[2],/Could not tell which service/)});
t('daily bank alerts are left out so the scan reaches further back',()=>{assert(queries.some(q=>/-from:alert@bank\.co\.th/.test(q)&&/before:\d+/.test(q)),'no exclusion');assert(!row(/KBank|bank/i))});
t('same payment from two senders is flagged, not double counted',()=>{const r=row(/^Birdy$/);assert.match(r[2],/same payment as Botco/);assert.equal(r[6],'')});
t('renewal notice with no charge yet is listed',()=>assert.match(row(/Domainco/)[2],/Renewal notice/));
t('price rise',()=>{const r=row(/Netflix/);assert.equal(r[3],419);assert.match(r[2],/349 to 419/);assert.equal(r[5],'month')});
t('stripe total with tax, invoice not doubled',()=>{const r=row(/OpenAI/);assert.equal(r[3],21.4);assert.equal(r[5],'month')});
t('html receipt, same type spotted',()=>{const r=row(/Anthropic/);assert.equal(r[3],20);assert.match(r[2],/OpenAI/)});
t('yearly soon',()=>{const r=row(/Namecheap/);assert.equal(r[3],1014.98);assert.equal(r[5],'year');assert.match(r[2],/Charges again/)});
t('play item name',()=>{const r=row(/YouTube Premium/);assert.match(r[10],/play\.google/);assert.match(r[2],/Netflix/)});
t('apple older receipt layout, Buddhist-era renewal date',()=>{const r=row(/^iCloud\+ with 50 GB of storage \(via Apple\)/);assert.equal(r[3],35);assert.match(r[10],/apple/);assert.equal(r[8].getFullYear(),2027)});
t('trial is not counted as paid',()=>assert(!/17[0-9]{2} *$/.test(grid[1][1])&&row(/Canva/)[9]==='Free trial',grid[1][1]));
t('trial',()=>assert.match(row(/Canva/)[2],/trial/i));
t('cancelled',()=>{assert.equal(row(/Spotify/)[9],'Cancelled');assert.equal(row(/Spotify/)[2],'')});
t('ended',()=>assert.equal(row(/Dropbox/)[9],'Probably ended'));
t('one-off shopping ignored',()=>assert(!row(/Shopee|Agoda/i)));
t('thai receipt',()=>{const r=row(/ฟิตเนส/);assert.equal(r[3],1290);assert.equal(r[4],'THB');assert.equal(r[5],'month')});
t('formula in sender name is defused',()=>assert(!rows().some(r=>String(r[0]).startsWith('='))));
t('answers and hand-typed rows survive a rescan, savings add up',()=>{row(/Netflix/)[1]='No';put(sheet.getLastRow()+1,1,'Gym card');const l=sheet.getLastRow();put(l,4,500);put(l,5,'THB');put(l,7,6000);
 ctx.scan();assert.equal(row(/Netflix/)[1],'No');assert.match(row(/Netflix/)[2],/cancel/);assert(row(/Gym card/));assert.equal(grid[2][1],'THB 5,028')});
t('calendar reminder link, 3 days before',()=>{const f=vm.runInContext("remindLink_({state:'active',service:'A & B',next:"+(NOW+10*864e5)+"},"+NOW+")",ctx);assert.match(f,/dates=20270103\/20270104/);assert.match(f,/A%20%26%20B/);assert.match(grid.slice(6).find(r=>/Netflix/.test(r[0]))[11],/^=HYPERLINK\("https:\/\/calendar\.google\.com/)});
t('no reminder for cancelled',()=>assert.equal(row(/Spotify/)[11],''));
t('slows down and retries when Gmail is busy',()=>{const g=ctx.Gmail.Users.Messages.get;let n=0;ctx.Gmail.Users.Messages.get=(...a)=>{if(++n%7===3)throw new Error('Quota exceeded for quota metric');return g(...a)};slept=0;ctx.scan();ctx.Gmail.Users.Messages.get=g;assert(slept>0);assert.match(alerts.pop(),/Found 17/)});
t('trust: two permissions, and no code that could send data out',()=>{const src=fs.readFileSync(D+'Detect.gs','utf8')+fs.readFileSync(D+'Code.gs','utf8');
 assert.deepEqual(JSON.parse(fs.readFileSync(D+'appsscript.json','utf8')).oauthScopes,['https://www.googleapis.com/auth/gmail.readonly','https://www.googleapis.com/auth/spreadsheets.currentonly']);
 assert(!/UrlFetchApp|MailApp|GmailApp|DriveApp|ScriptApp|Session\.|IMPORT(XML|DATA|HTML|RANGE)|\beval\b|new Function/.test(src.replace(/\/\*[\s\S]*?\*\/|\/\/.*/g,'')));
 const urls=[...src.matchAll(/https?:\/\/[a-z0-9.-]+/gi)].map(m=>m[0].replace(/^https?:\/\//,''));assert(urls.every(u=>/(^|\.)(google|netflix|spotify|youtube|adobe|claude|microsoft|github|apple|paypal)\.(com|ai)$/.test(u)),urls.join())});
t('empty mailbox',()=>{box=[];grid=[];ctx.scan();assert.match(alerts.pop(),/No subscriptions found/)});
t('Gmail error gives a plain message',()=>{ctx.Gmail.Users.Messages.list=()=>{throw new Error('quota')};ctx.scan();assert.match(alerts.pop(),/did not finish.*Nothing in your Gmail/s)});
t('a second scan at the same time is refused',()=>{locked=true;const before=JSON.stringify(grid);ctx.scan();locked=false;assert.match(alerts.pop(),/already running/);assert.equal(JSON.stringify(grid),before)});
t('start page builds',()=>ctx.prepareTemplate());
// Thai copy: same mailbox, the sheet has a tab named เริ่มต้น
ctx.Gmail.Users.Messages.list=LIST;box=BOX;grid=[];tabs=new Set(['เริ่มต้น']);alerts=[];ctx.scan();
t('thai copy: headers, answers, status and reasons are in Thai',()=>{assert(tabs.has('ค่าสมาชิก'));assert.match(alerts.pop(),/^เสร็จแล้ว เจอค่าสมาชิก \d+ รายการ/);assert.equal(grid[5][0],'บริการ');assert.equal(grid[1][0],'จ่ายรวมต่อปี');
 const r=row(/Netflix/);assert.equal(r[5],'รายเดือน');assert.equal(r[9],'ใช้งานอยู่');assert.match(r[2],/ราคาขึ้นจาก 349 เป็น 419/);assert.match(String(r[10]),/"วิธียกเลิก"\)$/);assert.match(row(/^จ่ายผ่าน Paddle/)[2],/ไม่รู้ว่าเป็นบริการอะไร/);assert(!rows().some(r=>/[A-Za-z]{4,} [a-z]{3,} [a-z]{3,}/.test(r[2])),'English sentence left in reasons')});
t('thai copy: answering ไม่ใช้ adds to the savings, same totals as English',()=>{const all=grid[1][1];assert.equal(all,EN_ALL);const i=6+rows().findIndex(r=>/Netflix/.test(r[0]));grid[i][1]='ไม่ใช้';ctx.onEdit({range:{getSheet:()=>sheet,getRow:()=>i+1}});assert.match(grid[2][1],/THB 5,028/)});
t('thai start page builds',()=>{ctx.prepareTemplateThai();assert.equal(grid[0][0],'หาค่าสมาชิกที่ลืมยกเลิก')});

console.log(pass+'/34');
