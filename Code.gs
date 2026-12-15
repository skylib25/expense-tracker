/**
 * Expense tracker backend: Google Apps Script bound to a Google Sheet.
 * Data stays in your own Google Sheet. The website talks to it with a secret key.
 *
 * Setup: paste this file into Extensions > Apps Script of a new Google Sheet,
 * run setup() once, then Deploy > New deployment > Web app
 * (Execute as: Me, Who has access: Anyone). See README.md.
 */
const STORE = 'Store';

function setup() {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('API_KEY');
  if (!key) { key = Utilities.getUuid().replace(/-/g, ''); props.setProperty('API_KEY', key); }
  sheet_();
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'hourly') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('hourly').timeBased().everyHours(1).create();
  hourly();
  Logger.log('Your secret key (paste it into the website): ' + key);
}

function hourly() { importEmails_(); genRecurring_(); }

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(STORE);
  if (!sh) { sh = ss.insertSheet(STORE); sh.appendRow(['collection', 'id', 'json', 'updated']); sh.setFrozenRows(1); }
  return sh;
}
function readAll_() {
  const sh = sheet_(), vals = sh.getDataRange().getValues(), data = {}, rows = {};
  for (let i = 1; i < vals.length; i++) {
    const [c, id, json] = vals[i]; if (!c || !id) continue;
    try { (data[c] = data[c] || {})[id] = JSON.parse(json); rows[c + '/' + id] = i + 1; } catch (e) {}
  }
  return { sh, data, rows };
}
function putMany_(items) { // items: [{col,id,data}] ; data null deletes
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const { sh, rows } = readAll_(), now = new Date(), add = [], del = [];
    for (const it of items) {
      const r = rows[it.col + '/' + it.id];
      if (it.data === null) { if (r) del.push(r); continue; }
      const json = JSON.stringify(it.data);
      if (r) sh.getRange(r, 3, 1, 2).setValues([[json, now]]);
      else add.push([it.col, it.id, json, now]);
    }
    if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 4).setValues(add);
    del.sort((a, b) => b - a).forEach(r => sh.deleteRow(r));
  } finally { lock.releaseLock(); }
}

function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    if (!req.key || req.key !== PropertiesService.getScriptProperties().getProperty('API_KEY')) throw new Error('Wrong key');
    const ok = x => Object.assign({ ok: true }, x || {});
    const valid = s => typeof s === 'string' && /^[A-Za-z0-9_\-~:@+.]{1,200}$/.test(s);
    if (req.action === 'ping') out = ok();
    else if (req.action === 'all') out = ok({ data: readAll_().data });
    else if (req.action === 'put') { if (!valid(req.col) || !valid(req.id) || typeof req.data !== 'object') throw new Error('Bad request'); putMany_([{ col: req.col, id: req.id, data: req.data }]); out = ok(); }
    else if (req.action === 'del') { if (!valid(req.col) || !valid(req.id)) throw new Error('Bad request'); putMany_([{ col: req.col, id: req.id, data: null }]); out = ok(); }
    else if (req.action === 'sync') { const added = importEmails_(); genRecurring_(); out = ok({ added }); }
    else throw new Error('Unknown action');
  } catch (err) { out = { ok: false, error: String(err && err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() { return ContentService.createTextOutput('Expense tracker backend is running.'); }

const pad_ = n => String(n).padStart(2, '0');
const dstr_ = d => Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
const safeId_ = k => String(k).replace(/[^A-Za-z0-9_\-~:@+]/g, '_').replace(/^_+|_+$/g, '').slice(0, 150) || 'x';

function importEmails_() {
  const { data } = readAll_();
  const txns = data.txns || {}, rules = data.rules || {}, settings = (data.meta || {}).settings || {};
  const mids = {}; Object.keys(txns).forEach(id => { if (txns[id].mid) mids[txns[id].mid] = 1; });
  let days = 4;
  if (!settings.lastSync) { const since = new Date((settings.since || dstr_(new Date(Date.now() - 90 * 864e5))) + 'T00:00:00'); days = Math.max(1, Math.ceil((Date.now() - since) / 864e5) + 1); }
  const items = [], seen = {};
  const save = (id, x, acct, mid) => {
    if (txns[id] || seen[id]) return; seen[id] = 1;
    const rule = rules[safeId_(x.key)];
    const d = { name: rule ? rule.name : x.name, amount: x.amount, date: x.date, category: rule ? rule.category : x.category, account: acct, type: rule ? rule.type || x.type : x.type, note: '', src: 'email', key: x.key, raw: x.raw, mid, created: Date.now() };
    if (x.time) d.time = x.time; if (x.cur) d.cur = x.cur; if (x.ts) d.ts = x.ts;
    items.push({ col: 'txns', id, data: d });
  };
  const each = (query, fn) => { for (let start = 0; start < 2000; start += 100) { const th = GmailApp.search(query, start, 100); th.forEach(t => t.getMessages().forEach(fn)); if (th.length < 100) break; } };
  each('from:alerts@hdfcbank.bank.in newer_than:' + days + 'd', m => {
    if (mids[m.getId()]) return;
    const x = parseHdfc(m.getPlainBody(), m.getDate().toISOString()); if (x) save('hd_' + safeId_(m.getId()), x, 'HDFC', m.getId());
  });
  each('from:alerts@dcb.bank.in subject:"debit intimation" newer_than:' + days + 'd', m => {
    if (mids[m.getId()]) return;
    const x = parseDcb(m.getPlainBody()); if (x) save('dc_' + safeId_(x.date + '_' + x.time + '_' + x.amount + '_' + x.bal), x, 'NIYO', m.getId());
  });
  items.push({ col: 'meta', id: 'settings', data: Object.assign({}, settings, { lastSync: dstr_(new Date()), lastSyncAt: Date.now() }) });
  putMany_(items);
  return items.length - 1;
}

function genRecurring_() {
  const { data } = readAll_(), txns = data.txns || {}, recs = data.recurring || {}, now = dstr_(new Date()), cm = now.slice(0, 7), items = [];
  const shift = (ym, k) => { const [y, m] = ym.split('-').map(Number); const d = new Date(y, m - 1 + k, 1); return d.getFullYear() + '-' + pad_(d.getMonth() + 1); };
  Object.keys(recs).forEach(rid => {
    const r = recs[rid]; if (r.active === false || !r.from) return;
    for (let ym = r.from, i = 0; ym <= cm && i < 120; ym = shift(ym, 1), i++) {
      const date = ym + '-' + pad_(r.day); if (date > now) break;
      const id = 'rc_' + safeId_(rid) + '_' + ym; if (txns[id]) continue;
      items.push({ col: 'txns', id, data: { name: r.name, amount: +r.amount || 0, date, category: r.category, account: r.account, type: 'expense', note: '', src: 'recurring', rec: rid, created: Date.now() } });
    }
  });
  if (items.length) putMany_(items);
}

/* ---- email parsers (shared with the website) ---- */
const ENT={'&amp;':'&','&lt;':'<','&gt;':'>','&quot;':'"','&#39;':"'",'&nbsp;':' '};
const unent=s=>String(s||'').replace(/&(amp|lt|gt|quot|#39|nbsp);/g,m=>ENT[m]).replace(/\s+/g,' ');
const num=s=>parseFloat(String(s).replace(/,/g,''));
const ymd=(d,m,y)=>(y.length==2?'20'+y:y)+'-'+m.padStart(2,'0')+'-'+d.padStart(2,'0');
const MON={jan:1,feb:2,mar:3,apr:4,may:5,jun:6,jul:7,aug:8,sep:9,oct:10,nov:11,dec:12};
// IST date + 'hh:mm:ss AM' -> epoch ms
function istTs(date,time){const m=/(\d+):(\d+):(\d+) ([AP])M/i.exec(time||'');const d=(date||'').split('-').map(Number);if(!m||d.length<3)return null;const h=(+m[1]%12)+(m[4].toUpperCase()==='P'?12:0);return Date.UTC(d[0],d[1]-1,d[2],h,+m[2],+m[3])-330*60000}
function localDay(iso){const t=new Date(iso);if(isNaN(t))return '';return t.getFullYear()+'-'+String(t.getMonth()+1).padStart(2,'0')+'-'+String(t.getDate()).padStart(2,'0')}
const titleCase=s=>s.toLowerCase().replace(/\b([a-z])/g,c=>c.toUpperCase()).replace(/\b(Pvt|Ltd|India)\b/g,w=>w).trim();
const GUESS=[[/spotify|netflix|prime video|hotstar|youtube|google play|apple|icloud|anthropic|openai|chatgpt/i,'Subscriptions'],[/swiggy|zomato|restaurant|cafe|eatclub|domino|mcdonald|kfc|starbucks/i,'Eating out'],[/blinkit|zepto|bigbasket|instamart|dmart|grocery|mart\b|seven-?elev|lawson|familymart|aeon|life\b|ok ?store|gyomu/i,'Food & groceries'],[/daiso|uniqlo|muji|don ?quijote|donki|bic ?camera|yodobashi/i,'Shopping'],[/uber|ola|rapido|metro|irctc|railway|petrol|fuel|fastag/i,'Transport'],[/amazon|flipkart|myntra|ajio|meesho|nykaa/i,'Shopping'],[/airtel|jio|vodafone|\bvi\b|bsnl|broadband/i,'Phone & internet'],[/pharma|apollo|medic|hospital|clinic|1mg/i,'Health'],[/bookmyshow|pvr|inox/i,'Entertainment'],[/electric|msedcl|bescom|water|gas/i,'Utilities']];
const guessCat=s=>{for(const[r,c]of GUESS)if(r.test(s))return c;return 'Uncategorized'};
// Returns null when the email is not a money movement.
function parseHdfc(snippet,dateIso){const x=parseHdfc0(snippet,dateIso);if(x){const ts=Date.parse(dateIso);if(!isNaN(ts))x.ts=ts}return x}
function parseHdfc0(snippet,dateIso){
  const t=unent(snippet);const fallback=localDay(dateIso);let m;
  if(m=t.match(/(?:Rs\.?|INR)\s*([\d,]+(?:\.\d+)?) is debited from your account ending (\w+) towards VPA (\S+) \(([^)]*)\) on (\d{1,2})-(\d{1,2})-(\d{2,4})/i)){
    const vpa=m[3].toLowerCase(),payee=m[4].trim(),amount=num(m[1]),date=ymd(m[5],m[6],m[7]);
    const toNiyo=/@dcb$/.test(vpa)||/dcb bank/i.test(payee);
    return {amount,date,key:payee.toUpperCase()||vpa,raw:payee+' · '+vpa,
      name:toNiyo?'Top-up to NIYO':titleCase(payee||vpa),category:toNiyo?'Transfer':guessCat(payee+' '+vpa),type:toNiyo?'transfer':'expense'};}
  if(m=t.match(/INR\s*([\d,]+(?:\.\d+)?) has been debited from your account ending \w+ on (\d{1,2})-(\d{1,2})-(\d{2,4}) and credited to the account ending (\w+) via (\w+)/i)){
    const acct=m[5].replace(/x/gi,'').slice(-4),toNiyo=acct=='7013';
    return {amount:num(m[1]),date:ymd(m[2],m[3],m[4]),key:'ACCT '+acct,raw:m[6]+' to account ending '+acct,
      name:toNiyo?'Top-up to NIYO':m[6].toUpperCase()+' to a/c '+acct,category:'Transfer',type:'transfer'};}
  if(m=t.match(/(?:Rs\.?\s*)?(?:INR\s*)?([\d,]+(?:\.\d+)?) is deducted from your account .*?added to FD/i)){
    return {amount:num(m[1]),date:fallback,key:'FIXED DEPOSIT',raw:'Moved to fixed deposit',name:'Fixed deposit',category:'Transfer',type:'transfer'};}
  if(m=t.match(/(?:Rs\.?|INR)\s*([\d,]+(?:\.\d+)?) has been (?:successfully )?credited to your .*?account/i)){
    const d=t.match(/Date:\s*(\d{1,2})-(\d{1,2})-(\d{2,4})/);const by=t.match(/(?:by|from) VPA (\S+) \(([^)]*)\)/i);
    return {amount:num(m[1]),date:d?ymd(d[1],d[2],d[3]):fallback,key:by?by[2].toUpperCase():'HDFC CREDIT',raw:by?by[2]+' · '+by[1]:'Credit to HDFC',
      name:by?titleCase(by[2]):'Money received',category:'Income',type:'income'};}
  if(m=t.match(/(?:Rs\.?|INR)\s*([\d,]+(?:\.\d+)?) (?:has been|is|was) (?:debited|spent).*? at (.+?) on (\d{1,2})[-\s]([A-Za-z]{3}|\d{1,2})[-\s,]*(\d{2,4})/i)){
    const mo=isNaN(m[4])?MON[m[4].toLowerCase()]:m[4];const payee=m[2].trim();
    return {amount:num(m[1]),date:mo?ymd(m[3],String(mo),m[5]):fallback,key:payee.toUpperCase(),raw:'Card · '+payee,name:titleCase(payee),category:guessCat(payee),type:'expense'};}
  if(m=t.match(/(?:Rs\.?|INR)\s*([\d,]+(?:\.\d+)?) (?:has been|is) debited/i)){
    return {amount:num(m[1]),date:fallback,key:'HDFC DEBIT',raw:t.slice(0,140),name:'HDFC debit',category:'Uncategorized',type:'expense'};}
  return null;
}
// DCB (NIYO) account alerts: full plain-text body needed, the snippet is only a disclaimer.
function parseDcb(body){const x=parseDcb0(body);if(x){const ts=istTs(x.date,x.time);if(ts)x.ts=ts}return x}
function parseDcb0(body){
  const t=unent(body);let m;
  if(m=t.match(/was debited with INR\s*([\d,]+(?:\.\d+)?) on (\d{1,2})-(\d{1,2})-(\d{4}) (\d{1,2}:\d{2}:\d{2} [AP]M) IST at (.+?) \. Available Bal is INR\s*([\d,.]+)/i)){
    const parts=m[6].split('/').map(s=>s.trim());const merch=(parts[3]||parts[0]||'Card payment').trim(),loc=(parts[4]||'').trim();
    return {amount:num(m[1]),date:ymd(m[2],m[3],m[4]),time:m[5],bal:m[7],key:merch.toUpperCase(),raw:'Card · '+m[6],name:titleCase(merch),category:guessCat(merch+' '+loc),type:'expense',cur:'JPY'};}
  if(m=t.match(/is debited by INR\s*([\d,]+(?:\.\d+)?) on (\d{1,2})-(\d{1,2})-(\d{4}) (\d{1,2}:\d{2}:\d{2} [AP]M) IST(.*?)\. Available Bal is INR\s*([\d,.]+)/i)){
    const rest=m[6].trim(),atm=/cash withdrawal/i.test(rest);
    return {amount:num(m[1]),date:ymd(m[2],m[3],m[4]),time:m[5],bal:m[7],key:atm?'ATM WITHDRAWAL':'DCB CHARGE',raw:rest||'The bank email named no merchant. This is often a fee or an ATM charge.',
      name:atm?'ATM cash withdrawal':'NIYO debit (no merchant)',category:atm?'Transfer':'Uncategorized',cur:atm?'JPY':'INR',type:atm?'transfer':'expense'};}
  return null;
}
if(typeof module!=='undefined')module.exports={parseHdfc,parseDcb,unent};
