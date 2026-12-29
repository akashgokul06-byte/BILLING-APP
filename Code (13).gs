// QuickMart POS backend. Run setup() once, then deploy a New version of the Web app.
const PIN = '5920';
const SHEET_ID = ''; // optional: your sheet's ID. Leave empty to use or create one automatically
const DEFAULTS = {shop:'QuickMart', bw:2, print:5, net:10, units:'packet,nos,kg,litre', sizes:'g,kg,ml,litre,mg,hg', bwCost:0.6, printCost:1, gst:0};

function setup() {
  Object.keys(HEADS).forEach(sheet);
  Logger.log('Data sheet: ' + book().getUrl());
}
function book() {
  const p = PropertiesService.getScriptProperties();
  const id = SHEET_ID || p.getProperty('sheet');
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.getActive() || SpreadsheetApp.create('QuickMart POS data');
  p.setProperty('sheet', ss.getId());
  return ss;
}
const HEADS = {Batches:['id','name','added','qty','left','cost','price'], Sales:['id','time','bill'], Orders:['id','time','order','status']};
function sheet(n) { // creates a missing tab with its headings
  const ss = book();
  let sh = ss.getSheetByName(n);
  if (!sh) { sh = ss.insertSheet(n); sh.appendRow(HEADS[n]); }
  return sh;
}
const rows = n => sheet(n).getDataRange().getValues().slice(1);
const r2 = n => Math.round(n * 100) / 100;
const num = v => { const n = Number(v); if (!isFinite(n) || n < 0) throw new Error('Enter a valid number'); return n; };
const settings = () => Object.assign({}, DEFAULTS, JSON.parse(PropertiesService.getScriptProperties().getProperty('s') || '{}'));
const batches = () => rows('Batches').map((r, i) => ({row:i+2, id:String(r[0]), name:String(r[1]), added:r[2], qty:r[3], left:r[4], cost:r[5], price:r[6], unit:r[7]||'nos', size:String(r[8]||'')}));
const size = v => { const t = String(v || '').trim().slice(0, 15); return /^[\d.]+$/.test(t) ? t + ' g' : t; }; // a bare number means grams
const r3 = n => Math.round(n * 1000) / 1000;
const unit = u => String(u || '').replace(/[<>"'&]/g, '').trim().slice(0, 12) || 'nos';
const orders = () => rows('Orders').map((r, i) => Object.assign(JSON.parse(r[2]), {row:i+2, status:r[3]})).filter(o => o.status === 'new');
function done(id) { const o = orders().find(x => x.id === id); if (o) sheet('Orders').getRange(o.row, 4).setValue('done'); }
function menu() { // public: no cost, stock count or sales
  const m = {};
  batches().forEach(b => { const k = b.name.toLowerCase(); m[k] = {name:b.name, unit:b.unit, size:b.size, price:b.price, left:r3((m[k] ? m[k].left : 0) + b.left)}; });
  return Object.values(m);
}
function order(q) {
  const list = menu(), name = String(q.name||'').trim().slice(0,40), phone = String(q.phone||'').replace(/\D/g,'').slice(-10);
  if (!name || phone.length !== 10) throw new Error('Enter name and 10-digit mobile number');
  if (orders().length >= 100) throw new Error('Too many pending orders. Please call the shop');
  const items = (q.items||[]).slice(0,50).map(l => {
    const i = list.find(x => x.name === l.name), qty = r3(num(l.qty));
    if (!i || !qty) throw new Error('Item not available');
    if (qty > i.left) throw new Error('Only ' + i.left + ' ' + i.unit + ' of ' + i.name + ' left');
    return {name:i.name, qty, unit:i.unit, size:i.size, price:i.price};
  });
  if (!items.length) throw new Error('The order is empty');
  const id = Utilities.getUuid().slice(0,6).toUpperCase();
  sheet('Orders').appendRow([id, new Date(), JSON.stringify({id, name, phone, items}), 'new']);
  return id;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const q = JSON.parse(e.postData.contents);
    lock.waitLock(20000);
    if (q.action === 'menu') return out({ok:true, items:menu(), shop:settings().shop});
    if (q.action === 'order') return out({ok:true, id:order(q)});
    const cache = CacheService.getScriptCache(), fails = Number(cache.get('fails') || 0);
    if (fails >= 10) throw new Error('Too many wrong PINs. Try again in 15 minutes');
    if (q.pin !== PIN) { cache.put('fails', String(fails + 1), 900); throw new Error('Wrong PIN'); }
    let bill = null;
    if (q.action === 'add') {
      const name = String(q.name).trim(), qty = num(q.qty);
      if (!name || !qty) throw new Error('Name and quantity are required');
      sheet('Batches').appendRow([Utilities.getUuid().slice(0,8), name, Date.now(), qty, qty, num(q.cost), num(q.price), unit(q.unit), size(q.size)]);
    } else if (q.action === 'edit') {
      const b = batches().find(x => x.id === q.id);
      if (!b) throw new Error('Batch not found');
      sheet('Batches').getRange(b.row, 5, 1, 5).setValues([[num(q.left), num(q.cost), num(q.price), unit(q.unit), size(q.size)]]);
    } else if (q.action === 'cancel') {
      done(q.id);
    } else if (q.action === 'settings') {
      PropertiesService.getScriptProperties().setProperty('s', JSON.stringify(q.settings));
    } else if (q.action === 'sell') {
      bill = sell(q);
    }
    SpreadsheetApp.flush();
    return out({ok:true, bill, orders:orders(), batches:batches(), settings:settings(), sales:rows('Sales').map(r => JSON.parse(r[2]))});
  } catch (err) {
    return out({ok:false, error:err.message});
  } finally {
    lock.releaseLock();
  }
}
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function sell(q) {
  const old = rows('Sales').find(r => r[0] === q.id);
  if (old) return JSON.parse(old[2]); // a retry never bills twice
  const S = settings(), all = batches(), changed = new Set();
  const items = q.items.map(line => {
    const key = line.name.toLowerCase(), mine = all.filter(b => b.name.toLowerCase() === key);
    const qty = num(line.qty);
    if (!qty || !mine.length) throw new Error('Check quantity for ' + line.name);
    const price = num(line.price); // latest price, or the one edited on the bill
    let need = qty, cost = 0;
    for (const b of mine) { // oldest batch first (FIFO)
      const take = Math.min(need, b.left);
      if (take > 0) { b.left = r3(b.left - take); need = r3(need - take); cost += take * b.cost; changed.add(b); }
    }
    if (need > 0) throw new Error('Not enough stock of ' + line.name);
    return {name:mine[0].name, size:mine[mine.length-1].size, show:String(line.show||qty).slice(0,20), qty, price, amount:r2(qty*price), cost:r2(cost)};
  });
  const x = q.xerox, bwP = num(x.bwPages), prP = num(x.printPages);
  const services = [
    {name:'B&W xerox', qty:bwP, price:num(x.bw), cost:r2(bwP*S.bwCost)},
    {name:'B&W printout', qty:prP, price:num(x.print), cost:r2(prP*S.printCost)},
    {name:'Internet', qty:x.net > 0 ? 1 : 0, price:num(x.net), cost:0}
  ].filter(l => l.qty > 0).map(l => Object.assign(l, {amount:r2(l.qty*l.price)}));
  if (!items.length && !services.length) throw new Error('The bill is empty');
  const sum = (a, k) => r2(a.reduce((t, l) => t + l[k], 0));
  const sub = r2(sum(items,'amount') + sum(services,'amount'));
  const gst = r2(sum(items,'amount') * S.gst / 100);
  const cogs = r2(sum(items,'cost') + sum(services,'cost'));
  const bill = {customer:String(q.customer||'').slice(0,40), phone:String(q.phone||'').replace(/\D/g,'').slice(-10), id:q.id, time:Date.now(), items, services, gst, total:r2(sub+gst), cogs, profit:r2(sub-cogs), xprofit:r2(sum(services,'amount')-sum(services,'cost'))};
  changed.forEach(b => sheet('Batches').getRange(b.row, 5).setValue(b.left));
  sheet('Sales').appendRow([bill.id, new Date(), JSON.stringify(bill)]);
  if (q.orderId) done(q.orderId);
  return bill;
}
