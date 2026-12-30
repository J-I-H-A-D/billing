// God's Own Cafe - shared database. Paste into Google Sheets > Extensions > Apps Script.
// Type your real logins below ONLY inside Apps Script. Never upload them to GitHub.
const ADMIN = 'Goc@2027:falcon001';
const STAFF = 'Cafe@2027:falcon001';

function hash(text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}
function token(login) {
  const i = login.indexOf(':');
  return hash('sync:' + login.slice(0, i).toLowerCase() + login.slice(i));
}
function tab(name) {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  return book.getSheetByName(name) || book.insertSheet(name);
}
function reply(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
const text = function (v) { return /^[=+\-@]/.test(String(v)) ? "'" + v : v; };
const key = function (n) { return String(n).trim().toLowerCase(); };

function doPost(e) {
  const req = JSON.parse(e.postData.contents);
  // Customer orders from the menu need no login. They can only add an order, never read.
  if (req.order) return addOrder(req.order);
  const role = req.key === token(ADMIN) ? 'Admin' : req.key === token(STAFF) ? 'Staff' : '';
  if (!role) return reply({ error: 'login' });
  if (req.view === 'orders') return orders(req.done);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const store = tab('Data'), sheet = tab('Bills');
    const data = JSON.parse(store.getRange(1, 1).getValue() || '{"stock":{},"costs":{},"products":[],"done":[]}');
    if (!sheet.getLastRow()) sheet.appendRow(['Date', 'Bill', 'Time', 'By', 'Customer', 'Payment', 'Items', 'Discount', 'Delivery', 'Total', 'Data']);
    req.ops.forEach(function (op) {
      if (data.done.indexOf(op.id) >= 0) return;
      const has = function (o) { return Object.prototype.hasOwnProperty.call(o, key(op.name)); };
      if (op.type === 'bill') {
        const b = op.bill;
        b.items.forEach(function (i) {
          const k = key(i[0]);
          if (i[3] === null && data.costs[k] !== undefined) i[3] = i[1] * data.costs[k];
          if (!op.old && data.stock[k] !== undefined) data.stock[k] = Math.max(0, data.stock[k] - i[1]);
        });
        sheet.appendRow([op.date, b.n, b.time || '', role, text(b.who || ''), b.pay,
          text(b.items.map(function (i) { return i[1] + ' x ' + i[0]; }).join('; ')),
          b.off || 0, b.extra || 0, b.total, JSON.stringify({ date: op.date, bill: b })]);
      } else if (op.type === 'stock') {
        if (!(op.old && has(data.stock))) {
          if (op.qty === null) delete data.stock[key(op.name)]; else data.stock[key(op.name)] = op.qty;
        }
      } else if (op.type === 'cost' && role === 'Admin') {
        if (!(op.old && has(data.costs))) {
          if (op.cost === null) delete data.costs[key(op.name)]; else data.costs[key(op.name)] = op.cost;
        }
      } else if (op.type === 'product') {
        if (!data.products.some(function (p) { return key(p.name) === key(op.p.name); })) data.products.push(op.p);
      } else if (op.type === 'unproduct') {
        data.products = data.products.filter(function (p) { return key(p.name) !== key(op.name); });
        delete data.stock[key(op.name)];
      }
      data.done.push(op.id);
    });
    data.done = data.done.slice(-500);
    store.getRange(1, 1).setValue(JSON.stringify(data));

    const history = {};
    let last = 0;
    const since = new Date(Date.now() - 90 * 864e5).toISOString().slice(0, 10);
    const rows = sheet.getLastRow() > 1 ? sheet.getRange(2, 11, sheet.getLastRow() - 1, 1).getValues() : [];
    rows.forEach(function (r) {
      if (!r[0]) return;
      const x = JSON.parse(r[0]);
      if (x.date === req.date) last = Math.max(last, x.bill.n);
      if (role === 'Admin' && x.date >= since) (history[x.date] = history[x.date] || []).push(x.bill);
    });
    const out = { stock: data.stock, products: data.products, last: last };
    if (role === 'Admin') { out.costs = data.costs; out.history = history; }
    return reply(out);
  } finally {
    lock.releaseLock();
  }
}

function orderTab() {
  const sheet = tab('Orders');
  if (!sheet.getLastRow()) sheet.appendRow(['Received', 'Id', 'Status', 'Name', 'Type', 'Total', 'Data']);
  return sheet;
}
function addOrder(o) {
  const cut = function (v, n) { return String(v || '').slice(0, n); };
  if (!o.id || !Array.isArray(o.items) || !o.items.length || o.items.length > 60) return reply({ error: 'order' });
  const order = {
    id: cut(o.id, 30), at: Date.now(), name: cut(o.name, 60), type: cut(o.type, 10), table: cut(o.table, 20),
    phone: cut(o.phone, 20), address: cut(o.address, 200), location: cut(o.location, 100), note: cut(o.note, 200),
    items: o.items.map(function (i) { return [cut(i[0], 60), Number(i[1]) || 0, Number(i[2]) || 0, cut(i[3], 40)]; }),
    total: Number(o.total) || 0
  };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    orderTab().appendRow([new Date(), text(order.id), 'New', text(order.name), text(order.type), order.total, JSON.stringify(order)]);
  } finally {
    lock.releaseLock();
  }
  return reply({ ok: true });
}
// Staff and admin: the orders not yet marked done (from the latest 200)
function orders(done) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = orderTab(), first = Math.max(2, sheet.getLastRow() - 199), count = sheet.getLastRow() - first + 1;
    const rows = count > 0 ? sheet.getRange(first, 1, count, 7).getValues() : [];
    const open = [];
    rows.forEach(function (r, i) {
      const order = JSON.parse(r[6]);
      if (order.id === done) sheet.getRange(first + i, 3).setValue('Done');
      else if (r[2] !== 'Done') open.push(order);
    });
    return reply({ orders: open });
  } finally {
    lock.releaseLock();
  }
}
