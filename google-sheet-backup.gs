// বাকির খাতা – Google Sheet অটো ব্যাকআপ
// ১) নিচের লাইনে আপনার নিজের একটি গোপন কোড লিখুন (ইংরেজি অক্ষর ও সংখ্যা ভালো)
const SECRET = 'এখানে-আপনার-গোপন-কোড-লিখুন';

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() { return out({ ok: true, info: 'বাকির খাতা ব্যাকআপ চালু আছে' }); }

function put(sheet, rows, textCols) {
  sheet.clear();
  const w = Math.max.apply(null, rows.map(r => r.length));
  const data = rows.map(r => { const x = r.slice(); while (x.length < w) x.push(''); return x; });
  (textCols || []).forEach(c => sheet.getRange(1, c, data.length, 1).setNumberFormat('@'));
  sheet.getRange(1, 1, data.length, w).setValues(data);
  sheet.setFrozenRows(0);
}
function getSheet(ss, name, first) {
  return ss.getSheetByName(name) || ss.insertSheet(name, first ? 0 : ss.getSheets().length);
}
function safeName(n, used) {
  const b = String(n).replace(/[\[\]:*?\/\\]/g, '').trim().slice(0, 28) || 'গ্রাহক';
  let k = b, i = 2;
  while (used[k.toLowerCase()]) k = b.slice(0, 26) + ' ' + i++;
  used[k.toLowerCase()] = 1;
  return k;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const body = JSON.parse(e.postData.contents);
    if (body.secret !== SECRET) return out({ ok: false, error: 'গোপন কোড মেলেনি' });
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const props = PropertiesService.getScriptProperties();
    const used = { 'সব হিসাব': 1, 'ক্যাশ মিলাও': 1 };
    const names = [];
    let due = 0, adv = 0;
    const sum = [[body.shop], ['শেষ ব্যাকআপ: ' + body.at], [], ['ক্রম', 'গ্রাহক', 'মোবাইল', 'শেষ লেনদেন', 'ব্যালেন্স (+ বাকি / − অগ্রিম)']];

    body.customers.forEach((c, i) => {
      sum.push([i + 1, c.name, c.phone, c.last, c.balance]);
      if (c.balance > 0) due += c.balance; else adv -= c.balance;
      const nm = safeName(c.name, used);
      names.push(nm);
      const rows = [[body.shop], ['গ্রাহক: ' + c.name], ['মোবাইল: ' + c.phone], [],
        ['তারিখ ও সময়', 'ধরন', 'টাকা', 'বিবরণ', 'ব্যালেন্স']];
      c.tx.forEach(t => rows.push(t));
      rows.push([], ['মোট ' + (c.balance < 0 ? 'অগ্রিম' : 'বাকি'), '', Math.abs(c.balance)]);
      put(getSheet(ss, nm, false), rows);
    });

    sum.push([], ['', '', '', 'মোট পাওনা', due], ['', '', '', 'মোট অগ্রিম', adv]);
    put(getSheet(ss, 'সব হিসাব', true), sum, [3]);

    if (body.cash && body.cash.rows) {
      const crow = [[body.shop], ['ক্যাশ মিলাও – শেষ ব্যাকআপ: ' + body.at], [], body.cash.head].concat(body.cash.rows);
      put(getSheet(ss, 'ক্যাশ মিলাও', false), crow, [1]);
    }

    const prev = JSON.parse(props.getProperty('names') || '[]');
    prev.forEach(n => {
      if (names.indexOf(n) < 0) { const s = ss.getSheetByName(n); if (s && ss.getSheets().length > 1) ss.deleteSheet(s); }
    });
    props.setProperty('names', JSON.stringify(names));
    SpreadsheetApp.flush();
    return out({ ok: true, customers: body.customers.length });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}
