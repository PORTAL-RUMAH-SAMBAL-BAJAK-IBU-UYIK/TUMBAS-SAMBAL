const ADMIN_PASSWORD = 'Wengga67';
const REKAP_EMAIL = 'uyiksupangat@gmail.com';
const WA_ADMIN = '081250077740';
const BRI_ACCOUNT = '024201135198500';

const MENU_CATALOG = {
  cumi: { id: 'cumi', name: 'Sambal Bajak Baby Cumi', price: 43000 },
  tongkol: { id: 'tongkol', name: 'Sambal Bajak Tongkol', price: 35000 },
  daging: { id: 'daging', name: 'Sambal Bajak Daging', price: 51000 },
  ayam: { id: 'ayam', name: 'Sambal Bajak Ayam', price: 35000 }
};

const DEFAULT_CONFIG = {
  isStoreOpen: true,
  menuStatus: {
    cumi: true,
    tongkol: true,
    daging: true,
    ayam: true
  }
};

function getSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  let ssId = props.getProperty('SPREADSHEET_ID');
  if (ssId) {
    try {
      return SpreadsheetApp.openById(ssId);
    } catch (_) {}
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) {
    props.setProperty('SPREADSHEET_ID', active.getId());
    return active;
  }
  const created = SpreadsheetApp.create('Database PO Rumah Sambal Ibu Uyik');
  props.setProperty('SPREADSHEET_ID', created.getId());
  return created;
}

function getOrCreateSheet_(name, headers) {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
  } else if (sheet.getLastRow() === 0 && headers && headers.length) {
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getConfig_() {
  const sheet = getOrCreateSheet_('Config', ['key', 'valueJson']);
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === 'store_config' && values[i][1]) {
      try {
        const parsed = JSON.parse(values[i][1]);
        return {
          isStoreOpen: parsed.isStoreOpen !== false,
          menuStatus: {
            cumi: parsed.menuStatus && typeof parsed.menuStatus.cumi === 'boolean' ? parsed.menuStatus.cumi : true,
            tongkol: parsed.menuStatus && typeof parsed.menuStatus.tongkol === 'boolean' ? parsed.menuStatus.tongkol : true,
            daging: parsed.menuStatus && typeof parsed.menuStatus.daging === 'boolean' ? parsed.menuStatus.daging : true,
            ayam: parsed.menuStatus && typeof parsed.menuStatus.ayam === 'boolean' ? parsed.menuStatus.ayam : true
          }
        };
      } catch (_) {}
    }
  }
  saveConfig_(DEFAULT_CONFIG);
  return JSON.parse(JSON.stringify(DEFAULT_CONFIG));
}

function saveConfig_(cfg) {
  const sheet = getOrCreateSheet_('Config', ['key', 'valueJson']);
  const normalized = {
    isStoreOpen: cfg.isStoreOpen !== false,
    menuStatus: {
      cumi: Boolean(cfg.menuStatus && cfg.menuStatus.cumi),
      tongkol: Boolean(cfg.menuStatus && cfg.menuStatus.tongkol),
      daging: Boolean(cfg.menuStatus && cfg.menuStatus.daging),
      ayam: Boolean(cfg.menuStatus && cfg.menuStatus.ayam)
    }
  };
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === 'store_config') {
      sheet.getRange(i + 1, 2).setValue(JSON.stringify(normalized));
      return normalized;
    }
  }
  sheet.appendRow(['store_config', JSON.stringify(normalized)]);
  return normalized;
}

function getOrdersSheet_() {
  return getOrCreateSheet_('Orders', [
    'id',
    'timestamp',
    'createdAtMs',
    'customerName',
    'customerPhone',
    'paymentMethod',
    'itemsJson',
    'totalQty',
    'totalPrice',
    'isPaid'
  ]);
}

function listOrders_() {
  const sheet = getOrdersSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const rows = sheet.getRange(2, 1, lastRow - 1, 10).getValues();
  const orders = [];
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0]) continue;
    let items = [];
    try {
      items = JSON.parse(r[6] || '[]');
    } catch (_) {
      items = [];
    }
    orders.push({
      id: String(r[0]),
      timestamp: String(r[1] || ''),
      createdAtMs: Number(r[2]) || 0,
      customerName: String(r[3] || 'Tanpa Nama'),
      customerPhone: String(r[4] || '-'),
      paymentMethod: String(r[5] || 'Transfer BRI'),
      items: Array.isArray(items) ? items : [],
      totalQty: Number(r[7]) || 0,
      totalPrice: Number(r[8]) || 0,
      isPaid: r[9] === true || String(r[9]).toLowerCase() === 'true'
    });
  }
  orders.sort((a, b) => (b.createdAtMs || 0) - (a.createdAtMs || 0));
  return orders;
}

function createOrder_(payload) {
  const cfg = getConfig_();
  if (!cfg.isStoreOpen) {
    return { ok: false, message: 'Toko sedang tutup.' };
  }

  const orderData = payload && payload.order ? payload.order : {};
  const customerName = String(orderData.customerName || '').trim();
  const customerPhone = String(orderData.customerPhone || '').trim();
  const paymentMethod = orderData.paymentMethod === 'Cash' ? 'Cash' : 'Transfer BRI';
  const rawItems = Array.isArray(orderData.items) ? orderData.items : [];

  if (!customerName || !customerPhone) {
    return { ok: false, message: 'Nama dan nomor telepon wajib diisi.' };
  }

  const items = [];
  let totalQty = 0;
  let totalPrice = 0;

  rawItems.forEach(item => {
    const id = String(item.id || '').trim();
    const qty = Math.max(0, Math.min(99, parseInt(item.qty, 10) || 0));
    const catalog = MENU_CATALOG[id];
    if (!catalog || qty <= 0) return;
    if (!cfg.menuStatus[id]) return;

    const subtotal = qty * catalog.price;
    items.push({
      id: catalog.id,
      name: catalog.name,
      price: catalog.price,
      qty: qty,
      subtotal: subtotal
    });
    totalQty += qty;
    totalPrice += subtotal;
  });

  if (totalQty <= 0 || items.length === 0) {
    return { ok: false, message: 'Pilih minimal 1 botol varian sambal PO yang aktif.' };
  }

  const now = new Date();
  const order = {
    id: 'ORD-' + String(now.getTime()).slice(-5),
    timestamp: Utilities.formatDate(now, Session.getScriptTimeZone() || 'Asia/Jakarta', 'dd/MM/yyyy HH:mm'),
    createdAtMs: now.getTime(),
    customerName: customerName,
    customerPhone: customerPhone,
    paymentMethod: paymentMethod,
    items: items,
    totalQty: totalQty,
    totalPrice: totalPrice,
    isPaid: false
  };

  const sheet = getOrdersSheet_();
  sheet.appendRow([
    order.id,
    order.timestamp,
    order.createdAtMs,
    order.customerName,
    order.customerPhone,
    order.paymentMethod,
    JSON.stringify(order.items),
    order.totalQty,
    order.totalPrice,
    order.isPaid
  ]);

  return { ok: true, order: order };
}

function toggleOrderPaid_(orderId) {
  const sheet = getOrdersSheet_();
  const lastRow = sheet.getLastRow();
  for (let row = 2; row <= lastRow; row++) {
    if (String(sheet.getRange(row, 1).getValue()) === String(orderId)) {
      const currentVal = sheet.getRange(row, 10).getValue();
      const nextVal = !(currentVal === true || String(currentVal).toLowerCase() === 'true');
      sheet.getRange(row, 10).setValue(nextVal);
      return { ok: true, isPaid: nextVal };
    }
  }
  return { ok: false, message: 'Pesanan tidak ditemukan.' };
}

function deleteOrder_(orderId) {
  const sheet = getOrdersSheet_();
  const lastRow = sheet.getLastRow();
  for (let row = 2; row <= lastRow; row++) {
    if (String(sheet.getRange(row, 1).getValue()) === String(orderId)) {
      sheet.deleteRow(row);
      return { ok: true };
    }
  }
  return { ok: false, message: 'Pesanan tidak ditemukan.' };
}

function resetOrders_() {
  const sheet = getOrdersSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.deleteRows(2, lastRow - 1);
  }
  return { ok: true };
}

function formatRupiah_(num) {
  const n = Math.round(Number(num) || 0);
  return 'Rp ' + String(n).replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}

function sendRekapEmail_() {
  const orders = listOrders_();
  const totals = { cumi: 0, tongkol: 0, daging: 0, ayam: 0 };
  let grandTotal = 0;
  let totalBottles = 0;
  let briTotal = 0;
  let cashTotal = 0;
  let paidCount = 0;

  const lines = [];
  orders.forEach((o, idx) => {
    grandTotal += o.totalPrice;
    totalBottles += o.totalQty;
    if (o.paymentMethod === 'Cash') cashTotal += o.totalPrice;
    else briTotal += o.totalPrice;
    if (o.isPaid) paidCount++;

    o.items.forEach(item => {
      if (totals[item.id] !== undefined) totals[item.id] += item.qty;
    });

    const itemsText = o.items.map(i => `${i.name.replace('Sambal Bajak ', '')} x${i.qty}`).join(', ');
    lines.push(
      `${idx + 1}. ${o.customerName} (${o.customerPhone}) - ${itemsText} | Total: ${o.totalQty} botol (${formatRupiah_(o.totalPrice)}) [${o.paymentMethod}${o.isPaid ? ' - LUNAS' : ' - BELUM LUNAS'}]`
    );
  });

  const subject = `Rekap PO Rumah Sambal Ibu Uyik (${orders.length} Pemesan • ${totalBottles} Botol)`;
  const body = [
    'REKAP PO RUMAH SAMBAL BAJAK IBU UYIK',
    '====================================',
    `Jumlah Pemesan : ${orders.length}`,
    `Total Botol    : ${totalBottles} botol`,
    `Total Omzet    : ${formatRupiah_(grandTotal)}`,
    `Transfer BRI   : ${formatRupiah_(briTotal)} (Rek. ${BRI_ACCOUNT})`,
    `Tunai / Cash   : ${formatRupiah_(cashTotal)}`,
    `Status Lunas   : ${paidCount}/${orders.length} lunas`,
    '',
    'PRODUKSI DAPUR PER VARIAN:',
    `- Baby Cumi : ${totals.cumi} botol`,
    `- Tongkol   : ${totals.tongkol} botol`,
    `- Daging    : ${totals.daging} botol`,
    `- Ayam      : ${totals.ayam} botol`,
    '',
    'DAFTAR PEMESAN:',
    lines.length ? lines.join('\n') : 'Belum ada pesanan masuk.',
    '',
    `Kontak WA Admin: ${WA_ADMIN}`
  ].join('\n');

  MailApp.sendEmail(REKAP_EMAIL, subject, body);
  return { ok: true };
}

function isAuthorized_(payload) {
  return payload && String(payload.password || '') === ADMIN_PASSWORD;
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'config';
  if (action === 'config') {
    return jsonResponse_({ ok: true, config: getConfig_() });
  }
  return jsonResponse_({ ok: false, error: 'invalid_action' });
}

function doPost(e) {
  let payload = {};
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    payload = JSON.parse(raw);
  } catch (_) {
    return jsonResponse_({ ok: false, error: 'invalid_json', message: 'Format data tidak valid.' });
  }

  const action = String(payload.action || '');

  if (action === 'order') {
    return jsonResponse_(createOrder_(payload));
  }

  const adminActions = ['orders', 'setConfig', 'togglePaid', 'delete', 'reset', 'rekap'];
  if (adminActions.indexOf(action) !== -1) {
    if (!isAuthorized_(payload)) {
      return jsonResponse_({ ok: false, error: 'auth', message: 'Password admin tidak valid.' });
    }

    if (action === 'orders') {
      return jsonResponse_({ ok: true, orders: listOrders_() });
    }
    if (action === 'setConfig') {
      const updated = saveConfig_({
        isStoreOpen: payload.isStoreOpen,
        menuStatus: payload.menuStatus
      });
      return jsonResponse_({ ok: true, config: updated });
    }
    if (action === 'togglePaid') {
      return jsonResponse_(toggleOrderPaid_(payload.id));
    }
    if (action === 'delete') {
      return jsonResponse_(deleteOrder_(payload.id));
    }
    if (action === 'reset') {
      return jsonResponse_(resetOrders_());
    }
    if (action === 'rekap') {
      return jsonResponse_(sendRekapEmail_());
    }
  }

  return jsonResponse_({ ok: false, error: 'unknown_action' });
}
