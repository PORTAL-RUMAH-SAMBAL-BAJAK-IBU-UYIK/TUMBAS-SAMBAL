const BAKUL_PASSWORD_SERVER = 'Wengga67';
const REKAP_EMAIL_TARGET = 'uyiksupangat@gmail.com';

const MENU_CATALOG = {
  cumi: { id: 'cumi', name: 'Sambal Bajak Baby Cumi', price: 43000 },
  tongkol: { id: 'tongkol', name: 'Sambal Bajak Tongkol', price: 35000 },
  daging: { id: 'daging', name: 'Sambal Bajak Daging', price: 51000 },
  ayam: { id: 'ayam', name: 'Sambal Bajak Ayam', price: 35000 }
};

function getSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  let ssId = props.getProperty('SPREADSHEET_ID');
  let ss;
  if (ssId) {
    try {
      ss = SpreadsheetApp.openById(ssId);
    } catch (_) {
      ss = null;
    }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('Database PO Rumah Sambal Ibu Uyik');
    props.setProperty('SPREADSHEET_ID', ss.getId());
  }
  return ss;
}

function getConfigSheet_() {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName('Config');
  if (!sheet) {
    sheet = ss.insertSheet('Config');
    sheet.appendRow(['key', 'value']);
    sheet.appendRow(['isStoreOpen', 'true']);
    sheet.appendRow(['menuStatus', JSON.stringify({ cumi: true, tongkol: true, daging: true, ayam: true })]);
  }
  return sheet;
}

function getOrdersSheet_() {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName('Orders');
  if (!sheet) {
    sheet = ss.insertSheet('Orders');
    sheet.appendRow([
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
  return sheet;
}

function readConfig_() {
  const sheet = getConfigSheet_();
  const rows = sheet.getDataRange().getValues();
  let isStoreOpen = true;
  let menuStatus = { cumi: true, tongkol: true, daging: true, ayam: true };

  for (let i = 1; i < rows.length; i++) {
    const key = String(rows[i][0] || '');
    const val = String(rows[i][1] || '');
    if (key === 'isStoreOpen') {
      isStoreOpen = val !== 'false';
    } else if (key === 'menuStatus') {
      try {
        const parsed = JSON.parse(val);
        menuStatus = {
          cumi: parsed.cumi !== false,
          tongkol: parsed.tongkol !== false,
          daging: parsed.daging !== false,
          ayam: parsed.ayam !== false
        };
      } catch (_) {}
    }
  }

  return { isStoreOpen: isStoreOpen, menuStatus: menuStatus };
}

function writeConfig_(isStoreOpen, menuStatus) {
  const sheet = getConfigSheet_();
  const cleanMenu = {
    cumi: menuStatus && menuStatus.cumi !== false,
    tongkol: menuStatus && menuStatus.tongkol !== false,
    daging: menuStatus && menuStatus.daging !== false,
    ayam: menuStatus && menuStatus.ayam !== false
  };
  sheet.clear();
  sheet.appendRow(['key', 'value']);
  sheet.appendRow(['isStoreOpen', String(Boolean(isStoreOpen))]);
  sheet.appendRow(['menuStatus', JSON.stringify(cleanMenu)]);
  return { isStoreOpen: Boolean(isStoreOpen), menuStatus: cleanMenu };
}

function readOrders_() {
  const sheet = getOrdersSheet_();
  const rows = sheet.getDataRange().getValues();
  const list = [];

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0]) continue;
    let items = [];
    try {
      items = JSON.parse(String(r[6] || '[]'));
    } catch (_) {
      items = [];
    }
    list.push({
      id: String(r[0]),
      timestamp: String(r[1] || ''),
      createdAtMs: Number(r[2]) || 0,
      customerName: String(r[3] || ''),
      customerPhone: String(r[4] || ''),
      paymentMethod: String(r[5] || 'Transfer BRI'),
      items: items,
      totalQty: Number(r[7]) || 0,
      totalPrice: Number(r[8]) || 0,
      isPaid: String(r[9]).toLowerCase() === 'true' || r[9] === true
    });
  }

  list.sort((a, b) => (b.createdAtMs || 0) - (a.createdAtMs || 0));
  return list;
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || 'config';
    if (action === 'config') {
      return jsonResponse_({ ok: true, config: readConfig_() });
    }
    return jsonResponse_({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return jsonResponse_({ ok: false, error: 'server_error', message: err.message });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const raw = (e && e.postData && e.postData.contents) || '{}';
    const body = JSON.parse(raw);
    const action = body.action || '';

    if (action === 'order') {
      const cfg = readConfig_();
      if (!cfg.isStoreOpen) {
        return jsonResponse_({ ok: false, error: 'store_closed', message: 'Toko sedang tutup.' });
      }

      const incoming = body.order || {};
      const customerName = String(incoming.customerName || '').trim();
      const customerPhone = String(incoming.customerPhone || '').trim();
      const paymentMethod = incoming.paymentMethod === 'Cash' ? 'Cash' : 'Transfer BRI';
      const rawItems = Array.isArray(incoming.items) ? incoming.items : [];

      if (!customerName || !customerPhone) {
        return jsonResponse_({ ok: false, error: 'invalid_customer', message: 'Nama dan No. HP wajib diisi.' });
      }

      const items = [];
      let totalQty = 0;
      let totalPrice = 0;

      rawItems.forEach(item => {
        const id = String(item.id || '');
        const qty = parseInt(item.qty, 10) || 0;
        const catalog = MENU_CATALOG[id];
        if (catalog && qty > 0 && cfg.menuStatus[id] !== false) {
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
        }
      });

      if (totalQty <= 0 || items.length === 0) {
        return jsonResponse_({ ok: false, error: 'empty_order', message: 'Pilih minimal 1 menu PO yang aktif.' });
      }

      const ordersSheet = getOrdersSheet_();
      const existingOrders = readOrders_();
      const requestedId = String(incoming.clientOrderId || '').trim();
      const orderId = requestedId || ('ORD-' + Date.now().toString().slice(-5) + '-' + Math.random().toString(36).substring(2, 6).toUpperCase());

      // Cegah duplikasi jika ada pengiriman ulang dengan ID yang sama
      const duplicate = existingOrders.find(o => String(o.id) === orderId);
      if (duplicate) {
        return jsonResponse_({ ok: true, order: duplicate, deduplicated: true });
      }

      const nowMs = Date.now();
      const timestamp = Utilities.formatDate(new Date(nowMs), 'Asia/Makassar', 'dd/MM/yyyy HH:mm');

      const newOrder = {
        id: orderId,
        timestamp: timestamp,
        createdAtMs: nowMs,
        customerName: customerName,
        customerPhone: customerPhone,
        paymentMethod: paymentMethod,
        items: items,
        totalQty: totalQty,
        totalPrice: totalPrice,
        isPaid: false
      };

      ordersSheet.appendRow([
        newOrder.id,
        newOrder.timestamp,
        newOrder.createdAtMs,
        newOrder.customerName,
        newOrder.customerPhone,
        newOrder.paymentMethod,
        JSON.stringify(newOrder.items),
        newOrder.totalQty,
        newOrder.totalPrice,
        false
      ]);

      return jsonResponse_({ ok: true, order: newOrder });
    }

    if (String(body.password || '') !== BAKUL_PASSWORD_SERVER) {
      return jsonResponse_({ ok: false, error: 'auth', message: 'Password salah.' });
    }

    if (action === 'orders') {
      return jsonResponse_({ ok: true, orders: readOrders_() });
    }

    if (action === 'setConfig') {
      const updated = writeConfig_(body.isStoreOpen, body.menuStatus || {});
      return jsonResponse_({ ok: true, config: updated });
    }

    if (action === 'togglePaid') {
      const targetId = String(body.id || '');
      const sheet = getOrdersSheet_();
      const data = sheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]) === targetId) {
          const currentPaid = String(data[i][9]).toLowerCase() === 'true' || data[i][9] === true;
          sheet.getRange(i + 1, 10).setValue(!currentPaid);
          return jsonResponse_({ ok: true, isPaid: !currentPaid });
        }
      }
      return jsonResponse_({ ok: false, error: 'not_found' });
    }

    if (action === 'delete') {
      const targetId = String(body.id || '');
      const sheet = getOrdersSheet_();
      const data = sheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]) === targetId) {
          sheet.deleteRow(i + 1);
          return jsonResponse_({ ok: true });
        }
      }
      return jsonResponse_({ ok: false, error: 'not_found' });
    }

    if (action === 'reset') {
      const sheet = getOrdersSheet_();
      const lastRow = sheet.getLastRow();
      if (lastRow > 1) {
        sheet.deleteRows(2, lastRow - 1);
      }
      return jsonResponse_({ ok: true });
    }

    if (action === 'rekap') {
      const orders = readOrders_();
      const totals = { cumi: 0, tongkol: 0, daging: 0, ayam: 0 };
      let grandTotal = 0;
      let briTotal = 0;
      let cashTotal = 0;

      const lines = orders.map((o, idx) => {
        grandTotal += o.totalPrice;
        if (o.paymentMethod === 'Cash') cashTotal += o.totalPrice;
        else briTotal += o.totalPrice;

        o.items.forEach(it => {
          if (totals[it.id] !== undefined) totals[it.id] += it.qty;
        });

        const ringkasItem = o.items.map(it => `${it.name.replace('Sambal Bajak ', '')} (${it.qty})`).join(', ');
        return `${idx + 1}. ${o.customerName} (${o.customerPhone}) - ${ringkasItem} | Total: ${o.totalQty} botol / Rp ${Number(o.totalPrice).toLocaleString('id-ID')} [${o.paymentMethod}${o.isPaid ? ' - LUNAS' : ''}]`;
      });

      const bodyText = [
        'REKAP PO RUMAH SAMBAL BAJAK IBU UYIK',
        '====================================',
        '',
        'DAFTAR PEMESAN:',
        lines.length ? lines.join('\n') : '(Belum ada pesanan)',
        '',
        '====================================',
        'TOTAL PRODUKSI DAPUR:',
        `- Baby Cumi : ${totals.cumi} botol`,
        `- Tongkol   : ${totals.tongkol} botol`,
        `- Daging    : ${totals.daging} botol`,
        `- Ayam      : ${totals.ayam} botol`,
        '',
        'RINGKASAN PEMBAYARAN:',
        `- Transfer BRI : Rp ${briTotal.toLocaleString('id-ID')}`,
        `- Tunai/Cash   : Rp ${cashTotal.toLocaleString('id-ID')}`,
        `- Total Omzet  : Rp ${grandTotal.toLocaleString('id-ID')}`
      ].join('\n');

      MailApp.sendEmail({
        to: REKAP_EMAIL_TARGET,
        subject: 'Rekap PO Rumah Sambal Ibu Uyik',
        body: bodyText
      });

      return jsonResponse_({ ok: true });
    }

    return jsonResponse_({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return jsonResponse_({ ok: false, error: 'server_error', message: err.message });
  } finally {
    lock.releaseLock();
  }
}
