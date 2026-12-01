const BAKUL_PASSWORD = 'Wengga67';
const REKAP_EMAIL = 'uyiksupangat@gmail.com';
const MENU_CATALOG = {
  cumi: { id: 'cumi', name: 'Sambal Bajak Baby Cumi', price: 43000 },
  tongkol: { id: 'tongkol', name: 'Sambal Bajak Tongkol', price: 35000 },
  daging: { id: 'daging', name: 'Sambal Bajak Daging', price: 51000 },
  ayam: { id: 'ayam', name: 'Sambal Bajak Ayam', price: 35000 }
};

function getSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let configSheet = ss.getSheetByName('Config');
  if (!configSheet) {
    configSheet = ss.insertSheet('Config');
    const defaultCfg = {
      isStoreOpen: true,
      menuStatus: { cumi: true, tongkol: true, daging: true, ayam: true },
      updatedAt: Date.now()
    };
    configSheet.getRange('A1:B1').setValues([['config_json', JSON.stringify(defaultCfg)]]);
  }

  let ordersSheet = ss.getSheetByName('Orders');
  if (!ordersSheet) {
    ordersSheet = ss.insertSheet('Orders');
    ordersSheet.getRange('A1:B1').setValues([['orders_json', JSON.stringify([])]]);
  }

  return { configSheet, ordersSheet };
}

function readConfig_() {
  const { configSheet } = getSheets_();
  const raw = configSheet.getRange('B1').getValue();
  try {
    const parsed = JSON.parse(raw || '{}');
    return {
      isStoreOpen: parsed.isStoreOpen !== false,
      menuStatus: {
        cumi: parsed.menuStatus && typeof parsed.menuStatus.cumi === 'boolean' ? parsed.menuStatus.cumi : true,
        tongkol: parsed.menuStatus && typeof parsed.menuStatus.tongkol === 'boolean' ? parsed.menuStatus.tongkol : true,
        daging: parsed.menuStatus && typeof parsed.menuStatus.daging === 'boolean' ? parsed.menuStatus.daging : true,
        ayam: parsed.menuStatus && typeof parsed.menuStatus.ayam === 'boolean' ? parsed.menuStatus.ayam : true
      },
      updatedAt: Number(parsed.updatedAt) || Date.now()
    };
  } catch (e) {
    return {
      isStoreOpen: true,
      menuStatus: { cumi: true, tongkol: true, daging: true, ayam: true },
      updatedAt: Date.now()
    };
  }
}

function writeConfig_(cfg) {
  const { configSheet } = getSheets_();
  const normalized = {
    isStoreOpen: Boolean(cfg.isStoreOpen),
    menuStatus: {
      cumi: Boolean(cfg.menuStatus && cfg.menuStatus.cumi),
      tongkol: Boolean(cfg.menuStatus && cfg.menuStatus.tongkol),
      daging: Boolean(cfg.menuStatus && cfg.menuStatus.daging),
      ayam: Boolean(cfg.menuStatus && cfg.menuStatus.ayam)
    },
    updatedAt: Date.now()
  };
  configSheet.getRange('B1').setValue(JSON.stringify(normalized));
  return normalized;
}

function readOrders_() {
  const { ordersSheet } = getSheets_();
  const raw = ordersSheet.getRange('B1').getValue();
  try {
    const arr = JSON.parse(raw || '[]');
    return Array.isArray(arr) ? arr : [];
  } catch (e) {
    return [];
  }
}

function writeOrders_(orders) {
  const { ordersSheet } = getSheets_();
  ordersSheet.getRange('B1').setValue(JSON.stringify(orders));
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'config';
  if (action === 'config') {
    return jsonResponse_({ ok: true, config: readConfig_() });
  }
  return jsonResponse_({ ok: false, error: 'invalid_action' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const body = e && e.postData && e.postData.contents ? JSON.parse(e.postData.contents) : {};
    const action = body.action || '';

    if (action === 'order') {
      const cfg = readConfig_();
      if (!cfg.isStoreOpen) {
        return jsonResponse_({ ok: false, message: 'Toko sedang tutup.' });
      }
      const rawOrder = body.order || {};
      const items = [];
      let totalQty = 0;
      let totalPrice = 0;

      (rawOrder.items || []).forEach(function(item) {
        const catalog = MENU_CATALOG[item.id];
        const qty = parseInt(item.qty, 10) || 0;
        if (catalog && cfg.menuStatus[item.id] && qty > 0) {
          const subtotal = catalog.price * qty;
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

      if (totalQty <= 0) {
        return jsonResponse_({ ok: false, message: 'Menu yang dipilih tidak aktif atau jumlah kosong.' });
      }

      const now = new Date();
      const order = {
        id: 'ORD-' + String(now.getTime()).slice(-5),
        timestamp: Utilities.formatDate(now, 'Asia/Makassar', 'dd/MM/yyyy HH:mm'),
        createdAtMs: now.getTime(),
        customerName: String(rawOrder.customerName || '').trim(),
        customerPhone: String(rawOrder.customerPhone || '').trim(),
        paymentMethod: rawOrder.paymentMethod === 'Cash' ? 'Cash' : 'Transfer BRI',
        items: items,
        totalQty: totalQty,
        totalPrice: totalPrice,
        isPaid: false
      };

      const orders = readOrders_();
      orders.unshift(order);
      writeOrders_(orders);

      return jsonResponse_({ ok: true, order: order });
    }

    if (body.password !== BAKUL_PASSWORD) {
      return jsonResponse_({ ok: false, error: 'auth' });
    }

    if (action === 'setConfig') {
      const updated = writeConfig_({
        isStoreOpen: body.isStoreOpen,
        menuStatus: body.menuStatus || {}
      });
      return jsonResponse_({ ok: true, config: updated });
    }

    if (action === 'orders') {
      return jsonResponse_({ ok: true, orders: readOrders_() });
    }

    if (action === 'togglePaid') {
      const orders = readOrders_().map(function(o) {
        if (String(o.id) === String(body.id)) {
          o.isPaid = !o.isPaid;
        }
        return o;
      });
      writeOrders_(orders);
      return jsonResponse_({ ok: true, orders: orders });
    }

    if (action === 'delete') {
      const orders = readOrders_().filter(function(o) {
        return String(o.id) !== String(body.id);
      });
      writeOrders_(orders);
      return jsonResponse_({ ok: true, orders: orders });
    }

    if (action === 'reset') {
      writeOrders_([]);
      return jsonResponse_({ ok: true, orders: [] });
    }

    if (action === 'rekap') {
      const orders = readOrders_();
      const lines = orders.map(function(o, idx) {
        const rincian = (o.items || []).map(function(i) { return i.name + ' x' + i.qty; }).join(', ');
        return (idx + 1) + '. ' + o.customerName + ' (' + o.customerPhone + ') - ' + rincian + ' - Rp ' + Number(o.totalPrice || 0).toLocaleString('id-ID');
      });
      MailApp.sendEmail({
        to: REKAP_EMAIL,
        subject: 'Rekap PO Rumah Sambal Ibu Uyik',
        body: lines.length ? lines.join('\n') : 'Belum ada pesanan masuk.'
      });
      return jsonResponse_({ ok: true });
    }

    return jsonResponse_({ ok: false, error: 'unknown_action' });
  } finally {
    lock.releaseLock();
  }
}
