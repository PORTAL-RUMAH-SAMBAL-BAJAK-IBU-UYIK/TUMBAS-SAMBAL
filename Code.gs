const BAKUL_PASSWORD = "Wengga67";
const REKAP_EMAIL = "uyiksupangat@gmail.com";
const TZ_NAME = "Asia/Makassar";

const DEFAULT_MENUS = [
  {
    id: "cumi",
    name: "Sambal Bajak Baby Cumi",
    price: 43000,
    desc: "Potongan baby cumi gurih pedas nagih, homemade tanpa pengawet.",
    isOpenPO: true,
    badge: "Best Seller",
    icon: "🦑"
  },
  {
    id: "tongkol",
    name: "Sambal Bajak Tongkol",
    price: 35000,
    desc: "Suwiran ikan tongkol pilihan dengan cabe segar & rempah meresap.",
    isOpenPO: true,
    badge: "Favorit",
    icon: "🐟"
  },
  {
    id: "daging",
    name: "Sambal Bajak Daging",
    price: 51000,
    desc: "Daging sapi empuk pilihan dimasak tanak dengan sambal bajak pedas.",
    isOpenPO: true,
    badge: "Best Seller",
    icon: "🥩"
  },
  {
    id: "ayam",
    name: "Sambal Bajak Ayam",
    price: 35000,
    desc: "Suwiran daging ayam gurih pedas nikmat, praktis siap santap.",
    isOpenPO: true,
    badge: "Best Seller",
    icon: "🍗"
  }
];

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function formatRupiah_(n) {
  const num = Number(n) || 0;
  return "Rp " + num.toString().replace(/\B(?=(\d{3})+(?!\d))/g, ".");
}

function getSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let cfgSheet = ss.getSheetByName("Pengaturan_PO");
  if (!cfgSheet) {
    cfgSheet = ss.insertSheet("Pengaturan_PO");
    cfgSheet.appendRow(["Kunci", "Nilai", "Diperbarui"]);
    cfgSheet.appendRow(["isStoreOpen", "true", new Date().toISOString()]);
    DEFAULT_MENUS.forEach(m => {
      cfgSheet.appendRow(["menu_" + m.id, m.isOpenPO ? "true" : "false", new Date().toISOString()]);
    });
    cfgSheet.setFrozenRows(1);
  }

  let ordSheet = ss.getSheetByName("Pesanan");
  if (!ordSheet) {
    ordSheet = ss.insertSheet("Pesanan");
    ordSheet.appendRow([
      "ID_Pesanan",
      "Waktu",
      "Created_At_Ms",
      "Nama_Pemesan",
      "No_WA",
      "Metode_Bayar",
      "Items_JSON",
      "Total_Botol",
      "Total_Harga",
      "Lunas"
    ]);
    ordSheet.setFrozenRows(1);
  }

  return { ss, cfgSheet, ordSheet };
}

function getConfig_() {
  const { cfgSheet } = getSheets_();
  const menuStatus = {};
  DEFAULT_MENUS.forEach(m => {
    menuStatus[m.id] = Boolean(m.isOpenPO);
  });
  let isStoreOpen = true;
  let updatedAt = new Date().toISOString();

  const lastRow = cfgSheet.getLastRow();
  if (lastRow >= 2) {
    const rows = cfgSheet.getRange(2, 1, lastRow - 1, 3).getValues();
    rows.forEach(r => {
      const key = String(r[0] || "").trim();
      const valStr = String(r[1] === undefined ? "" : r[1]).trim().toLowerCase();
      if (r[2]) updatedAt = String(r[2]);
      if (key === "isStoreOpen") {
        isStoreOpen = valStr !== "false" && valStr !== "0" && valStr !== "tutup";
      } else if (key.indexOf("menu_") === 0) {
        const menuId = key.replace(/^menu_/, "");
        if (Object.prototype.hasOwnProperty.call(menuStatus, menuId)) {
          menuStatus[menuId] = valStr !== "false" && valStr !== "0" && valStr !== "tutup";
        }
      }
    });
  }

  return {
    isStoreOpen: isStoreOpen,
    menuStatus: menuStatus,
    updatedAt: updatedAt
  };
}

function saveConfig_(isStoreOpen, menuStatusInput) {
  const { cfgSheet } = getSheets_();
  const current = getConfig_();
  const nextOpen = Boolean(isStoreOpen);
  const nextMenuStatus = {};
  DEFAULT_MENUS.forEach(m => {
    if (menuStatusInput && typeof menuStatusInput[m.id] === "boolean") {
      nextMenuStatus[m.id] = menuStatusInput[m.id];
    } else {
      nextMenuStatus[m.id] = current.menuStatus[m.id];
    }
  });

  const nowIso = Utilities.formatDate(new Date(), TZ_NAME, "yyyy-MM-dd HH:mm:ss");
  cfgSheet.clear();
  cfgSheet.appendRow(["Kunci", "Nilai", "Diperbarui"]);
  cfgSheet.appendRow(["isStoreOpen", nextOpen ? "true" : "false", nowIso]);
  DEFAULT_MENUS.forEach(m => {
    cfgSheet.appendRow(["menu_" + m.id, nextMenuStatus[m.id] ? "true" : "false", nowIso]);
  });
  cfgSheet.setFrozenRows(1);

  return {
    isStoreOpen: nextOpen,
    menuStatus: nextMenuStatus,
    updatedAt: nowIso
  };
}

function getOrders_() {
  const { ordSheet } = getSheets_();
  const lastRow = ordSheet.getLastRow();
  if (lastRow < 2) return [];

  const rows = ordSheet.getRange(2, 1, lastRow - 1, 10).getValues();
  const list = [];

  for (let i = 0; i < rows.length; i++) {
    const id = String(rows[i][0] || "").trim();
    const customerName = String(rows[i][3] || "").trim();
    if (!id && !customerName) continue;

    let parsedItems = [];
    try {
      const rawItems = JSON.parse(String(rows[i][6] || "[]"));
      if (Array.isArray(rawItems)) parsedItems = rawItems;
    } catch (e) {
      parsedItems = [];
    }

    const lunasRaw = String(rows[i][9] === undefined ? "" : rows[i][9]).trim().toLowerCase();
    const isPaid = lunasRaw === "true" || lunasRaw === "lunas" || lunasRaw === "1" || rows[i][9] === true;

    list.push({
      id: id || ("ORD-" + (i + 1)),
      timestamp: String(rows[i][1] || "").trim(),
      createdAtMs: Number(rows[i][2]) || 0,
      customerName: customerName || "Tanpa Nama",
      customerPhone: String(rows[i][4] || "-").trim(),
      paymentMethod: String(rows[i][5] || "Transfer BRI").trim(),
      items: parsedItems,
      totalQty: Number(rows[i][7]) || 0,
      totalPrice: Number(rows[i][8]) || 0,
      isPaid: isPaid
    });
  }

  list.sort((a, b) => (b.createdAtMs || 0) - (a.createdAtMs || 0));
  return list;
}

function computeRekap_(orders) {
  const byMenu = {};
  DEFAULT_MENUS.forEach(m => {
    byMenu[m.id] = { id: m.id, name: m.name, qty: 0, subtotal: 0 };
  });

  let totalOrders = 0;
  let totalBotol = 0;
  let totalOmzet = 0;
  let briCount = 0;
  let briTotal = 0;
  let cashCount = 0;
  let cashTotal = 0;
  let paidCount = 0;
  let paidTotal = 0;
  let unpaidCount = 0;
  let unpaidTotal = 0;

  (orders || []).forEach(o => {
    totalOrders += 1;
    const qty = Number(o.totalQty) || 0;
    const price = Number(o.totalPrice) || 0;
    totalBotol += qty;
    totalOmzet += price;

    if (String(o.paymentMethod) === "Cash") {
      cashCount += 1;
      cashTotal += price;
    } else {
      briCount += 1;
      briTotal += price;
    }

    if (o.isPaid) {
      paidCount += 1;
      paidTotal += price;
    } else {
      unpaidCount += 1;
      unpaidTotal += price;
    }

    (o.items || []).forEach(it => {
      if (byMenu[it.id]) {
        byMenu[it.id].qty += Number(it.qty) || 0;
        byMenu[it.id].subtotal += Number(it.subtotal) || ((Number(it.qty) || 0) * (Number(it.price) || 0));
      }
    });
  });

  return {
    totalOrders: totalOrders,
    totalBotol: totalBotol,
    totalOmzet: totalOmzet,
    byMenu: byMenu,
    payment: {
      briCount: briCount,
      briTotal: briTotal,
      cashCount: cashCount,
      cashTotal: cashTotal,
      paidCount: paidCount,
      paidTotal: paidTotal,
      unpaidCount: unpaidCount,
      unpaidTotal: unpaidTotal
    }
  };
}

function buildRekapText_(orders) {
  const r = computeRekap_(orders);
  const nowStr = Utilities.formatDate(new Date(), TZ_NAME, "dd/MM/yyyy HH:mm");
  const lines = [];
  lines.push("REKAP PO RUMAH SAMBAL BAJAK IBU UYIK");
  lines.push("Dicetak: " + nowStr + " WITA");
  lines.push("========================================");
  lines.push("Total Pemesan : " + r.totalOrders + " orang");
  lines.push("Total Botol   : " + r.totalBotol + " botol");
  lines.push("Total Omzet   : " + formatRupiah_(r.totalOmzet));
  lines.push("");
  lines.push("PRODUKSI PER VARIAN:");
  DEFAULT_MENUS.forEach(m => {
    const bm = r.byMenu[m.id];
    lines.push("- " + m.name + ": " + bm.qty + " botol (" + formatRupiah_(bm.subtotal) + ")");
  });
  lines.push("");
  lines.push("PEMBAYARAN:");
  lines.push("- Transfer BRI : " + r.payment.briCount + " pesanan (" + formatRupiah_(r.payment.briTotal) + ")");
  lines.push("- Tunai/Cash   : " + r.payment.cashCount + " pesanan (" + formatRupiah_(r.payment.cashTotal) + ")");
  lines.push("- Sudah Lunas  : " + r.payment.paidCount + " pesanan (" + formatRupiah_(r.payment.paidTotal) + ")");
  lines.push("- Belum Lunas  : " + r.payment.unpaidCount + " pesanan (" + formatRupiah_(r.payment.unpaidTotal) + ")");
  lines.push("");
  lines.push("RINCIAN PEMESAN:");
  (orders || []).forEach((o, i) => {
    const itemDesc = (o.items || []).map(x => x.name.replace("Sambal Bajak ", "") + " x" + x.qty).join(", ");
    lines.push((i + 1) + ". " + o.customerName + " (" + o.customerPhone + ") - " + itemDesc + " | " + o.totalQty + " btl | " + formatRupiah_(o.totalPrice) + " [" + o.paymentMethod + (o.isPaid ? ", LUNAS" : ", BELUM LUNAS") + "]");
  });
  return lines.join("\n");
}

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : "config";
    if (action === "config" || action === "ping") {
      return jsonOut_({
        ok: true,
        config: getConfig_()
      });
    }
    return jsonOut_({
      ok: true,
      config: getConfig_()
    });
  } catch (err) {
    return jsonOut_({ ok: false, message: "Error GET: " + err.message });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const body = JSON.parse(raw);
    const action = String(body.action || "").trim();

    if (action === "order") {
      const cfg = getConfig_();
      if (!cfg.isStoreOpen) {
        return jsonOut_({ ok: false, message: "Maaf, toko sedang tutup." });
      }

      const incoming = body.order || {};
      const customerName = String(incoming.customerName || "").trim();
      const customerPhone = String(incoming.customerPhone || "").trim();
      const paymentMethod = String(incoming.paymentMethod || "Transfer BRI").trim();
      const rawItems = Array.isArray(incoming.items) ? incoming.items : [];

      if (!customerName || !customerPhone) {
        return jsonOut_({ ok: false, message: "Nama dan nomor WA wajib diisi." });
      }

      const menuMap = {};
      DEFAULT_MENUS.forEach(m => { menuMap[m.id] = m; });

      const cleanItems = [];
      let totalQty = 0;
      let totalPrice = 0;

      rawItems.forEach(it => {
        const id = String(it.id || "").trim();
        const qty = Math.max(0, Math.floor(Number(it.qty) || 0));
        const menu = menuMap[id];
        if (!menu || qty <= 0) return;
        if (cfg.menuStatus[id] === false) return;
        const subtotal = qty * menu.price;
        cleanItems.push({
          id: menu.id,
          name: menu.name,
          price: menu.price,
          qty: qty,
          subtotal: subtotal
        });
        totalQty += qty;
        totalPrice += subtotal;
      });

      if (totalQty <= 0) {
        return jsonOut_({ ok: false, message: "Pilih minimal 1 botol varian sambal yang sedang dibuka PO." });
      }

      const now = new Date();
      const createdAtMs = now.getTime();
      const orderId = "ORD-" + String(createdAtMs).slice(-5);
      const formattedTime = Utilities.formatDate(now, TZ_NAME, "dd/MM/yyyy HH:mm");

      const orderObj = {
        id: orderId,
        timestamp: formattedTime,
        createdAtMs: createdAtMs,
        customerName: customerName,
        customerPhone: customerPhone,
        paymentMethod: paymentMethod,
        items: cleanItems,
        totalQty: totalQty,
        totalPrice: totalPrice,
        isPaid: false
      };

      const { ordSheet } = getSheets_();
      ordSheet.appendRow([
        orderObj.id,
        orderObj.timestamp,
        orderObj.createdAtMs,
        orderObj.customerName,
        orderObj.customerPhone,
        orderObj.paymentMethod,
        JSON.stringify(orderObj.items),
        orderObj.totalQty,
        orderObj.totalPrice,
        "FALSE"
      ]);

      return jsonOut_({
        ok: true,
        order: orderObj,
        rekap: computeRekap_(getOrders_())
      });
    }

    if (String(body.password || "") !== BAKUL_PASSWORD) {
      return jsonOut_({ ok: false, error: "auth", message: "Password Portal Bakul salah." });
    }

    if (action === "setConfig") {
      const savedCfg = saveConfig_(body.isStoreOpen, body.menuStatus);
      return jsonOut_({ ok: true, config: savedCfg });
    }

    if (action === "orders") {
      const orders = getOrders_();
      return jsonOut_({
        ok: true,
        config: getConfig_(),
        orders: orders,
        rekap: computeRekap_(orders)
      });
    }

    if (action === "togglePaid") {
      const targetId = String(body.id || "").trim();
      const { ordSheet } = getSheets_();
      const lastRow = ordSheet.getLastRow();
      if (lastRow >= 2) {
        const ids = ordSheet.getRange(2, 1, lastRow - 1, 1).getValues();
        for (let i = 0; i < ids.length; i++) {
          if (String(ids[i][0] || "").trim() === targetId) {
            const cell = ordSheet.getRange(i + 2, 10);
            const curStr = String(cell.getValue() || "").trim().toLowerCase();
            const nextPaid = !(curStr === "true" || curStr === "lunas" || curStr === "1" || cell.getValue() === true);
            cell.setValue(nextPaid ? "TRUE" : "FALSE");
            break;
          }
        }
      }
      const orders = getOrders_();
      return jsonOut_({ ok: true, orders: orders, rekap: computeRekap_(orders) });
    }

    if (action === "delete") {
      const targetId = String(body.id || "").trim();
      const { ordSheet } = getSheets_();
      const lastRow = ordSheet.getLastRow();
      if (lastRow >= 2) {
        const ids = ordSheet.getRange(2, 1, lastRow - 1, 1).getValues();
        for (let i = ids.length - 1; i >= 0; i--) {
          if (String(ids[i][0] || "").trim() === targetId) {
            ordSheet.deleteRow(i + 2);
          }
        }
      }
      const orders = getOrders_();
      return jsonOut_({ ok: true, orders: orders, rekap: computeRekap_(orders) });
    }

    if (action === "reset") {
      const { ordSheet } = getSheets_();
      const lastRow = ordSheet.getLastRow();
      if (lastRow >= 2) {
        ordSheet.deleteRows(2, lastRow - 1);
      }
      return jsonOut_({ ok: true, orders: [], rekap: computeRekap_([]) });
    }

    if (action === "rekap") {
      const orders = getOrders_();
      const rekapText = buildRekapText_(orders);
      MailApp.sendEmail({
        to: REKAP_EMAIL,
        subject: "Rekap PO Rumah Sambal Bajak Ibu Uyik",
        body: rekapText
      });
      return jsonOut_({ ok: true, message: "Rekap terkirim ke " + REKAP_EMAIL, rekap: computeRekap_(orders) });
    }

    return jsonOut_({ ok: false, message: "Aksi tidak dikenali: " + action });
  } catch (err) {
    return jsonOut_({ ok: false, message: "Error POST: " + err.message });
  } finally {
    lock.releaseLock();
  }
}
