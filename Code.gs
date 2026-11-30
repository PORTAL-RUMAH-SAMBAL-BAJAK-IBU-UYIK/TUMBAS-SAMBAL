const PROP_KEY = "ABSENSI_SDI_HIDAYATULLAH_V6_STATE";

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : "getAbsensi";
  if (action === "getAbsensi") {
    const props = PropertiesService.getScriptProperties();
    const raw = props.getProperty(PROP_KEY);
    let payload = {
      settings: null,
      teachers: [],
      records: {},
      quickLogs: []
    };
    if (raw) {
      try {
        payload = JSON.parse(raw);
      } catch (err) {
        payload = { settings: null, teachers: [], records: {}, quickLogs: [] };
      }
    }
    return jsonResponse({ ok: true, payload: payload, updatedAt: new Date().toISOString() });
  }
  return jsonResponse({ ok: false, message: "Action tidak dikenali" });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);

    const bodyText = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const body = JSON.parse(bodyText);

    if (body.action !== "syncAbsensi" || !body.payload) {
      return jsonResponse({ ok: false, message: "Payload tidak valid" });
    }

    const props = PropertiesService.getScriptProperties();
    const rawExisting = props.getProperty(PROP_KEY);
    let current = {
      settings: null,
      teachers: [],
      records: {},
      quickLogs: []
    };

    if (rawExisting) {
      try {
        current = JSON.parse(rawExisting);
      } catch (err) {
        current = { settings: null, teachers: [], records: {}, quickLogs: [] };
      }
    }

    const incoming = body.payload;
    const merged = {
      settings: mergeSettings(current.settings, incoming.settings),
      teachers: mergeTeachers(current.teachers, incoming.teachers),
      records: mergeRecords(current.records, incoming.records),
      quickLogs: mergeQuickLogs(current.quickLogs, incoming.quickLogs)
    };

    props.setProperty(PROP_KEY, JSON.stringify(merged));
    return jsonResponse({ ok: true, updatedAt: new Date().toISOString() });
  } catch (err) {
    return jsonResponse({ ok: false, message: String(err) });
  } finally {
    try {
      lock.releaseLock();
    } catch (e) {}
  }
}

function mergeSettings(prev, next) {
  const base = prev && typeof prev === "object" ? prev : {};
  const add = next && typeof next === "object" ? next : {};
  return Object.assign({}, base, add, { adminPin: "Tahura*1028" });
}

function mergeTeachers(prevList, nextList) {
  const map = {};
  const combined = [].concat(Array.isArray(prevList) ? prevList : [], Array.isArray(nextList) ? nextList : []);
  combined.forEach(function (t) {
    if (!t || !t.name) return;
    const key = String(t.name).trim().toLowerCase();
    if (!map[key]) {
      map[key] = {
        id: t.id || ("t_" + key.replace(/[^a-z0-9]/g, "")),
        name: String(t.name).trim(),
        role: t.role || "Guru / Tenaga Pendidik"
      };
    } else if (t.role && t.role !== "Guru / Tenaga Pendidik") {
      map[key].role = t.role;
    }
  });
  return Object.keys(map).map(function (k) { return map[k]; });
}

function mergeRecords(prevRecs, nextRecs) {
  const out = {};
  const p = prevRecs && typeof prevRecs === "object" ? prevRecs : {};
  const n = nextRecs && typeof nextRecs === "object" ? nextRecs : {};
  const teacherIds = {};

  Object.keys(p).forEach(function (id) { teacherIds[id] = true; });
  Object.keys(n).forEach(function (id) { teacherIds[id] = true; });

  Object.keys(teacherIds).forEach(function (tid) {
    out[tid] = {};
    const pDates = p[tid] || {};
    const nDates = n[tid] || {};
    const dateKeys = {};

    Object.keys(pDates).forEach(function (dk) { dateKeys[dk] = true; });
    Object.keys(nDates).forEach(function (dk) { dateKeys[dk] = true; });

    Object.keys(dateKeys).forEach(function (dk) {
      const a = pDates[dk] || {};
      const b = nDates[dk] || {};
      out[tid][dk] = {
        timeIn: b.timeIn || a.timeIn || "",
        timeOut: b.timeOut || a.timeOut || "",
        status: b.status || a.status || "",
        note: b.note || a.note || ""
      };
    });
  });

  return out;
}

function mergeQuickLogs(prevLogs, nextLogs) {
  const seen = {};
  const result = [];
  const combined = [].concat(Array.isArray(nextLogs) ? nextLogs : [], Array.isArray(prevLogs) ? prevLogs : []);
  combined.forEach(function (item) {
    if (!item) return;
    const key = String(item.name || "") + "_" + String(item.dateKey || "");
    if (!seen[key]) {
      seen[key] = true;
      result.push(item);
    }
  });
  return result.slice(0, 80);
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
