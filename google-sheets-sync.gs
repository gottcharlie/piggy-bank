/**
 * Piggy Bank · Google Sheet 双向同步与 Agent 自动记账脚本 (Google Apps Script)
 *
 * 同步规则（v0.3）：
 * - 删除以墓碑行保留（deleted=true），pull 必须返回墓碑，其他端据此删除本地副本；
 *   服务端绝不物理删除墓碑行，否则持有旧副本的端会把已删条目重新推回（复活）。
 * - 合并逐条按 id/key：updatedAt 新者胜，平局删除胜，再平局按内容稳定排序；
 *   被拒绝的旧版本在响应 conflicts 中回报，不静默吞掉。
 * - 客户端时钟超前超过 5 分钟的 updatedAt 钳制到服务端时间，避免未来时间戳长期压制其他端。
 *
 * 使用方法：
 * 1. 新建或打开你的 Google Sheet
 * 2. 菜单栏：扩展程序 -> Apps Script
 * 3. 清空默认内容，粘贴本文件全部代码并保存
 * 4. 左侧「项目设置」->「脚本属性」-> 添加属性：
 *      名称：SYNC_TOKEN
 *      值：  自定义一串随机密钥（例如至少 16 位字母数字）
 * 5. 回到编辑器，顶部函数下拉选择 initSheets，点击「运行」并完成授权（会自动创建 4 张工作表）
 * 6. 右上角「部署」->「新建部署」-> 类型选「Web 应用」：
 *      执行身份：我（Me）
 *      谁可以访问：任何人（Anyone）
 * 7. 复制生成的 Web 应用 URL，与 SYNC_TOKEN 一起填入 Piggy Bank App 的「Google Sheet 同步」设置中
 */

var SHEET_SCHEMAS = {
  Records: [
    "id", "date", "type", "amount", "currency",
    "category", "accountId", "accountName", "note",
    "createdAt", "updatedAt", "deleted"
  ],
  Accounts: [
    "id", "name", "type", "currency", "cashbackDesc",
    "createdAt", "updatedAt", "deleted"
  ],
  Budgets: [
    "key", "month", "currency", "category", "amount",
    "scope", "updatedAt", "deleted"
  ],
  Categories: [
    "id", "kind", "name", "updatedAt", "deleted"
  ]
};

var VALID_CURRENCIES = { CNY: true, HKD: true, USD: true };
var VALID_TYPES = { expense: true, income: true };

/* ---------- 一键初始化 4 张工作表 ---------- */
function initSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEET_SCHEMAS).forEach(function (name) {
    ensureSheet_(ss, name, SHEET_SCHEMAS[name]);
  });
}

function ensureSheet_(ss, name, headers) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  var firstRow = sheet.getLastRow() >= 1
    ? sheet.getRange(1, 1, 1, headers.length).getValues()[0]
    : [];
  var needsHeader = firstRow.length < headers.length || headers.some(function (h, i) {
    return String(firstRow[i] || "").trim() !== h;
  });
  if (needsHeader) {
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    } else {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
  }
  sheet.setFrozenRows(1);
  return sheet;
}

/* ---------- 手动编辑表格时自动刷新 updatedAt / 补全 id ---------- */
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    var sheet = e.range.getSheet();
    var name = sheet.getName();
    if (!SHEET_SCHEMAS[name]) return;
    var headers = SHEET_SCHEMAS[name];
    var startRow = Math.max(2, e.range.getRow());
    var endRow = e.range.getLastRow();
    if (endRow < 2) return;
    var now = Date.now();
    var colIdx = {};
    headers.forEach(function (h, i) { colIdx[h] = i + 1; });

    // 如果正在编辑 updatedAt 列本身，不重复触发
    if (e.range.getNumColumns() === 1 && e.range.getColumn() === colIdx.updatedAt) {
      return;
    }

    for (var r = startRow; r <= endRow; r++) {
      var rowVals = sheet.getRange(r, 1, 1, headers.length).getValues()[0];
      var hasContent = rowVals.some(function (v) { return String(v == null ? "" : v).trim() !== ""; });
      if (!hasContent) continue;

      if (colIdx.updatedAt) {
        sheet.getRange(r, colIdx.updatedAt).setValue(now);
      }
      if (colIdx.id && !String(rowVals[colIdx.id - 1] || "").trim()) {
        if (name === "Categories") {
          var kind = String(rowVals[colIdx.kind - 1] || "expense").trim();
          var cname = String(rowVals[colIdx.name - 1] || "").trim();
          if (cname) sheet.getRange(r, colIdx.id).setValue(kind + "|" + cname);
        } else {
          sheet.getRange(r, colIdx.id).setValue(genId_());
        }
      }
      if (name === "Budgets" && colIdx.key && !String(rowVals[colIdx.key - 1] || "").trim()) {
        var m = String(rowVals[colIdx.month - 1] || "DEFAULT").trim() || "DEFAULT";
        var cur = String(rowVals[colIdx.currency - 1] || "CNY").trim() || "CNY";
        var cat = String(rowVals[colIdx.category - 1] || "").trim();
        sheet.getRange(r, colIdx.key).setValue(m + "|" + cur + "|" + cat);
      }
      if (colIdx.createdAt && !toNum_(rowVals[colIdx.createdAt - 1])) {
        sheet.getRange(r, colIdx.createdAt).setValue(now);
      }
      if (colIdx.deleted && String(rowVals[colIdx.deleted - 1] || "").trim() === "") {
        sheet.getRange(r, colIdx.deleted).setValue(false);
      }
    }
  } catch (err) {
    // 忽略 onEdit 中的非致命错误
  }
}

/* ---------- HTTP 入口 ---------- */
function doGet(e) {
  var params = (e && e.parameter) ? e.parameter : {};
  var authErr = verifyToken_(params.token);
  if (authErr) return jsonResp_({ ok: false, error: authErr });

  var action = String(params.action || "ping").trim();
  try {
    if (action === "ping") return handlePing_();
    if (action === "pull") return handlePull_();
    return jsonResp_({ ok: false, error: "Unsupported GET action: " + action });
  } catch (err) {
    return jsonResp_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function doPost(e) {
  var body;
  try {
    var raw = e && e.postData && e.postData.contents ? e.postData.contents : "{}";
    body = JSON.parse(raw);
  } catch (err) {
    return jsonResp_({ ok: false, error: "Invalid JSON body" });
  }

  var authErr = verifyToken_(body.token);
  if (authErr) return jsonResp_({ ok: false, error: authErr });

  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
  } catch (err) {
    return jsonResp_({ ok: false, error: "Server busy, please retry" });
  }

  try {
    var action = String(body.action || "sync").trim();
    if (action === "ping") return handlePing_();
    if (action === "pull") return handlePull_();
    if (action === "sync") return handleSync_(body);
    if (action === "overwrite_remote") return handleOverwriteRemote_(body);
    if (action === "add_record") return handleAddRecord_(body);
    return jsonResp_({ ok: false, error: "Unsupported POST action: " + action });
  } catch (err) {
    return jsonResp_({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    lock.releaseLock();
  }
}

function verifyToken_(token) {
  var expected = PropertiesService.getScriptProperties().getProperty("SYNC_TOKEN");
  if (!expected) {
    return "SYNC_TOKEN 未在 Apps Script 项目设置 -> 脚本属性中配置";
  }
  if (!token || String(token) !== String(expected)) {
    return "Token 校验失败";
  }
  return null;
}

function jsonResp_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ---------- Action 处理 ---------- */
function handlePing_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  initSheets();
  var counts = {};
  Object.keys(SHEET_SCHEMAS).forEach(function (name) {
    var sh = ss.getSheetByName(name);
    counts[name] = Math.max(0, sh.getLastRow() - 1);
  });
  var data = readAllNormalized_(ss, false);
  var liveCounts = {
    Records: data.records.filter(function (x) { return !x.deleted; }).length,
    Accounts: data.accounts.filter(function (x) { return !x.deleted; }).length,
    Budgets: data.budgets.filter(function (x) { return !x.deleted; }).length,
    Categories: data.categories.filter(function (x) { return !x.deleted; }).length
  };
  return jsonResp_({
    ok: true,
    serverTime: Date.now(),
    spreadsheetName: ss.getName(),
    counts: counts,
    liveCounts: liveCounts
  });
}

function handlePull_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var data = readAllNormalized_(ss, true);
  return jsonResp_({
    ok: true,
    serverTime: Date.now(),
    records: data.records,
    accounts: data.accounts,
    budgets: data.budgets,
    categories: data.categories
  });
}

function handleSync_(body) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var remote = readAllNormalized_(ss, true);
  var now = Date.now();

  var acctMerge = mergeByKeyDetailed_(remote.accounts, sanitizeAccounts_(body.accounts, now), "id", "accounts");
  var mergedAccounts = acctMerge.items;
  var acctNameById = {};
  var acctIdByName = {};
  mergedAccounts.forEach(function (a) {
    if (!a.deleted) {
      acctNameById[a.id] = a.name;
      acctIdByName[a.name] = a.id;
    }
  });

  var clientRecords = sanitizeRecords_(body.records, acctNameById, acctIdByName, now);
  var recMerge = mergeByKeyDetailed_(remote.records, clientRecords, "id", "records");
  var mergedRecords = recMerge.items;
  mergedRecords.forEach(function (r) {
    if (r.accountId && acctNameById[r.accountId]) r.accountName = acctNameById[r.accountId];
    else if (!r.accountId && r.accountName && acctIdByName[r.accountName]) r.accountId = acctIdByName[r.accountName];
  });

  var budMerge = mergeByKeyDetailed_(remote.budgets, sanitizeBudgets_(body.budgets, now), "key", "budgets");
  var mergedBudgets = budMerge.items;
  var catMerge = mergeByKeyDetailed_(remote.categories, sanitizeCategories_(body.categories, now), "id", "categories");
  var mergedCategories = catMerge.items;

  writeSheetRows_(ss, "Accounts", SHEET_SCHEMAS.Accounts, mergedAccounts);
  writeSheetRows_(ss, "Records", SHEET_SCHEMAS.Records, mergedRecords);
  writeSheetRows_(ss, "Budgets", SHEET_SCHEMAS.Budgets, mergedBudgets);
  writeSheetRows_(ss, "Categories", SHEET_SCHEMAS.Categories, mergedCategories);

  return jsonResp_({
    ok: true,
    serverTime: Date.now(),
    records: mergedRecords,
    accounts: mergedAccounts,
    budgets: mergedBudgets,
    categories: mergedCategories,
    conflicts: recMerge.conflicts.concat(acctMerge.conflicts, budMerge.conflicts, catMerge.conflicts),
    accepted: {
      records: recMerge.accepted, accounts: acctMerge.accepted,
      budgets: budMerge.accepted, categories: catMerge.accepted
    },
    rejected: {
      records: recMerge.rejected, accounts: acctMerge.rejected,
      budgets: budMerge.rejected, categories: catMerge.rejected
    }
  });
}

function handleOverwriteRemote_(body) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var now = Date.now();
  var remote = readAllNormalized_(ss, true);

  var accounts = sanitizeAccounts_(body.accounts, now);
  var acctNameById = {};
  var acctIdByName = {};
  accounts.forEach(function (a) {
    if (!a.deleted) {
      acctNameById[a.id] = a.name;
      acctIdByName[a.name] = a.id;
    }
  });
  var records = sanitizeRecords_(body.records, acctNameById, acctIdByName, now);
  var budgets = sanitizeBudgets_(body.budgets, now);
  var categories = sanitizeCategories_(body.categories, now);

  /* 覆盖不物理清除云端独有条目：转为墓碑保留，其他端同步时据此删除，避免复活 */
  accounts = retainAbsentAsTombstones_(remote.accounts, accounts, "id", now);
  records = retainAbsentAsTombstones_(remote.records, records, "id", now);
  budgets = retainAbsentAsTombstones_(remote.budgets, budgets, "key", now);
  categories = retainAbsentAsTombstones_(remote.categories, categories, "id", now);

  writeSheetRows_(ss, "Accounts", SHEET_SCHEMAS.Accounts, accounts);
  writeSheetRows_(ss, "Records", SHEET_SCHEMAS.Records, records);
  writeSheetRows_(ss, "Budgets", SHEET_SCHEMAS.Budgets, budgets);
  writeSheetRows_(ss, "Categories", SHEET_SCHEMAS.Categories, categories);

  return jsonResp_({
    ok: true,
    serverTime: Date.now(),
    records: records,
    accounts: accounts,
    budgets: budgets,
    categories: categories
  });
}

/**
 * 专为 Agent 提供的快捷记账接口
 * 请求体示例：
 * {
 *   "token": "YOUR_TOKEN",
 *   "action": "add_record",
 *   "record": { "date": "2026-12-25", "type": "expense", "amount": 38.5, "currency": "CNY", "category": "餐饮", "accountName": "支付宝", "note": "午餐" }
 * }
 * 或传 "records": [ ... ] 批量追加
 */
function handleAddRecord_(body) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var remote = readAllNormalized_(ss, true);
  var now = Date.now();

  var acctNameById = {};
  var acctIdByName = {};
  remote.accounts.forEach(function (a) {
    if (!a.deleted) {
      acctNameById[a.id] = a.name;
      acctIdByName[a.name] = a.id;
    }
  });

  var inputList = [];
  if (Array.isArray(body.records)) inputList = body.records;
  else if (body.record && typeof body.record === "object") inputList = [body.record];
  else return jsonResp_({ ok: false, error: "请提供 record 或 records" });

  var toAdd = sanitizeRecords_(inputList, acctNameById, acctIdByName, now);
  if (!toAdd.length) return jsonResp_({ ok: false, error: "没有有效的流水记录" });

  var existingById = {};
  remote.records.forEach(function (r) { existingById[r.id] = r; });
  var duplicates = toAdd.filter(function (r) { return !!existingById[r.id]; })
    .map(function (r) { return r.id; });
  var mergeRes = mergeByKeyDetailed_(remote.records, toAdd, "id", "records");
  writeSheetRows_(ss, "Records", SHEET_SCHEMAS.Records, mergeRes.items);

  return jsonResp_({
    ok: true,
    serverTime: Date.now(),
    added: toAdd,
    duplicates: duplicates,
    conflicts: mergeRes.conflicts
  });
}

/* ---------- 读写与归一化 ---------- */
function readAllNormalized_(ss, backfill) {
  var now = Date.now();
  var rawAccounts = readSheetObjects_(ss, "Accounts", SHEET_SCHEMAS.Accounts);
  var accounts = [];
  var acctDirty = false;
  var acctNameById = {};
  var acctIdByName = {};

  rawAccounts.forEach(function (row) {
    var name = String(row.name || "").trim();
    var rowDeleted = toBool_(row.deleted);
    if (!name && !rowDeleted) return; /* 删除墓碑即使 name 为空也必须保留并返回 */
    var id = String(row.id || "").trim();
    var createdAt = toNum_(row.createdAt);
    var updatedAt = toNum_(row.updatedAt);
    if (!id) { id = genId_(); acctDirty = true; }
    if (!createdAt) { createdAt = now; acctDirty = true; }
    if (!updatedAt) { updatedAt = createdAt; acctDirty = true; }
    var deleted = rowDeleted;
    var item = {
      id: id,
      name: name.slice(0, 80),
      type: String(row.type || "cash").trim().slice(0, 30) || "cash",
      currency: VALID_CURRENCIES[row.currency] ? row.currency : "CNY",
      cashbackDesc: String(row.cashbackDesc || "").slice(0, 160),
      createdAt: createdAt,
      updatedAt: updatedAt,
      deleted: deleted,
      /* Sheet 无对应列的扩展字段默认值；客户端本地值优先，见 PWA applyAuthoritative */
      openingBalance: 0,
      archived: false,
      sortOrder: 0
    };
    accounts.push(item);
    if (!deleted) {
      acctNameById[item.id] = item.name;
      acctIdByName[item.name] = item.id;
    }
  });
  if (backfill && acctDirty) writeSheetRows_(ss, "Accounts", SHEET_SCHEMAS.Accounts, accounts);

  var rawRecords = readSheetObjects_(ss, "Records", SHEET_SCHEMAS.Records);
  var records = [];
  var recDirty = false;
  rawRecords.forEach(function (row) {
    var rowDeleted = toBool_(row.deleted);
    var amount = Number(row.amount);
    if (!rowDeleted && (!isFinite(amount) || amount <= 0)) return;
    var dateStr = normalizeDate_(row.date);
    if (!dateStr && !rowDeleted) return; /* 删除墓碑即使金额为 0 / 日期为空也必须保留并返回 */
    var type = String(row.type || "expense").trim();
    if (!VALID_TYPES[type]) type = "expense";
    var currency = String(row.currency || "CNY").trim().toUpperCase();
    if (!VALID_CURRENCIES[currency]) currency = "CNY";
    var id = String(row.id || "").trim();
    var createdAt = toNum_(row.createdAt);
    var updatedAt = toNum_(row.updatedAt);
    var accountId = String(row.accountId || "").trim();
    var accountName = String(row.accountName || "").trim();

    if (!id) { id = genId_(); recDirty = true; }
    if (!createdAt) { createdAt = now; recDirty = true; }
    if (!updatedAt) { updatedAt = createdAt; recDirty = true; }
    if (!accountId && accountName && acctIdByName[accountName]) {
      accountId = acctIdByName[accountName];
      recDirty = true;
    } else if (accountId && acctNameById[accountId] && accountName !== acctNameById[accountId]) {
      accountName = acctNameById[accountId];
      recDirty = true;
    }

    records.push({
      id: id,
      date: dateStr,
      type: type,
      amount: isFinite(amount) ? round2_(amount) : 0,
      currency: currency,
      category: String(row.category || "其他").trim().slice(0, 80) || "其他",
      accountId: accountId,
      accountName: accountName,
      note: String(row.note || "").slice(0, 200),
      createdAt: createdAt,
      updatedAt: updatedAt,
      deleted: rowDeleted
    });
  });
  if (backfill && recDirty) writeSheetRows_(ss, "Records", SHEET_SCHEMAS.Records, records);

  var rawBudgets = readSheetObjects_(ss, "Budgets", SHEET_SCHEMAS.Budgets);
  var budgets = [];
  var budDirty = false;
  rawBudgets.forEach(function (row) {
    var month = String(row.month || "DEFAULT").trim() || "DEFAULT";
    var currency = String(row.currency || "CNY").trim().toUpperCase();
    if (!VALID_CURRENCIES[currency]) return;
    var category = String(row.category || "").trim().slice(0, 80);
    var key = String(row.key || "").trim();
    var expectedKey = month + "|" + currency + "|" + category;
    if (!key) { key = expectedKey; budDirty = true; }
    var updatedAt = toNum_(row.updatedAt);
    if (!updatedAt) { updatedAt = now; budDirty = true; }
    var amount = Number(row.amount);
    if (!isFinite(amount) || amount < 0) amount = 0;
    budgets.push({
      key: key,
      month: month,
      currency: currency,
      category: category,
      amount: round2_(amount),
      scope: String(row.scope || (month === "DEFAULT" ? "long" : "custom")).trim(),
      updatedAt: updatedAt,
      deleted: toBool_(row.deleted)
    });
  });
  if (backfill && budDirty) writeSheetRows_(ss, "Budgets", SHEET_SCHEMAS.Budgets, budgets);

  var rawCategories = readSheetObjects_(ss, "Categories", SHEET_SCHEMAS.Categories);
  var categories = [];
  var catDirty = false;
  rawCategories.forEach(function (row) {
    var kind = String(row.kind || "expense").trim();
    if (!VALID_TYPES[kind]) return;
    var name = String(row.name || "").trim().slice(0, 80);
    var rowDeleted = toBool_(row.deleted);
    if (!name && !rowDeleted) return;
    var id = String(row.id || "").trim();
    if (!id && !name) return;
    if (!id) { id = kind + "|" + name; catDirty = true; }
    var updatedAt = toNum_(row.updatedAt);
    if (!updatedAt) { updatedAt = now; catDirty = true; }
    categories.push({
      id: id,
      kind: kind,
      name: name,
      updatedAt: updatedAt,
      deleted: rowDeleted
    });
  });
  if (backfill && catDirty) writeSheetRows_(ss, "Categories", SHEET_SCHEMAS.Categories, categories);

  return {
    records: records,
    accounts: accounts,
    budgets: budgets,
    categories: categories
  };
}

function readSheetObjects_(ss, name, headers) {
  var sheet = ensureSheet_(ss, name, headers);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var vals = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var obj = {};
    var empty = true;
    for (var j = 0; j < headers.length; j++) {
      var v = vals[i][j];
      obj[headers[j]] = v;
      if (String(v == null ? "" : v).trim() !== "") empty = false;
    }
    if (!empty) out.push(obj);
  }
  return out;
}

function writeSheetRows_(ss, name, headers, rows) {
  var sheet = ensureSheet_(ss, name, headers);
  var maxRows = sheet.getLastRow();
  if (maxRows >= 2) {
    sheet.getRange(2, 1, maxRows - 1, headers.length).clearContent();
  }
  if (!rows || !rows.length) return;
  var matrix = rows.map(function (item) {
    return headers.map(function (h) {
      var v = item[h];
      if (v === undefined || v === null) return "";
      if (h === "deleted") return Boolean(v);
      return v;
    });
  });
  sheet.getRange(2, 1, matrix.length, headers.length).setValues(matrix);
}

function sanitizeAccounts_(arr, now) {
  if (!Array.isArray(arr)) return [];
  var out = [];
  arr.forEach(function (a) {
    if (!a || typeof a !== "object") return;
    var name = String(a.name || "").trim();
    if (!name && !a.deleted) return;
    var id = String(a.id || "").trim() || genId_();
    var createdAt = toNum_(a.createdAt) || now;
    var updatedAt = clampFuture_(toNum_(a.updatedAt) || createdAt, now);
    var item = {
      id: id,
      name: name.slice(0, 80),
      type: String(a.type || "cash").trim().slice(0, 30) || "cash",
      currency: VALID_CURRENCIES[a.currency] ? a.currency : "CNY",
      cashbackDesc: String(a.cashbackDesc || "").slice(0, 160),
      createdAt: createdAt,
      updatedAt: updatedAt,
      deleted: toBool_(a.deleted)
    };
    if (typeof a.openingBalance === "number" && isFinite(a.openingBalance)) item.openingBalance = a.openingBalance;
    if (typeof a.archived === "boolean") item.archived = a.archived;
    if (typeof a.sortOrder === "number" && isFinite(a.sortOrder)) item.sortOrder = a.sortOrder;
    out.push(item);
  });
  return out;
}

function sanitizeRecords_(arr, acctNameById, acctIdByName, now) {
  if (!Array.isArray(arr)) return [];
  var out = [];
  arr.forEach(function (r) {
    if (!r || typeof r !== "object") return;
    var deleted = toBool_(r.deleted);
    var id = String(r.id || r.clientRequestId || "").trim() || genId_();
    var createdAt = toNum_(r.createdAt) || now;
    var updatedAt = clampFuture_(toNum_(r.updatedAt) || createdAt, now);
    var amount = Number(r.amount);
    if (!deleted && (!isFinite(amount) || amount <= 0)) return;
    var dateStr = normalizeDate_(r.date) || Utilities.formatDate(new Date(now), Session.getScriptTimeZone(), "yyyy-MM-dd");
    var type = VALID_TYPES[r.type] ? r.type : "expense";
    var currency = VALID_CURRENCIES[r.currency] ? r.currency : "CNY";
    var accountId = String(r.accountId || "").trim();
    var accountName = String(r.accountName || "").trim();
    if (!accountId && accountName && acctIdByName[accountName]) accountId = acctIdByName[accountName];
    if (accountId && acctNameById[accountId]) accountName = acctNameById[accountId];
    out.push({
      id: id,
      date: dateStr,
      type: type,
      amount: isFinite(amount) ? round2_(amount) : 0,
      currency: currency,
      category: String(r.category || "其他").trim().slice(0, 80) || "其他",
      accountId: accountId,
      accountName: accountName,
      note: String(r.note || "").slice(0, 200),
      createdAt: createdAt,
      updatedAt: updatedAt,
      deleted: deleted
    });
  });
  return out;
}

function sanitizeBudgets_(arr, now) {
  if (!Array.isArray(arr)) return [];
  var out = [];
  arr.forEach(function (b) {
    if (!b || typeof b !== "object") return;
    var month = String(b.month || "DEFAULT").trim() || "DEFAULT";
    var currency = VALID_CURRENCIES[b.currency] ? b.currency : "CNY";
    var category = String(b.category || "").trim().slice(0, 80);
    var key = String(b.key || "").trim() || (month + "|" + currency + "|" + category);
    var updatedAt = clampFuture_(toNum_(b.updatedAt) || now, now);
    var amount = Number(b.amount);
    if (!isFinite(amount) || amount < 0) amount = 0;
    out.push({
      key: key,
      month: month,
      currency: currency,
      category: category,
      amount: round2_(amount),
      scope: String(b.scope || (month === "DEFAULT" ? "long" : "custom")).trim(),
      updatedAt: updatedAt,
      deleted: toBool_(b.deleted)
    });
  });
  return out;
}

function sanitizeCategories_(arr, now) {
  if (!Array.isArray(arr)) return [];
  var out = [];
  arr.forEach(function (c) {
    if (!c || typeof c !== "object") return;
    var kind = VALID_TYPES[c.kind] ? c.kind : "expense";
    var name = String(c.name || "").trim().slice(0, 80);
    if (!name && !c.deleted) return;
    var id = String(c.id || "").trim() || (kind + "|" + name);
    var updatedAt = clampFuture_(toNum_(c.updatedAt) || now, now);
    out.push({
      id: id,
      kind: kind,
      name: name,
      updatedAt: updatedAt,
      deleted: toBool_(c.deleted)
    });
  });
  return out;
}

/* SYNC-CORE-START 与 PWA index.html 中同名规则保持一致；tests 会抽取本段验证 */
function stableSyncString_(v) {
  if (v === null || v === undefined) return "null";
  if (Array.isArray(v)) return "[" + v.map(stableSyncString_).join(",") + "]";
  if (typeof v === "object") {
    return "{" + Object.keys(v).sort().map(function (k) {
      return JSON.stringify(k) + ":" + stableSyncString_(v[k]);
    }).join(",") + "}";
  }
  return JSON.stringify(v);
}
function compareSyncItems_(a, b) {
  var ua = toNum_(a && a.updatedAt), ub = toNum_(b && b.updatedAt);
  if (ua !== ub) return ua > ub ? 1 : -1;
  var da = !!(a && a.deleted), db = !!(b && b.deleted);
  if (da !== db) return da ? 1 : -1;
  var sa = stableSyncString_(a), sb = stableSyncString_(b);
  if (sa === sb) return 0;
  return sa > sb ? 1 : -1;
}
/* SYNC-CORE-END */

function mergeByKeyDetailed_(remoteArr, clientArr, keyField, kind) {
  var map = {};
  var order = [];
  var conflicts = [], accepted = [], rejected = [];
  remoteArr.forEach(function (item) {
    var k = String(item[keyField] || "");
    if (!k) return;
    if (!map[k]) order.push(k);
    map[k] = item;
  });
  clientArr.forEach(function (item) {
    var k = String(item[keyField] || "");
    if (!k) return;
    if (!map[k]) {
      map[k] = item;
      order.push(k);
      accepted.push(k);
      return;
    }
    var existing = map[k];
    if (stableSyncString_(existing) === stableSyncString_(item)) {
      accepted.push(k); /* 幂等重复推送 */
      return;
    }
    if (compareSyncItems_(item, existing) > 0) {
      map[k] = item;
      accepted.push(k);
    } else {
      rejected.push(k);
      conflicts.push({
        kind: kind || "items", key: k, winner: "remote",
        localUpdatedAt: toNum_(item.updatedAt),
        remoteUpdatedAt: toNum_(existing.updatedAt),
        localDeleted: !!item.deleted,
        remoteDeleted: !!existing.deleted
      });
    }
  });
  return {
    items: order.map(function (k) { return map[k]; }),
    conflicts: conflicts, accepted: accepted, rejected: rejected
  };
}
function mergeByKey_(remoteArr, clientArr, keyField) {
  return mergeByKeyDetailed_(remoteArr, clientArr, keyField).items;
}
function retainAbsentAsTombstones_(remoteArr, clientArr, keyField, now) {
  var clientKeys = {};
  clientArr.forEach(function (item) { clientKeys[String(item[keyField] || "")] = true; });
  var out = clientArr.slice();
  remoteArr.forEach(function (item) {
    var k = String(item[keyField] || "");
    if (!k || clientKeys[k]) return;
    var tomb = {};
    Object.keys(item).forEach(function (f) { tomb[f] = item[f]; });
    tomb.deleted = true;
    tomb.updatedAt = Math.max(now, toNum_(item.updatedAt));
    out.push(tomb);
  });
  return out;
}
function clampFuture_(updatedAt, now) {
  return updatedAt > now + 300000 ? now : updatedAt;
}

/* ---------- 小工具 ---------- */
function genId_() {
  return Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
}

function toNum_(v) {
  var n = Number(v);
  return isFinite(n) && n > 0 ? Math.floor(n) : 0;
}

function toBool_(v) {
  if (v === true) return true;
  var s = String(v || "").trim().toLowerCase();
  return s === "true" || s === "1" || s === "yes";
}

function round2_(n) {
  return Math.round(n * 100) / 100;
}

function normalizeDate_(v) {
  if (!v) return "";
  if (Object.prototype.toString.call(v) === "[object Date]" && !isNaN(v.getTime())) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  var s = String(v).trim();
  var m = s.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);
  if (!m) return "";
  var mm = ("0" + m[2]).slice(-2);
  var dd = ("0" + m[3]).slice(-2);
  return m[1] + "-" + mm + "-" + dd;
}
