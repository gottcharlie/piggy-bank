// Sync merge tests — no dependencies. Run: node tests/sync-merge.test.mjs
// 1) Extracts the pure SYNC-CORE section from index.html and tests merge/dirty/conflict rules.
// 2) Loads google-sheets-sync.gs in a vm with mocked Apps Script services and a fake
//    spreadsheet, then drives doPost pull/sync/overwrite_remote/add_record end to end.
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import vm from "node:vm";
import { fileURLToPath } from "node:url";

const root = path.dirname(path.dirname(fileURLToPath(import.meta.url)));
let passed = 0;
const pendingTests = [];
function test(name, fn) {
  const r = fn();
  if (r && typeof r.then === "function") {
    pendingTests.push(r.then(() => { passed++; console.log("ok - " + name); }));
  } else {
    passed++;
    console.log("ok - " + name);
  }
}

/* ---------- 1. Client pure merge core (extracted from index.html) ---------- */
const html = fs.readFileSync(path.join(root, "index.html"), "utf8");
const coreStart = html.indexOf("/* SYNC-CORE-START");
const coreEnd = html.indexOf("/* SYNC-CORE-END */");
assert.ok(coreStart >= 0 && coreEnd > coreStart, "SYNC-CORE markers present in index.html");
const coreCode = html.slice(html.indexOf("\n", coreStart) + 1, coreEnd);
const client = {};
vm.createContext(client);
vm.runInContext(
  coreCode +
    "\n;this.__api = { mergeSyncItems, computeSyncDirty, snapshotSyncPayload, compareSyncItems, syncContentHash, countSyncDirty };",
  client
);
const { mergeSyncItems, computeSyncDirty, snapshotSyncPayload, compareSyncItems, countSyncDirty } = client.__api;

const rec = (id, amount, updatedAt, extra = {}) => ({
  id, date: "2026-12-25", type: "expense", amount, currency: "HKD",
  category: "餐饮", accountId: "a1", accountName: "HSBC Red", note: "",
  createdAt: 1000, updatedAt, deleted: false, ...extra,
});

test("offline add: dirty vs empty base, merges into empty remote", () => {
  const local = { records: [rec("r1", 36.5, 2000)], accounts: [], budgets: [], categories: [] };
  const dirty = computeSyncDirty(local, { records: {}, accounts: {}, budgets: {}, categories: {} });
  assert.equal(countSyncDirty(dirty), 1);
  const merged = mergeSyncItems(local.records, [], "records", { dirtyKeys: dirty.records, base: {} });
  assert.equal(merged.items.length, 1);
  assert.equal(JSON.stringify(merged.localWinners), '["r1"]');
});

test("offline delete vs stale copy: tombstone wins, no resurrection", () => {
  const staleLive = rec("r1", 36.5, 2000);
  const tombstone = rec("r1", 36.5, 3000, { deleted: true });
  // End A deleted offline and pushes tombstone; server merges over stale live copy.
  let merged = mergeSyncItems([tombstone], [staleLive], "records", {});
  assert.equal(merged.items[0].deleted, true);
  // End B still holds the stale live copy and syncs later: pull brings tombstone,
  // local stale copy must lose even though B thinks it is unchanged.
  merged = mergeSyncItems([staleLive], [tombstone], "records", {});
  assert.equal(merged.items[0].deleted, true);
  assert.equal(JSON.stringify(merged.remoteWinners), '["r1"]');
  // Even a re-push of the stale copy (full-state push from an old client) loses.
  merged = mergeSyncItems([staleLive], merged.items, "records", {});
  assert.equal(merged.items[0].deleted, true);
});

test("both ends edit same record: newer wins and conflict is surfaced", () => {
  const baseItem = rec("r1", 10, 1000);
  const base = snapshotSyncPayload({ records: [baseItem], accounts: [], budgets: [], categories: [] }).records;
  const localEdit = rec("r1", 20, 3000);
  const remoteEdit = rec("r1", 30, 2000);
  const merged = mergeSyncItems([localEdit], [remoteEdit], "records", {
    dirtyKeys: { r1: 3000 }, base,
  });
  assert.equal(merged.items[0].amount, 20);
  assert.equal(merged.conflicts.length, 1);
  assert.equal(merged.conflicts[0].winner, "local");

  const merged2 = mergeSyncItems([rec("r1", 20, 2000)], [rec("r1", 30, 3000)], "records", {
    dirtyKeys: { r1: 2000 }, base,
  });
  assert.equal(merged2.items[0].amount, 30);
  assert.equal(merged2.conflicts[0].winner, "remote");
});

test("delete vs edit: later timestamp decides, both directions", () => {
  const edit = rec("r1", 99, 4000);
  const del = rec("r1", 10, 3000, { deleted: true });
  assert.equal(mergeSyncItems([edit], [del], "records", {}).items[0].deleted, false);
  assert.equal(mergeSyncItems([rec("r1", 99, 2000)], [del], "records", {}).items[0].deleted, true);
  // Tie on updatedAt: deletion wins (deterministic, prevents flip-flop resurrection).
  assert.ok(compareSyncItems(rec("r1", 10, 3000, { deleted: true }), rec("r1", 10, 3000)) > 0);
});

test("duplicate push idempotency: identical items merge to themselves, not dirty after base update", () => {
  const item = rec("r1", 36.5, 2000);
  const payload = { records: [item], accounts: [], budgets: [], categories: [] };
  const merged = mergeSyncItems([item], [item], "records", {});
  assert.equal(merged.items.length, 1);
  assert.equal(merged.conflicts.length, 0);
  const base = snapshotSyncPayload(payload);
  assert.equal(countSyncDirty(computeSyncDirty(payload, base)), 0);
});

test("budgets/categories/accounts merge incl. tombstones", () => {
  const budget = (key, amount, updatedAt, deleted = false) => ({
    key, month: "DEFAULT", currency: "CNY", category: "", amount,
    scope: "long", updatedAt, deleted,
  });
  let merged = mergeSyncItems([budget("DEFAULT|CNY|", 5000, 2000)], [budget("DEFAULT|CNY|", 6000, 3000)], "budgets", {});
  assert.equal(merged.items[0].amount, 6000);
  merged = mergeSyncItems(
    [{ id: "expense|宠物", kind: "expense", name: "宠物", updatedAt: 2000, deleted: false }],
    [{ id: "expense|宠物", kind: "expense", name: "宠物", updatedAt: 3000, deleted: true }],
    "categories", {}
  );
  assert.equal(merged.items[0].deleted, true);
  const acct = (name, updatedAt, deleted = false) => ({
    id: "a1", name, type: "cash", currency: "HKD", cashbackDesc: "",
    createdAt: 1000, updatedAt, deleted,
  });
  merged = mergeSyncItems([acct("旧名", 2000)], [acct("", 3000, true)], "accounts", {});
  assert.equal(merged.items[0].deleted, true);
});

test("dirty detection ignores updatedAt-only changes and account extra fields", () => {
  const a = { id: "a1", name: "卡", type: "cash", currency: "HKD", cashbackDesc: "", createdAt: 1, updatedAt: 100, deleted: false };
  const base = snapshotSyncPayload({ records: [], accounts: [a], budgets: [], categories: [] });
  const b = { ...a, updatedAt: 999, openingBalance: 500, archived: true, sortOrder: 2 };
  const dirty = computeSyncDirty({ records: [], accounts: [b], budgets: [], categories: [] }, base);
  assert.equal(countSyncDirty(dirty), 0);
});

/* ---------- 2. Apps Script server (mocked services + fake sheet) ---------- */
class FakeRange {
  constructor(sheet, row, col, numRows, numCols) {
    Object.assign(this, { sheet, row, col, numRows, numCols });
  }
  getValues() {
    const out = [];
    for (let r = 0; r < this.numRows; r++) {
      const row = [];
      for (let c = 0; c < this.numCols; c++) {
        row.push((this.sheet.rows[this.row - 1 + r] || [])[this.col - 1 + c] ?? "");
      }
      out.push(row);
    }
    return out;
  }
  setValues(matrix) {
    matrix.forEach((rowVals, r) => {
      const idx = this.row - 1 + r;
      if (!this.sheet.rows[idx]) this.sheet.rows[idx] = [];
      rowVals.forEach((v, c) => { this.sheet.rows[idx][this.col - 1 + c] = v; });
    });
  }
  setValue(v) { this.setValues([[v]]); }
  clearContent() {
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        if (this.sheet.rows[this.row - 1 + r]) this.sheet.rows[this.row - 1 + r][this.col - 1 + c] = "";
      }
    }
    // Trim trailing fully-empty rows like a real sheet's getLastRow would see.
    while (this.sheet.rows.length && this.sheet.rows[this.sheet.rows.length - 1].every((v) => v === "" || v == null)) {
      this.sheet.rows.pop();
    }
  }
}
class FakeSheet {
  constructor(name) { this.name = name; this.rows = []; }
  getName() { return this.name; }
  getLastRow() {
    let last = 0;
    this.rows.forEach((row, i) => {
      if (row.some((v) => String(v ?? "").trim() !== "")) last = i + 1;
    });
    return last;
  }
  getRange(row, col, numRows = 1, numCols = 1) { return new FakeRange(this, row, col, numRows, numCols); }
  setFrozenRows() {}
}
function makeServer() {
  const sheets = {};
  const spreadsheet = {
    getName: () => "piggy-bank-sync-test",
    getSheetByName: (name) => sheets[name] || null,
    insertSheet: (name) => (sheets[name] = new FakeSheet(name)),
  };
  const ctx = {
    console,
    SpreadsheetApp: { getActiveSpreadsheet: () => spreadsheet },
    PropertiesService: {
      getScriptProperties: () => ({ getProperty: (k) => (k === "SYNC_TOKEN" ? "test-token" : null) }),
    },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
    ContentService: {
      MimeType: { JSON: "application/json" },
      createTextOutput: (text) => ({ text, setMimeType() { return this; } }),
    },
    Utilities: {
      formatDate: (d) => d.toISOString().slice(0, 10),
    },
    Session: { getScriptTimeZone: () => "Asia/Hong_Kong" },
  };
  vm.createContext(ctx);
  vm.runInContext(fs.readFileSync(path.join(root, "google-sheets-sync.gs"), "utf8"), ctx);
  const post = (body) => JSON.parse(ctx.doPost({
    postData: { contents: JSON.stringify({ token: "test-token", ...body }) },
  }).text);
  const get = (params) => JSON.parse(ctx.doGet({ parameter: { token: "test-token", ...params } }).text);
  return { post, get, sheets };
}

test("server: sync then pull returns live rows; delete tombstone (amount 0) is retained and returned", () => {
  const srv = makeServer();
  let res = srv.post({ action: "sync", records: [rec("r1", 36.5, 2000)], accounts: [], budgets: [], categories: [] });
  assert.equal(res.ok, true);
  assert.equal(res.records.length, 1);

  // PWA-style minimal tombstone: amount 0, empty date/category (old bug: dropped on read).
  res = srv.post({
    action: "sync",
    records: [{ id: "r1", date: "", type: "expense", amount: 0, currency: "CNY", category: "", accountId: "", accountName: "", note: "", createdAt: 3000, updatedAt: 3000, deleted: true }],
    accounts: [], budgets: [], categories: [],
  });
  assert.equal(res.records[0].deleted, true);

  const pulled = srv.get({ action: "pull" });
  assert.equal(pulled.records.length, 1, "tombstone must be returned by pull");
  assert.equal(pulled.records[0].deleted, true);

  // Stale end re-pushes the old live copy: must be rejected, not resurrect.
  res = srv.post({ action: "sync", records: [rec("r1", 36.5, 2000)], accounts: [], budgets: [], categories: [] });
  assert.equal(res.records[0].deleted, true);
  assert.equal(JSON.stringify(res.rejected.records), '["r1"]');
  assert.equal(res.conflicts.length, 1);
});

test("server: account tombstone with empty name is retained", () => {
  const srv = makeServer();
  srv.post({
    action: "sync", records: [], budgets: [], categories: [],
    accounts: [{ id: "a1", name: "HSBC Red", type: "cash", currency: "HKD", cashbackDesc: "", createdAt: 1000, updatedAt: 1000, deleted: false }],
  });
  srv.post({
    action: "sync", records: [], budgets: [], categories: [],
    accounts: [{ id: "a1", name: "", type: "cash", currency: "CNY", cashbackDesc: "", createdAt: 2000, updatedAt: 2000, deleted: true }],
  });
  const pulled = srv.get({ action: "pull" });
  assert.equal(pulled.accounts.length, 1);
  assert.equal(pulled.accounts[0].deleted, true);
  assert.equal(pulled.accounts[0].openingBalance, 0);
});

test("server: duplicate sync push is idempotent", () => {
  const srv = makeServer();
  const payload = { action: "sync", records: [rec("r1", 10, 2000)], accounts: [], budgets: [], categories: [] };
  srv.post(payload);
  const res = srv.post(payload);
  assert.equal(res.records.length, 1);
  assert.equal(JSON.stringify(res.accepted.records), '["r1"]');
  assert.equal(res.conflicts.length, 0);
});

test("server: overwrite_remote converts absent remote rows to tombstones instead of wiping", () => {
  const srv = makeServer();
  srv.post({ action: "sync", records: [rec("r1", 10, 2000), rec("r2", 20, 2000)], accounts: [], budgets: [], categories: [] });
  const res = srv.post({ action: "overwrite_remote", records: [rec("r1", 11, 3000)], accounts: [], budgets: [], categories: [] });
  const byId = Object.fromEntries(res.records.map((r) => [r.id, r]));
  assert.equal(byId.r1.amount, 11);
  assert.equal(byId.r1.deleted, false);
  assert.equal(byId.r2.deleted, true, "absent row retained as tombstone");
  const pulled = srv.get({ action: "pull" });
  assert.equal(pulled.records.length, 2);
});

test("server: add_record compatible + idempotent with client id", () => {
  const srv = makeServer();
  const body = {
    action: "add_record",
    record: { id: "agent-1", date: "2026-12-25", type: "expense", amount: 38.5, currency: "CNY", category: "餐饮", accountName: "支付宝", note: "午餐" },
  };
  let res = srv.post(body);
  assert.equal(res.ok, true);
  assert.equal(res.added[0].id, "agent-1");
  res = srv.post(body); // retry after timeout must not duplicate
  assert.equal(JSON.stringify(res.duplicates), '["agent-1"]');
  const pulled = srv.get({ action: "pull" });
  assert.equal(pulled.records.filter((r) => !r.deleted).length, 1);
});

test("server: future updatedAt is clamped to server time", () => {
  const srv = makeServer();
  const future = Date.now() + 365 * 24 * 3600 * 1000;
  const res = srv.post({ action: "sync", records: [rec("r1", 10, future)], accounts: [], budgets: [], categories: [] });
  assert.ok(res.records[0].updatedAt <= Date.now() + 1000, "clamped");
  assert.ok(res.records[0].updatedAt < future);
});

test("server: budgets/categories tombstones propagate via pull", () => {
  const srv = makeServer();
  srv.post({
    action: "sync", records: [], accounts: [],
    budgets: [{ key: "DEFAULT|CNY|", month: "DEFAULT", currency: "CNY", category: "", amount: 5000, scope: "long", updatedAt: 2000, deleted: false }],
    categories: [{ id: "expense|宠物", kind: "expense", name: "宠物", updatedAt: 2000, deleted: false }],
  });
  srv.post({
    action: "sync", records: [], accounts: [],
    budgets: [{ key: "DEFAULT|CNY|", month: "DEFAULT", currency: "CNY", category: "", amount: 0, scope: "long", updatedAt: 3000, deleted: true }],
    categories: [{ id: "expense|宠物", kind: "expense", name: "宠物", updatedAt: 3000, deleted: true }],
  });
  const pulled = srv.get({ action: "pull" });
  assert.equal(pulled.budgets[0].deleted, true);
  assert.equal(pulled.categories[0].deleted, true);
});


/* ---------- 3. Client offline queue (extracted sync section with stubs) ---------- */
test("client queue: dirty persists offline, budget versions stable, missing item becomes tombstone", async () => {
  const segStart = html.indexOf("/* SYNC-CORE-START");
  const segEnd = html.indexOf("function csvCell");
  assert.ok(segStart >= 0 && segEnd > segStart);
  const seg = html.slice(html.indexOf("\n", segStart) + 1, segEnd);
  const store = new Map();
  const ctx = {
    console, setTimeout, clearTimeout, Promise, Date, Math, JSON, Object, Array, String, Number, Boolean,
    navigator: { onLine: false },
    window: { addEventListener() {}, confirm: () => true },
    document: { addEventListener() {}, querySelector: () => null, hidden: false },
    localStorage: {
      getItem: (k) => (store.has(k) ? store.get(k) : null),
      setItem: (k, v) => store.set(k, String(v)),
    },
    fetch: () => Promise.reject(new Error("offline")),
    CUR_ORDER: ["CNY", "HKD", "USD"], CAT_SUFFIX: "__cats", STORE_KEY: "pwa-ledger-v1",
    round2: (n) => Math.round(n * 100) / 100,
    pad2: (n) => String(n).padStart(2, "0"),
    esc: (x) => String(x ?? ""),
    toast() {}, renderAll() {}, renderSheet() {}, $: () => null,
    isBuiltinCat: () => false,
    normalizeRecords: (a) => a, normalizeAccounts: (a) => a, normalizeBudgets: (a) => a,
    normalizeBudgetDefaults: (a) => a, normalizeCategories: (a) => a,
    ui: { sheet: null },
    state: {
      records: [rec("r1", 36.5, 2000)],
      accounts: [{ id: "a1", name: "HSBC Red", type: "cash", currency: "HKD", cashbackDesc: "", createdAt: 1000, updatedAt: 1000 }],
      budgets: { "2026-12": { HKD: 2000 } },
      budgetDefaults: {},
      categories: { expense: ["宠物"], income: [] },
    },
  };
  ctx.window.navigator = ctx.navigator;
  vm.createContext(ctx);
  vm.runInContext(seg + `
    ;this.__q = {
      refreshSyncQueue, exportStateToSheetPayload, syncWithGoogleSheet,
      get cfg() { return syncCfg; },
      setBaseFromExport() { syncCfg.base = snapshotSyncPayload(exportStateToSheetPayload(true)); },
    };`, ctx);
  const q = ctx.__q;

  q.refreshSyncQueue(); // first run: snapshot baseline
  const budgetV1 = q.exportStateToSheetPayload(true).budgets[0].updatedAt;
  const budgetV2 = q.exportStateToSheetPayload(true).budgets[0].updatedAt;
  assert.equal(budgetV1, budgetV2, "budget version must not bump on every export");

  q.setBaseFromExport();
  q.refreshSyncQueue();
  assert.equal(Object.keys(q.cfg.dirty.records).length, 0, "clean after base confirmed");

  // Edit without updatedAt bump (e.g. category rename side effect): queue must bump + mark dirty.
  ctx.state.records[0].category = "新类别";
  q.refreshSyncQueue();
  assert.ok(ctx.state.records[0].updatedAt > 2000, "updatedAt bumped on content change");
  assert.ok(q.cfg.dirty.records.r1, "record queued dirty");

  // Deleting a category by removal auto-creates a tombstone in the payload.
  ctx.state.categories.expense = [];
  q.refreshSyncQueue();
  const catTomb = q.exportStateToSheetPayload(true).categories.find((c) => c.id === "expense|宠物");
  assert.ok(catTomb && catTomb.deleted, "category tombstone generated");
  assert.ok(q.cfg.dirty.categories["expense|宠物"]);

  // Offline sync attempt: queue persists in localStorage, nothing lost.
  q.cfg.webAppUrl = "https://example.invalid/exec";
  q.cfg.token = "test-token";
  const ok = await q.syncWithGoogleSheet("sync", { silent: true });
  assert.equal(ok, false);
  const persisted = JSON.parse(store.get("pwa-ledger-sync-v1"));
  assert.ok(persisted.dirty.records.r1, "dirty queue persisted offline");
  assert.ok(persisted.tombstones.categories["expense|宠物"], "tombstone persisted offline");
});

await Promise.all(pendingTests);
console.log(`\nAll ${passed} tests passed.`);
