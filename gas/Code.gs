/**
 * @OnlyCurrentDoc
 * 肉枝管理表 共有用 Google Apps Script
 * （@OnlyCurrentDoc：このスプレッドシート以外には触れない設定です）
 * スプレッドシートの「拡張機能 → Apps Script」に、この中身をそのまま貼り付けて使います。
 * 合言葉はこのファイルには書きません。「プロジェクトの設定 → スクリプト プロパティ」に
 * PASSCODE という名前で登録してください。
 */
const SHEET_ROWS = "入庫";
const SHEET_MEMO = "覚え";
// [アプリ側の名前, シートの見出し, 種類] 種類 t=文字 n=数値
const COLS = [
  ["id", "ID", "t"], ["date", "入庫日", "t"], ["kind", "種類", "t"], ["name", "品名・部位", "t"],
  ["no", "個体識別番号", "t"], ["origin", "産地", "t"], ["kg", "kg", "n"], ["qty", "数量", "n"],
  ["price", "単価", "n"], ["amount", "金額", "n"], ["serial", "ラベル番号", "t"], ["gtin", "商品コード", "t"],
  ["proc", "加工日", "t"], ["stockKg", "棚卸kg", "n"], ["stockAmount", "棚卸金額", "n"], ["stockAt", "棚卸日", "t"],
  ["createdAt", "登録日時", "n"], ["updatedAt", "更新日時", "n"], ["deletedAt", "削除日時", "n"],
];
const CLIENT_KEYS = ["id", "date", "kind", "name", "no", "origin", "kg", "qty", "price", "serial", "gtin", "proc", "stockKg", "stockAt", "createdAt", "updatedAt"];

function doGet() {
  return out({ ok: true, app: "nikueda" });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false, error: "bad_request" }); }
  const gate = checkPass(req && req.pass);
  if (gate) return out(gate);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return out({ ok: false, error: "busy" });
  try {
    if (req.action === "check") return out({ ok: true });
    if (req.action === "sync") return out(sync(req));
    return out({ ok: false, error: "unknown_action" });
  } catch (err) {
    console.error(err);
    return out({ ok: false, error: "server_error" });
  } finally {
    lock.releaseLock();
  }
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// 合言葉の確認。15分のうちに20回まちがえると、15分間だれも使えなくなる（総当たり対策）
function checkPass(pass) {
  const secret = PropertiesService.getScriptProperties().getProperty("PASSCODE");
  if (!secret) return { ok: false, error: "no_passcode_set" };
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get("fails") || 0);
  if (fails >= 20) return { ok: false, error: "locked" };
  if (typeof pass !== "string" || digest(pass) !== digest(secret)) {
    cache.put("fails", String(fails + 1), 900);
    Utilities.sleep(800);
    return { ok: false, error: "bad_pass" };
  }
  return null;
}
function digest(s) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8));
}

function rowsSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_ROWS);
  if (!sh) sh = ss.insertSheet(SHEET_ROWS);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS.map((c) => c[1])]).setFontWeight("bold");
    sh.setFrozenRows(1);
  }
  return sh;
}
function memoSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_MEMO);
  if (!sh) sh = ss.insertSheet(SHEET_MEMO);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, 4).setValues([["種別", "キー", "種類", "部位・産地"]]).setFontWeight("bold");
    sh.setFrozenRows(1);
  }
  return sh;
}

function cell(v, type) {
  if (type === "n") return v === "" || v === null ? 0 : Number(v) || 0;
  if (v instanceof Date) return Utilities.formatDate(v, "Asia/Tokyo", "yyyy-MM-dd");
  return v === null || v === undefined ? "" : String(v);
}

function readRows(sh) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const idx = COLS.map((c) => head.indexOf(c[1]));
  return sh.getRange(2, 1, last - 1, head.length).getValues()
    .map((v) => { const r = {}; COLS.forEach((c, i) => { r[c[0]] = cell(idx[i] < 0 ? "" : v[idx[i]], c[2]); }); return r; })
    .filter((r) => r.id);
}

function writeRows(sh, rows) {
  // アプリで消した行（削除日時あり）は下にまとめる
  rows.sort((a, b) => (a.deletedAt ? 1 : 0) - (b.deletedAt ? 1 : 0) || (b.date || "").localeCompare(a.date || "") || b.createdAt - a.createdAt);
  rows.forEach((r) => {
    r.amount = Math.round((r.kg || 0) * (r.price || 0));
    r.stockAmount = Math.round((r.stockKg || 0) * (r.price || 0));
  });
  const last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, Math.max(sh.getLastColumn(), COLS.length)).clearContent();
  sh.getRange(1, 1, 1, COLS.length).setValues([COLS.map((c) => c[1])]);
  if (!rows.length) return;
  const range = sh.getRange(2, 1, rows.length, COLS.length);
  // 文字の列は文字のまま保存（日付や番号が勝手に変わらないように）
  COLS.forEach((c, i) => { if (c[2] === "t") sh.getRange(2, i + 1, rows.length, 1).setNumberFormat("@"); });
  range.setValues(rows.map((r) => COLS.map((c) => (c[0] === "deletedAt" && !r.deletedAt ? "" : r[c[0]] === undefined ? "" : r[c[0]]))));
}

function clean(c) {
  const r = {};
  COLS.forEach((col) => { if (CLIENT_KEYS.indexOf(col[0]) >= 0) r[col[0]] = cell(c[col[0]], col[2]); });
  r.deletedAt = 0;
  return r;
}

function sync(req) {
  const sh = rowsSheet();
  const data = readRows(sh);
  const byId = {};
  data.forEach((r) => { byId[r.id] = r; });
  const now = Date.now();
  let changed = false;
  (req.changes || []).forEach((c) => {
    if (!c || !c.id) return;
    const inc = clean(c);
    const cur = byId[inc.id];
    if (cur) {
      if (cur.updatedAt > inc.updatedAt) return; // こちらの方が新しい
      if (cur.deletedAt && cur.deletedAt > inc.updatedAt) return; // あとで削除されている
      Object.assign(cur, inc);
      changed = true;
      return;
    }
    // 別の端末が同じラベルをすでに登録していたら、二重にしない
    if (inc.serial && data.some((x) => !x.deletedAt && x.serial === inc.serial && x.gtin === inc.gtin)) return;
    data.push(inc); byId[inc.id] = inc; changed = true;
  });
  (req.deletes || []).forEach((d) => {
    const cur = d && byId[d.id];
    const at = Number(d && d.at) || now;
    if (cur && !cur.deletedAt && cur.updatedAt <= at) { cur.deletedAt = at; changed = true; }
  });
  if (changed) writeRows(sh, data);
  const memo = syncMemo(req.products || {}, req.origins || {});
  return {
    ok: true,
    rows: data.filter((r) => !r.deletedAt).map((r) => { const o = {}; CLIENT_KEYS.forEach((k) => { o[k] = r[k]; }); return o; }),
    products: memo.products,
    origins: memo.origins,
    serverTime: now,
  };
}

function syncMemo(products, origins) {
  const sh = memoSheet();
  const last = sh.getLastRow();
  const p = {}, o = {};
  if (last > 1) sh.getRange(2, 1, last - 1, 4).getValues().forEach((v) => {
    const key = cell(v[1], "t");
    if (!key) return;
    if (v[0] === "商品コード") p[key] = { kind: cell(v[2], "t"), name: cell(v[3], "t") };
    if (v[0] === "産地") o[key] = cell(v[3], "t");
  });
  let changed = false;
  Object.keys(products).forEach((k) => { const v = products[k]; if (v && v.name) { p[k] = { kind: String(v.kind || ""), name: String(v.name) }; changed = true; } });
  Object.keys(origins).forEach((k) => { if (origins[k]) { o[k] = String(origins[k]); changed = true; } });
  if (changed) {
    const values = Object.keys(p).map((k) => ["商品コード", k, p[k].kind, p[k].name])
      .concat(Object.keys(o).map((k) => ["産地", k, "", o[k]]));
    if (last > 1) sh.getRange(2, 1, last - 1, 4).clearContent();
    if (values.length) {
      sh.getRange(2, 2, values.length, 1).setNumberFormat("@");
      sh.getRange(2, 1, values.length, 4).setValues(values);
    }
  }
  return { products: p, origins: o };
}
