/**
 * @OnlyCurrentDoc
 * 肉枝管理表 共有用 Google Apps Script
 * （@OnlyCurrentDoc：このスプレッドシート以外には触れない設定です）
 * スプレッドシートの「拡張機能 → Apps Script」に、この中身をそのまま貼り付けて使います。
 * 合言葉はこのファイルには書きません。「プロジェクトの設定 → スクリプト プロパティ」に
 * PASSCODE という名前で登録してください。
 * ラベルをAIで読む場合は、GoogleのAPIキーも同じ場所に GEMINI_API_KEY という名前で登録します
 * （キーもこのファイルやアプリには書きません）。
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
  // ラベルの読み取りはシートに触らないので、順番待ちなしで実行
  if (req.action === "read") {
    try { return out(readLabels(req)); } catch (err) { console.error(err); return out(aiFail(err)); }
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return out({ ok: false, error: "busy" });
  try {
    if (req.action === "check") return out({ ok: true, ai: hasAi() });
    if (req.action === "sync") { const r = sync(req); r.ai = hasAi(); return out(r); }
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
    if (inc.serial && data.some((x) => !x.deletedAt && x.serial === inc.serial && (!x.gtin || !inc.gtin || x.gtin === inc.gtin))) return;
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

// ===== ラベルをAI（Google Gemini）で読む =====
// 写真はこのスクリプトからGoogleのAIにだけ送られ、結果を返したら保存しません。
function hasAi() {
  return !!PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY");
}
const LABEL_PROMPT = [
  "これは牛肉の箱に貼られた出荷ラベルの写真です。写っているラベルを1枚ずつ読み取ってください。",
  "各ラベルについて次を答えてください。読めない項目は空文字にしてください。推測で埋めないでください。",
  "origin: 産地の都道府県（例「愛知県産」なら「愛知県」）。",
  "part: 品名・部位名。品種（黒毛和種など）や「和牛」「牛」、メス・オスは除く（例「黒毛和種 牛 前チマキ」→「前チマキ」、「和牛内ヒラ」→「内ヒラ」）。",
  "origin は「原産地名」「産地」の欄。銘柄名（〇〇畜産など）や会社名は産地ではありません。",
  "no: 牛個体識別番号（10桁の数字）。",
  "kg: 一番大きく印字されている重量の数字（例 4.4）。小さい方の重量ではありません。",
  "serial: 「シリアルNO」やラベル左下などにある6桁前後のラベル番号。",
  "proc: 加工年月日（例 26.11.19）。",
].join("\n");
// 使うモデルの候補（上から順に試します）。スクリプト プロパティの GEMINI_MODEL があればそれを最初に使います
const AI_MODELS = ["gemini-2.5-flash-lite", "gemini-flash-lite-latest", "gemini-2.5-flash", "gemini-flash-latest"];

function gemini(model, key, body) {
  return UrlFetchApp.fetch("https://generativelanguage.googleapis.com/v1beta/models/" + encodeURIComponent(model) + ":generateContent", {
    method: "post", contentType: "application/json", headers: { "x-goog-api-key": key },
    payload: JSON.stringify(body), muteHttpExceptions: true,
  });
}

function apiMessage(res) {
  try { return String(JSON.parse(res.getContentText()).error.message || "").slice(0, 120); } catch (err) { return ""; }
}

// 例外を、アプリに出せる短い理由にする（キーは含みません）
function aiFail(err) {
  const m = String((err && err.message) || err);
  if (/permission|権限|許可|authoriz/i.test(m)) return { ok: false, error: "ai_perm" };
  return { ok: false, error: "ai_error", detail: m.slice(0, 120) };
}

/**
 * AIの動作確認用。Apps Scriptのエディタ上部の関数の選び欄で「testAi」を選んで「実行」を押します。
 * 初回は外部サービスへの接続の許可を求められるので、許可してください。結果は下の「実行ログ」に出ます。
 */
function testAi() {
  const key = PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY");
  if (!key) { console.log("GEMINI_API_KEY が登録されていません"); return; }
  const own = PropertiesService.getScriptProperties().getProperty("GEMINI_MODEL");
  const body = { contents: [{ parts: [{ text: "「OK」とだけ答えてください" }] }] };
  for (const model of (own ? [own] : []).concat(AI_MODELS.filter((m) => m !== own))) {
    const res = gemini(model, key, body);
    const code = res.getResponseCode();
    console.log(model + " → HTTP " + code + (code === 200 ? "（使えます）" : "：" + apiMessage(res)));
    if (code === 200) return;
  }
}

function readLabels(req) {
  const key = PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY");
  if (!key) return { ok: false, error: "no_api_key" };
  const image = String(req.image || "");
  const mime = /^image\/(jpeg|png|webp)$/.test(req.mime) ? req.mime : "image/jpeg";
  if (!image || image.length > 8000000 || !/^[A-Za-z0-9+/=]+$/.test(image)) return { ok: false, error: "bad_image" };
  const own = PropertiesService.getScriptProperties().getProperty("GEMINI_MODEL");
  const str = { type: "STRING" };
  const body = {
    contents: [{ parts: [{ inline_data: { mime_type: mime, data: image } }, { text: LABEL_PROMPT }] }],
    generationConfig: {
      temperature: 0,
      responseMimeType: "application/json",
      responseSchema: {
        type: "OBJECT",
        properties: { labels: { type: "ARRAY", items: { type: "OBJECT", properties: { origin: str, part: str, no: str, kg: { type: "NUMBER" }, serial: str, proc: str } } } },
        required: ["labels"],
      },
    },
  };
  // モデルが終了・改名されていたら（404）、次の候補で読み直す
  const models = (own ? [own] : []).concat(AI_MODELS.filter((m) => m !== own));
  let res, code, model;
  for (model of models) {
    res = gemini(model, key, body);
    code = res.getResponseCode();
    if (code !== 404) break;
    console.error("モデルが見つかりません: " + model);
  }
  if (code === 429) return { ok: false, error: "ai_busy" };
  if (code === 401 || code === 403 || (code === 400 && /API[_ ]?key/i.test(res.getContentText()))) { console.error(res.getContentText().slice(0, 500)); return { ok: false, error: "ai_key", detail: "HTTP " + code }; }
  if (code !== 200) { console.error(code, res.getContentText().slice(0, 500)); return { ok: false, error: "ai_error", detail: "HTTP " + code + " " + apiMessage(res) }; }
  const data = JSON.parse(res.getContentText());
  const cand = (data.candidates || [])[0] || {};
  const parts = (cand.content || {}).parts || [];
  const text = parts.map((p) => p.text || "").join("");
  let parsed;
  try { parsed = JSON.parse(text); } catch (err) { return { ok: false, error: "ai_error", detail: "答えが読めない形でした（" + (cand.finishReason || (data.promptFeedback || {}).blockReason || "空") + "・" + model + "）" }; }
  const s = (v, n) => String(v === undefined || v === null ? "" : v).slice(0, n);
  const labels = (parsed.labels || []).slice(0, 20).map((l) => ({
    origin: s(l.origin, 20).replace(/産$/, ""),
    part: s(l.part, 30),
    no: s(l.no, 20).replace(/\D/g, ""),
    kg: Math.round((Number(l.kg) || 0) * 100) / 100,
    serial: s(l.serial, 20).replace(/\D/g, "").replace(/^0+/, ""),
    proc: s(l.proc, 20),
  }));
  return { ok: true, labels: labels };
}
