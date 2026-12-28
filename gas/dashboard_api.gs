// ============================================================
// 家計ダッシュボード用 API（Googleログインした許可ユーザーだけに返す）
// このファイルを丸ごと置き換えれば動きます（doGet もこの中にあります）。
// ※ ほかのファイルに doGet が残っていると、どちらが動くか分からなくなるので、消すかコメントアウトしてください。
//
// スクリプト プロパティ（プロジェクトの設定 → スクリプト プロパティ）に次の2つを登録：
//   DASHBOARD_CLIENT_ID      … Google Cloud で作った OAuth クライアントID（〜.apps.googleusercontent.com）
//   DASHBOARD_ALLOWED_EMAILS … 見てよい人のGmailアドレスをカンマ区切りで（例：papa@gmail.com,mama@gmail.com）
// ============================================================

function doGet(e) {
  if (e && e.parameter && e.parameter.page === "dashboard") return dashboardApi(e);
  return dashboardJson({ error: "not_found" });
}

// ---- このファイルだけで動くための設定 ----
const DASH_SPREADSHEET_ID = "1esZ6b2YncVebI82o9T6pmvaVTMBadRKI7OD0HDCHpnc";   // AI家計簿
const DASH_SHEET_NAME     = "家計簿";
const DASH_CATEGORIES     = ["食費", "日用品", "雑費", "車費", "医療費", "服・美容費", "趣味費", "水光熱通信費", "ベビー費"];
// 家計簿シートの列：A 日付 / B 店舗名 / C 合計 / D〜L カテゴリ9つ / M 内訳
const DASH_COL_DATE = 1, DASH_COL_STORE = 2, DASH_COL_TOTAL = 3, DASH_COL_CAT_START = 4;
const DASH_COL_ITEMS = DASH_COL_CAT_START + DASH_CATEGORIES.length;   // 13（M列）

function dashboardApi(e) {
  // どこでエラーが起きても、ダッシュボードにエラー内容を返す（HTMLのエラー画面だと「Failed to fetch」になるため）
  try {
    return dashboardApiMain(e);
  } catch (err) {
    console.error("dashboardApi error:", err && err.stack || err);
    return dashboardJson({ error: "server_error", message: String(err && err.message || err) });
  }
}

function dashboardApiMain(e) {
  const props     = PropertiesService.getScriptProperties();
  const clientId  = (props.getProperty("DASHBOARD_CLIENT_ID") || "").trim();
  const allowed   = (props.getProperty("DASHBOARD_ALLOWED_EMAILS") || "")
    .split(",").map(s => s.trim().toLowerCase()).filter(Boolean);

  if (!clientId || allowed.length === 0) {
    return dashboardJson({ error: "server_not_configured" });
  }

  const email = verifyGoogleIdToken(e.parameter.id_token, clientId);
  if (!email) return dashboardJson({ error: "unauthorized" });
  if (allowed.indexOf(email) === -1) return dashboardJson({ error: "forbidden", email });

  const tz    = Session.getScriptTimeZone() || "Asia/Tokyo";
  const ss    = SpreadsheetApp.openById(DASH_SPREADSHEET_ID);
  const sheet = ss.getSheetByName(DASH_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) {
    return dashboardJson({ email, categories: DASH_CATEGORIES, rows: [], income: readIncomeRows(ss, tz), fixed: readFixedRows(ss, tz), special: readSpecialRows(ss, tz) });
  }

  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, DASH_COL_ITEMS).getValues();
  const rows   = [];

  values.forEach(r => {
    const date = dashboardDate(r[DASH_COL_DATE - 1], tz);
    if (!date) return;
    const cats = DASH_CATEGORIES.map((_, i) => dashboardNum(r[DASH_COL_CAT_START - 1 + i]));
    rows.push({
      date,
      store: String(r[DASH_COL_STORE - 1] || "不明"),
      total: dashboardNum(r[DASH_COL_TOTAL - 1]),
      cats,
      items: String(r[DASH_COL_ITEMS - 1] || ""),
    });
  });

  return dashboardJson({ email, categories: DASH_CATEGORIES, rows, income: readIncomeRows(ss, tz), fixed: readFixedRows(ss, tz), special: readSpecialRows(ss, tz) });
}

/**
 * 「固定費」シートを読む。なければ空の配列。
 * 列：A 名前 / B 区分 / C 金額 / D 頻度（毎月・2か月ごと・半年ごと・年1回） / E 支払月 / F 支払日
 *     G 支払い方法 / H 金額の種類（定額・変動） / I 開始（年月） / J 終了（年月） / K 見直し日 / L メモ
 * 金額が変わったときは、古い行の「終了」を入れて、新しい金額の行を足す（1行＝その金額だった期間）。
 */
const FIXED_SHEET_NAME = "固定費";
function readFixedRows(ss, tz) {
  const sh = ss.getSheetByName(FIXED_SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 12).getValues()
    .map(r => ({
      name:   String(r[0] || "").trim(),
      group:  String(r[1] || "その他"),
      amount: Number(String(r[2]).replace(/[¥,\s円]/g, "")) || 0,
      cycle:  String(r[3] || "毎月"),
      payMonth: Number(String(r[4]).replace(/[^0-9]/g, "")) || 0,
      payDay: String(r[5] || ""),
      method: String(r[6] || ""),
      kind:   String(r[7] || "定額"),
      start:  dashboardYm(r[8], tz),
      end:    dashboardYm(r[9], tz),
      review: dashboardDate(r[10], tz) || dashboardYm(r[10], tz),
      memo:   String(r[11] || ""),
    }))
    .filter(r => r.name && r.amount);
}

/**
 * 「年間特別支出」シート（任意）を読む。家計簿にも同じ支払いが入っている前提の「控え」。
 * 列：A 日付 / B 内容 / C 金額 / D 種類 / E 月割り / F メモ
 */
const SPECIAL_SHEET_NAME = "年間特別支出";
function readSpecialRows(ss, tz) {
  const sh = ss.getSheetByName(SPECIAL_SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues()
    .map(r => ({
      date:   dashboardDate(r[0], tz),
      name:   String(r[1] || ""),
      amount: dashboardNum(r[2]),
      kind:   String(r[3] || "その他"),
      memo:   String(r[5] || ""),
    }))
    .filter(r => r.date && r.amount);
}

/** 年月を "YYYY-MM" にする（日付型・"2024/04"・"2024-04-01" などに対応） */
function dashboardYm(v, tz) {
  if (v instanceof Date && !isNaN(v.getTime())) return Utilities.formatDate(v, tz, "yyyy-MM");
  const m = String(v || "").trim().match(/^(\d{4})[\/\-年.](\d{1,2})/);
  return m ? `${m[1]}-${m[2].padStart(2, "0")}` : "";
}

/**
 * 「収入」シート（任意）を読む。なければ空の配列。
 * 列：A 日付 / B 内容（例：給与） / C 金額 / D 種別（給与・賞与・手当・その他） / E 記録した人
 */
const INCOME_SHEET_NAME = "収入";
function readIncomeRows(ss, tz) {
  const sh = ss.getSheetByName(INCOME_SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues()
    .map(r => ({
      date:   dashboardDate(r[0], tz),
      name:   String(r[1] || ""),
      amount: Number(String(r[2]).replace(/[¥,\s]/g, "")) || 0,
      kind:   String(r[3] || "その他"),
    }))
    .filter(r => r.date && r.amount);
}

/** Google の IDトークンを確かめて、確認済みのメールアドレスを返す（だめなら null） */
function verifyGoogleIdToken(idToken, clientId) {
  if (!idToken || idToken.length > 4096) return null;

  // 同じトークンは5分間キャッシュして、Googleへの問い合わせを減らす
  const cache    = CacheService.getScriptCache();
  const cacheKey = "idt_" + Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, idToken));
  const hit = cache.get(cacheKey);
  if (hit) return hit;

  try {
    const res = UrlFetchApp.fetch(
      "https://oauth2.googleapis.com/tokeninfo?id_token=" + encodeURIComponent(idToken),
      { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return null;

    const info = JSON.parse(res.getContentText());
    const now  = Math.floor(Date.now() / 1000);
    const okIssuer = info.iss === "accounts.google.com" || info.iss === "https://accounts.google.com";
    const okAud    = info.aud === clientId;
    const okExp    = Number(info.exp) > now;
    const okMail   = info.email_verified === true || info.email_verified === "true";
    if (!(okIssuer && okAud && okExp && okMail && info.email)) return null;

    const email = String(info.email).toLowerCase();
    cache.put(cacheKey, email, Math.min(300, Number(info.exp) - now));
    return email;
  } catch (err) {
    console.error("verifyGoogleIdToken error:", err);
    return null;
  }
}

function dashboardDate(v, tz) {
  if (v instanceof Date && !isNaN(v.getTime())) return Utilities.formatDate(v, tz, "yyyy-MM-dd");
  const s = String(v || "").trim().replace(/\//g, "-");
  const m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (!m) return "";
  return `${m[1]}-${m[2].padStart(2, "0")}-${m[3].padStart(2, "0")}`;
}

/** "¥1,234" のような文字でも数字にする */
function dashboardNum(v) {
  if (typeof v === "number") return v;
  return Number(String(v || "").replace(/[¥￥,\s円]/g, "")) || 0;
}

function dashboardJson(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}