/**
 * 盤見積もりアプリ - アプリケーションロジック (app.js)
 *
 * タブ構成:
 *   1. 管理表（盤）       - PDFレイアウト固定、カテゴリ見出し付き、単価編集可
 *   2. 管理表（キュービクル）- キュービクル専用マスタ
 *   3. 見積作成           - 空テーブル＋品目追加方式、区切り線機能
 */

const STORAGE_MASTER         = "ban_master_v6";
const STORAGE_ESTIMATES      = "ban_estimates_v6";
const STORAGE_PRICES         = "ban_prices_v6";
const STORAGE_CUBICLE        = "ban_cubicle_v1";
const STORAGE_CUBICLE_PRICES = "ban_cubicle_prices_v1";
const STORAGE_GROUP_TOTALS   = "ban_group_totals_v1";
const STORAGE_SR1_COMMENTS   = "ban_sr1_comments_v2";
const STORAGE_TRSPACE_LP     = "ban_trspace_lp_v1";
const STORAGE_CONTROL_TR_REVISION = "ban_control_tr_revision_v1";
const STORAGE_CONTROL_TR_HISTORY  = "ban_control_tr_history_v1";

const CONTROL_TR_PRICE_REVISION = 1;
const CONTROL_TR_PRICE_CHANGE = Object.freeze([
  { id: "B050", spec: "50VA", oldPrice: 38, newPrice: 76 },
  { id: "B05s", spec: "100VA", oldPrice: 46, newPrice: 92 },
  { id: "B052", spec: "200VA", oldPrice: 35, newPrice: 70 },
  { id: "B053", spec: "300VA", oldPrice: 84, newPrice: 168 },
  { id: "B054", spec: "500VA", oldPrice: 124, newPrice: 248 },
  { id: "B055", spec: "1kVA", oldPrice: 170, newPrice: 340 },
  { id: "B056", spec: "2kVA", oldPrice: 262, newPrice: 524 },
  { id: "B057", spec: "3kVA", oldPrice: 372, newPrice: 744 },
  { id: "B058", spec: "5kVA", oldPrice: 594, newPrice: 1188 },
  { id: "B059", spec: "7.5kVA", oldPrice: 900, newPrice: 1800 },
]);

// データバージョン: この値を上げるとlocalStorageのマスタを破棄してデフォルトに戻す
const DATA_VERSION = 14;
const STORAGE_DATA_VERSION = "ban_data_version";
const STORAGE_CANONICAL_DEFAULTS_VERSION = "ban_canonical_defaults_version";

function applyCanonicalStorageDefaults() {
  if (typeof CANONICAL_STORAGE_DEFAULTS_VERSION === "undefined" ||
      typeof CANONICAL_STORAGE_DEFAULTS === "undefined") return;
  const appliedVersion = parseInt(localStorage.getItem(STORAGE_CANONICAL_DEFAULTS_VERSION) || "0", 10);
  if (appliedVersion >= CANONICAL_STORAGE_DEFAULTS_VERSION) return;
  const resetKeys = typeof CANONICAL_STORAGE_RESET_KEYS === "undefined"
    ? Object.keys(CANONICAL_STORAGE_DEFAULTS)
    : CANONICAL_STORAGE_RESET_KEYS;
  resetKeys.forEach(key => localStorage.removeItem(key));
  Object.entries(CANONICAL_STORAGE_DEFAULTS).forEach(([key, value]) => localStorage.setItem(key, value));
  localStorage.setItem(STORAGE_DATA_VERSION, String(DATA_VERSION));
  localStorage.setItem(STORAGE_CANONICAL_DEFAULTS_VERSION, String(CANONICAL_STORAGE_DEFAULTS_VERSION));
}

applyCanonicalStorageDefaults();

if (parseInt(localStorage.getItem(STORAGE_DATA_VERSION) || "0") < DATA_VERSION) {
  // 全PCで古いデータを破棄してデフォルト値（data.js）を使わせる
  localStorage.removeItem(STORAGE_MASTER);
  localStorage.removeItem(STORAGE_PRICES);
  localStorage.removeItem(STORAGE_CUBICLE_PRICES);
  localStorage.removeItem("ban_option_prices");
  localStorage.removeItem(STORAGE_GROUP_TOTALS);
  localStorage.removeItem(STORAGE_SR1_COMMENTS);
  localStorage.removeItem(STORAGE_TRSPACE_LP);
  localStorage.setItem(STORAGE_DATA_VERSION, String(DATA_VERSION));
}

// 割増率チェックボックス: 各マトリクスの基本価格を保持
const matrixBasePrices = {};

// ============================================================
// マスタ管理（盤）
// ============================================================

function loadMaster() {
  try {
    const d = localStorage.getItem(STORAGE_MASTER);
    if (d) {
      let saved = JSON.parse(d);
      if (Array.isArray(saved)) {
        const defaultById = new Map(DEFAULT_MASTER_ITEMS.map(item => [item.id, item]));
        // 試作時に分かれていたDS/DCSを共通表へ移行する。
        saved = saved
          .filter(item => !/^ADC\d+$/.test(item.id) && item.id !== "ADS03")
          .map(item => {
            const currentDefault = defaultById.get(item.id);
            if (/^ADS\d+$/.test(item.id) && item.name === "DS" && currentDefault) {
              return JSON.parse(JSON.stringify(currentDefault));
            }
            if (item.id === "J01A" && (item.spec === "通気孔" || item.spec === "換気孔")) {
              return { ...item, spec: "通気孔（エコシルフィ）" };
            }
            return item;
          });
        // 既存PCの編集価格を維持したまま、後から追加された初期品目だけ補完する。
        const savedIds = new Set(saved.map(item => item.id));
        for (const defaultItem of DEFAULT_MASTER_ITEMS) {
          if (!savedIds.has(defaultItem.id)) saved.push(JSON.parse(JSON.stringify(defaultItem)));
        }
        return saved;
      }
    }
  } catch {}
  return JSON.parse(JSON.stringify(DEFAULT_MASTER_ITEMS));
}

function saveMaster() {
  localStorage.setItem(STORAGE_MASTER, JSON.stringify(masterItems));
  const prices = {};
  for (const item of masterItems) {
    if (item.basePrice) prices[item.id] = item.basePrice;
  }
  localStorage.setItem(STORAGE_PRICES, JSON.stringify(prices));
}

function migrateControlTransformerPrices() {
  const appliedRevision = parseInt(localStorage.getItem(STORAGE_CONTROL_TR_REVISION) || "0", 10);
  if (appliedRevision >= CONTROL_TR_PRICE_REVISION) return;
  for (const change of CONTROL_TR_PRICE_CHANGE) {
    const item = masterItems.find(row => row.id === change.id);
    if (item) item.basePrice = change.newPrice;
  }
  const history = [{
    effectiveDate: "2026-11-06",
    label: "価格改定（直流電源装置を除き2倍）",
    changes: CONTROL_TR_PRICE_CHANGE.map(change => ({ ...change })),
  }];
  localStorage.setItem(STORAGE_CONTROL_TR_HISTORY, JSON.stringify(history));
  localStorage.setItem(STORAGE_CONTROL_TR_REVISION, String(CONTROL_TR_PRICE_REVISION));
  saveMaster();
}

function showControlTransformerPriceHistory(itemId) {
  const item = masterItems.find(row => row.id === itemId && row.name === "制御用Tr");
  if (!item) return;
  let history = [];
  try { history = JSON.parse(localStorage.getItem(STORAGE_CONTROL_TR_HISTORY) || "[]"); } catch {}
  if (!history.length) {
    history = [{
      effectiveDate: "2026-11-06",
      label: "価格改定（直流電源装置を除き2倍）",
      changes: CONTROL_TR_PRICE_CHANGE,
    }];
  }
  let historyRows = history.flatMap(entry => (entry.changes || [])
    .filter(change => change.id === itemId)
    .map(change => ({ ...change, effectiveDate: entry.effectiveDate, label: entry.label })));
  if (!historyRows.length) {
    historyRows = [{
      id: item.id,
      spec: item.spec,
      oldPrice: item.basePrice,
      newPrice: item.basePrice,
      effectiveDate: "2026-11-06",
      label: "価格改定対象外（変更なし）",
    }];
  }
  const rows = historyRows.map(change =>
    `<tr><td>${esc(change.effectiveDate || change.label || "時期不明")}</td>` +
    `<td>${esc(change.spec || "")}</td><td>${fmtNum(change.oldPrice)}</td>` +
    `<td>${fmtNum(change.newPrice)}</td><td>${esc(change.label || "")}</td></tr>`
  ).join("");
  const overlay = document.createElement("div");
  overlay.className = "renovation-modal-overlay";
  overlay.onclick = event => { if (event.target === overlay) overlay.remove(); };
  overlay.innerHTML = `<div class="renovation-modal"><button class="renovation-modal-close" onclick="this.closest('.renovation-modal-overlay').remove()">×</button>` +
    `<h3>制御用Tr ${esc(item.spec)} の価格履歴</h3><table><thead><tr><th>改定日</th><th>容量</th><th>改定前</th><th>改定後</th><th>内容</th></tr></thead>` +
    `<tbody>${rows}</tbody></table></div>`;
  document.body.appendChild(overlay);
}

function resetMaster() {
  if (!confirm("盤マスタを初期状態（PDF初期データ）に戻します。\n保存済み価格は維持されます。よろしいですか？")) return;
  const backup = {};
  for (const item of masterItems) {
    backup[item.id] = item.basePrice;
  }
  masterItems = JSON.parse(JSON.stringify(DEFAULT_MASTER_ITEMS));
  for (const item of masterItems) {
    if (backup[item.id] !== undefined) item.basePrice = backup[item.id];
  }
  saveMaster();
  renderMasterTable();
  showToast("盤マスタを初期状態に戻しました（保存済み価格は維持）");
}

// ============================================================
// マスタ管理（キュービクル）
// ============================================================

/**
 * キュービクル価格管理 — シンプル設計
 * - データ構造は常に DEFAULT_CUBICLE_ITEMS から生成（不変の真実）
 * - 保存するのは価格マップ {id: basePrice} のみ（STORAGE_CUBICLE_PRICES）
 * - 旧形式 STORAGE_CUBICLE からもマイグレーション対応
 */
function loadCubicle() {
  // 1) 保存済み価格マップを読み込む
  let prices = {};
  try {
    const p = localStorage.getItem(STORAGE_CUBICLE_PRICES);
    if (p) prices = JSON.parse(p);
  } catch {}
  // 2) 旧形式（配列全体保存）からの移行: 価格マップになければ旧データから取得
  try {
    const old = localStorage.getItem(STORAGE_CUBICLE);
    if (old) {
      const arr = JSON.parse(old);
      for (const it of arr) {
        if (it.id && it.basePrice && prices[it.id] == null) {
          prices[it.id] = it.basePrice;
        }
      }
      // 旧形式は不要になったので削除
      localStorage.removeItem(STORAGE_CUBICLE);
    }
  } catch {}
  // 3) デフォルトから構築し、保存済み価格を上書き
  const items = JSON.parse(JSON.stringify(DEFAULT_CUBICLE_ITEMS));
  // TRスペース専用ストレージ読み込み
  let lpMap = {};
  try { const lp = localStorage.getItem(STORAGE_TRSPACE_LP); if (lp) lpMap = JSON.parse(lp); } catch {}
  for (const item of items) {
    if (prices[item.id] != null) {
      item.basePrice = prices[item.id];
    }
    if (lpMap[item.id] != null) {
      const v = lpMap[item.id];
      if (typeof v === "number") {
        item._listPrice = v;
        item._extraPrice = 0;
      } else {
        item._listPrice = v.lp || 0;
        item._extraPrice = v.extra || 0;
      }
      item.basePrice = calcTrSpaceBasePrice(item._listPrice, item._extraPrice);
    }
  }
  return items;
}

function saveCubicle() {
  const prices = {};
  const lpMap = {};
  for (const item of cubicleItems) {
    prices[item.id] = item.basePrice;
    if ((item._listPrice != null && item._listPrice > 0) || (item._extraPrice != null && item._extraPrice !== 0)) {
      lpMap[item.id] = { lp: item._listPrice || 0, extra: item._extraPrice || 0 };
    }
  }
  try {
    localStorage.setItem(STORAGE_CUBICLE_PRICES, JSON.stringify(prices));
    localStorage.setItem(STORAGE_TRSPACE_LP, JSON.stringify(lpMap));
  } catch(e) {
    console.error("saveCubicle failed:", e);
  }
}

function resetCubicle() {
  if (!confirm("キュービクルマスタを初期状態に戻します。\n保存済み価格は維持されます。よろしいですか？")) return;
  // 現在の価格マップを取得（メモリから）
  const prices = {};
  const lpMap = {};
  for (const item of cubicleItems) {
    prices[item.id] = item.basePrice;
    if ((item._listPrice != null && item._listPrice > 0) || (item._extraPrice != null && item._extraPrice !== 0)) {
      lpMap[item.id] = { lp: item._listPrice || 0, extra: item._extraPrice || 0 };
    }
  }
  // DOM上の合計欄も保存
  document.querySelectorAll(".mg-solar-total-input").forEach(inp => {
    const g = inp.dataset.group;
    if (g) groupTotals[g] = parseFloat(inp.value) || 0;
  });
  saveGroupTotals();
  // デフォルトから再構築して価格を復元
  cubicleItems = JSON.parse(JSON.stringify(DEFAULT_CUBICLE_ITEMS));
  for (const item of cubicleItems) {
    if (prices[item.id] != null) {
      item.basePrice = prices[item.id];
    }
    if (lpMap[item.id] != null) {
      const v = lpMap[item.id];
      if (typeof v === "number") {
        item._listPrice = v;
        item._extraPrice = 0;
      } else {
        item._listPrice = v.lp || 0;
        item._extraPrice = v.extra || 0;
      }
      item.basePrice = calcTrSpaceBasePrice(item._listPrice, item._extraPrice);
    }
  }
  saveCubicle();
  renderCubicleTable();
  showToast("キュービクルマスタを初期状態に戻しました（保存済み価格は維持）");
}

function exportCubiclePrices() {
  const data = cubicleItems.map(i => ({ id: i.id, basePrice: i.basePrice, _listPrice: i._listPrice, _extraPrice: i._extraPrice }));
  const text = JSON.stringify(data);
  navigator.clipboard.writeText(text).then(() => {
    showToast("価格データをクリップボードにコピーしました。貼り付けてください。");
  }).catch(() => {
    prompt("以下をコピーしてください:", text);
  });
}

// ============================================================
// 空調盤SR-1 コメント管理
// ============================================================

function loadSr1Comments() {
  try {
    const d = localStorage.getItem(STORAGE_SR1_COMMENTS);
    if (d) {
      const saved = JSON.parse(d);
      // 保存値が空文字または旧デフォルトのままなら、統合済みの最新注記へ移行
      for (const key of Object.keys(DEFAULT_SR1_COMMENTS)) {
        if (!saved[key] || saved[key] === LEGACY_SR1_COMMENTS[key]) {
          saved[key] = DEFAULT_SR1_COMMENTS[key];
        }
      }
      return saved;
    }
  } catch {}
  return JSON.parse(JSON.stringify(DEFAULT_SR1_COMMENTS));
}

function saveSr1Comments() {
  localStorage.setItem(STORAGE_SR1_COMMENTS, JSON.stringify(sr1Comments));
}

function onSr1Comment(groupName, value) {
  sr1Comments[groupName] = value;
  saveSr1Comments();
}

// ============================================================
// 空調盤SR-1 件名別積算比較
// ============================================================

function sr1ComparisonItemKey(item) {
  const spec = String(item.spec || "");
  const price = Number(item.basePrice) || 0;
  if (spec === "BOX") return "box";
  if (spec === "抜き加工（当時合計）") return "openingWall";
  if (spec === "抜き") return price === 25 ? "opening25" : "opening50";
  if (spec === "TB") return price === 6 ? "tb6" : "tb20";
  if (spec === "Br") return "br31";
  if (spec === "WL") return "wl";
  if (spec === "Ry") return "ry";
  if (spec === "コンセント") return "outlet";
  if (spec === "PS") return "ps";
  if (spec === "キーSW") return "keySwitch";
  if (spec === "コインTM") return "coinTimer";
  if (spec === "トータルカウンター") return "totalCounter";
  if (spec === "タイムカウンター") return "timeCounter";
  if (spec === "扉") return "door";
  if (spec === "窓") return "window";
  if (spec === "鍵") return "key";
  if (spec === "隙間カバー") return "gapCover";
  if (spec === "不明") return "unknown";
  if (spec === "通気孔" || spec === "換気孔" || spec === "通気孔（エコシルフィ）") return "vent";
  if (spec === "各務原") return "kakamigahara";
  return `current-${item.id || spec}`;
}

function sr1OpeningAmount(upperCount, hasMiddle = true, hasLower = true) {
  const upper = Math.max(0, Number(upperCount) || 0);
  return 300 + upper * 25 + (hasMiddle ? 50 : 0) + (hasLower ? 50 : 0);
}

function sr1IsEcoSilphyCase(estimateCase) {
  return estimateCase?.controllerType === "エコシルフィ";
}

function sr1NeedsNoTrackRecordAdjustment(estimateCase) {
  const controllerType = String(estimateCase?.controllerType || "");
  return sr1IsEcoSilphyCase(estimateCase)
    || controllerType.includes("インテリジェント")
    || controllerType.includes("インジェント");
}

function sr1AdjustedMiddleOpeningQty(estimateCase) {
  if (!estimateCase?.openingMiddle) return 0;
  return sr1IsEcoSilphyCase(estimateCase) ? 2 : 1;
}

function sr1AdjustedItemQty(estimateCase, rowKey, item) {
  if (estimateCase.preserveWallQuantities && (rowKey === "door" || rowKey === "window")) {
    return Number(item.qty) || 0;
  }
  if (rowKey === "opening50") return 1;
  if (rowKey === "openingWall") return 1;
  if (rowKey === "tb6") return Math.max(0, Number(estimateCase.remoteCount) || 0) + 1;
  if (rowKey === "tb20" || rowKey === "br31") return 1;
  if (rowKey === "door") return 2;
  if (rowKey === "window") return sr1IsEcoSilphyCase(estimateCase) ? 3 : 2;
  if (rowKey === "vent") return sr1IsEcoSilphyCase(estimateCase) ? 1 : 0;
  if (rowKey === "unknown" || rowKey === "openingAdjustment") return 0;
  return Number(item.qty) || 0;
}

function sr1AdjustedItemAmount(estimateCase, rowKey, item) {
  if (rowKey === "opening50" || rowKey === "openingWall") {
    const upper = Math.max(0, Number(estimateCase.openingUpperCount) || 0);
    const middle = sr1AdjustedMiddleOpeningQty(estimateCase);
    const lower = estimateCase.openingLower ? 1 : 0;
    return 300 + upper * 25 + middle * 50 + lower * 50;
  }
  const adjustedUnitPrice = rowKey === "box"
    ? (estimateCase.preserveBoxPrice ? Number(item.unitPrice) || 0 : 547)
    : rowKey === "vent" && sr1IsEcoSilphyCase(estimateCase)
      ? 20
    : Number(item.unitPrice) || 0;
  return adjustedUnitPrice * sr1AdjustedItemQty(estimateCase, rowKey, item);
}

function addSr1ComparisonUnitPrice(event, groupName, itemLabel, amount, itemQty = 1) {
  const unitPrice = Number(amount) || 0;
  if (unitPrice <= 0) return;
  const label = `${groupName} ${itemLabel}`;
  const qty = Math.max(0, Number(itemQty) || 0);
  if (qty <= 0) return;

  activeUnit().lines.push({
    type: "item",
    lineId: genId(),
    sourceName: groupName,
    sourceSpec: itemLabel,
    sourceCatalog: "master",
    qty,
    unitPrice,
    lineNote: "件名別積算比較の単価から選択",
  });

  if (sr1Comments[groupName]) {
    const tag = `【${groupName}】${sr1Comments[groupName]}`;
    const notes = currentEstimate.notes || "";
    if (!notes.includes(tag)) {
      currentEstimate.notes = notes ? `${notes}\n${tag}` : tag;
      const notesEl = document.getElementById("notes-textarea");
      if (notesEl) notesEl.value = currentEstimate.notes;
    }
  }

  updateAddedCount();
  updateCubicleAddedCount();
  if (document.getElementById("tab-estimate")?.classList.contains("active")) renderEstimateLines();
  renderTotals();
  const button = event?.currentTarget;
  if (button) {
    button.classList.add("sr1-unit-price-selected");
    setTimeout(() => button.classList.remove("sr1-unit-price-selected"), 500);
  }
  showToast(`追加: ${label} × ${qty}`);
}

const SR1_ADJUSTED_LIST_RATE = 1.5;

function buildCurrentSr1ComparisonCase(groupName, nameGroup) {
  const items = nameGroup.items.map(item => ({
    key: sr1ComparisonItemKey(item),
    label: item.spec,
    unitPrice: Number(item.basePrice) || 0,
    qty: Number(item._qty) || 0,
  }));
  const opening = items.find(item => item.key === "opening50");
  const smallOpening = items.find(item => item.key === "opening25");
  const originalTotal = items.reduce((sum, item) => sum + item.unitPrice * item.qty, 0);
  const listRate = typeof DEFAULT_RATES !== "undefined" ? Number(DEFAULT_RATES.listRate) || 1.5 : 1.5;
  const remoteCount = groupName === "空調盤SR-1(コインタイマー)" ? 7 : 4;
  return {
    name: "現在の積算例",
    estimateDate: "—",
    controllerType: "通常",
    remoteCount,
    companyDrawingImage: groupName === "空調盤SR-1(コインタイマー)" ? "img/SR-1-coin.png" : "img/SR-1.png",
    companyBoxDimensions: groupName === "空調盤SR-1(コインタイマー)"
      ? "W750×H1800×D250"
      : "W600×H1700×D250",
    boxWidth: groupName === "空調盤SR-1(コインタイマー)" ? 750 : 600,
    openingCount: (opening ? opening.qty : 0) + (smallOpening ? smallOpening.qty : 0),
    openingSmallCount: smallOpening ? smallOpening.qty : 0,
    openingUpperCount: remoteCount,
    openingMiddle: true,
    openingLower: true,
    originalTotal,
    listRate,
    listPrice: Math.ceil(originalTotal * listRate),
    registeredTotal: groupTotals[groupName],
    items,
    isCurrent: true,
  };
}

function renderSr1ComparisonTable(groupName, nameGroup, includeCurrent = true) {
  if (typeof SR1_ESTIMATE_HISTORY === "undefined") return "";
  const history = SR1_ESTIMATE_HISTORY[groupName] || [];
  const cases = includeCurrent ? [buildCurrentSr1ComparisonCase(groupName, nameGroup), ...history] : history;
  if (cases.length === 0) return "";
  const originalOnly = groupName === "空調盤SR-1(壁掛型)";
  const caseColumnCount = originalOnly ? 2 : 4;
  const rowMap = new Map();
  for (const estimateCase of cases) {
    for (const item of estimateCase.items) {
      if (!rowMap.has(item.key)) {
        rowMap.set(item.key, { key: item.key, label: item.label, unitPrices: new Set() });
      }
      rowMap.get(item.key).unitPrices.add(Number(item.unitPrice) || 0);
    }
  }
  // エコシルフィ／インテリジェントコントローラーは実績不足分を
  // 補正後だけに加算し、当時の積算は変更しない。
  if (cases.some(sr1NeedsNoTrackRecordAdjustment)) {
    rowMap.set("noTrackRecord", {
      key: "noTrackRecord",
      label: "実績がないため",
      unitPrices: new Set([100]),
    });
  }
  // コインタイマー型は当時の積算にBr（単価31）やTB（単価6）がなくても、
  // 補正後には標準項目として必ず比較・加算する。
  if (groupName === "空調盤SR-1(コインタイマー)") {
    if (!rowMap.has("br31")) rowMap.set("br31", { key: "br31", label: "Br", unitPrices: new Set([31]) });
    if (!rowMap.has("tb6")) rowMap.set("tb6", { key: "tb6", label: "TB", unitPrices: new Set([6]) });
  }
  const rows = Array.from(rowMap.values());
  const smallOpeningIndex = rows.findIndex(row => row.key === "opening25");
  const standardOpeningIndex = rows.findIndex(row => row.key === "opening50");
  if (smallOpeningIndex >= 0 && standardOpeningIndex >= 0 && smallOpeningIndex !== standardOpeningIndex + 1) {
    const [smallOpeningRow] = rows.splice(smallOpeningIndex, 1);
    const insertAfter = rows.findIndex(row => row.key === "opening50");
    rows.splice(insertAfter + 1, 0, smallOpeningRow);
  }
  const openingAdjustmentIndex = rows.findIndex(row => row.key === "openingAdjustment");
  if (openingAdjustmentIndex >= 0) {
    const [openingAdjustmentRow] = rows.splice(openingAdjustmentIndex, 1);
    const openingRows = ["opening50", "opening25"]
      .map(key => rows.findIndex(row => row.key === key))
      .filter(index => index >= 0);
    rows.splice((openingRows.length ? Math.max(...openingRows) : -1) + 1, 0, openingAdjustmentRow);
  }
  const terminalBlockKeys = ["tb20", "br31", "tb6"];
  const terminalBlockRows = terminalBlockKeys.map(key => rows.find(row => row.key === key)).filter(Boolean);
  if (terminalBlockRows.length > 0) {
    const firstTerminalIndex = Math.min(...terminalBlockRows.map(row => rows.indexOf(row)));
    for (const terminalRow of terminalBlockRows) rows.splice(rows.indexOf(terminalRow), 1);
    rows.splice(firstTerminalIndex, 0, ...terminalBlockRows);
  }
  const caseItemMaps = cases.map(estimateCase => {
    const itemMap = new Map(estimateCase.items.map(item => [item.key, item]));
    if (sr1NeedsNoTrackRecordAdjustment(estimateCase)) {
      itemMap.set("noTrackRecord", {
        key: "noTrackRecord",
        label: "実績がないため",
        unitPrice: 100,
        qty: 1,
        adjustedOnly: true,
      });
    }
    if (groupName === "空調盤SR-1(コインタイマー)") {
      if (!itemMap.has("br31")) itemMap.set("br31", { key: "br31", label: "Br", unitPrice: 31, qty: 0, adjustedOnly: true });
      if (!itemMap.has("tb6")) itemMap.set("tb6", { key: "tb6", label: "TB", unitPrice: 6, qty: 0, adjustedOnly: true });
    }
    return itemMap;
  });
  const unifiedTotals = cases.map((estimateCase, caseIndex) => {
    let total = 0;
    for (const row of rows) {
      const item = caseItemMaps[caseIndex].get(row.key);
      if (!item) continue;
      if (row.key === "opening25") continue;
      total += sr1AdjustedItemAmount(estimateCase, row.key, item);
    }
    return total;
  });

  let html = `<details class="sr1-comparison" open>`;
  html += `<summary>件名別 積算比較</summary>`;
  const comparisonNote = groupName === "空調盤SR-1(壁掛型)"
    ? "単位：千円　／　東中学校の壁掛・壁埋込型を記録　／　TB（単価6）：リモコン数＋1"
    : "単位：千円　／　抜き加工：基本300＋上段機器数×25＋中段50＋下段50　／　TB（単価6）：リモコン数＋1　／　TB（単価20）・Br（単価31）：各1　／　扉・窓（単価25）：各2　／　不明（単価30）・通気孔（エコシルフィ）：各0　／　BOX：補正後は一律547";
  html += `<div class="sr1-comparison-note">${comparisonNote}</div>`;
  html += `<div class="sr1-comparison-scroll"><table class="sr1-comparison-table"><thead>`;
  html += `<tr><th class="sr1-sticky-item" rowspan="3">条件・積算項目</th><th class="sr1-sticky-price" rowspan="3">単価</th>`;
  for (const estimateCase of cases) {
    html += `<th colspan="${caseColumnCount}" class="${estimateCase.isCurrent ? "sr1-current-head" : ""}">${esc(estimateCase.name)}</th>`;
  }
  html += `</tr><tr>`;
  for (const estimateCase of cases) {
    const currentClass = estimateCase.isCurrent ? " sr1-current-head" : "";
    html += originalOnly
      ? `<th colspan="2" class="sr1-phase-head${currentClass}">積算</th>`
      : `<th colspan="2" class="sr1-phase-head${currentClass}">当時の積算</th><th colspan="2" class="sr1-phase-head sr1-adjusted-head${currentClass}">補正後の積算</th>`;
  }
  html += `</tr><tr>`;
  for (const estimateCase of cases) {
    const currentClass = estimateCase.isCurrent ? " sr1-current-head" : "";
    html += `<th class="sr1-subhead${currentClass}">数量</th><th class="sr1-subhead${currentClass}">金額</th>`;
    if (!originalOnly) html += `<th class="sr1-subhead sr1-adjusted-head${currentClass}">数量</th><th class="sr1-subhead sr1-adjusted-head${currentClass}">金額</th>`;
  }
  html += `</tr></thead><tbody>`;

  for (const [label, imageField] of [["設計図面の姿図", "drawingImage"], ["弊社図面", "companyDrawingImage"]]) {
    html += `<tr class="sr1-drawing-row"><th class="sr1-sticky-item">${label}</th><td class="sr1-sticky-price">—</td>`;
    for (const estimateCase of cases) {
      const rawImagePath = estimateCase[imageField];
      if (!rawImagePath) {
        html += `<td colspan="${caseColumnCount}" class="sr1-empty">—</td>`;
        continue;
      }
      const imagePath = esc(rawImagePath);
      html += `<td colspan="${caseColumnCount}"><a class="sr1-drawing-link" href="${imagePath}" target="_blank" rel="noopener" title="${esc(estimateCase.name)}の${label}を拡大"><img class="sr1-drawing-thumb" src="${imagePath}" alt="${esc(estimateCase.name)} ${label}" loading="lazy"></a></td>`;
    }
    html += `</tr>`;
  }

  html += `<tr class="sr1-condition-row"><th class="sr1-sticky-item">箱の寸法（W×H×D）</th><td class="sr1-sticky-price">—</td>`;
  for (const estimateCase of cases) {
    const boxWidth = estimateCase.companyDrawingImage && Number(estimateCase.companyBoxWidth) > 0
      ? Number(estimateCase.companyBoxWidth)
      : estimateCase.boxWidth;
    const boxDimensions = estimateCase.companyDrawingImage && estimateCase.companyBoxDimensions
      ? estimateCase.companyBoxDimensions
      : estimateCase.boxDimensions;
    html += `<td colspan="${caseColumnCount}">${boxDimensions ? esc(boxDimensions) : `W${fmtNum(boxWidth)}`}</td>`;
  }
  html += `</tr>`;
  if (cases.some(estimateCase => estimateCase.mountingType)) {
    html += `<tr class="sr1-condition-row"><th class="sr1-sticky-item">取付方式</th><td class="sr1-sticky-price">—</td>`;
    for (const estimateCase of cases) html += `<td colspan="${caseColumnCount}">${esc(estimateCase.mountingType || "—")}</td>`;
    html += `</tr>`;
  }
  html += `<tr class="sr1-condition-row"><th class="sr1-sticky-item">上段機器数</th><td class="sr1-sticky-price">×25</td>`;
  for (const estimateCase of cases) html += `<td colspan="${caseColumnCount}">${fmtNum(estimateCase.openingUpperCount)}</td>`;
  html += `</tr>`;
  html += `<tr class="sr1-condition-row"><th class="sr1-sticky-item">中段の抜き</th><td class="sr1-sticky-price">50</td>`;
  for (const estimateCase of cases) {
    const middleQty = sr1AdjustedMiddleOpeningQty(estimateCase);
    html += `<td colspan="${caseColumnCount}">${middleQty === 0 ? "なし" : middleQty === 1 ? "あり" : `${fmtNum(middleQty)}箇所`}</td>`;
  }
  html += `</tr>`;
  html += `<tr class="sr1-condition-row"><th class="sr1-sticky-item">下段の抜き</th><td class="sr1-sticky-price">50</td>`;
  for (const estimateCase of cases) html += `<td colspan="${caseColumnCount}">${estimateCase.openingLower ? "あり" : "なし"}</td>`;
  html += `</tr>`;
  html += `<tr class="sr1-condition-row"><th class="sr1-sticky-item">リモコンの数</th><td class="sr1-sticky-price">—</td>`;
  for (const estimateCase of cases) html += `<td colspan="${caseColumnCount}">${fmtNum(estimateCase.remoteCount)}</td>`;
  html += `</tr>`;
  html += `<tr class="sr1-condition-row"><th class="sr1-sticky-item">コントローラー種別</th><td class="sr1-sticky-price">—</td>`;
  for (const estimateCase of cases) html += `<td colspan="${caseColumnCount}">${esc(estimateCase.controllerType || "通常")}</td>`;
  html += `</tr>`;
  html += `<tr class="sr1-condition-row"><th class="sr1-sticky-item">見積日</th><td class="sr1-sticky-price">—</td>`;
  for (const estimateCase of cases) html += `<td colspan="${caseColumnCount}">${esc(estimateCase.estimateDate || "—")}</td>`;
  html += `</tr>`;
  html += `<tr class="sr1-pricing-row"><th class="sr1-sticky-item">掛率</th><td class="sr1-sticky-price">—</td>`;
  cases.forEach(estimateCase => {
    const rate = Number(estimateCase.listRate) || 0;
    const rateLabel = rate > 0 ? `×${fmtNum(rate)}` : "—";
    html += `<td colspan="2">${rateLabel}</td>`;
    if (!originalOnly) html += `<td colspan="2" class="sr1-adjusted-cell">×${fmtNum(SR1_ADJUSTED_LIST_RATE)}</td>`;
  });
  html += `</tr>`;
  html += `<tr class="sr1-pricing-row"><th class="sr1-sticky-item">定価</th><td class="sr1-sticky-price">千円</td>`;
  cases.forEach((estimateCase, caseIndex) => {
    const rate = Number(estimateCase.listRate) || 0;
    const originalListPrice = estimateCase.listPrice == null
      ? (rate > 0 ? Math.ceil(estimateCase.originalTotal * rate) : null)
      : estimateCase.listPrice;
    const adjustedListPrice = Math.ceil(unifiedTotals[caseIndex] * SR1_ADJUSTED_LIST_RATE);
    html += `<td colspan="2">${originalListPrice == null ? "—" : fmtNum(originalListPrice)}</td>`;
    if (!originalOnly) html += `<td colspan="2" class="sr1-adjusted-cell">${adjustedListPrice == null ? "—" : fmtNum(adjustedListPrice)}</td>`;
  });
  html += `</tr>`;
  html += `<tr class="sr1-section-row"><th class="sr1-sticky-item">積算項目</th><td class="sr1-sticky-price"></td><td colspan="${cases.length * caseColumnCount}"></td></tr>`;

  const boxRow = rows.find(row => row.key === "box");
  if (boxRow) {
    html += `<tr class="sr1-box-row"><th class="sr1-sticky-item">BOX</th>`;
    const wallBoxPrices = Array.from(boxRow.unitPrices).filter(price => price > 0);
    const boxPriceChoices = groupName === "空調盤SR-1(壁掛型)"
      ? wallBoxPrices.map(price => `<button type="button" class="sr1-unit-price-select" title="この単価を見積に追加" onclick="addSr1ComparisonUnitPrice(event,'${escAttr(groupName)}','BOX',${price})">${fmtNum(price)}</button>`).join("")
      : `<button type="button" class="sr1-unit-price-select" title="この単価を見積に追加" onclick="addSr1ComparisonUnitPrice(event,'${escAttr(groupName)}','BOX',547)">547</button>`;
    html += `<td class="sr1-sticky-price"><div class="sr1-unit-price-choices">${boxPriceChoices}</div></td>`;
    cases.forEach((estimateCase, caseIndex) => {
      const item = caseItemMaps[caseIndex].get("box");
      if (!item || item.qty === 0) {
        html += `<td class="sr1-empty">—</td><td class="sr1-empty">—</td>`;
        if (!originalOnly) html += `<td class="sr1-empty sr1-adjusted-cell">—</td><td class="sr1-empty sr1-adjusted-cell">—</td>`;
        return;
      }
      const originalAmount = item.unitPrice * item.qty;
      const adjustedAmount = estimateCase.preserveBoxPrice ? originalAmount : 547 * item.qty;
      const changedClass = adjustedAmount !== originalAmount ? " sr1-adjusted-changed" : "";
      html += `<td>${fmtNum(item.qty)}</td><td class="sr1-amount">${fmtNum(originalAmount)}</td>`;
      if (!originalOnly) {
        const adjustedQtyLabel = Number(item.qty) === 0 ? "—" : fmtNum(item.qty);
        const adjustedAmountLabel = Number(adjustedAmount) === 0 ? "—" : fmtNum(adjustedAmount);
        html += `<td class="sr1-adjusted-cell">${adjustedQtyLabel}</td><td class="sr1-amount sr1-adjusted-cell${changedClass}">${adjustedAmountLabel}</td>`;
      }
    });
    html += `</tr>`;
  }

  const openingBreakdownRows = [
    {
      key: "openingBase",
      label: "抜き加工（基本）",
      unitPrice: 300,
      qty: () => 1,
    },
    {
      key: "openingUpper",
      label: "抜き加工（上段）",
      unitPrice: 25,
      qty: estimateCase => Math.max(0, Number(estimateCase.openingUpperCount) || 0),
    },
    {
      key: "openingMiddle",
      label: "抜き加工（中段）",
      unitPrice: 50,
      qty: estimateCase => sr1AdjustedMiddleOpeningQty(estimateCase),
    },
    {
      key: "openingLower",
      label: "抜き加工（下段）",
      unitPrice: 50,
      qty: estimateCase => estimateCase.openingLower ? 1 : 0,
    },
  ];
  if (!originalOnly) for (const openingRow of openingBreakdownRows) {
    html += `<tr class="sr1-opening-breakdown-row"><th class="sr1-sticky-item">${esc(openingRow.label)}</th>`;
    html += `<td class="sr1-sticky-price"><button type="button" class="sr1-unit-price-select" title="この単価を見積に追加" onclick="addSr1ComparisonUnitPrice(event,'${escAttr(groupName)}','${escAttr(openingRow.label)}',${openingRow.unitPrice})">${fmtNum(openingRow.unitPrice)}</button></td>`;
    for (const estimateCase of cases) {
      const qty = openingRow.qty(estimateCase);
      const amount = openingRow.unitPrice * qty;
      const amountContent = qty > 0
        ? `<button type="button" class="sr1-unit-price-select sr1-opening-price-select" title="この件名の数量で見積に追加" onclick="addSr1ComparisonUnitPrice(event,'${escAttr(groupName)}','${escAttr(openingRow.label)}',${openingRow.unitPrice},${qty})">${fmtNum(amount)}</button>`
        : "—";
      html += `<td class="sr1-empty">—</td><td class="sr1-empty">—</td><td class="sr1-adjusted-cell">${qty > 0 ? fmtNum(qty) : "—"}</td><td class="sr1-amount sr1-adjusted-cell">${amountContent}</td>`;
    }
    html += `</tr>`;
  }

  for (const row of rows) {
    if (row.key === "box") continue;
    // 通気孔（エコシルフィ）は当時単価30の履歴を残しつつ、
    // 新規見積へ追加できる単価は現行の20だけに統一する。
    const prices = row.key === "vent" && !originalOnly
      ? [20]
      : Array.from(row.unitPrices).filter(price => originalOnly ? price !== 0 : price > 0);
    const rowLabel = row.key === "opening50"
      ? "当時の抜き（50）"
      : row.key === "opening25"
        ? "当時の抜き（25）"
        : row.key === "openingAdjustment"
          ? "当時の抜き調整（-20）"
        : row.key === "openingWall"
          ? "抜き加工"
        : row.key === "tb6"
          ? "TB（単価6）"
          : row.key === "tb20"
            ? "TB（単価20）"
            : row.key === "br31"
              ? "Br（単価31）"
        : row.key === "vent"
          ? "通気孔（エコシルフィ）"
          : row.label;
    const rowLabelContent = row.key === "tb6"
      ? `${esc(rowLabel)}<small class="sr1-item-count-rule">数量：リモコン数＋1</small>`
      : esc(rowLabel);
    const isOpeningRow = row.key === "opening50" || row.key === "opening25" || row.key === "openingAdjustment" || (row.key === "openingWall" && !originalOnly);
    const priceChoices = isOpeningRow
      ? "当時のみ"
      : prices.length === 0
      ? "—"
      : prices.map(price => `<button type="button" class="sr1-unit-price-select" title="この単価を見積に追加" onclick="addSr1ComparisonUnitPrice(event,'${escAttr(groupName)}','${escAttr(rowLabel)}',${price})">${fmtNum(price)}</button>`).join("");
    html += `<tr><th class="sr1-sticky-item">${rowLabelContent}</th><td class="sr1-sticky-price"><div class="sr1-unit-price-choices">${priceChoices}</div></td>`;
    cases.forEach((estimateCase, caseIndex) => {
      const item = caseItemMaps[caseIndex].get(row.key);
      if (!item || (item.qty === 0 && !item.adjustedOnly)) {
        html += `<td class="sr1-empty">—</td><td class="sr1-empty">—</td>`;
        if (!originalOnly) html += `<td class="sr1-empty sr1-adjusted-cell">—</td><td class="sr1-empty sr1-adjusted-cell">—</td>`;
        return;
      }
      if (item.adjustedOnly) {
        const adjustedQty = sr1AdjustedItemQty(estimateCase, row.key, item);
        const adjustedAmount = sr1AdjustedItemAmount(estimateCase, row.key, item);
        const adjustedQtyLabel = Number(adjustedQty) === 0 ? "—" : fmtNum(adjustedQty);
        const adjustedAmountLabel = Number(adjustedAmount) === 0 ? "—" : fmtNum(adjustedAmount);
        html += `<td class="sr1-empty">—</td><td class="sr1-empty">—</td><td class="sr1-adjusted-cell">${adjustedQtyLabel}</td><td class="sr1-amount sr1-adjusted-cell sr1-adjusted-changed">${adjustedAmountLabel}</td>`;
        return;
      }
      const originalAmount = item.unitPrice * item.qty;
      if (originalOnly) {
        html += `<td>${fmtNum(item.qty)}</td><td class="sr1-amount">${fmtNum(originalAmount)}</td>`;
        return;
      }
      if (row.key === "opening25") {
        html += `<td>${fmtNum(item.qty)}</td><td class="sr1-amount">${fmtNum(originalAmount)}</td><td class="sr1-empty sr1-adjusted-cell">—</td><td class="sr1-empty sr1-adjusted-cell">—</td>`;
        return;
      }
      if (row.key === "opening50") {
        html += `<td>${fmtNum(item.qty)}</td><td class="sr1-amount">${fmtNum(originalAmount)}</td><td class="sr1-empty sr1-adjusted-cell">—</td><td class="sr1-empty sr1-adjusted-cell">—</td>`;
        return;
      }
      const adjustedAmount = sr1AdjustedItemAmount(estimateCase, row.key, item);
      const originalQtyLabel = fmtNum(item.qty);
      const adjustedQty = sr1AdjustedItemQty(estimateCase, row.key, item);
      const adjustedQtyLabel = Number(adjustedQty) === 0 ? "—" : fmtNum(adjustedQty);
      const adjustedAmountLabel = Number(adjustedAmount) === 0 ? "—" : fmtNum(adjustedAmount);
      const changedClass = adjustedAmount !== originalAmount ? " sr1-adjusted-changed" : "";
      html += `<td>${originalQtyLabel}</td><td class="sr1-amount">${fmtNum(originalAmount)}</td><td class="sr1-adjusted-cell">${adjustedQtyLabel}</td><td class="sr1-amount sr1-adjusted-cell${changedClass}">${adjustedAmountLabel}</td>`;
    });
    html += `</tr>`;
  }

  if (originalOnly) {
    html += `<tr class="sr1-subtotal-row"><th class="sr1-sticky-item" colspan="2">積算小計</th>`;
    for (const estimateCase of cases) {
      const subtotal = estimateCase.originalSubtotal == null ? estimateCase.originalTotal : estimateCase.originalSubtotal;
      html += `<td colspan="2">${fmtNum(subtotal)}</td>`;
    }
    html += `</tr>`;
    if (cases.some(estimateCase => estimateCase.subtotalRate)) {
      html += `<tr class="sr1-box-adjustment-row"><th class="sr1-sticky-item">埋込型補正</th><td class="sr1-sticky-price">×1.05</td>`;
      for (const estimateCase of cases) {
        const rate = Number(estimateCase.subtotalRate) || 0;
        if (rate <= 0) {
          html += `<td class="sr1-empty">—</td><td class="sr1-empty">—</td>`;
          continue;
        }
        const subtotal = Number(estimateCase.originalSubtotal) || 0;
        html += `<td>${fmtNum(subtotal)}×${fmtNum(rate)}</td><td class="sr1-amount">${fmtNum(estimateCase.originalTotal)}</td>`;
      }
      html += `</tr>`;
    }
  }

  html += `<tr class="sr1-total-row"><th class="sr1-sticky-item" colspan="2">積算合計</th>`;
  cases.forEach((estimateCase, caseIndex) => {
    html += `<td colspan="2">${fmtNum(estimateCase.originalTotal)}</td>`;
    if (!originalOnly) html += `<td colspan="2" class="sr1-adjusted-total">${fmtNum(unifiedTotals[caseIndex])}</td>`;
  });
  html += `</tr>`;
  html += `</tbody></table></div></details>`;
  return html;
}

// ============================================================
// 価格保存（盤 + キュービクル両方）
// ============================================================

/** 価格を保存（盤 + キュービクル） */
function savePrices() {
  // DOM上のinput値をメモリに反映
  document.querySelectorAll("[data-item-id]").forEach(el => {
    const id = el.dataset.itemId;
    const m = getMasterItem(id);
    if (!m) return;
    // TRスペースは当時の定価(=_listPrice)を保存、basePriceは自動計算
    const trSpInp = el.querySelector(".mg-trsp-input input");
    if (trSpInp) {
      const lp = parseFloat(trSpInp.value) || 0;
      m._listPrice = lp;
      m.basePrice = calcTrSpaceBasePrice(lp, m._extraPrice || 0);
      return;
    }
    const inp = el.querySelector("input[type='number']");
    if (inp && id) {
      const val = parseFloat(inp.value) || 0;
      m.basePrice = val;
    }
  });
  // 盤
  saveMaster();
  // キュービクル
  saveCubicle();

  // グループ合計欄（K2太陽光等）をDOMから収集して保存
  document.querySelectorAll(".mg-solar-total-input").forEach(inp => {
    const g = inp.dataset.group;
    if (g) groupTotals[g] = parseFloat(inp.value) || 0;
  });
  saveGroupTotals();

  // オプション + 掛率input を一括収集
  const optPrices = {};
  document.querySelectorAll('.pbox-calc input[id^="opt-price-"], .pbox-calc input[id^="opt2-price-"], .pbox-calc input[id^="quick-price-"], .pbox-calc input[id^="sus-diff-"], .pbox-calc input[id*="-rate-"]').forEach(inp => {
    optPrices[inp.id] = parseFloat(inp.value) || 0;
  });
  localStorage.setItem("ban_option_prices", JSON.stringify(optPrices));

  showToast("価格を保存しました（盤 + キュービクル）");
}

/** 保存済み価格を盤マスタに適用 */
function applySavedPrices() {
  try {
    const d = localStorage.getItem(STORAGE_PRICES);
    if (!d) return;
    const prices = JSON.parse(d);
    for (const item of masterItems) {
      if (prices[item.id] !== undefined) item.basePrice = prices[item.id];
    }
  } catch {}
}

/** 保存済みオプション価格をinputに適用 */
function applySavedOptionPrices() {
  try {
    let d = localStorage.getItem("ban_option_prices");
    if (!d && typeof DEFAULT_OPTION_PRICES !== "undefined") {
      d = JSON.stringify(DEFAULT_OPTION_PRICES);
    }
    if (!d) return;
    const prices = JSON.parse(d);
    for (const id in prices) {
      const el = document.getElementById(id);
      if (el) el.value = prices[id];
    }
  } catch {}
}

// ============================================================
// グループ合計管理（K2太陽光等の合計欄）
// ============================================================

let groupTotals = {};
function loadGroupTotals() {
  try {
    const d = localStorage.getItem(STORAGE_GROUP_TOTALS);
    if (d) { groupTotals = JSON.parse(d); return; }
  } catch {}
  if (typeof DEFAULT_GROUP_TOTALS !== "undefined") {
    groupTotals = JSON.parse(JSON.stringify(DEFAULT_GROUP_TOTALS));
  }
}
function saveGroupTotals() {
  try {
    localStorage.setItem(STORAGE_GROUP_TOTALS, JSON.stringify(groupTotals));
  } catch(e) { console.error("saveGroupTotals failed:", e); }
}
function onGroupTotalChange(groupName, val) {
  groupTotals[groupName] = parseFloat(val) || 0;
  saveGroupTotals();
}

// ============================================================
// マスタ初期化
// ============================================================

let masterItems = loadMaster();
migrateControlTransformerPrices();
let cubicleItems = loadCubicle();
loadGroupTotals();
let sr1Comments = loadSr1Comments();


saveSr1Comments(); // デフォルト補完した値を即保存

// クリック回数トラッキング（選択色の濃さ管理）
let masterClickCounts = {};
let customClickCounts = {};

function selectionColor(count) {
  return `rgba(202,138,4,${Math.min(count * 0.25, 0.85)})`;
}

function selectionClass(count) {
  return count > 0 ? " mg-selected" : "";
}

function selectionStyle(count, fallback) {
  if (count > 0) return `style="--selection-bg:${selectionColor(count)}"`;
  return fallback ? `style="background:${fallback}"` : "";
}

function setSelectionState(el, count) {
  if (!el) return;
  el.classList.toggle("mg-selected", count > 0);
  if (count > 0) el.style.setProperty("--selection-bg", selectionColor(count));
  else el.style.removeProperty("--selection-bg");
}

function refreshCatalogSelectionStyles() {
  document.querySelectorAll("[data-item-id]").forEach(el => {
    setSelectionState(el, masterClickCounts[el.dataset.itemId] || 0);
  });
  document.querySelectorAll("[data-custom-selection-key]").forEach(el => {
    setSelectionState(el, customClickCounts[el.dataset.customSelectionKey] || 0);
  });
}

function recordCustomSelection(key) {
  customClickCounts[key] = (customClickCounts[key] || 0) + 1;
  refreshCatalogSelectionStyles();
  const el = Array.from(document.querySelectorAll("[data-custom-selection-key]"))
    .find(node => node.dataset.customSelectionKey === key);
  if (el) {
    el.classList.add("mg-flash");
    setTimeout(() => el.classList.remove("mg-flash"), 400);
  }
}

/** 盤 + キュービクル両方から品目を検索 */
function getMasterItem(id) {
  return masterItems.find(m => m.id === id) || cubicleItems.find(m => m.id === id);
}

/** IDがキュービクルアイテムかどうか判定 */
function isCubicleItem(id) {
  return id && id.startsWith("K");
}

/** 保存デバウンス（oninput対策: メモリ更新は即時、localStorage保存は遅延） */
let _saveCubicleTimer = null;
let _saveMasterTimer = null;
function debouncedSaveCubicle() {
  if (_saveCubicleTimer) clearTimeout(_saveCubicleTimer);
  _saveCubicleTimer = setTimeout(() => { saveCubicle(); _saveCubicleTimer = null; }, 300);
}
function debouncedSaveMaster() {
  if (_saveMasterTimer) clearTimeout(_saveMasterTimer);
  _saveMasterTimer = setTimeout(() => { saveMaster(); _saveMasterTimer = null; }, 300);
}

function mainBreakerDifference(af) {
  const spec = af + " 3P";
  const main = masterItems.find(item => item.category === "A" && item.name === "主幹MCCB" && item.spec === spec);
  const branch = masterItems.find(item => item.category === "A" && item.name === "分岐MCCB" && item.spec === spec);
  if (!main || !branch) return null;
  return Number((main.basePrice - branch.basePrice).toFixed(3));
}

function addMainBreakerDifference(af) {
  const price = mainBreakerDifference(af);
  if (price === null) return;
  const spec = af + " 3P";
  const input = prompt("数量を入力してください\n主幹差 " + spec, "1");
  const qty = parseInt(input, 10);
  if (!Number.isInteger(qty) || qty <= 0) return;
  const key = "main-breaker-difference:" + af;
  activeUnit().lines.push({
    type: "custom", lineId: genId(), name: "主幹差", spec, qty,
    unitPrice: price, lineNote: "", customSelectionKey: key,
  });
  recordCustomSelection(key);
  updateAddedCount();
  updateCubicleAddedCount();
  showToast("追加: 主幹差 " + spec + " × " + qty);
}

/** 価格変更時の保存先を自動判定 */
function onMasterPriceChange(id, field, val) {
  const m = getMasterItem(id);
  if (m) {
    m[field] = parseFloat(val) || 0;
    if (isCubicleItem(id)) debouncedSaveCubicle(); else debouncedSaveMaster();
    if (field === "basePrice" && m.category === "A" && /^(主幹|分岐)MCCB$/.test(m.name)) {
      const af = m.spec.match(/^(\d+AF) 3P$/)?.[1];
      if (af) {
        const button = document.getElementById("main-breaker-difference-" + af);
        if (button) button.textContent = fmtNum(mainBreakerDifference(af));
      }
    }
    // 太陽光合計積算価格セル更新
    const row = document.querySelector(`tr[data-item-id="${id}"]`);
    if (row) {
      const table = row.closest("table");
      const totalCell = table && table.querySelector(".mg-solar-total");
      if (totalCell) {
        let sum = 0;
        table.querySelectorAll("tr[data-item-id]").forEach(tr => {
          const inp = tr.querySelector("input[type='number']");
          const itm = getMasterItem(tr.dataset.itemId);
          const qty = itm && itm._qty ? parseInt(itm._qty) || 1 : 1;
          sum += Math.round((parseFloat(inp?.value) || 0) * qty);
        });
        const inp2 = totalCell.querySelector("input");
        if (inp2) inp2.value = sum; else totalCell.textContent = sum;
      }
    }
  }
}
function onMasterNoteChange(id, val) {
  const m = getMasterItem(id);
  if (m) {
    m.note = val;
    if (isCubicleItem(id)) saveCubicle(); else saveMaster();
  }
}
function onMasterExtraChange(id, field, val) {
  const m = getMasterItem(id);
  if (m) {
    m[field] = val;
    if (isCubicleItem(id)) saveCubicle(); else saveMaster();
  }
}

// ============================================================
// 見積もりデータ
// ============================================================

function createNewEstimate() {
  return {
    id: genId(),
    name: "",
    createdAt: new Date().toISOString(),
    updatedAt: new Date().toISOString(),
    project: {
      projectName: "", customerName: "", location: "",
      date: new Date().toISOString().split("T")[0],
      estimateNo: "", staff: "",
    },
    units: [{
      unitId: genId(),
      unitName: "項目1",
      lines: [],
      listRate: DEFAULT_RATES.listRate,
      netRate: DEFAULT_RATES.netRate,
      includeInOverallTotals: true,
    }],
    notes: "",
  };
}

/** 管理表の品目名・仕様を見積向けの表記にする。 */
function getMasterEstimateDisplay(master) {
  const display = { name: master.name, spec: master.spec || "" };
  if (master.category === "A") {
    if (/^分岐(?:MCCB|ELCB)$/.test(master.name) && /^\d+AF (?:スペース|AL\/AX|SHT|機械連動子)$/.test(display.spec)) {
      display.name = "分岐オプション";
    }
    if (/^主幹(?:MCCB|ELCB)$/.test(master.name) && /^\d+AF (?:AL\/AX|SHT|機械連動子)$/.test(display.spec)) {
      display.name = "主幹オプション";
    }
    return display;
  }
  if (master.category !== "C" || master.name !== "MCなど(単品)") return display;
  const match = display.spec.match(/^(\S+kW) (88(?:\(正逆\))?|Y-△(?:2C|3C|M\+2C|CLOS)|SC(?:220|440)V)$/);
  if (!match) return display;
  const [, rowKey, equipment] = match;
  const rowValue = column => {
    const item = masterItems.find(m => m.category === master.category &&
      m.name === master.name && m.spec === rowKey + " " + column);
    const value = Number(item?.basePrice);
    return Number.isFinite(value) && value > 0 ? value : null;
  };
  const ratings = [];
  // SCの容量は対応する電圧の欄を使う。MCのAFはSCの定格ではない。
  if (!equipment.startsWith("SC")) {
    const amps = rowValue("MCAF");
    if (amps !== null) ratings.push(amps + "A");
  }
  for (const [column, voltage] of [["MC200V", "200V"], ["MC400V", "400V"]]) {
    if (equipment === "SC220V" && voltage !== "200V") continue;
    if (equipment === "SC440V" && voltage !== "400V") continue;
    const capacity = rowValue(column);
    if (capacity !== null) ratings.push(voltage + " " + capacity + "kW");
  }
  display.spec = equipment + " / " + (ratings.length ? ratings.join(" / ") : "容量記載なし");
  return display;
}

// 過去に別商品で使われていたIDのうち、当時の単価で一意に判定できるものだけ移行する。
const LEGACY_ESTIMATE_ITEM_MIGRATIONS = {
  B060: { "35": "B06u" },
  K3070: { "4500": "K10DT0" },
  K3071: { "4626": "K10DT1" },
  K3072: { "5802": "K10DT2" },
  K3073: { "5826": "K10DT3" },
  K3074: { "1704": "K10DT4" },
};

function migrateEstimateLines(lines) {
  if (!Array.isArray(lines)) return [];
  for (const line of lines) {
    if (!line || line.type !== "item") continue;
    const byPrice = LEGACY_ESTIMATE_ITEM_MIGRATIONS[line.masterItemId];
    const migratedId = byPrice && byPrice[String(Number(line.unitPrice))];
    if (migratedId) {
      line.masterItemId = migratedId;
      const master = getMasterItem(migratedId);
      if (master) {
        line.sourceName = master.name;
        line.sourceSpec = master.spec || "";
        line.sourceCatalog = isCubicleItem(migratedId) ? "cubicle" : "master";
      }
    }
    const master = getMasterItem(line.masterItemId);
    if (master?.category === "C" && master.name === "MCなど(単品)") {
      const display = getEstimateLineDisplay(line);
      line.sourceName = display.name;
      line.sourceSpec = display.spec;
    }
  }
  return lines;
}

/** 旧形式（lines直下）→新形式（units配列）へ変換し、旧IDも安全な範囲で更新する。 */
function migrateEstimate(e) {
  let migrated = e;
  if (!migrated.units) {
    const unitName = (migrated.project && migrated.project.panelName) || "項目1";
    migrated = Object.assign({}, migrated);
    if (migrated.project) {
      migrated.project = Object.assign({}, migrated.project);
      delete migrated.project.panelName;
    }
    migrated.units = [{
      unitId: genId(),
      unitName: unitName,
      lines: migrated.lines || [],
      listRate: migrated.listRate != null ? migrated.listRate : DEFAULT_RATES.listRate,
      netRate: migrated.netRate != null ? migrated.netRate : DEFAULT_RATES.netRate,
      includeInOverallTotals: true,
    }];
    delete migrated.lines;
    delete migrated.listRate;
    delete migrated.netRate;
  }
  for (const unit of migrated.units) {
    unit.lines = migrateEstimateLines(unit.lines);
    // 旧データは従来どおり、すべて全体合計の対象として扱う。
    if (typeof unit.includeInOverallTotals !== "boolean") unit.includeInOverallTotals = true;
  }
  return migrated;
}

function unitIncludedInOverallTotals(unit) {
  return unit?.includeInOverallTotals !== false;
}

/** 見積行は追加時の名称・仕様を優先し、マスタ更新による別商品表示を防ぐ。 */
function getEstimateLineDisplay(line) {
  const master = getMasterItem(line.masterItemId);
  const display = master ? getMasterEstimateDisplay(master) : { name: "(不明)", spec: "" };
  // 旧形式の自動生成仕様だけを補正し、修正済みの保存値や個別編集は保持する。
  const legacyMCSpec = master?.category === "C" && master.name === "MCなど(単品)" &&
    (typeof line.sourceName !== "string" || line.sourceName === master.name) &&
    line.sourceSpec === master.spec;
  const legacyOptionName = master?.category === "A" && display.name !== master.name &&
    line.sourceName === master.name && (line.sourceSpec == null || line.sourceSpec === master.spec);
  return {
    name: typeof line.sourceName === "string" && !legacyOptionName ? line.sourceName : display.name,
    spec: typeof line.sourceSpec === "string" && !legacyMCSpec ? line.sourceSpec : display.spec,
    isCubicle: line.sourceCatalog === "cubicle" ||
      (line.sourceCatalog == null && isCubicleItem(line.masterItemId)),
  };
}

let currentEstimate = createNewEstimate();
let activeUnitIndex = 0;
function activeUnit() { return currentEstimate.units[activeUnitIndex]; }

// 複数項目表示の横位置。再描画してもユーザーが見ていた位置を維持する。
let _estimateHorizontalScroll = 0;
let _revealActiveUnitAfterRender = false;

let savedEstimates = loadSavedEstimates();

// ============================================================
// localStorage（見積もり）
// ============================================================

function loadSavedEstimates() {
  try {
    const arr = JSON.parse(localStorage.getItem(STORAGE_ESTIMATES) || "[]");
    return arr.map(e => migrateEstimate(e));
  }
  catch { return []; }
}
function persistEstimates() {
  localStorage.setItem(STORAGE_ESTIMATES, JSON.stringify(savedEstimates));
}

function saveCurrentEstimate() {
  // 毎回確認: Enterでそのまま、書き換えれば改名、キャンセルで保存中止
  const n = prompt("見積もり名を入力:", currentEstimate.name || currentEstimate.project.projectName || "新規見積もり");
  if (!n) return;
  currentEstimate.name = n;
  currentEstimate.updatedAt = new Date().toISOString();
  currentEstimate.project.date = new Date().toISOString().split("T")[0]; // 見積日を保存日に更新
  const i = savedEstimates.findIndex(e => e.id === currentEstimate.id);
  if (typeof syncAllRenovationQuoteLines === "function") syncAllRenovationQuoteLines();
  const copy = JSON.parse(JSON.stringify(currentEstimate));
  if (i >= 0) savedEstimates[i] = copy; else savedEstimates.push(copy);
  persistEstimates();
  renderProjectInfo();
  renderEstimateSelector();
  showToast("保存しました: " + currentEstimate.name);
}

function loadEstimate(id) {
  const e = savedEstimates.find(x => x.id === id);
  if (!e) return;
  currentEstimate = migrateEstimate(JSON.parse(JSON.stringify(e)));
  activeUnitIndex = 0;
  _estimateHorizontalScroll = 0;
  rebuildClickCounts();
  renderEstimateTab();
  showToast("読み込みました: " + currentEstimate.name);
}

function deleteEstimateById(id) {
  const e = savedEstimates.find(x => x.id === id);
  if (!e || !confirm("「" + e.name + "」を削除しますか？")) return;
  savedEstimates = savedEstimates.filter(x => x.id !== id);
  persistEstimates();
  renderEstimateSelector();
  showToast("削除しました");
}

// ============================================================
// タブ切り替え
// ============================================================

function switchTab(name) {
  document.querySelectorAll(".tab-btn").forEach(t => t.classList.toggle("active", t.dataset.tab === name));
  document.querySelectorAll(".tab-content").forEach(t => t.classList.toggle("active", t.id === "tab-" + name));
  const main = document.querySelector(".main-container");
  main?.classList.toggle("estimate-wide", name === "estimate");
  main?.classList.toggle("catalog-wide", name === "master" || name === "cubicle" || name === "renovation");
  if (name === "master") renderMasterTable();
  if (name === "cubicle") renderCubicleTable();
  if (name === "renovation" && typeof renderRenovationTab === "function") renderRenovationTab();
  if (name === "estimate") renderEstimateTab();
  requestAnimationFrame(updateStickyOffsets);
}

// ============================================================
// カテゴリ折りたたみ
function toggleCat(headingEl) {
  const block = headingEl.parentElement;
  block.classList.toggle("collapsed");
}

function renderCatalogToc(containerId, groups, prefix) {
  const container = document.getElementById(containerId);
  if (!container) return;
  container.innerHTML = `<div class="catalog-toc-title">目次</div>` + groups.map(cg =>
    `<button type="button" onclick="jumpToCatalogCategory('${prefix}-cat-${escAttr(cg.id)}')" title="${escAttr(cg.id + '. ' + cg.label)}">` +
      `<span class="catalog-toc-code">${esc(cg.id)}</span>` +
      `<span class="catalog-toc-label">${esc(cg.label)}</span>` +
    `</button>`
  ).join("");
}

function jumpToCatalogCategory(id) {
  const block = document.getElementById(id);
  if (!block) return;
  block.classList.remove("collapsed");
  block.scrollIntoView({ behavior: "smooth", block: "start" });
}

const SPECIAL_ESTIMATE_IMAGE_BLOCKS = [
  { name: "トンネル1", image: "tunnel-1.png" },
  { name: "トンネル2", image: "tunnel-2.png" },
  { name: "トンネル3", image: "tunnel-3.png" },
  { name: "トンネル4", image: "tunnel-4.png" },
  { name: "トンネル5", image: "tunnel-5.png" },
  { name: "トンネル6", image: "tunnel-6.png" },
  { name: "トンネル7", image: "tunnel-7.png" },
];

function renderSpecialEstimateImageBlocks(nameGroups) {
  return SPECIAL_ESTIMATE_IMAGE_BLOCKS.map(block => {
    const estimateGroup = nameGroups.find(group => group.name === block.name);
    const estimateTable = estimateGroup
      ? renderNameGroup(estimateGroup, MATRIX_GROUPS)
      : `<div class="special-estimate-pending-table">
          <div class="special-estimate-pending-table-title">${esc(block.name)}</div>
          <div class="special-estimate-pending-table-body">積算項目は次の指示で設定</div>
        </div>`;
    return `
    <section class="cat-subgroup special-estimate-priced-card tunnel-estimate-card">
      <div class="cat-sub-heading">${esc(block.name)}</div>
      <div class="cat-subgroup-inner cat-sr1-row">
        <div class="cat-sr1-img">
          <button type="button" class="special-estimate-image-button"
            onclick="showSpecialEstimateImage('img/${escAttr(block.image)}','${escAttr(block.name)}')"
            title="${escAttr(block.name)}を拡大表示">
            <img src="img/${escAttr(block.image)}" alt="${escAttr(block.name)} 図面" loading="lazy">
            <span class="special-estimate-zoom-label">クリックで拡大</span>
          </button>
          <div class="special-estimate-pending-comment">
            <label>コメント:</label>
            <div class="special-estimate-pending-field">コメントは次の指示で設定</div>
          </div>
        </div>
        <div class="cat-sr1-table">${estimateTable}</div>
      </div>
    </section>`;
  }).join("");
}

function showSpecialEstimateImage(src, title) {
  const overlay = document.createElement("div");
  overlay.className = "special-image-overlay";
  overlay.setAttribute("role", "dialog");
  overlay.setAttribute("aria-modal", "true");
  overlay.setAttribute("aria-label", title + " 拡大図");
  overlay.innerHTML = `
    <div class="special-image-dialog">
      <div class="special-image-dialog-header">
        <strong>${esc(title)}</strong>
        <button type="button" class="special-image-close" aria-label="閉じる">×</button>
      </div>
      <div class="special-image-scroll"><img src="${escAttr(src)}" alt="${escAttr(title)} 拡大図"></div>
    </div>`;
  let onKeyDown;
  const close = () => {
    document.removeEventListener("keydown", onKeyDown);
    overlay.remove();
  };
  overlay.addEventListener("click", event => { if (event.target === overlay) close(); });
  overlay.querySelector(".special-image-close").addEventListener("click", close);
  onKeyDown = event => {
    if (event.key !== "Escape") return;
    close();
  };
  document.addEventListener("keydown", onKeyDown);
  document.body.appendChild(overlay);
  overlay.querySelector(".special-image-close").focus();
}

// 管理表（盤）レンダリング — PDFマトリクス形式
// ============================================================

function renderMasterTable() {
  const container = document.getElementById("master-content");

  // CATEGORIESの定義順でグループ化
  const catMap = {};
  for (const item of masterItems) {
    if (!catMap[item.category]) catMap[item.category] = [];
    catMap[item.category].push(item);
  }
  const catGroups = [];
  for (const cat of CATEGORIES) {
    if ((catMap[cat.id] && catMap[cat.id].length > 0) || cat.id === "G" || cat.id === "I") {
      catGroups.push({ id: cat.id, label: cat.name, items: catMap[cat.id] || [] });
    }
  }

  const COLLAPSED_CATS_MASTER = new Set(["D", "E", "F", "H", "I", "J"]);
  let html = "";
  for (const cg of catGroups) {
    const collapsed = COLLAPSED_CATS_MASTER.has(cg.id) ? " collapsed" : "";
    html += `<div class="cat-block${collapsed}" id="master-cat-${escAttr(cg.id)}">`;
    html += `<div class="cat-heading" onclick="toggleCat(this)"><span class="cat-toggle">▼</span> ${esc(cg.id)}. ${esc(cg.label)}</div>`;

    // カテゴリ内を品名でさらにグループ化
    const nameGroups = [];
    const nameGroupMap = new Map();
    for (const item of cg.items) {
      let group = nameGroupMap.get(item.name);
      if (!group) {
        group = { name: item.name, items: [] };
        nameGroupMap.set(item.name, group);
        nameGroups.push(group);
      }
      group.items.push(item);
    }

    // footerGroupとして使われている名前を収集
    const footerNames = new Set();
    for (const key in MATRIX_GROUPS) {
      const md = MATRIX_GROUPS[key];
      if (md.footerGroup) footerNames.add(md.footerGroup);
      if (md.footerGroups) md.footerGroups.forEach(fg => footerNames.add(fg.group));
    }
    // 通常nameGroupにfooterを付ける設定
    const NAME_GROUP_FOOTERS = {
      "BOX (筐体)": { group: "マスト", label: "マスト" },
    };
    for (const k in NAME_GROUP_FOOTERS) footerNames.add(NAME_GROUP_FOOTERS[k].group);

    const stackCats = ["F", "H"];
    const gridCats = { "B": "cat-tables-grid4", "D": "cat-tables-grid4", "E": "cat-tables-grid3" };
    const gridSpanNames = { "E": { "接地端子盤(100sq,200A)": 2 } };
    const extraClass = stackCats.includes(cg.id) ? " cat-tables-stack" : (gridCats[cg.id] || "");
    const catTablesClass = "cat-tables" + (extraClass ? " " + extraClass : "");

    // サブグループ定義があればチームごとに横並び
    const subGroups = CAT_SUBGROUPS[cg.id];
    if (subGroups) {
      // 明示的に割り当てられた名前を収集（ワイルドカード展開用）
      const assignedNames = new Set();
      for (const sg of subGroups) {
        if (!sg.names.includes("*")) sg.names.forEach(n => assignedNames.add(n));
      }

      html += `<div class="cat-tables cat-tables-grouped">`;
      for (const sg of subGroups) {
        const isWild = sg.names.includes("*");
        const matchName = (name) => isWild ? !assignedNames.has(name) : sg.names.includes(name);

        html += `<div class="cat-subgroup${sg.stack ? " cat-subgroup-stack" : ""}">`;
        if (sg.label) html += `<div class="cat-sub-heading">${esc(sg.label)}</div>`;
        html += `<div class="cat-subgroup-inner">`;
        // stackNames指定があれば、対象を縦積みカラムにまとめる
        if (sg.stackNames && sg.stackNames.length > 0) {
          html += `<div class="cat-stack-col">`;
          for (const ng of nameGroups) {
            if (!sg.stackNames.includes(ng.name)) continue;
            html += renderNameGroup(ng, MATRIX_GROUPS);
          }
          html += `</div>`;
          for (const ng of nameGroups) {
            if (footerNames.has(ng.name)) continue;
            if (!matchName(ng.name)) continue;
            if (sg.stackNames.includes(ng.name)) continue;
            html += renderNameGroup(ng, MATRIX_GROUPS);
          }
        } else {
          for (const ng of nameGroups) {
            if (footerNames.has(ng.name)) continue;
            if (!matchName(ng.name)) continue;
            html += renderNameGroup(ng, MATRIX_GROUPS);
          }
        }
        html += `</div></div>`;
      }
      html += `</div></div>`;
    } else {
      html += `<div class="${catTablesClass}${cg.id === "J" ? " special-estimate-grid" : ""}">`;
      // カテゴリIの場合、カスタム入力テーブルを表示
      if (cg.id === "I") {
        html += renderCustomInputTable();
      }
      // カテゴリGの場合、P-BOX計算機を先頭に挿入
      if (cg.id === "G") {
        html += `<div class="cat-tables-grid4 pbox-tools-grid">`;
        html += renderPBoxCalculator();
        html += renderDuctCalculator();
        html += renderFrameCalculator();
        html += renderTrayCalculator();
        html += renderOptionTable();
        html += renderQuickItemsTable();
        html += renderSusDiffTable();
        html += `</div>`;
      }
      const vStacks = VERTICAL_STACKS[cg.id] || [];
      const vStackMap = {};
      for (const vs of vStacks) {
        for (const name of vs) vStackMap[name] = vs;
      }
      const hPairs = HORIZONTAL_PAIRS[cg.id] || [];
      const hPairMap = {};
      for (const hp of hPairs) {
        for (const name of hp) hPairMap[name] = hp;
      }
      const renderedStacks = new Set();
      const renderedHPairs = new Set();
      // 統合マトリクスの描画
      const mergedDefs = MERGED_MATRICES[cg.id] || [];
      const mergedNames = new Set();
      const singleZoneDefs = SINGLE_ZONE_DEFS[cg.id] || [];
      const allSingleNames = new Set();
      for (const sz of singleZoneDefs) {
        const ns = Array.isArray(sz.names) ? sz.names : sz.names;
        for (const n of ns) allSingleNames.add(n);
      }
      const singleZoneMerged = [];
      let lgPrimaryGridOpen = false;
      for (let mdi = 0; mdi < mergedDefs.length; mdi++) {
        const md = mergedDefs[mdi];
        if (cg.id === "A" && mdi === 0) {
          html += `<div class="cat-lg-primary-grid">`;
          lgPrimaryGridOpen = true;
        }
        if (cg.id === "A" && mdi === 2 && lgPrimaryGridOpen) {
          html += `</div>`;
          lgPrimaryGridOpen = false;
        }
        if (singleZoneDefs.length > 0 && md.singleZone) {
          singleZoneMerged.push(md);
        } else {
          html += renderMergedMatrix(md, nameGroups);
        }
        for (const g of md.groups) mergedNames.add(g.nameGroup);
        if (md.hideNames) for (const n of md.hideNames) mergedNames.add(n);
      }
      if (lgPrimaryGridOpen) html += `</div>`;
      // 単品ゾーン描画
      if (singleZoneDefs.length > 0) {
        let singleBlockNum = 0;
        html += `<div class="cubicle-single-zone">`;
        html += `<div class="cubicle-single-zone-heading">単品</div>`;
        for (const sz of singleZoneDefs) {
          const namesArr = Array.isArray(sz.names) ? sz.names : [...sz.names];
          // 配列順序で描画、なければnameGroups順
          const orderedNgs = [];
          for (const name of namesArr) {
            const ng = nameGroups.find(n => n.name === name);
            if (ng && !mergedNames.has(ng.name)) orderedNgs.push(ng);
          }
          // このゾーンに属するsingleZone統合表を収集
          const zoneMerged = singleZoneMerged.filter(md => {
            const namesSet = new Set(namesArr);
            return namesSet.has(md.groups[0].nameGroup);
          });
          if (orderedNgs.length === 0 && zoneMerged.length === 0) continue;
          html += `<div class="cat-single-grid${sz.cols}">`;
          // singleZone統合表をゾーン内に描画
          for (const md of zoneMerged) {
            singleBlockNum++;
            html += renderMergedMatrix(md, nameGroups, singleBlockNum);
          }
          for (const ng of orderedNgs) {
            singleBlockNum++;
            const isWide = sz.wideNames && sz.wideNames.has(ng.name);
            const spanN = sz.spanNames && sz.spanNames[ng.name];
            if (isWide) html += `<div class="cat-single-wide3">`;
            else if (spanN) html += `<div style="grid-column:span ${spanN}">`;
            html += sz.trSpace ? renderTrSpaceGroup(ng, singleBlockNum) : renderNameGroup(ng, MATRIX_GROUPS, singleBlockNum);
            if (isWide || spanN) html += `</div>`;
          }
          html += `</div>`;
        }
        html += `</div>`;
        // 単品ブロックの外に画像を挿入
        if (allSingleNames.has("MCなど(単品)") && cg.id === "C") {
          html += `<div class="cat-img-row3">`;
          html += `<div class="cat-inline-img"><img src="img/tansen-zurei.png" alt="単線接続図例"></div>`;
          html += `<div class="cat-inline-img"><img src="img/seigyoban1.png" alt="キャビネット形式及び単位装置の記号"></div>`;
          html += `<div class="cat-inline-img"><img src="img/seigyoban2.png" alt="単位装置の機能1"></div>`;
          html += `</div>`;
        } else {
          if (allSingleNames.has("MCなど(単品)")) {
            html += `<div class="cat-inline-img"><img src="img/tansen-zurei.png" alt="単線接続図例"></div>`;
          }
          if (allSingleNames.has("フロートスイッチ") && cg.id === "C") {
            html += `<div class="cat-inline-img"><img src="img/seigyoban1.png" alt="キャビネット形式及び単位装置の記号"></div>`;
            html += `<div class="cat-inline-img"><img src="img/seigyoban2.png" alt="単位装置の機能1"></div>`;
          }
        }
      }
      for (const ng of nameGroups) {
        if (footerNames.has(ng.name)) continue;
        if (mergedNames.has(ng.name)) continue;
        if (allSingleNames.has(ng.name)) continue;
        // 空調盤SR-1: 旧来の大判画像・積算例を省き、件名別比較を中心に表示
        if ((ng.name === "空調盤SR-1" || ng.name === "空調盤SR-1(コインタイマー)") && cg.id === "J") {
          const cmtVal = sr1Comments[ng.name] || "";
          html += `<div class="cat-subgroup special-estimate-priced-card"><div class="cat-sub-heading">${esc(ng.name)}</div>`;
          html += `<div style="padding:8px 10px 0;"><label style="font-weight:bold;font-size:13px;">コメント:</label>`;
          const cmtRows = Math.max(2, (cmtVal.match(/\n/g) || []).length + 1);
          html += `<textarea rows="${cmtRows}" style="width:100%;margin-top:4px;resize:vertical;box-sizing:border-box;" onchange="onSr1Comment('${esc(ng.name)}', this.value)">${esc(cmtVal)}</textarea>`;
          html += `</div>`;
          html += renderSr1ComparisonTable(ng.name, ng);
          html += `</div>`;
          if (ng.name === "空調盤SR-1") {
            const wallGroupName = "空調盤SR-1(壁掛型)";
            const wallComment = sr1Comments[wallGroupName] || "";
            html += `<div class="cat-subgroup special-estimate-priced-card"><div class="cat-sub-heading">${esc(wallGroupName)}</div>`;
            html += `<div style="padding:8px 10px 0;"><label style="font-weight:bold;font-size:13px;">コメント:</label>`;
            const wallCommentRows = Math.max(2, (wallComment.match(/\n/g) || []).length + 1);
            html += `<textarea rows="${wallCommentRows}" style="width:100%;margin-top:4px;resize:vertical;box-sizing:border-box;" onchange="onSr1Comment('${esc(wallGroupName)}', this.value)">${esc(wallComment)}</textarea>`;
            html += `</div>`;
            html += renderSr1ComparisonTable(wallGroupName, { name: wallGroupName, items: [] }, false);
            html += `</div>`;
          }
          continue;
        }
        if (cg.id === "J" && SPECIAL_ESTIMATE_IMAGE_BLOCKS.some(block => block.name === ng.name)) continue;
        const hp = hPairMap[ng.name];
        if (hp) {
          const key = hp.join("|");
          if (renderedHPairs.has(key)) continue;
          renderedHPairs.add(key);
          html += `<div class="cat-hpair">`;
          for (const hName of hp) {
            const hng = nameGroups.find(g => g.name === hName);
            if (hng) html += renderNameGroup(hng, MATRIX_GROUPS);
          }
          html += `</div>`;
        } else {
          const vs = vStackMap[ng.name];
          if (vs) {
            const key = vs.join("|");
            if (renderedStacks.has(key)) continue;
            renderedStacks.add(key);
            html += `<div class="cat-stack-col">`;
            for (const vName of vs) {
              const vng = nameGroups.find(g => g.name === vName);
              if (vng) html += renderNameGroup(vng, MATRIX_GROUPS);
            }
            html += `</div>`;
          } else {
            const catSpans = gridSpanNames[cg.id];
            const span = catSpans && catSpans[ng.name];
            if (span) html += `<div style="grid-column:span ${span}">`;
            const ngFooter = NAME_GROUP_FOOTERS[ng.name];
            if (ngFooter) {
              const fng = nameGroups.find(g => g.name === ngFooter.group);
              let ngHtml = renderNameGroup(ng, MATRIX_GROUPS);
              if (fng) {
                let fh = `<table class="mg-table mg-footer-table"><tbody><tr><td class="mg-row-group-header" colspan="2">${esc(ngFooter.label)}</td></tr>`;
                for (const fi of fng.items) {
                  const cnt = masterClickCounts[fi.id] || 0;
                  const selectedClass = selectionClass(cnt);
                  const selectedStyle = selectionStyle(cnt);
                  fh += `<tr class="mg-clickable${selectedClass}" data-item-id="${fi.id}" ${selectedStyle} onclick="addFromMaster(event,'${fi.id}')">`;
                  fh += `<td class="mg-row-label">${esc(fi.spec)}</td>`;
                  fh += `<td class="mg-price mg-matrix-cell">`;
                  fh += `<input type="number" min="0" step="0.1" value="${fi.basePrice}"
                        oninput="onMasterPriceChange('${fi.id}','basePrice',this.value)"
                        onchange="onMasterPriceChange('${fi.id}','basePrice',this.value)" onclick="event.stopPropagation()">`;
                  fh += `<span class="mg-cell-overlay" title="クリックで見積に追加"></span>`;
                  fh += `</td></tr>`;
                }
                fh += `</tbody></table>`;
                ngHtml = ngHtml.replace(/<\/div>\s*$/, fh + '</div>');
              }
              html += ngHtml;
            } else {
              html += renderNameGroup(ng, MATRIX_GROUPS);
            }
            if (span) html += `</div>`;
          }
        }
        // 特定の名前グループの後に画像を挿入
        if (ng.name === "MCなど(単品)") {
          html += `<div class="cat-inline-img"><img src="img/tansen-zurei.png" alt="単線接続図例"></div>`;
        }
        if (ng.name === "フロートスイッチ") {
          html += `<div class="cat-inline-img"><img src="img/seigyoban1.png" alt="キャビネット形式及び単位装置の記号"></div>`;
          html += `<div class="cat-inline-img"><img src="img/seigyoban2.png" alt="単位装置の機能1"></div>`;
        }
        if (ng.name === "その他" && cg.id === "F") {
          html += `<div class="cat-inline-img"><img src="img/jakuden-list.png" alt="弱電端子盤リスト" style="max-width:600px"></div>`;
        }
      }
      if (cg.id === "J") html += renderSpecialEstimateImageBlocks(nameGroups);
      html += `</div></div>`;
    }
  }
  container.innerHTML = html;
  applySavedOptionPrices();
  refreshCatalogSelectionStyles();
  renderCatalogToc("master-toc", catGroups, "master");
  updateAddedCount();
  renderCatalogEstimatePanels();
}

// ============================================================
// P-BOX 寸法入力型計算機
// ============================================================

function renderPBoxCalculator() {
  return `<div class="name-group pbox-calc">
    <div class="pbox-title">P-BOX 寸法計算</div>
    <div class="pbox-inputs">
      <label>W<input type="number" id="pbox-w" min="0" placeholder="mm" oninput="calcPBox()"></label>
      <label>H<input type="number" id="pbox-h" min="0" placeholder="mm" oninput="calcPBox()"></label>
      <label>D<input type="number" id="pbox-d" min="0" placeholder="mm" oninput="calcPBox()"></label>
    </div>
    <div class="pbox-results" id="pbox-results">
      <div class="pbox-result-cell" data-custom-selection-key="pbox:屋内" id="pbox-r-indoor" onclick="addPBoxToEstimate('屋内')">屋内<br><span>—</span></div>
      <div class="pbox-result-cell" data-custom-selection-key="pbox:屋外" id="pbox-r-outdoor" onclick="addPBoxToEstimate('屋外')">屋外<br><span>—</span></div>
      <div class="pbox-result-cell" data-custom-selection-key="pbox:屋外(SUS)" id="pbox-r-sus" onclick="addPBoxToEstimate('屋外(SUS)')">屋外(SUS)<br><span>—</span></div>
      <div class="pbox-result-cell" data-custom-selection-key="pbox:屋内(扉付)" id="pbox-r-indoor-door" onclick="addPBoxToEstimate('屋内(扉付)')">屋内(扉付)<br><span>—</span></div>
      <div class="pbox-result-cell" data-custom-selection-key="pbox:屋外(扉付)" id="pbox-r-outdoor-door" onclick="addPBoxToEstimate('屋外(扉付)')">屋外(扉付)<br><span>—</span></div>
      <div class="pbox-result-cell" data-custom-selection-key="pbox:屋外(SUS,扉付)" id="pbox-r-sus-door" onclick="addPBoxToEstimate('屋外(SUS,扉付)')">屋外(SUS,扉付)<br><span>—</span></div>
    </div>
    <div class="pbox-rates">
      <div class="pbox-rate-row">
        <label class="pbox-rate-item">≤1000<input type="number" id="pbox-rate-1000" value="25" step="1" oninput="calcPBox()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
        <label class="pbox-rate-item">≤1600<input type="number" id="pbox-rate-1600" value="30" step="1" oninput="calcPBox()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
        <label class="pbox-rate-item">≤2000<input type="number" id="pbox-rate-2000" value="35" step="1" oninput="calcPBox()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
      </div>
      <div class="pbox-rate-row">
        <label class="pbox-rate-item">≤2300<input type="number" id="pbox-rate-2300" value="40" step="1" oninput="calcPBox()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
        <label class="pbox-rate-item">&gt;2300<input type="number" id="pbox-rate-over" value="45" step="1" oninput="calcPBox()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
      </div>
      <div class="pbox-rate-row">
        <label class="pbox-rate-item">屋外<input type="number" id="pbox-rate-outdoor" value="1.2" step="0.1" oninput="calcPBox()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
        <label class="pbox-rate-item">SUS<input type="number" id="pbox-rate-sus" value="3.5" step="0.1" oninput="calcPBox()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
        <label class="pbox-rate-item">扉付<input type="number" id="pbox-rate-door" value="25" step="1" oninput="calcPBox()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
      </div>
    </div>
  </div>`;
}

function getPBoxRates() {
  return {
    r1000: parseFloat(document.getElementById("pbox-rate-1000").value) || 25,
    r1600: parseFloat(document.getElementById("pbox-rate-1600").value) || 30,
    r2000: parseFloat(document.getElementById("pbox-rate-2000").value) || 35,
    r2300: parseFloat(document.getElementById("pbox-rate-2300").value) || 40,
    rOver: parseFloat(document.getElementById("pbox-rate-over").value) || 45,
    outdoor: parseFloat(document.getElementById("pbox-rate-outdoor").value) || 1.2,
    sus: parseFloat(document.getElementById("pbox-rate-sus").value) || 3.5,
    door: parseFloat(document.getElementById("pbox-rate-door").value) || 25,
  };
}

function calcPBoxPrices(sum, rates) {
  let rate;
  if (sum <= 1000) rate = rates.r1000;
  else if (sum <= 1600) rate = rates.r1600;
  else if (sum <= 2000) rate = rates.r2000;
  else if (sum <= 2300) rate = rates.r2300;
  else rate = rates.rOver;

  const indoor = Math.ceil((sum * rate) / 1000);
  const outdoor = Math.ceil(indoor * rates.outdoor);
  const sus = Math.ceil(indoor * rates.sus);
  return {
    "屋内": indoor,
    "屋外": outdoor,
    "屋外(SUS)": sus,
    "屋内(扉付)": indoor + rates.door,
    "屋外(扉付)": outdoor + rates.door,
    "屋外(SUS,扉付)": sus + rates.door,
  };
}

function calcPBox() {
  const w = parseInt(document.getElementById("pbox-w").value) || 0;
  const h = parseInt(document.getElementById("pbox-h").value) || 0;
  const d = parseInt(document.getElementById("pbox-d").value) || 0;
  const sum = w + h + d;

  const allIds = [
    "pbox-r-indoor", "pbox-r-outdoor", "pbox-r-sus",
    "pbox-r-indoor-door", "pbox-r-outdoor-door", "pbox-r-sus-door",
  ];

  if (sum <= 0) {
    for (const id of allIds) {
      const el = document.getElementById(id);
      if (el) el.querySelector("span").textContent = "—";
    }
    return;
  }

  const rates = getPBoxRates();
  const prices = calcPBoxPrices(sum, rates);

  const vals = {
    "pbox-r-indoor": prices["屋内"],
    "pbox-r-outdoor": prices["屋外"],
    "pbox-r-sus": prices["屋外(SUS)"],
    "pbox-r-indoor-door": prices["屋内(扉付)"],
    "pbox-r-outdoor-door": prices["屋外(扉付)"],
    "pbox-r-sus-door": prices["屋外(SUS,扉付)"],
  };

  for (const id in vals) {
    const el = document.getElementById(id);
    if (el) el.querySelector("span").textContent = vals[id];
  }
}

function addPBoxToEstimate(type) {
  const w = parseInt(document.getElementById("pbox-w").value) || 0;
  const h = parseInt(document.getElementById("pbox-h").value) || 0;
  const d = parseInt(document.getElementById("pbox-d").value) || 0;
  const sum = w + h + d;
  if (sum <= 0) return;

  const rates = getPBoxRates();
  const prices = calcPBoxPrices(sum, rates);

  const price = prices[type];
  if (price == null) return;

  const spec = "W" + w + "×H" + h + "×D" + d + " " + type;
  const input = prompt("数量を入力してください\nP-BOX " + spec, "1");
  if (input === null) return;
  const qty = parseInt(input, 10);
  if (isNaN(qty) || qty <= 0) return;

  activeUnit().lines.push({
    type: "custom",
    lineId: genId(),
    name: "P-BOX",
    spec: spec,
    qty: qty,
    unitPrice: price,
    lineNote: "",
    customSelectionKey: "pbox:" + type,
  });

  recordCustomSelection("pbox:" + type);
  updateAddedCount();
  updateCubicleAddedCount();
  showToast("追加: P-BOX " + spec + " × " + qty);
}

// ============================================================
// ダクト 寸法入力型計算機
// ============================================================

function renderDuctCalculator() {
  return `<div class="name-group pbox-calc">
    <div class="pbox-title">ダクト 寸法計算</div>
    <div class="pbox-inputs">
      <label>横<input type="number" id="duct-w" min="0" placeholder="mm" oninput="calcDuct()"></label>
      <label>奥行<input type="number" id="duct-h" min="0" placeholder="mm" oninput="calcDuct()"></label>
      <label>高さ<input type="number" id="duct-d" min="0" placeholder="mm" oninput="calcDuct()"></label>
    </div>
    <div class="pbox-results" id="duct-results">
      <div class="pbox-result-cell" data-custom-selection-key="duct:屋内" id="duct-r-indoor" onclick="addDuctToEstimate('屋内')">屋内<br><span>—</span></div>
      <div class="pbox-result-cell" data-custom-selection-key="duct:屋外" id="duct-r-outdoor" onclick="addDuctToEstimate('屋外')">屋外<br><span>—</span></div>
      <div class="pbox-result-cell" data-custom-selection-key="duct:屋外(SUS)" id="duct-r-sus" onclick="addDuctToEstimate('屋外(SUS)')">屋外(SUS)<br><span>—</span></div>
      <div class="pbox-result-cell" data-custom-selection-key="duct:屋内(蓋付)" id="duct-r-indoor-door" onclick="addDuctToEstimate('屋内(蓋付)')">屋内(蓋付)<br><span>—</span></div>
      <div class="pbox-result-cell" data-custom-selection-key="duct:屋外(蓋付)" id="duct-r-outdoor-door" onclick="addDuctToEstimate('屋外(蓋付)')">屋外(蓋付)<br><span>—</span></div>
      <div class="pbox-result-cell" data-custom-selection-key="duct:屋外(SUS,蓋付)" id="duct-r-sus-door" onclick="addDuctToEstimate('屋外(SUS,蓋付)')">屋外(SUS,蓋付)<br><span>—</span></div>
    </div>
    <div class="pbox-rates">
      <div class="pbox-rate-row">
        <label class="pbox-rate-item">≤1000<input type="number" id="duct-rate-1000" value="25" step="1" oninput="calcDuct()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
        <label class="pbox-rate-item">≤1600<input type="number" id="duct-rate-1600" value="30" step="1" oninput="calcDuct()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
        <label class="pbox-rate-item">≤2000<input type="number" id="duct-rate-2000" value="35" step="1" oninput="calcDuct()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
      </div>
      <div class="pbox-rate-row">
        <label class="pbox-rate-item">≤2300<input type="number" id="duct-rate-2300" value="40" step="1" oninput="calcDuct()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
        <label class="pbox-rate-item">&gt;2300<input type="number" id="duct-rate-over" value="45" step="1" oninput="calcDuct()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
      </div>
      <div class="pbox-rate-row">
        <label class="pbox-rate-item">屋外<input type="number" id="duct-rate-outdoor" value="1.2" step="0.1" oninput="calcDuct()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
        <label class="pbox-rate-item">SUS<input type="number" id="duct-rate-sus" value="3.5" step="0.1" oninput="calcDuct()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
        <label class="pbox-rate-item">蓋付<input type="number" id="duct-rate-door" value="25" step="1" oninput="calcDuct()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
      </div>
    </div>
  </div>`;
}

function getDuctRates() {
  return {
    r1000: parseFloat(document.getElementById("duct-rate-1000").value) || 25,
    r1600: parseFloat(document.getElementById("duct-rate-1600").value) || 30,
    r2000: parseFloat(document.getElementById("duct-rate-2000").value) || 35,
    r2300: parseFloat(document.getElementById("duct-rate-2300").value) || 40,
    rOver: parseFloat(document.getElementById("duct-rate-over").value) || 45,
    outdoor: parseFloat(document.getElementById("duct-rate-outdoor").value) || 1.2,
    sus: parseFloat(document.getElementById("duct-rate-sus").value) || 3.5,
    door: parseFloat(document.getElementById("duct-rate-door").value) || 25,
  };
}

function calcDuctPrices(sum, rates) {
  let rate;
  if (sum <= 1000) rate = rates.r1000;
  else if (sum <= 1600) rate = rates.r1600;
  else if (sum <= 2000) rate = rates.r2000;
  else if (sum <= 2300) rate = rates.r2300;
  else rate = rates.rOver;

  const indoor = Math.ceil((sum * rate) / 1000);
  const outdoor = Math.ceil(indoor * rates.outdoor);
  const sus = Math.ceil(indoor * rates.sus);
  return {
    "屋内": indoor,
    "屋外": outdoor,
    "屋外(SUS)": sus,
    "屋内(蓋付)": indoor + rates.door,
    "屋外(蓋付)": outdoor + rates.door,
    "屋外(SUS,蓋付)": sus + rates.door,
  };
}

function calcDuct() {
  const w = parseInt(document.getElementById("duct-w").value) || 0;
  const h = parseInt(document.getElementById("duct-h").value) || 0;
  const d = parseInt(document.getElementById("duct-d").value) || 0;
  const sum = w + h + d;

  const allIds = [
    "duct-r-indoor", "duct-r-outdoor", "duct-r-sus",
    "duct-r-indoor-door", "duct-r-outdoor-door", "duct-r-sus-door",
  ];

  if (sum <= 0) {
    for (const id of allIds) {
      const el = document.getElementById(id);
      if (el) el.querySelector("span").textContent = "—";
    }
    return;
  }

  const rates = getDuctRates();
  const prices = calcDuctPrices(sum, rates);

  const vals = {
    "duct-r-indoor": prices["屋内"],
    "duct-r-outdoor": prices["屋外"],
    "duct-r-sus": prices["屋外(SUS)"],
    "duct-r-indoor-door": prices["屋内(蓋付)"],
    "duct-r-outdoor-door": prices["屋外(蓋付)"],
    "duct-r-sus-door": prices["屋外(SUS,蓋付)"],
  };

  for (const id in vals) {
    const el = document.getElementById(id);
    if (el) el.querySelector("span").textContent = vals[id];
  }
}

function addDuctToEstimate(type) {
  const w = parseInt(document.getElementById("duct-w").value) || 0;
  const h = parseInt(document.getElementById("duct-h").value) || 0;
  const d = parseInt(document.getElementById("duct-d").value) || 0;
  const sum = w + h + d;
  if (sum <= 0) return;

  const rates = getDuctRates();
  const prices = calcDuctPrices(sum, rates);

  const price = prices[type];
  if (price == null) return;

  const spec = "横" + w + "×奥行" + h + "×高さ" + d + " " + type;
  const input = prompt("数量を入力してください\nダクト " + spec, "1");
  if (input === null) return;
  const qty = parseInt(input, 10);
  if (isNaN(qty) || qty <= 0) return;

  activeUnit().lines.push({
    type: "custom",
    lineId: genId(),
    name: "ダクト",
    spec: spec,
    qty: qty,
    unitPrice: price,
    lineNote: "",
    customSelectionKey: "duct:" + type,
  });

  recordCustomSelection("duct:" + type);
  updateAddedCount();
  updateCubicleAddedCount();
  showToast("追加: ダクト " + spec + " × " + qty);
}

// ============================================================
// 架台・ベース 寸法入力型計算機
// ============================================================

function renderFrameCalculator() {
  return `<div class="name-group pbox-calc">
    <div class="pbox-title">架台・ベース 寸法計算</div>
    <div class="pbox-inputs">
      <label>W<input type="number" id="frame-w" min="0" placeholder="mm" oninput="calcFrame()"></label>
      <label>H<input type="number" id="frame-h" min="0" placeholder="mm" oninput="calcFrame()"></label>
      <label>D<input type="number" id="frame-d" min="0" placeholder="mm" oninput="calcFrame()"></label>
    </div>
    <div class="pbox-results pbox-results-2col" id="frame-results">
      <div class="pbox-result-cell" data-custom-selection-key="frame:架台(L枠のみ)" id="frame-r-l" onclick="addFrameToEstimate('架台(L枠のみ)')">架台(L枠のみ)<br><span>—</span></div>
      <div class="pbox-result-cell" data-custom-selection-key="frame:架台(L枠のみ,SUS)" id="frame-r-l-sus" onclick="addFrameToEstimate('架台(L枠のみ,SUS)')">架台(L枠のみ,SUS)<br><span>—</span></div>
      <div class="pbox-result-cell" data-custom-selection-key="frame:架台(L枠+プレート)" id="frame-r-lp" onclick="addFrameToEstimate('架台(L枠+プレート)')">架台(L枠+プレート)<br><span>—</span></div>
      <div class="pbox-result-cell" data-custom-selection-key="frame:架台(L枠+プレート,SUS)" id="frame-r-lp-sus" onclick="addFrameToEstimate('架台(L枠+プレート,SUS)')">架台(L枠+プレート,SUS)<br><span>—</span></div>
      <div class="pbox-result-cell" data-custom-selection-key="frame:ベース(H50)" id="frame-r-b50" onclick="addFrameToEstimate('ベース(H50)')">ベース(H50)<br><span>—</span></div>
      <div class="pbox-result-cell" data-custom-selection-key="frame:ベース(H50,SUS)" id="frame-r-b50-sus" onclick="addFrameToEstimate('ベース(H50,SUS)')">ベース(H50,SUS)<br><span>—</span></div>
      <div class="pbox-result-cell" data-custom-selection-key="frame:ベース(H100)" id="frame-r-b100" onclick="addFrameToEstimate('ベース(H100)')">ベース(H100)<br><span>—</span></div>
      <div class="pbox-result-cell" data-custom-selection-key="frame:ベース(H100,SUS)" id="frame-r-b100-sus" onclick="addFrameToEstimate('ベース(H100,SUS)')">ベース(H100,SUS)<br><span>—</span></div>
    </div>
    <div class="pbox-rates">
      <div class="pbox-rate-row">
        <label class="pbox-rate-item">L枠<input type="number" id="frame-rate-l" value="60" step="1" oninput="calcFrame()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
        <label class="pbox-rate-item">L+P<input type="number" id="frame-rate-lp" value="120" step="1" oninput="calcFrame()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
        <label class="pbox-rate-item">BH50<input type="number" id="frame-rate-b50" value="50" step="1" oninput="calcFrame()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
      </div>
      <div class="pbox-rate-row">
        <label class="pbox-rate-item">BH100<input type="number" id="frame-rate-b100" value="100" step="1" oninput="calcFrame()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
        <label class="pbox-rate-item">SUS<input type="number" id="frame-rate-sus" value="2" step="0.1" oninput="calcFrame()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
      </div>
    </div>
  </div>`;
}

function getFrameRates() {
  return {
    l: parseFloat(document.getElementById("frame-rate-l").value) || 60,
    lp: parseFloat(document.getElementById("frame-rate-lp").value) || 120,
    b50: parseFloat(document.getElementById("frame-rate-b50").value) || 50,
    b100: parseFloat(document.getElementById("frame-rate-b100").value) || 100,
    sus: parseFloat(document.getElementById("frame-rate-sus").value) || 2,
  };
}

function calcFramePrices(sum, rates) {
  const l = Math.ceil((sum * rates.l) / 1000);
  const lp = Math.ceil((sum * rates.lp) / 1000);
  const b50 = Math.ceil((sum * rates.b50) / 1000);
  const b100 = Math.ceil((sum * rates.b100) / 1000);
  return {
    "架台(L枠のみ)": l,
    "架台(L枠+プレート)": lp,
    "ベース(H50)": b50,
    "ベース(H100)": b100,
    "架台(L枠のみ,SUS)": Math.ceil(l * rates.sus),
    "架台(L枠+プレート,SUS)": Math.ceil(lp * rates.sus),
    "ベース(H50,SUS)": Math.ceil(b50 * rates.sus),
    "ベース(H100,SUS)": Math.ceil(b100 * rates.sus),
  };
}

function calcFrame() {
  const w = parseInt(document.getElementById("frame-w").value) || 0;
  const h = parseInt(document.getElementById("frame-h").value) || 0;
  const d = parseInt(document.getElementById("frame-d").value) || 0;
  const sum = w + h + d;

  const allIds = [
    "frame-r-l", "frame-r-lp", "frame-r-b50", "frame-r-b100",
    "frame-r-l-sus", "frame-r-lp-sus", "frame-r-b50-sus", "frame-r-b100-sus",
  ];

  if (sum <= 0) {
    for (const id of allIds) {
      const el = document.getElementById(id);
      if (el) el.querySelector("span").textContent = "—";
    }
    return;
  }

  const rates = getFrameRates();
  const prices = calcFramePrices(sum, rates);

  const vals = {
    "frame-r-l": prices["架台(L枠のみ)"],
    "frame-r-lp": prices["架台(L枠+プレート)"],
    "frame-r-b50": prices["ベース(H50)"],
    "frame-r-b100": prices["ベース(H100)"],
    "frame-r-l-sus": prices["架台(L枠のみ,SUS)"],
    "frame-r-lp-sus": prices["架台(L枠+プレート,SUS)"],
    "frame-r-b50-sus": prices["ベース(H50,SUS)"],
    "frame-r-b100-sus": prices["ベース(H100,SUS)"],
  };

  for (const id in vals) {
    const el = document.getElementById(id);
    if (el) el.querySelector("span").textContent = vals[id];
  }
}

function addFrameToEstimate(type) {
  const w = parseInt(document.getElementById("frame-w").value) || 0;
  const h = parseInt(document.getElementById("frame-h").value) || 0;
  const d = parseInt(document.getElementById("frame-d").value) || 0;
  const sum = w + h + d;
  if (sum <= 0) return;

  const rates = getFrameRates();
  const prices = calcFramePrices(sum, rates);

  const price = prices[type];
  if (price == null) return;

  const spec = "W" + w + "×H" + h + "×D" + d;
  const input = prompt("数量を入力してください\n" + type + " " + spec, "1");
  if (input === null) return;
  const qty = parseInt(input, 10);
  if (isNaN(qty) || qty <= 0) return;

  activeUnit().lines.push({
    type: "custom",
    lineId: genId(),
    name: type,
    spec: spec,
    qty: qty,
    unitPrice: price,
    lineNote: "",
    customSelectionKey: "frame:" + type,
  });

  recordCustomSelection("frame:" + type);
  updateAddedCount();
  updateCubicleAddedCount();
  showToast("追加: " + type + " " + spec + " × " + qty);
}

// ============================================================
// 防油トレー 寸法入力型計算機
// ============================================================

function renderTrayCalculator() {
  return `<div class="name-group pbox-calc">
    <div class="pbox-title">防油トレー 寸法計算</div>
    <div class="pbox-inputs">
      <label>W<input type="number" id="tray-w" min="0" placeholder="mm" oninput="calcTray()"></label>
      <label>H<input type="number" id="tray-h" min="0" placeholder="mm" oninput="calcTray()"></label>
      <label>D<input type="number" id="tray-d" min="0" placeholder="mm" oninput="calcTray()"></label>
    </div>
    <div class="pbox-results pbox-results-1col" id="tray-results">
      <div class="pbox-result-cell" data-custom-selection-key="tray:防油トレー" id="tray-r-price" onclick="addTrayToEstimate()">防油トレー<br><span>—</span></div>
    </div>
    <div class="pbox-rates">
      <div class="pbox-rate-row">
        <label class="pbox-rate-item">≤1000<input type="number" id="tray-rate-1000" value="25" step="1" oninput="calcTray()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
        <label class="pbox-rate-item">≤1600<input type="number" id="tray-rate-1600" value="30" step="1" oninput="calcTray()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
        <label class="pbox-rate-item">≤2000<input type="number" id="tray-rate-2000" value="35" step="1" oninput="calcTray()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
      </div>
      <div class="pbox-rate-row">
        <label class="pbox-rate-item">≤2300<input type="number" id="tray-rate-2300" value="40" step="1" oninput="calcTray()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
        <label class="pbox-rate-item">&gt;2300<input type="number" id="tray-rate-over" value="45" step="1" oninput="calcTray()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
      </div>
      <div class="pbox-rate-row">
        <label class="pbox-rate-item">加算<input type="number" id="tray-rate-add" value="25" step="1" oninput="calcTray()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
        <label class="pbox-rate-item">倍率<input type="number" id="tray-rate-mul" value="1.2" step="0.1" oninput="calcTray()" onclick="event.stopPropagation()" onfocus="this.select()"></label>
      </div>
    </div>
  </div>`;
}

function getTrayRates() {
  return {
    r1000: parseFloat(document.getElementById("tray-rate-1000").value) || 25,
    r1600: parseFloat(document.getElementById("tray-rate-1600").value) || 30,
    r2000: parseFloat(document.getElementById("tray-rate-2000").value) || 35,
    r2300: parseFloat(document.getElementById("tray-rate-2300").value) || 40,
    rOver: parseFloat(document.getElementById("tray-rate-over").value) || 45,
    add: parseFloat(document.getElementById("tray-rate-add").value) || 25,
    mul: parseFloat(document.getElementById("tray-rate-mul").value) || 1.2,
  };
}

function calcTrayPrice(sum, rates) {
  let rate;
  if (sum <= 1000) rate = rates.r1000;
  else if (sum <= 1600) rate = rates.r1600;
  else if (sum <= 2000) rate = rates.r2000;
  else if (sum <= 2300) rate = rates.r2300;
  else rate = rates.rOver;

  const base = Math.ceil((sum * rate) / 1000);
  return Math.ceil((base + rates.add) * rates.mul);
}

function calcTray() {
  const w = parseInt(document.getElementById("tray-w").value) || 0;
  const h = parseInt(document.getElementById("tray-h").value) || 0;
  const d = parseInt(document.getElementById("tray-d").value) || 0;
  const sum = w + h + d;

  const el = document.getElementById("tray-r-price");
  if (sum <= 0) {
    if (el) el.querySelector("span").textContent = "—";
    return;
  }

  const rates = getTrayRates();
  const price = calcTrayPrice(sum, rates);
  if (el) el.querySelector("span").textContent = price;
}

function addTrayToEstimate() {
  const w = parseInt(document.getElementById("tray-w").value) || 0;
  const h = parseInt(document.getElementById("tray-h").value) || 0;
  const d = parseInt(document.getElementById("tray-d").value) || 0;
  const sum = w + h + d;
  if (sum <= 0) return;

  const rates = getTrayRates();
  const price = calcTrayPrice(sum, rates);

  const spec = "W" + w + "×H" + h + "×D" + d;
  const input = prompt("数量を入力してください\n防油トレー " + spec, "1");
  if (input === null) return;
  const qty = parseInt(input, 10);
  if (isNaN(qty) || qty <= 0) return;

  activeUnit().lines.push({
    type: "custom",
    lineId: genId(),
    name: "防油トレー",
    spec: spec,
    qty: qty,
    unitPrice: price,
    lineNote: "",
    customSelectionKey: "tray:防油トレー",
  });

  recordCustomSelection("tray:防油トレー");
  updateAddedCount();
  updateCubicleAddedCount();
  showToast("追加: 防油トレー " + spec + " × " + qty);
}

// ============================================================
// オプション表
// ============================================================

function renderOptionTable() {
  return `<div class="name-group pbox-calc pbox-calc-options">
    <div class="pbox-title">オプション</div>
    <div class="option-combined-grid">
      <table class="mg-table option-table">
        <thead><tr><th>品名</th><th>単価</th></tr></thead>
        <tbody>
          <tr class="mg-row" data-custom-selection-key="option:片扉" onclick="addOptionToEstimate(event, '片扉')">
            <td class="mg-spec">片扉</td>
            <td class="mg-price"><input type="number" id="opt-price-single" min="0" step="0.1" value="25"
                 onclick="event.stopPropagation()" onfocus="this.select()"></td>
          </tr>
          <tr class="mg-row" data-custom-selection-key="option:両扉" onclick="addOptionToEstimate(event, '両扉')">
            <td class="mg-spec">両扉</td>
            <td class="mg-price"><input type="number" id="opt-price-double" min="0" step="0.1" value="41"
                 onclick="event.stopPropagation()" onfocus="this.select()"></td>
          </tr>
          <tr class="mg-row" data-custom-selection-key="option:窓" onclick="addOptionToEstimate(event, '窓')">
            <td class="mg-spec">窓</td>
            <td class="mg-price"><input type="number" id="opt-price-window" min="0" step="0.1" value="25"
                 onclick="event.stopPropagation()" onfocus="this.select()"></td>
          </tr>
          <tr class="mg-row" data-custom-selection-key="option:カップリング" onclick="addOptionToEstimate(event, 'カップリング')">
            <td class="mg-spec">カップリング</td>
            <td class="mg-price"><input type="number" id="opt-price-coupling" min="0" step="0.1" value="20"
                 onclick="event.stopPropagation()" onfocus="this.select()"></td>
          </tr>
        </tbody>
      </table>
      <table class="mg-table option-table">
        <thead><tr><th>品名</th><th>単価</th></tr></thead>
        <tbody>
          <tr class="mg-row" data-custom-selection-key="option2:ポール取付" onclick="addOption2ToEstimate(event, 'ポール取付')">
            <td class="mg-spec">ポール取付</td>
            <td class="mg-price"><input type="number" id="opt2-price-pole" min="0" step="0.1" value="100"
                 onclick="event.stopPropagation()" onfocus="this.select()"></td>
          </tr>
          <tr class="mg-row" data-custom-selection-key="option2:コン柱取付" onclick="addOption2ToEstimate(event, 'コン柱取付')">
            <td class="mg-spec">コン柱取付</td>
            <td class="mg-price"><input type="number" id="opt2-price-conchu" min="0" step="0.1" value="100"
                 onclick="event.stopPropagation()" onfocus="this.select()"></td>
          </tr>
          <tr class="mg-row" data-custom-selection-key="option2:スタンド" onclick="addOption2ToEstimate(event, 'スタンド')">
            <td class="mg-spec">スタンド</td>
            <td class="mg-price"><input type="number" id="opt2-price-stand" min="0" step="0.1" value="150"
                 onclick="event.stopPropagation()" onfocus="this.select()"></td>
          </tr>
          <tr class="mg-row" data-custom-selection-key="option2:ルーバー" onclick="addOption2ToEstimate(event, 'ルーバー')">
            <td class="mg-spec">ルーバー</td>
            <td class="mg-price"><input type="number" id="opt2-price-louver" min="0" step="0.1" value="30"
                 onclick="event.stopPropagation()" onfocus="this.select()"></td>
          </tr>
        </tbody>
      </table>
    </div>
  </div>`;
}

function addOptionToEstimate(event, type) {
  if (event.target.tagName === "INPUT") return;
  const idMap = {
    "片扉": "opt-price-single",
    "両扉": "opt-price-double",
    "窓": "opt-price-window",
    "カップリング": "opt-price-coupling",
  };
  const inputId = idMap[type];
  if (!inputId) return;
  const price = parseFloat(document.getElementById(inputId).value) || 0;
  if (price <= 0) return;

  const input = prompt("数量を入力してください\n" + type + " (単価: " + price + ")", "1");
  if (input === null) return;
  const qty = parseInt(input, 10);
  if (isNaN(qty) || qty <= 0) return;

  activeUnit().lines.push({
    type: "custom",
    lineId: genId(),
    name: type,
    spec: "",
    qty: qty,
    unitPrice: price,
    lineNote: "",
    customSelectionKey: "option:" + type,
  });

  recordCustomSelection("option:" + type);
  updateAddedCount();
  updateCubicleAddedCount();
  showToast("追加: " + type + " × " + qty);
}

// ============================================================
// 取付オプション（統合オプション表の右側）
// ============================================================

function addOption2ToEstimate(event, type) {
  if (event.target.tagName === "INPUT") return;
  const idMap = {
    "ポール取付": "opt2-price-pole",
    "コン柱取付": "opt2-price-conchu",
    "スタンド": "opt2-price-stand",
    "ルーバー": "opt2-price-louver",
  };
  const inputId = idMap[type];
  if (!inputId) return;
  const price = parseFloat(document.getElementById(inputId).value) || 0;
  if (price <= 0) return;

  const input = prompt("数量を入力してください\n" + type + " (単価: " + price + ")", "1");
  if (input === null) return;
  const qty = parseInt(input, 10);
  if (isNaN(qty) || qty <= 0) return;

  activeUnit().lines.push({
    type: "custom",
    lineId: genId(),
    name: type,
    spec: "",
    qty: qty,
    unitPrice: price,
    lineNote: "",
    customSelectionKey: "option2:" + type,
  });

  recordCustomSelection("option2:" + type);
  updateAddedCount();
  updateCubicleAddedCount();
  showToast("追加: " + type + " × " + qty);
}

// ============================================================
// よく出る品目
// ============================================================

function renderQuickItemsTable() {
  return `<div class="name-group pbox-calc">
    <div class="pbox-title">よく出る品目</div>
    <table class="mg-table option-table">
      <thead><tr><th>品名</th><th>単価</th></tr></thead>
      <tbody>
        <tr class="mg-row" data-custom-selection-key="quick:上部ダクト" onclick="addQuickItemToEstimate(event, '上部ダクト')">
          <td class="mg-spec">上部ダクト</td>
          <td class="mg-price"><input type="number" id="quick-price-duct-top" min="0" step="0.1" value="88"
               onclick="event.stopPropagation()" onfocus="this.select()"></td>
        </tr>
        <tr class="mg-row" data-custom-selection-key="quick:下部ダクト" onclick="addQuickItemToEstimate(event, '下部ダクト')">
          <td class="mg-spec">下部ダクト</td>
          <td class="mg-price"><input type="number" id="quick-price-duct-btm" min="0" step="0.1" value="88"
               onclick="event.stopPropagation()" onfocus="this.select()"></td>
        </tr>
        <tr class="mg-row" data-custom-selection-key="quick:自立" onclick="addQuickItemToEstimate(event, '自立')">
          <td class="mg-spec">自立</td>
          <td class="mg-price"><input type="number" id="quick-price-standalone" min="0" step="0.1" value="225"
               onclick="event.stopPropagation()" onfocus="this.select()"></td>
        </tr>
      </tbody>
    </table>
  </div>`;
}

function addQuickItemToEstimate(event, type) {
  if (event.target.tagName === "INPUT") return;
  const idMap = {
    "上部ダクト": "quick-price-duct-top",
    "下部ダクト": "quick-price-duct-btm",
    "自立": "quick-price-standalone",
  };
  const inputId = idMap[type];
  if (!inputId) return;
  const price = parseFloat(document.getElementById(inputId).value) || 0;
  if (price <= 0) return;

  const input = prompt("数量を入力してください\n" + type + " (単価: " + price + ")", "1");
  if (input === null) return;
  const qty = parseInt(input, 10);
  if (isNaN(qty) || qty <= 0) return;

  activeUnit().lines.push({
    type: "custom",
    lineId: genId(),
    name: type,
    spec: "",
    qty: qty,
    unitPrice: price,
    lineNote: "",
    customSelectionKey: "quick:" + type,
  });

  recordCustomSelection("quick:" + type);
  updateAddedCount();
  updateCubicleAddedCount();
  showToast("追加: " + type + " × " + qty);
}

// ============================================================
// SUS差額
// ============================================================

function renderSusDiffTable() {
  return `<div class="name-group pbox-calc">
    <div class="pbox-title">SUS差額</div>
    <table class="mg-table option-table">
      <thead><tr><th>品名</th><th>単価</th></tr></thead>
      <tbody>
        <tr class="mg-row" data-custom-selection-key="sus-diff:400×300×120程度" onclick="addSusDiffToEstimate(event, '400×300×120程度')">
          <td class="mg-spec">400×300×120程度</td>
          <td class="mg-price"><input type="number" id="sus-diff-small" min="0" step="0.1" value="65"
               onclick="event.stopPropagation()" onfocus="this.select()"></td>
        </tr>
        <tr class="mg-row" data-custom-selection-key="sus-diff:600×400×120程度" onclick="addSusDiffToEstimate(event, '600×400×120程度')">
          <td class="mg-spec">600×400×120程度</td>
          <td class="mg-price"><input type="number" id="sus-diff-large" min="0" step="0.1" value="105"
               onclick="event.stopPropagation()" onfocus="this.select()"></td>
        </tr>
      </tbody>
    </table>
  </div>`;
}

function addSusDiffToEstimate(event, type) {
  if (event.target.tagName === "INPUT") return;
  const idMap = { "400×300×120程度": "sus-diff-small", "600×400×120程度": "sus-diff-large" };
  const price = parseFloat(document.getElementById(idMap[type]).value) || 0;
  if (price <= 0) return;

  const input = prompt("数量を入力してください\nSUS差額 " + type + " (単価: " + price + ")", "1");
  if (input === null) return;
  const qty = parseInt(input, 10);
  if (isNaN(qty) || qty <= 0) return;

  activeUnit().lines.push({
    type: "custom",
    lineId: genId(),
    name: "SUS差額",
    spec: type,
    qty: qty,
    unitPrice: price,
    lineNote: "",
    customSelectionKey: "sus-diff:" + type,
  });

  recordCustomSelection("sus-diff:" + type);
  updateAddedCount();
  updateCubicleAddedCount();
  showToast("追加: SUS差額 " + type + " × " + qty);
}

// ============================================================
// 管理表（キュービクル）レンダリング
// ============================================================

function renderCubicleTable() {
  const container = document.getElementById("cubicle-content");

  // CUBICLE_CATEGORIESの定義順でグループ化
  const catMap = {};
  for (const item of cubicleItems) {
    if (!catMap[item.category]) catMap[item.category] = [];
    catMap[item.category].push(item);
  }
  const catGroups = [];
  for (const cat of CUBICLE_CATEGORIES) {
    if (catMap[cat.id] && catMap[cat.id].length > 0) {
      catGroups.push({ id: cat.id, label: cat.name, items: catMap[cat.id] });
    } else if (cat.id === "K11") {
      catGroups.push({ id: cat.id, label: cat.name, items: [] });
    }
  }

  const COLLAPSED_CATS_CUBICLE = new Set(["K2", "K5", "K6", "K9", "K10", "K11"]);
  let html = "";
  for (const cg of catGroups) {
    const collapsed = COLLAPSED_CATS_CUBICLE.has(cg.id) ? " collapsed" : "";
    html += `<div class="cat-block${collapsed}" id="cubicle-cat-${escAttr(cg.id)}">`;
    html += `<div class="cat-heading cat-heading-cubicle" onclick="toggleCat(this)"><span class="cat-toggle">▼</span> ${esc(cg.id)}. ${esc(cg.label)}</div>`;

    // カテゴリ内を品名でさらにグループ化
    const nameGroups = [];
    let lastName = null;
    for (const item of cg.items) {
      if (item.name !== lastName) {
        lastName = item.name;
        nameGroups.push({ name: item.name, items: [] });
      }
      nameGroups[nameGroups.length - 1].items.push(item);
    }

    html += `<div class="cat-tables">`;
    // K11カスタム: カスタム入力テーブルを表示
    if (cg.id === "K11") {
      html += renderCubicleCustomInputTable();
      html += `</div></div>`;
      continue;
    }
    // 横並びペア定義: left → { right: [...], leftWith: [...] }
    // leftWith の品名は left と同じ左カラムに縦積みされる
    const CUBICLE_HPAIRS = {
      "受電パターン": { right: ["LBSパターン", "VCT"] },
      "1φTR(単相)": { right: ["エネセーバ回路"], leftWith: ["3φTR(三相)", "TR440V(三相)"] },
      "受電盤・饋電盤(パネル付)": { right: ["低圧配電盤(パネルなし)", "パネル"], splitRight: true },
      "高圧スコットTR": { right: ["低圧スコットTR"] },
    };
    const SINGLE_ZONE_EXCLUDE = new Set(["LBSパターン", "VCT", "エネセーバ回路", "低圧配電盤(パネルなし)", "パネル", "低圧スコットTR"]);
    const SINGLE_ZONE_INCLUDE = new Set(["メーター", "Wh(電力量計)", "銅帯母線用", "VCB(真空遮断器)", "低圧MC-DT(220V)"]);
    // 単品2ゾーン: カテゴリ → 単品2が始まる最初のnameGroup名
    const SINGLE_ZONE2_START = { "K1": "LBS(7.2kV)", "K4": "低圧MC-DT(220V)" };
    const hpairRight = new Set();
    const hpairLeftWith = new Set();
    for (const pair of Object.values(CUBICLE_HPAIRS)) {
      const rights = Array.isArray(pair) ? pair : (pair.right || []);
      rights.forEach(r => hpairRight.add(r));
      if (pair.leftWith) pair.leftWith.forEach(l => hpairLeftWith.add(l));
    }
    // footerGroupとして使われている名前を収集（単品ゾーンから除外）
    const cubFooterNames = new Set();
    for (const key in CUBICLE_MATRIX_GROUPS) {
      const md = CUBICLE_MATRIX_GROUPS[key];
      if (md.footerGroup) cubFooterNames.add(md.footerGroup);
      if (md.footerGroups) md.footerGroups.forEach(fg => cubFooterNames.add(fg.group));
    }
    // マトリクスと単品を分離して、単品は「単品」ゾーンにまとめる
    let inSingleZone = false;
    let singleBlockNum = 0;
    let singleZone2Started = false;
    const zone2Start = SINGLE_ZONE2_START[cg.id];
    for (const ng of nameGroups) {
      // 横並びペアの右側・左グループ・footerGroupは描画済みなのでスキップ
      if (hpairRight.has(ng.name) || hpairLeftWith.has(ng.name) || cubFooterNames.has(ng.name)) continue;
      const isMatrix = (!!CUBICLE_MATRIX_GROUPS[ng.name] || SINGLE_ZONE_EXCLUDE.has(ng.name)) && !SINGLE_ZONE_INCLUDE.has(ng.name);
      if (!isMatrix && !inSingleZone) {
        html += `<div class="cubicle-single-zone">`;
        html += `<div class="cubicle-single-zone-heading">単品</div>`;
        html += `<div class="cubicle-single-zone-inner">`;
        inSingleZone = true;
      } else if (isMatrix && inSingleZone) {
        html += `</div></div>`;
        inSingleZone = false;
      }
      // 単品2ゾーン切り替え
      if (inSingleZone && zone2Start && ng.name === zone2Start && !singleZone2Started) {
        html += `</div></div>`;
        html += `<div class="cubicle-single-zone">`;
        html += `<div class="cubicle-single-zone-heading">単品2</div>`;
        html += `<div class="cubicle-single-zone-inner">`;
        singleZone2Started = true;
        singleBlockNum = 0;
      }
      // 横並びペアの左側の場合、右側を探して横並びレンダリング
      const pairDef = CUBICLE_HPAIRS[ng.name];
      if (pairDef) {
        const rights = Array.isArray(pairDef) ? pairDef : (pairDef.right || []);
        const leftWith = Array.isArray(pairDef) ? [] : (pairDef.leftWith || []);
        html += `<div class="cubicle-hpair">`;
        html += `<div class="cubicle-hpair-col">`;
        html += renderNameGroup(ng, CUBICLE_MATRIX_GROUPS);
        for (const ln of leftWith) {
          const leftNg = nameGroups.find(n => n.name === ln);
          if (leftNg) html += renderNameGroup(leftNg, CUBICLE_MATRIX_GROUPS);
        }
        html += `</div>`;
        if (pairDef.splitRight) {
          for (const rn of rights) {
            const rightNg = nameGroups.find(n => n.name === rn);
            if (rightNg) {
              html += `<div class="cubicle-hpair-col">`;
              html += renderNameGroup(rightNg, CUBICLE_MATRIX_GROUPS);
              html += `</div>`;
            }
          }
        } else if (rights.length > 0) {
          html += `<div class="cubicle-hpair-col">`;
          for (const rn of rights) {
            const rightNg = nameGroups.find(n => n.name === rn);
            if (rightNg) html += renderNameGroup(rightNg, CUBICLE_MATRIX_GROUPS);
          }
          html += `</div>`;
        }
        html += `</div>`;
      } else if (inSingleZone) {
        singleBlockNum++;
        const isTrSpace = ng.name.startsWith("TRスペース");
        html += isTrSpace ? renderTrSpaceGroup(ng, singleBlockNum) : renderNameGroup(ng, CUBICLE_MATRIX_GROUPS, singleBlockNum);
      } else {
        html += renderNameGroup(ng, CUBICLE_MATRIX_GROUPS);
      }
    }
    if (inSingleZone) html += `</div></div>`;
    html += `</div></div>`;
  }
  container.innerHTML = html;
  refreshCatalogSelectionStyles();
  renderCatalogToc("cubicle-toc", catGroups, "cubicle");
  updateCubicleAddedCount();
  setupCrosshair();
}

// ============================================================
// クロスヘア（十字カーソル）ホバー
// ============================================================
function setupCrosshair() {
  const container = document.getElementById("cubicle-content");
  if (!container) return;
  let lastCell = null;

  container.addEventListener("mouseover", function(e) {
    const td = e.target.closest("td");
    if (!td || td === lastCell) return;
    lastCell = td;
    // 前回のハイライトをクリア
    container.querySelectorAll(".crosshair-row").forEach(el => el.classList.remove("crosshair-row"));
    container.querySelectorAll(".crosshair-col").forEach(el => el.classList.remove("crosshair-col"));
    const tr = td.parentElement;
    if (!tr || tr.parentElement.tagName !== "TBODY") return;
    const table = td.closest("table.mg-matrix");
    if (!table) return;
    const colIdx = td.cellIndex;
    tr.classList.add("crosshair-row");
    const hoveredHasSpan = tr.cells[0] && tr.cells[0].rowSpan > 1;
    table.querySelectorAll("tbody tr").forEach(row => {
      const targetHasSpan = row.cells[0] && row.cells[0].rowSpan > 1;
      let idx = colIdx;
      if (hoveredHasSpan && !targetHasSpan) idx = colIdx - 1;
      if (!hoveredHasSpan && targetHasSpan) idx = colIdx + 1;
      const cell = row.cells[idx];
      if (cell) cell.classList.add("crosshair-col");
    });
  });

  container.addEventListener("mouseleave", function() {
    lastCell = null;
    container.querySelectorAll(".crosshair-row").forEach(el => el.classList.remove("crosshair-row"));
    container.querySelectorAll(".crosshair-col").forEach(el => el.classList.remove("crosshair-col"));
  });
}

// ============================================================
// K11. キュービクル カスタム入力テーブル
// ============================================================
function renderCubicleCustomInputTable() {
  let h = `<div class="name-group-wide custom-input-table">`;
  h += `<table class="mg-table"><thead><tr>`;
  h += `<th>品名</th><th>仕様</th><th>単価</th>`;
  h += `</tr></thead><tbody>`;
  for (let i = 1; i <= 5; i++) {
    h += `<tr data-custom-selection-key="cubicle-custom:${i}" onclick="addCubicleCustomToEstimate(${i})" style="cursor:pointer">`;
    h += `<td><input type="text" id="cub-custom-name-${i}" placeholder="品名"></td>`;
    h += `<td><input type="text" id="cub-custom-spec-${i}" placeholder="仕様"></td>`;
    h += `<td><input type="number" id="cub-custom-price-${i}" value="0"></td>`;
    h += `</tr>`;
  }
  h += `</tbody></table></div>`;
  return h;
}

function addCubicleCustomToEstimate(row) {
  if (event && (event.target.tagName === "INPUT")) return;
  const name = document.getElementById("cub-custom-name-" + row).value.trim();
  const spec = document.getElementById("cub-custom-spec-" + row).value.trim();
  const price = parseFloat(document.getElementById("cub-custom-price-" + row).value) || 0;
  if (!name) { showToast("品名を入力してください"); return; }
  const input = prompt("数量を入力してください\n" + name + (spec ? " " + spec : ""), "1");
  if (input === null) return;
  const qty = parseInt(input, 10);
  if (isNaN(qty) || qty <= 0) return;
  activeUnit().lines.push({
    type: "custom",
    lineId: genId(),
    name: name,
    spec: spec,
    qty: qty,
    unitPrice: price,
    lineNote: "",
    customSelectionKey: "cubicle-custom:" + row,
  });
  recordCustomSelection("cubicle-custom:" + row);
  updateAddedCount();
  updateCubicleAddedCount();
  const tr = document.querySelector(`#cub-custom-name-${row}`).closest("tr");
  if (tr) { tr.classList.add("mg-flash"); setTimeout(() => tr.classList.remove("mg-flash"), 400); }
  showToast("追加: " + name + (spec ? " " + spec : "") + " × " + qty);
}

// ============================================================
// I. カスタム入力テーブル
// ============================================================
function renderCustomInputTable() {
  let h = `<div class="name-group-wide custom-input-table">`;
  h += `<table class="mg-table"><thead><tr>`;
  h += `<th>品名</th><th>仕様</th><th>単価</th>`;
  h += `</tr></thead><tbody>`;
  for (let i = 1; i <= 5; i++) {
    h += `<tr data-custom-selection-key="master-custom:${i}" onclick="addCustomToEstimate(${i})" style="cursor:pointer">`;
    h += `<td><input type="text" id="custom-name-${i}" placeholder="品名"></td>`;
    h += `<td><input type="text" id="custom-spec-${i}" placeholder="仕様"></td>`;
    h += `<td><input type="number" id="custom-price-${i}" value="0"></td>`;
    h += `</tr>`;
  }
  h += `</tbody></table></div>`;
  return h;
}

function addCustomToEstimate(row) {
  if (event && (event.target.tagName === "INPUT")) return;
  const name = document.getElementById("custom-name-" + row).value.trim();
  const spec = document.getElementById("custom-spec-" + row).value.trim();
  const price = parseFloat(document.getElementById("custom-price-" + row).value) || 0;
  if (!name) { showToast("品名を入力してください"); return; }
  const input = prompt("数量を入力してください\n" + name + (spec ? " " + spec : ""), "1");
  if (input === null) return;
  const qty = parseInt(input, 10);
  if (isNaN(qty) || qty <= 0) return;
  activeUnit().lines.push({
    type: "custom",
    lineId: genId(),
    name: name,
    spec: spec,
    qty: qty,
    unitPrice: price,
    lineNote: "",
    customSelectionKey: "master-custom:" + row,
  });
  recordCustomSelection("master-custom:" + row);
  updateAddedCount();
  updateCubicleAddedCount();
  const tr = document.querySelector(`#custom-name-${row}`).closest("tr");
  if (tr) { tr.classList.add("mg-flash"); setTimeout(() => tr.classList.remove("mg-flash"), 400); }
  showToast("追加: " + name + (spec ? " " + spec : "") + " × " + qty);
}

// ============================================================
// カテゴリ内 縦積みペア定義（flex内で縦に並べるグループ）
// ============================================================
const VERTICAL_STACKS = {
  "C": [],
};

// カテゴリ内 強制横並びペア定義（overflow:hiddenで幅を制限して横に並べる）
const HORIZONTAL_PAIRS = {
  "C": [],
};

// ============================================================
// カテゴリ内サブグループ定義
// ============================================================
const CAT_SUBGROUPS = {
};

// ============================================================
// マトリクス表示の定義: 横軸(cols) × 縦軸(rows) のグリッド表（盤用）
// ============================================================
const MATRIX_GROUPS = {
  "TB (端子台)": {
    rows: ["50AF(14sq)", "100AF(38sq)", "225AF(100sq)", "400AF(200sq)", "600AF(325sq)", "800AF", "1000AF"],
    cols: ["2P", "3P", "4P"],
    highlightCols: ["3P"],
    accent: true,
  },
  "主幹MCCB": {
    rows: ["50AF", "60AF", "100AF", "125AF", "225AF", "250AF", "400AF", "600AF", "800AF", "1000AF", "1200AF"],
    cols: ["2P", "3P", "4P", "AL/AX", "SHT"],
    highlightCols: ["3P"],
    accent: true,
  },
  "主幹ELCB": {
    rows: ["50AF", "60AF", "100AF", "125AF", "225AF", "250AF", "400AF", "600AF", "800AF", "1000AF", "1200AF"],
    cols: ["2P", "3P", "4P", "AL/AX", "SHT"],
    highlightCols: ["3P"],
    accent: true,
  },
  "分岐TB": {
    rows: ["50AF", "100AF", "225AF", "400AF", "600AF", "800AF", "1000AF"],
    cols: ["2P", "3P", "4P"],
  },
  "分岐MCCB": {
    rows: ["50AF", "60AF", "100AF", "125AF", "225AF", "250AF", "400AF", "600AF", "800AF", "1000AF", "1200AF"],
    cols: ["2P", "3P", "4P", "スペース", "AL/AX", "SHT"],
    highlightCols: ["3P"],
    accent: true,
  },
  "分岐ELCB": {
    rows: ["50AF", "60AF", "100AF", "125AF", "225AF", "250AF", "400AF", "600AF", "800AF", "1000AF", "1200AF"],
    cols: ["2P", "3P", "4P", "スペース", "AL/AX", "SHT"],
    highlightCols: ["3P"],
    accent: true,
  },
  "MCなど(単品)": {
    rows: ["0.2kW", "0.4kW", "0.75kW", "1.5kW", "2.2kW", "3.7kW", "5.5kW", "7.5kW", "11kW", "15kW", "18.5kW", "22kW", "30kW", "37kW", "45kW", "55kW", "75kW", "90kW", "110kW", "132kW"],
    hideRowLabels: true,
    textCols: { "MCAF": "A", "MC200V": "kW", "MC400V": "kW" },
    colGroups: [
      { label: "MC", cols: ["AF", "200V", "400V"] },
      { label: "", cols: ["88"] },
      { label: "", cols: ["88(正逆)"] },
      { label: "Y-△", cols: ["2C", "3C", "M+2C", "CLOS"] },
      { label: "SC", cols: ["220V", "440V"] },
    ],
  },
  "MC-DT": {
    rows: ["30A", "50A", "75A", "100A", "150A", "200A", "300A", "400A", "600A", "800A", "1000A", "1200A", "1600A"],
    cols: ["2P", "3P"],
    highlightCols: ["3P"],
    footerGroup: "操作回路",
    footerLabel: "オプション",
    footerBelow: true,
  },
  "MC": {
    rows: ["20A", "25A", "35A", "50A", "65A", "80A", "100A", "125A", "150A", "180A", "220A", "300A", "400A"],
    cols: ["常時励磁", "ラッチ式"],
    highlightCols: ["常時励磁"],
    accent: true,
  },
  "210V回路セット": {
    rows: ["0.2kW", "0.7kW", "1.5kW", "2.2kW", "3.7kW", "5.5kW", "7.5kW", "11kW", "15kW", "19kW", "22kW", "30kW", "37kW", "45kW", "55kW", "75kW"],
    hideRowLabels: true,
    title: "210V回路セット (MCCB,AM,CT,MC,COSorPBS,RL,GL,(SC))",
    footerGroup: "回路セットオプション",
    accent: true,
    highlightCols: ["直入", "直入(SC付)", "M+2C", "M+2C(SC付)"],
    textCols: { "AF": "AF", "kW": "kW" },
    colGroups: [
      { label: "", cols: ["AF"] },
      { label: "", cols: ["kW"] },
      { label: "", cols: ["直入"] },
      { label: "", cols: ["直入(SC付)"] },
      { label: "", cols: ["正逆"] },
      { label: "", cols: ["正逆(SC付)"] },
      { label: "Y-△", cols: ["2C", "2C(SC付)", "3C", "3C(SC付)", "M+2C", "M+2C(SC付)", "CLOS", "CLOS(SC付)"] },
    ],
  },
  "440V回路セット": {
    rows: ["3.7kW", "5.5kW", "7.5kW", "11kW", "15kW", "19kW", "22kW", "30kW", "37kW", "45kW", "55kW", "75kW", "90kW", "110kW", "150kW"],
    hideRowLabels: true,
    title: "440V回路セット (MCCB,AM,CT,MC,COSorPBS,RL,GL,(SC))",
    footerGroup: "回路セットオプション",
    textCols: { "AF": "AF", "kW": "kW" },
    colGroups: [
      { label: "", cols: ["AF"] },
      { label: "", cols: ["kW"] },
      { label: "", cols: ["直入"] },
      { label: "", cols: ["直入(SC付)"] },
      { label: "", cols: ["正逆"] },
      { label: "", cols: ["正逆(SC付)"] },
      { label: "Y-△", cols: ["2C", "2C(SC付)", "3C", "3C(SC付)", "M+2C", "M+2C(SC付)", "CLOS", "CLOS(SC付)"] },
    ],
  },
  "WHM 電子式": {
    rows: ["1φ2W", "1φ3W 3φ3W"],
    colGroups: [
      { label: "未検定", cols: ["30A", "120A", "250A", "/5A"] },
      { label: "検定付", cols: ["30A", "120A", "250A", "/5A"] },
    ],
  },
  "WHM アナログ": {
    rows: ["1φ2W", "1φ3W 3φ3W", "3φ4W", "1φ2W 発信装置付", "1φ3W 3φ3W 発信装置付", "3φ4W 発信装置付"],
    colGroups: [
      { label: "未検定", cols: ["30A", "120A", "/5A"] },
      { label: "検定付", cols: ["30A", "120A", "/5A"] },
    ],
  },
  "接地端子盤(100sq,200A)": {
    rows: ["E1", "E1,E2,E3", "E1,E2,E3,予備*2"],
    cols: ["屋内型", "屋外型", "屋外型,SUS"],
  },
  "端子スペース": {
    rows: ["10P", "20P", "30P", "40P", "60P", "80P", "100P", "150P", "200P", "250P", "300P", "400P", "600P", "800P", "1000P"],
    cols: ["屋内型", "屋外型", "屋外型,SUS製"],
    showNote: true,
  },
  "電話保安器スペース": {
    rows: ["5P(1個用)", "10P(2個用)", "20P(4個用)", "30P(6個用)", "40P(8個用)", "50P(10個用)", "60P(12個用)", "70P(14個用)", "80P(16個用)"],
    cols: ["屋内型", "屋外型", "屋外型,SUS製"],
    showNote: true,
  },
  "端子スペース(電話保安器スペース付)": {
    rows: ["20P", "30P", "40P", "60P", "80P", "100P", "150P", "200P", "300P", "400P", "500P"],
    cols: ["屋内型", "屋外型", "屋外型,SUS製"],
    showNote: true,
  },
  "TV・情報スペース": {
    rows: ["1台", "2台", "4台", "6台", "8台", "10台", "12台", "16台", "20台"],
    cols: ["屋内型", "屋外型", "屋外型,SUS製"],
    showNote: true,
  },
  "総合盤(前半)": {
    title: "総合盤",
    cols: ["W400", "W500", "W600", "W700", "W800", "W900", "W1000", "W1100", "W1200"],
    rows: [
      "H1800 D300", "H1800 D400", "H1800 D500", "H1800 D600",
      "H1900 D300", "H1900 D400", "H1900 D500", "H1900 D600",
      "H2000 D300", "H2000 D400", "H2000 D500", "H2000 D600",
      "H2100 D300", "H2100 D400", "H2100 D500", "H2100 D600",
      "H2200 D300", "H2200 D400", "H2200 D500", "H2200 D600",
      "H2300 D300", "H2300 D400", "H2300 D500", "H2300 D600",
      "H2400 D300", "H2400 D400", "H2400 D500", "H2400 D600",
      "H2500 D300", "H2500 D400", "H2500 D500", "H2500 D600",
      "H2600 D300", "H2600 D400", "H2600 D500", "H2600 D600",
    ],
    rowGroups: [
      { label: "H1800", rows: ["H1800 D300", "H1800 D400", "H1800 D500", "H1800 D600"] },
      { label: "H1900", rows: ["H1900 D300", "H1900 D400", "H1900 D500", "H1900 D600"] },
      { label: "H2000", rows: ["H2000 D300", "H2000 D400", "H2000 D500", "H2000 D600"] },
      { label: "H2100", rows: ["H2100 D300", "H2100 D400", "H2100 D500", "H2100 D600"] },
      { label: "H2200", rows: ["H2200 D300", "H2200 D400", "H2200 D500", "H2200 D600"] },
      { label: "H2300", rows: ["H2300 D300", "H2300 D400", "H2300 D500", "H2300 D600"] },
      { label: "H2400", rows: ["H2400 D300", "H2400 D400", "H2400 D500", "H2400 D600"] },
      { label: "H2500", rows: ["H2500 D300", "H2500 D400", "H2500 D500", "H2500 D600"] },
      { label: "H2600", rows: ["H2600 D300", "H2600 D400", "H2600 D500", "H2600 D600"] },
    ],
    rowLabelFn: function(row) { return row.split(" ")[1]; },
  },
  "総合盤(後半)": {
    title: "総合盤",
    cols: ["W400", "W500", "W600", "W700", "W800", "W900", "W1000", "W1100", "W1200"],
    rows: [
      "H2700 D300", "H2700 D400", "H2700 D500", "H2700 D600",
      "H2800 D300", "H2800 D400", "H2800 D500", "H2800 D600",
      "H2900 D300", "H2900 D400", "H2900 D500", "H2900 D600",
      "H3000 D300", "H3000 D400", "H3000 D500", "H3000 D600",
      "H3100 D300", "H3100 D400", "H3100 D500", "H3100 D600",
      "H3200 D300", "H3200 D400", "H3200 D500", "H3200 D600",
      "H3300 D300", "H3300 D400", "H3300 D500", "H3300 D600",
      "H3400 D300", "H3400 D400", "H3400 D500", "H3400 D600",
      "H3500 D300", "H3500 D400", "H3500 D500", "H3500 D600",
    ],
    rowGroups: [
      { label: "H2700", rows: ["H2700 D300", "H2700 D400", "H2700 D500", "H2700 D600"] },
      { label: "H2800", rows: ["H2800 D300", "H2800 D400", "H2800 D500", "H2800 D600"] },
      { label: "H2900", rows: ["H2900 D300", "H2900 D400", "H2900 D500", "H2900 D600"] },
      { label: "H3000", rows: ["H3000 D300", "H3000 D400", "H3000 D500", "H3000 D600"] },
      { label: "H3100", rows: ["H3100 D300", "H3100 D400", "H3100 D500", "H3100 D600"] },
      { label: "H3200", rows: ["H3200 D300", "H3200 D400", "H3200 D500", "H3200 D600"] },
      { label: "H3300", rows: ["H3300 D300", "H3300 D400", "H3300 D500", "H3300 D600"] },
      { label: "H3400", rows: ["H3400 D300", "H3400 D400", "H3400 D500", "H3400 D600"] },
      { label: "H3500", rows: ["H3500 D300", "H3500 D400", "H3500 D500", "H3500 D600"] },
    ],
    rowLabelFn: function(row) { return row.split(" ")[1]; },
  },
};

const MERGED_MATRICES = {
  "A": [
    {
      title: "主幹",
      rows: ["50AF","60AF","100AF","125AF","225AF","250AF","400AF","600AF","800AF","1000AF","1200AF"],
      groups: [
        { label: "TB(端子台)", nameGroup: "TB (端子台)", cols: ["2P","3P","4P"],
          rowMap: {"50AF":"50AF(14sq)","100AF":"100AF(38sq)","225AF":"225AF(100sq)",
                   "400AF":"400AF(200sq)","600AF":"600AF(325sq)"} },
        { label: "主幹差", cols: ["3P"], mainBreakerDifference: true },
        { label: "主幹MCCB", nameGroup: "主幹MCCB", cols: ["2P","3P","4P"] },
        { label: "主幹ELCB", nameGroup: "主幹ELCB", cols: ["2P","3P","4P"] },
        { label: "オプション", nameGroup: "主幹MCCB", cols: ["AL/AX","SHT","機械連動子"] },
      ],
      highlightCols: ["3P"],
      accent: true,
      hideNames: ["オプション"],
    },
    {
      title: "分岐",
      rows: ["50AF","60AF","100AF","125AF","225AF","250AF","400AF","600AF","800AF","1000AF","1200AF"],
      groups: [
        { label: "分岐TB", nameGroup: "分岐TB", cols: ["2P","3P","4P"] },
        { label: "分岐MCCB", nameGroup: "分岐MCCB", cols: ["2P","3P","4P"] },
        { label: "分岐ELCB", nameGroup: "分岐ELCB", cols: ["2P","3P","4P"] },
        { label: "スペース", nameGroup: "分岐ELCB", cols: ["スペース"] },
        { label: "オプション", nameGroup: "分岐MCCB", cols: ["AL/AX","SHT","機械連動子"] },
      ],
      highlightCols: ["3P"],
      accent: true,
    },
    {
      title: "スリム",
      rows: ["2P1E","2P2E"],
      groups: [
        { label: "スリムブレーカー", nameGroup: "スリムブレーカー", cols: ["MCCB","ELCB","スペース"] },
        { label: "プラグインブレーカー", nameGroup: "プラグインブレーカー", cols: ["MCCB","ELCB","スペース"] },
        { label: "漏電表示付ブレーカー(日東)", nameGroup: "漏電表示付ブレーカー(日東)", cols: ["MCCB","ELCB","スペース"] },
      ],
      specReverse: true,
      accent: true,
    },
    {
      title: "SPD (避雷器)",
      rows: ["SPD","SPD（分離器付）","SPD（分離器・接点付）"],
      groups: [
        { label: "SPD (避雷器)", nameGroup: "SPD (避雷器)", cols: ["クラスⅠ","クラスⅡ"],
          specMap: {
            "SPD|クラスⅠ": "クラスⅠ",
            "SPD|クラスⅡ": "クラスⅡ",
            "SPD（分離器付）|クラスⅠ": "クラスⅠ（分離器付）",
            "SPD（分離器付）|クラスⅡ": "クラスⅡ（分離器付）",
            "SPD（分離器・接点付）|クラスⅠ": "クラスⅠ（分離器・接点付）",
            "SPD（分離器・接点付）|クラスⅡ": "クラスⅡ（分離器・接点付）",
          } },
      ],
      accent: true,
      singleZone: true,
    },
    {
      title: "DS・DCS",
      rows: ["30A", "60A", "100A", "200A", "300A"],
      groups: [
        { label: "DS・DCS", nameGroup: "DS・DCS", cols: ["2P", "3P", "4P"] },
      ],
      highlightCols: ["3P"],
      accent: true,
    }
  ]
};

const SINGLE_ZONE_DEFS = {
  "A": [
    { names: new Set(["SPD (避雷器)", "その他"]), cols: 3 },
  ],
  "C": [
    { names: new Set(["WHM 電子式", "WHM アナログ"]), cols: 2 },
    { names: ["MC", "MCなど(単品)", "Ry・SW・PLなど", "TM", "エネルギーモニターユニット", "MC-DT", "制御用Tr", "計器", "フロートスイッチ", "ELR(ZCT付)", "コンセント", "警報", "その他"],
      cols: 4, wideNames: new Set(["MCなど(単品)"]), spanNames: { "フロートスイッチ": 2 } },
  ],
  "K10": [
    { names: ["TRスペース1φ", "TRスペース3φ", "TRスペース3φ440V"], cols: 3, trSpace: true },
  ],
};

const ACCENT_GROUPS = { "A": new Set(["スリムブレーカー", "その他"]), "B": "*", "C": new Set(["Ry・SW・PLなど"]) };
const HIGHLIGHT_ITEMS = new Set([
  "A054b",
  "B07C", "B07D", "B07E", "B07F", "B08C", "B08D", "B08F",
  "B05o", "B051", "B05c", "B05f", "B05i", "B05j", "B05k", "B05q", "B05m",
  "D061", "D062", "D065", "D068", "D06b", "D06c", "D06h", "D06f",
  "F001","F004","F007","F00A","F00D","F00G","F00J","F00M","F00P","F00S","F00V","F00Y","F0a1","F0a4","F0a7",
  "F020","F023","F026","F029","F02C","F02F","F02I","F02L","F02O","F02R","F02U",
  "F030","F033","F036","F039","F03C","F03F","F03I","F03L","F03O",
  "F040","F043","F046","F049","F04C","F04F","F04I","F04L","F04O",
  "K1001","K1002","K1003","K1004","K1007","K1008","K1009","K100A","K100D","K100E","K100F","K1010",
  "K10C0",
  "J020","J021","J022","J023","J024","J025","J026","J027","J028","J029","J02E","J02F","J02G","J02J","J02H",
  // K7 MCCB・ELCB 3P + ELCB ハイライト
  "K9102","K9103","K9104","K9105","K910A","K910B","K910E","K910F",
  "K9112","K9113","K9116","K9117",
  "K911C","K911D","K911E","K911F","K9124","K9125","K9128","K9129",
  "K912C","K912D","K9130","K9131",
  "K9136","K9137","K9138","K9139","K913E","K913F","K9142","K9143",
  "K9146","K9147","K914A","K914B",
  "K9150","K9151","K9152","K9153","K9158","K9159","K915C","K915D",
  "K9160","K9161","K9164","K9165","K9168","K9169",
  "K916C","K916D","K9170","K9171","K9174","K9175",
  "K9178","K9179","K917C","K917D","K9180","K9181",
]);

/** 品名グループを1つのサブテーブルとしてレンダリング（共用） */
function renderNameGroup(ng, matrixDefs, blockNum) {
  // マトリクス定義がある場合はマトリクス表示（rowsがある場合のみ）
  const mdef = matrixDefs && matrixDefs[ng.name];
  if (mdef && mdef.rows) {
    return renderMatrixGroup(ng, mdef, blockNum);
  }
  const single = ng.items.length === 1 && !ng.items[0].spec;
  const cat = ng.items[0] && ng.items[0].category;
  const ag = ACCENT_GROUPS[cat];
  const accentClass = ag && (ag === "*" || ag.has(ng.name)) ? " mg-table-accent" : "";
  const showNote = (ng.name === "フロートスイッチ");
  const showQtyNote = cat === "J" && ng.items.some(item => item._qty != null);
  const showTotalCol = ng.items.length > 0 && ng.items[0]._qty != null && !showQtyNote;
  const numPrefix = blockNum ? `<span class="mg-block-num">${blockNum}</span> ` : "";
  let h = `<div class="name-group${accentClass}">`;
  if (mdef && mdef.listComments) h += `<div class="mg-comments-top">${buildCommentHtml(mdef.listComments)}</div>`;
  h += `<table class="mg-table">`;
  h += `<thead><tr>`;
  if (single) {
    h += `<th class="mg-name">${numPrefix}${esc(ng.name)}</th>`;
  } else {
    h += `<th class="mg-name" colspan="2">${numPrefix}${esc(ng.name)}</th>`;
  }
  if (showQtyNote) h += `<th class="mg-qty-col-header">数量</th><th class="mg-note-header">備考</th>`;
  if (showNote) h += `<th class="mg-note-header">備考</th>`;
  if (showTotalCol) h += `<th class="mg-col-header">合計</th>`;
  h += `</tr></thead><tbody>`;

  const colSpan = single ? 1 : 2;
  // 合計用: グループ全体の合計を算出
  let groupTotal = 0;
  if (showTotalCol) {
    for (const item of ng.items) {
      const qty = parseInt(item._qty) || 1;
      groupTotal += Math.round(item.basePrice * qty);
    }
  }
  let totalInserted = false;
  for (const item of ng.items) {
    if (item._divider) {
      h += `<tr><td class="mg-row-group-header" colspan="${colSpan + (showTotalCol ? 1 : 0)}">${esc(item._divider)}</td></tr>`;
    }
    const cnt = masterClickCounts[item.id] || 0;
    const isHL = HIGHLIGHT_ITEMS.has(item.id);
    const selectedClass = selectionClass(cnt);
    const selectedStyle = selectionStyle(cnt, isHL ? "rgba(66,153,225,0.15)" : "");
    h += `<tr class="mg-row${selectedClass}" data-item-id="${item.id}" ${selectedStyle} onclick="addFromMaster(event,'${item.id}')">`;
    if (!single) {
      const itemHistoryButton = item.name === "制御用Tr"
        ? `<button type="button" class="mg-row-history-button no-print" onclick="event.stopPropagation();showControlTransformerPriceHistory('${item.id}')">履歴</button>`
        : "";
      h += `<td class="mg-row-label">${esc(item.spec || "")}${itemHistoryButton}</td>`;
    }
    h += `<td class="mg-price"><input type="number" min="0" step="0.1" value="${item.basePrice}"
         oninput="onMasterPriceChange('${item.id}','basePrice',this.value)"
         onchange="onMasterPriceChange('${item.id}','basePrice',this.value)" onclick="event.stopPropagation()"></td>`;
    if (showQtyNote) {
      h += `<td class="mg-qty-col">${esc(item._qty || "")}</td>`;
      h += `<td class="mg-note">${esc(item._memo || "")}</td>`;
    }
    if (showNote) {
      h += `<td class="mg-note">${esc(item.note || "")}</td>`;
    }
    if (showTotalCol && !totalInserted) {
      const ngName = ng.name;
      // 保存済みの合計値があればそちらを使う
      const savedTotal = groupTotals[ngName] != null ? groupTotals[ngName] : groupTotal;
      h += `<td class="mg-price mg-solar-total" data-group="${esc(ngName)}" rowspan="${ng.items.length}" style="vertical-align:middle">`;
      h += `<input type="number" min="0" step="0.1" value="${savedTotal}" class="mg-solar-total-input" data-group="${esc(ngName)}"
             oninput="onGroupTotalChange('${escAttr(ngName)}',this.value)"
             onchange="onGroupTotalChange('${escAttr(ngName)}',this.value)"
             onclick="event.stopPropagation()">`;
      h += `</td>`;
      totalInserted = true;
    }
    h += `</tr>`;
  }
  h += `</tbody></table></div>`;
  return h;
}

function calcTrSpaceBasePrice(lp, extra) {
  return -Math.floor(lp * 0.75) + (extra || 0);
}

/** TRスペース専用テーブルレンダリング */
function renderTrSpaceGroup(ng, blockNum) {
  const numPrefix = blockNum ? `<span class="mg-block-num">${blockNum}</span> ` : "";
  let h = `<div class="name-group">`;
  h += `<table class="mg-table mg-trspace-table">`;
  h += `<thead><tr>`;
  h += `<th class="mg-name">${numPrefix}${esc(ng.name)}</th>`;
  h += `<th class="mg-trsp-col">当時の定価</th>`;
  h += `<th class="mg-trsp-col-label">×0.75</th>`;
  h += `<th class="mg-trsp-col">追加価格</th>`;
  h += `<th class="mg-trsp-col">マイナス積算</th>`;
  h += `</tr></thead><tbody>`;
  for (const item of ng.items) {
    const lp = item._listPrice || 0;
    const extra = item._extraPrice || 0;
    const minus = calcTrSpaceBasePrice(lp, extra);
    const cnt = masterClickCounts[item.id] || 0;
    const selectedClass = selectionClass(cnt);
    const selectedStyle = selectionStyle(cnt);
    h += `<tr class="mg-row${selectedClass}" data-item-id="${item.id}" ${selectedStyle} onclick="addFromMaster(event,'${item.id}')">`;
    h += `<td class="mg-row-label">${esc(item.spec || "")}</td>`;
    h += `<td class="mg-price mg-trsp-input"><input type="number" min="0" step="1" value="${lp}"
         oninput="onTrSpaceListPriceChange('${item.id}',this)" onclick="event.stopPropagation()"></td>`;
    h += `<td class="mg-trsp-label">×0.75</td>`;
    h += `<td class="mg-price mg-trsp-input"><input type="number" step="1" value="${extra || ""}"
         oninput="onTrSpaceExtraPriceChange('${item.id}',this)" onclick="event.stopPropagation()"></td>`;
    h += `<td class="mg-trsp-minus">${lp ? fmtNum(minus) : ""}</td>`;
    h += `</tr>`;
  }
  h += `</tbody></table></div>`;
  return h;
}

function onTrSpaceListPriceChange(id, input) {
  const lp = parseFloat(input.value) || 0;
  const m = getMasterItem(id);
  if (!m) return;
  m._listPrice = lp;
  const extra = m._extraPrice || 0;
  m.basePrice = calcTrSpaceBasePrice(lp, extra);
  debouncedSaveCubicle();
  const tr = input.closest("tr");
  if (tr) {
    const cells = tr.querySelectorAll("td");
    if (cells[4]) cells[4].textContent = lp ? fmtNum(calcTrSpaceBasePrice(lp, extra)) : "";
  }
}

function onTrSpaceExtraPriceChange(id, input) {
  const extra = parseFloat(input.value) || 0;
  const m = getMasterItem(id);
  if (!m) return;
  m._extraPrice = extra;
  const lp = m._listPrice || 0;
  m.basePrice = calcTrSpaceBasePrice(lp, extra);
  debouncedSaveCubicle();
  const tr = input.closest("tr");
  if (tr) {
    const cells = tr.querySelectorAll("td");
    if (cells[4]) cells[4].textContent = lp ? fmtNum(calcTrSpaceBasePrice(lp, extra)) : "";
  }
}

/** マトリクス形式でサブテーブルをレンダリング */
function buildCommentHtml(comments) {
  let html = "";
  for (const c of comments) {
    if (typeof c === "string") {
      html += `<div class="mg-comment-line">${esc(c)}</div>`;
    } else {
      html += `<div class="mg-comment-block">`;
      if (c.heading) html += `<div class="mg-comment-heading">${esc(c.heading)}</div>`;
      for (const line of c.lines) html += `<div class="mg-comment-line">${esc(line)}</div>`;
      html += `</div>`;
    }
  }
  return html;
}

function buildSurchargeHtml(surcharges, matrixName) {
  let h = '<div class="mg-surcharges">';
  for (const group of surcharges) {
    h += '<div class="mg-surcharge-group">';
    h += `<div class="mg-surcharge-heading">${esc(group.heading)}</div>`;
    h += '<div class="mg-surcharge-items">';
    for (const item of group.items) {
      if (item.rate === null) {
        h += '<div class="mg-surcharge-item disabled">';
        h += `<span class="mg-surcharge-label">${esc(item.label)} → 見積辞退</span>`;
        h += '</div>';
      } else {
        const key = matrixName + "::" + item.label;
        h += '<div class="mg-surcharge-item">';
        h += `<label><input type="checkbox" data-matrix="${escAttr(matrixName)}" data-rate="${item.rate}" data-key="${escAttr(key)}"
               onchange="onSurchargeChange('${escAttr(matrixName)}')" />`;
        h += ` ${esc(item.label)} → 函体×${item.rate}</label>`;
        h += '</div>';
      }
    }
    h += '</div>'; // mg-surcharge-items
    h += '</div>';
  }
  h += `<div class="mg-surcharge-reset"><button class="btn btn-sm btn-secondary" onclick="onSurchargeReset('${escAttr(matrixName)}')">ベースに戻す</button></div>`;
  h += '</div>';
  return h;
}

function onSurchargeReset(matrixName) {
  // チェックボックスを全解除
  document.querySelectorAll(`input[data-matrix="${matrixName}"]`).forEach(cb => cb.checked = false);
  // DEFAULT_CUBICLE_ITEMS から元の価格を復元
  const basePrices = matrixBasePrices[matrixName];
  if (!basePrices) return;
  for (const [itemId, _] of Object.entries(basePrices)) {
    const def = DEFAULT_CUBICLE_ITEMS.find(d => d.id === itemId);
    if (!def) continue;
    const origPrice = def.basePrice;
    // matrixBasePrices を元の値に戻す
    matrixBasePrices[matrixName][itemId] = origPrice;
    // DOM更新
    const cell = document.querySelector(`[data-item-id="${itemId}"] input[type="number"]`);
    if (cell) {
      cell.value = origPrice;
      delete cell.dataset.surchargeBase;
      delete cell.dataset.surchargeApplied;
    }
    // マスタ更新
    const m = getMasterItem(itemId);
    if (m) m.basePrice = origPrice;
  }
  showToast("ベース価格に戻しました");
}

function onSurchargeChange(matrixName) {
  const checkboxes = document.querySelectorAll(`input[data-matrix="${matrixName}"]`);
  let totalRate = 1;
  for (const cb of checkboxes) {
    if (cb.checked) totalRate *= parseFloat(cb.dataset.rate);
  }
  const basePrices = matrixBasePrices[matrixName];
  if (!basePrices) return;
  for (const [itemId, base] of Object.entries(basePrices)) {
    const newPrice = Math.round(base * totalRate);
    const cell = document.querySelector(`[data-item-id="${itemId}"] input[type="number"]`);
    if (cell) {
      cell.value = newPrice;
      // 割増適用中はdata属性でマークし、ベース価格を保持
      cell.dataset.surchargeBase = base;
      cell.dataset.surchargeApplied = totalRate !== 1 ? "1" : "";
    }
    // マスタも更新（見積もり追加時に割増後の価格を使うため）
    const master = getMasterItem(itemId);
    if (master) master.basePrice = newPrice;
  }
}

function buildRefTablesHtml(refTables) {
  let html = `<div class="mg-ref-tables">`;
  html += `<div class="mg-ref-title">トランスから見たブレーカ遮断容量表</div>`;
  html += `<div class="mg-ref-tables-row">`;
  for (const rt of refTables) {
    html += `<table class="mg-ref-table"><thead>`;
    html += `<tr><th class="mg-ref-heading" colspan="${rt.cols.length + 1}">${esc(rt.heading)}</th></tr>`;
    html += `<tr><th class="mg-ref-corner">ブレーカ＼TR容量</th>`;
    for (const c of rt.cols) html += `<th class="mg-ref-col">${esc(c)}</th>`;
    html += `</tr></thead><tbody>`;
    for (const r of rt.rows) {
      html += `<tr><td class="mg-ref-row-label">${esc(r.label)}</td>`;
      let prev = "";
      for (let vi = 0; vi < r.vals.length; vi++) {
        const v = r.vals[vi];
        let cls = "mg-ref-cell";
        if (v) {
          const c = v.replace(/[()]/g,"").charAt(0);
          cls += c === "C" ? " mg-ref-c" : c === "S" ? " mg-ref-s" : c === "H" ? " mg-ref-h" : " mg-ref-other";
        }
        const label = (v && v !== prev) ? esc(v) : "";
        html += `<td class="${cls}">${label}</td>`;
        prev = v;
      }
      html += `</tr>`;
    }
    html += `</tbody></table>`;
  }
  html += `</div></div>`;
  return html;
}

function renderMergedMatrix(md, nameGroups, blockNum) {
  // 各グループのnameGroupとitemMapを構築
  const groupData = [];
  for (const g of md.groups) {
    const ng = nameGroups.find(n => n.name === g.nameGroup);
    const items = ng ? ng.items : [];
    const itemMap = {};
    for (const item of items) {
      itemMap[item.spec] = item;
    }
    groupData.push({ def: g, ng, itemMap });
  }

  const hlClass = md.accent ? " mg-table-accent" : "";
  let h = `<div class="name-group name-group-wide${hlClass}">`;
  h += `<table class="mg-table mg-matrix">`;

  const numPrefix = blockNum ? `<span class="mg-block-num">${blockNum}</span> ` : "";
  // thead
  const singleGroup = md.groups.length === 1;
  h += `<thead>`;
  if (singleGroup) {
    // 1段ヘッダ: タイトル + 列名
    h += `<tr><th class="mg-name">${numPrefix}${esc(md.title)}</th>`;
    for (const col of md.groups[0].cols) {
      h += `<th class="mg-col-header mg-group-sep">${esc(col)}</th>`;
    }
    h += `</tr>`;
  } else {
    // 2段ヘッダ: 1段目 タイトル + グループ名
    h += `<tr><th class="mg-name" rowspan="2">${numPrefix}${esc(md.title)}</th>`;
    for (let gi = 0; gi < md.groups.length; gi++) {
      const g = md.groups[gi];
      h += `<th class="mg-col-group-header mg-group-sep" colspan="${g.cols.length}">${esc(g.label)}</th>`;
    }
    h += `</tr>`;
    // 2段目: 列名
    h += `<tr>`;
    for (let gi = 0; gi < md.groups.length; gi++) {
      const g = md.groups[gi];
      for (let ci = 0; ci < g.cols.length; ci++) {
        const sep = ci === 0 ? " mg-group-sep" : "";
        h += `<th class="mg-col-header${sep}">${esc(g.cols[ci])}</th>`;
      }
    }
    h += `</tr>`;
  }
  h += `</thead><tbody>`;

  // tbody: 各行
  for (const row of md.rows) {
    h += `<tr>`;
    h += `<td class="mg-row-label">${esc(row)}</td>`;
    for (let gi = 0; gi < md.groups.length; gi++) {
      const g = md.groups[gi];
      const gd = groupData[gi];
      for (let ci = 0; ci < g.cols.length; ci++) {
        const col = g.cols[ci];
        const sep = ci === 0 ? " mg-group-sep" : "";
        if (g.mainBreakerDifference) {
          const price = mainBreakerDifference(row);
          if (price === null) {
            h += `<td class="mg-price mg-empty${sep}">-</td>`;
          } else {
            const key = "main-breaker-difference:" + row;
            const count = customClickCounts[key] || 0;
            h += `<td class="mg-price mg-matrix-cell${sep}${selectionClass(count)}" data-custom-selection-key="${key}" ${selectionStyle(count)}>
              <button type="button" class="mg-difference-price" id="main-breaker-difference-${row}"
                title="主幹MCCB 3P − 分岐MCCB 3P。クリックで見積に追加"
                onclick="addMainBreakerDifference('${row}')">${fmtNum(price)}</button></td>`;
          }
          continue;
        }
        // specキーを構築
        const mappedRow = g.rowMap ? (g.rowMap[row] || null) : row;
        if (mappedRow === null) {
          h += `<td class="mg-price mg-empty${sep}">-</td>`;
          continue;
        }
        const key = g.specMap ? g.specMap[mappedRow + "|" + col]
                  : md.specReverse ? (col + " " + mappedRow)
                  : (mappedRow + " " + col);
        const item = gd.itemMap[key];
        if (item) {
          const cnt = masterClickCounts[item.id] || 0;
          const isHL = (md.highlightCols && md.highlightCols.includes(col)) || (md.highlightRows && md.highlightRows.includes(row));
          const selectedClass = selectionClass(cnt);
          const selectedStyle = selectionStyle(cnt, isHL ? "rgba(66,153,225,0.15)" : "");
          h += `<td class="mg-price mg-clickable mg-matrix-cell${sep}${selectedClass}" data-item-id="${item.id}" ${selectedStyle} onclick="addFromMaster(event,'${item.id}')">`;
          h += `<input type="number" min="0" step="0.1" value="${item.basePrice}"
                oninput="onMasterPriceChange('${item.id}','basePrice',this.value)"
                onchange="onMasterPriceChange('${item.id}','basePrice',this.value)" onclick="event.stopPropagation()">`;
          h += `<span class="mg-cell-overlay" title="クリックで見積に追加"></span>`;
          h += `</td>`;
        } else {
          h += `<td class="mg-price mg-empty${sep}">-</td>`;
        }
      }
    }
    h += `</tr>`;
  }

  h += `</tbody></table>`;
  h += `</div>`;
  return h;
}

function renderMatrixGroup(ng, def, blockNum) {
  // specからアイテムを検索するマップ
  const itemMap = {};
  for (const item of ng.items) {
    itemMap[item.spec] = item;
  }

  // colGroups対応: フラットなcols配列とspecキー用プレフィックスを構築
  let flatCols = [];
  let colSpecPrefix = []; // spec検索用: "未検定30A" など
  const hasColGroups = def.colGroups && def.colGroups.length > 0;
  if (hasColGroups) {
    for (const grp of def.colGroups) {
      for (const col of grp.cols) {
        flatCols.push(col);
        colSpecPrefix.push(grp.label + col);
      }
    }
  } else {
    flatCols = def.cols;
    colSpecPrefix = def.cols;
  }

  const showRowLabel = !def.hideRowLabels;
  const hlClass = def.accent ? " mg-table-accent" : "";
  const hasSurcharges = def.commentsTop && def.surcharges && def.surcharges.length > 0;
  const commentsTop = !hasSurcharges && def.commentsTop && def.comments && def.comments.length > 0;
  const hasComments = !commentsTop && !hasSurcharges && def.comments && def.comments.length > 0;
  let h = `<div class="name-group name-group-wide${hlClass}">`;
  const numPrefix = blockNum ? `<span class="mg-block-num">${blockNum}</span> ` : "";
  if (!showRowLabel) h += `<div class="mg-matrix-title">${numPrefix}${esc(def.title || ng.name)}</div>`;
  if (hasSurcharges) h += `<div class="mg-comments-top">${buildSurchargeHtml(def.surcharges, ng.name)}</div>`;
  if (commentsTop) h += `<div class="mg-comments-top">${buildCommentHtml(def.comments)}</div>`;
  if (def.refTables) h += buildRefTablesHtml(def.refTables);
  const hasFooter = def.footerGroup || def.footerGroups;
  if (hasFooter && !def.footerBelow) h += `<div class="mg-matrix-row">`;
  h += `<table class="mg-table mg-matrix">`;

  // tbody行数を計算（コメントrowspan用）
  let totalBodyRows = def.rows.length;
  const rowGroupMap = {};
  if (def.rowGroups) {
    const seenGroups = new Set();
    for (const rg of def.rowGroups) {
      for (const r of rg.rows) rowGroupMap[r] = rg.label;
    }
    for (const row of def.rows) {
      if (rowGroupMap[row] && !seenGroups.has(rowGroupMap[row])) {
        seenGroups.add(rowGroupMap[row]);
        totalBodyRows++;
      }
    }
  }

  const commentCol = hasComments ? 1 : 0;
  const cmtWidthStyle = hasComments && def.commentWidth ? ` style="width:${def.commentWidth}px;min-width:${def.commentWidth}px"` : "";

  const hasRowInfo = def.rowInfoCols && def.rowInfoCols.length > 0;
  const rowInfoColCount = hasRowInfo ? def.rowInfoCols.length : 0;

  h += `<thead>`;
  // 大項目行（colGroupsがある場合）
  if (hasColGroups) {
    h += `<tr>`;
    if (hasComments) h += `<th class="mg-comment-header" rowspan="2"${cmtWidthStyle}></th>`;
    if (showRowLabel) h += `<th class="mg-name" rowspan="2">${numPrefix}${esc(ng.name)}</th>`;
    if (hasRowInfo) {
      for (const ic of def.rowInfoCols) h += `<th class="mg-col-header mg-info-header" rowspan="2">${esc(ic)}</th>`;
    }
    for (const grp of def.colGroups) {
      const dl = grp.displayLabel || grp.label;
      if (dl) {
        h += `<th class="mg-col-group-header" colspan="${grp.cols.length}">${esc(dl)}</th>`;
      } else {
        for (const col of grp.cols) {
          h += `<th class="mg-col-header" rowspan="2">${esc(col)}</th>`;
        }
      }
    }
    h += `</tr><tr>`;
    for (const grp of def.colGroups) {
      const dl = grp.displayLabel || grp.label;
      if (dl) {
        for (const col of grp.cols) {
          h += `<th class="mg-col-header">${esc(col)}</th>`;
        }
      }
    }
    h += `</tr>`;
  } else {
    const colCount = commentCol + (showRowLabel ? 1 : 0) + rowInfoColCount + def.cols.length + (def.showNote ? 1 : 0);
    if (def.title && def.rowGroups) {
      h += `<tr><th class="mg-name" colspan="${colCount}">${esc(def.title)}</th></tr>`;
    } else if (def.title) {
      h += `<tr><th class="mg-name" colspan="${colCount}">${esc(def.title)}</th></tr>`;
      h += `<tr>`;
      if (hasComments) h += `<th class="mg-comment-header"${cmtWidthStyle}></th>`;
      if (showRowLabel) h += `<th class="mg-col-header"></th>`;
      if (hasRowInfo) { for (const ic of def.rowInfoCols) h += `<th class="mg-col-header mg-info-header">${esc(ic)}</th>`; }
      for (const col of def.cols) h += `<th class="mg-col-header">${esc(col)}</th>`;
      if (def.showNote) h += `<th class="mg-note-header">備考</th>`;
      h += `</tr>`;
    } else {
      h += `<tr>`;
      if (hasComments) h += `<th class="mg-comment-header"${cmtWidthStyle}></th>`;
      if (showRowLabel) h += `<th class="mg-name">${numPrefix}${esc(ng.name)}</th>`;
      if (hasRowInfo) { for (const ic of def.rowInfoCols) h += `<th class="mg-col-header mg-info-header">${esc(ic)}</th>`; }
      for (const col of def.cols) h += `<th class="mg-col-header">${esc(col)}</th>`;
      if (def.showNote) h += `<th class="mg-note-header">備考</th>`;
      h += `</tr>`;
    }
  }
  h += `</thead><tbody>`;

  let lastRowGroup = null;
  const totalColSpan = commentCol + (showRowLabel ? 1 : 0) + rowInfoColCount + flatCols.length + (def.showNote ? 1 : 0);
  let commentInserted = false;

  for (const row of def.rows) {
    // 大項目ヘッダ行
    if (def.rowGroups && rowGroupMap[row] && rowGroupMap[row] !== lastRowGroup) {
      lastRowGroup = rowGroupMap[row];
      h += `<tr>`;
      // コメントセル: 最初のtbody行に挿入
      if (hasComments && !commentInserted) {
        h += `<td class="mg-comments-cell" rowspan="${totalBodyRows}"${cmtWidthStyle}>${buildCommentHtml(def.comments)}</td>`;
        commentInserted = true;
      }
      if (showRowLabel) h += `<td class="mg-row-group-header">${esc(lastRowGroup)}</td>`;
      if (hasRowInfo) { for (let i = 0; i < rowInfoColCount; i++) h += `<td class="mg-row-group-col"></td>`; }
      for (let ci = 0; ci < flatCols.length; ci++) {
        h += `<td class="mg-row-group-col">${esc(flatCols[ci])}</td>`;
      }
      if (def.showNote) h += `<td class="mg-row-group-col"></td>`;
      h += `</tr>`;
    }

    const rowLabel = def.rowLabelFn ? def.rowLabelFn(row) : row;
    h += `<tr>`;
    // コメントセル: rowGroupsがない場合は最初のデータ行に挿入
    if (hasComments && !commentInserted) {
      h += `<td class="mg-comments-cell" rowspan="${totalBodyRows}"${cmtWidthStyle}>${buildCommentHtml(def.comments)}</td>`;
      commentInserted = true;
    }
    if (showRowLabel) h += `<td class="mg-row-label">${esc(rowLabel)}</td>`;
    if (hasRowInfo) {
      const info = def.rowInfo && def.rowInfo[row] ? def.rowInfo[row] : [];
      for (let i = 0; i < rowInfoColCount; i++) h += `<td class="mg-row-label mg-info-cell">${esc(info[i] != null ? String(info[i]) : "")}</td>`;
    }
    for (let ci = 0; ci < flatCols.length; ci++) {
      const key = row + " " + colSpecPrefix[ci];
      const item = itemMap[key];
      if (item) {
        if (hasSurcharges) {
          if (!matrixBasePrices[ng.name]) matrixBasePrices[ng.name] = {};
          matrixBasePrices[ng.name][item.id] = item.basePrice;
        }
        const textSuffix = def.textCols && def.textCols[colSpecPrefix[ci]];
        if (textSuffix) {
          const tv = item.basePrice ? item.basePrice + textSuffix : "-";
          h += `<td class="mg-row-label">${tv}</td>`;
        } else {
          const cnt = masterClickCounts[item.id] || 0;
          const isHL = (def.highlightCols && def.highlightCols.includes(flatCols[ci])) || (def.highlightRows && def.highlightRows.includes(row)) || HIGHLIGHT_ITEMS.has(item.id);
          const selectedClass = selectionClass(cnt);
          const selectedStyle = selectionStyle(cnt, isHL ? "rgba(66,153,225,0.15)" : "");
          h += `<td class="mg-price mg-clickable mg-matrix-cell${selectedClass}" data-item-id="${item.id}" ${selectedStyle} onclick="addFromMaster(event,'${item.id}')">`;
          h += `<input type="number" min="0" step="0.1" value="${item.basePrice}"
                oninput="onMasterPriceChange('${item.id}','basePrice',this.value)"
                onchange="onMasterPriceChange('${item.id}','basePrice',this.value)" onclick="event.stopPropagation()">`;
          h += `<span class="mg-cell-overlay" title="クリックで見積に追加"></span>`;
          h += `</td>`;
        }
      } else {
        h += `<td class="mg-price mg-empty">-</td>`;
      }
    }
    if (def.showNote) {
      const firstKey = row + " " + colSpecPrefix[0];
      const noteItem = itemMap[firstKey];
      h += `<td class="mg-note">${esc(noteItem ? noteItem.note || "" : "")}</td>`;
    }
    h += `</tr>`;
  }

  h += `</tbody></table>`;

  // footerGroup / footerGroups: マトリックスの横or下に別テーブルをくっつける
  const footerList = def.footerGroups
    ? def.footerGroups
    : def.footerGroup ? [{ group: def.footerGroup, label: def.footerLabel || def.footerGroup }] : [];
  if (footerList.length > 0) {
    const allItems = masterItems.concat(cubicleItems);
    if (def.footerBelow && footerList.length > 1) h += `<div style="display:flex;gap:4px;align-items:flex-start">`;
    for (const fg of footerList) {
      const footerItems = allItems.filter(it => it.name === fg.group);
      if (footerItems.length > 0) {
        h += `<table class="mg-table mg-footer-table">`;
        h += `<tbody><tr><td class="mg-row-group-header" colspan="2">${esc(fg.label)}</td></tr>`;
        for (const fi of footerItems) {
          const cnt = masterClickCounts[fi.id] || 0;
          const selectedClass = selectionClass(cnt);
          const selectedStyle = selectionStyle(cnt);
          h += `<tr class="mg-clickable${selectedClass}" data-item-id="${fi.id}" ${selectedStyle} onclick="addFromMaster(event,'${fi.id}')">`;
          h += `<td class="mg-row-label">${esc(fi.spec)}</td>`;
          h += `<td class="mg-price mg-matrix-cell">`;
          h += `<input type="number" min="0" step="0.1" value="${fi.basePrice}"
                oninput="onMasterPriceChange('${fi.id}','basePrice',this.value)"
                onchange="onMasterPriceChange('${fi.id}','basePrice',this.value)" onclick="event.stopPropagation()">`;
          h += `<span class="mg-cell-overlay" title="クリックで見積に追加"></span>`;
          h += `</td></tr>`;
        }
        h += `</tbody></table>`;
      }
    }
    if (def.footerBelow && footerList.length > 1) h += `</div>`;
    if (!def.footerBelow) h += `</div>`;
  }

  h += `</div>`;
  return h;
}

// ============================================================
// 管理表 → 見積追加（クリック即追加）— 盤・キュービクル共用
// ============================================================

/** 行クリックで見積に1行追加 */
function addFromMaster(event, id) {
  // input内のクリックは無視（stopPropagationで来ないはずだが念のため）
  if (event.target.tagName === "INPUT" || event.target.tagName === "SELECT") return;

  const master = getMasterItem(id);
  if (!master) return;

  const display = getMasterEstimateDisplay(master);
  const label = display.name + (display.spec ? " " + display.spec : "");
  const input = prompt("数量を入力してください\n" + label, "1");
  if (input === null) return; // キャンセル
  const qty = parseInt(input, 10);
  if (isNaN(qty) || qty <= 0) return;

  activeUnit().lines.push({
    type: "item",
    lineId: genId(),
    masterItemId: id,
    sourceName: display.name,
    sourceSpec: display.spec,
    sourceCatalog: isCubicleItem(id) ? "cubicle" : "master",
    qty: qty,
    unitPrice: master.category === "K2" ? (groupTotals[master.name] || 0) : master.basePrice,
    lineNote: "",
  });

  // SR-1コメントを備考に反映
  const sr1GroupName = master.name;
  if (sr1Comments[sr1GroupName]) {
    const tag = "【" + sr1GroupName + "】" + sr1Comments[sr1GroupName];
    const notes = currentEstimate.notes || "";
    if (!notes.includes(tag)) {
      currentEstimate.notes = notes ? notes + "\n" + tag : tag;
      const notesEl = document.getElementById("notes-textarea");
      if (notesEl) notesEl.value = currentEstimate.notes;
    }
  }

  // クリック回数を記録
  masterClickCounts[id] = (masterClickCounts[id] || 0) + 1;

  // 追加件数バッジ更新
  updateAddedCount();
  updateCubicleAddedCount();
  refreshCatalogSelectionStyles();

  // 行フラッシュ（視覚フィードバック）
  const tr = event.target.closest("tr");
  if (tr) {
    tr.classList.add("mg-flash");
    setTimeout(() => tr.classList.remove("mg-flash"), 400);
  }

  showToast("追加: " + label + " × " + qty);
}

/** 追加済み件数を更新（盤） */
function updateAddedCount() {
  const el = document.getElementById("added-count");
  if (el) el.textContent = activeUnit().lines.filter(l => l.type === "item" || l.type === "custom").length;
}

/** 追加済み件数を更新（キュービクル） */
function updateCubicleAddedCount() {
  const el = document.getElementById("cubicle-added-count");
  if (el) el.textContent = activeUnit().lines.filter(l => l.type === "item" || l.type === "custom").length;
  renderCatalogEstimatePanels();
}

const _catalogPanelScrollPositions = {};
let _catalogPanelRenderedUnitKey = null;
let _catalogPanelRenderedLineCount = 0;
let _catalogPanelRenderGeneration = 0;

function renderCatalogEstimatePanels(options = {}) {
  const panelIds = ["master-estimate-panel", "cubicle-estimate-panel"];
  const unit = activeUnit();
  const nextUnitKey = unit.unitId || `${currentEstimate.id}:${activeUnitIndex}`;

  // 再描画前の位置を項目ごとに保存する。
  if (_catalogPanelRenderedUnitKey !== null) {
    panelIds.forEach(id => {
      const lines = document.querySelector(`#${id} .catalog-est-lines`);
      if (lines) {
        _catalogPanelScrollPositions[`${_catalogPanelRenderedUnitKey}:${id}`] = {
          top: lines.scrollTop,
          left: lines.scrollLeft,
        };
      }
    });
  }

  const scrollToBottom = !options.preserveScroll && _catalogPanelRenderedUnitKey === nextUnitKey &&
    unit.lines.length > _catalogPanelRenderedLineCount;
  _catalogPanelRenderedUnitKey = nextUnitKey;
  _catalogPanelRenderedLineCount = unit.lines.length;

  panelIds.forEach(id => {
    const panel = document.getElementById(id);
    if (panel) panel.innerHTML = buildCatalogEstimatePanel();
  });

  const generation = ++_catalogPanelRenderGeneration;
  requestAnimationFrame(() => {
    if (generation !== _catalogPanelRenderGeneration) return;
    panelIds.forEach(id => {
      const lines = document.querySelector(`#${id} .catalog-est-lines`);
      if (!lines) return;
      const saved = _catalogPanelScrollPositions[`${nextUnitKey}:${id}`] || { top: 0, left: 0 };
      lines.scrollLeft = saved.left;
      lines.scrollTop = scrollToBottom ? lines.scrollHeight : saved.top;
    });
  });
}

function buildCatalogEstimatePanel() {
  const unit = activeUnit();
  const unitButtons = currentEstimate.units.map((u, i) =>
    `<button type="button" class="catalog-unit-chip${i === activeUnitIndex ? " active" : ""}" onclick="activateUnit(${i})" title="${escAttr(u.unitName)}">${esc(u.unitName)}</button>`
  ).join("");
  const linesHtml = buildCatalogEstimateRows(unit);

  const pricing = calcUnitPricing(unit);
  const { raw, list, net } = pricing;
  const rawLabel = pricing.isRenovation ? "社内原価合計" : "積算合計";
  const listLabel = pricing.isRenovation ? "採用定価" : "定価";
  const netLabel = pricing.isRenovation ? "提出NET" : "NET";
  const rateListLabel = pricing.isRenovation ? pricing.quoteMethodLabel : `×${unit.listRate}`;
  const rateNetLabel = pricing.isRenovation ? "自動算出" : `×${unit.netRate}`;
  return `<div class="catalog-est-header"><div class="catalog-est-title">選択中: ${esc(unit.unitName)}</div>` +
    `<div class="catalog-est-help">ここでの編集は見積作成にも反映されます</div></div>` +
    `<div class="catalog-unit-switcher">${unitButtons}<button type="button" class="catalog-unit-chip catalog-unit-add" onclick="addUnit()">＋</button></div>` +
    `<div class="catalog-est-lines">${linesHtml ? `<table class="estimate-table catalog-estimate-table">${_estTheadHtml()}<tbody>${linesHtml}</tbody></table>` : `<div class="catalog-est-empty">管理表の品目をクリックすると、ここへ追加されます。</div>`}</div>` +
    `<div class="catalog-est-totals">` +
      `<div class="catalog-est-total-row"><span>${rawLabel}</span><strong>${fmtNum(raw)}</strong></div>` +
      `<div class="catalog-est-total-row"><span>${listLabel} ${esc(rateListLabel)}</span><strong>${fmtNum(list)}</strong></div>` +
      `<div class="catalog-est-total-row"><span>${netLabel} ${esc(rateNetLabel)}</span><strong>${fmtNum(net)}</strong></div>` +
    `</div>`;
}

function buildCatalogEstimateRows(unit) {
  let itemNo = 0;
  return unit.lines.map((line, index) => {
    const actions = `<div class="catalog-line-actions catalog-table-actions">` +
      `<button type="button" onclick="moveCatalogLine('${line.lineId}',-1)" title="上へ移動"${index === 0 ? " disabled" : ""}>↑</button>` +
      `<button type="button" onclick="moveCatalogLine('${line.lineId}',1)" title="下へ移動"${index === unit.lines.length - 1 ? " disabled" : ""}>↓</button>` +
      `<button type="button" class="catalog-line-delete" onclick="removeLine('${line.lineId}')" title="削除">×</button>` +
    `</div>`;

    if (line.type === "sep") {
      return `<tr class="sep-row"><td colspan="7">区切り線</td><td class="ec-del">${actions}</td></tr>`;
    }
    if (line.type === "comment") {
      return `<tr class="comment-row"><td class="ec-sep"><div class="catalog-row-insert-tools">` +
        `<button class="btn-sep" onclick="insertSep('${line.lineId}')" title="下に区切り線を挿入">▶</button>` +
        `<button class="btn-cmt" onclick="insertComment('${line.lineId}')" title="下にコメント行を挿入">💬</button></div></td><td colspan="6" class="ec-comment-cell">` +
        `<input type="text" class="comment-input" value="${escAttr(line.text || "")}" onchange="onCatalogComment('${line.lineId}',this.value)" placeholder="コメントを入力..."></td>` +
        `<td class="ec-del">${actions}</td></tr>`;
    }
    if (line.type === "subtotal") {
      const subtotal = calcSubtotal(unit.lines, index);
      return buildSubtotalRows(line, subtotal, actions);
    }

    itemNo++;
    if (line.renovationGenerated) {
      return `<tr class="renovation-generated-row"><td class="ec-sep"></td><td class="ec-no">${itemNo}</td>` +
        `<td class="ec-name">${esc(line.name || "改修工事")}</td><td class="ec-spec">${esc(line.spec || "")}</td>` +
        `<td class="ec-price">${fmtNum(line.unitPrice)}</td><td class="ec-qty">${line.qty}</td>` +
        `<td class="ec-subtotal">${fmtNum(line.qty * line.unitPrice)}</td><td class="ec-del"></td></tr>`;
    }
    let name = line.name || "(カスタム)";
    let spec = line.spec || "";
    let srcBadge = "";
    if (line.type === "item") {
      const display = getEstimateLineDisplay(line);
      name = display.name;
      spec = display.spec;
      srcBadge = display.isCubicle ? '<span class="src-cubicle">Q</span>' : '';
    }
    return `<tr><td class="ec-sep"><div class="catalog-row-insert-tools">` +
      `<button class="btn-sep" onclick="insertSep('${line.lineId}')" title="下に区切り線を挿入">▶</button>` +
      `<button class="btn-cmt" onclick="insertComment('${line.lineId}')" title="下にコメント行を挿入">💬</button>` +
      `<button class="btn-insert-subtotal" onclick="insertSubtotal('${line.lineId}')" title="小計・掛率行を挿入">Σ</button>` +
      `</div></td><td class="ec-no">${itemNo}</td><td class="ec-name">${srcBadge}${esc(name)}</td>` +
      `<td class="ec-spec">${esc(spec)}</td>` +
      `<td class="ec-price"><input type="text" inputmode="decimal" data-numeric-input value="${line.unitPrice}" onchange="onCatalogLinePrice('${line.lineId}',this.value)" onfocus="this.select()"></td>` +
      `<td class="ec-qty"><input type="number" min="0" step="1" value="${line.qty}" onchange="onCatalogLineQty('${line.lineId}',this.value)" onfocus="this.select()"></td>` +
      `<td class="ec-subtotal">${fmtNum(line.qty * line.unitPrice)}</td><td class="ec-del">${actions}</td></tr>`;
  }).join("");
}

function onCatalogLineQty(lineId, value) {
  onLineQty(lineId, value);
  renderCatalogEstimatePanels({ preserveScroll: true });
}

function onCatalogLinePrice(lineId, value) {
  onLinePrice(lineId, value);
  renderCatalogEstimatePanels({ preserveScroll: true });
}

function onCatalogComment(lineId, value) {
  onCommentText(lineId, value);
  renderCatalogEstimatePanels({ preserveScroll: true });
}

function moveCatalogLine(lineId, delta) {
  const lines = activeUnit().lines;
  const index = lines.findIndex(line => line.lineId === lineId);
  const target = index + delta;
  if (index < 0 || target < 0 || target >= lines.length) return;
  const [line] = lines.splice(index, 1);
  lines.splice(target, 0, line);
  if (document.getElementById("tab-estimate")?.classList.contains("active")) renderEstimateLines();
  renderTotals();
  renderCatalogEstimatePanels();
}

// ============================================================
// 見積作成 - 明細レンダリング
// ============================================================

function renderEstimateTab() {
  const printLayout = document.getElementById("estimate-print-layout");
  if (printLayout) printLayout.value = getEstimatePrintLayout();
  if (typeof syncRenovationSourceNotes === "function") syncRenovationSourceNotes();
  renderProjectInfo();
  renderUnitTabs();
  renderEstimateLines();
  renderTotals();
  renderNotes();
  renderEstimateSelector();
  renderCatalogEstimatePanels();
}

/** ユニット操作バーを描画（追加先表示 + ＋ボタン） */
function renderUnitTabs() {
  let container = document.getElementById("unit-tabs-container");
  if (!container) {
    container = document.createElement("div");
    container.id = "unit-tabs-container";
    const estSection = document.getElementById("est-section");
    estSection.parentNode.insertBefore(container, estSection);
  }
  const units = currentEstimate.units;
  const u = units[activeUnitIndex];
  // 1ユニットの場合は＋ボタンのみ表示
  const info = units.length > 1
    ? `<span class="unit-active-label">追加先: <strong>${esc(u.unitName)}</strong></span>`
    : "";
  container.innerHTML = `<div class="unit-action-bar no-print">${info}<button class="unit-tab-add" onclick="addUnit()" title="通常の項目を追加">＋ 項目追加</button>` +
    `<button class="unit-tab-add unit-tab-add-renovation" onclick="addRenovationUnitFromEstimate()" title="改修項目を追加して編集">＋ 改修項目</button>` +
    `<button class="unit-tab-copy" onclick="showUnitCopyDialog()" title="別の保存済み見積から1項目だけコピー">他の見積から1項目コピー</button></div>`;
}

function activateUnit(idx) {
  activeUnitIndex = Math.max(0, Math.min(idx, currentEstimate.units.length - 1));
  renderUnitTabs();
  // 列ヘッダーのアクティブ表示だけ更新（全再描画を避ける）
  document.querySelectorAll(".unit-col").forEach((col, i) => {
    col.classList.toggle("unit-col-active", i === activeUnitIndex);
    const badge = col.querySelector(".unit-active-badge");
    if (badge) badge.textContent = i === activeUnitIndex ? "← 追加先" : "";
  });
  renderTotals();
  updateAddedCount();
  updateCubicleAddedCount();
  if (document.getElementById("tab-renovation")?.classList.contains("active") && typeof renderRenovationTab === "function") {
    renderRenovationTab();
  }
}

function addUnit() {
  const prev = currentEstimate.units[currentEstimate.units.length - 1];
  currentEstimate.units.push({
    unitId: genId(),
    unitName: "項目" + (currentEstimate.units.length + 1),
    lines: [],
    listRate: prev ? prev.listRate : DEFAULT_RATES.listRate,
    netRate: prev ? prev.netRate : DEFAULT_RATES.netRate,
    includeInOverallTotals: true,
  });
  activeUnitIndex = currentEstimate.units.length - 1;
  _revealActiveUnitAfterRender = true;
  if (document.getElementById("tab-estimate")?.classList.contains("active")) {
    renderEstimateTab();
  } else if (document.getElementById("tab-renovation")?.classList.contains("active") && typeof renderRenovationTab === "function") {
    renderRenovationTab();
  } else {
    updateAddedCount();
    updateCubicleAddedCount();
  }
  showToast("「項目" + currentEstimate.units.length + "」を追加しました");
}

function moveUnit(event, idx, delta) {
  event.stopPropagation();
  const units = currentEstimate.units;
  const target = idx + delta;
  if (idx < 0 || target < 0 || target >= units.length) return;

  // 並べ替える列と「追加先」は別の概念なので、現在の追加先を維持する。
  const active = activeUnit();
  const [moved] = units.splice(idx, 1);
  units.splice(target, 0, moved);
  activeUnitIndex = Math.max(0, units.indexOf(active));
  renderEstimateTab();
  showToast(`「${moved.unitName}」を${delta < 0 ? "左" : "右"}へ移動しました`);
}

function deleteUnit(event, idx) {
  event.stopPropagation();
  const unit = currentEstimate.units[idx];
  if (!unit || (currentEstimate.units.length <= 1 && !unit.renovation?.enabled)) return;
  const msg = unit.lines.length > 0
    ? `「${unit.unitName}」を削除しますか？明細 ${unit.lines.length} 行も削除されます。`
    : `「${unit.unitName}」を削除しますか？`;
  if (!confirm(msg)) return;
  currentEstimate.units.splice(idx, 1);
  if (!currentEstimate.units.length) {
    currentEstimate.units.push({
      unitId: genId(), unitName: "項目1", lines: [],
      listRate: DEFAULT_RATES.listRate, netRate: DEFAULT_RATES.netRate,
      includeInOverallTotals: true,
    });
  }
  if (activeUnitIndex >= currentEstimate.units.length) {
    activeUnitIndex = currentEstimate.units.length - 1;
  }
  rebuildClickCounts();
  renderEstimateTab();
}

function renameUnit(event, idx) {
  event.stopPropagation();
  const unit = currentEstimate.units[idx];
  const newName = prompt("項目名を変更:", unit.unitName);
  if (newName !== null && newName.trim()) {
    unit.unitName = newName.trim();
    renderEstimateTab();
  }
}

function copyUnitWithinEstimate(event, idx) {
  event.stopPropagation();
  const sourceUnit = currentEstimate.units[idx];
  if (!sourceUnit) return;
  const copy = cloneUnitForEstimate(sourceUnit);
  // コピー直後は、依頼どおり全体合計の対象をデフォルトにする。
  copy.includeInOverallTotals = true;
  currentEstimate.units.splice(idx + 1, 0, copy);
  activeUnitIndex = idx + 1;
  _revealActiveUnitAfterRender = true;
  rebuildClickCounts();
  renderEstimateTab();
  showToast(`「${sourceUnit.unitName}」を同じ見積内にコピーしました`);
}

function setUnitIncludedInOverallTotals(event, idx, included) {
  event.stopPropagation();
  const unit = currentEstimate.units[idx];
  if (!unit) return;
  unit.includeInOverallTotals = !!included;
  renderEstimateLines();
  renderTotals();
  showToast(`「${unit.unitName}」を全体合計の${included ? "対象" : "対象外"}にしました`);
}

function renderProjectInfo() {
  const fields = [
    { key: "projectName", label: "工事名" },
    { key: "estimateNo", label: "見積No." },
    { key: "customerName", label: "お客様名" },
    { key: "date", label: "日付", type: "date" },
    { key: "location", label: "現場" },
    { key: "staff", label: "担当者" },
  ];
  let html = `<div class="info-grid-2col">`;
  html += fields.map(f => {
    const v = currentEstimate.project[f.key] || "";
    return `<div class="info-row">
      <label>${f.label}</label>
      <input type="${f.type||"text"}" value="${escAttr(v)}"
             onchange="currentEstimate.project['${f.key}']=this.value">
    </div>`;
  }).join("");
  html += `</div>`;
  document.getElementById("project-info-grid").innerHTML = html;
}

function renderEstimateLines() {
  const section = document.getElementById("est-section");
  const empty = document.getElementById("est-empty");

  const previousContainer = section.querySelector(".multi-unit-container");
  if (previousContainer) _estimateHorizontalScroll = previousContainer.scrollLeft;

  section.querySelectorAll(".est-col-table, .est-print-page, .multi-unit-container, .single-unit-header, .multi-unit-scroll-top").forEach(el => el.remove());

  if (typeof syncAllRenovationQuoteLines === "function") syncAllRenovationQuoteLines();
  const units = currentEstimate.units;

  // 項目数にかかわらず同じ列幅で表示し、複数なら横並びにする。
  empty.style.display = "none";
  const container = document.createElement("div");
  container.className = "multi-unit-container no-print";
  container.addEventListener("dragover", _updateLineDragAutoScroll);
  container.addEventListener("dragleave", e => {
    const rect = container.getBoundingClientRect();
    if (e.clientX <= rect.left || e.clientX >= rect.right || e.clientY <= rect.top || e.clientY >= rect.bottom) {
      _lineDragScrollX = 0;
      _lineDragScrollY = 0;
    }
  });

  for (let i = 0; i < units.length; i++) {
    const unit = units[i];
    const isActive = i === activeUnitIndex;
    const isIncludedInOverall = unitIncludedInOverallTotals(unit);
    const col = document.createElement("div");
    col.className = "unit-col" + (isActive ? " unit-col-active" : "") +
      (isIncludedInOverall ? "" : " unit-col-overall-excluded");

    // 列ヘッダー（クリックで追加先切替）
    const hdr = document.createElement("div");
    hdr.className = "unit-col-header no-print";
    hdr.innerHTML = `
      <span class="unit-col-name" onclick="activateUnit(${i})">${esc(unit.unitName)}</span>
      <span class="unit-active-badge">${isActive ? "← 追加先" : ""}</span>
      <label class="unit-overall-toggle${isIncludedInOverall ? "" : " excluded"}" title="全体の定価・NET合計への反映" onclick="event.stopPropagation()">
        <input type="checkbox" ${isIncludedInOverall ? "checked" : ""} onchange="setUnitIncludedInOverallTotals(event,${i},this.checked)">
        <span>${isIncludedInOverall ? "全体合計" : "合計対象外"}</span>
      </label>
      ${units.length > 1 ? `
        <button class="unit-col-btn unit-col-move" onclick="moveUnit(event,${i},-1)" title="左へ移動" aria-label="${escAttr(unit.unitName)}を左へ移動"${i === 0 ? " disabled" : ""}>◀</button>
        <button class="unit-col-btn unit-col-move" onclick="moveUnit(event,${i},1)" title="右へ移動" aria-label="${escAttr(unit.unitName)}を右へ移動"${i === units.length - 1 ? " disabled" : ""}>▶</button>
      ` : ""}
      <button class="unit-col-btn unit-col-copy" onclick="copyUnitWithinEstimate(event,${i})" title="この項目を同じ見積内にコピー" aria-label="${escAttr(unit.unitName)}をコピー">⧉</button>
      <button class="unit-col-btn" onclick="renameUnit(event,${i})" title="名前変更">✏</button>
      ${units.length > 1 || unit.renovation?.enabled ? `<button class="unit-col-btn unit-col-del" onclick="deleteUnit(event,${i})" title="削除">&times;</button>` : ""}
    `;
    col.appendChild(hdr);

    // 明細テーブル
    if (unit.lines.length > 0) {
      const tbl = document.createElement("table");
      tbl.className = "estimate-table est-col-table";
      tbl.innerHTML = _estTheadHtml() + "<tbody>" + _buildLineRows(unit.lines).join("") + "</tbody>";
      col.appendChild(tbl);
    } else {
      const emptyMsg = document.createElement("div");
      emptyMsg.className = "unit-col-empty";
      emptyMsg.textContent = "明細なし。追加先にして品目を追加するか、他の項目から行をドラッグしてください。";
      // 空ユニットへのD&Dコピーを受け付ける
      emptyMsg.addEventListener("dragover", e => {
        e.preventDefault();
        e.dataTransfer.dropEffect = "move";
        _updateLineDragAutoScroll(e);
        emptyMsg.classList.add("drop-target");
      });
      emptyMsg.addEventListener("dragleave", () => emptyMsg.classList.remove("drop-target"));
      emptyMsg.addEventListener("drop", e => onLineDropToUnit(e, i));
      col.appendChild(emptyMsg);
    }
    // ユニット合計フッター
    const unitPricing = calcUnitPricing(unit);
    const ufRaw = unitPricing.raw;
    const ufList = unitPricing.list;
    const ufNet = unitPricing.net;
    const ufRawLabel = unitPricing.isRenovation ? "社内原価合計" : "積算合計";
    const ufListLabel = unitPricing.isRenovation ? "採用定価" : "定価";
    const ufNetLabel = unitPricing.isRenovation ? "提出NET" : "NET";
    const ufListRate = unitPricing.isRenovation ? unitPricing.quoteMethodLabel : `×${unit.listRate}`;
    const ufNetRate = unitPricing.isRenovation ? "自動算出" : `×${unit.netRate}`;
    const uf = document.createElement("div");
    uf.className = "unit-col-footer";
    uf.dataset.unit = i;
    uf.innerHTML =
      `<div class="ucf-row"><span class="ucf-label"><span class="ucf-title-raw">${ufRawLabel}</span></span><span class="ucf-v ucf-v-raw">${fmtNum(ufRaw)}</span></div>` +
      `<div class="ucf-row ucf-list"><span class="ucf-label"><span class="ucf-title-list">${ufListLabel}</span> <small class="ucf-r-list">${esc(ufListRate)}</small></span><span class="ucf-v ucf-v-list">${fmtNum(ufList)}</span></div>` +
      `<div class="ucf-row ucf-net"><span class="ucf-label"><span class="ucf-title-net">${ufNetLabel}</span> <small class="ucf-r-net">${esc(ufNetRate)}</small></span><span class="ucf-v ucf-v-net">${fmtNum(ufNet)}</span></div>`;
    col.appendChild(uf);
    if (unit?.renovation?.enabled && typeof renovationInternalCardHtml === "function") {
      const pair = document.createElement("div");
      pair.className = "renovation-screen-pair" + (isIncludedInOverall ? "" : " unit-overall-excluded");
      pair.appendChild(col);
      const internalCol = document.createElement("aside");
      internalCol.className = "renovation-screen-internal-col";
      internalCol.innerHTML = `<div class="renovation-internal-print-title">社内用・改修計算情報</div>${renovationInternalCardHtml(unit)}`;
      pair.appendChild(internalCol);
      container.appendChild(pair);
    } else {
      container.appendChild(col);
    }
  }

  // 上部スクロールバー（下と同期）
  const scrollTop = document.createElement("div");
  scrollTop.className = "multi-unit-scroll-top no-print";
  scrollTop.style.cssText = "overflow-x:auto;overflow-y:hidden;height:14px;";
  const scrollTopInner = document.createElement("div");
  scrollTopInner.style.cssText = "height:1px;";
  scrollTop.appendChild(scrollTopInner);

  empty.insertAdjacentElement("beforebegin", scrollTop);
  empty.insertAdjacentElement("beforebegin", container);

  // スクロール同期
  let syncing = false;
  scrollTop.addEventListener("scroll", () => {
    if (syncing) return; syncing = true;
    container.scrollLeft = scrollTop.scrollLeft;
    _estimateHorizontalScroll = scrollTop.scrollLeft;
    syncing = false;
  });
  container.addEventListener("scroll", () => {
    if (syncing) return; syncing = true;
    scrollTop.scrollLeft = container.scrollLeft;
    _estimateHorizontalScroll = container.scrollLeft;
    syncing = false;
  });

  // 通常の再描画では現在位置を保つ。新しい項目を追加した時だけ追加先を表示する。
  requestAnimationFrame(() => {
    scrollTopInner.style.width = container.scrollWidth + "px";
    let target = _estimateHorizontalScroll;
    if (_revealActiveUnitAfterRender) {
      const activeCol = container.querySelector(".unit-col-active");
      if (activeCol) {
        const activeGroup = activeCol.closest(".renovation-screen-pair") || activeCol;
        const cw = container.offsetWidth;
        target = Math.max(0, activeGroup.offsetLeft - Math.max(0, (cw - activeGroup.offsetWidth) / 2));
      }
      _revealActiveUnitAfterRender = false;
    }
    target = Math.min(target, Math.max(0, container.scrollWidth - container.clientWidth));
    container.scrollLeft = target;
    scrollTop.scrollLeft = target;
    _estimateHorizontalScroll = target;
  });
}

/** 行HTML配列を生成（画面・印刷共通） */
function _buildLineRows(lines) {
  let itemNo = 0;
  return lines.map((line, i) => {
    const dragAttrs = `draggable="true" data-line-id="${line.lineId}"
      ondragstart="onLineDragStart(event,'${line.lineId}')"
      ondragover="onLineDragOver(event)"
      ondrop="onLineDrop(event,'${line.lineId}')"
      ondragend="onLineDragEnd(event)"
      ondragleave="onLineDragLeave(event)"`;

    if (line.type === "sep") {
      return `<tr class="sep-row" ${dragAttrs}>
        <td colspan="8">
          <span class="sep-drag-grip no-print" title="ドラッグして並べ替え">⠿</span>
          <button class="btn-sep-del no-print" onclick="removeLine('${line.lineId}')" title="区切り線を削除">&times;</button>
        </td>
      </tr>`;
    }
    if (line.type === "subtotal") {
      const sub = calcSubtotal(lines, i);
      const actions = `<button class="btn btn-danger btn-sm" onclick="removeLine('${line.lineId}')" title="小計を削除">&times;</button>`;
      return buildSubtotalRows(line, sub, actions, dragAttrs);
    }
    if (line.type === "comment") {
      return `<tr class="comment-row" ${dragAttrs}>
        <td class="ec-sep no-print">
          <div class="catalog-row-insert-tools"><span class="line-drag-grip" title="ドラッグして並べ替え">⠿</span>
            <button class="btn-sep" onclick="insertSep('${line.lineId}')" title="下に区切り線を挿入">▶</button>
            <button class="btn-cmt" onclick="insertComment('${line.lineId}')" title="下にコメント行を挿入">💬</button>
          </div>
        </td>
        <td colspan="6" class="ec-comment-cell">
          <input type="text" class="comment-input" value="${escAttr(line.text || '')}"
            onchange="onCommentText('${line.lineId}',this.value)"
            placeholder="コメントを入力...">
        </td>
        <td class="ec-del no-print"><button type="button" class="btn btn-danger btn-sm" onclick="removeLine('${line.lineId}')" title="コメントを削除" aria-label="コメントを削除">&times;</button></td>
      </tr>`;
    }
    itemNo++;
    if (line.renovationGenerated) {
      const sub = line.qty * line.unitPrice;
      return `<tr class="renovation-generated-row" ${dragAttrs}>
        <td class="ec-sep no-print"><div class="catalog-row-insert-tools"><span class="line-drag-grip" title="ドラッグして並べ替え">⠿</span>
          <button class="btn-sep" onclick="insertSep('${line.lineId}')" title="下に区切り線を挿入">▶</button>
          <button class="btn-cmt" onclick="insertComment('${line.lineId}')" title="下にコメント行を挿入">💬</button>
        </div></td><td class="ec-no">${itemNo}</td>
        <td class="ec-name">${esc(line.name || "改修工事")}</td><td class="ec-spec">${esc(line.spec || "")}</td>
        <td class="ec-price">${fmtNum(line.unitPrice)}</td><td class="ec-qty">${line.qty}</td>
        <td class="ec-subtotal">${fmtNum(sub)}</td><td class="ec-del no-print"></td>
      </tr>`;
    }
    let name, spec, srcBadge;
    if (line.type === "custom") {
      name = line.name || "(カスタム)";
      spec = line.spec || "";
      srcBadge = "";
    } else {
      const display = getEstimateLineDisplay(line);
      name = display.name;
      spec = display.spec;
      srcBadge = display.isCubicle ? '<span class="src-cubicle">Q</span>' : '';
    }
    const sub = line.qty * line.unitPrice;

    return `<tr ${dragAttrs}>
      <td class="ec-sep no-print">
        <button class="btn-sep" onclick="insertSep('${line.lineId}')" title="下に区切り線を挿入">▶</button>
        <button class="btn-cmt" onclick="insertComment('${line.lineId}')" title="下にコメント行を挿入">💬</button>
        <button class="btn-insert-subtotal" onclick="insertSubtotal('${line.lineId}')" title="小計行を挿入">Σ</button>
      </td>
      <td class="ec-no">${itemNo}</td>
      <td class="ec-name">${srcBadge}${esc(name)}</td>
      <td class="ec-spec">${esc(spec)}</td>
      <td class="ec-price"><input type="text" inputmode="decimal" data-numeric-input value="${line.unitPrice}"
           onchange="onLinePrice('${line.lineId}',this.value)" onfocus="this.select()"></td>
      <td class="ec-qty"><span class="qty-stepper">
        <button type="button" class="qty-step-button no-print" onclick="stepLineQty(event,'${line.lineId}',1)" title="数量を1増やす" aria-label="数量を1増やす">▲</button>
        <input type="number" min="0" step="1" value="${line.qty}"
           onchange="onLineQty('${line.lineId}',this.value)" onfocus="this.select()">
        <button type="button" class="qty-step-button no-print" onclick="stepLineQty(event,'${line.lineId}',-1)" title="数量を1減らす" aria-label="数量を1減らす">▼</button>
      </span></td>
      <td class="ec-subtotal" id="sub-${line.lineId}">${fmtNum(sub)}</td>
      <td class="ec-del no-print">
        <button class="btn btn-danger btn-sm" onclick="removeLine('${line.lineId}')">&times;</button>
      </td>
    </tr>`;
  });
}

function _estTheadHtml() {
  return `<thead><tr>
    <th class="col-sep no-print"></th>
    <th class="col-no">No</th>
    <th class="col-name">品名</th>
    <th class="col-spec">仕様</th>
    <th class="col-price">単価</th>
    <th class="col-qty">数量</th>
    <th class="col-subtotal">金額</th>
    <th class="col-actions no-print"></th>
  </tr></thead>`;
}

// ============================================================
// 印刷用 段組みレイアウト
// ============================================================

const EST_PRINT_SINGLE_ROW_LIMIT = 30; // 単一項目: 1列あたりの表示高さ換算上限
const EST_PRINT_MULTI_ROW_LIMIT = 35;  // 複数項目: 従来の1列上限を維持
// A3横の改修印刷は、ブラウザに途中分断させる前に用紙内へ収まる列へ分ける。
// 明細と社内情報では行の実高が違うため、それぞれ専用の上限を持つ。
const EST_PRINT_RENOVATION_DETAIL_ROW_LIMIT = 40;
const RENOVATION_INTERNAL_ROW_LIMIT = 40;
const RENOVATION_INTERNAL_CONTINUATION_ROW_LIMIT = 40;
const RENOVATION_INTERNAL_TR_ROW_WEIGHT = 7;
// 続きページは見積書ヘッダーが無く、TR比較表も印刷時にかなり圧縮される。
// 実際の印字高さに合わせ、固定5行分ではなく3.5行分として詰める。
const RENOVATION_INTERNAL_CONTINUATION_TR_ROW_WEIGHT = 3.5;

function printUnitHeading(unit, suffix = "") {
  const excluded = !unitIncludedInOverallTotals(unit);
  return `${esc(unit.unitName)}${esc(suffix)}` + (excluded
    ? ` <span class="unit-print-overall-excluded">全体合計対象外</span>`
    : "");
}

function printUnitExclusionBadge(unit) {
  return unitIncludedInOverallTotals(unit)
    ? ""
    : ` <span class="unit-print-overall-excluded">全体合計対象外</span>`;
}

function getEstimatePrintLayout() {
  return localStorage.getItem("ban_estimate_print_layout") === "compact" ? "compact" : "normal";
}

function setEstimatePrintLayout(value) {
  localStorage.setItem("ban_estimate_print_layout", value === "compact" ? "compact" : "normal");
}

// 各4列（A4では2列）を外側の表の1行にまとめる。
// ブラウザの印刷組版が実際の高さで改ページするため、長い理由やヘッダーも考慮される。
// 全体合計をtheadに置き、項目の並び順は左→右→次段を維持する。
function compactEstimatePrintRows(section) {
  const pages = [...section.querySelectorAll(":scope > .est-print-page")];
  if (!pages.length) return;
  const table = document.createElement("table");
  table.className = "est-print-page est-compact-print";
  const head = table.createTHead().insertRow().insertCell();
  const banner = pages[0].querySelector(".global-totals-print");
  if (banner) head.appendChild(banner);
  const body = table.createTBody();
  pages[0].before(table);
  pages.forEach(page => {
    const rowGroup = page.querySelector(".est-print-row");
    if (rowGroup) {
      const row = body.insertRow();
      if (page.classList.contains("has-renovation-print")) row.classList.add("has-renovation-print");
      row.insertCell().appendChild(rowGroup);
    }
    page.remove();
  });
}

function estimatePrintRowWeight(html) {
  if (html.includes('sep-row') || html.includes('comment-row')) return 0.2;
  // 小計と再計算は同じ列にまとめ、2行分の高さを確保する。
  const rows = html.includes('subtotal-second-row') ? 2 : 1;
  const reasons = (html.match(/class="subtotal-reason-text has-reason"/g) || []).length;
  return rows + reasons;
}

function renovationDetailPrintChunks(unit, rowLimit) {
  const rows = _buildLineRows(unit.lines);
  const chunks = [[]];
  const weights = [1]; // 各列の項目名ヘッダー分
  rows.forEach(html => {
    const weight = estimatePrintRowWeight(html);
    let ci = chunks.length - 1;
    if (chunks[ci].length && weights[ci] + weight > rowLimit + 0.01) {
      chunks.push([]);
      weights.push(1);
      ci++;
    }
    chunks[ci].push(html);
    weights[ci] += weight;
  });
  const result = chunks.filter(chunk => chunk.length);
  return result.length ? result : [[]];
}

function renovationPrintColumnPlan(
  unit,
  detailRowLimit,
  internalRowLimit = detailRowLimit,
  continuationInternalRowLimit = internalRowLimit,
  columnsPerPage = 4
) {
  const detailColumns = renovationDetailPrintChunks(unit, detailRowLimit);
  const detailRemainder = detailColumns.length % columnsPerPage;
  const firstPageInternalColumns = detailRemainder === 0 ? 0 : columnsPerPage - detailRemainder;
  const internalColumns = typeof renovationInternalPrintColumns === "function"
    ? renovationInternalPrintColumns(
        unit,
        index => index < firstPageInternalColumns ? internalRowLimit : continuationInternalRowLimit,
        (item, index) => renovationInternalEquipmentRowWeight(
          item,
          index < firstPageInternalColumns
            ? RENOVATION_INTERNAL_TR_ROW_WEIGHT
            : RENOVATION_INTERNAL_CONTINUATION_TR_ROW_WEIGHT
        )
      )
    : [renovationInternalCardHtml(unit)];
  return { detailColumns, internalColumns };
}

// 改修項目は内容量に応じて「明細列＋社内情報列」をそれぞれ1～複数列使う。
// 項目数ではなく実際に印刷する列数でA4/A3を判定する。
function estimatePrintColumnCount(units = currentEstimate.units) {
  const internalRowLimit = RENOVATION_INTERNAL_ROW_LIMIT;
  return units.reduce((count, unit) => {
    if (!unit?.renovation?.enabled) return count + 1;
    const plan = renovationPrintColumnPlan(
      unit,
      EST_PRINT_RENOVATION_DETAIL_ROW_LIMIT,
      internalRowLimit,
      RENOVATION_INTERNAL_CONTINUATION_ROW_LIMIT
    );
    return count + plan.detailColumns.length + plan.internalColumns.length;
  }, 0);
}

// 品名・仕様セルの縮小判定。beforeprint時は画面CSS・画面幅のままなので、
// 紙面幅と印刷用列幅を一時適用してから測定しないと判定がずれる
function _shrinkPrintCells(section, paperW) {
  const pages = section.querySelectorAll(".est-print-page");
  pages.forEach(p => { p.style.width = paperW + "px"; });
  const ms = document.createElement("style");
  ms.textContent =
    ".est-print-page .col-qty{width:26px}.est-print-page .col-price{width:34px}" +
    ".est-print-page .col-subtotal{width:40px}.est-print-page .col-no{width:20px}" +
    ".est-print-page .col-name,.est-print-page .col-spec{width:auto}" +
    ".est-print-page .ec-name,.est-print-page .ec-spec{overflow:hidden;white-space:nowrap}" +
    ".est-print-page .estimate-table tbody td{padding:1px 2px}";
  document.head.appendChild(ms);
  section.querySelectorAll(".est-print-page .ec-name, .est-print-page .ec-spec").forEach(td => {
    td.classList.add("ec-shrink-print");
    let fs = 9; td.style.fontSize = fs + "px";
    while (td.scrollWidth > td.clientWidth && fs > 7) { fs -= 0.5; td.style.fontSize = fs + "px"; }
  });
  ms.remove();
  pages.forEach(p => { p.style.width = ""; });
}

function renderEstimateLinesForPrint() {
  const section = document.getElementById("est-section");
  const empty = document.getElementById("est-empty");
  section.querySelectorAll(".est-col-table, .est-print-page").forEach(el => el.remove());

  if (typeof syncAllRenovationQuoteLines === "function") syncAllRenovationQuoteLines();
  const units = currentEstimate.units;

  // 1ユニット: 従来の1/2列レイアウト + 盤名称ヘッダー追加
  if (units.length === 1) {
    const lines = units[0].lines;
    if (lines.length === 0) return;
    empty.style.display = "none";
    const rowsHtml = _buildLineRows(lines);
    const theadHtml = _estTheadHtml();
    const unitHdrHtml = `<tr class="unit-header-row"><td colspan="8" style="font-weight:bold;font-size:10px;padding:3px 4px;background:#dbeafe;border-top:2px solid #2563eb;border-bottom:1px solid #93c5fd;-webkit-print-color-adjust:exact;print-color-adjust:exact;">${printUnitHeading(units[0])}</td></tr>`;
    const rowWeights = rowsHtml.map(estimatePrintRowWeight);
    const perCol = EST_PRINT_SINGLE_ROW_LIMIT;
    const perPage = perCol * 2;
    section.style.cssText = "display:block; overflow:visible;";
    const pages = [];
    let pageStart = 0;
    while (pageStart < rowsHtml.length) {
      let weightSum = 0, pageEnd = pageStart;
      while (pageEnd < rowsHtml.length && weightSum + rowWeights[pageEnd] <= perPage + 0.01) {
        weightSum += rowWeights[pageEnd]; pageEnd++;
      }
      if (pageEnd === pageStart) pageEnd++;
      pages.push({ start: pageStart, end: pageEnd });
      pageStart = pageEnd;
    }
    const _makeTable = (rows, fullWidth, prependHtml = "") => {
      const tbl = document.createElement("table");
      tbl.className = "estimate-table est-col-table";
      tbl.style.cssText = fullWidth
        ? "width:100%; font-size:9px; border-collapse:collapse; table-layout:fixed;"
        : "flex:0 0 calc(50% - 2px); min-width:0; max-width:calc(50% - 2px); font-size:9px; border-collapse:collapse; table-layout:fixed;";
      tbl.innerHTML = theadHtml + "<tbody>" + prependHtml + rows.join("") + "</tbody>";
      tbl.querySelectorAll(".col-sep,.col-actions,.ec-sep,.ec-del").forEach(el => el.remove());
      tbl.querySelectorAll(".sep-row td[colspan]").forEach(td => td.setAttribute("colspan", "6"));
      tbl.querySelectorAll(".comment-row td[colspan]").forEach(td => td.setAttribute("colspan", "6"));
      tbl.querySelectorAll(".unit-header-row td[colspan]").forEach(td => td.setAttribute("colspan", "6"));
      return tbl;
    };
    // 改修は明細列を先に、社内計算情報列を後に並べる。
    // 3列以上必要な場合はA3横（4列枠）へ自動切替する。
    if (units[0]?.renovation?.enabled && typeof renovationInternalCardHtml === "function") {
      const plan = renovationPrintColumnPlan(
        units[0],
        EST_PRINT_RENOVATION_DETAIL_ROW_LIMIT,
        RENOVATION_INTERNAL_ROW_LIMIT,
        RENOVATION_INTERNAL_CONTINUATION_ROW_LIMIT
      );
      const slots = [
        ...plan.detailColumns.map((rows, index) => ({ type: "detail", rows, index })),
        ...plan.internalColumns.map((html, index) => ({ type: "internal", html, index })),
      ];
      const columnsPerPage = slots.length <= 2 ? 2 : 4;
      for (let start = 0, pageIndex = 0; start < slots.length; start += columnsPerPage, pageIndex++) {
        const pageDiv = document.createElement("div");
        pageDiv.className = "est-print-page renovation-print-columns has-renovation-print";
        if (!unitIncludedInOverallTotals(units[0])) pageDiv.classList.add("unit-print-excluded");
        pageDiv.style.cssText = `display:grid;grid-template-columns:repeat(${columnsPerPage},minmax(0,1fr));gap:2px;align-items:start;`;
        if (pageIndex > 0) pageDiv.style.pageBreakBefore = "always";
        slots.slice(start, start + columnsPerPage).forEach(slot => {
          if (slot.type === "detail") {
            const heading = `<tr class="unit-header-row"><td colspan="8" style="font-weight:bold;font-size:10px;padding:3px 4px;background:#dbeafe;border-top:2px solid #2563eb;border-bottom:1px solid #93c5fd;-webkit-print-color-adjust:exact;print-color-adjust:exact;">${printUnitHeading(units[0], slot.index ? "（続き）" : "")}</td></tr>`;
            pageDiv.appendChild(_makeTable(slot.rows, true, heading));
          } else {
            const internalCol = document.createElement("div");
            internalCol.className = "renovation-internal-print-column";
            internalCol.style.cssText = "width:100%;max-width:none;min-width:0;";
            internalCol.innerHTML = `<div class="renovation-internal-print-title">社内用・改修計算情報${slot.index ? "（続き）" : ""}${printUnitExclusionBadge(units[0])}</div>${slot.html}`;
            pageDiv.appendChild(internalCol);
          }
        });
        section.insertBefore(pageDiv, empty);
      }
      _shrinkPrintCells(section, slots.length >= 3 ? 1527 : 733);
      return;
    }
    for (let p = 0; p < pages.length; p++) {
      const rowsSlice = rowsHtml.slice(pages[p].start, pages[p].end);
      const weightsSlice = rowWeights.slice(pages[p].start, pages[p].end);
      const wTotal = weightsSlice.reduce((a, b) => a + b, 0);
      const pageDiv = document.createElement("div");
      pageDiv.className = "est-print-page";
      if (!unitIncludedInOverallTotals(units[0])) pageDiv.classList.add("unit-print-excluded");
      pageDiv.style.cssText = "display:flex; flex-wrap:wrap; gap:2px; align-items:flex-start;";
      if (p > 0) pageDiv.style.pageBreakBefore = "always";
      let firstTable = true;
      if (wTotal <= perCol + 0.01) {
        // 通常の1項目も、複数項目と同じ半幅で左側へ配置する。
        pageDiv.appendChild(_makeTable(rowsSlice, false, p === 0 ? unitHdrHtml : ""));
      } else {
        let leftWeight = 0, splitIdx = 0;
        for (let i = 0; i < rowsSlice.length; i++) {
          if (leftWeight + weightsSlice[i] > perCol + 0.01) break;
          leftWeight += weightsSlice[i]; splitIdx = i + 1;
        }
        [rowsSlice.slice(0, splitIdx), rowsSlice.slice(splitIdx)].forEach(chunk => {
          if (chunk.length === 0) return;
          pageDiv.appendChild(_makeTable(chunk, false, p === 0 && firstTable ? unitHdrHtml : ""));
          firstTable = false;
        });
      }
      section.insertBefore(pageDiv, empty);
    }
    _shrinkPrintCells(section, 733); // A4縦の印字幅194mm ≈ 733px
    return;
  }

  // 複数ユニット: 新聞コラムフロー（行が溢れたら右の列へ）
  empty.style.display = "none";
  section.style.cssText = "display:block; overflow:visible;";
  const theadHtml = _estTheadHtml();
  const perCol = EST_PRINT_MULTI_ROW_LIMIT;
  const printColumnCount = estimatePrintColumnCount(units);
  const numCols = printColumnCount <= 2 ? 2 : 4;
  const colW = `calc(${(100 / numCols).toFixed(4)}% - 2px)`;

  // 全体合計を計算
  let gList = 0, gNet = 0;
  for (const u of units) {
    if (!unitIncludedInOverallTotals(u)) continue;
    const unitPricing = calcUnitPricing(u);
    gList += unitPricing.list; gNet += unitPricing.net;
  }
  const includedUnitCount = units.filter(unitIncludedInOverallTotals).length;

  // ハイブリッド方式: 各ユニットは必ず列の先頭から開始（1ユニット=1列）
  // ユニット内で行数が列上限を超えたら右の列に流れる（新聞フロー）
  const pages = [];
  let curCols = Array.from({length: numCols}, () => []);
  let colWeights = Array(numCols).fill(0);
  let ci = 0;

  function advanceCol() {
    ci++;
    if (ci >= numCols) {
      pages.push(curCols);
      curCols = Array.from({length: numCols}, () => []);
      colWeights = Array(numCols).fill(0);
      ci = 0;
    }
  }

  function addSlot(slot) {
    if (colWeights[ci] + slot.weight > perCol + 0.01 && colWeights[ci] > 0) advanceCol();
    curCols[ci].push(slot);
    colWeights[ci] += slot.weight;
  }

  for (let ui = 0; ui < units.length; ui++) {
    const u = units[ui];
    const excludedFromOverall = !unitIncludedInOverallTotals(u);
    const rowsHtml = _buildLineRows(u.lines);
    const unitPricing = calcUnitPricing(u);
    const raw = unitPricing.raw;
    const listP = unitPricing.list;
    const netP = unitPricing.net;

    // 改修は「明細（必要列数）」の後に「社内情報（必要列数）」を連続配置する。
    if (u?.renovation?.enabled && typeof renovationInternalCardHtml === "function") {
      const plan = renovationPrintColumnPlan(
        u,
        EST_PRINT_RENOVATION_DETAIL_ROW_LIMIT,
        RENOVATION_INTERNAL_ROW_LIMIT,
        RENOVATION_INTERNAL_CONTINUATION_ROW_LIMIT,
        numCols
      );
      const requiredColumns = plan.detailColumns.length + plan.internalColumns.length;
      const hasPageContent = curCols.some(column => column.length > 0);
      if (hasPageContent && (colWeights[ci] > 0 || requiredColumns > numCols - ci)) {
        pages.push(curCols);
        curCols = Array.from({length: numCols}, () => []);
        colWeights = Array(numCols).fill(0);
        ci = 0;
      }
      plan.detailColumns.forEach((rows, detailIndex) => {
        curCols[ci].push({
          type: 'row',
          html: `<tr class="unit-header-row"><td colspan="8" style="font-weight:bold;font-size:10px;padding:3px 4px;background:#dbeafe;border-top:2px solid #2563eb;border-bottom:1px solid #93c5fd;-webkit-print-color-adjust:exact;print-color-adjust:exact;">${printUnitHeading(u, detailIndex ? "（続き）" : "")}</td></tr>`,
          excludedFromOverall,
          weight: 1.0
        });
        colWeights[ci] += 1.0;
        rows.forEach(h => {
          const w = estimatePrintRowWeight(h);
          curCols[ci].push({ type: 'row', html: h, excludedFromOverall, weight: w });
          colWeights[ci] += w;
        });
        if (detailIndex === plan.detailColumns.length - 1) {
          curCols[ci].push({
            type: 'footer', raw, listP, netP,
            excludedFromOverall,
            rawLabel: "社内原価合計",
            listLabel: "採用定価",
            netLabel: "提出NET",
            listRate: unitPricing.quoteMethodLabel,
            netRate: "自動算出",
          });
          colWeights[ci] += 4.5;
        }
        advanceCol();
      });
      plan.internalColumns.forEach((html, internalIndex) => {
        curCols[ci].push({ type: 'renovation-internal-html', html, index: internalIndex, excludedFromOverall, weight: perCol });
        colWeights[ci] = perCol;
        if (internalIndex < plan.internalColumns.length - 1 || ui < units.length - 1) advanceCol();
      });
      continue;
    }

    // ユニットヘッダー
    addSlot({
      type: 'row',
      html: `<tr class="unit-header-row"><td colspan="8" style="font-weight:bold;font-size:10px;padding:3px 4px;background:#dbeafe;border-top:2px solid #2563eb;border-bottom:1px solid #93c5fd;-webkit-print-color-adjust:exact;print-color-adjust:exact;">${printUnitHeading(u)}</td></tr>`,
      excludedFromOverall,
      weight: 1.0
    });

    // 明細行（列が溢れたら右へ）
    for (const h of rowsHtml) {
      const w = estimatePrintRowWeight(h);
      addSlot({ type: 'row', html: h, excludedFromOverall, weight: w });
    }

    // フッターは独立divとして保存（テーブル行にしない）
    const fw = 3.5;
    if (colWeights[ci] + fw > perCol + 0.01 && colWeights[ci] > 0) advanceCol();
    curCols[ci].push({
      type: 'footer', raw, listP, netP,
      excludedFromOverall,
      rawLabel: unitPricing.isRenovation ? "社内原価合計" : "積算合計",
      listLabel: unitPricing.isRenovation ? "採用定価" : "定価",
      netLabel: unitPricing.isRenovation ? "提出NET" : "NET",
      listRate: unitPricing.isRenovation ? unitPricing.rateLabel : `×${u.listRate}`,
      netRate: unitPricing.isRenovation ? "自動算出" : `×${u.netRate}`,
    });
    colWeights[ci] += fw;

    // 次のユニットは必ず次の列の先頭から始める
    if (ui < units.length - 1) advanceCol();
  }
  if (curCols.some(c => c.length > 0)) pages.push(curCols);

  // ページHTMLを生成
  for (let p = 0; p < pages.length; p++) {
    const page = pages[p];
    const pageDiv = document.createElement("div");
    pageDiv.className = "est-print-page";
    if (page.some(column => column.some(slot => slot.type === "renovation-internal-html"))) {
      pageDiv.classList.add("has-renovation-print");
    }
    if (p > 0) pageDiv.style.pageBreakBefore = "always";

    // 全体合計バナー
    const gBanner = document.createElement("div");
    gBanner.className = "global-totals-print";
    gBanner.style.cssText = "display:flex;gap:32px;font-size:12px;font-weight:bold;padding:6px 12px;border:2px solid #1e3a5f;background:#1e3a5f;color:#fff;margin-bottom:5px;-webkit-print-color-adjust:exact;print-color-adjust:exact;";
    gBanner.innerHTML = `<span>対象 ${includedUnitCount}/${units.length}項目</span><span>定価合計: <span style="font-size:14px;">${fmtNum(gList)}</span> 円</span><span style="color:#fde68a;">NET合計: <span style="font-size:14px;">${fmtNum(gNet)}</span> 円</span>`;
    pageDiv.appendChild(gBanner);

    // 列グリッド
    const colsDiv = document.createElement("div");
    colsDiv.className = "est-print-row";
    colsDiv.style.cssText = "display:flex;width:100%;gap:2px;align-items:flex-start;";

    for (let c = 0; c < numCols; c++) {
      const colSlots = page[c] || [];

      // 列コンテナ（table + footerを縦に並べる）
      const colContainer = document.createElement("div");
      colContainer.style.cssText = `flex:0 0 ${colW};min-width:0;max-width:${colW};display:flex;flex-direction:column;`;
      if (colSlots.length && colSlots.every(slot => slot.excludedFromOverall)) {
        colContainer.classList.add("unit-print-excluded");
      }

      // rowスロットをまとめてtableに、footerスロットはdivに
      let rowBuf = [];
      const flushRows = () => {
        if (rowBuf.length === 0) return;
        const tbl = document.createElement("table");
        tbl.className = "estimate-table est-col-table";
        tbl.style.cssText = "width:100%;font-size:9px;border-collapse:collapse;table-layout:fixed;";
        tbl.innerHTML = theadHtml + "<tbody>" + rowBuf.join("") + "</tbody>";
        tbl.querySelectorAll(".col-sep,.col-actions,.ec-sep,.ec-del").forEach(el => el.remove());
        tbl.querySelectorAll(".sep-row td[colspan],.comment-row td[colspan],.unit-header-row td[colspan]").forEach(td => td.setAttribute("colspan", "6"));
        colContainer.appendChild(tbl);
        rowBuf = [];
      };

      for (const slot of colSlots) {
        if (slot.type === 'footer') {
          flushRows();
          const fd = document.createElement("div");
          fd.style.cssText = "border:1.5px solid #1a365d;margin-top:2px;font-size:8px;-webkit-print-color-adjust:exact;print-color-adjust:exact;";
          fd.innerHTML =
            `<div style="display:flex;justify-content:space-between;align-items:center;padding:2px 5px;background:#f7fafc;border-bottom:1px solid #e2e8f0;">` +
              `<span style="font-weight:700;color:#2d3748;">${esc(slot.rawLabel || "積算合計")}</span>` +
              `<span style="font-weight:700;color:#1a365d;">${fmtNum(slot.raw)}</span>` +
            `</div>` +
            `<div style="display:flex;justify-content:space-between;align-items:center;padding:2px 5px;background:#f7fafc;border-bottom:1px solid #e2e8f0;">` +
              `<span style="min-width:0;font-weight:700;color:#2d3748;">${esc(slot.listLabel || "定価")}<small style="font-weight:normal;color:#888;"> ${esc(slot.listRate)}</small></span>` +
              `<span style="font-weight:700;color:#1a365d;">${fmtNum(slot.listP)}</span>` +
            `</div>` +
            `<div style="display:flex;justify-content:space-between;align-items:center;padding:3px 5px;background:#e8f5e9;">` +
              `<span style="min-width:0;font-weight:700;color:#276749;">${esc(slot.netLabel || "NET")}<small style="font-weight:normal;color:#276749;"> ${esc(slot.netRate)}</small></span>` +
              `<span style="font-weight:700;font-size:9px;color:#276749;">${fmtNum(slot.netP)}</span>` +
            `</div>`;
          colContainer.appendChild(fd);
        } else if (slot.type === 'renovation-internal' || slot.type === 'renovation-internal-html') {
          flushRows();
          const internal = document.createElement("div");
          internal.className = "renovation-internal-print-column";
          const internalHtml = slot.type === 'renovation-internal-html' ? slot.html : renovationInternalCardHtml(slot.unit);
          internal.innerHTML = `<div class="renovation-internal-print-title">社内用・改修計算情報${slot.index ? "（続き）" : ""}${slot.excludedFromOverall ? ` <span class="unit-print-overall-excluded">全体合計対象外</span>` : ""}</div>${internalHtml}`;
          colContainer.appendChild(internal);
        } else {
          rowBuf.push(slot.html);
        }
      }
      flushRows();
      colsDiv.appendChild(colContainer);
    }
    pageDiv.appendChild(colsDiv);
    section.insertBefore(pageDiv, empty);
  }

  if (getEstimatePrintLayout() === "compact") compactEstimatePrintRows(section);
  _shrinkPrintCells(section, printColumnCount >= 3 ? 1527 : 733); // A3横404mm≈1527px / A4縦194mm≈733px
}

function fitPrintToOnePage() {
  // 1ページ縮小を無効化 — 収まらない場合はCSSのpage-breakで次ページへ流す
}

function clearPrintFit() {
  const container = document.querySelector(".main-container");
  if (container.dataset.printScaled) {
    container.style.transform = "";
    container.style.transformOrigin = "";
    container.style.width = "";
    delete container.dataset.printScaled;
  }
  const section = document.getElementById("est-section");
  section.style.cssText = "";
}

window.addEventListener("beforeprint", () => {
  if (isSummaryMode) {
    return;
  }
  renderEstimateLinesForPrint();
  fitPrintToOnePage();
  // 実印刷列が3列以上ならA3横向きを適用（改修は社内情報を含めて2列）。
  if (estimatePrintColumnCount() >= 3) {
    const ps = document.createElement("style");
    ps.id = "print-page-size-override";
    ps.textContent = "@page { size: A3 landscape; margin: 8mm; }";
    document.head.appendChild(ps);
  }
  // 複数ユニット印刷時は totals-section と notes-section を非表示
  if (currentEstimate.units.length > 1) {
    const ts = document.querySelector(".totals-section");
    const ns = document.querySelector(".notes-section");
    if (ts) ts.dataset.printHidden = "1", ts.style.display = "none";
    if (ns) ns.dataset.printHidden = "1", ns.style.display = "none";
  }
  // 備考: textareaを非表示にし、全文表示用のdivを挿入（1ユニットのみ）
  if (currentEstimate.units.length === 1) {
    const ta = document.getElementById("notes-textarea");
    if (ta && ta.value) {
      ta.style.display = "none";
      const div = document.createElement("div");
      div.id = "notes-print-div";
      div.style.cssText = "font-size:7px; white-space:pre-wrap; word-break:break-all; border:1px solid #cbd5e0; border-radius:3px; padding:3px 5px; font-family:inherit; line-height:1.2;";
      div.textContent = ta.value;
      ta.parentNode.insertBefore(div, ta.nextSibling);
    }
  }
});
window.addEventListener("afterprint", () => {
  if (isSummaryMode) {
    return;
  }
  // A3ページサイズ overrideを削除
  const ps = document.getElementById("print-page-size-override");
  if (ps) ps.remove();
  // 非表示にしたセクションを復帰
  document.querySelectorAll("[data-print-hidden]").forEach(el => {
    el.style.display = "";
    delete el.dataset.printHidden;
  });
  clearPrintFit();
  renderEstimateLines();
  // 備考: 印刷用divを削除してtextareaを復帰
  const div = document.getElementById("notes-print-div");
  if (div) div.remove();
  const ta = document.getElementById("notes-textarea");
  if (ta) ta.style.display = "";
});

// ============================================================
// 見積作成 - 行操作
// ============================================================

function _findLineAnyUnit(lineId) {
  for (const u of currentEstimate.units) {
    const l = u.lines.find(x => x.lineId === lineId);
    if (l) return l;
  }
  return null;
}

function onLineQty(lineId, val) {
  const l = _findLineAnyUnit(lineId);
  if (!l) return;
  if (l.renovationGenerated) { showToast("改修タブで数量を編集してください"); return; }
  l.qty = Math.max(0, parseInt(val) || 0);
  const el = document.getElementById("sub-" + lineId);
  if (el) el.textContent = fmtNum(l.qty * l.unitPrice);
  renderTotals();
}

function stepLineQty(event, lineId, delta) {
  event.preventDefault();
  event.stopPropagation();
  const line = _findLineAnyUnit(lineId);
  if (!line || line.renovationGenerated) return;
  const next = Math.max(0, (parseInt(line.qty, 10) || 0) + delta);
  const input = event.currentTarget.closest(".qty-stepper")?.querySelector("input");
  if (input) input.value = next;
  onLineQty(lineId, next);
}

function onLinePrice(lineId, val) {
  const l = _findLineAnyUnit(lineId);
  if (!l) return;
  if (l.renovationGenerated) { showToast("改修タブで金額を編集してください"); return; }
  l.unitPrice = parseFloat(val) || 0;
  const el = document.getElementById("sub-" + lineId);
  if (el) el.textContent = fmtNum(l.qty * l.unitPrice);
  renderTotals();
}

function onLineNote(lineId, val) {
  const l = _findLineAnyUnit(lineId);
  if (l) l.lineNote = val;
}

function removeLine(lineId) {
  for (const u of currentEstimate.units) {
    const idx = u.lines.findIndex(x => x.lineId === lineId);
    if (idx >= 0) {
      if (u.lines[idx].renovationGenerated) {
        if (typeof removeRenovationAuxiliaryFromEstimate === "function" && removeRenovationAuxiliaryFromEstimate(lineId)) break;
        showToast("機器・金額の明細は改修タブで編集してください");
        return;
      }
      u.lines.splice(idx, 1); break;
    }
  }
  rebuildClickCounts();
  updateAddedCount();
  updateCubicleAddedCount();
  refreshCatalogSelectionStyles();
  if (document.getElementById("tab-estimate")?.classList.contains("active")) renderEstimateLines();
  renderTotals();
}

function rebuildClickCounts() {
  masterClickCounts = {};
  customClickCounts = {};
  for (const unit of currentEstimate.units) {
    for (const line of unit.lines) {
      if (line.type === "item" && line.masterItemId) {
        masterClickCounts[line.masterItemId] = (masterClickCounts[line.masterItemId] || 0) + 1;
      }
      if (line.type === "custom") {
        const key = line.customSelectionKey || inferCustomSelectionKey(line);
        if (key) {
          line.customSelectionKey = key;
          customClickCounts[key] = (customClickCounts[key] || 0) + 1;
        }
      }
    }
  }
  refreshCatalogSelectionStyles();
}

function inferCustomSelectionKey(line) {
  const spec = line.spec || "";
  if (line.name === "P-BOX") {
    const type = ["屋外(SUS,扉付)", "屋内(扉付)", "屋外(扉付)", "屋外(SUS)", "屋内", "屋外"]
      .find(value => spec.endsWith(" " + value));
    return type ? "pbox:" + type : "";
  }
  if (line.name === "ダクト") {
    const type = ["屋外(SUS,蓋付)", "屋内(蓋付)", "屋外(蓋付)", "屋外(SUS)", "屋内", "屋外"]
      .find(value => spec.endsWith(" " + value));
    return type ? "duct:" + type : "";
  }
  if (["架台(L枠のみ)", "架台(L枠のみ,SUS)", "架台(L枠+プレート)", "架台(L枠+プレート,SUS)",
       "ベース(H50)", "ベース(H50,SUS)", "ベース(H100)", "ベース(H100,SUS)"].includes(line.name)) {
    return "frame:" + line.name;
  }
  if (line.name === "防油トレー") return "tray:防油トレー";
  if (["片扉", "両扉", "窓", "カップリング"].includes(line.name)) return "option:" + line.name;
  if (["ポール取付", "コン柱取付", "スタンド", "ルーバー"].includes(line.name)) return "option2:" + line.name;
  if (["上部ダクト", "下部ダクト", "自立"].includes(line.name)) return "quick:" + line.name;
  if (line.name === "SUS差額" && spec) return "sus-diff:" + spec;
  return "";
}

function insertSep(afterLineId) {
  const target = _findLineAnyUnit(afterLineId);
  if (target?.renovationGenerated && typeof addRenovationAuxiliaryFromEstimate === "function") {
    if (addRenovationAuxiliaryFromEstimate(afterLineId, "sep")) {
      renderEstimateLines();
      renderCatalogEstimatePanels({ preserveScroll: true });
      return;
    }
  }
  for (const u of currentEstimate.units) {
    const idx = u.lines.findIndex(x => x.lineId === afterLineId);
    if (idx >= 0) { u.lines.splice(idx + 1, 0, { type: "sep", lineId: genId() }); break; }
  }
  renderEstimateLines();
  renderCatalogEstimatePanels({ preserveScroll: true });
}

function insertComment(afterLineId) {
  const target = _findLineAnyUnit(afterLineId);
  if (target?.renovationGenerated && typeof addRenovationAuxiliaryFromEstimate === "function") {
    const addedLineId = addRenovationAuxiliaryFromEstimate(afterLineId, "comment");
    if (addedLineId) {
      renderEstimateLines();
      renderCatalogEstimatePanels({ preserveScroll: true });
      return;
    }
  }
  for (const u of currentEstimate.units) {
    const idx = u.lines.findIndex(x => x.lineId === afterLineId);
    if (idx >= 0) { u.lines.splice(idx + 1, 0, { type: "comment", lineId: genId(), text: "" }); break; }
  }
  renderEstimateLines();
  renderCatalogEstimatePanels({ preserveScroll: true });
}

function onCommentText(lineId, val) {
  const line = _findLineAnyUnit(lineId);
  if (!line) return;
  if (line.renovationGenerated && typeof updateRenovationAuxiliaryFromEstimate === "function") {
    updateRenovationAuxiliaryFromEstimate(lineId, val);
    return;
  }
  line.text = val;
}

function insertSubtotal(afterLineId) {
  for (const u of currentEstimate.units) {
    const idx = u.lines.findIndex(x => x.lineId === afterLineId);
    if (idx >= 0) {
      u.lines.splice(idx + 1, 0, { type: "subtotal", lineId: genId(), rate: 1.0, label: "" });
      break;
    }
  }
  renderEstimateLines();
  renderTotals();
  renderCatalogEstimatePanels({ preserveScroll: true });
}

function calcSubtotal(lines, subtotalIndex) {
  let sum = 0;
  for (let i = subtotalIndex - 1; i >= 0; i--) {
    if (lines[i].type === "subtotal") break;
    if (lines[i].type === "item" || lines[i].type === "custom") {
      sum += lines[i].qty * lines[i].unitPrice;
    }
  }
  return sum;
}

function subtotalRate(value) {
  if (value === null || value === undefined || String(value).trim() === "") return 1;
  const rate = Number(value);
  return Number.isFinite(rate) && rate >= 0 ? rate : 1;
}

function hasSubtotalMultiplier(line) {
  return line.secondRate !== undefined && line.secondRate !== null;
}

function calcSubtotalResult(subtotal, line) {
  const first = Math.ceil(subtotal * subtotalRate(line.rate));
  return hasSubtotalMultiplier(line) ? Math.ceil(first * subtotalRate(line.secondRate)) : first;
}

function buildSubtotalRows(line, subtotal, actions, dragAttrs = "") {
  const first = Math.ceil(subtotal * subtotalRate(line.rate));
  const hasSecond = hasSubtotalMultiplier(line);
  const baseCell = (amount, field, label) => {
    const reason = String(line[field] || "");
    return `<td class="subtotal-base-cell" colspan="2">
      <div class="subtotal-base-content">
        <input type="text" class="subtotal-reason-input no-print" aria-label="${label}" placeholder="理由（任意）" value="${escAttr(reason)}"
          oninput="onSubtotalReason('${line.lineId}',this.value,'${field}')">
        <span class="subtotal-reason-text${reason.trim() ? ' has-reason' : ''}">${esc(reason)}</span>
        <span class="subtotal-sum">${fmtNum(amount)}</span>
      </div>
    </td>`;
  };
  const rateCell = (field, label) => {
    const rate = subtotalRate(line[field]);
    return `<span class="subtotal-rate-input">&times;<input type="text" inputmode="decimal" data-numeric-input aria-label="${label}" value="${rate}"
      onchange="onSubtotalRate('${line.lineId}',this.value,'${field}')"></span><span class="subtotal-rate-text" style="display:none">&times; ${rate}</span>`;
  };
  const addButton = hasSecond ? "" : `<button type="button" class="btn-insert-subtotal subtotal-more" onclick="addSubtotalMultiplier('${line.lineId}')" aria-label="再計算を追加" title="小計の計算結果に倍率を掛ける">Σ</button>`;
  let html = `<tr class="subtotal-row" data-subtotal-id="${esc(line.lineId)}" data-subtotal-stage="first" ${dragAttrs}>
    <td class="ec-sep no-print">${addButton}</td><td class="subtotal-label">小計</td>
    ${baseCell(subtotal, 'rateReason', '小計の倍率を掛けた理由')}
    <td class="subtotal-rate-cell">${rateCell('rate', '小計の倍率')}</td>
    <td class="subtotal-eq">=</td><td class="subtotal-value">${fmtNum(first)}</td>
    <td class="ec-del no-print"><div class="subtotal-actions">${actions}</div></td>
  </tr>`;
  if (hasSecond) {
    html += `<tr class="subtotal-row subtotal-second-row" data-subtotal-id="${esc(line.lineId)}" data-subtotal-stage="second">
      <td class="ec-sep no-print"></td><td class="subtotal-label">再計算</td>
      ${baseCell(first, 'secondRateReason', '2段目の倍率を掛けた理由')}
      <td class="subtotal-rate-cell">${rateCell('secondRate', '小計の結果に掛ける倍率')}</td>
      <td class="subtotal-eq">=</td><td class="subtotal-value">${fmtNum(calcSubtotalResult(subtotal, line))}</td>
      <td class="ec-del no-print"><button type="button" class="btn btn-secondary btn-sm" onclick="removeSubtotalMultiplier('${line.lineId}')" title="2段目の倍率だけを解除">解除</button></td>
    </tr>`;
  }
  return html;
}

function refreshSubtotalViews() {
  if (document.getElementById("tab-estimate")?.classList.contains("active")) renderEstimateLines();
  renderTotals();
  renderCatalogEstimatePanels();
}

function refreshSubtotalAmounts() {
  const amounts = new Map();
  for (const unit of currentEstimate.units) {
    unit.lines.forEach((line, index) => {
      if (line.type !== "subtotal") return;
      const base = calcSubtotal(unit.lines, index);
      amounts.set(line.lineId, {
        base,
        first: Math.ceil(base * subtotalRate(line.rate)),
        final: calcSubtotalResult(base, line),
      });
    });
  }
  document.querySelectorAll("[data-subtotal-id]").forEach(row => {
    const amount = amounts.get(row.dataset.subtotalId);
    if (!amount) return;
    const second = row.dataset.subtotalStage === "second";
    row.querySelector(".subtotal-sum").textContent = fmtNum(second ? amount.first : amount.base);
    row.querySelector(".subtotal-value").textContent = fmtNum(second ? amount.final : amount.first);
  });
}

function onSubtotalRate(lineId, val, field = "rate") {
  if (field !== "rate" && field !== "secondRate") return;
  const line = _findLineAnyUnit(lineId);
  if (!line || line.type !== "subtotal") return;
  line[field] = subtotalRate(val);
  refreshSubtotalViews();
}

function onSubtotalReason(lineId, value, field) {
  if (field !== "rateReason" && field !== "secondRateReason") return;
  const line = _findLineAnyUnit(lineId);
  if (!line || line.type !== "subtotal") return;
  line[field] = value;
  const stage = field === "rateReason" ? "first" : "second";
  document.querySelectorAll("[data-subtotal-id]").forEach(row => {
    if (row.dataset.subtotalId !== lineId || row.dataset.subtotalStage !== stage) return;
    const input = row.querySelector(".subtotal-reason-input");
    if (input && input.value !== value) input.value = value;
    const text = row.querySelector(".subtotal-reason-text");
    text.textContent = value;
    text.classList.toggle("has-reason", Boolean(value.trim()));
  });
}

function addSubtotalMultiplier(lineId) {
  const line = _findLineAnyUnit(lineId);
  if (!line || line.type !== "subtotal" || hasSubtotalMultiplier(line)) return;
  line.secondRate = 1;
  refreshSubtotalViews();
}

function removeSubtotalMultiplier(lineId) {
  const line = _findLineAnyUnit(lineId);
  if (!line || line.type !== "subtotal") return;
  delete line.secondRate;
  refreshSubtotalViews();
}

// ============================================================
// 見積作成 - ドラッグ&ドロップ並べ替え
// ============================================================

let _dragLineId = null;
let _lineDragScrollContainer = null;
let _lineDragScrollX = 0;
let _lineDragScrollY = 0;
let _lineDragScrollFrame = null;
let _lineDragHoverRow = null;
let _lineDragHoverSide = "";
let _lineDragPreview = null;

// 集計表用ドラッグ＆ドロップ
let _summaryDragIdx = null;
let _summaryRows = [];
let _summaryEstimateIds = [];
let _summaryNotes = "";

function onLineDragStart(e, lineId) {
  _dragLineId = lineId;
  e.dataTransfer.effectAllowed = "copyMove";
  e.dataTransfer.setData("text/plain", lineId);
  const row = e.target.closest("tr");
  if (row) {
    const label = row.querySelector(".ec-name")?.textContent?.trim()
      || (row.classList.contains("subtotal-row") ? "小計" : "行を移動");
    const preview = document.createElement("div");
    preview.className = "line-drag-preview";
    preview.textContent = label;
    document.body.appendChild(preview);
    _lineDragPreview = preview;
    e.dataTransfer.setDragImage(preview, 14, 14);
  }
  requestAnimationFrame(() => {
    if (row) row.classList.add("dragging");
  });
}

function onLineDragOver(e) {
  e.preventDefault();
  e.dataTransfer.dropEffect = "move";
  _updateLineDragAutoScroll(e);
  const row = e.target.closest("tr");
  if (!row || !row.dataset.lineId) return;
  // 挿入位置を上半分/下半分で判定
  const rect = row.getBoundingClientRect();
  const midY = rect.top + rect.height / 2;
  const side = e.clientY < midY ? "top" : "bottom";
  if (row === _lineDragHoverRow && side === _lineDragHoverSide) return;
  if (_lineDragHoverRow) _lineDragHoverRow.classList.remove("drag-over-top", "drag-over-bottom");
  row.classList.add(side === "top" ? "drag-over-top" : "drag-over-bottom");
  _lineDragHoverRow = row;
  _lineDragHoverSide = side;
}

/** 画面端へドラッグした時、項目間は左右・ページは上下へ自動スクロールする */
function _updateLineDragAutoScroll(e) {
  const container = e.target.closest(".multi-unit-container");
  if (!container) {
    _lineDragScrollX = 0;
    _lineDragScrollY = 0;
    return;
  }
  const rect = container.getBoundingClientRect();
  const edgeX = Math.min(150, rect.width * 0.2);
  const edgeY = Math.min(130, window.innerHeight * 0.18);
  const maxX = 42;
  const maxY = 34;
  let speedX = 0;
  let speedY = 0;
  if (e.clientX < rect.left + edgeX) {
    speedX = -Math.ceil(maxX * (rect.left + edgeX - e.clientX) / edgeX);
  } else if (e.clientX > rect.right - edgeX) {
    speedX = Math.ceil(maxX * (e.clientX - (rect.right - edgeX)) / edgeX);
  }
  if (e.clientY < edgeY) {
    speedY = -Math.ceil(maxY * (edgeY - e.clientY) / edgeY);
  } else if (e.clientY > window.innerHeight - edgeY) {
    speedY = Math.ceil(maxY * (e.clientY - (window.innerHeight - edgeY)) / edgeY);
  }
  _lineDragScrollContainer = container;
  _lineDragScrollX = speedX;
  _lineDragScrollY = speedY;
  if ((speedX || speedY) && !_lineDragScrollFrame) {
    _lineDragScrollFrame = requestAnimationFrame(_stepLineDragAutoScroll);
  }
}

function _stepLineDragAutoScroll() {
  _lineDragScrollFrame = null;
  if (!_dragLineId || !_lineDragScrollContainer || (!_lineDragScrollX && !_lineDragScrollY)) return;
  if (_lineDragScrollX) _lineDragScrollContainer.scrollLeft += _lineDragScrollX;
  if (_lineDragScrollY) window.scrollBy(0, _lineDragScrollY);
  if (_lineDragScrollX || _lineDragScrollY) {
    _lineDragScrollFrame = requestAnimationFrame(_stepLineDragAutoScroll);
  }
}

function onLineDragLeave(e) {
  const row = e.target.closest("tr");
  if (!row || (e.relatedTarget instanceof Node && row.contains(e.relatedTarget))) return;
  if (row === _lineDragHoverRow) {
    row.classList.remove("drag-over-top", "drag-over-bottom");
    _lineDragHoverRow = null;
    _lineDragHoverSide = "";
  }
}

/** 空ユニットへのドロップ: 行が1つも無いユニットにもコピーできるようにする */
function onLineDropToUnit(e, unitIdx) {
  e.preventDefault();
  const srcId = _dragLineId;
  if (!srcId) { _clearDragStyles(); return; }
  let srcUnitIdx = -1, srcLineIdx = -1;
  for (let ui = 0; ui < currentEstimate.units.length; ui++) {
    const si = currentEstimate.units[ui].lines.findIndex(x => x.lineId === srcId);
    if (si >= 0) { srcUnitIdx = ui; srcLineIdx = si; break; }
  }
  if (srcUnitIdx < 0 || srcUnitIdx === unitIdx) { _clearDragStyles(); return; }
  // 異なるユニット: コピー（元は残す）— onLineDropと同じ扱い
  const copy = JSON.parse(JSON.stringify(currentEstimate.units[srcUnitIdx].lines[srcLineIdx]));
  copy.lineId = genId();
  currentEstimate.units[unitIdx].lines.push(copy);
  rebuildClickCounts();
  updateAddedCount();
  updateCubicleAddedCount();
  _clearDragStyles();
  renderEstimateLines();
  renderTotals();
}

function onLineDrop(e, targetLineId) {
  e.preventDefault();
  const srcId = _dragLineId;
  if (!srcId || srcId === targetLineId) { _clearDragStyles(); return; }

  // どのユニットにsrc/tgtがあるか全ユニットを検索
  let srcUnitIdx = -1, srcLineIdx = -1;
  let tgtUnitIdx = -1;
  for (let ui = 0; ui < currentEstimate.units.length; ui++) {
    const uLines = currentEstimate.units[ui].lines;
    const si = uLines.findIndex(x => x.lineId === srcId);
    if (si >= 0) { srcUnitIdx = ui; srcLineIdx = si; }
    const ti = uLines.findIndex(x => x.lineId === targetLineId);
    if (ti >= 0) { tgtUnitIdx = ui; }
  }
  if (srcUnitIdx < 0 || tgtUnitIdx < 0) { _clearDragStyles(); return; }

  const row = e.target.closest("tr");
  const rect = row ? row.getBoundingClientRect() : null;
  const insertBefore = rect ? e.clientY < rect.top + rect.height / 2 : false;

  if (srcUnitIdx === tgtUnitIdx) {
    // 同一ユニット: 移動
    const lines = currentEstimate.units[srcUnitIdx].lines;
    const [moved] = lines.splice(srcLineIdx, 1);
    let newIdx = lines.findIndex(x => x.lineId === targetLineId);
    if (!insertBefore) newIdx++;
    lines.splice(newIdx, 0, moved);
    if (typeof rememberRenovationLineOrder === "function") rememberRenovationLineOrder(currentEstimate.units[srcUnitIdx]);
  } else {
    // 異なるユニット: コピー（元は残す）
    const srcLine = currentEstimate.units[srcUnitIdx].lines[srcLineIdx];
    const copy = JSON.parse(JSON.stringify(srcLine));
    copy.lineId = genId();
    const tgtLines = currentEstimate.units[tgtUnitIdx].lines;
    let newIdx = tgtLines.findIndex(x => x.lineId === targetLineId);
    if (!insertBefore) newIdx++;
    tgtLines.splice(newIdx, 0, copy);
  }

  _clearDragStyles();
  if (srcUnitIdx !== tgtUnitIdx) {
    // コピーで行が増えたので件数だけ更新。管理表本体は表示時に再生成する。
    rebuildClickCounts();
    updateAddedCount();
    updateCubicleAddedCount();
  }
  renderEstimateLines();
  renderTotals();
}

function onLineDragEnd(e) {
  const row = e.target.closest("tr");
  if (row) row.classList.remove("dragging");
  _clearDragStyles();
}

function _clearDragStyles() {
  _dragLineId = null;
  _lineDragScrollContainer = null;
  _lineDragScrollX = 0;
  _lineDragScrollY = 0;
  if (_lineDragScrollFrame) cancelAnimationFrame(_lineDragScrollFrame);
  _lineDragScrollFrame = null;
  _lineDragHoverRow = null;
  _lineDragHoverSide = "";
  if (_lineDragPreview) _lineDragPreview.remove();
  _lineDragPreview = null;
  document.querySelectorAll(".drag-over-top, .drag-over-bottom, .dragging").forEach(el => {
    el.classList.remove("drag-over-top", "drag-over-bottom", "dragging");
  });
}

// ============================================================
// 合計計算
// ============================================================

/** ライン配列の積算合計（汎用版） */
function calcLinesGrandTotal(lines) {
  let total = 0;
  let blockSum = 0;
  for (const line of lines) {
    if (line.type === "item" || line.type === "custom") {
      blockSum += line.qty * line.unitPrice;
    } else if (line.type === "subtotal") {
      total += calcSubtotalResult(blockSum, line);
      blockSum = 0;
    }
  }
  total += blockSum;
  return total;
}

/** 盤・キュービクルと改修で、見積作成・印刷・集計が同じ金額を見るための共通計算。 */
function calcUnitPricing(unit) {
  if (unit?.renovation?.enabled && typeof window.calcRenovationPricing === "function") {
    const renovation = window.calcRenovationPricing(unit);
    if (renovation) return Object.assign({ isRenovation: true }, renovation);
  }
  const raw = calcLinesGrandTotal(unit.lines);
  const list = Math.ceil(raw * unit.listRate) * 1000;
  const net = Math.ceil(list * unit.netRate / 10000) * 10000;
  return { raw, list, net, isRenovation: false, rateLabel: `×${unit.listRate}` };
}

function calcGrandTotal() { return calcLinesGrandTotal(activeUnit().lines); }
function calcListPrice() { return calcUnitPricing(activeUnit()).list; }

function renderTotals() {
  refreshSubtotalAmounts();
  const unit = activeUnit();
  const pricing = calcUnitPricing(unit);
  document.getElementById("total-grand").textContent = fmtNum(pricing.raw);
  const listPrice = pricing.list;
  const netPrice = pricing.net;
  document.getElementById("total-list").textContent  = fmtNum(listPrice);
  document.getElementById("total-net").textContent    = fmtNum(netPrice);
  document.getElementById("total-grand-label").textContent = pricing.isRenovation ? "社内原価合計" : "積算合計";
  document.getElementById("total-list-label").textContent = pricing.isRenovation ? "採用定価" : "定価";
  document.getElementById("total-net-label").textContent = pricing.isRenovation ? "提出NET" : "NET 価格";
  document.getElementById("rate-list-input").value = unit.listRate;
  document.getElementById("rate-net-input").value  = unit.netRate;
  document.getElementById("rate-list-input").disabled = pricing.isRenovation;
  document.getElementById("rate-net-input").disabled = pricing.isRenovation;
  document.getElementById("rate-list-standard").style.display = pricing.isRenovation ? "none" : "inline";
  document.getElementById("rate-net-standard").style.display = pricing.isRenovation ? "none" : "inline";
  const renovationListLabel = document.getElementById("rate-list-renovation");
  const renovationNetLabel = document.getElementById("rate-net-renovation");
  renovationListLabel.style.display = pricing.isRenovation ? "inline" : "none";
  renovationNetLabel.style.display = pricing.isRenovation ? "inline" : "none";
  renovationListLabel.textContent = pricing.quoteMethodLabel || "選択方式";
  renovationNetLabel.textContent = "自動算出";
  document.querySelector(".rate-preset-buttons")?.classList.toggle("rates-disabled", pricing.isRenovation);

  // 複数ユニット: 全体合計を totals-table に追加行として表示
  const units = currentEstimate.units;
  const table = document.querySelector(".totals-table");
  if (!table) return;
  table.querySelectorAll(".global-total-row").forEach(tr => tr.remove());
  if (units.length > 1) {
    let gList = 0, gNet = 0;
    for (const u of units) {
      if (!unitIncludedInOverallTotals(u)) continue;
      const unitPricing = calcUnitPricing(u);
      gList += unitPricing.list; gNet += unitPricing.net;
    }
    const includedCount = units.filter(unitIncludedInOverallTotals).length;
    table.insertAdjacentHTML("beforeend", `
      <tr class="global-total-row" style="border-top:2px solid #999;">
        <td class="label-cell" style="font-size:11px;color:#555;">全体 定価合計 <small>対象 ${includedCount}/${units.length}項目</small></td>
        <td class="rate-cell"></td>
        <td class="value-cell" style="font-weight:bold;">${fmtNum(gList)}</td>
      </tr>
      <tr class="global-total-row net-row">
        <td class="label-cell" style="font-size:11px;color:#555;">全体 NET合計 <small>対象 ${includedCount}/${units.length}項目</small></td>
        <td class="rate-cell"></td>
        <td class="value-cell" style="font-weight:bold;color:#744210;">${fmtNum(gNet)}</td>
      </tr>
    `);
  }
  // 各ユニットのフッター数値を更新（掛率変更時など）
  document.querySelectorAll(".unit-col-footer[data-unit]").forEach(uf => {
    const u = currentEstimate.units[parseInt(uf.dataset.unit)];
    if (!u) return;
    const unitPricing = calcUnitPricing(u);
    const raw = unitPricing.raw;
    const listP = unitPricing.list;
    const netP = unitPricing.net;
    uf.querySelector(".ucf-v-raw").textContent  = fmtNum(raw);
    uf.querySelector(".ucf-v-list").textContent = fmtNum(listP);
    uf.querySelector(".ucf-v-net").textContent  = fmtNum(netP);
    uf.querySelector(".ucf-title-raw").textContent = unitPricing.isRenovation ? "社内原価合計" : "積算合計";
    uf.querySelector(".ucf-title-list").textContent = unitPricing.isRenovation ? "採用定価" : "定価";
    uf.querySelector(".ucf-title-net").textContent = unitPricing.isRenovation ? "提出NET" : "NET";
    uf.querySelector(".ucf-r-list").textContent = unitPricing.isRenovation ? unitPricing.quoteMethodLabel : `×${u.listRate}`;
    uf.querySelector(".ucf-r-net").textContent  = unitPricing.isRenovation ? "自動算出" : `×${u.netRate}`;
  });
}

function renderNotes() {
  document.getElementById("notes-textarea").value = currentEstimate.notes || "";
}

function renderEstimateSelector() {
  const sel = document.getElementById("estimate-selector");
  sel.innerHTML = '<option value="">-- 保存済み見積もり --</option>' +
    [...savedEstimates].sort((a, b) => (b.updatedAt || "").localeCompare(a.updatedAt || "")).map(e => {
      const d = new Date(e.updatedAt);
      const ds = d.getFullYear()+"/"+(d.getMonth()+1)+"/"+d.getDate();
      return `<option value="${e.id}" ${e.id===currentEstimate.id?"selected":""}>${esc(e.name)} (${ds})</option>`;
    }).join("");
}

// ============================================================
// 保存済み見積の検索パネル
// ============================================================

function showEstimateSearch() {
  closeEstimateSearch();
  const ov = document.createElement("div");
  ov.id = "est-search-overlay";
  ov.addEventListener("click", e => { if (e.target === ov) closeEstimateSearch(); });
  ov.innerHTML = `
    <div class="est-search-panel">
      <input type="text" id="est-search-input" placeholder="名称・工事名・お客様名・見積No.で検索..."
        oninput="renderEstimateSearchList(this.value)">
      <div id="est-search-list"></div>
    </div>`;
  document.body.appendChild(ov);
  const inp = document.getElementById("est-search-input");
  inp.addEventListener("keydown", e => { if (e.key === "Escape") closeEstimateSearch(); });
  inp.focus();
  renderEstimateSearchList("");
}

function closeEstimateSearch() {
  const ov = document.getElementById("est-search-overlay");
  if (ov) ov.remove();
}

function renderEstimateSearchList(q) {
  const list = document.getElementById("est-search-list");
  if (!list) return;
  const kw = (q || "").trim().toLowerCase();
  const items = [...savedEstimates]
    .sort((a, b) => (b.updatedAt || "").localeCompare(a.updatedAt || ""))
    .filter(e => {
      if (!kw) return true;
      const p = e.project || {};
      return [e.name, p.projectName, p.customerName, p.estimateNo, p.location, p.staff]
        .some(v => (v || "").toLowerCase().includes(kw));
    });
  if (items.length === 0) {
    list.innerHTML = '<div class="est-search-empty">該当する見積がありません</div>';
    return;
  }
  list.innerHTML = items.map(e => {
    const p = e.project || {};
    const d = new Date(e.updatedAt);
    const ds = d.getFullYear() + "/" + (d.getMonth() + 1) + "/" + d.getDate();
    const sub = [p.projectName, p.customerName].filter(Boolean).join(" ／ ");
    return `<div class="est-search-item" onclick="pickEstimateFromSearch('${e.id}')">
      <div class="est-search-item-main"><span class="est-search-name">${esc(e.name)}</span><span class="est-search-date">${ds}</span></div>
      ${sub ? `<div class="est-search-sub">${esc(sub)}</div>` : ""}
    </div>`;
  }).join("");
}

function pickEstimateFromSearch(id) {
  closeEstimateSearch();
  onEstimateSelect(id); // 既存の「現在の見積を破棄しますか」確認を経由
}

// ============================================================
// ユーザー操作
// ============================================================

const RATE_PRESETS = {
  govt:    { listRate: 1.5,  netRate: 0.33 },
  private: { listRate: 0.86, netRate: 0.55 },
};

function applyRatePreset(key) {
  const preset = RATE_PRESETS[key];
  const unit = activeUnit();
  unit.listRate = preset.listRate;
  unit.netRate = preset.netRate;
  renderTotals();
  document.getElementById("btn-preset-govt").classList.toggle("active", key === "govt");
  document.getElementById("btn-preset-private").classList.toggle("active", key === "private");
}

function updateListRate(v) { activeUnit().listRate = parseFloat(v)||DEFAULT_RATES.listRate; renderTotals(); }
function updateNetRate(v)  { activeUnit().netRate  = parseFloat(v)||DEFAULT_RATES.netRate;  renderTotals(); }
function updateNotes(v) { currentEstimate.notes = v; }

function newEstimate() {
  const hasLines = currentEstimate.units.some(u => u.lines.length > 0);
  if (hasLines && !confirm("現在の見積もりを破棄して新規作成しますか？")) return;
  currentEstimate = createNewEstimate();
  activeUnitIndex = 0;
  _estimateHorizontalScroll = 0;
  rebuildClickCounts();
  renderEstimateTab();
  showToast("新規見積もりを作成しました");
}

function onEstimateSelect(v) {
  if (!v) return;
  const hasLines = currentEstimate.units.some(u => u.lines.length > 0);
  if (hasLines && !confirm("現在の見積もりを破棄して読み込みますか？")) {
    document.getElementById("estimate-selector").value = "";
    return;
  }
  loadEstimate(v);
}

function deleteCurrentEstimate() {
  if (!savedEstimates.find(e => e.id === currentEstimate.id)) { showToast("保存されていません"); return; }
  deleteEstimateById(currentEstimate.id);
  currentEstimate = createNewEstimate();
  activeUnitIndex = 0;
  _estimateHorizontalScroll = 0;
  rebuildClickCounts();
  renderEstimateTab();
}

function copyCurrentEstimate() {
  const base = currentEstimate.name || currentEstimate.project?.projectName || "見積もり";
  const copy = JSON.parse(JSON.stringify(currentEstimate));
  copy.id = genId();
  copy.name = base + " のコピー";
  copy.updatedAt = new Date().toISOString();
  savedEstimates.push(copy);
  persistEstimates();
  currentEstimate = copy;
  renderEstimateTab();
  showToast("「" + copy.name + "」を保存リストに追加しました");
}

// ============================================================
// 保存済み見積から1項目だけコピー
// ============================================================

function closeUnitCopyDialog() {
  document.getElementById("unit-copy-overlay")?.remove();
}

function showUnitCopyDialog() {
  const sources = savedEstimates.filter(estimate => estimate.id !== currentEstimate.id && estimate.units?.length);
  if (!sources.length) {
    showToast("コピーできる別の保存済み見積がありません");
    return;
  }
  closeUnitCopyDialog();
  const overlay = document.createElement("div");
  overlay.id = "unit-copy-overlay";
  overlay.addEventListener("click", event => { if (event.target === overlay) closeUnitCopyDialog(); });
  overlay.innerHTML = `<div class="unit-copy-panel"><div class="unit-copy-head"><div><strong>他の見積から1項目コピー</strong><small>コピー元の見積と項目を選択してください</small></div>` +
    `<button type="button" onclick="closeUnitCopyDialog()" aria-label="閉じる">&times;</button></div>` +
    `<input type="text" id="unit-copy-search" placeholder="見積名・工事名・項目名で検索..." oninput="renderUnitCopyList(this.value)">` +
    `<div id="unit-copy-list"></div></div>`;
  document.body.appendChild(overlay);
  const input = document.getElementById("unit-copy-search");
  input.addEventListener("keydown", event => { if (event.key === "Escape") closeUnitCopyDialog(); });
  renderUnitCopyList("");
  input.focus();
}

function renderUnitCopyList(query) {
  const list = document.getElementById("unit-copy-list");
  if (!list) return;
  const keyword = (query || "").trim().toLowerCase();
  const estimates = savedEstimates
    .filter(estimate => estimate.id !== currentEstimate.id && estimate.units?.length)
    .map(estimate => {
      const estimateMatches = [estimate.name, estimate.project?.projectName, estimate.project?.customerName]
        .some(value => (value || "").toLowerCase().includes(keyword));
      const units = estimate.units
        .map((unit, index) => ({ unit, index }))
        .filter(({ unit }) => !keyword || estimateMatches || (unit.unitName || "").toLowerCase().includes(keyword));
      return { estimate, units };
    })
    .filter(row => row.units.length)
    .sort((a, b) => (b.estimate.updatedAt || "").localeCompare(a.estimate.updatedAt || ""));
  if (!estimates.length) {
    list.innerHTML = `<div class="unit-copy-empty">該当する項目がありません</div>`;
    return;
  }
  list.innerHTML = estimates.map(({ estimate, units }) => {
    const projectName = estimate.project?.projectName || "";
    const updated = estimate.updatedAt ? new Date(estimate.updatedAt).toLocaleDateString("ja-JP") : "";
    return `<section class="unit-copy-source"><div class="unit-copy-source-head"><span><strong>${esc(estimate.name || "名称未設定")}</strong>${projectName && projectName !== estimate.name ? `<small>${esc(projectName)}</small>` : ""}</span><time>${esc(updated)}</time></div>` +
      `<div class="unit-copy-units">${units.map(({ unit, index }) => {
        const isRenovation = !!unit.renovation?.enabled;
        const lineCount = (unit.lines || []).filter(line => !line.renovationGenerated || !isRenovation).length;
        return `<button type="button" onclick="copyUnitFromSavedEstimate('${escAttr(estimate.id)}',${index})"><span>${esc(unit.unitName || `項目${index + 1}`)}</span>` +
          `<small>${isRenovation ? "改修項目" : `明細 ${lineCount}行`}</small></button>`;
      }).join("")}</div></section>`;
  }).join("");
}

function uniqueCopiedUnitName(baseName, ignoredUnit = null) {
  const base = (baseName || "コピー項目").trim() || "コピー項目";
  const used = new Set(currentEstimate.units.filter(unit => unit !== ignoredUnit).map(unit => unit.unitName));
  if (!used.has(base)) return base;
  if (!used.has(`${base} のコピー`)) return `${base} のコピー`;
  let number = 2;
  while (used.has(`${base} のコピー${number}`)) number++;
  return `${base} のコピー${number}`;
}

function cloneUnitForEstimate(sourceUnit, ignoredUnit = null) {
  const copy = JSON.parse(JSON.stringify(sourceUnit));
  copy.unitId = genId();
  copy.unitName = uniqueCopiedUnitName(copy.unitName, ignoredUnit);
  copy.includeInOverallTotals = true;
  if (copy.renovation?.enabled) {
    const equipmentIdMap = new Map();
    (copy.renovation.equipment || []).forEach(row => {
      const oldId = row.lineId;
      row.lineId = genId();
      if (oldId) equipmentIdMap.set(oldId, row.lineId);
    });
    (copy.renovation.materials || []).forEach(row => { row.lineId = genId(); });
    if (Array.isArray(copy.renovation.lineOrder)) {
      copy.renovation.lineOrder = copy.renovation.lineOrder.map(key => {
        if (!key.startsWith("equipment:")) return key;
        const oldId = key.slice("equipment:".length);
        return equipmentIdMap.has(oldId) ? `equipment:${equipmentIdMap.get(oldId)}` : key;
      });
    }
    copy.lines = (copy.lines || []).filter(line => !line.renovationGenerated);
  }
  (copy.lines || []).forEach(line => { line.lineId = genId(); });
  if (copy.renovation?.enabled && typeof syncRenovationQuoteLine === "function") syncRenovationQuoteLine(copy);
  return copy;
}

function copyUnitFromSavedEstimate(estimateId, unitIndex) {
  const sourceEstimate = savedEstimates.find(estimate => estimate.id === estimateId);
  const sourceUnit = sourceEstimate?.units?.[unitIndex];
  if (!sourceUnit) {
    showToast("コピー元の項目が見つかりません");
    return;
  }
  const onlyUnit = currentEstimate.units.length === 1 ? currentEstimate.units[0] : null;
  const replaceEmptyDefault = onlyUnit && !onlyUnit.renovation?.enabled && !(onlyUnit.lines || []).length && /^項目\d+$/.test(onlyUnit.unitName || "");
  const copy = cloneUnitForEstimate(sourceUnit, replaceEmptyDefault ? onlyUnit : null);
  if (replaceEmptyDefault) {
    currentEstimate.units[0] = copy;
    activeUnitIndex = 0;
  } else {
    currentEstimate.units.push(copy);
    activeUnitIndex = currentEstimate.units.length - 1;
  }
  closeUnitCopyDialog();
  _revealActiveUnitAfterRender = true;
  rebuildClickCounts();
  renderEstimateTab();
  showToast(`「${copy.unitName}」を「${sourceEstimate.name || "保存済み見積"}」からコピーしました`);
}

// ============================================================
// エクスポート / インポート
// ============================================================

function exportJSON() {
  const blob = new Blob([JSON.stringify(currentEstimate, null, 2)], { type: "application/json" });
  const a = document.createElement("a"); a.href = URL.createObjectURL(blob);
  a.download = (currentEstimate.name || "見積もり") + ".json"; a.click();
  URL.revokeObjectURL(a.href);
  showToast("JSONエクスポートしました");
}

function importJSON() {
  const inp = document.createElement("input"); inp.type = "file"; inp.accept = ".json";
  inp.onchange = e => {
    const f = e.target.files[0]; if (!f) return;
    const r = new FileReader();
    r.onload = ev => {
      try {
        const d = JSON.parse(ev.target.result);
        if ((d.units || d.lines) && d.project) {
          currentEstimate = migrateEstimate(d);
          currentEstimate.id = genId();
          activeUnitIndex = 0;
          rebuildClickCounts();
          renderEstimateTab();
          showToast("インポートしました");
        } else alert("無効なデータです。");
      } catch { alert("JSON読み込み失敗"); }
    };
    r.readAsText(f);
  };
  inp.click();
}

function printEstimate() { window.print(); }

function exportAllData() {
  const data = {};
  for (let i = 0; i < localStorage.length; i++) {
    const key = localStorage.key(i);
    data[key] = localStorage.getItem(key);
  }
  const blob = new Blob([JSON.stringify(data, null, 2)], { type: "application/json" });
  const a = document.createElement("a"); a.href = URL.createObjectURL(blob);
  a.download = "ban_all_data.json"; a.click();
  URL.revokeObjectURL(a.href);
  showToast("全データをエクスポートしました");
}

function importAllData() {
  if (!confirm("現在のデータを上書きします。よろしいですか？")) return;
  const inp = document.createElement("input"); inp.type = "file"; inp.accept = ".json";
  inp.onchange = e => {
    const f = e.target.files[0]; if (!f) return;
    const r = new FileReader();
    r.onload = ev => {
      try {
        const data = JSON.parse(ev.target.result);
        for (const key of Object.keys(data)) {
          localStorage.setItem(key, data[key]);
        }
        showToast("全データを読み込みました。リロードします...");
        setTimeout(() => location.reload(), 1000);
      } catch { alert("データ読み込みに失敗しました"); }
    };
    r.readAsText(f);
  };
  inp.click();
}

// ============================================================
// 見積サマリー（集計表）
// ============================================================

let isSummaryMode = false;

/** 任意の見積オブジェクトの積算合計を計算（新旧両形式対応） */
function calcGrandTotalFor(est) {
  if (est.units) {
    return est.units.reduce((sum, u) => sum + calcLinesGrandTotal(u.lines), 0);
  }
  return calcLinesGrandTotal(est.lines || []);
}

/** 集計表: 見積選択画面を表示 */
function showSummarySelector() {
  if (savedEstimates.length === 0) {
    showToast("保存済み見積もりがありません");
    return;
  }
  // 見積タブに切り替え
  switchTab("estimate");

  // プロジェクト情報・合計・備考を一時非表示
  document.querySelector(".project-info").style.display = "none";
  document.querySelector(".totals-section").style.display = "none";
  document.querySelector(".notes-section").style.display = "none";
  document.querySelector(".estimate-manager").style.display = "none";
  const _utc = document.getElementById("unit-tabs-container");
  if (_utc) _utc.style.display = "none";

  const section = document.getElementById("est-section");
  section.innerHTML = `
    <div class="summary-selector">
      <h3>集計する見積もりを選択</h3>
      <div class="summary-checklist">
        ${[...savedEstimates].sort((a, b) => (b.updatedAt || "").localeCompare(a.updatedAt || "")).map(e => {
          const panel = e.units
            ? e.units.map(u => u.unitName).join("・")
            : (e.project && e.project.panelName ? e.project.panelName : "");
          const d = new Date(e.createdAt);
          const ds = d.getFullYear() + "/" + (d.getMonth()+1) + "/" + d.getDate();
          return `<label class="summary-check-item">
            <input type="checkbox" value="${e.id}">
            <span class="summary-check-name">${esc(e.name)}</span>
            ${panel ? `<span class="summary-check-panel">${esc(panel)}</span>` : ""}
            <span class="summary-check-date">${ds}</span>
          </label>`;
        }).join("")}
      </div>
      <div class="summary-selector-actions">
        <button class="btn btn-primary" onclick="onSummaryConfirm()">集計する</button>
        <button class="btn btn-secondary" onclick="closeSummary()">キャンセル</button>
      </div>
    </div>
  `;
}

/** 選択画面の「集計する」ボタン */
function onSummaryConfirm() {
  const checks = document.querySelectorAll(".summary-checklist input[type=checkbox]:checked");
  const ids = Array.from(checks).map(c => c.value);
  if (ids.length === 0) { showToast("見積もりを選択してください"); return; }
  renderSummary(ids);
}

/** サマリー表示 */
function renderSummary(ids) {
  isSummaryMode = true;

  const estimates = ids.map(id => savedEstimates.find(e => e.id === id)).filter(Boolean);

  // 明細行を構築: 各見積ごとに定価・NETを計算
  let grandListTotal = 0;
  let grandNetTotal = 0;
  const rows = estimates.map(est => {
    let listPrice = 0, netRaw = 0;
    if (est.units) {
      for (const u of est.units) {
        if (!unitIncludedInOverallTotals(u)) continue;
        const unitPricing = calcUnitPricing(u);
        listPrice += unitPricing.list;
        netRaw += unitPricing.net;
      }
    } else {
      const raw = calcGrandTotalFor(est);
      listPrice = Math.ceil(raw * est.listRate) * 1000;
      netRaw = Math.ceil(listPrice * est.netRate / 10000) * 10000;
    }
    grandListTotal += listPrice;
    grandNetTotal += netRaw;
    const panelName = est.units
      ? est.units.map(u => u.unitName).join("・")
      : (est.project && est.project.panelName) || "";
    return {
      name: est.name,
      panelName,
      listPrice,
      netPrice: netRaw,
      notes: est.notes || "",
    };
  });

  // モジュールレベル変数に保持（並べ替え用）
  _summaryRows = rows;
  _summaryEstimateIds = ids.slice();

  // プロジェクト情報は表示
  const projInfo = document.querySelector(".project-info");
  projInfo.style.display = "";

  // 合計・備考・見積管理バーを非表示のまま
  document.querySelector(".totals-section").style.display = "none";
  document.querySelector(".notes-section").style.display = "none";
  document.querySelector(".estimate-manager").style.display = "none";

  const section = document.getElementById("est-section");
  section.innerHTML = `
    <div class="summary-grand-totals">
      <div class="summary-grand-item">
        <span class="summary-grand-label">定価合計</span>
        <span class="summary-grand-value">${fmtNum(grandListTotal)}<span class="summary-grand-unit">円</span></span>
      </div>
      <div class="summary-grand-item summary-grand-net">
        <span class="summary-grand-label">NET合計</span>
        <span class="summary-grand-value">${fmtNum(grandNetTotal)}<span class="summary-grand-unit">円</span></span>
      </div>
    </div>
    <table class="summary-table">
      <thead>
        <tr>
          <th class="summary-th-no">No.</th>
          <th class="summary-th-panel">盤名称</th>
          <th class="summary-th-price">定価</th>
          <th class="summary-th-net">NET</th>
          <th class="summary-th-notes">備考</th>
        </tr>
      </thead>
      <tbody id="summary-tbody">
      </tbody>
      <tfoot>
        <tr class="summary-tfoot-row">
          <td colspan="2" class="summary-tfoot-label">合計</td>
          <td class="summary-td-price">${fmtNum(grandListTotal)}</td>
          <td class="summary-td-net">${fmtNum(grandNetTotal)}</td>
          <td></td>
        </tr>
      </tfoot>
    </table>
    <div class="summary-notes-section">
      <label class="summary-notes-label">備考</label>
      <textarea class="summary-notes" rows="3" placeholder="全体の備考を入力..."
        oninput="_summaryNotes=this.value">${esc(_summaryNotes)}</textarea>
    </div>
    <div class="summary-actions no-print">
      <button class="btn btn-primary" onclick="printEstimate()">印刷</button>
      <button class="btn btn-secondary" onclick="closeSummary()">戻る</button>
    </div>
  `;
  _renderSummaryTbody();
}

/** 集計表の tbody だけ再描画 */
function _renderSummaryTbody() {
  const tbody = document.getElementById("summary-tbody");
  if (!tbody) return;
  tbody.innerHTML = _summaryRows.map((r, i) => `<tr draggable="true"
      ondragstart="onSummaryDragStart(event,${i})"
      ondragover="onSummaryDragOver(event)"
      ondrop="onSummaryDrop(event,${i})"
      ondragend="onSummaryDragEnd(event)"
      ondragleave="onSummaryDragLeave(event)">
    <td class="summary-td-no">${i + 1}</td>
    <td class="summary-td-panel">${esc(r.panelName || r.name)}</td>
    <td class="summary-td-price">${fmtNum(r.listPrice)}</td>
    <td class="summary-td-net">${fmtNum(r.netPrice)}</td>
    <td class="summary-td-notes">${esc(r.notes)}</td>
  </tr>`).join("");
}

// 集計表ドラッグ＆ドロップハンドラ
function onSummaryDragStart(e, idx) {
  _summaryDragIdx = idx;
  e.dataTransfer.effectAllowed = "move";
  e.dataTransfer.setData("text/plain", String(idx));
  requestAnimationFrame(() => {
    const row = e.target.closest("tr");
    if (row) row.classList.add("dragging");
  });
}

function onSummaryDragOver(e) {
  e.preventDefault();
  e.dataTransfer.dropEffect = "move";
  const row = e.target.closest("tr");
  if (!row) return;
  const rect = row.getBoundingClientRect();
  const midY = rect.top + rect.height / 2;
  row.classList.remove("drag-over-top", "drag-over-bottom");
  if (e.clientY < midY) {
    row.classList.add("drag-over-top");
  } else {
    row.classList.add("drag-over-bottom");
  }
}

function onSummaryDragLeave(e) {
  const row = e.target.closest("tr");
  if (row) row.classList.remove("drag-over-top", "drag-over-bottom");
}

function onSummaryDrop(e, targetIdx) {
  e.preventDefault();
  const srcIdx = _summaryDragIdx;
  if (srcIdx === null || srcIdx === targetIdx) {
    _clearSummaryDragStyles();
    return;
  }
  // ドロップ位置（上半分=前に、下半分=後に）
  const row = e.target.closest("tr");
  const rect = row ? row.getBoundingClientRect() : null;
  const insertBefore = rect ? e.clientY < rect.top + rect.height / 2 : false;

  // 配列操作
  const [movedRow] = _summaryRows.splice(srcIdx, 1);
  const [movedId] = _summaryEstimateIds.splice(srcIdx, 1);
  let newIdx = targetIdx > srcIdx ? targetIdx - 1 : targetIdx;
  if (!insertBefore) newIdx++;
  _summaryRows.splice(newIdx, 0, movedRow);
  _summaryEstimateIds.splice(newIdx, 0, movedId);

  _clearSummaryDragStyles();
  _renderSummaryTbody();
}

function onSummaryDragEnd(e) {
  const row = e.target.closest("tr");
  if (row) row.classList.remove("dragging");
  _clearSummaryDragStyles();
}

function _clearSummaryDragStyles() {
  _summaryDragIdx = null;
  document.querySelectorAll("#summary-tbody .drag-over-top, #summary-tbody .drag-over-bottom, #summary-tbody .dragging").forEach(el => {
    el.classList.remove("drag-over-top", "drag-over-bottom", "dragging");
  });
}

/** サマリーモードを閉じて通常画面に復帰 */
function closeSummary() {
  isSummaryMode = false;
  _summaryRows = [];
  _summaryEstimateIds = [];
  _summaryNotes = "";
  // すべてのセクションを復帰
  document.querySelector(".project-info").style.display = "";
  document.querySelector(".totals-section").style.display = "";
  document.querySelector(".notes-section").style.display = "";
  document.querySelector(".estimate-manager").style.display = "";
  const _utcR = document.getElementById("unit-tabs-container");
  if (_utcR) _utcR.style.display = "";
  // est-section に元の空メッセージを戻す
  const section = document.getElementById("est-section");
  section.innerHTML = `<div id="est-empty" class="empty-msg">
    明細がありません。管理表から品目を追加してください。
  </div>`;
  renderEstimateTab();
}

// ============================================================
// ユーティリティ
// ============================================================

function genId() { return Date.now().toString(36) + Math.random().toString(36).slice(2,8); }
function fmtNum(n) { if (!n && n !== 0) return ""; return Number(n).toLocaleString("ja-JP"); }
function esc(s) { if (!s) return ""; const d = document.createElement("div"); d.textContent = s; return d.innerHTML; }
function escAttr(s) { return (s||"").replace(/&/g,"&amp;").replace(/"/g,"&quot;").replace(/</g,"&lt;"); }
function normalizeNumericInput(input) {
  const clean = value => {
    let normalized = value.normalize("NFKC").replace(/[,，\s]/g, "").replace(/[^0-9.]/g, "");
    const dot = normalized.indexOf(".");
    if (dot >= 0) normalized = normalized.slice(0, dot + 1) + normalized.slice(dot + 1).replace(/\./g, "");
    return normalized;
  };
  const before = input.value;
  const after = clean(before);
  if (after === before) return;
  const caret = input.selectionStart;
  const nextCaret = caret === null ? null : clean(before.slice(0, caret)).length;
  input.value = after;
  if (nextCaret !== null) input.setSelectionRange(nextCaret, nextCaret);
}
function updateStickyOffsets() {
  const header = document.querySelector(".app-header");
  const tabs = document.querySelector(".tabs");
  const masterHeader = document.querySelector(".tab-content.active .master-header");
  const masterHint = document.querySelector(".tab-content.active .master-hint");
  const renovationControls = document.querySelector(".tab-content.active .renovation-sticky-controls");
  const root = document.documentElement.style;
  const headerHeight = Math.ceil(header?.getBoundingClientRect().height || 0);
  const tabsHeight = Math.ceil(tabs?.getBoundingClientRect().height || 0);
  const masterHeaderHeight = Math.ceil(masterHeader?.getBoundingClientRect().height || 0);
  const masterHintHeight = Math.ceil(masterHint?.getBoundingClientRect().height || 0);
  const renovationControlsHeight = Math.ceil(renovationControls?.getBoundingClientRect().height || 0);
  root.setProperty("--app-header-height", headerHeight + "px");
  root.setProperty("--tabs-height", tabsHeight + "px");
  root.setProperty("--master-header-height", masterHeaderHeight + "px");
  root.setProperty("--master-hint-height", masterHintHeight + "px");
  root.setProperty("--renovation-controls-height", renovationControlsHeight + "px");
  root.setProperty("--renovation-sticky-top", (headerHeight + tabsHeight + renovationControlsHeight) + "px");
}

let stickyOffsetObserver = null;
function observeStickyOffsetElement(element) {
  if (!element || !window.ResizeObserver) return;
  if (!stickyOffsetObserver) {
    stickyOffsetObserver = new ResizeObserver(() => requestAnimationFrame(updateStickyOffsets));
  }
  stickyOffsetObserver.observe(element);
}
function showToast(msg) {
  document.querySelectorAll(".toast").forEach(t => t.remove());
  const el = document.createElement("div"); el.className = "toast"; el.textContent = msg;
  document.body.appendChild(el); setTimeout(() => el.remove(), 2600);
}

// ============================================================
// 初期化
// ============================================================
document.addEventListener("DOMContentLoaded", () => {
  // Windows IMEが全角英数字になっていても、数値欄では半角へ揃える。
  document.addEventListener("input", e => {
    if (!e.isComposing && e.target.matches?.("[data-numeric-input]")) normalizeNumericInput(e.target);
  });
  document.addEventListener("compositionend", e => {
    if (e.target.matches?.("[data-numeric-input]")) normalizeNumericInput(e.target);
  });

  // ユニットタブ・全体合計のスタイルを動的注入
  const style = document.createElement("style");
  style.textContent = `
/* ユニット操作バー */
.unit-action-bar{display:flex;align-items:center;gap:10px;padding:6px 0 4px 0;}
.unit-active-label{font-size:13px;color:#555;}
.unit-active-label strong{color:#2b6cb0;}
.unit-tab-add{background:#48bb78;border:1px solid #38a169;border-radius:6px;color:#fff;cursor:pointer;font-size:13px;padding:4px 12px;}
.unit-tab-add:hover{background:#38a169;}
.unit-tab-copy{background:#fff;border:1px solid #3182ce;border-radius:6px;color:#2368a2;cursor:pointer;font-size:13px;font-weight:600;padding:4px 12px;}
.unit-tab-copy:hover{background:#ebf8ff;}
/* 複数ユニット横並びコンテナ */
.multi-unit-container{display:flex;gap:12px;overflow-x:auto;align-items:flex-start;padding-bottom:8px;}
.unit-col{flex:0 0 auto;min-width:320px;border:2px solid #e2e8f0;border-radius:6px;overflow:hidden;}
.unit-col-active{border-color:#4299e1;}
.unit-col-header{display:flex;flex-wrap:wrap;align-items:center;gap:6px;padding:5px 8px;background:#f7fafc;border-bottom:1px solid #e2e8f0;cursor:pointer;}
.unit-col-active .unit-col-header{background:#ebf8ff;border-color:#bee3f8;}
.unit-col-name{font-weight:600;font-size:13px;flex:1;}
.unit-active-badge{font-size:11px;color:#4299e1;white-space:nowrap;}
.unit-overall-toggle{order:20;display:flex;align-items:center;gap:4px;margin-left:auto;padding:2px 5px;border:1px solid #9ae6b4;border-radius:4px;background:#f0fff4;color:#276749;cursor:pointer;font-size:10px;font-weight:700;white-space:nowrap;}
.unit-overall-toggle input{width:13px;height:13px;margin:0;accent-color:#38a169;cursor:pointer;}
.unit-overall-toggle.excluded{border-color:#cbd5e0;background:#edf2f7;color:#718096;}
.unit-col-btn{background:none;border:none;cursor:pointer;font-size:13px;padding:1px 3px;color:#718096;}
.unit-col-btn:hover{color:#2d3748;}
.unit-col-btn:disabled{cursor:default;opacity:.25;color:#a0aec0;}
.unit-col-move{font-size:11px;line-height:1;padding:4px;}
.unit-col-copy{color:#2b6cb0;font-size:15px;}
.unit-col-del{color:#e53e3e!important;}
.unit-col-del:hover{color:#c53030!important;}
.unit-col-overall-excluded{border-color:#a0aec0;background:#edf2f7;}
.unit-col-overall-excluded>.estimate-table,.unit-col-overall-excluded>.unit-col-empty,.unit-col-overall-excluded>.unit-col-footer{opacity:.42;filter:grayscale(.35);}
.unit-col-overall-excluded>.unit-col-header{background:#e2e8f0;border-color:#cbd5e0;}
.renovation-screen-pair.unit-overall-excluded>.renovation-screen-internal-col{opacity:.42;filter:grayscale(.35);}
.unit-print-overall-excluded{display:inline-block;margin-left:5px;padding:0 4px;border:1px solid #718096;border-radius:2px;background:#edf2f7;color:#4a5568;font-size:7px;font-weight:700;vertical-align:middle;-webkit-print-color-adjust:exact;print-color-adjust:exact;}
.unit-col-empty{padding:12px;color:#999;font-size:12px;}
.unit-col-empty.drop-target{background:#ebf8ff;border:2px dashed #4299e1;color:#2b6cb0;}
.unit-col-footer{border-top:2px solid #e2e8f0;background:#f7fafc;font-size:12px;}
.ucf-row{display:flex;justify-content:space-between;align-items:center;padding:3px 8px;border-bottom:1px solid #e2e8f0;}
.ucf-row:last-child{border-bottom:none;}
.ucf-label{color:#4a5568;}
.ucf-v{font-weight:600;color:#1a365d;}
.ucf-net{background:#e8f5e9;}
.ucf-net .ucf-label,.ucf-net .ucf-v{color:#276749;}
/* 保存済み見積の検索パネル */
#est-search-overlay{position:fixed;inset:0;background:rgba(0,0,0,0.4);z-index:1000;display:flex;align-items:flex-start;justify-content:center;padding-top:10vh;}
.est-search-panel{background:#fff;border-radius:8px;width:min(560px,90vw);max-height:70vh;display:flex;flex-direction:column;box-shadow:0 10px 40px rgba(0,0,0,0.3);overflow:hidden;}
#est-search-input{margin:12px;padding:8px 10px;font-size:14px;border:1px solid #cbd5e0;border-radius:4px;font-family:inherit;}
#est-search-input:focus{outline:none;border-color:#3182ce;box-shadow:0 0 0 2px rgba(49,130,206,0.15);}
#est-search-list{overflow-y:auto;border-top:1px solid #e2e8f0;}
.est-search-item{padding:8px 14px;cursor:pointer;border-bottom:1px solid #edf2f7;}
.est-search-item:hover{background:#ebf8ff;}
.est-search-item-main{display:flex;justify-content:space-between;gap:10px;align-items:baseline;}
.est-search-name{font-weight:600;font-size:13px;}
.est-search-date{color:#718096;font-size:12px;white-space:nowrap;}
.est-search-sub{color:#4a5568;font-size:12px;margin-top:1px;}
.est-search-empty{padding:16px;color:#999;font-size:13px;text-align:center;}
/* 保存済み見積から1項目コピー */
#unit-copy-overlay{position:fixed;inset:0;background:rgba(0,0,0,.45);z-index:1100;display:flex;align-items:flex-start;justify-content:center;padding-top:7vh;}
.unit-copy-panel{background:#fff;border-radius:9px;width:min(680px,92vw);max-height:80vh;display:flex;flex-direction:column;box-shadow:0 12px 44px rgba(0,0,0,.32);overflow:hidden;}
.unit-copy-head{display:flex;align-items:center;justify-content:space-between;padding:12px 15px 8px;border-bottom:1px solid #e2e8f0;}
.unit-copy-head>div{display:flex;flex-direction:column;gap:2px;}.unit-copy-head strong{color:#1a365d;font-size:15px;}.unit-copy-head small{color:#718096;font-size:11px;}
.unit-copy-head>button{border:0;background:none;color:#718096;cursor:pointer;font-size:22px;line-height:1;padding:2px 5px;}
#unit-copy-search{margin:10px 12px;padding:8px 10px;border:1px solid #cbd5e0;border-radius:5px;font:inherit;font-size:13px;}
#unit-copy-search:focus{outline:none;border-color:#3182ce;box-shadow:0 0 0 2px rgba(49,130,206,.15);}
#unit-copy-list{overflow:auto;border-top:1px solid #edf2f7;}
.unit-copy-source{padding:10px 13px;border-bottom:1px solid #e2e8f0;}.unit-copy-source:last-child{border-bottom:0;}
.unit-copy-source-head{display:flex;align-items:flex-start;justify-content:space-between;gap:12px;margin-bottom:7px;}.unit-copy-source-head>span{display:flex;flex-direction:column;min-width:0;}.unit-copy-source-head strong{color:#2d3748;font-size:13px;}.unit-copy-source-head small,.unit-copy-source-head time{color:#718096;font-size:10px;}
.unit-copy-units{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:6px;}.unit-copy-units button{display:flex;align-items:center;justify-content:space-between;gap:8px;min-width:0;padding:8px 10px;border:1px solid #b9cbe0;border-radius:5px;background:#f8fbff;color:#234e72;cursor:pointer;text-align:left;}.unit-copy-units button:hover{border-color:#3182ce;background:#ebf8ff;}.unit-copy-units button span{overflow:hidden;text-overflow:ellipsis;white-space:nowrap;font-weight:600;font-size:12px;}.unit-copy-units button small{flex:none;color:#718096;font-size:9px;}
.unit-copy-empty{padding:24px;color:#999;font-size:13px;text-align:center;}
/* 印刷時 */
@media print{
  .unit-action-bar,.unit-col-header,.no-print{display:none!important;}
  .multi-unit-container{display:none!important;}
  .global-total-row{display:none!important;}
  .global-totals-print{font-size:9px;display:flex!important;gap:20px;margin-bottom:6px;padding:3px 6px;border:1px solid #444;font-weight:bold;background:#f7fafc;}
}
  `;
  document.head.appendChild(style);
  renderMasterTable();
  updateStickyOffsets();
  window.addEventListener("resize", updateStickyOffsets);
  [document.querySelector(".app-header"), document.querySelector(".tabs"), ...document.querySelectorAll(".master-header, .master-hint")]
    .filter(Boolean)
    .forEach(observeStickyOffsetElement);
});

// ページ離脱時にDOM上の価格をメモリに反映して保存
window.addEventListener("beforeunload", () => {
  document.querySelectorAll("[data-item-id]").forEach(el => {
    const id = el.dataset.itemId;
    const inp = el.querySelector("input[type='number']");
    if (inp && id) {
      // 割増率が適用中のセルはベース価格を使う（割増後の価格を保存しない）
      const val = inp.dataset.surchargeApplied === "1"
        ? parseFloat(inp.dataset.surchargeBase) || 0
        : parseFloat(inp.value) || 0;
      const m = getMasterItem(id);
      if (m) m.basePrice = val;
    }
  });
  saveMaster();
  saveCubicle();
  // 合計欄も保存
  document.querySelectorAll(".mg-solar-total-input").forEach(inp => {
    const g = inp.dataset.group;
    if (g) groupTotals[g] = parseFloat(inp.value) || 0;
  });
  saveGroupTotals();
});
