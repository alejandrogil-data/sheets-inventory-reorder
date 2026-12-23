/**
 * sheets-inventory-reorder
 * Inventory and reorder planner for small online stores, inside Google Sheets.
 *
 * Sheets it expects (created by Setup > Create template):
 *   Products  : SKU | Product | Category | Unit Cost | Stock On Hand | Lead Time Days | Safety Days | Case Size
 *   Sales     : Date | SKU | Units            (paste your order-line export here)
 *   Settings  : key | value                   (lookback days, seasonal factor, etc.)
 * Sheets it writes:
 *   Reorder   : one row per SKU with daily velocity, days of stock, reorder point, suggested order qty, status
 *   Log       : what was recalculated and when
 *
 * Menu: Inventory > Recalculate reorder list / Create template / Load sample data
 * Optional: a daily trigger (Inventory > Schedule daily recalc) and an email alert for URGENT SKUs.
 */

const SHEETS = { products: "Products", sales: "Sales", settings: "Settings", reorder: "Reorder", log: "Log" };
const DEFAULTS = { lookback_days: 90, seasonal_factor: 1.0, alert_email: "", min_order_qty: 1 };

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Inventory")
    .addItem("Recalculate reorder list", "recalculate")
    .addSeparator()
    .addItem("Create template", "createTemplate")
    .addItem("Load sample data", "loadSampleData")
    .addSeparator()
    .addItem("Schedule daily recalc (8:00)", "scheduleDaily")
    .addItem("Remove schedule", "removeSchedule")
    .addToUi();
}

// ---------- settings ----------
function getSettings() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SHEETS.settings);
  const out = Object.assign({}, DEFAULTS);
  if (!sh) return out;
  sh.getDataRange().getValues().slice(1).forEach(([k, v]) => {
    if (k === "" || k == null) return;
    out[String(k).trim()] = (v === "" || v == null) ? out[String(k).trim()] : (isNaN(v) ? v : Number(v));
  });
  return out;
}

// ---------- core ----------
function recalculate() {
  const ss = SpreadsheetApp.getActive();
  const settings = getSettings();
  const products = readTable(SHEETS.products);
  const sales = readTable(SHEETS.sales);
  if (!products.length) throw new Error("Products sheet is empty. Use Inventory > Create template.");

  const today = new Date();
  const cutoff = new Date(today.getTime() - settings.lookback_days * 86400000);
  const unitsBySku = {};
  let salesRows = 0;
  sales.forEach(r => {
    const d = r["Date"] instanceof Date ? r["Date"] : new Date(r["Date"]);
    const sku = String(r["SKU"] || "").trim();
    const units = Number(r["Units"]) || 0;
    if (!sku || isNaN(d.getTime()) || d < cutoff || d > today) return;
    unitsBySku[sku] = (unitsBySku[sku] || 0) + units;
    salesRows++;
  });

  const rows = products.map(p => {
    const sku = String(p["SKU"]).trim();
    const stock = Number(p["Stock On Hand"]) || 0;
    const lead = Number(p["Lead Time Days"]) || 0;
    const safety = Number(p["Safety Days"]) || 0;
    const caseSize = Math.max(1, Number(p["Case Size"]) || 1);
    const cost = Number(p["Unit Cost"]) || 0;
    const units = unitsBySku[sku] || 0;
    const daily = (units / settings.lookback_days) * settings.seasonal_factor;
    const daysOfStock = daily > 0 ? stock / daily : (stock > 0 ? 9999 : 0);
    const reorderPoint = Math.ceil(daily * (lead + safety));
    // order enough to cover lead time + safety + one more lookback window, minus what is on hand
    const target = daily * (lead + safety + settings.lookback_days);
    let qty = Math.max(0, Math.ceil(target - stock));
    qty = qty > 0 ? Math.max(settings.min_order_qty, Math.ceil(qty / caseSize) * caseSize) : 0;
    let status;
    if (daily === 0 && stock > 0) status = "NO SALES";
    else if (stock <= reorderPoint && daysOfStock < lead) status = "URGENT";
    else if (stock <= reorderPoint) status = "REORDER";
    else if (daysOfStock > 365) status = "OVERSTOCK";
    else status = "OK";
    const runOut = daily > 0 ? new Date(today.getTime() + daysOfStock * 86400000) : "";
    return [sku, p["Product"], p["Category"], stock, units, round(daily, 2), Math.round(daysOfStock),
            lead, safety, reorderPoint, status, status === "OK" || status === "OVERSTOCK" || status === "NO SALES" ? 0 : qty,
            round(qty * cost, 2), runOut];
  });

  const order = { URGENT: 0, REORDER: 1, OK: 2, OVERSTOCK: 3, "NO SALES": 4 };
  rows.sort((a, b) => (order[a[10]] - order[b[10]]) || (a[6] - b[6]));

  const header = ["SKU", "Product", "Category", "Stock On Hand", `Units sold (${settings.lookback_days}d)`,
                  "Units / day", "Days of stock", "Lead Time Days", "Safety Days", "Reorder point", "Status",
                  "Suggested order qty", "Order cost", "Runs out on"];
  const sh = ss.getSheetByName(SHEETS.reorder) || ss.insertSheet(SHEETS.reorder);
  sh.clear();
  sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight("bold").setBackground("#1F3864").setFontColor("#FFFFFF");
  if (rows.length) {
    sh.getRange(2, 1, rows.length, header.length).setValues(rows);
    sh.getRange(2, 14, rows.length, 1).setNumberFormat("yyyy-mm-dd");
    sh.getRange(2, 13, rows.length, 1).setNumberFormat("#,##0.00");
    colourStatus(sh, rows.length);
  }
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, header.length);

  const urgent = rows.filter(r => r[10] === "URGENT");
  log(`Recalculated ${rows.length} SKUs from ${salesRows} sales rows (lookback ${settings.lookback_days}d). ` +
      `URGENT: ${urgent.length}, REORDER: ${rows.filter(r => r[10] === "REORDER").length}, ` +
      `OVERSTOCK: ${rows.filter(r => r[10] === "OVERSTOCK").length}.`);
  if (settings.alert_email && urgent.length) sendAlert(settings.alert_email, urgent);
  return rows;
}

function colourStatus(sh, n) {
  const colours = { URGENT: "#F8D7DA", REORDER: "#FFF3CD", OK: "#D4EDDA", OVERSTOCK: "#D6E4F0", "NO SALES": "#E2E3E5" };
  const range = sh.getRange(2, 11, n, 1);
  const values = range.getValues();
  range.setBackgrounds(values.map(([v]) => [colours[v] || null]));
}

function sendAlert(email, urgent) {
  const lines = urgent.map(r => `${r[0]} ${r[1]}: ${r[3]} on hand, ~${r[6]} days left, lead time ${r[7]}d, order ${r[11]}`);
  MailApp.sendEmail(email, `Inventory: ${urgent.length} SKU(s) need a purchase order now`,
    "These SKUs will run out before a new order can arrive:\n\n" + lines.join("\n") + "\n\nOpen the Reorder sheet for details.");
}

// ---------- helpers ----------
function readTable(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  const values = sh.getDataRange().getValues();
  const header = values[0].map(h => String(h).trim());
  return values.slice(1).filter(r => r.some(v => v !== "" && v != null)).map(r => {
    const o = {};
    header.forEach((h, i) => o[h] = r[i]);
    return o;
  });
}

function round(x, nd) { const f = Math.pow(10, nd); return Math.round(x * f) / f; }

function log(msg) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SHEETS.log) || ss.insertSheet(SHEETS.log);
  if (sh.getLastRow() === 0) sh.appendRow(["When", "What"]);
  sh.appendRow([new Date(), msg]);
}

// ---------- setup ----------
function createTemplate() {
  const ss = SpreadsheetApp.getActive();
  const make = (name, header) => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight("bold");
      sh.setFrozenRows(1);
    }
    return sh;
  };
  make(SHEETS.products, ["SKU", "Product", "Category", "Unit Cost", "Stock On Hand", "Lead Time Days", "Safety Days", "Case Size"]);
  make(SHEETS.sales, ["Date", "SKU", "Units"]);
  const st = make(SHEETS.settings, ["key", "value", "what it means"]);
  if (st.getLastRow() === 1) {
    st.getRange(2, 1, 4, 3).setValues([
      ["lookback_days", 90, "days of sales history used to compute units/day"],
      ["seasonal_factor", 1.0, "multiply velocity, e.g. 1.5 before the holiday season"],
      ["alert_email", "", "send an email when a SKU is URGENT (leave empty to disable)"],
      ["min_order_qty", 1, "never suggest an order smaller than this"]]);
  }
  log("Template created.");
  SpreadsheetApp.getUi().alert("Template ready: fill Products and paste your sales into Sales, then Inventory > Recalculate.");
}

function loadSampleData() {
  createTemplate();
  const ss = SpreadsheetApp.getActive();
  const p = ss.getSheetByName(SHEETS.products);
  p.getRange(2, 1, SAMPLE_PRODUCTS.length, 8).setValues(SAMPLE_PRODUCTS);
  const s = ss.getSheetByName(SHEETS.sales);
  const today = new Date();
  const rows = [];
  SAMPLE_PRODUCTS.forEach(([sku, , , , , , , , units90]) => {
    // spread the 90-day units over the last 90 days, one row per week
    const perWeek = units90 / 13;
    for (let w = 0; w < 13; w++) {
      const d = new Date(today.getTime() - (w * 7 + 1) * 86400000);
      rows.push([d, sku, Math.round(perWeek * (0.7 + 0.6 * ((w * 7919 + sku.length) % 10) / 10))]);
    }
  });
  s.getRange(2, 1, rows.length, 3).setValues(rows);
  s.getRange(2, 1, rows.length, 1).setNumberFormat("yyyy-mm-dd");
  // the sample store is heading into its peak season: plan for 2x the recent velocity
  const st = ss.getSheetByName(SHEETS.settings);
  st.getDataRange().getValues().forEach((r, i) => { if (r[0] === "seasonal_factor") st.getRange(i + 1, 2).setValue(2.0); });
  log("Sample data loaded (13 SKUs, 90 days of sales, seasonal_factor 2.0).");
  recalculate();
}

// SKU, Product, Category, Unit Cost, Stock On Hand, Lead Time Days, Safety Days, Case Size, units sold last 90 days
const SAMPLE_PRODUCTS = [
  ["CAN-8-VAN", "Vanilla Bourbon Soy Candle 8oz", "Candles", 7.2, 140, 21, 7, 12, 353],
  ["CAN-8-CED", "Cedar & Smoke Soy Candle 8oz", "Candles", 7.5, 410, 21, 7, 12, 202],
  ["CAN-8-LAV", "Lavender Fields Soy Candle 8oz", "Candles", 7.4, 380, 21, 7, 12, 171],
  ["CAN-8-CIT", "Citrus Grove Soy Candle 8oz", "Candles", 7.3, 260, 21, 7, 12, 120],
  ["CAN-14-VAN", "Vanilla Bourbon 3-Wick Candle 14oz", "Candles", 13.5, 210, 28, 7, 6, 158],
  ["CAN-14-CED", "Cedar & Smoke 3-Wick Candle 14oz", "Candles", 14.0, 190, 28, 7, 6, 88],
  ["DIF-SEA", "Sea Salt Reed Diffuser", "Diffusers", 11.0, 230, 30, 7, 12, 129],
  ["DIF-FIG", "Black Fig Reed Diffuser", "Diffusers", 11.5, 175, 30, 7, 12, 86],
  ["SET-DISC", "Discovery Set (4 Mini Candles)", "Gift Sets", 19.0, 320, 21, 7, 6, 212],
  ["SET-DUO", "Gift Duo (Candle + Diffuser)", "Gift Sets", 18.5, 150, 28, 7, 6, 72],
  ["ACC-TRIM", "Wick Trimmer", "Accessories", 4.0, 520, 45, 10, 24, 124],
  ["ACC-MATCH", "Matches Jar", "Accessories", 2.5, 640, 45, 10, 24, 177],
  ["ACC-WARM", "Ceramic Candle Warmer", "Accessories", 21.0, 530, 60, 10, 6, 23]
];

// ---------- schedule ----------
function scheduleDaily() {
  removeSchedule();
  ScriptApp.newTrigger("recalculate").timeBased().everyDays(1).atHour(8).create();
  log("Daily recalculation scheduled at 8:00.");
  SpreadsheetApp.getUi().alert("Scheduled: the Reorder sheet will be recalculated every day at 8:00.");
}

function removeSchedule() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === "recalculate") ScriptApp.deleteTrigger(t); });
}
