const ExcelJS = require("exceljs");
const moment = require("moment");
const path = require("path");
const fs = require("fs");

const REPORT_FILE = path.resolve("pattern_signals.xlsx");
const SHEET_NAME = "Signals";

const HEADERS = [
  { header: "Pattern ID", key: "patternId", width: 30 },
  { header: "Symbol", key: "symbol", width: 14 },
  { header: "Crossover Type", key: "crossoverType", width: 20 },
  { header: "Crossover Time", key: "crossoverTime", width: 22 },
  { header: "Crossover Price", key: "crossoverPrice", width: 18 },
  { header: "Signal Candle Time", key: "signalTime", width: 22 },
  { header: "Signal Candle High", key: "signalHigh", width: 20 },
  { header: "Signal Candle Low", key: "signalLow", width: 20 },
  { header: "Signal Candle Close", key: "signalClose", width: 22 },
  { header: "Next Candle Open", key: "nextOpen", width: 18 },
  { header: "Stop Loss Price", key: "stopLoss", width: 18 },
  { header: "Target Price", key: "targetPrice", width: 18 },
  { header: "Run Type", key: "runType", width: 16 },
  { header: "Detected At", key: "detectedAt", width: 22 },
];

const HEADER_FONT = { name: "Arial", bold: true, size: 11, color: { argb: "FFFFFFFF" } };
const HEADER_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F3864" } };
const HEADER_ALIGN = { horizontal: "center", vertical: "middle" };
const BORDER = { style: "thin", color: { argb: "FFBFBFBF" } };
const CELL_BORDER = { top: BORDER, left: BORDER, bottom: BORDER, right: BORDER };
const BULL_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FFE2EFDA" } };
const BEAR_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFCE4D6" } };
const PRICE_FMT = '"₹"#,##0.00';
const DT_FMT = "YYYY-MM-DD HH:mm";

// ─── Workbook helpers ────────────────────────────────────────────

async function loadOrCreate() {
  const workbook = new ExcelJS.Workbook();
  const fileExists = fs.existsSync(REPORT_FILE);

  if (fileExists) {
    await workbook.xlsx.readFile(REPORT_FILE);
  }

  let ws = workbook.getWorksheet(SHEET_NAME);

  if (!ws) {
    ws = workbook.addWorksheet(SHEET_NAME, {
      views: [{ state: "frozen", ySplit: 1 }],
    });
    ws.columns = HEADERS;

    const headerRow = ws.getRow(1);
    headerRow.height = 24;
    headerRow.eachCell((cell) => {
      cell.font = HEADER_FONT;
      cell.fill = HEADER_FILL;
      cell.alignment = HEADER_ALIGN;
      cell.border = CELL_BORDER;
    });
    headerRow.commit();

    ws.autoFilter = {
      from: { row: 1, column: 1 },
      to: { row: 1, column: HEADERS.length },
    };
  } else {
    ws.columns = HEADERS.map((h, i) => ({
      key: h.key,
      width: ws.getColumn(i + 1).width || h.width,
    }));
  }

  return { workbook, ws };
}

function patternExists(ws, patternId) {
  let found = false;
  ws.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return;
    if (row.getCell(1).value === patternId) found = true;
  });
  return found;
}

function styleDataRow(row, isBullish) {
  row.eachCell({ includeEmpty: true }, (cell) => {
    cell.fill = isBullish ? BULL_FILL : BEAR_FILL;
    cell.border = CELL_BORDER;
    cell.font = { name: "Arial", size: 10 };
  });
}

// ─── Signal candle resolution ─────────────────────────────────────
// Bullish: signal candle = greenCandle | SL = redCandle.low
// Bearish: signal candle = redCandle   | SL = greenCandle.high

function resolveSignalAndSL(pattern) {
  if (pattern.crossoverType === "BULLISH_CROSSOVER") {
    const sig = pattern.greenCandle;
    return {
      signalTime: sig.timestamp,
      signalHigh: sig.high,
      signalLow: sig.low,
      signalClose: sig.close,
      stopLoss: pattern.stopLoss,   // ← redCandle.low (correct)
    };
  } else {
    const sig = pattern.redCandle;
    return {
      signalTime: sig.timestamp,
      signalHigh: sig.high ?? null,
      signalLow: sig.low,
      signalClose: sig.close,
      stopLoss: pattern.stopLoss,   // ← greenCandle.high (correct)
    };
  }
}

// ─── Main export ──────────────────────────────────────────────────

async function writePatternToExcel(symbol, pattern, isFirstRun, SEND_FIRST_RUN_NOTIFICATIONS, bcvc) {
  try {
    // ── Guard: mirror Telegram send condition exactly ──────────────
    const shouldRecord = !isFirstRun || (isFirstRun && SEND_FIRST_RUN_NOTIFICATIONS);
    if (!shouldRecord) {
      console.log(`📊 Excel: Skipping — isFirstRun=${isFirstRun}, SEND_FIRST_RUN_NOTIFICATIONS=${SEND_FIRST_RUN_NOTIFICATIONS}`);
      return;
    }

    // ── Validate pattern has required candles ──────────────────────
    if (pattern.crossoverType === "BULLISH_CROSSOVER" && !pattern.greenCandle) {
      console.error(`📊 Excel: BULLISH pattern missing greenCandle for ${symbol} — skipping`);
      return;
    }
    if (pattern.crossoverType === "BEARISH_CROSSOVER" && !pattern.redCandle) {
      console.error(`📊 Excel: BEARISH pattern missing redCandle for ${symbol} — skipping`);
      return;
    }

    const patternId = generatePatternId(symbol, pattern);
    const isBullish = pattern.crossoverType === "BULLISH_CROSSOVER";

    console.log(`📊 Excel: Attempting to write ${isBullish ? "BULLISH" : "BEARISH"} — ${patternId}`);

    const { signalTime, signalHigh, signalLow, signalClose, stopLoss } = resolveSignalAndSL(pattern);

    // Target = 1:1 RR using pattern.entryPrice as entry reference
    const entryRef = pattern.entryPrice;
    const risk = Math.abs(entryRef - stopLoss);
    const targetPrice = isBullish
      ? parseFloat((entryRef + risk).toFixed(2))
      : parseFloat((entryRef - risk).toFixed(2));

    const { workbook, ws } = await loadOrCreate();

    if (patternExists(ws, patternId)) {
      console.log(`📊 Excel: Already recorded — ${patternId}`);
      return;
    }

    const row = ws.addRow({
      patternId,
      symbol,
      crossoverType: isBullish ? "BULLISH" : "BEARISH",
      crossoverTime: pattern.summary.crossoverTime,
      crossoverPrice: pattern.summary.crossoverPrice,
      signalTime,
      signalHigh,
      signalLow,
      signalClose,
      nextOpen: entryRef,    // entry price = signal candle close
      stopLoss,
      targetPrice,
      runType: isFirstRun ? "INITIAL" : "SCHEDULED",
      detectedAt: moment().format(DT_FMT),
    });

    // Apply ₹ format to all price columns
    [5, 7, 8, 9, 10, 11, 12].forEach((col) => {
      const cell = row.getCell(col);
      if (cell.value != null) cell.numFmt = PRICE_FMT;
    });

    styleDataRow(row, isBullish);
    row.commit();

    await workbook.xlsx.writeFile(REPORT_FILE);
    console.log(`📊 Excel saved — ${patternId} | Entry: ₹${entryRef} | SL: ₹${stopLoss} | TP: ₹${targetPrice}`);

  } catch (err) {
    // Surface the full error so nothing silently swallows it
    console.error(`📊 Excel ERROR for ${symbol} [${pattern?.crossoverType}]:`, err.message);
    console.error(err.stack);
  }
}

// ─── Pattern ID — must match index.js exactly ─────────────────────

function generatePatternId(symbol, pattern) {
  const crossoverTs = pattern.crossover.timestampUnix;
  const dir = pattern.crossoverType === "BULLISH_CROSSOVER" ? "BULL" : "BEAR";
  const signalTs = pattern.crossoverType === "BULLISH_CROSSOVER"
    ? pattern.greenCandle.timestampUnix
    : pattern.redCandle.timestampUnix;
  return `${symbol}_${dir}_${crossoverTs}_${signalTs}`;
}

module.exports = { writePatternToExcel };