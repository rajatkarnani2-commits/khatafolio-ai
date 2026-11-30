"use strict";
/* global Office, Excel */
// ============================================================================
// KhataFolio AI — Multi-Client Cash & Stock Passbook Agent
// Simplified, Lot-Aware Selling, Instant In-Memory Calculations
// ============================================================================
const STORAGE_KEY_GEMINI = "KHATAFOLIO_GEMINI_KEY";
const STORAGE_KEY_SESSION_MODE = "KHATAFOLIO_SESSION_ONLY";
const STORAGE_KEY_LOCK_MODE = "KHATAFOLIO_LOCK_FORMULAS";
const STORAGE_KEY_CHARGES = "KHATAFOLIO_CHARGES";
const STORAGE_KEY_TTS = "KHATAFOLIO_TTS_ENABLED";
const GEMINI_ENDPOINT = "https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent";
const MASTER_SHEET_NAME = "Master_Overview";
const ORDER_BOOK_SHEET_NAME = "Order_Book";
const SYSTEM_SHEETS = new Set([MASTER_SHEET_NAME, ORDER_BOOK_SHEET_NAME]);
const BLOCK2_START_ROW = 5;
const BLOCK2_MAX_ROWS = 21;
const BLOCK3_HEADER_ROW = 27;
const BLOCK3_START_ROW = 28;
const GREEN_FILL = "#C6EFCE";
const GREEN_FONT = "#006100";
const RED_FILL = "#FFC7CE";
const RED_FONT = "#9C0006";
const HEADER_FILL = "#0F5C43";
const HEADER_FONT = "#FFFFFF";
const SUBHEADER_FILL = "#E6F4EF";
const SUBHEADER_FONT = "#0B3B2C";
// In-memory Undo stack
const undoStack = [];
let lastReferencedAsset = "";
let isSyncingFromCode = false;
let syncDebounceTimer = null;
// Image attachment state
let attachedImageBase64 = null;
let attachedImageMime = null;
const ASSET_ALIASES = {
    tamo: "TATA MOTORS",
    tatamotors: "TATA MOTORS",
    "tata motors": "TATA MOTORS",
    "tata motrs": "TATA MOTORS",
    tatamtrs: "TATA MOTORS",
    ril: "RELIANCE",
    reliance: "RELIANCE",
    "reliance industries": "RELIANCE",
    tcs: "TCS",
    "tata consultancy": "TCS",
    infy: "INFOSYS",
    infosys: "INFOSYS",
    hdfc: "HDFC BANK",
    hdfcbank: "HDFC BANK",
    "hdfc bank": "HDFC BANK",
    icici: "ICICI BANK",
    icicibank: "ICICI BANK",
    "icici bank": "ICICI BANK",
    sbi: "SBIN",
    sbin: "SBIN",
    "state bank": "SBIN",
    itc: "ITC",
    bharti: "BHARTI AIRTEL",
    airtel: "BHARTI AIRTEL",
    bhartiairtel: "BHARTI AIRTEL",
    lt: "L&T",
    lnt: "L&T",
    larsen: "L&T",
    bajaj: "BAJAJ FINANCE",
    bajfinance: "BAJAJ FINANCE",
    "bajaj finance": "BAJAJ FINANCE",
    maruti: "MARUTI SUZUKI",
    marutisuzuki: "MARUTI SUZUKI",
    adanient: "ADANI ENT",
    adani: "ADANI ENT",
    wipro: "WIPRO",
    hcl: "HCL TECH",
    hcltech: "HCL TECH",
    axis: "AXIS BANK",
    axisbank: "AXIS BANK",
    kotak: "KOTAK BANK",
    kotakbank: "KOTAK BANK",
    sunpharma: "SUN PHARMA",
    titan: "TITAN",
    ultratech: "ULTRATECH CEMENT",
    ntpc: "NTPC",
    powergrid: "POWERGRID",
    ongc: "ONGC",
    coalindia: "COAL INDIA",
    hindalco: "HINDALCO",
    tatasteel: "TATA STEEL",
    "tata steel": "TATA STEEL",
    jswsteel: "JSW STEEL",
    zomato: "ZOMATO",
    paytm: "PAYTM",
    nykaa: "NYKAA",
    irctc: "IRCTC",
    hal: "HAL",
    bel: "BEL",
};
// ============================================================================
// Security, Storage & Formatting Helpers
// ============================================================================
function sanitizeCellText(value) {
    const str = String(value ?? "");
    const trimmed = str.trimStart();
    if (trimmed.startsWith("=") ||
        trimmed.startsWith("+") ||
        trimmed.startsWith("-") ||
        trimmed.startsWith("@")) {
        return `'${str}`;
    }
    return str;
}
function formatINR(amount) {
    const sign = amount < 0 ? "-" : "";
    const abs = Math.abs(Math.round(amount * 100) / 100);
    return `${sign}₹${abs.toLocaleString("en-IN", { maximumFractionDigits: 2 })}`;
}
function getStoredApiKey() {
    const sessionOnly = localStorage.getItem(STORAGE_KEY_SESSION_MODE) === "true";
    const key = sessionOnly
        ? sessionStorage.getItem(STORAGE_KEY_GEMINI) || ""
        : localStorage.getItem(STORAGE_KEY_GEMINI) || "";
    return { key, sessionOnly };
}
function saveApiKey(key, sessionOnly) {
    localStorage.setItem(STORAGE_KEY_SESSION_MODE, sessionOnly ? "true" : "false");
    if (sessionOnly) {
        sessionStorage.setItem(STORAGE_KEY_GEMINI, key);
        localStorage.removeItem(STORAGE_KEY_GEMINI);
    }
    else {
        localStorage.setItem(STORAGE_KEY_GEMINI, key);
        sessionStorage.removeItem(STORAGE_KEY_GEMINI);
    }
}
function clearApiKey() {
    localStorage.removeItem(STORAGE_KEY_GEMINI);
    sessionStorage.removeItem(STORAGE_KEY_GEMINI);
}
function getChargesConfig() {
    try {
        const raw = localStorage.getItem(STORAGE_KEY_CHARGES);
        if (raw) {
            const parsed = JSON.parse(raw);
            return {
                brokeragePct: Number(parsed.brokeragePct) || 0,
                sttPct: Number(parsed.sttPct) || 0,
                otherPct: Number(parsed.otherPct) || 0,
            };
        }
    }
    catch {
        // ignore
    }
    return { brokeragePct: 0, sttPct: 0, otherPct: 0 };
}
function saveChargesConfig(cfg) {
    localStorage.setItem(STORAGE_KEY_CHARGES, JSON.stringify(cfg));
}
function computeTotalCharges(turnover, cfg) {
    const totalPct = cfg.brokeragePct + cfg.sttPct + cfg.otherPct;
    if (totalPct <= 0)
        return 0;
    return Math.round(turnover * (totalPct / 100) * 100) / 100;
}
function isLockFormulasEnabled() {
    return localStorage.getItem(STORAGE_KEY_LOCK_MODE) === "true";
}
function setLockFormulasEnabled(enabled) {
    localStorage.setItem(STORAGE_KEY_LOCK_MODE, enabled ? "true" : "false");
}
function isTtsEnabled() {
    return localStorage.getItem(STORAGE_KEY_TTS) === "true";
}
function setTtsEnabled(enabled) {
    localStorage.setItem(STORAGE_KEY_TTS, enabled ? "true" : "false");
}
function speakFeedback(text) {
    if (!isTtsEnabled() || !("speechSynthesis" in window))
        return;
    try {
        window.speechSynthesis.cancel();
        const utter = new SpeechSynthesisUtterance(text.replace(/₹/g, "rupees ").slice(0, 220));
        utter.lang = "en-IN";
        utter.rate = 1.05;
        window.speechSynthesis.speak(utter);
    }
    catch {
        // ignore
    }
}
// ============================================================================
// Fuzzy Asset & Client Normalization
// ============================================================================
function levenshtein(a, b) {
    const m = a.length;
    const n = b.length;
    const dp = Array.from({ length: m + 1 }, () => Array(n + 1).fill(0));
    for (let i = 0; i <= m; i++)
        dp[i][0] = i;
    for (let j = 0; j <= n; j++)
        dp[0][j] = j;
    for (let i = 1; i <= m; i++) {
        for (let j = 1; j <= n; j++) {
            const cost = a[i - 1] === b[j - 1] ? 0 : 1;
            dp[i][j] = Math.min(dp[i - 1][j] + 1, dp[i][j - 1] + 1, dp[i - 1][j - 1] + cost);
        }
    }
    return dp[m][n];
}
function normalizeAssetName(rawAsset, knownAssets) {
    const cleaned = rawAsset.trim().replace(/\s+/g, " ");
    const lower = cleaned.toLowerCase();
    const compact = lower.replace(/[^a-z0-9]/g, "");
    if (ASSET_ALIASES[lower])
        return ASSET_ALIASES[lower];
    if (ASSET_ALIASES[compact])
        return ASSET_ALIASES[compact];
    const upper = cleaned.toUpperCase();
    let bestMatch = upper;
    let bestDist = Infinity;
    for (const known of knownAssets) {
        const dist = levenshtein(upper, known.toUpperCase());
        const maxLen = Math.max(upper.length, known.length);
        if (dist <= Math.max(2, Math.floor(maxLen * 0.28)) && dist < bestDist) {
            bestDist = dist;
            bestMatch = known.toUpperCase();
        }
    }
    return bestMatch;
}
function matchClientName(rawClient, existingSheets) {
    const target = rawClient.trim().toLowerCase();
    if (!target)
        return null;
    for (const name of existingSheets) {
        if (name.toLowerCase() === target)
            return name;
    }
    let best = null;
    let bestDist = Infinity;
    for (const name of existingSheets) {
        if (name.toLowerCase().startsWith(target) || target.startsWith(name.toLowerCase())) {
            return name;
        }
        const d = levenshtein(target, name.toLowerCase());
        if (d <= 2 && d < bestDist) {
            bestDist = d;
            best = name;
        }
    }
    return best;
}
function sanitizeSheetName(name) {
    return name.replace(/[\\/*?:[\]]/g, "").trim().slice(0, 31) || "Client";
}
function isClientSheetName(name) {
    return !SYSTEM_SHEETS.has(name) && !name.startsWith("Statement_");
}
function formatTimestamp(inputTime) {
    const now = new Date();
    const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
    const dd = String(now.getDate()).padStart(2, "0");
    const mmm = months[now.getMonth()];
    const yyyy = now.getFullYear();
    if (inputTime && inputTime.trim()) {
        const cleaned = inputTime.trim();
        if (/\d{2}-[A-Za-z]{3}-\d{4}/.test(cleaned))
            return cleaned;
        return `${dd}-${mmm}-${yyyy} ${cleaned}`;
    }
    let hours = now.getHours();
    const ampm = hours >= 12 ? "PM" : "AM";
    hours = hours % 12 || 12;
    const mins = String(now.getMinutes()).padStart(2, "0");
    const secs = String(now.getSeconds()).padStart(2, "0");
    return `${dd}-${mmm}-${yyyy} ${String(hours).padStart(2, "0")}:${mins}:${secs} ${ampm}`;
}
// ============================================================================
// Multimodal Gemini 3.5 Flash-Lite Parser (Voice, Text & Image Screenshots)
// ============================================================================
async function parseCommandWithGemini(rawText, apiKey, imageBase64, imageMime) {
    const systemInstruction = `You are KhataFolio AI's smart JSON parser and Passbook Agent for an Indian stock broker.
You parse chat commands, spoken Hindi/Hinglish/English trades, OR scanned screenshots/photos of Indian broker holdings.

Return ONLY a single valid JSON object matching one of these:

1. BUY (single or multi-client split):
{
  "operation": "BUY",
  "asset": "Tata Motors",
  "price": 250,
  "timestamp": "10:30 AM",
  "allocations": [{ "client": "Rajat", "qty": 100 }]
}

2. SELL (with optional lot buy-price awareness):
If the user specifies which lot/purchase price is being sold (e.g. "Sold 100 Tata Motors bought at 250 at 320" or "Rajat sold earlier 250 lot at 300"):
{
  "operation": "SELL",
  "asset": "Tata Motors",
  "price": 320,
  "fromBuyPrice": 250,
  "timestamp": "02:15 PM",
  "allocations": [{ "client": "Rajat", "qty": 100, "fromBuyPrice": 250 }]
}
If no lot is specified, fromBuyPrice is omitted and FIFO (oldest purchase first) is used.

3. FUNDS_IN or FUNDS_OUT (Cash Deposits/Withdrawals):
{ "operation": "FUNDS_IN" | "FUNDS_OUT", "client": "Rajat", "amount": 500000, "timestamp": "10:30 AM" }

4. BATCH_HOLDINGS (from attached screenshot/photo OR bulk holdings list):
{
  "operation": "BATCH_HOLDINGS",
  "client": "Rajat",
  "holdings": [
    { "asset": "TATA MOTORS", "qty": 100, "avgBuyPrice": 250 },
    { "asset": "RELIANCE", "qty": 50, "avgBuyPrice": 2900 }
  ]
}

5. CREATE_CLIENTS:
{ "operation": "CREATE_CLIENTS", "clients": ["Raj", "Rajat"] }

6. STATEMENT:
{ "operation": "STATEMENT", "client": "Rajat" }

7. QUERY:
{ "operation": "QUERY", "queryType": "CASH_ABOVE" | "CLIENT_HOLDINGS" | "CLIENT_SUMMARY" | "ALL_CLIENTS", "threshold": 50000, "client": "optional" }

CRITICAL RULES:
- Distinguish quantity vs sell/buy price accurately (e.g. "Rajat sold 100 shares at 320" -> qty=100, price=320).
- If the user mentions an earlier purchase price (e.g. "jo 250 me kharida tha", "bought at 250"), extract fromBuyPrice=250.
- When an image is attached, extract stock name, quantity, and buy price into operation "BATCH_HOLDINGS".`;
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const parts = [];
    const promptText = rawText.trim() || (imageBase64 ? "Scan this portfolio image and extract all stock holdings, quantities, and buy prices into BATCH_HOLDINGS." : "");
    parts.push({ text: promptText });
    if (imageBase64 && imageMime) {
        parts.push({
            inlineData: {
                mimeType: imageMime,
                data: imageBase64,
            },
        });
    }
    const response = await fetch(`${GEMINI_ENDPOINT}?key=${encodeURIComponent(apiKey)}`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
            systemInstruction: { parts: [{ text: systemInstruction }] },
            contents: [{ role: "user", parts }],
            generationConfig: {
                responseMimeType: "application/json",
                temperature: 0.1,
            },
        }),
    });
    if (!response.ok) {
        const errText = await response.text();
        throw new Error(`Gemini API error (${response.status}): ${errText.slice(0, 180)}`);
    }
    const data = await response.json();
    const text = data?.candidates?.[0]?.content?.parts?.[0]?.text;
    if (!text)
        throw new Error("Gemini returned an empty response.");
    return JSON.parse(text);
}
// ============================================================================
// Batched Office.js Passbook Engine (Simplified Cash & Inventory)
// ============================================================================
function parseNum(v) {
    if (typeof v === "number")
        return isNaN(v) ? 0 : v;
    const cleaned = String(v ?? "").replace(/[₹,\s]/g, "");
    const n = parseFloat(cleaned);
    return isNaN(n) ? 0 : n;
}
function buildEmptyClientState(sheetName) {
    return {
        sheetName,
        availableCash: 0,
        totalInvested: 0,
        realizedPnl: 0,
        overallNetPnl: 0,
        totalSharesHeld: 0,
        lastActivity: "—",
        holdings: [],
        logs: [],
        dirty: true,
    };
}
function cloneClientMap(map) {
    const copy = new Map();
    for (const [k, v] of map.entries()) {
        copy.set(k, JSON.parse(JSON.stringify(v)));
    }
    return copy;
}
/** Reconstructs purchase lots from client's chronological audit log */
function reconstructLotsForHolding(asset, logs) {
    const lots = [];
    for (const l of logs) {
        if (l.asset !== asset)
            continue;
        const qty = Number(l.qty) || 0;
        const price = Number(l.price) || 0;
        if (l.action === "BUY" || l.action === "HOLDING_SCAN") {
            lots.push({ qty, buyPrice: price, buyTime: l.exactDateTime });
        }
        else if (l.action === "SELL") {
            let rem = qty;
            while (rem > 0 && lots.length > 0) {
                const lot = lots[0];
                const take = Math.min(rem, lot.qty);
                lot.qty -= take;
                rem -= take;
                if (lot.qty <= 0)
                    lots.shift();
            }
        }
    }
    return lots.filter((lot) => lot.qty > 0);
}
function parseClientSheetValues(sheetName, values) {
    const state = buildEmptyClientState(sheetName);
    state.dirty = false;
    if (!values || values.length < 2)
        return state;
    // Block 1: Rows 1-2 (Simplified Cash & Profit Position)
    const r2 = values[1] || [];
    state.availableCash = parseNum(r2[1]);
    state.totalInvested = parseNum(r2[2]);
    state.realizedPnl = parseNum(r2[3]);
    state.overallNetPnl = parseNum(r2[4]);
    state.totalSharesHeld = parseNum(r2[5]);
    // Block 3: Audit Log (read first so lots can be reconstructed accurately)
    for (let r = BLOCK3_START_ROW - 1; r < values.length; r++) {
        const row = values[r];
        if (!row || !row[0])
            continue;
        state.logs.push({
            exactDateTime: String(row[0] ?? ""),
            action: String(row[1] ?? ""),
            asset: String(row[2] ?? ""),
            qty: row[3] === "" ? "" : parseNum(row[3]),
            price: row[4] === "" ? "" : parseNum(row[4]),
            cashInOut: parseNum(row[5]),
            leftoverShares: row[6] === "" ? "" : parseNum(row[6]),
            runningCashBalance: parseNum(row[7]),
            holdingTimeline: String(row[8] ?? ""),
            detailedExplanation: String(row[9] ?? ""),
        });
    }
    // Block 2: Rows 5-25 (Simplified Stock Inventory)
    for (let r = BLOCK2_START_ROW - 1; r < BLOCK2_START_ROW - 1 + BLOCK2_MAX_ROWS; r++) {
        const row = values[r];
        if (!row || !row[0])
            continue;
        const asset = String(row[0]).trim();
        if (!asset)
            continue;
        const totalBought = parseNum(row[1]);
        const soldQty = parseNum(row[2]);
        const leftoverShares = parseNum(row[3]);
        const avgBuyPrice = parseNum(row[4]);
        const investedCostBasis = parseNum(row[5]);
        const firstBuyTime = String(row[6] ?? "");
        const lastTradeTime = String(row[7] ?? "");
        const lots = reconstructLotsForHolding(asset, state.logs);
        state.holdings.push({
            asset,
            totalBought,
            soldQty,
            leftoverShares,
            avgBuyPrice,
            investedCostBasis,
            firstBuyTime,
            lastTradeTime,
            lots,
        });
    }
    if (state.logs.length > 0) {
        state.lastActivity = state.logs[state.logs.length - 1].exactDateTime;
    }
    return state;
}
function recalculateClientSummary(state) {
    let totalCost = 0;
    let totalShares = 0;
    for (const h of state.holdings) {
        if (h.leftoverShares > 0) {
            if (h.lots.length > 0) {
                const sumCost = h.lots.reduce((acc, lot) => acc + lot.qty * lot.buyPrice, 0);
                const sumQty = h.lots.reduce((acc, lot) => acc + lot.qty, 0);
                h.leftoverShares = sumQty;
                h.avgBuyPrice = sumQty > 0 ? Math.round((sumCost / sumQty) * 100) / 100 : h.avgBuyPrice;
                h.investedCostBasis = Math.round(sumCost * 100) / 100;
            }
            else {
                h.investedCostBasis = Math.round(h.leftoverShares * h.avgBuyPrice * 100) / 100;
            }
            totalCost += h.investedCostBasis;
            totalShares += h.leftoverShares;
        }
        else {
            h.investedCostBasis = 0;
        }
    }
    state.totalInvested = Math.round(totalCost * 100) / 100;
    state.totalSharesHeld = totalShares;
    // Net Account Position = Available Cash + Realized Profit
    state.overallNetPnl = Math.round((state.availableCash + state.realizedPnl) * 100) / 100;
    state.dirty = true;
}
function styleRange(range, fillColor, fontColor, bold = true) {
    range.format.fill.color = fillColor;
    range.format.font.color = fontColor;
    range.format.font.bold = bold;
}
function writeClientSheetBatched(sheet, state, supportsProtection, supportsAutofit, lockFormulas) {
    if (supportsProtection)
        sheet.protection.unprotect();
    // Block 1: Simplified Cash & Account Position (Rows 1-2)
    const r1 = sheet.getRange("A1:F1");
    r1.values = [[
            "Client", "Available Cash Balance (₹)", "Total Invested Cost (₹)",
            "Realized Profit / Loss (₹)", "Net Account Position (₹)", "Total Shares Held",
        ]];
    styleRange(r1, HEADER_FILL, HEADER_FONT, true);
    const r2 = sheet.getRange("A2:F2");
    r2.values = [[
            sanitizeCellText(state.sheetName), state.availableCash,
            state.totalInvested, state.realizedPnl, state.overallNetPnl, state.totalSharesHeld,
        ]];
    r2.numberFormat = [["@", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "#,##0"]];
    styleRange(sheet.getRange("B2"), state.availableCash < 0 ? RED_FILL : GREEN_FILL, state.availableCash < 0 ? RED_FONT : GREEN_FONT);
    styleRange(sheet.getRange("D2"), state.realizedPnl >= 0 ? GREEN_FILL : RED_FILL, state.realizedPnl >= 0 ? GREEN_FONT : RED_FONT);
    styleRange(sheet.getRange("E2"), state.overallNetPnl >= 0 ? GREEN_FILL : RED_FILL, state.overallNetPnl >= 0 ? GREEN_FONT : RED_FONT);
    // Block 2: Simplified Stock Inventory (Rows 4-25)
    // Removed live price, margins, market values, target, stop loss
    const r4 = sheet.getRange("A4:H4");
    r4.values = [[
            "Share / Asset", "Total Bought Qty", "Sold Qty", "Holding / Leftover Qty",
            "Avg Buy Price (₹)", "Invested Cost Basis (₹)", "First Purchased", "Last Traded",
        ]];
    styleRange(r4, SUBHEADER_FILL, SUBHEADER_FONT, true);
    const b2Rows = [];
    for (let i = 0; i < BLOCK2_MAX_ROWS; i++) {
        const h = state.holdings[i];
        if (h) {
            b2Rows.push([
                sanitizeCellText(h.asset), h.totalBought, h.soldQty, h.leftoverShares,
                h.avgBuyPrice, h.investedCostBasis, sanitizeCellText(h.firstBuyTime), sanitizeCellText(h.lastTradeTime),
            ]);
        }
        else {
            b2Rows.push(["", "", "", "", "", "", "", ""]);
        }
    }
    sheet.getRange(`A${BLOCK2_START_ROW}:H${BLOCK2_START_ROW + BLOCK2_MAX_ROWS - 1}`).values = b2Rows;
    // Clear obsolete columns I:L if they existed from prior versions
    try {
        sheet.getRange(`I1:L${BLOCK2_START_ROW + BLOCK2_MAX_ROWS}`).clear(Excel.ClearApplyTo.all);
    }
    catch {
        // ignore
    }
    // Block 3: Passbook Audit Log (Row 27+)
    const r27 = sheet.getRange(`A${BLOCK3_HEADER_ROW}:J${BLOCK3_HEADER_ROW}`);
    r27.values = [[
            "Exact Date & Time", "Action", "Share / Asset", "Qty", "Price (₹)", "Cash In / Out (₹)",
            "Leftover Shares", "Running Cash Balance (₹)", "Holding Timeline", "Passbook Explanation (With Lot Proof)",
        ]];
    styleRange(r27, HEADER_FILL, HEADER_FONT, true);
    if (state.logs.length > 0) {
        const logRows = state.logs.map((l) => [
            sanitizeCellText(l.exactDateTime), sanitizeCellText(l.action), sanitizeCellText(l.asset),
            l.qty, l.price, l.cashInOut, l.leftoverShares,
            l.runningCashBalance, sanitizeCellText(l.holdingTimeline), sanitizeCellText(l.detailedExplanation),
        ]);
        sheet.getRange(`A${BLOCK3_START_ROW}:J${BLOCK3_START_ROW + logRows.length - 1}`).values = logRows;
        for (let i = 0; i < state.logs.length; i++) {
            const l = state.logs[i];
            const rowNum = BLOCK3_START_ROW + i;
            const isCashIn = l.action === "SELL" || l.action === "FUNDS_IN" || l.action === "DIVIDEND";
            const isCashOut = l.action === "BUY" || l.action === "FUNDS_OUT";
            if (isCashIn || isCashOut) {
                styleRange(sheet.getRange(`F${rowNum}`), isCashIn ? GREEN_FILL : RED_FILL, isCashIn ? GREEN_FONT : RED_FONT);
                styleRange(sheet.getRange(`B${rowNum}`), isCashIn ? GREEN_FILL : RED_FILL, isCashIn ? GREEN_FONT : RED_FONT);
            }
            if (l.runningCashBalance < 0) {
                styleRange(sheet.getRange(`H${rowNum}`), RED_FILL, RED_FONT);
            }
        }
    }
    if (supportsAutofit)
        sheet.getRange("A:J").format.autofitColumns();
    if (supportsProtection && lockFormulas) {
        sheet.protection.protect({ allowInsertRows: false, allowDeleteRows: false, allowFormatCells: true });
    }
}
function writeMasterOverviewBatched(masterSheet, clients, supportsProtection, supportsAutofit, lockFormulas, includeChart) {
    if (supportsProtection)
        masterSheet.protection.unprotect();
    masterSheet.position = 0;
    const hRange = masterSheet.getRange("A1:G1");
    hRange.values = [[
            "Client Sheet", "Available Cash Balance (₹)", "Total Invested Cost (₹)",
            "Realized Profit / Loss (₹)", "Net Account Position (₹)", "Active Stocks Count", "Last Activity Timestamp",
        ]];
    styleRange(hRange, HEADER_FILL, HEADER_FONT, true);
    if (clients.length > 0) {
        const rows = clients.map((c) => [
            sanitizeCellText(c.sheetName), c.availableCash, c.totalInvested,
            c.realizedPnl, c.overallNetPnl, c.holdings.filter((h) => h.leftoverShares > 0).length, sanitizeCellText(c.lastActivity),
        ]);
        const endRow = 1 + rows.length;
        const dataRange = masterSheet.getRange(`A2:G${endRow}`);
        dataRange.values = rows;
        dataRange.numberFormat = Array(rows.length).fill([
            "@", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "#,##0", "@",
        ]);
        for (let i = 0; i < clients.length; i++) {
            const c = clients[i];
            const r = i + 2;
            styleRange(masterSheet.getRange(`B${r}`), c.availableCash < 0 ? RED_FILL : GREEN_FILL, c.availableCash < 0 ? RED_FONT : GREEN_FONT);
            styleRange(masterSheet.getRange(`D${r}`), c.realizedPnl >= 0 ? GREEN_FILL : RED_FILL, c.realizedPnl >= 0 ? GREEN_FONT : RED_FONT);
            styleRange(masterSheet.getRange(`E${r}`), c.overallNetPnl >= 0 ? GREEN_FILL : RED_FILL, c.overallNetPnl >= 0 ? GREEN_FONT : RED_FONT);
        }
        if (includeChart) {
            try {
                const chartRange = masterSheet.getRange(`A1:B${endRow}`);
                const chart = masterSheet.charts.add(Excel.ChartType.columnClustered, chartRange, Excel.ChartSeriesBy.columns);
                chart.title.text = "KhataFolio AI — Client Passbook Balances (₹)";
                chart.setPosition(`A${endRow + 3}`, `G${endRow + 18}`);
            }
            catch {
                // optional chart
            }
        }
    }
    if (supportsAutofit)
        masterSheet.getRange("A:G").format.autofitColumns();
    if (supportsProtection && lockFormulas) {
        masterSheet.protection.protect({ allowInsertRows: false, allowDeleteRows: false, allowFormatCells: true });
    }
}
// ============================================================================
// Lot-Aware Trade Execution Engine
// ============================================================================
function applyTradeToState(cState, action, asset, qty, price, ts, chargesCfg, fromBuyPrice) {
    const turnover = Math.round(qty * price * 100) / 100;
    const charges = computeTotalCharges(turnover, chargesCfg);
    const chargeNote = charges > 0 ? ` | Charges: ${formatINR(charges)}` : "";
    if (action === "BUY") {
        const totalOut = Math.round((turnover + charges) * 100) / 100;
        let pos = cState.holdings.find((h) => h.asset === asset);
        if (!pos) {
            pos = {
                asset,
                firstBuyTime: ts,
                lastTradeTime: ts,
                totalBought: 0,
                soldQty: 0,
                leftoverShares: 0,
                avgBuyPrice: 0,
                investedCostBasis: 0,
                lots: [],
            };
            cState.holdings.push(pos);
        }
        // Add new purchase lot
        pos.lots.push({ qty, buyPrice: price, buyTime: ts });
        pos.totalBought += qty;
        pos.lastTradeTime = ts;
        // Recalculate average buy price & leftover
        const totalQty = pos.lots.reduce((acc, l) => acc + l.qty, 0);
        const totalCost = pos.lots.reduce((acc, l) => acc + l.qty * l.buyPrice, 0);
        pos.leftoverShares = totalQty;
        pos.avgBuyPrice = totalQty > 0 ? Math.round((totalCost / totalQty) * 100) / 100 : price;
        pos.investedCostBasis = Math.round(totalCost * 100) / 100;
        cState.availableCash = Math.round((cState.availableCash - totalOut) * 100) / 100;
        cState.lastActivity = ts;
        cState.logs.push({
            exactDateTime: ts,
            action: "BUY",
            asset,
            qty,
            price,
            cashInOut: -totalOut,
            leftoverShares: pos.leftoverShares,
            runningCashBalance: cState.availableCash,
            holdingTimeline: "New Lot Added",
            detailedExplanation: `Bought ${qty} ${asset} @ ${formatINR(price)} (Cash Out: -${formatINR(totalOut)}${chargeNote}). Avg Buy: ${formatINR(pos.avgBuyPrice)}. Remaining: ${pos.leftoverShares} shares.`,
        });
        recalculateClientSummary(cState);
        const alert = cState.availableCash < 0 ? `[MARGIN ALERT] ${cState.sheetName} cash negative: ${formatINR(cState.availableCash)}` : undefined;
        return { ok: true, summary: `${cState.sheetName}: BUY ${qty} ${asset} @ ${formatINR(price)} (-${formatINR(totalOut)})`, alert };
    }
    // =================== SELL (Smart Lot-Aware Matching) ===================
    const pos = cState.holdings.find((h) => h.asset === asset);
    const avail = pos ? pos.leftoverShares : 0;
    if (!pos || avail < qty) {
        return { ok: false, summary: `BLOCKED: ${cState.sheetName} only has ${avail} shares of ${asset}, cannot sell ${qty}.` };
    }
    // If user specified a particular buy price lot (e.g. "from the 250 lot")
    // Sort or prioritize matching lots
    if (fromBuyPrice && fromBuyPrice > 0) {
        pos.lots.sort((a, b) => {
            const aMatch = Math.abs(a.buyPrice - fromBuyPrice) < 0.01;
            const bMatch = Math.abs(b.buyPrice - fromBuyPrice) < 0.01;
            if (aMatch && !bMatch)
                return -1;
            if (!aMatch && bMatch)
                return 1;
            return 0; // maintain FIFO for rest
        });
    }
    // Deduct from lots and compute exact cost basis and realized profit
    let remainingToSell = qty;
    let totalCostBasis = 0;
    const lotsUsed = [];
    while (remainingToSell > 0 && pos.lots.length > 0) {
        const lot = pos.lots[0];
        const take = Math.min(remainingToSell, lot.qty);
        totalCostBasis += take * lot.buyPrice;
        lotsUsed.push(`${take} sh @ ${formatINR(lot.buyPrice)}`);
        lot.qty -= take;
        remainingToSell -= take;
        if (lot.qty <= 0)
            pos.lots.shift();
    }
    // If lots were empty but leftoverShares > 0 (e.g. from older imported sheet), fallback to avgBuyPrice
    if (remainingToSell > 0) {
        totalCostBasis += remainingToSell * pos.avgBuyPrice;
        lotsUsed.push(`${remainingToSell} sh @ Avg ${formatINR(pos.avgBuyPrice)}`);
    }
    const netIn = Math.round((turnover - charges) * 100) / 100;
    const realizedTradePnl = Math.round((netIn - totalCostBasis) * 100) / 100;
    pos.soldQty += qty;
    pos.lastTradeTime = ts;
    // Recalculate remaining shares and avg buy price of remaining inventory
    const remainingQty = pos.lots.reduce((acc, l) => acc + l.qty, 0);
    const remainingCost = pos.lots.reduce((acc, l) => acc + l.qty * l.buyPrice, 0);
    pos.leftoverShares = remainingQty;
    pos.avgBuyPrice = remainingQty > 0 ? Math.round((remainingCost / remainingQty) * 100) / 100 : pos.avgBuyPrice;
    pos.investedCostBasis = Math.round(remainingCost * 100) / 100;
    // Instant cash credit into available cash passbook
    cState.availableCash = Math.round((cState.availableCash + netIn) * 100) / 100;
    cState.realizedPnl = Math.round((cState.realizedPnl + realizedTradePnl) * 100) / 100;
    cState.lastActivity = ts;
    const pnlLabel = realizedTradePnl >= 0 ? `PROFIT: +${formatINR(realizedTradePnl)}` : `LOSS: ${formatINR(realizedTradePnl)}`;
    const lotDesc = lotsUsed.join(" + ");
    cState.logs.push({
        exactDateTime: ts,
        action: "SELL",
        asset,
        qty,
        price,
        cashInOut: netIn,
        leftoverShares: pos.leftoverShares,
        runningCashBalance: cState.availableCash,
        holdingTimeline: `Sold from: ${lotDesc}`,
        detailedExplanation: `Sold ${qty} ${asset} @ ${formatINR(price)} (Cash In: +${formatINR(netIn)}${chargeNote} | Sold lot: ${lotDesc} -> ${pnlLabel}). Remaining: ${pos.leftoverShares} shares.`,
    });
    recalculateClientSummary(cState);
    return { ok: true, summary: `${cState.sheetName}: SELL ${qty} ${asset} @ ${formatINR(price)} (${pnlLabel} from lot ${lotDesc})` };
}
async function executeCommandBatch(commands) {
    return Excel.run(async (context) => {
        const supportsAutofit = Office.context.requirements.isSetSupported("ExcelApi", "1.2");
        const supportsProtection = Office.context.requirements.isSetSupported("ExcelApi", "1.2");
        const lockFormulas = isLockFormulasEnabled();
        const chargesCfg = getChargesConfig();
        const sheets = context.workbook.worksheets;
        sheets.load("items/name");
        await context.sync();
        const existingNames = sheets.items.map((s) => s.name);
        let masterSheet = sheets.items.find((s) => s.name === MASTER_SHEET_NAME);
        const createdMaster = !masterSheet;
        if (!masterSheet)
            masterSheet = sheets.add(MASTER_SHEET_NAME);
        const clientSheets = sheets.items.filter((s) => isClientSheetName(s.name));
        const usedRanges = clientSheets.map((s) => s.getUsedRangeOrNullObject());
        usedRanges.forEach((ur) => ur.load("values"));
        await context.sync();
        const clientMap = new Map();
        const knownAssetsSet = new Set();
        for (let i = 0; i < clientSheets.length; i++) {
            const s = clientSheets[i];
            const ur = usedRanges[i];
            const vals = ur.isNullObject ? [] : ur.values;
            const parsed = parseClientSheetValues(s.name, vals);
            parsed.holdings.forEach((h) => knownAssetsSet.add(h.asset));
            clientMap.set(s.name, parsed);
        }
        // Save Undo snapshot
        const isReadOnly = commands.every((c) => c.operation === "QUERY");
        if (!isReadOnly) {
            undoStack.push(cloneClientMap(clientMap));
            if (undoStack.length > 10)
                undoStack.shift();
        }
        const knownAssets = Array.from(knownAssetsSet);
        const alerts = [];
        const summaryLines = [];
        const newlyCreatedSheets = new Map();
        const getClient = (raw, autoCreate = false) => {
            const m = matchClientName(raw, Array.from(clientMap.keys()));
            if (m)
                return clientMap.get(m) || null;
            if (autoCreate && raw.trim()) {
                const clean = sanitizeSheetName(raw);
                if (!existingNames.includes(clean)) {
                    const ws = sheets.add(clean);
                    newlyCreatedSheets.set(clean, ws);
                }
                const empty = buildEmptyClientState(clean);
                clientMap.set(clean, empty);
                summaryLines.push(`Auto-created client passbook: ${clean}`);
                return empty;
            }
            return null;
        };
        const resolveAsset = (rawAsset, cState) => {
            const trimmed = (rawAsset || "").trim();
            if (trimmed && !/^(unknown|inferred|none|n\/a)$/i.test(trimmed)) {
                const norm = normalizeAssetName(trimmed, knownAssets);
                lastReferencedAsset = norm;
                return norm;
            }
            if (cState && cState.holdings.length > 0) {
                return cState.holdings[cState.holdings.length - 1].asset;
            }
            return lastReferencedAsset;
        };
        for (const cmd of commands) {
            const ts = formatTimestamp(cmd.timestamp);
            if (cmd.operation === "CREATE_CLIENTS") {
                const names = (cmd.clients || []).map(sanitizeSheetName).filter(Boolean);
                for (const name of names) {
                    if (!clientMap.has(name) && !existingNames.includes(name)) {
                        const ws = sheets.add(name);
                        newlyCreatedSheets.set(name, ws);
                        clientMap.set(name, buildEmptyClientState(name));
                        summaryLines.push(`Created client passbook: ${name}`);
                    }
                }
            }
            else if (cmd.operation === "FUNDS_IN" || cmd.operation === "FUNDS_OUT") {
                const c = getClient(cmd.client || "", cmd.operation === "FUNDS_IN");
                if (!c)
                    return { ok: false, message: `Client "${cmd.client}" not found.` };
                const amt = Math.abs(cmd.amount || 0);
                const signed = cmd.operation === "FUNDS_IN" ? amt : -amt;
                c.availableCash = Math.round((c.availableCash + signed) * 100) / 100;
                c.lastActivity = ts;
                c.logs.push({
                    exactDateTime: ts,
                    action: cmd.operation,
                    asset: "CASH",
                    qty: "",
                    price: "",
                    cashInOut: signed,
                    leftoverShares: "",
                    runningCashBalance: c.availableCash,
                    holdingTimeline: "—",
                    detailedExplanation: `${cmd.operation}: ${signed >= 0 ? "+" : "-"}${formatINR(amt)}. Running Cash Balance: ${formatINR(c.availableCash)}.`,
                });
                recalculateClientSummary(c);
                if (c.availableCash < 0)
                    alerts.push(`[MARGIN ALERT] ${c.sheetName} cash negative: ${formatINR(c.availableCash)}`);
                summaryLines.push(`${c.sheetName}: ${cmd.operation} ${formatINR(amt)} | Balance: ${formatINR(c.availableCash)}`);
            }
            else if (cmd.operation === "BUY" || cmd.operation === "SELL") {
                const price = cmd.price || 0;
                for (const alloc of cmd.allocations || []) {
                    const c = getClient(alloc.client, cmd.operation === "BUY");
                    if (!c)
                        return { ok: false, message: `Client "${alloc.client}" not found.` };
                    const asset = resolveAsset(cmd.asset, c);
                    if (!asset)
                        return { ok: false, message: "Could not determine stock/asset name." };
                    const fromBuyPrice = alloc.fromBuyPrice || cmd.fromBuyPrice;
                    const res = applyTradeToState(c, cmd.operation, asset, Math.abs(alloc.qty), price, ts, chargesCfg, fromBuyPrice);
                    if (!res.ok)
                        return { ok: false, message: res.summary };
                    summaryLines.push(res.summary);
                    if (res.alert)
                        alerts.push(res.alert);
                }
            }
            else if (cmd.operation === "BATCH_HOLDINGS") {
                const targetClientName = cmd.client || Array.from(clientMap.keys())[0] || "Client1";
                const c = getClient(targetClientName, true);
                const holdingsList = cmd.holdings || [];
                for (const item of holdingsList) {
                    const asset = normalizeAssetName(item.asset, knownAssets);
                    const qty = Number(item.qty) || 0;
                    const buyPrice = Number(item.avgBuyPrice) || 0;
                    if (qty <= 0 || buyPrice <= 0)
                        continue;
                    let pos = c.holdings.find((h) => h.asset === asset);
                    if (!pos) {
                        pos = {
                            asset,
                            firstBuyTime: ts,
                            lastTradeTime: ts,
                            totalBought: qty,
                            soldQty: 0,
                            leftoverShares: qty,
                            avgBuyPrice: buyPrice,
                            investedCostBasis: Math.round(qty * buyPrice * 100) / 100,
                            lots: [{ qty, buyPrice, buyTime: ts }],
                        };
                        c.holdings.push(pos);
                    }
                    else {
                        pos.lots.push({ qty, buyPrice, buyTime: ts });
                        pos.totalBought += qty;
                        const tQty = pos.lots.reduce((acc, l) => acc + l.qty, 0);
                        const tCost = pos.lots.reduce((acc, l) => acc + l.qty * l.buyPrice, 0);
                        pos.leftoverShares = tQty;
                        pos.avgBuyPrice = Math.round((tCost / tQty) * 100) / 100;
                        pos.investedCostBasis = Math.round(tCost * 100) / 100;
                    }
                    c.logs.push({
                        exactDateTime: ts,
                        action: "HOLDING_SCAN",
                        asset,
                        qty,
                        price: buyPrice,
                        cashInOut: -Math.round(qty * buyPrice * 100) / 100,
                        leftoverShares: pos.leftoverShares,
                        runningCashBalance: c.availableCash,
                        holdingTimeline: "Scanned Lot",
                        detailedExplanation: `Scanned holding: ${qty} ${asset} @ Avg ${formatINR(buyPrice)}.`,
                    });
                    summaryLines.push(`• ${asset}: ${qty} shares @ Avg ${formatINR(buyPrice)}`);
                }
                recalculateClientSummary(c);
                summaryLines.unshift(`Auto-Scanned Portfolio into ${c.sheetName} (${holdingsList.length} stocks):`);
            }
            else if (cmd.operation === "STATEMENT") {
                const c = getClient(cmd.client || "");
                if (!c)
                    return { ok: false, message: `Client "${cmd.client}" not found.` };
                const stName = sanitizeSheetName(`Statement_${c.sheetName}`);
                let stSheet = sheets.items.find((s) => s.name === stName);
                if (!stSheet)
                    stSheet = sheets.add(stName);
                stSheet.getRange("A1:D1").values = [[`KhataFolio AI — Passbook: ${c.sheetName}`, "", "Generated:", ts]];
                styleRange(stSheet.getRange("A1:D1"), HEADER_FILL, HEADER_FONT);
                stSheet.getRange("A3:D4").values = [
                    ["Cash Balance", "Total Invested", "Realized Profit / Loss", "Net Account Position"],
                    [c.availableCash, c.totalInvested, c.realizedPnl, c.overallNetPnl],
                ];
                if (c.logs.length > 0) {
                    stSheet.getRange("A6:F6").values = [["Date & Time", "Action", "Asset", "Qty", "Price", "Cash In/Out"]];
                    styleRange(stSheet.getRange("A6:F6"), SUBHEADER_FILL, SUBHEADER_FONT);
                    stSheet.getRange(`A7:F${6 + c.logs.length}`).values = c.logs.map((l) => [
                        sanitizeCellText(l.exactDateTime), l.action, sanitizeCellText(l.asset), l.qty, l.price, l.cashInOut,
                    ]);
                }
                if (supportsAutofit)
                    stSheet.getRange("A:F").format.autofitColumns();
                summaryLines.push(`Generated printable passbook sheet: ${stName} (Ready for File > Export > PDF).`);
            }
            else if (cmd.operation === "DIVIDEND") {
                const asset = normalizeAssetName(cmd.asset || "", knownAssets);
                const perShare = cmd.amountPerShare || 0;
                const targets = cmd.client ? [getClient(cmd.client)].filter((x) => Boolean(x)) : Array.from(clientMap.values());
                for (const c of targets) {
                    const pos = c.holdings.find((h) => h.asset === asset && h.leftoverShares > 0);
                    if (!pos)
                        continue;
                    const payout = perShare > 0 ? Math.round(pos.leftoverShares * perShare * 100) / 100 : cmd.totalAmount || 0;
                    c.availableCash = Math.round((c.availableCash + payout) * 100) / 100;
                    c.realizedPnl = Math.round((c.realizedPnl + payout) * 100) / 100;
                    c.lastActivity = ts;
                    c.logs.push({
                        exactDateTime: ts,
                        action: "DIVIDEND",
                        asset,
                        qty: pos.leftoverShares,
                        price: perShare || payout,
                        cashInOut: payout,
                        leftoverShares: pos.leftoverShares,
                        runningCashBalance: c.availableCash,
                        holdingTimeline: "Dividend Credit",
                        detailedExplanation: `Dividend credit for ${pos.leftoverShares} ${asset}: +${formatINR(payout)}.`,
                    });
                    recalculateClientSummary(c);
                    summaryLines.push(`${c.sheetName}: DIVIDEND ${asset} +${formatINR(payout)}`);
                }
            }
            else if (cmd.operation === "SPLIT" || cmd.operation === "BONUS") {
                const asset = normalizeAssetName(cmd.asset || "", knownAssets);
                const rNew = cmd.ratioNew || 1;
                const rOld = cmd.ratioOld || 1;
                const factor = cmd.operation === "BONUS" ? (rNew + rOld) / rOld : rNew / rOld;
                for (const c of clientMap.values()) {
                    const pos = c.holdings.find((h) => h.asset === asset && h.leftoverShares > 0);
                    if (!pos)
                        continue;
                    const oldQ = pos.leftoverShares;
                    const newQ = Math.floor(oldQ * factor);
                    pos.leftoverShares = newQ;
                    pos.totalBought = Math.floor(pos.totalBought * factor);
                    pos.avgBuyPrice = Math.round((pos.avgBuyPrice / factor) * 100) / 100;
                    pos.lots.forEach((lot) => {
                        lot.qty = Math.floor(lot.qty * factor);
                        lot.buyPrice = Math.round((lot.buyPrice / factor) * 100) / 100;
                    });
                    c.lastActivity = ts;
                    c.logs.push({
                        exactDateTime: ts,
                        action: cmd.operation,
                        asset,
                        qty: newQ - oldQ,
                        price: pos.avgBuyPrice,
                        cashInOut: 0,
                        leftoverShares: newQ,
                        runningCashBalance: c.availableCash,
                        holdingTimeline: "Corporate Action",
                        detailedExplanation: `${cmd.operation} ${rNew}:${rOld} on ${asset}: ${oldQ} -> ${newQ} shares.`,
                    });
                    recalculateClientSummary(c);
                    summaryLines.push(`${c.sheetName}: ${cmd.operation} ${asset} (${oldQ} -> ${newQ})`);
                }
            }
            else if (cmd.operation === "QUERY") {
                const clients = Array.from(clientMap.values());
                if (cmd.queryType === "CASH_ABOVE") {
                    const t = cmd.threshold ?? 0;
                    const m = clients.filter((c) => c.availableCash > t);
                    return { ok: true, message: m.length ? m.map((c) => `• ${c.sheetName}: ${formatINR(c.availableCash)}`).join("\n") : `No client above ${formatINR(t)}.` };
                }
                if (cmd.queryType === "CLIENT_HOLDINGS" || cmd.queryType === "CLIENT_SUMMARY") {
                    const c = getClient(cmd.client || "");
                    if (!c)
                        return { ok: false, message: `Client "${cmd.client}" not found.` };
                    const active = c.holdings.filter((h) => h.leftoverShares > 0);
                    return {
                        ok: true,
                        message: `${c.sheetName} — Cash: ${formatINR(c.availableCash)} | Invested: ${formatINR(c.totalInvested)} | Realized Profit: ${formatINR(c.realizedPnl)}\n` +
                            (active.length ? active.map((h) => `• ${h.asset}: ${h.leftoverShares} sh @ Avg ${formatINR(h.avgBuyPrice)}`).join("\n") : "No active holdings."),
                    };
                }
                return {
                    ok: true,
                    message: clients.map((c) => `• ${c.sheetName}: Cash ${formatINR(c.availableCash)} | Invested ${formatINR(c.totalInvested)} | Profit ${formatINR(c.realizedPnl)}`).join("\n"),
                };
            }
        }
        // Commit all dirty sheets + Master_Overview in ONE final batched sync
        const sheetLookup = new Map();
        clientSheets.forEach((s) => sheetLookup.set(s.name, s));
        newlyCreatedSheets.forEach((s, k) => sheetLookup.set(k, s));
        let anyClientDirty = false;
        for (const c of clientMap.values()) {
            if (c.dirty) {
                anyClientDirty = true;
                const ws = sheetLookup.get(c.sheetName);
                if (ws)
                    writeClientSheetBatched(ws, c, supportsProtection, supportsAutofit, lockFormulas);
            }
        }
        const allClients = Array.from(clientMap.values());
        if (createdMaster || anyClientDirty) {
            writeMasterOverviewBatched(masterSheet, allClients, supportsProtection, supportsAutofit, lockFormulas, createdMaster);
        }
        isSyncingFromCode = true;
        try {
            await context.sync();
        }
        finally {
            setTimeout(() => { isSyncingFromCode = false; }, 300);
        }
        return { ok: true, message: [...summaryLines, ...alerts].join("\n") || "Workbook updated." };
    });
}
async function performUndo() {
    const prevMap = undoStack.pop();
    if (!prevMap)
        return { ok: false, message: "Nothing to undo." };
    return Excel.run(async (context) => {
        const supportsAutofit = Office.context.requirements.isSetSupported("ExcelApi", "1.2");
        const supportsProtection = Office.context.requirements.isSetSupported("ExcelApi", "1.2");
        const lockFormulas = isLockFormulasEnabled();
        const sheets = context.workbook.worksheets;
        sheets.load("items/name");
        await context.sync();
        const masterSheet = sheets.items.find((s) => s.name === MASTER_SHEET_NAME);
        for (const [name, st] of prevMap.entries()) {
            const ws = sheets.items.find((s) => s.name === name);
            if (ws)
                writeClientSheetBatched(ws, st, supportsProtection, supportsAutofit, lockFormulas);
        }
        const allClients = Array.from(prevMap.values());
        if (masterSheet)
            writeMasterOverviewBatched(masterSheet, allClients, supportsProtection, supportsAutofit, lockFormulas, false);
        await context.sync();
        return { ok: true, message: "Reverted last action across all client passbooks." };
    });
}
async function syncFromManualExcelEdits() {
    if (isSyncingFromCode)
        return;
    await Excel.run(async (context) => {
        const supportsAutofit = Office.context.requirements.isSetSupported("ExcelApi", "1.2");
        const supportsProtection = Office.context.requirements.isSetSupported("ExcelApi", "1.2");
        const lockFormulas = isLockFormulasEnabled();
        const sheets = context.workbook.worksheets;
        sheets.load("items/name");
        await context.sync();
        const masterSheet = sheets.items.find((s) => s.name === MASTER_SHEET_NAME);
        const clientSheets = sheets.items.filter((s) => isClientSheetName(s.name));
        if (clientSheets.length === 0)
            return;
        const usedRanges = clientSheets.map((s) => s.getUsedRangeOrNullObject());
        usedRanges.forEach((ur) => ur.load("values"));
        await context.sync();
        const allClients = [];
        for (let i = 0; i < clientSheets.length; i++) {
            const s = clientSheets[i];
            const ur = usedRanges[i];
            const vals = ur.isNullObject ? [] : ur.values;
            const st = parseClientSheetValues(s.name, vals);
            recalculateClientSummary(st);
            allClients.push(st);
            writeClientSheetBatched(s, st, supportsProtection, supportsAutofit, lockFormulas);
        }
        if (masterSheet) {
            writeMasterOverviewBatched(masterSheet, allClients, supportsProtection, supportsAutofit, lockFormulas, false);
        }
        isSyncingFromCode = true;
        try {
            await context.sync();
        }
        finally {
            setTimeout(() => { isSyncingFromCode = false; }, 300);
        }
    });
}
async function registerExcelAutoSyncListeners() {
    try {
        if (!Office.context.requirements.isSetSupported("ExcelApi", "1.7"))
            return;
        await Excel.run(async (context) => {
            const sheets = context.workbook.worksheets;
            sheets.load("items/name");
            await context.sync();
            for (const s of sheets.items) {
                if (!isClientSheetName(s.name))
                    continue;
                s.onChanged.add(async () => {
                    if (isSyncingFromCode)
                        return;
                    if (syncDebounceTimer)
                        clearTimeout(syncDebounceTimer);
                    syncDebounceTimer = setTimeout(async () => {
                        try {
                            await syncFromManualExcelEdits();
                            void refreshClientDropdown();
                            const badge = document.getElementById("status-excel");
                            if (badge)
                                badge.textContent = "Passbook Synced ✓";
                        }
                        catch {
                            // ignore
                        }
                    }, 700);
                });
            }
            await context.sync();
        });
    }
    catch {
        // fallback
    }
}
async function listClientSheetNames() {
    return Excel.run(async (context) => {
        const sheets = context.workbook.worksheets;
        sheets.load("items/name");
        await context.sync();
        return sheets.items.map((s) => s.name).filter(isClientSheetName);
    });
}
async function generateWhatsAppStatement(clientName) {
    return Excel.run(async (context) => {
        const sheets = context.workbook.worksheets;
        sheets.load("items/name");
        await context.sync();
        const targetName = clientName || sheets.items.map((s) => s.name).find(isClientSheetName) || "";
        const ws = sheets.items.find((s) => s.name === targetName);
        if (!ws)
            return { ok: false, text: "No client passbook found to generate statement." };
        const ur = ws.getUsedRangeOrNullObject();
        ur.load("values");
        await context.sync();
        const vals = ur.isNullObject ? [] : ur.values;
        const st = parseClientSheetValues(ws.name, vals);
        const active = st.holdings.filter((h) => h.leftoverShares > 0);
        const recentLogs = st.logs.slice(-5).reverse();
        const lines = [
            `*KhataFolio AI — ${st.sheetName} Passbook Statement*`,
            `Available Cash Balance: ${formatINR(st.availableCash)}`,
            `Total Invested Cost: ${formatINR(st.totalInvested)}`,
            `Realized Profit / Loss: ${formatINR(st.realizedPnl)}`,
            `Net Account Position: ${formatINR(st.overallNetPnl)}`,
            "",
            `*Active Stock Holdings (${active.length}):*`,
            ...(active.length
                ? active.map((h) => `• ${h.asset}: ${h.leftoverShares} shares (Invested: ${formatINR(h.investedCostBasis)} @ Avg ${formatINR(h.avgBuyPrice)})`)
                : ["• No shares held"]),
            "",
            `*Recent Passbook Entries:*`,
            ...(recentLogs.length
                ? recentLogs.map((l) => `• [${l.exactDateTime}] ${l.action} ${l.asset} ${l.qty ? `${l.qty} @ ${formatINR(Number(l.price))}` : formatINR(l.cashInOut)}`)
                : ["• No entries logged yet"]),
        ];
        return { ok: true, text: lines.join("\n") };
    });
}
function parseCsvCommands(csvText) {
    const lines = csvText.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
    const cmds = [];
    for (const line of lines) {
        if (/^client\s*,/i.test(line))
            continue;
        const cols = line.split(",").map((c) => c.trim());
        if (cols.length < 4)
            continue;
        const [client, rawAction, asset, rawQty, rawPrice, timestamp] = cols;
        const action = rawAction.toUpperCase();
        const qty = parseNum(rawQty);
        const price = parseNum(rawPrice);
        if (action === "BUY" || action === "SELL") {
            cmds.push({ operation: action, asset, price, timestamp, allocations: [{ client, qty }] });
        }
        else if (action === "FUNDS_IN" || action === "FUNDS_OUT") {
            cmds.push({ operation: action, client, amount: qty, timestamp });
        }
    }
    return cmds;
}
// ============================================================================
// UI Wiring
// ============================================================================
function appendMessage(kind, text, title) {
    const feed = document.getElementById("chat-feed");
    if (!feed)
        return;
    const card = document.createElement("div");
    card.className = `msg msg-${kind}`;
    if (title) {
        const titleEl = document.createElement("div");
        titleEl.className = "msg-title";
        titleEl.textContent = title;
        card.appendChild(titleEl);
    }
    const bodyEl = document.createElement("div");
    bodyEl.className = "msg-body";
    bodyEl.textContent = text;
    card.appendChild(bodyEl);
    feed.appendChild(card);
    feed.scrollTop = feed.scrollHeight;
}
function refreshStatusBadges() {
    const keyBadge = document.getElementById("status-key");
    const { key, sessionOnly } = getStoredApiKey();
    if (keyBadge) {
        keyBadge.textContent = key ? (sessionOnly ? "Key Ready (Session)" : "Key Ready (Vault)") : "API Key Needed";
        keyBadge.className = `status-pill ${key ? "status-ok" : "status-warn"}`;
    }
    const lockBtn = document.getElementById("btn-toggle-lock");
    const lockIcon = document.getElementById("lock-icon");
    const locked = isLockFormulasEnabled();
    if (lockBtn && lockIcon) {
        lockBtn.classList.toggle("active", locked);
        lockIcon.textContent = locked ? "🔒" : "🔓";
    }
    const ttsBtn = document.getElementById("btn-toggle-tts");
    const ttsIcon = document.getElementById("tts-icon");
    const ttsOn = isTtsEnabled();
    if (ttsBtn && ttsIcon) {
        ttsBtn.classList.toggle("active", ttsOn);
        ttsIcon.textContent = ttsOn ? "🔊" : "🔇";
    }
    const undoBtn = document.getElementById("btn-undo");
    if (undoBtn)
        undoBtn.disabled = undoStack.length === 0;
}
async function refreshClientDropdown() {
    const select = document.getElementById("select-whatsapp-client");
    if (!select)
        return;
    try {
        const names = await listClientSheetNames();
        const prev = select.value;
        select.textContent = "";
        const def = document.createElement("option");
        def.value = "";
        def.textContent = names.length ? "Client…" : "No Clients";
        select.appendChild(def);
        for (const n of names) {
            const opt = document.createElement("option");
            opt.value = n;
            opt.textContent = n;
            select.appendChild(opt);
        }
        if (prev && names.includes(prev))
            select.value = prev;
        else if (names.length > 0)
            select.value = names[0];
    }
    catch {
        // ignore
    }
}
function setupVoiceInput(textarea) {
    const micBtn = document.getElementById("btn-mic");
    if (!micBtn)
        return;
    const SpeechRecognitionCtor = window.SpeechRecognition ||
        window.webkitSpeechRecognition;
    if (!SpeechRecognitionCtor) {
        micBtn.disabled = true;
        return;
    }
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const recognition = new SpeechRecognitionCtor();
    recognition.lang = "hi-IN";
    recognition.interimResults = false;
    let listening = false;
    micBtn.addEventListener("click", () => {
        if (listening) {
            recognition.stop();
            return;
        }
        listening = true;
        micBtn.classList.add("listening");
        recognition.start();
    });
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    recognition.onresult = (event) => {
        const transcript = event?.results?.[0]?.[0]?.transcript || "";
        if (transcript) {
            textarea.value = textarea.value ? `${textarea.value} ${transcript}` : transcript;
            textarea.focus();
        }
    };
    recognition.onend = () => {
        listening = false;
        micBtn.classList.remove("listening");
    };
    recognition.onerror = () => {
        listening = false;
        micBtn.classList.remove("listening");
    };
}
Office.onReady((info) => {
    const excelBadge = document.getElementById("status-excel");
    if (excelBadge) {
        excelBadge.textContent = info.host === Office.HostType.Excel ? "Excel Connected" : "Preview Mode";
        excelBadge.className = `status-pill ${info.host === Office.HostType.Excel ? "status-ok" : "status-err"}`;
    }
    const settingsDrawer = document.getElementById("settings-drawer");
    const csvDrawer = document.getElementById("csv-drawer");
    const inputKey = document.getElementById("input-api-key");
    const chkSession = document.getElementById("chk-session-only");
    const inputBrok = document.getElementById("input-brok-pct");
    const inputStt = document.getElementById("input-stt-pct");
    const inputOther = document.getElementById("input-other-pct");
    const inputCommand = document.getElementById("input-command");
    const btnSend = document.getElementById("btn-send");
    // Image scanning elements
    const btnAttachImg = document.getElementById("btn-attach-img");
    const inputImgFile = document.getElementById("input-img-file");
    const imgPreviewBar = document.getElementById("image-preview-bar");
    const imgPreviewThumb = document.getElementById("img-preview-thumb");
    const previewFilename = document.getElementById("preview-filename");
    const btnRemoveImg = document.getElementById("btn-remove-img");
    const stored = getStoredApiKey();
    if (inputKey)
        inputKey.value = stored.key;
    if (chkSession)
        chkSession.checked = stored.sessionOnly;
    const charges = getChargesConfig();
    if (inputBrok)
        inputBrok.value = String(charges.brokeragePct);
    if (inputStt)
        inputStt.value = String(charges.sttPct);
    if (inputOther)
        inputOther.value = String(charges.otherPct);
    refreshStatusBadges();
    void refreshClientDropdown();
    void registerExcelAutoSyncListeners();
    if (info.host === Office.HostType.Excel) {
        void syncFromManualExcelEdits().then(() => {
            void refreshClientDropdown();
        });
    }
    // Image Attachment & Scanner Handler
    btnAttachImg?.addEventListener("click", () => {
        inputImgFile?.click();
    });
    inputImgFile?.addEventListener("change", () => {
        const file = inputImgFile.files?.[0];
        if (!file)
            return;
        attachedImageMime = file.type || "image/png";
        const reader = new FileReader();
        reader.onload = () => {
            const resultStr = String(reader.result || "");
            const commaIdx = resultStr.indexOf(",");
            attachedImageBase64 = commaIdx !== -1 ? resultStr.slice(commaIdx + 1) : resultStr;
            if (imgPreviewThumb)
                imgPreviewThumb.src = resultStr;
            if (previewFilename)
                previewFilename.textContent = file.name;
            imgPreviewBar?.classList.remove("hidden");
            inputCommand?.focus();
        };
        reader.readAsDataURL(file);
    });
    btnRemoveImg?.addEventListener("click", () => {
        attachedImageBase64 = null;
        attachedImageMime = null;
        if (inputImgFile)
            inputImgFile.value = "";
        imgPreviewBar?.classList.add("hidden");
    });
    document.getElementById("btn-toggle-settings")?.addEventListener("click", () => {
        csvDrawer?.classList.add("hidden");
        settingsDrawer?.classList.add("hidden");
        settingsDrawer?.classList.toggle("hidden");
    });
    document.getElementById("btn-close-settings")?.addEventListener("click", () => settingsDrawer?.classList.add("hidden"));
    document.getElementById("btn-open-csv")?.addEventListener("click", () => {
        settingsDrawer?.classList.add("hidden");
        csvDrawer?.classList.toggle("hidden");
    });
    document.getElementById("btn-close-csv")?.addEventListener("click", () => csvDrawer?.classList.add("hidden"));
    document.getElementById("btn-save-key")?.addEventListener("click", () => {
        const val = inputKey?.value.trim() || "";
        if (!val)
            return appendMessage("error", "Please paste a valid Google AI Studio API key.");
        saveApiKey(val, Boolean(chkSession?.checked));
        refreshStatusBadges();
        settingsDrawer?.classList.add("hidden");
        appendMessage("success", "API key saved locally.");
    });
    document.getElementById("btn-clear-key")?.addEventListener("click", () => {
        clearApiKey();
        if (inputKey)
            inputKey.value = "";
        refreshStatusBadges();
        appendMessage("ai", "API key cleared.");
    });
    document.getElementById("btn-save-charges")?.addEventListener("click", () => {
        saveChargesConfig({
            brokeragePct: parseNum(inputBrok?.value),
            sttPct: parseNum(inputStt?.value),
            otherPct: parseNum(inputOther?.value),
        });
        settingsDrawer?.classList.add("hidden");
        appendMessage("success", "Brokerage & charges saved.");
    });
    document.getElementById("btn-toggle-tts")?.addEventListener("click", () => {
        setTtsEnabled(!isTtsEnabled());
        refreshStatusBadges();
        appendMessage("ai", `Voice Readback: ${isTtsEnabled() ? "ON" : "OFF"}`);
    });
    document.getElementById("btn-toggle-lock")?.addEventListener("click", async () => {
        const next = !isLockFormulasEnabled();
        setLockFormulasEnabled(next);
        refreshStatusBadges();
        try {
            await Excel.run(async (context) => {
                if (!Office.context.requirements.isSetSupported("ExcelApi", "1.2"))
                    return;
                const sheets = context.workbook.worksheets;
                sheets.load("items/name");
                await context.sync();
                for (const s of sheets.items) {
                    if (next)
                        s.protection.protect({ allowInsertRows: false, allowDeleteRows: false, allowFormatCells: true });
                    else
                        s.protection.unprotect();
                }
                await context.sync();
            });
            appendMessage("ai", next ? "Sheet protection enabled." : "Sheet protection disabled.");
        }
        catch (err) {
            appendMessage("error", `Protection toggle error: ${err.message}`);
        }
    });
    document.getElementById("btn-undo")?.addEventListener("click", async () => {
        const res = await performUndo();
        refreshStatusBadges();
        appendMessage(res.ok ? "ai" : "error", res.message, "Undo");
        if (res.ok)
            speakFeedback(res.message);
    });
    document.getElementById("btn-whatsapp")?.addEventListener("click", async () => {
        const select = document.getElementById("select-whatsapp-client");
        const chosen = select?.value || "";
        try {
            const res = await generateWhatsAppStatement(chosen);
            if (!res.ok) {
                appendMessage("error", res.text, "WhatsApp Statement");
                return;
            }
            if (navigator.clipboard?.writeText) {
                await navigator.clipboard.writeText(res.text);
                appendMessage("success", `${res.text}\n\n(Copied to clipboard — ready to send in WhatsApp!)`, "WhatsApp Statement Copied");
            }
            else {
                appendMessage("ai", res.text, "WhatsApp Statement");
            }
        }
        catch (err) {
            appendMessage("error", err.message, "WhatsApp Statement Error");
        }
    });
    const csvFileInput = document.getElementById("input-csv-file");
    const csvTextarea = document.getElementById("input-csv-text");
    csvFileInput?.addEventListener("change", () => {
        const file = csvFileInput.files?.[0];
        if (!file || !csvTextarea)
            return;
        const reader = new FileReader();
        reader.onload = () => {
            csvTextarea.value = String(reader.result || "");
        };
        reader.readAsText(file);
    });
    document.getElementById("btn-run-csv")?.addEventListener("click", async () => {
        const text = csvTextarea?.value.trim() || "";
        if (!text)
            return appendMessage("error", "Paste or select a CSV file first.");
        const cmds = parseCsvCommands(text);
        if (cmds.length === 0)
            return appendMessage("error", "No valid CSV rows found.");
        csvDrawer?.classList.add("hidden");
        settingsDrawer?.classList.add("hidden");
        try {
            const res = await executeCommandBatch(cmds);
            refreshStatusBadges();
            void refreshClientDropdown();
            appendMessage(res.ok ? "success" : "error", res.message, `CSV Import (${cmds.length} rows)`);
            if (res.ok)
                speakFeedback(`Imported ${cmds.length} trades.`);
        }
        catch (err) {
            appendMessage("error", err.message, "CSV Import Error");
        }
    });
    document.querySelectorAll(".chip").forEach((chip) => {
        chip.addEventListener("click", () => {
            if (inputCommand && chip.dataset.template) {
                inputCommand.value = chip.dataset.template;
                inputCommand.focus();
            }
        });
    });
    if (inputCommand)
        setupVoiceInput(inputCommand);
    const handleSend = async () => {
        if (!inputCommand || !btnSend)
            return;
        const raw = inputCommand.value.trim();
        if (!raw && !attachedImageBase64)
            return;
        const { key } = getStoredApiKey();
        if (!key) {
            settingsDrawer?.classList.remove("hidden");
            return appendMessage("error", "Please add your Google AI Studio API key in Settings first.");
        }
        const currentImg = attachedImageBase64;
        const currentMime = attachedImageMime;
        appendMessage("user", raw || "📷 [Portfolio Screenshot Attached]");
        inputCommand.value = "";
        attachedImageBase64 = null;
        attachedImageMime = null;
        if (inputImgFile)
            inputImgFile.value = "";
        imgPreviewBar?.classList.add("hidden");
        btnSend.disabled = true;
        try {
            const parsed = await parseCommandWithGemini(raw, key, currentImg, currentMime);
            const res = await executeCommandBatch([parsed]);
            refreshStatusBadges();
            void refreshClientDropdown();
            appendMessage(res.ok ? "success" : "error", res.message, res.ok ? parsed.operation : "Action Blocked");
            speakFeedback(res.message);
        }
        catch (err) {
            appendMessage("error", err.message, "Error");
        }
        finally {
            btnSend.disabled = false;
            inputCommand.focus();
        }
    };
    btnSend?.addEventListener("click", handleSend);
    inputCommand?.addEventListener("keydown", (e) => {
        if (e.key === "Enter" && !e.shiftKey) {
            e.preventDefault();
            handleSend();
        }
    });
});
