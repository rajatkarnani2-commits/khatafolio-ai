"use strict";
/* global Office, Excel */
// ============================================================================
// KhataFolio AI — Multi-Client Portfolio & Cash Ledger Agent
// Zero-Server, Batched Office.js, Strict Zero-Leakage Gemini 3.5 Flash-Lite
// ============================================================================
const STORAGE_KEY_GEMINI = "KHATAFOLIO_GEMINI_KEY";
const STORAGE_KEY_SESSION_MODE = "KHATAFOLIO_SESSION_ONLY";
const STORAGE_KEY_LOCK_MODE = "KHATAFOLIO_LOCK_FORMULAS";
const STORAGE_KEY_CHARGES = "KHATAFOLIO_CHARGES";
const STORAGE_KEY_TTS = "KHATAFOLIO_TTS_ENABLED";
const GEMINI_ENDPOINT = "https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent";
const MASTER_SHEET_NAME = "Master_Overview";
const TAX_SHEET_NAME = "Tax_Summary";
const ORDER_BOOK_SHEET_NAME = "Order_Book";
const SYSTEM_SHEETS = new Set([MASTER_SHEET_NAME, TAX_SHEET_NAME, ORDER_BOOK_SHEET_NAME]);
const BLOCK2_START_ROW = 5;
const BLOCK2_MAX_ROWS = 21;
const BLOCK3_HEADER_ROW = 27;
const BLOCK3_START_ROW = 28;
const LTCG_EXEMPTION_INR = 125000;
const GREEN_FILL = "#C6EFCE";
const GREEN_FONT = "#006100";
const RED_FILL = "#FFC7CE";
const RED_FONT = "#9C0006";
const HEADER_FILL = "#0F5C43";
const HEADER_FONT = "#FFFFFF";
const SUBHEADER_FILL = "#E6F4EF";
const SUBHEADER_FONT = "#0B3B2C";
// In-memory Undo stack (stores deep-cloned snapshots of client states)
const undoStack = [];
let lastReferencedAsset = "";
let isSyncingFromCode = false;
let syncDebounceTimer = null;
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
        // ignore speech errors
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
// ============================================================================
// Date, Time & FIFO Holding Interval Helpers
// ============================================================================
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
function parseDisplayDate(str) {
    if (!str)
        return null;
    const d = new Date(str.replace(/-/g, " "));
    return isNaN(d.getTime()) ? null : d;
}
function computeHoldingInterval(startStr, endStr) {
    const start = parseDisplayDate(startStr);
    const end = endStr ? parseDisplayDate(endStr) : new Date();
    if (!start || !end)
        return "0m";
    let diffMs = Math.max(0, end.getTime() - start.getTime());
    const days = Math.floor(diffMs / 86400000);
    diffMs -= days * 86400000;
    const hours = Math.floor(diffMs / 3600000);
    diffMs -= hours * 3600000;
    const mins = Math.floor(diffMs / 60000);
    const parts = [];
    if (days > 0)
        parts.push(`${days}d`);
    if (hours > 0)
        parts.push(`${hours}h`);
    parts.push(`${mins}m`);
    return parts.join(" ");
}
/** Computes FIFO STCG (<365d) vs LTCG (>=365d) from a client's chronological audit log. */
function computeFifoTaxForClient(state) {
    const lotsByAsset = new Map();
    let stcg = 0;
    let ltcg = 0;
    for (const log of state.logs) {
        const asset = log.asset;
        if (!asset || asset === "CASH")
            continue;
        if (!lotsByAsset.has(asset))
            lotsByAsset.set(asset, []);
        const lots = lotsByAsset.get(asset);
        const dt = parseDisplayDate(log.exactDateTime) || new Date();
        if (log.action === "BUY") {
            lots.push({ qty: Number(log.qty) || 0, price: Number(log.price) || 0, date: dt });
        }
        else if (log.action === "SELL") {
            let rem = Number(log.qty) || 0;
            const sellPrice = Number(log.price) || 0;
            while (rem > 0 && lots.length > 0) {
                const lot = lots[0];
                const take = Math.min(rem, lot.qty);
                const gain = (sellPrice - lot.price) * take;
                const heldDays = (dt.getTime() - lot.date.getTime()) / 86400000;
                if (heldDays >= 365)
                    ltcg += gain;
                else
                    stcg += gain;
                lot.qty -= take;
                rem -= take;
                if (lot.qty <= 0)
                    lots.shift();
            }
        }
        else if (log.action === "DIVIDEND") {
            stcg += log.cashInOut;
        }
    }
    stcg = Math.round(stcg * 100) / 100;
    ltcg = Math.round(ltcg * 100) / 100;
    const ltcgTaxable = Math.max(0, Math.round((ltcg - LTCG_EXEMPTION_INR) * 100) / 100);
    return {
        client: state.sheetName,
        stcg,
        ltcg,
        ltcgTaxable,
        totalRealized: Math.round((stcg + ltcg) * 100) / 100,
    };
}
// ============================================================================
// Gemini 3.5 Flash-Lite Bilingual Parser (Zero Spreadsheet Data Leakage)
// ============================================================================
async function parseCommandWithGemini(rawText, apiKey) {
    const systemInstruction = `You are KhataFolio AI's strict JSON command parser for an Indian stock broker.
You ONLY receive the user's raw chat command (English, Hindi, Devanagari, or Romanized Hinglish).
Return a single valid JSON object matching one of these schemas:

1. CREATE_CLIENTS:
{ "operation": "CREATE_CLIENTS", "clients": ["Raj", "Rajat"] }

2. FUNDS_IN or FUNDS_OUT:
{ "operation": "FUNDS_IN" | "FUNDS_OUT", "client": "Rajat", "amount": 500000, "timestamp": "10:30 AM", "note": "optional" }

3. BUY or SELL (single or multi-client bulk split):
{ "operation": "BUY" | "SELL", "asset": "Tata Motors", "price": 780, "timestamp": "11:15 AM", "allocations": [{ "client": "Rajat", "qty": 300 }, { "client": "Krishna", "qty": 250 }] }

4. DIVIDEND:
{ "operation": "DIVIDEND", "asset": "ITC", "amountPerShare": 6.5, "totalAmount": 0, "client": "optional", "timestamp": "optional" }

5. SPLIT or BONUS:
{ "operation": "SPLIT" | "BONUS", "asset": "Tata Motors", "ratioNew": 2, "ratioOld": 1, "timestamp": "optional" }

6. UPDATE_PRICE (single or batch multi-stock):
{ "operation": "UPDATE_PRICE", "updates": [{ "asset": "Tata Motors", "price": 835 }, { "asset": "Reliance", "price": 2980 }] }

7. SET_ALERT (Target / Stop Loss):
{ "operation": "SET_ALERT", "client": "Rajat", "asset": "Tata Motors", "targetPrice": 900, "stopLossPrice": 740 }

8. LIMIT_ORDER (pending order):
{ "operation": "LIMIT_ORDER", "client": "Rajat", "side": "BUY" | "SELL", "asset": "TCS", "qty": 100, "price": 3900 }

9. SETTLE_T1:
{ "operation": "SETTLE_T1" }

10. STATEMENT:
{ "operation": "STATEMENT", "client": "Rajat" }

11. QUERY:
{ "operation": "QUERY", "queryType": "CASH_ABOVE" | "CLIENT_HOLDINGS" | "CLIENT_SUMMARY" | "ALL_CLIENTS" | "ASSET_HOLDERS", "threshold": 50000, "client": "optional", "asset": "optional" }

CRITICAL HINGLISH RULES:
- Distinguish quantity vs price accurately:
  - "Aaj Rajat ne 210 shares at Rs 2 of Tata Motors kharide 10:30 baje" -> qty=210, price=2
  - "Rajat ka 145 share 200 mein jo kharida 10:30 baje" -> qty=145, price=200
- Normalize Indian time expressions ("10:30 baje", "subah 9:45", "shaam 3:15") into "10:30 AM" / "03:15 PM". Omit timestamp if not mentioned.`;
    const response = await fetch(`${GEMINI_ENDPOINT}?key=${encodeURIComponent(apiKey)}`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
            systemInstruction: { parts: [{ text: systemInstruction }] },
            contents: [{ role: "user", parts: [{ text: rawText }] }],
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
// Batched Office.js Workbook Read / Compute / Write Engine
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
        unsettledT1Cash: 0,
        totalInvested: 0,
        marketValue: 0,
        unrealizedMargin: 0,
        realizedPnl: 0,
        overallNetPnl: 0,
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
function parseClientSheetValues(sheetName, values) {
    const state = buildEmptyClientState(sheetName);
    state.dirty = false;
    if (!values || values.length < 2)
        return state;
    const r2 = values[1] || [];
    state.availableCash = parseNum(r2[1]);
    state.unsettledT1Cash = parseNum(r2[2]);
    state.totalInvested = parseNum(r2[3]);
    state.marketValue = parseNum(r2[4]);
    state.unrealizedMargin = parseNum(r2[5]);
    state.realizedPnl = parseNum(r2[6]);
    state.overallNetPnl = parseNum(r2[7]);
    for (let r = BLOCK2_START_ROW - 1; r < BLOCK2_START_ROW - 1 + BLOCK2_MAX_ROWS; r++) {
        const row = values[r];
        if (!row || !row[0])
            continue;
        const asset = String(row[0]).trim();
        if (!asset)
            continue;
        state.holdings.push({
            asset,
            firstBuyTime: String(row[1] ?? ""),
            holdingInterval: String(row[2] ?? ""),
            totalBought: parseNum(row[3]),
            soldQty: parseNum(row[4]),
            leftoverShares: parseNum(row[5]),
            avgBuyPrice: parseNum(row[6]),
            livePrice: parseNum(row[7]),
            marginText: String(row[8] ?? "₹0 (0.00%)"),
            leftoverMarketValue: parseNum(row[9]),
            targetPrice: row[10] === "" || row[10] === undefined ? "" : parseNum(row[10]),
            stopLossPrice: row[11] === "" || row[11] === undefined ? "" : parseNum(row[11]),
        });
    }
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
            t1Status: String(row[6] ?? ""),
            leftoverShares: row[7] === "" ? "" : parseNum(row[7]),
            runningCashBalance: parseNum(row[8]),
            holdingTimeline: String(row[9] ?? ""),
            detailedExplanation: String(row[10] ?? ""),
        });
    }
    if (state.logs.length > 0) {
        state.lastActivity = state.logs[state.logs.length - 1].exactDateTime;
    }
    return state;
}
function recalculateClientSummary(state) {
    let invested = 0;
    let marketVal = 0;
    for (const h of state.holdings) {
        if (h.leftoverShares > 0) {
            h.holdingInterval = computeHoldingInterval(h.firstBuyTime);
            const cost = h.leftoverShares * h.avgBuyPrice;
            const mkt = h.leftoverShares * h.livePrice;
            const diff = mkt - cost;
            const pct = cost > 0 ? (diff / cost) * 100 : 0;
            const sign = diff >= 0 ? "+" : "-";
            h.marginText = `${sign}${formatINR(Math.abs(diff))} (${diff >= 0 ? "+" : ""}${pct.toFixed(2)}%)`;
            h.leftoverMarketValue = Math.round(mkt * 100) / 100;
            invested += cost;
            marketVal += mkt;
        }
        else {
            h.marginText = "₹0 (0.00%)";
            h.leftoverMarketValue = 0;
        }
    }
    state.totalInvested = Math.round(invested * 100) / 100;
    state.marketValue = Math.round(marketVal * 100) / 100;
    state.unrealizedMargin = Math.round((marketVal - invested) * 100) / 100;
    state.overallNetPnl = Math.round((state.unrealizedMargin + state.realizedPnl) * 100) / 100;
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
    const r1 = sheet.getRange("A1:H1");
    r1.values = [[
            "Client", "Available Cash (₹)", "Unsettled T+1 Proceeds (₹)", "Total Invested (₹)",
            "Market Value (₹)", "Unrealized Margin (₹)", "Realized P&L (₹)", "Overall Net P&L (₹)",
        ]];
    styleRange(r1, HEADER_FILL, HEADER_FONT, true);
    const r2 = sheet.getRange("A2:H2");
    r2.values = [[
            sanitizeCellText(state.sheetName), state.availableCash, state.unsettledT1Cash,
            state.totalInvested, state.marketValue, state.unrealizedMargin, state.realizedPnl, state.overallNetPnl,
        ]];
    r2.numberFormat = [["@", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00"]];
    styleRange(sheet.getRange("B2"), state.availableCash < 0 ? RED_FILL : GREEN_FILL, state.availableCash < 0 ? RED_FONT : GREEN_FONT);
    styleRange(sheet.getRange("F2"), state.unrealizedMargin >= 0 ? GREEN_FILL : RED_FILL, state.unrealizedMargin >= 0 ? GREEN_FONT : RED_FONT);
    styleRange(sheet.getRange("G2"), state.realizedPnl >= 0 ? GREEN_FILL : RED_FILL, state.realizedPnl >= 0 ? GREEN_FONT : RED_FONT);
    styleRange(sheet.getRange("H2"), state.overallNetPnl >= 0 ? GREEN_FILL : RED_FILL, state.overallNetPnl >= 0 ? GREEN_FONT : RED_FONT);
    const r4 = sheet.getRange("A4:L4");
    r4.values = [[
            "Share / Asset", "First Buy Date & Time", "Holding Interval", "Total Bought", "Sold Qty",
            "Leftover Shares", "Avg Buy Price (₹)", "Live Price (₹)", "Price Margin (₹ & %)",
            "Leftover Market Value (₹)", "Target (₹)", "Stop Loss (₹)",
        ]];
    styleRange(r4, SUBHEADER_FILL, SUBHEADER_FONT, true);
    const b2Rows = [];
    for (let i = 0; i < BLOCK2_MAX_ROWS; i++) {
        const h = state.holdings[i];
        if (h) {
            b2Rows.push([
                sanitizeCellText(h.asset), sanitizeCellText(h.firstBuyTime), sanitizeCellText(h.holdingInterval),
                h.totalBought, h.soldQty, h.leftoverShares, h.avgBuyPrice, h.livePrice,
                sanitizeCellText(h.marginText), h.leftoverMarketValue, h.targetPrice, h.stopLossPrice,
            ]);
        }
        else {
            b2Rows.push(["", "", "", "", "", "", "", "", "", "", "", ""]);
        }
    }
    sheet.getRange(`A${BLOCK2_START_ROW}:L${BLOCK2_START_ROW + BLOCK2_MAX_ROWS - 1}`).values = b2Rows;
    for (let i = 0; i < state.holdings.length && i < BLOCK2_MAX_ROWS; i++) {
        const h = state.holdings[i];
        const rowIdx = BLOCK2_START_ROW + i;
        const isPos = h.livePrice >= h.avgBuyPrice;
        styleRange(sheet.getRange(`I${rowIdx}`), isPos ? GREEN_FILL : RED_FILL, isPos ? GREEN_FONT : RED_FONT);
        if (typeof h.targetPrice === "number" && h.livePrice >= h.targetPrice) {
            styleRange(sheet.getRange(`K${rowIdx}`), GREEN_FILL, GREEN_FONT);
        }
        if (typeof h.stopLossPrice === "number" && h.livePrice <= h.stopLossPrice) {
            styleRange(sheet.getRange(`L${rowIdx}`), RED_FILL, RED_FONT);
        }
    }
    const r27 = sheet.getRange(`A${BLOCK3_HEADER_ROW}:K${BLOCK3_HEADER_ROW}`);
    r27.values = [[
            "Exact Date & Time", "Action", "Share / Asset", "Qty", "Price (₹)", "Cash In / Out (₹)",
            "T+1 Status", "Leftover Shares", "Running Cash Balance (₹)", "Holding Timeline", "Detailed Explanation",
        ]];
    styleRange(r27, HEADER_FILL, HEADER_FONT, true);
    if (state.logs.length > 0) {
        const logRows = state.logs.map((l) => [
            sanitizeCellText(l.exactDateTime), sanitizeCellText(l.action), sanitizeCellText(l.asset),
            l.qty, l.price, l.cashInOut, sanitizeCellText(l.t1Status), l.leftoverShares,
            l.runningCashBalance, sanitizeCellText(l.holdingTimeline), sanitizeCellText(l.detailedExplanation),
        ]);
        sheet.getRange(`A${BLOCK3_START_ROW}:K${BLOCK3_START_ROW + logRows.length - 1}`).values = logRows;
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
                styleRange(sheet.getRange(`I${rowNum}`), RED_FILL, RED_FONT);
            }
        }
    }
    if (supportsAutofit)
        sheet.getRange("A:L").format.autofitColumns();
    if (supportsProtection && lockFormulas) {
        sheet.protection.protect({ allowInsertRows: false, allowDeleteRows: false, allowFormatCells: true });
    }
}
function writeMasterOverviewBatched(masterSheet, clients, supportsProtection, supportsAutofit, lockFormulas, includeChart) {
    if (supportsProtection)
        masterSheet.protection.unprotect();
    masterSheet.position = 0;
    const hRange = masterSheet.getRange("A1:I1");
    hRange.values = [[
            "Client Sheet", "Available Trading Cash (₹)", "Unsettled T+1 Cash (₹)", "Invested Value (₹)",
            "Current Market Value (₹)", "Unrealized Margin (₹)", "Realized P&L (₹)", "Net Account Gain (₹)", "Last Activity Timestamp",
        ]];
    styleRange(hRange, HEADER_FILL, HEADER_FONT, true);
    if (clients.length > 0) {
        const rows = clients.map((c) => [
            sanitizeCellText(c.sheetName), c.availableCash, c.unsettledT1Cash, c.totalInvested,
            c.marketValue, c.unrealizedMargin, c.realizedPnl, c.overallNetPnl, sanitizeCellText(c.lastActivity),
        ]);
        const endRow = 1 + rows.length;
        const dataRange = masterSheet.getRange(`A2:I${endRow}`);
        dataRange.values = rows;
        dataRange.numberFormat = Array(rows.length).fill([
            "@", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "@",
        ]);
        for (let i = 0; i < clients.length; i++) {
            const c = clients[i];
            const r = i + 2;
            styleRange(masterSheet.getRange(`B${r}`), c.availableCash < 0 ? RED_FILL : GREEN_FILL, c.availableCash < 0 ? RED_FONT : GREEN_FONT);
            styleRange(masterSheet.getRange(`F${r}`), c.unrealizedMargin >= 0 ? GREEN_FILL : RED_FILL, c.unrealizedMargin >= 0 ? GREEN_FONT : RED_FONT);
            styleRange(masterSheet.getRange(`G${r}`), c.realizedPnl >= 0 ? GREEN_FILL : RED_FILL, c.realizedPnl >= 0 ? GREEN_FONT : RED_FONT);
            styleRange(masterSheet.getRange(`H${r}`), c.overallNetPnl >= 0 ? GREEN_FILL : RED_FILL, c.overallNetPnl >= 0 ? GREEN_FONT : RED_FONT);
        }
        if (includeChart) {
            try {
                const chartRange = masterSheet.getRange(`A1:B${endRow}`);
                const chart = masterSheet.charts.add(Excel.ChartType.columnClustered, chartRange, Excel.ChartSeriesBy.columns);
                chart.title.text = "KhataFolio AI — Client Available Cash (₹)";
                chart.setPosition(`A${endRow + 3}`, `G${endRow + 18}`);
            }
            catch {
                // Chart creation optional on minimal hosts
            }
        }
    }
    if (supportsAutofit)
        masterSheet.getRange("A:I").format.autofitColumns();
    if (supportsProtection && lockFormulas) {
        masterSheet.protection.protect({ allowInsertRows: false, allowDeleteRows: false, allowFormatCells: true });
    }
}
function writeTaxSummaryBatched(taxSheet, clients, supportsProtection, supportsAutofit, lockFormulas) {
    if (supportsProtection)
        taxSheet.protection.unprotect();
    const h = taxSheet.getRange("A1:E1");
    h.values = [["Client", "Realized STCG (<1 Yr) (₹)", "Realized LTCG (≥1 Yr) (₹)", "Taxable LTCG (>₹1.25L) (₹)", "Total Realized P&L (₹)"]];
    styleRange(h, HEADER_FILL, HEADER_FONT, true);
    if (clients.length > 0) {
        const rows = clients.map((c) => {
            const t = computeFifoTaxForClient(c);
            return [sanitizeCellText(t.client), t.stcg, t.ltcg, t.ltcgTaxable, t.totalRealized];
        });
        const r = taxSheet.getRange(`A2:E${1 + rows.length}`);
        r.values = rows;
        r.numberFormat = Array(rows.length).fill(["@", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00"]);
    }
    if (supportsAutofit)
        taxSheet.getRange("A:E").format.autofitColumns();
    if (supportsProtection && lockFormulas) {
        taxSheet.protection.protect({ allowInsertRows: false, allowDeleteRows: false, allowFormatCells: true });
    }
}
function parseOrderBookValues(vals) {
    const orders = [];
    for (let i = 1; i < vals.length; i++) {
        const r = vals[i];
        if (!r || !r[0])
            continue;
        orders.push({
            id: String(r[0]),
            createdAt: String(r[1] ?? ""),
            client: String(r[2] ?? ""),
            side: String(r[3]) === "SELL" ? "SELL" : "BUY",
            asset: String(r[4] ?? ""),
            qty: parseNum(r[5]),
            triggerPrice: parseNum(r[6]),
            status: String(r[7]) === "TRIGGERED" ? "TRIGGERED" : "PENDING",
        });
    }
    return orders;
}
function writeOrderBookBatched(orderSheet, orders, supportsAutofit) {
    const h = orderSheet.getRange("A1:H1");
    h.values = [["Order ID", "Created At", "Client", "Side", "Asset", "Qty", "Trigger Price (₹)", "Status"]];
    styleRange(h, HEADER_FILL, HEADER_FONT, true);
    if (orders.length > 0) {
        const rows = orders.map((o) => [
            sanitizeCellText(o.id), sanitizeCellText(o.createdAt), sanitizeCellText(o.client),
            o.side, sanitizeCellText(o.asset), o.qty, o.triggerPrice, o.status,
        ]);
        orderSheet.getRange(`A2:H${1 + rows.length}`).values = rows;
        for (let i = 0; i < orders.length; i++) {
            const cell = orderSheet.getRange(`H${2 + i}`);
            if (orders[i].status === "TRIGGERED")
                styleRange(cell, GREEN_FILL, GREEN_FONT);
        }
    }
    if (supportsAutofit)
        orderSheet.getRange("A:H").format.autofitColumns();
}
// ============================================================================
// Core Execution Engine (Single & Batch CSV)
// ============================================================================
function applyTradeToState(cState, action, asset, qty, price, ts, chargesCfg) {
    const turnover = Math.round(qty * price * 100) / 100;
    const charges = computeTotalCharges(turnover, chargesCfg);
    const chargeNote = charges > 0 ? ` | Charges: ${formatINR(charges)}` : "";
    if (action === "BUY") {
        const totalOut = Math.round((turnover + charges) * 100) / 100;
        let pos = cState.holdings.find((h) => h.asset === asset);
        if (!pos) {
            pos = {
                asset, firstBuyTime: ts, holdingInterval: "0m", totalBought: 0, soldQty: 0,
                leftoverShares: 0, avgBuyPrice: 0, livePrice: price, marginText: "₹0 (0.00%)",
                leftoverMarketValue: 0, targetPrice: "", stopLossPrice: "",
            };
            cState.holdings.push(pos);
        }
        else if (pos.leftoverShares === 0) {
            pos.firstBuyTime = ts;
        }
        const prevValue = pos.leftoverShares * pos.avgBuyPrice;
        const newLeftover = pos.leftoverShares + qty;
        pos.avgBuyPrice = Math.round(((prevValue + totalOut) / newLeftover) * 100) / 100;
        pos.totalBought += qty;
        pos.leftoverShares = newLeftover;
        pos.livePrice = price;
        cState.availableCash = Math.round((cState.availableCash - totalOut) * 100) / 100;
        cState.lastActivity = ts;
        cState.logs.push({
            exactDateTime: ts, action: "BUY", asset, qty, price, cashInOut: -totalOut,
            t1Status: "T+1", leftoverShares: pos.leftoverShares, runningCashBalance: cState.availableCash,
            holdingTimeline: "0m",
            detailedExplanation: `Bought ${qty} ${asset} @ ${formatINR(price)} (Cash Out: -${formatINR(totalOut)}${chargeNote}). Avg Buy: ${formatINR(pos.avgBuyPrice)}. Leftover: ${pos.leftoverShares} shares.`,
        });
        recalculateClientSummary(cState);
        const alert = cState.availableCash < 0 ? `[MARGIN ALERT] ${cState.sheetName} cash negative: ${formatINR(cState.availableCash)}` : undefined;
        return { ok: true, summary: `${cState.sheetName}: BUY ${qty} ${asset} @ ${formatINR(price)} (-${formatINR(totalOut)})`, alert };
    }
    const pos = cState.holdings.find((h) => h.asset === asset);
    const avail = pos ? pos.leftoverShares : 0;
    if (!pos || avail < qty) {
        return { ok: false, summary: `BLOCKED: ${cState.sheetName} only has ${avail} leftover shares of ${asset}, cannot sell ${qty}.` };
    }
    const netIn = Math.round((turnover - charges) * 100) / 100;
    const costBasis = Math.round(qty * pos.avgBuyPrice * 100) / 100;
    const tradePnl = Math.round((netIn - costBasis) * 100) / 100;
    const held = computeHoldingInterval(pos.firstBuyTime, ts);
    pos.soldQty += qty;
    pos.leftoverShares -= qty;
    pos.livePrice = price;
    cState.availableCash = Math.round((cState.availableCash + netIn) * 100) / 100;
    cState.unsettledT1Cash = Math.round((cState.unsettledT1Cash + netIn) * 100) / 100;
    cState.realizedPnl = Math.round((cState.realizedPnl + tradePnl) * 100) / 100;
    cState.lastActivity = ts;
    const pnlLabel = tradePnl >= 0 ? `PROFIT: +${formatINR(tradePnl)}` : `LOSS: ${formatINR(tradePnl)}`;
    cState.logs.push({
        exactDateTime: ts, action: "SELL", asset, qty, price, cashInOut: netIn,
        t1Status: "T+1 Unsettled", leftoverShares: pos.leftoverShares, runningCashBalance: cState.availableCash,
        holdingTimeline: held,
        detailedExplanation: `Sold ${qty} ${asset} @ ${formatINR(price)} (Cash In: +${formatINR(netIn)}${chargeNote} | Bought @ ${formatINR(pos.avgBuyPrice)} on ${pos.firstBuyTime} | Held: ${held} -> ${pnlLabel}). Leftover: ${pos.leftoverShares} shares.`,
    });
    recalculateClientSummary(cState);
    return { ok: true, summary: `${cState.sheetName}: SELL ${qty} ${asset} @ ${formatINR(price)} (${pnlLabel})` };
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
        let taxSheet = sheets.items.find((s) => s.name === TAX_SHEET_NAME);
        if (!taxSheet)
            taxSheet = sheets.add(TAX_SHEET_NAME);
        let orderSheet = sheets.items.find((s) => s.name === ORDER_BOOK_SHEET_NAME);
        const createdOrderSheet = !orderSheet;
        if (!orderSheet)
            orderSheet = sheets.add(ORDER_BOOK_SHEET_NAME);
        const clientSheets = sheets.items.filter((s) => isClientSheetName(s.name));
        const usedRanges = clientSheets.map((s) => s.getUsedRangeOrNullObject());
        usedRanges.forEach((ur) => ur.load("values"));
        const orderUsed = orderSheet.getUsedRangeOrNullObject();
        orderUsed.load("values");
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
        const orders = createdOrderSheet || orderUsed.isNullObject
            ? []
            : parseOrderBookValues(orderUsed.values);
        let ordersDirty = createdOrderSheet;
        // Save Undo snapshot if any mutating command is present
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
                summaryLines.push(`Auto-created client sheet: ${clean}`);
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
                        summaryLines.push(`Created client sheet: ${name}`);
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
                    exactDateTime: ts, action: cmd.operation, asset: "CASH", qty: "", price: "",
                    cashInOut: signed, t1Status: "Settled", leftoverShares: "",
                    runningCashBalance: c.availableCash, holdingTimeline: "—",
                    detailedExplanation: `${cmd.operation}: ${signed >= 0 ? "+" : "-"}${formatINR(amt)}. Running Cash: ${formatINR(c.availableCash)}.`,
                });
                recalculateClientSummary(c);
                if (c.availableCash < 0)
                    alerts.push(`[MARGIN ALERT] ${c.sheetName} negative cash: ${formatINR(c.availableCash)}`);
                summaryLines.push(`${c.sheetName}: ${cmd.operation} ${formatINR(amt)}`);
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
                    const res = applyTradeToState(c, cmd.operation, asset, Math.abs(alloc.qty), price, ts, chargesCfg);
                    if (!res.ok)
                        return { ok: false, message: res.summary };
                    summaryLines.push(res.summary);
                    if (res.alert)
                        alerts.push(res.alert);
                }
            }
            else if (cmd.operation === "UPDATE_PRICE") {
                const updates = cmd.updates && cmd.updates.length > 0
                    ? cmd.updates
                    : cmd.asset && cmd.price
                        ? [{ asset: cmd.asset, price: cmd.price }]
                        : [];
                for (const upd of updates) {
                    const asset = normalizeAssetName(upd.asset, knownAssets);
                    let count = 0;
                    for (const c of clientMap.values()) {
                        const pos = c.holdings.find((h) => h.asset === asset);
                        if (pos) {
                            pos.livePrice = upd.price;
                            recalculateClientSummary(c);
                            count++;
                            if (typeof pos.targetPrice === "number" && upd.price >= pos.targetPrice) {
                                alerts.push(`[TARGET HIT] ${c.sheetName} ${asset} @ ${formatINR(upd.price)} (Target ${formatINR(pos.targetPrice)})`);
                            }
                            if (typeof pos.stopLossPrice === "number" && upd.price <= pos.stopLossPrice) {
                                alerts.push(`[SL HIT] ${c.sheetName} ${asset} @ ${formatINR(upd.price)} (SL ${formatINR(pos.stopLossPrice)})`);
                            }
                        }
                    }
                    for (const o of orders) {
                        if (o.status === "PENDING" && o.asset === asset) {
                            const hit = (o.side === "BUY" && upd.price <= o.triggerPrice) || (o.side === "SELL" && upd.price >= o.triggerPrice);
                            if (hit) {
                                o.status = "TRIGGERED";
                                ordersDirty = true;
                                alerts.push(`[ORDER TRIGGERED] ${o.client} ${o.side} ${o.qty} ${o.asset} @ ${formatINR(upd.price)}`);
                            }
                        }
                    }
                    summaryLines.push(`Updated ${asset} LTP to ${formatINR(upd.price)} (${count} client sheets).`);
                }
            }
            else if (cmd.operation === "SET_ALERT") {
                const c = getClient(cmd.client || "");
                const asset = normalizeAssetName(cmd.asset || "", knownAssets);
                const pos = c?.holdings.find((h) => h.asset === asset);
                if (!c || !pos)
                    return { ok: false, message: `Holding ${asset} not found for ${cmd.client}.` };
                if (cmd.targetPrice)
                    pos.targetPrice = cmd.targetPrice;
                if (cmd.stopLossPrice)
                    pos.stopLossPrice = cmd.stopLossPrice;
                recalculateClientSummary(c);
                summaryLines.push(`Alert set for ${c.sheetName} ${asset}: Target ${pos.targetPrice || "—"}, SL ${pos.stopLossPrice || "—"}`);
            }
            else if (cmd.operation === "LIMIT_ORDER") {
                const c = getClient(cmd.client || "");
                if (!c)
                    return { ok: false, message: `Client "${cmd.client}" not found.` };
                const asset = normalizeAssetName(cmd.asset || "", knownAssets);
                const ord = {
                    id: `ORD-${Date.now().toString().slice(-5)}`,
                    createdAt: ts,
                    client: c.sheetName,
                    side: cmd.side || "BUY",
                    asset,
                    qty: cmd.qty || 0,
                    triggerPrice: cmd.price || 0,
                    status: "PENDING",
                };
                orders.push(ord);
                ordersDirty = true;
                summaryLines.push(`Limit Order Logged (${ord.id}): ${ord.client} ${ord.side} ${ord.qty} ${ord.asset} @ ${formatINR(ord.triggerPrice)}`);
            }
            else if (cmd.operation === "SETTLE_T1") {
                let settledTotal = 0;
                for (const c of clientMap.values()) {
                    if (c.unsettledT1Cash > 0) {
                        settledTotal += c.unsettledT1Cash;
                        c.unsettledT1Cash = 0;
                        c.logs.forEach((l) => {
                            if (l.t1Status === "T+1 Unsettled" || l.t1Status === "T+1")
                                l.t1Status = "Settled";
                        });
                        c.dirty = true;
                    }
                }
                summaryLines.push(`T+1 Settlement Sweep complete: ${formatINR(settledTotal)} marked Settled.`);
            }
            else if (cmd.operation === "STATEMENT") {
                const c = getClient(cmd.client || "");
                if (!c)
                    return { ok: false, message: `Client "${cmd.client}" not found.` };
                const stName = sanitizeSheetName(`Statement_${c.sheetName}`);
                let stSheet = sheets.items.find((s) => s.name === stName);
                if (!stSheet)
                    stSheet = sheets.add(stName);
                stSheet.getRange("A1:D1").values = [[`KhataFolio AI — Client Statement: ${c.sheetName}`, "", "Generated:", ts]];
                styleRange(stSheet.getRange("A1:D1"), HEADER_FILL, HEADER_FONT);
                stSheet.getRange("A3:D4").values = [
                    ["Available Cash", "Invested Value", "Market Value", "Overall Net P&L"],
                    [c.availableCash, c.totalInvested, c.marketValue, c.overallNetPnl],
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
                summaryLines.push(`Generated printable statement sheet: ${stName} (Ready for File > Export > PDF).`);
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
                        exactDateTime: ts, action: "DIVIDEND", asset, qty: pos.leftoverShares, price: perShare || payout,
                        cashInOut: payout, t1Status: "Settled", leftoverShares: pos.leftoverShares, runningCashBalance: c.availableCash,
                        holdingTimeline: computeHoldingInterval(pos.firstBuyTime, ts),
                        detailedExplanation: `Dividend on ${pos.leftoverShares} ${asset}: +${formatINR(payout)}.`,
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
                    pos.livePrice = Math.round((pos.livePrice / factor) * 100) / 100;
                    c.lastActivity = ts;
                    c.logs.push({
                        exactDateTime: ts, action: cmd.operation, asset, qty: newQ - oldQ, price: pos.avgBuyPrice,
                        cashInOut: 0, t1Status: "Corporate Action", leftoverShares: newQ, runningCashBalance: c.availableCash,
                        holdingTimeline: computeHoldingInterval(pos.firstBuyTime, ts),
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
                        message: `${c.sheetName} — Cash: ${formatINR(c.availableCash)} | Net P&L: ${formatINR(c.overallNetPnl)}\n` +
                            (active.length ? active.map((h) => `• ${h.asset}: ${h.leftoverShares} sh @ ${formatINR(h.avgBuyPrice)} (${h.marginText})`).join("\n") : "No active holdings."),
                    };
                }
                return {
                    ok: true,
                    message: clients.map((c) => `• ${c.sheetName}: Cash ${formatINR(c.availableCash)} | Mkt ${formatINR(c.marketValue)} | Net P&L ${formatINR(c.overallNetPnl)}`).join("\n"),
                };
            }
        }
        // Commit all dirty sheets + Master_Overview + Tax_Summary + Order_Book in ONE final sync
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
            writeTaxSummaryBatched(taxSheet, allClients, supportsProtection, supportsAutofit, lockFormulas);
        }
        if (ordersDirty) {
            writeOrderBookBatched(orderSheet, orders, supportsAutofit);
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
        const taxSheet = sheets.items.find((s) => s.name === TAX_SHEET_NAME);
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
        if (taxSheet) {
            writeTaxSummaryBatched(taxSheet, allClients, supportsProtection, supportsAutofit, lockFormulas);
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
                                badge.textContent = "Excel Live-Synced ✓";
                        }
                        catch {
                            // ignore transient edit conflicts while user is typing
                        }
                    }, 700);
                });
            }
            await context.sync();
        });
    }
    catch {
        // Graceful fallback if host doesn't support onChanged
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
            return { ok: false, text: "No client sheet found to generate WhatsApp statement." };
        const ur = ws.getUsedRangeOrNullObject();
        ur.load("values");
        await context.sync();
        const vals = ur.isNullObject ? [] : ur.values;
        const st = parseClientSheetValues(ws.name, vals);
        const active = st.holdings.filter((h) => h.leftoverShares > 0);
        const recentLogs = st.logs.slice(-5).reverse();
        const lines = [
            `*KhataFolio AI — ${st.sheetName} Portfolio Statement*`,
            `Free Cash: ${formatINR(st.availableCash)}`,
            `Unsettled T+1: ${formatINR(st.unsettledT1Cash)}`,
            `Invested: ${formatINR(st.totalInvested)} | Mkt Value: ${formatINR(st.marketValue)}`,
            `Unrealized Margin: ${formatINR(st.unrealizedMargin)} | Realized P&L: ${formatINR(st.realizedPnl)}`,
            `Net Account P&L: ${formatINR(st.overallNetPnl)}`,
            "",
            `*Active Holdings (${active.length}):*`,
            ...(active.length
                ? active.map((h) => `• ${h.asset}: ${h.leftoverShares} sh @ Avg ${formatINR(h.avgBuyPrice)} | LTP ${formatINR(h.livePrice)} | ${h.marginText}`)
                : ["• None"]),
            "",
            `*Recent Activity:*`,
            ...(recentLogs.length
                ? recentLogs.map((l) => `• [${l.exactDateTime}] ${l.action} ${l.asset} ${l.qty ? `${l.qty} @ ${formatINR(Number(l.price))}` : formatINR(l.cashInOut)}`)
                : ["• No trades logged yet"]),
        ];
        return { ok: true, text: lines.join("\n") };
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
        const taxSheet = sheets.items.find((s) => s.name === TAX_SHEET_NAME);
        for (const [name, st] of prevMap.entries()) {
            const ws = sheets.items.find((s) => s.name === name);
            if (ws)
                writeClientSheetBatched(ws, st, supportsProtection, supportsAutofit, lockFormulas);
        }
        const allClients = Array.from(prevMap.values());
        if (masterSheet)
            writeMasterOverviewBatched(masterSheet, allClients, supportsProtection, supportsAutofit, lockFormulas, false);
        if (taxSheet)
            writeTaxSummaryBatched(taxSheet, allClients, supportsProtection, supportsAutofit, lockFormulas);
        await context.sync();
        return { ok: true, message: "Reverted last action across all client sheets." };
    });
}
async function applyProtectionAcrossWorkbook(lock) {
    await Excel.run(async (context) => {
        if (!Office.context.requirements.isSetSupported("ExcelApi", "1.2"))
            return;
        const sheets = context.workbook.worksheets;
        sheets.load("items/name");
        await context.sync();
        for (const s of sheets.items) {
            if (lock)
                s.protection.protect({ allowInsertRows: false, allowDeleteRows: false, allowFormatCells: true });
            else
                s.protection.unprotect();
        }
        await context.sync();
    });
}
// ============================================================================
// Local CSV Contract Note Parser (Zero AI API Calls)
// ============================================================================
function parseCsvCommands(csvText) {
    const lines = csvText.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
    const cmds = [];
    for (const line of lines) {
        if (/^client\s*,/i.test(line))
            continue; // skip header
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
// UI Wiring & Safe DOM Rendering (XSS-Safe)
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
    const lockLabel = document.getElementById("lock-label");
    const locked = isLockFormulasEnabled();
    if (lockBtn && lockIcon && lockLabel) {
        lockBtn.classList.toggle("active", locked);
        lockIcon.textContent = locked ? "🔒" : "🔓";
        lockLabel.textContent = locked ? "Locked" : "Lock";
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
        def.textContent = names.length ? "Select Client…" : "No Clients";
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
        // ignore in non-Excel preview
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
    document.getElementById("btn-toggle-settings")?.addEventListener("click", () => {
        csvDrawer?.classList.add("hidden");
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
        void refreshClientDropdown();
        void registerExcelAutoSyncListeners();
        if (info.host === Office.HostType.Excel) {
            void syncFromManualExcelEdits().then(() => {
                void refreshClientDropdown();
            });
        }
        settingsDrawer?.classList.add("hidden");
        appendMessage("success", "API key saved locally.");
    });
    document.getElementById("btn-clear-key")?.addEventListener("click", () => {
        clearApiKey();
        if (inputKey)
            inputKey.value = "";
        refreshStatusBadges();
        void refreshClientDropdown();
        void registerExcelAutoSyncListeners();
        if (info.host === Office.HostType.Excel) {
            void syncFromManualExcelEdits().then(() => {
                void refreshClientDropdown();
            });
        }
        appendMessage("ai", "API key cleared.");
    });
    document.getElementById("btn-save-charges")?.addEventListener("click", () => {
        saveChargesConfig({
            brokeragePct: parseNum(inputBrok?.value),
            sttPct: parseNum(inputStt?.value),
            otherPct: parseNum(inputOther?.value),
        });
        settingsDrawer?.classList.add("hidden");
        appendMessage("success", "Brokerage, STT & GST/Stamp charges saved.");
    });
    document.getElementById("btn-toggle-tts")?.addEventListener("click", () => {
        setTtsEnabled(!isTtsEnabled());
        refreshStatusBadges();
        void refreshClientDropdown();
        void registerExcelAutoSyncListeners();
        if (info.host === Office.HostType.Excel) {
            void syncFromManualExcelEdits().then(() => {
                void refreshClientDropdown();
            });
        }
        appendMessage("ai", `Voice Readback: ${isTtsEnabled() ? "ON" : "OFF"}`);
    });
    document.getElementById("btn-toggle-lock")?.addEventListener("click", async () => {
        const next = !isLockFormulasEnabled();
        setLockFormulasEnabled(next);
        refreshStatusBadges();
        void refreshClientDropdown();
        void registerExcelAutoSyncListeners();
        if (info.host === Office.HostType.Excel) {
            void syncFromManualExcelEdits().then(() => {
                void refreshClientDropdown();
            });
        }
        try {
            await applyProtectionAcrossWorkbook(next);
            appendMessage("ai", next ? "Sheet protection enabled (Lock Formula Cells ON)." : "Sheet protection disabled.");
        }
        catch (err) {
            appendMessage("error", `Protection toggle error: ${err.message}`);
        }
    });
    document.getElementById("btn-undo")?.addEventListener("click", async () => {
        const res = await performUndo();
        refreshStatusBadges();
        void refreshClientDropdown();
        void registerExcelAutoSyncListeners();
        if (info.host === Office.HostType.Excel) {
            void syncFromManualExcelEdits().then(() => {
                void refreshClientDropdown();
            });
        }
        appendMessage(res.ok ? "ai" : "error", res.message, "Undo");
        if (res.ok)
            speakFeedback(res.message);
    });
    document.getElementById("btn-settle-t1")?.addEventListener("click", async () => {
        const res = await executeCommandBatch([{ operation: "SETTLE_T1" }]);
        refreshStatusBadges();
        void refreshClientDropdown();
        void registerExcelAutoSyncListeners();
        if (info.host === Office.HostType.Excel) {
            void syncFromManualExcelEdits().then(() => {
                void refreshClientDropdown();
            });
        }
        appendMessage(res.ok ? "success" : "error", res.message, "T+1 Settlement");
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
                appendMessage("success", `${res.text}\n\n(Copied to clipboard — ready to paste in WhatsApp!)`, "WhatsApp Statement Copied");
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
        try {
            const res = await executeCommandBatch(cmds);
            refreshStatusBadges();
            void refreshClientDropdown();
            void registerExcelAutoSyncListeners();
            if (info.host === Office.HostType.Excel) {
                void syncFromManualExcelEdits().then(() => {
                    void refreshClientDropdown();
                });
            }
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
        if (!raw)
            return;
        const { key } = getStoredApiKey();
        if (!key) {
            settingsDrawer?.classList.remove("hidden");
            return appendMessage("error", "Please add your Google AI Studio API key in Settings first.");
        }
        appendMessage("user", raw);
        inputCommand.value = "";
        btnSend.disabled = true;
        try {
            const parsed = await parseCommandWithGemini(raw, key);
            const res = await executeCommandBatch([parsed]);
            refreshStatusBadges();
            void refreshClientDropdown();
            void registerExcelAutoSyncListeners();
            if (info.host === Office.HostType.Excel) {
                void syncFromManualExcelEdits().then(() => {
                    void refreshClientDropdown();
                });
            }
            appendMessage(resultKind(res.ok), res.message, res.ok ? parsed.operation : "Action Blocked");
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
function resultKind(ok) {
    return ok ? "success" : "error";
}
