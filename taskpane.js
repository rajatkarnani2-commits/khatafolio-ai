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
const SYSTEM_SHEETS = new Set([MASTER_SHEET_NAME]);
const BLOCK2_START_ROW = 5;
const BLOCK2_MAX_ROWS = 21;
const BLOCK3_HEADER_ROW = 27;
const BLOCK3_START_ROW = 28;
const GREEN_FILL = "#ECFDF5";
const GREEN_FONT = "#047857";
const RED_FILL = "#FEF2F2";
const RED_FONT = "#B91C1C";
const HEADER_FILL = "#0F172A";
const HEADER_FONT = "#FFFFFF";
const SUBHEADER_FILL = "#F1F5F9";
const SUBHEADER_FONT = "#0F172A";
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
function formatAssetWithType(rawAsset) {
    const cleaned = rawAsset.trim().replace(/\s+/g, " ");
    if (!cleaned)
        return "";
    // Check if it already has bracketed instrument type
    const match = cleaned.match(/^(.*?)\s*\((.*?)\)$/);
    if (match) {
        const base = match[1].trim().toUpperCase();
        const type = match[2].trim();
        let normType = "Equity Share";
        const lt = type.toLowerCase();
        if (lt.includes("mutual fund") || lt === "mf")
            normType = "Mutual Fund";
        else if (lt.includes("etf") || lt.includes("bees"))
            normType = "ETF";
        else if (lt.includes("option") || lt.includes("ce") || lt.includes("pe") || lt.includes("call") || lt.includes("put"))
            normType = "Option";
        else if (lt.includes("future") || lt.includes("fut"))
            normType = "Future";
        else if (lt.includes("bond") || lt.includes("sgb") || lt.includes("ncd") || lt.includes("g-sec"))
            normType = "Bond";
        else if (lt.includes("equity") || lt.includes("share") || lt.includes("stock"))
            normType = "Equity Share";
        else
            normType = type;
        return `${base} (${normType})`;
    }
    const upper = cleaned.toUpperCase();
    if (upper.endsWith(" BEES") || upper.endsWith("BEES") || upper.includes(" ETF")) {
        return `${upper} (ETF)`;
    }
    if (upper.endsWith(" CE") || upper.endsWith(" PE") || /\b(CALL|PUT)\b/i.test(upper)) {
        return `${upper} (Option)`;
    }
    if (upper.endsWith(" FUT") || upper.endsWith(" FUTURE")) {
        return `${upper} (Future)`;
    }
    if (/\b(MUTUAL FUND|GROWTH FUND|INDEX FUND|ELSS|BLUECHIP FUND)\b/i.test(upper)) {
        return `${upper} (Mutual Fund)`;
    }
    if (/\b(BOND|SGB|NCD|GOI|GSEC)\b/i.test(upper)) {
        return `${upper} (Bond)`;
    }
    // Default to (Equity Share) for stocks
    return `${upper} (Equity Share)`;
}
function normalizeAssetName(rawAsset, knownAssets) {
    const cleaned = rawAsset.trim().replace(/\s+/g, " ");
    const lower = cleaned.toLowerCase();
    const compact = lower.replace(/[^a-z0-9]/g, "");
    // Base without bracketed type
    const baseOnly = cleaned.replace(/\s*\(.*?\)$/, "").trim();
    const baseLower = baseOnly.toLowerCase();
    const baseCompact = baseLower.replace(/[^a-z0-9]/g, "");
    let canonicalBase = "";
    if (ASSET_ALIASES[baseLower])
        canonicalBase = ASSET_ALIASES[baseLower];
    else if (ASSET_ALIASES[baseCompact])
        canonicalBase = ASSET_ALIASES[baseCompact];
    else if (ASSET_ALIASES[lower])
        canonicalBase = ASSET_ALIASES[lower];
    else if (ASSET_ALIASES[compact])
        canonicalBase = ASSET_ALIASES[compact];
    const targetToMatch = (canonicalBase || baseOnly).toUpperCase();
    // Try matching against knownAssets (comparing base names)
    let bestMatch = "";
    let bestDist = Infinity;
    for (const known of knownAssets) {
        const knownBase = known.replace(/\s*\(.*?\)$/, "").trim().toUpperCase();
        if (knownBase === targetToMatch) {
            return known; // exact match on known asset
        }
        const dist = levenshtein(targetToMatch, knownBase);
        const maxLen = Math.max(targetToMatch.length, knownBase.length);
        if (dist <= Math.max(2, Math.floor(maxLen * 0.28)) && dist < bestDist) {
            bestDist = dist;
            bestMatch = known;
        }
    }
    if (bestMatch && bestDist <= 2) {
        return bestMatch;
    }
    // If new asset, format with type
    return formatAssetWithType(canonicalBase || cleaned);
}
function formatRawDateCell(val) {
    if (val === null || val === undefined || val === "" || val === "—")
        return "";
    if (typeof val === "number" && val > 30000 && val < 70000) {
        const utcDays = Math.floor(val - 25569);
        const date = new Date(utcDays * 86400 * 1000);
        return formatDateToDisplay(date);
    }
    const s = String(val).trim();
    if (/^\d{5}$/.test(s)) {
        const n = parseInt(s, 10);
        if (n > 30000 && n < 70000) {
            const utcDays = Math.floor(n - 25569);
            const date = new Date(utcDays * 86400 * 1000);
            return formatDateToDisplay(date);
        }
    }
    return s;
}
function formatRawTimeCell(val) {
    if (val === null || val === undefined || val === "" || val === "—")
        return "";
    if (typeof val === "number" && val >= 0 && val < 1) {
        const totalMinutes = Math.round(val * 24 * 60);
        const hours24 = Math.floor(totalMinutes / 60);
        const minutes = totalMinutes % 60;
        const ap = hours24 >= 12 ? "PM" : "AM";
        const hours12 = hours24 % 12 || 12;
        return `${String(hours12).padStart(2, "0")}:${String(minutes).padStart(2, "0")} ${ap}`;
    }
    const s = String(val).trim();
    if (/^0\.\d+$/.test(s)) {
        const f = parseFloat(s);
        if (f >= 0 && f < 1) {
            const totalMinutes = Math.round(f * 24 * 60);
            const hours24 = Math.floor(totalMinutes / 60);
            const minutes = totalMinutes % 60;
            const ap = hours24 >= 12 ? "PM" : "AM";
            const hours12 = hours24 % 12 || 12;
            return `${String(hours12).padStart(2, "0")}:${String(minutes).padStart(2, "0")} ${ap}`;
        }
    }
    return s;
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
    return (name !== MASTER_SHEET_NAME &&
        name !== "Tax_Summary" &&
        name !== "Order_Book" &&
        !name.startsWith("Statement_") &&
        name.toLowerCase() !== "sheet1");
}
function parseDisplayDate(dateStr) {
    if (!dateStr || !dateStr.trim())
        return null;
    const parts = dateStr.trim().split(/[\s-]+/);
    if (parts.length >= 3) {
        const months = {
            jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5,
            jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11,
        };
        const day = parseInt(parts[0], 10);
        const mStr = parts[1].toLowerCase().slice(0, 3);
        const year = parseInt(parts[2], 10);
        if (!isNaN(day) && mStr in months && !isNaN(year)) {
            return new Date(year, months[mStr], day);
        }
    }
    const d = new Date(dateStr);
    return isNaN(d.getTime()) ? null : d;
}
function formatDateToDisplay(d) {
    const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
    const dd = String(d.getDate()).padStart(2, "0");
    const mmm = months[d.getMonth()];
    const yyyy = d.getFullYear();
    return `${dd}-${mmm}-${yyyy}`;
}
/** Generates a realistic random execution time during NSE normal trading hours (09:15 AM to 03:30 PM) */
function getRandomNseMarketTime() {
    const nseStartMins = 9 * 60 + 15; // 09:15 AM = 555 mins
    const nseEndMins = 15 * 60 + 30; // 03:30 PM = 930 mins
    const randomMins = nseStartMins + Math.floor(Math.random() * (nseEndMins - nseStartMins + 1));
    const hours24 = Math.floor(randomMins / 60);
    const minutes = randomMins % 60;
    const ampm = hours24 >= 12 ? "PM" : "AM";
    const hours12 = hours24 % 12 || 12;
    return `${String(hours12).padStart(2, "0")}:${String(minutes).padStart(2, "0")} ${ampm}`;
}
/** Resolves explicit or relative dates (today, yesterday, 3 days back, etc.) to real-time formatted date */
function resolveRealtimeDate(rawDate) {
    if (!rawDate || !rawDate.trim())
        return "";
    const cleaned = rawDate.trim().toLowerCase();
    // "today", "aaj", "current"
    if (/^(today|aaj|current|now)$/i.test(cleaned)) {
        return formatDateToDisplay(new Date());
    }
    // "yesterday", "kal", "beeta kal"
    if (/^(yesterday|kal|beeta\s*kal)$/i.test(cleaned)) {
        const d = new Date();
        d.setDate(d.getDate() - 1);
        return formatDateToDisplay(d);
    }
    // "day before yesterday", "parso"
    if (/^(day\s*before\s*yesterday|parso)$/i.test(cleaned)) {
        const d = new Date();
        d.setDate(d.getDate() - 2);
        return formatDateToDisplay(d);
    }
    // "tomorrow", "kal" (in future context)
    if (/^(tomorrow|aane\s*wala\s*kal)$/i.test(cleaned)) {
        const d = new Date();
        d.setDate(d.getDate() + 1);
        return formatDateToDisplay(d);
    }
    // "N days back", "N days ago", "N din pehle", "3 days back"
    const daysBackMatch = cleaned.match(/^(\d+)\s*(?:days?|din)\s*(?:back|ago|pehle)?$/i);
    if (daysBackMatch) {
        const numDays = parseInt(daysBackMatch[1], 10);
        const d = new Date();
        d.setDate(d.getDate() - numDays);
        return formatDateToDisplay(d);
    }
    // Try parsing direct date formats e.g. "25-Nov-2026", "2026-11-25", "25 Nov"
    const parsed = parseDisplayDate(rawDate);
    if (parsed) {
        return formatDateToDisplay(parsed);
    }
    if (/^\d{2}-[A-Za-z]{3}-\d{4}$/.test(rawDate.trim())) {
        return rawDate.trim();
    }
    return rawDate.trim();
}
/**
 * Resolves Date and Time according to user specification:
 * - If user did NOT mention date or time: keep both BLANK ("")
 * - If user mentioned relative date (today, yesterday, 3 days back, etc.): fetch real-time date
 * - If user did not mention specific time: generate a random time within NSE market hours (09:15 AM - 03:30 PM)
 * - If user mentioned specific time: use that exact time
 */
function resolveCommandDateTime(cmd) {
    const rawDate = (cmd.date || "").trim();
    const rawTime = (cmd.time || "").trim();
    const rawTs = (cmd.timestamp || "").trim();
    let dateInput = rawDate;
    let timeInput = rawTime;
    if (!dateInput && !timeInput && rawTs) {
        if (/today|yesterday|tomorrow|days?\s*back|days?\s*ago|din\s*pehle|parso|aaj|kal/i.test(rawTs) ||
            /\d{2}-[A-Za-z]{3}-\d{4}|\d{4}-\d{2}-\d{2}/.test(rawTs)) {
            const timeMatch = rawTs.match(/(\d{1,2}:\d{2}(?::\d{2})?\s*(?:AM|PM|am|pm)?)/);
            if (timeMatch)
                timeInput = timeMatch[1];
            dateInput = rawTs.replace(/(\d{1,2}:\d{2}(?::\d{2})?\s*(?:AM|PM|am|pm)?)/, "").trim();
        }
        else if (/(\d{1,2}:\d{2}\s*(?:AM|PM|am|pm)?)/i.test(rawTs)) {
            timeInput = rawTs;
        }
    }
    // If user EXCLUSIVELY did not mention date or time:
    if (!dateInput && !timeInput) {
        return { dateStr: "", timeStr: "" };
    }
    let finalDate = "";
    if (dateInput) {
        finalDate = resolveRealtimeDate(dateInput);
    }
    let finalTime = "";
    if (timeInput) {
        const m = timeInput.match(/(\d{1,2}):(\d{2})\s*(AM|PM|am|pm)?/i);
        if (m) {
            let h = parseInt(m[1], 10);
            const min = m[2];
            let ap = (m[3] || "").toUpperCase();
            if (!ap) {
                if (h >= 9 && h <= 11)
                    ap = "AM";
                else if (h >= 12 || h <= 5)
                    ap = "PM";
                else
                    ap = "AM";
            }
            h = h % 12 || 12;
            finalTime = `${String(h).padStart(2, "0")}:${min} ${ap}`;
        }
        else {
            finalTime = timeInput;
        }
    }
    else if (finalDate) {
        // User mentioned date (like today, yesterday, 3 days back) but NO time
        // -> "take some random time in the nse markets operationg hour timeline if the user doesnt exclsuives states that as well"
        finalTime = getRandomNseMarketTime();
    }
    return { dateStr: finalDate, timeStr: finalTime };
}
function splitDateAndTime(fullTimestamp) {
    if (!fullTimestamp || !fullTimestamp.trim() || fullTimestamp.trim() === "—") {
        return { dateStr: "", timeStr: "" };
    }
    const trimmed = fullTimestamp.trim();
    const match = trimmed.match(/^(\d{2}-[A-Za-z]{3}-\d{4}|\d{4}-\d{2}-\d{2})\s*(.*)$/);
    if (match) {
        return {
            dateStr: match[1],
            timeStr: match[2].trim(),
        };
    }
    const parts = trimmed.split(/\s+/);
    if (parts.length >= 2) {
        return { dateStr: parts[0], timeStr: parts.slice(1).join(" ") };
    }
    return { dateStr: trimmed, timeStr: "" };
}
function computeDaysBetween(startDateStr, endDateStr) {
    const s = parseDisplayDate(startDateStr);
    const e = parseDisplayDate(endDateStr);
    if (!s || !e)
        return 0;
    return Math.max(0, Math.round((e.getTime() - s.getTime()) / (1000 * 60 * 60 * 24)));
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
    const systemInstruction = `You are KhataFolio AI's elite Indian Stock Broker Multi-Client Ledger & Passbook Intelligence Agent.
You interpret chat messages, voice transcripts (Hindi, Hinglish, English, or mixed speech), and broker screenshots.

HUMAN CLIENT RECOGNITION & DISAMBIGUATION (CRITICAL):
1. HUMANS ARE CLIENTS, COMPANIES/TICKERS ARE ASSETS:
   - Any person's name (e.g., Rajat, Ravi, Khushi, Raj, Amit, Suresh, Pooja, Ramesh, Priya, Ankit, Neha, Vikram, Sneha, Rohan, Mohit, Deepak, Vikas, Rahul, etc.) is a HUMAN CLIENT.
   - Company stocks, ETFs, mutual funds, futures/options (e.g., Tata Motors, Reliance, Infosys, TVS, TVF, HDFC Bank, ITC, Gold Bees, Nifty 24500 CE) are FINANCIAL ASSETS.
   - If user says "cash balance of ravi is 20000 initially", "Ravi" is the CLIENT.
   - If user says "balances of rajat khushi raj is 5000 initially", understand that "Rajat", "Khushi", and "Raj" are THREE DISTINCT CLIENTS, each with initial balance 5000!

2. HINDI & HINGLISH GRAMMAR / POSTPOSITIONS:
   - Human client names in Hindi/Hinglish often have case markers or postpositions appended:
     "ka", "ki", "ke", "ko", "ne", "se", "me", "pe", "par", "ke liye", "ka account", "wali", "wala"
   - EXAMPLES:
     - "Ravi ka opening balance 20000 hai" -> Client: "Ravi", Amount: 20000
     - "Rajat ko 50 TVS becho 250 pe" -> Client: "Rajat", Asset: "TVS (Equity Share)", Qty: 50, Price: 250
     - "Khushi ne 100 shares kharide" -> Client: "Khushi", Qty: 100
     - "Raj ke account me 5000 jama karo" -> Client: "Raj", Amount: 5000
   - Strip all postpositions cleanly so the client name is always just the clean, capitalized person's name (e.g. "Ravi", "Rajat", "Khushi", "Raj").

3. ASSET TYPE IN BRACKETS:
   - Identify the asset class and always format the asset name with its bracketed type:
     - Equity share/stock: "TVS (Equity Share)", "Tata Motors (Equity Share)", "Reliance (Equity Share)", "Infosys (Equity Share)"
     - Mutual Fund: "TVF (Mutual Fund)", "Parag Parikh (Mutual Fund)", "SBI Bluechip (Mutual Fund)"
     - ETF: "Gold Bees (ETF)", "Nifty Bees (ETF)", "Silver Bees (ETF)"
     - Option: "Nifty 24500 CE (Option)", "BankNifty 51000 PE (Option)"
     - Future: "Tata Motors FUT (Future)"
     - Bond / SGB: "SGB (Bond)"

OPERATIONS SCHEMA:
1. INITIAL / CURRENT CASH BALANCES (SINGLE OR MULTI-CLIENT):
When user mentions initial, opening, or current balance, or sets client balance (e.g. "initial balance of ravi is 20000", "balances of rajat khushi raj is 5000 initially", "current balance of rajat is 50000"):
Use "SET_BALANCE" (or array of "SET_BALANCE" for multiple clients):
[
  { "operation": "SET_BALANCE", "client": "Ravi", "amount": 20000, "explanation": "Initial / Opening cash balance" },
  { "operation": "SET_BALANCE", "client": "Rajat", "amount": 5000, "explanation": "Initial / Opening cash balance" },
  { "operation": "SET_BALANCE", "client": "Khushi", "amount": 5000, "explanation": "Initial / Opening cash balance" },
  { "operation": "SET_BALANCE", "client": "Raj", "amount": 5000, "explanation": "Initial / Opening cash balance" }
]
NOTE: If user provides initial balance AND trades in the same prompt (e.g. "initial balance of ravi is 20000, bought 50 tvs at 250 for ravi"), return an ARRAY with SET_BALANCE first, followed by the BUY command! All subsequent transactions are debited/credited from this balance.

2. BUY (single or multi-client split):
{
  "operation": "BUY",
  "asset": "TVS (Equity Share)",
  "price": 250,
  "date": "today", // ONLY if user explicitly mentioned date/relative date (today, yesterday, 3 days back, etc.), else omit
  "time": "10:30 AM", // ONLY if user explicitly mentioned specific time, else omit
  "allocations": [{ "client": "Ravi", "qty": 50 }]
}

3. SELL (with optional lot buy-price awareness):
{
  "operation": "SELL",
  "asset": "TVS (Equity Share)",
  "price": 320,
  "fromBuyPrice": 250, // if user specified "from the 250 lot" or "jo 250 me kharida tha"
  "date": "yesterday",
  "time": "02:15 PM",
  "allocations": [{ "client": "Ravi", "qty": 50, "fromBuyPrice": 250 }]
}

4. FUNDS_IN or FUNDS_OUT (Cash Deposits/Withdrawals):
{ "operation": "FUNDS_IN" | "FUNDS_OUT", "client": "Rajat", "amount": 50000, "date": "today", "explanation": "Cash deposit" }

5. BATCH_HOLDINGS (from attached screenshot/photo OR bulk holdings list):
{
  "operation": "BATCH_HOLDINGS",
  "client": "Rajat",
  "holdings": [
    { "asset": "TATA MOTORS (Equity Share)", "qty": 100, "avgBuyPrice": 250 },
    { "asset": "RELIANCE (Equity Share)", "qty": 50, "avgBuyPrice": 2900 }
  ]
}

6. CREATE_CLIENTS:
{ "operation": "CREATE_CLIENTS", "clients": ["Raj", "Rajat", "Khushi"] }

7. STATEMENT:
{ "operation": "STATEMENT", "client": "Rajat" }

8. QUERY (Check or fetch balance / portfolio / summary):
{ "operation": "QUERY", "queryType": "CLIENT_SUMMARY", "client": "Ravi" }

CRITICAL RULES:
- When multiple clients or multiple transactions are mentioned in a single message, ALWAYS return a JSON ARRAY of command objects.
- Distinguish quantity vs sell/buy price accurately (e.g. "Rajat sold 100 shares at 320" -> qty=100, price=320).
- If the user mentions an earlier purchase price (e.g. "jo 250 me kharida tha", "bought at 250"), extract fromBuyPrice=250.
- When an image is attached, extract stock name, quantity, and buy price into operation "BATCH_HOLDINGS".
- DATE & TIME: If the user explicitly states a date (e.g. "today", "yesterday", "tomorrow", "3 days back", "parso", "kal", "aaj", "on 25th Nov"), put it in "date".
- If the user explicitly states a time (e.g. "at 10:30 AM", "at 2 PM"), put it in "time".
- If the user does NOT mention date or time, DO NOT invent one! Leave "date" and "time" completely omitted or null.`;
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
    const parsed = JSON.parse(text);
    if (Array.isArray(parsed)) {
        return parsed;
    }
    return [parsed];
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
            const dt = splitDateAndTime(l.exactDateTime || `${l.date} ${l.time}`);
            lots.push({
                qty,
                buyPrice: price,
                buyDate: l.date || dt.dateStr,
                buyTime: l.time || dt.timeStr,
            });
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
        const is14Col = row.length >= 14;
        const is12Col = row.length >= 12 && !is14Col;
        let date = "";
        let time = "";
        let action = "";
        let asset = "";
        let qty = "";
        let price = "";
        let grossValue = 0;
        let brokerage = 0;
        let cashInOut = 0;
        let leftoverShares = "";
        let runningCashBalance = 0;
        let holdingDays = "";
        let holdingTimeline = "";
        let detailedExplanation = "";
        if (is14Col) {
            date = formatRawDateCell(row[0]);
            time = formatRawTimeCell(row[1]);
            action = String(row[2] ?? "");
            asset = formatAssetWithType(String(row[3] ?? ""));
            qty = row[4] === "" ? "" : parseNum(row[4]);
            price = row[5] === "" ? "" : parseNum(row[5]);
            grossValue = parseNum(row[6]);
            brokerage = parseNum(row[7]);
            cashInOut = parseNum(row[8]);
            leftoverShares = row[9] === "" ? "" : parseNum(row[9]);
            runningCashBalance = parseNum(row[10]);
            holdingDays = String(row[11] ?? "");
            holdingTimeline = String(row[12] ?? "");
            detailedExplanation = String(row[13] ?? "");
        }
        else if (is12Col) {
            const dt = splitDateAndTime(formatRawDateCell(row[0]));
            date = dt.dateStr;
            time = dt.timeStr;
            action = String(row[1] ?? "");
            asset = formatAssetWithType(String(row[2] ?? ""));
            qty = row[3] === "" ? "" : parseNum(row[3]);
            price = row[4] === "" ? "" : parseNum(row[4]);
            grossValue = parseNum(row[5]);
            brokerage = parseNum(row[6]);
            cashInOut = parseNum(row[7]);
            leftoverShares = row[8] === "" ? "" : parseNum(row[8]);
            runningCashBalance = parseNum(row[9]);
            holdingDays = "";
            holdingTimeline = String(row[10] ?? "");
            detailedExplanation = String(row[11] ?? "");
        }
        else {
            const dt = splitDateAndTime(formatRawDateCell(row[0]));
            date = dt.dateStr;
            time = dt.timeStr;
            action = String(row[1] ?? "");
            asset = formatAssetWithType(String(row[2] ?? ""));
            qty = row[3] === "" ? "" : parseNum(row[3]);
            price = row[4] === "" ? "" : parseNum(row[4]);
            cashInOut = parseNum(row[5]);
            leftoverShares = row[6] === "" ? "" : parseNum(row[6]);
            runningCashBalance = parseNum(row[7]);
            holdingTimeline = String(row[8] ?? "");
            detailedExplanation = String(row[9] ?? "");
        }
        state.logs.push({
            date,
            time,
            exactDateTime: `${date} ${time}`.trim(),
            action,
            asset,
            qty,
            price,
            grossValue,
            brokerage,
            cashInOut,
            leftoverShares,
            runningCashBalance,
            holdingDays,
            holdingTimeline,
            detailedExplanation,
        });
    }
    // Block 2: Rows 5-25 (Simplified Stock Inventory & Real-Time Holding Days)
    for (let r = BLOCK2_START_ROW - 1; r < BLOCK2_START_ROW - 1 + BLOCK2_MAX_ROWS; r++) {
        const row = values[r];
        if (!row || !row[0])
            continue;
        const rawAsset = String(row[0]).trim();
        if (!rawAsset)
            continue;
        const asset = formatAssetWithType(rawAsset);
        const totalBought = parseNum(row[1]);
        const soldQty = parseNum(row[2]);
        const leftoverShares = parseNum(row[3]);
        const avgBuyPrice = parseNum(row[4]);
        const investedCostBasis = parseNum(row[5]);
        const isBlock2Extended = row.length >= 10;
        let firstBuyDate = "";
        let firstBuyTime = "";
        let lastTradeDate = "";
        let lastTradeTime = "";
        if (isBlock2Extended) {
            firstBuyDate = formatRawDateCell(row[6]);
            firstBuyTime = formatRawTimeCell(row[7]);
            lastTradeDate = formatRawDateCell(row[8]);
            lastTradeTime = formatRawTimeCell(row[9]);
        }
        else {
            const fb = splitDateAndTime(formatRawDateCell(row[6]));
            const lt = splitDateAndTime(formatRawDateCell(row[7]));
            firstBuyDate = fb.dateStr;
            firstBuyTime = fb.timeStr;
            lastTradeDate = lt.dateStr;
            lastTradeTime = lt.timeStr;
        }
        const lots = reconstructLotsForHolding(asset, state.logs);
        state.holdings.push({
            asset,
            totalBought,
            soldQty,
            leftoverShares,
            avgBuyPrice,
            investedCostBasis,
            firstBuyDate,
            firstBuyTime,
            lastTradeDate,
            lastTradeTime,
            lots,
        });
    }
    if (state.logs.length > 0) {
        const lastL = state.logs[state.logs.length - 1];
        state.lastActivity = `${lastL.date} ${lastL.time}`.trim() || lastL.exactDateTime || "—";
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
function applyBlackTableBorders(range) {
    const outerBorders = ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight"];
    for (const b of outerBorders) {
        try {
            const border = range.format.borders.getItem(b);
            border.style = "Continuous";
            border.color = "#000000";
            border.weight = "Thin";
        }
        catch {
            // ignore
        }
    }
    try {
        const ih = range.format.borders.getItem("InsideHorizontal");
        ih.style = "Continuous";
        ih.color = "#000000";
        ih.weight = "Thin";
    }
    catch {
        // 1-row ranges don't have inside horizontal borders
    }
    try {
        const iv = range.format.borders.getItem("InsideVertical");
        iv.style = "Continuous";
        iv.color = "#000000";
        iv.weight = "Thin";
    }
    catch {
        // 1-col ranges don't have inside vertical borders
    }
}
function writeClientSheetBatched(sheet, state, supportsProtection, supportsAutofit, lockFormulas, chargesCfg) {
    if (supportsProtection)
        sheet.protection.unprotect();
    const chargesRate = Math.round(((chargesCfg.brokeragePct + chargesCfg.sttPct + chargesCfg.otherPct) / 100) * 100000) / 100000;
    // Block 1: Simplified Cash & Account Position (Rows 1-2, Range A1:F2)
    const r1 = sheet.getRange("A1:F1");
    r1.values = [[
            "Client", "Available Cash Balance (₹)", "Total Invested Cost (₹)",
            "Realized Profit / Loss (₹)", "Net Account Position (₹)", "Total Shares Held",
        ]];
    styleRange(r1, HEADER_FILL, HEADER_FONT, true);
    sheet.getRange("A2").values = [[sanitizeCellText(state.sheetName)]];
    // In Block 3, Column I is Cash In / Out (since Col A is Date, Col B is Time, Col C is Action, etc.)
    sheet.getRange("B2:F2").formulas = [[
            "=SUM(I28:I2000)",
            "=SUM(F5:F25)",
            '=B2+C2-SUMIFS(I28:I2000,C28:C2000,"FUNDS_IN")-SUMIFS(I28:I2000,C28:C2000,"FUNDS_OUT")',
            "=B2+C2",
            "=SUM(D5:D25)",
        ]];
    sheet.getRange("A2:F2").numberFormat = [["@", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "#,##0"]];
    applyBlackTableBorders(sheet.getRange("A1:F2"));
    // Block 2: Stock Inventory & Real-Time Holding Days (Rows 4-25, Range A4:L25)
    const r4 = sheet.getRange("A4:L4");
    r4.values = [[
            "Share / Asset", "Total Bought Qty", "Sold Qty", "Holding / Leftover Qty",
            "Avg Buy Price (₹)", "Invested Cost Basis (₹)", "First Buy Date", "First Buy Time",
            "Last Trade Date", "Last Trade Time", "Holding Days (Real-Time)", "Position Status"
        ]];
    styleRange(r4, SUBHEADER_FILL, SUBHEADER_FONT, true);
    const b2Names = [];
    const b2FormulasBF = [];
    const b2DatesGJ = [];
    const b2FormulasKL = [];
    for (let i = 0; i < BLOCK2_MAX_ROWS; i++) {
        const rowNum = BLOCK2_START_ROW + i;
        const h = state.holdings[i];
        if (h && h.asset) {
            b2Names.push([sanitizeCellText(h.asset)]);
            const fDate = h.firstBuyDate || (h.firstBuyTime ? splitDateAndTime(h.firstBuyTime).dateStr : "");
            const fTime = h.firstBuyTime ? splitDateAndTime(h.firstBuyTime).timeStr : "";
            const lDate = h.lastTradeDate || (h.lastTradeTime ? splitDateAndTime(h.lastTradeTime).dateStr : "");
            const lTime = h.lastTradeTime ? splitDateAndTime(h.lastTradeTime).timeStr : "";
            b2DatesGJ.push([sanitizeCellText(fDate), sanitizeCellText(fTime), sanitizeCellText(lDate), sanitizeCellText(lTime)]);
        }
        else {
            b2Names.push([""]);
            b2DatesGJ.push(["", "", "", ""]);
        }
        // Block 3: Action=Col C, Asset=Col D, Qty=Col E, Price=Col F, GrossVal=Col G, CashInOut=Col I
        b2FormulasBF.push([
            `=IF(A${rowNum}<>"",SUMIFS(E$28:E$2000,D$28:D$2000,A${rowNum},C$28:C$2000,"BUY"),"")`,
            `=IF(A${rowNum}<>"",SUMIFS(E$28:E$2000,D$28:D$2000,A${rowNum},C$28:C$2000,"SELL"),"")`,
            `=IF(A${rowNum}<>"",B${rowNum}-C${rowNum},"")`,
            `=IF(AND(A${rowNum}<>"",B${rowNum}>0),ROUND(SUMIFS(G$28:G$2000,D$28:D$2000,A${rowNum},C$28:C$2000,"BUY")/B${rowNum},2),"")`,
            `=IF(A${rowNum}<>"",ROUND(D${rowNum}*E${rowNum},2),"")`,
        ]);
        b2FormulasKL.push([
            `=IF(AND(A${rowNum}<>"",D${rowNum}>0,G${rowNum}<>""),MAX(0,INT(TODAY()-IF(ISNUMBER(G${rowNum}),G${rowNum},DATEVALUE(G${rowNum})))),IF(AND(A${rowNum}<>"",D${rowNum}=0,G${rowNum}<>"",I${rowNum}<>""),MAX(0,INT(IF(ISNUMBER(I${rowNum}),I${rowNum},DATEVALUE(I${rowNum}))-IF(ISNUMBER(G${rowNum}),G${rowNum},DATEVALUE(G${rowNum})))),""))`,
            `=IF(D${rowNum}>0,IF(K${rowNum}<>"","Active ("&K${rowNum}&" days)","Active"),IF(B${rowNum}>0,IF(K${rowNum}<>"","Exited ("&K${rowNum}&" days held)","Exited"),""))`,
        ]);
    }
    sheet.getRange(`A${BLOCK2_START_ROW}:A${BLOCK2_START_ROW + BLOCK2_MAX_ROWS - 1}`).values = b2Names;
    sheet.getRange(`B${BLOCK2_START_ROW}:F${BLOCK2_START_ROW + BLOCK2_MAX_ROWS - 1}`).formulas = b2FormulasBF;
    sheet.getRange(`G${BLOCK2_START_ROW}:J${BLOCK2_START_ROW + BLOCK2_MAX_ROWS - 1}`).values = b2DatesGJ;
    sheet.getRange(`K${BLOCK2_START_ROW}:L${BLOCK2_START_ROW + BLOCK2_MAX_ROWS - 1}`).formulas = b2FormulasKL;
    sheet.getRange(`B${BLOCK2_START_ROW}:D${BLOCK2_START_ROW + BLOCK2_MAX_ROWS - 1}`).numberFormat = Array(BLOCK2_MAX_ROWS).fill(["#,##0", "#,##0", "#,##0"]);
    sheet.getRange(`E${BLOCK2_START_ROW}:F${BLOCK2_START_ROW + BLOCK2_MAX_ROWS - 1}`).numberFormat = Array(BLOCK2_MAX_ROWS).fill(["₹#,##0.00", "₹#,##0.00"]);
    sheet.getRange(`G${BLOCK2_START_ROW}:J${BLOCK2_START_ROW + BLOCK2_MAX_ROWS - 1}`).numberFormat = Array(BLOCK2_MAX_ROWS).fill(["@", "@", "@", "@"]);
    sheet.getRange(`K${BLOCK2_START_ROW}:L${BLOCK2_START_ROW + BLOCK2_MAX_ROWS - 1}`).numberFormat = Array(BLOCK2_MAX_ROWS).fill(["#,##0", "@"]);
    applyBlackTableBorders(sheet.getRange(`A4:L${BLOCK2_START_ROW + BLOCK2_MAX_ROWS - 1}`));
    // Block 3: Passbook Audit Log (Row 27+)
    const r27 = sheet.getRange(`A${BLOCK3_HEADER_ROW}:N${BLOCK3_HEADER_ROW}`);
    r27.values = [[
            "Trade Date", "Trade Time", "Action", "Share / Instrument", "Qty", "Price (₹)",
            "Gross Trade Value (₹)", "Charged Brokerage (₹)", "Cash In / Out (₹)",
            "Leftover Shares", "Running Cash Balance (₹)", "Holding Days", "Holding Timeline & Lot Details", "Passbook Explanation (With Lot Proof)",
        ]];
    styleRange(r27, HEADER_FILL, HEADER_FONT, true);
    if (state.logs.length > 0) {
        const endRow = BLOCK3_START_ROW + state.logs.length - 1;
        const aToFValues = [];
        const gToIFormulas = [];
        const jValues = [];
        const kFormulas = [];
        const lValues = [];
        const mToNValues = [];
        for (let i = 0; i < state.logs.length; i++) {
            const l = state.logs[i];
            const r = BLOCK3_START_ROW + i;
            const tDate = l.date || (l.exactDateTime ? splitDateAndTime(l.exactDateTime).dateStr : "");
            const tTime = l.time || (l.exactDateTime ? splitDateAndTime(l.exactDateTime).timeStr : "");
            aToFValues.push([
                sanitizeCellText(tDate),
                sanitizeCellText(tTime),
                sanitizeCellText(l.action),
                sanitizeCellText(l.asset),
                l.qty === "" ? "" : Number(l.qty) || 0,
                l.price === "" ? "" : Number(l.price) || 0,
            ]);
            // G: Gross Value, H: Charged Brokerage, I: Cash In/Out
            gToIFormulas.push([
                `=IF(OR(C${r}="BUY",C${r}="SELL"),ROUND(E${r}*F${r},2),IF(OR(C${r}="FUNDS_IN",C${r}="FUNDS_OUT",C${r}="DIVIDEND"),F${r},0))`,
                `=IF(OR(C${r}="BUY",C${r}="SELL"),ROUND(G${r}*${chargesRate},2),0)`,
                `=IF(C${r}="BUY",-(G${r}+H${r}),IF(C${r}="SELL",G${r}-H${r},IF(C${r}="FUNDS_IN",F${r},IF(C${r}="FUNDS_OUT",-F${r},IF(C${r}="DIVIDEND",F${r},0)))))`,
            ]);
            jValues.push([l.leftoverShares === "" ? "" : Number(l.leftoverShares) || 0]);
            kFormulas.push([r === BLOCK3_START_ROW ? `=I${BLOCK3_START_ROW}` : `=K${r - 1}+I${r}`]);
            lValues.push([
                l.holdingDays !== undefined && l.holdingDays !== ""
                    ? (typeof l.holdingDays === "number" ? `${l.holdingDays} days` : l.holdingDays)
                    : (l.action === "BUY" ? (tDate ? "0 days (Active)" : "") : "")
            ]);
            mToNValues.push([
                sanitizeCellText(l.holdingTimeline),
                sanitizeCellText(l.detailedExplanation),
            ]);
        }
        sheet.getRange(`A${BLOCK3_START_ROW}:F${endRow}`).values = aToFValues;
        sheet.getRange(`G${BLOCK3_START_ROW}:I${endRow}`).formulas = gToIFormulas;
        sheet.getRange(`J${BLOCK3_START_ROW}:J${endRow}`).values = jValues;
        sheet.getRange(`K${BLOCK3_START_ROW}:K${endRow}`).formulas = kFormulas;
        sheet.getRange(`L${BLOCK3_START_ROW}:L${endRow}`).values = lValues;
        sheet.getRange(`M${BLOCK3_START_ROW}:N${endRow}`).values = mToNValues;
        sheet.getRange(`A${BLOCK3_START_ROW}:B${endRow}`).numberFormat = Array(state.logs.length).fill(["@", "@"]);
        sheet.getRange(`C${BLOCK3_START_ROW}:D${endRow}`).numberFormat = Array(state.logs.length).fill(["@", "@"]);
        sheet.getRange(`E${BLOCK3_START_ROW}:E${endRow}`).numberFormat = Array(state.logs.length).fill(["#,##0"]);
        sheet.getRange(`F${BLOCK3_START_ROW}:I${endRow}`).numberFormat = Array(state.logs.length).fill(["₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00"]);
        sheet.getRange(`J${BLOCK3_START_ROW}:J${endRow}`).numberFormat = Array(state.logs.length).fill(["#,##0"]);
        sheet.getRange(`K${BLOCK3_START_ROW}:K${endRow}`).numberFormat = Array(state.logs.length).fill(["₹#,##0.00"]);
        sheet.getRange(`L${BLOCK3_START_ROW}:N${endRow}`).numberFormat = Array(state.logs.length).fill(["@", "@", "@"]);
        applyBlackTableBorders(sheet.getRange(`A${BLOCK3_HEADER_ROW}:N${endRow}`));
    }
    else {
        // 2-row table layout with placeholder data and black borders
        sheet.getRange(`A${BLOCK3_START_ROW}:N${BLOCK3_START_ROW}`).values = [[
                "—", "—", "—", "—", 0, 0, 0, 0, 0, 0, 0, "0 days", "No trades recorded yet", "No passbook transactions logged yet"
            ]];
        sheet.getRange(`A${BLOCK3_START_ROW}:B${BLOCK3_START_ROW}`).numberFormat = [["@", "@"]];
        sheet.getRange(`C${BLOCK3_START_ROW}:D${BLOCK3_START_ROW}`).numberFormat = [["@", "@"]];
        sheet.getRange(`E${BLOCK3_START_ROW}:E${BLOCK3_START_ROW}`).numberFormat = [["#,##0"]];
        sheet.getRange(`F${BLOCK3_START_ROW}:I${BLOCK3_START_ROW}`).numberFormat = [["₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00"]];
        sheet.getRange(`J${BLOCK3_START_ROW}:J${BLOCK3_START_ROW}`).numberFormat = [["#,##0"]];
        sheet.getRange(`K${BLOCK3_START_ROW}:K${BLOCK3_START_ROW}`).numberFormat = [["₹#,##0.00"]];
        sheet.getRange(`L${BLOCK3_START_ROW}:N${BLOCK3_START_ROW}`).numberFormat = [["@", "@", "@"]];
        applyBlackTableBorders(sheet.getRange(`A${BLOCK3_HEADER_ROW}:N${BLOCK3_START_ROW}`));
    }
    const b3EndRow = state.logs.length > 0 ? BLOCK3_START_ROW + state.logs.length - 1 : BLOCK3_START_ROW;
    // Dedicated Client Passbook Statement Section (Directly in Client Sheet below Block 3)
    const stmtTitleRow = b3EndRow + 4;
    const stmtHeaderRow = stmtTitleRow + 1;
    const stmtStartRow = stmtHeaderRow + 1;
    // Title Banner
    const titleR = sheet.getRange(`A${stmtTitleRow}:K${stmtTitleRow}`);
    titleR.values = [[
            `CLIENT ACCOUNT STATEMENT — ${state.sheetName}`, "", "", "", "", "", "", "", "", "", ""
        ]];
    styleRange(titleR, HEADER_FILL, HEADER_FONT, true);
    // Statement Header
    const stmtH = sheet.getRange(`A${stmtHeaderRow}:K${stmtHeaderRow}`);
    stmtH.values = [[
            "Voucher Date", "Voucher Time", "Voucher Type", "Financial Instrument", "Qty / Units",
            "Execution Price (₹)", "Charged Brokerage (₹)", "Debit (Outflow ₹)", "Credit (Inflow ₹)",
            "Closing Cash Balance (₹)", "Voucher Narration"
        ]];
    styleRange(stmtH, SUBHEADER_FILL, SUBHEADER_FONT, true);
    if (state.logs.length > 0) {
        const stmtEndRow = stmtStartRow + state.logs.length - 1;
        const sAtoFValues = [];
        const sGtoJFormulas = [];
        const sKValues = [];
        for (let i = 0; i < state.logs.length; i++) {
            const l = state.logs[i];
            const r = stmtStartRow + i;
            const tDate = l.date || (l.exactDateTime ? splitDateAndTime(l.exactDateTime).dateStr : "");
            const tTime = l.time || (l.exactDateTime ? splitDateAndTime(l.exactDateTime).timeStr : "");
            sAtoFValues.push([
                sanitizeCellText(tDate),
                sanitizeCellText(tTime),
                sanitizeCellText(l.action),
                sanitizeCellText(formatAssetWithType(l.asset)),
                l.qty === "" ? "" : Number(l.qty) || 0,
                l.price === "" ? "" : Number(l.price) || 0,
            ]);
            // G: Brokerage, H: Debit (Outflow), I: Credit (Inflow), J: Closing Cash Balance
            sGtoJFormulas.push([
                `=IF(OR(C${r}="BUY",C${r}="SELL"),ROUND(E${r}*F${r}*${chargesRate},2),0)`,
                `=IF(C${r}="BUY",ROUND(E${r}*F${r}+G${r},2),IF(C${r}="FUNDS_OUT",F${r},0))`,
                `=IF(C${r}="SELL",ROUND(E${r}*F${r}-G${r},2),IF(OR(C${r}="FUNDS_IN",C${r}="DIVIDEND"),F${r},0))`,
                r === stmtStartRow ? `=I${stmtStartRow}-H${stmtStartRow}` : `=J${r - 1}+I${r}-H${r}`,
            ]);
            sKValues.push([sanitizeCellText(l.detailedExplanation || l.holdingTimeline || "—")]);
        }
        sheet.getRange(`A${stmtStartRow}:F${stmtEndRow}`).values = sAtoFValues;
        sheet.getRange(`G${stmtStartRow}:J${stmtEndRow}`).formulas = sGtoJFormulas;
        sheet.getRange(`K${stmtStartRow}:K${stmtEndRow}`).values = sKValues;
        sheet.getRange(`A${stmtStartRow}:B${stmtEndRow}`).numberFormat = Array(state.logs.length).fill(["@", "@"]);
        sheet.getRange(`C${stmtStartRow}:D${stmtEndRow}`).numberFormat = Array(state.logs.length).fill(["@", "@"]);
        sheet.getRange(`E${stmtStartRow}:E${stmtEndRow}`).numberFormat = Array(state.logs.length).fill(["#,##0"]);
        sheet.getRange(`F${stmtStartRow}:J${stmtEndRow}`).numberFormat = Array(state.logs.length).fill(["₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00"]);
        sheet.getRange(`K${stmtStartRow}:K${stmtEndRow}`).numberFormat = Array(state.logs.length).fill(["@"]);
        applyBlackTableBorders(sheet.getRange(`A${stmtTitleRow}:K${stmtEndRow}`));
        try {
            sheet.getRange(`A${stmtEndRow + 1}:K${stmtEndRow + 30}`).clear(Excel.ClearApplyTo.all);
        }
        catch {
            // ignore
        }
    }
    else {
        // Placeholder row for client statement table
        sheet.getRange(`A${stmtStartRow}:K${stmtStartRow}`).values = [[
                "—", "—", "—", "—", 0, 0, 0, 0, 0, 0, "No vouchers recorded yet"
            ]];
        sheet.getRange(`A${stmtStartRow}:D${stmtStartRow}`).numberFormat = [["@", "@", "@", "@"]];
        sheet.getRange(`E${stmtStartRow}:E${stmtStartRow}`).numberFormat = [["#,##0"]];
        sheet.getRange(`F${stmtStartRow}:J${stmtStartRow}`).numberFormat = [["₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00"]];
        sheet.getRange(`K${stmtStartRow}:K${stmtStartRow}`).numberFormat = [["@"]];
        applyBlackTableBorders(sheet.getRange(`A${stmtTitleRow}:K${stmtStartRow}`));
        try {
            sheet.getRange(`A${stmtStartRow + 1}:K${stmtStartRow + 30}`).clear(Excel.ClearApplyTo.all);
        }
        catch {
            // ignore
        }
    }
    try {
        sheet.getRange("O1:Z100").clear(Excel.ClearApplyTo.all);
    }
    catch {
        // ignore
    }
    if (supportsAutofit)
        sheet.getRange("A:N").format.autofitColumns();
    if (supportsProtection && lockFormulas) {
        sheet.protection.protect({ allowInsertRows: false, allowDeleteRows: false, allowFormatCells: true });
    }
}
function writeMasterOverviewBatched(masterSheet, clients, supportsProtection, supportsAutofit, lockFormulas, includeChart) {
    if (supportsProtection)
        masterSheet.protection.unprotect();
    masterSheet.position = 0;
    const hRange = masterSheet.getRange("A1:H1");
    hRange.values = [[
            "Client Sheet", "Available Cash Balance (₹)", "Total Invested Cost (₹)",
            "Realized Profit / Loss (₹)", "Net Account Position (₹)", "Available Count",
            "Last Activity Date", "Last Activity Time",
        ]];
    styleRange(hRange, HEADER_FILL, HEADER_FONT, true);
    if (clients.length > 0) {
        const endRow = 1 + clients.length;
        const names = clients.map((c) => [sanitizeCellText(c.sheetName)]);
        const formulas = clients.map((c) => [
            `='${c.sheetName}'!B2`,
            `='${c.sheetName}'!C2`,
            `='${c.sheetName}'!D2`,
            `='${c.sheetName}'!E2`,
            `=COUNTIF('${c.sheetName}'!D5:D25, ">0")`,
        ]);
        const datesAndTimes = clients.map((c) => {
            const dt = splitDateAndTime(c.lastActivity);
            return [sanitizeCellText(dt.dateStr), sanitizeCellText(dt.timeStr)];
        });
        masterSheet.getRange(`A2:A${endRow}`).values = names;
        masterSheet.getRange(`B2:F${endRow}`).formulas = formulas;
        masterSheet.getRange(`G2:H${endRow}`).values = datesAndTimes;
        masterSheet.getRange(`B2:E${endRow}`).numberFormat = Array(clients.length).fill([
            "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00",
        ]);
        masterSheet.getRange(`F2:F${endRow}`).numberFormat = Array(clients.length).fill(["#,##0"]);
        masterSheet.getRange(`G2:H${endRow}`).numberFormat = Array(clients.length).fill(["@", "@"]);
        applyBlackTableBorders(masterSheet.getRange(`A1:H${endRow}`));
        try {
            masterSheet.getRange(`A${endRow + 1}:H100`).clear(Excel.ClearApplyTo.all);
        }
        catch {
            // ignore
        }
        try {
            const chartRange = masterSheet.getRange(`A1:B${endRow}`);
            masterSheet.charts.load("items/name");
            let chart;
            if (masterSheet.charts.items && masterSheet.charts.items.length > 0) {
                chart = masterSheet.charts.items[0];
                chart.setData(chartRange, Excel.ChartSeriesBy.columns);
            }
            else {
                chart = masterSheet.charts.add(Excel.ChartType.columnClustered, chartRange, Excel.ChartSeriesBy.columns);
            }
            chart.title.text = "Client Available Cash Balances (₹)";
            chart.legend.visible = false;
            chart.setPosition(`A${endRow + 3}`, `J${endRow + 23}`);
            try {
                chart.title.format.font.color = "#000000";
                chart.title.format.font.bold = true;
                chart.title.format.font.size = 14;
                chart.axes.categoryAxis.tickLabelPosition = Excel.ChartAxisTickLabelPosition.low;
                chart.axes.categoryAxis.format.font.color = "#000000";
                chart.axes.categoryAxis.format.font.bold = true;
                chart.axes.categoryAxis.format.font.size = 13;
                chart.axes.categoryAxis.format.font.name = "Segoe UI";
                chart.axes.valueAxis.format.font.color = "#000000";
                chart.axes.valueAxis.format.font.bold = true;
                chart.axes.valueAxis.format.font.size = 11;
                try {
                    chart.dataLabels.showValue = true;
                    chart.dataLabels.position = Excel.ChartDataLabelPosition.outsideEnd;
                    chart.dataLabels.format.font.size = 12;
                    chart.dataLabels.format.font.bold = true;
                    chart.dataLabels.format.font.color = "#000000";
                }
                catch {
                    // ignore
                }
                try {
                    const series = chart.series.getItemAt(0);
                    series.format.fill.setSolidColor("#10B981");
                }
                catch {
                    // ignore
                }
            }
            catch {
                // fallback
            }
        }
        catch {
            // optional chart
        }
    }
    else {
        // When no client sheets exist: Render complete 2-row table with header & formatted placeholder data
        masterSheet.getRange("A2:H2").values = [["— (Awaiting Clients)", 0, 0, 0, 0, 0, "—", "—"]];
        masterSheet.getRange("B2:E2").numberFormat = [["₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00"]];
        masterSheet.getRange("F2:F2").numberFormat = [["#,##0"]];
        masterSheet.getRange("G2:H2").numberFormat = [["@", "@"]];
        applyBlackTableBorders(masterSheet.getRange("A1:H2"));
        try {
            masterSheet.getRange("A3:H100").clear(Excel.ClearApplyTo.all);
        }
        catch {
            // ignore
        }
    }
    if (supportsAutofit)
        masterSheet.getRange("A:H").format.autofitColumns();
    if (supportsProtection && lockFormulas) {
        masterSheet.protection.protect({ allowInsertRows: false, allowDeleteRows: false, allowFormatCells: true });
    }
}
// ============================================================================
// Lot-Aware Trade Execution Engine
// ============================================================================
function applyTradeToState(cState, action, asset, qty, price, tradeDate, tradeTime, chargesCfg, fromBuyPrice) {
    const turnover = Math.round(qty * price * 100) / 100;
    const charges = computeTotalCharges(turnover, chargesCfg);
    const chargeNote = charges > 0 ? ` | Charges: ${formatINR(charges)}` : "";
    const dateStr = tradeDate || "";
    const timeStr = tradeTime || "";
    const fullTs = dateStr || timeStr ? `${dateStr} ${timeStr}`.trim() : "";
    if (action === "BUY") {
        const totalOut = Math.round((turnover + charges) * 100) / 100;
        let pos = cState.holdings.find((h) => h.asset === asset);
        if (!pos) {
            pos = {
                asset,
                firstBuyDate: dateStr,
                firstBuyTime: timeStr,
                lastTradeDate: dateStr,
                lastTradeTime: timeStr,
                totalBought: 0,
                soldQty: 0,
                leftoverShares: 0,
                avgBuyPrice: 0,
                investedCostBasis: 0,
                lots: [],
            };
            cState.holdings.push(pos);
        }
        else {
            if (!pos.firstBuyDate && dateStr)
                pos.firstBuyDate = dateStr;
            if (!pos.firstBuyTime && timeStr)
                pos.firstBuyTime = timeStr;
            if (dateStr)
                pos.lastTradeDate = dateStr;
            if (timeStr)
                pos.lastTradeTime = timeStr;
        }
        // Add new purchase lot
        pos.lots.push({ qty, buyPrice: price, buyDate: dateStr, buyTime: timeStr });
        pos.totalBought += qty;
        if (dateStr)
            pos.lastTradeDate = dateStr;
        if (timeStr)
            pos.lastTradeTime = timeStr;
        // Recalculate average buy price & leftover
        const totalQty = pos.lots.reduce((acc, l) => acc + l.qty, 0);
        const totalCost = pos.lots.reduce((acc, l) => acc + l.qty * l.buyPrice, 0);
        pos.leftoverShares = totalQty;
        pos.avgBuyPrice = totalQty > 0 ? Math.round((totalCost / totalQty) * 100) / 100 : price;
        pos.investedCostBasis = Math.round(totalCost * 100) / 100;
        cState.availableCash = Math.round((cState.availableCash - totalOut) * 100) / 100;
        if (fullTs)
            cState.lastActivity = fullTs;
        cState.logs.push({
            date: dateStr,
            time: timeStr,
            exactDateTime: fullTs,
            action: "BUY",
            asset,
            qty,
            price,
            grossValue: turnover,
            brokerage: charges,
            cashInOut: -totalOut,
            leftoverShares: pos.leftoverShares,
            runningCashBalance: cState.availableCash,
            holdingDays: dateStr ? 0 : "",
            holdingTimeline: dateStr ? `New Lot Added (${dateStr})` : "New Lot Added",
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
    // Deduct from lots and compute exact cost basis, realized profit, and holding days
    let remainingToSell = qty;
    let totalCostBasis = 0;
    const lotsUsed = [];
    let maxHoldingDays = 0;
    let hasValidHoldingDays = false;
    while (remainingToSell > 0 && pos.lots.length > 0) {
        const lot = pos.lots[0];
        const take = Math.min(remainingToSell, lot.qty);
        totalCostBasis += take * lot.buyPrice;
        if (dateStr && lot.buyDate) {
            const daysHeld = computeDaysBetween(lot.buyDate, dateStr);
            if (daysHeld > maxHoldingDays)
                maxHoldingDays = daysHeld;
            hasValidHoldingDays = true;
            lotsUsed.push(`${take} sh @ ${formatINR(lot.buyPrice)} (${daysHeld}d held)`);
        }
        else {
            lotsUsed.push(`${take} sh @ ${formatINR(lot.buyPrice)}`);
        }
        lot.qty -= take;
        remainingToSell -= take;
        if (lot.qty <= 0)
            pos.lots.shift();
    }
    // If lots were empty but leftoverShares > 0 (fallback)
    if (remainingToSell > 0) {
        totalCostBasis += remainingToSell * pos.avgBuyPrice;
        if (dateStr && pos.firstBuyDate) {
            const daysHeld = computeDaysBetween(pos.firstBuyDate, dateStr);
            if (daysHeld > maxHoldingDays)
                maxHoldingDays = daysHeld;
            hasValidHoldingDays = true;
            lotsUsed.push(`${remainingToSell} sh @ Avg ${formatINR(pos.avgBuyPrice)} (${daysHeld}d held)`);
        }
        else {
            lotsUsed.push(`${remainingToSell} sh @ Avg ${formatINR(pos.avgBuyPrice)}`);
        }
    }
    const netIn = Math.round((turnover - charges) * 100) / 100;
    const realizedTradePnl = Math.round((netIn - totalCostBasis) * 100) / 100;
    pos.soldQty += qty;
    if (dateStr)
        pos.lastTradeDate = dateStr;
    if (timeStr)
        pos.lastTradeTime = timeStr;
    // Recalculate remaining shares and avg buy price
    const remainingQty = pos.lots.reduce((acc, l) => acc + l.qty, 0);
    const remainingCost = pos.lots.reduce((acc, l) => acc + l.qty * l.buyPrice, 0);
    pos.leftoverShares = remainingQty;
    pos.avgBuyPrice = remainingQty > 0 ? Math.round((remainingCost / remainingQty) * 100) / 100 : pos.avgBuyPrice;
    pos.investedCostBasis = Math.round(remainingCost * 100) / 100;
    // Cash credit
    cState.availableCash = Math.round((cState.availableCash + netIn) * 100) / 100;
    cState.realizedPnl = Math.round((cState.realizedPnl + realizedTradePnl) * 100) / 100;
    if (fullTs)
        cState.lastActivity = fullTs;
    const pnlLabel = realizedTradePnl >= 0 ? `PROFIT: +${formatINR(realizedTradePnl)}` : `LOSS: ${formatINR(realizedTradePnl)}`;
    const lotDesc = lotsUsed.join(" + ");
    cState.logs.push({
        date: dateStr,
        time: timeStr,
        exactDateTime: fullTs,
        action: "SELL",
        asset,
        qty,
        price,
        grossValue: turnover,
        brokerage: charges,
        cashInOut: netIn,
        leftoverShares: pos.leftoverShares,
        runningCashBalance: cState.availableCash,
        holdingDays: hasValidHoldingDays ? maxHoldingDays : (dateStr ? 0 : ""),
        holdingTimeline: `Sold from: ${lotDesc}`,
        detailedExplanation: `Sold ${qty} ${asset} @ ${formatINR(price)} (Cash In: +${formatINR(netIn)}${chargeNote} | Lots: ${lotDesc} -> ${pnlLabel}). ${hasValidHoldingDays ? `Held: ${maxHoldingDays} days. ` : ""}Remaining: ${pos.leftoverShares} shares.`,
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
        // Ensure only Master_Overview and client sheets exist; delete any auxiliary sheets
        const unwantedSheets = sheets.items.filter((s) => s.name === "Tax_Summary" ||
            s.name === "Order_Book" ||
            s.name.startsWith("Statement_"));
        for (const u of unwantedSheets) {
            try {
                u.delete();
            }
            catch {
                // ignore
            }
        }
        // Check for default Sheet1 to reuse instead of creating a new sheet and leaving Sheet1 as unused junk
        let defaultSheet1 = sheets.items.find((s) => s.name.toLowerCase() === "sheet1");
        let masterSheet = sheets.items.find((s) => s.name === MASTER_SHEET_NAME);
        const createdMaster = !masterSheet;
        if (!masterSheet) {
            if (defaultSheet1) {
                defaultSheet1.name = MASTER_SHEET_NAME;
                masterSheet = defaultSheet1;
                defaultSheet1 = undefined; // Repurposed!
            }
            else {
                masterSheet = sheets.add(MASTER_SHEET_NAME);
            }
        }
        const existingNames = sheets.items.map((s) => s.name);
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
                    let ws;
                    if (defaultSheet1) {
                        defaultSheet1.name = clean;
                        ws = defaultSheet1;
                        defaultSheet1 = undefined; // Repurposed!
                    }
                    else {
                        ws = sheets.add(clean);
                    }
                    newlyCreatedSheets.set(clean, ws);
                    existingNames.push(clean);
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
        let statementClientTarget = null;
        for (const cmd of commands) {
            const { dateStr, timeStr } = resolveCommandDateTime(cmd);
            const ts = dateStr || timeStr ? `${dateStr} ${timeStr}`.trim() : "";
            if (cmd.operation === "CREATE_CLIENTS") {
                const names = (cmd.clients || (cmd.client ? [cmd.client] : [])).map(sanitizeSheetName).filter(Boolean);
                for (const name of names) {
                    if (!clientMap.has(name) && !existingNames.includes(name)) {
                        let ws;
                        if (defaultSheet1) {
                            defaultSheet1.name = name;
                            ws = defaultSheet1;
                            defaultSheet1 = undefined; // Repurposed!
                        }
                        else {
                            ws = sheets.add(name);
                        }
                        newlyCreatedSheets.set(name, ws);
                        existingNames.push(name);
                        clientMap.set(name, buildEmptyClientState(name));
                        summaryLines.push(`Created client passbook: ${name}`);
                    }
                }
            }
            else if (cmd.operation === "SET_BALANCE") {
                const c = getClient(cmd.client || "", true);
                const targetAmt = Math.abs(cmd.amount || 0);
                const explanation = cmd.explanation ||
                    (c.logs.length === 0 ? "Initial / Opening cash balance" : `Cash balance set to ${formatINR(targetAmt)}`);
                if (c.logs.length === 0) {
                    c.availableCash = targetAmt;
                    if (ts)
                        c.lastActivity = ts;
                    c.logs.push({
                        date: dateStr,
                        time: timeStr,
                        exactDateTime: ts,
                        action: "FUNDS_IN",
                        asset: "CASH",
                        qty: "",
                        price: targetAmt,
                        grossValue: targetAmt,
                        brokerage: 0,
                        cashInOut: targetAmt,
                        leftoverShares: "",
                        runningCashBalance: c.availableCash,
                        holdingDays: "",
                        holdingTimeline: "Cash Ledger",
                        detailedExplanation: `${explanation}. Running Cash Balance: ${formatINR(c.availableCash)}.`,
                    });
                }
                else {
                    const diff = Math.round((targetAmt - c.availableCash) * 100) / 100;
                    if (diff !== 0) {
                        c.availableCash = targetAmt;
                        if (ts)
                            c.lastActivity = ts;
                        c.logs.push({
                            date: dateStr,
                            time: timeStr,
                            exactDateTime: ts,
                            action: diff > 0 ? "FUNDS_IN" : "FUNDS_OUT",
                            asset: "CASH",
                            qty: "",
                            price: Math.abs(diff),
                            grossValue: Math.abs(diff),
                            brokerage: 0,
                            cashInOut: diff,
                            leftoverShares: "",
                            runningCashBalance: c.availableCash,
                            holdingDays: "",
                            holdingTimeline: "Cash Ledger",
                            detailedExplanation: `${explanation} (Adjustment: ${diff > 0 ? "+" : ""}${formatINR(diff)}). Running Cash Balance: ${formatINR(c.availableCash)}.`,
                        });
                    }
                }
                recalculateClientSummary(c);
                if (c.availableCash < 0)
                    alerts.push(`[MARGIN ALERT] ${c.sheetName} cash negative: ${formatINR(c.availableCash)}`);
                summaryLines.push(`${c.sheetName}: Balance set to ${formatINR(c.availableCash)} (${explanation})`);
            }
            else if (cmd.operation === "FUNDS_IN" || cmd.operation === "FUNDS_OUT") {
                const c = getClient(cmd.client || "", cmd.operation === "FUNDS_IN");
                if (!c)
                    return { ok: false, message: `Client "${cmd.client}" not found.` };
                const amt = Math.abs(cmd.amount || 0);
                const signed = cmd.operation === "FUNDS_IN" ? amt : -amt;
                c.availableCash = Math.round((c.availableCash + signed) * 100) / 100;
                if (ts)
                    c.lastActivity = ts;
                const explanation = cmd.explanation ||
                    (cmd.operation === "FUNDS_IN"
                        ? (c.logs.length === 0 ? "Initial / Opening cash balance" : `Cash deposit (+${formatINR(amt)})`)
                        : `Cash withdrawal (-${formatINR(amt)})`);
                c.logs.push({
                    date: dateStr,
                    time: timeStr,
                    exactDateTime: ts,
                    action: cmd.operation,
                    asset: "CASH",
                    qty: "",
                    price: amt,
                    grossValue: amt,
                    brokerage: 0,
                    cashInOut: signed,
                    leftoverShares: "",
                    runningCashBalance: c.availableCash,
                    holdingDays: "",
                    holdingTimeline: "Cash Ledger",
                    detailedExplanation: `${explanation}. Running Cash Balance: ${formatINR(c.availableCash)}.`,
                });
                recalculateClientSummary(c);
                if (c.availableCash < 0)
                    alerts.push(`[MARGIN ALERT] ${c.sheetName} cash negative: ${formatINR(c.availableCash)}`);
                summaryLines.push(`${c.sheetName}: ${cmd.operation} ${formatINR(amt)} (${explanation})`);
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
                    const res = applyTradeToState(c, cmd.operation, asset, Math.abs(alloc.qty), price, dateStr, timeStr, chargesCfg, fromBuyPrice);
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
                            firstBuyDate: dateStr,
                            firstBuyTime: timeStr,
                            lastTradeDate: dateStr,
                            lastTradeTime: timeStr,
                            totalBought: qty,
                            soldQty: 0,
                            leftoverShares: qty,
                            avgBuyPrice: buyPrice,
                            investedCostBasis: Math.round(qty * buyPrice * 100) / 100,
                            lots: [{ qty, buyPrice, buyDate: dateStr, buyTime: timeStr }],
                        };
                        c.holdings.push(pos);
                    }
                    else {
                        pos.lots.push({ qty, buyPrice, buyDate: dateStr, buyTime: timeStr });
                        pos.totalBought += qty;
                        if (dateStr)
                            pos.lastTradeDate = dateStr;
                        if (timeStr)
                            pos.lastTradeTime = timeStr;
                        const tQty = pos.lots.reduce((acc, l) => acc + l.qty, 0);
                        const tCost = pos.lots.reduce((acc, l) => acc + l.qty * l.buyPrice, 0);
                        pos.leftoverShares = tQty;
                        pos.avgBuyPrice = Math.round((tCost / tQty) * 100) / 100;
                        pos.investedCostBasis = Math.round(tCost * 100) / 100;
                    }
                    c.logs.push({
                        date: dateStr,
                        time: timeStr,
                        exactDateTime: ts,
                        action: "HOLDING_SCAN",
                        asset,
                        qty,
                        price: buyPrice,
                        grossValue: Math.round(qty * buyPrice * 100) / 100,
                        brokerage: 0,
                        cashInOut: -Math.round(qty * buyPrice * 100) / 100,
                        leftoverShares: pos.leftoverShares,
                        runningCashBalance: c.availableCash,
                        holdingDays: dateStr ? 0 : "",
                        holdingTimeline: dateStr ? `Scanned Lot (${dateStr})` : "Scanned Lot",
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
                statementClientTarget = c.sheetName;
                summaryLines.push(`Passbook Statement: ${c.sheetName}\n• Available Cash: ${formatINR(c.availableCash)}\n• Total Invested: ${formatINR(c.totalInvested)}\n• Realized P&L: ${formatINR(c.realizedPnl)}\n• Net Position: ${formatINR(c.overallNetPnl)}\n• Available Count: ${c.holdings.filter((h) => h.leftoverShares > 0).length}\n(Account statement voucher table is available below Block 3 in ${c.sheetName} sheet)`);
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
                    if (ts)
                        c.lastActivity = ts;
                    c.logs.push({
                        date: dateStr,
                        time: timeStr,
                        exactDateTime: ts,
                        action: "DIVIDEND",
                        asset,
                        qty: pos.leftoverShares,
                        price: perShare || payout,
                        grossValue: payout,
                        brokerage: 0,
                        cashInOut: payout,
                        leftoverShares: pos.leftoverShares,
                        runningCashBalance: c.availableCash,
                        holdingDays: "",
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
                    if (dateStr)
                        pos.lastTradeDate = dateStr;
                    if (timeStr)
                        pos.lastTradeTime = timeStr;
                    if (ts)
                        c.lastActivity = ts;
                    c.logs.push({
                        date: dateStr,
                        time: timeStr,
                        exactDateTime: ts,
                        action: cmd.operation,
                        asset,
                        qty: newQ - oldQ,
                        price: pos.avgBuyPrice,
                        cashInOut: 0,
                        leftoverShares: newQ,
                        runningCashBalance: c.availableCash,
                        holdingDays: "",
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
                    const targetWs = clientSheets.find((s) => s.name === c.sheetName);
                    if (targetWs) {
                        targetWs.activate();
                        await context.sync();
                    }
                    return {
                        ok: true,
                        message: `${c.sheetName} — Available Cash Balance: ${formatINR(c.availableCash)} | Total Invested: ${formatINR(c.totalInvested)} | Net Position: ${formatINR(c.overallNetPnl)}\n` +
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
                    writeClientSheetBatched(ws, c, supportsProtection, supportsAutofit, lockFormulas, chargesCfg);
            }
        }
        const allClients = Array.from(clientMap.values());
        if (createdMaster || anyClientDirty) {
            writeMasterOverviewBatched(masterSheet, allClients, supportsProtection, supportsAutofit, lockFormulas, createdMaster);
        }
        if (defaultSheet1) {
            try {
                defaultSheet1.delete();
            }
            catch {
                // ignore
            }
        }
        if (statementClientTarget) {
            const targetWs = sheetLookup.get(statementClientTarget);
            if (targetWs)
                targetWs.activate();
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
        const chargesCfg = getChargesConfig();
        const sheets = context.workbook.worksheets;
        sheets.load("items/name");
        await context.sync();
        // Ensure only Master_Overview and client sheets exist; delete any auxiliary sheets
        const unwantedSheets = sheets.items.filter((s) => s.name === "Tax_Summary" ||
            s.name === "Order_Book" ||
            s.name.startsWith("Statement_") ||
            (s.name === "Sheet1" && sheets.items.length > 1));
        for (const u of unwantedSheets) {
            try {
                u.delete();
            }
            catch {
                // ignore
            }
        }
        const masterSheet = sheets.items.find((s) => s.name === MASTER_SHEET_NAME);
        for (const [name, st] of prevMap.entries()) {
            const ws = sheets.items.find((s) => s.name === name);
            if (ws)
                writeClientSheetBatched(ws, st, supportsProtection, supportsAutofit, lockFormulas, chargesCfg);
        }
        const allClients = Array.from(prevMap.values());
        if (masterSheet)
            writeMasterOverviewBatched(masterSheet, allClients, supportsProtection, supportsAutofit, lockFormulas, false);
        await context.sync();
        return { ok: true, message: "Reverted last action across all client passbooks." };
    });
}
async function autoInitializeWorkbookOnLoad() {
    if (isSyncingFromCode)
        return;
    await Excel.run(async (context) => {
        const supportsAutofit = Office.context.requirements.isSetSupported("ExcelApi", "1.2");
        const supportsProtection = Office.context.requirements.isSetSupported("ExcelApi", "1.2");
        const lockFormulas = isLockFormulasEnabled();
        const chargesCfg = getChargesConfig();
        const sheets = context.workbook.worksheets;
        sheets.load("items/name");
        await context.sync();
        // Check for default Sheet1 and Master_Overview
        const defaultSheet1 = sheets.items.find((s) => s.name.toLowerCase() === "sheet1");
        let masterSheet = sheets.items.find((s) => s.name === MASTER_SHEET_NAME);
        if (!masterSheet) {
            if (defaultSheet1) {
                // Immediately convert default Sheet1 to Master_Overview
                defaultSheet1.name = MASTER_SHEET_NAME;
                masterSheet = defaultSheet1;
            }
            else {
                masterSheet = sheets.add(MASTER_SHEET_NAME);
            }
        }
        const clientSheets = sheets.items.filter((s) => isClientSheetName(s.name));
        const allClients = [];
        if (clientSheets.length > 0) {
            const usedRanges = clientSheets.map((s) => s.getUsedRangeOrNullObject());
            usedRanges.forEach((ur) => ur.load("values"));
            await context.sync();
            for (let i = 0; i < clientSheets.length; i++) {
                const s = clientSheets[i];
                const ur = usedRanges[i];
                const vals = ur.isNullObject ? [] : ur.values;
                const st = parseClientSheetValues(s.name, vals);
                recalculateClientSummary(st);
                allClients.push(st);
                writeClientSheetBatched(s, st, supportsProtection, supportsAutofit, lockFormulas, chargesCfg);
            }
        }
        // Always format Master_Overview with complete table format, black borders, and chart
        writeMasterOverviewBatched(masterSheet, allClients, supportsProtection, supportsAutofit, lockFormulas, true);
        // Clean up any remaining unwanted sheets or stray Sheet1 if more than 1 sheet exists
        const unwantedSheets = sheets.items.filter((s) => s.name === "Tax_Summary" ||
            s.name === "Order_Book" ||
            s.name.startsWith("Statement_") ||
            (s.name.toLowerCase() === "sheet1" && s.name !== masterSheet?.name && sheets.items.length > 1));
        for (const u of unwantedSheets) {
            try {
                u.delete();
            }
            catch {
                // ignore
            }
        }
        // Activate Master_Overview so user immediately sees the dashboard
        try {
            masterSheet.activate();
        }
        catch {
            // ignore
        }
        isSyncingFromCode = true;
        try {
            await context.sync();
        }
        finally {
            setTimeout(() => {
                isSyncingFromCode = false;
            }, 300);
        }
    });
}
async function syncFromManualExcelEdits() {
    if (isSyncingFromCode)
        return;
    await Excel.run(async (context) => {
        const supportsAutofit = Office.context.requirements.isSetSupported("ExcelApi", "1.2");
        const supportsProtection = Office.context.requirements.isSetSupported("ExcelApi", "1.2");
        const lockFormulas = isLockFormulasEnabled();
        const chargesCfg = getChargesConfig();
        const sheets = context.workbook.worksheets;
        sheets.load("items/name");
        await context.sync();
        // Ensure only Master_Overview and client sheets exist; delete any auxiliary sheets
        const unwantedSheets = sheets.items.filter((s) => s.name === "Tax_Summary" ||
            s.name === "Order_Book" ||
            s.name.startsWith("Statement_") ||
            (s.name.toLowerCase() === "sheet1" && sheets.items.length > 1));
        for (const u of unwantedSheets) {
            try {
                u.delete();
            }
            catch {
                // ignore
            }
        }
        let masterSheet = sheets.items.find((s) => s.name === MASTER_SHEET_NAME);
        const defaultSheet1 = sheets.items.find((s) => s.name.toLowerCase() === "sheet1");
        if (!masterSheet && defaultSheet1) {
            defaultSheet1.name = MASTER_SHEET_NAME;
            masterSheet = defaultSheet1;
        }
        const clientSheets = sheets.items.filter((s) => isClientSheetName(s.name));
        const allClients = [];
        if (clientSheets.length > 0) {
            const usedRanges = clientSheets.map((s) => s.getUsedRangeOrNullObject());
            usedRanges.forEach((ur) => ur.load("values"));
            await context.sync();
            for (let i = 0; i < clientSheets.length; i++) {
                const s = clientSheets[i];
                const ur = usedRanges[i];
                const vals = ur.isNullObject ? [] : ur.values;
                const st = parseClientSheetValues(s.name, vals);
                recalculateClientSummary(st);
                allClients.push(st);
                writeClientSheetBatched(s, st, supportsProtection, supportsAutofit, lockFormulas, chargesCfg);
            }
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
        // Ensure only Master_Overview and client sheets exist; delete any auxiliary sheets
        const unwantedSheets = sheets.items.filter((s) => s.name === "Tax_Summary" ||
            s.name === "Order_Book" ||
            s.name.startsWith("Statement_") ||
            (s.name === "Sheet1" && sheets.items.length > 1));
        for (const u of unwantedSheets) {
            try {
                u.delete();
            }
            catch {
                // ignore
            }
        }
        return sheets.items.map((s) => s.name).filter(isClientSheetName);
    });
}
async function generateWhatsAppStatement(clientName) {
    return Excel.run(async (context) => {
        const sheets = context.workbook.worksheets;
        sheets.load("items/name");
        await context.sync();
        // Ensure only Master_Overview and client sheets exist; delete any auxiliary sheets
        const unwantedSheets = sheets.items.filter((s) => s.name === "Tax_Summary" ||
            s.name === "Order_Book" ||
            s.name.startsWith("Statement_") ||
            (s.name === "Sheet1" && sheets.items.length > 1));
        for (const u of unwantedSheets) {
            try {
                u.delete();
            }
            catch {
                // ignore
            }
        }
        const targetName = clientName || sheets.items.map((s) => s.name).find(isClientSheetName) || "";
        const ws = sheets.items.find((s) => s.name === targetName);
        if (!ws)
            return { ok: false, text: "No client passbook found to generate statement." };
        ws.activate();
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
        void autoInitializeWorkbookOnLoad().then(() => {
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
            const cmds = await parseCommandWithGemini(raw, key, currentImg, currentMime);
            const res = await executeCommandBatch(cmds);
            refreshStatusBadges();
            void refreshClientDropdown();
            const opTitle = cmds.length > 1 ? `Multi-Action (${cmds.length})` : (cmds[0]?.operation || "Action");
            appendMessage(res.ok ? "success" : "error", res.message, res.ok ? opTitle : "Action Blocked");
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
