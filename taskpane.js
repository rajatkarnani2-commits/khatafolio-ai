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
const STORAGE_KEY_LANG = "KHATAFOLIO_LANG_MODE";
const STORAGE_KEY_HISTORY = "KHATAFOLIO_CHAT_HISTORY";
const STORAGE_KEY_PROFILE = "KHATAFOLIO_USER_PROFILE";
const WORKBOOK_SETTING_HISTORY = "KHATAFOLIO_CHAT_HISTORY_V1";
const WORKBOOK_SETTING_PROFILE = "KHATAFOLIO_USER_PROFILE_V1";
const MAX_HISTORY_ITEMS = 250;
const LANG_MODES = ["auto", "hinglish", "hi", "en"];
const LANG_LABELS = { auto: "Auto", hinglish: "Hinglish", hi: "हिन्दी", en: "EN" };
const GEMINI_MODELS = [
    "gemini-3.5-flash-lite",
    "gemini-2.5-flash",
    "gemini-2.5-flash-lite",
];
const RETRYABLE_GEMINI_STATUSES = new Set([404, 429, 500, 502, 503, 504]);
const GEMINI_ENDPOINT = `https://generativelanguage.googleapis.com/v1beta/models/${GEMINI_MODELS[0]}:generateContent`;
const MASTER_SHEET_NAME = "Master_Overview";
const SYSTEM_SHEETS = new Set([MASTER_SHEET_NAME]);
const BLOCK2_START_ROW = 5;
const BLOCK2_MAX_ROWS = 21;
const BLOCK3_HEADER_ROW = 27;
const BLOCK3_START_ROW = 28;
const GREEN_FILL = "#ECFDF5";
const GREEN_FONT = "#107C41";
const RED_FILL = "#FEF2F2";
const RED_FONT = "#B91C1C";
const HEADER_FILL = "#107C41";
const HEADER_FONT = "#FFFFFF";
const SUBHEADER_FILL = "#E8F5EE";
const SUBHEADER_FONT = "#14532D";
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
function getLangMode() {
    const val = localStorage.getItem(STORAGE_KEY_LANG) || "auto";
    return LANG_MODES.includes(val) ? val : "auto";
}
function setLangMode(mode) {
    const next = LANG_MODES.includes(mode) ? mode : "auto";
    localStorage.setItem(STORAGE_KEY_LANG, next);
    return next;
}
function cycleLangMode() {
    const current = getLangMode();
    const idx = LANG_MODES.indexOf(current);
    return setLangMode(LANG_MODES[(idx + 1) % LANG_MODES.length]);
}
function containsDevanagari(text) {
    return /[\u0900-\u097F]/.test(String(text || ""));
}
function speakFeedback(text) {
    if (!isTtsEnabled() || !("speechSynthesis" in window))
        return;
    try {
        window.speechSynthesis.cancel();
        const isHindiScript = containsDevanagari(text);
        const mode = getLangMode();
        const targetLang = isHindiScript || mode === "hi" ? "hi-IN" : "en-IN";
        const cleaned = String(text || "")
            .replace(/\*\*/g, "")
            .replace(/`/g, "")
            .replace(/₹/g, targetLang === "hi-IN" ? "रुपये " : "rupees ")
            .slice(0, 260);
        const utter = new SpeechSynthesisUtterance(cleaned);
        utter.lang = targetLang;
        const voices = window.speechSynthesis.getVoices?.() || [];
        const matchedVoice = voices.find((v) => v.lang?.toLowerCase() === targetLang.toLowerCase()) ||
            voices.find((v) => v.lang?.toLowerCase().startsWith(targetLang.slice(0, 2).toLowerCase()));
        if (matchedVoice)
            utter.voice = matchedVoice;
        utter.rate = 1.03;
        window.speechSynthesis.speak(utter);
    }
    catch {
        // ignore
    }
}
// ============================================================================
// Adaptive User Workflow Profile & Synced Chat History
// ============================================================================
function isSafeRecordKey(key) {
    return Boolean(key) && key !== "__proto__" && key !== "constructor" && key !== "prototype";
}
function redactSensitiveText(text) {
    return String(text || "").replace(/([?&]key=)[^&\s]+/gi, "$1[REDACTED]");
}
function buildEmptyUserProfile() {
    return {
        preferredLanguage: "auto",
        clientAliases: {},
        assetAliases: {},
        workflowNotes: [],
        frequentClients: {},
        totalInteractions: 0,
        lastUpdated: "",
    };
}
function sanitizeAliasMap(rawObj, lowercaseKeys = false) {
    const out = {};
    if (!rawObj || typeof rawObj !== "object")
        return out;
    for (const [k, v] of Object.entries(rawObj)) {
        const key = lowercaseKeys ? String(k).trim().toLowerCase() : String(k).trim();
        const val = String(v ?? "").trim().slice(0, 80);
        if (isSafeRecordKey(key) && val)
            out[key] = val;
    }
    return out;
}
function getUserProfile() {
    try {
        const raw = localStorage.getItem(STORAGE_KEY_PROFILE);
        if (raw) {
            const p = JSON.parse(raw);
            return {
                preferredLanguage: typeof p.preferredLanguage === "string" ? p.preferredLanguage : "auto",
                clientAliases: sanitizeAliasMap(p.clientAliases, true),
                assetAliases: sanitizeAliasMap(p.assetAliases, true),
                workflowNotes: Array.isArray(p.workflowNotes) ? p.workflowNotes.filter((x) => typeof x === "string").slice(-15) : [],
                frequentClients: p.frequentClients && typeof p.frequentClients === "object"
                    ? Object.fromEntries(Object.entries(p.frequentClients).filter(([k, v]) => isSafeRecordKey(k) && typeof v === "number"))
                    : {},
                totalInteractions: Number(p.totalInteractions) || 0,
                lastUpdated: typeof p.lastUpdated === "string" ? p.lastUpdated : "",
            };
        }
    }
    catch {
        // ignore
    }
    return buildEmptyUserProfile();
}
function saveUserProfile(profile) {
    profile.lastUpdated = new Date().toISOString();
    localStorage.setItem(STORAGE_KEY_PROFILE, JSON.stringify(profile));
}
function mergeUserProfileUpdates(updates) {
    if (!updates || typeof updates !== "object")
        return getUserProfile();
    const profile = getUserProfile();
    if (typeof updates.preferredLanguage === "string" && ["auto", "en", "hi", "hinglish"].includes(updates.preferredLanguage)) {
        profile.preferredLanguage = updates.preferredLanguage;
    }
    if (updates.clientAliases && typeof updates.clientAliases === "object") {
        for (const [k, v] of Object.entries(updates.clientAliases)) {
            const key = String(k).trim().toLowerCase();
            const val = String(v ?? "").trim().slice(0, 60);
            if (isSafeRecordKey(key) && val)
                profile.clientAliases[key] = val;
        }
        const entries = Object.entries(profile.clientAliases).slice(-25);
        profile.clientAliases = Object.fromEntries(entries);
    }
    if (updates.assetAliases && typeof updates.assetAliases === "object") {
        for (const [k, v] of Object.entries(updates.assetAliases)) {
            const key = String(k).trim().toLowerCase();
            const val = String(v ?? "").trim().slice(0, 80);
            if (isSafeRecordKey(key) && val)
                profile.assetAliases[key] = val;
        }
        const entries = Object.entries(profile.assetAliases).slice(-25);
        profile.assetAliases = Object.fromEntries(entries);
    }
    if (Array.isArray(updates.workflowNotes)) {
        const existingLower = new Set(profile.workflowNotes.map((n) => n.toLowerCase()));
        for (const note of updates.workflowNotes) {
            const clean = String(note || "").trim().slice(0, 180);
            if (clean && !existingLower.has(clean.toLowerCase())) {
                profile.workflowNotes.push(clean);
                existingLower.add(clean.toLowerCase());
            }
        }
        profile.workflowNotes = profile.workflowNotes.slice(-15);
    }
    saveUserProfile(profile);
    return profile;
}
function trackOperationWorkflow(cmds) {
    const profile = getUserProfile();
    profile.totalInteractions = (profile.totalInteractions || 0) + 1;
    const touchClient = (name) => {
        const clean = String(name || "").trim();
        if (!isSafeRecordKey(clean))
            return;
        profile.frequentClients[clean] = (profile.frequentClients[clean] || 0) + 1;
    };
    for (const cmd of cmds || []) {
        if (cmd.client)
            touchClient(cmd.client);
        if (cmd.fromClient)
            touchClient(cmd.fromClient);
        if (cmd.toClient)
            touchClient(cmd.toClient);
        if (Array.isArray(cmd.clients))
            cmd.clients.forEach(touchClient);
        if (Array.isArray(cmd.allocations))
            cmd.allocations.forEach((a) => touchClient(a.client));
    }
    saveUserProfile(profile);
}
function clearUserProfile() {
    const empty = buildEmptyUserProfile();
    saveUserProfile(empty);
    return empty;
}
function buildUserProfileContextText() {
    const p = getUserProfile();
    const topClients = Object.entries(p.frequentClients)
        .sort((a, b) => b[1] - a[1])
        .slice(0, 8)
        .map(([name, count]) => `${name} (${count}x)`);
    return JSON.stringify({
        selectedLanguageMode: getLangMode(),
        observedLanguageStyle: p.preferredLanguage,
        totalInteractions: p.totalInteractions,
        frequentClients: topClients,
        learnedClientAliases: p.clientAliases,
        learnedAssetAliases: p.assetAliases,
        learnedWorkflowNotes: p.workflowNotes,
    });
}
function loadChatHistory() {
    try {
        const raw = localStorage.getItem(STORAGE_KEY_HISTORY);
        if (raw) {
            const arr = JSON.parse(raw);
            if (Array.isArray(arr))
                return arr;
        }
    }
    catch {
        // ignore
    }
    return [];
}
function saveChatHistory(items) {
    const trimmed = items.slice(-MAX_HISTORY_ITEMS);
    localStorage.setItem(STORAGE_KEY_HISTORY, JSON.stringify(trimmed));
    return trimmed;
}
function recordChatHistoryEntry(kind, text, title) {
    const items = loadChatHistory();
    items.push({
        id: `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
        kind,
        title: String(title || "").slice(0, 80),
        text: String(text || "").slice(0, 4000),
        ts: new Date().toISOString(),
    });
    const saved = saveChatHistory(items);
    void syncStateToWorkbookSettings();
    return saved;
}
function getRecentConversationContextText(limit = 10) {
    const items = loadChatHistory().slice(-limit);
    if (items.length === 0)
        return "No prior conversation history yet.";
    return items
        .map((m) => {
        const role = m.kind === "user" ? "User" : "KhataFolio";
        const snippet = String(m.text || "").replace(/\s+/g, " ").slice(0, 260);
        return `${role}: ${snippet}`;
    })
        .join("\n");
}
let workbookSyncTimer = null;
async function syncStateToWorkbookSettings() {
    if (workbookSyncTimer)
        clearTimeout(workbookSyncTimer);
    workbookSyncTimer = setTimeout(async () => {
        try {
            if (typeof Office === "undefined" || !Office.context?.requirements?.isSetSupported("ExcelApi", "1.4"))
                return;
            await Excel.run(async (context) => {
                const settings = context.workbook.settings;
                const historySlice = loadChatHistory().slice(-150);
                settings.add(WORKBOOK_SETTING_HISTORY, JSON.stringify(historySlice));
                settings.add(WORKBOOK_SETTING_PROFILE, JSON.stringify(getUserProfile()));
                await context.sync();
            });
        }
        catch {
            // ignore in preview mode or unsupported hosts
        }
    }, 500);
}
async function loadAndMergeWorkbookSettingsState() {
    try {
        if (typeof Office === "undefined" || !Office.context?.requirements?.isSetSupported("ExcelApi", "1.4"))
            return false;
        let mergedAny = false;
        await Excel.run(async (context) => {
            const settings = context.workbook.settings;
            const histSetting = settings.getItemOrNullObject(WORKBOOK_SETTING_HISTORY);
            const profSetting = settings.getItemOrNullObject(WORKBOOK_SETTING_PROFILE);
            histSetting.load("value");
            profSetting.load("value");
            await context.sync();
            if (!histSetting.isNullObject && histSetting.value) {
                try {
                    const wbHist = JSON.parse(String(histSetting.value));
                    if (Array.isArray(wbHist) && wbHist.length > 0) {
                        const localHist = loadChatHistory();
                        const byId = new Map();
                        for (const item of [...wbHist, ...localHist]) {
                            if (item && item.id)
                                byId.set(item.id, item);
                        }
                        const merged = Array.from(byId.values()).sort((a, b) => String(a.ts || "").localeCompare(String(b.ts || "")));
                        saveChatHistory(merged);
                        mergedAny = true;
                    }
                }
                catch {
                    // ignore malformed workbook setting
                }
            }
            if (!profSetting.isNullObject && profSetting.value) {
                try {
                    const wbProf = JSON.parse(String(profSetting.value));
                    if (wbProf && typeof wbProf === "object") {
                        mergeUserProfileUpdates({
                            preferredLanguage: wbProf.preferredLanguage,
                            clientAliases: wbProf.clientAliases,
                            assetAliases: wbProf.assetAliases,
                            workflowNotes: wbProf.workflowNotes,
                        });
                    }
                }
                catch {
                    // ignore
                }
            }
        });
        return mergedAny;
    }
    catch {
        return false;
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
    return String(name ?? "").replace(/[\\/*?:[\]']/g, "").trim().slice(0, 31) || "Client";
}
function escapeSheetFormulaName(name) {
    return String(name ?? "").replace(/'/g, "''");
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
// Context-Aware Multimodal Gemini AI Agent (Voice, Text & Image Screenshots)
// ============================================================================
async function getLiveWorkbookContextSnapshot() {
    try {
        return await Excel.run(async (context) => {
            const sheets = context.workbook.worksheets;
            sheets.load("items/name");
            await context.sync();
            const clientSheets = sheets.items.filter((s) => isClientSheetName(s.name));
            if (clientSheets.length === 0) {
                return "CURRENT WORKBOOK STATE: No client sheets created yet (only Master_Overview exists).";
            }
            const usedRanges = clientSheets.map((s) => s.getUsedRangeOrNullObject());
            usedRanges.forEach((ur) => ur.load("values"));
            await context.sync();
            const snapshot = clientSheets.map((s, idx) => {
                const ur = usedRanges[idx];
                const vals = ur.isNullObject ? [] : ur.values;
                const st = parseClientSheetValues(s.name, vals);
                recalculateClientSummary(st);
                const activeHoldings = st.holdings
                    .filter((h) => h.leftoverShares > 0)
                    .map((h) => ({
                    asset: h.asset,
                    stockLeft: h.leftoverShares,
                    avgBuyPrice: h.avgBuyPrice,
                    investedCost: h.investedCostBasis,
                    lots: h.lots.map((l) => ({ qty: l.qty, buyPrice: l.buyPrice, buyDate: l.buyDate })),
                }));
                const recentTx = st.logs.slice(-4).map((l) => ({
                    date: l.date,
                    time: l.time,
                    action: l.action,
                    asset: l.asset,
                    qty: l.qty,
                    price: l.price,
                    cashInOut: l.cashInOut,
                }));
                return {
                    client: st.sheetName,
                    netCapitalFunded: st.netCapitalFunded,
                    availableCashToInvest: st.availableCash,
                    capitalDeployedInHoldings: st.totalInvested,
                    realizedPnl: st.realizedPnl,
                    totalAccountEquity: st.overallNetPnl,
                    activeSharesHeld: st.totalSharesHeld,
                    holdings: activeHoldings,
                    recentTransactions: recentTx,
                };
            });
            return `CURRENT LIVE EXCEL WORKBOOK DATA:\n${JSON.stringify(snapshot)}`;
        });
    }
    catch {
        return "CURRENT WORKBOOK STATE: Unavailable (preview mode).";
    }
}
async function callGeminiModel(endpointUrl, apiKey, systemInstruction, 
// eslint-disable-next-line @typescript-eslint/no-explicit-any
parts) {
    return fetch(`${endpointUrl}?key=${encodeURIComponent(apiKey)}`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
            systemInstruction: { parts: [{ text: systemInstruction }] },
            contents: [{ role: "user", parts }],
            generationConfig: {
                responseMimeType: "application/json",
                temperature: 0.2,
            },
        }),
    });
}
async function parseCommandWithGemini(rawText, apiKey, imageBase64, imageMime) {
    const liveSnapshot = await getLiveWorkbookContextSnapshot();
    const userProfileJson = buildUserProfileContextText();
    const recentConvo = getRecentConversationContextText(10);
    const langMode = getLangMode();
    const langDirective = langMode === "hi"
        ? "Respond naturally in Hindi (Devanagari script or clear conversational Hindi) unless the user asks for another language."
        : langMode === "hinglish"
            ? "Respond naturally in Hinglish (friendly Indian Romanized Hindi + English mix)."
            : langMode === "en"
                ? "Respond clearly in English (Indian financial conventions, ₹)."
                : "AUTO-DETECT LANGUAGE: Reply in the EXACT same language & script the user used (Hindi Devanagari -> Hindi, Hinglish -> Hinglish, English -> English). If the user asks you to translate something into Hindi, English, or Hinglish, translate accurately.";
    const systemInstruction = `You are KhataFolio AI — a genuine, smart, adaptive Indian Stock Broker Financial Assistant integrated directly with Excel.
You understand ANY natural human instruction, tone, voice-to-text transcription quirks, slang, Hindi (Devanagari & Romanized), Hinglish, or English speech, broker screenshots, follow-up pronouns ("his", "usne", "same stock", "uska", "sell all", "half"), translations, calculations, corrections, and questions.
NEVER act robotic or expect fixed keywords. Think carefully about what the user actually wants to accomplish in their Excel ledger and perform the exact right actions!

LANGUAGE & TRANSLATION RULE:
${langDirective}

ADAPTED USER WORKFLOW PROFILE (learned from previous sessions — honor these nicknames, shorthands, and habits automatically):
${userProfileJson}

RECENT CONVERSATION HISTORY (for resolving "that", "translate it", "same stock", "uska", follow-ups):
${recentConvo}

${liveSnapshot}

RESPONSE FORMAT (ALWAYS return ONE valid JSON object with these fields):
{
  "reply": "Clear, natural, human-friendly response in the user's language explaining what you understood, calculated, translated, or answered.",
  "operations": [ ...array of zero or more actions to update Excel... ],
  "memoryUpdates": {
    "preferredLanguage": "auto | en | hi | hinglish (optional, only if user states or strongly shows a language preference)",
    "clientAliases": { "nickname_or_short": "ExactClientSheetName" },
    "assetAliases": { "user_shorthand": "CANONICAL STOCK NAME" },
    "workflowNotes": [ "concise 1-sentence habit/preference learned from this interaction (only when genuinely useful)" ]
  }
}

SMART REASONING RULES:
1. HUMANS ARE CLIENTS, INSTRUMENTS ARE ASSETS:
   - Any person's name (Ravi, Rajat, Khushi, Raj, Amit, Suresh, Pooja, etc.) is ALWAYS a client sheet, never an asset.
   - Check learnedClientAliases above first if the user uses a nickname or shorthand!
   - Strip Hindi/Hinglish particles ("ka", "ki", "ke", "ko", "ne", "se", "me", "mein", "pe", "par", "ke liye", "wala", "bhai") cleanly -> "Ravi ka balance" means client "Ravi".
   - If multiple clients share a command ("balances of rajat khushi raj is 5000 initially", "buy 50 TVS at 250 each for Ravi and Amit"), emit separate operations/allocations for EACH person!
   - If the user uses pronouns ("usne", "his", "all his shares", "same price"), resolve them from RECENT CONVERSATION HISTORY and CURRENT LIVE EXCEL WORKBOOK DATA above!

2. SELF-TRAINING & WORKFLOW MEMORY:
   - Whenever the user teaches you a preference, corrects you ("mera matlab Rajat tha", "always reply short", "bhai means Amit", "Tamo means Tata Motors"), or demonstrates a consistent habit, capture it concisely inside "memoryUpdates" so you remember it permanently across future sessions.
   - Do NOT emit redundant or trivial notes on every message—only emit "memoryUpdates" when you actually learn something new and useful about how the user works.

3. SMART TRADE & CASH MATH:
   - Handle Indian voice/speech numbers naturally ("pachas hazar" = 50000, "ek lakh" = 100000, "dedh lakh" = 150000, "paanch hazar" = 5000).
   - BUY with per-share price OR total paid:
     - "Ravi bought 50 TVS at 250" -> qty: 50, price: 250.
     - "Ravi bought 50 TCS for ₹1,75,000 total" -> qty: 50, totalAmount: 175000 (price auto-calculated as 3500).
   - SELL with explicit qty, percentage/fraction, or "ALL":
     - "Rajat sold 20 Reliance at 3000" -> qty: 20, price: 3000.
     - "Ravi ne saare TVS 320 me bech diye" / "sell all TVS of Ravi at 320" -> sellMode: "ALL", price: 320.
     - "sell half of Khushi's Tata Motors at 950" -> sellMode: "HALF", sellFraction: 0.5, price: 950.
     - If user mentions specific buy lot ("from the 250 lot" / "jo 250 me liya tha"), set fromBuyPrice: 250.
   - ASSET TYPE IN BRACKETS: Always format assets cleanly with bracketed type:
     "TVS (Equity Share)", "Tata Motors (Equity Share)", "Parag Parikh (Mutual Fund)", "Gold Bees (ETF)", "Nifty 24500 CE (Option)", "Tata Motors FUT (Future)", "SGB (Bond)".
   - INITIAL VS CURRENT BALANCE & DEPOSITS (CRITICAL ACCOUNTING RULE):
     - If user says "initial balance of ravi is 5000", "opening balance was 5000", "starting cash 5000", "pehle uske paas 5000 the":
       Set operation: "SET_BALANCE", balanceType: "INITIAL", amount: 5000!
     - ONLY if user explicitly means current balance remaining RIGHT NOW after all trades ("current cash balance left right now is 5000", "abhi cash 5000 bacha hai"), set balanceType: "CURRENT"!
     - "ravi deposited 15000" / "50000 aur dale" / "jama kiye" -> operation: "FUNDS_IN".
     - "ravi withdrew 5000" / "nikale" -> operation: "FUNDS_OUT".
     - "transfer 10000 from Ravi to Rajat" -> operation: "TRANSFER", fromClient: "Ravi", toClient: "Rajat", amount: 10000.
   - CORRECTIONS & EDITS:
     - "actually qty was 60 not 50" / "change last price of Ravi to 260" -> operation: "EDIT_LAST_TX", client: "Ravi", qty: 60 (or price: 260, asset: ..., amount: ...).
     - "remove/cancel/delete last entry of Rajat" -> operation: "DELETE_LAST_TX", client: "Rajat".
     - "delete client sheet Raj" -> operation: "DELETE_CLIENT", client: "Raj".
   - QUESTIONS, TRANSLATIONS & CONVERSATIONAL QUERIES (NO Excel change needed):
     - If user asks a question ("how much profit has Ravi made?", "Hindi me samjhao", "translate last summary to English", "explain my portfolio"), answer directly and warmly inside "reply" using the live workbook numbers and conversation history, and set "operations": [].

4. DATE & TIME RULE:
   - ONLY extract "date" (e.g. "today", "yesterday", "3 days back", "25-Nov-2026") and/or "time" (e.g. "10:30 AM") if the user EXPLICITLY mentions them.
   - If user does NOT mention date or time, omit "date" and "time" completely (leave blank in Excel)!

SUPPORTED OPERATIONS:
- { "operation": "CREATE_CLIENTS", "clients": ["Ravi", "Rajat"] }
- { "operation": "SET_BALANCE", "client": "Ravi", "amount": 5000, "balanceType": "INITIAL", "date": "...", "time": "...", "explanation": "Initial cash balance" }
- { "operation": "FUNDS_IN" | "FUNDS_OUT", "client": "Ravi", "amount": 15000, "date": "...", "time": "...", "explanation": "..." }
- { "operation": "TRANSFER", "fromClient": "Ravi", "toClient": "Rajat", "amount": 5000, "date": "...", "time": "..." }
- { "operation": "BUY", "asset": "TVS (Equity Share)", "price": 250, "totalAmount": 12500, "date": "...", "time": "...", "allocations": [{ "client": "Ravi", "qty": 50 }] }
- { "operation": "SELL", "asset": "TVS (Equity Share)", "price": 320, "fromBuyPrice": 250, "sellMode": "ALL" | "HALF", "sellFraction": 0.5, "date": "...", "time": "...", "allocations": [{ "client": "Ravi", "qty": 50 }] }
- { "operation": "EDIT_LAST_TX", "client": "Ravi", "asset": "...", "qty": 60, "price": 260, "amount": 10000 }
- { "operation": "DELETE_LAST_TX", "client": "Ravi" }
- { "operation": "DELETE_CLIENT", "client": "Raj" }
- { "operation": "BATCH_HOLDINGS", "client": "Rajat", "holdings": [{ "asset": "TATA MOTORS (Equity Share)", "qty": 100, "avgBuyPrice": 250 }] }
- { "operation": "DIVIDEND", "asset": "ITC (Equity Share)", "client": "Ravi", "amountPerShare": 5, "totalAmount": 500 }
- { "operation": "SPLIT" | "BONUS", "asset": "TATA MOTORS (Equity Share)", "ratioNew": 2, "ratioOld": 1 }
- { "operation": "STATEMENT" | "QUERY", "queryType": "CLIENT_SUMMARY" | "ALL_CLIENTS" | "CASH_ABOVE", "client": "Ravi", "threshold": 10000 }`;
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
    let response = null;
    let lastStatus = 0;
    let lastErrText = "";
    for (let i = 0; i < GEMINI_MODELS.length; i++) {
        const model = GEMINI_MODELS[i];
        const endpoint = i === 0
            ? GEMINI_ENDPOINT
            : `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent`;
        response = await callGeminiModel(endpoint, apiKey, systemInstruction, parts);
        if (response.ok)
            break;
        lastStatus = response.status;
        lastErrText = await response.text();
        if (!RETRYABLE_GEMINI_STATUSES.has(lastStatus)) {
            break;
        }
        if (i < GEMINI_MODELS.length - 1) {
            await new Promise((resolve) => setTimeout(resolve, 350));
        }
    }
    if (!response || !response.ok) {
        let friendlyDetail = "";
        try {
            const errJson = JSON.parse(lastErrText);
            friendlyDetail = errJson?.error?.message || "";
        }
        catch {
            friendlyDetail = lastErrText.slice(0, 160);
        }
        if (lastStatus === 503 || lastStatus === 429) {
            throw new Error("Service is temporarily busy across fallback models. Please try again in a few seconds.");
        }
        if (lastStatus === 401 || lastStatus === 403 || /api key/i.test(friendlyDetail)) {
            throw new Error("Invalid or restricted Gemini API key. Please verify your key in Settings.");
        }
        throw new Error(`Request failed (${lastStatus}): ${redactSensitiveText(friendlyDetail) || "Please try again."}`);
    }
    const data = await response.json();
    let text = data?.candidates?.[0]?.content?.parts?.[0]?.text || "";
    if (!text)
        throw new Error("Gemini returned an empty response.");
    // Strip optional markdown code fences defensively
    text = text.replace(/^```json\s*/i, "").replace(/^```\s*/i, "").replace(/```$/i, "").trim();
    const parsed = JSON.parse(text);
    if (parsed && parsed.memoryUpdates) {
        mergeUserProfileUpdates(parsed.memoryUpdates);
        void syncStateToWorkbookSettings();
    }
    if (Array.isArray(parsed)) {
        return { reply: "", operations: parsed };
    }
    if (parsed && Array.isArray(parsed.operations)) {
        return {
            reply: typeof parsed.reply === "string" ? parsed.reply : "",
            operations: parsed.operations,
        };
    }
    if (parsed && parsed.operation) {
        return {
            reply: typeof parsed.reply === "string" ? parsed.reply : "",
            operations: [parsed],
        };
    }
    return {
        reply: typeof parsed?.reply === "string" ? parsed.reply : "Understood.",
        operations: [],
    };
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
        netCapitalFunded: 0,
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
function formatTransactionTypeLabel(action, asset, holdingTimeline, detailedExplanation) {
    const act = (action || "").toUpperCase();
    if (act === "FUNDS_IN") {
        if (holdingTimeline === "Opening Balance" || /initial|opening/i.test(detailedExplanation || "")) {
            return "Opening Cash Balance";
        }
        if (holdingTimeline === "Balance Adjustment" || /balance adjustment|cash balance (set|updated)/i.test(detailedExplanation || "")) {
            return "Cash Balance Adjustment";
        }
        return "Cash Deposit";
    }
    if (act === "FUNDS_OUT") {
        if (holdingTimeline === "Balance Adjustment" || /balance adjustment|cash balance (set|updated)/i.test(detailedExplanation || "")) {
            return "Cash Balance Adjustment";
        }
        return "Cash Withdrawal";
    }
    if (act === "DIVIDEND" || act === "SPLIT" || act === "BONUS")
        return formatAssetWithType(asset || "Stock");
    return formatAssetWithType(asset);
}
function parseClientSheetValues(sheetName, values) {
    const state = buildEmptyClientState(sheetName);
    state.dirty = false;
    if (!values || values.length < 2)
        return state;
    // Block 1: Rows 1-2 (Supports both 7-col financial summary and legacy 6-col summary)
    const r1 = values[0] || [];
    const r2 = values[1] || [];
    const col1Hdr = String(r1[1] ?? "").trim().toLowerCase();
    if (col1Hdr.includes("funded")) {
        state.netCapitalFunded = parseNum(r2[1]);
        state.availableCash = parseNum(r2[2]);
        state.totalInvested = parseNum(r2[3]);
        state.realizedPnl = parseNum(r2[4]);
        state.overallNetPnl = parseNum(r2[5]);
        state.totalSharesHeld = parseNum(r2[6]);
    }
    else {
        state.availableCash = parseNum(r2[1]);
        state.totalInvested = parseNum(r2[2]);
        state.realizedPnl = parseNum(r2[3]);
        state.overallNetPnl = parseNum(r2[4]);
        state.totalSharesHeld = parseNum(r2[5]);
    }
    // Detect Block 3 format from header row (Row 27 -> index 26)
    const hRow = values[BLOCK3_HEADER_ROW - 1] || [];
    const hCol2 = String(hRow[2] ?? "").trim().toLowerCase();
    const hCol4 = String(hRow[4] ?? "").trim().toLowerCase();
    const isCleanSimple12Col = hCol2.includes("client") || hCol4.includes("buy / sell") || hCol4.includes("txn type");
    // Block 3: Clean Transactions Ledger (does NOT skip blank Date/Time rows!)
    for (let r = BLOCK3_START_ROW - 1; r < values.length; r++) {
        const row = values[r];
        if (!row)
            continue;
        // Stop if legacy duplicate statement section starts below Block 3
        const col0Str = String(row[0] ?? "").trim();
        if (/^CLIENT ACCOUNT STATEMENT/i.test(col0Str) || /^Voucher Date$/i.test(col0Str)) {
            break;
        }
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
        if (isCleanSimple12Col) {
            date = formatRawDateCell(row[0]);
            time = formatRawTimeCell(row[1]);
            const clientCol = String(row[2] ?? "").trim();
            const rawType = String(row[3] ?? "").trim();
            action = String(row[4] ?? "").trim();
            if ((!action || action === "—") && (!rawType || rawType === "—"))
                continue;
            if (/no trades/i.test(rawType) || clientCol === "—")
                continue;
            if (action === "FUNDS_IN" || action === "FUNDS_OUT") {
                asset = "CASH";
                if (/opening|initial/i.test(rawType)) {
                    holdingTimeline = "Opening Balance";
                    detailedExplanation = "Initial cash balance";
                }
                else if (/adjustment/i.test(rawType)) {
                    holdingTimeline = "Balance Adjustment";
                    detailedExplanation = "Cash balance adjustment";
                }
            }
            else {
                asset = formatAssetWithType(rawType.replace(/\s+(Dividend|SPLIT|BONUS)$/i, ""));
            }
            qty = row[5] === "" || row[5] === null || row[5] === undefined ? "" : parseNum(row[5]);
            price = row[6] === "" || row[6] === null || row[6] === undefined ? "" : parseNum(row[6]);
            grossValue = parseNum(row[7]);
            brokerage = parseNum(row[8]);
            cashInOut = parseNum(row[9]);
            leftoverShares = row[10] === "" || row[10] === null || row[10] === undefined ? "" : parseNum(row[10]);
            runningCashBalance = parseNum(row[11]);
        }
        else {
            const is14Col = row.length >= 14;
            const isLegacy12Col = row.length >= 12 && !is14Col;
            if (is14Col) {
                date = formatRawDateCell(row[0]);
                time = formatRawTimeCell(row[1]);
                action = String(row[2] ?? "").trim();
                const rawAsset = String(row[3] ?? "").trim();
                if ((!action || action === "—") && (!rawAsset || rawAsset === "—"))
                    continue;
                if (/no trades/i.test(rawAsset))
                    continue;
                asset = action === "FUNDS_IN" || action === "FUNDS_OUT" ? "CASH" : formatAssetWithType(rawAsset);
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
            else if (isLegacy12Col) {
                const dt = splitDateAndTime(formatRawDateCell(row[0]));
                date = dt.dateStr;
                time = dt.timeStr;
                action = String(row[1] ?? "").trim();
                const rawAsset = String(row[2] ?? "").trim();
                if ((!action || action === "—") && (!rawAsset || rawAsset === "—"))
                    continue;
                asset = action === "FUNDS_IN" || action === "FUNDS_OUT" ? "CASH" : formatAssetWithType(rawAsset);
                qty = row[3] === "" ? "" : parseNum(row[3]);
                price = row[4] === "" ? "" : parseNum(row[4]);
                grossValue = parseNum(row[5]);
                brokerage = parseNum(row[6]);
                cashInOut = parseNum(row[7]);
                leftoverShares = row[8] === "" ? "" : parseNum(row[8]);
                runningCashBalance = parseNum(row[9]);
                holdingTimeline = String(row[10] ?? "");
                detailedExplanation = String(row[11] ?? "");
            }
            else {
                const dt = splitDateAndTime(formatRawDateCell(row[0]));
                date = dt.dateStr;
                time = dt.timeStr;
                action = String(row[1] ?? "").trim();
                const rawAsset = String(row[2] ?? "").trim();
                if ((!action || action === "—") && (!rawAsset || rawAsset === "—"))
                    continue;
                asset = action === "FUNDS_IN" || action === "FUNDS_OUT" ? "CASH" : formatAssetWithType(rawAsset);
                qty = row[3] === "" ? "" : parseNum(row[3]);
                price = row[4] === "" ? "" : parseNum(row[4]);
                cashInOut = parseNum(row[5]);
                leftoverShares = row[6] === "" ? "" : parseNum(row[6]);
                runningCashBalance = parseNum(row[7]);
                holdingTimeline = String(row[8] ?? "");
                detailedExplanation = String(row[9] ?? "");
            }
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
        if (!rawAsset || rawAsset === "—")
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
    let netFunded = 0;
    for (const l of state.logs) {
        const act = (l.action || "").toUpperCase();
        if (act === "FUNDS_IN" || act === "FUNDS_OUT") {
            netFunded += Number(l.cashInOut) || 0;
        }
    }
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
    state.netCapitalFunded = Math.round(netFunded * 100) / 100;
    state.totalInvested = Math.round(totalCost * 100) / 100;
    state.totalSharesHeld = totalShares;
    // Total Account Equity (at Cost) = Available Cash to Invest + Capital Deployed in Holdings
    state.overallNetPnl = Math.round((state.availableCash + state.totalInvested) * 100) / 100;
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
    // Block 1: Account Financial Summary (Rows 1-2, Range A1:G2)
    const r1 = sheet.getRange("A1:G1");
    r1.numberFormat = Array(1).fill(Array(7).fill("General"));
    r1.values = [[
            "Client", "Net Capital Funded (₹)", "Available Cash to Invest (₹)",
            "Capital Deployed in Holdings (₹)", "Realized Profit / Loss (₹)",
            "Total Account Equity (₹)", "Active Shares Held",
        ]];
    styleRange(r1, HEADER_FILL, HEADER_FONT, true);
    // Set numberFormat BEFORE writing formulas so formulas NEVER become literal text strings!
    sheet.getRange("A2:G2").numberFormat = [["@", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "#,##0"]];
    sheet.getRange("A2").values = [[sanitizeCellText(state.sheetName)]];
    // B2: Net Capital Funded, C2: Available Cash, D2: Capital Deployed in Holdings
    sheet.getRange("B2:D2").formulas = [[
            '=SUMIFS(J28:J2000,E28:E2000,"FUNDS_IN")+SUMIFS(J28:J2000,E28:E2000,"FUNDS_OUT")',
            "=SUM(J28:J2000)",
            "=SUM(F5:F25)",
        ]];
    // E2: Exact FIFO Realized Profit / Loss (net of charges + dividends)
    sheet.getRange("E2").values = [[Math.round((state.realizedPnl || 0) * 100) / 100]];
    // F2: Total Account Equity (Cash + Holdings Cost), G2: Active Shares Held
    sheet.getRange("F2:G2").formulas = [[
            "=C2+D2",
            "=SUM(D5:D25)",
        ]];
    if (state.availableCash < 0)
        styleRange(sheet.getRange("C2"), RED_FILL, RED_FONT, true);
    else
        styleRange(sheet.getRange("C2"), "#FFFFFF", "#16221C", true);
    if (state.realizedPnl > 0)
        styleRange(sheet.getRange("E2"), GREEN_FILL, GREEN_FONT, true);
    else if (state.realizedPnl < 0)
        styleRange(sheet.getRange("E2"), RED_FILL, RED_FONT, true);
    else
        styleRange(sheet.getRange("E2"), "#FFFFFF", "#16221C", false);
    applyBlackTableBorders(sheet.getRange("A1:G2"));
    // Block 2: Stock Holdings & Holding Days (Rows 4-25, Range A4:L25)
    const r4 = sheet.getRange("A4:L4");
    r4.numberFormat = Array(1).fill(Array(12).fill("General"));
    r4.values = [[
            "Stock / Instrument", "Bought / Credited Qty", "Sold Qty", "Current Qty Held",
            "Avg Buy Price (₹)", "Capital Deployed (₹)", "First Buy Date", "First Buy Time",
            "Last Trade Date", "Last Trade Time", "Holding Days", "Position Status"
        ]];
    styleRange(r4, SUBHEADER_FILL, SUBHEADER_FONT, true);
    const b2Names = [];
    const b2FormulasBE = [];
    const b2CostF = [];
    const b2DatesGJ = [];
    const b2FormulasKL = [];
    for (let i = 0; i < BLOCK2_MAX_ROWS; i++) {
        const rowNum = BLOCK2_START_ROW + i;
        const h = state.holdings[i];
        if (h && h.asset) {
            b2Names.push([sanitizeCellText(h.asset)]);
            b2CostF.push([h.leftoverShares > 0 ? Math.round(h.investedCostBasis * 100) / 100 : 0]);
            const fDate = h.firstBuyDate || (h.firstBuyTime ? splitDateAndTime(h.firstBuyTime).dateStr : "");
            const fTime = h.firstBuyTime ? splitDateAndTime(h.firstBuyTime).timeStr : "";
            const lDate = h.lastTradeDate || (h.lastTradeTime ? splitDateAndTime(h.lastTradeTime).dateStr : "");
            const lTime = h.lastTradeTime ? splitDateAndTime(h.lastTradeTime).timeStr : "";
            b2DatesGJ.push([sanitizeCellText(fDate), sanitizeCellText(fTime), sanitizeCellText(lDate), sanitizeCellText(lTime)]);
        }
        else {
            b2Names.push([""]);
            b2CostF.push([""]);
            b2DatesGJ.push(["", "", "", ""]);
        }
        // Block 3: Col D=Instrument, Col E=Txn Type, Col F=Qty
        b2FormulasBE.push([
            `=IF(A${rowNum}<>"",SUMIFS(F$28:F$2000,D$28:D$2000,A${rowNum},E$28:E$2000,"BUY")+SUMIFS(F$28:F$2000,D$28:D$2000,A${rowNum},E$28:E$2000,"HOLDING_SCAN")+SUMIFS(F$28:F$2000,D$28:D$2000,A${rowNum},E$28:E$2000,"SPLIT")+SUMIFS(F$28:F$2000,D$28:D$2000,A${rowNum},E$28:E$2000,"BONUS"),"")`,
            `=IF(A${rowNum}<>"",SUMIFS(F$28:F$2000,D$28:D$2000,A${rowNum},E$28:E$2000,"SELL"),"")`,
            `=IF(A${rowNum}<>"",B${rowNum}-C${rowNum},"")`,
            `=IF(AND(A${rowNum}<>"",D${rowNum}>0),ROUND(F${rowNum}/D${rowNum},2),"")`,
        ]);
        b2FormulasKL.push([
            `=IFERROR(IF(AND(A${rowNum}<>"",D${rowNum}>0,G${rowNum}<>""),MAX(0,INT(TODAY()-IF(ISNUMBER(G${rowNum}),G${rowNum},DATEVALUE(G${rowNum})))),IF(AND(A${rowNum}<>"",D${rowNum}=0,G${rowNum}<>"",I${rowNum}<>""),MAX(0,INT(IF(ISNUMBER(I${rowNum}),I${rowNum},DATEVALUE(I${rowNum}))-IF(ISNUMBER(G${rowNum}),G${rowNum},DATEVALUE(G${rowNum})))),"")),"")`,
            `=IF(A${rowNum}="","",IF(D${rowNum}>0,IF(ISNUMBER(K${rowNum}),"Active ("&K${rowNum}&"d)","Active"),IF(B${rowNum}>0,IF(ISNUMBER(K${rowNum}),"Exited ("&K${rowNum}&"d)","Exited"),"")))`,
        ]);
    }
    // Format BEFORE writing formulas! Notice Col L uses "General" (NEVER "@") so Excel evaluates the IF formula cleanly!
    sheet.getRange(`A${BLOCK2_START_ROW}:A${BLOCK2_START_ROW + BLOCK2_MAX_ROWS - 1}`).numberFormat = Array(BLOCK2_MAX_ROWS).fill(["@"]);
    sheet.getRange(`B${BLOCK2_START_ROW}:D${BLOCK2_START_ROW + BLOCK2_MAX_ROWS - 1}`).numberFormat = Array(BLOCK2_MAX_ROWS).fill(["#,##0", "#,##0", "#,##0"]);
    sheet.getRange(`E${BLOCK2_START_ROW}:F${BLOCK2_START_ROW + BLOCK2_MAX_ROWS - 1}`).numberFormat = Array(BLOCK2_MAX_ROWS).fill(["₹#,##0.00", "₹#,##0.00"]);
    sheet.getRange(`G${BLOCK2_START_ROW}:J${BLOCK2_START_ROW + BLOCK2_MAX_ROWS - 1}`).numberFormat = Array(BLOCK2_MAX_ROWS).fill(["@", "@", "@", "@"]);
    sheet.getRange(`K${BLOCK2_START_ROW}:L${BLOCK2_START_ROW + BLOCK2_MAX_ROWS - 1}`).numberFormat = Array(BLOCK2_MAX_ROWS).fill(["#,##0", "General"]);
    sheet.getRange(`A${BLOCK2_START_ROW}:A${BLOCK2_START_ROW + BLOCK2_MAX_ROWS - 1}`).values = b2Names;
    sheet.getRange(`B${BLOCK2_START_ROW}:E${BLOCK2_START_ROW + BLOCK2_MAX_ROWS - 1}`).formulas = b2FormulasBE;
    sheet.getRange(`F${BLOCK2_START_ROW}:F${BLOCK2_START_ROW + BLOCK2_MAX_ROWS - 1}`).values = b2CostF;
    sheet.getRange(`G${BLOCK2_START_ROW}:J${BLOCK2_START_ROW + BLOCK2_MAX_ROWS - 1}`).values = b2DatesGJ;
    sheet.getRange(`K${BLOCK2_START_ROW}:L${BLOCK2_START_ROW + BLOCK2_MAX_ROWS - 1}`).formulas = b2FormulasKL;
    applyBlackTableBorders(sheet.getRange(`A4:L${BLOCK2_START_ROW + BLOCK2_MAX_ROWS - 1}`));
    // Block 3: Clean 12-Column Transaction Ledger (Row 27+, Range A27:L...)
    const r27 = sheet.getRange(`A${BLOCK3_HEADER_ROW}:L${BLOCK3_HEADER_ROW}`);
    r27.numberFormat = Array(1).fill(Array(12).fill("General"));
    r27.values = [[
            "Date", "Time", "Client Name", "Particulars / Instrument", "Txn Type", "Qty",
            "Rate / Amount (₹)", "Gross Trade Value (₹)", "Brokerage & Charges (₹)",
            "Net Cash Flow (₹)", "Shares After Txn", "Closing Cash Balance (₹)",
        ]];
    styleRange(r27, HEADER_FILL, HEADER_FONT, true);
    if (state.logs.length > 0) {
        const endRow = BLOCK3_START_ROW + state.logs.length - 1;
        const aToGValues = [];
        const hToJFormulas = [];
        const kValues = [];
        const lFormulas = [];
        for (let i = 0; i < state.logs.length; i++) {
            const l = state.logs[i];
            const r = BLOCK3_START_ROW + i;
            const tDate = l.date || (l.exactDateTime ? splitDateAndTime(l.exactDateTime).dateStr : "");
            const tTime = l.time || (l.exactDateTime ? splitDateAndTime(l.exactDateTime).timeStr : "");
            aToGValues.push([
                sanitizeCellText(tDate),
                sanitizeCellText(tTime),
                sanitizeCellText(state.sheetName),
                sanitizeCellText(formatTransactionTypeLabel(l.action, l.asset, l.holdingTimeline, l.detailedExplanation)),
                sanitizeCellText(l.action),
                l.qty === "" ? "" : Number(l.qty) || 0,
                l.price === "" ? "" : Number(l.price) || 0,
            ]);
            // H: Total Gross Trade Value, I: Charged Brokerage, J: Cash In / Out
            hToJFormulas.push([
                `=IF(OR(E${r}="BUY",E${r}="SELL"),ROUND(F${r}*G${r},2),IF(OR(E${r}="FUNDS_IN",E${r}="FUNDS_OUT",E${r}="DIVIDEND"),G${r},0))`,
                `=IF(OR(E${r}="BUY",E${r}="SELL"),ROUND(H${r}*${chargesRate},2),0)`,
                `=IF(E${r}="BUY",-(H${r}+I${r}),IF(E${r}="SELL",H${r}-I${r},IF(OR(E${r}="FUNDS_IN",E${r}="DIVIDEND"),G${r},IF(E${r}="FUNDS_OUT",-G${r},0))))`,
            ]);
            kValues.push([l.leftoverShares === "" ? "" : Number(l.leftoverShares) || 0]);
            lFormulas.push([r === BLOCK3_START_ROW ? `=J${BLOCK3_START_ROW}` : `=L${r - 1}+J${r}`]);
        }
        // Apply formats BEFORE formulas!
        sheet.getRange(`A${BLOCK3_START_ROW}:E${endRow}`).numberFormat = Array(state.logs.length).fill(["@", "@", "@", "@", "@"]);
        sheet.getRange(`F${BLOCK3_START_ROW}:F${endRow}`).numberFormat = Array(state.logs.length).fill(["#,##0"]);
        sheet.getRange(`G${BLOCK3_START_ROW}:J${endRow}`).numberFormat = Array(state.logs.length).fill(["₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00"]);
        sheet.getRange(`K${BLOCK3_START_ROW}:K${endRow}`).numberFormat = Array(state.logs.length).fill(["#,##0"]);
        sheet.getRange(`L${BLOCK3_START_ROW}:L${endRow}`).numberFormat = Array(state.logs.length).fill(["₹#,##0.00"]);
        sheet.getRange(`A${BLOCK3_START_ROW}:G${endRow}`).values = aToGValues;
        sheet.getRange(`H${BLOCK3_START_ROW}:J${endRow}`).formulas = hToJFormulas;
        sheet.getRange(`K${BLOCK3_START_ROW}:K${endRow}`).values = kValues;
        sheet.getRange(`L${BLOCK3_START_ROW}:L${endRow}`).formulas = lFormulas;
        applyBlackTableBorders(sheet.getRange(`A${BLOCK3_HEADER_ROW}:L${endRow}`));
        try {
            sheet.getRange(`A${endRow + 1}:Z${endRow + 150}`).clear(Excel.ClearApplyTo.all);
        }
        catch {
            // ignore
        }
    }
    else {
        sheet.getRange(`A${BLOCK3_START_ROW}:E${BLOCK3_START_ROW}`).numberFormat = [["@", "@", "@", "@", "@"]];
        sheet.getRange(`F${BLOCK3_START_ROW}:F${BLOCK3_START_ROW}`).numberFormat = [["#,##0"]];
        sheet.getRange(`G${BLOCK3_START_ROW}:J${BLOCK3_START_ROW}`).numberFormat = [["₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00"]];
        sheet.getRange(`K${BLOCK3_START_ROW}:K${BLOCK3_START_ROW}`).numberFormat = [["#,##0"]];
        sheet.getRange(`L${BLOCK3_START_ROW}:L${BLOCK3_START_ROW}`).numberFormat = [["₹#,##0.00"]];
        sheet.getRange(`A${BLOCK3_START_ROW}:L${BLOCK3_START_ROW}`).values = [[
                "—", "—", sanitizeCellText(state.sheetName), "—", "—", 0, 0, 0, 0, 0, 0, 0
            ]];
        applyBlackTableBorders(sheet.getRange(`A${BLOCK3_HEADER_ROW}:L${BLOCK3_START_ROW}`));
        try {
            sheet.getRange(`A${BLOCK3_START_ROW + 1}:Z${BLOCK3_START_ROW + 150}`).clear(Excel.ClearApplyTo.all);
        }
        catch {
            // ignore
        }
    }
    try {
        sheet.getRange("M1:Z150").clear(Excel.ClearApplyTo.all);
    }
    catch {
        // ignore
    }
    if (supportsAutofit)
        sheet.getRange("A:L").format.autofitColumns();
    if (supportsProtection && lockFormulas) {
        sheet.protection.protect({ allowInsertRows: false, allowDeleteRows: false, allowFormatCells: true });
    }
}
async function updateMasterChartAsync(context, masterSheet, clientCount) {
    try {
        masterSheet.charts.load("items/name");
        await context.sync();
        if (clientCount <= 0) {
            if (masterSheet.charts.items && masterSheet.charts.items.length > 0) {
                for (const existing of masterSheet.charts.items) {
                    existing.delete();
                }
                await context.sync();
            }
            return;
        }
        const endRow = 1 + clientCount;
        const chartRange = masterSheet.getRange(`A1:B${endRow}`);
        let chart;
        if (masterSheet.charts.items && masterSheet.charts.items.length > 0) {
            chart = masterSheet.charts.items[0];
            chart.setData(chartRange, Excel.ChartSeriesBy.columns);
        }
        else {
            chart = masterSheet.charts.add(Excel.ChartType.columnClustered, chartRange, Excel.ChartSeriesBy.columns);
        }
        chart.title.text = "Available Cash to Invest by Client (₹)";
        chart.legend.visible = false;
        chart.setPosition(`A${endRow + 3}`, `I${endRow + 22}`);
        try {
            chart.format.fill.setSolidColor("#FFFFFF");
            chart.plotArea.format.fill.setSolidColor("#FFFFFF");
        }
        catch {
            // ignore optional plot fill
        }
        try {
            chart.title.format.font.color = "#000000";
            chart.title.format.font.bold = true;
            chart.title.format.font.size = 14;
            chart.axes.categoryAxis.tickLabelPosition = Excel.ChartAxisTickLabelPosition.low;
            chart.axes.categoryAxis.format.font.color = "#000000";
            chart.axes.categoryAxis.format.font.bold = true;
            chart.axes.categoryAxis.format.font.size = 12;
            chart.axes.categoryAxis.format.font.name = "Segoe UI";
            chart.axes.valueAxis.format.font.color = "#000000";
            chart.axes.valueAxis.format.font.bold = true;
            chart.axes.valueAxis.format.font.size = 11;
        }
        catch {
            // ignore axis styling fallback
        }
        try {
            chart.dataLabels.showValue = true;
            chart.dataLabels.position = Excel.ChartDataLabelPosition.outsideEnd;
            chart.dataLabels.format.font.size = 11;
            chart.dataLabels.format.font.bold = true;
            chart.dataLabels.format.font.color = "#000000";
        }
        catch {
            // ignore data label styling fallback
        }
        try {
            const series = chart.series.getItemAt(0);
            series.format.fill.setSolidColor("#107C41");
        }
        catch {
            // ignore series fill fallback
        }
        await context.sync();
    }
    catch (err) {
        console.warn("Chart update notice:", err);
    }
}
function writeMasterOverviewBatched(masterSheet, clients, supportsProtection, supportsAutofit, lockFormulas, _includeChart) {
    if (supportsProtection)
        masterSheet.protection.unprotect();
    masterSheet.position = 0;
    const hRange = masterSheet.getRange("A1:I1");
    hRange.numberFormat = Array(1).fill(Array(9).fill("General"));
    hRange.values = [[
            "Client", "Available Cash to Invest (₹)", "Capital Deployed in Holdings (₹)",
            "Realized Profit / Loss (₹)", "Total Account Equity (₹)", "Net Capital Funded (₹)",
            "Active Positions", "Last Activity Date", "Last Activity Time",
        ]];
    styleRange(hRange, HEADER_FILL, HEADER_FONT, true);
    if (clients.length > 0) {
        const endRow = 1 + clients.length;
        const names = clients.map((c) => [sanitizeCellText(c.sheetName)]);
        const formulas = clients.map((c) => {
            const safeSheet = escapeSheetFormulaName(c.sheetName);
            return [
                `='${safeSheet}'!C2`,
                `='${safeSheet}'!D2`,
                `='${safeSheet}'!E2`,
                `='${safeSheet}'!F2`,
                `='${safeSheet}'!B2`,
                `=COUNTIF('${safeSheet}'!D5:D25, ">0")`,
            ];
        });
        const datesAndTimes = clients.map((c) => {
            const dt = splitDateAndTime(c.lastActivity);
            return [sanitizeCellText(dt.dateStr), sanitizeCellText(dt.timeStr)];
        });
        masterSheet.getRange(`A2:A${endRow}`).numberFormat = Array(clients.length).fill(["@"]);
        masterSheet.getRange(`B2:F${endRow}`).numberFormat = Array(clients.length).fill([
            "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00",
        ]);
        masterSheet.getRange(`G2:G${endRow}`).numberFormat = Array(clients.length).fill(["#,##0"]);
        masterSheet.getRange(`H2:I${endRow}`).numberFormat = Array(clients.length).fill(["@", "@"]);
        masterSheet.getRange(`A2:A${endRow}`).values = names;
        masterSheet.getRange(`B2:G${endRow}`).formulas = formulas;
        masterSheet.getRange(`H2:I${endRow}`).values = datesAndTimes;
        applyBlackTableBorders(masterSheet.getRange(`A1:I${endRow}`));
        try {
            masterSheet.getRange(`A${endRow + 1}:I100`).clear(Excel.ClearApplyTo.all);
        }
        catch {
            // ignore
        }
    }
    else {
        masterSheet.getRange("A2:A2").numberFormat = [["@"]];
        masterSheet.getRange("B2:F2").numberFormat = [["₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00", "₹#,##0.00"]];
        masterSheet.getRange("G2:G2").numberFormat = [["#,##0"]];
        masterSheet.getRange("H2:I2").numberFormat = [["@", "@"]];
        masterSheet.getRange("A2:I2").values = [["— (Awaiting Clients)", 0, 0, 0, 0, 0, 0, "—", "—"]];
        applyBlackTableBorders(masterSheet.getRange("A1:I2"));
        try {
            masterSheet.getRange("A3:I100").clear(Excel.ClearApplyTo.all);
        }
        catch {
            // ignore
        }
    }
    if (supportsAutofit)
        masterSheet.getRange("A:I").format.autofitColumns();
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
function rebuildClientStateFromLogs(cState, chargesCfg) {
    const originalLogs = [...cState.logs];
    const fresh = buildEmptyClientState(cState.sheetName);
    for (const l of originalLogs) {
        const act = (l.action || "").toUpperCase();
        const dateStr = l.date || "";
        const timeStr = l.time || "";
        const ts = dateStr || timeStr ? `${dateStr} ${timeStr}`.trim() : "";
        if (act === "BUY" || act === "SELL") {
            const q = Math.abs(Number(l.qty) || 0);
            const p = Number(l.price) || 0;
            if (q > 0) {
                const res = applyTradeToState(fresh, act, l.asset, q, p, dateStr, timeStr, chargesCfg);
                if (!res.ok) {
                    fresh.logs.push(l);
                }
            }
        }
        else if (act === "FUNDS_IN" || act === "FUNDS_OUT") {
            const amt = Math.abs(Number(l.price) || Math.abs(Number(l.cashInOut)) || 0);
            const signed = act === "FUNDS_IN" ? amt : -amt;
            fresh.availableCash = Math.round((fresh.availableCash + signed) * 100) / 100;
            if (ts)
                fresh.lastActivity = ts;
            fresh.logs.push({
                date: dateStr,
                time: timeStr,
                exactDateTime: ts,
                action: act,
                asset: "CASH",
                qty: "",
                price: amt,
                grossValue: amt,
                brokerage: 0,
                cashInOut: signed,
                leftoverShares: "",
                runningCashBalance: fresh.availableCash,
                holdingDays: "",
                holdingTimeline: l.holdingTimeline || "Cash Ledger",
                detailedExplanation: l.detailedExplanation || `${act} ${formatINR(amt)}`,
            });
        }
        else if (act === "HOLDING_SCAN") {
            const q = Math.abs(Number(l.qty) || 0);
            const p = Number(l.price) || 0;
            if (q > 0 && p > 0) {
                let pos = fresh.holdings.find((h) => h.asset === l.asset);
                if (!pos) {
                    pos = {
                        asset: l.asset,
                        firstBuyDate: dateStr,
                        firstBuyTime: timeStr,
                        lastTradeDate: dateStr,
                        lastTradeTime: timeStr,
                        totalBought: q,
                        soldQty: 0,
                        leftoverShares: q,
                        avgBuyPrice: p,
                        investedCostBasis: Math.round(q * p * 100) / 100,
                        lots: [{ qty: q, buyPrice: p, buyDate: dateStr, buyTime: timeStr }],
                    };
                    fresh.holdings.push(pos);
                }
                else {
                    pos.lots.push({ qty: q, buyPrice: p, buyDate: dateStr, buyTime: timeStr });
                    pos.totalBought += q;
                    const tQty = pos.lots.reduce((a, b) => a + b.qty, 0);
                    const tCost = pos.lots.reduce((a, b) => a + b.qty * b.buyPrice, 0);
                    pos.leftoverShares = tQty;
                    pos.avgBuyPrice = tQty > 0 ? Math.round((tCost / tQty) * 100) / 100 : p;
                    pos.investedCostBasis = Math.round(tCost * 100) / 100;
                }
                fresh.logs.push({
                    ...l,
                    leftoverShares: pos.leftoverShares,
                    runningCashBalance: fresh.availableCash,
                });
            }
        }
        else if (act === "DIVIDEND") {
            const payout = Math.abs(Number(l.cashInOut) || Number(l.grossValue) || Number(l.price) || 0);
            fresh.availableCash = Math.round((fresh.availableCash + payout) * 100) / 100;
            fresh.realizedPnl = Math.round((fresh.realizedPnl + payout) * 100) / 100;
            if (ts)
                fresh.lastActivity = ts;
            fresh.logs.push({
                ...l,
                cashInOut: payout,
                runningCashBalance: fresh.availableCash,
            });
        }
        else if (act === "SPLIT" || act === "BONUS") {
            const pos = fresh.holdings.find((h) => h.asset === l.asset && h.leftoverShares > 0);
            const addedQty = Number(l.qty) || 0;
            if (pos && addedQty > 0) {
                const oldQ = pos.leftoverShares;
                const newQ = oldQ + addedQty;
                const factor = newQ / oldQ;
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
                    fresh.lastActivity = ts;
                fresh.logs.push({
                    ...l,
                    cashInOut: 0,
                    leftoverShares: newQ,
                    runningCashBalance: fresh.availableCash,
                });
            }
            else {
                fresh.logs.push(l);
            }
        }
        else {
            fresh.logs.push(l);
        }
    }
    recalculateClientSummary(fresh);
    cState.netCapitalFunded = fresh.netCapitalFunded;
    cState.availableCash = fresh.availableCash;
    cState.totalInvested = fresh.totalInvested;
    cState.realizedPnl = fresh.realizedPnl;
    cState.overallNetPnl = fresh.overallNetPnl;
    cState.totalSharesHeld = fresh.totalSharesHeld;
    cState.lastActivity = fresh.lastActivity;
    cState.holdings = fresh.holdings;
    cState.logs = fresh.logs;
    cState.dirty = true;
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
        let deletedAnyClient = false;
        for (const cmd of commands) {
            if (cmd.operation === "NONE")
                continue;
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
                        const emptyState = buildEmptyClientState(name);
                        emptyState.dirty = true;
                        clientMap.set(name, emptyState);
                        summaryLines.push(`Created ledger sheet for ${name}.`);
                    }
                }
            }
            else if (cmd.operation === "DELETE_CLIENT") {
                const c = getClient(cmd.client || "");
                if (!c)
                    return { ok: false, message: `Client "${cmd.client}" not found.` };
                const wsToDelete = sheets.items.find((s) => s.name === c.sheetName);
                if (wsToDelete) {
                    wsToDelete.delete();
                }
                clientMap.delete(c.sheetName);
                deletedAnyClient = true;
                summaryLines.push(`Deleted client sheet ${c.sheetName}.`);
            }
            else if (cmd.operation === "SET_BALANCE") {
                const c = getClient(cmd.client || "", true);
                const targetAmt = Math.abs(cmd.amount || 0);
                const explLower = (cmd.explanation || "").toLowerCase();
                const isInitial = cmd.balanceType === "INITIAL" ||
                    (!cmd.balanceType &&
                        (c.logs.length === 0 || /initial|opening|start|forgot|was\b|pehle|shuru/i.test(explLower)));
                if (isInitial) {
                    // Remove any previous SET_BALANCE adjustment or old opening entry so initial balance cleanly sits at start of ledger
                    c.logs = c.logs.filter((l) => !(l.asset === "CASH" &&
                        (l.holdingTimeline === "Opening Balance" ||
                            l.holdingTimeline === "Balance Adjustment" ||
                            /initial cash balance|opening cash balance|cash balance (set|updated)/i.test(l.detailedExplanation || ""))));
                    c.logs.unshift({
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
                        runningCashBalance: targetAmt,
                        holdingDays: "",
                        holdingTimeline: "Opening Balance",
                        detailedExplanation: "Initial cash balance",
                    });
                    rebuildClientStateFromLogs(c, chargesCfg);
                    if (c.availableCash < 0)
                        alerts.push(`Margin alert: ${c.sheetName} cash is ${formatINR(c.availableCash)}`);
                    summaryLines.push(c.logs.length > 1
                        ? `${c.sheetName}: Initial cash balance set to ${formatINR(targetAmt)}. After deducting existing trades, available cash left is ${formatINR(c.availableCash)}.`
                        : `${c.sheetName}: Initial cash balance set to ${formatINR(targetAmt)}.`);
                }
                else {
                    // Explicit CURRENT balance update right now (after existing trades)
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
                            holdingTimeline: "Balance Adjustment",
                            detailedExplanation: cmd.explanation || `Current cash balance set to ${formatINR(targetAmt)}`,
                        });
                    }
                    recalculateClientSummary(c);
                    if (c.availableCash < 0)
                        alerts.push(`Margin alert: ${c.sheetName} cash is ${formatINR(c.availableCash)}`);
                    summaryLines.push(`${c.sheetName}: Current cash balance updated to ${formatINR(c.availableCash)}.`);
                }
            }
            else if (cmd.operation === "TRANSFER") {
                const src = getClient(cmd.fromClient || "");
                if (!src)
                    return { ok: false, message: `Source client "${cmd.fromClient}" not found.` };
                const dst = getClient(cmd.toClient || "", true);
                const amt = Math.abs(cmd.amount || 0);
                if (amt <= 0)
                    return { ok: false, message: "Transfer amount must be greater than zero." };
                src.availableCash = Math.round((src.availableCash - amt) * 100) / 100;
                dst.availableCash = Math.round((dst.availableCash + amt) * 100) / 100;
                if (ts) {
                    src.lastActivity = ts;
                    dst.lastActivity = ts;
                }
                src.logs.push({
                    date: dateStr, time: timeStr, exactDateTime: ts,
                    action: "FUNDS_OUT", asset: "CASH", qty: "", price: amt, grossValue: amt, brokerage: 0,
                    cashInOut: -amt, leftoverShares: "", runningCashBalance: src.availableCash,
                    holdingDays: "", holdingTimeline: "Cash Transfer", detailedExplanation: `Transferred ${formatINR(amt)} to ${dst.sheetName}`,
                });
                dst.logs.push({
                    date: dateStr, time: timeStr, exactDateTime: ts,
                    action: "FUNDS_IN", asset: "CASH", qty: "", price: amt, grossValue: amt, brokerage: 0,
                    cashInOut: amt, leftoverShares: "", runningCashBalance: dst.availableCash,
                    holdingDays: "", holdingTimeline: "Cash Transfer", detailedExplanation: `Received ${formatINR(amt)} from ${src.sheetName}`,
                });
                recalculateClientSummary(src);
                recalculateClientSummary(dst);
                summaryLines.push(`Transferred ${formatINR(amt)} from ${src.sheetName} (Cash left: ${formatINR(src.availableCash)}) to ${dst.sheetName} (Cash left: ${formatINR(dst.availableCash)})`);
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
                        ? (c.logs.length === 0 ? "Opening cash deposit" : `Deposited ${formatINR(amt)}`)
                        : `Withdrew ${formatINR(amt)}`);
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
                    detailedExplanation: explanation,
                });
                recalculateClientSummary(c);
                if (c.availableCash < 0)
                    alerts.push(`Margin alert: ${c.sheetName} cash is ${formatINR(c.availableCash)}`);
                summaryLines.push(`${c.sheetName}: ${cmd.operation === "FUNDS_IN" ? "Deposited" : "Withdrew"} ${formatINR(amt)} (Cash left: ${formatINR(c.availableCash)})`);
            }
            else if (cmd.operation === "BUY" || cmd.operation === "SELL") {
                const allocs = cmd.allocations && cmd.allocations.length > 0
                    ? cmd.allocations
                    : (cmd.client ? [{ client: cmd.client, qty: cmd.qty || 0, totalAmount: cmd.totalAmount, sellMode: cmd.sellMode, sellFraction: cmd.sellFraction, fromBuyPrice: cmd.fromBuyPrice }] : []);
                if (allocs.length === 0)
                    return { ok: false, message: "Please specify which client executed the trade." };
                for (const alloc of allocs) {
                    const c = getClient(alloc.client, cmd.operation === "BUY");
                    if (!c)
                        return { ok: false, message: `Client "${alloc.client}" not found.` };
                    const asset = resolveAsset(cmd.asset, c);
                    if (!asset)
                        return { ok: false, message: "Could not determine the stock or instrument name." };
                    let tradeQty = Math.abs(alloc.qty || cmd.qty || 0);
                    if (cmd.operation === "SELL" && tradeQty <= 0) {
                        const pos = c.holdings.find((h) => h.asset === asset);
                        const avail = pos ? pos.leftoverShares : 0;
                        const sMode = alloc.sellMode || cmd.sellMode;
                        const sFrac = alloc.sellFraction || cmd.sellFraction;
                        if (sMode === "ALL")
                            tradeQty = avail;
                        else if (sMode === "HALF")
                            tradeQty = Math.max(1, Math.floor(avail / 2));
                        else if (sFrac && sFrac > 0 && sFrac <= 1)
                            tradeQty = Math.max(1, Math.floor(avail * sFrac));
                    }
                    if (tradeQty <= 0)
                        return { ok: false, message: `${c.sheetName} has 0 available shares of ${asset} or quantity was not specified.` };
                    let unitPrice = cmd.price || 0;
                    const totalAmt = alloc.totalAmount || cmd.totalAmount || 0;
                    if (unitPrice <= 0 && totalAmt > 0) {
                        unitPrice = Math.round((totalAmt / tradeQty) * 100) / 100;
                    }
                    const fromBuyPrice = alloc.fromBuyPrice || cmd.fromBuyPrice;
                    const res = applyTradeToState(c, cmd.operation, asset, tradeQty, unitPrice, dateStr, timeStr, chargesCfg, fromBuyPrice);
                    if (!res.ok)
                        return { ok: false, message: res.summary };
                    summaryLines.push(res.summary);
                    if (res.alert)
                        alerts.push(res.alert);
                }
            }
            else if (cmd.operation === "EDIT_LAST_TX") {
                const c = getClient(cmd.client || "");
                if (!c || c.logs.length === 0)
                    return { ok: false, message: `No transactions found to edit for "${cmd.client}".` };
                let idx = c.logs.length - 1;
                if (cmd.asset) {
                    const normAsset = normalizeAssetName(cmd.asset, knownAssets);
                    for (let j = c.logs.length - 1; j >= 0; j--) {
                        if (c.logs[j].asset === normAsset) {
                            idx = j;
                            break;
                        }
                    }
                }
                const targetLog = c.logs[idx];
                if (cmd.asset)
                    targetLog.asset = normalizeAssetName(cmd.asset, knownAssets);
                if (cmd.qty && cmd.qty > 0)
                    targetLog.qty = cmd.qty;
                if (cmd.price && cmd.price > 0)
                    targetLog.price = cmd.price;
                if (cmd.amount && cmd.amount > 0) {
                    if (targetLog.action === "FUNDS_IN" || targetLog.action === "FUNDS_OUT") {
                        targetLog.price = cmd.amount;
                    }
                    else if (Number(targetLog.qty) > 0) {
                        targetLog.price = Math.round((cmd.amount / Number(targetLog.qty)) * 100) / 100;
                    }
                }
                if (dateStr)
                    targetLog.date = dateStr;
                if (timeStr)
                    targetLog.time = timeStr;
                rebuildClientStateFromLogs(c, chargesCfg);
                summaryLines.push(`${c.sheetName}: Updated entry and recalculated balance (${formatINR(c.availableCash)}).`);
            }
            else if (cmd.operation === "DELETE_LAST_TX") {
                const c = getClient(cmd.client || "");
                if (!c || c.logs.length === 0)
                    return { ok: false, message: `No transactions found to remove for "${cmd.client}".` };
                const removed = c.logs.pop();
                rebuildClientStateFromLogs(c, chargesCfg);
                summaryLines.push(`${c.sheetName}: Removed ${removed.action} (${removed.asset}) and recalculated cash (${formatINR(c.availableCash)}).`);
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
                        cashInOut: 0,
                        leftoverShares: pos.leftoverShares,
                        runningCashBalance: c.availableCash,
                        holdingDays: dateStr ? 0 : "",
                        holdingTimeline: dateStr ? `Scanned Lot (${dateStr})` : "Scanned Lot",
                        detailedExplanation: `Scanned holding: ${qty} ${asset} @ Avg ${formatINR(buyPrice)}.`,
                    });
                    summaryLines.push(`• ${asset}: ${qty} shares @ Avg ${formatINR(buyPrice)}`);
                }
                recalculateClientSummary(c);
                summaryLines.unshift(`Scanned Portfolio into ${c.sheetName} (${holdingsList.length} holdings):`);
            }
            else if (cmd.operation === "STATEMENT") {
                const c = getClient(cmd.client || "");
                if (!c)
                    return { ok: false, message: `Client "${cmd.client}" not found.` };
                statementClientTarget = c.sheetName;
                summaryLines.push(`${c.sheetName} Summary — Available Cash: ${formatINR(c.availableCash)} | Capital Deployed: ${formatINR(c.totalInvested)} | Realized P&L: ${formatINR(c.realizedPnl)} | Total Equity: ${formatINR(c.overallNetPnl)}`);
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
                    summaryLines.push(`${c.sheetName}: Dividend on ${asset} (+${formatINR(payout)})`);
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
                    summaryLines.push(`${c.sheetName}: ${cmd.operation} on ${asset} (${oldQ} -> ${newQ} shares)`);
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
                        message: `${c.sheetName} — Available Cash: ${formatINR(c.availableCash)} | Capital Deployed: ${formatINR(c.totalInvested)} | Realized P&L: ${formatINR(c.realizedPnl)} | Total Equity: ${formatINR(c.overallNetPnl)}\n` +
                            (active.length ? active.map((h) => `• ${h.asset}: ${h.leftoverShares} left @ Avg ${formatINR(h.avgBuyPrice)}`).join("\n") : "No active stock holdings."),
                    };
                }
                return {
                    ok: true,
                    message: clients.length
                        ? clients.map((c) => `• ${c.sheetName}: Available Cash ${formatINR(c.availableCash)} | Capital Deployed ${formatINR(c.totalInvested)} | Realized P&L ${formatINR(c.realizedPnl)} | Equity ${formatINR(c.overallNetPnl)}`).join("\n")
                        : "No client sheets created yet.",
                };
            }
        }
        // Commit all dirty sheets + Master_Overview in batched sync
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
        if (createdMaster || anyClientDirty || deletedAnyClient || newlyCreatedSheets.size > 0) {
            writeMasterOverviewBatched(masterSheet, allClients, supportsProtection, supportsAutofit, lockFormulas, true);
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
            if (createdMaster || anyClientDirty || deletedAnyClient || newlyCreatedSheets.size > 0) {
                await updateMasterChartAsync(context, masterSheet, allClients.length);
            }
        }
        finally {
            setTimeout(() => { isSyncingFromCode = false; }, 300);
        }
        return { ok: true, message: [...summaryLines, ...alerts].join("\n") || "Done." };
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
        const masterSheet = sheets.items.find((s) => s.name === MASTER_SHEET_NAME);
        for (const [name, st] of prevMap.entries()) {
            const ws = sheets.items.find((s) => s.name === name);
            if (ws)
                writeClientSheetBatched(ws, st, supportsProtection, supportsAutofit, lockFormulas, chargesCfg);
        }
        const allClients = Array.from(prevMap.values());
        if (masterSheet)
            writeMasterOverviewBatched(masterSheet, allClients, supportsProtection, supportsAutofit, lockFormulas, true);
        await context.sync();
        if (masterSheet)
            await updateMasterChartAsync(context, masterSheet, allClients.length);
        return { ok: true, message: "Reverted last action across all client ledgers." };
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
        const defaultSheet1 = sheets.items.find((s) => s.name.toLowerCase() === "sheet1");
        let masterSheet = sheets.items.find((s) => s.name === MASTER_SHEET_NAME);
        if (!masterSheet) {
            if (defaultSheet1) {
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
                rebuildClientStateFromLogs(st, chargesCfg);
                allClients.push(st);
                writeClientSheetBatched(s, st, supportsProtection, supportsAutofit, lockFormulas, chargesCfg);
            }
        }
        writeMasterOverviewBatched(masterSheet, allClients, supportsProtection, supportsAutofit, lockFormulas, true);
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
        try {
            masterSheet.activate();
        }
        catch {
            // ignore
        }
        isSyncingFromCode = true;
        try {
            await context.sync();
            await updateMasterChartAsync(context, masterSheet, allClients.length);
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
                rebuildClientStateFromLogs(st, chargesCfg);
                allClients.push(st);
                writeClientSheetBatched(s, st, supportsProtection, supportsAutofit, lockFormulas, chargesCfg);
            }
        }
        if (masterSheet) {
            writeMasterOverviewBatched(masterSheet, allClients, supportsProtection, supportsAutofit, lockFormulas, true);
        }
        isSyncingFromCode = true;
        try {
            await context.sync();
            if (masterSheet)
                await updateMasterChartAsync(context, masterSheet, allClients.length);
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
            `*KhataFolio — ${st.sheetName} Passbook Statement*`,
            `Net Capital Funded: ${formatINR(st.netCapitalFunded)}`,
            `Available Cash to Invest: ${formatINR(st.availableCash)}`,
            `Capital Deployed in Holdings: ${formatINR(st.totalInvested)}`,
            `Realized Profit / Loss: ${formatINR(st.realizedPnl)}`,
            `Total Account Equity (at Cost): ${formatINR(st.overallNetPnl)}`,
            "",
            `*Active Stock Holdings (${active.length}):*`,
            ...(active.length
                ? active.map((h) => `• ${h.asset}: ${h.leftoverShares} shares (Capital Deployed: ${formatINR(h.investedCostBasis)} @ Avg ${formatINR(h.avgBuyPrice)})`)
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
function formatClockTime(isoStr) {
    const d = isoStr ? new Date(isoStr) : new Date();
    if (isNaN(d.getTime()))
        return "";
    return d.toLocaleTimeString("en-IN", { hour: "2-digit", minute: "2-digit" });
}
function formatHistoryDateGroup(isoStr) {
    const d = isoStr ? new Date(isoStr) : new Date();
    if (isNaN(d.getTime()))
        return "Earlier";
    const now = new Date();
    const todayStr = now.toDateString();
    const yesterday = new Date(now);
    yesterday.setDate(now.getDate() - 1);
    if (d.toDateString() === todayStr)
        return "Today";
    if (d.toDateString() === yesterday.toDateString())
        return "Yesterday";
    return formatDateToDisplay(d);
}
function renderFormattedText(container, rawText) {
    const text = String(rawText || "");
    const lines = text.split("\n");
    lines.forEach((line, lineIdx) => {
        if (lineIdx > 0)
            container.appendChild(document.createElement("br"));
        const tokenRegex = /(\*\*[^*]+\*\*|`[^`]+`)/g;
        let lastIndex = 0;
        let match;
        while ((match = tokenRegex.exec(line)) !== null) {
            if (match.index > lastIndex) {
                container.appendChild(document.createTextNode(line.slice(lastIndex, match.index)));
            }
            const token = match[0];
            if (token.startsWith("**") && token.endsWith("**")) {
                const strong = document.createElement("strong");
                strong.textContent = token.slice(2, -2);
                container.appendChild(strong);
            }
            else if (token.startsWith("`") && token.endsWith("`")) {
                const code = document.createElement("code");
                code.textContent = token.slice(1, -1);
                container.appendChild(code);
            }
            lastIndex = tokenRegex.lastIndex;
        }
        if (lastIndex < line.length) {
            container.appendChild(document.createTextNode(line.slice(lastIndex)));
        }
    });
}
function appendMessage(kind, text, title, options = {}) {
    const feed = document.getElementById("chat-feed");
    if (!feed)
        return;
    const ts = options.ts || new Date().toISOString();
    if (!options.skipRecord) {
        recordChatHistoryEntry(kind, text, title);
    }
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
    renderFormattedText(bodyEl, text);
    card.appendChild(bodyEl);
    const metaEl = document.createElement("div");
    metaEl.className = "msg-meta";
    if (kind !== "user") {
        const copyBtn = document.createElement("button");
        copyBtn.type = "button";
        copyBtn.className = "msg-copy-btn";
        copyBtn.textContent = "Copy";
        copyBtn.addEventListener("click", async () => {
            try {
                await navigator.clipboard?.writeText(String(text || ""));
                copyBtn.textContent = "Copied";
                setTimeout(() => { copyBtn.textContent = "Copy"; }, 1400);
            }
            catch {
                // ignore
            }
        });
        metaEl.appendChild(copyBtn);
    }
    const timeEl = document.createElement("span");
    timeEl.className = "msg-time";
    timeEl.textContent = formatClockTime(ts);
    metaEl.appendChild(timeEl);
    card.appendChild(metaEl);
    feed.appendChild(card);
    feed.scrollTop = feed.scrollHeight;
    if (!options.skipRefresh) {
        refreshHistoryIndicators();
    }
}
function appendLoadingMessage(text = "Updating ledger…") {
    const feed = document.getElementById("chat-feed");
    if (!feed)
        return null;
    const el = document.createElement("div");
    el.className = "msg-loading";
    const dot = document.createElement("span");
    dot.className = "loading-dot";
    const label = document.createElement("span");
    label.textContent = text;
    el.appendChild(dot);
    el.appendChild(label);
    feed.appendChild(el);
    feed.scrollTop = feed.scrollHeight;
    return el;
}
function autoResizeTextarea(textarea) {
    if (!textarea)
        return;
    textarea.style.height = "auto";
    textarea.style.height = `${Math.min(textarea.scrollHeight, 88)}px`;
}
function refreshHistoryIndicators() {
    const hist = loadChatHistory();
    const inlineBtn = document.getElementById("btn-show-history-inline");
    const inlineLabel = document.getElementById("history-inline-label");
    if (inlineBtn && inlineLabel) {
        inlineBtn.classList.toggle("hidden", hist.length === 0);
        inlineLabel.textContent = `Show History (${hist.length})`;
    }
    const subtitle = document.getElementById("history-sync-subtitle");
    if (subtitle) {
        subtitle.textContent = hist.length > 0
            ? `${hist.length} message${hist.length === 1 ? "" : "s"} synced across sessions & workbook`
            : "Synced across sessions & workbook";
    }
}
function renderMemoryPreview() {
    const container = document.getElementById("memory-preview-list");
    if (!container)
        return;
    const p = getUserProfile();
    container.textContent = "";
    const pills = [];
    for (const [alias, target] of Object.entries(p.clientAliases)) {
        pills.push(`Client alias: "${alias}" → ${target}`);
    }
    for (const [alias, target] of Object.entries(p.assetAliases)) {
        pills.push(`Stock shorthand: "${alias}" → ${target}`);
    }
    for (const note of p.workflowNotes) {
        pills.push(note);
    }
    if (pills.length === 0) {
        const empty = document.createElement("div");
        empty.className = "memory-empty";
        empty.textContent = "No saved shorthands yet. Nicknames and preferences you mention will appear here.";
        container.appendChild(empty);
        return;
    }
    for (const text of pills.slice(-8).reverse()) {
        const item = document.createElement("div");
        item.className = "memory-pill";
        item.textContent = text;
        container.appendChild(item);
    }
}
function renderHistoryDrawer(filterQuery = "") {
    const listEl = document.getElementById("history-list");
    if (!listEl)
        return;
    refreshHistoryIndicators();
    const allItems = loadChatHistory();
    const q = filterQuery.trim().toLowerCase();
    const filtered = q
        ? allItems.filter((m) => String(m.text || "").toLowerCase().includes(q) || String(m.title || "").toLowerCase().includes(q))
        : allItems;
    listEl.textContent = "";
    if (filtered.length === 0) {
        const empty = document.createElement("div");
        empty.className = "history-empty";
        empty.textContent = q ? `No history matching "${filterQuery}".` : "No synced chat history yet. Start a conversation below!";
        listEl.appendChild(empty);
        return;
    }
    const groups = new Map();
    for (const item of filtered.slice().reverse()) {
        const label = formatHistoryDateGroup(item.ts);
        if (!groups.has(label))
            groups.set(label, []);
        groups.get(label).push(item);
    }
    for (const [dateLabel, entries] of groups.entries()) {
        const groupEl = document.createElement("div");
        groupEl.className = "history-date-group";
        const heading = document.createElement("div");
        heading.className = "history-date-label";
        heading.textContent = dateLabel;
        groupEl.appendChild(heading);
        for (const entry of entries) {
            const card = document.createElement("div");
            card.className = `history-item history-item-${entry.kind || "ai"}`;
            const header = document.createElement("div");
            header.className = "history-item-header";
            const roleTag = document.createElement("span");
            roleTag.className = "history-role-tag";
            roleTag.textContent = entry.kind === "user"
                ? "You"
                : entry.kind === "success"
                    ? (entry.title || "Ledger")
                    : entry.kind === "error"
                        ? (entry.title || "Error")
                        : (entry.title || "KhataFolio");
            const timeTag = document.createElement("span");
            timeTag.className = "history-item-time";
            timeTag.textContent = formatClockTime(entry.ts);
            header.appendChild(roleTag);
            header.appendChild(timeTag);
            const body = document.createElement("div");
            body.className = "history-item-text";
            body.textContent = entry.text;
            card.appendChild(header);
            card.appendChild(body);
            groupEl.appendChild(card);
        }
        listEl.appendChild(groupEl);
    }
}
function restoreHistoryToFeed() {
    const feed = document.getElementById("chat-feed");
    if (!feed)
        return;
    feed.querySelectorAll(".msg").forEach((el) => el.remove());
    const items = loadChatHistory();
    for (const item of items) {
        appendMessage(item.kind || "ai", item.text || "", item.title || "", {
            skipRecord: true,
            skipRefresh: true,
            ts: item.ts,
        });
    }
    refreshHistoryIndicators();
}
function refreshStatusBadges() {
    const keyBadge = document.getElementById("status-key");
    const { key, sessionOnly } = getStoredApiKey();
    if (keyBadge) {
        keyBadge.textContent = key ? (sessionOnly ? "Key Ready (Session)" : "Key Ready (Vault)") : "API Key Needed";
        keyBadge.className = `status-pill ${key ? "status-ok" : "status-warn"}`;
    }
    const lockBtn = document.getElementById("btn-toggle-lock");
    const locked = isLockFormulasEnabled();
    if (lockBtn) {
        lockBtn.classList.toggle("active", locked);
        lockBtn.setAttribute("aria-pressed", String(locked));
    }
    const ttsBtn = document.getElementById("btn-toggle-tts");
    const ttsOn = isTtsEnabled();
    if (ttsBtn) {
        ttsBtn.classList.toggle("active", ttsOn);
        ttsBtn.setAttribute("aria-pressed", String(ttsOn));
    }
    const undoBtn = document.getElementById("btn-undo");
    if (undoBtn)
        undoBtn.disabled = undoStack.length === 0;
    const mode = getLangMode();
    const langLabel = document.getElementById("lang-pill-label");
    if (langLabel)
        langLabel.textContent = LANG_LABELS[mode] || "Auto";
    const selectLang = document.getElementById("select-lang-mode");
    if (selectLang)
        selectLang.value = mode;
    refreshHistoryIndicators();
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
    recognition.interimResults = false;
    let listening = false;
    const defaultPlaceholder = textarea.placeholder;
    micBtn.addEventListener("click", () => {
        if (listening) {
            recognition.stop();
            return;
        }
        const mode = getLangMode();
        recognition.lang = mode === "en" ? "en-IN" : "hi-IN";
        listening = true;
        micBtn.classList.add("listening");
        textarea.placeholder = mode === "en"
            ? "Listening (English)…"
            : mode === "hi"
                ? "सुन रहा हूँ (हिन्दी)…"
                : "Listening (Hindi / Hinglish / EN)…";
        recognition.start();
    });
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    recognition.onresult = (event) => {
        const transcript = event?.results?.[0]?.[0]?.transcript || "";
        if (transcript) {
            textarea.value = textarea.value ? `${textarea.value} ${transcript}` : transcript;
            autoResizeTextarea(textarea);
            textarea.focus();
        }
    };
    recognition.onend = () => {
        listening = false;
        micBtn.classList.remove("listening");
        textarea.placeholder = defaultPlaceholder;
    };
    recognition.onerror = () => {
        listening = false;
        micBtn.classList.remove("listening");
        textarea.placeholder = defaultPlaceholder;
    };
}
Office.onReady((info) => {
    const excelBadge = document.getElementById("status-excel");
    if (excelBadge) {
        excelBadge.textContent = info.host === Office.HostType.Excel ? "Excel Connected" : "Preview Mode";
        excelBadge.className = `status-pill ${info.host === Office.HostType.Excel ? "status-ok" : "status-err"}`;
    }
    const settingsDrawer = document.getElementById("settings-drawer");
    const historyDrawer = document.getElementById("history-drawer");
    const csvDrawer = document.getElementById("csv-drawer");
    const inputKey = document.getElementById("input-api-key");
    const chkSession = document.getElementById("chk-session-only");
    const inputBrok = document.getElementById("input-brok-pct");
    const inputStt = document.getElementById("input-stt-pct");
    const inputOther = document.getElementById("input-other-pct");
    const inputCommand = document.getElementById("input-command");
    const btnSend = document.getElementById("btn-send");
    const historySearchInput = document.getElementById("input-history-search");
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
    renderMemoryPreview();
    void refreshClientDropdown();
    void registerExcelAutoSyncListeners();
    if (info.host === Office.HostType.Excel) {
        void autoInitializeWorkbookOnLoad().then(async () => {
            const merged = await loadAndMergeWorkbookSettingsState();
            if (merged) {
                refreshStatusBadges();
                renderMemoryPreview();
            }
            void refreshClientDropdown();
        });
    }
    const logoImg = document.getElementById("kf-logo-img");
    logoImg?.addEventListener("error", () => {
        if (logoImg.getAttribute("src") !== "kf-icon-32.png") {
            logoImg.setAttribute("src", "kf-icon-32.png");
        }
    });
    // Image Attachment & Scanner Handler
    btnAttachImg?.addEventListener("click", () => {
        inputImgFile?.click();
    });
    inputImgFile?.addEventListener("change", () => {
        const file = inputImgFile.files?.[0];
        if (!file)
            return;
        const allowedTypes = new Set(["image/png", "image/jpeg", "image/webp", "image/gif"]);
        if (file.type && !allowedTypes.has(file.type)) {
            inputImgFile.value = "";
            return appendMessage("error", "Unsupported image format. Please attach PNG, JPG, or WebP.");
        }
        if (file.size > 8 * 1024 * 1024) {
            inputImgFile.value = "";
            return appendMessage("error", "Screenshot is larger than 8 MB. Please upload a smaller image.");
        }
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
    const btnToggleSettings = document.getElementById("btn-toggle-settings");
    const btnToggleHistory = document.getElementById("btn-toggle-history");
    const setSettingsOpen = (open) => {
        csvDrawer?.classList.add("hidden");
        if (open) {
            historyDrawer?.classList.add("hidden");
            btnToggleHistory?.setAttribute("aria-expanded", "false");
            btnToggleHistory?.classList.remove("active");
            renderMemoryPreview();
        }
        settingsDrawer?.classList.toggle("hidden", !open);
        btnToggleSettings?.setAttribute("aria-expanded", String(open));
        btnToggleSettings?.classList.toggle("active", open);
    };
    const setHistoryOpen = (open) => {
        csvDrawer?.classList.add("hidden");
        if (open) {
            settingsDrawer?.classList.add("hidden");
            btnToggleSettings?.setAttribute("aria-expanded", "false");
            btnToggleSettings?.classList.remove("active");
            renderHistoryDrawer(historySearchInput?.value || "");
        }
        historyDrawer?.classList.toggle("hidden", !open);
        btnToggleHistory?.setAttribute("aria-expanded", String(open));
        btnToggleHistory?.classList.toggle("active", open);
    };
    btnToggleSettings?.addEventListener("click", () => {
        const isCurrentlyHidden = settingsDrawer?.classList.contains("hidden") ?? true;
        setSettingsOpen(isCurrentlyHidden);
    });
    btnToggleHistory?.addEventListener("click", () => {
        const isCurrentlyHidden = historyDrawer?.classList.contains("hidden") ?? true;
        setHistoryOpen(isCurrentlyHidden);
    });
    document.getElementById("btn-show-history-inline")?.addEventListener("click", () => setHistoryOpen(true));
    document.getElementById("btn-close-settings")?.addEventListener("click", () => setSettingsOpen(false));
    document.getElementById("btn-close-history")?.addEventListener("click", () => setHistoryOpen(false));
    document.addEventListener("keydown", (e) => {
        if (e.key === "Escape") {
            if (settingsDrawer && !settingsDrawer.classList.contains("hidden"))
                setSettingsOpen(false);
            if (historyDrawer && !historyDrawer.classList.contains("hidden"))
                setHistoryOpen(false);
        }
    });
    historySearchInput?.addEventListener("input", () => {
        renderHistoryDrawer(historySearchInput.value);
    });
    document.getElementById("btn-restore-history")?.addEventListener("click", () => {
        restoreHistoryToFeed();
        setHistoryOpen(false);
    });
    document.getElementById("btn-clear-history")?.addEventListener("click", () => {
        saveChatHistory([]);
        void syncStateToWorkbookSettings();
        renderHistoryDrawer("");
        if (historySearchInput)
            historySearchInput.value = "";
        document.getElementById("chat-feed")?.querySelectorAll(".msg").forEach((el) => el.remove());
        refreshHistoryIndicators();
    });
    document.getElementById("btn-lang-mode")?.addEventListener("click", () => {
        const next = cycleLangMode();
        refreshStatusBadges();
        const label = LANG_LABELS[next] || next;
        appendMessage("ai", `Voice & reply language set to **${label}**.`, "Language", { skipRecord: true });
    });
    document.getElementById("select-lang-mode")?.addEventListener("change", (e) => {
        const target = e.target;
        setLangMode(target.value);
        refreshStatusBadges();
    });
    document.getElementById("btn-clear-memory")?.addEventListener("click", () => {
        clearUserProfile();
        void syncStateToWorkbookSettings();
        renderMemoryPreview();
        refreshStatusBadges();
        appendMessage("ai", "Saved shorthands and preferences cleared.", "Preferences Reset");
    });
    document.getElementById("btn-open-csv")?.addEventListener("click", () => {
        setSettingsOpen(false);
        csvDrawer?.classList.toggle("hidden");
    });
    document.getElementById("btn-close-csv")?.addEventListener("click", () => csvDrawer?.classList.add("hidden"));
    document.getElementById("btn-save-key")?.addEventListener("click", () => {
        const val = inputKey?.value.trim() || "";
        if (!val)
            return appendMessage("error", "Please paste a valid Google AI Studio API key.");
        saveApiKey(val, Boolean(chkSession?.checked));
        refreshStatusBadges();
        setSettingsOpen(false);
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
        setSettingsOpen(false);
        appendMessage("success", "Brokerage & charges saved.");
    });
    document.getElementById("btn-toggle-tts")?.addEventListener("click", () => {
        setTtsEnabled(!isTtsEnabled());
        refreshStatusBadges();
        appendMessage("ai", `Voice Readback: **${isTtsEnabled() ? "ON" : "OFF"}**`, undefined, { skipRecord: true });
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
    const csvFileLabel = document.getElementById("csv-file-label");
    csvFileInput?.addEventListener("change", () => {
        const file = csvFileInput.files?.[0];
        if (!file || !csvTextarea)
            return;
        if (csvFileLabel)
            csvFileLabel.textContent = file.name;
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
        setSettingsOpen(false);
        try {
            const res = await executeCommandBatch(cmds);
            trackOperationWorkflow(cmds);
            void syncStateToWorkbookSettings();
            refreshStatusBadges();
            renderMemoryPreview();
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
                autoResizeTextarea(inputCommand);
                inputCommand.focus();
            }
        });
    });
    inputCommand?.addEventListener("input", () => autoResizeTextarea(inputCommand));
    if (inputCommand)
        setupVoiceInput(inputCommand);
    const handleSend = async () => {
        if (!inputCommand || !btnSend)
            return;
        const raw = inputCommand.value.trim();
        if (!raw && !attachedImageBase64)
            return;
        if (raw.length > 12000) {
            return appendMessage("error", "Message is too long (max 12,000 characters). Please split into smaller batches.");
        }
        const { key } = getStoredApiKey();
        if (!key) {
            setSettingsOpen(true);
            return appendMessage("error", "Please add your Google AI Studio API key in Settings first.");
        }
        const currentImg = attachedImageBase64;
        const currentMime = attachedImageMime;
        appendMessage("user", raw || "Portfolio Screenshot Attached");
        inputCommand.value = "";
        autoResizeTextarea(inputCommand);
        attachedImageBase64 = null;
        attachedImageMime = null;
        if (inputImgFile)
            inputImgFile.value = "";
        imgPreviewBar?.classList.add("hidden");
        btnSend.disabled = true;
        const loadingEl = appendLoadingMessage(currentImg ? "Scanning screenshot…" : "Updating ledger…");
        try {
            const agent = await parseCommandWithGemini(raw, key, currentImg, currentMime);
            loadingEl?.remove();
            const cmds = (agent.operations || []).filter((c) => c && c.operation && c.operation !== "NONE");
            if (cmds.length === 0) {
                const aiText = agent.reply || "How can I help with your client ledgers today?";
                appendMessage("ai", aiText);
                speakFeedback(aiText);
            }
            else {
                const res = await executeCommandBatch(cmds);
                if (res.ok) {
                    trackOperationWorkflow(cmds);
                    void syncStateToWorkbookSettings();
                }
                refreshStatusBadges();
                renderMemoryPreview();
                void refreshClientDropdown();
                if (res.ok) {
                    const combined = agent.reply && res.message && !res.message.includes(agent.reply)
                        ? `${agent.reply}\n\n${res.message}`
                        : agent.reply || res.message;
                    appendMessage("success", combined);
                    speakFeedback(agent.reply || res.message);
                }
                else {
                    appendMessage("error", res.message, "Could not complete request");
                    speakFeedback(res.message);
                }
            }
        }
        catch (err) {
            loadingEl?.remove();
            appendMessage("error", err.message, "Error");
        }
        finally {
            loadingEl?.remove();
            refreshStatusBadges();
            renderMemoryPreview();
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
