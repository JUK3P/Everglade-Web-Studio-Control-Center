/* Everglade Web Studio - Revenue Tracker (Firebase Auth + Firestore) */

const FIREBASE_CONFIG = {
    apiKey: "AIzaSyAfgVjED5cDZFttjZXzgC5d6-c_BtaqnKI",
    authDomain: "everglade-client-portal.firebaseapp.com",
    projectId: "everglade-client-portal",
    storageBucket: "everglade-client-portal.firebasestorage.app",
    messagingSenderId: "917902138649",
    appId: "1:917902138649:web:07bb59c1bbdb084cd6b988"
};

const SDK = "https://www.gstatic.com/firebasejs/10.12.5";
const HELPER_EMAIL = "julian.kepner@icloud.com";
const OLD_STORAGE_KEY = "evergladeMoneyGoals";
const COLLECTION = "revenue";
const MAX_AMOUNT = 1000000000;
const EMAIL_RE = /^\S+@\S+\.\S+$/;
const DATE_RE = /^\d{4}-\d{2}-\d{2}$/;

const ENTRY_TYPES = [
    { id: "income", label: "Income" },
    { id: "expense", label: "Expense" }
];
const INCOME_CATEGORIES = ["Project payment", "Care plan", "Deposit", "Other"];
const EXPENSE_CATEGORIES = ["Software", "Domain", "Hosting", "Equipment", "Contractor", "Other"];
const RECURRING_INTERVALS = [
    { id: "monthly", label: "Monthly", months: 1 },
    { id: "quarterly", label: "Quarterly", months: 3 },
    { id: "yearly", label: "Yearly", months: 12 }
];

const $ = (id) => document.getElementById(id);

const loadingView = $("loading-view");
const loginView = $("login-view");
const appView = $("app-view");
const loginForm = $("login-form");
const emailInput = $("rt-email");
const passInput = $("rt-password");
const loginBtn = loginForm ? loginForm.querySelector('button[type="submit"]') : null;
const statusEl = $("login-status");
const forgotBtn = $("forgot-link");
const signOutBtn = $("sign-out");

const listEl = $("goals-list");
const emptyEl = $("goals-empty");
const countEl = $("goal-count");
const totalEl = $("goal-total");
const savedTotalEl = $("goal-saved-total");
const savingsChartEl = $("savings-chart");
const formEl = $("goal-form");
const nameInput = $("goal-name");
const amountInput = $("goal-amount");
const errorEl = $("form-error");
const listErrorEl = $("list-error");
const addBtn = formEl ? formEl.querySelector('button[type="submit"]') : null;
const deleteModal = $("delete-modal");
const deleteModalTitleEl = $("delete-modal-title");
const deleteModalTextEl = $("delete-modal-text");
const deleteCancelBtn = $("delete-cancel");
const deleteConfirmBtn = $("delete-confirm");
const warnModal = $("saved-warning-modal");
const warnTitleEl = $("saved-warning-title");
const warnTextEl = $("saved-warning-text");
const warnCancelBtn = $("saved-warning-cancel");
const warnConfirmBtn = $("saved-warning-confirm");
const moneyModal = $("money-modal");
const moneyForm = $("money-form");
const moneyEyebrowEl = $("money-modal-eyebrow");
const moneyTitleEl = $("money-modal-title");
const moneyTextEl = $("money-modal-text");
const moneyInput = $("money-amount");
const moneyErrorEl = $("money-error");
const moneyCancelBtn = $("money-cancel");
const moneySubmitBtn = $("money-submit");
const moneyAddIcon = $("money-icon-add");
const moneyTakeIcon = $("money-icon-take");

const finMonthEl = $("fin-month");
const finStatsEl = $("fin-stats");
const finChartEl = $("fin-chart");
const financeStatusEl = $("finance-status");
const exportEntriesBtn = $("export-entries");
const taxForm = $("tax-form");
const taxRateInput = $("tax-rate");
const taxErrorEl = $("tax-error");
const entryForm = $("entry-form");
const entryFormTitleEl = $("entry-form-title");
const entryTypeEl = $("entry-type");
const entryDateEl = $("entry-date");
const entryLabelEl = $("entry-label");
const entryCategoryEl = $("entry-category");
const entryAmountEl = $("entry-amount");
const entryRecurringEl = $("entry-recurring");
const entryRecurringField = $("entry-recurring-field");
const entryIntervalEl = $("entry-interval");
const entryIntervalField = $("entry-interval-field");
const entryNextDateEl = $("entry-nextdate");
const entryNextDateField = $("entry-nextdate-field");
const entryCancelBtn = $("entry-cancel");
const entrySubmitBtn = $("entry-submit");
const entryErrorEl = $("entry-error");
const entriesListEl = $("entries-list");
const entriesEmptyEl = $("entries-empty");
const entriesSummaryEl = $("entries-summary");
const entriesErrorEl = $("entries-error");
const recurringListEl = $("recurring-list");
const recurringEmptyEl = $("recurring-empty");
const recurringSummaryEl = $("recurring-summary");
const entryDeleteModal = $("entry-delete-modal");
const entryDeleteTitleEl = $("entry-delete-title");
const entryDeleteTextEl = $("entry-delete-text");
const entryDeleteCancelBtn = $("entry-delete-cancel");
const entryDeleteConfirmBtn = $("entry-delete-confirm");

let goals = [];
let editingId = null;
let currentUid = null;
let saving = false;
let liveListenerStop = null;
let queuedCloudGoals = null;
let pendingDeleteId = null;
let pendingDeleteResolve = null;
let pendingDeleteReturnFocus = null;
let warnGoalId = null;
let warnResolve = null;
let warnReturnFocus = null;
let moneyMode = "add";
let moneyGoalId = null;
let moneyReturnFocus = null;
let savingsLog = [];
let entries = [];
let taxRate = 25;
let monthFilter = "this";
let editingEntryId = null;
let entrySaving = false;
let pendingEntryDeleteId = null;
let pendingEntryDeleteResolve = null;
let pendingEntryDeleteReturnFocus = null;
let financeStatusTimer = null;

/* ---------- small helpers ---------- */

function makeId() {
    return Date.now().toString(36) + "-" + Math.random().toString(36).slice(2, 8);
}

function parseAmount(value) {
    const n = Number(String(value).replace(/[$,\s]/g, ""));
    if (!isFinite(n) || n <= 0 || n > MAX_AMOUNT) return null;
    return Math.round(n * 100) / 100;
}

function formatMoney(amount) {
    const whole = Math.abs(amount - Math.round(amount)) < 0.005;
    try {
        return new Intl.NumberFormat("en-US", {
            style: "currency",
            currency: "USD",
            minimumFractionDigits: whole ? 0 : 2,
            maximumFractionDigits: whole ? 0 : 2
        }).format(amount);
    } catch (e) {
        return "$" + (whole ? String(Math.round(amount)) : amount.toFixed(2));
    }
}

function showError(el, message) {
    if (!el) return;
    el.textContent = message || "";
    el.hidden = !message;
}

function validate(name, amount) {
    const cleanName = String(name || "").trim();
    if (!cleanName) return { error: "Enter a goal name." };
    const cleanAmount = parseAmount(amount);
    if (cleanAmount === null) return { error: "Enter an amount above $0." };
    return { name: cleanName.slice(0, 60), amount: cleanAmount };
}

function normalizeSaved(value) {
    const n = Number(value);
    if (!isFinite(n) || n < 0) return 0;
    return Math.round(n * 100) / 100;
}

function normalizeGoals(raw) {
    if (!Array.isArray(raw)) return [];
    return raw
        .filter((item) => item && typeof item === "object")
        .map((item) => ({
            id: String(item.id || makeId()),
            name: String(item.name || "").slice(0, 60),
            amount: Number(item.amount),
            saved: normalizeSaved(item.saved)
        }))
        .filter((item) => item.name && isFinite(item.amount) && item.amount > 0 && item.amount <= MAX_AMOUNT);
}

function sameGoals(a, b) {
    if (a.length !== b.length) return false;
    for (let i = 0; i < a.length; i++) {
        if (a[i].id !== b[i].id || a[i].name !== b[i].name || a[i].amount !== b[i].amount || a[i].saved !== b[i].saved) return false;
    }
    return true;
}

function loadLocalGoals() {
    try {
        const raw = JSON.parse(localStorage.getItem(OLD_STORAGE_KEY) || "[]");
        return normalizeGoals(raw);
    } catch (e) {
        return [];
    }
}

/* ---------- business finances helpers ---------- */

function escapeHtml(value) {
    return String(value == null ? "" : value).replace(/[&<>"']/g, (ch) => {
        if (ch === "&") return "&amp;";
        if (ch === "<") return "&lt;";
        if (ch === ">") return "&gt;";
        if (ch === '"') return "&quot;";
        return "&#39;";
    });
}

function pad2(n) {
    return n < 10 ? "0" + n : String(n);
}

function todayStr() {
    const d = new Date();
    return d.getFullYear() + "-" + pad2(d.getMonth() + 1) + "-" + pad2(d.getDate());
}

function isDateStr(value) {
    const s = String(value || "");
    if (!DATE_RE.test(s)) return false;
    const parts = s.split("-");
    const d = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
    return d.getFullYear() === Number(parts[0]) && d.getMonth() === Number(parts[1]) - 1 && d.getDate() === Number(parts[2]);
}

function parseDateStr(value) {
    const parts = String(value).split("-");
    return new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
}

function formatEntryDate(value) {
    if (!isDateStr(value)) return "";
    try {
        return parseDateStr(value).toLocaleDateString("en-US", { month: "short", day: "numeric", year: "numeric" });
    } catch (e) {
        return String(value);
    }
}

function formatMonthKey(key) {
    if (!/^\d{4}-\d{2}$/.test(String(key || ""))) return "";
    const parts = key.split("-");
    const d = new Date(Number(parts[0]), Number(parts[1]) - 1, 1);
    try {
        return d.toLocaleDateString("en-US", { month: "long", year: "numeric" });
    } catch (e) {
        return key;
    }
}

function shiftMonthKey(key, delta) {
    const parts = String(key).split("-");
    const d = new Date(Number(parts[0]), Number(parts[1]) - 1 + delta, 1);
    return d.getFullYear() + "-" + pad2(d.getMonth() + 1);
}

function currentMonthKey() {
    return todayStr().slice(0, 7);
}

function addIntervalToDate(dateStr, interval) {
    const info = RECURRING_INTERVALS.find((item) => item.id === interval) || RECURRING_INTERVALS[0];
    const base = isDateStr(dateStr) ? parseDateStr(dateStr) : parseDateStr(todayStr());
    const targetMonth = base.getMonth() + info.months;
    const year = base.getFullYear() + Math.floor(targetMonth / 12);
    const month = ((targetMonth % 12) + 12) % 12;
    const lastDay = new Date(year, month + 1, 0).getDate();
    const day = Math.min(base.getDate(), lastDay);
    return year + "-" + pad2(month + 1) + "-" + pad2(day);
}

function intervalInfo(id) {
    return RECURRING_INTERVALS.find((item) => item.id === id) || null;
}

function categoriesFor(type) {
    return type === "expense" ? EXPENSE_CATEGORIES : INCOME_CATEGORIES;
}

function normalizeTaxRate(value) {
    if (value === undefined || value === null || value === "") return 25;
    const n = Number(value);
    if (!isFinite(n) || n < 0 || n > 100) return 25;
    return Math.round(n * 100) / 100;
}

function normalizeEntry(raw) {
    if (!raw || typeof raw !== "object") return null;
    const type = raw.type === "expense" ? "expense" : raw.type === "income" ? "income" : null;
    if (!type) return null;
    const label = String(raw.label || "").trim().slice(0, 80);
    const amount = parseAmount(raw.amount);
    if (!label || amount === null) return null;
    const categories = categoriesFor(type);
    const category = categories.indexOf(raw.category) !== -1 ? raw.category : categories[categories.length - 1];
    const recurring = type === "income" && (raw.recurring === true || raw.recurring === "true");
    const info = recurring ? intervalInfo(raw.interval) : null;
    return {
        id: String(raw.id || makeId()),
        type: type,
        date: isDateStr(raw.date) ? raw.date : todayStr(),
        label: label,
        category: category,
        amount: amount,
        recurring: recurring,
        interval: info ? info.id : (recurring ? "monthly" : ""),
        nextDate: recurring && isDateStr(raw.nextDate) ? raw.nextDate : ""
    };
}

function normalizeEntries(raw) {
    if (!Array.isArray(raw)) return [];
    const out = [];
    const seen = {};
    raw.forEach((item) => {
        const entry = normalizeEntry(item);
        if (!entry || seen[entry.id]) return;
        seen[entry.id] = true;
        out.push(entry);
    });
    return out;
}

function sameEntries(a, b) {
    try {
        return JSON.stringify(a) === JSON.stringify(b);
    } catch (e) {
        return false;
    }
}

function financeSaveErrorMessage(err) {
    if (err && err.code === "permission-denied") {
        return "Could not save. Firestore blocked the write. Check the revenue rule in Firebase Console (Firestore → Rules).";
    }
    return "Could not save your finances. Check your internet connection and try again.";
}

function setFinanceStatus(message, isError) {
    if (!financeStatusEl) return;
    financeStatusEl.textContent = message || "";
    financeStatusEl.classList.toggle("is-error", !!isError);
    if (financeStatusTimer) clearTimeout(financeStatusTimer);
    if (message) {
        financeStatusTimer = setTimeout(() => {
            if (financeStatusEl) financeStatusEl.textContent = "";
        }, 4500);
    }
}

function populateCategorySelect(type, selected) {
    if (!entryCategoryEl) return;
    const options = categoriesFor(type);
    entryCategoryEl.innerHTML = options.map((cat) =>
        '<option value="' + escapeHtml(cat) + '"' + (cat === selected ? " selected" : "") + ">" + escapeHtml(cat) + "</option>"
    ).join("");
    if (!selected || options.indexOf(selected) === -1) entryCategoryEl.value = options[0];
}

function syncRecurringFields() {
    const isIncome = !entryTypeEl || entryTypeEl.value === "income";
    const recurring = isIncome && !!(entryRecurringEl && entryRecurringEl.checked);
    if (entryRecurringField) entryRecurringField.hidden = !isIncome;
    if (entryRecurringEl && !isIncome) entryRecurringEl.checked = false;
    if (entryIntervalField) entryIntervalField.hidden = !recurring;
    if (entryNextDateField) entryNextDateField.hidden = !recurring;
}

function resetEntryForm() {
    editingEntryId = null;
    if (entryForm) entryForm.reset();
    if (entryTypeEl) entryTypeEl.value = "income";
    if (entryDateEl) entryDateEl.value = todayStr();
    if (entryRecurringEl) entryRecurringEl.checked = false;
    if (entryIntervalEl) entryIntervalEl.value = "monthly";
    if (entryNextDateEl) entryNextDateEl.value = "";
    populateCategorySelect("income", "");
    syncRecurringFields();
    if (entryFormTitleEl) entryFormTitleEl.textContent = "Add income or expense";
    if (entrySubmitBtn) entrySubmitBtn.textContent = "Add entry";
    if (entryCancelBtn) entryCancelBtn.hidden = true;
    showError(entryErrorEl, "");
}

/* ---------- views ---------- */

function showView(view) {
    [loadingView, loginView, appView].forEach((v) => {
        if (v) v.hidden = v !== view;
    });
    window.scrollTo(0, 0);
}

function setStatus(text, tone) {
    if (!statusEl) return;
    statusEl.textContent = text || "";
    statusEl.className = "form-status" + (tone === "error" ? " is-error" : tone === "ok" ? " is-ok" : "");
}

function setLoginBusy(busy) {
    if (!loginBtn) return;
    loginBtn.disabled = busy;
    loginBtn.textContent = busy ? "Signing in…" : "Sign In →";
}

/* ---------- firebase (loaded only when needed) ---------- */

let fbPromise = null;
function loadFirebase() {
    if (fbPromise) return fbPromise;
    fbPromise = (async () => {
        const [appMod, authMod, dbMod] = await Promise.all([
            import(SDK + "/firebase-app.js"),
            import(SDK + "/firebase-auth.js"),
            import(SDK + "/firebase-firestore.js")
        ]);
        const app = appMod.initializeApp(FIREBASE_CONFIG);
        return {
            app,
            auth: authMod.getAuth(app),
            db: dbMod.getFirestore(app),
            authMod,
            dbMod
        };
    })();
    fbPromise.catch(() => { fbPromise = null; });
    return fbPromise;
}

function friendlyAuthError(err) {
    const code = err && err.code ? err.code : "";
    if (code === "auth/invalid-credential" || code === "auth/wrong-password" ||
        code === "auth/user-not-found" || code === "auth/invalid-login-credentials") {
        return "Email or password is not correct.";
    }
    if (code === "auth/invalid-email") return "Type a valid email address.";
    if (code === "auth/too-many-requests") return "Too many tries. Wait a few minutes and try again.";
    if (code === "auth/user-disabled") return "This account is turned off. Email " + HELPER_EMAIL + " for help.";
    if (code === "auth/operation-not-allowed" || code === "auth/configuration-not-found") {
        return "Email sign-in is not turned on yet. Email " + HELPER_EMAIL + " for help.";
    }
    if (code === "auth/unauthorized-domain") {
        return "This web address is not allowed for sign-in yet. Email " + HELPER_EMAIL + " for help.";
    }
    if (code === "auth/network-request-failed") {
        return "Check your internet connection and try again.";
    }
    return "Could not sign in right now. Check your internet connection and try again.";
}

function saveErrorMessage(err) {
    if (err && err.code === "permission-denied") {
        return "Could not save. Firestore blocked the write. Check the revenue rule in Firebase Console.";
    }
    return "Could not save your goals. Check your internet connection and try again.";
}

/* ---------- render ---------- */

function renderSummary() {
    const count = goals.length;
    if (countEl) countEl.textContent = count === 0 ? "0 goals" : count === 1 ? "1 goal" : count + " goals";

    if (count === 0) {
        if (totalEl) {
            totalEl.textContent = "";
            totalEl.hidden = true;
        }
        if (savedTotalEl) {
            savedTotalEl.textContent = "";
            savedTotalEl.hidden = true;
        }
        return;
    }

    const total = goals.reduce((sum, goal) => sum + goal.amount, 0);
    const saved = goals.reduce((sum, goal) => sum + goal.saved, 0);
    const extra = Math.round((saved - total) * 100) / 100;
    if (totalEl) {
        totalEl.textContent = "Total: " + formatMoney(Math.round(total * 100) / 100);
        totalEl.hidden = false;
    }
    if (savedTotalEl) {
        savedTotalEl.textContent = "Saved: " + formatMoney(Math.round(saved * 100) / 100) +
            (extra > 0.005 ? " (" + formatMoney(extra) + " extra)" : "");
        savedTotalEl.hidden = false;
    }
}

/* ---------- savings chart ---------- */

function normalizeSavingsLog(raw) {
    if (!Array.isArray(raw)) return [];
    const out = [];
    raw.forEach((item) => {
        if (!item || typeof item !== "object") return;
        const at = new Date(String(item.at || ""));
        const delta = Number(item.delta);
        if (isNaN(at.getTime()) || !isFinite(delta)) return;
        out.push({ at: at.toISOString(), delta: Math.round(delta * 100) / 100 });
    });
    return out;
}

function logFromDoc(data) {
    return data && Array.isArray(data.savingsLog) ? normalizeSavingsLog(data.savingsLog) : null;
}

function sameSavingsLog(a, b) {
    if (a.length !== b.length) return false;
    for (let i = 0; i < a.length; i++) {
        if (a[i].at !== b[i].at || a[i].delta !== b[i].delta) return false;
    }
    return true;
}

function totalSaved(list) {
    return Math.round(list.reduce((sum, goal) => sum + goal.saved, 0) * 100) / 100;
}

function monthlySavings() {
    const now = new Date();
    const months = [];
    for (let i = 5; i >= 0; i--) {
        const start = new Date(now.getFullYear(), now.getMonth() - i, 1);
        const end = new Date(now.getFullYear(), now.getMonth() - i + 1, 1);
        months.push({
            start: start.getTime(),
            end: end.getTime(),
            label: start.toLocaleDateString("en-US", { month: "short" }),
            total: 0
        });
    }

    const entries = savingsLog
        .map((item) => ({ time: new Date(item.at).getTime(), delta: item.delta }))
        .filter((item) => isFinite(item.time))
        .sort((a, b) => a.time - b.time);

    let balance = 0;
    const first = months[0].start;
    entries.forEach((item) => {
        if (item.time < first) balance += item.delta;
    });
    months.forEach((month) => {
        entries.forEach((item) => {
            if (item.time >= month.start && item.time < month.end) balance += item.delta;
        });
        month.total = Math.max(0, Math.round(balance * 100) / 100);
    });

    return months;
}

function renderSavingsChart() {
    if (!savingsChartEl) return;

    if (goals.length === 0) {
        savingsChartEl.innerHTML = "<p>Saved money data will appear here.</p>";
        return;
    }

    const months = monthlySavings();
    const values = months.map((month) => month.total);
    const max = Math.max.apply(null, values.concat([1]));
    const count = months.length;
    const round = (n) => Math.round(n * 100) / 100;
    const xPct = (i) => ((i + 0.5) / count) * 100;
    const yPct = (v) => 8 + (v / max) * 72;

    const linePoints = values.map((v, i) => round(xPct(i)) + "," + round(100 - yPct(v))).join(" ");
    const baseline = round(100 - yPct(0));
    const hasValue = values.some((v) => v > 0);
    const areaPoints = hasValue
        ? round(xPct(0)) + "," + baseline + " " + linePoints + " " + round(xPct(count - 1)) + "," + baseline
        : "";
    const aria = "Saved money over the last 6 months: " +
        months.map((month, i) => month.label + " " + formatMoney(values[i])).join(", ");

    let html = '<div class="rt-line-chart">' +
        '<div class="rt-line-plot" role="img" aria-label="' + aria + '">' +
        '<span class="rt-line-grid" style="bottom:' + baseline + '%" aria-hidden="true"></span>' +
        '<svg class="rt-line-svg" viewBox="0 0 100 100" preserveAspectRatio="none" aria-hidden="true">' +
        (areaPoints ? '<polygon class="rt-line-area" points="' + areaPoints + '"/>' : "") +
        '<polyline class="rt-line-path" points="' + linePoints + '"/>' +
        "</svg>";

    months.forEach((month, i) => {
        html += '<span class="rt-line-point' + (values[i] === 0 ? " is-zero" : "") + '" style="left:' + round(xPct(i)) + '%;bottom:' + round(yPct(values[i])) + '%" aria-hidden="true">' +
            '<span class="rt-line-val">' + formatMoney(values[i]) + "</span></span>";
    });

    html += '</div><div class="rt-line-axis">';
    months.forEach((month) => {
        html += '<span class="rt-line-xlabel">' + month.label + "</span>";
    });
    html += "</div></div>";

    savingsChartEl.innerHTML = html;
}

/* ---------- business finances rendering ---------- */

function roundMoney(n) {
    return Math.round((Number(n) || 0) * 100) / 100;
}

function monthTotals(list) {
    const income = roundMoney(list.filter((e) => e.type === "income").reduce((s, e) => s + e.amount, 0));
    const expenses = roundMoney(list.filter((e) => e.type === "expense").reduce((s, e) => s + e.amount, 0));
    const profit = roundMoney(income - expenses);
    const tax = roundMoney(Math.max(0, profit) * taxRate / 100);
    const afterTax = roundMoney(profit - tax);
    return { income, expenses, profit, tax, afterTax };
}

function filteredEntries() {
    const now = currentMonthKey();
    if (monthFilter === "all") return entries.slice();
    let key = monthFilter;
    if (monthFilter === "this") key = now;
    else if (monthFilter === "last") key = shiftMonthKey(now, -1);
    return entries.filter((e) => String(e.date || "").slice(0, 7) === key);
}

function rangeLabelFor(filter) {
    if (filter === "this") return "This month";
    if (filter === "last") return "Last month";
    if (filter === "all") return "All time";
    return formatMonthKey(filter) || "Selected month";
}

function renderMonthOptions() {
    if (!finMonthEl) return;
    const now = currentMonthKey();
    const keys = {};
    for (let i = 0; i < 12; i++) keys[shiftMonthKey(now, -i)] = true;
    entries.forEach((e) => {
        const key = String(e.date || "").slice(0, 7);
        if (/^\d{4}-\d{2}$/.test(key)) keys[key] = true;
    });
    const sorted = Object.keys(keys).sort().reverse();
    if (monthFilter !== "this" && monthFilter !== "last" && monthFilter !== "all" && sorted.indexOf(monthFilter) === -1) {
        monthFilter = "this";
    }
    let html = '<option value="this">This month</option>' +
        '<option value="last">Last month</option>' +
        '<option value="all">All time</option>';
    sorted.forEach((key) => {
        html += '<option value="' + escapeHtml(key) + '">' + escapeHtml(formatMonthKey(key)) + '</option>';
    });
    finMonthEl.innerHTML = html;
    finMonthEl.value = monthFilter;
}

function renderFinanceStats(list, rangeLabel) {
    if (!finStatsEl) return;
    const t = monthTotals(list);
    const incomeCount = list.filter((e) => e.type === "income").length;
    const expenseCount = list.filter((e) => e.type === "expense").length;
    const stats = [
        { key: "income", label: "Income", value: formatMoney(t.income), sub: incomeCount + (incomeCount === 1 ? " payment" : " payments"), tone: "income" },
        { key: "expenses", label: "Expenses", value: formatMoney(t.expenses), sub: expenseCount + (expenseCount === 1 ? " expense" : " expenses"), tone: "expense" },
        { key: "profit", label: "Profit", value: formatMoney(t.profit), sub: t.profit < 0 ? "Loss for " + rangeLabel.toLowerCase() : "Income minus expenses", tone: t.profit < 0 ? "expense" : "profit" },
        { key: "tax", label: "Tithe set-aside", value: formatMoney(t.tax), sub: taxRate + "% of profit", tone: "tax" },
        { key: "after-tax", label: "After-tithe profit", value: formatMoney(t.afterTax), sub: "Profit minus tithe set-aside", tone: "profit" }
    ];
    finStatsEl.innerHTML = stats.map((s) =>
        '<div class="rt-fin-stat" data-stat="' + s.key + '">' +
        '<span class="rt-fin-stat-label">' + escapeHtml(s.label) + '</span>' +
        '<span class="rt-fin-stat-value is-' + s.tone + '">' + escapeHtml(s.value) + '</span>' +
        '<span class="rt-fin-stat-sub">' + escapeHtml(rangeLabel + " · " + s.sub) + '</span>' +
        '</div>'
    ).join("");
}

function renderFinanceChart() {
    if (!finChartEl) return;
    const now = currentMonthKey();
    const months = [];
    for (let i = 5; i >= 0; i--) {
        const key = shiftMonthKey(now, -i);
        const d = parseDateStr(key + "-01");
        const list = entries.filter((e) => String(e.date || "").slice(0, 7) === key);
        const t = monthTotals(list);
        months.push({
            key: key,
            label: d.toLocaleDateString("en-US", { month: "short" }),
            income: t.income,
            expenses: t.expenses,
            profit: t.profit
        });
    }

    if (entries.length === 0) {
        finChartEl.innerHTML = '<p class="rt-fin-chart-empty">Add an entry to see your 6-month trend.</p>';
        return;
    }

    const max = Math.max.apply(null, months.reduce((all, m) => all.concat([m.income, m.expenses, Math.max(0, m.profit)]), [1]));
    const aria = "Income, expenses and profit over the last 6 months: " + months.map((m) =>
        m.label + ": income " + formatMoney(m.income) + ", expenses " + formatMoney(m.expenses) + ", profit " + formatMoney(m.profit)
    ).join("; ") + ".";

    const bar = (kind, value, label) => {
        const pct = value > 0 ? Math.max(2, Math.round((value / max) * 100)) : 0;
        return '<span class="rt-fin-bar is-' + kind + (value <= 0 ? ' is-zero' : '') + '" style="height:' + pct + '%" title="' + escapeHtml(label + ": " + formatMoney(value)) + '"></span>';
    };

    let html = '<div class="rt-fin-plot" role="img" aria-label="' + escapeHtml(aria) + '"><div class="rt-fin-groups">';
    months.forEach((m) => {
        html += '<div class="rt-fin-group">' +
            '<div class="rt-fin-bars">' +
            bar("income", m.income, "Income") +
            bar("expense", m.expenses, "Expenses") +
            bar("profit", m.profit, "Profit") +
            '</div>' +
            '<span class="rt-fin-xlabel">' + escapeHtml(m.label) + '</span>' +
            '</div>';
    });
    html += '</div></div>';
    finChartEl.innerHTML = html;
}

function renderRecurring() {
    if (!recurringListEl) return;
    const recurring = entries.filter((e) => e.type === "income" && e.recurring)
        .sort((a, b) => a.label.localeCompare(b.label));
    const mrr = roundMoney(recurring.reduce((total, e) => {
        const info = intervalInfo(e.interval) || RECURRING_INTERVALS[0];
        return total + e.amount / info.months;
    }, 0));
    if (recurringSummaryEl) recurringSummaryEl.textContent = "Monthly recurring revenue: " + formatMoney(mrr);
    if (recurringEmptyEl) recurringEmptyEl.hidden = recurring.length > 0;

    recurringListEl.innerHTML = recurring.map((entry) => {
        const info = intervalInfo(entry.interval) || RECURRING_INTERVALS[0];
        const monthly = roundMoney(entry.amount / info.months);
        const amountLine = formatMoney(entry.amount) + " / " + info.label.toLowerCase();
        return '<li class="rt-recurring-item" data-id="' + escapeHtml(entry.id) + '">' +
            '<div class="rt-recurring-top">' +
            '<div class="rt-recurring-main"><strong>' + escapeHtml(entry.label) + '</strong>' +
            '<p>' + escapeHtml(entry.category) + ' · ' + escapeHtml(amountLine) +
            (info.id === "monthly" ? "" : " · " + formatMoney(monthly) + " per month") + '</p></div>' +
            '<span class="rt-entry-amount is-income">' + escapeHtml(formatMoney(entry.amount)) + '</span>' +
            '</div>' +
            '<p class="rt-recurring-next">' + (entry.nextDate ? "Next bill: " + escapeHtml(formatEntryDate(entry.nextDate)) : "No next bill date set") +
            ' · Monthly value: ' + escapeHtml(formatMoney(monthly)) + '</p>' +
            '<div class="rt-recurring-actions">' +
            '<button type="button" class="goal-btn" data-action="log-recurring" data-id="' + escapeHtml(entry.id) + '">Log this payment</button>' +
            '<button type="button" class="goal-btn" data-action="edit-entry" data-id="' + escapeHtml(entry.id) + '">Edit</button>' +
            '</div></li>';
    }).join("");
}

function renderEntriesList() {
    if (!entriesListEl) return;
    const sorted = entries.slice().sort((a, b) => {
        const byDate = String(b.date || "").localeCompare(String(a.date || ""));
        return byDate !== 0 ? byDate : String(b.id).localeCompare(String(a.id));
    });
    if (entriesEmptyEl) entriesEmptyEl.hidden = sorted.length > 0;
    if (entriesSummaryEl) {
        entriesSummaryEl.textContent = sorted.length === 0 ? "0 entries" : sorted.length === 1 ? "1 entry" : sorted.length + " entries";
    }

    entriesListEl.innerHTML = sorted.map((entry) => {
        const info = intervalInfo(entry.interval);
        const meta = [formatEntryDate(entry.date), entry.category];
        const recText = entry.recurring && info
            ? info.label + " · " + (entry.nextDate ? "next " + formatEntryDate(entry.nextDate) : "no next date")
            : "";
        const isIncome = entry.type === "income";
        return '<li class="rt-entry-item is-' + entry.type + '" data-id="' + escapeHtml(entry.id) + '">' +
            '<div class="rt-entry-main">' +
            '<div class="rt-entry-title"><span class="rt-entry-chip is-' + entry.type + '">' + (isIncome ? "Income" : "Expense") + '</span>' +
            '<strong>' + escapeHtml(entry.label) + '</strong></div>' +
            '<p class="rt-entry-meta">' + escapeHtml(meta.join(" · ")) +
            (recText ? ' <span class="rt-entry-rec">' + escapeHtml(recText) + '</span>' : '') + '</p>' +
            '</div>' +
            '<span class="rt-entry-amount is-' + entry.type + '">' + (isIncome ? "+" : "−") + escapeHtml(formatMoney(entry.amount)) + '</span>' +
            '<div class="rt-entry-actions">' +
            '<button type="button" class="goal-btn" data-action="edit-entry" data-id="' + escapeHtml(entry.id) + '" aria-label="Edit ' + escapeHtml(entry.label) + '">Edit</button>' +
            '<button type="button" class="goal-btn goal-btn-danger" data-action="delete-entry" data-id="' + escapeHtml(entry.id) + '" aria-label="Delete ' + escapeHtml(entry.label) + '">Delete</button>' +
            '</div></li>';
    }).join("");
}

function renderFinance() {
    renderMonthOptions();
    const list = filteredEntries();
    renderFinanceStats(list, rangeLabelFor(monthFilter));
    renderFinanceChart();
    renderRecurring();
    renderEntriesList();
    if (taxRateInput && document.activeElement !== taxRateInput) taxRateInput.value = String(taxRate);
}

function render() {
    listEl.textContent = "";
    emptyEl.hidden = goals.length > 0;

    goals.forEach((goal) => {
        listEl.appendChild(goal.id === editingId ? buildEditItem(goal) : buildViewItem(goal));
    });

    renderSummary();
    renderSavingsChart();
    renderFinance();
}

function progressPercent(goal) {
    if (!goal.amount || goal.amount <= 0) return 0;
    return (goal.saved / goal.amount) * 100;
}

function buildViewItem(goal) {
    const li = document.createElement("li");
    li.className = "goal-card";
    li.setAttribute("data-id", goal.id);

    const top = document.createElement("div");
    top.className = "goal-top";

    const main = document.createElement("div");
    main.className = "goal-main";

    const name = document.createElement("h3");
    name.className = "goal-name";
    name.textContent = goal.name;

    const amount = document.createElement("span");
    amount.className = "goal-amount";
    amount.textContent = formatMoney(goal.amount);

    main.appendChild(name);
    main.appendChild(amount);

    const actions = document.createElement("div");
    actions.className = "goal-actions";

    const editBtn = document.createElement("button");
    editBtn.type = "button";
    editBtn.className = "goal-btn";
    editBtn.setAttribute("data-action", "edit");
    editBtn.textContent = "Edit";
    editBtn.setAttribute("aria-label", "Edit " + goal.name);

    const deleteBtn = document.createElement("button");
    deleteBtn.type = "button";
    deleteBtn.className = "goal-btn goal-btn-danger";
    deleteBtn.setAttribute("data-action", "delete");
    deleteBtn.textContent = "Delete";
    deleteBtn.setAttribute("aria-label", "Delete " + goal.name);

    actions.appendChild(editBtn);
    actions.appendChild(deleteBtn);

    top.appendChild(main);
    top.appendChild(actions);

    const pct = progressPercent(goal);
    const complete = goal.saved >= goal.amount;
    const clamped = Math.max(0, Math.min(100, pct));

    const progress = document.createElement("div");
    progress.className = "goal-progress";

    const head = document.createElement("div");
    head.className = "goal-progress-head";

    const extra = Math.max(0, Math.round((goal.saved - goal.amount) * 100) / 100);
    const savedText = document.createElement("span");
    savedText.className = "goal-saved";
    savedText.textContent = formatMoney(goal.saved) + " of " + formatMoney(goal.amount) + " saved" +
        (extra > 0.005 ? " (" + formatMoney(extra) + " extra)" : "");

    const percentText = document.createElement("span");
    percentText.className = "goal-percent" + (complete ? " is-complete" : "");
    if (complete) percentText.textContent = "Goal reached";
    else if (goal.saved > 0 && pct < 1) percentText.textContent = "<1%";
    else percentText.textContent = Math.floor(pct) + "%";

    head.appendChild(savedText);
    head.appendChild(percentText);

    const bar = document.createElement("div");
    bar.className = "goal-bar";
    bar.setAttribute("role", "progressbar");
    bar.setAttribute("aria-valuemin", "0");
    bar.setAttribute("aria-valuemax", "100");
    bar.setAttribute("aria-valuenow", String(complete ? 100 : Math.floor(clamped)));
    bar.setAttribute("aria-label", goal.name + " progress");

    const fill = document.createElement("div");
    fill.className = "goal-bar-fill" + (complete ? " is-complete" : "");
    fill.style.width = clamped + "%";
    bar.appendChild(fill);

    const moneyActions = document.createElement("div");
    moneyActions.className = "goal-money-actions";

    const addMoneyBtn = document.createElement("button");
    addMoneyBtn.type = "button";
    addMoneyBtn.className = "goal-btn";
    addMoneyBtn.setAttribute("data-action", "add-money");
    addMoneyBtn.textContent = "+ Add money";
    addMoneyBtn.setAttribute("aria-label", "Add money to " + goal.name);

    const takeMoneyBtn = document.createElement("button");
    takeMoneyBtn.type = "button";
    takeMoneyBtn.className = "goal-btn goal-btn-ghost";
    takeMoneyBtn.setAttribute("data-action", "take-money");
    takeMoneyBtn.textContent = "− Take money";
    takeMoneyBtn.setAttribute("aria-label", "Take money from " + goal.name);
    if (goal.saved <= 0) {
        takeMoneyBtn.disabled = true;
        takeMoneyBtn.title = "No money saved on this goal yet";
    }

    moneyActions.appendChild(addMoneyBtn);
    moneyActions.appendChild(takeMoneyBtn);

    progress.appendChild(head);
    progress.appendChild(bar);
    progress.appendChild(moneyActions);

    li.appendChild(top);
    li.appendChild(progress);

    return li;
}

function buildEditItem(goal) {
    const li = document.createElement("li");
    li.className = "goal-card is-editing";
    li.setAttribute("data-id", goal.id);

    const form = document.createElement("form");
    form.className = "goal-edit-form";
    form.setAttribute("novalidate", "");

    const nameField = document.createElement("div");
    nameField.className = "field";

    const nameLabel = document.createElement("label");
    nameLabel.textContent = "Goal name";
    nameLabel.setAttribute("for", "edit-name-" + goal.id);

    const nameInputEdit = document.createElement("input");
    nameInputEdit.type = "text";
    nameInputEdit.id = "edit-name-" + goal.id;
    nameInputEdit.className = "edit-name";
    nameInputEdit.maxLength = 60;
    nameInputEdit.autocomplete = "off";
    nameInputEdit.value = goal.name;

    nameField.appendChild(nameLabel);
    nameField.appendChild(nameInputEdit);

    const amountField = document.createElement("div");
    amountField.className = "field";

    const amountLabel = document.createElement("label");
    amountLabel.textContent = "Amount (USD)";
    amountLabel.setAttribute("for", "edit-amount-" + goal.id);

    const amountInputEdit = document.createElement("input");
    amountInputEdit.type = "number";
    amountInputEdit.id = "edit-amount-" + goal.id;
    amountInputEdit.className = "edit-amount";
    amountInputEdit.inputMode = "decimal";
    amountInputEdit.min = "0.01";
    amountInputEdit.step = "0.01";
    amountInputEdit.value = String(goal.amount);

    amountField.appendChild(amountLabel);
    amountField.appendChild(amountInputEdit);

    const saveBtn = document.createElement("button");
    saveBtn.type = "submit";
    saveBtn.className = "btn-primary btn-small";
    saveBtn.textContent = "Save";

    const cancelBtn = document.createElement("button");
    cancelBtn.type = "button";
    cancelBtn.className = "goal-btn btn-cancel";
    cancelBtn.setAttribute("data-action", "cancel");
    cancelBtn.textContent = "Cancel";

    const error = document.createElement("p");
    error.className = "form-error goal-edit-error";
    error.setAttribute("role", "alert");
    error.hidden = true;

    form.appendChild(nameField);
    form.appendChild(amountField);
    form.appendChild(saveBtn);
    form.appendChild(cancelBtn);
    form.appendChild(error);

    li.appendChild(form);

    return li;
}

function focusEditInput() {
    const input = listEl.querySelector(".is-editing .edit-name");
    if (input) {
        input.focus();
        input.select();
    }
}

/* ---------- cloud save ---------- */

async function saveToCloud(nextGoals) {
    const fb = await loadFirebase();
    if (!currentUid) throw new Error("not-signed-in");
    const ref = fb.dbMod.doc(fb.db, COLLECTION, currentUid);
    const delta = Math.round((totalSaved(nextGoals) - totalSaved(goals)) * 100) / 100;
    const entry = delta !== 0 ? { at: new Date().toISOString(), delta } : null;
    const payload = {
        goals: nextGoals,
        updatedAt: fb.dbMod.serverTimestamp()
    };
    if (entry) payload.savingsLog = fb.dbMod.arrayUnion(entry);
    await fb.dbMod.setDoc(ref, payload, { merge: true });
    if (entry) savingsLog = savingsLog.concat([entry]);
}

async function saveFinanceToCloud(payload) {
    const fb = await loadFirebase();
    if (!currentUid) throw new Error("not-signed-in");
    const ref = fb.dbMod.doc(fb.db, COLLECTION, currentUid);
    await fb.dbMod.setDoc(ref, Object.assign({}, payload, {
        updatedAt: fb.dbMod.serverTimestamp()
    }), { merge: true });
}

/* ---------- live updates ---------- */

function stopGoalsListener() {
    queuedCloudGoals = null;
    if (!liveListenerStop) return;
    try { liveListenerStop(); } catch (e) { /* ignore */ }
    liveListenerStop = null;
}

function endSave() {
    saving = false;
    const queued = queuedCloudGoals;
    queuedCloudGoals = null;
    if (queued) applyIncomingGoals(queued.goals, queued.log, queued.entries, queued.taxRate);
}

function captureEditDraft() {
    if (!editingId) return null;
    const form = listEl.querySelector(".is-editing .goal-edit-form");
    if (!form) return null;
    const nameField = form.querySelector(".edit-name");
    const amountField = form.querySelector(".edit-amount");
    const errorField = form.querySelector(".goal-edit-error");
    const active = document.activeElement;
    return {
        name: nameField ? nameField.value : null,
        amount: amountField ? amountField.value : null,
        error: errorField && !errorField.hidden ? errorField.textContent : "",
        focus: active === nameField ? "name" : active === amountField ? "amount" : null
    };
}

function restoreEditDraft(draft) {
    if (!draft) return;
    const form = listEl.querySelector(".is-editing .goal-edit-form");
    if (!form) return;
    const nameField = form.querySelector(".edit-name");
    const amountField = form.querySelector(".edit-amount");
    if (nameField && draft.name !== null) nameField.value = draft.name;
    if (amountField && draft.amount !== null) amountField.value = draft.amount;
    if (draft.error) showError(form.querySelector(".goal-edit-error"), draft.error);
    if (draft.focus === "name" && nameField) nameField.focus();
    else if (draft.focus === "amount" && amountField) amountField.focus();
}

function applyIncomingGoals(cloudGoals, cloudLog, cloudEntries, cloudTax) {
    const nextLog = cloudLog || savingsLog;
    const nextEntries = cloudEntries || entries;
    const nextTax = cloudTax != null ? cloudTax : taxRate;
    if (sameGoals(cloudGoals, goals) && sameSavingsLog(nextLog, savingsLog) &&
        sameEntries(nextEntries, entries) && nextTax === taxRate) return;
    const draft = captureEditDraft();
    goals = cloudGoals;
    savingsLog = nextLog;
    entries = nextEntries;
    taxRate = nextTax;
    if (editingId && !goals.some((goal) => goal.id === editingId)) editingId = null;
    if (editingEntryId && !entries.some((entry) => entry.id === editingEntryId)) resetEntryForm();
    syncDeleteModal();
    syncSavedWarning();
    syncEntryDeleteModal();
    syncMoneyModal();
    render();
    restoreEditDraft(draft);
}

function attachGoalsListener(fb, ref, uid) {
    stopGoalsListener();
    liveListenerStop = fb.dbMod.onSnapshot(ref,
        (snap) => {
            if (currentUid !== uid) return;
            /* Skip the local echo of our own save. The save shows it already. */
            if (snap.metadata && snap.metadata.hasPendingWrites) return;
            const snapData = snap.exists() ? snap.data() : {};
            const cloudGoals = normalizeGoals(snapData.goals);
            const cloudLog = logFromDoc(snapData);
            const cloudEntries = normalizeEntries(snapData.entries);
            const cloudTax = normalizeTaxRate(snapData.taxRate);
            if (saving || entrySaving) {
                queuedCloudGoals = { goals: cloudGoals, log: cloudLog, entries: cloudEntries, taxRate: cloudTax };
                return;
            }
            applyIncomingGoals(cloudGoals, cloudLog, cloudEntries, cloudTax);
        },
        (err) => {
            if (currentUid !== uid) return;
            console.error("Revenue Tracker live update failed:", err);
            stopGoalsListener();
            let message = "Live updates stopped. Refresh the page to see new goals.";
            if (err && err.code === "permission-denied") {
                message = "Firestore blocked live updates. Check the revenue rule in Firebase Console (Firestore → Rules), then refresh the page.";
            }
            showError(listErrorEl, message);
        }
    );
}

/* ---------- delete confirmation popup ---------- */

function deleteMessage(goal) {
    return formatMoney(goal.amount) + " will be removed from your goals on every device. This cannot be undone.";
}

function closeDeleteModal(confirmed) {
    const resolve = pendingDeleteResolve;
    pendingDeleteResolve = null;
    pendingDeleteId = null;
    if (deleteModal && deleteModal.open) deleteModal.close();
    const target = pendingDeleteReturnFocus;
    pendingDeleteReturnFocus = null;
    if (target && document.contains(target) && typeof target.focus === "function") target.focus();
    if (resolve) resolve(!!confirmed);
}

function openDeleteModal(goal, trigger) {
    if (!deleteModal || typeof deleteModal.showModal !== "function") {
        return Promise.resolve(window.confirm('Delete "' + goal.name + '"?'));
    }
    if (moneyModal && moneyModal.open) return Promise.resolve(false);
    if (pendingDeleteResolve) closeDeleteModal(false);
    pendingDeleteId = goal.id;
    pendingDeleteReturnFocus = trigger || document.activeElement;
    if (deleteModalTitleEl) deleteModalTitleEl.textContent = 'Delete "' + goal.name + '"?';
    if (deleteModalTextEl) deleteModalTextEl.textContent = deleteMessage(goal);
    if (deleteCancelBtn) deleteCancelBtn.disabled = false;
    if (deleteConfirmBtn) deleteConfirmBtn.disabled = false;
    deleteModal.showModal();
    if (deleteCancelBtn) deleteCancelBtn.focus();
    return new Promise((resolve) => { pendingDeleteResolve = resolve; });
}

function syncDeleteModal() {
    if (!pendingDeleteId) return;
    const goal = goals.find((item) => item.id === pendingDeleteId);
    if (!goal) {
        closeDeleteModal(false);
        return;
    }
    if (deleteModalTitleEl) deleteModalTitleEl.textContent = 'Delete "' + goal.name + '"?';
    if (deleteModalTextEl) deleteModalTextEl.textContent = deleteMessage(goal);
}

/* ---------- saved money warning popup ---------- */

function savedWarningTitle(goal) {
    return '"' + goal.name + '" still has ' + formatMoney(goal.saved) + " saved";
}

function savedWarningText(goal) {
    return "If you delete this goal, the " + formatMoney(goal.saved) + " saved on it will be removed too. This cannot be undone.";
}

function closeSavedWarning(confirmed) {
    const resolve = warnResolve;
    warnResolve = null;
    warnGoalId = null;
    if (warnModal && warnModal.open) warnModal.close();
    const target = warnReturnFocus;
    warnReturnFocus = null;
    if (target && document.contains(target) && typeof target.focus === "function") target.focus();
    if (resolve) resolve(!!confirmed);
}

function openSavedWarning(goal, trigger) {
    if (!warnModal || typeof warnModal.showModal !== "function") {
        return Promise.resolve(window.confirm('"' + goal.name + '" still has ' + formatMoney(goal.saved) + " saved. Delete it anyway?"));
    }
    if (warnResolve) closeSavedWarning(false);
    warnGoalId = goal.id;
    warnReturnFocus = trigger || document.activeElement;
    if (warnTitleEl) warnTitleEl.textContent = savedWarningTitle(goal);
    if (warnTextEl) warnTextEl.textContent = savedWarningText(goal);
    if (warnCancelBtn) warnCancelBtn.disabled = false;
    if (warnConfirmBtn) warnConfirmBtn.disabled = false;
    warnModal.showModal();
    if (warnCancelBtn) warnCancelBtn.focus();
    return new Promise((resolve) => { warnResolve = resolve; });
}

function syncSavedWarning() {
    if (!warnGoalId) return;
    const goal = goals.find((item) => item.id === warnGoalId);
    if (!goal || goal.saved <= 0) {
        closeSavedWarning(false);
        return;
    }
    if (warnTitleEl) warnTitleEl.textContent = savedWarningTitle(goal);
    if (warnTextEl) warnTextEl.textContent = savedWarningText(goal);
}

/* ---------- add / take money popup ---------- */

function moneyModalTitle(mode, goal) {
    return (mode === "add" ? 'Add money to "' : 'Take money from "') + goal.name + '"';
}

function moneyModalText(goal) {
    return "Saved so far: " + formatMoney(goal.saved) + " of " + formatMoney(goal.amount) + ".";
}

function focusMoneyButton(id, mode) {
    if (!id || !listEl) return;
    const card = Array.from(listEl.querySelectorAll(".goal-card")).find((c) => c.getAttribute("data-id") === id);
    if (!card) return;
    let btn = card.querySelector(mode === "take" ? '[data-action="take-money"]' : '[data-action="add-money"]');
    if (!btn || btn.disabled) btn = card.querySelector('[data-action="add-money"]');
    if (btn && !btn.disabled) btn.focus();
}

function setMoneyBusy(busy) {
    if (moneyInput) moneyInput.disabled = busy;
    if (moneyCancelBtn) moneyCancelBtn.disabled = busy;
    if (moneySubmitBtn) {
        moneySubmitBtn.disabled = busy;
        moneySubmitBtn.textContent = busy ? "Saving…" : moneyMode === "add" ? "Add money" : "Take money";
    }
}

function closeMoneyModal(restoreFocus) {
    const id = moneyGoalId;
    const mode = moneyMode;
    moneyGoalId = null;
    if (moneyModal && moneyModal.open) moneyModal.close();
    const target = moneyReturnFocus;
    moneyReturnFocus = null;
    if (restoreFocus === false) return;
    if (target && document.contains(target) && typeof target.focus === "function") target.focus();
    else focusMoneyButton(id, mode);
}

function syncMoneyModal() {
    if (!moneyModal || !moneyModal.open || !moneyGoalId) return;
    const goal = goals.find((item) => item.id === moneyGoalId);
    if (!goal) {
        closeMoneyModal(false);
        return;
    }
    if (moneyTitleEl) moneyTitleEl.textContent = moneyModalTitle(moneyMode, goal);
    if (moneyTextEl) moneyTextEl.textContent = moneyModalText(goal);
}

function openMoneyModal(id, mode, trigger) {
    if (saving || !moneyModal || typeof moneyModal.showModal !== "function") return;
    if (deleteModal && deleteModal.open) return;
    const goal = goals.find((item) => item.id === id);
    if (!goal) return;
    moneyMode = mode === "take" ? "take" : "add";
    if (moneyMode === "take" && goal.saved <= 0) return;
    moneyGoalId = id;
    moneyReturnFocus = trigger || document.activeElement;
    const isAdd = moneyMode === "add";
    if (moneyEyebrowEl) moneyEyebrowEl.textContent = isAdd ? "ADD MONEY" : "TAKE MONEY";
    if (moneyTitleEl) moneyTitleEl.textContent = moneyModalTitle(moneyMode, goal);
    if (moneyTextEl) moneyTextEl.textContent = moneyModalText(goal);
    if (moneyAddIcon) moneyAddIcon.toggleAttribute("hidden", !isAdd);
    if (moneyTakeIcon) moneyTakeIcon.toggleAttribute("hidden", isAdd);
    if (moneyInput) moneyInput.value = "";
    showError(moneyErrorEl, "");
    setMoneyBusy(false);
    moneyModal.showModal();
    if (moneyInput) moneyInput.focus();
}

/* ---------- actions ---------- */

async function addGoal(event) {
    event.preventDefault();
    if (saving) return;
    showError(errorEl, "");

    const result = validate(nameInput ? nameInput.value : "", amountInput ? amountInput.value : "");
    if (result.error) {
        showError(errorEl, result.error);
        return;
    }

    const next = goals.concat([{ id: makeId(), name: result.name, amount: result.amount, saved: 0 }]);
    saving = true;
    if (addBtn) {
        addBtn.disabled = true;
        addBtn.textContent = "Saving…";
    }

    try {
        await saveToCloud(next);
        goals = next;
        editingId = null;
        queuedCloudGoals = null;
        render();
        formEl.reset();
        if (nameInput) nameInput.focus();
    } catch (err) {
        console.error("Revenue Tracker save failed:", err);
        showError(errorEl, saveErrorMessage(err));
    } finally {
        endSave();
        if (addBtn) {
            addBtn.disabled = false;
            addBtn.textContent = "Add goal";
        }
    }
}

function startEdit(id) {
    if (saving) return;
    editingId = id;
    showError(errorEl, "");
    showError(listErrorEl, "");
    render();
    focusEditInput();
}

function cancelEdit() {
    if (saving) return;
    editingId = null;
    render();
}

async function saveEdit(id, form) {
    if (saving) return;
    const goal = goals.find((item) => item.id === id);
    if (!goal) return;

    const error = form.querySelector(".goal-edit-error");
    const nameField = form.querySelector(".edit-name");
    const amountField = form.querySelector(".edit-amount");

    const result = validate(nameField ? nameField.value : "", amountField ? amountField.value : "");
    if (result.error) {
        showError(error, result.error);
        return;
    }

    const next = goals.map((item) =>
        item.id === id ? { id: item.id, name: result.name, amount: result.amount, saved: item.saved } : item
    );
    const saveBtn = form.querySelector('button[type="submit"]');
    saving = true;
    if (saveBtn) {
        saveBtn.disabled = true;
        saveBtn.textContent = "Saving…";
    }

    try {
        await saveToCloud(next);
        goals = next;
        editingId = null;
        queuedCloudGoals = null;
        render();
    } catch (err) {
        console.error("Revenue Tracker save failed:", err);
        showError(error, saveErrorMessage(err));
        if (saveBtn) {
            saveBtn.disabled = false;
            saveBtn.textContent = "Save";
        }
        endSave();
        return;
    }

    endSave();
}

async function applyMoney(event) {
    event.preventDefault();
    if (saving || !moneyGoalId) return;
    const id = moneyGoalId;
    const mode = moneyMode;
    const goal = goals.find((item) => item.id === id);
    if (!goal) {
        closeMoneyModal(false);
        return;
    }

    showError(moneyErrorEl, "");
    const amount = parseAmount(moneyInput ? moneyInput.value : "");
    if (amount === null) {
        showError(moneyErrorEl, "Enter an amount above $0.");
        if (moneyInput) moneyInput.focus();
        return;
    }
    if (mode === "take" && amount > goal.saved + 0.0001) {
        showError(moneyErrorEl, goal.saved > 0
            ? "You only have " + formatMoney(goal.saved) + " saved on this goal."
            : "Nothing is saved on this goal yet.");
        if (moneyInput) {
            moneyInput.focus();
            moneyInput.select();
        }
        return;
    }

    const rawSaved = mode === "add" ? goal.saved + amount : goal.saved - amount;
    const newSaved = Math.max(0, Math.round(rawSaved * 100) / 100);
    const next = goals.map((item) =>
        item.id === id ? { id: item.id, name: item.name, amount: item.amount, saved: newSaved } : item
    );

    saving = true;
    setMoneyBusy(true);
    try {
        await saveToCloud(next);
        goals = next;
        queuedCloudGoals = null;
        render();
    } catch (err) {
        console.error("Revenue Tracker save failed:", err);
        endSave();
        if (moneyModal && moneyModal.open) {
            setMoneyBusy(false);
            showError(moneyErrorEl, saveErrorMessage(err));
        }
        return;
    }
    endSave();
    closeMoneyModal();
}

async function deleteGoal(id, trigger) {
    if (saving) return;
    const goal = goals.find((item) => item.id === id);
    if (!goal) return;

    const confirmed = await openDeleteModal(goal, trigger);
    if (!confirmed || saving) return;
    const afterConfirm = goals.find((item) => item.id === id);
    if (!afterConfirm) return;

    if (afterConfirm.saved > 0) {
        const warned = await openSavedWarning(afterConfirm, trigger);
        if (!warned || saving) return;
        if (!goals.some((item) => item.id === id)) return;
    }

    const next = goals.filter((item) => item.id !== id);
    saving = true;
    showError(listErrorEl, "");

    try {
        await saveToCloud(next);
        goals = next;
        if (editingId === id) editingId = null;
        queuedCloudGoals = null;
        render();
    } catch (err) {
        console.error("Revenue Tracker delete failed:", err);
        showError(listErrorEl, saveErrorMessage(err));
    } finally {
        endSave();
    }
}

/* ---------- entries: add / edit / delete / recurring / tax / CSV ---------- */

function setEntryFormBusy(busy) {
    if (entrySubmitBtn) {
        entrySubmitBtn.disabled = busy;
        entrySubmitBtn.textContent = busy ? "Saving…" : editingEntryId ? "Save entry" : "Add entry";
    }
    if (entryCancelBtn) entryCancelBtn.disabled = busy;
}

function readEntryForm() {
    const type = entryTypeEl && entryTypeEl.value === "expense" ? "expense" : "income";
    const date = entryDateEl ? entryDateEl.value : "";
    if (!isDateStr(date)) return { error: "Choose a valid date." };
    const label = entryLabelEl ? entryLabelEl.value.trim() : "";
    if (!label) return { error: "Enter a label for this entry." };
    const category = entryCategoryEl ? entryCategoryEl.value : "";
    if (categoriesFor(type).indexOf(category) === -1) return { error: "Choose a category." };
    const amount = parseAmount(entryAmountEl ? entryAmountEl.value : "");
    if (amount === null) return { error: "Enter an amount above $0." };
    const recurring = type === "income" && !!(entryRecurringEl && entryRecurringEl.checked);
    const interval = recurring && entryIntervalEl ? entryIntervalEl.value : "";
    if (recurring && !intervalInfo(interval)) return { error: "Choose a billing interval." };
    const nextDate = recurring && entryNextDateEl ? entryNextDateEl.value : "";
    if (nextDate && !isDateStr(nextDate)) return { error: "Enter a valid next bill date." };
    return {
        record: {
            type: type,
            date: date,
            label: label.slice(0, 80),
            category: category,
            amount: amount,
            recurring: recurring,
            interval: recurring ? interval : "",
            nextDate: recurring ? nextDate : ""
        }
    };
}

async function submitEntry(event) {
    event.preventDefault();
    if (entrySaving) return;
    showError(entryErrorEl, "");

    const result = readEntryForm();
    if (result.error) {
        showError(entryErrorEl, result.error);
        return;
    }

    const wasEditing = !!editingEntryId;
    const rec = Object.assign({ id: editingEntryId || makeId() }, result.record);
    const next = wasEditing
        ? entries.map((entry) => entry.id === editingEntryId ? rec : entry)
        : entries.concat([rec]);

    entrySaving = true;
    setEntryFormBusy(true);
    try {
        await saveFinanceToCloud({ entries: next });
        entries = next;
        queuedCloudGoals = null;
        resetEntryForm();
        render();
        setFinanceStatus(wasEditing ? "Entry updated." : "Entry added.", false);
    } catch (err) {
        console.error("Revenue Tracker entry save failed:", err);
        showError(entryErrorEl, financeSaveErrorMessage(err));
    } finally {
        entrySaving = false;
        setEntryFormBusy(false);
        endSave();
    }
}

function startEditEntry(id) {
    if (saving || entrySaving) return;
    const entry = entries.find((item) => item.id === id);
    if (!entry) return;
    editingEntryId = entry.id;
    if (entryTypeEl) entryTypeEl.value = entry.type;
    populateCategorySelect(entry.type, entry.category);
    if (entryDateEl) entryDateEl.value = entry.date;
    if (entryLabelEl) entryLabelEl.value = entry.label;
    if (entryAmountEl) entryAmountEl.value = String(entry.amount);
    if (entryRecurringEl) entryRecurringEl.checked = !!entry.recurring;
    if (entryIntervalEl) entryIntervalEl.value = entry.interval || "monthly";
    if (entryNextDateEl) entryNextDateEl.value = entry.nextDate || "";
    syncRecurringFields();
    if (entryFormTitleEl) entryFormTitleEl.textContent = "Edit entry";
    if (entrySubmitBtn) entrySubmitBtn.textContent = "Save entry";
    if (entryCancelBtn) entryCancelBtn.hidden = false;
    showError(entryErrorEl, "");
    if (entryForm && entryForm.scrollIntoView) {
        try { entryForm.scrollIntoView({ behavior: "smooth", block: "center" }); } catch (e) { /* ignore */ }
    }
    if (entryLabelEl) {
        try { entryLabelEl.focus({ preventScroll: true }); } catch (e) { entryLabelEl.focus(); }
    }
}

function cancelEntryEdit() {
    if (entrySaving) return;
    resetEntryForm();
}

function entryDeleteMessage(entry) {
    return (entry.type === "income" ? "Income" : "Expense") + " \"" + entry.label + "\" for " +
        formatMoney(entry.amount) + " on " + formatEntryDate(entry.date) +
        " will be removed from your finances on every device. This cannot be undone.";
}

function closeEntryDeleteModal(confirmed) {
    const resolve = pendingEntryDeleteResolve;
    pendingEntryDeleteResolve = null;
    pendingEntryDeleteId = null;
    if (entryDeleteModal && entryDeleteModal.open) entryDeleteModal.close();
    const target = pendingEntryDeleteReturnFocus;
    pendingEntryDeleteReturnFocus = null;
    if (target && document.contains(target) && typeof target.focus === "function") target.focus();
    if (resolve) resolve(!!confirmed);
}

function openEntryDeleteModal(entry, trigger) {
    if (!entryDeleteModal || typeof entryDeleteModal.showModal !== "function") {
        return Promise.resolve(window.confirm('Delete "' + entry.label + '"?'));
    }
    if (pendingEntryDeleteResolve) closeEntryDeleteModal(false);
    pendingEntryDeleteId = entry.id;
    pendingEntryDeleteReturnFocus = trigger || document.activeElement;
    if (entryDeleteTitleEl) entryDeleteTitleEl.textContent = 'Delete "' + entry.label + '"?';
    if (entryDeleteTextEl) entryDeleteTextEl.textContent = entryDeleteMessage(entry);
    if (entryDeleteCancelBtn) entryDeleteCancelBtn.disabled = false;
    if (entryDeleteConfirmBtn) entryDeleteConfirmBtn.disabled = false;
    entryDeleteModal.showModal();
    if (entryDeleteCancelBtn) entryDeleteCancelBtn.focus();
    return new Promise((resolve) => { pendingEntryDeleteResolve = resolve; });
}

function syncEntryDeleteModal() {
    if (!pendingEntryDeleteId) return;
    const entry = entries.find((item) => item.id === pendingEntryDeleteId);
    if (!entry) {
        closeEntryDeleteModal(false);
        return;
    }
    if (entryDeleteTitleEl) entryDeleteTitleEl.textContent = 'Delete "' + entry.label + '"?';
    if (entryDeleteTextEl) entryDeleteTextEl.textContent = entryDeleteMessage(entry);
}

async function deleteEntry(id, trigger) {
    if (saving || entrySaving) return;
    const entry = entries.find((item) => item.id === id);
    if (!entry) return;
    const confirmed = await openEntryDeleteModal(entry, trigger);
    if (!confirmed || saving || entrySaving) return;
    const next = entries.filter((item) => item.id !== id);
    entrySaving = true;
    showError(entriesErrorEl, "");
    try {
        await saveFinanceToCloud({ entries: next });
        entries = next;
        queuedCloudGoals = null;
        if (editingEntryId === id) resetEntryForm();
        render();
        setFinanceStatus("Entry deleted.", false);
    } catch (err) {
        console.error("Revenue Tracker entry delete failed:", err);
        showError(entriesErrorEl, financeSaveErrorMessage(err));
    } finally {
        entrySaving = false;
        endSave();
    }
}

async function logRecurringPayment(id) {
    if (saving || entrySaving) return;
    const rec = entries.find((item) => item.id === id);
    if (!rec || rec.type !== "income" || !rec.recurring) return;
    const today = todayStr();
    const base = isDateStr(rec.nextDate) ? rec.nextDate : today;
    const logged = {
        id: makeId(),
        type: "income",
        date: today,
        label: rec.label,
        category: rec.category,
        amount: rec.amount,
        recurring: false,
        interval: "",
        nextDate: ""
    };
    const next = entries.map((item) => item.id === id
        ? Object.assign({}, item, { nextDate: addIntervalToDate(base, rec.interval) })
        : item
    ).concat([logged]);
    entrySaving = true;
    showError(entriesErrorEl, "");
    try {
        await saveFinanceToCloud({ entries: next });
        entries = next;
        queuedCloudGoals = null;
        render();
        setFinanceStatus("Payment logged for " + rec.label + ".", false);
    } catch (err) {
        console.error("Revenue Tracker recurring payment failed:", err);
        showError(entriesErrorEl, financeSaveErrorMessage(err));
        setFinanceStatus("Could not log the payment.", true);
    } finally {
        entrySaving = false;
        endSave();
    }
}

async function submitTaxRate(event) {
    if (event) event.preventDefault();
    if (saving || entrySaving) return;
    showError(taxErrorEl, "");
    const raw = taxRateInput ? taxRateInput.value.trim() : "";
    const n = Number(raw);
    if (raw === "" || !isFinite(n) || n < 0 || n > 100) {
        showError(taxErrorEl, "Enter a tithe rate from 0 to 100.");
        if (taxRateInput) taxRateInput.focus();
        return;
    }
    const rate = Math.round(n * 100) / 100;
    entrySaving = true;
    try {
        await saveFinanceToCloud({ taxRate: rate });
        taxRate = rate;
        queuedCloudGoals = null;
        renderFinance();
        setFinanceStatus("Tithe rate saved.", false);
    } catch (err) {
        console.error("Revenue Tracker tithe save failed:", err);
        showError(taxErrorEl, financeSaveErrorMessage(err));
    } finally {
        entrySaving = false;
        endSave();
    }
}

function csvEscape(value) {
    const text = String(value == null ? "" : value);
    return /[",\r\n]/.test(text) ? '"' + text.replace(/"/g, '""') + '"' : text;
}

function exportEntriesCsv() {
    const sorted = entries.slice().sort((a, b) => {
        const byDate = String(a.date || "").localeCompare(String(b.date || ""));
        return byDate !== 0 ? byDate : String(a.id).localeCompare(String(b.id));
    });
    const lines = ["Date,Type,Label,Category,Amount,Recurring,Interval,Next date"];
    sorted.forEach((entry) => {
        lines.push([
            entry.date,
            entry.type === "income" ? "Income" : "Expense",
            entry.label,
            entry.category,
            Number(entry.amount).toFixed(2),
            entry.recurring ? "Yes" : "No",
            entry.recurring ? entry.interval : "",
            entry.recurring ? entry.nextDate : ""
        ].map(csvEscape).join(","));
    });
    const csv = lines.join("\r\n") + "\r\n";
    const blob = new Blob([csv], { type: "text/csv;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = "everglade-finances-" + todayStr() + ".csv";
    document.body.appendChild(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1500);
    setFinanceStatus("CSV exported.", false);
}

/* ---------- sign in and load goals ---------- */

async function enterApp(user) {
    stopGoalsListener();
    closeDeleteModal(false);
    closeSavedWarning(false);
    closeMoneyModal(false);
    currentUid = user.uid;
    goals = [];
    savingsLog = [];
    entries = [];
    taxRate = 25;
    monthFilter = "this";
    editingId = null;
    entrySaving = false;
    showError(errorEl, "");
    showError(listErrorEl, "");
    showError(entriesErrorEl, "");
    showError(taxErrorEl, "");
    setFinanceStatus("", false);
    if (formEl) formEl.reset();
    resetEntryForm();
    showView(loadingView);

    try {
        const fb = await loadFirebase();
        const ref = fb.dbMod.doc(fb.db, COLLECTION, user.uid);
        const snap = await fb.dbMod.getDoc(ref);
        const docData = snap.exists() ? snap.data() : {};
        const cloudGoals = normalizeGoals(docData.goals);
        const localGoals = loadLocalGoals();
        savingsLog = logFromDoc(docData) || [];
        entries = normalizeEntries(docData.entries);
        taxRate = normalizeTaxRate(docData.taxRate);

        if (cloudGoals.length === 0 && localGoals.length > 0) {
            /* First sign-in on this browser: move saved browser goals into Firebase. */
            const seedSaved = totalSaved(localGoals);
            const seedLog = seedSaved > 0 ? [{ at: new Date().toISOString(), delta: seedSaved }] : [];
            await fb.dbMod.setDoc(ref, {
                goals: localGoals,
                savingsLog: seedLog,
                updatedAt: fb.dbMod.serverTimestamp()
            }, { merge: true });
            goals = localGoals;
            savingsLog = seedLog;
            try { localStorage.removeItem(OLD_STORAGE_KEY); } catch (e) { /* ignore */ }
        } else {
            goals = cloudGoals;
            if (snap.exists() && !Array.isArray(docData.savingsLog)) {
                /* Older records have no money history. Start it with the money saved today. */
                const savedNow = totalSaved(goals);
                const seedLog = savedNow > 0 ? [{ at: new Date().toISOString(), delta: savedNow }] : [];
                try {
                    await fb.dbMod.setDoc(ref, { savingsLog: seedLog }, { merge: true });
                } catch (e) { /* the chart still shows the money saved today */ }
                savingsLog = seedLog;
            }
        }

        attachGoalsListener(fb, ref, user.uid);
        render();
        showView(appView);
    } catch (err) {
        console.error("Revenue Tracker load failed:", err);
        stopGoalsListener();
        closeDeleteModal(false);
        closeSavedWarning(false);
        closeMoneyModal(false);
        currentUid = null;
        let message = "Could not load your goals right now. Check your internet connection and try again.";
        if (err && err.code === "permission-denied") {
            message = "Signed in, but Firestore blocked your goals. Add the revenue rule in Firebase Console (Firestore → Rules), then sign in again.";
        }
        try {
            const fb = await loadFirebase();
            await fb.authMod.signOut(fb.auth);
        } catch (e) { /* ignore */ }
        setStatus(message, "error");
        showView(loginView);
    }
}

if (loginForm) {
    loginForm.addEventListener("submit", async (event) => {
        event.preventDefault();
        const email = emailInput ? emailInput.value.trim() : "";
        const pass = passInput ? passInput.value : "";
        if (!EMAIL_RE.test(email)) {
            setStatus("Type your email address.", "error");
            if (emailInput) emailInput.focus();
            return;
        }
        if (!pass) {
            setStatus("Type your password.", "error");
            if (passInput) passInput.focus();
            return;
        }
        setLoginBusy(true);
        setStatus("Signing in…");
        try {
            const fb = await loadFirebase();
            await fb.authMod.signInWithEmailAndPassword(fb.auth, email, pass);
            if (passInput) passInput.value = "";
            /* onAuthStateChanged picks up the sign-in and loads the goals. */
        } catch (err) {
            console.warn("Sign-in failed:", err && err.code);
            setStatus(friendlyAuthError(err), "error");
        } finally {
            setLoginBusy(false);
        }
    });
}

if (forgotBtn) {
    forgotBtn.addEventListener("click", async () => {
        const email = emailInput ? emailInput.value.trim() : "";
        if (!EMAIL_RE.test(email)) {
            setStatus("Type your email above first, then click Forgot your password.", "error");
            if (emailInput) emailInput.focus();
            return;
        }
        setStatus("Sending reset email…");
        try {
            const fb = await loadFirebase();
            await fb.authMod.sendPasswordResetEmail(fb.auth, email);
            setStatus("If that email has an account, a reset link is on its way. Check your inbox and spam folder.", "ok");
        } catch (err) {
            const code = err && err.code ? err.code : "";
            if (code === "auth/user-not-found" || code === "auth/invalid-credential") {
                setStatus("If that email has an account, a reset link is on its way. Check your inbox and spam folder.", "ok");
            } else if (code === "auth/invalid-email") {
                setStatus("Type a valid email address.", "error");
            } else if (code === "auth/too-many-requests") {
                setStatus("Too many tries. Wait a few minutes and try again.", "error");
            } else if (code === "auth/operation-not-allowed" || code === "auth/configuration-not-found" || code === "auth/unauthorized-domain") {
                setStatus("Password reset is not turned on yet. Email " + HELPER_EMAIL + " for help.", "error");
            } else {
                setStatus("Could not send the reset email. Check your internet connection and try again.", "error");
            }
        }
    });
}

if (signOutBtn) {
    signOutBtn.addEventListener("click", async () => {
        setStatus("");
        stopGoalsListener();
        closeDeleteModal(false);
        closeSavedWarning(false);
        closeMoneyModal(false);
        currentUid = null;
        goals = [];
        savingsLog = [];
        entries = [];
        taxRate = 25;
        monthFilter = "this";
        editingId = null;
        entrySaving = false;
        closeEntryDeleteModal(false);
        resetEntryForm();
        if (entryDeleteModal && entryDeleteModal.open) entryDeleteModal.close();
        try {
            const fb = await loadFirebase();
            await fb.authMod.signOut(fb.auth);
        } catch (e) { /* ignore */ }
        showView(loginView);
    });
}

/* ---------- form and list events ---------- */

if (formEl) {
    formEl.addEventListener("submit", addGoal);
    formEl.addEventListener("input", () => showError(errorEl, ""));
}

if (listEl) {
    listEl.addEventListener("click", (event) => {
        const button = event.target.closest("[data-action]");
        if (!button) return;

        const card = button.closest(".goal-card");
        if (!card) return;
        const id = card.getAttribute("data-id");
        const action = button.getAttribute("data-action");

        if (action === "edit") startEdit(id);
        else if (action === "delete") deleteGoal(id, button);
        else if (action === "add-money") openMoneyModal(id, "add", button);
        else if (action === "take-money") openMoneyModal(id, "take", button);
        else if (action === "cancel") cancelEdit();
    });

    listEl.addEventListener("submit", (event) => {
        const form = event.target.closest(".goal-edit-form");
        if (!form) return;
        event.preventDefault();
        const card = form.closest(".goal-card");
        if (!card) return;
        saveEdit(card.getAttribute("data-id"), form);
    });

    listEl.addEventListener("input", (event) => {
        const form = event.target.closest(".goal-edit-form");
        if (!form) return;
        showError(form.querySelector(".goal-edit-error"), "");
    });

    listEl.addEventListener("keydown", (event) => {
        if (event.key !== "Escape") return;
        if (!event.target.closest(".goal-edit-form")) return;
        cancelEdit();
    });
}

/* ---------- business finances events ---------- */

if (finMonthEl) {
    finMonthEl.addEventListener("change", () => {
        monthFilter = finMonthEl.value || "this";
        renderFinance();
    });
}

if (exportEntriesBtn) exportEntriesBtn.addEventListener("click", exportEntriesCsv);

if (taxForm) {
    taxForm.addEventListener("submit", submitTaxRate);
}
if (taxRateInput) {
    taxRateInput.addEventListener("input", () => showError(taxErrorEl, ""));
}

if (entryForm) {
    entryForm.addEventListener("submit", submitEntry);
    entryForm.addEventListener("input", () => showError(entryErrorEl, ""));
}
if (entryTypeEl) {
    entryTypeEl.addEventListener("change", () => {
        populateCategorySelect(entryTypeEl.value, "");
        syncRecurringFields();
        showError(entryErrorEl, "");
    });
}
if (entryRecurringEl) {
    entryRecurringEl.addEventListener("change", () => {
        syncRecurringFields();
        showError(entryErrorEl, "");
    });
}
if (entryCancelBtn) entryCancelBtn.addEventListener("click", cancelEntryEdit);

function handleEntryAction(event) {
    const button = event.target.closest("[data-action]");
    if (!button) return;
    const id = button.getAttribute("data-id");
    const action = button.getAttribute("data-action");
    if (action === "edit-entry") startEditEntry(id);
    else if (action === "delete-entry") deleteEntry(id, button);
    else if (action === "log-recurring") logRecurringPayment(id);
}
if (entriesListEl) entriesListEl.addEventListener("click", handleEntryAction);
if (recurringListEl) recurringListEl.addEventListener("click", handleEntryAction);

if (entryDeleteModal) {
    entryDeleteModal.addEventListener("cancel", (event) => {
        event.preventDefault();
        closeEntryDeleteModal(false);
    });
    entryDeleteModal.addEventListener("close", () => {
        if (pendingEntryDeleteResolve) closeEntryDeleteModal(false);
    });
    entryDeleteModal.addEventListener("click", (event) => {
        if (event.target === entryDeleteModal) closeEntryDeleteModal(false);
    });
}
if (entryDeleteCancelBtn) entryDeleteCancelBtn.addEventListener("click", () => closeEntryDeleteModal(false));
if (entryDeleteConfirmBtn) entryDeleteConfirmBtn.addEventListener("click", () => closeEntryDeleteModal(true));

resetEntryForm();

if (deleteModal) {
    deleteModal.addEventListener("cancel", (event) => {
        event.preventDefault();
        closeDeleteModal(false);
    });
    deleteModal.addEventListener("close", () => {
        if (pendingDeleteResolve) closeDeleteModal(false);
    });
    deleteModal.addEventListener("click", (event) => {
        if (event.target === deleteModal) closeDeleteModal(false);
    });
}
if (deleteCancelBtn) deleteCancelBtn.addEventListener("click", () => closeDeleteModal(false));
if (deleteConfirmBtn) deleteConfirmBtn.addEventListener("click", () => closeDeleteModal(true));

if (warnModal) {
    warnModal.addEventListener("cancel", (event) => {
        event.preventDefault();
        closeSavedWarning(false);
    });
    warnModal.addEventListener("close", () => {
        if (warnResolve) closeSavedWarning(false);
    });
    warnModal.addEventListener("click", (event) => {
        if (event.target === warnModal) closeSavedWarning(false);
    });
}
if (warnCancelBtn) warnCancelBtn.addEventListener("click", () => closeSavedWarning(false));
if (warnConfirmBtn) warnConfirmBtn.addEventListener("click", () => closeSavedWarning(true));

if (moneyModal) {
    moneyModal.addEventListener("cancel", (event) => {
        event.preventDefault();
        if (!saving) closeMoneyModal();
    });
    moneyModal.addEventListener("close", () => {
        if (moneyGoalId && !moneyModal.open) {
            moneyGoalId = null;
            moneyReturnFocus = null;
        }
    });
    moneyModal.addEventListener("click", (event) => {
        if (event.target === moneyModal && !saving) closeMoneyModal();
    });
}
if (moneyForm) moneyForm.addEventListener("submit", applyMoney);
if (moneyInput) moneyInput.addEventListener("input", () => showError(moneyErrorEl, ""));
if (moneyCancelBtn) moneyCancelBtn.addEventListener("click", () => { if (!saving) closeMoneyModal(); });

/* ---------- start: restore signed-in user ---------- */

(async () => {
    try {
        const fb = await loadFirebase();
        fb.authMod.onAuthStateChanged(fb.auth, (user) => {
            if (user) {
                if (user.uid !== currentUid) enterApp(user);
            } else {
                stopGoalsListener();
                closeDeleteModal(false);
                closeSavedWarning(false);
                closeMoneyModal(false);
                closeEntryDeleteModal(false);
                if (entryDeleteModal && entryDeleteModal.open) entryDeleteModal.close();
                currentUid = null;
                goals = [];
                savingsLog = [];
                entries = [];
                taxRate = 25;
                monthFilter = "this";
                editingId = null;
                entrySaving = false;
                resetEntryForm();
                showView(loginView);
            }
        });
    } catch (err) {
        console.error("Revenue Tracker could not start:", err);
        setStatus("Could not connect. Check your internet connection and try again.", "error");
        showView(loginView);
    }
})();
