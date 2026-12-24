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
    if (totalEl) {
        totalEl.textContent = "Total: " + formatMoney(Math.round(total * 100) / 100);
        totalEl.hidden = false;
    }
    if (savedTotalEl) {
        savedTotalEl.textContent = "Saved: " + formatMoney(Math.round(saved * 100) / 100);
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

function render() {
    listEl.textContent = "";
    emptyEl.hidden = goals.length > 0;

    goals.forEach((goal) => {
        listEl.appendChild(goal.id === editingId ? buildEditItem(goal) : buildViewItem(goal));
    });

    renderSummary();
    renderSavingsChart();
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

    const savedText = document.createElement("span");
    savedText.className = "goal-saved";
    savedText.textContent = formatMoney(goal.saved) + " of " + formatMoney(goal.amount) + " saved";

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
    if (queued) applyIncomingGoals(queued.goals, queued.log);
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

function applyIncomingGoals(cloudGoals, cloudLog) {
    const nextLog = cloudLog || savingsLog;
    if (sameGoals(cloudGoals, goals) && sameSavingsLog(nextLog, savingsLog)) return;
    const draft = captureEditDraft();
    goals = cloudGoals;
    savingsLog = nextLog;
    if (editingId && !goals.some((goal) => goal.id === editingId)) editingId = null;
    syncDeleteModal();
    syncSavedWarning();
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
            if (saving) {
                queuedCloudGoals = { goals: cloudGoals, log: cloudLog };
                return;
            }
            applyIncomingGoals(cloudGoals, cloudLog);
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

/* ---------- sign in and load goals ---------- */

async function enterApp(user) {
    stopGoalsListener();
    closeDeleteModal(false);
    closeSavedWarning(false);
    closeMoneyModal(false);
    currentUid = user.uid;
    goals = [];
    savingsLog = [];
    editingId = null;
    showError(errorEl, "");
    showError(listErrorEl, "");
    if (formEl) formEl.reset();
    showView(loadingView);

    try {
        const fb = await loadFirebase();
        const ref = fb.dbMod.doc(fb.db, COLLECTION, user.uid);
        const snap = await fb.dbMod.getDoc(ref);
        const docData = snap.exists() ? snap.data() : {};
        const cloudGoals = normalizeGoals(docData.goals);
        const localGoals = loadLocalGoals();
        savingsLog = logFromDoc(docData) || [];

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
        editingId = null;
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
                currentUid = null;
                goals = [];
                savingsLog = [];
                editingId = null;
                showView(loginView);
            }
        });
    } catch (err) {
        console.error("Revenue Tracker could not start:", err);
        setStatus("Could not connect. Check your internet connection and try again.", "error");
        showView(loginView);
    }
})();
