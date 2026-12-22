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

let goals = [];
let editingId = null;
let currentUid = null;
let saving = false;
let liveListenerStop = null;
let queuedCloudGoals = null;
let pendingDeleteId = null;
let pendingDeleteResolve = null;
let pendingDeleteReturnFocus = null;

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

function normalizeGoals(raw) {
    if (!Array.isArray(raw)) return [];
    return raw
        .filter((item) => item && typeof item === "object")
        .map((item) => ({
            id: String(item.id || makeId()),
            name: String(item.name || "").slice(0, 60),
            amount: Number(item.amount)
        }))
        .filter((item) => item.name && isFinite(item.amount) && item.amount > 0 && item.amount <= MAX_AMOUNT);
}

function sameGoals(a, b) {
    if (a.length !== b.length) return false;
    for (let i = 0; i < a.length; i++) {
        if (a[i].id !== b[i].id || a[i].name !== b[i].name || a[i].amount !== b[i].amount) return false;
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

    if (!totalEl) return;
    if (count === 0) {
        totalEl.textContent = "";
        totalEl.hidden = true;
        return;
    }

    const total = goals.reduce((sum, goal) => sum + goal.amount, 0);
    totalEl.textContent = "Total: " + formatMoney(Math.round(total * 100) / 100);
    totalEl.hidden = false;
}

function render() {
    listEl.textContent = "";
    emptyEl.hidden = goals.length > 0;

    goals.forEach((goal) => {
        listEl.appendChild(goal.id === editingId ? buildEditItem(goal) : buildViewItem(goal));
    });

    renderSummary();
}

function buildViewItem(goal) {
    const li = document.createElement("li");
    li.className = "goal-card";
    li.setAttribute("data-id", goal.id);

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

    li.appendChild(main);
    li.appendChild(actions);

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
    await fb.dbMod.setDoc(ref, {
        goals: nextGoals,
        updatedAt: fb.dbMod.serverTimestamp()
    });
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
    if (queued) applyIncomingGoals(queued);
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

function applyIncomingGoals(cloudGoals) {
    if (sameGoals(cloudGoals, goals)) return;
    const draft = captureEditDraft();
    goals = cloudGoals;
    if (editingId && !goals.some((goal) => goal.id === editingId)) editingId = null;
    syncDeleteModal();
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
            const cloudGoals = snap.exists() ? normalizeGoals(snap.data().goals) : [];
            if (saving) {
                queuedCloudGoals = cloudGoals;
                return;
            }
            applyIncomingGoals(cloudGoals);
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

    const next = goals.concat([{ id: makeId(), name: result.name, amount: result.amount }]);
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
        item.id === id ? { id: item.id, name: result.name, amount: result.amount } : item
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

async function deleteGoal(id, trigger) {
    if (saving) return;
    const goal = goals.find((item) => item.id === id);
    if (!goal) return;

    const confirmed = await openDeleteModal(goal, trigger);
    if (!confirmed || saving) return;
    if (!goals.some((item) => item.id === id)) return;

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
    currentUid = user.uid;
    goals = [];
    editingId = null;
    showError(errorEl, "");
    showError(listErrorEl, "");
    if (formEl) formEl.reset();
    showView(loadingView);

    try {
        const fb = await loadFirebase();
        const ref = fb.dbMod.doc(fb.db, COLLECTION, user.uid);
        const snap = await fb.dbMod.getDoc(ref);
        const cloudGoals = snap.exists() ? normalizeGoals(snap.data().goals) : [];
        const localGoals = loadLocalGoals();

        if (cloudGoals.length === 0 && localGoals.length > 0) {
            /* First sign-in on this browser: move saved browser goals into Firebase. */
            await fb.dbMod.setDoc(ref, {
                goals: localGoals,
                updatedAt: fb.dbMod.serverTimestamp()
            });
            goals = localGoals;
            try { localStorage.removeItem(OLD_STORAGE_KEY); } catch (e) { /* ignore */ }
        } else {
            goals = cloudGoals;
        }

        attachGoalsListener(fb, ref, user.uid);
        render();
        showView(appView);
    } catch (err) {
        console.error("Revenue Tracker load failed:", err);
        stopGoalsListener();
        closeDeleteModal(false);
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
        currentUid = null;
        goals = [];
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
                currentUid = null;
                goals = [];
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
