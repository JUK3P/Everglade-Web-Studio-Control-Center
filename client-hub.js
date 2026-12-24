/* Everglade Web Studio - Client Hub
   Local CRM for clients, deals, proposals, invoices, and notes.
   All records stay in this browser on this device (localStorage). */

(function () {
    'use strict';

    var STORAGE_KEY = 'ewsClientHub';
    var EMAIL_RE = /^\S+@\S+\.\S+$/;
    var DATE_RE = /^\d{4}-\d{2}-\d{2}$/;
    var MAX_MONEY = 1000000000;
    var FIREBASE_CONFIG = {
        apiKey: "AIzaSyAfgVjED5cDZFttjZXzgC5d6-c_BtaqnKI",
        authDomain: "everglade-client-portal.firebaseapp.com",
        projectId: "everglade-client-portal",
        storageBucket: "everglade-client-portal.firebasestorage.app",
        messagingSenderId: "917902138649",
        appId: "1:917902138649:web:07bb59c1bbdb084cd6b988"
    };
    var SDK = "https://www.gstatic.com/firebasejs/10.12.5";
    var HELPER_EMAIL = "julian.kepner@icloud.com";
    var CLOUD_ROOT = "clientHub";
    var CLOUD_RECORDS = "records";
    var HANDOFF_KEY = "ews-clientHub-handoff";
    var IG_STORAGE_KEY = "ews-invoices";
    /* Google OAuth Web client ID for Gmail read access. Leave empty to paste it inside Client Hub. */
    var GMAIL_CLIENT_ID = '';
    var GMAIL_SCOPE = 'https://www.googleapis.com/auth/gmail.readonly';
    var GMAIL_CLIENT_KEY = 'ews-gmail-client-id';
    var GMAIL_TOKEN_KEY = 'ews-gmail-token';
    var GMAIL_API = 'https://gmail.googleapis.com/gmail/v1/users/me';
    var GMAIL_MAX = 8;
    /* Microsoft (Outlook) app registration: Application (client) ID. Leave empty to paste it inside Client Hub. */
    var OUTLOOK_CLIENT_ID = '';
    var OUTLOOK_CLIENT_KEY = 'ews-outlook-client-id';
    var OUTLOOK_TOKEN_KEY = 'ews-outlook-token';
    var OUTLOOK_PENDING_KEY = 'ews-outlook-pending';
    var OUTLOOK_RETURN_KEY = 'ews-outlook-return';
    var OUTLOOK_AUTH = 'https://login.microsoftonline.com/common/oauth2/v2.0/authorize';
    var OUTLOOK_TOKEN = 'https://login.microsoftonline.com/common/oauth2/v2.0/token';
    var OUTLOOK_API = 'https://graph.microsoft.com/v1.0/me/messages';
    var OUTLOOK_SCOPE = 'openid profile Mail.Read';
    var OUTLOOK_MAX = 8;
    /* iCloud Mail relay (Cloudflare Worker in control-center/mail-relay). Leave empty to paste it inside Client Hub. */
    var ICLOUD_RELAY_URL = '';
    var ICLOUD_RELAY_KEY = 'ews-icloud-relay';
    var ICLOUD_LOGIN_KEY = 'ews-icloud-login';
    var REVENUE_ROOT = 'revenue';

    var STAGES = [
        { id: 'lead', label: 'Lead' },
        { id: 'contacted', label: 'Contacted' },
        { id: 'proposal', label: 'Proposal sent' },
        { id: 'negotiation', label: 'Negotiation' },
        { id: 'won', label: 'Won' },
        { id: 'lost', label: 'Lost' }
    ];
    var CLIENT_STATUS = [
        { id: 'lead', label: 'Lead' },
        { id: 'active', label: 'Active client' },
        { id: 'inactive', label: 'Inactive' }
    ];
    var PROPOSAL_STATUS = [
        { id: 'draft', label: 'Draft' },
        { id: 'sent', label: 'Sent' },
        { id: 'accepted', label: 'Accepted' },
        { id: 'declined', label: 'Declined' }
    ];
    var INVOICE_STATUS = [
        { id: 'draft', label: 'Draft' },
        { id: 'sent', label: 'Sent' },
        { id: 'paid', label: 'Paid' }
    ];
    var NOTE_TYPES = [
        { id: 'note', label: 'Note' },
        { id: 'call', label: 'Call' },
        { id: 'meeting', label: 'Meeting' },
        { id: 'email', label: 'Email' },
        { id: 'followup', label: 'Follow-up' }
    ];
    var TYPE_INFO = {
        client: { collection: 'clients', noun: 'client' },
        deal: { collection: 'deals', noun: 'deal' },
        proposal: { collection: 'proposals', noun: 'proposal' },
        invoice: { collection: 'invoices', noun: 'invoice' },
        note: { collection: 'notes', noun: 'note' }
    };
    var VIEWS = ['overview', 'pipeline', 'clients', 'proposals', 'invoices', 'notes'];
    var KIND_BY_COLLECTION = {
        clients: 'client',
        deals: 'deal',
        proposals: 'proposal',
        invoices: 'invoice',
        notes: 'note'
    };

    var data = emptyData();
    var editing = null;
    var confirmCb = null;
    var drawerClientId = null;
    var drawerReturnFocus = null;
    var clientQuery = '';
    var dragDealId = null;
    var dragScrollRaf = 0;
    var dragScrollDir = 0;
    var toastTimer = null;
    var currentUid = null;
    var saving = false;
    var fbPromise = null;
    var liveListenerStop = null;
    var queuedSnapshot = null;
    var loadingView = $('loading-view');
    var loginView = $('login-view');
    var appView = $('app-view');
    var gmailState = gmailEmpty('', 'idle');
    var gmailReqId = 0;
    var outlookState = gmailEmpty('', 'idle');
    var outlookReqId = 0;
    var icloudState = gmailEmpty('', 'idle');
    var icloudReqId = 0;
    var gisPromise = null;

    /* ---------- helpers ---------- */

    function $(id) {
        return document.getElementById(id);
    }

    function makeId() {
        return Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 8);
    }

    function esc(value) {
        return String(value == null ? '' : value).replace(/[&<>"']/g, function (ch) {
            if (ch === '&') return '&amp;';
            if (ch === '<') return '&lt;';
            if (ch === '>') return '&gt;';
            if (ch === '"') return '&quot;';
            return '&#39;';
        });
    }

    function pad2(n) {
        return n < 10 ? '0' + n : String(n);
    }

    function todayStr() {
        var d = new Date();
        return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate());
    }

    function parseMoney(value) {
        var text = String(value == null ? '' : value).replace(/[$,\s]/g, '');
        if (!text) return 0;
        var n = Number(text);
        if (!isFinite(n) || n < 0 || n > MAX_MONEY) return null;
        return Math.round(n * 100) / 100;
    }

    function formatMoney(amount) {
        var n = Number(amount) || 0;
        var whole = Math.abs(n - Math.round(n)) < 0.005;
        try {
            return new Intl.NumberFormat('en-US', {
                style: 'currency',
                currency: 'USD',
                minimumFractionDigits: whole ? 0 : 2,
                maximumFractionDigits: whole ? 0 : 2
            }).format(n);
        } catch (e) {
            return '$' + (whole ? String(Math.round(n)) : n.toFixed(2));
        }
    }

    function isDateStr(value) {
        if (!DATE_RE.test(String(value || ''))) return false;
        var parts = String(value).split('-');
        var d = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
        return d.getFullYear() === Number(parts[0]) && d.getMonth() === Number(parts[1]) - 1 && d.getDate() === Number(parts[2]);
    }

    function formatDate(value) {
        var s = String(value || '');
        if (!s) return '';
        var d = new Date(s.length === 10 ? s + 'T00:00:00' : s);
        if (isNaN(d.getTime())) return s;
        try {
            return d.toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' });
        } catch (e) {
            return s;
        }
    }

    function formatDateTime(value) {
        var d = new Date(value || '');
        if (isNaN(d.getTime())) return '';
        try {
            return d.toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' }) +
                ' · ' + d.toLocaleTimeString('en-US', { hour: 'numeric', minute: '2-digit' });
        } catch (e) {
            return '';
        }
    }

    function clip(text, max) {
        var s = String(text || '');
        return s.length > max ? s.slice(0, max - 1).trim() + '…' : s;
    }

    function labelFor(list, id, fallback) {
        for (var i = 0; i < list.length; i++) {
            if (list[i].id === id) return list[i].label;
        }
        return fallback || '';
    }

    function validChoice(list, value, fallback) {
        for (var i = 0; i < list.length; i++) {
            if (list[i].id === value) return value;
        }
        return fallback;
    }

    function sum(list) {
        return list.reduce(function (total, n) { return total + (Number(n) || 0); }, 0);
    }

    function capitalize(text) {
        var s = String(text || '');
        return s ? s.charAt(0).toUpperCase() + s.slice(1) : s;
    }

    /* ---------- storage ---------- */

    function recArray(list) {
        if (!Array.isArray(list)) return [];
        return list.filter(function (item) {
            return item && typeof item === 'object' && item.id && typeof item.id === 'string';
        });
    }

    function normalizeData(raw) {
        if (!raw || typeof raw !== 'object') raw = {};
        return {
            clients: recArray(raw.clients),
            deals: recArray(raw.deals),
            proposals: recArray(raw.proposals),
            invoices: recArray(raw.invoices),
            notes: recArray(raw.notes)
        };
    }

    function emptyData() {
        return { clients: [], deals: [], proposals: [], invoices: [], notes: [] };
    }

    function loadLocalData() {
        var raw = null;
        try {
            raw = JSON.parse(localStorage.getItem(STORAGE_KEY) || 'null');
        } catch (e) {
            raw = null;
        }
        return normalizeData(raw);
    }

    function clearLocalData() {
        try { localStorage.removeItem(STORAGE_KEY); } catch (e) { /* ignore */ }
    }

    function countRecords(store) {
        return store.clients.length + store.deals.length + store.proposals.length +
            store.invoices.length + store.notes.length;
    }

    function sameStore(a, b) {
        try {
            return JSON.stringify(a) === JSON.stringify(b);
        } catch (e) {
            return false;
        }
    }

    function findRec(type, id) {
        var info = TYPE_INFO[type];
        if (!info) return null;
        var list = data[info.collection];
        for (var i = 0; i < list.length; i++) {
            if (list[i].id === id) return list[i];
        }
        return null;
    }

    function applyLocalRecord(type, rec) {
        var list = data[TYPE_INFO[type].collection];
        for (var i = 0; i < list.length; i++) {
            if (list[i].id === rec.id) {
                list[i] = rec;
                return;
            }
        }
        list.push(rec);
    }

    /* ---------- firebase (loaded only when needed) ---------- */

    function loadFirebase() {
        if (fbPromise) return fbPromise;
        fbPromise = (async function () {
            var mods = await Promise.all([
                import(SDK + "/firebase-app.js"),
                import(SDK + "/firebase-auth.js"),
                import(SDK + "/firebase-firestore.js")
            ]);
            var appMod = mods[0];
            var authMod = mods[1];
            var dbMod = mods[2];
            var app = appMod.initializeApp(FIREBASE_CONFIG);
            return {
                app: app,
                auth: authMod.getAuth(app),
                db: dbMod.getFirestore(app),
                authMod: authMod,
                dbMod: dbMod
            };
        })();
        fbPromise.catch(function () { fbPromise = null; });
        return fbPromise;
    }

    function friendlyAuthError(err) {
        var code = err && err.code ? err.code : "";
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

    function syncErrorMessage(err) {
        if (err && err.code === "permission-denied") {
            return "Firestore blocked this change. Add the clientHub rule in Firebase Console (Firestore → Rules), then try again.";
        }
        if (err && err.code === "unauthenticated") {
            return "You are signed out. Sign in again to save.";
        }
        return "Could not save. Check your internet connection and try again.";
    }

    /* ---------- cloud records ---------- */

    function recordToCloud(kind, rec) {
        var out = Object.assign({}, rec);
        delete out.id;
        out.kind = kind;
        return out;
    }

    function recordFromCloud(kind, id, raw, knownClients) {
        raw = raw || {};
        var base = {
            id: id,
            createdAt: typeof raw.createdAt === "string" && raw.createdAt ? raw.createdAt : new Date().toISOString()
        };
        var fields = {};
        Object.keys(raw).forEach(function (key) {
            if (key === "kind" || key === "id" || key === "createdAt") return;
            var value = raw[key];
            fields[key] = value == null ? "" : String(value);
        });
        var result = buildRecord(kind, fields, base, knownClients);
        if (result.error) return null;
        if (result.record.updatedAt && typeof raw.updatedAt === "string" && raw.updatedAt) {
            result.record.updatedAt = raw.updatedAt;
        }
        return result.record;
    }

    function recordsFromSnapshot(snap) {
        var next = emptyData();
        var pending = [];
        snap.forEach(function (docSnap) {
            var raw = docSnap.data() || {};
            if (TYPE_INFO[raw.kind]) {
                pending.push({ kind: raw.kind, id: docSnap.id, raw: raw });
            }
        });
        pending.filter(function (item) { return item.kind === "client"; }).forEach(function (item) {
            var rec = recordFromCloud(item.kind, item.id, item.raw, []);
            if (rec) next.clients.push(rec);
        });
        pending.filter(function (item) { return item.kind !== "client"; }).forEach(function (item) {
            var rec = recordFromCloud(item.kind, item.id, item.raw, next.clients);
            if (rec) next[TYPE_INFO[item.kind].collection].push(rec);
        });
        return next;
    }

    async function cloudPut(kind, rec) {
        var fb = await loadFirebase();
        if (!currentUid) throw { code: "unauthenticated" };
        var dbMod = fb.dbMod;
        var ref = dbMod.doc(fb.db, CLOUD_ROOT, currentUid, CLOUD_RECORDS, rec.id);
        await dbMod.setDoc(ref, recordToCloud(kind, rec));
    }

    async function cloudDeleteIds(ids) {
        if (!ids.length) return;
        var fb = await loadFirebase();
        if (!currentUid) throw { code: "unauthenticated" };
        var dbMod = fb.dbMod;
        for (var start = 0; start < ids.length; start += 400) {
            var batch = dbMod.writeBatch(fb.db);
            ids.slice(start, start + 400).forEach(function (id) {
                batch.delete(dbMod.doc(fb.db, CLOUD_ROOT, currentUid, CLOUD_RECORDS, id));
            });
            await batch.commit();
        }
    }

    async function cloudWriteOps(ops) {
        if (!ops.length) return;
        var fb = await loadFirebase();
        if (!currentUid) throw { code: "unauthenticated" };
        var dbMod = fb.dbMod;
        for (var start = 0; start < ops.length; start += 400) {
            var batch = dbMod.writeBatch(fb.db);
            ops.slice(start, start + 400).forEach(function (op) {
                var ref = dbMod.doc(fb.db, CLOUD_ROOT, currentUid, CLOUD_RECORDS, op.rec.id);
                batch.set(ref, recordToCloud(op.kind, op.rec));
            });
            await batch.commit();
        }
    }

    async function cloudWriteStore(store) {
        var ops = [];
        ["clients", "deals", "proposals", "invoices", "notes"].forEach(function (coll) {
            store[coll].forEach(function (rec) {
                ops.push({ kind: KIND_BY_COLLECTION[coll], rec: rec });
            });
        });
        await cloudWriteOps(ops);
    }

    async function cloudReplaceAll(store) {
        var existingIds = [];
        ["clients", "deals", "proposals", "invoices", "notes"].forEach(function (coll) {
            data[coll].forEach(function (rec) { existingIds.push(rec.id); });
        });
        await cloudDeleteIds(existingIds);
        await cloudWriteStore(store);
    }

    /* ---------- invoice generator import and handoff ---------- */

    function writeHandoff() {
        if (!currentUid) return;
        try {
            localStorage.setItem(HANDOFF_KEY, JSON.stringify({
                exportedAt: new Date().toISOString(),
                clients: data.clients.map(function (c) {
                    return { id: c.id, name: c.name, company: c.company, email: c.email };
                }),
                invoices: data.invoices
            }));
        } catch (e) { /* ignore */ }
    }

    function clearHandoff() {
        try { localStorage.removeItem(HANDOFF_KEY); } catch (e) { /* ignore */ }
    }

    function validDocId(value) {
        return typeof value === "string" && value.length > 0 && value.length <= 100 && value.indexOf("/") === -1;
    }

    function readInvoiceGeneratorInvoices() {
        var raw;
        try {
            raw = JSON.parse(localStorage.getItem(IG_STORAGE_KEY) || "[]");
        } catch (e) {
            return [];
        }
        if (!Array.isArray(raw)) return [];
        return raw.filter(function (inv) {
            return inv && typeof inv === "object" && String(inv.number || "").trim();
        });
    }

    function igInvoiceTotal(inv) {
        var items = Array.isArray(inv.items) ? inv.items : [];
        var total = items.reduce(function (sum, item) {
            var qty = Math.max(0, Number(item && item.quantity) || 0);
            var price = Math.max(0, Number(item && item.price) || 0);
            return sum + qty * price;
        }, 0);
        return Math.min(MAX_MONEY, Math.round(total * 100) / 100);
    }

    function igInvoiceNotes(inv) {
        var parts = [];
        var project = String(inv.projectName || "").trim();
        if (project) parts.push("Project: " + project);
        var items = (Array.isArray(inv.items) ? inv.items : []).map(function (item) {
            var desc = String(item && item.description || "").trim() || "Item";
            var qty = Math.max(0, Number(item && item.quantity) || 0);
            return qty !== 1 ? desc + " ×" + qty : desc;
        }).filter(Boolean);
        var itemsText = items.join(", ");
        if (itemsText) parts.push("Items: " + itemsText);
        var note = String(inv.notes || "").trim();
        if (note && !(itemsText && itemsText.indexOf(note) !== -1)) parts.push(note);
        return parts.join(" · ").slice(0, 2000);
    }

    function planIgImport(igInvoices) {
        var nowIso = new Date().toISOString();
        var clients = data.clients.slice();
        var byId = {};
        var byNumber = {};
        data.invoices.forEach(function (rec) {
            byId[rec.id] = rec;
            byNumber[String(rec.number || "").trim().toLowerCase()] = rec;
        });

        var newClients = [];
        var items = [];
        var created = 0;
        var updated = 0;
        var skipped = 0;

        function findClient(email, name, company) {
            var i;
            if (email) {
                for (i = 0; i < clients.length; i++) {
                    if (String(clients[i].email || "").toLowerCase() === email) return clients[i];
                }
            }
            if (name) {
                for (i = 0; i < clients.length; i++) {
                    if (String(clients[i].name || "").toLowerCase() === name) return clients[i];
                }
            }
            if (company) {
                for (i = 0; i < clients.length; i++) {
                    if (String(clients[i].company || "").toLowerCase() === company) return clients[i];
                }
            }
            return null;
        }

        igInvoices.forEach(function (inv) {
            var number = String(inv.number || "").trim().slice(0, 30);
            if (!number) { skipped++; return; }
            var igId = validDocId(inv.id) ? inv.id : "";
            var existing = (igId && byId[igId]) || byNumber[number.toLowerCase()] || null;

            var cName = String(inv.clientName || "").trim();
            var cEmail = String(inv.clientEmail || "").trim();
            var cCompany = String(inv.clientBusiness || "").trim();
            var client = findClient(cEmail.toLowerCase(), cName.toLowerCase(), cCompany.toLowerCase());
            if (!client && (cName || cEmail || cCompany)) {
                client = {
                    id: makeId(),
                    createdAt: nowIso,
                    name: (cName || cCompany || cEmail).slice(0, 80),
                    company: cCompany.slice(0, 80),
                    email: EMAIL_RE.test(cEmail) ? cEmail.slice(0, 120) : "",
                    phone: "",
                    status: "active",
                    source: "Invoice Generator",
                    notes: ""
                };
                clients.push(client);
                newClients.push(client);
            }

            var rec = {
                id: existing ? existing.id : (igId || makeId()),
                createdAt: existing && existing.createdAt ? existing.createdAt : nowIso,
                number: number,
                clientId: client ? client.id : (existing ? existing.clientId : ""),
                amount: igInvoiceTotal(inv),
                status: String(inv.status || "").trim().toLowerCase() === "paid" ? "paid" : "sent",
                issued: isDateStr(inv.date) ? inv.date : (existing && existing.issued ? existing.issued : ""),
                dueDate: isDateStr(inv.dueDate) ? inv.dueDate : "",
                notes: igInvoiceNotes(inv),
                updatedAt: nowIso
            };

            if (existing) updated++; else created++;
            byId[rec.id] = rec;
            byNumber[number.toLowerCase()] = rec;
            items.push(rec);
        });

        var bits = ["Found " + igInvoices.length + " " + (igInvoices.length === 1 ? "invoice" : "invoices") + " in Invoice Generator."];
        bits.push("This adds " + created + " new " + (created === 1 ? "invoice" : "invoices") + " and updates " + updated + " existing.");
        if (newClients.length) bits.push("It also adds " + newClients.length + " new " + (newClients.length === 1 ? "client" : "clients") + ".");
        if (skipped) bits.push(skipped + " without a number " + (skipped === 1 ? "is" : "are") + " skipped.");
        bits.push("Matching invoices are updated, so you can import again later.");

        return { newClients: newClients, items: items, created: created, updated: updated, skipped: skipped, text: bits.join(" ") };
    }

    function startIgImport() {
        if (saving) return;
        var igInvoices = readInvoiceGeneratorInvoices();
        if (!igInvoices.length) {
            toast("No saved invoices found in Invoice Generator on this browser. Save an invoice there first.", true);
            return;
        }
        var plan = planIgImport(igInvoices);
        askConfirm({
            eyebrow: "IMPORT INVOICES",
            title: "Import from Invoice Generator?",
            text: plan.text,
            okLabel: "Import " + (plan.items.length === 1 ? "invoice" : "invoices"),
            danger: false,
            onOk: function () { runIgImport(plan); }
        });
    }

    async function runIgImport(plan) {
        if (saving) return;
        saving = true;
        setSyncChip("Saving…");
        try {
            var ops = [];
            plan.newClients.forEach(function (c) { ops.push({ kind: "client", rec: c }); });
            plan.items.forEach(function (rec) { ops.push({ kind: "invoice", rec: rec }); });
            await cloudWriteOps(ops);
            plan.newClients.forEach(function (c) { applyLocalRecord("client", c); });
            plan.items.forEach(function (rec) { applyLocalRecord("invoice", rec); });
            renderAll();
            finishSave(true);
            toast("Imported from Invoice Generator: " + plan.created + " new, " + plan.updated + " updated.");
            runRevenueSync(true);
        } catch (err) {
            console.error("Client Hub invoice import failed:", err);
            finishSave(false);
            toast(syncErrorMessage(err), true);
        }
    }

    /* ---------- Revenue Tracker sync: paid invoices go to the oldest goal ---------- */

    function revenueCreditAmounts(raw) {
        var map = {};
        if (!raw || typeof raw !== 'object') return map;
        Object.keys(raw).forEach(function (key) {
            if (key.indexOf('i_') !== 0) return;
            var value = Number(raw[key]);
            if (isFinite(value) && value > 0) map[key.slice(2)] = Math.round(value * 100) / 100;
        });
        return map;
    }

    function paidInvoiceAmounts() {
        var map = {};
        data.invoices.forEach(function (inv) {
            if (inv.status !== 'paid') return;
            var amount = Math.round((Number(inv.amount) || 0) * 100) / 100;
            if (amount > 0) map[inv.id] = amount;
        });
        return map;
    }

    async function syncRevenueTracker() {
        var res = { changed: false, added: 0, removed: 0, goalName: '', noGoal: false };
        if (!currentUid) return res;
        var fb = await loadFirebase();
        var dbMod = fb.dbMod;
        if (typeof dbMod.runTransaction !== 'function') return res;
        var ref = dbMod.doc(fb.db, REVENUE_ROOT, currentUid);
        await dbMod.runTransaction(fb.db, async function (tx) {
            res.changed = false;
            res.added = 0;
            res.removed = 0;
            res.goalName = '';
            res.noGoal = false;
            var snap = await tx.get(ref);
            var docData = (snap && typeof snap.exists === 'function' && snap.exists() && typeof snap.data === 'function') ? (snap.data() || {}) : {};
            var credited = revenueCreditAmounts(docData.clientHubCredits);
            var wanted = paidInvoiceAmounts();
            var nextCredits = {};
            var ids = {};
            var add = 0;
            var remove = 0;
            Object.keys(wanted).forEach(function (id) { ids[id] = true; });
            Object.keys(credited).forEach(function (id) { ids[id] = true; });
            Object.keys(ids).forEach(function (id) {
                var want = wanted[id] || 0;
                var had = credited[id] || 0;
                var diff = Math.round((want - had) * 100) / 100;
                if (diff > 0) add += diff;
                else if (diff < 0) remove += -diff;
                if (want > 0) nextCredits['i_' + id] = want;
            });
            add = Math.round(add * 100) / 100;
            remove = Math.round(remove * 100) / 100;
            if (!add && !remove) return;

            var goals = Array.isArray(docData.goals) ? docData.goals.filter(function (g) {
                return g && typeof g === 'object';
            }).map(function (g) { return Object.assign({}, g); }) : [];
            if (!goals.length) {
                res.noGoal = true;
                return;
            }

            var oldest = goals[0];
            var saved = Math.round((Number(oldest.saved) || 0) * 100) / 100;
            var nextSaved = Math.round((saved + add - remove) * 100) / 100;
            if (nextSaved < 0) nextSaved = 0;
            var delta = Math.round((nextSaved - saved) * 100) / 100;
            oldest.saved = nextSaved;
            goals[0] = oldest;

            tx.set(ref, {
                goals: goals,
                clientHubCredits: nextCredits,
                updatedAt: dbMod.serverTimestamp()
            });
            res.goalName = String(oldest.name || 'Goal');
            res.added = delta > 0 ? delta : 0;
            res.removed = delta < 0 ? -delta : 0;
            res.changed = delta !== 0;
        });
        return res;
    }

    async function runRevenueSync(showToast) {
        try {
            var res = await syncRevenueTracker();
            if (!res || !showToast) return res;
            if (res.changed) {
                if (res.added > 0 && res.removed > 0) {
                    toast('Revenue Tracker goal “' + res.goalName + '” updated. Added ' + formatMoney(res.added) + ' and removed ' + formatMoney(res.removed) + '.');
                } else if (res.added > 0) {
                    toast('Added ' + formatMoney(res.added) + ' to Revenue Tracker goal “' + res.goalName + '”.');
                } else if (res.removed > 0) {
                    toast('Removed ' + formatMoney(res.removed) + ' from Revenue Tracker goal “' + res.goalName + '”.');
                }
            } else if (res.noGoal) {
                toast('No goal in Revenue Tracker yet. Add a goal there to track paid invoices.');
            }
            return res;
        } catch (err) {
            console.warn('Revenue Tracker sync failed:', err && (err.code || err.message));
            if (showToast) {
                toast('Saved in Client Hub, but Revenue Tracker did not update. Check your internet connection and try again.', true);
            }
            return null;
        }
    }

    /* ---------- views, sign-in state, and live sync ---------- */

    function showView(view) {
        [loadingView, loginView, appView].forEach(function (el) {
            if (el) el.hidden = el !== view;
        });
        try { window.scrollTo(0, 0); } catch (e) { /* ignore */ }
    }

    function setLoginStatus(text, tone) {
        var el = $('login-status');
        if (!el) return;
        el.textContent = text || '';
        el.className = 'ch-form-status' + (tone === 'error' ? ' is-error' : tone === 'ok' ? ' is-ok' : '');
    }

    function setLoginBusy(busy) {
        var btn = document.querySelector('#login-form button[type="submit"]');
        if (!btn) return;
        btn.disabled = !!busy;
        btn.textContent = busy ? 'Signing in…' : 'Sign In →';
    }

    function setSyncChip(text) {
        var el = $('sync-status');
        if (el) el.textContent = text || 'Synced to your account';
    }

    function finishSave(savedOk) {
        saving = false;
        setSyncChip(savedOk ? '' : 'Not saved — try again');
        if (savedOk) writeHandoff();
        var queued = queuedSnapshot;
        queuedSnapshot = null;
        if (queued) applySnapshot(queued);
    }

    function captureDrawerDraft() {
        var textEl = $('drawer-note-text');
        if (!textEl) return null;
        var typeEl = $('drawer-note-type');
        return {
            text: textEl.value,
            type: typeEl ? typeEl.value : 'note',
            focused: document.activeElement === textEl
        };
    }

    function restoreDrawerDraft(draft) {
        if (!draft) return;
        var textEl = $('drawer-note-text');
        if (!textEl) return;
        var typeEl = $('drawer-note-type');
        if (draft.text) textEl.value = draft.text;
        if (typeEl && draft.type) typeEl.value = draft.type;
        if (draft.focused) {
            try { textEl.focus(); } catch (e) { /* ignore */ }
        }
    }

    function applySnapshot(snap) {
        var next = recordsFromSnapshot(snap);
        if (sameStore(next, data)) return;
        var draft = captureDrawerDraft();
        data = next;
        renderAll();
        writeHandoff();
        restoreDrawerDraft(draft);
    }

    function stopListener() {
        queuedSnapshot = null;
        if (!liveListenerStop) return;
        try { liveListenerStop(); } catch (e) { /* ignore */ }
        liveListenerStop = null;
    }

    function attachListener(fb, colRef, uid) {
        stopListener();
        liveListenerStop = fb.dbMod.onSnapshot(colRef,
            function (snap) {
                if (currentUid !== uid) return;
                if (snap.metadata && snap.metadata.hasPendingWrites) return;
                if (saving) {
                    queuedSnapshot = snap;
                    return;
                }
                applySnapshot(snap);
            },
            function (err) {
                if (currentUid !== uid) return;
                console.error('Client Hub live update failed:', err);
                stopListener();
                var message = 'Live updates stopped. Refresh the page to see new records.';
                if (err && err.code === 'permission-denied') {
                    message = 'Firestore blocked live updates. Check the clientHub rule in Firebase Console (Firestore → Rules), then refresh the page.';
                }
                setSyncChip('Sync stopped — refresh the page');
                toast(message, true);
            }
        );
    }

    function clientById(id) {
        if (!id) return null;
        for (var i = 0; i < data.clients.length; i++) {
            if (data.clients[i].id === id) return data.clients[i];
        }
        return null;
    }

    function clientLabel(id) {
        var c = clientById(id);
        if (!c) return '';
        return c.name + (c.company ? ' — ' + c.company : '');
    }

    function clientOptionList() {
        var options = [{ id: '', label: 'No client' }];
        data.clients.slice().sort(function (a, b) {
            return String(a.name || '').localeCompare(String(b.name || ''));
        }).forEach(function (c) {
            options.push({ id: c.id, label: c.name + (c.company ? ' — ' + c.company : '') });
        });
        return options;
    }

    function isOpenDeal(deal) {
        return deal.stage !== 'won' && deal.stage !== 'lost';
    }

    function isOverdue(inv) {
        return inv.status === 'sent' && isDateStr(inv.dueDate) && inv.dueDate < todayStr();
    }

    function newestFirst(a, b) {
        return String(b.createdAt || '').localeCompare(String(a.createdAt || ''));
    }

    function sortByName(a, b) {
        return String(a.name || '').localeCompare(String(b.name || ''));
    }

    /* ---------- toast ---------- */

    function toast(message, isError) {
        var el = $('toast');
        if (!el) return;
        el.textContent = message;
        el.classList.toggle('is-error', !!isError);
        el.classList.add('is-on');
        clearTimeout(toastTimer);
        toastTimer = setTimeout(function () {
            el.classList.remove('is-on');
        }, 2600);
    }

    /* ---------- views ---------- */

    function setView(view) {
        if (VIEWS.indexOf(view) === -1) view = 'overview';
        var views = document.querySelectorAll('.ch-view');
        for (var i = 0; i < views.length; i++) {
            views[i].hidden = views[i].getAttribute('data-view') !== view;
        }
        var buttons = document.querySelectorAll('.ch-nav-btn');
        for (var j = 0; j < buttons.length; j++) {
            var on = buttons[j].getAttribute('data-view') === view;
            buttons[j].classList.toggle('is-active', on);
            if (on) {
                buttons[j].setAttribute('aria-current', 'page');
            } else {
                buttons[j].removeAttribute('aria-current');
            }
        }
        try {
            history.replaceState(null, '', '#' + view);
        } catch (e) { /* ignore */ }
    }

    /* ---------- rendering ---------- */

    function renderChips() {
        var openDeals = data.deals.filter(isOpenDeal);
        var openValue = sum(openDeals.map(function (d) { return d.value; }));

        $('chip-clients').textContent = data.clients.length + (data.clients.length === 1 ? ' client' : ' clients');
        $('chip-open').textContent = formatMoney(openValue) + ' in open deals';

        $('nav-count-deals').textContent = openDeals.length;
        $('nav-count-clients').textContent = data.clients.length;
        $('nav-count-proposals').textContent = data.proposals.length;
        $('nav-count-invoices').textContent = data.invoices.length;
        $('nav-count-notes').textContent = data.notes.length;
    }

    function miniListHtml(items, emptyText) {
        if (!items.length) return '<p class="ch-mini-empty">' + esc(emptyText) + '</p>';
        return items.join('');
    }

    function renderOverview() {
        var clients = data.clients;
        var activeClients = clients.filter(function (c) { return c.status === 'active'; }).length;
        var openDeals = data.deals.filter(isOpenDeal);
        var openValue = sum(openDeals.map(function (d) { return d.value; }));
        var negotiations = data.deals.filter(function (d) { return d.stage === 'negotiation'; });
        var negoValue = sum(negotiations.map(function (d) { return d.value; }));
        var unpaid = data.invoices.filter(function (i) { return i.status === 'sent'; });
        var unpaidValue = sum(unpaid.map(function (i) { return i.amount; }));
        var paid = data.invoices.filter(function (i) { return i.status === 'paid'; });
        var paidValue = sum(paid.map(function (i) { return i.amount; }));

        var stats = [
            { label: 'Clients', value: String(clients.length), sub: activeClients + ' active', accent: false },
            { label: 'Open deals', value: formatMoney(openValue), sub: openDeals.length + (openDeals.length === 1 ? ' deal' : ' deals') + ' in progress', accent: true },
            { label: 'In negotiation', value: formatMoney(negoValue), sub: negotiations.length + (negotiations.length === 1 ? ' deal' : ' deals'), accent: false },
            { label: 'Unpaid invoices', value: formatMoney(unpaidValue), sub: unpaid.length + ' sent', accent: false },
            { label: 'Paid revenue', value: formatMoney(paidValue), sub: paid.length + (paid.length === 1 ? ' invoice' : ' invoices'), accent: true }
        ];

        $('ov-stats').innerHTML = stats.map(function (s) {
            return '<div class="ch-stat">' +
                '<span class="ch-stat-label">' + esc(s.label) + '</span>' +
                '<span class="ch-stat-value' + (s.accent ? ' accent' : '') + '">' + esc(s.value) + '</span>' +
                '<span class="ch-stat-sub">' + esc(s.sub) + '</span>' +
                '</div>';
        }).join('');

        $('ov-nego-count').textContent = negotiations.length ? (negotiations.length + ' open') : '';

        var negoItems = negotiations.slice().sort(function (a, b) {
            return (b.updatedAt || b.createdAt || '').localeCompare(a.updatedAt || a.createdAt || '');
        }).map(function (d) {
            var name = clientLabel(d.clientId);
            var bits = [];
            if (name) bits.push(name);
            if (d.nextStep) bits.push('Next: ' + d.nextStep);
            return '<div class="ch-mini">' +
                '<div class="ch-mini-body"><strong>' + esc(d.title) + '</strong>' +
                (bits.length ? '<small>' + esc(bits.join(' · ')) + '</small>' : '') + '</div>' +
                '<span class="ch-mini-val">' + esc(formatMoney(d.value)) + '</span>' +
                '</div>';
        });
        $('ov-negotiations').innerHTML = miniListHtml(negoItems, 'No deals in negotiation right now.');

        $('ov-unpaid-count').textContent = unpaid.length ? (unpaid.length + ' unpaid') : '';

        var invoiceItems = unpaid.slice().sort(function (a, b) {
            return String(a.dueDate || '9999').localeCompare(String(b.dueDate || '9999'));
        }).map(function (inv) {
            var bits = [];
            var name = clientLabel(inv.clientId);
            if (name) bits.push(name);
            if (isDateStr(inv.dueDate)) bits.push('Due ' + formatDate(inv.dueDate));
            else bits.push('No due date');
            if (isOverdue(inv)) bits.push('Overdue');
            return '<div class="ch-mini">' +
                '<div class="ch-mini-body"><strong>' + esc(inv.number) + '</strong>' +
                '<small>' + esc(bits.join(' · ')) + '</small></div>' +
                '<span class="ch-mini-val">' + esc(formatMoney(inv.amount)) + '</span>' +
                '</div>';
        });
        $('ov-invoices').innerHTML = miniListHtml(invoiceItems, 'No unpaid invoices.');

        var activityItems = data.notes.slice().sort(newestFirst).slice(0, 5).map(function (note) {
            var name = clientLabel(note.clientId);
            return '<div class="ch-mini">' +
                '<div class="ch-mini-body">' +
                '<strong>' + esc(labelFor(NOTE_TYPES, note.type, 'Note')) + (name ? ' · ' + esc(name) : '') + '</strong>' +
                '<small>' + esc(clip(note.text, 120)) + '</small>' +
                '<small class="ch-mini-when">' + esc(formatDateTime(note.createdAt)) + '</small>' +
                '</div></div>';
        });
        $('ov-activity').innerHTML = miniListHtml(activityItems, 'No notes yet. Add a note to start the history.');
    }

    function dealCardHtml(deal) {
        var name = clientLabel(deal.clientId);
        var options = STAGES.map(function (stage) {
            return '<option value="' + stage.id + '"' + (stage.id === deal.stage ? ' selected' : '') + '>' + esc(stage.label) + '</option>';
        }).join('');

        var html = '<article class="ch-deal" draggable="true" tabindex="0" data-action="edit" data-type="deal" data-id="' + esc(deal.id) + '">';
        html += '<h4>' + esc(deal.title) + '</h4>';
        if (name) html += '<p class="ch-deal-client">' + esc(name) + '</p>';
        if (Number(deal.value) > 0) html += '<span class="ch-deal-value">' + esc(formatMoney(deal.value)) + '</span>';
        if (deal.nextStep) html += '<p class="ch-deal-note">Next: ' + esc(deal.nextStep) + '</p>';
        if (isDateStr(deal.closeDate)) html += '<p class="ch-deal-note">Close: ' + esc(formatDate(deal.closeDate)) + '</p>';
        html += '<div class="ch-deal-foot">' +
            '<label class="ch-sr" for="mv-' + esc(deal.id) + '">Move deal</label>' +
            '<select class="ch-deal-move" id="mv-' + esc(deal.id) + '" data-deal-move="' + esc(deal.id) + '">' + options + '</select>' +
            '<button type="button" class="ch-mini-btn" data-action="copy-deal-email" data-id="' + esc(deal.id) + '">Copy deal</button>' +
            '<button type="button" class="ch-mini-btn danger" data-action="delete" data-type="deal" data-id="' + esc(deal.id) + '">Delete</button>' +
            '</div></article>';
        return html;
    }

    function renderBoard() {
        var board = $('deal-board');
        if (!board) return;

        var html = '';
        STAGES.forEach(function (stage) {
            var deals = data.deals.filter(function (d) { return d.stage === stage.id; });
            deals.sort(function (a, b) {
                return String(b.updatedAt || b.createdAt || '').localeCompare(String(a.updatedAt || a.createdAt || ''));
            });
            var total = sum(deals.map(function (d) { return d.value; }));

            html += '<section class="ch-col" data-stage-col="' + stage.id + '" aria-label="' + esc(stage.label) + '">';
            html += '<div class="ch-col-head"><h3><span class="ch-dot ch-dot-' + stage.id + '" aria-hidden="true"></span>' + esc(stage.label) + ' <em>' + deals.length + '</em></h3>';
            if (deals.length && total > 0) html += '<span class="ch-col-sum">' + esc(formatMoney(total)) + '</span>';
            html += '</div><div class="ch-col-body">';
            if (!deals.length) {
                html += '<p class="ch-col-empty">No deals</p>';
            } else {
                deals.forEach(function (deal) {
                    html += dealCardHtml(deal);
                });
            }
            html += '</div></section>';
        });

        board.innerHTML = html;
    }

    function renderClients() {
        var listEl = $('client-list');
        var emptyEl = $('client-empty');
        var q = clientQuery.trim().toLowerCase();
        var items = data.clients.slice().sort(sortByName);

        if (q) {
            items = items.filter(function (c) {
                var hay = [c.name, c.company, c.email, c.phone, c.source].join(' ').toLowerCase();
                return hay.indexOf(q) !== -1;
            });
        }

        listEl.innerHTML = items.map(function (c) {
            var deals = data.deals.filter(function (d) { return d.clientId === c.id; });
            var openValue = sum(deals.filter(isOpenDeal).map(function (d) { return d.value; }));
            var contact = [c.email, c.phone].filter(Boolean).join(' · ');
            var metaBits = [deals.length + (deals.length === 1 ? ' deal' : ' deals')];
            if (openValue > 0) metaBits.push(formatMoney(openValue) + ' open');
            if (c.source) metaBits.push('From ' + c.source);

            return '<article class="ch-row is-click" tabindex="0" data-action="open-client" data-id="' + esc(c.id) + '">' +
                '<div class="ch-row-main">' +
                '<h3>' + esc(c.name || 'Unnamed client') + (c.company ? ' <span class="ch-tag">' + esc(c.company) + '</span>' : '') + '</h3>' +
                (contact ? '<p>' + esc(contact) + '</p>' : '') +
                '<p>' + esc(metaBits.join(' · ')) + '</p>' +
                '</div>' +
                '<div class="ch-row-side">' +
                '<span class="ch-chip ' + clientChipClass(c.status) + '">' + esc(labelFor(CLIENT_STATUS, c.status, 'Lead')) + '</span>' +
                '<button type="button" class="ch-icon-btn" data-action="edit" data-type="client" data-id="' + esc(c.id) + '">Edit</button>' +
                '<button type="button" class="ch-icon-btn danger" data-action="delete" data-type="client" data-id="' + esc(c.id) + '">Delete</button>' +
                '</div></article>';
        }).join('');

        emptyEl.hidden = items.length > 0;
        emptyEl.textContent = data.clients.length
            ? 'No clients match “' + clientQuery.trim() + '”.'
            : 'No clients yet. Use “+ New client” to add your first one.';
    }

    function clientChipClass(status) {
        if (status === 'active') return 'ch-chip-green';
        if (status === 'inactive') return 'ch-chip-gray';
        return 'ch-chip-amber';
    }

    function proposalChipClass(status) {
        if (status === 'accepted') return 'ch-chip-green';
        if (status === 'sent') return 'ch-chip-amber';
        if (status === 'declined') return 'ch-chip-red';
        return 'ch-chip-gray';
    }

    function invoiceChipClass(inv) {
        if (inv.status === 'paid') return 'ch-chip-green';
        if (isOverdue(inv)) return 'ch-chip-red';
        if (inv.status === 'sent') return 'ch-chip-amber';
        return 'ch-chip-gray';
    }

    function renderProposals() {
        var items = data.proposals.slice().sort(function (a, b) {
            return String(b.updatedAt || b.createdAt || '').localeCompare(String(a.updatedAt || a.createdAt || ''));
        });

        $('proposal-list').innerHTML = items.map(function (p) {
            var name = clientLabel(p.clientId);
            var bits = [];
            if (name) bits.push(name);
            if (isDateStr(p.validUntil)) bits.push('Valid until ' + formatDate(p.validUntil));
            if (p.notes) bits.push(clip(p.notes, 110));

            return '<article class="ch-row">' +
                '<div class="ch-row-main">' +
                '<h3>' + esc(p.title) + '</h3>' +
                (bits.length ? '<p>' + esc(bits.join(' · ')) + '</p>' : '') +
                '</div>' +
                '<div class="ch-row-side">' +
                '<span class="ch-amount' + (p.status === 'accepted' ? ' is-paid' : p.status === 'declined' ? ' is-muted' : '') + '">' + esc(formatMoney(p.amount)) + '</span>' +
                '<span class="ch-chip ' + proposalChipClass(p.status) + '">' + esc(labelFor(PROPOSAL_STATUS, p.status, 'Draft')) + '</span>' +
                '<button type="button" class="ch-icon-btn" data-action="copy-proposal-email" data-id="' + esc(p.id) + '">Copy proposal</button>' +
                '<button type="button" class="ch-icon-btn" data-action="edit" data-type="proposal" data-id="' + esc(p.id) + '">Edit</button>' +
                '<button type="button" class="ch-icon-btn danger" data-action="delete" data-type="proposal" data-id="' + esc(p.id) + '">Delete</button>' +
                '</div></article>';
        }).join('');

        $('proposal-empty').hidden = items.length > 0;
    }

    function renderInvoices() {
        var items = data.invoices.slice().sort(function (a, b) {
            return String(b.issued || b.createdAt || '').localeCompare(String(a.issued || a.createdAt || ''));
        });
        var unpaid = data.invoices.filter(function (i) { return i.status === 'sent'; });
        var paid = data.invoices.filter(function (i) { return i.status === 'paid'; });
        var drafts = data.invoices.filter(function (i) { return i.status === 'draft'; });

        $('invoice-totals').textContent = data.invoices.length
            ? 'Unpaid: ' + formatMoney(sum(unpaid.map(function (i) { return i.amount; }))) +
              ' · Paid: ' + formatMoney(sum(paid.map(function (i) { return i.amount; }))) +
              ' · Drafts: ' + drafts.length
            : '';

        $('invoice-list').innerHTML = items.map(function (inv) {
            var name = clientLabel(inv.clientId);
            var bits = [];
            if (name) bits.push(name);
            if (isDateStr(inv.issued)) bits.push('Issued ' + formatDate(inv.issued));
            if (isDateStr(inv.dueDate)) bits.push('Due ' + formatDate(inv.dueDate));
            if (inv.notes) bits.push(clip(inv.notes, 110));

            var statusLabel = isOverdue(inv) ? 'Overdue' : labelFor(INVOICE_STATUS, inv.status, 'Draft');
            var amountClass = inv.status === 'paid' ? ' is-paid' : (inv.status === 'draft' ? ' is-muted' : '');

            return '<article class="ch-row">' +
                '<div class="ch-row-main">' +
                '<h3>' + esc(inv.number) + (name ? ' <span class="ch-tag">' + esc(name) + '</span>' : '') + '</h3>' +
                (bits.slice(name ? 1 : 0).length ? '<p>' + esc(bits.slice(name ? 1 : 0).join(' · ')) + '</p>' : '') +
                '</div>' +
                '<div class="ch-row-side">' +
                '<span class="ch-amount' + amountClass + '">' + esc(formatMoney(inv.amount)) + '</span>' +
                '<span class="ch-chip ' + invoiceChipClass(inv) + '">' + esc(statusLabel) + '</span>' +
                '<button type="button" class="ch-icon-btn" data-action="copy-invoice-email" data-id="' + esc(inv.id) + '">Copy email</button>' +
                (inv.status === 'sent' ? '<button type="button" class="ch-icon-btn" data-action="invoice-paid" data-id="' + esc(inv.id) + '">Mark paid</button>' : '') +
                '<button type="button" class="ch-icon-btn" data-action="edit" data-type="invoice" data-id="' + esc(inv.id) + '">Edit</button>' +
                '<button type="button" class="ch-icon-btn danger" data-action="delete" data-type="invoice" data-id="' + esc(inv.id) + '">Delete</button>' +
                '</div></article>';
        }).join('');

        $('invoice-empty').hidden = items.length > 0;
    }

    function renderNotes() {
        var items = data.notes.slice().sort(newestFirst);

        $('note-list').innerHTML = items.map(function (note) {
            var name = clientLabel(note.clientId);
            return '<article class="ch-row">' +
                '<div class="ch-row-main">' +
                '<h3><span class="ch-chip ch-chip-gray">' + esc(labelFor(NOTE_TYPES, note.type, 'Note')) + '</span>' +
                (name ? esc(name) : '<span class="ch-tag">No client</span>') + '</h3>' +
                '<p class="ch-row-note">' + esc(note.text) + '</p>' +
                '<p>' + esc(formatDateTime(note.createdAt)) + '</p>' +
                '</div>' +
                '<div class="ch-row-side">' +
                '<button type="button" class="ch-icon-btn danger" data-action="delete" data-type="note" data-id="' + esc(note.id) + '">Delete</button>' +
                '</div></article>';
        }).join('');

        $('note-empty').hidden = items.length > 0;
    }

    function dotPlotHtml(title, subtitle, items, hasData) {
        var html = '<div class="ch-chart-card">' +
            '<div class="ch-chart-head"><h3>' + esc(title) + '</h3>' +
            (subtitle ? '<span>' + esc(subtitle) + '</span>' : '') +
            '</div>';

        if (!hasData) {
            return html + '<p class="ch-chart-empty">No data yet. Add records to see this chart.</p></div>';
        }

        var max = 0;
        items.forEach(function (item) {
            if (item.value > max) max = item.value;
        });

        html += '<div class="ch-dots">';
        items.forEach(function (item) {
            var pct = max > 0 ? Math.round((item.value / max) * 100) : 0;
            html += '<div class="ch-dot-row">' +
                '<span class="ch-dot-label">' + esc(item.label) + '</span>' +
                '<div class="ch-dot-plot"><span class="ch-dot-line" aria-hidden="true"></span>' +
                '<span class="ch-dot-mark' + (item.value > 0 ? '' : ' is-zero') + '" style="left:' + pct + '%" aria-hidden="true"></span></div>' +
                '<span class="ch-dot-value">' + esc(item.display) + '</span>' +
                '</div>';
        });
        return html + '</div></div>';
    }

    function setChart(id, html) {
        var el = $(id);
        if (el) el.innerHTML = html;
    }

    function renderCharts() {
        function countItem(list, id, label) {
            var n = list.filter(function (rec) { return rec === id; }).length;
            return { label: label + (n ? ' (' + n + ')' : ''), value: n, display: String(n) };
        }

        var openDeals = data.deals.filter(isOpenDeal);
        var openValue = sum(openDeals.map(function (d) { return d.value; }));
        var negotiations = data.deals.filter(function (d) { return d.stage === 'negotiation'; });
        var negoValue = sum(negotiations.map(function (d) { return d.value; }));
        var unpaid = data.invoices.filter(function (i) { return i.status === 'sent'; });
        var unpaidValue = sum(unpaid.map(function (i) { return i.amount; }));
        var paid = data.invoices.filter(function (i) { return i.status === 'paid'; });
        var paidValue = sum(paid.map(function (i) { return i.amount; }));

        setChart('chart-overview', dotPlotHtml(
            'Money at a glance',
            'Deal and invoice value',
            [
                { label: 'Open deals', value: openValue, display: formatMoney(openValue) },
                { label: 'In negotiation', value: negoValue, display: formatMoney(negoValue) },
                { label: 'Unpaid invoices', value: unpaidValue, display: formatMoney(unpaidValue) },
                { label: 'Paid revenue', value: paidValue, display: formatMoney(paidValue) }
            ],
            data.deals.length + data.invoices.length > 0
        ));

        setChart('chart-pipeline', dotPlotHtml(
            'Deal value by stage',
            'All deals',
            STAGES.map(function (stage) {
                var deals = data.deals.filter(function (d) { return d.stage === stage.id; });
                var total = sum(deals.map(function (d) { return d.value; }));
                return {
                    label: stage.label + (deals.length ? ' (' + deals.length + ')' : ''),
                    value: total,
                    display: formatMoney(total)
                };
            }),
            data.deals.length > 0
        ));

        setChart('chart-clients', dotPlotHtml(
            'Clients by status',
            'Number of clients',
            CLIENT_STATUS.map(function (status) {
                return countItem(data.clients.map(function (c) { return c.status; }), status.id, status.label);
            }),
            data.clients.length > 0
        ));

        setChart('chart-proposals', dotPlotHtml(
            'Proposal value by status',
            'All proposals',
            PROPOSAL_STATUS.map(function (status) {
                var list = data.proposals.filter(function (p) { return p.status === status.id; });
                var total = sum(list.map(function (p) { return p.amount; }));
                return {
                    label: status.label + (list.length ? ' (' + list.length + ')' : ''),
                    value: total,
                    display: formatMoney(total)
                };
            }),
            data.proposals.length > 0
        ));

        var invoiceBuckets = [
            { label: 'Draft', status: 'draft' },
            { label: 'Unpaid', status: 'sent' },
            { label: 'Paid', status: 'paid' }
        ];
        setChart('chart-invoices', dotPlotHtml(
            'Invoice amount by status',
            'All invoices',
            invoiceBuckets.map(function (bucket) {
                var list = data.invoices.filter(function (i) { return i.status === bucket.status; });
                var total = sum(list.map(function (i) { return i.amount; }));
                return {
                    label: bucket.label + (list.length ? ' (' + list.length + ')' : ''),
                    value: total,
                    display: formatMoney(total)
                };
            }),
            data.invoices.length > 0
        ));

        setChart('chart-notes', dotPlotHtml(
            'Notes by type',
            'Number of notes',
            NOTE_TYPES.map(function (type) {
                return countItem(data.notes.map(function (n) { return n.type; }), type.id, type.label);
            }),
            data.notes.length > 0
        ));
    }

    function renderAll() {
        renderChips();
        renderOverview();
        renderBoard();
        renderClients();
        renderProposals();
        renderInvoices();
        renderNotes();
        renderCharts();
        if (drawerClientId) renderDrawer();
    }

    /* ---------- client drawer ---------- */

    function openDrawer(id) {
        var client = clientById(id);
        if (!client) return;
        drawerClientId = id;
        drawerReturnFocus = document.activeElement;
        var cEmail = client.email || '';
        var gmailAuto = false;
        var outlookAuto = false;
        var icloudAuto = false;
        if (cEmail) {
            if (!mailStateMatches(gmailState, cEmail)) {
                gmailAuto = !!getGmailToken();
                gmailState = gmailEmpty(cEmail, gmailAuto ? 'loading' : 'idle');
            }
            if (!mailStateMatches(outlookState, cEmail)) {
                outlookAuto = !!getOutlookToken();
                outlookState = gmailEmpty(cEmail, outlookAuto ? 'loading' : 'idle');
            }
            if (!mailStateMatches(icloudState, cEmail)) {
                icloudAuto = hasIcloudLogin();
                icloudState = gmailEmpty(cEmail, icloudAuto ? 'loading' : 'idle');
            }
        }
        renderDrawer();
        $('client-drawer').hidden = false;
        document.body.classList.add('ch-drawer-open');
        var panel = $('drawer-panel');
        if (panel) panel.focus();
        if (gmailAuto) gmailFetch(cEmail);
        if (outlookAuto) outlookFetch(cEmail);
        if (icloudAuto) icloudFetch(cEmail);
    }

    function closeDrawer() {
        if (!drawerClientId) return;
        gmailReqId++;
        outlookReqId++;
        icloudReqId++;
        var hadOpen = !$('client-drawer').hidden;
        drawerClientId = null;
        $('client-drawer').hidden = true;
        document.body.classList.remove('ch-drawer-open');
        if (hadOpen && drawerReturnFocus && document.body.contains(drawerReturnFocus)) {
            try { drawerReturnFocus.focus(); } catch (e) { /* ignore */ }
        }
        drawerReturnFocus = null;
    }

    function renderDrawer() {
        var c = clientById(drawerClientId);
        if (!c) {
            closeDrawer();
            return;
        }
        var content = $('drawer-content');
        if (!content) return;

        var deals = data.deals.filter(function (d) { return d.clientId === c.id; });
        var proposals = data.proposals.filter(function (p) { return p.clientId === c.id; });
        var invoices = data.invoices.filter(function (i) { return i.clientId === c.id; });
        var notes = data.notes.filter(function (n) { return n.clientId === c.id; }).sort(newestFirst);

        var html = '<div class="ch-drawer-head">' +
            '<div>' +
            '<span class="ch-chip ' + clientChipClass(c.status) + '">' + esc(labelFor(CLIENT_STATUS, c.status, 'Lead')) + '</span>' +
            '<h2 class="ch-drawer-name" id="drawer-name">' + esc(c.name || 'Unnamed client') + '</h2>' +
            (c.company ? '<p class="ch-drawer-company">' + esc(c.company) + '</p>' : '') +
            '</div>' +
            '<button type="button" class="ch-drawer-close" data-close-drawer aria-label="Close client details">×</button>' +
            '</div>';

        html += '<div class="ch-drawer-actions">' +
            '<button type="button" class="ch-btn ch-btn-primary" data-action="edit" data-type="client" data-id="' + esc(c.id) + '">Edit client</button>' +
            '<button type="button" class="ch-btn" data-action="add" data-type="deal" data-id="' + esc(c.id) + '">+ Deal</button>' +
            '<button type="button" class="ch-btn" data-action="add" data-type="proposal" data-id="' + esc(c.id) + '">+ Proposal</button>' +
            '<button type="button" class="ch-btn" data-action="add" data-type="invoice" data-id="' + esc(c.id) + '">+ Invoice</button>' +
            '<button type="button" class="ch-btn ch-btn-danger" data-action="delete" data-type="client" data-id="' + esc(c.id) + '">Delete</button>' +
            '</div>';

        html += '<dl class="ch-dl">';
        if (c.email) html += '<dt>Email</dt><dd><a class="ch-link" href="mailto:' + esc(c.email) + '">' + esc(c.email) + '</a></dd>';
        if (c.phone) html += '<dt>Phone</dt><dd>' + esc(c.phone) + '</dd>';
        if (c.source) html += '<dt>Found you</dt><dd>' + esc(c.source) + '</dd>';
        if (c.createdAt) html += '<dt>Added</dt><dd>' + esc(formatDate(String(c.createdAt).slice(0, 10))) + '</dd>';
        html += '</dl>';

        if (c.notes) {
            html += '<div class="ch-drawer-section"><h3>Client notes</h3><p class="ch-drawer-text">' + esc(c.notes) + '</p></div>';
        }

        /* emails from this client (Gmail) */
        if (c.email) {
            html += '<div class="ch-drawer-section ch-mail" id="drawer-mail"></div>';
        }

        /* deals */
        html += '<div class="ch-drawer-section"><h3>Deals <span class="ch-tag">' + deals.length + '</span></h3><div class="ch-mini-list">';
        if (!deals.length) {
            html += '<p class="ch-mini-empty">No deals for this client yet.</p>';
        } else {
            deals.forEach(function (d) {
                var bits = [labelFor(STAGES, d.stage, 'Lead')];
                if (d.nextStep) bits.push('Next: ' + d.nextStep);
                html += '<div class="ch-mini">' +
                    '<div class="ch-mini-body is-click" data-action="edit" data-type="deal" data-id="' + esc(d.id) + '"><strong>' + esc(d.title) + '</strong><small>' + esc(bits.join(' · ')) + '</small></div>' +
                    '<span class="ch-mini-val">' + esc(formatMoney(d.value)) + '</span>' +
                    '<button type="button" class="ch-mini-btn" data-action="copy-deal-email" data-id="' + esc(d.id) + '">Copy deal</button></div>';
            });
        }
        html += '</div></div>';

        /* proposals */
        html += '<div class="ch-drawer-section"><h3>Proposals <span class="ch-tag">' + proposals.length + '</span></h3><div class="ch-mini-list">';
        if (!proposals.length) {
            html += '<p class="ch-mini-empty">No proposals for this client yet.</p>';
        } else {
            proposals.forEach(function (p) {
                html += '<div class="ch-mini">' +
                    '<div class="ch-mini-body is-click" data-action="edit" data-type="proposal" data-id="' + esc(p.id) + '"><strong>' + esc(p.title) + '</strong><small>' + esc(labelFor(PROPOSAL_STATUS, p.status, 'Draft')) +
                    (isDateStr(p.validUntil) ? ' · Valid until ' + esc(formatDate(p.validUntil)) : '') + '</small></div>' +
                    '<span class="ch-mini-val">' + esc(formatMoney(p.amount)) + '</span>' +
                    '<button type="button" class="ch-mini-btn" data-action="copy-proposal-email" data-id="' + esc(p.id) + '">Copy proposal</button></div>';
            });
        }
        html += '</div></div>';

        /* invoices */
        html += '<div class="ch-drawer-section"><h3>Invoices <span class="ch-tag">' + invoices.length + '</span></h3><div class="ch-mini-list">';
        if (!invoices.length) {
            html += '<p class="ch-mini-empty">No invoices for this client yet.</p>';
        } else {
            invoices.forEach(function (inv) {
                var statusLabel = isOverdue(inv) ? 'Overdue' : labelFor(INVOICE_STATUS, inv.status, 'Draft');
                var bits = [statusLabel];
                if (isDateStr(inv.dueDate)) bits.push('Due ' + formatDate(inv.dueDate));
                html += '<div class="ch-mini">' +
                    '<div class="ch-mini-body is-click" data-action="edit" data-type="invoice" data-id="' + esc(inv.id) + '">' +
                    '<strong>' + esc(inv.number) + '</strong><small>' + esc(bits.join(' · ')) + '</small></div>' +
                    '<span class="ch-mini-val">' + esc(formatMoney(inv.amount)) + '</span>' +
                    '<button type="button" class="ch-mini-btn" data-action="copy-invoice-email" data-id="' + esc(inv.id) + '">Copy email</button></div>';
            });
        }
        html += '</div></div>';

        /* notes */
        html += '<div class="ch-drawer-section"><h3>Notes and activity <span class="ch-tag">' + notes.length + '</span></h3><div class="ch-mini-list">';
        if (!notes.length) {
            html += '<p class="ch-mini-empty">No notes for this client yet.</p>';
        } else {
            notes.forEach(function (note) {
                html += '<div class="ch-mini">' +
                    '<div class="ch-mini-body">' +
                    '<strong>' + esc(labelFor(NOTE_TYPES, note.type, 'Note')) + '</strong>' +
                    '<small>' + esc(note.text) + '</small>' +
                    '<small class="ch-mini-when">' + esc(formatDateTime(note.createdAt)) + '</small>' +
                    '</div>' +
                    '<button type="button" class="ch-mini-btn danger" data-action="delete" data-type="note" data-id="' + esc(note.id) + '" aria-label="Delete note">Delete</button>' +
                    '</div>';
            });
        }
        html += '</div>';

        var typeOptions = NOTE_TYPES.map(function (t) {
            return '<option value="' + t.id + '">' + esc(t.label) + '</option>';
        }).join('');
        html += '<form class="ch-note-form" id="drawer-note-form" novalidate>' +
            '<label class="ch-sr" for="drawer-note-type">Note type</label>' +
            '<select id="drawer-note-type" name="type">' + typeOptions + '</select>' +
            '<label class="ch-sr" for="drawer-note-text">Note</label>' +
            '<textarea id="drawer-note-text" name="text" rows="2" maxlength="4000" placeholder="Write a note, call summary, or next step…"></textarea>' +
            '<button type="submit" class="ch-btn ch-btn-primary">Add note</button>' +
            '</form>';

        html += '</div>';

        content.innerHTML = html;
        renderMailBox();
    }

    /* ---------- Gmail: emails from this client ---------- */

    function gmailEmpty(email, status) {
        return {
            email: email || '',
            status: status || 'idle',
            items: [],
            error: '',
            needsConnect: false,
            setupError: '',
            pendingClientId: '',
            pendingRelay: '',
            pendingUser: ''
        };
    }

    function mailStateMatches(state, email) {
        return !!(state && state.email && email && state.email.toLowerCase() === email.toLowerCase());
    }

    function gmailClientId() {
        if (GMAIL_CLIENT_ID) return String(GMAIL_CLIENT_ID).trim();
        try {
            return String(localStorage.getItem(GMAIL_CLIENT_KEY) || '').trim();
        } catch (e) {
            return '';
        }
    }

    function getGmailToken() {
        try {
            var raw = sessionStorage.getItem(GMAIL_TOKEN_KEY);
            if (!raw) return '';
            var t = JSON.parse(raw);
            if (!t || !t.token || !(Number(t.exp) > Date.now() + 30000)) {
                sessionStorage.removeItem(GMAIL_TOKEN_KEY);
                return '';
            }
            return String(t.token);
        } catch (e) {
            return '';
        }
    }

    function saveGmailToken(token, expiresIn) {
        try {
            sessionStorage.setItem(GMAIL_TOKEN_KEY, JSON.stringify({
                token: token,
                exp: Date.now() + (Number(expiresIn) || 3300) * 1000
            }));
        } catch (e) { /* ignore */ }
    }

    function clearGmailToken() {
        try { sessionStorage.removeItem(GMAIL_TOKEN_KEY); } catch (e) { /* ignore */ }
    }

    function loadGis() {
        if (window.google && window.google.accounts && window.google.accounts.oauth2) return Promise.resolve();
        if (gisPromise) return gisPromise;
        gisPromise = new Promise(function (resolve, reject) {
            var s = document.createElement('script');
            s.src = 'https://accounts.google.com/gsi/client';
            s.async = true;
            s.onload = function () {
                if (window.google && window.google.accounts && window.google.accounts.oauth2) resolve();
                else { gisPromise = null; reject(new Error('gis-load')); }
            };
            s.onerror = function () { gisPromise = null; reject(new Error('gis-load')); };
            document.head.appendChild(s);
        });
        return gisPromise;
    }

    function requestGmailToken(clientId) {
        return new Promise(function (resolve, reject) {
            var settled = false;
            function done(ok, value) {
                if (settled) return;
                settled = true;
                if (ok) resolve(value); else reject(value);
            }
            try {
                var client = window.google.accounts.oauth2.initTokenClient({
                    client_id: clientId,
                    scope: GMAIL_SCOPE,
                    callback: function (resp) {
                        if (resp && resp.access_token) done(true, resp);
                        else done(false, new Error((resp && resp.error) || 'gmail-auth'));
                    },
                    error_callback: function (err) {
                        done(false, new Error((err && err.type) || 'gmail-auth'));
                    }
                });
                client.requestAccessToken();
            } catch (e) {
                done(false, new Error('gmail-auth'));
            }
        });
    }

    function gmailAuthMessage(code) {
        var c = String(code || '');
        if (c === 'access_denied' || c === 'popup_closed') {
            return 'You closed the Google sign-in window. Press Connect Gmail to try again.';
        }
        if (c === 'invalid_client' || c === 'origin_mismatch' || c === 'invalid_request') {
            return 'Google rejected this Client ID. Check the allowed web address in Google Cloud Console, then try again.';
        }
        if (c === 'gis-load') {
            return 'Could not load Google sign-in. Check your internet connection and try again.';
        }
        return 'Could not connect to Gmail. Try again.';
    }

    function formatMailDate(ms) {
        if (!ms) return '';
        try {
            return new Date(ms).toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' });
        } catch (e) {
            return '';
        }
    }

    function gmailFromName(from) {
        var text = String(from || '').trim();
        var m = text.match(/^"?(.+?)"?\s*<[^>]+>$/);
        return m ? m[1].replace(/^"|"$/g, '') : text;
    }

    async function startGmailConnect() {
        var c = clientById(drawerClientId);
        if (!c || !c.email) return;
        var clientId = gmailClientId();
        if (!clientId) {
            gmailState = gmailEmpty(c.email, 'idle');
            renderMailBox();
            return;
        }
        gmailState = gmailEmpty(c.email, 'connecting');
        renderMailBox();
        try {
            await loadGis();
            var resp = await requestGmailToken(clientId);
            saveGmailToken(resp.access_token, resp.expires_in);
            await gmailFetch(c.email);
        } catch (err) {
            console.warn('Gmail connect failed:', err && err.message);
            gmailState = gmailEmpty(c.email, 'error');
            gmailState.error = gmailAuthMessage(err && err.message);
            gmailState.needsConnect = true;
            renderMailBox();
        }
    }

    async function gmailFetch(email) {
        var c = clientById(drawerClientId);
        if (!c || !c.email) return;
        email = c.email;
        var token = getGmailToken();
        if (!token) {
            gmailState = gmailEmpty(email, 'idle');
            renderMailBox();
            return;
        }
        var reqId = ++gmailReqId;
        gmailState = gmailEmpty(email, 'loading');
        renderMailBox();
        try {
            var headers = { Authorization: 'Bearer ' + token };
            var listUrl = GMAIL_API + '/messages?maxResults=' + GMAIL_MAX + '&q=' + encodeURIComponent('from:' + email);
            var listRes = await fetch(listUrl, { headers: headers });
            if (reqId !== gmailReqId) return;
            if (listRes.status === 401) {
                clearGmailToken();
                gmailState = gmailEmpty(email, 'error');
                gmailState.error = 'Your Gmail connection expired. Press Connect Gmail to sign in again.';
                gmailState.needsConnect = true;
                renderMailBox();
                return;
            }
            if (!listRes.ok) {
                var detail = '';
                try {
                    var errJson = await listRes.json();
                    detail = (errJson && errJson.error && errJson.error.message) || '';
                } catch (e2) { /* ignore */ }
                var apiErr = new Error('gmail-' + listRes.status);
                apiErr.detail = detail;
                throw apiErr;
            }
            var listJson = await listRes.json();
            var msgs = (listJson && Array.isArray(listJson.messages)) ? listJson.messages.slice(0, GMAIL_MAX) : [];
            var items = await Promise.all(msgs.map(function (m) {
                return fetch(GMAIL_API + '/messages/' + encodeURIComponent(m.id) + '?format=metadata&metadataHeaders=From&metadataHeaders=Subject&metadataHeaders=Date', { headers: headers })
                    .then(function (r) { return r.ok ? r.json() : null; })
                    .then(function (j) {
                        if (!j) return null;
                        var h = {};
                        var hs = (j.payload && j.payload.headers) || [];
                        hs.forEach(function (x) { h[String(x.name || '').toLowerCase()] = String(x.value || ''); });
                        return {
                            id: m.id,
                            from: h.from || '',
                            subject: h.subject || '(No subject)',
                            date: Number(j.internalDate) || 0,
                            snippet: String(j.snippet || '')
                        };
                    })
                    .catch(function () { return null; });
            }));
            if (reqId !== gmailReqId) return;
            gmailState = gmailEmpty(email, 'ready');
            gmailState.items = items.filter(Boolean);
            renderMailBox();
        } catch (err) {
            if (reqId !== gmailReqId) return;
            console.warn('Gmail load failed:', err && err.message, err && err.detail);
            var code = String((err && err.message) || '');
            var detail = String((err && err.detail) || '');
            var loadMsg = 'Could not load emails right now. Check your internet connection and try again.';
            if (code === 'gmail-403') {
                if (/has not been used|disabled/i.test(detail)) {
                    loadMsg = 'The Gmail API is off in your Google Cloud project. Turn on the Gmail API there, wait 2 minutes, then press Try again.';
                } else if (/insufficient|scope/i.test(detail)) {
                    loadMsg = 'This sign-in did not include the Gmail read permission. Press Connect Gmail to sign in again and allow it.';
                } else {
                    loadMsg = 'Google blocked the Gmail request. Turn on the Gmail API and allow the Gmail read scope in Google Cloud Console, then try again.';
                }
            } else if (code.indexOf('gmail-') === 0) {
                loadMsg = 'Gmail returned an error (' + code.slice(6) + '). Press Try again. If it keeps failing, tell me this number.';
            }
            gmailState = gmailEmpty(email, 'error');
            gmailState.error = loadMsg;
            renderMailBox();
        }
    }

    function saveGmailClientId() {
        var c = clientById(drawerClientId);
        if (!c || !c.email) return;
        var input = $('gmail-client-input');
        var value = input ? String(input.value || '').trim() : '';
        if (!/^[A-Za-z0-9._-]+\.apps\.googleusercontent\.com$/.test(value)) {
            gmailState = gmailEmpty(c.email, 'idle');
            gmailState.setupError = 'That does not look like a Google Client ID. It ends with .apps.googleusercontent.com.';
            gmailState.pendingClientId = value;
            renderMailBox();
            return;
        }
        try { localStorage.setItem(GMAIL_CLIENT_KEY, value); } catch (e) { /* ignore */ }
        startGmailConnect();
    }

    /* ---------- Outlook (Microsoft Graph) ---------- */

    function outlookClientId() {
        if (OUTLOOK_CLIENT_ID) return String(OUTLOOK_CLIENT_ID).trim();
        try {
            return String(localStorage.getItem(OUTLOOK_CLIENT_KEY) || '').trim();
        } catch (e) {
            return '';
        }
    }

    function outlookRedirectUri() {
        return location.origin + location.pathname;
    }

    function getOutlookToken() {
        try {
            var raw = sessionStorage.getItem(OUTLOOK_TOKEN_KEY);
            if (!raw) return '';
            var t = JSON.parse(raw);
            if (!t || !t.token || !(Number(t.exp) > Date.now() + 30000)) {
                sessionStorage.removeItem(OUTLOOK_TOKEN_KEY);
                return '';
            }
            return String(t.token);
        } catch (e) {
            return '';
        }
    }

    function saveOutlookToken(token, expiresIn) {
        try {
            sessionStorage.setItem(OUTLOOK_TOKEN_KEY, JSON.stringify({
                token: token,
                exp: Date.now() + (Number(expiresIn) || 3300) * 1000
            }));
        } catch (e) { /* ignore */ }
    }

    function clearOutlookToken() {
        try { sessionStorage.removeItem(OUTLOOK_TOKEN_KEY); } catch (e) { /* ignore */ }
    }

    function base64Url(bytes) {
        var s = '';
        for (var i = 0; i < bytes.length; i++) s += String.fromCharCode(bytes[i]);
        return btoa(s).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
    }

    function randomUrlSafe(len) {
        var bytes = new Uint8Array(len);
        crypto.getRandomValues(bytes);
        return base64Url(bytes);
    }

    async function sha256Base64Url(text) {
        var digest = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(text));
        return base64Url(new Uint8Array(digest));
    }

    async function startOutlookConnect() {
        var c = clientById(drawerClientId);
        if (!c || !c.email) return;
        var clientId = outlookClientId();
        if (!clientId) {
            outlookState = gmailEmpty(c.email, 'idle');
            renderMailBox();
            return;
        }
        outlookState = gmailEmpty(c.email, 'connecting');
        renderMailBox();
        try {
            var verifier = randomUrlSafe(48);
            var state = randomUrlSafe(16);
            var challenge = await sha256Base64Url(verifier);
            try {
                sessionStorage.setItem(OUTLOOK_PENDING_KEY, JSON.stringify({
                    verifier: verifier,
                    state: state,
                    clientId: clientId,
                    clientIdForClient: c.id,
                    email: c.email
                }));
            } catch (e) { /* ignore */ }
            var url = OUTLOOK_AUTH + '?' +
                'client_id=' + encodeURIComponent(clientId) +
                '&response_type=code' +
                '&redirect_uri=' + encodeURIComponent(outlookRedirectUri()) +
                '&response_mode=query' +
                '&scope=' + encodeURIComponent(OUTLOOK_SCOPE) +
                '&state=' + encodeURIComponent(state) +
                '&code_challenge=' + encodeURIComponent(challenge) +
                '&code_challenge_method=S256' +
                '&prompt=select_account';
            window.location.href = url;
        } catch (err) {
            console.warn('Outlook connect failed:', err && err.message);
            outlookState = gmailEmpty(c.email, 'error');
            outlookState.error = 'Could not start Microsoft sign-in. Check your internet connection and try again.';
            outlookState.needsConnect = true;
            renderMailBox();
        }
    }

    function cleanLocationQuery() {
        try {
            history.replaceState(null, '', location.pathname + location.hash);
        } catch (e) { /* ignore */ }
    }

    async function handleOutlookRedirect() {
        var params = new URLSearchParams(location.search || '');
        var code = params.get('code');
        var errCode = params.get('error');
        if (!code && !errCode) return;

        var pending = null;
        try { pending = JSON.parse(sessionStorage.getItem(OUTLOOK_PENDING_KEY) || 'null'); } catch (e) { pending = null; }
        if (!pending || !pending.state) return;
        if (params.get('state') === null) return;

        cleanLocationQuery();
        try { sessionStorage.removeItem(OUTLOOK_PENDING_KEY); } catch (e) { /* ignore */ }

        var ret = { clientId: pending.clientIdForClient || '', email: pending.email || '', error: '' };

        if (errCode) {
            ret.error = errCode === 'access_denied'
                ? 'You closed or cancelled the Microsoft sign-in window. Press Connect Outlook to try again.'
                : 'Microsoft sign-in failed (' + errCode + '). Press Connect Outlook to try again.';
        } else if (params.get('state') !== pending.state) {
            ret.error = 'Microsoft sign-in could not be checked. Press Connect Outlook to try again.';
        } else {
            try {
                var body = new URLSearchParams();
                body.set('client_id', pending.clientId || '');
                body.set('grant_type', 'authorization_code');
                body.set('code', code);
                body.set('redirect_uri', outlookRedirectUri());
                body.set('scope', OUTLOOK_SCOPE);
                body.set('code_verifier', pending.verifier || '');
                var res = await fetch(OUTLOOK_TOKEN, {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
                    body: body.toString()
                });
                var json = null;
                try { json = await res.json(); } catch (e2) { json = null; }
                if (!res.ok || !json || !json.access_token) {
                    var errName = String((json && json.error) || '');
                    var errDesc = String((json && json.error_description) || '');
                    if (errName === 'invalid_client' || /redirect/i.test(errDesc)) {
                        ret.error = 'Microsoft rejected this Application (client) ID or redirect address. Check both in the Azure app registration, then press Connect Outlook to try again.';
                    } else {
                        ret.error = 'Could not finish Microsoft sign-in. Press Connect Outlook to try again.';
                    }
                } else {
                    saveOutlookToken(json.access_token, json.expires_in);
                }
            } catch (e3) {
                ret.error = 'Could not finish Microsoft sign-in. Check your internet connection and press Connect Outlook to try again.';
            }
        }

        try { sessionStorage.setItem(OUTLOOK_RETURN_KEY, JSON.stringify(ret)); } catch (e4) { /* ignore */ }
    }

    function resumeOutlookReturn() {
        var raw = null;
        try {
            raw = sessionStorage.getItem(OUTLOOK_RETURN_KEY);
            sessionStorage.removeItem(OUTLOOK_RETURN_KEY);
        } catch (e) { raw = null; }
        if (!raw) return;
        var ret = null;
        try { ret = JSON.parse(raw); } catch (e) { ret = null; }
        if (!ret || !ret.clientId) return;
        var c = clientById(ret.clientId);
        if (!c || !c.email) return;
        if (ret.error) {
            outlookState = gmailEmpty(c.email, 'error');
            outlookState.error = ret.error;
            outlookState.needsConnect = true;
            renderMailBox();
        }
        openDrawer(ret.clientId);
    }

    async function outlookFetch(email) {
        var c = clientById(drawerClientId);
        if (!c || !c.email) return;
        email = c.email;
        var token = getOutlookToken();
        if (!token) {
            outlookState = gmailEmpty(email, 'idle');
            renderMailBox();
            return;
        }
        var reqId = ++outlookReqId;
        outlookState = gmailEmpty(email, 'loading');
        renderMailBox();
        try {
            var selectQ = '&$top=' + OUTLOOK_MAX +
                '&$select=' + encodeURIComponent('subject,from,receivedDateTime,bodyPreview,webLink');
            var fromFilter = "from/emailAddress/address eq '" + String(email).toLowerCase().replace(/'/g, "''") + "'";
            var fromUrl = OUTLOOK_API + '?$filter=' + encodeURIComponent(fromFilter) +
                '&$orderby=' + encodeURIComponent('receivedDateTime desc') + selectQ;
            var toUrl = OUTLOOK_API + '?$search=' + encodeURIComponent('"to:' + email + '"') + selectQ;
            var results = await Promise.all([
                fetch(fromUrl, { headers: { Authorization: 'Bearer ' + token } }),
                fetch(toUrl, { headers: { Authorization: 'Bearer ' + token } }).catch(function () { return null; })
            ]);
            if (reqId !== outlookReqId) return;
            var res = results[0];
            var toRes = results[1];
            if (res.status === 401) {
                clearOutlookToken();
                outlookState = gmailEmpty(email, 'error');
                outlookState.error = 'Your Outlook connection expired. Press Connect Outlook to sign in again.';
                outlookState.needsConnect = true;
                renderMailBox();
                return;
            }
            if (!res.ok) {
                var detail = '';
                try {
                    var errJson = await res.json();
                    detail = (errJson && errJson.error && errJson.error.message) || '';
                } catch (e2) { /* ignore */ }
                var apiErr = new Error('outlook-' + res.status);
                apiErr.detail = detail;
                throw apiErr;
            }
            var json = await res.json();
            var rawList = (json && Array.isArray(json.value)) ? json.value.slice() : [];
            if (toRes && toRes.ok) {
                try {
                    var toJson = await toRes.json();
                    if (toJson && Array.isArray(toJson.value)) rawList = rawList.concat(toJson.value);
                } catch (e3) { /* ignore */ }
            }
            if (reqId !== outlookReqId) return;
            var seenIds = {};
            var items = rawList.filter(function (m) {
                var key = (m && m.id) || '';
                if (key && seenIds[key]) return false;
                if (key) seenIds[key] = true;
                return true;
            }).map(function (m) {
                var addr = (m.from && m.from.emailAddress) || {};
                return {
                    id: m.id || '',
                    from: addr.name || addr.address || '',
                    subject: m.subject || '(No subject)',
                    date: m.receivedDateTime ? Date.parse(m.receivedDateTime) || 0 : 0,
                    snippet: String(m.bodyPreview || ''),
                    href: m.webLink || 'https://outlook.live.com/mail/0/'
                };
            }).sort(function (a, b) { return b.date - a.date; }).slice(0, OUTLOOK_MAX);
            if (reqId !== outlookReqId) return;
            outlookState = gmailEmpty(email, 'ready');
            outlookState.items = items;
            renderMailBox();
        } catch (err) {
            if (reqId !== outlookReqId) return;
            console.warn('Outlook load failed:', err && err.message, err && err.detail);
            var code = String((err && err.message) || '');
            var outDetail = String((err && err.detail) || '');
            var loadMsg = 'Could not load Outlook emails right now. Check your internet connection and try again.';
            if (code === 'outlook-403') {
                if (/Mail\.Read|insufficient|scope|permission/i.test(outDetail)) {
                    loadMsg = 'This sign-in did not include the Mail.Read permission. Press Connect Outlook to sign in again and allow it.';
                } else {
                    loadMsg = 'Microsoft blocked the Outlook request. Add the Mail.Read permission in the Azure app registration, then press Try again.';
                }
            } else if (code.indexOf('outlook-') === 0) {
                loadMsg = 'Outlook returned an error (' + code.slice(8) + '). Press Try again. If it keeps failing, tell me this number.';
            }
            outlookState = gmailEmpty(email, 'error');
            outlookState.error = loadMsg;
            renderMailBox();
        }
    }

    function saveOutlookClientId() {
        var c = clientById(drawerClientId);
        if (!c || !c.email) return;
        var input = $('outlook-client-input');
        var value = input ? String(input.value || '').trim() : '';
        if (!/^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$/.test(value)) {
            outlookState = gmailEmpty(c.email, 'idle');
            outlookState.setupError = 'That does not look like an Application (client) ID. It has 5 parts with dashes.';
            outlookState.pendingClientId = value;
            renderMailBox();
            return;
        }
        try { localStorage.setItem(OUTLOOK_CLIENT_KEY, value); } catch (e) { /* ignore */ }
        startOutlookConnect();
    }

    /* ---------- iCloud Mail (relay in control-center/mail-relay) ---------- */

    function icloudRelayUrl() {
        if (ICLOUD_RELAY_URL) return String(ICLOUD_RELAY_URL).trim().replace(/\/+$/, '');
        try {
            return String(localStorage.getItem(ICLOUD_RELAY_KEY) || '').trim().replace(/\/+$/, '');
        } catch (e) {
            return '';
        }
    }

    function getIcloudLogin() {
        try {
            var raw = sessionStorage.getItem(ICLOUD_LOGIN_KEY);
            if (!raw) return null;
            var login = JSON.parse(raw);
            if (!login || !login.relay || !login.user || !login.pass) return null;
            return login;
        } catch (e) {
            return null;
        }
    }

    function hasIcloudLogin() {
        return !!getIcloudLogin();
    }

    function saveIcloudLogin(relay, user, pass) {
        try {
            sessionStorage.setItem(ICLOUD_LOGIN_KEY, JSON.stringify({ relay: relay, user: user, pass: pass }));
        } catch (e) { /* ignore */ }
    }

    function clearIcloudLogin() {
        try { sessionStorage.removeItem(ICLOUD_LOGIN_KEY); } catch (e) { /* ignore */ }
    }

    function saveIcloudSetup() {
        var c = clientById(drawerClientId);
        if (!c || !c.email) return;
        var relayEl = $('icloud-relay-input');
        var userEl = $('icloud-user-input');
        var passEl = $('icloud-pass-input');
        var relay = relayEl ? String(relayEl.value || '').trim().replace(/\/+$/, '') : '';
        var user = userEl ? String(userEl.value || '').trim() : '';
        var pass = passEl ? String(passEl.value || '').trim() : '';

        var st = gmailEmpty(c.email, 'idle');
        st.pendingRelay = relay;
        st.pendingUser = user;

        if (!/^https:\/\/[^\s/]+(\/\S*)?$/i.test(relay)) {
            st.setupError = 'Enter the relay address. It starts with https:// and is the address of your Cloudflare Worker.';
            icloudState = st;
            renderMailBox();
            return;
        }
        if (!EMAIL_RE.test(user)) {
            st.setupError = 'Enter your own iCloud email address.';
            icloudState = st;
            renderMailBox();
            return;
        }
        if (!pass) {
            st.setupError = 'Enter the app-specific password from appleid.apple.com.';
            icloudState = st;
            renderMailBox();
            return;
        }

        saveIcloudLogin(relay, user, pass);
        try { localStorage.setItem(ICLOUD_RELAY_KEY, relay); } catch (e) { /* ignore */ }
        icloudState = gmailEmpty(c.email, 'idle');
        icloudFetch(c.email);
    }

    async function icloudFetch(email) {
        var c = clientById(drawerClientId);
        if (!c || !c.email) return;
        email = c.email;
        var login = getIcloudLogin();
        if (!login) {
            icloudState = gmailEmpty(email, 'idle');
            renderMailBox();
            return;
        }
        var reqId = ++icloudReqId;
        icloudState = gmailEmpty(email, 'loading');
        renderMailBox();
        try {
            var res = await fetch(login.relay.replace(/\/+$/, '') + '/search', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ email: email, user: login.user, pass: login.pass })
            });
            if (reqId !== icloudReqId) return;
            if (res.status === 401) {
                clearIcloudLogin();
                icloudState = gmailEmpty(email, 'error');
                icloudState.error = 'iCloud did not accept your iCloud email and app-specific password. Make a new app-specific password at appleid.apple.com, then enter it again.';
                icloudState.needsConnect = true;
                renderMailBox();
                return;
            }
            if (!res.ok) {
                var detail = '';
                try {
                    var errJson = await res.json();
                    detail = (errJson && errJson.error) || '';
                } catch (e2) { /* ignore */ }
                var apiErr = new Error('icloud-' + res.status);
                apiErr.detail = detail;
                throw apiErr;
            }
            var json = await res.json();
            var items = ((json && Array.isArray(json.items)) ? json.items : []).map(function (m) {
                return {
                    id: '',
                    from: m.from || '',
                    subject: m.subject || '(No subject)',
                    date: Number(m.date) || 0,
                    snippet: String(m.snippet || ''),
                    href: m.href || 'https://www.icloud.com/mail/'
                };
            }).sort(function (a, b) { return b.date - a.date; }).slice(0, 8);
            if (reqId !== icloudReqId) return;
            icloudState = gmailEmpty(email, 'ready');
            icloudState.items = items;
            renderMailBox();
        } catch (err) {
            if (reqId !== icloudReqId) return;
            console.warn('iCloud load failed:', err && err.message, err && err.detail);
            var code = String((err && err.message) || '');
            var loadMsg = 'Could not reach the iCloud relay. Check the relay address, that this web address is allowed in the relay settings, and your internet connection, then press Try again.';
            if (code === 'icloud-403') {
                loadMsg = 'The iCloud relay blocked this page. Add this web address to ALLOWED_ORIGINS in the relay settings, then try again.';
            } else if (code === 'icloud-400') {
                loadMsg = 'The iCloud relay did not get a valid email address. Check the client email and try again.';
            } else if (code === 'icloud-404' || code === 'icloud-405') {
                loadMsg = 'The iCloud relay address did not answer like a relay. Check the relay address, then try again.';
            } else if (code.indexOf('icloud-') === 0) {
                loadMsg = 'The iCloud relay could not read iCloud Mail (error ' + code.slice(7) + '). Check the app-specific password, then press Try again.';
            }
            icloudState = gmailEmpty(email, 'error');
            icloudState.error = loadMsg;
            renderMailBox();
        }
    }

    /* ---------- mail box: one block for each mail service ---------- */

    function mailProviderState(state, email) {
        return mailStateMatches(state, email) ? state : gmailEmpty(email, 'idle');
    }

    function mailItemsHtml(items, hrefFor) {
        if (!items.length) return '';
        return '<div class="ch-mini-list">' + items.map(function (m) {
            return '<a class="ch-mini ch-mail-item" href="' + esc(hrefFor(m)) + '" target="_blank" rel="noopener noreferrer">' +
                '<div class="ch-mini-body">' +
                '<strong>' + esc(m.subject) + '</strong>' +
                (m.snippet ? '<small>' + esc(m.snippet) + '</small>' : '') +
                '<small class="ch-mini-when">' + esc(gmailFromName(m.from)) + (m.date ? ' · ' + esc(formatMailDate(m.date)) : '') + '</small>' +
                '</div>' +
                '<span class="ch-mail-open" aria-hidden="true">↗</span>' +
                '</a>';
        }).join('') + '</div>';
    }

    function mailProviderHtml(provider, label, email, st, opts) {
        var body = '';
        var buttons = '';
        var connected = opts.connected;

        if (st.status === 'connecting') {
            body = '<p class="ch-mail-note">' + esc(opts.connectingText) + '</p>';
            buttons = '<button type="button" class="ch-btn" disabled>Connecting…</button>';
        } else if (st.status === 'loading') {
            body = '<p class="ch-mail-note">' + esc(opts.loadingText) + '</p>';
            buttons = '<button type="button" class="ch-btn" disabled>Loading…</button>';
        } else if (st.status === 'ready') {
            buttons = '<button type="button" class="ch-mini-btn" data-action="' + esc(opts.refreshAction) + '">Refresh</button>';
            body = st.items.length
                ? mailItemsHtml(st.items, opts.hrefFor)
                : '<p class="ch-mini-empty">No emails from ' + esc(email) + ' yet.</p>';
        } else if (st.status === 'error') {
            body = '<p class="ch-mail-error" role="alert">' + esc(st.error || 'Could not load emails.') + '</p>';
            buttons = (st.needsConnect || !connected)
                ? (opts.connectAction
                    ? '<button type="button" class="ch-btn" data-action="' + esc(opts.connectAction) + '">' + esc(opts.connectLabel) + '</button>'
                    : '')
                : '<button type="button" class="ch-btn" data-action="' + esc(opts.refreshAction) + '">Try again</button>';
        } else {
            body = '<p class="ch-mail-note">' + esc(opts.idleText) + '</p>';
            if (opts.canRequest) {
                buttons = connected
                    ? '<button type="button" class="ch-btn" data-action="' + esc(opts.refreshAction) + '">Load emails</button>'
                    : (opts.connectAction
                        ? '<button type="button" class="ch-btn ch-btn-primary" data-action="' + esc(opts.connectAction) + '">' + esc(opts.connectLabel) + '</button>'
                        : '');
            }
        }

        var tag = st.status === 'ready' ? String(st.items.length) : (connected && st.status !== 'error' ? opts.tag : '');
        return '<div class="ch-mail-provider" data-mail-provider="' + esc(provider) + '">' +
            '<h4>' + esc(label) + (tag ? ' <span class="ch-tag">' + esc(tag) + '</span>' : '') + '</h4>' +
            '<div class="ch-mail-body">' + body + '</div>' +
            (buttons ? '<div class="ch-mail-actions">' + buttons + '</div>' : '') +
            (opts.setupHtml || '') +
            '</div>';
    }

    function gmailSetupHtml(st) {
        if (gmailClientId()) return '';
        return '<form class="ch-mail-setup" id="gmail-setup-form" novalidate>' +
            '<label for="gmail-client-input">Google Client ID</label>' +
            '<input id="gmail-client-input" type="text" autocomplete="off" spellcheck="false" placeholder="1234567890-abc.apps.googleusercontent.com" value="' + esc(st.pendingClientId || '') + '">' +
            (st.setupError ? '<p class="ch-mail-error" role="alert">' + esc(st.setupError) + '</p>' : '') +
            '<p class="ch-mail-note">Make a Web client ID in Google Cloud Console. Add <strong>' + esc(location.origin) + '</strong> as an allowed web address. Add the Gmail read scope. Then paste the Client ID here. It stays in this browser.</p>' +
            '<button type="submit" class="ch-btn">Save Client ID</button>' +
            '</form>';
    }

    function outlookSetupHtml(st) {
        if (outlookClientId()) return '';
        return '<form class="ch-mail-setup" id="outlook-setup-form" novalidate>' +
            '<label for="outlook-client-input">Application (client) ID</label>' +
            '<input id="outlook-client-input" type="text" autocomplete="off" spellcheck="false" placeholder="00000000-0000-0000-0000-000000000000" value="' + esc(st.pendingClientId || '') + '">' +
            (st.setupError ? '<p class="ch-mail-error" role="alert">' + esc(st.setupError) + '</p>' : '') +
            '<p class="ch-mail-note">Make an app registration in the Microsoft Azure portal. Add <strong>' + esc(outlookRedirectUri()) + '</strong> as a Single-page application (SPA) redirect address. Add the Microsoft Graph <strong>Mail.Read</strong> permission. Then paste the Application (client) ID here. It stays in this browser.</p>' +
            '<button type="submit" class="ch-btn">Save Client ID</button>' +
            '</form>';
    }

    function icloudSetupHtml(st) {
        var login = getIcloudLogin();
        return '<form class="ch-mail-setup" id="icloud-setup-form" novalidate>' +
            '<label for="icloud-relay-input">Relay address</label>' +
            '<input id="icloud-relay-input" type="url" autocomplete="off" spellcheck="false" placeholder="https://your-worker.workers.dev" value="' + esc(st.pendingRelay || icloudRelayUrl()) + '">' +
            '<label for="icloud-user-input">iCloud email</label>' +
            '<input id="icloud-user-input" type="email" autocomplete="off" spellcheck="false" placeholder="you@icloud.com" value="' + esc(st.pendingUser || (login ? login.user : '')) + '">' +
            '<label for="icloud-pass-input">App-specific password</label>' +
            '<input id="icloud-pass-input" type="password" autocomplete="off" placeholder="xxxx-xxxx-xxxx-xxxx" value="">' +
            (st.setupError ? '<p class="ch-mail-error" role="alert">' + esc(st.setupError) + '</p>' : '') +
            '<p class="ch-mail-note">Apple does not let a web page read iCloud Mail directly. Deploy the small relay from the mail-relay folder in the Control Center project, then paste its address here. Make an app-specific password at appleid.apple.com. These details stay in this browser tab only.</p>' +
            '<button type="submit" class="ch-btn">Save and connect</button>' +
            '</form>';
    }

    function renderMailBox() {
        var box = $('drawer-mail');
        if (!box) return;
        var c = clientById(drawerClientId);
        if (!c || !c.email) { box.innerHTML = ''; return; }

        var email = c.email;

        var gSt = mailProviderState(gmailState, email);
        var gConnected = !!getGmailToken();
        var gmailHtml = mailProviderHtml('gmail', 'Gmail', email, gSt, {
            connected: gConnected,
            canRequest: !!gmailClientId(),
            connectAction: 'gmail-connect',
            refreshAction: 'gmail-refresh',
            connectLabel: 'Connect Gmail',
            connectingText: 'Waiting for Google sign-in…',
            loadingText: 'Checking your inbox…',
            idleText: gConnected
                ? 'Show emails in your Gmail inbox from ' + email + '.'
                : 'See emails in your Gmail inbox from ' + email + '. You pick the Google account one time.',
            tag: 'Gmail',
            hrefFor: function (m) { return 'https://mail.google.com/mail/u/0/#all/' + encodeURIComponent(m.id); },
            setupHtml: gmailSetupHtml(gSt)
        });

        var oSt = mailProviderState(outlookState, email);
        var oConnected = !!getOutlookToken();
        var outlookHtml = mailProviderHtml('outlook', 'Outlook', email, oSt, {
            connected: oConnected,
            canRequest: !!outlookClientId(),
            connectAction: 'outlook-connect',
            refreshAction: 'outlook-refresh',
            connectLabel: 'Connect Outlook',
            connectingText: 'Waiting for Microsoft sign-in…',
            loadingText: 'Checking your Outlook inbox…',
            idleText: oConnected
                ? 'Show emails in your Outlook mailbox from ' + email + '.'
                : 'See emails in your Outlook mailbox from ' + email + '. You pick the Microsoft account one time.',
            tag: 'Outlook',
            hrefFor: function (m) { return m.href || 'https://outlook.live.com/mail/0/'; },
            setupHtml: outlookSetupHtml(oSt)
        });

        var iSt = mailProviderState(icloudState, email);
        var iConnected = hasIcloudLogin();
        var icloudHtml = mailProviderHtml('icloud', 'iCloud Mail', email, iSt, {
            connected: iConnected,
            canRequest: iConnected,
            connectAction: '',
            refreshAction: 'icloud-refresh',
            connectLabel: '',
            connectingText: '',
            loadingText: 'Checking your iCloud inbox…',
            idleText: iConnected
                ? 'Show emails in your iCloud inbox from ' + email + '.'
                : 'See emails in your iCloud inbox from ' + email + '. You need your iCloud email, an app-specific password, and your relay address.',
            tag: 'iCloud',
            hrefFor: function (m) { return m.href || 'https://www.icloud.com/mail/'; },
            setupHtml: (!iConnected || iSt.needsConnect) ? icloudSetupHtml(iSt) : ''
        });

        box.innerHTML = '<h3>Emails from this client</h3>' + gmailHtml + outlookHtml + icloudHtml;
    }

    /* ---------- record modal ---------- */

    function textField(name, label, value, o) {
        o = o || {};
        return '<div class="ch-field' + (o.wide ? ' ch-field-wide' : '') + '">' +
            '<label for="rf-' + name + '">' + esc(label) + '</label>' +
            '<input id="rf-' + name + '" name="' + name + '" type="' + (o.type || 'text') + '"' +
            ' value="' + esc(value == null ? '' : value) + '"' +
            ' placeholder="' + esc(o.ph || '') + '"' +
            (o.max ? ' maxlength="' + o.max + '"' : '') +
            (o.req ? ' required' : '') +
            (o.min != null ? ' min="' + o.min + '"' : '') +
            (o.step ? ' step="' + o.step + '"' : '') +
            ' autocomplete="off"></div>';
    }

    function areaField(name, label, value, o) {
        o = o || {};
        return '<div class="ch-field ch-field-wide">' +
            '<label for="rf-' + name + '">' + esc(label) + '</label>' +
            '<textarea id="rf-' + name + '" name="' + name + '" rows="3" maxlength="' + (o.max || 2000) + '"' +
            ' placeholder="' + esc(o.ph || '') + '"' + (o.req ? ' required' : '') + '>' +
            esc(value || '') + '</textarea></div>';
    }

    function selectField(name, label, options, value, o) {
        o = o || {};
        var html = '<div class="ch-field' + (o.wide ? ' ch-field-wide' : '') + '">' +
            '<label for="rf-' + name + '">' + esc(label) + '</label>' +
            '<select id="rf-' + name + '" name="' + name + '"' + (o.req ? ' required' : '') + '>';
        options.forEach(function (opt) {
            html += '<option value="' + esc(opt.id) + '"' + (String(opt.id) === String(value == null ? '' : value) ? ' selected' : '') + '>' + esc(opt.label) + '</option>';
        });
        return html + '</select></div>';
    }

    function buildForm(type, v) {
        v = v || {};
        var html = '';
        if (type === 'client') {
            html += textField('name', 'Client name', v.name, { req: true, max: 80, ph: 'Jane Smith' });
            html += textField('company', 'Business', v.company, { max: 80, ph: 'Smith Bakery' });
            html += textField('email', 'Email', v.email, { type: 'email', max: 120, ph: 'jane@example.com' });
            html += textField('phone', 'Phone', v.phone, { type: 'tel', max: 40, ph: '(555) 123-4567' });
            html += selectField('status', 'Status', CLIENT_STATUS, v.status || 'lead');
            html += textField('source', 'How they found you', v.source, { max: 80, ph: 'Referral, Instagram, …' });
            html += areaField('notes', 'Notes', v.notes, { ph: 'Anything useful about this client' });
        } else if (type === 'deal') {
            html += textField('title', 'Deal name', v.title, { req: true, max: 90, ph: 'Bakery website' });
            html += selectField('clientId', 'Client', clientOptionList(), v.clientId || '');
            html += textField('value', 'Value (USD)', v.value ? v.value : '', { type: 'number', min: 0, step: '0.01', ph: '1200' });
            html += selectField('stage', 'Stage', STAGES, v.stage || 'lead');
            html += textField('nextStep', 'Next step', v.nextStep, { max: 140, ph: 'Send quote by Friday' });
            html += textField('closeDate', 'Expected close date', v.closeDate, { type: 'date' });
        } else if (type === 'proposal') {
            html += textField('title', 'Proposal name', v.title, { req: true, max: 90, ph: 'Starter package' });
            html += selectField('clientId', 'Client', clientOptionList(), v.clientId || '');
            html += textField('amount', 'Amount (USD)', v.amount ? v.amount : '', { type: 'number', min: 0, step: '0.01', ph: '99' });
            html += selectField('status', 'Status', PROPOSAL_STATUS, v.status || 'draft');
            html += textField('validUntil', 'Valid until', v.validUntil, { type: 'date' });
            html += areaField('notes', 'Notes', v.notes, { ph: 'What the proposal includes' });
        } else if (type === 'invoice') {
            html += textField('number', 'Invoice number', v.number, { req: true, max: 30, ph: 'INV-1001' });
            html += selectField('clientId', 'Client', clientOptionList(), v.clientId || '');
            html += textField('amount', 'Amount (USD)', v.amount ? v.amount : '', { type: 'number', min: 0, step: '0.01', ph: '199' });
            html += selectField('status', 'Status', INVOICE_STATUS, v.status || 'draft');
            html += textField('issued', 'Issue date', v.issued, { type: 'date' });
            html += textField('dueDate', 'Due date', v.dueDate, { type: 'date' });
            html += areaField('notes', 'Note', v.notes, { ph: 'What this invoice covers' });
        } else if (type === 'note') {
            html += selectField('clientId', 'Client', clientOptionList(), v.clientId || '');
            html += selectField('type', 'Type', NOTE_TYPES, v.type || 'note');
            html += areaField('text', 'Note', v.text, { req: true, max: 4000, ph: 'Called about the menu update. Sending a quote on Friday.' });
        }
        return html;
    }

    function nextInvoiceNumber() {
        var max = 1000;
        data.invoices.forEach(function (inv) {
            var m = String(inv.number || '').match(/(\d+)\s*$/);
            if (m) max = Math.max(max, parseInt(m[1], 10));
        });
        return 'INV-' + (max + 1);
    }

    function openRecordForm(type, id, prefill) {
        var info = TYPE_INFO[type];
        if (!info) return;
        var modal = $('record-modal');
        var existing = id ? findRec(type, id) : null;
        if (id && !existing) {
            toast('That ' + info.noun + ' was not found.', true);
            return;
        }

        editing = { type: type, id: id || null };

        var values = existing ? Object.assign({}, existing) : Object.assign({}, prefill || {});
        if (!existing && type === 'invoice') {
            if (!values.number) values.number = nextInvoiceNumber();
            if (!values.issued) values.issued = todayStr();
        }

        $('record-modal-eyebrow').textContent = (existing ? 'EDIT ' : 'NEW ') + info.noun.toUpperCase();
        $('record-modal-title').textContent = existing
            ? 'Edit ' + info.noun
            : 'Add ' + info.noun;

        $('record-fields').innerHTML = buildForm(type, values);
        var errEl = $('record-error');
        errEl.textContent = '';
        errEl.hidden = true;

        $('record-save').textContent = existing ? 'Save changes' : 'Add ' + info.noun;

        modal.showModal();

        var first = $('record-fields').querySelector('input, select, textarea');
        if (first) first.focus();
    }

    function clientKnown(list, id) {
        if (!id) return false;
        for (var i = 0; i < list.length; i++) {
            if (list[i].id === id) return true;
        }
        return false;
    }

    function buildRecord(type, raw, existing, knownClients) {
        var rec = existing ? Object.assign({}, existing) : { id: makeId(), createdAt: new Date().toISOString() };
        var clients = knownClients || data.clients;
        var value;

        if (type === 'client') {
            if (!raw.name) return { error: 'Enter a client name.' };
            if (raw.email && !EMAIL_RE.test(raw.email)) return { error: 'Enter an email like name@example.com, or leave it empty.' };
            rec.name = raw.name.slice(0, 80);
            rec.company = (raw.company || '').slice(0, 80);
            rec.email = (raw.email || '').slice(0, 120);
            rec.phone = (raw.phone || '').slice(0, 40);
            rec.status = validChoice(CLIENT_STATUS, raw.status, 'lead');
            rec.source = (raw.source || '').slice(0, 80);
            rec.notes = (raw.notes || '').slice(0, 2000);
        } else if (type === 'deal') {
            if (!raw.title) return { error: 'Enter a deal name.' };
            value = parseMoney(raw.value);
            if (value === null) return { error: 'Enter a value of $0 or more, or leave it empty.' };
            if (raw.closeDate && !isDateStr(raw.closeDate)) return { error: 'Enter a valid close date, or leave it empty.' };
            rec.title = raw.title.slice(0, 90);
            rec.clientId = clientKnown(clients, raw.clientId) ? raw.clientId : '';
            rec.value = value;
            rec.stage = validChoice(STAGES, raw.stage, 'lead');
            rec.nextStep = (raw.nextStep || '').slice(0, 140);
            rec.closeDate = isDateStr(raw.closeDate) ? raw.closeDate : '';
            rec.updatedAt = new Date().toISOString();
        } else if (type === 'proposal') {
            if (!raw.title) return { error: 'Enter a proposal name.' };
            value = parseMoney(raw.amount);
            if (value === null) return { error: 'Enter an amount of $0 or more, or leave it empty.' };
            if (raw.validUntil && !isDateStr(raw.validUntil)) return { error: 'Enter a valid date, or leave it empty.' };
            rec.title = raw.title.slice(0, 90);
            rec.clientId = clientKnown(clients, raw.clientId) ? raw.clientId : '';
            rec.amount = value;
            rec.status = validChoice(PROPOSAL_STATUS, raw.status, 'draft');
            rec.validUntil = isDateStr(raw.validUntil) ? raw.validUntil : '';
            rec.notes = (raw.notes || '').slice(0, 2000);
            rec.updatedAt = new Date().toISOString();
        } else if (type === 'invoice') {
            if (!raw.number) return { error: 'Enter an invoice number.' };
            value = parseMoney(raw.amount);
            if (value === null) return { error: 'Enter an amount of $0 or more, or leave it empty.' };
            if (raw.issued && !isDateStr(raw.issued)) return { error: 'Enter a valid issue date, or leave it empty.' };
            if (raw.dueDate && !isDateStr(raw.dueDate)) return { error: 'Enter a valid due date, or leave it empty.' };
            rec.number = raw.number.slice(0, 30);
            rec.clientId = clientKnown(clients, raw.clientId) ? raw.clientId : '';
            rec.amount = value;
            rec.status = validChoice(INVOICE_STATUS, raw.status, 'draft');
            rec.issued = isDateStr(raw.issued) ? raw.issued : '';
            rec.dueDate = isDateStr(raw.dueDate) ? raw.dueDate : '';
            rec.notes = (raw.notes || '').slice(0, 2000);
            rec.updatedAt = new Date().toISOString();
        } else if (type === 'note') {
            if (!raw.text) return { error: 'Write the note first.' };
            rec.clientId = clientKnown(clients, raw.clientId) ? raw.clientId : '';
            rec.type = validChoice(NOTE_TYPES, raw.type, 'note');
            rec.text = raw.text.slice(0, 4000);
        } else {
            return { error: 'Unknown record type.' };
        }

        return { record: rec };
    }

    async function submitRecordForm(event) {
        event.preventDefault();
        if (!editing || saving) return;

        var type = editing.type;
        var id = editing.id;
        var modal = $('record-modal');
        var errEl = $('record-error');
        var saveBtn = $('record-save');
        var defaultLabel = saveBtn ? saveBtn.textContent : 'Save';

        var raw = {};
        new FormData($('record-form')).forEach(function (value, key) {
            raw[key] = String(value).trim();
        });

        var existing = id ? findRec(type, id) : null;
        if (id && !existing) {
            modal.close();
            toast('That record was not found.', true);
            return;
        }

        var result = buildRecord(type, raw, existing);
        if (result.error) {
            errEl.textContent = result.error;
            errEl.hidden = false;
            return;
        }

        var noun = TYPE_INFO[type].noun;
        var wasNew = !existing;
        saving = true;
        setSyncChip('Saving…');
        errEl.hidden = true;
        if (saveBtn) {
            saveBtn.disabled = true;
            saveBtn.textContent = 'Saving…';
        }

        try {
            await cloudPut(type, result.record);
            applyLocalRecord(type, result.record);
            modal.close();
            editing = null;
            renderAll();
            finishSave(true);
            toast(capitalize(noun) + (wasNew ? ' added.' : ' updated.'));
            if (type === 'invoice') runRevenueSync(true);
        } catch (err) {
            console.error('Client Hub save failed:', err);
            errEl.textContent = syncErrorMessage(err);
            errEl.hidden = false;
            finishSave(false);
        } finally {
            if (saveBtn) {
                saveBtn.disabled = false;
                saveBtn.textContent = defaultLabel;
            }
        }
    }

    /* ---------- delete and confirm ---------- */

    function askConfirm(opts) {
        var modal = $('confirm-modal');
        $('confirm-eyebrow').textContent = opts.eyebrow || 'PLEASE CONFIRM';
        $('confirm-title').textContent = opts.title;
        $('confirm-text').textContent = opts.text;
        var okBtn = $('confirm-ok');
        okBtn.textContent = opts.okLabel || 'Delete';
        okBtn.classList.toggle('ch-btn-danger-solid', opts.danger !== false);
        confirmCb = opts.onOk || null;
        modal.showModal();
    }

    function askDelete(type, id) {
        var info = TYPE_INFO[type];
        var rec = findRec(type, id);
        if (!info || !rec) return;

        var label = rec.name || rec.title || rec.number || rec.text || '';
        var text = 'Delete “' + clip(label, 60) + '”?';

        if (type === 'client') {
            var deals = data.deals.filter(function (d) { return d.clientId === id; }).length;
            var props = data.proposals.filter(function (p) { return p.clientId === id; }).length;
            var invs = data.invoices.filter(function (i) { return i.clientId === id; }).length;
            var notes = data.notes.filter(function (n) { return n.clientId === id; }).length;
            var parts = [];
            if (deals) parts.push(deals + (deals === 1 ? ' deal' : ' deals'));
            if (props) parts.push(props + (props === 1 ? ' proposal' : ' proposals'));
            if (invs) parts.push(invs + (invs === 1 ? ' invoice' : ' invoices'));
            if (notes) parts.push(notes + (notes === 1 ? ' note' : ' notes'));
            if (parts.length) text += ' This also removes its ' + parts.join(', ') + '.';
        }
        text += ' You cannot undo this.';

        askConfirm({
            eyebrow: 'DELETE ' + info.noun.toUpperCase(),
            title: 'Delete this ' + info.noun + '?',
            text: text,
            okLabel: 'Delete ' + info.noun,
            danger: true,
            onOk: function () {
                deleteRecord(type, id);
            }
        });
    }

    async function deleteRecord(type, id) {
        var info = TYPE_INFO[type];
        if (!info || saving) return;

        var ids = [id];
        if (type === 'client') {
            ['deals', 'proposals', 'invoices', 'notes'].forEach(function (coll) {
                data[coll].forEach(function (rec) {
                    if (rec.clientId === id) ids.push(rec.id);
                });
            });
        }

        saving = true;
        setSyncChip('Saving…');
        try {
            await cloudDeleteIds(ids);
            if (type === 'client') {
                data.deals = data.deals.filter(function (d) { return d.clientId !== id; });
                data.proposals = data.proposals.filter(function (p) { return p.clientId !== id; });
                data.invoices = data.invoices.filter(function (i) { return i.clientId !== id; });
                data.notes = data.notes.filter(function (n) { return n.clientId !== id; });
                data.clients = data.clients.filter(function (c) { return c.id !== id; });
                if (drawerClientId === id) closeDrawer();
            } else {
                data[info.collection] = data[info.collection].filter(function (r) { return r.id !== id; });
            }
            if (editing && editing.id === id) {
                editing = null;
                if ($('record-modal').open) $('record-modal').close();
            }
            renderAll();
            finishSave(true);
            toast(capitalize(info.noun) + ' deleted.');
            if (type === 'invoice' || type === 'client') runRevenueSync(true);
        } catch (err) {
            console.error('Client Hub delete failed:', err);
            finishSave(false);
            toast(syncErrorMessage(err), true);
        }
    }

    /* ---------- deal stage and invoice actions ---------- */

    async function moveDeal(id, stage) {
        var deal = findRec('deal', id);
        if (!deal || saving) return;
        if (!validChoice(STAGES, stage, '') || deal.stage === stage) return;
        var updated = Object.assign({}, deal, { stage: stage, updatedAt: new Date().toISOString() });
        saving = true;
        setSyncChip('Saving…');
        try {
            await cloudPut('deal', updated);
            applyLocalRecord('deal', updated);
            renderAll();
            finishSave(true);
            toast('Deal moved to ' + labelFor(STAGES, stage, stage) + '.');
        } catch (err) {
            console.error('Client Hub move failed:', err);
            renderAll();
            finishSave(false);
            toast(syncErrorMessage(err), true);
        }
    }

    /* ---------- copy email template for an invoice ---------- */

    async function copyTextToClipboard(text) {
        if (navigator.clipboard && navigator.clipboard.writeText) {
            try {
                await navigator.clipboard.writeText(text);
                return true;
            } catch (e) { /* fall through */ }
        }
        try {
            var area = document.createElement('textarea');
            area.value = text;
            area.setAttribute('readonly', '');
            area.style.position = 'fixed';
            area.style.top = '-9999px';
            area.style.opacity = '0';
            document.body.appendChild(area);
            area.select();
            var copied = document.execCommand('copy');
            document.body.removeChild(area);
            return copied;
        } catch (e2) {
            return false;
        }
    }

    function invoiceEmailText(inv, client) {
        var clientName = (client && client.name) || 'there';
        var to = (client && client.email) || '';
        var status = inv.status === 'paid' ? 'Paid' : (isOverdue(inv) ? 'Overdue' : 'Unpaid');
        var lines = [
            'To: ' + to,
            'Subject: Invoice ' + (inv.number || '') + ' from Everglade Web Studio',
            '',
            'Hi ' + clientName + ',',
            '',
            'Here is your invoice from Everglade Web Studio.',
            '',
            'Invoice: ' + (inv.number || '—'),
            'Amount: ' + formatMoney(inv.amount)
        ];
        if (isDateStr(inv.issued)) lines.push('Issued: ' + formatDate(inv.issued));
        if (isDateStr(inv.dueDate)) lines.push('Due: ' + formatDate(inv.dueDate));
        lines.push('Status: ' + status);
        if (inv.notes) {
            lines.push('');
            lines.push('Notes: ' + inv.notes);
        }
        lines.push('');
        lines.push('Payment: You pay by check, in full, once we agree on the project. You own the design and code after the final payment, and I hand over all files when the site goes live.');
        lines.push('');
        lines.push('Questions? Just reply to this email.');
        lines.push('');
        lines.push('Julian Kepner');
        lines.push('Founder, Everglade Web Studio');
        lines.push('julian.kepner@icloud.com');
        lines.push('https://juk3p.github.io/evergladewebstudio.io');
        return lines.join('\n');
    }

    async function copyInvoiceEmail(id) {
        var inv = findRec('invoice', id);
        if (!inv) return;
        var client = clientById(inv.clientId);
        var copied = await copyTextToClipboard(invoiceEmailText(inv, client));
        if (copied) toast('Invoice template copied.');
        else toast('Could not copy the invoice template. Try again.', true);
    }

    var EMAIL_SIGNATURE = [
        'Julian Kepner',
        'Founder, Everglade Web Studio',
        'julian.kepner@icloud.com',
        'https://juk3p.github.io/evergladewebstudio.io'
    ];

    var EMAIL_PAYMENT = 'Payment: You pay by check, in full, once we agree on the project. I send an invoice by email with the exact amount. If you are not happy with the website, you can use a revision round or ask for a full refund. You own the design and code after the final payment, and I hand over all files when the site goes live.';

    function proposalEmailText(p, client) {
        var clientName = (client && client.name) || 'there';
        var to = (client && client.email) || '';
        var lines = [
            'To: ' + to,
            'Subject: Your website proposal from Everglade Web Studio: ' + (p.title || ''),
            '',
            'Hi ' + clientName + ',',
            '',
            'Thanks for your time. Here is the proposal for your new website.',
            '',
            'Proposal: ' + (p.title || '—'),
            'Amount: ' + formatMoney(p.amount)
        ];
        if (isDateStr(p.validUntil)) lines.push('Valid until: ' + formatDate(p.validUntil));
        lines.push('Status: ' + labelFor(PROPOSAL_STATUS, p.status, 'Draft'));
        lines.push('');
        lines.push('What is included:');
        lines.push(p.notes || 'Details to follow.');
        lines.push('');
        lines.push(EMAIL_PAYMENT);
        lines.push('');
        lines.push('Next step: Reply to this email and confirm the proposal. Then I will send the invoice and a short list of what I need from you to start.');
        lines.push('');
        lines.push('Questions? Just reply to this email.');
        lines.push('');
        lines = lines.concat(EMAIL_SIGNATURE);
        return lines.join('\n');
    }

    async function copyProposalEmail(id) {
        var p = findRec('proposal', id);
        if (!p) return;
        var client = clientById(p.clientId);
        var copied = await copyTextToClipboard(proposalEmailText(p, client));
        if (copied) toast('Proposal template copied.');
        else toast('Could not copy the proposal template. Try again.', true);
    }

    function dealEmailText(deal, client) {
        var clientName = (client && client.name) || 'there';
        var to = (client && client.email) || '';
        var lines = [
            'To: ' + to,
            'Subject: Your project with Everglade Web Studio: ' + (deal.title || ''),
            '',
            'Hi ' + clientName + ',',
            '',
            'Thanks for your time. Here is a short update about your project.',
            '',
            'Project: ' + (deal.title || '—')
        ];
        if (Number(deal.value) > 0) lines.push('Value: ' + formatMoney(deal.value));
        lines.push('Stage: ' + labelFor(STAGES, deal.stage, 'Lead'));
        if (deal.nextStep) lines.push('Next step: ' + deal.nextStep);
        if (isDateStr(deal.closeDate)) lines.push('Expected close: ' + formatDate(deal.closeDate));
        lines.push('');
        lines.push(EMAIL_PAYMENT);
        lines.push('');
        lines.push('Next step: Reply to this email with any questions. Then I will send the proposal and invoice.');
        lines.push('');
        lines.push('Questions? Just reply to this email.');
        lines.push('');
        lines = lines.concat(EMAIL_SIGNATURE);
        return lines.join('\n');
    }

    async function copyDealEmail(id) {
        var deal = findRec('deal', id);
        if (!deal) return;
        var client = clientById(deal.clientId);
        var copied = await copyTextToClipboard(dealEmailText(deal, client));
        if (copied) toast('Deal template copied.');
        else toast('Could not copy the deal template. Try again.', true);
    }

    async function markInvoicePaid(id) {
        var inv = findRec('invoice', id);
        if (!inv || inv.status === 'paid' || saving) return;
        var updated = Object.assign({}, inv, { status: 'paid', updatedAt: new Date().toISOString() });
        saving = true;
        setSyncChip('Saving…');
        try {
            await cloudPut('invoice', updated);
            applyLocalRecord('invoice', updated);
            renderAll();
            finishSave(true);
            toast(inv.number + ' marked as paid.');
            runRevenueSync(true);
        } catch (err) {
            console.error('Client Hub mark paid failed:', err);
            finishSave(false);
            toast(syncErrorMessage(err), true);
        }
    }

    /* ---------- backup ---------- */

    function exportBackup() {
        try {
            var blob = new Blob([JSON.stringify(data, null, 2)], { type: 'application/json' });
            var url = URL.createObjectURL(blob);
            var link = document.createElement('a');
            link.href = url;
            link.download = 'everglade-client-hub-backup-' + todayStr() + '.json';
            document.body.appendChild(link);
            link.click();
            link.remove();
            setTimeout(function () { URL.revokeObjectURL(url); }, 1000);
            toast('Backup file downloaded.');
        } catch (e) {
            toast('Could not create the backup file.', true);
        }
    }

    function importBackup(file) {
        var reader = new FileReader();
        reader.onload = function () {
            var parsed = null;
            try { parsed = JSON.parse(String(reader.result)); } catch (e) { parsed = null; }
            if (!parsed || typeof parsed !== 'object' || !Array.isArray(parsed.clients)) {
                toast('That file is not a Client Hub backup.', true);
                return;
            }
            askConfirm({
                eyebrow: 'IMPORT BACKUP',
                title: 'Replace saved records?',
                text: 'This replaces the clients, deals, proposals, invoices, and notes saved in your account with the backup file. You cannot undo this.',
                okLabel: 'Import backup',
                danger: false,
                onOk: function () {
                    var next = normalizeData(parsed);
                    saving = true;
                    setSyncChip('Saving…');
                    cloudReplaceAll(next).then(function () {
                        data = next;
                        closeDrawer();
                        renderAll();
                        finishSave(true);
                        toast('Backup imported.');
                        runRevenueSync(true);
                    }).catch(function (err) {
                        console.error('Client Hub import failed:', err);
                        finishSave(false);
                        toast(syncErrorMessage(err), true);
                    });
                }
            });
        };
        reader.onerror = function () {
            toast('Could not read that file.', true);
        };
        reader.readAsText(file);
    }

    /* ---------- wire up ---------- */

    function init() {
        var navButtons = document.querySelectorAll('.ch-nav-btn');
        for (var i = 0; i < navButtons.length; i++) {
            (function (btn) {
                btn.addEventListener('click', function () {
                    setView(btn.getAttribute('data-view'));
                });
            })(navButtons[i]);
        }

        $('record-form').addEventListener('submit', submitRecordForm);

        $('record-cancel').addEventListener('click', function () {
            $('record-modal').close();
        });

        $('record-modal').addEventListener('close', function () {
            editing = null;
        });

        $('confirm-cancel').addEventListener('click', function () {
            confirmCb = null;
            $('confirm-modal').close();
        });

        $('confirm-ok').addEventListener('click', function () {
            var cb = confirmCb;
            confirmCb = null;
            $('confirm-modal').close();
            if (cb) cb();
        });

        $('confirm-modal').addEventListener('close', function () {
            confirmCb = null;
        });

        $('export-btn').addEventListener('click', exportBackup);

        $('import-input').addEventListener('change', function () {
            var input = $('import-input');
            var file = input.files && input.files[0];
            input.value = '';
            if (file) importBackup(file);
        });

        $('client-search').addEventListener('input', function () {
            clientQuery = this.value || '';
            renderClients();
        });

        $('login-form').addEventListener('submit', submitSignIn);
        $('forgot-link').addEventListener('click', sendPasswordReset);
        $('sign-out').addEventListener('click', signOut);

        document.addEventListener('click', handleClick);
        document.addEventListener('change', handleChange);
        document.addEventListener('keydown', handleKeydown);

        var board = $('deal-board');
        board.addEventListener('dragstart', handleDragStart);
        board.addEventListener('dragend', handleDragEnd);
        board.addEventListener('dragover', handleDragOver);
        board.addEventListener('dragleave', handleDragLeave);
        board.addEventListener('drop', handleDrop);

        $('drawer-content').addEventListener('submit', function (event) {
            if (event.target.id === 'drawer-note-form') {
                event.preventDefault();
                addDrawerNote(event.target);
                return;
            }
            if (event.target.id === 'gmail-setup-form') {
                event.preventDefault();
                saveGmailClientId();
                return;
            }
            if (event.target.id === 'outlook-setup-form') {
                event.preventDefault();
                saveOutlookClientId();
                return;
            }
            if (event.target.id === 'icloud-setup-form') {
                event.preventDefault();
                saveIcloudSetup();
            }
        });

        var initial = String(location.hash || '').replace('#', '');
        setView(VIEWS.indexOf(initial) !== -1 ? initial : 'overview');
        handleOutlookRedirect().catch(function () { /* ignore */ }).then(startAuth);
    }

    /* ---------- sign in, sign out, and load records ---------- */

    async function submitSignIn(event) {
        event.preventDefault();
        var emailEl = $('ch-email');
        var passEl = $('ch-password');
        var email = emailEl ? emailEl.value.trim() : '';
        var pass = passEl ? passEl.value : '';
        if (!EMAIL_RE.test(email)) {
            setLoginStatus('Type your email address.', 'error');
            if (emailEl) emailEl.focus();
            return;
        }
        if (!pass) {
            setLoginStatus('Type your password.', 'error');
            if (passEl) passEl.focus();
            return;
        }
        setLoginBusy(true);
        setLoginStatus('Signing in…');
        try {
            var fb = await loadFirebase();
            await fb.authMod.signInWithEmailAndPassword(fb.auth, email, pass);
            if (passEl) passEl.value = '';
            setLoginStatus('');
            /* onAuthStateChanged picks up the sign-in and loads the records. */
        } catch (err) {
            console.warn('Client Hub sign-in failed:', err && err.code);
            setLoginStatus(friendlyAuthError(err), 'error');
        } finally {
            setLoginBusy(false);
        }
    }

    async function sendPasswordReset() {
        var emailEl = $('ch-email');
        var email = emailEl ? emailEl.value.trim() : '';
        if (!EMAIL_RE.test(email)) {
            setLoginStatus('Type your email above first, then click Forgot your password.', 'error');
            if (emailEl) emailEl.focus();
            return;
        }
        setLoginStatus('Sending reset email…');
        try {
            var fb = await loadFirebase();
            await fb.authMod.sendPasswordResetEmail(fb.auth, email);
            setLoginStatus('If that email has an account, a reset link is on its way. Check your inbox and spam folder.', 'ok');
        } catch (err) {
            var code = err && err.code ? err.code : '';
            if (code === 'auth/user-not-found' || code === 'auth/invalid-credential') {
                setLoginStatus('If that email has an account, a reset link is on its way. Check your inbox and spam folder.', 'ok');
            } else if (code === 'auth/invalid-email') {
                setLoginStatus('Type a valid email address.', 'error');
            } else if (code === 'auth/too-many-requests') {
                setLoginStatus('Too many tries. Wait a few minutes and try again.', 'error');
            } else if (code === 'auth/operation-not-allowed' || code === 'auth/configuration-not-found' || code === 'auth/unauthorized-domain') {
                setLoginStatus('Password reset is not turned on yet. Email ' + HELPER_EMAIL + ' for help.', 'error');
            } else {
                setLoginStatus('Could not send the reset email. Check your internet connection and try again.', 'error');
            }
        }
    }

    function leaveApp() {
        stopListener();
        if ($('confirm-modal').open) $('confirm-modal').close();
        confirmCb = null;
        closeDrawer();
        if ($('record-modal').open) $('record-modal').close();
        editing = null;
        currentUid = null;
        saving = false;
        data = emptyData();
        setSyncChip('');
        clearHandoff();
        gmailReqId++;
        clearGmailToken();
        gmailState = gmailEmpty('', 'idle');
    }

    async function signOut() {
        stopListener();
        leaveApp();
        try {
            var fb = await loadFirebase();
            await fb.authMod.signOut(fb.auth);
        } catch (e) { /* ignore */ }
        setLoginStatus('');
        showView(loginView);
    }

    async function enterApp(user) {
        stopListener();
        if ($('confirm-modal').open) $('confirm-modal').close();
        closeDrawer();
        currentUid = user.uid;
        data = emptyData();
        editing = null;
        saving = false;
        setLoginStatus('');
        showView(loadingView);

        try {
            var fb = await loadFirebase();
            var colRef = fb.dbMod.collection(fb.db, CLOUD_ROOT, user.uid, CLOUD_RECORDS);
            var snap = await fb.dbMod.getDocs(colRef);
            var cloud = recordsFromSnapshot(snap);
            var local = loadLocalData();

            if (countRecords(cloud) === 0 && countRecords(local) > 0) {
                /* First sign-in on this browser: move the records saved here into Firebase. */
                await cloudWriteStore(local);
                data = local;
                clearLocalData();
            } else {
                data = cloud;
            }

            attachListener(fb, colRef, user.uid);
            renderAll();
            writeHandoff();
            setSyncChip('');
            showView(appView);
            resumeOutlookReturn();
            runRevenueSync(true);
        } catch (err) {
            console.error('Client Hub load failed:', err);
            stopListener();
            currentUid = null;
            data = emptyData();
            var message = 'Could not load your records right now. Check your internet connection and try again.';
            if (err && err.code === 'permission-denied') {
                message = 'Signed in, but Firestore blocked your records. Add the clientHub rule in Firebase Console (Firestore → Rules), then sign in again.';
            }
            try {
                var fb2 = await loadFirebase();
                await fb2.authMod.signOut(fb2.auth);
            } catch (e) { /* ignore */ }
            setLoginStatus(message, 'error');
            showView(loginView);
        }
    }

    async function startAuth() {
        showView(loadingView);
        try {
            var fb = await loadFirebase();
            fb.authMod.onAuthStateChanged(fb.auth, function (user) {
                if (user) {
                    if (user.uid !== currentUid) enterApp(user);
                } else {
                    leaveApp();
                    showView(loginView);
                }
            });
        } catch (err) {
            console.error('Client Hub could not start:', err);
            setLoginStatus('Could not connect. Check your internet connection and try again.', 'error');
            showView(loginView);
        }
    }

    async function addDrawerNote(form) {
        if (!drawerClientId || saving) return;
        var textEl = form.elements.text;
        var typeEl = form.elements.type;
        var text = String(textEl && textEl.value || '').trim();
        if (!text) {
            toast('Write the note first.', true);
            if (textEl) textEl.focus();
            return;
        }
        var note = {
            id: makeId(),
            createdAt: new Date().toISOString(),
            clientId: drawerClientId,
            type: validChoice(NOTE_TYPES, typeEl ? typeEl.value : 'note', 'note'),
            text: text.slice(0, 4000)
        };
        saving = true;
        setSyncChip('Saving…');
        try {
            await cloudPut('note', note);
            applyLocalRecord('note', note);
            renderAll();
            finishSave(true);
            toast('Note added.');
            var typeSelect = $('drawer-note-type');
            if (typeSelect) typeSelect.value = note.type;
            var field = $('drawer-note-text');
            if (field) field.focus();
        } catch (err) {
            console.error('Client Hub note save failed:', err);
            finishSave(false);
            toast(syncErrorMessage(err), true);
        }
    }

    function handleClick(event) {
        if (event.target.closest('[data-close-drawer]')) {
            closeDrawer();
            return;
        }

        if (event.target.closest('select, input, textarea')) return;

        var actionEl = event.target.closest('[data-action]');
        if (!actionEl) return;

        var action = actionEl.getAttribute('data-action');
        var type = actionEl.getAttribute('data-type');
        var id = actionEl.getAttribute('data-id');

        if (action === 'add') {
            openRecordForm(type, null, id ? { clientId: id } : null);
        } else if (action === 'edit') {
            event.preventDefault();
            openRecordForm(type, id);
        } else if (action === 'delete') {
            event.preventDefault();
            event.stopPropagation();
            askDelete(type, id);
        } else if (action === 'open-client') {
            openDrawer(id);
        } else if (action === 'invoice-paid') {
            markInvoicePaid(id);
        } else if (action === 'copy-invoice-email') {
            copyInvoiceEmail(id);
        } else if (action === 'copy-proposal-email') {
            copyProposalEmail(id);
        } else if (action === 'copy-deal-email') {
            copyDealEmail(id);
        } else if (action === 'import-ig') {
            startIgImport();
        } else if (action === 'gmail-connect') {
            startGmailConnect();
        } else if (action === 'gmail-refresh') {
            var mailClient = clientById(drawerClientId);
            if (!mailClient || !mailClient.email) return;
            if (getGmailToken()) gmailFetch(mailClient.email);
            else startGmailConnect();
        } else if (action === 'outlook-connect') {
            startOutlookConnect();
        } else if (action === 'outlook-refresh') {
            var outlookClient = clientById(drawerClientId);
            if (!outlookClient || !outlookClient.email) return;
            if (getOutlookToken()) outlookFetch(outlookClient.email);
            else startOutlookConnect();
        } else if (action === 'icloud-refresh') {
            var icloudClient = clientById(drawerClientId);
            if (!icloudClient || !icloudClient.email) return;
            if (hasIcloudLogin()) icloudFetch(icloudClient.email);
            else {
                icloudState = gmailEmpty(icloudClient.email, 'idle');
                renderMailBox();
            }
        }
    }

    function handleChange(event) {
        var move = event.target.closest('[data-deal-move]');
        if (move) {
            moveDeal(move.getAttribute('data-deal-move'), move.value);
        }
    }

    function handleKeydown(event) {
        if (event.key === 'Escape') {
            if ($('record-modal').open || $('confirm-modal').open) return;
            if (drawerClientId) closeDrawer();
            return;
        }

        if (event.key !== 'Enter' && event.key !== ' ') return;

        var el = event.target;
        if (!el || !el.closest) return;

        if (el.classList && el.classList.contains('ch-row') && el.classList.contains('is-click')) {
            event.preventDefault();
            openDrawer(el.getAttribute('data-id'));
            return;
        }

        if (el.classList && el.classList.contains('ch-deal')) {
            event.preventDefault();
            openRecordForm('deal', el.getAttribute('data-id'));
        }
    }

    /* ---------- drag and drop for the board ---------- */

    function handleDragStart(event) {
        var card = event.target.closest ? event.target.closest('.ch-deal') : null;
        if (!card) return;
        dragDealId = card.getAttribute('data-id');
        card.classList.add('is-dragging');
        try {
            event.dataTransfer.setData('text/plain', dragDealId);
            event.dataTransfer.effectAllowed = 'move';
        } catch (e) { /* ignore */ }
    }

    function handleDragEnd(event) {
        var card = event.target.closest ? event.target.closest('.ch-deal') : null;
        if (card) card.classList.remove('is-dragging');
        stopDragScroll();
        clearDragHighlight();
        dragDealId = null;
    }

    function handleDragOver(event) {
        var board = $('deal-board');
        if (board) {
            var rect = board.getBoundingClientRect();
            if (event.clientX < rect.left + 48) setDragScroll(-1);
            else if (event.clientX > rect.right - 48) setDragScroll(1);
            else setDragScroll(0);
        }

        var col = event.target.closest ? event.target.closest('.ch-col') : null;
        if (!col) return;
        event.preventDefault();
        try { event.dataTransfer.dropEffect = 'move'; } catch (e) { /* ignore */ }
        col.classList.add('is-over');
    }

    function handleDragLeave(event) {
        var col = event.target.closest ? event.target.closest('.ch-col') : null;
        if (col && !col.contains(event.relatedTarget)) col.classList.remove('is-over');
    }

    function handleDrop(event) {
        var col = event.target.closest ? event.target.closest('.ch-col') : null;
        if (!col) return;
        event.preventDefault();
        stopDragScroll();
        clearDragHighlight();
        var id = dragDealId;
        if (!id) {
            try { id = event.dataTransfer.getData('text/plain'); } catch (e) { id = ''; }
        }
        dragDealId = null;
        var stage = col.getAttribute('data-stage-col');
        if (id && stage) moveDeal(id, stage);
    }

    function clearDragHighlight() {
        var cols = document.querySelectorAll('.ch-col.is-over');
        for (var i = 0; i < cols.length; i++) cols[i].classList.remove('is-over');
    }

    /* Scroll the board when a dragged card is held near the left or right edge. */

    function setDragScroll(dir) {
        dragScrollDir = dir;
        if (dir && !dragScrollRaf) {
            dragScrollRaf = requestAnimationFrame(stepDragScroll);
        }
    }

    function stepDragScroll() {
        dragScrollRaf = 0;
        if (!dragDealId || !dragScrollDir) return;
        var board = $('deal-board');
        if (!board) return;
        var before = board.scrollLeft;
        board.scrollLeft = before + dragScrollDir * 16;
        if (board.scrollLeft !== before) {
            dragScrollRaf = requestAnimationFrame(stepDragScroll);
        }
    }

    function stopDragScroll() {
        dragScrollDir = 0;
        if (dragScrollRaf) {
            cancelAnimationFrame(dragScrollRaf);
            dragScrollRaf = 0;
        }
    }

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', init);
    } else {
        init();
    }
})();
