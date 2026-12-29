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
    var CALL_OUTCOMES = [
        { id: 'great', label: 'Went great' },
        { id: 'good', label: 'Went well' },
        { id: 'okay', label: 'Okay' },
        { id: 'poor', label: 'Not good' },
        { id: 'followup', label: 'Follow-up needed' },
        { id: 'voicemail', label: 'Left voicemail' },
        { id: 'noanswer', label: 'No answer' }
    ];
    var PACKAGE_OPTIONS = [
        { id: '', label: 'Custom (no package)' },
        { id: 'Starter', label: 'Starter ($599)' },
        { id: 'Professional', label: 'Professional ($999)' },
        { id: 'Premium', label: 'Premium ($1,799)' }
    ];
    var PACKAGE_PRICES = { Starter: 599, Professional: 999, Premium: 1799 };
    var LEAD_STATUS = [
        { id: 'new', label: 'New' },
        { id: 'contacted', label: 'Contacted' },
        { id: 'converted', label: 'Converted' },
        { id: 'archived', label: 'Archived' }
    ];
    var RECURRING_OPTIONS = [
        { id: '', label: 'One-time invoice' },
        { id: 'monthly', label: 'Monthly care plan' },
        { id: 'quarterly', label: 'Quarterly care plan' },
        { id: 'yearly', label: 'Yearly care plan' }
    ];
    var PORTAL_STATUS = [
        { id: 'Not started', label: 'Not started' },
        { id: 'In progress', label: 'In progress' },
        { id: 'Review', label: 'In review' },
        { id: 'Completed', label: 'Completed' }
    ];
    var TEMPLATE_CATEGORIES = [
        { id: 'Client follow-up', label: 'Client follow-up' },
        { id: 'Proposal', label: 'Proposal' },
        { id: 'Invoice', label: 'Invoice' },
        { id: 'Onboarding', label: 'Onboarding' },
        { id: 'Handover', label: 'Handover' },
        { id: 'Marketing', label: 'Marketing' },
        { id: 'Custom', label: 'Custom' }
    ];
    var TYPE_INFO = {
        client: { collection: 'clients', noun: 'client' },
        deal: { collection: 'deals', noun: 'deal' },
        proposal: { collection: 'proposals', noun: 'proposal' },
        invoice: { collection: 'invoices', noun: 'invoice' },
        note: { collection: 'notes', noun: 'note' },
        call: { collection: 'calls', noun: 'call' },
        task: { collection: 'tasks', noun: 'task' },
        lead: { collection: 'leads', noun: 'lead' },
        template: { collection: 'templates', noun: 'template' },
        time: { collection: 'time', noun: 'time entry' }
    };
    var COLLECTIONS = ['clients', 'deals', 'proposals', 'invoices', 'notes', 'calls', 'tasks', 'leads', 'templates', 'time'];
    var VIEWS = ['overview', 'pipeline', 'clients', 'proposals', 'invoices', 'tasks', 'leads', 'calls', 'time', 'templates', 'reports', 'notes'];
    var KIND_BY_COLLECTION = {
        clients: 'client',
        deals: 'deal',
        proposals: 'proposal',
        invoices: 'invoice',
        notes: 'note',
        calls: 'call',
        tasks: 'task',
        leads: 'lead',
        templates: 'template',
        time: 'time'
    };

    /* One place for the business details and payment text used in every message. */
    var COPY = {
        email: 'julian.kepner@icloud.com',
        phone: '(850) 741-8608',
        site: 'https://juk3p.github.io/evergladewebstudio.io',
        portal: 'https://juk3p.github.io/evergladewebstudio.io/portal.html',
        onboarding: 'https://juk3p.github.io/onboarding-questionairre/',
        payment: 'Payment: You can pay by check only. The price is split 50/50: the first 50% when you accept the invoice, and the second 50% when the website is ready to launch. I send an invoice by email with the exact amount. If you are not happy with the website, you can use a revision round or ask for a full refund. You own the design and code after the final payment, and I hand over all files when the site goes live.',
        offer: 'Current offer: The Instagram code EVERGLADE100 gives $100 off your total, on packages and add-ons. Enter it in the inquiry form on my site.',
        signature: [
            'Julian Kepner',
            'Founder, Everglade Web Studio',
            'julian.kepner@icloud.com',
            '(850) 741-8608',
            'https://juk3p.github.io/evergladewebstudio.io'
        ]
    };

    var CHECKLIST_DEFAULT = [
        'Questionnaire received',
        'Content, logo, and photos collected',
        'Domain and hosting access ready',
        'Design approved',
        'Website built and reviewed',
        'Links, forms, and mobile checks passed',
        'Final payment received',
        'Site launched and files handed over'
    ];

    var DEFAULT_TEMPLATES = [
        {
            key: 'followup',
            name: 'Follow-up after no reply',
            category: 'Client follow-up',
            subject: 'Checking in on your website project',
            body: 'Hi {{name}},\n\nI wanted to check in on {{project}} for {{business}}. I know things get busy, so no pressure at all.\n\nDo you have any questions I can answer? If you would like to move forward, just reply to this email and I will send the next step.\n\nBest,\nJulian'
        },
        {
            key: 'proposal-reminder',
            name: 'Proposal reminder',
            category: 'Proposal',
            subject: 'Quick check on your proposal',
            body: 'Hi {{name}},\n\nJust checking in on the proposal for {{project}} ({{amount}}). It is valid until {{due}}.\n\nIf you have any questions about the scope, price, or timeline, reply to this email or call me at (850) 741-8608.\n\nBest,\nJulian'
        },
        {
            key: 'overdue-reminder',
            name: 'Overdue invoice reminder',
            category: 'Invoice',
            subject: 'Friendly reminder: invoice {{invoice}}',
            body: 'Hi {{name}},\n\nThis is a friendly reminder that invoice {{invoice}} for {{project}} has a balance of {{amount}} and was due on {{due}}.\n\nYou can pay by check only. If you already sent the payment, thank you and please ignore this email.\n\nBest,\nJulian'
        },
        {
            key: 'receipt',
            name: 'Payment receipt',
            category: 'Invoice',
            subject: 'Receipt for invoice {{invoice}}',
            body: 'Hi {{name}},\n\nThank you for your payment of {{amount}} for invoice {{invoice}} ({{project}}). This email is your receipt.\n\nBest,\nJulian'
        },
        {
            key: 'handover',
            name: 'Launch and handover',
            category: 'Handover',
            subject: 'Your website is live — files and next steps',
            body: 'Hi {{name}},\n\nGreat news: {{project}} for {{business}} is live.\n\nI have handed over all files and sent the login details. You own the design and code. Your domain and hosting stay in your name.\n\nIf you would like monthly updates, backups, and small edits, reply and I will send the care plan details.\n\nBest,\nJulian'
        },
        {
            key: 'cold-outreach',
            name: 'Local business outreach',
            category: 'Marketing',
            subject: 'A quick idea for {{business}}',
            body: 'Hi {{name}},\n\nI am Julian, a web designer who builds custom websites for small businesses. I looked at {{business}} and have one simple idea that could help you get more inquiries.\n\nWould a free 5-minute video with 3 quick fixes be useful? No charge and no pressure.\n\nBest,\nJulian\n(850) 741-8608'
        },
        {
            key: 'onboarding',
            name: 'Welcome and onboarding',
            category: 'Onboarding',
            subject: 'Welcome! Here is how we start',
            body: 'Hi {{name}},\n\nWelcome aboard. I am glad to build {{project}} for {{business}}.\n\nNext step: fill out this short onboarding form so I have your business details, goals, and content: https://juk3p.github.io/onboarding-questionairre/\n\nOnce I receive it, I will confirm the plan and timeline.\n\nBest,\nJulian'
        }
    ];

    var timer = null;
    var paymentInvoiceId = null;
    var quoteProposalId = null;
    var leadsCheckedOnce = false;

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
    var outlookState = mailEmpty('', 'idle');
    var outlookReqId = 0;
    var icloudState = mailEmpty('', 'idle');
    var icloudReqId = 0;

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

    function round2(n) {
        n = Number(n);
        if (!isFinite(n)) return 0;
        return Math.round(n * 100) / 100;
    }

    function textVal(value, max) {
        var s = value == null ? '' : String(value);
        return max ? s.slice(0, max) : s;
    }

    function toBool(value) {
        return value === true || value === 1 || value === '1' || value === 'true' || value === 'on' || value === 'yes';
    }

    function dateStrFromDate(d) {
        return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate());
    }

    function addDaysStr(dateStr, days) {
        var d = isDateStr(dateStr) ? new Date(dateStr + 'T00:00:00') : new Date();
        d.setDate(d.getDate() + Number(days || 0));
        return dateStrFromDate(d);
    }

    function addMonthsStr(dateStr, months) {
        var d = isDateStr(dateStr) ? new Date(dateStr + 'T00:00:00') : new Date();
        d.setMonth(d.getMonth() + Number(months || 0));
        return dateStrFromDate(d);
    }

    function recurringMonths(interval) {
        if (interval === 'monthly') return 1;
        if (interval === 'quarterly') return 3;
        if (interval === 'yearly') return 12;
        return 0;
    }

    function normalizePayments(raw) {
        if (!Array.isArray(raw)) return [];
        var out = [];
        raw.forEach(function (p) {
            if (!p || typeof p !== 'object') return;
            var amount = round2(Number(p.amount));
            if (!(amount > 0)) return;
            out.push({
                id: textVal(p.id || makeId(), 60),
                date: isDateStr(p.date) ? p.date : todayStr(),
                amount: amount,
                method: textVal(p.method || 'Other', 40) || 'Other',
                note: textVal(p.note, 120)
            });
        });
        return out;
    }

    function normalizeChecklist(raw) {
        if (!Array.isArray(raw)) return [];
        var out = [];
        raw.forEach(function (item) {
            if (!item || typeof item !== 'object') return;
            var label = textVal(item.label, 140).trim();
            if (!label) return;
            out.push({
                id: textVal(item.id || makeId(), 60),
                label: label,
                done: toBool(item.done)
            });
        });
        return out;
    }

    function normalizePortal(raw) {
        if (!raw || typeof raw !== 'object') {
            return { status: 'Not started', deadline: '', projectName: '', package: '' };
        }
        return {
            status: validChoice(PORTAL_STATUS, raw.status, 'Not started'),
            deadline: isDateStr(raw.deadline) ? raw.deadline : '',
            projectName: textVal(raw.projectName, 90),
            package: PACKAGE_PRICES[raw.package] ? raw.package : '',
            updatedAt: textVal(raw.updatedAt, 40)
        };
    }

    function defaultChecklist() {
        return CHECKLIST_DEFAULT.map(function (label) {
            return { id: makeId(), label: label, done: false };
        });
    }

    function invoicePaidAmount(inv) {
        if (!inv) return 0;
        var amount = round2(Number(inv.amount) || 0);
        var payments = normalizePayments(inv.payments);
        if (inv.status === 'paid' && (inv.amountPaid == null || inv.amountPaid === '') && !payments.length) {
            return amount;
        }
        var paid = inv.amountPaid;
        if (paid == null || paid === '' || !isFinite(Number(paid))) {
            paid = sum(payments.map(function (p) { return p.amount; }));
        } else {
            paid = Number(paid);
        }
        paid = round2(paid);
        if (paid > amount) paid = amount;
        if (paid < 0) paid = 0;
        return paid;
    }

    function invoiceBalance(inv) {
        return round2(Math.max(0, (Number(inv && inv.amount) || 0) - invoicePaidAmount(inv)));
    }

    function recurringLabel(inv) {
        if (!inv || !inv.recurring) return '';
        for (var i = 0; i < RECURRING_OPTIONS.length; i++) {
            if (RECURRING_OPTIONS[i].id === inv.recurring) return RECURRING_OPTIONS[i].label;
        }
        return '';
    }

    function taskIsOpen(task) {
        return !toBool(task && task.done);
    }

    function taskDueSoon(task) {
        if (!taskIsOpen(task)) return false;
        if (!isDateStr(task.dueDate)) return false;
        return task.dueDate <= todayStr();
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
        var out = {};
        COLLECTIONS.forEach(function (coll) {
            out[coll] = recArray(raw[coll]);
        });
        return out;
    }

    function emptyData() {
        var out = {};
        COLLECTIONS.forEach(function (coll) { out[coll] = []; });
        return out;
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
        var total = 0;
        COLLECTIONS.forEach(function (coll) {
            total += (store[coll] || []).length;
        });
        return total;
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
            if (value == null) {
                fields[key] = "";
            } else if (typeof value === "string" || typeof value === "number" || typeof value === "boolean") {
                fields[key] = value;
            } else if (Array.isArray(value)) {
                fields[key] = value;
            } else if (typeof value === "object" && typeof value.toDate === "function") {
                fields[key] = value.toDate().toISOString();
            } else {
                fields[key] = value;
            }
        });
        var result = buildRecord(kind, fields, base, knownClients);
        if (result.error) return null;
        if (result.record.updatedAt && raw.updatedAt) {
            result.record.updatedAt = typeof raw.updatedAt === "string" ? raw.updatedAt : new Date().toISOString();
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
        COLLECTIONS.forEach(function (coll) {
            (store[coll] || []).forEach(function (rec) {
                ops.push({ kind: KIND_BY_COLLECTION[coll], rec: rec });
            });
        });
        await cloudWriteOps(ops);
    }

    async function cloudReplaceAll(store) {
        var existingIds = [];
        COLLECTIONS.forEach(function (coll) {
            (data[coll] || []).forEach(function (rec) { existingIds.push(rec.id); });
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

    /* ---------- Revenue Tracker sync: paid invoices fill goals up to their targets ---------- */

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
            var amount = invoicePaidAmount(inv);
            if (amount > 0) map[inv.id] = amount;
        });
        return map;
    }

    async function syncRevenueTracker() {
        var res = { changed: false, added: 0, removed: 0, skipped: 0, goalName: '', goalCount: 0, noGoal: false };
        if (!currentUid) return res;
        var fb = await loadFirebase();
        var dbMod = fb.dbMod;
        if (typeof dbMod.runTransaction !== 'function') return res;
        var ref = dbMod.doc(fb.db, REVENUE_ROOT, currentUid);
        await dbMod.runTransaction(fb.db, async function (tx) {
            res.changed = false;
            res.added = 0;
            res.removed = 0;
            res.skipped = 0;
            res.goalName = '';
            res.goalCount = 0;
            res.noGoal = false;
            var snap = await tx.get(ref);
            var docData = (snap && typeof snap.exists === 'function' && snap.exists() && typeof snap.data === 'function') ? (snap.data() || {}) : {};
            var credited = revenueCreditAmounts(docData.clientHubCredits);
            var hasAppliedMap = docData.clientHubApplied && typeof docData.clientHubApplied === 'object';
            var appliedBefore = revenueCreditAmounts(docData.clientHubApplied);
            var wanted = paidInvoiceAmounts();
            var nextCredits = {};
            var nextApplied = {};
            var ids = {};
            Object.keys(wanted).forEach(function (id) { ids[id] = true; });
            Object.keys(credited).forEach(function (id) { ids[id] = true; });
            Object.keys(appliedBefore).forEach(function (id) { ids[id] = true; });
            var additions = [];
            var removals = [];
            var add = 0;
            var remove = 0;
            Object.keys(ids).forEach(function (id) {
                var want = wanted[id] || 0;
                var had = credited[id] || 0;
                /* Older docs have no applied map. Treat their credits as applied. */
                var applied = hasAppliedMap ? (appliedBefore[id] || 0) : had;
                var diff = round2(want - had);
                if (diff > 0) {
                    additions.push({ id: id, amount: diff });
                    add = round2(add + diff);
                } else if (diff < 0) {
                    removals.push({ id: id, amount: round2(-diff), applied: applied });
                    remove = round2(remove + -diff);
                }
                if (applied > 0) nextApplied['i_' + id] = applied;
                if (want > 0) nextCredits['i_' + id] = want;
            });
            if (!add && !remove) return;

            var goals = Array.isArray(docData.goals) ? docData.goals.filter(function (g) {
                return g && typeof g === 'object';
            }).map(function (g) { return Object.assign({}, g); }) : [];
            if (!goals.length) {
                res.noGoal = true;
                return;
            }

            function goalAmount(value) {
                var n = Number(value);
                return isFinite(n) && n > 0 ? round2(n) : 0;
            }

            var priorTotal = round2(goals.reduce(function (sum, g) {
                return sum + goalAmount(g.saved);
            }, 0));
            var touched = [];
            var appliedAdd = 0;
            var appliedRemove = 0;

            /* A reduced or deleted payment comes out of the newest goals first. */
            removals.forEach(function (item) {
                var take = round2(Math.min(item.amount, item.applied));
                if (take <= 0) return;
                var leftToTake = take;
                for (var i = goals.length - 1; i >= 0 && leftToTake > 0; i--) {
                    var g = goals[i];
                    var cur = goalAmount(g.saved);
                    if (cur <= 0) continue;
                    var part = round2(Math.min(cur, leftToTake));
                    g.saved = round2(cur - part);
                    leftToTake = round2(leftToTake - part);
                    var removeName = String(g.name || 'Goal');
                    if (touched.indexOf(removeName) === -1) touched.push(removeName);
                }
                var taken = round2(take - leftToTake);
                if (taken <= 0) return;
                appliedRemove = round2(appliedRemove + taken);
                var appliedLeft = round2(item.applied - taken);
                if (appliedLeft > 0) nextApplied['i_' + item.id] = appliedLeft;
                else delete nextApplied['i_' + item.id];
            });

            /* New payments fill the oldest goals with room and stop at each target. */
            var addLeft = add;
            additions.forEach(function (item) {
                if (addLeft <= 0) return;
                var use = round2(Math.min(item.amount, addLeft));
                var useLeft = use;
                for (var i = 0; i < goals.length && useLeft > 0; i++) {
                    var g = goals[i];
                    var target = goalAmount(g.amount);
                    if (target <= 0) continue;
                    var cur = goalAmount(g.saved);
                    var room = round2(target - cur);
                    if (room <= 0) continue;
                    var part = round2(Math.min(room, useLeft));
                    if (part <= 0) continue;
                    g.saved = round2(cur + part);
                    useLeft = round2(useLeft - part);
                    var addName = String(g.name || 'Goal');
                    if (touched.indexOf(addName) === -1) touched.push(addName);
                }
                var used = round2(use - useLeft);
                if (used <= 0) return;
                appliedAdd = round2(appliedAdd + used);
                addLeft = round2(addLeft - used);
                var appliedSoFar = Number(nextApplied['i_' + item.id]) || 0;
                nextApplied['i_' + item.id] = round2(appliedSoFar + used);
            });

            var skipped = round2(Math.max(0, add - appliedAdd));
            var delta = round2(appliedAdd - appliedRemove);

            /* Keep the money history that Revenue Tracker uses for its chart. */
            var stamp = new Date().toISOString();
            var hadLog = Array.isArray(docData.savingsLog);
            var savingsLog = hadLog ? docData.savingsLog.filter(function (entry) {
                return entry && typeof entry === 'object';
            }).map(function (entry) {
                return { at: String(entry.at || ''), delta: Number(entry.delta) || 0 };
            }) : [];
            if (!hadLog && priorTotal > 0) savingsLog.push({ at: stamp, delta: priorTotal });
            if (delta !== 0) savingsLog.push({ at: stamp, delta: delta });

            tx.set(ref, {
                goals: goals,
                clientHubCredits: nextCredits,
                clientHubApplied: nextApplied,
                savingsLog: savingsLog,
                updatedAt: dbMod.serverTimestamp()
            });
            res.goalName = touched.length ? touched[0] : String((goals[0] && goals[0].name) || 'Goal');
            res.goalCount = touched.length;
            res.added = appliedAdd;
            res.removed = appliedRemove;
            res.skipped = skipped;
            res.changed = delta !== 0;
        });
        return res;
    }

    async function runRevenueSync(showToast) {
        try {
            var res = await syncRevenueTracker();
            if (!res || !showToast) return res;
            if (res.noGoal) {
                toast('No goal in Revenue Tracker yet. Add a goal there to track paid invoices.');
                return res;
            }
            var goalPhrase = res.goalCount > 1 ? 'goals' : 'goal “' + res.goalName + '”';
            if (res.added > 0 && res.removed > 0) {
                var bothMsg = 'Revenue Tracker ' + goalPhrase + ' updated. Added ' + formatMoney(res.added) + ' and removed ' + formatMoney(res.removed) + '.';
                if (res.skipped > 0) bothMsg += ' ' + formatMoney(res.skipped) + ' not added because goals are full.';
                toast(bothMsg);
            } else if (res.added > 0) {
                var addMsg = 'Added ' + formatMoney(res.added) + ' to Revenue Tracker ' + goalPhrase + '.';
                if (res.skipped > 0) addMsg += ' ' + formatMoney(res.skipped) + ' not added because goals are full.';
                toast(addMsg);
            } else if (res.removed > 0) {
                toast('Removed ' + formatMoney(res.removed) + ' from Revenue Tracker ' + goalPhrase + '.');
            } else if (res.skipped > 0) {
                toast(formatMoney(res.skipped) + ' from paid invoices not added to savings because goals are full.');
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
        return inv.status !== 'paid' && invoiceBalance(inv) > 0 && isDateStr(inv.dueDate) && inv.dueDate < todayStr();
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
        $('nav-count-tasks').textContent = data.tasks.filter(taskIsOpen).length;
        $('nav-count-leads').textContent = data.leads.filter(function (l) { return l.status === 'new'; }).length;
        $('nav-count-time').textContent = data.time.length;
        $('nav-count-templates').textContent = effectiveTemplates().length;
        $('nav-count-notes').textContent = data.notes.length;
        $('nav-count-calls').textContent = data.calls.length;
        var dueTasks = data.tasks.filter(taskDueSoon).length;
        var chipTasks = $('chip-tasks');
        if (chipTasks) chipTasks.textContent = dueTasks + (dueTasks === 1 ? ' task due' : ' tasks due');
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
        var unpaid = data.invoices.filter(function (i) { return i.status !== 'paid' && invoiceBalance(i) > 0; });
        var unpaidValue = sum(unpaid.map(invoiceBalance));
        var paid = data.invoices.filter(function (i) { return invoicePaidAmount(i) > 0; });
        var paidValue = sum(paid.map(invoicePaidAmount));
        var dueTasks = data.tasks.filter(taskDueSoon);

        var stats = [
            { label: 'Clients', value: String(clients.length), sub: activeClients + ' active', accent: false },
            { label: 'Open deals', value: formatMoney(openValue), sub: openDeals.length + (openDeals.length === 1 ? ' deal' : ' deals') + ' in progress', accent: true },
            { label: 'In negotiation', value: formatMoney(negoValue), sub: negotiations.length + (negotiations.length === 1 ? ' deal' : ' deals'), accent: false },
            { label: 'Unpaid invoices', value: formatMoney(unpaidValue), sub: unpaid.length + ' open', accent: false },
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
                '<span class="ch-mini-val">' + esc(formatMoney(invoiceBalance(inv))) + '</span>' +
                '</div>';
        });
        $('ov-invoices').innerHTML = miniListHtml(invoiceItems, 'No unpaid invoices.');

        $('ov-tasks-count').textContent = dueTasks.length ? (dueTasks.length + ' due') : '';
        var taskItems = dueTasks.slice().sort(function (a, b) {
            return String(a.dueDate || '9999').localeCompare(String(b.dueDate || '9999'));
        }).slice(0, 5).map(function (t) {
            var cname = clientLabel(t.clientId);
            var bits = [];
            if (cname) bits.push(cname);
            bits.push(isDateStr(t.dueDate) ? (t.dueDate < todayStr() ? 'Overdue · ' + formatDate(t.dueDate) : 'Due today') : 'No date');
            return '<div class="ch-mini ch-mini-task">' +
                '<label class="ch-task-check"><input type="checkbox" data-task-toggle="' + esc(t.id) + '" aria-label="Mark task done"></label>' +
                '<div class="ch-mini-body is-click" data-action="edit" data-type="task" data-id="' + esc(t.id) + '"><strong>' + esc(t.title) + '</strong>' +
                '<small>' + esc(bits.join(' · ')) + '</small></div>' +
                '</div>';
        });
        $('ov-tasks').innerHTML = miniListHtml(taskItems, 'No tasks due today. You are all caught up.');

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
            (isOpenDeal(deal) ? '<button type="button" class="ch-mini-btn ch-mini-btn-go" data-action="deal-win" data-id="' + esc(deal.id) + '">Win &amp; start</button>' : '') +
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
                '<button type="button" class="ch-icon-btn" data-action="quote-preview" data-id="' + esc(p.id) + '">View quote</button>' +
                '<button type="button" class="ch-icon-btn" data-action="copy-proposal-email" data-id="' + esc(p.id) + '">Copy proposal</button>' +
                (p.status !== 'accepted' && p.status !== 'declined' ? '<button type="button" class="ch-icon-btn ch-icon-accept" data-action="proposal-accept" data-id="' + esc(p.id) + '">Accept &amp; invoice</button>' : '') +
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
        var unpaid = data.invoices.filter(function (i) { return i.status !== 'paid' && invoiceBalance(i) > 0; });
        var paidTotal = sum(data.invoices.map(invoicePaidAmount));
        var drafts = data.invoices.filter(function (i) { return i.status === 'draft'; });

        $('invoice-totals').textContent = data.invoices.length
            ? 'Unpaid: ' + formatMoney(sum(unpaid.map(invoiceBalance))) +
              ' · Paid: ' + formatMoney(paidTotal) +
              ' · Drafts: ' + drafts.length
            : '';

        $('invoice-list').innerHTML = items.map(function (inv) {
            var name = clientLabel(inv.clientId);
            var paid = invoicePaidAmount(inv);
            var balance = invoiceBalance(inv);
            var bits = [];
            if (name) bits.push(name);
            if (isDateStr(inv.issued)) bits.push('Issued ' + formatDate(inv.issued));
            if (isDateStr(inv.dueDate)) bits.push('Due ' + formatDate(inv.dueDate));
            if (inv.recurring) bits.push(recurringLabel(inv));
            if (inv.notes) bits.push(clip(inv.notes, 110));

            var statusLabel = inv.status === 'paid' ? 'Paid' : (isOverdue(inv) ? 'Overdue' : (paid > 0 && balance > 0 ? 'Part paid' : labelFor(INVOICE_STATUS, inv.status, 'Draft')));
            var amountClass = inv.status === 'paid' ? ' is-paid' : (inv.status === 'draft' ? ' is-muted' : '');
            var amountHtml = '<span class="ch-amount' + amountClass + '">' + esc(formatMoney(inv.amount)) +
                (paid > 0 && balance > 0 ? '<small>' + esc(formatMoney(balance)) + ' left</small>' : '') + '</span>';

            var actions = '<button type="button" class="ch-icon-btn" data-action="copy-invoice-email" data-id="' + esc(inv.id) + '">Copy email</button>';
            if (balance > 0) {
                actions += '<button type="button" class="ch-icon-btn" data-action="invoice-payment" data-id="' + esc(inv.id) + '">Record payment</button>';
                actions += '<button type="button" class="ch-icon-btn" data-action="invoice-reminder" data-id="' + esc(inv.id) + '">Copy reminder</button>';
                actions += '<button type="button" class="ch-icon-btn" data-action="invoice-paid" data-id="' + esc(inv.id) + '">Mark paid</button>';
            } else {
                actions += '<button type="button" class="ch-icon-btn" data-action="invoice-receipt" data-id="' + esc(inv.id) + '">Copy receipt</button>';
            }
            if (inv.paymentLink && /^https?:\/\//i.test(inv.paymentLink)) {
                actions += '<a class="ch-icon-btn" href="' + esc(inv.paymentLink) + '" target="_blank" rel="noopener noreferrer">Payment link ↗</a>';
            }
            if (inv.recurring) {
                actions += '<button type="button" class="ch-icon-btn" data-action="invoice-next" data-id="' + esc(inv.id) + '">Create next ' + esc(inv.recurring) + '</button>';
            }
            actions += '<button type="button" class="ch-icon-btn" data-action="edit" data-type="invoice" data-id="' + esc(inv.id) + '">Edit</button>';
            actions += '<button type="button" class="ch-icon-btn danger" data-action="delete" data-type="invoice" data-id="' + esc(inv.id) + '">Delete</button>';

            return '<article class="ch-row">' +
                '<div class="ch-row-main">' +
                '<h3>' + esc(inv.number) + (name ? ' <span class="ch-tag">' + esc(name) + '</span>' : '') + '</h3>' +
                (bits.slice(name ? 1 : 0).length ? '<p>' + esc(bits.slice(name ? 1 : 0).join(' · ')) + '</p>' : '') +
                '</div>' +
                '<div class="ch-row-side">' +
                amountHtml +
                '<span class="ch-chip ' + invoiceChipClass(inv) + '">' + esc(statusLabel) + '</span>' +
                actions +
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

    function callChipClass(outcome) {
        if (outcome === 'great') return 'ch-chip-green';
        if (outcome === 'good') return 'ch-chip-blue';
        if (outcome === 'followup') return 'ch-chip-amber';
        if (outcome === 'poor') return 'ch-chip-red';
        return 'ch-chip-gray';
    }

    function renderCalls() {
        var list = $('call-list');
        if (!list) return;
        var items = data.calls.slice().sort(function (a, b) {
            var byDate = String(b.date || '').localeCompare(String(a.date || ''));
            if (byDate !== 0) return byDate;
            return String(b.createdAt || '').localeCompare(String(a.createdAt || ''));
        });

        list.innerHTML = items.map(function (call) {
            var name = clientLabel(call.clientId);
            var who = call.who || name || 'No client';
            var bits = [];
            if (name && call.who) bits.push(name);
            if (isDateStr(call.date)) bits.push(formatDate(call.date));
            return '<article class="ch-row">' +
                '<div class="ch-row-main">' +
                '<h3><span class="ch-chip ' + callChipClass(call.outcome) + '">' + esc(labelFor(CALL_OUTCOMES, call.outcome, 'Call')) + '</span> ' +
                esc(who) + '</h3>' +
                (bits.length ? '<p>' + esc(bits.join(' · ')) + '</p>' : '') +
                (call.notes ? '<p class="ch-row-note">' + esc(call.notes) + '</p>' : '') +
                '</div>' +
                '<div class="ch-row-side">' +
                '<button type="button" class="ch-icon-btn" data-action="edit" data-type="call" data-id="' + esc(call.id) + '">Edit</button>' +
                '<button type="button" class="ch-icon-btn danger" data-action="delete" data-type="call" data-id="' + esc(call.id) + '">Delete</button>' +
                '</div></article>';
        }).join('');

        $('call-empty').hidden = items.length > 0;

        var rows = CALL_OUTCOMES.map(function (o) {
            var count = items.filter(function (c) { return c.outcome === o.id; }).length;
            return { label: o.label + (count ? ' (' + count + ')' : ''), value: count, display: String(count) };
        });
        setChart('chart-calls', lineChartHtml('Calls by outcome', 'All calls', rows, items.length > 0));
    }

    function lineChartHtml(title, subtitle, items, hasData) {
        var html = '<div class="ch-chart-card">' +
            '<div class="ch-chart-head"><h3>' + esc(title) + '</h3>' +
            (subtitle ? '<span>' + esc(subtitle) + '</span>' : '') +
            '</div>';

        if (!hasData) {
            return html + '<p class="ch-chart-empty">No data yet. Add records to see this chart.</p></div>';
        }

        var values = items.map(function (item) {
            var n = Number(item.value);
            return isFinite(n) ? n : 0;
        });
        var max = Math.max.apply(null, [0].concat(values));
        var min = Math.min.apply(null, [0].concat(values));
        var span = max - min;
        var count = items.length;

        function round(num) {
            return Math.round(num * 100) / 100;
        }
        function xPct(i) {
            return count > 1 ? ((i + 0.5) / count) * 100 : 50;
        }
        function yPct(v) {
            return span > 0 ? 8 + ((v - min) / span) * 72 : 8;
        }

        var linePoints = values.map(function (v, i) {
            return round(xPct(i)) + ',' + round(100 - yPct(v));
        }).join(' ');
        var zeroY = round(100 - yPct(0));
        var areaPoints = span > 0 && count > 1
            ? round(xPct(0)) + ',' + zeroY + ' ' + linePoints + ' ' + round(xPct(count - 1)) + ',' + zeroY
            : '';
        var aria = title + ': ' + items.map(function (item) {
            return item.label + ' ' + item.display;
        }).join(', ');

        html += '<div class="ch-line-chart">' +
            '<div class="ch-line-plot" role="img" aria-label="' + esc(aria) + '">' +
            '<span class="ch-line-grid" style="bottom:' + zeroY + '%" aria-hidden="true"></span>';

        if (span > 0) {
            html += '<span class="ch-line-grid" style="bottom:' + round(yPct(max)) + '%" aria-hidden="true"></span>';
        }

        if (count > 1) {
            html += '<svg class="ch-line-svg" viewBox="0 0 100 100" preserveAspectRatio="none" aria-hidden="true">' +
                (areaPoints ? '<polygon class="ch-line-area" points="' + areaPoints + '"/>' : '') +
                '<polyline class="ch-line-path" points="' + linePoints + '"/>' +
                '</svg>';
        }

        items.forEach(function (item, i) {
            var v = values[i];
            html += '<span class="ch-line-point' + (v === 0 ? ' is-zero' : '') + '" style="left:' + round(xPct(i)) + '%;bottom:' + round(yPct(v)) + '%" aria-hidden="true">' +
                '<span class="ch-line-val">' + esc(item.display) + '</span></span>';
        });

        html += '</div><div class="ch-line-axis" style="grid-template-columns:repeat(' + count + ',minmax(0,1fr))">';

        items.forEach(function (item) {
            html += '<span class="ch-line-xlabel">' + esc(item.label) + '</span>';
        });

        return html + '</div></div></div>';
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
        var unpaid = data.invoices.filter(function (i) { return i.status !== 'paid' && invoiceBalance(i) > 0; });
        var unpaidValue = sum(unpaid.map(invoiceBalance));
        var paid = data.invoices.filter(function (i) { return invoicePaidAmount(i) > 0; });
        var paidValue = sum(paid.map(invoicePaidAmount));

        setChart('chart-overview', lineChartHtml(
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

        setChart('chart-pipeline', lineChartHtml(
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

        setChart('chart-clients', lineChartHtml(
            'Clients by status',
            'Number of clients',
            CLIENT_STATUS.map(function (status) {
                return countItem(data.clients.map(function (c) { return c.status; }), status.id, status.label);
            }),
            data.clients.length > 0
        ));

        setChart('chart-proposals', lineChartHtml(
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
        setChart('chart-invoices', lineChartHtml(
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

        setChart('chart-notes', lineChartHtml(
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
        renderTasks();
        renderLeads();
        renderTime();
        renderTemplates();
        renderReports();
        renderNotes();
        renderCalls();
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
        var outlookAuto = false;
        var icloudAuto = false;
        if (cEmail) {
            if (!mailStateMatches(outlookState, cEmail)) {
                outlookAuto = !!getOutlookToken();
                outlookState = mailEmpty(cEmail, outlookAuto ? 'loading' : 'idle');
            }
            if (!mailStateMatches(icloudState, cEmail)) {
                icloudAuto = hasIcloudLogin();
                icloudState = mailEmpty(cEmail, icloudAuto ? 'loading' : 'idle');
            }
        }
        renderDrawer();
        $('client-drawer').hidden = false;
        document.body.classList.add('ch-drawer-open');
        var panel = $('drawer-panel');
        if (panel) panel.focus();
        if (outlookAuto) outlookFetch(cEmail);
        if (icloudAuto) icloudFetch(cEmail);
    }

    function closeDrawer() {
        if (!drawerClientId) return;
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
        var clientTasks = data.tasks.filter(function (t) { return t.clientId === c.id; }).sort(function (a, b) {
            if (taskIsOpen(a) !== taskIsOpen(b)) return taskIsOpen(a) ? -1 : 1;
            return String(a.dueDate || '9999').localeCompare(String(b.dueDate || '9999'));
        });
        var checklist = normalizeChecklist(c.checklist);
        var cp = checklistProgress(c);
        var portal = normalizePortal(c.portal);
        var dealPkgs = deals.filter(function (d) { return d.package; });
        var portalPkg = portal.package || (dealPkgs.length ? dealPkgs[0].package : '');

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

        /* emails from this client */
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

        /* launch checklist */
        html += '<div class="ch-drawer-section"><h3>Launch checklist <span class="ch-tag">' + cp.done + '/' + cp.total + '</span></h3>';
        if (checklist.length) {
            html += '<div class="ch-progress" role="img" aria-label="' + cp.pct + '% of launch checklist done"><span style="width:' + cp.pct + '%"></span></div>';
            html += '<ul class="ch-checklist">' + checklist.map(function (item, i) {
                return '<li><label class="ch-task-check"><input type="checkbox" data-checklist-toggle="1" data-client-id="' + esc(c.id) + '" data-index="' + i + '"' + (item.done ? ' checked' : '') + ' aria-label="' + esc('Mark ' + item.label + ' done') + '"></label>' +
                    '<span class="' + (item.done ? 'is-done' : '') + '">' + esc(item.label) + '</span>' +
                    '<button type="button" class="ch-mini-btn danger" data-action="checklist-remove" data-id="' + esc(c.id) + '" data-index="' + i + '" aria-label="Remove checklist item">×</button></li>';
            }).join('') + '</ul>';
        } else {
            html += '<p class="ch-mini-empty">No launch checklist yet. Add the default steps to track this project.</p>';
        }
        html += '<form class="ch-inline-form" id="drawer-checklist-form" novalidate>' +
            '<label class="ch-sr" for="drawer-checklist-label">New checklist item</label>' +
            '<input id="drawer-checklist-label" name="label" type="text" maxlength="140" placeholder="Add a checklist step…" autocomplete="off">' +
            '<button type="submit" class="ch-mini-btn">Add step</button></form>' +
            '<button type="button" class="ch-btn ch-btn-small" data-action="checklist-seed" data-id="' + esc(c.id) + '">Add default steps</button></div>';

        /* tasks */
        html += '<div class="ch-drawer-section"><h3>Tasks <span class="ch-tag">' + clientTasks.filter(taskIsOpen).length + ' open</span></h3><div class="ch-mini-list">';
        if (!clientTasks.length) {
            html += '<p class="ch-mini-empty">No tasks for this client yet.</p>';
        } else {
            clientTasks.forEach(function (t) {
                var doneOn = !taskIsOpen(t);
                html += '<div class="ch-mini ch-mini-task">' +
                    '<label class="ch-task-check"><input type="checkbox" data-task-toggle="' + esc(t.id) + '"' + (doneOn ? ' checked' : '') + ' aria-label="' + esc('Mark ' + t.title + ' done') + '"></label>' +
                    '<div class="ch-mini-body is-click" data-action="edit" data-type="task" data-id="' + esc(t.id) + '"><strong>' + esc(t.title) + '</strong><small>' + esc(taskDueLabel(t)) + '</small></div>' +
                    '<button type="button" class="ch-mini-btn danger" data-action="delete" data-type="task" data-id="' + esc(t.id) + '">Delete</button></div>';
            });
        }
        html += '</div><form class="ch-note-form" id="drawer-task-form" novalidate>' +
            '<label class="ch-sr" for="drawer-task-title">New task</label>' +
            '<input id="drawer-task-title" name="title" type="text" maxlength="140" placeholder="Add a task…" autocomplete="off">' +
            '<label class="ch-sr" for="drawer-task-due">Due date</label>' +
            '<input id="drawer-task-due" name="dueDate" type="date">' +
            '<button type="submit" class="ch-btn ch-btn-primary">Add task</button></form></div>';

        /* client portal sync */
        html += '<div class="ch-drawer-section"><h3>Client Portal</h3>' +
            '<p class="ch-drawer-text">Show this project status in the client portal. The portal matches the client by email.</p>' +
            (c.email ? '' : '<p class="ch-mini-empty">Add an email to this client first.</p>') +
            '<div class="ch-portal-form">' +
            '<div class="ch-field"><label for="portal-status">Project status</label><select id="portal-status">' + PORTAL_STATUS.map(function (s) { return '<option value="' + esc(s.id) + '"' + (s.id === portal.status ? ' selected' : '') + '>' + esc(s.label) + '</option>'; }).join('') + '</select></div>' +
            '<div class="ch-field"><label for="portal-deadline">Target launch date</label><input id="portal-deadline" type="date" value="' + esc(portal.deadline) + '"></div>' +
            '<div class="ch-field ch-field-wide"><label for="portal-name">Project name</label><input id="portal-name" type="text" maxlength="90" value="' + esc(portal.projectName || ((c.company || c.name || 'Website') + ' website')) + '" autocomplete="off"></div>' +
            '<div class="ch-field"><label for="portal-package">Package</label><select id="portal-package">' + PACKAGE_OPTIONS.map(function (o) { return '<option value="' + esc(o.id) + '"' + (o.id === portalPkg ? ' selected' : '') + '>' + esc(o.label) + '</option>'; }).join('') + '</select></div>' +
            '</div>' +
            '<div class="ch-portal-actions">' +
            '<button type="button" class="ch-btn ch-btn-primary" data-action="portal-sync" data-id="' + esc(c.id) + '"' + (c.email ? '' : ' disabled') + '>Save to Client Portal</button>' +
            '<a class="ch-btn" href="' + esc(COPY.portal) + '?demo=1" target="_blank" rel="noopener noreferrer">Open portal demo ↗</a>' +
            '</div>' +
            '<p class="ch-form-status" id="portal-sync-status" role="status" aria-live="polite"></p></div>';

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

    /* ---------- mail: shared helpers ---------- */

    function mailEmpty(email, status) {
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

    function formatMailDate(ms) {
        if (!ms) return '';
        try {
            return new Date(ms).toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' });
        } catch (e) {
            return '';
        }
    }

    function mailFromName(from) {
        var text = String(from || '').trim();
        var m = text.match(/^"?(.+?)"?\s*<[^>]+>$/);
        return m ? m[1].replace(/^"|"$/g, '') : text;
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
            outlookState = mailEmpty(c.email, 'idle');
            renderMailBox();
            return;
        }
        outlookState = mailEmpty(c.email, 'connecting');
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
            outlookState = mailEmpty(c.email, 'error');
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
            outlookState = mailEmpty(c.email, 'error');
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
            outlookState = mailEmpty(email, 'idle');
            renderMailBox();
            return;
        }
        var reqId = ++outlookReqId;
        outlookState = mailEmpty(email, 'loading');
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
                outlookState = mailEmpty(email, 'error');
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
            outlookState = mailEmpty(email, 'ready');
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
            outlookState = mailEmpty(email, 'error');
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
            outlookState = mailEmpty(c.email, 'idle');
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

        var st = mailEmpty(c.email, 'idle');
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
        icloudState = mailEmpty(c.email, 'idle');
        icloudFetch(c.email);
    }

    async function icloudFetch(email) {
        var c = clientById(drawerClientId);
        if (!c || !c.email) return;
        email = c.email;
        var login = getIcloudLogin();
        if (!login) {
            icloudState = mailEmpty(email, 'idle');
            renderMailBox();
            return;
        }
        var reqId = ++icloudReqId;
        icloudState = mailEmpty(email, 'loading');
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
                icloudState = mailEmpty(email, 'error');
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
            icloudState = mailEmpty(email, 'ready');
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
            icloudState = mailEmpty(email, 'error');
            icloudState.error = loadMsg;
            renderMailBox();
        }
    }

    /* ---------- mail box: one block for each mail service ---------- */

    function mailProviderState(state, email) {
        return mailStateMatches(state, email) ? state : mailEmpty(email, 'idle');
    }

    function mailItemsHtml(items, hrefFor) {
        if (!items.length) return '';
        return '<div class="ch-mini-list">' + items.map(function (m) {
            return '<a class="ch-mini ch-mail-item" href="' + esc(hrefFor(m)) + '" target="_blank" rel="noopener noreferrer">' +
                '<div class="ch-mini-body">' +
                '<strong>' + esc(m.subject) + '</strong>' +
                (m.snippet ? '<small>' + esc(m.snippet) + '</small>' : '') +
                '<small class="ch-mini-when">' + esc(mailFromName(m.from)) + (m.date ? ' · ' + esc(formatMailDate(m.date)) : '') + '</small>' +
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

        box.innerHTML = '<h3>Emails from this client</h3>' + outlookHtml + icloudHtml;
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
            html += selectField('package', 'Package', PACKAGE_OPTIONS, v.package || '');
            html += textField('value', 'Value (USD)', v.value ? v.value : '', { type: 'number', min: 0, step: '0.01', ph: '1200' });
            html += selectField('stage', 'Stage', STAGES, v.stage || 'lead');
            html += textField('nextStep', 'Next step', v.nextStep, { max: 140, ph: 'Send quote by Friday' });
            html += textField('closeDate', 'Expected close date', v.closeDate, { type: 'date' });
        } else if (type === 'proposal') {
            html += textField('title', 'Proposal name', v.title, { req: true, max: 90, ph: 'Starter package' });
            html += selectField('clientId', 'Client', clientOptionList(), v.clientId || '');
            html += selectField('package', 'Package', PACKAGE_OPTIONS, v.package || '');
            html += textField('amount', 'Amount (USD)', v.amount ? v.amount : '', { type: 'number', min: 0, step: '0.01', ph: '599' });
            html += selectField('status', 'Status', PROPOSAL_STATUS, v.status || 'draft');
            html += textField('validUntil', 'Valid until', v.validUntil, { type: 'date' });
            html += areaField('notes', 'Notes', v.notes, { ph: 'What the proposal includes' });
        } else if (type === 'invoice') {
            html += textField('number', 'Invoice number', v.number, { req: true, max: 30, ph: 'INV-1001' });
            html += selectField('clientId', 'Client', clientOptionList(), v.clientId || '');
            html += selectField('package', 'Package', PACKAGE_OPTIONS, v.package || '');
            html += textField('amount', 'Amount (USD)', v.amount ? v.amount : '', { type: 'number', min: 0, step: '0.01', ph: '999' });
            html += selectField('status', 'Status', INVOICE_STATUS, v.status || 'draft');
            html += textField('issued', 'Issue date', v.issued, { type: 'date' });
            html += textField('dueDate', 'Due date', v.dueDate, { type: 'date' });
            html += selectField('recurring', 'Care plan billing', RECURRING_OPTIONS, v.recurring || '');
            html += textField('recurringNext', 'Next care-plan bill date', v.recurringNext, { type: 'date' });
            html += textField('paymentLink', 'Payment link (optional)', v.paymentLink, { max: 500, ph: 'https://…' });
            html += areaField('notes', 'Note', v.notes, { ph: 'What this invoice covers' });
        } else if (type === 'note') {
            html += selectField('clientId', 'Client', clientOptionList(), v.clientId || '');
            html += selectField('type', 'Type', NOTE_TYPES, v.type || 'note');
            html += areaField('text', 'Note', v.text, { req: true, max: 4000, ph: 'Called about the menu update. Sending a quote on Friday.' });
        } else if (type === 'call') {
            html += textField('who', 'Who you called', v.who, { max: 80, ph: 'Jane Smith or Smith Bakery' });
            html += selectField('clientId', 'Client (optional)', clientOptionList(), v.clientId || '');
            html += textField('date', 'Call date', v.date || todayStr(), { type: 'date', req: true });
            html += selectField('outcome', 'How it went', [{ id: '', label: 'Pick how it went' }].concat(CALL_OUTCOMES), v.outcome || '', { req: true });
            html += areaField('notes', 'Notes and next step', v.notes, { max: 2000, ph: 'What you talked about and what happens next.' });
        } else if (type === 'task') {
            html += textField('title', 'Task', v.title, { req: true, max: 140, ph: 'Send follow-up email' });
            html += selectField('clientId', 'Client', clientOptionList(), v.clientId || '');
            html += textField('dueDate', 'Due date', v.dueDate, { type: 'date' });
            html += selectField('done', 'Status', [{ id: 'false', label: 'Open' }, { id: 'true', label: 'Done' }], toBool(v.done) ? 'true' : 'false');
            html += areaField('notes', 'Notes (optional)', v.notes, { max: 2000, ph: 'Details, checklist, or call notes…' });
        } else if (type === 'lead') {
            if (v.inquiryId) html += '<input type="hidden" name="inquiryId" value="' + esc(v.inquiryId) + '">';
            html += textField('name', 'Name', v.name, { req: true, max: 80, ph: 'Jane Smith' });
            html += textField('business', 'Business', v.business, { max: 80, ph: 'Smith Bakery' });
            html += textField('email', 'Email', v.email, { type: 'email', max: 120, ph: 'jane@example.com' });
            html += textField('phone', 'Phone', v.phone, { type: 'tel', max: 40, ph: '(555) 123-4567' });
            html += selectField('status', 'Status', LEAD_STATUS, v.status || 'new');
            html += textField('source', 'Source', v.source, { max: 80, ph: 'Website, Instagram, Referral…' });
            html += selectField('package', 'Package interest', PACKAGE_OPTIONS, v.package || '');
            html += textField('value', 'Estimate (USD)', v.value ? v.value : '', { type: 'number', min: 0, step: '0.01', ph: '999' });
            html += areaField('message', 'Message', v.message, { max: 4000, ph: 'What they need and any details from the inquiry' });
        } else if (type === 'template') {
            if (v.key) html += '<input type="hidden" name="key" value="' + esc(v.key) + '">';
            html += textField('name', 'Template name', v.name, { req: true, max: 80, ph: 'Follow-up after a call' });
            html += selectField('category', 'Category', TEMPLATE_CATEGORIES, v.category || 'Custom');
            html += textField('subject', 'Subject line', v.subject, { max: 140, ph: 'Quick question about your website' });
            html += areaField('body', 'Message', v.body, { req: true, max: 6000, ph: 'Hi {{name}}, …' });
        } else if (type === 'time') {
            var hoursVal = v.hours != null ? v.hours : (v.seconds ? round2(Number(v.seconds) / 3600) : '');
            html += textField('description', 'What did you work on?', v.description, { req: true, max: 140, ph: 'Home page design, revisions, launch checks…' });
            html += selectField('clientId', 'Client', clientOptionList(), v.clientId || '');
            html += textField('date', 'Date', v.date || todayStr(), { type: 'date' });
            html += textField('hours', 'Hours', hoursVal, { type: 'number', min: 0.01, step: '0.01', req: true, ph: '1.5' });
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

        var pkgField = $('rf-package');
        var amountField = $('rf-amount') || $('rf-value');
        if (pkgField && amountField) {
            if (values.package && PACKAGE_PRICES[values.package] && !values.amount && !values.value) {
                amountField.value = PACKAGE_PRICES[values.package];
            }
            pkgField.addEventListener('change', function () {
                var price = PACKAGE_PRICES[pkgField.value];
                if (price) amountField.value = price;
            });
        }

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
            rec.source = textVal(raw.source, 80);
            rec.notes = textVal(raw.notes, 2000);
            rec.checklist = normalizeChecklist(raw.checklist !== undefined ? raw.checklist : rec.checklist);
            rec.portal = normalizePortal(raw.portal !== undefined ? raw.portal : rec.portal);
        } else if (type === 'deal') {
            if (!raw.title) return { error: 'Enter a deal name.' };
            value = parseMoney(raw.value);
            if (value === null) return { error: 'Enter a value of $0 or more, or leave it empty.' };
            if (raw.closeDate && !isDateStr(raw.closeDate)) return { error: 'Enter a valid close date, or leave it empty.' };
            rec.title = textVal(raw.title, 90);
            rec.clientId = clientKnown(clients, raw.clientId) ? raw.clientId : '';
            rec.package = PACKAGE_PRICES[raw.package] ? raw.package : '';
            rec.value = value;
            rec.stage = validChoice(STAGES, raw.stage, 'lead');
            rec.nextStep = textVal(raw.nextStep, 140);
            rec.closeDate = isDateStr(raw.closeDate) ? raw.closeDate : '';
            rec.updatedAt = new Date().toISOString();
        } else if (type === 'proposal') {
            if (!raw.title) return { error: 'Enter a proposal name.' };
            value = parseMoney(raw.amount);
            if (value === null) return { error: 'Enter an amount of $0 or more, or leave it empty.' };
            if (raw.validUntil && !isDateStr(raw.validUntil)) return { error: 'Enter a valid date, or leave it empty.' };
            rec.title = raw.title.slice(0, 90);
            rec.clientId = clientKnown(clients, raw.clientId) ? raw.clientId : '';
            rec.package = PACKAGE_PRICES[raw.package] ? raw.package : '';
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
            var payLink = textVal(raw.paymentLink, 500).trim();
            if (payLink && !/^https?:\/\//i.test(payLink)) return { error: 'Enter a payment link that starts with https:// or leave it empty.' };
            rec.number = textVal(raw.number, 30);
            rec.clientId = clientKnown(clients, raw.clientId) ? raw.clientId : '';
            rec.package = PACKAGE_PRICES[raw.package] ? raw.package : '';
            rec.amount = value;
            rec.issued = isDateStr(raw.issued) ? raw.issued : '';
            rec.dueDate = isDateStr(raw.dueDate) ? raw.dueDate : '';
            rec.recurring = validChoice(RECURRING_OPTIONS, raw.recurring, '');
            rec.recurringNext = isDateStr(raw.recurringNext) ? raw.recurringNext : '';
            rec.paymentLink = payLink;
            rec.notes = textVal(raw.notes, 2000);
            rec.payments = normalizePayments(raw.payments !== undefined ? raw.payments : rec.payments);
            var invStatus = validChoice(INVOICE_STATUS, raw.status, 'draft');
            var paymentsSum = round2(sum(rec.payments.map(function (p) { return p.amount; })));
            if (invStatus === 'paid') {
                rec.status = 'paid';
                rec.amountPaid = value;
            } else {
                var alreadyPaid = existing && existing.amountPaid != null && existing.amountPaid !== '' ? round2(Number(existing.amountPaid)) : paymentsSum;
                if (existing && existing.status === 'paid' && invStatus !== 'paid') alreadyPaid = paymentsSum;
                var paidNow = Math.min(value, Math.max(0, isFinite(alreadyPaid) ? alreadyPaid : 0));
                rec.amountPaid = round2(paidNow);
                rec.status = (value > 0 && rec.amountPaid >= value) ? 'paid' : invStatus;
            }
            if (rec.status === 'paid') rec.amountPaid = value;
            rec.updatedAt = new Date().toISOString();
        } else if (type === 'note') {
            if (!raw.text) return { error: 'Write the note first.' };
            rec.clientId = clientKnown(clients, raw.clientId) ? raw.clientId : '';
            rec.type = validChoice(NOTE_TYPES, raw.type, 'note');
            rec.text = textVal(raw.text, 4000);
        } else if (type === 'call') {
            var callWho = textVal(raw.who, 80).trim();
            var callClientId = clientKnown(clients, raw.clientId) ? raw.clientId : '';
            if (!callWho && !callClientId) return { error: 'Pick a client or type who you called.' };
            if (raw.date && !isDateStr(raw.date)) return { error: 'Enter a valid call date.' };
            var callOutcome = validChoice(CALL_OUTCOMES, raw.outcome, '');
            if (!callOutcome) return { error: 'Pick how the call went.' };
            rec.who = callWho;
            rec.clientId = callClientId;
            rec.date = isDateStr(raw.date) ? raw.date : todayStr();
            rec.outcome = callOutcome;
            rec.notes = textVal(raw.notes, 2000);
            rec.updatedAt = new Date().toISOString();
        } else if (type === 'task') {
            if (!raw.title || !textVal(raw.title).trim()) return { error: 'Enter a task.' };
            if (raw.dueDate && !isDateStr(raw.dueDate)) return { error: 'Enter a valid due date, or leave it empty.' };
            rec.title = textVal(raw.title, 140).trim();
            rec.clientId = clientKnown(clients, raw.clientId) ? raw.clientId : '';
            rec.dueDate = isDateStr(raw.dueDate) ? raw.dueDate : '';
            rec.done = toBool(raw.done);
            rec.notes = textVal(raw.notes, 2000);
            if (raw.autoKey !== undefined) rec.autoKey = textVal(raw.autoKey, 80);
            rec.updatedAt = new Date().toISOString();
        } else if (type === 'lead') {
            if (!raw.name || !textVal(raw.name).trim()) return { error: 'Enter a name.' };
            if (raw.email && !EMAIL_RE.test(String(raw.email))) return { error: 'Enter an email like name@example.com, or leave it empty.' };
            value = parseMoney(raw.value);
            if (value === null) return { error: 'Enter an estimate of $0 or more, or leave it empty.' };
            rec.name = textVal(raw.name, 80).trim();
            rec.business = textVal(raw.business, 80);
            rec.email = textVal(raw.email, 120);
            rec.phone = textVal(raw.phone, 40);
            rec.status = validChoice(LEAD_STATUS, raw.status, 'new');
            rec.source = textVal(raw.source, 80);
            rec.package = PACKAGE_PRICES[raw.package] ? raw.package : '';
            rec.value = value;
            rec.message = textVal(raw.message, 4000);
            rec.inquiryId = textVal(raw.inquiryId, 80);
            rec.clientId = textVal(raw.clientId, 80);
            rec.dealId = textVal(raw.dealId, 80);
            rec.updatedAt = new Date().toISOString();
        } else if (type === 'template') {
            if (!raw.name || !textVal(raw.name).trim()) return { error: 'Enter a template name.' };
            if (!raw.body || !textVal(raw.body).trim()) return { error: 'Write the message body.' };
            rec.name = textVal(raw.name, 80).trim();
            rec.category = validChoice(TEMPLATE_CATEGORIES, raw.category, 'Custom');
            rec.subject = textVal(raw.subject, 140);
            rec.body = textVal(raw.body, 6000);
            rec.key = textVal(raw.key !== undefined && raw.key !== '' ? raw.key : (rec.key || ('custom-' + rec.id)), 60);
            rec.updatedAt = new Date().toISOString();
        } else if (type === 'time') {
            if (!raw.description || !textVal(raw.description).trim()) return { error: 'Describe what you worked on.' };
            var seconds = Number(raw.seconds);
            if ((raw.seconds === undefined || raw.seconds === '') && raw.hours !== undefined && raw.hours !== '') {
                seconds = Math.round(Number(raw.hours) * 3600);
            }
            if (!isFinite(seconds) || seconds <= 0) return { error: 'Enter hours above 0.' };
            if (raw.date && !isDateStr(raw.date)) return { error: 'Enter a valid date.' };
            var startedAt = textVal(raw.startedAt, 40) || textVal(rec.startedAt, 40);
            var endedAt = textVal(raw.endedAt, 40) || textVal(rec.endedAt, 40);
            rec.description = textVal(raw.description, 140).trim();
            rec.clientId = clientKnown(clients, raw.clientId) ? raw.clientId : '';
            rec.date = isDateStr(raw.date) ? raw.date : (isDateStr(textVal(raw.startedAt).slice(0, 10)) ? textVal(raw.startedAt).slice(0, 10) : todayStr());
            rec.seconds = Math.min(86400 * 31, Math.round(seconds));
            if (!startedAt) startedAt = rec.date + 'T12:00:00.000Z';
            rec.startedAt = startedAt;
            if (!endedAt) {
                var startMs = new Date(startedAt).getTime();
                endedAt = new Date((isFinite(startMs) ? startMs : Date.now()) + rec.seconds * 1000).toISOString();
            }
            rec.endedAt = endedAt;
            rec.updatedAt = new Date().toISOString();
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

        var label = rec.name || rec.title || rec.number || rec.who || rec.text || rec.description || '';
        var text = 'Delete “' + clip(label, 60) + '”?';

        if (type === 'client') {
            var deals = data.deals.filter(function (d) { return d.clientId === id; }).length;
            var props = data.proposals.filter(function (p) { return p.clientId === id; }).length;
            var invs = data.invoices.filter(function (i) { return i.clientId === id; }).length;
            var notes = data.notes.filter(function (n) { return n.clientId === id; }).length;
            var calls = data.calls.filter(function (c) { return c.clientId === id; }).length;
            var tasks = data.tasks.filter(function (t) { return t.clientId === id; }).length;
            var times = data.time.filter(function (t) { return t.clientId === id; }).length;
            var parts = [];
            if (deals) parts.push(deals + (deals === 1 ? ' deal' : ' deals'));
            if (props) parts.push(props + (props === 1 ? ' proposal' : ' proposals'));
            if (invs) parts.push(invs + (invs === 1 ? ' invoice' : ' invoices'));
            if (notes) parts.push(notes + (notes === 1 ? ' note' : ' notes'));
            if (calls) parts.push(calls + (calls === 1 ? ' call' : ' calls'));
            if (tasks) parts.push(tasks + (tasks === 1 ? ' task' : ' tasks'));
            if (times) parts.push(times + (times === 1 ? ' time entry' : ' time entries'));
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
            ['deals', 'proposals', 'invoices', 'notes', 'calls', 'tasks', 'time'].forEach(function (coll) {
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
                data.calls = data.calls.filter(function (c) { return c.clientId !== id; });
                data.tasks = data.tasks.filter(function (t) { return t.clientId !== id; });
                data.time = data.time.filter(function (t) { return t.clientId !== id; });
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
        var paid = invoicePaidAmount(inv);
        var balance = invoiceBalance(inv);
        var lines = [
            'Hi ' + clientName + ',',
            '',
            'Here is your invoice from Everglade Web Studio.',
            '',
            'Invoice: ' + (inv.number || '—'),
            'Amount: ' + formatMoney(inv.amount)
        ];
        if (isDateStr(inv.issued)) lines.push('Issued: ' + formatDate(inv.issued));
        if (isDateStr(inv.dueDate)) lines.push('Due: ' + formatDate(inv.dueDate));
        if (paid > 0 && balance > 0) {
            lines.push('Paid so far: ' + formatMoney(paid));
            lines.push('Balance due: ' + formatMoney(balance));
        }
        if (inv.recurring) lines.push('Billing: ' + recurringLabel(inv));
        if (inv.notes) {
            lines.push('');
            lines.push('Notes: ' + inv.notes);
        }
        lines.push('');
        lines.push(COPY.payment);
        if (inv.paymentLink && /^https?:\/\//i.test(inv.paymentLink)) {
            lines.push('');
            lines.push('Pay online: ' + inv.paymentLink);
        }
        lines.push('');
        lines.push('Client portal: Sign in at ' + COPY.portal + ' to see your invoices and project progress. Use the email and password I set up for you.');
        lines.push('');
        lines.push('Questions? Just reply to this email, or call ' + COPY.phone + '.');
        lines.push('');
        lines = lines.concat(COPY.signature);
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

    function proposalEmailText(p, client) {
        var clientName = (client && client.name) || 'there';
        var lines = [
            'Hi ' + clientName + ',',
            '',
            'Thanks for your time. Here is the proposal for your new website.',
            '',
            'Proposal: ' + (p.title || '—'),
            'Amount: ' + formatMoney(p.amount)
        ];
        if (isDateStr(p.validUntil)) lines.push('Valid until: ' + formatDate(p.validUntil));
        lines.push('');
        lines.push('What is included:');
        lines.push(p.notes || 'Details to follow.');
        lines.push('');
        lines.push(COPY.payment);
        lines.push('');
        lines.push('Next step: Reply to this email and confirm the proposal. Then I will send the invoice.');
        lines.push('');
        lines.push('Onboarding questionnaire: When you are ready, fill out this short form about your business so I have what I need to start: ' + COPY.onboarding);
        lines.push('');
        lines.push('Questions? Just reply to this email, or call ' + COPY.phone + '.');
        lines.push('');
        lines = lines.concat(COPY.signature);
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
        var lines = [
            'Hi ' + clientName + ',',
            '',
            'Thanks for your time. Here is the final proposal for your new website.',
            '',
            'Project: ' + (deal.title || '—')
        ];
        if (Number(deal.value) > 0) lines.push('Price: ' + formatMoney(deal.value));
        if (isDateStr(deal.closeDate)) lines.push('Planned start: ' + formatDate(deal.closeDate));
        lines.push('');
        lines.push(COPY.payment);
        lines.push('');
        lines.push(COPY.offer);
        lines.push('');
        lines.push('Next step: Reply to this email to accept the proposal. Then I will send the invoice and a short list of what I need from you to start.');
        lines.push('');
        lines.push('Questions? Just reply to this email, or call ' + COPY.phone + '.');
        lines.push('');
        lines = lines.concat(COPY.signature);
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
        var amount = round2(Number(inv.amount) || 0);
        var already = invoicePaidAmount(inv);
        var payments = normalizePayments(inv.payments);
        if (already > 0 && already < amount) {
            payments.push({ id: makeId(), date: todayStr(), amount: round2(amount - already), method: 'Other', note: 'Final payment' });
        }
        var updated = Object.assign({}, inv, { status: 'paid', amountPaid: amount, payments: payments, updatedAt: new Date().toISOString() });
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

    /* ---------- templates and merge fields ---------- */

    function fillTemplate(text, ctx) {
        return String(text || '').replace(/\{\{\s*([a-zA-Z]+)\s*\}\}/g, function (match, key) {
            var value = ctx && ctx[key] != null ? String(ctx[key]) : '';
            return value !== '' ? value : match;
        });
    }

    function effectiveTemplates() {
        var savedByKey = {};
        data.templates.forEach(function (t) {
            if (t && t.key) savedByKey[t.key] = t;
        });
        var defKeys = [];
        var out = DEFAULT_TEMPLATES.map(function (def) {
            defKeys.push(def.key);
            return savedByKey[def.key] || { id: '', key: def.key, name: def.name, category: def.category, subject: def.subject, body: def.body };
        });
        data.templates.forEach(function (t) {
            if (!t) return;
            if (!t.key || defKeys.indexOf(t.key) === -1) out.push(t);
        });
        return out;
    }

    function templateByKey(key) {
        var saved = null;
        data.templates.forEach(function (t) {
            if (t && t.key === key) saved = t;
        });
        if (saved) return saved;
        for (var i = 0; i < DEFAULT_TEMPLATES.length; i++) {
            if (DEFAULT_TEMPLATES[i].key === key) return DEFAULT_TEMPLATES[i];
        }
        return null;
    }

    function templateContext(client, extra) {
        extra = extra || {};
        return {
            name: client ? (client.name || 'there') : '',
            business: client ? (client.company || '') : '',
            project: extra.project || (client && client.company ? client.company + ' website' : ''),
            package: extra.package || '',
            amount: extra.amount != null && extra.amount !== '' ? formatMoney(extra.amount) : '',
            invoice: extra.invoice || '',
            due: extra.due && isDateStr(extra.due) ? formatDate(extra.due) : (extra.due || '')
        };
    }

    function templateMessageText(tpl, ctx) {
        var subject = fillTemplate(tpl.subject || '', ctx);
        var body = fillTemplate(tpl.body || '', ctx);
        return (subject ? 'Subject: ' + subject + '\n\n' : '') + body + '\n\n' + COPY.signature.join('\n');
    }

    function renderTemplates() {
        var list = $('template-list');
        if (!list) return;
        var tpls = effectiveTemplates();
        var sel = $('template-client');
        if (sel) {
            var cur = sel.value;
            sel.innerHTML = '<option value="">No client (keep placeholders)</option>' + data.clients.slice().sort(sortByName).map(function (c) {
                return '<option value="' + esc(c.id) + '">' + esc(c.name + (c.company ? ' — ' + c.company : '')) + '</option>';
            }).join('');
            var stillThere = data.clients.some(function (c) { return c.id === cur; });
            sel.value = stillThere ? cur : '';
        }
        list.innerHTML = tpls.map(function (t) {
            var saved = !!t.id;
            var custom = saved && String(t.key || '').indexOf('custom-') === 0;
            return '<article class="ch-template-card">' +
                '<div class="ch-template-head">' +
                '<span class="ch-chip ' + (custom ? 'ch-chip-blue' : 'ch-chip-gray') + '">' + esc(t.category || 'Custom') + '</span>' +
                (saved ? '' : '<span class="ch-template-builtin">Built-in</span>') +
                '</div>' +
                '<h3>' + esc(t.name) + '</h3>' +
                '<p class="ch-template-subject">' + esc(t.subject || '(No subject line)') + '</p>' +
                '<details class="ch-template-details"><summary>Preview message</summary><pre>' + esc(t.body || '') + '</pre></details>' +
                '<div class="ch-template-actions">' +
                '<button type="button" class="ch-icon-btn" data-action="template-copy" data-id="' + esc(t.id || '') + '" data-key="' + esc(t.key || '') + '">Copy message</button>' +
                '<button type="button" class="ch-icon-btn" data-action="template-edit" data-id="' + esc(t.id || '') + '" data-key="' + esc(t.key || '') + '">Edit</button>' +
                (saved ? '<button type="button" class="ch-icon-btn danger" data-action="delete" data-type="template" data-id="' + esc(t.id) + '">Delete</button>' : '') +
                '</div></article>';
        }).join('');
    }

    function editTemplate(id, key) {
        if (id && findRec('template', id)) {
            openRecordForm('template', id);
            return;
        }
        for (var i = 0; i < DEFAULT_TEMPLATES.length; i++) {
            if (DEFAULT_TEMPLATES[i].key === key) {
                var def = DEFAULT_TEMPLATES[i];
                openRecordForm('template', null, { name: def.name, category: def.category, subject: def.subject, body: def.body, key: def.key });
                return;
            }
        }
        openRecordForm('template');
    }

    async function copyTemplateById(id, key) {
        var tpl = id ? findRec('template', id) : null;
        if (!tpl) tpl = templateByKey(key);
        if (!tpl) return;
        var sel = $('template-client');
        var client = sel && sel.value ? clientById(sel.value) : null;
        var text = templateMessageText(tpl, templateContext(client, {}));
        var copied = await copyTextToClipboard(text);
        if (copied) toast('Message copied' + (client ? ' for ' + client.name : '') + '.');
        else toast('Could not copy the message. Try again.', true);
    }

    /* ---------- tasks ---------- */

    function taskDueLabel(task) {
        if (!taskIsOpen(task)) return 'Done';
        if (!isDateStr(task.dueDate)) return 'No due date';
        if (task.dueDate === todayStr()) return 'Due today';
        if (task.dueDate < todayStr()) return 'Overdue since ' + formatDate(task.dueDate);
        return 'Due ' + formatDate(task.dueDate);
    }

    function renderTasks() {
        var list = $('task-list');
        if (!list) return;
        var filterEl = $('task-filter');
        var filter = filterEl ? filterEl.value : 'open';
        var all = data.tasks.slice();
        var open = all.filter(taskIsOpen);
        var dueNow = open.filter(taskDueSoon);
        var done = all.filter(function (t) { return !taskIsOpen(t); });

        var summary = $('task-summary');
        if (summary) summary.textContent = open.length + ' open · ' + dueNow.length + ' due now · ' + done.length + ' done';

        var items = all.filter(function (t) {
            if (filter === 'all') return true;
            if (filter === 'done') return !taskIsOpen(t);
            if (filter === 'today') return taskDueSoon(t);
            return taskIsOpen(t);
        });
        items.sort(function (a, b) {
            var da = isDateStr(a.dueDate) ? a.dueDate : '9999-99-99';
            var db = isDateStr(b.dueDate) ? b.dueDate : '9999-99-99';
            if (da !== db) return da.localeCompare(db);
            return String(b.createdAt || '').localeCompare(String(a.createdAt || ''));
        });

        list.innerHTML = items.map(function (t) {
            var cname = clientLabel(t.clientId);
            var bits = [];
            if (cname) bits.push(cname);
            bits.push(taskDueLabel(t));
            var doneOn = !taskIsOpen(t);
            return '<article class="ch-row ch-task-row' + (doneOn ? ' is-done' : '') + '">' +
                '<label class="ch-task-check"><input type="checkbox" data-task-toggle="' + esc(t.id) + '"' + (doneOn ? ' checked' : '') + ' aria-label="' + esc((doneOn ? 'Reopen task: ' : 'Mark task done: ') + t.title) + '"></label>' +
                '<div class="ch-row-main">' +
                '<h3>' + esc(t.title) + '</h3>' +
                '<p>' + esc(bits.join(' · ')) + '</p>' +
                (t.notes ? '<p class="ch-row-note">' + esc(clip(t.notes, 160)) + '</p>' : '') +
                '</div>' +
                '<div class="ch-row-side">' +
                '<span class="ch-chip ' + (doneOn ? 'ch-chip-green' : (isDateStr(t.dueDate) && t.dueDate < todayStr() ? 'ch-chip-red' : (taskDueSoon(t) ? 'ch-chip-amber' : 'ch-chip-gray'))) + '">' + esc(doneOn ? 'Done' : (taskDueSoon(t) ? 'Due now' : 'Open')) + '</span>' +
                '<button type="button" class="ch-icon-btn" data-action="edit" data-type="task" data-id="' + esc(t.id) + '">Edit</button>' +
                '<button type="button" class="ch-icon-btn danger" data-action="delete" data-type="task" data-id="' + esc(t.id) + '">Delete</button>' +
                '</div></article>';
        }).join('');

        var empty = $('task-empty');
        if (empty) {
            empty.hidden = items.length > 0;
            empty.textContent = all.length ? 'No tasks match this filter.' : 'No tasks yet. Use “+ New task” to add one.';
        }

        var byClient = {};
        open.forEach(function (t) {
            var key = clientLabel(t.clientId) || 'No client';
            byClient[key] = (byClient[key] || 0) + 1;
        });
        var rows = Object.keys(byClient).map(function (key) {
            return { label: key, value: byClient[key], display: String(byClient[key]) };
        });
        setChart('chart-tasks', lineChartHtml('Open tasks by client', 'All open tasks', rows, rows.length > 0));
    }

    async function toggleTask(id, done) {
        var task = findRec('task', id);
        if (!task || saving) return;
        var updated = Object.assign({}, task, { done: !!done, updatedAt: new Date().toISOString() });
        saving = true;
        setSyncChip('Saving…');
        try {
            await cloudPut('task', updated);
            applyLocalRecord('task', updated);
            renderAll();
            finishSave(true);
            toast(done ? 'Task marked done.' : 'Task reopened.');
        } catch (err) {
            console.error('Client Hub task save failed:', err);
            renderAll();
            finishSave(false);
            toast(syncErrorMessage(err), true);
        }
    }

    /* ---------- global search and quick add ---------- */

    function isTypingTarget(el) {
        if (!el) return false;
        var tag = String(el.tagName || '').toLowerCase();
        return tag === 'input' || tag === 'textarea' || tag === 'select' || el.isContentEditable;
    }

    function hideSearchResults() {
        var box = $('global-search-results');
        if (box) box.hidden = true;
    }

    function renderSearchResults() {
        var input = $('global-search');
        var box = $('global-search-results');
        if (!input || !box) return;
        var q = input.value.trim().toLowerCase();
        if (q.length < 2) {
            box.hidden = true;
            box.innerHTML = '';
            return;
        }
        var results = [];
        function add(kind, rec, title, sub) {
            if (results.length >= 24) return;
            results.push({ kind: kind, id: rec.id, title: title || 'Untitled', sub: sub || '' });
        }
        function has(text) { return String(text || '').toLowerCase().indexOf(q) !== -1; }
        VIEWS.forEach(function (v) {
            if (has(v + ' report') && v === 'reports') results.push({ kind: 'view', id: 'reports', title: 'Reports', sub: 'Open view' });
            if (v === 'tasks' && has('tasks to do')) results.push({ kind: 'view', id: 'tasks', title: 'Tasks', sub: 'Open view' });
        });
        data.clients.forEach(function (c) {
            if (has([c.name, c.company, c.email, c.phone, c.source].join(' '))) add('client', c, c.name, [c.company, c.email].filter(Boolean).join(' · '));
        });
        data.deals.forEach(function (d) {
            if (has([d.title, d.nextStep].join(' '))) add('deal', d, d.title, labelFor(STAGES, d.stage, '') + ' · ' + formatMoney(d.value));
        });
        data.proposals.forEach(function (p) {
            if (has([p.title, p.notes].join(' '))) add('proposal', p, p.title, formatMoney(p.amount) + ' · ' + labelFor(PROPOSAL_STATUS, p.status, ''));
        });
        data.invoices.forEach(function (inv) {
            if (has([inv.number, inv.notes, inv.paymentLink].join(' '))) add('invoice', inv, inv.number, formatMoney(inv.amount) + ' · ' + clientLabel(inv.clientId));
        });
        data.tasks.forEach(function (t) {
            if (has([t.title, t.notes].join(' '))) add('task', t, t.title, taskDueLabel(t) + (t.clientId ? ' · ' + clientLabel(t.clientId) : ''));
        });
        data.leads.forEach(function (l) {
            if (has([l.name, l.business, l.email, l.message, l.source].join(' '))) add('lead', l, l.name, [l.business, l.email].filter(Boolean).join(' · '));
        });
        data.calls.forEach(function (c) {
            var cname = clientLabel(c.clientId);
            if (has([c.who, cname, c.notes, labelFor(CALL_OUTCOMES, c.outcome, '')].join(' '))) add('call', c, c.who || cname || clip(c.notes, 60) || 'Call', labelFor(CALL_OUTCOMES, c.outcome, 'Call'));
        });
        data.notes.forEach(function (n) {
            if (has(n.text)) add('note', n, clip(n.text, 60), labelFor(NOTE_TYPES, n.type, 'Note'));
        });
        data.time.forEach(function (t) {
            if (has(t.description)) add('time', t, t.description, formatDuration(Number(t.seconds) || 0));
        });
        data.templates.forEach(function (t) {
            if (has([t.name, t.subject, t.body].join(' '))) add('template', t, t.name, t.category || 'Template');
        });

        box.innerHTML = results.length ? results.map(function (r) {
            return '<button type="button" class="ch-search-result" data-action="search-open" data-kind="' + esc(r.kind) + '" data-id="' + esc(r.id) + '">' +
                '<span class="ch-search-kind">' + esc(r.kind === 'view' ? 'View' : labelFor(TYPE_INFO[r.kind] ? [{ id: r.kind, label: capitalize(TYPE_INFO[r.kind].noun) }] : [], r.kind, r.kind)) + '</span>' +
                '<span class="ch-search-text"><strong>' + esc(r.title) + '</strong><small>' + esc(r.sub) + '</small></span></button>';
        }).join('') : '<p class="ch-search-empty">No matches for “' + esc(input.value.trim()) + '”.</p>';
        box.hidden = false;
    }

    function openSearchResult(el) {
        var kind = el.getAttribute('data-kind');
        var id = el.getAttribute('data-id');
        var input = $('global-search');
        if (input) input.value = '';
        hideSearchResults();
        if (kind === 'view') { setView(id); return; }
        if (kind === 'client') { openDrawer(id); return; }
        if (TYPE_INFO[kind]) openRecordForm(kind, id);
    }

    /* ---------- leads inbox ---------- */

    function leadChipClass(status) {
        if (status === 'converted') return 'ch-chip-green';
        if (status === 'contacted') return 'ch-chip-blue';
        if (status === 'archived') return 'ch-chip-gray';
        return 'ch-chip-amber';
    }

    function leadCreatedText(lead) {
        if (lead.createdAt) {
            var d = new Date(lead.createdAt);
            if (!isNaN(d.getTime())) return formatDateTime(lead.createdAt);
        }
        return '';
    }

    function renderLeads() {
        var list = $('lead-list');
        if (!list) return;
        var items = data.leads.slice().sort(function (a, b) {
            return String(b.createdAt || '').localeCompare(String(a.createdAt || ''));
        });
        var fresh = items.filter(function (l) { return l.status === 'new'; });
        var converted = items.filter(function (l) { return l.status === 'converted'; });
        var summary = $('leads-summary');
        if (summary) summary.textContent = items.length + (items.length === 1 ? ' lead' : ' leads') + ' · ' + fresh.length + ' new · ' + converted.length + ' converted';

        list.innerHTML = items.map(function (l) {
            var bits = [];
            if (l.business) bits.push(l.business);
            if (l.email) bits.push(l.email);
            if (l.phone) bits.push(l.phone);
            if (l.source) bits.push('From ' + l.source);
            if (l.package) bits.push(l.package);
            if (Number(l.value) > 0) bits.push(formatMoney(l.value));
            var created = leadCreatedText(l);
            if (created) bits.push(created);
            var linked = l.status === 'converted' && clientById(l.clientId);
            return '<article class="ch-row ch-lead-row">' +
                '<div class="ch-row-main">' +
                '<h3>' + esc(l.name || 'Unnamed lead') + (linked ? ' <span class="ch-tag">Client: ' + esc(linked.name) + '</span>' : '') + '</h3>' +
                (bits.length ? '<p>' + esc(bits.join(' · ')) + '</p>' : '') +
                (l.message ? '<p class="ch-row-note">' + esc(clip(l.message, 220)) + '</p>' : '') +
                '</div>' +
                '<div class="ch-row-side">' +
                '<span class="ch-chip ' + leadChipClass(l.status) + '">' + esc(labelFor(LEAD_STATUS, l.status, 'New')) + '</span>' +
                (l.status !== 'converted' ? '<button type="button" class="ch-icon-btn ch-icon-accept" data-action="lead-convert" data-id="' + esc(l.id) + '">Convert</button>' : '') +
                (l.status === 'converted' && linked ? '<button type="button" class="ch-icon-btn" data-action="open-client" data-id="' + esc(linked.id) + '">Open client</button>' : '') +
                (l.status !== 'converted' && l.status !== 'archived' ? '<button type="button" class="ch-icon-btn" data-action="lead-archive" data-id="' + esc(l.id) + '">Archive</button>' : '') +
                '<button type="button" class="ch-icon-btn" data-action="edit" data-type="lead" data-id="' + esc(l.id) + '">Edit</button>' +
                '<button type="button" class="ch-icon-btn danger" data-action="delete" data-type="lead" data-id="' + esc(l.id) + '">Delete</button>' +
                '</div></article>';
        }).join('');

        var empty = $('lead-empty');
        if (empty) empty.hidden = items.length > 0;

        var rows = LEAD_STATUS.map(function (st) {
            var count = items.filter(function (l) { return l.status === st.id; }).length;
            return { label: st.label + (count ? ' (' + count + ')' : ''), value: count, display: String(count) };
        });
        setChart('chart-leads', lineChartHtml('Leads by status', 'All leads', rows, items.length > 0));
    }

    function setLeadsStatus(message, tone) {
        var el = $('leads-status');
        if (!el) return;
        el.textContent = message || '';
        el.className = 'ch-form-status' + (tone === 'error' ? ' is-error' : tone === 'ok' ? ' is-ok' : '');
    }

    async function checkWebsiteLeads(silent) {
        if (!currentUid || saving) return 0;
        if (!silent) setLeadsStatus('Checking for new website leads…');
        try {
            var fb = await loadFirebase();
            var snap = await fb.dbMod.getDocs(fb.dbMod.collection(fb.db, 'inquiries'));
            var known = {};
            data.leads.forEach(function (l) { if (l.inquiryId) known[l.inquiryId] = true; });
            var fresh = [];
            snap.forEach(function (docSnap) {
                if (known[docSnap.id]) return;
                var raw = docSnap.data() || {};
                var f = {};
                Object.keys(raw).forEach(function (key) {
                    var value = raw[key];
                    if (value && typeof value === 'object' && typeof value.toDate === 'function') value = value.toDate().toISOString();
                    f[key] = value;
                });
                var pkg = PACKAGE_PRICES[f.selectedPackage] ? f.selectedPackage : '';
                var estRaw = String(f.estimatedTotal || '').replace(/[$,\s]/g, '');
                var est = Number(estRaw);
                if (!isFinite(est) || est <= 0) est = pkg ? PACKAGE_PRICES[pkg] : 0;
                var lines = [];
                if (f.message) lines.push(String(f.message).trim());
                var extras = [];
                if (f.websiteType) extras.push('Website type: ' + f.websiteType);
                if (f.budget) extras.push('Budget: ' + f.budget);
                if (f.selectedPackage) extras.push('Package: ' + f.selectedPackage);
                if (f.additionalServices && f.additionalServices !== 'None') extras.push('Add-ons: ' + f.additionalServices);
                if (f.offerDiscount && f.offerDiscount !== 'None') extras.push('Offer: ' + f.offerDiscount);
                if (f.promoCode) extras.push('Promo code: ' + f.promoCode);
                if (f.estimatedTotal) extras.push('Estimate: ' + f.estimatedTotal);
                if (extras.length) {
                    if (lines.length) lines.push('');
                    lines.push(extras.join('\n'));
                }
                var result = buildRecord('lead', {
                    name: f.name || 'Website inquiry',
                    business: f.business || '',
                    email: f.email || '',
                    phone: f.phone || '',
                    status: 'new',
                    source: 'Website',
                    package: pkg,
                    value: est,
                    message: lines.join('\n'),
                    inquiryId: docSnap.id
                }, null);
                if (!result.error) {
                    if (typeof f.createdAt === 'string' && f.createdAt) result.record.createdAt = f.createdAt;
                    fresh.push(result.record);
                }
            });
            if (fresh.length) {
                saving = true;
                setSyncChip('Saving…');
                try {
                    await cloudWriteOps(fresh.map(function (rec) { return { kind: 'lead', rec: rec }; }));
                    fresh.forEach(function (rec) { applyLocalRecord('lead', rec); });
                } finally {
                    saving = false;
                    setSyncChip('');
                }
                renderAll();
            }
            if (!silent) {
                setLeadsStatus(fresh.length ? (fresh.length === 1 ? '1 new website lead added.' : fresh.length + ' new website leads added.') : 'No new website leads.', fresh.length ? 'ok' : '');
                if (fresh.length) toast(fresh.length === 1 ? '1 new website lead added.' : fresh.length + ' new website leads added.');
            }
            return fresh.length;
        } catch (err) {
            console.warn('Website leads check failed:', err && (err.code || err.message));
            if (!silent) {
                var msg = 'Could not read website leads. Check your internet connection and the inquiries rule in FIREBASE_SETUP.md.';
                if (err && err.code === 'permission-denied') msg = 'Firestore blocked the website leads. Add the inquiries rule from FIREBASE_SETUP.md.';
                setLeadsStatus(msg, 'error');
            }
            return 0;
        }
    }

    async function archiveLead(id) {
        var lead = findRec('lead', id);
        if (!lead || saving) return;
        var updated = Object.assign({}, lead, { status: 'archived', updatedAt: new Date().toISOString() });
        saving = true;
        setSyncChip('Saving…');
        try {
            await cloudPut('lead', updated);
            applyLocalRecord('lead', updated);
            renderAll();
            finishSave(true);
            toast('Lead archived.');
        } catch (err) {
            finishSave(false);
            toast(syncErrorMessage(err), true);
        }
    }

    /* ---------- one-click flows ---------- */

    function buildStartTasks(clientId, dealId, projectTitle) {
        var autoKey = 'start:' + (dealId || clientId);
        var exists = data.tasks.some(function (t) { return t.autoKey === autoKey; });
        if (exists) return [];
        var now = new Date().toISOString();
        var defs = [
            { title: 'Send onboarding questionnaire', days: 0 },
            { title: 'Collect content, logo, and photos', days: 3 },
            { title: 'Confirm start date and timeline', days: 5 }
        ];
        return defs.map(function (d) {
            return {
                id: makeId(),
                createdAt: now,
                updatedAt: now,
                title: d.title,
                clientId: clientId,
                dueDate: addDaysStr(todayStr(), d.days),
                done: false,
                notes: projectTitle ? 'Project: ' + projectTitle : '',
                autoKey: autoKey
            };
        });
    }

    async function saveOps(ops, successMessage) {
        saving = true;
        setSyncChip('Saving…');
        try {
            await cloudWriteOps(ops);
            ops.forEach(function (op) { applyLocalRecord(op.kind, op.rec); });
            renderAll();
            finishSave(true);
            toast(successMessage);
            if (ops.some(function (op) { return op.kind === 'invoice'; })) runRevenueSync(true);
        } catch (err) {
            console.error('Client Hub batch save failed:', err);
            renderAll();
            finishSave(false);
            toast(syncErrorMessage(err), true);
        }
    }

    function askLeadConvert(id) {
        var lead = findRec('lead', id);
        if (!lead) return;
        if (lead.status === 'converted' && lead.clientId && clientById(lead.clientId)) {
            openDrawer(lead.clientId);
            return;
        }
        askConfirm({
            eyebrow: 'CONVERT LEAD',
            title: 'Turn this lead into a client?',
            text: 'This creates an active client, a new deal in Contacted, the launch checklist, and onboarding tasks. The lead message is saved as a note.',
            okLabel: 'Convert lead',
            danger: false,
            onOk: function () { performLeadConvert(id); }
        });
    }

    async function performLeadConvert(id) {
        var lead = findRec('lead', id);
        if (!lead || saving) return;
        var now = new Date().toISOString();
        var clientRes = buildRecord('client', {
            name: lead.name,
            company: lead.business,
            email: lead.email,
            phone: lead.phone,
            status: 'active',
            source: lead.source || 'Website',
            notes: lead.message || ''
        }, null);
        if (clientRes.error) { toast(clientRes.error, true); return; }
        var client = clientRes.record;
        client.checklist = defaultChecklist();
        var dealRes = buildRecord('deal', {
            title: (lead.business || lead.name || 'New') + ' website',
            clientId: client.id,
            package: lead.package || '',
            value: Number(lead.value) > 0 ? lead.value : (PACKAGE_PRICES[lead.package] || 0),
            stage: 'contacted',
            nextStep: 'Reply to the inquiry and book a 15-minute call',
            closeDate: ''
        }, null);
        if (dealRes.error) { toast(dealRes.error, true); return; }
        var deal = dealRes.record;
        var note = {
            id: makeId(),
            createdAt: now,
            clientId: client.id,
            type: 'note',
            text: 'Website inquiry from ' + lead.name + (lead.email ? ' <' + lead.email + '>' : '') + (lead.message ? ': ' + lead.message : '')
        };
        var tasks = buildStartTasks(client.id, deal.id, deal.title);
        var updatedLead = Object.assign({}, lead, { status: 'converted', clientId: client.id, dealId: deal.id, updatedAt: now });
        var ops = [
            { kind: 'client', rec: client },
            { kind: 'deal', rec: deal },
            { kind: 'lead', rec: updatedLead },
            { kind: 'note', rec: note }
        ].concat(tasks.map(function (t) { return { kind: 'task', rec: t }; }));
        await saveOps(ops, 'Lead converted to client and deal.');
        if (clientById(client.id)) openDrawer(client.id);
    }

    function askDealWin(id) {
        var deal = findRec('deal', id);
        if (!deal) return;
        if (!deal.clientId || !clientById(deal.clientId)) {
            toast('Link a client to this deal first.', true);
            return;
        }
        var value = round2(Number(deal.value) || 0);
        askConfirm({
            eyebrow: 'WIN & START',
            title: 'Start this project?',
            text: 'This marks “' + deal.title + '” as won, makes the client active, adds the launch checklist and onboarding tasks' + (value > 0 ? ', and creates a 50% deposit invoice draft.' : '.'),
            okLabel: 'Win & start',
            danger: false,
            onOk: function () { performDealWin(id); }
        });
    }

    async function performDealWin(id) {
        var deal = findRec('deal', id);
        var client = deal ? clientById(deal.clientId) : null;
        if (!deal || !client || saving) return;
        var now = new Date().toISOString();
        var checklist = normalizeChecklist(client.checklist);
        var updatedClient = Object.assign({}, client, {
            status: 'active',
            checklist: checklist.length ? checklist : defaultChecklist(),
            updatedAt: now
        });
        var updatedDeal = Object.assign({}, deal, { stage: 'won', updatedAt: now });
        var tasks = buildStartTasks(client.id, deal.id, deal.title);
        var ops = [
            { kind: 'deal', rec: updatedDeal },
            { kind: 'client', rec: updatedClient }
        ].concat(tasks.map(function (t) { return { kind: 'task', rec: t }; }));
        var value = round2(Number(deal.value) || 0);
        var invoice = null;
        if (value > 0) {
            var invRes = buildRecord('invoice', {
                number: nextInvoiceNumber(),
                clientId: client.id,
                package: deal.package || '',
                amount: round2(value / 2),
                status: 'draft',
                issued: todayStr(),
                dueDate: addDaysStr(todayStr(), 7),
                recurring: '',
                recurringNext: '',
                paymentLink: '',
                notes: '50% deposit for ' + deal.title + '. The remaining 50% is due before launch.'
            }, null);
            if (!invRes.error) {
                invoice = invRes.record;
                invoice.payments = [];
                invoice.amountPaid = 0;
                ops.push({ kind: 'invoice', rec: invoice });
            }
        }
        await saveOps(ops, invoice ? 'Deal won. Deposit invoice ' + invoice.number + ' created as a draft.' : 'Deal won. Project started.');
    }

    function askProposalAccept(id) {
        var p = findRec('proposal', id);
        if (!p) return;
        if (!p.clientId || !clientById(p.clientId)) {
            toast('Add a client to this proposal first.', true);
            return;
        }
        var value = round2(Number(p.amount) || 0);
        askConfirm({
            eyebrow: 'ACCEPT PROPOSAL',
            title: 'Accept this proposal?',
            text: 'This marks “' + p.title + '” as accepted, activates the client, adds the launch checklist and onboarding tasks' + (value > 0 ? ', and creates a 50% deposit invoice draft.' : '.'),
            okLabel: 'Accept & invoice',
            danger: false,
            onOk: function () { performProposalAccept(id); }
        });
    }

    async function performProposalAccept(id) {
        var p = findRec('proposal', id);
        var client = p ? clientById(p.clientId) : null;
        if (!p || !client || saving) return;
        var now = new Date().toISOString();
        var updatedProposal = Object.assign({}, p, { status: 'accepted', updatedAt: now });
        var checklist = normalizeChecklist(client.checklist);
        var updatedClient = Object.assign({}, client, {
            status: 'active',
            checklist: checklist.length ? checklist : defaultChecklist(),
            updatedAt: now
        });
        var tasks = buildStartTasks(client.id, null, p.title);
        var ops = [
            { kind: 'proposal', rec: updatedProposal },
            { kind: 'client', rec: updatedClient }
        ].concat(tasks.map(function (t) { return { kind: 'task', rec: t }; }));
        var value = round2(Number(p.amount) || 0);
        var invoice = null;
        if (value > 0) {
            var invRes = buildRecord('invoice', {
                number: nextInvoiceNumber(),
                clientId: client.id,
                package: p.package || '',
                amount: round2(value / 2),
                status: 'draft',
                issued: todayStr(),
                dueDate: addDaysStr(todayStr(), 7),
                recurring: '',
                recurringNext: '',
                paymentLink: '',
                notes: '50% deposit for ' + p.title + '. The remaining 50% is due before launch.'
            }, null);
            if (!invRes.error) {
                invoice = invRes.record;
                invoice.payments = [];
                invoice.amountPaid = 0;
                ops.push({ kind: 'invoice', rec: invoice });
            }
        }
        await saveOps(ops, invoice ? 'Proposal accepted. Deposit invoice ' + invoice.number + ' created as a draft.' : 'Proposal accepted. Add an invoice when you are ready.');
    }

    /* ---------- printable quote builder ---------- */

    function quoteText(p) {
        var client = clientById(p.clientId);
        var lines = [
            'PROPOSAL — EVERGLADE WEB STUDIO',
            '',
            'Prepared for: ' + (client ? client.name + (client.company ? ', ' + client.company : '') : '—'),
            'Project: ' + (p.title || '—'),
            'Package: ' + (p.package || 'Custom'),
            'Investment: ' + formatMoney(p.amount)
        ];
        if (isDateStr(p.validUntil)) lines.push('Valid until: ' + formatDate(p.validUntil));
        lines.push('', 'WHAT IS INCLUDED', p.notes || 'Details to follow.');
        lines.push('', 'PAYMENT', COPY.payment);
        lines.push('', 'NEXT STEP', 'Reply to the email and confirm that you approve this proposal. I will then send the first invoice for 50% and open your client portal.');
        lines.push('', 'Questions? Email ' + COPY.email + ' or call ' + COPY.phone + '.');
        lines.push('', COPY.signature.join('\n'));
        return lines.join('\n');
    }

    function quoteHtml(p) {
        var client = clientById(p.clientId);
        var notes = esc(p.notes || 'Details to follow.').replace(/\n/g, '<br>');
        return '<div class="ch-quote">' +
            '<div class="ch-quote-top"><div><span class="ch-quote-brand">Everglade <em>Web Studio</em></span><span class="ch-quote-tag">Custom websites with clear prices</span></div>' +
            '<div class="ch-quote-date">' + esc(formatDate(todayStr())) + '</div></div>' +
            '<h2 id="quote-modal-title">Proposal</h2>' +
            '<p class="ch-quote-lead">Prepared for <strong>' + esc(client ? client.name + (client.company ? ' — ' + client.company : '') : 'your business') + '</strong></p>' +
            '<table class="ch-quote-table"><tbody>' +
            '<tr><th>Project</th><td>' + esc(p.title || '—') + '</td></tr>' +
            '<tr><th>Package</th><td>' + esc(p.package || 'Custom') + '</td></tr>' +
            '<tr><th>Investment</th><td><strong>' + esc(formatMoney(p.amount)) + '</strong></td></tr>' +
            (isDateStr(p.validUntil) ? '<tr><th>Valid until</th><td>' + esc(formatDate(p.validUntil)) + '</td></tr>' : '') +
            '</tbody></table>' +
            '<h3>What is included</h3><p class="ch-quote-body">' + notes + '</p>' +
            '<h3>Payment</h3><p class="ch-quote-body">' + esc(COPY.payment) + '</p>' +
            '<h3>How to approve</h3><p class="ch-quote-body">Reply to the proposal email and confirm that you approve the scope, price, and timeline. I will then send the first invoice for 50% and open your private client portal.</p>' +
            '<div class="ch-quote-sign"><strong>Julian Kepner</strong><br>Founder, Everglade Web Studio<br>' + esc(COPY.email) + ' · ' + esc(COPY.phone) + '<br>' + esc(COPY.site) + '</div>' +
            '</div>';
    }

    function openQuote(id) {
        var p = findRec('proposal', id);
        if (!p) return;
        quoteProposalId = id;
        $('quote-content').innerHTML = quoteHtml(p);
        document.body.classList.add('ch-quote-open');
        $('quote-modal').showModal();
    }

    async function copyQuoteText() {
        var p = findRec('proposal', quoteProposalId);
        if (!p) return;
        var copied = await copyTextToClipboard(quoteText(p));
        if (copied) toast('Quote text copied.');
        else toast('Could not copy the quote. Try again.', true);
    }

    /* ---------- invoice payments, receipts, recurring, CSV ---------- */

    function invoiceContextForTemplate(inv, client) {
        return templateContext(client, {
            project: inv.notes || ('Invoice ' + (inv.number || '')),
            package: inv.package || '',
            amount: invoiceBalance(inv) > 0 && invoicePaidAmount(inv) > 0 ? invoiceBalance(inv) : (inv.status === 'paid' ? invoicePaidAmount(inv) : inv.amount),
            invoice: inv.number || '',
            due: inv.dueDate || ''
        });
    }

    async function copyInvoiceReminder(id) {
        var inv = findRec('invoice', id);
        if (!inv) return;
        var tpl = templateByKey('overdue-reminder');
        var text = templateMessageText(tpl, invoiceContextForTemplate(inv, clientById(inv.clientId)));
        var copied = await copyTextToClipboard(text);
        if (copied) toast('Payment reminder copied.');
        else toast('Could not copy the reminder. Try again.', true);
    }

    async function copyInvoiceReceipt(id) {
        var inv = findRec('invoice', id);
        if (!inv) return;
        var tpl = templateByKey('receipt');
        var text = templateMessageText(tpl, invoiceContextForTemplate(inv, clientById(inv.clientId)));
        var copied = await copyTextToClipboard(text);
        if (copied) toast('Receipt copied.');
        else toast('Could not copy the receipt. Try again.', true);
    }

    function openPaymentModal(id) {
        var inv = findRec('invoice', id);
        if (!inv) return;
        var balance = invoiceBalance(inv);
        if (balance <= 0) {
            toast('This invoice is already paid in full.');
            return;
        }
        paymentInvoiceId = id;
        var name = clientLabel(inv.clientId);
        $('payment-modal-title').textContent = 'Record payment for ' + inv.number;
        $('payment-modal-text').textContent = (name ? name + ' · ' : '') + 'Balance due: ' + formatMoney(balance);
        $('pay-amount').value = balance;
        $('pay-amount').max = balance;
        $('pay-date').value = todayStr();
        $('pay-method').value = 'Check';
        $('pay-note').value = '';
        $('payment-error').hidden = true;
        $('payment-modal').showModal();
        $('pay-amount').focus();
        $('pay-amount').select();
    }

    async function submitPayment(event) {
        event.preventDefault();
        var inv = findRec('invoice', paymentInvoiceId);
        if (!inv || saving) return;
        var errEl = $('payment-error');
        function fail(msg) {
            errEl.textContent = msg;
            errEl.hidden = false;
        }
        var amount = parseMoney($('pay-amount').value);
        if (amount === null || amount <= 0) { fail('Enter an amount above $0.'); return; }
        var balance = invoiceBalance(inv);
        if (amount > balance + 0.005) { fail('That is more than the balance of ' + formatMoney(balance) + '.'); return; }
        var date = $('pay-date').value;
        if (!isDateStr(date)) { fail('Pick a valid payment date.'); return; }
        var method = $('pay-method').value || 'Other';
        var note = String($('pay-note').value || '').trim().slice(0, 120);
        var payments = normalizePayments(inv.payments);
        payments.push({ id: makeId(), date: date, amount: round2(amount), method: method, note: note });
        var total = round2(Number(inv.amount) || 0);
        var paidNow = Math.min(total, round2(invoicePaidAmount(inv) + amount));
        var updated = Object.assign({}, inv, {
            payments: payments,
            amountPaid: paidNow,
            status: total > 0 && paidNow >= total ? 'paid' : 'sent',
            updatedAt: new Date().toISOString()
        });
        saving = true;
        setSyncChip('Saving…');
        try {
            await cloudPut('invoice', updated);
            applyLocalRecord('invoice', updated);
            $('payment-modal').close();
            renderAll();
            finishSave(true);
            toast('Payment of ' + formatMoney(amount) + ' saved on ' + inv.number + '.');
            runRevenueSync(true);
        } catch (err) {
            console.error('Client Hub payment save failed:', err);
            finishSave(false);
            fail(syncErrorMessage(err));
        }
    }

    function askNextRecurringInvoice(id) {
        var inv = findRec('invoice', id);
        if (!inv || !recurringMonths(inv.recurring)) return;
        var base = isDateStr(inv.recurringNext) ? inv.recurringNext : (isDateStr(inv.dueDate) ? inv.dueDate : todayStr());
        var nextDate = addMonthsStr(base, recurringMonths(inv.recurring));
        askConfirm({
            eyebrow: 'NEXT CARE-PLAN INVOICE',
            title: 'Create the next invoice?',
            text: 'This creates a draft invoice for ' + formatMoney(inv.amount) + ' based on ' + inv.number + '. The next bill date will move to ' + formatDate(nextDate) + '.',
            okLabel: 'Create draft',
            danger: false,
            onOk: function () { createNextRecurringInvoice(id, nextDate); }
        });
    }

    async function createNextRecurringInvoice(id, nextDate) {
        var inv = findRec('invoice', id);
        if (!inv || saving) return;
        var now = new Date().toISOString();
        var res = buildRecord('invoice', {
            number: nextInvoiceNumber(),
            clientId: inv.clientId,
            package: inv.package || '',
            amount: inv.amount,
            status: 'draft',
            issued: todayStr(),
            dueDate: addDaysStr(todayStr(), 14),
            recurring: inv.recurring || '',
            recurringNext: nextDate,
            paymentLink: inv.paymentLink || '',
            notes: inv.notes || ''
        }, null);
        if (res.error) { toast(res.error, true); return; }
        var draft = res.record;
        draft.payments = [];
        draft.amountPaid = 0;
        var oldUpdated = Object.assign({}, inv, { recurringNext: nextDate, updatedAt: now });
        await saveOps([
            { kind: 'invoice', rec: draft },
            { kind: 'invoice', rec: oldUpdated }
        ], 'Next invoice ' + draft.number + ' created as a draft.');
    }

    function csvCell(value) {
        var s = value == null ? '' : String(value);
        if (/[",\n\r]/.test(s)) return '"' + s.replace(/"/g, '""') + '"';
        return s;
    }

    function downloadTextFile(filename, text, mime) {
        try {
            var blob = new Blob([text], { type: mime || 'text/plain;charset=utf-8' });
            var url = URL.createObjectURL(blob);
            var link = document.createElement('a');
            link.href = url;
            link.download = filename;
            document.body.appendChild(link);
            link.click();
            link.remove();
            setTimeout(function () { URL.revokeObjectURL(url); }, 1000);
            return true;
        } catch (e) {
            return false;
        }
    }

    function exportInvoicesCsv() {
        if (!data.invoices.length) {
            toast('No invoices to export yet.', true);
            return;
        }
        var rows = [['Number', 'Client', 'Package', 'Status', 'Issued', 'Due', 'Amount', 'Paid', 'Balance', 'Recurring', 'Next bill', 'Payment link', 'Notes']];
        data.invoices.slice().sort(function (a, b) {
            return String(a.issued || a.createdAt || '').localeCompare(String(b.issued || b.createdAt || ''));
        }).forEach(function (inv) {
            var status = inv.status === 'paid' ? 'Paid' : (isOverdue(inv) ? 'Overdue' : labelFor(INVOICE_STATUS, inv.status, 'Draft'));
            rows.push([
                inv.number, clientLabel(inv.clientId), inv.package || '', status, inv.issued || '', inv.dueDate || '',
                round2(inv.amount), invoicePaidAmount(inv), invoiceBalance(inv), inv.recurring || '', inv.recurringNext || '', inv.paymentLink || '', inv.notes || ''
            ]);
        });
        var csv = rows.map(function (r) { return r.map(csvCell).join(','); }).join('\r\n');
        if (downloadTextFile('everglade-invoices-' + todayStr() + '.csv', csv, 'text/csv;charset=utf-8')) toast('Invoice CSV downloaded.');
        else toast('Could not create the CSV file.', true);
    }

    /* ---------- time tracker ---------- */

    var TIMER_KEY = 'ewsClientHubTimer';

    function loadTimerState() {
        try {
            var raw = JSON.parse(localStorage.getItem(TIMER_KEY) || 'null');
            if (raw && typeof raw === 'object' && raw.startedAt && raw.description) {
                return { startedAt: Number(raw.startedAt) || Date.now(), clientId: String(raw.clientId || ''), description: String(raw.description).slice(0, 140) };
            }
        } catch (e) { /* ignore */ }
        return null;
    }

    function saveTimerState(state) {
        try {
            if (state) localStorage.setItem(TIMER_KEY, JSON.stringify(state));
            else localStorage.removeItem(TIMER_KEY);
        } catch (e) { /* ignore */ }
    }

    function formatDuration(seconds) {
        var total = Math.max(0, Math.round(Number(seconds) || 0));
        var h = Math.floor(total / 3600);
        var m = Math.floor((total % 3600) / 60);
        if (h > 0) return h + 'h ' + m + 'm';
        if (m > 0) return m + 'm';
        return Math.max(0, total) + 's';
    }

    function formatTimerClock(ms) {
        var total = Math.max(0, Math.floor(ms / 1000));
        var h = Math.floor(total / 3600);
        var m = Math.floor((total % 3600) / 60);
        var s = total % 60;
        return (h < 10 ? '0' : '') + h + ':' + (m < 10 ? '0' : '') + m + ':' + (s < 10 ? '0' : '') + s;
    }

    function updateTimerUi() {
        var display = $('timer-display');
        var startBtn = $('timer-start');
        var stopBtn = $('timer-stop');
        var clientSel = $('timer-client');
        var desc = $('timer-description');
        var running = !!timer;
        if (display) display.textContent = running ? formatTimerClock(Date.now() - timer.startedAt) : '00:00:00';
        if (startBtn) startBtn.hidden = running;
        if (stopBtn) stopBtn.hidden = !running;
        if (clientSel) {
            clientSel.disabled = running;
            if (running) clientSel.value = timer.clientId || '';
        }
        if (desc) {
            desc.disabled = running;
            if (running && !desc.value) desc.value = timer.description || '';
        }
    }

    function tickTimer() {
        if (!timer) return;
        var display = $('timer-display');
        if (display) display.textContent = formatTimerClock(Date.now() - timer.startedAt);
    }

    function setTimerStatus(message, tone) {
        var el = $('timer-status');
        if (!el) return;
        el.textContent = message || '';
        el.className = 'ch-form-status' + (tone === 'error' ? ' is-error' : tone === 'ok' ? ' is-ok' : '');
    }

    function startTimer() {
        if (timer) return;
        var clientSel = $('timer-client');
        var desc = $('timer-description');
        var text = desc ? desc.value.trim() : '';
        if (!text) {
            setTimerStatus('Describe what you are working on first.', 'error');
            if (desc) desc.focus();
            return;
        }
        timer = { startedAt: Date.now(), clientId: clientSel ? clientSel.value : '', description: text.slice(0, 140) };
        saveTimerState(timer);
        updateTimerUi();
        setTimerStatus('Timer running.', 'ok');
    }

    async function stopTimer() {
        if (!timer || saving) return;
        var state = timer;
        var endMs = Date.now();
        var seconds = Math.max(1, Math.round((endMs - state.startedAt) / 1000));
        var startDate = new Date(state.startedAt);
        var date = dateStrFromDate(startDate);
        var rec = {
            id: makeId(),
            createdAt: new Date().toISOString(),
            updatedAt: new Date().toISOString(),
            description: state.description,
            clientId: state.clientId && clientById(state.clientId) ? state.clientId : '',
            date: date,
            seconds: seconds,
            startedAt: new Date(state.startedAt).toISOString(),
            endedAt: new Date(endMs).toISOString()
        };
        timer = null;
        saveTimerState(null);
        updateTimerUi();
        saving = true;
        setSyncChip('Saving…');
        try {
            await cloudPut('time', rec);
            applyLocalRecord('time', rec);
            renderAll();
            finishSave(true);
            setTimerStatus('Saved ' + formatDuration(seconds) + '.', 'ok');
            toast('Time entry saved: ' + formatDuration(seconds) + '.');
        } catch (err) {
            console.error('Client Hub timer save failed:', err);
            timer = state;
            saveTimerState(state);
            renderAll();
            finishSave(false);
            setTimerStatus(syncErrorMessage(err), 'error');
        }
    }

    function renderTime() {
        var list = $('time-list');
        if (!list) return;
        var sel = $('timer-client');
        if (sel) {
            var cur = timer ? (timer.clientId || '') : sel.value;
            sel.innerHTML = '<option value="">No client</option>' + data.clients.slice().sort(sortByName).map(function (c) {
                return '<option value="' + esc(c.id) + '">' + esc(c.name + (c.company ? ' — ' + c.company : '')) + '</option>';
            }).join('');
            sel.value = data.clients.some(function (c) { return c.id === cur; }) ? cur : '';
        }
        updateTimerUi();

        var entries = data.time.slice().sort(function (a, b) {
            return String(b.startedAt || b.date || b.createdAt || '').localeCompare(String(a.startedAt || a.date || a.createdAt || ''));
        });
        var totalSeconds = sum(entries.map(function (e) { return Number(e.seconds) || 0; }));
        var paidRevenue = sum(data.invoices.map(invoicePaidAmount));
        var rate = totalSeconds > 0 ? paidRevenue / (totalSeconds / 3600) : 0;

        $('time-stats').innerHTML = [
            { label: 'Tracked time', value: formatDuration(totalSeconds), sub: entries.length + (entries.length === 1 ? ' entry' : ' entries'), accent: false },
            { label: 'Paid revenue', value: formatMoney(paidRevenue), sub: 'From all paid invoices', accent: true },
            { label: 'Effective hourly', value: totalSeconds > 0 ? formatMoney(rate) : '—', sub: 'Paid revenue ÷ tracked time', accent: false }
        ].map(function (s) {
            return '<div class="ch-stat"><span class="ch-stat-label">' + esc(s.label) + '</span><span class="ch-stat-value' + (s.accent ? ' accent' : '') + '">' + esc(s.value) + '</span><span class="ch-stat-sub">' + esc(s.sub) + '</span></div>';
        }).join('');

        list.innerHTML = entries.map(function (t) {
            var cname = clientLabel(t.clientId);
            var bits = [];
            if (cname) bits.push(cname);
            if (isDateStr(t.date)) bits.push(formatDate(t.date));
            return '<article class="ch-row">' +
                '<div class="ch-row-main"><h3>' + esc(t.description) + '</h3>' +
                '<p>' + esc(bits.join(' · ')) + '</p></div>' +
                '<div class="ch-row-side">' +
                '<span class="ch-amount">' + esc(formatDuration(t.seconds)) + '</span>' +
                '<button type="button" class="ch-icon-btn" data-action="edit" data-type="time" data-id="' + esc(t.id) + '">Edit</button>' +
                '<button type="button" class="ch-icon-btn danger" data-action="delete" data-type="time" data-id="' + esc(t.id) + '">Delete</button>' +
                '</div></article>';
        }).join('');
        var empty = $('time-empty');
        if (empty) empty.hidden = entries.length > 0;

        var byClient = {};
        entries.forEach(function (t) {
            var key = clientLabel(t.clientId) || 'No client';
            byClient[key] = (byClient[key] || 0) + (Number(t.seconds) || 0);
        });
        var rows = Object.keys(byClient).map(function (key) {
            var hours = Math.round((byClient[key] / 3600) * 100) / 100;
            return { label: key, value: hours, display: formatDuration(byClient[key]) };
        });
        setChart('chart-time', lineChartHtml('Hours by client', 'All tracked time', rows, rows.length > 0));
    }

    /* ---------- reports ---------- */

    function reportRowsHtml(rows, valueFormatter) {
        var list = rows.filter(function (r) { return r.value > 0; }).sort(function (a, b) { return b.value - a.value; });
        if (!list.length) return '<p class="ch-mini-empty">No data yet.</p>';
        var max = list[0].value;
        return list.map(function (r) {
            var pct = max > 0 ? Math.max(4, Math.round((r.value / max) * 100)) : 0;
            return '<div class="ch-report-row">' +
                '<div class="ch-report-label"><span>' + esc(r.label) + '</span><strong>' + esc(valueFormatter ? valueFormatter(r.value) : r.value) + '</strong></div>' +
                '<div class="ch-report-bar"><span style="width:' + pct + '%"></span></div></div>';
        }).join('');
    }

    function renderReports() {
        if (!$('report-cards')) return;
        var clientSources = {};
        data.clients.forEach(function (c) {
            var s = String(c.source || '').trim() || 'Unknown';
            clientSources[s] = (clientSources[s] || 0) + 1;
        });
        data.leads.forEach(function (l) {
            if (l.status === 'converted' && clientById(l.clientId)) return;
            var s = String(l.source || '').trim() || 'Unknown';
            clientSources[s] = (clientSources[s] || 0) + 1;
        });
        var totalLeads = sum(Object.keys(clientSources).map(function (k) { return clientSources[k]; }));

        var won = data.deals.filter(function (d) { return d.stage === 'won'; });
        var lost = data.deals.filter(function (d) { return d.stage === 'lost'; });
        var closed = won.length + lost.length;
        var winRate = closed > 0 ? Math.round((won.length / closed) * 100) : null;
        var wonValues = won.map(function (d) { return Number(d.value) || 0; }).filter(function (v) { return v > 0; });
        var avgDeal = wonValues.length ? sum(wonValues) / wonValues.length : 0;
        var paidTotal = sum(data.invoices.map(invoicePaidAmount));
        var outstanding = sum(data.invoices.map(invoiceBalance));

        var cards = [
            { label: 'Total leads', value: String(totalLeads), sub: Object.keys(clientSources).length + ' source' + (Object.keys(clientSources).length === 1 ? '' : 's'), accent: false },
            { label: 'Win rate', value: winRate === null ? '—' : winRate + '%', sub: won.length + ' won · ' + lost.length + ' lost', accent: true },
            { label: 'Average won deal', value: avgDeal > 0 ? formatMoney(avgDeal) : '—', sub: won.length + ' won deal' + (won.length === 1 ? '' : 's'), accent: false },
            { label: 'Paid revenue', value: formatMoney(paidTotal), sub: 'All invoices', accent: true },
            { label: 'Outstanding', value: formatMoney(outstanding), sub: 'Unpaid balance', accent: false }
        ];
        $('report-cards').innerHTML = cards.map(function (s) {
            return '<div class="ch-stat"><span class="ch-stat-label">' + esc(s.label) + '</span><span class="ch-stat-value' + (s.accent ? ' accent' : '') + '">' + esc(s.value) + '</span><span class="ch-stat-sub">' + esc(s.sub) + '</span></div>';
        }).join('');

        $('report-sources').innerHTML = reportRowsHtml(Object.keys(clientSources).map(function (k) {
            return { label: k, value: clientSources[k] };
        }));

        var packageRevenue = {};
        var sourceRevenue = {};
        data.invoices.forEach(function (inv) {
            var paid = invoicePaidAmount(inv);
            if (paid <= 0) return;
            var pkg = inv.package || 'Custom / no package';
            packageRevenue[pkg] = (packageRevenue[pkg] || 0) + paid;
            var c = clientById(inv.clientId);
            var src = c && c.source && String(c.source).trim() ? String(c.source).trim() : 'Unknown';
            sourceRevenue[src] = (sourceRevenue[src] || 0) + paid;
        });
        $('report-packages').innerHTML = reportRowsHtml(Object.keys(packageRevenue).map(function (k) {
            return { label: k, value: packageRevenue[k] };
        }), formatMoney);
        $('report-revenue-sources').innerHTML = reportRowsHtml(Object.keys(sourceRevenue).map(function (k) {
            return { label: k, value: sourceRevenue[k] };
        }), formatMoney);

        /* Paid revenue by month for the last 6 months. */
        var now = new Date();
        var months = [];
        for (var i = 5; i >= 0; i--) {
            var start = new Date(now.getFullYear(), now.getMonth() - i, 1);
            months.push({
                key: start.getFullYear() + '-' + pad2(start.getMonth() + 1),
                label: start.toLocaleDateString('en-US', { month: 'short' }),
                total: 0
            });
        }
        var monthMap = {};
        months.forEach(function (m) { monthMap[m.key] = m; });
        data.invoices.forEach(function (inv) {
            var payments = normalizePayments(inv.payments);
            if (payments.length) {
                payments.forEach(function (p) {
                    var key = String(p.date || '').slice(0, 7);
                    if (monthMap[key]) monthMap[key].total += p.amount;
                });
                return;
            }
            var paid = invoicePaidAmount(inv);
            if (paid <= 0) return;
            var d = isDateStr(inv.issued) ? inv.issued : (typeof inv.updatedAt === 'string' ? inv.updatedAt.slice(0, 10) : '');
            var k = String(d || '').slice(0, 7);
            if (monthMap[k]) monthMap[k].total += paid;
        });
        var revenueRows = months.map(function (m) {
            var val = round2(m.total);
            return { label: m.label, value: val, display: formatMoney(val) };
        });
        setChart('chart-reports', lineChartHtml('Paid revenue by month', 'Last 6 months', revenueRows, sum(revenueRows.map(function (r) { return r.value; })) > 0));
    }

    /* ---------- client drawer extras: checklist, tasks, portal sync ---------- */

    function checklistProgress(client) {
        var list = normalizeChecklist(client && client.checklist);
        var done = list.filter(function (i) { return i.done; }).length;
        return { done: done, total: list.length, pct: list.length ? Math.round((done / list.length) * 100) : 0 };
    }

    async function saveClientUpdate(client, message) {
        if (!client || saving) return;
        saving = true;
        setSyncChip('Saving…');
        try {
            await cloudPut('client', client);
            applyLocalRecord('client', client);
            renderAll();
            finishSave(true);
            if (message) toast(message);
        } catch (err) {
            console.error('Client Hub client update failed:', err);
            renderAll();
            finishSave(false);
            toast(syncErrorMessage(err), true);
        }
    }

    function toggleChecklistItem(clientId, index) {
        var client = clientById(clientId || drawerClientId);
        if (!client || saving) return;
        var list = normalizeChecklist(client.checklist);
        if (!list[index]) return;
        list[index].done = !list[index].done;
        var updated = Object.assign({}, client, { checklist: list, updatedAt: new Date().toISOString() });
        saveClientUpdate(updated, list[index].done ? 'Checklist item done.' : 'Checklist item reopened.');
    }

    function addChecklistItem(form) {
        var client = clientById(drawerClientId);
        if (!client || saving) return;
        var input = form.elements.label;
        var label = String(input && input.value || '').trim();
        if (!label) { toast('Type a checklist item first.', true); if (input) input.focus(); return; }
        var list = normalizeChecklist(client.checklist);
        list.push({ id: makeId(), label: label.slice(0, 140), done: false });
        var updated = Object.assign({}, client, { checklist: list, updatedAt: new Date().toISOString() });
        saveClientUpdate(updated, 'Checklist item added.');
    }

    function seedChecklist(clientId) {
        var client = clientById(clientId);
        if (!client || saving) return;
        var list = normalizeChecklist(client.checklist);
        if (list.length) {
            askConfirm({
                eyebrow: 'LAUNCH CHECKLIST',
                title: 'Add the default checklist?',
                text: 'This adds the 8 default launch steps to the checklist. Existing steps stay in place.',
                okLabel: 'Add default steps',
                danger: false,
                onOk: function () {
                    var merged = normalizeChecklist(client.checklist).concat(defaultChecklist());
                    saveClientUpdate(Object.assign({}, client, { checklist: merged, updatedAt: new Date().toISOString() }), 'Default checklist added.');
                }
            });
            return;
        }
        saveClientUpdate(Object.assign({}, client, { checklist: defaultChecklist(), updatedAt: new Date().toISOString() }), 'Default checklist added.');
    }

    function removeChecklistItem(clientId, index) {
        var client = clientById(clientId || drawerClientId);
        if (!client || saving) return;
        var list = normalizeChecklist(client.checklist);
        if (!list[index]) return;
        list.splice(index, 1);
        saveClientUpdate(Object.assign({}, client, { checklist: list, updatedAt: new Date().toISOString() }), 'Checklist item removed.');
    }

    async function addDrawerTask(form) {
        if (!drawerClientId || saving) return;
        var title = String(form.elements.title && form.elements.title.value || '').trim();
        if (!title) { toast('Type a task first.', true); return; }
        var dueDate = String(form.elements.dueDate && form.elements.dueDate.value || '');
        var res = buildRecord('task', { title: title, clientId: drawerClientId, dueDate: dueDate, done: 'false', notes: '' }, null);
        if (res.error) { toast(res.error, true); return; }
        saving = true;
        setSyncChip('Saving…');
        try {
            await cloudPut('task', res.record);
            applyLocalRecord('task', res.record);
            renderAll();
            finishSave(true);
            toast('Task added.');
            var input = $('drawer-task-title');
            if (input) input.focus();
        } catch (err) {
            finishSave(false);
            toast(syncErrorMessage(err), true);
        }
    }

    async function savePortalStatus(clientId) {
        var client = clientById(clientId);
        if (!client || !currentUid || saving) return;
        var email = String(client.email || '').trim().toLowerCase();
        if (!EMAIL_RE.test(email)) {
            toast('Add a client email first. The portal uses the email to find the project.', true);
            return;
        }
        var statusEl = $('portal-status');
        var deadlineEl = $('portal-deadline');
        var nameEl = $('portal-name');
        var pkgEl = $('portal-package');
        var status = statusEl ? statusEl.value : 'Not started';
        var deadline = deadlineEl && isDateStr(deadlineEl.value) ? deadlineEl.value : '';
        var projectName = String(nameEl && nameEl.value || '').trim().slice(0, 90) || ((client.company || client.name || 'Website') + ' website');
        var pkg = pkgEl && PACKAGE_PRICES[pkgEl.value] ? pkgEl.value : '';
        saving = true;
        setSyncChip('Saving…');
        try {
            var fb = await loadFirebase();
            var ref = fb.dbMod.doc(fb.db, 'clientProjects', email);
            var snap = await fb.dbMod.getDoc(ref);
            var docData = snap && typeof snap.exists === 'function' && snap.exists() ? (snap.data() || {}) : {};
            var projects = Array.isArray(docData.projects) ? docData.projects.slice() : [];
            var pid = 'hub-' + client.id;
            var project = { id: pid, name: projectName, client: client.company || client.name || '', package: pkg, status: status, deadline: deadline };
            var found = -1;
            projects.forEach(function (p, i) {
                if (!p) return;
                if (String(p.id) === pid || (p.name === projectName && p.client === project.client)) found = i;
            });
            if (found !== -1) projects[found] = project;
            else projects.push(project);
            await fb.dbMod.setDoc(ref, { email: email, projects: projects, updatedAt: new Date().toISOString() });
            var portal = normalizePortal({ status: status, deadline: deadline, projectName: projectName, package: pkg, updatedAt: new Date().toISOString() });
            var updatedClient = Object.assign({}, client, { portal: portal, updatedAt: new Date().toISOString() });
            await cloudPut('client', updatedClient);
            applyLocalRecord('client', updatedClient);
            renderAll();
            finishSave(true);
            var msg = $('portal-sync-status');
            if (msg) { msg.textContent = 'Saved to Client Portal for ' + email + '.'; msg.className = 'ch-form-status is-ok'; }
            toast('Project status saved to Client Portal.');
        } catch (err) {
            console.error('Client Portal sync failed:', err);
            renderAll();
            finishSave(false);
            var note = $('portal-sync-status');
            if (note) {
                note.textContent = err && err.code === 'permission-denied'
                    ? 'Firestore blocked the portal sync. Add the clientProjects rule from FIREBASE_SETUP.md.'
                    : 'Could not save to Client Portal. Check your internet connection and try again.';
                note.className = 'ch-form-status is-error';
            }
            toast('Could not save to Client Portal.', true);
        }
    }

    /* ---------- extra wiring ---------- */

    function initExtras() {
        var search = $('global-search');
        if (search) {
            search.addEventListener('input', renderSearchResults);
            search.addEventListener('focus', renderSearchResults);
        }
        var quickBtn = $('quick-add-btn');
        if (quickBtn) {
            quickBtn.addEventListener('click', function () {
                var sel = $('quick-add-select');
                var type = sel ? sel.value : '';
                if (!type) { toast('Pick something to add first.', true); return; }
                sel.value = '';
                openRecordForm(type);
            });
        }
        var taskFilter = $('task-filter');
        if (taskFilter) taskFilter.addEventListener('change', renderTasks);
        var exportInv = $('export-invoices-btn');
        if (exportInv) exportInv.addEventListener('click', exportInvoicesCsv);
        var timerStart = $('timer-start');
        if (timerStart) timerStart.addEventListener('click', startTimer);
        var timerStop = $('timer-stop');
        if (timerStop) timerStop.addEventListener('click', stopTimer);
        var paymentForm = $('payment-form');
        if (paymentForm) paymentForm.addEventListener('submit', submitPayment);
        var paymentCancel = $('payment-cancel');
        if (paymentCancel) paymentCancel.addEventListener('click', function () { $('payment-modal').close(); });
        var quoteClose = $('quote-close');
        if (quoteClose) quoteClose.addEventListener('click', function () { $('quote-modal').close(); });
        var quoteModal = $('quote-modal');
        if (quoteModal) quoteModal.addEventListener('close', function () { document.body.classList.remove('ch-quote-open'); quoteProposalId = null; });
        var quotePrint = $('quote-print');
        if (quotePrint) quotePrint.addEventListener('click', function () { window.print(); });
        var quoteCopy = $('quote-copy');
        if (quoteCopy) quoteCopy.addEventListener('click', copyQuoteText);

        document.addEventListener('click', function (event) {
            if (!event.target || !event.target.closest || !event.target.closest('.ch-command-search')) hideSearchResults();
        });
        document.addEventListener('keydown', function (event) {
            if ((event.ctrlKey || event.metaKey) && String(event.key || '').toLowerCase() === 'k') {
                var s = $('global-search');
                if (s && appView && !appView.hidden) {
                    event.preventDefault();
                    s.focus();
                    s.select();
                }
                return;
            }
            if (event.key === '/' && !isTypingTarget(event.target) && appView && !appView.hidden) {
                var s2 = $('global-search');
                if (s2) {
                    event.preventDefault();
                    s2.focus();
                }
                return;
            }
            if (event.key === 'Escape') hideSearchResults();
        });

        setInterval(tickTimer, 1000);
        var savedTimer = loadTimerState();
        if (savedTimer) timer = savedTimer;
        updateTimerUi();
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
                text: 'This replaces all saved records in your account (clients, deals, proposals, invoices, calls, notes, tasks, leads, templates, and time entries) with the backup file. You cannot undo this.',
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
        initExtras();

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
            if (event.target.id === 'drawer-task-form') {
                event.preventDefault();
                addDrawerTask(event.target);
                return;
            }
            if (event.target.id === 'drawer-checklist-form') {
                event.preventDefault();
                addChecklistItem(event.target);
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

        var params = null;
        try { params = new URLSearchParams(location.search); } catch (e) { params = null; }
        var initial = (params && params.get('view')) || String(location.hash || '').replace('#', '');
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
        leadsCheckedOnce = false;
        data = emptyData();
        setSyncChip('');
        clearHandoff();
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
            if (!leadsCheckedOnce) {
                leadsCheckedOnce = true;
                setTimeout(function () { checkWebsiteLeads(true); }, 1200);
            }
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
        } else if (action === 'invoice-payment') {
            openPaymentModal(id);
        } else if (action === 'invoice-reminder') {
            copyInvoiceReminder(id);
        } else if (action === 'invoice-receipt') {
            copyInvoiceReceipt(id);
        } else if (action === 'invoice-next') {
            askNextRecurringInvoice(id);
        } else if (action === 'proposal-accept') {
            askProposalAccept(id);
        } else if (action === 'quote-preview') {
            openQuote(id);
        } else if (action === 'deal-win') {
            askDealWin(id);
        } else if (action === 'lead-convert') {
            askLeadConvert(id);
        } else if (action === 'lead-archive') {
            archiveLead(id);
        } else if (action === 'check-leads') {
            checkWebsiteLeads(false);
        } else if (action === 'search-open') {
            openSearchResult(actionEl);
        } else if (action === 'template-copy') {
            copyTemplateById(id, actionEl.getAttribute('data-key'));
        } else if (action === 'template-edit') {
            editTemplate(id, actionEl.getAttribute('data-key'));
        } else if (action === 'checklist-seed') {
            seedChecklist(actionEl.getAttribute('data-id'));
        } else if (action === 'checklist-remove') {
            removeChecklistItem(actionEl.getAttribute('data-id') || drawerClientId, parseInt(actionEl.getAttribute('data-index'), 10));
        } else if (action === 'portal-sync') {
            savePortalStatus(actionEl.getAttribute('data-id'));
        } else if (action === 'import-ig') {
            startIgImport();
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
                icloudState = mailEmpty(icloudClient.email, 'idle');
                renderMailBox();
            }
        }
    }

    function handleChange(event) {
        var move = event.target.closest('[data-deal-move]');
        if (move) {
            moveDeal(move.getAttribute('data-deal-move'), move.value);
            return;
        }
        var taskToggle = event.target.closest('[data-task-toggle]');
        if (taskToggle) {
            toggleTask(taskToggle.getAttribute('data-task-toggle'), taskToggle.checked);
            return;
        }
        var checkToggle = event.target.closest('[data-checklist-toggle]');
        if (checkToggle) {
            toggleChecklistItem(checkToggle.getAttribute('data-client-id') || drawerClientId, parseInt(checkToggle.getAttribute('data-index'), 10));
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
