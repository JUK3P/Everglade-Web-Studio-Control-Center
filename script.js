/* Everglade Web Studio - Control Center */

(function () {
    'use strict';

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
    var EMAIL_RE = /^\S+@\S+\.\S+$/;
    var OPEN_STAGES = ["lead", "contacted", "proposal", "negotiation"];
    var STAGE_LABELS = {
        lead: "Lead",
        contacted: "Contacted",
        proposal: "Proposal sent",
        negotiation: "Negotiation",
        won: "Won",
        lost: "Lost"
    };

    /* ---------- small helpers ---------- */

    function $(id) {
        return document.getElementById(id);
    }

    function esc(value) {
        return String(value == null ? "" : value).replace(/[&<>"']/g, function (ch) {
            if (ch === "&") return "&amp;";
            if (ch === "<") return "&lt;";
            if (ch === ">") return "&gt;";
            if (ch === '"') return "&quot;";
            return "&#39;";
        });
    }

    function text(value) {
        return value == null ? "" : String(value).trim();
    }

    function num(value) {
        var n = Number(String(value == null ? "" : value).replace(/[$,\s]/g, ""));
        return isFinite(n) ? n : 0;
    }

    function isDone(value) {
        return value === true || value === "true" || value === 1 || value === "1" || value === "yes";
    }

    function roundMoney(n) {
        return Math.round((Number(n) || 0) * 100) / 100;
    }

    function formatMoney(amount) {
        var n = Number(amount) || 0;
        var whole = Math.abs(n - Math.round(n)) < 0.005;
        try {
            return new Intl.NumberFormat("en-US", {
                style: "currency",
                currency: "USD",
                minimumFractionDigits: whole ? 0 : 2,
                maximumFractionDigits: whole ? 0 : 2
            }).format(n);
        } catch (e) {
            return "$" + (whole ? String(Math.round(n)) : n.toFixed(2));
        }
    }

    function pad2(n) {
        return n < 10 ? "0" + n : String(n);
    }

    function todayStr() {
        var d = new Date();
        return d.getFullYear() + "-" + pad2(d.getMonth() + 1) + "-" + pad2(d.getDate());
    }

    function parseDay(value) {
        var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(text(value));
        if (!m) return null;
        var d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
        if (d.getFullYear() !== Number(m[1]) || d.getMonth() !== Number(m[2]) - 1 || d.getDate() !== Number(m[3])) {
            return null;
        }
        return d;
    }

    function toDate(value) {
        if (!value) return null;
        if (value instanceof Date) return isNaN(value.getTime()) ? null : value;
        if (typeof value === "object" && typeof value.toDate === "function") {
            try {
                var converted = value.toDate();
                return isNaN(converted.getTime()) ? null : converted;
            } catch (e) {
                return null;
            }
        }
        if (typeof value === "string" || typeof value === "number") {
            var day = parseDay(value);
            if (day) return day;
            var d = new Date(value);
            return isNaN(d.getTime()) ? null : d;
        }
        return null;
    }

    function formatShortDate(value) {
        var d = toDate(value);
        if (!d) return "";
        try {
            return d.toLocaleDateString("en-US", { month: "short", day: "numeric" });
        } catch (e) {
            return "";
        }
    }

    function dayDiff(fromStr, toStr) {
        var a = parseDay(fromStr);
        var b = parseDay(toStr);
        if (!a || !b) return 0;
        return Math.round((b.getTime() - a.getTime()) / 86400000);
    }

    function plural(n, one, many) {
        return n + " " + (n === 1 ? one : many);
    }

    /* ---------- greeting and cards ---------- */

    function updateGreeting() {
        var greetingEl = $("greeting");
        var dateEl = $("today-date");
        var now = new Date();
        var hour = now.getHours();

        if (greetingEl) {
            var part = hour < 12 ? "Good morning" : hour < 18 ? "Good afternoon" : "Good evening";
            greetingEl.textContent = part + ", Julian";
        }

        if (dateEl) {
            try {
                dateEl.textContent = now.toLocaleDateString("en-US", {
                    weekday: "long",
                    month: "long",
                    day: "numeric"
                });
            } catch (e) {
                dateEl.textContent = "";
            }
        }
    }

    function setCardOrder() {
        var cards = document.querySelectorAll(".tool-card");
        cards.forEach(function (card, index) {
            card.style.setProperty("--i", index);
        });
    }

    function addCardSpotlight() {
        var cards = document.querySelectorAll(".tool-card");
        cards.forEach(function (card) {
            card.addEventListener("pointermove", function (event) {
                var rect = card.getBoundingClientRect();
                card.style.setProperty("--mx", (event.clientX - rect.left) + "px");
                card.style.setProperty("--my", (event.clientY - rect.top) + "px");
            });
        });
    }

    /* ---------- today dashboard ---------- */

    var loadingEl = $("today-loading");
    var signinEl = $("today-signin");
    var boardEl = $("today-board");
    var loginForm = $("today-login-form");
    var emailInput = $("today-email");
    var passInput = $("today-password");
    var loginBtn = $("today-login-submit");
    var forgotBtn = $("today-forgot");
    var loginStatusEl = $("today-login-status");
    var userChipEl = $("today-user");
    var refreshBtn = $("today-refresh");
    var signOutBtn = $("today-signout");
    var errorEl = $("today-error");
    var noticeEl = $("today-notice");
    var statsEl = $("today-stats");
    var tasksListEl = $("list-tasks");
    var invoicesListEl = $("list-invoices");
    var proposalsListEl = $("list-proposals");
    var dealsListEl = $("list-deals");
    var leadsListEl = $("list-leads");

    var fbPromise = null;
    var authState = {
        user: null,
        fb: null,
        records: [],
        goals: [],
        loadError: "",
        busy: false
    };
    var loadSeq = 0;
    var noticeTimer = 0;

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
        if (code === "auth/network-request-failed") return "Check your internet connection and try again.";
        return "Could not sign in right now. Check your internet connection and try again.";
    }

    function showPanel(panel) {
        if (loadingEl) loadingEl.hidden = panel !== "loading";
        if (signinEl) signinEl.hidden = panel !== "signin";
        if (boardEl) boardEl.hidden = panel !== "board";
    }

    function setLoginStatus(message, tone) {
        if (!loginStatusEl) return;
        loginStatusEl.textContent = message || "";
        loginStatusEl.classList.toggle("is-error", tone === "error");
        loginStatusEl.classList.toggle("is-ok", tone === "ok");
    }

    function setLoginBusy(busy) {
        authState.busy = !!busy;
        if (loginBtn) {
            loginBtn.disabled = !!busy;
            loginBtn.textContent = busy ? "Signing in…" : "Sign In →";
        }
    }

    function showBoardError(message) {
        if (!errorEl) return;
        errorEl.textContent = message || "";
        errorEl.hidden = !message;
    }

    function showNotice(message) {
        if (!noticeEl) return;
        window.clearTimeout(noticeTimer);
        noticeEl.textContent = message || "";
        noticeEl.hidden = !message;
        if (message) {
            noticeTimer = window.setTimeout(function () {
                noticeEl.hidden = true;
                noticeEl.textContent = "";
            }, 4000);
        }
    }

    function setRefreshBusy(busy) {
        if (!refreshBtn) return;
        refreshBtn.disabled = !!busy;
        refreshBtn.textContent = busy ? "Refreshing…" : "Refresh";
    }

    /* ---------- dashboard data ---------- */

    function buildModel(records, goals) {
        var today = todayStr();
        var clientNames = {};
        var invoices = [];
        var proposals = [];
        var openDeals = [];
        var staleDeals = [];
        var dueTasks = [];
        var newLeads = [];
        var goalSaved = 0;
        var goalTotal = 0;
        var goalExtra = 0;

        records.forEach(function (rec) {
            if (rec.kind === "client" && rec.id) {
                clientNames[rec.id] = text(rec.name) || text(rec.company) || "Client";
            }
        });

        function clientName(id) {
            return (id && clientNames[id]) || "";
        }

        records.forEach(function (rec) {
            if (!rec || typeof rec !== "object") return;

            if (rec.kind === "invoice") {
                var status = text(rec.status).toLowerCase() || "draft";
                var amount = Math.max(0, num(rec.amount));
                var hasPaidField = rec.amountPaid !== undefined && rec.amountPaid !== null && rec.amountPaid !== "";
                var amountPaid = hasPaidField ? Math.max(0, num(rec.amountPaid)) : (status === "paid" ? amount : 0);
                amountPaid = Math.min(amountPaid, amount);
                var balance = roundMoney(Math.max(0, amount - amountPaid));
                var dueDate = text(rec.dueDate);
                var overdue = status !== "paid" && balance > 0.005 && !!parseDay(dueDate) && dueDate < today;
                invoices.push({
                    id: rec.id,
                    number: text(rec.number) || "Invoice",
                    client: clientName(rec.clientId),
                    amount: amount,
                    paid: roundMoney(amountPaid),
                    balance: balance,
                    status: status,
                    dueDate: dueDate,
                    overdue: overdue
                });
            } else if (rec.kind === "proposal") {
                if (text(rec.status).toLowerCase() === "sent") {
                    proposals.push({
                        id: rec.id,
                        title: text(rec.title) || "Proposal",
                        client: clientName(rec.clientId),
                        amount: Math.max(0, num(rec.amount)),
                        validUntil: text(rec.validUntil)
                    });
                }
            } else if (rec.kind === "deal") {
                var stage = text(rec.stage).toLowerCase() || "lead";
                if (OPEN_STAGES.indexOf(stage) !== -1) {
                    var value = Math.max(0, num(rec.value));
                    var deal = {
                        id: rec.id,
                        title: text(rec.title) || "Deal",
                        client: clientName(rec.clientId),
                        stage: stage,
                        value: value,
                        nextStep: text(rec.nextStep),
                        closeDate: text(rec.closeDate)
                    };
                    openDeals.push(deal);

                    var updated = toDate(rec.updatedAt) || toDate(rec.createdAt);
                    if (updated) {
                        var daysSince = Math.floor((Date.now() - updated.getTime()) / 86400000);
                        if (daysSince > 7) {
                            deal.daysSince = daysSince;
                            staleDeals.push(deal);
                        }
                    }
                }
            } else if (rec.kind === "task") {
                var done = isDone(rec.done);
                var taskDue = text(rec.dueDate);
                if (!done && parseDay(taskDue) && taskDue <= today) {
                    dueTasks.push({
                        id: rec.id,
                        title: text(rec.title) || "Untitled task",
                        client: clientName(rec.clientId),
                        dueDate: taskDue,
                        overdue: taskDue < today
                    });
                }
            } else if (rec.kind === "lead") {
                var leadStatus = text(rec.status).toLowerCase() || "new";
                if (leadStatus === "new") {
                    newLeads.push({
                        id: rec.id,
                        name: text(rec.name) || "Unnamed lead",
                        business: text(rec.business),
                        email: text(rec.email),
                        phone: text(rec.phone),
                        source: text(rec.source),
                        pkg: text(rec.package),
                        createdAt: rec.createdAt || ""
                    });
                }
            }
        });

        (Array.isArray(goals) ? goals : []).forEach(function (goal) {
            if (!goal || typeof goal !== "object") return;
            var target = Math.max(0, num(goal.amount));
            var saved = Math.max(0, num(goal.saved));
            goalTotal += target;
            goalSaved += saved;
            goalExtra += Math.max(0, saved - target);
        });

        dueTasks.sort(function (a, b) {
            return String(a.dueDate).localeCompare(String(b.dueDate)) || String(a.title).localeCompare(String(b.title));
        });

        var overdueInvoices = invoices.filter(function (inv) { return inv.overdue; }).sort(function (a, b) {
            return String(a.dueDate).localeCompare(String(b.dueDate));
        });

        proposals.sort(function (a, b) {
            return String(a.validUntil || "9999").localeCompare(String(b.validUntil || "9999")) ||
                String(a.title).localeCompare(String(b.title));
        });

        staleDeals.sort(function (a, b) { return b.daysSince - a.daysSince; });

        newLeads.sort(function (a, b) {
            var ta = toDate(a.createdAt);
            var tb = toDate(b.createdAt);
            return (tb ? tb.getTime() : 0) - (ta ? ta.getTime() : 0) || a.name.localeCompare(b.name);
        });

        var paidInvoices = invoices.filter(function (inv) { return inv.paid > 0; });
        var sentInvoices = invoices.filter(function (inv) { return inv.status === "sent"; });

        return {
            today: today,
            paidRevenue: roundMoney(invoices.reduce(function (total, inv) { return total + inv.paid; }, 0)),
            paidCount: paidInvoices.length,
            outstanding: roundMoney(sentInvoices.reduce(function (total, inv) { return total + inv.balance; }, 0)),
            sentCount: sentInvoices.length,
            overdueCount: overdueInvoices.length,
            openDealsValue: roundMoney(openDeals.reduce(function (total, deal) { return total + deal.value; }, 0)),
            openDealsCount: openDeals.length,
            goalSaved: roundMoney(goalSaved),
            goalTotal: roundMoney(goalTotal),
            goalExtra: roundMoney(goalExtra),
            overdueInvoices: overdueInvoices,
            dueTasks: dueTasks,
            proposals: proposals,
            staleDeals: staleDeals,
            newLeads: newLeads
        };
    }

    function setBadge(id, count, alert) {
        var el = $(id);
        if (!el) return;
        el.textContent = String(count);
        el.classList.toggle("is-alert", !!alert && count > 0);
    }

    function renderStats(model) {
        if (!statsEl) return;
        var stats = [
            {
                label: "Paid revenue",
                value: formatMoney(model.paidRevenue),
                sub: plural(model.paidCount, "paid invoice", "paid invoices"),
                accent: true
            },
            {
                label: "Outstanding",
                value: formatMoney(model.outstanding),
                sub: plural(model.sentCount, "sent invoice", "sent invoices") +
                    (model.overdueCount ? " · " + model.overdueCount + " overdue" : ""),
                accent: false
            },
            {
                label: "Open deals",
                value: formatMoney(model.openDealsValue),
                sub: plural(model.openDealsCount, "open deal", "open deals"),
                accent: false
            },
            {
                label: "Saved toward goals",
                value: formatMoney(model.goalSaved),
                sub: model.goalTotal > 0
                    ? "of " + formatMoney(model.goalTotal) + " in goals" + (model.goalExtra > 0 ? " · " + formatMoney(model.goalExtra) + " extra" : "")
                    : "No revenue goals yet",
                accent: true
            }
        ];

        statsEl.innerHTML = stats.map(function (s) {
            return '<div class="today-stat">' +
                '<span class="today-stat-label">' + esc(s.label) + '</span>' +
                '<span class="today-stat-value' + (s.accent ? " accent" : "") + '">' + esc(s.value) + '</span>' +
                '<span class="today-stat-sub">' + esc(s.sub) + '</span>' +
                '</div>';
        }).join("");
    }

    function renderTasks(model) {
        if (!tasksListEl) return;
        var hasOverdue = model.dueTasks.some(function (t) { return t.overdue; });
        setBadge("badge-tasks", model.dueTasks.length, hasOverdue);

        if (!model.dueTasks.length) {
            tasksListEl.innerHTML = '<p class="today-empty">No tasks due today. You are all caught up.</p>';
            return;
        }

        tasksListEl.innerHTML = model.dueTasks.map(function (t, index) {
            var id = "today-task-" + index;
            var bits = [];
            if (t.client) bits.push(t.client);
            if (t.overdue) {
                var late = dayDiff(t.dueDate, model.today);
                bits.push("Due " + formatShortDate(t.dueDate) + " · " + plural(late, "day", "days") + " late");
            } else {
                bits.push("Due today");
            }
            return '<div class="today-item">' +
                '<input class="today-check" type="checkbox" id="' + id + '" data-task-toggle="' + esc(t.id) + '" aria-label="Mark ' + esc(t.title) + ' as done">' +
                '<div class="today-item-main">' +
                '<label class="today-item-title" for="' + id + '">' + esc(t.title) + '</label>' +
                '<span class="today-item-meta">' + esc(bits.join(" · ")) + '</span>' +
                '</div>' +
                '<span class="today-pill' + (t.overdue ? " is-danger" : "") + '">' + (t.overdue ? "Overdue" : "Today") + '</span>' +
                '</div>';
        }).join("");
    }

    function renderInvoices(model) {
        if (!invoicesListEl) return;
        setBadge("badge-invoices", model.overdueInvoices.length, true);

        if (!model.overdueInvoices.length) {
            invoicesListEl.innerHTML = '<p class="today-empty">No overdue invoices. Every sent invoice is on time.</p>';
            return;
        }

        invoicesListEl.innerHTML = model.overdueInvoices.map(function (inv) {
            var late = dayDiff(inv.dueDate, model.today);
            var bits = [];
            if (inv.client) bits.push(inv.client);
            bits.push("Due " + formatShortDate(inv.dueDate));
            bits.push(plural(late, "day", "days") + " overdue");
            if (inv.paid > 0) bits.push(formatMoney(inv.paid) + " paid");
            return '<div class="today-item">' +
                '<div class="today-item-main">' +
                '<span class="today-item-title">' + esc(inv.number) + '</span>' +
                '<span class="today-item-meta">' + esc(bits.join(" · ")) + '</span>' +
                '</div>' +
                '<span class="today-item-amount">' + esc(formatMoney(inv.balance)) + '</span>' +
                '</div>';
        }).join("");
    }

    function renderProposals(model) {
        if (!proposalsListEl) return;
        var expiredCount = model.proposals.filter(function (p) {
            return parseDay(p.validUntil) && p.validUntil < model.today;
        }).length;
        setBadge("badge-proposals", model.proposals.length, expiredCount > 0);

        if (!model.proposals.length) {
            proposalsListEl.innerHTML = '<p class="today-empty">No proposals waiting for a reply.</p>';
            return;
        }

        proposalsListEl.innerHTML = model.proposals.map(function (p) {
            var expired = parseDay(p.validUntil) && p.validUntil < model.today;
            var bits = [];
            if (p.client) bits.push(p.client);
            if (p.validUntil) bits.push((expired ? "Expired " : "Valid until ") + formatShortDate(p.validUntil));
            else bits.push("No expiry date");
            return '<div class="today-item">' +
                '<div class="today-item-main">' +
                '<span class="today-item-title">' + esc(p.title) + '</span>' +
                '<span class="today-item-meta">' + esc(bits.join(" · ")) + '</span>' +
                '</div>' +
                (p.amount > 0 ? '<span class="today-item-amount">' + esc(formatMoney(p.amount)) + '</span>' : "") +
                (expired ? '<span class="today-pill is-danger">Expired</span>' : "") +
                '</div>';
        }).join("");
    }

    function renderDeals(model) {
        if (!dealsListEl) return;
        setBadge("badge-deals", model.staleDeals.length, true);

        if (!model.staleDeals.length) {
            dealsListEl.innerHTML = '<p class="today-empty">No stale deals. Follow-ups are up to date.</p>';
            return;
        }

        dealsListEl.innerHTML = model.staleDeals.map(function (deal) {
            var bits = [];
            if (deal.client) bits.push(deal.client);
            bits.push(STAGE_LABELS[deal.stage] || deal.stage);
            bits.push("No update for " + plural(deal.daysSince, "day", "days"));
            if (deal.nextStep) bits.push("Next: " + deal.nextStep);
            return '<div class="today-item">' +
                '<div class="today-item-main">' +
                '<span class="today-item-title">' + esc(deal.title) + '</span>' +
                '<span class="today-item-meta">' + esc(bits.join(" · ")) + '</span>' +
                '</div>' +
                (deal.value > 0 ? '<span class="today-item-amount">' + esc(formatMoney(deal.value)) + '</span>' : "") +
                '</div>';
        }).join("");
    }

    function renderLeads(model) {
        if (!leadsListEl) return;
        setBadge("badge-leads", model.newLeads.length, true);

        if (!model.newLeads.length) {
            leadsListEl.innerHTML = '<p class="today-empty">No new website leads right now.</p>';
            return;
        }

        leadsListEl.innerHTML = model.newLeads.map(function (lead) {
            var bits = [];
            if (lead.business) bits.push(lead.business);
            if (lead.pkg) bits.push(lead.pkg);
            if (lead.email) bits.push(lead.email);
            if (!lead.business && !lead.email && lead.phone) bits.push(lead.phone);
            if (lead.createdAt) {
                var d = toDate(lead.createdAt);
                if (d) {
                    try {
                        bits.push(d.toLocaleDateString("en-US", { month: "short", day: "numeric" }));
                    } catch (e) { /* ignore */ }
                }
            }
            return '<div class="today-item">' +
                '<div class="today-item-main">' +
                '<span class="today-item-title">' + esc(lead.name) + '</span>' +
                (bits.length ? '<span class="today-item-meta">' + esc(bits.join(" · ")) + '</span>' : "") +
                '</div>' +
                '<span class="today-pill is-green">New</span>' +
                '</div>';
        }).join("");
    }

    function renderToday() {
        var model = buildModel(authState.records, authState.goals);
        showBoardError(authState.loadError);
        renderStats(model);
        renderTasks(model);
        renderInvoices(model);
        renderProposals(model);
        renderDeals(model);
        renderLeads(model);
    }

    async function loadToday() {
        if (!authState.user || !authState.fb) return;
        var fb = authState.fb;
        var uid = authState.user.uid;
        var seq = ++loadSeq;
        setRefreshBusy(true);
        showBoardError("");

        try {
            var results = await Promise.all([
                fb.dbMod.getDocs(fb.dbMod.collection(fb.db, "clientHub", uid, "records")),
                fb.dbMod.getDoc(fb.dbMod.doc(fb.db, "revenue", uid))
            ]);

            if (seq !== loadSeq || !authState.user || authState.user.uid !== uid) return;

            var records = [];
            if (results[0] && typeof results[0].forEach === "function") {
                results[0].forEach(function (docSnap) {
                    if (!docSnap || typeof docSnap.data !== "function") return;
                    var raw = docSnap.data() || {};
                    if (!raw || typeof raw !== "object") return;
                    records.push(Object.assign({ id: docSnap.id }, raw));
                });
            }

            var goals = [];
            if (results[1] && typeof results[1].exists === "function" && results[1].exists()) {
                var revenueData = results[1].data() || {};
                if (Array.isArray(revenueData.goals)) goals = revenueData.goals;
            }

            authState.records = records;
            authState.goals = goals;
            authState.loadError = "";
            renderToday();
            showPanel("board");
        } catch (err) {
            if (seq !== loadSeq || !authState.user || authState.user.uid !== uid) return;
            console.warn("Today dashboard load failed:", err && err.code, err && err.message);
            var code = err && err.code ? String(err.code) : "";
            authState.loadError = (code.indexOf("permission-denied") !== -1 || code.indexOf("insufficient-permissions") !== -1)
                ? "Signed in, but Firestore blocked the dashboard data. Check your Firestore rules, then press Refresh."
                : "Could not load today's snapshot. Check your internet connection and press Refresh.";
            renderToday();
            showPanel("board");
        } finally {
            if (seq === loadSeq) setRefreshBusy(false);
        }
    }

    async function markTaskDone(id, checkbox) {
        if (!authState.user || !authState.fb || !id) return;
        var fb = authState.fb;
        var uid = authState.user.uid;
        showBoardError("");
        if (checkbox) checkbox.disabled = true;

        try {
            await fb.dbMod.setDoc(
                fb.dbMod.doc(fb.db, "clientHub", uid, "records", id),
                { done: true },
                { merge: true }
            );
            authState.records = authState.records.map(function (rec) {
                if (rec && rec.id === id && rec.kind === "task") {
                    return Object.assign({}, rec, { done: true });
                }
                return rec;
            });
            renderToday();
            showNotice("Task marked done.");
        } catch (err) {
            console.warn("Task update failed:", err && err.code, err && err.message);
            if (checkbox) {
                checkbox.checked = false;
                checkbox.disabled = false;
            }
            var code = err && err.code ? String(err.code) : "";
            showBoardError(code.indexOf("permission-denied") !== -1 || code.indexOf("insufficient-permissions") !== -1
                ? "Firestore blocked the task update. Check your Firestore rules, then try again."
                : "Could not mark the task done. Check your internet connection and try again.");
        }
    }

    function resetDashboard() {
        loadSeq++;
        authState.records = [];
        authState.goals = [];
        authState.loadError = "";
        showBoardError("");
        showNotice("");
        setRefreshBusy(false);
        if (statsEl) statsEl.innerHTML = "";
        [tasksListEl, invoicesListEl, proposalsListEl, dealsListEl, leadsListEl].forEach(function (el) {
            if (el) el.innerHTML = "";
        });
        setBadge("badge-tasks", 0, false);
        setBadge("badge-invoices", 0, false);
        setBadge("badge-proposals", 0, false);
        setBadge("badge-deals", 0, false);
        setBadge("badge-leads", 0, false);
    }

    function handleUser(user, fb) {
        if (!user) {
            authState.user = null;
            authState.fb = fb || authState.fb;
            resetDashboard();
            if (userChipEl) userChipEl.textContent = "";
            setLoginBusy(false);
            showPanel("signin");
            return;
        }

        authState.user = user;
        authState.fb = fb;
        if (userChipEl) userChipEl.textContent = user.email || "Signed in";
        setLoginBusy(false);
        setLoginStatus("");
        if (signOutBtn) signOutBtn.disabled = false;
        resetDashboard();
        showPanel("loading");
        if (passInput) passInput.value = "";
        loadToday();
    }

    async function startSignIn(event) {
        event.preventDefault();
        if (authState.busy) return;
        var email = emailInput ? emailInput.value.trim() : "";
        var pass = passInput ? passInput.value : "";

        if (!EMAIL_RE.test(email)) {
            setLoginStatus("Type a valid email address.", "error");
            if (emailInput) emailInput.focus();
            return;
        }
        if (!pass) {
            setLoginStatus("Type your password.", "error");
            if (passInput) passInput.focus();
            return;
        }

        setLoginStatus("Signing in…");
        setLoginBusy(true);

        try {
            var fb = await loadFirebase();
            authState.fb = fb;
            await fb.authMod.signInWithEmailAndPassword(fb.auth, email, pass);
            /* onAuthStateChanged takes over and loads the dashboard. */
        } catch (err) {
            console.warn("Today sign-in failed:", err && err.code);
            setLoginBusy(false);
            setLoginStatus(friendlyAuthError(err), "error");
        }
    }

    async function sendPasswordReset() {
        var email = emailInput ? emailInput.value.trim() : "";
        if (!EMAIL_RE.test(email)) {
            setLoginStatus("Type your email above first, then click Forgot your password.", "error");
            if (emailInput) emailInput.focus();
            return;
        }
        setLoginStatus("Sending reset email…");
        try {
            var fb = await loadFirebase();
            authState.fb = fb;
            await fb.authMod.sendPasswordResetEmail(fb.auth, email);
            setLoginStatus("If that email has an account, a reset link is on its way. Check your inbox and spam folder.", "ok");
        } catch (err) {
            var code = err && err.code ? err.code : "";
            if (code === "auth/user-not-found" || code === "auth/invalid-credential") {
                setLoginStatus("If that email has an account, a reset link is on its way. Check your inbox and spam folder.", "ok");
            } else if (code === "auth/invalid-email") {
                setLoginStatus("Type a valid email address.", "error");
            } else if (code === "auth/too-many-requests") {
                setLoginStatus("Too many tries. Wait a few minutes and try again.", "error");
            } else if (code === "auth/operation-not-allowed" || code === "auth/configuration-not-found" || code === "auth/unauthorized-domain") {
                setLoginStatus("Password reset is not turned on yet. Email " + HELPER_EMAIL + " for help.", "error");
            } else {
                setLoginStatus("Could not send the reset email. Check your internet connection and try again.", "error");
            }
        }
    }

    async function startSignOut() {
        if (!authState.fb || !authState.fb.authMod) {
            handleUser(null, authState.fb);
            return;
        }
        if (signOutBtn) signOutBtn.disabled = true;
        try {
            await authState.fb.authMod.signOut(authState.fb.auth);
        } catch (err) {
            if (signOutBtn) signOutBtn.disabled = false;
            showBoardError("Could not sign out right now. Try again.");
        }
        /* onAuthStateChanged clears the screen and shows sign-in. */
    }

    function initToday() {
        if (!loadingEl || !signinEl || !boardEl) return;

        if (loginForm) loginForm.addEventListener("submit", startSignIn);
        if (forgotBtn) forgotBtn.addEventListener("click", sendPasswordReset);
        if (refreshBtn) refreshBtn.addEventListener("click", function () { loadToday(); });
        if (signOutBtn) signOutBtn.addEventListener("click", startSignOut);

        if (tasksListEl) {
            tasksListEl.addEventListener("change", function (event) {
                var box = event.target.closest ? event.target.closest("input[data-task-toggle]") : null;
                if (!box) return;
                markTaskDone(box.getAttribute("data-task-toggle"), box);
            });
        }

        (async function () {
            try {
                var fb = await loadFirebase();
                authState.fb = fb;
                fb.authMod.onAuthStateChanged(fb.auth, function (user) {
                    handleUser(user, fb);
                });
            } catch (err) {
                console.warn("Firebase could not load on Control Center home:", err && err.message);
                showPanel("signin");
                setLoginStatus("Could not reach sign-in right now. Check your internet connection and reload the page.", "error");
            }
        })();
    }

    /* ---------- PWA ---------- */

    function registerServiceWorker() {
        if (!("serviceWorker" in navigator)) return;
        if (location.protocol !== "https:" && location.hostname !== "localhost" && location.hostname !== "127.0.0.1") return;
        window.addEventListener("load", function () {
            navigator.serviceWorker.register("sw.js").catch(function () {
                /* The dashboard works without the service worker. */
            });
        });
    }

    setCardOrder();
    updateGreeting();
    addCardSpotlight();
    initToday();
    registerServiceWorker();
})();
