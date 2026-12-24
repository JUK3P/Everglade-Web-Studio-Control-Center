/* Everglade Web Studio - Client Hub
   Local CRM for clients, deals, proposals, invoices, and notes.
   All records stay in this browser on this device (localStorage). */

(function () {
    'use strict';

    var STORAGE_KEY = 'ewsClientHub';
    var EMAIL_RE = /^\S+@\S+\.\S+$/;
    var DATE_RE = /^\d{4}-\d{2}-\d{2}$/;
    var MAX_MONEY = 1000000000;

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

    var data = loadData();
    var editing = null;
    var confirmCb = null;
    var drawerClientId = null;
    var drawerReturnFocus = null;
    var clientQuery = '';
    var dragDealId = null;
    var dragScrollRaf = 0;
    var dragScrollDir = 0;
    var toastTimer = null;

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

    function loadData() {
        var raw = null;
        try {
            raw = JSON.parse(localStorage.getItem(STORAGE_KEY) || 'null');
        } catch (e) {
            raw = null;
        }
        return normalizeData(raw);
    }

    function save() {
        try {
            localStorage.setItem(STORAGE_KEY, JSON.stringify(data));
            return true;
        } catch (e) {
            toast('Could not save on this device. Check that your browser allows storage.', true);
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

    function upsertRecord(type, rec) {
        var list = data[TYPE_INFO[type].collection];
        for (var i = 0; i < list.length; i++) {
            if (list[i].id === rec.id) {
                list[i] = rec;
                return save();
            }
        }
        list.push(rec);
        return save();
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

    function renderAll() {
        renderChips();
        renderOverview();
        renderBoard();
        renderClients();
        renderProposals();
        renderInvoices();
        renderNotes();
        if (drawerClientId) renderDrawer();
    }

    /* ---------- client drawer ---------- */

    function openDrawer(id) {
        var client = clientById(id);
        if (!client) return;
        drawerClientId = id;
        drawerReturnFocus = document.activeElement;
        renderDrawer();
        $('client-drawer').hidden = false;
        document.body.classList.add('ch-drawer-open');
        var panel = $('drawer-panel');
        if (panel) panel.focus();
    }

    function closeDrawer() {
        if (!drawerClientId) return;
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

        /* deals */
        html += '<div class="ch-drawer-section"><h3>Deals <span class="ch-tag">' + deals.length + '</span></h3><div class="ch-mini-list">';
        if (!deals.length) {
            html += '<p class="ch-mini-empty">No deals for this client yet.</p>';
        } else {
            deals.forEach(function (d) {
                var bits = [labelFor(STAGES, d.stage, 'Lead')];
                if (d.nextStep) bits.push('Next: ' + d.nextStep);
                html += '<div class="ch-mini is-click" data-action="edit" data-type="deal" data-id="' + esc(d.id) + '">' +
                    '<div class="ch-mini-body"><strong>' + esc(d.title) + '</strong><small>' + esc(bits.join(' · ')) + '</small></div>' +
                    '<span class="ch-mini-val">' + esc(formatMoney(d.value)) + '</span></div>';
            });
        }
        html += '</div></div>';

        /* proposals */
        html += '<div class="ch-drawer-section"><h3>Proposals <span class="ch-tag">' + proposals.length + '</span></h3><div class="ch-mini-list">';
        if (!proposals.length) {
            html += '<p class="ch-mini-empty">No proposals for this client yet.</p>';
        } else {
            proposals.forEach(function (p) {
                html += '<div class="ch-mini is-click" data-action="edit" data-type="proposal" data-id="' + esc(p.id) + '">' +
                    '<div class="ch-mini-body"><strong>' + esc(p.title) + '</strong><small>' + esc(labelFor(PROPOSAL_STATUS, p.status, 'Draft')) +
                    (isDateStr(p.validUntil) ? ' · Valid until ' + esc(formatDate(p.validUntil)) : '') + '</small></div>' +
                    '<span class="ch-mini-val">' + esc(formatMoney(p.amount)) + '</span></div>';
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
                    '<span class="ch-mini-val">' + esc(formatMoney(inv.amount)) + '</span></div>';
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

    function buildRecord(type, raw, existing) {
        var rec = existing ? Object.assign({}, existing) : { id: makeId(), createdAt: new Date().toISOString() };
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
            rec.clientId = clientById(raw.clientId) ? raw.clientId : '';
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
            rec.clientId = clientById(raw.clientId) ? raw.clientId : '';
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
            rec.clientId = clientById(raw.clientId) ? raw.clientId : '';
            rec.amount = value;
            rec.status = validChoice(INVOICE_STATUS, raw.status, 'draft');
            rec.issued = isDateStr(raw.issued) ? raw.issued : '';
            rec.dueDate = isDateStr(raw.dueDate) ? raw.dueDate : '';
            rec.notes = (raw.notes || '').slice(0, 2000);
            rec.updatedAt = new Date().toISOString();
        } else if (type === 'note') {
            if (!raw.text) return { error: 'Write the note first.' };
            rec.clientId = clientById(raw.clientId) ? raw.clientId : '';
            rec.type = validChoice(NOTE_TYPES, raw.type, 'note');
            rec.text = raw.text.slice(0, 4000);
        } else {
            return { error: 'Unknown record type.' };
        }

        return { record: rec };
    }

    function submitRecordForm(event) {
        event.preventDefault();
        if (!editing) return;

        var type = editing.type;
        var id = editing.id;
        var modal = $('record-modal');
        var errEl = $('record-error');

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

        if (!upsertRecord(type, result.record)) return;

        var noun = TYPE_INFO[type].noun;
        modal.close();
        renderAll();
        toast(capitalize(noun) + (existing ? ' updated.' : ' added.'));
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

    function deleteRecord(type, id) {
        var info = TYPE_INFO[type];
        if (!info) return;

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

        if (save()) {
            renderAll();
            toast(capitalize(info.noun) + ' deleted.');
        }
    }

    /* ---------- deal stage and invoice actions ---------- */

    function moveDeal(id, stage) {
        var deal = findRec('deal', id);
        if (!deal || !TYPE_INFO.deal || !validChoice(STAGES, stage, '')) return;
        if (deal.stage === stage) return;
        deal.stage = stage;
        deal.updatedAt = new Date().toISOString();
        if (save()) {
            renderAll();
            toast('Deal moved to ' + labelFor(STAGES, stage, stage) + '.');
        }
    }

    function markInvoicePaid(id) {
        var inv = findRec('invoice', id);
        if (!inv || inv.status === 'paid') return;
        inv.status = 'paid';
        inv.updatedAt = new Date().toISOString();
        if (save()) {
            renderAll();
            toast(inv.number + ' marked as paid.');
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
                text: 'This replaces the clients, deals, proposals, invoices, and notes saved in this browser with the backup file. You cannot undo this.',
                okLabel: 'Import backup',
                danger: false,
                onOk: function () {
                    var previous = data;
                    var next = normalizeData(parsed);
                    var stored = false;
                    try {
                        localStorage.setItem(STORAGE_KEY, JSON.stringify(next));
                        stored = true;
                    } catch (e) {
                        stored = false;
                    }
                    if (!stored) {
                        data = previous;
                        toast('Could not import the backup. This browser storage may be full.', true);
                        return;
                    }
                    data = next;
                    closeDrawer();
                    renderAll();
                    toast('Backup imported.');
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
            if (event.target.id !== 'drawer-note-form') return;
            event.preventDefault();
            addDrawerNote(event.target);
        });

        var initial = String(location.hash || '').replace('#', '');
        setView(VIEWS.indexOf(initial) !== -1 ? initial : 'overview');
        renderAll();
    }

    function addDrawerNote(form) {
        if (!drawerClientId) return;
        var textEl = form.elements.text;
        var typeEl = form.elements.type;
        var text = String(textEl && textEl.value || '').trim();
        if (!text) {
            toast('Write the note first.', true);
            if (textEl) textEl.focus();
            return;
        }
        data.notes.push({
            id: makeId(),
            createdAt: new Date().toISOString(),
            clientId: drawerClientId,
            type: validChoice(NOTE_TYPES, typeEl ? typeEl.value : 'note', 'note'),
            text: text.slice(0, 4000)
        });
        if (save()) {
            renderAll();
            toast('Note added.');
            var field = $('drawer-note-text');
            if (field) field.focus();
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
