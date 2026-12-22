/* Everglade Web Studio - Control Center */

(function () {
    'use strict';

    /* Greeting and date */
    function updateGreeting() {
        var greetingEl = document.getElementById('greeting');
        var dateEl = document.getElementById('today-date');
        var now = new Date();
        var hour = now.getHours();

        if (greetingEl) {
            var part = hour < 12 ? 'Good morning' : hour < 18 ? 'Good afternoon' : 'Good evening';
            greetingEl.textContent = part + ', Julian';
        }

        if (dateEl) {
            try {
                dateEl.textContent = now.toLocaleDateString('en-US', {
                    weekday: 'long',
                    month: 'long',
                    day: 'numeric'
                });
            } catch (e) {
                dateEl.textContent = '';
            }
        }
    }

    /* Stagger order for cards */
    function setCardOrder() {
        var cards = document.querySelectorAll('.tool-card');
        cards.forEach(function (card, index) {
            card.style.setProperty('--i', index);
        });
    }

    /* Spotlight that follows the cursor on each card */
    function addCardSpotlight() {
        var cards = document.querySelectorAll('.tool-card');
        cards.forEach(function (card) {
            card.addEventListener('pointermove', function (event) {
                var rect = card.getBoundingClientRect();
                card.style.setProperty('--mx', (event.clientX - rect.left) + 'px');
                card.style.setProperty('--my', (event.clientY - rect.top) + 'px');
            });
        });
    }

    /* Onboarding inbox (questionnaires saved by the questionnaire page on this device) */
    var ONBOARDING_KEY = 'ewsOnboardingSubmissions';
    var ANSWER_LABELS = {
        name: 'Name',
        email: 'Email',
        business: 'Business',
        business_description: 'What the business does',
        target_audience: 'Target audience',
        website_goal: 'Website goal',
        preferred_colors: 'Preferred colors',
        design_style: 'Design style',
        website_pages: 'Website pages',
        website_features: 'Special features',
        existing_assets: 'Existing assets',
        example_websites: 'Websites they like',
        additional_notes: 'Additional notes'
    };

    function makeNode(tag, className, text) {
        var node = document.createElement(tag);
        if (className) node.className = className;
        if (text !== undefined && text !== null) node.textContent = text;
        return node;
    }

    function readSavedSubmissions() {
        try {
            var list = JSON.parse(localStorage.getItem(ONBOARDING_KEY) || '[]');
            return Array.isArray(list) ? list : [];
        } catch (error) {
            return [];
        }
    }

    function writeSavedSubmissions(items) {
        try {
            localStorage.setItem(ONBOARDING_KEY, JSON.stringify(items));
            return true;
        } catch (error) {
            return false;
        }
    }

    function formatSavedWhen(value) {
        var date = value ? new Date(value) : null;
        if (!date || isNaN(date.getTime())) return '';
        return date.toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' });
    }

    function projectLinkFor(item) {
        var params = new URLSearchParams();
        params.set('new', '1');
        params.set('utm_source', 'control_center');
        params.set('utm_medium', 'inbox');
        params.set('client', item.name || '');
        params.set('email', item.email || '');
        var business = String(item.business || '').trim();
        var projectName = business
            ? business + ' — Website'
            : (item.name ? item.name + ' — Website' : 'New Website');
        params.set('project', projectName);
        return 'https://juk3p.github.io/project-tracker/index.html?' + params.toString();
    }

    var pendingDeleteIndex = -1;
    var dialogReturnFocus = null;

    function openDeleteDialog(index, label) {
        var overlay = document.getElementById('delete-dialog');
        if (!overlay) return;

        pendingDeleteIndex = index;
        dialogReturnFocus = document.activeElement;

        var nameEl = document.getElementById('delete-dialog-name');
        if (nameEl) nameEl.textContent = label || 'this questionnaire';

        var errorEl = document.getElementById('delete-dialog-error');
        if (errorEl) errorEl.hidden = true;

        overlay.hidden = false;
        document.body.classList.add('confirm-open');

        var cancelBtn = document.getElementById('delete-cancel');
        if (cancelBtn) cancelBtn.focus();
    }

    function closeDeleteDialog(restoreFocus) {
        var overlay = document.getElementById('delete-dialog');
        if (!overlay || overlay.hidden) return;

        overlay.hidden = true;
        document.body.classList.remove('confirm-open');
        pendingDeleteIndex = -1;

        if (restoreFocus && dialogReturnFocus && document.body.contains(dialogReturnFocus)) {
            dialogReturnFocus.focus();
        }
        dialogReturnFocus = null;
    }

    function confirmDeleteSubmission() {
        var list = readSavedSubmissions();
        var index = pendingDeleteIndex;

        if (index < 0 || index >= list.length) {
            closeDeleteDialog(true);
            return;
        }

        list.splice(index, 1);
        if (!writeSavedSubmissions(list)) {
            var errorEl = document.getElementById('delete-dialog-error');
            if (errorEl) errorEl.hidden = false;
            return;
        }

        closeDeleteDialog(false);
        renderOnboardingInbox();

        var title = document.getElementById('inbox-title');
        if (title) title.focus({ preventScroll: true });
    }

    function setupDeleteDialog() {
        var overlay = document.getElementById('delete-dialog');
        if (!overlay) return;

        var cancelBtn = document.getElementById('delete-cancel');
        var confirmBtn = document.getElementById('delete-confirm-btn');

        if (cancelBtn) {
            cancelBtn.addEventListener('click', function () {
                closeDeleteDialog(true);
            });
        }

        if (confirmBtn) {
            confirmBtn.addEventListener('click', confirmDeleteSubmission);
        }

        overlay.addEventListener('click', function (event) {
            if (event.target === overlay) closeDeleteDialog(true);
        });

        overlay.addEventListener('keydown', function (event) {
            if (overlay.hidden) return;

            if (event.key === 'Escape') {
                event.preventDefault();
                closeDeleteDialog(true);
                return;
            }

            if (event.key !== 'Tab') return;

            var focusable = Array.prototype.slice.call(
                overlay.querySelectorAll('button:not([disabled]), [href], [tabindex]:not([tabindex="-1"])')
            );
            if (!focusable.length) return;

            var first = focusable[0];
            var last = focusable[focusable.length - 1];

            if (event.shiftKey && document.activeElement === first) {
                event.preventDefault();
                last.focus();
            } else if (!event.shiftKey && document.activeElement === last) {
                event.preventDefault();
                first.focus();
            }
        });
    }

    function renderOnboardingInbox() {
        var list = document.getElementById('onboarding-inbox');
        if (!list) return;

        var entries = readSavedSubmissions().map(function (item, index) {
            return { item: item, index: index };
        }).filter(function (entry) {
            var item = entry.item;
            return item && (item.name || item.email || item.business);
        });

        var countEl = document.getElementById('inbox-count');
        if (countEl) countEl.textContent = entries.length + ' SAVED';

        list.textContent = '';

        if (!entries.length) {
            list.appendChild(makeNode('p', 'inbox-empty',
                'No questionnaires saved on this device yet. New submissions reach you by email from Formspree.'));
            return;
        }

        entries.slice(0, 10).forEach(function (entry) {
            var item = entry.item;
            var card = makeNode('article', 'inbox-card');

            var head = makeNode('div', 'inbox-card-head');
            var titleBox = makeNode('div');
            var who = [item.business, item.name].filter(Boolean).join(' — ') || 'Questionnaire';
            titleBox.appendChild(makeNode('h3', '', who));

            var metaBits = [];
            if (item.email) metaBits.push(item.email);
            var when = formatSavedWhen(item.submittedAt);
            if (when) metaBits.push(when);
            var source = item.source || 'direct';
            if (item.sourceDetail) source += ' / ' + item.sourceDetail;
            metaBits.push('From ' + source);
            titleBox.appendChild(makeNode('p', '', metaBits.join(' · ')));

            head.appendChild(titleBox);
            head.appendChild(makeNode('span', 'inbox-chip', 'Received'));
            card.appendChild(head);

            var details = document.createElement('details');
            details.className = 'inbox-details';
            var summary = document.createElement('summary');
            summary.textContent = 'View answers';
            details.appendChild(summary);

            var dl = makeNode('dl', 'inbox-answers');
            var shown = 0;
            Object.keys(ANSWER_LABELS).forEach(function (key) {
                var value = item.answers && item.answers[key] ? String(item.answers[key]) : '';
                if (!value) return;
                dl.appendChild(makeNode('dt', '', ANSWER_LABELS[key]));
                dl.appendChild(makeNode('dd', '', value));
                shown++;
            });
            details.appendChild(dl);
            if (!shown) {
                details.appendChild(makeNode('p', 'inbox-empty', 'No answers saved for this entry.'));
            }
            card.appendChild(details);

            var actions = makeNode('div', 'inbox-actions');
            var deleteBtn = makeNode('button', 'inbox-delete-btn', 'Delete');
            deleteBtn.type = 'button';
            deleteBtn.setAttribute('aria-label', 'Delete questionnaire for ' + who);
            deleteBtn.addEventListener('click', function () {
                openDeleteDialog(entry.index, who);
            });
            actions.appendChild(deleteBtn);

            var link = makeNode('a', 'inbox-project-link', 'Create Project →');
            link.href = projectLinkFor(item);
            actions.appendChild(link);
            card.appendChild(actions);

            list.appendChild(card);
        });
    }

    setCardOrder();
    updateGreeting();
    addCardSpotlight();
    setupDeleteDialog();
    renderOnboardingInbox();
})();
