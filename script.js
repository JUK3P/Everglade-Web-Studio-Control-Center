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

    function renderOnboardingInbox() {
        var list = document.getElementById('onboarding-inbox');
        if (!list) return;

        var items = readSavedSubmissions().filter(function (item) {
            return item && (item.name || item.email || item.business);
        });

        var countEl = document.getElementById('inbox-count');
        if (countEl) countEl.textContent = items.length + ' SAVED';

        list.textContent = '';

        if (!items.length) {
            list.appendChild(makeNode('p', 'inbox-empty',
                'No questionnaires saved on this device yet. New submissions reach you by email from Formspree.'));
            return;
        }

        items.slice(0, 10).forEach(function (item) {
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
    renderOnboardingInbox();
})();
