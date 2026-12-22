/* Everglade Web Studio - Money Goals */

(function () {
    'use strict';

    var STORAGE_KEY = 'evergladeMoneyGoals';
    var MAX_AMOUNT = 1000000000;

    var listEl = document.getElementById('goals-list');
    var emptyEl = document.getElementById('goals-empty');
    var countEl = document.getElementById('goal-count');
    var totalEl = document.getElementById('goal-total');
    var formEl = document.getElementById('goal-form');
    var nameInput = document.getElementById('goal-name');
    var amountInput = document.getElementById('goal-amount');
    var errorEl = document.getElementById('form-error');

    var goals = loadGoals();
    var editingId = null;

    /* Storage */

    function loadGoals() {
        try {
            var raw = JSON.parse(localStorage.getItem(STORAGE_KEY) || '[]');
            if (!Array.isArray(raw)) return [];
            return raw
                .filter(function (item) {
                    return item && typeof item === 'object';
                })
                .map(function (item) {
                    return {
                        id: String(item.id || makeId()),
                        name: String(item.name || '').slice(0, 60),
                        amount: Number(item.amount)
                    };
                })
                .filter(function (item) {
                    return item.name && isFinite(item.amount) && item.amount > 0;
                });
        } catch (e) {
            return [];
        }
    }

    function saveGoals() {
        try {
            localStorage.setItem(STORAGE_KEY, JSON.stringify(goals));
        } catch (e) {
            showError(errorEl, 'Could not save on this browser. Check your browser settings.');
        }
    }

    /* Helpers */

    function makeId() {
        return Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 8);
    }

    function parseAmount(value) {
        var n = Number(String(value).replace(/[$,\s]/g, ''));
        if (!isFinite(n) || n <= 0 || n > MAX_AMOUNT) return null;
        return Math.round(n * 100) / 100;
    }

    function formatMoney(amount) {
        var whole = Math.abs(amount - Math.round(amount)) < 0.005;
        try {
            return new Intl.NumberFormat('en-US', {
                style: 'currency',
                currency: 'USD',
                minimumFractionDigits: whole ? 0 : 2,
                maximumFractionDigits: whole ? 0 : 2
            }).format(amount);
        } catch (e) {
            return '$' + (whole ? String(Math.round(amount)) : amount.toFixed(2));
        }
    }

    function showError(el, message) {
        if (!el) return;
        el.textContent = message;
        el.hidden = !message;
    }

    function validate(name, amount) {
        var cleanName = String(name || '').trim();
        if (!cleanName) return { error: 'Enter a goal name.' };
        var cleanAmount = parseAmount(amount);
        if (cleanAmount === null) return { error: 'Enter an amount above $0.' };
        return { name: cleanName.slice(0, 60), amount: cleanAmount };
    }

    /* Render */

    function renderSummary() {
        var count = goals.length;
        countEl.textContent = count === 0 ? '0 goals' : count === 1 ? '1 goal' : count + ' goals';

        if (count === 0) {
            totalEl.textContent = '';
            totalEl.hidden = true;
            return;
        }

        var total = goals.reduce(function (sum, goal) {
            return sum + goal.amount;
        }, 0);

        totalEl.textContent = 'Total: ' + formatMoney(Math.round(total * 100) / 100);
        totalEl.hidden = false;
    }

    function render() {
        listEl.textContent = '';
        emptyEl.hidden = goals.length > 0;

        goals.forEach(function (goal) {
            listEl.appendChild(goal.id === editingId ? buildEditItem(goal) : buildViewItem(goal));
        });

        renderSummary();
    }

    function buildViewItem(goal) {
        var li = document.createElement('li');
        li.className = 'goal-card';
        li.setAttribute('data-id', goal.id);

        var main = document.createElement('div');
        main.className = 'goal-main';

        var name = document.createElement('h3');
        name.className = 'goal-name';
        name.textContent = goal.name;

        var amount = document.createElement('span');
        amount.className = 'goal-amount';
        amount.textContent = formatMoney(goal.amount);

        main.appendChild(name);
        main.appendChild(amount);

        var actions = document.createElement('div');
        actions.className = 'goal-actions';

        var editBtn = document.createElement('button');
        editBtn.type = 'button';
        editBtn.className = 'goal-btn';
        editBtn.setAttribute('data-action', 'edit');
        editBtn.textContent = 'Edit';
        editBtn.setAttribute('aria-label', 'Edit ' + goal.name);

        var deleteBtn = document.createElement('button');
        deleteBtn.type = 'button';
        deleteBtn.className = 'goal-btn goal-btn-danger';
        deleteBtn.setAttribute('data-action', 'delete');
        deleteBtn.textContent = 'Delete';
        deleteBtn.setAttribute('aria-label', 'Delete ' + goal.name);

        actions.appendChild(editBtn);
        actions.appendChild(deleteBtn);

        li.appendChild(main);
        li.appendChild(actions);

        return li;
    }

    function buildEditItem(goal) {
        var li = document.createElement('li');
        li.className = 'goal-card is-editing';
        li.setAttribute('data-id', goal.id);

        var form = document.createElement('form');
        form.className = 'goal-edit-form';
        form.setAttribute('novalidate', '');

        var nameField = document.createElement('div');
        nameField.className = 'field';

        var nameLabel = document.createElement('label');
        nameLabel.textContent = 'Goal name';
        nameLabel.setAttribute('for', 'edit-name-' + goal.id);

        var nameInputEdit = document.createElement('input');
        nameInputEdit.type = 'text';
        nameInputEdit.id = 'edit-name-' + goal.id;
        nameInputEdit.className = 'edit-name';
        nameInputEdit.maxLength = 60;
        nameInputEdit.autocomplete = 'off';
        nameInputEdit.value = goal.name;

        nameField.appendChild(nameLabel);
        nameField.appendChild(nameInputEdit);

        var amountField = document.createElement('div');
        amountField.className = 'field';

        var amountLabel = document.createElement('label');
        amountLabel.textContent = 'Amount (USD)';
        amountLabel.setAttribute('for', 'edit-amount-' + goal.id);

        var amountInputEdit = document.createElement('input');
        amountInputEdit.type = 'number';
        amountInputEdit.id = 'edit-amount-' + goal.id;
        amountInputEdit.className = 'edit-amount';
        amountInputEdit.inputMode = 'decimal';
        amountInputEdit.min = '0.01';
        amountInputEdit.step = '0.01';
        amountInputEdit.value = String(goal.amount);

        amountField.appendChild(amountLabel);
        amountField.appendChild(amountInputEdit);

        var saveBtn = document.createElement('button');
        saveBtn.type = 'submit';
        saveBtn.className = 'btn-primary btn-small';
        saveBtn.textContent = 'Save';

        var cancelBtn = document.createElement('button');
        cancelBtn.type = 'button';
        cancelBtn.className = 'goal-btn btn-cancel';
        cancelBtn.setAttribute('data-action', 'cancel');
        cancelBtn.textContent = 'Cancel';

        var error = document.createElement('p');
        error.className = 'form-error goal-edit-error';
        error.setAttribute('role', 'alert');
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
        var input = listEl.querySelector('.is-editing .edit-name');
        if (input) {
            input.focus();
            input.select();
        }
    }

    /* Actions */

    function addGoal(event) {
        event.preventDefault();
        showError(errorEl, '');

        var result = validate(nameInput.value, amountInput.value);
        if (result.error) {
            showError(errorEl, result.error);
            return;
        }

        goals.push({ id: makeId(), name: result.name, amount: result.amount });
        saveGoals();
        editingId = null;
        render();

        formEl.reset();
        nameInput.focus();
    }

    function startEdit(id) {
        editingId = id;
        showError(errorEl, '');
        render();
        focusEditInput();
    }

    function cancelEdit() {
        editingId = null;
        render();
    }

    function saveEdit(id, form) {
        var goal = goals.find(function (item) {
            return item.id === id;
        });
        if (!goal) return;

        var error = form.querySelector('.goal-edit-error');
        var nameField = form.querySelector('.edit-name');
        var amountField = form.querySelector('.edit-amount');

        var result = validate(nameField.value, amountField.value);
        if (result.error) {
            showError(error, result.error);
            return;
        }

        goal.name = result.name;
        goal.amount = result.amount;
        saveGoals();
        editingId = null;
        render();
    }

    function deleteGoal(id) {
        var goal = goals.find(function (item) {
            return item.id === id;
        });
        if (!goal) return;

        if (!window.confirm('Delete "' + goal.name + '"?')) return;

        goals = goals.filter(function (item) {
            return item.id !== id;
        });
        if (editingId === id) editingId = null;
        saveGoals();
        render();
    }

    /* Events */

    formEl.addEventListener('submit', addGoal);

    formEl.addEventListener('input', function () {
        showError(errorEl, '');
    });

    listEl.addEventListener('click', function (event) {
        var button = event.target.closest('[data-action]');
        if (!button) return;

        var card = button.closest('.goal-card');
        if (!card) return;
        var id = card.getAttribute('data-id');
        var action = button.getAttribute('data-action');

        if (action === 'edit') startEdit(id);
        else if (action === 'delete') deleteGoal(id);
        else if (action === 'cancel') cancelEdit();
    });

    listEl.addEventListener('submit', function (event) {
        var form = event.target.closest('.goal-edit-form');
        if (!form) return;
        event.preventDefault();
        var card = form.closest('.goal-card');
        if (!card) return;
        saveEdit(card.getAttribute('data-id'), form);
    });

    listEl.addEventListener('input', function (event) {
        var form = event.target.closest('.goal-edit-form');
        if (!form) return;
        showError(form.querySelector('.goal-edit-error'), '');
    });

    listEl.addEventListener('keydown', function (event) {
        if (event.key !== 'Escape') return;
        if (!event.target.closest('.goal-edit-form')) return;
        cancelEdit();
    });

    render();
})();
