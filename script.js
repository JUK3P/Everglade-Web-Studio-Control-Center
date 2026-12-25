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

    setCardOrder();
    updateGreeting();
    addCardSpotlight();
})();
