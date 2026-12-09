(() => {
    'use strict';
    const header = document.querySelector('.app-header');
    if (header) {
        const updateHeaderHeight = () => document.documentElement.style.setProperty(
            '--app-header-height', `${header.getBoundingClientRect().height}px`);
        updateHeaderHeight();
        new ResizeObserver(updateHeaderHeight).observe(header);
    }

    // Filtering is a view preference only. It never changes KPI values or exports.
    const stationKey = 'ae-tracker.dashboard.station';
    const stationButtons = [...document.querySelectorAll('[data-station-btn]')];
    if (stationButtons.length && typeof window.filterStation === 'function') {
        const applyStation = window.filterStation;
        window.filterStation = function (requestedStation) {
            const station = stationButtons.some(button => button.dataset.stationBtn === requestedStation)
                ? requestedStation : 'all';
            applyStation(station);
            stationButtons.forEach(button => {
                button.setAttribute('aria-pressed', String(button.dataset.stationBtn === station));
            });
            document.querySelectorAll('[data-station-card]').forEach(card => {
                card.setAttribute('aria-pressed', String(card.dataset.stationCard === station));
            });
            const scope = document.getElementById('stationFilterStatus');
            if (scope) scope.textContent = station === 'all' ? 'Tables: All stations' : 'Tables: ' + station;
            try { sessionStorage.setItem(stationKey, station); } catch (_) { /* Storage may be disabled. */ }
        };
        let savedStation = 'all';
        try { savedStation = sessionStorage.getItem(stationKey) || 'all'; } catch (_) { /* Use default. */ }
        window.filterStation(savedStation);
    }

    document.querySelectorAll('[data-station-card]').forEach(card => {
        card.addEventListener('click', () => window.filterStation(card.dataset.stationCard));
        card.addEventListener('keydown', event => {
            if (event.key === 'Enter' || event.key === ' ') {
                event.preventDefault();
                card.click();
            }
        });
    });

    // Keep the existing sorting function and order; expose it to keyboard users.
    document.querySelectorAll('th.sort-header').forEach(header => {
        header.tabIndex = 0;
        header.setAttribute('aria-sort', 'none');
        header.addEventListener('keydown', event => {
            if (event.key === 'Enter' || event.key === ' ') {
                event.preventDefault();
                header.click();
            }
        });
        header.addEventListener('click', () => {
            const table = header.closest('table');
            table.querySelectorAll('th.sort-header').forEach(other => other.setAttribute('aria-sort', 'none'));
            header.setAttribute('aria-sort', table.dataset.sortDir === 'asc' ? 'ascending' : 'descending');
        });
    });

    // Give horizontal data tables a keyboard-accessible scroll surface.
    document.querySelectorAll('.table-responsive').forEach(container => {
        container.tabIndex = 0;
        container.setAttribute('role', 'region');
        const table = container.querySelector('table');
        const card = container.closest('.card');
        const heading = card && card.querySelector('.card-header');
        container.setAttribute('aria-label', table?.getAttribute('aria-label')
            || (heading ? heading.textContent.trim().replace(/\s+/g, ' ') : 'Scrollable data table'));
    });

    const period = document.getElementById('periodSelect');
    if (period) {
        const options = [...period.querySelectorAll('option')];
        const currentIndex = options.findIndex(option => option.value === period.value);
        const previous = document.getElementById('previousPeriod');
        const next = document.getElementById('nextPeriod');
        if (previous) previous.disabled = currentIndex < 0 || currentIndex === options.length - 1;
        if (next) next.disabled = currentIndex <= 0;
    }
})();
