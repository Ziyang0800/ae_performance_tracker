(() => {
    'use strict';
    const header = document.querySelector('.app-header');
    if (header) {
        const updateHeaderHeight = () => document.documentElement.style.setProperty(
            '--app-header-height', `${header.getBoundingClientRect().height}px`);
        updateHeaderHeight();
        new ResizeObserver(updateHeaderHeight).observe(header);
        header.querySelectorAll('.nav-item.dropdown').forEach(menu => {
            const button=menu.querySelector('[data-bs-toggle="dropdown"]');
            let opening, closing;
            menu.addEventListener('pointerenter', event => {
                if (event.pointerType !== 'mouse') return;
                clearTimeout(closing);
                opening=setTimeout(() => {
                    header.querySelectorAll('.dropdown').forEach(other => {
                        if (other !== menu) bootstrap.Dropdown.getOrCreateInstance(other.querySelector('[data-bs-toggle="dropdown"]')).hide();
                    });
                    bootstrap.Dropdown.getOrCreateInstance(button).show();
                },120);
            });
            menu.addEventListener('pointerleave', event => {
                if (event.pointerType !== 'mouse') return;
                clearTimeout(opening);
                closing=setTimeout(() => {
                    if (!menu.matches(':focus-within')) bootstrap.Dropdown.getOrCreateInstance(button).hide();
                },240);
            });
            button.addEventListener('click',() => clearTimeout(opening));
            button.addEventListener('keydown',event => { if (event.key==='Escape') clearTimeout(opening); });
        });
    }

    const expiresAt = Number(document.querySelector('meta[name="access-expires"]')?.content || 0) * 1000;
    if (expiresAt) {
        const lockExpiredPage = () => { if (Date.now() >= expiresAt) location.replace('/login'); };
        const scheduleLock = () => {
            const remaining = expiresAt - Date.now();
            if (remaining <= 0) lockExpiredPage();
            else setTimeout(scheduleLock, Math.min(remaining, 2147483647));
        };
        scheduleLock();
        document.addEventListener('visibilitychange', lockExpiredPage);
    }
    document.querySelectorAll('[data-session-expiry]').forEach(element => {
        const date = new Date(Number(element.dataset.sessionExpiry) * 1000);
        element.dateTime = date.toISOString();
        element.textContent = new Intl.DateTimeFormat(undefined, {dateStyle:'medium', timeStyle:'short'}).format(date);
    });
    document.addEventListener('workspace-tab-changed', event => {
        const labels = {staff:'Staff roster',timeline:'Employment timeline',stations:'Stations & groups',kpi:'KPI targets',display:'Display preferences',muted:'Muted technicians'};
        const view = event.detail;
        document.getElementById('workspacePage').textContent = labels[view];
        const section = view === 'display' ? 'Settings' : 'Team';
        document.getElementById('workspaceSection').textContent = section;
        document.querySelectorAll('[data-nav-section]').forEach(menu => {
            menu.querySelector('button').classList.toggle('active',menu.dataset.navSection === section);
            menu.querySelectorAll('a').forEach(link => {
                const current = new URL(link.href).searchParams.get('view') === view;
                link.classList.toggle('active', current);
                if (current) link.setAttribute('aria-current','page'); else link.removeAttribute('aria-current');
            });
        });
    });
    const csrf = document.querySelector('meta[name="csrf-token"]')?.content;
    if (csrf) {
        document.querySelectorAll('form').forEach(form => {
            if (form.method.toUpperCase() === 'POST' && !form.querySelector('input[name="_csrf"]')) {
                const input = document.createElement('input');
                input.type = 'hidden'; input.name = '_csrf'; input.value = csrf; form.append(input);
            }
        });
        const originalFetch = window.fetch.bind(window);
        window.fetch = (input, options = {}) => {
            const method = (options.method || (input instanceof Request ? input.method : 'GET')).toUpperCase();
            const url = new URL(input instanceof Request ? input.url : input, location.href);
            if (url.origin === location.origin && !['GET','HEAD','OPTIONS'].includes(method)) {
                const headers = new Headers(options.headers || (input instanceof Request ? input.headers : undefined));
                headers.set('X-CSRF-Token', csrf);
                options = {...options, headers};
            }
            return originalFetch(input, options);
        };
        document.querySelectorAll('[data-post-action]').forEach(button => button.addEventListener('click', () => {
            const form = document.createElement('form'); form.method = 'POST'; form.action = button.dataset.postAction;
            const input = document.createElement('input'); input.type = 'hidden'; input.name = '_csrf'; input.value = csrf;
            form.append(input); document.body.append(form); form.submit();
        }));
    }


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

    const density = document.getElementById('tableDensity');
    if (density) {
        try {
            if (localStorage.getItem('tracker.tableDensity') === 'compact') density.value = 'compact';
        } catch (_) { /* Browser storage may be disabled. */ }
        document.documentElement.dataset.density = density.value;
        density.addEventListener('change', () => {
            document.documentElement.dataset.density = density.value;
            try { localStorage.setItem('tracker.tableDensity', density.value); } catch (_) {}
        });
    }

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
