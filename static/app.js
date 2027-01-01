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

    const motion = window.matchMedia('(prefers-reduced-motion: reduce)');
    const back = document.getElementById('backToTop');
    if (back) {
        const update = () => { back.hidden = window.scrollY < window.innerHeight; };
        window.addEventListener('scroll', update, {passive:true});
        window.addEventListener('resize', update);
        back.onclick = () => {
            document.getElementById('mainContent').focus({preventScroll:true});
            window.scrollTo({top:0, behavior:motion.matches ? 'instant' : 'smooth'});
        };
        update();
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
        element.textContent = new Intl.DateTimeFormat('en-GB', {dateStyle:'medium', timeStyle:'short',timeZone:'Asia/Kuala_Lumpur'}).format(date) + ' MYT';
    });
    document.addEventListener('workspace-tab-changed', event => {
        const labels = {staff:'Staff roster',timeline:'Employment timeline',stations:'Stations & groups',kpi:'KPI targets',display:'Display preferences',muted:'Muted technicians'};
        const view = event.detail;
        document.getElementById('workspacePage').textContent = labels[view];
        document.title = labels[view] + ' · AE Tracker';
        const section = ['display','kpi'].includes(view) ? 'Settings' : 'Team';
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

    // Tabbed reports use the page scrollbar. Allow for wrapped filters on smaller laptops.
    const tabs = document.querySelector('.report-links');
    if (tabs) {
        new ResizeObserver(() => document.documentElement.style.setProperty('--tabs-height',
            Math.ceil(tabs.getBoundingClientRect().height) + 'px')).observe(tabs);
    }
    const toolbar = document.querySelector('.desktop-toolbar');
    if (toolbar && document.querySelector('[data-panel], [data-award-panel]')) {
        const measure = () => document.documentElement.style.setProperty(
            '--report-toolbar-height', `${Math.ceil(toolbar.getBoundingClientRect().height)}px`);
        measure();
        new ResizeObserver(measure).observe(toolbar);
    }

    // Only scrollable containers need an additional keyboard stop.
    document.querySelectorAll('.table-responsive').forEach(container => {
        if (container.closest('[data-panel]')) return;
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
        const currentIndex = options.findIndex(option => option.defaultSelected);
        const previous = document.getElementById('previousPeriod');
        const next = document.getElementById('nextPeriod');
        previous.disabled = currentIndex < 0 || currentIndex === options.length - 1;
        next.disabled = currentIndex <= 0;
        function selectMonth(index) {
            const closing = document.querySelector('.close-checks form');
            if (closing && (closing.querySelector('input:checked') || closing.querySelector('textarea').value.trim()) &&
                !window.confirm('Changing month discards your unsaved closing checks and note. Continue?')) {
                period.selectedIndex = currentIndex;
                return;
            }
            period.selectedIndex = index;
            period.form.requestSubmit();
        }
        previous.onclick = () => selectMonth(currentIndex + 1);
        next.onclick = () => selectMonth(currentIndex - 1);
        period.onchange = () => selectMonth(period.selectedIndex);
        window.addEventListener('pageshow', () => { period.selectedIndex = currentIndex; });
    }
})();

(() => {
    const bar = document.getElementById('pageProgress');
    let timer, fallback;
    function resetProgress() {
        clearTimeout(timer);
        clearTimeout(fallback);
        bar.hidden = true;
    }
    function navigating(event, url, target) {
        if (event.defaultPrevented || (target && target !== '_self') || url.origin !== location.origin ||
            /\/(export|download)(_|\/|$)/.test(url.pathname)) return;
        resetProgress();
        timer = setTimeout(() => { bar.hidden = false; }, 220);
        fallback = setTimeout(resetProgress, 30000);
    }
    window.addEventListener('click', e => {
        const link = e.target.closest('a[href]');
        if (!link || link.hasAttribute('download') || e.button || e.ctrlKey || e.metaKey || e.shiftKey || e.altKey) return;
        const url = new URL(link.href);
        if (url.pathname === location.pathname && url.search === location.search && link.href.includes('#')) return;
        navigating(e, url, link.target);
    });
    window.addEventListener('submit', e => navigating(e, new URL(e.submitter?.formAction && e.submitter.hasAttribute('formaction')
        ? e.submitter.formAction : e.target.action), e.submitter?.formTarget || e.target.target));
    window.addEventListener('pageshow', resetProgress);
    document.querySelectorAll('.desk-notice').forEach(el => {
        setTimeout(() => { if (!el.matches(':hover,:focus-within')) el.remove(); }, 6500);
    });

    const selector = document.getElementById('historySelect');
    if (selector) {
        const picker = selector.querySelector('select[name="target"]');
        const search = selector.querySelector('#findProfile');
        const original = [...picker.options];
        const current = picker.dataset.applied;
        const open = document.getElementById('openProfile');
        const reset = document.getElementById('resetHistory');
        const profilePending = document.getElementById('profilePending');
        const rangePending = document.getElementById('rangePending');
        const custom = document.getElementById('customRange');
        const [start,end] = custom.querySelectorAll('input');
        const menu = document.querySelector('.history-toolbar .report-export');
        const actions = document.querySelectorAll('[data-profile-action]');
        const departed = document.getElementById('resignedToggle');
        const mode = selector.elements.mode;
        const span = selector.elements.span;
        const appliedSpan = span.value;
        function datesChanged() {
            return !custom.hidden && (start.value !== start.defaultValue || end.value !== end.defaultValue);
        }
        function refresh() {
            selector.querySelectorAll('[data-step]').forEach(button => {
                const index = picker.selectedIndex + Number(button.dataset.step);
                button.disabled = !picker.options[index];
            });
            end.min = start.value;
            const searching = !!search.value.trim();
            const pending = searching || (!!picker.value && picker.value !== current);
            const noMatch = searching && !picker.value;
            search.setCustomValidity(noMatch ? 'Clear the search or choose a matching profile.' : '');
            open.hidden = !pending;
            open.disabled = noMatch;
            profilePending.hidden = !pending;
            profilePending.textContent = noMatch ? 'No matching profiles.' : 'Open a profile or press Enter to update results.';
            rangePending.hidden = !datesChanged();
            const dirty = pending || !rangePending.hidden;
            reset.hidden = !dirty;
            menu.inert = dirty;
            menu.querySelector('button').disabled = dirty;
            actions.forEach(action => {
                action.inert = dirty;
                if (action.matches('button')) action.disabled = dirty;
            });
        }
        selector.querySelectorAll('[data-step]').forEach(btn => btn.onclick = () => {
            picker.selectedIndex += Number(btn.dataset.step);
            refresh();
            selector.requestSubmit();
        });
        function filterProfiles() {
            const term = search.value.trim().toLowerCase();
            const matches = original.filter(o => o.text.toLowerCase().includes(term));
            picker.replaceChildren(...matches);
            if (!matches.length) {
                picker.add(new Option('No matching profiles', ''));
                picker.options[0].disabled = true;
            } else picker.value = matches.some(o => o.value === current) ? current : matches[0].value;
            refresh();
        }
        search.oninput = filterProfiles;
        search.addEventListener('keydown', event => {
            if (event.key === 'Enter') {
                event.preventDefault();
                if (picker.value) selector.requestSubmit();
            }
        });
        picker.onchange = () => {
            refresh();
            selector.requestSubmit();
        };
        function showCustom(show) {
            custom.hidden = !show;
            start.disabled = end.disabled = !show;
        }
        function restoreSelection() {
            selector.reset();
            span.value = appliedSpan;
            showCustom(appliedSpan === 'custom');
            filterProfiles();
        }
        reset.onclick = () => {
            restoreSelection();
            search.focus();
        };
        mode.onchange = () => {
            search.value = '';
            filterProfiles();
            if (selector.reportValidity()) selector.requestSubmit();
            else mode.value = mode.querySelector('[selected]').value;
        };
        if (departed) departed.onchange = () => {
            if (selector.reportValidity()) selector.requestSubmit();
            else departed.checked = departed.defaultChecked;
        };
        // A profile from the old list may be unavailable in the new view.
        selector.addEventListener('formdata', event => {
            const hideCurrent = departed && !departed.checked && picker.selectedOptions[0]?.hasAttribute('data-departed');
            if (!mode.selectedOptions[0].defaultSelected || hideCurrent) event.formData.delete('target');
        });
        start.oninput = end.oninput = refresh;
        document.querySelectorAll('[data-range]').forEach(button => button.onclick = () => {
            if (!search.reportValidity()) return;
            showCustom(button.dataset.range === 'custom');
            if (custom.hidden) {
                span.value = button.dataset.range;
                selector.requestSubmit();
            } else start.focus();
        });
        selector.addEventListener('submit', e => {
            if (datesChanged() || e.submitter?.closest('#customRange')) span.value = 'custom';
        });
        window.addEventListener('pageshow', event => {
            if (event.persisted) restoreSelection();
            else if (search.value) filterProfiles();
            else refresh();
        });
        refresh();
    }

    const queue = document.querySelector('[data-queue]');
    if (queue) queue.onclick = () => document.querySelector('[data-award-view=queue]').click();
    const toggle = document.getElementById('toggleChecks');
    if (toggle) toggle.onclick = () => {
        const panel = document.getElementById('dashboardChecks');
        panel.hidden = !panel.hidden;
        toggle.setAttribute('aria-expanded',String(!panel.hidden));
        if (!panel.hidden) panel.scrollIntoView({block:'nearest'});
    };
    const panels = [...document.querySelectorAll('[data-panel]')];
    if (!panels.length) return;
    let chartLoad;
    const trends = document.querySelector('[data-panel="trends"],[data-panel="performance-trends"]');
    function loadCharts() {
        if (!trends || !window.startReportCharts) return Promise.resolve();
        if (chartLoad) return chartLoad;
        const status = document.createElement('p');
        status.setAttribute('role','status');
        status.textContent = 'Loading charts…';
        status.className = 'report-loading';
        trends.prepend(status);
        chartLoad = new Promise((resolve, reject) => {
            const script = document.createElement('script');
            script.src = 'https://cdn.jsdelivr.net/npm/chart.js';
            script.onload = resolve;
            script.onerror = reject;
            document.head.append(script);
        }).then(() => {
            const defaults = Chart.defaults;
            const reduced = window.matchMedia('(prefers-reduced-motion: reduce)');
            defaults.animation.duration = reduced.matches ? 0 : 180;
            defaults.interaction.mode = 'index';
            defaults.interaction.intersect = false;
            defaults.plugins.tooltip.backgroundColor = '#132e4b';
            defaults.plugins.tooltip.padding = 10;
            defaults.plugins.tooltip.displayColors = true;
            defaults.plugins.tooltip.callbacks.label = context => {
                const {label, yAxisID} = context.dataset;
                const unit = yAxisID === 'y_qual' ? '%' : '';
                return (label || 'Value') + '  ' + context.formattedValue + unit;
            };
            defaults.plugins.legend.labels.color = '#35516e';
            defaults.color = '#526a83';
            defaults.borderColor = '#e3eaf1';
            Chart.register({id:'trackerTheme',beforeUpdate(chart) {
                const dark = document.documentElement.dataset.bsTheme === 'dark';
                const ink = dark ? '#c6d4e0' : '#526a83';
                if (chart.options.plugins.legend?.labels) chart.options.plugins.legend.labels.color = ink;
                for (const axis of Object.values(chart.options.scales)) {
                    axis.ticks.color = axis.title.color = ink;
                    axis.grid.color = dark ? '#374757' : '#e3eaf1';
                }
            }});
            window.startReportCharts();
            status.className = '';
            const charts = [...trends.querySelectorAll('canvas')].map(canvas => Chart.getChart(canvas)).filter(Boolean);
            if (charts.length && charts.every(chart => !chart.data.labels?.length)) {
                status.textContent = 'No chart records available for this selection.';
            } else status.remove();
        }).catch(error => {
            console.error('Report chart initialization failed', error.message || error.type);
            status.className = 'alert alert-warning';
            status.textContent = 'Charts could not load. Refresh to try again. The report tables remain available.';
        });
        return chartLoad;
    }
    function activate(key) {
        if (key.startsWith('month-')) key = 'records';
        if (!panels.some(p => p.dataset.panel === key)) key = 'overview';
        panels.forEach(p => { p.hidden = p.dataset.panel !== key; });
        document.querySelectorAll('.report-links [data-open-panel]').forEach(link => {
            if (link.dataset.openPanel === key) link.setAttribute('aria-current','page');
            else link.removeAttribute('aria-current');
        });
        const toolbar = document.querySelector('form.dashboard-toolbar,form.analytics-toolbar');
        if (toolbar) toolbar.action = location.pathname + '#' + key;
        if (selector) selector.action = '/history#' + key;
        if (trends && !trends.hidden) loadCharts();
    }
    document.querySelectorAll('[data-open-panel]').forEach(link => link.onclick = e => {
        if (e.ctrlKey || e.metaKey || e.shiftKey || e.altKey) return;
        e.preventDefault();
        const key = link.dataset.openPanel;
        if (location.hash !== '#' + key) history.pushState(null, '', '#' + key);
        activate(key);
    });
    window.addEventListener('popstate', () => activate(location.hash.slice(1)));
    activate(location.hash.slice(1));
    if (location.hash.startsWith('#month-')) {
        requestAnimationFrame(() => document.getElementById(location.hash.slice(1))?.scrollIntoView({block:'center'}));
    }
    if (trends) {
        trends.querySelectorAll('.card').forEach(card => {
            if (!card.querySelector('canvas')) return;
            const expand = document.createElement('button');
            expand.className = 'btn btn-sm btn-light expand-chart';
            expand.type = 'button';
            expand.textContent = 'Expand chart';
            expand.onclick = () => {
                if (document.fullscreenElement) document.exitFullscreen();
                else card.requestFullscreen();
            };
            document.addEventListener('fullscreenchange', () => {
                expand.textContent = document.fullscreenElement === card ? 'Exit full screen' : 'Expand chart';
            });
            if (document.fullscreenEnabled) card.append(expand);
        });
        const print = document.querySelector('[data-print-history]');
        if (print) print.onclick = async () => {
            document.body.classList.add('print-ready');
            await loadCharts();
            requestAnimationFrame(() => window.print());
        };
        window.addEventListener('afterprint', () => document.body.classList.remove('print-ready'));
    }
})();
