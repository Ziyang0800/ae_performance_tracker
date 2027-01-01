(() => {
    const dialog = document.getElementById('quickFind');
    const input = dialog.querySelector('input');
    const list = document.getElementById('findResults');
    const pages = [...document.querySelectorAll('#mainNavigation a[href]')]
        .filter(link => link.getAttribute('href') !== '#' && !link.closest('.account-menu'))
        .map(link => ({name:link.textContent.trim(), url:link.href, kind:'Page'}));
    let entries = null, index = 0, loading = false;
    function highlight() {
        [...list.children].forEach((a,i) => a.classList.toggle('selected', i === index));
        list.children[index]?.scrollIntoView({block:'nearest'});
    }
    function search() {
        const query = input.value.trim().toLowerCase();
        list.replaceChildren();
        for (const e of pages.concat(entries || [])) {
            if (![e.name,e.alias,e.kind].some(v => v && v.toLowerCase().includes(query))) continue;
            const a = document.createElement('a');
            a.href = e.url;
            if (location.pathname==='/history' && a.pathname==='/history') {
                const next = new URL(a.href);
                const current = new URLSearchParams(location.search);
                for (const field of ['anchor','start','end','span']) {
                    if (current.has(field)) next.searchParams.set(field,current.get(field));
                }
                if (['#records','#trends'].includes(location.hash)) next.hash = location.hash;
                a.href = next.href;
            }
            a.textContent = e.name;
            const type = document.createElement('span');
            type.textContent = e.kind;
            a.append(type);
            list.append(a);
        }
        index = 0;
        if (!list.children.length) list.textContent = loading ? 'Searching…' :
            entries ? 'No matches' : 'Staff search unavailable. Try again.';
        highlight();
    }
    async function openFind() {
        if (document.querySelector('.modal.show') || dialog.open) return;
        dialog.showModal();
        input.value = '';
        input.focus();
        search();
        if (!entries && !loading) {
            loading = true;
            try {
                const response = await fetch(dialog.dataset.url);
                if (response.ok && !response.redirected) entries = await response.json();
            } catch (_) { /* Navigation still works when staff lookup is unavailable. */ }
            loading = false;
            search();
        }
    }
    document.getElementById('openFind').onclick = openFind;
    dialog.querySelector('.btn-close').onclick = () => dialog.close();
    input.oninput = search;
    document.addEventListener('keydown', event => {
        if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'k') {
            event.preventDefault();
            openFind();
        }
    });
    input.onkeydown = event => {
        if (!list.children.length) return;
        if (event.key === 'Enter') list.children[index].click();
        if (!['ArrowUp','ArrowDown'].includes(event.key)) return;
        event.preventDefault();
        const n = list.children.length;
        index = (index + (event.key === 'ArrowDown' ? 1 : -1) + n) % n;
        highlight();
    };

    const choices = [...document.querySelectorAll('[data-pace]')];
    choices.forEach(b => b.onclick = () => {
        choices.forEach(v => v.setAttribute('aria-pressed', String(v === b)));
        document.querySelectorAll('[data-pace-line]').forEach(line => {
            line.hidden = line.dataset.paceLine !== b.dataset.pace;
        });
    });

    const librarySearch = document.getElementById('reportSearch');
    if (librarySearch) {
        librarySearch.oninput = () => {
            for (const year of document.querySelectorAll('[data-year]')) {
                for (const row of year.querySelectorAll('[data-scope]')) {
                    row.hidden = !row.dataset.scope.toLowerCase().includes(librarySearch.value.trim().toLowerCase());
                }
                year.hidden = !year.querySelector('[data-scope]:not([hidden])');
            }
            document.getElementById('noFiles').hidden = !!document.querySelector('[data-year]:not([hidden])');
        };
        document.querySelectorAll('[data-copy-file]').forEach(button => button.onclick = async () => {
            const url = button.previousElementSibling.href;
            try {
                await navigator.clipboard.writeText(url);
                button.textContent = 'Copied';
                setTimeout(() => button.textContent = 'Copy link', 1800);
            } catch { window.prompt('Copy link',url); }
        });
    }
    const filter = document.getElementById('filterDashboard');
    if (!filter) return;
    const daily = document.querySelector('[data-panel="daily"]');
    const reset = document.getElementById('resetRows');
    const exportNote = document.getElementById('exportFilterNote');
    const tabs = document.querySelector('.dashboard-tabs');
    let below = '';
    const empty = document.createElement('p');
    empty.className = 'text-center py-3';
    empty.setAttribute('role','status');
    empty.hidden = true;
    tabs.after(empty);
    function clear() {
        filter.value = below = '';
        apply();
    }
    reset.onclick = clear;
    document.querySelectorAll('[data-kpi]').forEach(card => {
        const key = card.dataset.kpi;
        const failures = key==='pi' || key==='quality' || key==='tat';
        const target = key==='output' && document.querySelector('[data-open-panel=stations]') ? 'stations' : key==='tat' ? 'tat' : 'overview';
        const action = document.createElement('button');
        action.className = 'kpi-action';
        action.type = 'button';
        action.title = failures ? 'Show AEs below the ' + (key==='pi' ? 'P.I.' : key==='quality' ? 'quality' : 'TAT') + ' target' :
            target==='stations' ? 'Show stations' : 'Show P.I. and output';
        action.setAttribute('aria-label',action.title);
        card.append(action);
        action.onclick = () => {
            tabs.querySelector('[data-open-panel=' + target + ']').click();
            filter.value = '';
            below = failures ? key : '';
            apply();
            tabs.scrollIntoView({block:'nearest'});
        };
    });
    const pairs = [];
    let mode, requested = false;
    async function loadDaily() {
        if (!daily || daily.hidden || requested) return;
        requested = true;
        try {
            const response = await fetch(daily.dataset.url, {redirect:'error'});
            if (!response.ok) throw Error();
            const html = await response.text();
            const fragment = document.createElement('template');
            fragment.innerHTML = html;
            const matrix = fragment.content.querySelector('.table-matrix tbody');
            if (!matrix) throw Error();
            daily.replaceChildren(fragment.content);
            const month = document.getElementById('periodSelect').value;
            const columns = new Map();
            for (const td of matrix.querySelectorAll('[data-day]')) {
                if (!columns.has(td.dataset.day)) columns.set(td.dataset.day,[]);
                columns.get(td.dataset.day).push(td);
            }
            for (let i=0; i<matrix.rows.length; i+=2) {
                const hours = matrix.rows[i];
                const output = matrix.rows[i+1];
                pairs.push({hours, output, person:hours.cells[0]});
                for (const cell of output.querySelectorAll('[data-day]')) {
                    const day = cell.dataset.day;
                    const time = hours.querySelector('[data-day="' + day + '"]');
                    const date = month + '-' + day.padStart(2,'0');
                    const info = [date, cell.dataset.formal, 'Output ' + cell.textContent.trim()];
                    if (time) info.push('Hours ' + time.textContent.trim());
                    for (const item of [cell,time].filter(Boolean)) {
                        item.title = [...info,item.title].filter(Boolean).join(' | ');
                        item.onmouseenter = item.onmouseleave = event => {
                            const active = event.type === 'mouseenter';
                            for (const row of [hours,output]) row.classList.toggle('ae-focus',active);
                            columns.get(day).forEach(td => td.classList.toggle('day-focus',active));
                        };
                    }
                }
            }
            mode = document.getElementById('matrixRows');
            if (mode) mode.onchange = apply;
            apply();
        } catch {
            daily.textContent = 'Could not load daily records. ';
            const retry = document.createElement('button');
            retry.className = 'btn btn-sm btn-outline-primary';
            retry.textContent = 'Retry';
            retry.onclick = () => { requested = false; retry.disabled = true; loadDaily(); };
            daily.append(retry);
        }
    }
    if (daily) {
        new MutationObserver(loadDaily).observe(daily, {attributes:true, attributeFilter:['hidden']});
        loadDaily();
    }
    function apply() {
        const term = filter.value.trim().toLowerCase();
        document.querySelectorAll('#piSummaryTable tbody tr, #tatTable tbody tr').forEach(row => {
            row.hidden = !row.cells[1]?.textContent.toLowerCase().includes(term) ||
                Boolean(below && !row.dataset.below.includes(below));

        });
        reset.hidden = !below && !term;
        exportNote.hidden = reset.hidden;
        reset.textContent = below ? (below==='pi' ? 'Below P.I. target' : below==='quality' ? 'Quality < 98%' : 'TAT < 90%') + ' \u00b7 Reset filter' : 'Reset filter';
        const count = location.hash==='#daily' ? pairs.filter(({person}) => person.textContent.toLowerCase().includes(term)).length :
            document.querySelectorAll('#piSummaryTable tbody tr[data-below]:not([hidden])').length;
        if (!reset.hidden) reset.textContent = count + (count === 1 ? ' matching AE · ' : ' matching AEs · ') + reset.textContent;
        empty.hidden = reset.hidden || count > 0;
        empty.textContent = below ? 'No matching AEs below target.' : 'No matching AEs.';
        for (const {hours, output, person} of pairs) {
            const match = person.textContent.toLowerCase().includes(term);
            const onlyOutput = mode?.value === 'output';
            const onlyHours = mode?.value === 'attendance';
            person.rowSpan = onlyOutput || onlyHours ? 1 : 2;
            (onlyOutput ? output : hours).prepend(person);
            hours.hidden = !match || onlyOutput;
            output.hidden = !match || onlyHours;
        }
    }
    filter.oninput = apply;
    function panelChanged() {
        below = '';
        filter.hidden = ['#stations','#training'].includes(location.hash);
        if (filter.hidden) filter.value = '';
        apply();
    }
    document.querySelectorAll('.dashboard-tabs a').forEach(a => a.addEventListener('click',panelChanged));
    window.addEventListener('popstate',panelChanged);
    panelChanged();
})();
