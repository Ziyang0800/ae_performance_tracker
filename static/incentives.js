(() => {
    const form = document.querySelector('.award-form');
    const fields = form.elements;
    function period() {
        form.querySelectorAll('[data-scope]').forEach(label => {
            label.hidden = label.dataset.scope !== fields.scope.value;
            label.querySelector('select,input').disabled = label.hidden;
        });
        fields.end.min = fields.start.value;
    }
    form.addEventListener('change',guardExport);
    period();
    const selection = () => new URLSearchParams(new FormData(form)).toString();
    const applied = selection();
    const exportMenu = form.querySelector('.report-export');
    function guardExport() {
        period();
        const dirty = selection() !== applied;
        exportMenu.querySelector('button').disabled = dirty;
        exportMenu.querySelector('.dropdown-menu').inert = dirty;
        document.getElementById('applyNotice').hidden = !dirty;
    }
    form.addEventListener('input', guardExport);
    window.addEventListener('pageshow', guardExport);
    const people = [...document.querySelectorAll('tbody[data-person]')];
    const choices = [...document.querySelectorAll('[data-award]')];
    const search = document.getElementById('awardSearch');
    let filter = 'all', view = 'summary';
    const filteredExport = document.getElementById('exportShown');
    const table = document.querySelector('.incentive-table');
    const exportBase = document.querySelector('.award-form a[href]').href;
    const sections = [...document.querySelectorAll('[data-award-panel]')];
    const related = [...document.querySelectorAll('[data-related]')];
    function apply() {
        let count = 0, total = 0;
        const url = new URL(exportBase);
        const visible = new Set();
        const term = search.value.trim().toLowerCase();
        const counts = {all:0};
        people.forEach(person => {
            const info = person.dataset;
            const filters = info.filter.split(' ');
            const match = info.person.toLowerCase().includes(term);
            if (match) {
                counts.all++;
                filters.forEach(key => counts[key] = (counts[key] || 0) + 1);
            }
            person.hidden = !match || (filter !== 'all' && !filters.includes(filter));
            if (!person.hidden) {
                count++;
                total += Number(info.amount);
                visible.add(info.id);
                url.searchParams.append('ae',info.id);
            }
        });
        filteredExport.hidden = !count || view === 'queue';
        filteredExport.href = url.href;
        filteredExport.textContent = 'Export shown (' + count + ')';
        related.forEach(row => row.hidden = !visible.has(row.dataset.related));
        choices.forEach(b => {
            const active = b.dataset.award === filter;
            b.classList.toggle('active',active);
            b.setAttribute('aria-pressed',String(active));
            b.querySelector('b').textContent = counts[b.dataset.award] || 0;
        });
        document.getElementById('noAwards').hidden = count > 0;
        document.getElementById('awardCount').textContent = count + ' shown · RM ' + total.toLocaleString('en-MY');
    }
    search.addEventListener('input',apply);
    choices.forEach(b => b.onclick = () => { filter=b.dataset.award; apply(); });
    document.querySelectorAll('.person-expand').forEach(b => b.onclick = () => {
        const row = document.getElementById(b.getAttribute('aria-controls'));
        const template = row.querySelector('template');
        if (template) template.replaceWith(template.content);
        row.hidden = !row.hidden;
        b.setAttribute('aria-expanded',String(!row.hidden));
    });
    const buttons = [...document.querySelectorAll('[data-award-view]')];
    function openView(name) {
        view = name;
        const hash = name === 'queue' ? '#review' : name === 'map' ? '#map' : '';
        document.querySelector('.award-form').action = location.pathname + hash;
        if (location.hash !== hash) history.replaceState(null,'',location.pathname + location.search + hash);
        sections.forEach(p => p.hidden = p.dataset.awardPanel !== name);
        buttons.forEach(b => b.setAttribute('aria-pressed',String(b.dataset.awardView === name)));
        document.querySelector('.award-find').hidden = name === 'queue';
        document.querySelector('[data-award-panel="' + name + '"]').append(document.getElementById('noAwards'));
        apply();
        if (name === 'queue') document.getElementById('noAwards').hidden = true;
    }
    buttons.forEach(b => b.onclick = () => openView(b.dataset.awardView));
    document.querySelectorAll('[data-open-award]').forEach(b => b.onclick = () => {
        openView('summary');
        const row = document.getElementById('months-' + b.dataset.openAward.split('-')[0]);
        if (row.hidden) document.querySelector('[aria-controls="' + row.id + '"]').click();
        const item = document.getElementById('award-' + b.dataset.openAward);
        item.focus({preventScroll:true});
        item.scrollIntoView({block:'center'});
    });
    const headings = [...table.tHead.rows[0].cells];
    headings.forEach((cell,index) => {
        const sort = document.createElement('button');
        sort.type = 'button';
        sort.className = 'sort-award';
        sort.append(...cell.childNodes);
        cell.append(sort);
        const value = group => {
            const c = group.rows[0].cells[index];
            if (!index || c.querySelector('summary')) return c.innerText.trim();
            const num = c.textContent.replace(/[^0-9.-]/g,'');
            return num && Number.isFinite(Number(num)) ? Number(num) : null;
        };
        sort.onclick = () => {
            const ascending = cell.getAttribute('aria-sort') === 'descending' ||
                (!index && !cell.hasAttribute('aria-sort'));
            headings.forEach(h => h.removeAttribute('aria-sort'));
            cell.setAttribute('aria-sort',ascending ? 'ascending' : 'descending');
            people.sort((a,b) => {
                const x = value(a), y = value(b);
                if (x === null || y === null) return (x === null) - (y === null);
                return (ascending ? 1 : -1) * (typeof x === 'number' ? x-y : x.localeCompare(y));
            });
            people.forEach(group => table.append(group));
        };
    });
    openView(location.hash === '#review' ? 'queue' : location.hash === '#map' && buttons.some(b=>b.dataset.awardView==='map') ? 'map' : 'summary');
})();
