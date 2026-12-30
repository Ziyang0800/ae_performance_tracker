(() => {
    const $ = id => document.getElementById('arc' + id);
    const rows = [...document.querySelectorAll('#archive tr[data-period]')];
    const contacts = [...document.querySelectorAll('.arcContact')];
    const selected = () => rows.filter(r => r.querySelector('input').checked);
    const addresses = () => contacts.filter(c => c.checked).map(c => c.value);
    const unit = document.getElementById('archive').dataset.unit;
    const storage = unit === 'quarters' ? 'nkw.archive.quarters' : 'nkw.archive.selection';
    const restored = new Set(JSON.parse(localStorage.getItem(storage) || '[]'));
    let running = false, pause = false, cancel = false, scanning = true;
    const ready = row => ['Ready', 'Failed'].includes(row.dataset.state);
    const published = row => ['Published', 'Check sharing'].includes(row.dataset.state);
    const review = row => !ready(row) && !published(row) && !['Checking','No report'].includes(row.dataset.state);
    const message = text => $('Message').textContent = text;

    async function post(action, data, emails = []) {
        const body = new URLSearchParams({action, ...data});
        emails.forEach(email => body.append('recipient', email));
        const response = await fetch(location.pathname, {method:'POST', body});
        const result = await response.json().catch(() => ({}));
        if (!response.ok || !result.status) throw new Error(result.message || 'Refresh to verify progress before retrying.');
        return result;
    }

    function render() {
        const filter = $('Filter').value;
        for (const row of rows) {
            const state = row.dataset.state, badge = row.querySelector('.badge');
            row.hidden = !row.dataset.period.startsWith($('Year').value) ||
                (filter === 'Unpublished' && published(row)) || (filter === 'Published' && !published(row)) ||
                (filter === 'Ready' && !ready(row)) || (filter === 'Review' && !review(row));
            row.querySelector('input').disabled = running || !ready(row);
            badge.textContent = state;
            badge.className = 'badge ' + (state === 'Published' ? 'bg-success-subtle text-success' :
                state === 'Ready' ? 'bg-primary-subtle text-primary' : review(row) || state === 'Check sharing' ||
                state === 'Failed' ? 'bg-warning-subtle text-dark' : 'bg-light text-secondary');
            const link = row.querySelector('.arcReview');
            if (link) link.hidden = !review(row);
        }
        const visible = rows.filter(r => !r.hidden);
        const count = fn => visible.filter(fn).length;
        $('Counts').textContent = visible.length + ' ' + unit + ' · ' + count(published) + ' published · ' +
            count(ready) + ' ready · ' + count(review) + ' for review' + (scanning ? ' · Checking…' : '');
        $('Start').textContent = 'Review selection (' + selected().length + ')';
        $('Start').disabled = running || scanning || !selected().length || !addresses().length;
        $('Select').disabled = $('Clear').disabled = running || scanning;
        if ($('Move')) $('Move').disabled = running || scanning || !JSON.parse($('Move').dataset.keys).length;
        for (const input of [...contacts, ...document.querySelectorAll('[data-retry]')]) input.disabled = running || scanning;
        if (!scanning) localStorage.setItem(storage, JSON.stringify(selected().map(r => r.dataset.period)));
    }

    function complete(row, result) {
        row.dataset.state = result.status;
        row.querySelector('input').checked = result.status === 'Failed';
        if (result.link) {
            const link = document.createElement('a');
            link.href = result.link;
            link.target = '_blank';
            link.rel = 'noopener noreferrer';
            link.textContent = 'Open in Drive ↗';
            row.lastElementChild.replaceChildren(link);
        }
    }

    async function batch(action, items, emails = []) {
        if (running || !items.length) return;
        const move = action === 'organize';
        const summary = move ? 'Organize ' + items.length + ' published files without changing their contents?' :
            'Grant silent viewer access to ' + emails.join(', ') + ' for ' +
            items.map(r => r.dataset.period).join(', ') + '? Slides include working hours.';
        if (!confirm(summary)) return;
        running = true;
        pause = cancel = false;
        $('Progress').hidden = $('Pause').hidden = $('Cancel').hidden = false;
        $('Progress').max = items.length;
        $('Progress').value = 0;
        let done = 0, issues = 0, reason = '';
        render();
        try {
            for (const item of items) {
                const period = move ? '' : item.dataset.period;
                message((move ? 'Organizing' : 'Archiving ' + period) + ' · ' + (done + 1) + ' of ' + items.length);
                try {
                    const result = await post(action, move ? {key:item} : {period}, emails);
                    if (!move) complete(item, result);
                    if (!['Published','Organized'].includes(result.status)) {
                        issues++;
                        reason = result.message || result.status;
                    }
                } catch (error) {
                    issues++;
                    reason = error.message;
                    if (!move && action !== 'retry') item.dataset.state = 'Failed';
                    if (move || issues >= 3) break;
                }
                $('Progress').value = ++done;
                render();
                if (pause || cancel) break;
            }
        } finally {
            running = false;
            if (cancel) rows.forEach(row => row.querySelector('input').checked = false);
            $('Pause').hidden = $('Cancel').hidden = true;
            message((cancel ? 'Cancelled. ' : pause ? 'Paused. ' : '') + done + ' of ' + items.length +
                ' processed. ' + (issues ? issues + ' need attention. ' + reason + ' Refresh to review.' : 'No invitations requested.'));
            render();
        }
    }

    $('Select').onclick = () => {
        rows.forEach(r => r.querySelector('input').checked = !r.hidden && ready(r));
        render();
    };
    $('Clear').onclick = () => { rows.forEach(r => r.querySelector('input').checked = false); render(); };
    $('Start').onclick = () => batch('archive', selected(), addresses());
    if ($('Move')) $('Move').onclick = () => batch('organize', JSON.parse($('Move').dataset.keys));
    $('Pause').onclick = () => { pause = true; message('Pausing after this file…'); };
    $('Cancel').onclick = () => { cancel = true; message('Stopping after this file…'); };
    document.getElementById('archive').onchange = render;
    for (const button of document.querySelectorAll('[data-retry]')) {
        button.onclick = () => batch('retry', [button.closest('tr')], JSON.parse(button.dataset.retry));
    }
    (async () => {
        render();
        for (const row of rows.filter(r => r.dataset.state === 'Checking')) {
            try {
                const result = await post('check', {period:row.dataset.period});
                row.dataset.state = result.status;
            } catch { row.dataset.state = 'Check failed'; }
            render();
        }
        for (const row of rows) {
            if (ready(row) && restored.has(row.dataset.period)) row.querySelector('input').checked = true;
        }
        scanning = false;
        if (selected().length) message('Unfinished ' + unit + ' restored. Confirm the recipients before resuming.');
        render();
    })();
})();
