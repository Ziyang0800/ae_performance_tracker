(() => {
    const el = id => document.getElementById(id);
    const dialog = el('publication'), cfg = dialog.dataset;
    const status = el('publicationStatus'), publish = el('publishSlides');
    const submit = el('pubSubmit'), retry = el('pubRetry');
    const quarterly = Boolean(cfg.quarter);
    const publishTitle = quarterly ? 'Publish quarterly report' : 'Publish monthly report';
    const scope = quarterly ? {quarter: cfg.quarter} : {period: cfg.period, station: cfg.station};
    let reports = [], contacts = [], current = null, preview = null, active = null;
    let busy = false, ready = false;
    const failed = row => ['Failed', 'Pending', 'Unconfirmed', 'No direct access'].includes(row.status);
    const missing = report => report.recipients.filter(failed);
    const latestReport = () => reports.find(r => r.month === cfg.month && (r.station || '') === (cfg.station || ''));
    const label = report => report.version ? 'V' + report.version : 'Earlier report';
    const describe = report => [report.month, report.station || 'All stations', label(report)].join(' · ');

    function node(tag, text, cls = '') {
        const item = document.createElement(tag);
        item.className = cls;
        item.textContent = text;
        return item;
    }

    async function request(url, data) {
        const response = await fetch(url, data ? {method: 'POST', body: new URLSearchParams(data)} : {});
        const result = await response.json().catch(() => ({}));
        if (!response.ok) throw new Error(result.message || result.error || 'Unable to check the report. Refresh and try again.');
        return result;
    }

    function notice(message, tone = 'info', loading = false) {
        const box = el('pubNotice');
        box.hidden = !message;
        box.className = 'alert alert-' + tone + ' mb-3';
        box.textContent = message;
        if (loading) box.prepend(node('span', '', 'spinner-border spinner-border-sm me-2'));
    }

    function setStatus(text, tone = '') {
        status.textContent = text;
        status.dataset.tone = tone;
        status.hidden = false;
    }

    const accessLabel = status => ({
        'Verified manually':'Manual acknowledgement', 'Verified':'Drive verified',
        'Existing access':'Existing access', 'No direct access':'No direct access'
    })[status] || status;
    function changeReason() {
        const latest = reports.find(r => r.filename === preview.filename);
        if (!latest?.content_key) return 'The file differs from the archive. Earlier versions lack a text and chart comparison.';
        return latest.content_key === preview.content_key
            ? 'Slide text and chart values match. Formatting, media or file settings differ.'
            : 'Slide text or chart values have changed.';
    }
    function updateStatus() {
        current = reports.find(r => r.key === preview?.key);
        if (!publish) return;
        const latest = latestReport();
        el('publicationActions')?.remove();
        el('sharingStatus')?.remove();
        status.onclick = () => ready && !reports.some(r => !r.filename) ? openPublish() : el('publicationHistory').click();
        status.title = 'Check publication';
        if (latest?.link) {
            const actions = node('div','','dropdown');
            actions.id = 'publicationActions';
            const toggle = node('button','\u22ef','btn btn-sm btn-link');
            toggle.type = 'button';
            toggle.dataset.bsToggle = 'dropdown';
            toggle.setAttribute('aria-label','Publication actions');
            const menu = node('div','','dropdown-menu dropdown-menu-end');
            for (const [text,action] of [['Check for changes',openPublish],['Details and sharing',()=>detail(latest)],['Version history',()=>el('publicationHistory').click()]]) {
                const button = node('button',text,'dropdown-item');
                button.type = 'button';
                button.onclick = action;
                menu.append(button);
            }
            actions.append(toggle,menu);
            const issues = missing(latest).length;
            const manual = latest.recipients.some(r => r.status === 'Verified manually');
            const sharing = node('button', issues ? 'Sharing · ' + issues + ' unresolved' :
                manual ? 'Sharing · Manual' : latest.recipients.length ? 'Sharing · Recorded' : 'Sharing · No records',
                'report-chip' + (issues ? ' warn' : ''));
            sharing.id = 'sharingStatus';
            sharing.type = 'button';
            sharing.title = 'Review recorded access and sharing';
            sharing.onclick = () => detail(latest);
            status.after(sharing, actions);
            const workflow = document.querySelector('.monthly-workflow');
            if (workflow) {
                workflow.querySelector('[data-stage="Publish"] span').textContent = label(latest) + ' published';
                const access = workflow.querySelector('[data-stage="Sharing"]');
                access.href = '#sharing';
                access.classList.toggle('attention', issues > 0);
                access.querySelector('span').textContent = issues ? issues + ' unresolved' : 'Check access';
            }
            status.title = 'Open ' + label(latest) + ' in Google Drive (includes hours)';
            status.onclick = () => window.open(latest.link,'_blank','noopener,noreferrer');
        }
        if (latest && (!preview || current === latest)) {
            setStatus('Published · ' + label(latest), 'ok');
        } else if (preview && latest) {
            setStatus('Changed · ' + label(latest), 'warn');
        } else if (reports.some(r => !r.filename)) {
            setStatus('Check publication history', 'warn');
        } else setStatus('Not published');
    }

    async function refresh() {
        const result = await request(cfg.list);
        reports = result.reports.filter(report => Boolean(report.quarterly) === quarterly);
        contacts = result.recipients;
    }

    function show(title, wide = false) {
        el('pubTitle').textContent = title;
        dialog.classList.toggle('wide', wide);
        el('pubBack').hidden = wide;
        el('pubArchive').hidden = !wide;
        el('pubDetails').hidden = true;
        el('pubList').hidden = !wide;
        submit.hidden = retry.hidden = true;
        notice('');
        if (!dialog.open) dialog.showModal();
        dialog.scrollTop = 0;
    }

    function table(headers) {
        const grid = node('table', '', 'table align-middle mb-0');
        const head = grid.createTHead().insertRow();
        headers.forEach(text => head.append(node('th', text)));
        grid.createTBody();
        return grid;
    }

    function list() {
        if (busy) return;
        show(quarterly ? 'Quarterly publication history' : 'Publication history', true);
        const box = el('pubList');
        box.replaceChildren();
        if (!reports.length) {
            box.textContent = 'No reports have been published yet.';
            return;
        }
        const grid = table(['Report', 'Published (MYT)', 'Publisher', 'Access', '']);
        for (const report of reports) {
            const row = grid.tBodies[0].insertRow();
            row.insertCell().append(node('strong', report.month),
                node('div', (report.station || 'All stations') + ' · ' + label(report), 'small text-muted'));
            row.insertCell().textContent = report.published.replace(' MYT', '');
            row.insertCell().textContent = report.publisher;
            const count = report.recipients.length, issues = missing(report).length;
            const summary = !report.filename ? 'Metadata unavailable' : !count ? 'No records' :
                [...new Set(report.recipients.map(r => r.status))].map(status =>
                    report.recipients.filter(r => r.status === status).length + ' ' + accessLabel(status)
                ).join(' \u00b7 ');
            row.insertCell().append(node('span', summary, issues ? 'text-warning-emphasis' : count && report.recipients.every(r => r.status === 'Verified') ? 'text-success' : 'text-muted'));
            const button = node('button', 'Details', 'btn btn-sm btn-outline-primary');
            button.onclick = () => detail(report);
            row.insertCell().append(button);
        }
        box.append(grid);
    }

    function renderLog(report) {
        const log = el('pubLog');
        log.replaceChildren();
        if (!report) return;
        if (report.legacy) log.append(node('p',
            'Earlier publication. Drive access can be verified, but the original invitation time and publisher were not recorded.',
            'small text-muted mt-3'));
        if (!report.recipients.length) return;
        const grid = table(['Recipient', 'Sharing status', 'Last check']);
        for (const entry of report.recipients) {
            const row = grid.tBodies[0].insertRow();
            row.insertCell().append(node('span', entry.email, 'text-break'));
            row.insertCell().append(node('strong', accessLabel(entry.status), failed(entry) ? 'text-danger' : entry.status === 'Verified manually' ? 'text-muted' : 'text-success'));
            row.insertCell().textContent = entry.at;
        }
        const audit = node('details', '', 'mt-2 small');
        audit.append(node('summary', 'Sharing activity', 'fw-semibold'));
        for (const event of report.events.slice().reverse()) {
            audit.append(node('div', [event.at, event.actor, event.email, event.status].join(' · '), 'mt-2 text-break'));
        }
        log.append(grid, audit, node('div', 'Drive confirms access or accepts sharing requests. Email delivery and opens are unknown.', 'small text-muted mt-2'));
    }

    function detail(report, result = null) {
        active = report;
        const version = report?.version || reports.filter(r => r.filename === preview?.filename).length + 1;
        show(report ? 'Published report' : publishTitle);
        el('pubDetails').hidden = false;
        el('pubScope').textContent = report ? describe(report) : describe({...scope, month: cfg.month, version});
        el('pubBy').textContent = report ? report.published + ' · ' + report.publisher : 'PowerPoint · Restricted access';
        el('pubLinks').hidden = !report;
        el('pubCopy').textContent = 'Copy link';
        if (!report) el('pubBy').textContent = [preview.destination, cfg.coverage, 'Restricted access'].filter(Boolean).join(' \u00b7 ');
        if (report) el('pubOpen').href = report.link;
        renderLog(report);
        const people = el('pubPeople');
        people.replaceChildren();
        const confirmed = new Set(report?.recipients.filter(r => !failed(r)).map(r => r.email));
        const pending = new Set(report ? missing(report).map(r => r.email) : []);
        const available = contacts.filter(c => !confirmed.has(c.email));
        for (const person of available) {
            const item = node('label', '', 'd-flex align-items-center gap-2');
            const check = document.createElement('input');
            check.type = 'checkbox';
            check.className = 'form-check-input m-0';
            check.value = person.email;
            check.checked = !report && Boolean(person.selected);
            check.onchange = updateSelection;
            item.append(check, node('strong', person.name), node('span', person.email, 'text-muted ms-auto text-break'));
            people.append(item);
        }
        if (!available.length) people.textContent = contacts.length ? 'All active recipients have a recorded sharing status.' : 'Add or enable a recipient to share this report.';
        el('pubChoices').hidden = Boolean(report && !report.filename);
        el('pubChoices').querySelector('p').textContent = report?.archive
            ? 'Archived slides include working hours. Sharing grants viewer access without a Drive invitation.'
            : 'Slides include working hours. Drive grants view access and emails new recipients. Unchecking a name leaves existing access unchanged.';
        submit.hidden = !available.length || el('pubChoices').hidden;
        function updateSelection() {
            const selected = Array.from(people.querySelectorAll(':checked'), input => input.value);
            submit.disabled = !selected.length;
            submit.textContent = (report ? 'Share with selected' : 'Publish V' + version) + ' (' + selected.length + ')';
            el('pubSelection').textContent = selected.length ? 'Selected · ' + selected.join(', ') : '';
        }
        const unresolved = available.filter(c => pending.has(c.email));
        retry.hidden = !unresolved.length || el('pubChoices').hidden;
        retry.textContent = 'Select missing (' + unresolved.length + ')';
        retry.onclick = () => {
            for (const check of people.querySelectorAll('input')) check.checked = pending.has(check.value);
            updateSelection();
            el('pubSelection').scrollIntoView({block:'center'});
        };
        updateSelection();
        if (result) notice(result.message, result.partial ? 'warning' : 'success');
        else if (!report && version > 1) notice(changeReason() + ' This will create a new version and preserve all previous files.');
    }

    async function openPublish() {
        if (busy) return;
        show(publishTitle);
        notice('Preparing the report preview…', 'info', true);
        try {
            preview = await request(cfg.preview, scope);
            updateStatus();
            if (dialog.open && el('pubList').hidden) detail(current);
        } catch (error) { notice(error.message, 'danger'); }
    }

    async function send(verify = false) {
        if (busy) return;
        const selected = Array.from(el('pubPeople').querySelectorAll(':checked'), input => input.value);
        if (!selected.length && !verify) return;
        const data = new URLSearchParams(active ? {key: active.key} : {...scope, expected: preview.key});
        selected.forEach(address => data.append('recipient', address));
        busy = true;
        dialog.querySelectorAll('button,input').forEach(item => item.disabled = true);
        el('pubChoices').inert = true;
        notice(verify ? 'Checking direct access in Drive…' : active ? 'Checking Drive access…' : '1 of 3 · Generating slides…', 'info', true);
        const stages = {
            'Google Drive connection': 'Connecting to Google Drive…',
            'Google Drive upload': '2 of 3 · Uploading PowerPoint to Drive…',
            'Drive sharing': (active ? '' : '3 of 3 · ') + 'Checking access and requesting invitations…'
        };
        let tracking = !verify;
        const key = active?.key || preview?.key;
        async function progress() {
            if (!tracking) return;
            try {
                const {stage} = await request(cfg.progress + '?' + new URLSearchParams({key}));
                if (tracking && stages[stage]) notice(stages[stage], 'info', true);
            } catch { /* The publish response remains authoritative. */ }
            if (tracking) setTimeout(progress, 1200);
        }
        if (tracking) setTimeout(progress, 900);
        try {
            const result = await request(verify ? cfg.verify : active ? cfg.share : cfg.publish, data);
            await refresh();
            updateStatus();
            const record = reports.find(r => r.key === result.key);
            if (!record) throw new Error('Check publication history for the latest status.');
            detail(record, result);
        } catch (error) {
            notice(error.message + ' Check history before retrying.', 'danger');
            if (!active) preview = null;
        } finally {
            tracking = false;
            busy = false;
            el('pubChoices').inert = false;
            dialog.querySelectorAll('button,input').forEach(item => item.disabled = false);
            submit.disabled = !el('pubPeople').querySelector(':checked') || (!active && !preview);
        }
    }

    dialog.oncancel = event => { if (busy) event.preventDefault(); };
    dialog.querySelectorAll('[data-close]').forEach(button => button.onclick = () => dialog.close());
    el('pubCopy').onclick = async () => {
        try { await navigator.clipboard.writeText(active.link); el('pubCopy').textContent = 'Copied'; }
        catch { notice('Copy the link from Open in Drive.', 'warning'); }
    };
    el('pubVerify').onclick = () => send(true);
    submit.onclick = () => send();
    el('pubBack').onclick = list;
    el('publicationHistory').onclick = async () => {
        show(quarterly ? 'Quarterly publication history' : 'Publication history', true);
        el('pubList').replaceChildren();
        notice('Checking publication history…', 'info', true);
        try { await refresh(); if (dialog.open) list(); }
        catch (error) { notice(error.message, 'danger'); }
    };
    const showAction = () => {
        if (dialog.open) return;
        if (location.hash === '#publications') el('publicationHistory').click();
        if (!ready) return;
        if (location.hash === '#preview-slides') openPublish();
        if (location.hash === '#sharing') {
            const latest = latestReport();
            if (latest) detail(latest);
            else el('publicationHistory').click();
        }
    };
    dialog.addEventListener('close', () => {
        if (['#publications','#preview-slides','#sharing'].includes(location.hash)) {
            history.replaceState(null, '', location.pathname + location.search);
        }
    });
    window.addEventListener('hashchange', showAction);
    showAction();
    if (publish) {
        publish.disabled = true;
        publish.onclick = openPublish;
        status.onclick = () => el('publicationHistory').click();
        (async () => {
            try {
                await refresh();
                ready = true;
                updateStatus();
                if (location.hash !== '#publications') showAction();
            } catch (error) {
                setStatus('Check publication history', 'warn');
                if (['#preview-slides','#sharing'].includes(location.hash)) {
                    show(publishTitle);
                    notice(error.message, 'danger');
                }
            }
            finally { publish.disabled = !ready; }
        })();
    }
})();
