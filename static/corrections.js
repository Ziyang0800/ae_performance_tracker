(() => {
    const byId = id => document.getElementById(id);
    const modal = byId('editCellModal');
    const input = byId('editCellInput');
    const note = byId('editReason');
    const save = byId('editCellSaveBtn');
    const summary = byId('editSummary');
    const list = byId('unitList');
    const delta = byId('correctionDelta');
    const error = byId('editCellError');
    let current, review;

    async function post(url, payload) {
        const response = await fetch(url, {
            method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(payload)
        });
        const result = await response.json().catch(() => ({}));
        if (!response.ok || result.error) throw new Error(result.error || 'Review expired. Refresh the dashboard.');
        return result;
    }

    function showError(message) {
        error.textContent = message;
        error.classList.remove('d-none');
    }

    function selected() {
        return [...list.querySelectorAll('input:checked')].map(box => Number(box.value));
    }

    function updateCount() {
        if (!review) return;
        const count = current.type === 'output' ? selected().length : input.value;
        delta.textContent = review.count + ' → ' + (count === '' ? '…' : count);
        save.disabled = current.type === 'output'
            ? ![...list.querySelectorAll('input')].some(box => box.checked !== box.defaultChecked)
            : count === '' || Number(count) === review.count;
    }

    function showUnits() {
        summary.textContent = review.units.length
            ? 'Keep checked units in assessed output. Uncheck a unit to exclude it, or check it again to restore it. Imported MOS stays unchanged.'
            : (review.destination !== current.day ? 'Output from this date appears on day ' + review.destination + '. ' : '') +
              'No source units here. Import the complete calibration file to add missing work.';
        for (const unit of review.units) {
            const row = document.createElement('label');
            const box = document.createElement('input');
            box.type = 'checkbox';
            box.className = 'form-check-input mt-0';
            box.value = unit.id;
            box.defaultChecked = Boolean(unit.included);
            const info = document.createElement('span');
            const heading = document.createElement('strong');
            heading.textContent = 'Day ' + unit.cal_day + ' · ' + (unit.model_id || 'Unit #' + unit.id) +
                (unit.serial_no ? ' / ' + unit.serial_no : '');
            const description = document.createElement('small');
            description.textContent = [unit.category, 'Service ' + (unit.service_id || '—'), 'MOS ' + (unit.mos ?? '—'),
                '#' + unit.id, unit.included ? '' : 'Previously excluded'].filter(Boolean).join(' · ');
            info.append(heading, description);
            row.append(box, info);
            list.append(row);
        }
        byId('reasonFields').hidden = !review.units.length;
        note.required = Boolean(review.units.length);
    }

    function preset(value, title = value) {
        const button = document.createElement('button');
        button.type = 'button';
        button.className = 'btn btn-outline-secondary btn-sm';
        button.textContent = title;
        button.onclick = () => { input.value = value; updateCount(); };
        byId('editCellPresets').append(button);
    }

    async function openEditor(cell) {
        const {type, formal, user, val, day, eid} = cell.dataset;
        const output = type === 'output';
        const hours = type === 'hours';
        const payload = {type, username: user, formal_name: formal, engineer_id: Number(eid),
            day: Number(day), year: Number(modal.dataset.year), month: Number(modal.dataset.month)};
        current = payload;
        review = null;
        list.replaceChildren();
        byId('editCellPresets').replaceChildren();
        byId('editCellTitle').textContent = hours ? 'Edit attendance' : output ? 'Review daily output' : 'Review assessed mistakes';
        byId('editCellSubtitle').textContent = formal + ' · ' + payload.year + '-' +
            String(payload.month).padStart(2, '0') + (day ? '-' + day.padStart(2, '0') : '');
        input.value = val;
        input.hidden = output;
        input.required = !output;
        input.inputMode = hours ? 'text' : 'numeric';
        byId('inputLabel').hidden = output;
        byId('inputLabel').textContent = hours ? 'Hours or leave code' : 'Assessed mistakes for this month';
        note.required = !hours;
        note.value = '';
        byId('reasonFields').hidden = hours;
        error.classList.add('d-none');
        delta.textContent = '';
        summary.textContent = hours ? '' : 'Checking source records…';
        save.disabled = !hours;
        save.textContent = hours ? 'Save attendance' : 'Save correction';
        modal.addEventListener('hidden.bs.modal', () => cell.focus({preventScroll: true}), {once: true});
        bootstrap.Modal.getOrCreateInstance(modal).show();
        if (hours) {
            ['8', '10', '12', 'AL', 'MC', 'PH', 'NW'].forEach(value => preset(value));
            return;
        }
        try {
            const state = await post('/api/corrections/preview', payload);
            if (current !== payload) return;
            if (state.count !== Number(val)) throw new Error('The count changed. Refresh the dashboard to review it.');
            review = state;
            if (output) showUnits();
            else {
                summary.textContent = state.output + ' assessed units · ' + state.source +
                    ' source mistakes. This changes AE results and incentives. Dated rejection records stay unchanged.';
                if (state.count !== state.source) preset(state.source, 'Restore source count');
            }
            updateCount();
        } catch (err) {
            if (current === payload) showError(err.message);
        }
    }

    list.addEventListener('change', updateCount);
    input.addEventListener('input', updateCount);
    modal.addEventListener('shown.bs.modal', () => {
        if (!input.hidden) input.select();
        else list.querySelector('input')?.focus();
    });
    // The daily table and its controls arrive after the dashboard loads.
    const daily = document.querySelector('[data-panel="daily"]');
    daily.addEventListener('click', event => {
        const toggle = byId('editDailyCells');
        if (event.target.closest('#editDailyCells')) {
            const enabled = toggle.classList.toggle('active');
            toggle.setAttribute('aria-pressed', String(enabled));
            byId('dailyGesture').textContent = enabled ? 'Click' : 'Double-click';
        } else if (toggle?.classList.contains('active') && event.target.matches('.editable-cell')) {
            openEditor(event.target);
        }
    });
    daily.addEventListener('dblclick', event => {
        if (event.target.matches('.editable-cell') && !byId('editDailyCells').classList.contains('active')) {
            openEditor(event.target);
        }
    });
    document.addEventListener('keydown', event => {
        const cell = event.target;
        if (!cell.matches('.editable-cell')) return;
        if (event.key === 'Enter') openEditor(cell);
        if (event.key !== 'ArrowLeft' && event.key !== 'ArrowRight') return;
        const next = event.key === 'ArrowLeft' ? cell.previousElementSibling : cell.nextElementSibling;
        if (!next?.matches('.editable-cell')) return;
        event.preventDefault();
        cell.parentElement.querySelector('.editable-cell[tabindex="0"]').tabIndex = -1;
        next.tabIndex = 0;
        next.focus();
    });
    document.querySelectorAll('.review-count').forEach(cell => cell.addEventListener('click', () => openEditor(cell)));
    byId('editCellForm').addEventListener('submit', async event => {
        event.preventDefault();
        if (!current || save.disabled) return;
        save.disabled = true;
        error.classList.add('d-none');
        try {
            await post('/api/update_cell', {...current, version: review?.version, included: selected(),
                reason: note.value.trim(), value: input.value.trim()});
            location.reload();
        } catch (err) {
            showError(err.message);
            save.disabled = false;
        }
    });
})();
