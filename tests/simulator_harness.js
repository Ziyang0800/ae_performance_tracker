const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const payload = JSON.parse(fs.readFileSync(0, 'utf8'));
const elements = new Map();
const document = {
    getElementById(id) {
        if (!elements.has(id)) elements.set(id, {
            innerText: '', innerHTML: '', value: '0', className: '', children: [],
            appendChild(child) { this.children.push(child); },
            addEventListener() {}
        });
        return elements.get(id);
    },
    createElement() { return {}; },
    addEventListener() {},
    querySelectorAll() { throw new Error('Simulator must not scrape ledger cells'); }
};
vm.runInNewContext(payload.script + `
    initSimulation();
    assert.equal(simLedgerData.length, 2);
    assert.equal(document.getElementById('simMonthSelect').children.length, 2);
    assert.equal(document.getElementById('simResultTat').innerText, '75%');
    assert.equal(document.getElementById('simDeltaTat').innerText, '+0%');
    updateSimFromInput('ete', 999);
    assert.equal(simState.ete.met, 4);
    assert.equal(document.getElementById('simNum_ete').value, 4);
    assert.equal(document.getElementById('simResultTat').innerText, '100%');
    resetCurrentSimulation();
    assert.equal(document.getElementById('simResultTat').innerText, '75%');
    assert.equal(simHistory[0].sim_cats.ete.met, 3);
    updateSimFromInput('ete', -2);
    assert.equal(simState.ete.met, 0);
    document.getElementById('simMonthSelect').value = '1';
    loadSimulationMonth();
    assert.equal(document.getElementById('simResultTat').innerText, '75%');
    for (const item of cases) {
        simState = item.cats;
        activeSimMonth = {tat: 'test', tat_num: item.expected};
        calculateSimulation();
        assert.equal(document.getElementById('simResultTat').innerText,
            item.expected === null ? 'N/A' : item.expected + '%', JSON.stringify(item));
        assert.equal(document.getElementById('simDeltaTat').innerText,
            item.expected === null ? '0%' : '+0%');
    }
    assert.equal(document.getElementById('simStatusBadge').innerText, 'No TAT data');
`, { document, assert, cases: payload.cases });
console.log('Simulator: unique months, input bounds, reset, month switching and 3003 rounding cases passed.');
