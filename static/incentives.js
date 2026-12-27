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
    form.addEventListener('change',period);
    period();
    const people = [...document.querySelectorAll('tbody[data-person]')];
    const choices = [...document.querySelectorAll('[data-award]')];
    const search = document.getElementById('awardSearch');
    let filter = 'all';
    function apply() {
        let count = 0, total = 0;
        const term = search.value.trim().toLowerCase();
        const counts = {all:0};
        people.forEach(person => {
            const info = person.dataset;
            const match = info.person.toLowerCase().includes(term);
            if (match) {
                counts.all++;
                counts[info.filter] = (counts[info.filter] || 0) + 1;
            }
            person.hidden = !match || (filter !== 'all' && info.filter !== filter);
            if (!person.hidden) { count++; total += Number(info.amount); }
        });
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
        row.hidden = !row.hidden;
        b.setAttribute('aria-expanded',String(!row.hidden));
    });
    apply();
})();
