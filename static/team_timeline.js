(() => {
  'use strict';
  const timeline = JSON.parse(document.getElementById('teamData').textContent).timeline;
  const $ = id => document.getElementById(id);
  const esc = value => String(value ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const labels = {join:'Joined',rejoin:'Rejoined',depart:'Departed (last working day)',train:'Started training',activate:'KPI activated',transfer:'Station transfer',role:'Role change',legacy_transfer:'Original station assignment'};
  const statusLabels = {active:'KPI active',training:'Under training',support:'Support'};
  const stamp = text => Date.parse(text + 'T00:00:00Z');
  const iso = number => new Date(number).toISOString().slice(0,10);
  const day = 86400000;
  const firstYear = Number(timeline.start.slice(0,4)), thisYear = Number(timeline.today.slice(0,4));
  for (let year = thisYear; year >= firstYear; year--) {
    const option = document.createElement('option'); option.value = year; option.textContent = year; $('timelineYear').append(option);
  }
  $('timelineFrom').value = timeline.start;
  $('timelineTo').value = timeline.today;
  $('timelineFrom').max = $('timelineTo').max = timeline.today;
  let items = [];
  function detail(person, item) {
    $('timelineEventTitle').textContent = item.events ? 'Recorded changes' : item.action ? labels[item.action] || item.action : statusLabels[item.status];
    const when = item.events ? item.date : item.action ? (item.precision === 'month' ? item.date.slice(0,7) + ' (effective reporting month)' : item.date) : item.start_date + ' to ' + (item.end_date > timeline.today ? 'today (ongoing)' : item.end_date);
    $('timelineEventBody').innerHTML = `<strong>${esc(person.name)}</strong><p class="mt-3">${esc(when)}</p>${item.station?`<p>Station: ${esc(item.station)}</p>`:''}${item.note?`<p>${esc(item.note)}</p>`:''}${item.events?`<ul>${item.events.map(event=>`<li class="mb-3"><strong>${esc(labels[event.action]||event.action)}</strong><br>${esc(event.precision==='month'?event.date.slice(0,7)+' (effective reporting month)':event.date)}${event.station?' · '+esc(event.station):''}${event.note?'<br>'+esc(event.note):''}</li>`).join('')}</ul>`:''}${person.history_incomplete?'<p class="text-muted small">History incomplete. This view uses recorded dates only.</p>':''}`;
    $('timelineProfileLink').href = '/team?selected=' + person.id;
    $('timelineDialog').showModal();
  }
  function render() {
    const from = $('timelineFrom').value, to = $('timelineTo').value;
    if (!from || !to || from > to || to > timeline.today) {
      $('timelineMessage').textContent = 'Choose a valid date range ending on or before today.';
      $('timelineCanvas').replaceChildren(); return;
    }
    $('timelineCanvas').classList.toggle('ends-today',to === timeline.today);
    const start = stamp(from), finish = stamp(to) + day, span = finish - start;
    const pos = number => Math.max(0, Math.min(100, (number-start) / span * 100));
    const width = Math.max(1000, Math.min(12000, span/day * 1.2));
    const query = $('timelineSearch').value.toLowerCase().trim();
    const station = $('timelineStation').value;
    const eventType = $('timelineEvent').value;
    const matches = e => {
      if (eventType === 'admin') return e.action === 'role' && e.to_role === 'Admin';
      if (eventType === 'join') return ['join','rejoin'].includes(e.action);
      if (eventType === 'transfer') return ['transfer','legacy_transfer'].includes(e.action);
      return e.action === eventType;
    };
    const staff = timeline.staff.filter(person =>
      (!eventType || person.events.some(e=>e.date>=from && e.date<=to && matches(e)) ||
        (eventType==='train' && person.segments.some(s=>s.status==='training' && s.start_date<=to && s.end_date>=from))) &&
      (!query || `${person.name} ${person.username}`.toLowerCase().includes(query)) &&
      (!$('timelineStatus').value || person.state === $('timelineStatus').value) &&
      (!station || person.station === station || person.events.some(event => event.station === station && event.date <= to)) &&
      (!person.segments.length || (person.history_incomplete && !person.events.some(e=>e.action==='join'&&e.date<=to)) || person.segments.some(segment => segment.start_date <= to && segment.end_date >= from) || person.events.some(event => event.date >= from && event.date <= to)));
    const yearTicks = [];
    for (let year = Number(from.slice(0,4)); year <= Number(to.slice(0,4)); year++) {
      const x = pos(Math.max(start, stamp(year + '-01-01')));
      yearTicks.push(`<span class="tl-year" style="left:${x}%">${year}</span>`);
    }
    const ticks = [];
    const monthStep = span/day > 3650 ? 12 : span/day > 1500 ? 3 : 1;
    let tick = new Date(start); tick.setUTCDate(1);
    while (tick.getTime() < finish) {
      if (tick.getTime() >= start) ticks.push(`<span class="tl-month" style="left:${pos(tick.getTime())}%">${esc(tick.toLocaleDateString('en',{month:'short',timeZone:'UTC'}))}</span>`);
      tick.setUTCMonth(tick.getUTCMonth()+monthStep);
    }
    items = [];
    const rows = staff.map(person => {
      const bars = person.segments.filter(segment => segment.start_date <= to && segment.end_date >= from).map(segment => {
        const x = pos(stamp(segment.start_date)), end = segment.end_date === '9999-12-31' ? finish : stamp(segment.end_date)+day;
        const item = items.push([person,segment])-1;
        return `<button class="tl-bar ${esc(segment.status)}" style="left:${x}%;width:${Math.max(.15,pos(end)-x)}%" data-timeline-item="${item}" aria-label="${esc(person.name+', '+statusLabels[segment.status]+', '+segment.start_date+' to '+(segment.end_date>timeline.today?'today':segment.end_date))}"></button>`;
      }).join('');
      const byDate = new Map();
      person.events.filter(event=>event.date>=from&&event.date<=to).forEach(event=>{
        if (!byDate.has(event.date)) byDate.set(event.date, []);
        byDate.get(event.date).push(event);
      });
      const markers = [...byDate].map(([when, events], index) => {
        const primary = events.find(e=>e.action==='depart') || events.find(e=>['join','rejoin'].includes(e.action)) || events[0];
        const event = events.length===1 ? events[0] : {date:when,events};
        const item = items.push([person,event])-1;
        const title = events.length===1 ? `${labels[event.action]||event.action}: ${event.precision==='month'?event.date.slice(0,7)+' (reporting month)':event.date}${event.station?' · '+event.station:''}` : `${events.length} recorded changes on ${when}: ${events.map(e=>labels[e.action]||e.action).join(', ')}`;
        return `<button class="tl-marker ${esc(primary.action)} lane-${index%2}" style="left:${Math.min(99.6,Math.max(.4,pos(stamp(when))))}%" data-timeline-item="${item}" title="${esc(title)}" aria-label="${esc(person.name+', '+title)}"></button>`;
      }).join('');
      return `<div class="tl-row"><div class="tl-person"><a href="/team?selected=${person.id}">${esc(person.name)}</a><small>${esc(person.station)}${person.history_incomplete?' · History incomplete':''}</small></div><div class="tl-track" style="width:${width}px">${bars}${markers}${!bars?'<span class="tl-unknown">No service dates recorded in this range</span>':''}</div></div>`;
    }).join('');
    $('timelineCanvas').innerHTML = `<div class="tl-axis"><div class="tl-person">Staff member</div><div class="tl-track" style="width:${width}px">${yearTicks.join('')}${ticks.join('')}<span class="tl-end">${esc(to===timeline.today?'Today':to)}</span></div></div>${rows || '<p class="p-4 text-muted">No staff match this date range and these filters.</p>'}`;
    for (const bar of $('timelineCanvas').querySelectorAll('.tl-bar')) bar.title = bar.getAttribute('aria-label');
    $('timelineMessage').textContent = `${staff.length} staff · ${from} to ${to}. Select a marker to see its exact date.`;
    document.querySelectorAll('[data-timeline-item]').forEach(button => button.onclick = () => detail(...items[Number(button.dataset.timelineItem)]));
  }
  $('timelineYear').onchange = () => {
    const year = $('timelineYear').value;
    if (year.startsWith('recent-')) return recent(Number(year.slice(7)));
    $('timelineFrom').value = year ? year+'-01-01' : timeline.start;
    $('timelineTo').value = year ? (year === String(thisYear) ? timeline.today : year+'-12-31') : timeline.today;
    render();
  };
  ['timelineFrom','timelineTo'].forEach(id => $(id).onchange = () => { $('timelineYear').value='custom'; render(); });
  ['timelineStation','timelineStatus','timelineEvent','timelineSearch'].forEach(id => $(id).addEventListener('input', render));
  const upcoming = timeline.staff.flatMap(p=>p.events.filter(e=>e.date>timeline.today).map(e=>({name:p.name,...e})))
    .sort((a,b)=>a.date.localeCompare(b.date));
  const list = $('upcomingEvents');
  if (upcoming.length) {
    list.hidden = false;
    list.querySelector('summary').textContent = 'Upcoming changes across all staff (' + upcoming.length + ')';
    for (const e of upcoming) {
      const li = document.createElement('li');
      li.textContent = [e.precision==='month'?e.date.slice(0,7):e.date,e.name,labels[e.action],e.to_role || e.station].filter(Boolean).join(' \u00b7 ');
      list.querySelector('ul').append(li);
    }
  }
  $('timelineRecent').onclick = () => recent(12);
  function recent(months) {
    const start = new Date(stamp(timeline.today));
    start.setUTCMonth(start.getUTCMonth()-months+1,1);
    $('timelineFrom').value = iso(+start);
    $('timelineToday').click();
    $('timelineYear').value = 'recent-' + months;
  }
  const latest = () => { $('timelineScroll').scrollLeft=$('timelineScroll').scrollWidth; };
  $('timeline-tab').addEventListener('shown.bs.tab', latest);
  $('timelineToday').onclick = () => { $('timelineTo').value=timeline.today; $('timelineYear').value='custom'; render(); latest(); };
  ['timelineClose','timelineDone'].forEach(id => $(id).onclick=()=>$('timelineDialog').close());
  recent(12);
  if ($('timeline-pane').classList.contains('active')) latest();
  if (location.hash === '#timeline') $('timeline-tab').click();
})();
