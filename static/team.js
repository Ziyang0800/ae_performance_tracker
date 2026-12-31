(() => {
  'use strict';
  const data = JSON.parse(document.getElementById('teamData').textContent);
  const people = data.people;
  const $ = id => document.getElementById(id);
  const esc = value => String(value ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const labels = {join:'Joined',rejoin:'Rejoined',depart:'Departed',train:'Started training',activate:'KPI activated',transfer:'Station transfer',role:'Role change',legacy_transfer:'Original station assignment',assignment_corrected:'Station assignment corrected'};
  const stations = Object.fromEntries([...$('stationFilter').options].map(o => [o.value,o.textContent]));
  let selected = people.find(p=>String(p.id)===data.selected) || people.find(p=>p.state==='active') || people[0];
  let status = selected?.state==='departed' ? 'departed' : 'current';
  let hiring=false, reviewing=false, qualityOnly=false, payload=null;
  function initials(p) { return p.formal_name.split(/\s+/).slice(0,2).map(s=>s[0]).join(''); }
  function badge(p) { return `<span class="tw-badge ${esc(p.state)}">${esc(p.status)}</span>`; }
  function render() {
    const query=$('rosterSearch').value.trim().toLowerCase();
    const list=people.filter(p=>(status==='current'?!['departed','scheduled'].includes(p.state):p.state===status)&&
      (!query||`${p.formal_name} ${p.username}`.toLowerCase().includes(query))&&
      (!$('stationFilter').value||String(p.current_station_id)===$('stationFilter').value)&&
      (!$('roleFilter').value||p.role===$('roleFilter').value));
    $('rosterBody').innerHTML=list.map(p=>`<tr class="${p.id===selected?.id?'tw-selected':''} ${p.state==='training'?'tw-training':''}"><td><div class="tw-person"><span class="tw-avatar">${esc(initials(p))}</span><div><button class="tw-name" data-person="${p.id}">${esc(p.formal_name)}</button><div class="tw-sub">${p.events.some(e=>e.action==='rejoin'&&!e.voided_at)?'Rejoined · ':''}${esc(p.role)} · ${esc(p.username)}</div></div></div></td><td>${badge(p)}</td><td class="tw-station-col">${esc(p.current_station)}</td><td class="tw-start-col">${esc(p.current_start||'Not recorded')}</td><td><button class="tw-arrow" data-person="${p.id}" aria-label="View ${esc(p.formal_name)}">›</button></td></tr>`).join('');
    $('noStaff').hidden=!!list.length;
    $('rosterCountText').textContent=`Showing ${list.length} staff member${list.length===1?'':'s'}`;
    const counts={current:people.filter(p=>!['departed','scheduled'].includes(p.state)).length};
    for(const key of ['active','training','departed','scheduled']) counts[key]=people.filter(p=>p.state===key).length;
    $('rosterSummary').textContent=`${counts.current} current staff · ${counts.departed} departed`;
    document.querySelectorAll('[data-status]').forEach(b=>{b.classList.toggle('active',b.dataset.status===status);b.setAttribute('aria-pressed',b.dataset.status===status);$('count-'+b.dataset.status).textContent=counts[b.dataset.status]});
    document.querySelectorAll('[data-person]').forEach(b=>b.onclick=()=>{selected=people.find(p=>p.id===Number(b.dataset.person));render();profile()});
  }
  function profile() {
    if(!selected) return;
    const p=selected;
    const stationMissing = !p.current_station_id && p.role==='AE' && ['active','training'].includes(p.state);
    const target = p.custom_target_pi != null ? 'Individual override' : 'Station default';
    const value = p.custom_target_pi ?? (p.current_station_id ? p.default_station_target : null);
    const original=[...(p.resigned_date?[{action:'depart',effective_date:p.resigned_date,note:'Original profile',details:'{}'}]:[]),...(p.activation_date?[{action:'activate',effective_date:p.activation_date,note:'Original profile',details:'{}'}]:[]),...(p.joined_date?[{action:'join',effective_date:p.joined_date,note:'Original profile',details:'{}'}]:[])];
    const events=[...p.events,...(!p.managed?original:[])].sort((a,b)=>b.effective_date.localeCompare(a.effective_date));
    $('staffProfile').innerHTML=`<div class="tw-profile-head"><div class="tw-eyebrow">Staff profile · ${p.managed?'Dated history':'Original profile'}</div><div class="tw-identity"><span class="tw-avatar">${esc(initials(p))}</span><div><h2>${esc(p.formal_name)}</h2><div class="tw-sub">${esc(p.username)}</div></div></div>${badge(p)}${data.canEdit ? '<button class="btn btn-primary" id="recordChange">Record change <span class="float-end">＋</span></button>' : ''}</div><div class="tw-profile-body"><div class="tw-labelrow"><span>Assigned station</span><strong class="${stationMissing?'text-warning-emphasis':''}">${stationMissing?'Assignment needed':esc(p.current_station)}</strong></div><div class="tw-labelrow"><span>Current P.I. target</span><strong>${value==null?'Unassigned':esc(value)+' \u00b7 '+target}</strong></div><div class="tw-labelrow"><span>Role / Shift</span><span>${esc(p.role)} / ${esc(p.shift_hours)}h</span></div><div class="tw-labelrow"><span>Current service started</span><span>${esc(p.current_start||'Not recorded')}</span></div><div class="tw-labelrow"><span>KPI start date</span><span>${esc(p.kpi_start||'Not yet activated')}</span></div><div class="tw-profile-actions">${data.canEdit ? '<button id="editProfile" class="tw-text-button">Edit profile</button>' : ''}<a href="/history?mode=engineer&target=${p.id}&show_resigned=1">Performance history ↗</a></div><a class="tw-text-button d-block my-3" href="/team/targets/engineer/${p.id}">P.I. target history${data.canEdit ? ' / record change' : ''} ↗</a><h3 class="tw-timeline-title">Employment timeline</h3><ol class="tw-timeline">${events.map(e=>{const details=JSON.parse(e.details||'{}');return `<li class="${e.voided_at?'tw-event-voided':''}"><time>${esc(e.effective_date)}</time><strong>${esc(labels[e.action]||e.action)}${e.action==='role'?' · '+esc(details.from_role+' → '+details.to_role):''}${details.station_id?' · '+esc(stations[details.station_id]||'Station'):''}</strong><p>${esc(e.note)}</p>${e.voided_at?`<p>Corrected: ${esc(e.void_reason)}</p>`:''}${e.created_at?`<p>Recorded ${esc(e.created_at)} UTC</p>`:''}</li>`}).join('')||'<li><p>No employment dates recorded.</p></li>'}</ol>${p.activity.length?`<div class="tw-activity"><h3 class="tw-timeline-title">Recorded activity</h3>${p.activity.map(x=>`<div class="tw-labelrow"><span>${esc(x.label)}</span><strong>${x.count}</strong></div>`).join('')}<a href="/export_engineer_calibrations/${p.id}" class="tw-text-button">Download original unit records ↗</a></div>`:''}</div><div class="tw-profile-footer">${p.managed?'Service periods and corrections are retained.':'Original dates retained. Missing history is not inferred.'}</div>`;
    if (!data.canEdit) return;
    $('recordChange').onclick=()=>openChange(false);
    $('editProfile').onclick=()=>{
      const b=document.createElement('button');
      Object.assign(b.dataset,{id:p.id,formal:p.formal_name,display:p.display_name||'',username:p.username||'',stationId:p.station_id||'',shift:p.shift_hours,customPi:p.custom_target_pi??'',defaultPi:p.default_station_target||'',track:p.track_performance?'1':'0',joined:p.joined_date||'',activation:p.activation_date||'',resigned:p.resigned_date||''});
      openEditModal(b);
      ['edit_joined_date','edit_activation_date','edit_resigned_date'].forEach(id=>$(id).readOnly=p.managed);
      if($('edit_staff_role')) $('edit_staff_role').value=p.role;
      $('editLifecycleHelp')?.remove();
      if(p.managed){const note=document.createElement('p');note.id='editLifecycleHelp';note.className='small text-muted mt-3';note.textContent='Employment dates are retained in the timeline. Use Record change for departures, training and rejoining.';$('edit_resigned_date').after(note)}
    };
  }
  document.querySelectorAll('[data-status]').forEach(b=>b.onclick=()=>{status=b.dataset.status;render()});
  ['rosterSearch','stationFilter','roleFilter'].forEach(id=>$(id).addEventListener('input',render));
  const openChange = data.canEdit ? setupChangeDialog() : null;
  function setupChangeDialog() {
    const dialog=$('changeDialog');
    const impact={role:'The new role starts on this date. Only active AE dates count for assessed KPIs. Admin attendance and units stay on file and are excluded from AE incentives. This does not grant website access.',hire:'A first service period begins. New hires start under training unless you choose KPI active.',transfer:'The destination station applies by reporting month. Earlier assignments stay in the timeline; station TAT rules follow that month’s assignment.',train:'Training activity stays recorded separately. It is excluded from assessed KPI output, time, TAT and quality until activation.',activate:'Assessed KPI activity begins on this date. Earlier training activity stays available separately.',depart:'This date is the last working day, included in the service period. Activity after it stays stored outside assessed KPIs.',rejoin:'A second service period begins. Earlier employment, departure and the gap between periods remain in history.',void:'The entry is retained with a correction reason. Reports recalculate from the remaining valid history. Record the replacement change afterwards.'};
    function updateFields(keepDate=false) {
      const action=hiring?'hire':$('changeType').value;
      const transfer=action==='transfer';
      $('changeDate').type=transfer?'month':'date';
      const now=new Date();const today=[now.getFullYear(),String(now.getMonth()+1).padStart(2,'0'),String(now.getDate()).padStart(2,'0')].join('-');
      if(!keepDate) $('changeDate').value=action==='role'?'':today.slice(0,transfer?7:10);
      $('changeDateLabel').textContent=transfer?'Effective reporting month':action==='depart'?'Last working day':action==='role'?'First day in the new role':'Effective date';
      $('effectiveWrap').hidden=action==='void';$('changeDate').required=action!=='void';
      $('roleWrap').hidden=action!=='role';$('roleDirection').required=action==='role';
      $('destinationWrap').hidden=!['transfer','hire','rejoin'].includes(action);
      $('initialWrap').hidden=!['hire','rejoin'].includes(action);
      $('eventWrap').hidden=action!=='void';$('changeNote').required=['void','role'].includes(action);
      $('reasonHint').textContent=$('changeNote').required?'(required)':'(optional)';
      $('changeImpact').textContent=impact[action];
    }
    function error(message) {$('changeError').textContent=message;$('changeError').hidden=!message;}
    function showChangeDialog(add) {
      hiring=add;qualityOnly=false;reviewing=false;payload=null;error('');
      $('changePerson').textContent=add?'New employment record':selected.formal_name;
      $('changeTitle').textContent=add?'Add staff member':'Record a staff change';
      $('hireFields').hidden=!add;$('newFormal').required=add;$('newUsername').required=add;
      $('changeTypeWrap').hidden=add;$('changeFields').hidden=false;$('changeReview').hidden=true;
      $('changeBack').textContent='Cancel';$('changeNext').textContent='Review impact →';
      $('changeType').value=selected?.state==='departed'?'rejoin':'transfer';
      $('roleDirection').value='';$('initialStatus').value='training';$('changeNote').value='';$('changeStation').value=selected?.current_station_id||'';
      $('eventId').innerHTML=(selected?.events||[]).filter(e=>!e.voided_at&&(e.action==='role'||!e.note.endsWith('baseline'))&&e.action!=='assignment_corrected').map(e=>`<option value="${e.id}">${esc(e.effective_date+' · '+(labels[e.action]||e.action))}</option>`).join('');
      updateFields();dialog.showModal();
    }
    $('addStaff').onclick=()=>openChange(true);$('changeType').onchange=()=>updateFields();
    dialog.querySelector('.tw-close').onclick=()=>dialog.close();
    $('changeBack').onclick=()=>{if(!reviewing||qualityOnly)dialog.close();else{reviewing=false;$('changeFields').hidden=false;$('changeReview').hidden=true;$('changeReview').replaceChildren();$('newFormal').required=hiring;$('newUsername').required=hiring;updateFields(true);$('changeNext').textContent='Review impact →';$('changeBack').textContent='Cancel';error('')}};
    async function send(body) {
      const response=await fetch('/team/change',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({...body,token:data.token})});
      const result=await response.json();if(!response.ok)throw new Error(result.error||'Unable to record this change.');return result;
    }
    function reviewFields(reviews) {
      return reviews.map(r=>`<div class="tw-review-field"><strong>${esc(r.name)} · ${r.year}-${String(r.month).padStart(2,'0')}</strong><p>Original mistakes: ${r.source_total}. Dated rejection records: ${r.dated_count}. Confirm the count that belongs to assessed dates.</p><label for="review-${r.engineer_id}-${r.year}-${r.month}">Assessed mistakes</label><input required class="form-control" id="review-${r.engineer_id}-${r.year}-${r.month}" data-quality="${r.engineer_id}-${r.year}-${r.month}" type="number" min="0" max="${r.source_total}"><label for="reason-${r.engineer_id}-${r.year}-${r.month}">Review reason</label><input required class="form-control" id="reason-${r.engineer_id}-${r.year}-${r.month}" data-quality-note="${r.engineer_id}-${r.year}-${r.month}" maxlength="2000"></div>`).join('');
    }
    function collectReviews() {
      const result={};document.querySelectorAll('[data-quality]').forEach(i=>{result[i.dataset.quality]={count:Number(i.value),note:document.querySelector(`[data-quality-note="${i.dataset.quality}"]`).value}});return result;
    }
    $('changeForm').onsubmit=async e=>{
      e.preventDefault();error('');$('changeNext').disabled=true;
      try {
        if(reviewing) {
          const result=await send({...payload,quality_reviews:collectReviews(),commit:true});
          window.location.href='/team?selected='+result.engineer_id;return;
        }
        payload={action:hiring?'hire':$('changeType').value,engineer_id:selected?.id,version:selected?.version,effective_date:$('changeDate').value,
          station_id:$('changeStation').value,to_role:$('roleDirection').value,initial_status:$('initialStatus').value,note:$('changeNote').value,event_id:$('eventId').value,
          formal_name:$('newFormal').value,username:$('newUsername').value,role:$('newRole').value,shift_hours:$('newShift').value};
        const result=await send(payload);
        reviewing=true;$('changeFields').hidden=true;$('changeReview').hidden=false;
        // Hidden required controls must not block the review/commit step.
        $('roleDirection').required=false;$('changeDate').required=false;$('newFormal').required=false;$('newUsername').required=false;$('changeNote').required=false;
        $('changeReview').innerHTML=`<h2>Review reporting impact</h2><p class="mt-3">${esc(result.name)}</p><div class="tw-labelrow"><span>Change</span><strong>${esc(hiring?'New hire':payload.action==='role'?$('roleDirection').selectedOptions[0].textContent:$('changeType').selectedOptions[0].textContent)}</strong></div><div class="tw-labelrow"><span>${payload.action==='transfer'?'Reporting month':'Effective date'}</span><strong>${esc(payload.action==='void'?$('eventId').selectedOptions[0]?.textContent:payload.effective_date)}</strong></div>${['hire','rejoin','transfer'].includes(payload.action)?`<div class="tw-labelrow"><span>Station</span><strong>${esc(stations[payload.station_id]||'Unassigned')}</strong></div>`:''}${['hire','rejoin'].includes(payload.action)?`<div class="tw-labelrow"><span>Initial status</span><strong>${payload.initial_status==='active'?'KPI active':'Under training'}</strong></div>`:''}<div class="tw-impact"><strong>Current status after saving: ${esc(result.status)}</strong><p>${esc(impact[payload.action])}</p><p>${esc(result.impact)}</p></div>${reviewFields(result.quality_reviews)}`;
        $('changeNext').textContent='Confirm change';$('changeBack').textContent='← Back';
      } catch(exc) {error(exc.message)} finally {$('changeNext').disabled=false;}
    };
    if($('reviewQuality')) $('reviewQuality').onclick=()=>{
      openChange(false);qualityOnly=true;reviewing=true;payload={action:'review_quality',engineer_id:selected?.id,version:selected?.version};
      $('changeTitle').textContent='Review assessed quality';$('changeFields').hidden=true;$('changeReview').hidden=false;
      $('changeDate').required=false;$('changeReview').innerHTML=reviewFields(data.pending_quality);
      $('changeNext').textContent='Confirm reviewed counts';
    };
    return showChangeDialog;
  }
  const publishTab = b => {
    sessionStorage.setItem('teamSettingsTab',b.id);
    const view=b.id.replace('-tab','');
    const isSettings = key => ['display','kpi'].includes(key);
    $('teamTitle').textContent = isSettings(view) ? 'Settings' : 'Team';
    if ($('addStaff')) $('addStaff').hidden = view !== 'staff';
    document.querySelectorAll('.tw-tabs [data-bs-toggle=tab]').forEach(tab => {
      tab.hidden = isSettings(tab.id.replace('-tab','')) !== isSettings(view);
    });
    const url=new URL(location.href);url.searchParams.set('view',view);url.hash='';history.replaceState(null,'',url);
    document.dispatchEvent(new CustomEvent('workspace-tab-changed',{detail:view}));
  };
  document.querySelectorAll('.tw-tabs [data-bs-toggle=tab]').forEach(b=>b.addEventListener('shown.bs.tab',()=>publishTab(b)));
  const requestedView=new URLSearchParams(location.search).get('view') || location.hash.slice(1);
  const requestedTab=document.getElementById(requestedView+'-tab');
  const savedTab=requestedTab ? requestedTab.id : sessionStorage.getItem('teamSettingsTab');
  if(savedTab&&document.getElementById(savedTab)&&!data.selected) bootstrap.Tab.getOrCreateInstance(document.getElementById(savedTab)).show();
  publishTab(document.querySelector('.tw-tabs .active'));
  render();profile();
})();
