(() => {
    'use strict';
    const data=JSON.parse(document.getElementById('tatReviewData').textContent);
    const $=id=>document.getElementById(id);
    const selections=[...document.querySelectorAll('[data-tat-unit]')];
    const originals=new Map(data.units.map(u=>[u.id,u]));
    let previewToken=null;
    let revision=0;
    const roundEven=value=>{const floor=Math.floor(value),fraction=value-floor;return fraction===0.5?(floor%2===0?floor:floor+1):Math.round(value);};
    const status=value=>value===null?'N/A':value===1?'Met':'Late';
    const changes=()=>selections.map(select=>({id:Number(select.dataset.tatUnit),value:select.value==='inherit'?null:Number(select.value)})).filter(choice=>choice.value!==originals.get(choice.id).override);
    const error=message=>{$('tatReviewError').textContent=message;$('tatReviewError').hidden=!message;};
    function invalidate() {
        revision++;
        previewToken=null;$('tatConfirmation').hidden=true;
        const proposed=new Map(changes().map(c=>[c.id,c.value]));
        let numerator=0,weights=0;
        $('tatCategoryCounts').replaceChildren();
        data.categories.forEach(category=>{
            const units=data.units.filter(u=>u.category===category.key.toUpperCase());
            const met=units.filter(u=>{
                const value=proposed.has(u.id)?proposed.get(u.id):u.override;
                return (u.exception?1:value===null?u.base_mos:value)===1;
            }).length;
            if (units.length) {numerator+=roundEven(met/units.length*100)*(category.weight/100);weights+=category.weight/100;}
            const label=document.createElement('div');label.className='border rounded p-3';
            label.textContent=`${category.label}: ${met}/${units.length} selected${Object.hasOwn(data.desired,category.label)?` · simulator target ${data.desired[category.label]}/${units.length}`:''}`;
            $('tatCategoryCounts').append(label);
        });
        $('tatProjected').textContent=weights?`${roundEven(numerator/weights)}%`:'N/A';
        $('tatChanged').textContent=proposed.size;
    }
    selections.forEach(select=>select.addEventListener('change',invalidate));
    $('tatJustification').addEventListener('input',()=>{revision++;previewToken=null;$('tatConfirmation').hidden=true;});
    async function post(route,body) {
        const response=await fetch(route,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(body)});
        const result=await response.json().catch(()=>({error:`Review failed (${response.status}). Refresh the page and resolve any pending assessed-quality reviews in Team.`}));
        if (!response.ok) throw new Error(result.error || 'Unable to save the adjustment.');
        return result;
    }
    $('tatReviewButton').onclick=async()=>{
        error('');$('tatReviewButton').disabled=true;previewToken=null;$('tatConfirmation').hidden=true;
        try {
            const selected=changes();
            const justification=$('tatJustification').value.trim();
            if (!selected.length) throw new Error('Choose at least one unit with a changed assessment.');
            if (!justification) throw new Error('Enter a justification before reviewing.');
            const reviewedRevision=revision;
            const result=await post('/api/tat-adjustments/preview',{eid:data.eid,period:data.period,version:data.version,changes:selected,justification,desired:data.desired});
            if (reviewedRevision!==revision) throw new Error('The selection or justification changed. Review the updated choices again.');
            previewToken=result.token;
            $('tatConfirmedScore').textContent=`${data.period}: ${result.before.tat??'N/A'}% → ${result.after.tat??'N/A'}% · ${result.units.length} selected unit(s)`;
            $('tatConfirmedReason').textContent=result.justification;
            $('tatConfirmedUnits').replaceChildren();
            result.units.forEach(unit=>{
                const row=document.createElement('tr');
                [`#${unit.id}`,`${unit.model} / ${unit.serial}`,status(unit.before),status(unit.after),unit.action].forEach(value=>{const cell=document.createElement('td');cell.textContent=value;row.append(cell);});
                $('tatConfirmedUnits').append(row);
            });
            $('tatConfirmation').hidden=false;
        } catch (e) {error(e.message);} finally {$('tatReviewButton').disabled=false;}
    };
    $('tatApplyButton').onclick=async()=>{
        if (!previewToken) return;
        $('tatApplyButton').disabled=true;error('');
        selections.forEach(select=>select.disabled=true);$('tatJustification').disabled=true;$('tatReviewButton').disabled=true;
        try {const result=await post('/api/tat-adjustments/apply',{token:previewToken});location.assign(result.redirect);}
        catch(e) {error(e.message);previewToken=null;$('tatConfirmation').hidden=true;$('tatApplyButton').disabled=false;selections.forEach(select=>select.disabled=false);$('tatJustification').disabled=false;$('tatReviewButton').disabled=false;}
    };
    invalidate();
})();
