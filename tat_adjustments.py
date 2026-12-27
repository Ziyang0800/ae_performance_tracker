"""Explicit, justified unit adjustments layered over immutable imported MOS."""
import hashlib
import json
import re
from contextlib import closing
from datetime import date
import pandas as pd
from flask import abort, g, jsonify, render_template, request, url_for
from itsdangerous import URLSafeTimedSerializer, BadSignature, SignatureExpired


def init_adjustments(conn):
    conn.executescript('''
    CREATE TABLE IF NOT EXISTS tat_adjustment_batches (
        id INTEGER PRIMARY KEY AUTOINCREMENT, engineer_id INTEGER NOT NULL,
        period TEXT NOT NULL, justification TEXT NOT NULL, actor TEXT NOT NULL,
        before_tat INTEGER, after_tat INTEGER,
        created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP);
    CREATE TABLE IF NOT EXISTS tat_adjustment_units (
        id INTEGER PRIMARY KEY AUTOINCREMENT, batch_id INTEGER NOT NULL,
        calibration_id INTEGER NOT NULL, source_hash TEXT NOT NULL,
        source_json TEXT NOT NULL, previous_effective INTEGER, new_mos INTEGER,
        CHECK(new_mos IS NULL OR new_mos IN (0,1)),
        UNIQUE(batch_id,calibration_id));
    CREATE INDEX IF NOT EXISTS idx_tat_adjustment_unit ON tat_adjustment_units(calibration_id,id);
    ''')


def fingerprint(row):
    return hashlib.sha256(json.dumps(dict(row),sort_keys=True,default=str,separators=(',',':')).encode()).hexdigest()


def adjustment_state(conn):
    if not conn.execute("SELECT 1 FROM sqlite_master WHERE name='tat_adjustment_units'").fetchone():
        return {},{}
    cursor=conn.execute('SELECT * FROM main.calibrations WHERE id IN (SELECT calibration_id FROM tat_adjustment_units)')
    columns=[d[0] for d in cursor.description]
    sources={r[0]:dict(zip(columns,r)) for r in cursor}
    rows=conn.execute('''SELECT u.id,u.calibration_id,u.source_hash,u.new_mos,b.justification,b.actor,b.created_at
        FROM tat_adjustment_units u JOIN tat_adjustment_batches b ON b.id=u.batch_id
        WHERE u.id IN (SELECT MAX(id) FROM tat_adjustment_units GROUP BY calibration_id)''').fetchall()
    return {r[1]:dict(id=r[0],source_hash=r[2],new_mos=r[3],justification=r[4],actor=r[5],created_at=r[6]) for r in rows},sources


def apply_unit_adjustments(conn, frame):
    frame['tat_adjustment_applied']=False
    frame['tat_adjustment_stale']=False
    frame['tat_adjustment_reason']=''
    if frame.empty or 'id' not in frame:
        return frame
    states,sources=adjustment_state(conn)
    if not states:
        return frame
    for index, unit_id in frame.loc[frame['id'].isin(states), 'id'].items():
        event=states.get(unit_id)
        if not event or event['new_mos'] is None:
            continue
        source=sources.get(unit_id)
        if source is None or fingerprint(source)!=event['source_hash']:
            frame.at[index,'tat_adjustment_stale']=True
            continue
        frame.at[index,'tat_mos']=event['new_mos']
        frame.at[index,'tat_adjustment_applied']=True
        frame.at[index,'tat_adjustment_reason']=event['justification']
    return frame


def valid_period(value):
    if not re.fullmatch(r'\d{4}-\d{2}',str(value)):
        raise ValueError('Choose a reporting month.')
    return date.fromisoformat(value+'-01')


def score(units, categories, changes=None):
    changes=changes or {}
    result={}
    numerator=weight_sum=0
    for cat in categories:
        rows=[r for r in units if r['category']==cat['key'].upper()]
        met=0
        for row in rows:
            if row['id'] in changes:
                change=changes[row['id']]
                effective=row['base_mos'] if change is None else (1 if row['exception'] else change)
            else:
                effective=row['effective_mos']
            met+=int(effective==1)
        total=len(rows)
        result[cat['label']]=dict(met=met,total=total,weight=cat['weight'])
        if total:
            numerator+=int(round(met/total*100.0))*(cat['weight']/100.0)
            weight_sum+=cat['weight']/100.0
    return dict(tat=round(numerator/weight_sum) if weight_sum else None,categories=result)


def snapshot(conn,eid,period,categories):
    from tat_exceptions import with_tat_status, get_rule
    from reporting_policy import report_eligible
    when=valid_period(period)
    person=conn.execute('SELECT id,formal_name,username FROM main.engineers WHERE id=?',(eid,)).fetchone()
    if person is None:
        raise ValueError('AE not found.')
    if not report_eligible(conn,eid,when.year,when.month):
        raise ValueError('This AE is outside assessed reporting scope for the selected month.')
    eligible=conn.execute('''SELECT * FROM calibrations WHERE LOWER(TRIM(cal_by))=LOWER(TRIM(?))
        AND cal_year=? AND cal_month=? ORDER BY cal_day,id''',(person['username'],when.year,when.month)).fetchall()
    raw=[dict(r) for r in eligible]
    frame=with_tat_status(conn,pd.DataFrame(raw,columns=[d[1] for d in conn.execute('PRAGMA main.table_info(calibrations)')]),when.year,when.month)
    states,_=adjustment_state(conn)
    keys={c['key'].upper() for c in categories}
    units=[]
    for source,(_,effective) in zip(raw,frame.iterrows()):
        category=str(source['category'] or '').strip().upper()
        if category not in keys:
            continue
        event=states.get(source['id'])
        valid=bool(event and event['source_hash']==fingerprint(source))
        units.append(dict(id=source['id'],service_id=source.get('service_id'),model=source.get('model_id') or '',serial=source.get('serial_no') or '',day=source.get('cal_day'),category=category,original_mos=source['mos'],base_mos=1 if effective['tat_exception'] else source['mos'],effective_mos=int(effective['tat_mos']) if pd.notna(effective['tat_mos']) else None,exception=bool(effective['tat_exception']),override=event['new_mos'] if valid else None,stale=bool(effective['tat_adjustment_stale']),event_id=event['id'] if event else None,source_hash=fingerprint(source),source=source))
    digest=fingerprint(dict(person=dict(person),period=period,units=units,station_rule=get_rule(conn)))
    return dict(person=dict(person),period=period,units=units,version=digest,actual=score(units,categories))


def validate_changes(state,data,categories):
    if data.get('version')!=state['version']:
        raise ValueError('Records, rules or adjustments changed. Reload the review before applying.')
    reason=str(data.get('justification','')).strip()
    if not reason or len(reason)>2000:
        raise ValueError('A justification of 1–2,000 characters is required.')
    choices=data.get('changes')
    if not isinstance(choices,list) or not choices or len(choices)>len(state['units']):
        raise ValueError('Select at least one specific unit to adjust.')
    units={u['id']:u for u in state['units']}
    changes={}
    for choice in choices:
        if not isinstance(choice,dict): raise ValueError('Invalid unit selection.')
        uid=choice.get('id');value=choice.get('value')
        if type(uid) is not int or uid not in units or uid in changes:
            raise ValueError('Each selected unit must belong to this AE and reporting month.')
        if value is not None and (type(value) is not int or value not in (0,1)):
            raise ValueError('Choose Met, Late or Use original rules.')
        unit=units[uid]
        if unit['exception'] and value==0:
            raise ValueError('The MXG/VXG/XSG model exception takes priority. This unit cannot be marked Late while the rule applies.')
        if value==unit['override']:
            raise ValueError('Select a changed assessment or clear an existing adjustment.')
        changes[uid]=value
    after=score(state['units'],categories,changes)
    desired=data.get('desired') or {}
    if not isinstance(desired,dict): raise ValueError('Invalid simulator targets.')
    for label,count in desired.items():
        if label not in after['categories'] or type(count) is not int or after['categories'][label]['met']!=count:
            raise ValueError('Selected units do not match the simulator category counts. Update the unit selection or return to the simulator.')
    return changes,reason,after


def audit_history(conn,eid,period=None):
    from reporting_policy import report_eligible
    query='SELECT * FROM tat_adjustment_batches WHERE engineer_id=?'
    params=[eid]
    if period:
        query+=' AND period=?';params.append(period)
    history=[dict(r) for r in conn.execute(query+' ORDER BY period DESC,id DESC',params)]
    latest,sources=adjustment_state(conn)
    for batch in history:
        when=valid_period(batch['period'])
        batch['can_review']=report_eligible(conn,eid,when.year,when.month)
        batch['units']=[dict(r) for r in conn.execute('SELECT id,calibration_id,source_hash,source_json,previous_effective,new_mos FROM tat_adjustment_units WHERE batch_id=? ORDER BY id',(batch['id'],))]
        for unit in batch['units']:
            original=json.loads(unit['source_json'])
            unit.update(model=original.get('model_id') or '',serial=original.get('serial_no') or '',service_id=original.get('service_id'))
            source=sources.get(unit['calibration_id'])
            if not source or fingerprint(source)!=unit['source_hash']:
                unit['source_status']='Source changed or removed — not applied to replacement imports'
            elif latest[unit['calibration_id']]['id']!=unit['id']:
                unit['source_status']='Superseded by a later recorded adjustment'
            else:
                unit['source_status']='Using original rules' if unit['new_mos'] is None else 'Current recorded unit adjustment'
    return history


def register(app,get_reporting_db,categories,get_raw_db):
    signer=URLSafeTimedSerializer(app.secret_key,salt='tat-adjustment-preview')

    @app.get('/history/tat-adjustments/<int:eid>')
    def tat_adjustment_history(eid):
        period=request.args.get('period','')
        if period:
            try: valid_period(period)
            except ValueError: abort(400,'Choose a valid reporting month.')
        # Audit access must survive changed reporting eligibility or pending
        # assessed-quality reviews. This endpoint reads records and never applies.
        with closing(get_raw_db()) as conn:
            person=conn.execute('SELECT id,formal_name FROM main.engineers WHERE id=?',(eid,)).fetchone()
            if person is None: abort(404)
            periods=[r[0] for r in conn.execute('SELECT DISTINCT period FROM tat_adjustment_batches WHERE engineer_id=? ORDER BY period DESC',(eid,))]
            if period and period not in periods: periods=sorted(periods+[period],reverse=True)
            history=audit_history(conn,eid,period or None)
        return render_template('tat_adjustment_history.html',person=dict(person),period=period,periods=periods,history=history)

    @app.get('/history/tat-review/<int:eid>')
    def tat_adjustment_review(eid):
        period=request.args.get('period','')
        try:
            with closing(get_reporting_db()) as conn:
                state=snapshot(conn,eid,period,categories)
                desired={}
                for cat in categories:
                    if cat['label'] in request.args:
                        count=int(request.args[cat['label']])
                        if not 0<=count<=state['actual']['categories'][cat['label']]['total']:
                            raise ValueError('Simulator counts no longer match the available units.')
                        desired[cat['label']]=count
                history=audit_history(conn,eid,period)
        except (ValueError,TypeError) as exc:
            abort(400,str(exc))
        return render_template('tat_review.html',state=state,desired=desired,history=history,categories=categories)

    @app.post('/api/tat-adjustments/preview')
    def tat_adjustment_preview():
        data=request.get_json(silent=True) or {}
        if not isinstance(data,dict):
            return jsonify(error='Send a review object.'),400
        try:
            eid=int(data.get('eid',0));period=data.get('period','')
            with closing(get_reporting_db()) as conn:
                conn.execute('BEGIN IMMEDIATE')
                state=snapshot(conn,eid,period,categories)
                changes,reason,after=validate_changes(state,data,categories)
                payload=dict(eid=eid,period=period,version=state['version'],changes=[dict(id=k,value=v) for k,v in changes.items()],justification=reason,desired=data.get('desired') or {},actor=g.access_user['id'])
                token=signer.dumps(payload)
                conn.rollback()
            return jsonify(token=token,before=state['actual'],after=after,units=[dict(id=u['id'],model=u['model'],serial=u['serial'],before=u['effective_mos'],after=(u['base_mos'] if changes[u['id']] is None else changes[u['id']]),action='Use original rules' if changes[u['id']] is None else 'Set assessment') for u in state['units'] if u['id'] in changes],justification=reason)
        except (ValueError,TypeError,OverflowError) as exc:
            return jsonify(error=str(exc)),400

    @app.post('/api/tat-adjustments/apply')
    def tat_adjustment_apply():
        try:
            body=request.get_json(silent=True) or {}
            if not isinstance(body,dict): raise ValueError('Send a reviewed preview token.')
            data=signer.loads(body.get('token',''),max_age=900)
            if data['actor']!=g.access_user['id']:
                raise ValueError('This preview belongs to another account. Review the changes again.')
            with closing(get_reporting_db()) as conn:
                try:
                    conn.execute('BEGIN IMMEDIATE')
                    state=snapshot(conn,data['eid'],data['period'],categories)
                    changes,reason,after=validate_changes(state,data,categories)
                    bid=conn.execute('INSERT INTO tat_adjustment_batches(engineer_id,period,justification,actor,before_tat,after_tat) VALUES (?,?,?,?,?,?)',(data['eid'],data['period'],reason,g.access_user['username'],state['actual']['tat'],after['tat'])).lastrowid
                    for unit in state['units']:
                        if unit['id'] in changes:
                            conn.execute('INSERT INTO tat_adjustment_units(batch_id,calibration_id,source_hash,source_json,previous_effective,new_mos) VALUES (?,?,?,?,?,?)',(bid,unit['id'],unit['source_hash'],json.dumps(unit['source'],sort_keys=True),unit['effective_mos'],changes[unit['id']]))
                    conn.commit()
                except Exception:
                    conn.rollback()
                    raise
            return jsonify(saved=True,redirect=url_for('tat_adjustment_review',eid=data['eid'],period=data['period']))
        except (BadSignature,SignatureExpired):
            return jsonify(error='The preview expired or is invalid. Review the changes again.'),400
        except (ValueError,TypeError,KeyError,OverflowError) as exc:
            return jsonify(error=str(exc)),400
