"""Calculated monthly incentives using the shared assessed monthly report."""
import calendar
from contextlib import closing
from datetime import date
from io import BytesIO
import re
from flask import abort, render_template, request, send_file, session
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
import report_cache
from reporting_policy import PeriodRoster


def awards(quality, tat, pi, target, attended=True, mech=False, no_activity=False):
    if not attended:
        return dict(qt_award=0,pi_award=0,fixed_award=0,total=0,pending=False,reason='Not eligible — no attendance')
    if mech:
        return dict(qt_award=0,pi_award=0,fixed_award=150,total=150,pending=False,reason='MECH LAB fixed incentive')
    qt = (100 if quality>=98 and tat>=90 else 0) if quality is not None and tat is not None else (0 if no_activity else None)
    productivity=(50 if pi>=target else 0) if pi is not None and target is not None else None
    pending=qt is None or productivity is None
    reasons=[]
    if qt is None: reasons.append('Quality/TAT needs review')
    elif no_activity: reasons.append('No eligible quality/TAT activity')
    elif not qt: reasons.append('Quality/TAT below target')
    if productivity is None: reasons.append('P.I./target needs review')
    elif not productivity: reasons.append('P.I. below target')
    return dict(qt_award=qt,pi_award=productivity,fixed_award=0,total=(qt or 0)+(productivity or 0),pending=pending,reason='; '.join(reasons) or 'Both components achieved')


def report(conn, year, month, summary, resolve_station, working_day):
    key=lambda s:re.sub(r'\s+',' ',str(s or '').strip().replace('"','')).casefold()
    metrics={r['engineer_id']:r for r in summary}
    roster=PeriodRoster(conn)
    muted={str(r[0] or '').strip().lower() for r in conn.execute('SELECT username FROM ignored_technicians')}
    attendance={}
    for row in conn.execute('SELECT * FROM main.attendance WHERE year=? AND month=?',(year,month)):
        attendance.setdefault(key(row['formal_name']),[]).append(row)
    recorded_output={str(user or '').strip().casefold():count for user,count in conn.execute('SELECT LOWER(TRIM(cal_by)),COUNT(*) FROM main.calibrations WHERE cal_year=? AND cal_month=? GROUP BY LOWER(TRIM(cal_by))',(year,month))}
    recorded_mistakes={eid:count for eid,count in conn.execute('SELECT engineer_id,mistakes FROM main.quality_logs WHERE year=? AND month=?',(year,month))}
    rows=[]
    first=f'{year:04d}-{month:02d}-01'
    last=f'{year:04d}-{month:02d}-{calendar.monthrange(year,month)[1]:02d}'
    # Dated profiles have already been split at every role, training and service
    # boundary. Read AE intervals once, including training for MECH attendance.
    intervals={}
    for eid,start,end,status in conn.execute("""SELECT * FROM staff_lifecycle_segments
            WHERE start_date<=? AND end_date>=?""",(last,first)):
        intervals.setdefault(eid,[]).append((start,end,status))
    admin_overlap={row[0] for row in conn.execute("""SELECT engineer_id FROM staff_admin_segments
                    WHERE start_date<=? AND end_date>=?""",(last,first))}
    for e in conn.execute("""SELECT e.*, p.engineer_id AS managed_id FROM main.engineers e
            LEFT JOIN staff_roles r ON r.engineer_id=e.id
            LEFT JOIN staff_lifecycle_profiles p ON p.engineer_id=e.id
            WHERE r.role='AE' OR EXISTS (SELECT 1 FROM staff_lifecycle_events x
                WHERE x.engineer_id=e.id AND x.action='role' AND x.voided_at IS NULL)
            ORDER BY e.formal_name"""):
        managed=e['managed_id'] is not None
        days=intervals.get(e['id'],[])
        if managed and not days:
            continue
        if not managed and ((e['resigned_date'] and e['resigned_date']<first) or (e['joined_date'] and e['joined_date']>last)):
            continue
        _,station,station_order,_,_=resolve_station(conn,e['id'],e['station_id'],year,month)
        # An exact normalised station identity, never a substring match on people.
        mech=re.sub(r'[^A-Z]','',station.upper()) in ('MECHLAB','MECLAB','MECHANICALLAB')
        worked=[]
        service_attendance=False
        for day in attendance.get(key(e['formal_name']),[]):
            if float(day['actual_hours'] or 0)<=0 or not working_day(day['raw_status']):
                continue
            try: when=date(year,month,int(day['day'])).isoformat()
            except ValueError: continue
            if managed:
                state=next((s for a,b,s in days if a<=when<=b),None)
            elif (e['resigned_date'] and e['resigned_date']<=when) or (e['joined_date'] and e['joined_date']>when):
                continue
            else:
                state='active' if e['activation_date'] and e['activation_date']<=when else 'training'
            if state in ('active','training'): service_attendance=True
            if state in (('active','training') if mech else ('active',)):
                worked.append(day)
        r=metrics.get(e['id'])
        row=dict(engineer_id=e['id'],name=e['display_name'] or e['formal_name'],formal_name=e['formal_name'],station=station,quality=None,tat=None,pi=None,target=None,output=None,mistakes=None,worked_days=len(worked),rule='MECH LAB fixed' if mech else 'Standard')
        if r:
            row.update(quality=r['quality_pct'] if r['total_units']>0 else None,tat=r['overall_tat_val'],pi=r['pi'] if r['total_hours']>0 else None,target=r['target_pi'],output=r['total_units'],mistakes=r['mistakes'])
        if mech:
            row.update(output=recorded_output.get(str(e['username'] or '').strip().casefold(),0),mistakes=recorded_mistakes.get(e['id'],0))
            if e['id'] in admin_overlap:
                # MECH includes training units, but never Admin dates on a split month.
                row['output']=conn.execute("""SELECT COUNT(*) FROM main.calibrations c
                    WHERE c.cal_year=? AND c.cal_month=? AND LOWER(TRIM(c.cal_by))=LOWER(TRIM(?))
                    AND EXISTS (SELECT 1 FROM staff_lifecycle_segments s WHERE s.engineer_id=?
                    AND printf('%04d-%02d-%02d',c.cal_year,c.cal_month,c.cal_day) BETWEEN s.start_date AND s.end_date)""",
                    (year,month,e['username'],e['id'])).fetchone()[0]
                row['mistakes']=r['mistakes'] if r else None
        result=awards(row['quality'],row['tat'],row['pi'],row['target'],attended=bool(worked),mech=mech,no_activity=bool(r and (r['total_units']==0 or r['overall_tat_val'] is None)))
        if worked and not mech and not roster.eligible(e['id'],year,month):
            result=dict(qt_award=0,pi_award=0,fixed_award=0,total=0,pending=False,reason='Not eligible — outside assessed reporting scope')
        if not worked and service_attendance and not mech:
            result['reason']='Not eligible — no active-service attendance (training only)'
        row['muted']=str(e['username'] or '').strip().lower() in muted
        if row['muted'] and result['pending'] and not r:
            result['reason']='Muted technician with recorded attendance. The dashboard excludes this username. Check the staff assignment and mute status.'
        row.update(result)
        row['station_sort_order']=station_order
        rows.append(row)
    rows.sort(key=lambda r:(r['station_sort_order'],r['station'],r['formal_name']))
    return rows


def month(value):
    try:
        if not value or not re.fullmatch(r'[0-9]{4}-[0-9]{2}',value):
            raise ValueError
        return date.fromisoformat(value+'-01')
    except ValueError:
        abort(400,'Choose a valid reporting month.')


def summaries(rows):
    """Sum confirmed components per engineer. Never award against an average KPI."""
    by_id={}
    for row in rows:
        by_id.setdefault(row['engineer_id'],[]).append(row)
    results=[]
    for records in by_id.values():
        last=records[-1]
        summary={key:last[key] for key in ('engineer_id','formal_name','name','station_sort_order','station')}
        summary.update(records=records, stations=list(dict.fromkeys(r['station'] for r in records)),
                       months=len(records), earned=sum(r['total']>0 for r in records),
                       pending=sum(r['pending'] for r in records))
        for field in ('total','qt_award','pi_award','fixed_award','output','mistakes','pi','quality','tat'):
            values=[r[field] for r in records if r[field] is not None]
            summary[field]=sum(values) if values else None
            if values and field in ('pi','quality','tat'):
                summary[field]=round(sum(values)/len(values),2)
        summary['by_month']={r['period']: r for r in records}
        results.append(summary)
    return sorted(results,key=lambda r:(r['station_sort_order'],r['station'],r['formal_name']))


def register(app, get_db, monthly_context, resolve_station, working_day):
    def context():
        args=request.args
        scope=args.get('scope', 'fiscal' if 'fy' in args else 'year' if 'year' in args else 'range' if 'start' in args or 'end' in args else 'month')
        if scope not in ('month','year','fiscal','range'):
            abort(400,'Choose a month, year or month range.')
        with closing(get_db()) as conn:
            periods=sorted({f'{int(y):04d}-{int(m):02d}' for y,m in conn.execute('SELECT year,month FROM attendance UNION SELECT cal_year,cal_month FROM calibrations') if y and m and 1<=int(m)<=12},reverse=True)
            default=session.get('report_period') or (periods[0] if periods else date.today().strftime('%Y-%m'))
            period=args.get('period',default) if scope=='month' else default
            when=month(period)
            year=period[:4]
            start=end=period
            label=when.strftime('%B %Y')
            fy=str(when.year + (when.month>=11))
            if scope=='fiscal':
                fy=args.get('fy',fy)
                if not re.fullmatch(r'[1-9][0-9]{3}',fy):
                    abort(400,'Choose a valid fiscal year.')
                start,end=f'{int(fy)-1:04d}-11',fy+'-10'
                label=f'FY{fy[-2:]} ({start} to {end})'
            elif scope=='year':
                year=args.get('year',year)
                start,end=year+'-01',year+'-12'
                label='Calendar year '+year
            elif scope=='range':
                start,end=args.get('start'),args.get('end')
                label=month(start).strftime('%b %Y')+' – '+month(end).strftime('%b %Y')
            first,last=month(start),month(end)
            if first>last:
                abort(400,'The end month must be on or after the start month.')
            months=sorted(m for m in periods if start<=m<=end) if scope!='month' else [period]
            expected=(last.year-first.year)*12+last.month-first.month+1
            station=args.get('station',session.get('report_station','') if scope=='month' else '')
            rows=[]
            def monthly_rows(selected):
                d=month(selected)
                calculated=monthly_context(selected,daily=False)
                summary=calculated['summary'] if calculated['selected_period']==selected else []
                return [dict(row,period=selected) for row in
                        report(conn,d.year,d.month,summary,resolve_station,working_day)]

            def cached(selected):
                return report_cache.calculate(conn, ('awards', selected), lambda: monthly_rows(selected))

            for selected in months:
                rows.extend(cached(selected))
            offset=first.year*12+first.month-1
            previous=None
            if request.endpoint=='incentive_report' and args.get('compare')=='1':
                prior_start,prior_end=(f'{v//12:04d}-{v%12+1:02d}' for v in (offset-expected,offset-1))
                prior=[m for m in periods if prior_start<=m<=prior_end]
                prior_rows=[r for m in prior for r in cached(m) if not station or r['station']==station]
                previous=dict(start=prior_start,end=prior_end,count=len(prior),
                              total=sum(r['total'] for r in prior_rows) if prior_rows else None,
                              pending=sum(r['pending'] for r in prior_rows))
        stations=list(dict.fromkeys(r['station'] for r in rows))
        if station and station not in stations:
            stations.append(station)
        if request.endpoint=='incentive_report' and scope=='month':
            session.update(report_period=period,report_station=station)
        if station:
            rows=[r for r in rows if r['station']==station]
        if request.endpoint=='export_incentives' and 'ae' in args:
            ids=args.getlist('ae',type=int)
            if not ids or len(ids)!=len(args.getlist('ae')):
                abort(400,'Select valid AEs for the filtered export.')
            rows=[r for r in rows if r['engineer_id'] in ids]
            if not rows:
                abort(400,'No results match this selection.')
        periods=sorted(set(periods+[period]),reverse=True)
        years=sorted({m[:4] for m in periods}|{year,str(date.today().year)},reverse=True)
        params={'month':dict(period=period),'year':dict(year=year),'fiscal':dict(fy=fy),'range':dict(start=start,end=end)}[scope]
        # Preserve empty months within a year. Very long ranges show only months with source data.
        fiscal_years=sorted({str(int(m[:4])+(m[5:]>='11')) for m in periods}|{fy},reverse=True)
        axis=[f'{v//12:04d}-{v%12+1:02d}' for v in range(offset,offset+expected)] if expected<=120 else months
        trend={}
        for row in rows:
            trend[row['period']]=trend.get(row['period'],0)+row['total']
        return dict(fy=fy,fiscal_years=fiscal_years,previous=previous,trend=trend,peak=max(trend.values(),default=0) or 1,
                    rows=rows,people=summaries(rows),scope=scope,axis=axis,month_names=calendar.month_abbr,
                    review_rows=[r for r in rows if r['pending']],
                    review_people=len({r['engineer_id'] for r in rows if r['pending']}),period=period,periods=periods,years=years,
                    year=year,start=start,end=end,months=months,expected=expected,stations=stations,station=station,
                    params=dict(station=station,**params),total=sum(r['total'] for r in rows),
                    pending=sum(r['pending'] for r in rows),label=label)

    @app.get('/incentives')
    def incentive_report():
        return render_template('incentives.html',**context())

    @app.get('/export_incentives')
    def export_incentives():
        data=context()
        wb=Workbook();ws=wb.active;ws.title='Performance incentives'
        ws.append(['Period','AE','Station','Rule','Output','Mistakes','Quality %','TAT %','Actual P.I.','Target P.I.','Quality + TAT (RM)','P.I. (RM)','MECH fixed (RM)','Calculated amount (RM)','Status / reason'])
        for r in data['rows']:
            ws.append([r['period'],r['formal_name'],r['station'],r['rule'],r['output'],r['mistakes'],r['quality'],r['tat'],r['pi'],r['target'],r['qt_award'],r['pi_award'],r['fixed_award'],r['total'],('Needs review — ' if r['pending'] else '')+r['reason']])
            # Names/reasons are text, even if an imported value starts with '='.
            for col in (1,2,3,4,15): ws.cell(ws.max_row,col).data_type='s'
        total_row=[None]*15
        total_row[0]='Total confirmed components';total_row[13]=data['total'];total_row[14]=f"{data['pending']} row(s) need review"
        ws.append(total_row)
        for cell in ws[1]: cell.font=Font(color='FFFFFF',bold=True);cell.fill=PatternFill('solid',fgColor='174A8B');cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
        for col in 'ABCDEFGHIJKLMNO': ws.column_dimensions[col].width=18
        ws.column_dimensions['B'].width=40;ws.column_dimensions['O'].width=60
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment=Alignment(horizontal='left' if cell.column in (2,3,4,15) else 'center',vertical='center',wrap_text=True)
                if cell.column in (11,12,13,14): cell.number_format='"RM "0.00'
        ws.freeze_panes='D2';ws.auto_filter.ref=f'A1:O{max(1,ws.max_row-1)}'
        rules=wb.create_sheet('Rules & scope')
        for text in ('Calculated monthly incentive; not a payment record.','Quality >= 98% AND TAT >= 90%: RM100. Individual P.I. >= applicable monthly target: RM50.','MECH LAB: fixed RM150 with recorded attendance during service, including training.','No attendance: ineligible. Training-only standard service: ineligible.','Partial active months use assessed results and fixed amounts without prorating.','Blank component amounts require review. No eligible activity does not earn that component.','Existing KPI rounding and TAT exceptions apply. Historical targets follow effective reporting months.','Total includes confirmed components only; pending components are not assumed to be zero awards.'):
            rules.append([text])
        rules.column_dimensions['A'].width=120
        rules.append(['Standard AE output and mistakes are assessed active-service counts. MECH LAB counts are recorded monthly totals; its fixed award is independent of KPI results. Blank counts mean not assessed.'])
        rules.append(['Staff with no employment overlap in the reporting month are omitted, including where imported RES/NW placeholders remain. Earlier employed months remain reportable.'])
        filename=data['period']
        if data['scope']!='month':
            filename=data['start']+'_to_'+data['end']
            ws.title='Monthly results'
            overview=wb.create_sheet('AE summary',0)
            overview.append(['AE','Stations in period','Months listed','Months with RM','Output','Mistakes','Avg quality %','Avg TAT %','Avg P.I.','Quality + TAT (RM)','P.I. (RM)','MECH fixed (RM)','Confirmed (RM)','Months to review'])
            for person in data['people']:
                overview.append([person['formal_name'],', '.join(person['stations']),person['months'],person['earned'],
                                 person['output'],person['mistakes'],person['quality'],person['tat'],person['pi'],
                                 person['qt_award'],person['pi_award'],person['fixed_award'],person['total'],person['pending']])
                for col in (1,2):
                    overview.cell(overview.max_row,col).data_type='s'
            overview.auto_filter.ref=overview.dimensions
            overview.append(['Total confirmed']+[None]*11+[data['total'],data['pending']])
            overview.freeze_panes='C2'
            for cell in overview[1]:
                cell.font=Font(color='FFFFFF',bold=True)
                cell.fill=PatternFill('solid',fgColor='174A8B')
                cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
                overview.column_dimensions[cell.column_letter].width=39 if cell.column<=2 else 17
            for row in overview.iter_rows(min_row=2,min_col=10,max_col=13):
                for cell in row:
                    cell.number_format='"RM "0.00'
            rules.append(['Period',data['label']])
            rules.append(['Station',data['station'] or 'All stations'])
            rules.cell(rules.max_row,2).data_type='s'
            rules.append(['Months with source data',', '.join(data['months']) or 'None'])
            rules.column_dimensions['B'].width=66
            rules.append(['KPI averages use available monthly values with equal weight and exclude N/A. Awards are calculated separately for each month.'])
            rules.append(['Months without imported attendance or calibration records are omitted. Counts sum available values only.'])
        if 'ae' in request.args:
            filename+='_filtered'
            rules.append(['Filtered export', 'Only selected AEs are included. Totals reflect this selection.'])
        stream=BytesIO();wb.save(stream);stream.seek(0)
        return send_file(stream,as_attachment=True,download_name=f'AE_Incentives_{filename}.xlsx',mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
