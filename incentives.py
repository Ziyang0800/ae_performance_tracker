"""Calculated monthly incentives using the shared assessed monthly report."""
import calendar
from contextlib import closing
from datetime import date
from io import BytesIO
import re
from flask import abort, render_template, request, send_file
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
import staff_lifecycle as life
from reporting_policy import report_eligible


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
    attendance={}
    for row in conn.execute('SELECT * FROM main.attendance WHERE year=? AND month=?',(year,month)):
        attendance.setdefault(key(row['formal_name']),[]).append(row)
    rows=[]
    for e in conn.execute("SELECT e.* FROM main.engineers e JOIN staff_roles r ON r.engineer_id=e.id WHERE r.role='AE' ORDER BY e.formal_name"):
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
            state=life.state_at(conn,e['id'],when)
            if state in ('active','training'): service_attendance=True
            if state in (('active','training') if mech else ('active',)):
                worked.append(day)
        r=metrics.get(e['id'])
        row=dict(engineer_id=e['id'],name=e['display_name'] or e['formal_name'],formal_name=e['formal_name'],station=station,quality=None,tat=None,pi=None,target=None,output=0,worked_days=len(worked),rule='MECH LAB fixed' if mech else 'Standard')
        if r:
            row.update(quality=r['quality_pct'] if r['total_units']>0 else None,tat=r['overall_tat_val'],pi=r['pi'] if r['total_hours']>0 else None,target=r['target_pi'],output=r['total_units'])
        result=awards(row['quality'],row['tat'],row['pi'],row['target'],attended=bool(worked),mech=mech,no_activity=bool(r and (r['total_units']==0 or r['overall_tat_val'] is None)))
        if worked and not mech and not report_eligible(conn,e['id'],year,month):
            result=dict(qt_award=0,pi_award=0,fixed_award=0,total=0,pending=False,reason='Not eligible — outside assessed reporting scope')
        if not worked and service_attendance and not mech:
            result['reason']='Not eligible — no active-service attendance (training only)'
        if not worked:
            first=f'{year:04d}-{month:02d}-01'
            last=f'{year:04d}-{month:02d}-{calendar.monthrange(year,month)[1]:02d}'
            # Keep a useful audit row for this month, but omit staff whose service
            # ended before it and who have neither attendance nor assessed data.
            service=life.employment_in_month(conn,e['id'],year,month)
            if not r and not attendance.get(key(e['formal_name'])) and ((service is not None and not service[0]) or (service is None and ((e['resigned_date'] and e['resigned_date']<first) or (e['joined_date'] and e['joined_date']>last)))):
                continue
        row.update(result)
        row['station_sort_order']=station_order
        rows.append(row)
    rows.sort(key=lambda r:(r['station_sort_order'],r['station'],r['formal_name']))
    return rows


def register(app, get_db, monthly_context, resolve_station, working_day):
    def context():
        with closing(get_db()) as conn:
            periods=sorted({f'{int(y):04d}-{int(m):02d}' for y,m in conn.execute('SELECT year,month FROM attendance UNION SELECT cal_year,cal_month FROM calibrations') if y and m and 1<=int(m)<=12},reverse=True)
            default=periods[0] if periods else date.today().strftime('%Y-%m')
            period=request.args.get('period',default)
            try:
                if not re.fullmatch(r'\d{4}-\d{2}',period): raise ValueError()
                when=date.fromisoformat(period+'-01')
            except ValueError: abort(400,'Choose a valid reporting month.')
            if period not in periods: periods=sorted(periods+[period],reverse=True)
            calculated=monthly_context(period)
            summary=calculated['summary'] if (calculated['rep_year'],calculated['rep_month'])==(when.year,when.month) else []
            rows=report(conn,when.year,when.month,summary,resolve_station,working_day)
        stations=list(dict.fromkeys(r['station'] for r in rows))
        station=request.args.get('station','')
        if station: rows=[r for r in rows if r['station']==station]
        return dict(rows=rows,period=period,periods=periods,stations=stations,station=station,total=sum(r['total'] for r in rows),pending=sum(r['pending'] for r in rows),label=when.strftime('%B %Y'))

    @app.get('/incentives')
    def incentive_report():
        return render_template('incentives.html',**context())

    @app.get('/export_incentives')
    def export_incentives():
        data=context()
        wb=Workbook();ws=wb.active;ws.title='Performance incentives'
        ws.append(['Period','AE','Station','Rule','Quality %','TAT %','Actual P.I.','Target P.I.','Quality + TAT (RM)','P.I. (RM)','MECH fixed (RM)','Calculated amount (RM)','Status / reason'])
        for r in data['rows']:
            ws.append([data['period'],r['formal_name'],r['station'],r['rule'],r['quality'],r['tat'],r['pi'],r['target'],r['qt_award'],r['pi_award'],r['fixed_award'],r['total'],('Needs review — ' if r['pending'] else '')+r['reason']])
            # Names/reasons are text, even if an imported value starts with '='.
            for col in (1,2,3,4,13): ws.cell(ws.max_row,col).data_type='s'
        ws.append(['Total confirmed components',None,None,None,None,None,None,None,None,None,None,data['total'],f"{data['pending']} row(s) need review"])
        for cell in ws[1]: cell.font=Font(color='FFFFFF',bold=True);cell.fill=PatternFill('solid',fgColor='174A8B');cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
        for col in 'ABCDEFGHIJKLM': ws.column_dimensions[col].width=18
        ws.column_dimensions['B'].width=40;ws.column_dimensions['M'].width=60
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment=Alignment(horizontal='left' if cell.column in (2,3,4,13) else 'center',vertical='center',wrap_text=True)
                if cell.column in (9,10,11,12): cell.number_format='"RM "0.00'
        ws.freeze_panes='D2';ws.auto_filter.ref=f'A1:M{max(1,ws.max_row-1)}'
        rules=wb.create_sheet('Rules & scope')
        for text in ('Calculated monthly incentive; not a payment record.','Quality >= 98% AND TAT >= 90%: RM100. Individual P.I. >= applicable monthly target: RM50.','MECH LAB: fixed RM150 with recorded attendance during service, including training.','No attendance: ineligible. Training-only standard service: ineligible.','Partial active months use assessed results and fixed amounts without prorating.','Blank component amounts require review. No eligible activity does not earn that component.','Existing KPI rounding and TAT exceptions apply. Historical targets follow effective reporting months.','Total includes confirmed components only; pending components are not assumed to be zero awards.'):
            rules.append([text])
        rules.column_dimensions['A'].width=120
        stream=BytesIO();wb.save(stream);stream.seek(0)
        return send_file(stream,as_attachment=True,download_name=f'AE_Incentives_{data["period"]}.xlsx',mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
