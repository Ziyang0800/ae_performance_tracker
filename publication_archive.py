"""Owner-only calendar archive. Each request works on at most one monthly presentation."""
from contextlib import closing
from datetime import datetime

from flask import abort, g, jsonify, render_template, request

import monthly_review
import report_cache
import slide_publish as drive
from staff_lifecycle import QualityReviewRequired


def _periods():
    today = datetime.now(drive.MYT)
    return [f'{year}-{month:02d}' for year in range(2024, today.year + 1)
            for month in range(1, 13) if (2024, 11) <= (year, month) < (today.year, today.month)]


def _check(period, get_db, monthly_context, checks):
    try:
        ctx = monthly_context(period, daily=False)
        if ctx['selected_period'] != period or ctx['empty']:
            return 'No report'
        findings = checks(ctx, '')
        with closing(get_db()) as db:
            counts, digest = monthly_review.source_check(db, ctx, findings)
            closed = db.execute('SELECT source_digest FROM month_closing WHERE period=?', (period,)).fetchone()
        if not counts['calibrations'] or not counts['attendance']:
            return 'Missing inputs'
        if closed:
            return 'Ready' if closed[0] == digest else 'Review again'
        if ctx['warnings'] or ctx['unmapped_techs'] or any(findings[k] for k in ('models', 'pending', 'stale')):
            return 'Review needed'
        return 'Ready'
    except QualityReviewRequired:
        return 'Quality review'


def _existing(records, month):
    if any(not r['filename'] for r in records):
        raise drive.PublishError('Resolve missing Drive metadata in Publication History first.')
    return next((r for r in records if r['month'] == month and not r['station']), None)


def register(app, get_db, monthly_context, checks, slides):
    @app.route('/publications/archive', methods=['GET', 'POST'])
    def publication_archive():
        if g.access_user['role'] != 'owner':
            abort(403)
        try:
            settings = drive._settings()
            with drive.store(app.instance_path) as db:
                records = [r for r in drive.history(db, settings, migrate=request.method == 'GET')
                           if not r['quarterly']]
                contacts = [c for c in drive.contacts(db) if c['enabled']]
            periods = _periods()
            if request.method == 'GET':
                with closing(get_db()) as db:
                    sources = {r[0] for r in db.execute("""
                        SELECT printf('%04d-%02d',cal_year,cal_month) FROM calibrations
                        UNION SELECT printf('%04d-%02d',year,month) FROM attendance""")}
                rows = []
                for period in periods:
                    label = datetime.strptime(period, '%Y-%m').strftime('%B %Y')
                    old = _existing(records, label)
                    status = 'Published' if old else 'Checking' if period in sources else 'No report'
                    if old and any(e['status'] in ('Failed', 'Pending', 'Unconfirmed') for e in old['recipients']):
                        status = 'Check sharing'
                    rows.append(dict(period=period, label=label, status=status, report=old))
                return render_template('publication_archive.html', rows=rows, contacts=contacts, records=records)
            action = request.form.get('action')
            if action == 'organize':
                return jsonify(status=drive.organize(app.instance_path, request.form.get('key', '')))
            period = request.form.get('period')
            if period not in periods or action not in ('check', 'archive', 'retry'):
                abort(400)
            label = datetime.strptime(period, '%Y-%m').strftime('%B %Y')
            old = _existing(records, label)
            actor = g.access_user['username']
            emails = request.form.getlist('recipient')
            if old:
                if action != 'retry':
                    return jsonify(status='Published')
                missing = {e['email'] for e in old['recipients'] if e['status'] in ('Pending','Unconfirmed','Failed')}
                if not emails or not set(emails) <= missing:
                    abort(400)
                result, code = drive.publish(app.instance_path, actor=actor, emails=emails, key=old['key'], silent=True)
            else:
                if action == 'retry':
                    abort(409)
                with closing(get_db()) as db:
                    revision = report_cache.revision(db)
                status = _check(period, get_db, monthly_context, checks)
                if action == 'check' or status != 'Ready':
                    return jsonify(status=status)
                stream, filename, when = slides(period, '')
                with closing(get_db()) as db:
                    if revision != report_cache.revision(db):
                        raise drive.PublishError('Source data changed. Refresh and review the month.')
                result, code = drive.publish(app.instance_path, actor=actor, emails=emails, silent=True,
                                             deck=stream.getvalue(), filename=filename, month=label)
            if code != 200:
                return jsonify(result), code
            return jsonify(status='Check sharing' if result.get('partial') else 'Published', **result)
        except drive.PublishError as exc:
            return jsonify(message=str(exc)), 409
        except (OSError, KeyError, ValueError):
            return jsonify(message='Drive could not confirm this operation. Check the file and try again.'), 502
