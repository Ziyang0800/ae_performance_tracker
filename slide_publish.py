"""Private monthly and quarterly PowerPoint publishing. Read credentials from the environment or private home directory."""
import hashlib
import io
import json
import os
import re
import secrets
import sqlite3
import time
from contextlib import closing, contextmanager
from datetime import datetime, timedelta, timezone
from pathlib import Path
from urllib.error import HTTPError
from urllib.parse import urlencode, urlsplit
from urllib.request import Request, urlopen
from zipfile import ZipFile

from monthly_layout import TITLE

DRIVE = 'https://www.googleapis.com/drive/v3/files'
PPTX = 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
FIELDS = 'id,webViewLink,parents,trashed,mimeType,name'
MYT = timezone(timedelta(hours=8))


class PublishError(Exception):
    pass


def _request(url, token=None, data=None, content_type='application/json', *, method=None):
    headers = {'Content-Type': content_type}
    if token:
        headers['Authorization'] = 'Bearer ' + token
    if isinstance(data, dict):
        data = json.dumps(data).encode()
    with urlopen(Request(url, data=data, headers=headers, method=method), timeout=20) as response:
        return json.loads(response.read() or b'{}')


def _settings():
    keys = ('GOOGLE_CLIENT_ID', 'GOOGLE_CLIENT_SECRET', 'GOOGLE_REFRESH_TOKEN',
            'DRIVE_FOLDER_ID', 'SLIDE_RECIPIENTS')
    config = Path.home() / '.nkw-slides.json'
    values = {}
    if not all(os.getenv(k) for k in keys) and config.exists():
        values = json.loads(config.read_text(encoding='utf-8'))
    settings = {k: os.getenv(k, values.get(k, '')) for k in keys}
    if not all(isinstance(value, str) for value in settings.values()):
        raise ValueError('Invalid Drive settings')
    return settings


def _token(settings):
    fields = {key: settings['GOOGLE_' + key.upper()]
              for key in ('client_id', 'client_secret', 'refresh_token')}
    fields['grant_type'] = 'refresh_token'
    return _request('https://oauth2.googleapis.com/token', data=urlencode(fields).encode(),
                    content_type='application/x-www-form-urlencoded')['access_token']


def _private_access(token, file_id, *, readers_only=False):
    query = urlencode(dict(fields='nextPageToken,permissions(type,emailAddress,deleted,role)',
                           supportsAllDrives='true', pageSize=100))
    emails = set()
    while True:
        page = _request(f'{DRIVE}/{file_id}/permissions?{query}', token)
        for entry in page['permissions']:
            if entry.get('deleted'):
                continue
            if entry['type'] in ('anyone', 'domain'):
                raise PublishError('Use a private Drive folder without public or domain-wide access.')
            if entry['type'] == 'user' and not (readers_only and entry.get('role') == 'owner'):
                emails.add(entry['emailAddress'].lower())
        if not page.get('nextPageToken'):
            return emails
        query = query.split('&pageToken=')[0] + '&' + urlencode({'pageToken': page['nextPageToken']})


FOLDER = 'application/vnd.google-apps.folder'


def _restricted_folder(token, folder):
    # Never introduce inherited readers by moving a file into a shared folder.
    query = urlencode(dict(fields='nextPageToken,permissions(role,deleted)', supportsAllDrives='true'))
    page = _request(f'{DRIVE}/{folder}/permissions?{query}', token)
    roles = [p.get('role') for p in page['permissions'] if not p.get('deleted')]
    if page.get('nextPageToken') or roles != ['owner']:
        raise PublishError('The archive requires private folders with only the owner having access.')


def folder_names(period):
    quarter = re.fullmatch(r'Q([1-4]) FY([0-9]{2})', period)
    if quarter:
        return 'Quarterly Reports', 'FY20' + quarter[2], 'Q' + quarter[1]
    when = datetime.strptime(period, '%B %Y')
    return when.strftime('%Y'), when.strftime('%m - %B')


def _report_folder(token, root, month, *, create=True):
    parent = root
    for name in folder_names(month):
        query = urlencode(dict(q=f"'{parent}' in parents and name='{name}' and trashed=false and mimeType='{FOLDER}'",
                               fields='nextPageToken,incompleteSearch,files(id)', pageSize=2))
        page = _request(f'{DRIVE}?{query}', token)
        if page.get('nextPageToken') or page.get('incompleteSearch') or len(page['files']) > 1:
            raise PublishError('Check for duplicate or inaccessible archive folders.')
        if page['files']:
            parent = page['files'][0]['id']
        elif create:
            parent = _request(DRIVE + '?fields=id', token, dict(name=name, parents=[parent], mimeType=FOLDER))['id']
        else:
            raise PublishError('The expected archive folder was not found.')
        _restricted_folder(token, parent)
    return parent


def _parent(token, root, info, month):
    if info['parents'] == [root]:
        return root
    return _report_folder(token, root, month, create=False)


def organize(instance, key):
    """Move one known root file without rewriting its bytes, URL or grants."""
    settings = _settings()
    root = settings['DRIVE_FOLDER_ID']
    with store(instance) as db:
        row = db.execute('SELECT state,busy_until FROM reports WHERE key=?', (key,)).fetchone()
        if not row or row['busy_until'] > time.time():
            raise PublishError('Report unavailable or in use.')
        state = json.loads(row['state'])
        if not state.get('month') or not state.get('link'):
            raise PublishError('Missing publication metadata.')
        token = _token(settings)
        file_id = state['id']
        fields = FIELDS + ',md5Checksum,permissions(id,role)'
        url = f'{DRIVE}/{file_id}?fields={fields}'
        before = _request(url, token)
        _restricted_folder(token, root)
        target = _report_folder(token, root, state['month'])
        if before['parents'] == [target]:
            _verified_link(before, target, file_id)
            return 'Organized'
        _verified_link(before, root, file_id)
        _private_access(token, file_id)
        def signature(info):
            return (info['id'], info['webViewLink'], info['name'], info['md5Checksum'],
                    sorted((p['id'], p['role']) for p in info['permissions']))
        expected = signature(before)
        _request(url + '&' + urlencode(dict(addParents=target, removeParents=root)), token, {}, method='PATCH')
        after = _request(url, token)
        _verified_link(after, target, file_id)
        if signature(after) != expected:
            raise PublishError('Review the moved file. Its metadata did not match the original.')
        return 'Organized'


def _upload(token, folder, file_id, filename, deck):
    boundary = secrets.token_hex(24)
    meta = json.dumps(dict(name=filename, id=file_id, parents=[folder], mimeType=PPTX))
    body = (f'--{boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n{meta}\r\n'
            f'--{boundary}\r\nContent-Type: {PPTX}\r\n\r\n').encode() + deck + f'\r\n--{boundary}--\r\n'.encode()
    url = 'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&supportsAllDrives=true'
    return _request(url + '&fields=' + FIELDS, token, body, 'multipart/related; boundary=' + boundary)


def content_key(deck):
    """Compare visible slide text and chart values separately from the exact file key."""
    digest = hashlib.sha256()
    with ZipFile(io.BytesIO(deck)) as archive:
        for name in sorted(archive.namelist()):
            if name.startswith(('ppt/slides/slide', 'ppt/charts/chart')) and name.endswith('.xml'):
                digest.update(name.encode())
                for value in re.findall(rb'<(?:a:t|c:v)\b[^>]*>(.*?)</(?:a:t|c:v)>', archive.read(name), re.S):
                    digest.update(value + b'\0')
    return digest.hexdigest()


def _report_key(folder, filename, station, deck):
    # Ignore ZIP timestamps and Office save metadata so repeated exports match.
    digest = hashlib.sha256(json.dumps([folder, filename, station]).encode())
    with ZipFile(io.BytesIO(deck)) as archive:
        for name in sorted(archive.namelist()):
            if name.startswith(('ppt/slides/slide', 'ppt/charts/chart', 'ppt/media/')):
                digest.update(archive.read(name))
    return digest.hexdigest()


def archive_baseline(instance, quarter):
    """Only the original FY25/26 silent batch predates the quarterly layout change."""
    if not quarter or not re.fullmatch(r"Q[1-4] FY'2[56]", quarter):
        return None
    with store(instance) as db:
        latest = next((r for r in history(db, {}) if r['month'] == quarter.replace("'", "")), None)
        if not latest or not latest['archive'] or latest['version'] != 1:
            return None
        return db.execute('SELECT key,layout_key FROM reports LEFT JOIN quarter_layout_6543cbf USING(key) '
                          'WHERE key=?', (latest['key'],)).fetchone()


def match_archive_layout(instance, baseline, current, previous):
    # Neither the stored report key nor the Drive file is changed. Never move this baseline again.
    if baseline['layout_key'] is not None:
        return baseline['key'] if current == baseline['layout_key'] else current
    if previous != baseline['key'] or current == previous:
        return current
    with store(instance) as db, db:
        db.execute('INSERT OR IGNORE INTO quarter_layout_6543cbf VALUES (?,?)', (previous, current))
        saved = db.execute('SELECT layout_key FROM quarter_layout_6543cbf WHERE key=?', (previous,)).fetchone()
        return previous if saved[0] == current else current


@contextmanager
def store(instance):
    """Keep publishing state independent of the reporting database."""
    Path(instance).mkdir(parents=True, exist_ok=True)
    with closing(sqlite3.connect(Path(instance) / 'slide-publish.db')) as db:
        db.row_factory = sqlite3.Row
        with db:
            db.execute('CREATE TABLE IF NOT EXISTS reports (key TEXT PRIMARY KEY, state TEXT, busy_until REAL)')
            db.execute("""CREATE TABLE IF NOT EXISTS recipients (
                id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL,
                email TEXT UNIQUE COLLATE NOCASE NOT NULL, enabled INTEGER, selected INTEGER)""")
            db.execute('CREATE TABLE IF NOT EXISTS quarter_layout_6543cbf (key TEXT PRIMARY KEY, layout_key TEXT NOT NULL)')
            db.execute('CREATE TABLE IF NOT EXISTS migrations (name TEXT PRIMARY KEY)')
            if not db.execute("SELECT 1 FROM migrations WHERE name='recipients'").fetchone():
                try:
                    addresses = _settings()['SLIDE_RECIPIENTS']
                except (OSError, ValueError, AttributeError):
                    addresses = ''
                if addresses.strip():
                    for address in addresses.lower().split(','):
                        email = address.strip()
                        if valid_email(email):
                            name = email.split('@')[0].replace('.', ' ').title()
                            db.execute('INSERT OR IGNORE INTO recipients(name,email,enabled,selected) VALUES(?,?,1,1)',
                                       (name, email))
                    db.execute("INSERT OR IGNORE INTO migrations VALUES ('recipients')")
            for migration in ('archive-owner-202610', 'archive-manual-access'):
                if not db.execute('SELECT 1 FROM migrations WHERE name=?', (migration,)).fetchone():
                    _acknowledge_archive(db, migration)
        yield db


def valid_email(email):
    return len(email) <= 254 and re.fullmatch(r"[\w.+%'-]+@[\w-]+(?:\.[\w-]+)+", email, re.ASCII)


def contacts(db):
    return [dict(r) for r in db.execute('SELECT * FROM recipients ORDER BY name COLLATE NOCASE, email')]


def manage_recipient(db, form):
    action, rid = form.get('action'), form.get('id', '')
    name, email = form.get('name', '').strip(), form.get('email', '').strip().lower()
    try:
        with db:
            if action == 'remove':
                result = db.execute('DELETE FROM recipients WHERE id=?', (rid,))
            elif action in ('add', 'edit'):
                if not name or len(name) > 100 or not valid_email(email):
                    raise PublishError('Enter a name and a valid email address.')
                values = (name, email, int('enabled' in form), int('selected' in form))
                if action == 'add':
                    result = db.execute('INSERT INTO recipients(name,email,enabled,selected) VALUES(?,?,?,?)', values)
                else:
                    result = db.execute('UPDATE recipients SET name=?,email=?,enabled=?,selected=? WHERE id=?',
                                        (*values, rid))
            else:
                raise PublishError('Unknown recipient action.')
            if not result.rowcount:
                raise PublishError('Recipient no longer exists. Refresh the list.')
    except sqlite3.IntegrityError:
        raise PublishError('This email address is already on the list.') from None


def _now():
    return datetime.now(MYT).strftime('%d %b %Y, %H:%M MYT')


def _drive_file(token, file_id):
    return _request(f'{DRIVE}/{file_id}?supportsAllDrives=true&fields={FIELDS}', token)


def _verified_link(info, folder, file_id):
    url = urlsplit(info['webViewLink'])
    if (info['id'] != file_id or info['trashed'] or folder not in info['parents']
            or info['mimeType'] != PPTX or url.scheme != 'https'
            or url.hostname not in ('drive.google.com', 'docs.google.com')):
        raise PublishError('Could not confirm the PowerPoint file in the configured folder.')
    return info['webViewLink']


def _record(state, email, status, actor):
    state.setdefault('events', []).append(dict(email=email, status=status, actor=actor, at=_now()))


def _acknowledge_archive(db, migration):
    """Acknowledge the displayed historical reports once, preserving every earlier event."""
    if not db.execute('INSERT OR IGNORE INTO migrations VALUES (?)', (migration,)).rowcount:
        return
    seen = set()
    for report in history(db, {}):
        month = report['month']
        if report['quarterly'] or report['station'] or not report['filename'] or month in seen:
            continue
        seen.add(month)
        period = datetime.strptime(month, '%B %Y')
        if not datetime(2024, 11, 1) <= period < datetime(2026, 11, 1):
            continue
        statuses = ('Failed', 'Unconfirmed', 'Pending')
        if migration == 'archive-manual-access':
            if month not in ('November 2024', 'October 2026'):
                continue
            statuses = ('No direct access',)
        pending = [e['email'] for e in report['recipients'] if e['status'] in statuses]
        if not pending:
            continue
        key = report['key']
        state = json.loads(db.execute('SELECT state FROM reports WHERE key=?', (key,)).fetchone()[0])
        for email in pending:
            _record(state, email, 'Verified manually', 'Owner acknowledgement')
        db.execute('UPDATE reports SET state=? WHERE key=?', (json.dumps(state), key))


def _import_previous(db, rows, settings):
    # Original records have only ID, URL and UTC time. Inspect Drive without changing the file.
    token = None
    for row in rows:
        state = json.loads(row['state'])
        if not state.get('link') or state.get('filename') or row['busy_until'] > time.time():
            continue
        try:
            token = token or _token(settings)
            info = _drive_file(token, state['id'])
            _verified_link(info, settings['DRIVE_FOLDER_ID'], state['id'])
            match = re.fullmatch(r'Cal_Lab_Output_Tracking_(\w{3}_\d{4})(.*?)\.pptx', info['name'])
            if not match:
                continue
            period = datetime.strptime(match[1], '%b_%Y')
            readers = _private_access(token, state['id'], readers_only=True)
            state.update(filename=info['name'], month=period.strftime('%B %Y'),
                         station=match[2].lstrip('_').replace('_', ' '), legacy=True)
            for email in sorted(readers):
                _record(state, email, 'Existing access', 'Drive check')
            with db:
                db.execute('UPDATE reports SET state=? WHERE key=? AND state=? AND busy_until<=?',
                           (json.dumps(state), row['key'], row['state'], time.time()))
        except (OSError, KeyError, ValueError, PublishError):
            # Keep the original record visible and retry metadata lookup on the next visit.
            continue


def history(db, settings, *, migrate=False):
    sql = 'SELECT key,state,busy_until FROM reports ORDER BY rowid'
    if migrate:
        _import_previous(db, db.execute(sql).fetchall(), settings)
    records = []
    counts = {}
    for row in db.execute(sql):
        state = json.loads(row['state'])
        if not state.get('link'):
            continue
        filename = state.get('filename')
        counts[filename] = state.get('version', counts.get(filename, 0) + 1)
        published = datetime.strptime(state['published'], '%d %B %Y %H:%M UTC').replace(tzinfo=timezone.utc)
        events = state.get('events', [])
        latest = {event['email']: event for event in events}
        records.append(dict(key=row['key'], content_key=state.get('content_key'), link=state['link'], filename=filename,
                            quarterly=state.get('month', '').startswith('Q'), manual_grants=state.get('manual_grants', 0),
                            published=published.astimezone(MYT).strftime('%d %b %Y, %H:%M MYT'),
                            publisher=state.get('publisher', 'Not recorded'), version=counts[filename] if filename else None,
                            station=state.get('station', ''), month=state.get('month', 'Previous publication'),
                            archive=state.get('archive', False), legacy=state.get('legacy', not filename),
                            events=events, recipients=list(latest.values())))
    return records[::-1]


def library(instance):
    """Read-only projection. Never migrate, check permissions or contact Drive here."""
    path = Path(instance) / 'slide-publish.db'
    if not path.is_file():
        return []
    with closing(sqlite3.connect(path.resolve().as_uri() + '?mode=ro', uri=True)) as db:
        db.row_factory = sqlite3.Row
        records = history(db, {})
    items = []
    for record in records:
        url = urlsplit(record['link'])
        if url.scheme != 'https' or url.hostname not in ('drive.google.com', 'docs.google.com'):
            continue
        try:
            if record['quarterly']:
                folder, year, quarter = folder_names(record['month'])
                fy = int(year[2:])
                order = fy*12 - 3 + int(quarter[1])*3
            else:
                when = datetime.strptime(record['month'], '%B %Y')
                fy = when.year + (when.month >= 11)
                order = when.year*12 + when.month
        except (ValueError, IndexError):
            continue
        manual = any(e['status']=='Verified manually' for e in record['recipients'])
        unresolved = sum(e['status'] in ('Failed', 'Pending', 'Unconfirmed', 'No direct access')
                         for e in record['recipients'])
        items.append(dict(fy=fy, order=order, manual=manual, unresolved=unresolved,
                          recipient_count=len(record['recipients']), scope=(record["month"], record["station"]), **{k:record[k] for k in
                          ('month','station','quarterly','version','published','link')}))
    return sorted(items, key=lambda item: (item['order'], item['version'] or 0), reverse=True)


def verify_access(instance, key, actor):
    """Record the current Drive permissions without sending invites or changing the file."""
    with store(instance) as db:
        row = db.execute('SELECT state,busy_until FROM reports WHERE key=?', (key,)).fetchone()
        if not row or not (state := json.loads(row['state'])).get('link'):
            return dict(message='Publication not found.'), 404
        if row['busy_until'] > time.time():
            return dict(message='Sharing is in progress. Try again shortly.'), 409
        try:
            settings = _settings()
            token = _token(settings)
            info = _drive_file(token, state['id'])
            _verified_link(info, _parent(token, settings['DRIVE_FOLDER_ID'], info, state['month']), state['id'])
            readers = _private_access(token, state['id'], readers_only=True)
        except (OSError, ValueError, KeyError, PublishError):
            return dict(message='Could not verify the private file. Previous sharing records are unchanged.'), 502
        previous = {e['email'] for e in state.get('events', [])}
        active = {r['email'] for r in contacts(db) if r['enabled']}
        for email in sorted(previous | (active & readers)):
            _record(state, email, 'Verified' if email in readers else 'No direct access', actor)
        with db:
            if not db.execute('UPDATE reports SET state=? WHERE key=? AND state=? AND busy_until<=?',
                              (json.dumps(state), key, row['state'], time.time())).rowcount:
                return dict(message='The report changed. Refresh and try again.'), 409
        return dict(key=key, partial=bool(previous - readers),
                    message='Drive permissions checked. No invitations sent.'), 200


def _sharing_error(error):
    # Do not expose Google's raw response, recipient addresses or request URL.
    try:
        payload = json.loads(error.read(16384))['error']
        reason = payload['errors'][0]['reason']
        message = payload.get('message', '').lower()
    except (ValueError, KeyError, TypeError, IndexError, OSError, AttributeError):
        reason = message = ''
    if 'google account' in message or 'non-google' in message:
        return 'Drive flagged a Google account requirement. Check whether the recipient uses this address with Google.'
    if 'notification' in message or 'send an email' in message or 'send email' in message:
        return 'Google requires an invitation for this address. Silent sharing was not completed.'
    if reason in ('sharingRateLimitExceeded', 'userRateLimitExceeded', 'rateLimitExceeded') or error.code == 429:
        return 'Google temporarily limited sharing. Retry later.'
    if reason == 'domainPolicy':
        return 'Google Workspace policy restricts this sharing request.'
    if not re.fullmatch('[a-zA-Z]{1,60}', str(reason)):
        reason = 'sharing request rejected'
    return f'Drive returned HTTP {error.code} ({reason}).'


def publish(instance, *, actor, emails, deck=None, filename=None, month=None, station='', key=None, expected=None, silent=False):
    try:
        settings = _settings()
    except (OSError, ValueError, AttributeError):
        return dict(message='Check the private Drive configuration file on the server.'), 503
    folder = settings['DRIVE_FOLDER_ID'].strip()
    if not re.fullmatch(r'[A-Za-z0-9_-]+', folder) or not all(v for k, v in settings.items() if k.startswith('GOOGLE_')):
        return dict(message='Configure Google Drive on the server.'), 503

    historical = key is not None
    with store(instance) as db:
        enabled = {r['email'] for r in contacts(db) if r['enabled']}
        recipients = set(emails)
        if not recipients or not recipients <= enabled:
            return dict(message='Choose at least one active recipient. Refresh if the list has changed.'), 400
        if not historical:
            key = _report_key(folder, filename, station, deck)
            if expected and expected != key:
                return dict(message='The report changed. Reopen the preview before publishing.'), 409
        with db:
            db.execute('BEGIN IMMEDIATE')
            if silent and not historical:
                records = history(db, settings)
                if any(not item['filename'] or item['filename'] == filename for item in records):
                    return dict(message='Already published or unresolved publication metadata.'), 409
            if not historical:
                db.execute("INSERT OR IGNORE INTO reports VALUES (?, '{}', 0)", (key,))
            row = db.execute('SELECT state FROM reports WHERE key=?', (key,)).fetchone()
            if not row or (historical and not json.loads(row['state']).get('filename')):
                return dict(message='The published report could not be identified.'), 404
            now = time.time()
            if not db.execute('UPDATE reports SET busy_until=? WHERE key=? AND busy_until<?',
                              (now + 300, key, now)).rowcount:
                return dict(message='This report is already being published. Check again shortly.'), 409
            state = json.loads(db.execute('SELECT state FROM reports WHERE key=?', (key,)).fetchone()[0])

        def save(release=False):
            if release:
                state.pop('stage', None)
            else:
                state['stage'] = stage
            with db:
                db.execute('UPDATE reports SET state=?, busy_until=? WHERE key=?',
                           (json.dumps(state), 0 if release else time.time() + 300, key))

        stage = 'Google Drive connection'
        try:
            save()
            token = _token(settings)
            _restricted_folder(token, folder)
            info = None
            if 'id' not in state:
                state['id'] = _request(DRIVE + '/generateIds?count=1', token)['ids'][0]
                save()
            else:
                try:
                    info = _drive_file(token, state['id'])
                except HTTPError as error:
                    if error.code != 404 or historical or 'link' in state:
                        raise
            file_id = state['id']
            if info is None:
                stage = 'Google Drive upload'
                save()
                prior = sum(r['filename'] == filename for r in history(db, settings))
                upload_name = f'{filename[:-5]}_V{prior+1}.pptx' if prior else filename
                target = _report_folder(token, folder, month)
                info = _upload(token, target, file_id, upload_name, deck)
            else:
                target = _parent(token, folder, info, state.get('month', month))
            state['link'] = _verified_link(info, target, file_id)
            if 'published' not in state:
                state.update(content_key=content_key(deck) if deck else None,
                             version=1 + sum(r['filename'] == filename for r in history(db, settings)),
                             published=datetime.now(timezone.utc).strftime('%d %B %Y %H:%M UTC'),
                             publisher=actor, filename=filename, month=month, station=station, archive=silent)
            elif not historical and not state.get('filename'):
                state.update(filename=filename, month=month, station=station, legacy=True)
            month, station = state['month'], state['station']
            stage = 'Drive sharing'
            previous = {e['email']: e['status'] for e in state.get('events', [])}
            for email in sorted(recipients):
                if previous.get(email) not in ('Shared', 'Existing access', 'Verified', 'Verified manually'):
                    _record(state, email, 'Pending', actor)
            save()
            existing = _private_access(token, file_id)
            scope = f'\nStation: {station}' if station else ''
            period_type = 'Quarter' if month.startswith('Q') else 'Month'
            body = (f'The latest {TITLE} presentation has been published.\n\n'
                    f"Reporting {period_type}: {month}{scope}\nPublished On: {state['published']}\n\n"
                    f"Google Drive Link:\n{state['link']}\n\nThis is an automated notification.")
            silent = silent or state.get('archive', False)
            query = ('sendNotificationEmail=false&supportsAllDrives=true' if silent else
                     urlencode(dict(sendNotificationEmail='true', supportsAllDrives='true', emailMessage=body)))
            failed = invited = 0
            issue = 'Check access before retrying.'
            for address in sorted(recipients):
                if address in existing:
                    if previous.get(address) not in ('Shared', 'Existing access', 'Verified', 'Verified manually'):
                        _record(state, address, 'Existing access', actor)
                    continue
                try:
                    grant = _request(f'{DRIVE}/{file_id}/permissions?{query}', token,
                                     dict(type='user', role='reader', emailAddress=address))
                    if not grant.get('id'):
                        raise ValueError('Missing permission confirmation')
                    _record(state, address, 'Shared', actor)
                    invited += 1
                except HTTPError as error:
                    issue = _sharing_error(error)
                    _record(state, address, 'Failed' if 400 <= error.code < 500 else 'Unconfirmed', actor)
                    failed += 1
                except (OSError, ValueError):
                    _record(state, address, 'Unconfirmed', actor)
                    failed += 1
                save()
            # Only this initial backfill has owner-managed permissions. Keep the Drive events.
            if silent and not historical and re.fullmatch(r'Q[1-4] FY2[56]', month):
                for address in sorted(recipients):
                    _record(state, address, 'Verified manually', actor)
                state['manual_grants'] = failed
            if failed:
                message = f'Unconfirmed shares: {failed}. {issue}'
            elif silent:
                message = 'Archived with viewer access. No invitations requested.'
            elif invited:
                message = 'Drive accepted the invitation.' if invited == 1 else f'Drive accepted {invited} invitations.'
            else:
                message = 'Already published. All selected recipients have access. No email sent.'
            return dict(message=message, link=state['link'], key=key, partial=bool(failed)), 200
        except (OSError, KeyError, ValueError, PublishError) as error:
            reason = str(error) if isinstance(error, PublishError) else f'{stage} failed. Check settings and retry.'
            if state.get('link'):
                return dict(message=reason, key=key, link=state['link'], partial=True), 200
            return dict(message=reason), 502
        finally:
            save(release=True)
