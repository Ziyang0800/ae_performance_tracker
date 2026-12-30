"""Private monthly PowerPoint publishing. Read credentials from the environment or private home directory."""
import hashlib
import io
import json
import os
import re
import secrets
import sqlite3
import time
from contextlib import closing
from datetime import datetime, timezone
from pathlib import Path
from urllib.error import HTTPError
from urllib.parse import urlencode, urlsplit
from urllib.request import Request, urlopen
from zipfile import ZipFile

from monthly_layout import TITLE

DRIVE = 'https://www.googleapis.com/drive/v3/files'
PPTX = 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
FIELDS = 'id,webViewLink,parents,trashed,mimeType'


class PublishError(Exception):
    pass


def _request(url, token=None, data=None, content_type='application/json'):
    headers = {'Content-Type': content_type}
    if token:
        headers['Authorization'] = 'Bearer ' + token
    if isinstance(data, dict):
        data = json.dumps(data).encode()
    with urlopen(Request(url, data=data, headers=headers), timeout=20) as response:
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


def _private_access(token, file_id):
    query = urlencode(dict(fields='nextPageToken,permissions(type,emailAddress,deleted)',
                           supportsAllDrives='true', pageSize=100))
    emails = set()
    while True:
        page = _request(f'{DRIVE}/{file_id}/permissions?{query}', token)
        for entry in page['permissions']:
            if entry.get('deleted'):
                continue
            if entry['type'] in ('anyone', 'domain'):
                raise PublishError('Use a private Drive folder without public or domain-wide access.')
            if entry['type'] == 'user':
                emails.add(entry['emailAddress'].lower())
        if not page.get('nextPageToken'):
            return emails
        query = query.split('&pageToken=')[0] + '&' + urlencode({'pageToken': page['nextPageToken']})


def _upload(token, folder, file_id, filename, deck):
    boundary = secrets.token_hex(24)
    meta = json.dumps(dict(name=filename, id=file_id, parents=[folder], mimeType=PPTX))
    body = (f'--{boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n{meta}\r\n'
            f'--{boundary}\r\nContent-Type: {PPTX}\r\n\r\n').encode() + deck + f'\r\n--{boundary}--\r\n'.encode()
    url = 'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&supportsAllDrives=true'
    return _request(url + '&fields=' + FIELDS, token, body, 'multipart/related; boundary=' + boundary)


def _report_key(folder, filename, station, deck):
    # Ignore ZIP timestamps and Office save metadata so repeated exports match.
    digest = hashlib.sha256(json.dumps([folder, filename, station]).encode())
    with ZipFile(io.BytesIO(deck)) as archive:
        for name in sorted(archive.namelist()):
            if name.startswith(('ppt/slides/slide', 'ppt/charts/chart', 'ppt/media/')):
                digest.update(archive.read(name))
    return digest.hexdigest()


def publish(instance, deck, filename, month, station):
    try:
        settings = _settings()
    except (OSError, ValueError, AttributeError):
        return dict(message='Check the private Drive configuration file on the server.'), 503
    folder = settings['DRIVE_FOLDER_ID'].strip()
    recipients = {a.strip().lower() for a in settings['SLIDE_RECIPIENTS'].split(',') if a.strip()}
    if (not re.fullmatch(r'[A-Za-z0-9_-]+', folder) or not recipients
            or not all(re.fullmatch(r'[^@\s<>;]+@[^@\s<>;]+', a) for a in recipients)
            or not all(settings.values())):
        return dict(message='Configure Google Drive and slide recipients on the server.'), 503

    key = _report_key(folder, filename, station, deck)
    Path(instance).mkdir(parents=True, exist_ok=True)
    with closing(sqlite3.connect(Path(instance) / 'slide-publish.db')) as db:
        db.execute('CREATE TABLE IF NOT EXISTS reports (key TEXT PRIMARY KEY, state TEXT, busy_until REAL)')
        with db:
            db.execute("INSERT OR IGNORE INTO reports VALUES (?, '{}', 0)", (key,))
            now = time.time()
            if not db.execute('UPDATE reports SET busy_until=? WHERE key=? AND busy_until<?',
                              (now + 300, key, now)).rowcount:
                return dict(message='This report is already being published. Check again shortly.'), 409
        state = json.loads(db.execute('SELECT state FROM reports WHERE key=?', (key,)).fetchone()[0])

        def save(release=False):
            with db:
                db.execute('UPDATE reports SET state=?, busy_until=? WHERE key=?',
                           (json.dumps(state), 0 if release else time.time() + 300, key))

        stage = 'Google Drive upload'
        try:
            token = _token(settings)
            _private_access(token, folder)
            info = None
            if 'id' not in state:
                state['id'] = _request(DRIVE + '/generateIds?count=1', token)['ids'][0]
                save()  # Reuse the reserved Drive ID even if the upload response is lost.
            else:
                try:
                    info = _request(f"{DRIVE}/{state['id']}?supportsAllDrives=true&fields={FIELDS}", token)
                except HTTPError as error:
                    if error.code != 404 or 'link' in state:
                        raise
            file_id = state['id']
            if info is None:
                info = _upload(token, folder, file_id, filename, deck)
            url = urlsplit(info['webViewLink'])
            if (info['id'] != file_id or info['trashed'] or folder not in info['parents']
                    or info['mimeType'] != PPTX or url.scheme != 'https'
                    or url.hostname not in ('drive.google.com', 'docs.google.com')):
                raise PublishError('Could not confirm the private PowerPoint file in the configured folder.')
            state['link'] = info['webViewLink']
            state.setdefault('published', datetime.now(timezone.utc).strftime('%d %B %Y %H:%M UTC'))
            save()
            stage = 'Drive sharing'
            existing = _private_access(token, file_id)
            pending = sorted(recipients - existing)
            if not pending:
                return dict(message='Already published. All recipients have access. No email sent.',
                            link=state['link']), 200
            scope = f'\nStation: {station}' if station else ''
            body = (f'The latest {TITLE} presentation has been published.\n\n'
                    f"Reporting Month: {month}{scope}\nPublished On: {state['published']}\n\n"
                    f"Google Drive Link:\n{state['link']}\n\nThis is an automated notification.")
            # Drive sends its own invitation with the custom message on each new grant.
            # Recheck live permissions on retry, including after an ambiguous network failure.
            query = urlencode(dict(sendNotificationEmail='true', supportsAllDrives='true', emailMessage=body))
            failed = 0
            for address in pending:
                try:
                    _request(f'{DRIVE}/{file_id}/permissions?{query}', token,
                             dict(type='user', role='reader', emailAddress=address))
                except (OSError, ValueError):
                    failed += 1
                save()
            if failed:
                return dict(message=f'Uploaded. Sharing unconfirmed for {failed} recipient(s). '
                            'Check the addresses and retry to share with missing recipients.',
                            link=state['link'], partial=True), 200
            return dict(message=f'Published. Drive accepted {len(pending)} new sharing invitation(s).',
                        link=state['link']), 200
        except (OSError, KeyError, ValueError, PublishError) as error:
            reason = str(error) if isinstance(error, PublishError) else f'{stage} failed. Check server settings and retry.'
            if state.get('link'):
                return dict(message='Uploaded. ' + reason, link=state['link'], partial=True), 200
            return dict(message=reason), 502
        finally:
            save(release=True)
