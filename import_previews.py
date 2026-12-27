"""One expiring, session-bound import preview per sign-in."""
import hashlib
import io
import json
import logging
from pathlib import Path
import re
import time

from flask import session


def init_previews(conn):
    conn.execute('''CREATE TABLE IF NOT EXISTS import_previews (
        token TEXT PRIMARY KEY, owner TEXT UNIQUE NOT NULL,
        expires INTEGER NOT NULL, manifest TEXT NOT NULL)''')


def owner_key():
    return hashlib.sha256(session['access_sid'].encode()).hexdigest()


def path(folder, token, kind):
    if not re.fullmatch('[0-9a-f]{32}', token) or kind not in ('cal', 'att', 'rej'):
        raise ValueError('Invalid import preview.')
    return Path(folder) / f'preview-{token}-{kind}.xlsx'


def cleanup(folder, token):
    for kind in ('cal', 'att', 'rej'):
        try:
            path(folder, token, kind).unlink(missing_ok=True)
        except OSError:
            logging.exception('Could not remove a temporary import file')


def remember(conn, folder, token, kinds, models, metadata):
    files = {kind: hashlib.sha256(path(folder, token, kind).read_bytes()).hexdigest() for kind in kinds}
    now = int(time.time())
    owner = owner_key()
    with conn:
        conn.execute('BEGIN IMMEDIATE')
        old = conn.execute('SELECT token FROM import_previews WHERE expires<=? OR owner=?', (now, owner)).fetchall()
        conn.executemany('DELETE FROM import_previews WHERE token=?', old)
        conn.execute('INSERT INTO import_previews VALUES (?,?,?,?)',
                     (token, owner, now + 3600, json.dumps(dict(files=files, models=models, metadata=metadata))))
    for row in old:
        cleanup(folder, row[0])


def claim(conn, token):
    # A write lock also serialises two simultaneous confirmations.
    conn.execute('BEGIN IMMEDIATE')
    row = conn.execute('SELECT manifest FROM import_previews WHERE token=? AND owner=? AND expires>?',
                       (token, owner_key(), int(time.time()))).fetchone()
    if not row:
        raise ValueError('This preview expired or was replaced. Inspect the files again.')
    conn.execute('DELETE FROM import_previews WHERE token=?', (token,))
    return json.loads(row[0])


def verified_files(folder, token, manifest):
    streams = {}
    for kind, digest in manifest['files'].items():
        source = path(folder, token, kind)
        if not source.is_file():
            raise ValueError('A preview file is missing. Inspect the files again.')
        data = source.read_bytes()
        if hashlib.sha256(data).hexdigest() != digest:
            raise ValueError('A preview file changed. Inspect the files again.')
        streams[kind] = io.BytesIO(data)
    return streams
