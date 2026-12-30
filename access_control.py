"""Workspace authentication, absolute sessions and single-use recovery links."""
import hashlib
import hmac
import os
from pathlib import Path
import re
import secrets
import sqlite3
import tempfile
import time
from contextlib import closing
from datetime import datetime, timedelta, timezone
from urllib.parse import urlsplit

from argon2 import PasswordHasher
from argon2.exceptions import InvalidHashError, VerificationError
from flask import abort, flash, g, jsonify, redirect, render_template, request, session, url_for
from flask.sessions import SecureCookieSessionInterface

HASHER = PasswordHasher(time_cost=2, memory_cost=19456, parallelism=1)
DUMMY_HASH = HASHER.hash(secrets.token_urlsafe(32))
SESSION_SECONDS = 24 * 60 * 60
REMEMBER_SECONDS = 30 * SESSION_SECONDS
WINDOW = 15 * 60


class AccessCookieSessionInterface(SecureCookieSessionInterface):
    def get_expiration_time(self, app, session):
        if session.permanent and session.get('access_expires'):
            return datetime.fromtimestamp(session['access_expires'], timezone.utc)
        return super().get_expiration_time(app, session)


def digest(value):
    return hashlib.sha256(value.encode('utf-8')).hexdigest()


USER_SCHEMA = """
    CREATE TABLE IF NOT EXISTS access_users (
        id INTEGER PRIMARY KEY, username TEXT NOT NULL UNIQUE COLLATE NOCASE,
        role TEXT NOT NULL CHECK(role IN ('owner','manager')),
        password_hash TEXT, enabled INTEGER NOT NULL DEFAULT 1,
        created_at INTEGER NOT NULL, last_login INTEGER);
"""


def migrate_accounts(conn):
    # SQLite requires rebuilding the parent table to remove UNIQUE(role).
    # Preserve IDs so sessions, credentials and outstanding links keep working.
    database = conn.execute("PRAGMA database_list").fetchone()[2]
    if database:
        directory = Path(database).parent / "instance"
        directory.mkdir(exist_ok=True)
        with tempfile.NamedTemporaryFile(dir=directory, prefix="before-managers-", suffix=".db", delete=False) as file:
            backup_path = file.name
        with closing(sqlite3.connect(backup_path)) as backup:
            conn.backup(backup)
            if backup.execute("PRAGMA quick_check").fetchone()[0] != "ok":
                raise RuntimeError("Account migration backup failed verification")

    foreign_keys = conn.execute("PRAGMA foreign_keys").fetchone()[0]
    conn.execute("PRAGMA foreign_keys=OFF")
    try:
        with conn:
            conn.execute("BEGIN IMMEDIATE")
            if has_unique_role(conn):
                conn.execute(USER_SCHEMA.replace("access_users", "new_access_users"))
                conn.execute("INSERT INTO new_access_users SELECT id,username,role,password_hash,enabled,created_at,last_login FROM access_users")
                conn.execute("DROP TABLE access_users")
                conn.execute("ALTER TABLE new_access_users RENAME TO access_users")
                conn.execute("CREATE UNIQUE INDEX single_owner ON access_users(role) WHERE role='owner'")
                if conn.execute("SELECT 1 FROM access_users WHERE username='markmich' AND role='manager'").fetchone():
                    conn.execute("INSERT INTO access_users(username,role,created_at) VALUES ('nadia','manager',?)", (int(time.time()),))
                    audit(conn, None, 'manager_nadia_setup_pending')
                for table in ('access_sessions', 'access_reset_tokens'):
                    if conn.execute(f"PRAGMA foreign_key_check({table})").fetchone():
                        raise RuntimeError("Invalid account reference")
    finally:
        if foreign_keys:
            conn.execute("PRAGMA foreign_keys=ON")


def has_unique_role(conn):
    return any(row[2] and not row[4] and
               conn.execute("SELECT name FROM pragma_index_info(?)", (row[1],)).fetchone()[0] == 'role'
               for row in conn.execute("PRAGMA index_list(access_users)"))


def init_access(conn):
    conn.executescript(USER_SCHEMA + '''
    CREATE TABLE IF NOT EXISTS access_sessions (
        token_hash TEXT PRIMARY KEY, user_id INTEGER NOT NULL REFERENCES access_users(id),
        created_at INTEGER NOT NULL, expires_at INTEGER NOT NULL);
    CREATE TABLE IF NOT EXISTS access_reset_tokens (
        token_hash TEXT PRIMARY KEY, user_id INTEGER NOT NULL REFERENCES access_users(id),
        purpose TEXT NOT NULL, expires_at INTEGER NOT NULL, used_at INTEGER);
    CREATE TABLE IF NOT EXISTS access_attempts (
        id INTEGER PRIMARY KEY, account_key TEXT NOT NULL, ip_key TEXT NOT NULL,
        attempted_at INTEGER NOT NULL, kind TEXT NOT NULL);
    CREATE INDEX IF NOT EXISTS idx_access_attempts ON access_attempts(kind,attempted_at);
    CREATE TABLE IF NOT EXISTS access_audit (
        id INTEGER PRIMARY KEY, user_id INTEGER, action TEXT NOT NULL,
        occurred_at INTEGER NOT NULL);
    ''')
    if has_unique_role(conn):
        migrate_accounts(conn)
    conn.execute("CREATE UNIQUE INDEX IF NOT EXISTS single_owner ON access_users(role) WHERE role='owner'")


def audit(conn, user_id, action):
    conn.execute('INSERT INTO access_audit(user_id,action,occurred_at) VALUES (?,?,?)',
                 (user_id, action, int(time.time())))


def ensure_accounts(conn, owner='ziyanang', manager='markmich'):
    if len({owner.casefold(), manager.casefold(), 'nadia'}) != 3:
        raise ValueError('The usernames must be different.')
    for username in (owner, manager):
        if not re.fullmatch(r'[a-zA-Z0-9._-]{3,64}', username):
            raise ValueError('Use 3–64 letters, numbers, dots, underscores or hyphens.')
    if conn.execute('SELECT 1 FROM access_users').fetchone():
        raise ValueError('Accounts already exist. Use recover instead of initial setup.')
    with conn:
        for username, role in ((owner, 'owner'), (manager, 'manager'), ('nadia', 'manager')):
            conn.execute('INSERT INTO access_users(username,role,created_at) VALUES (?,?,?)',
                         (username, role, int(time.time())))
        audit(conn, None, 'console_initial_setup')


def issue_reset(conn, user_id, purpose='reset', actor=None):
    token = secrets.token_urlsafe(32)
    expires = int(time.time()) + (24*3600 if purpose == 'setup' else 30*60)
    conn.execute('UPDATE access_reset_tokens SET used_at=? WHERE user_id=? AND used_at IS NULL',
                 (int(time.time()), user_id))
    conn.execute('INSERT INTO access_reset_tokens VALUES (?,?,?,?,NULL)', (digest(token), user_id, purpose, expires))
    audit(conn, actor, f'{purpose}_link_issued_for_{user_id}')
    return token


def reset_url(origin, token):
    parts = urlsplit(origin)
    if parts.scheme != 'https' and not (parts.scheme == 'http' and parts.hostname in ('localhost','127.0.0.1')):
        raise ValueError('The public origin must use HTTPS.')
    if not parts.netloc or parts.username or parts.password or parts.query or parts.fragment or parts.path not in ('','/'):
        raise ValueError('Enter the application origin without a path or credentials.')
    # Fragments never reach access logs or Referer headers. The reset page removes it.
    return origin.rstrip('/') + '/auth/reset#' + token


def valid_password(password):
    return isinstance(password, str) and 12 <= len(password) <= 128


def verify_password(stored, password):
    try:
        return HASHER.verify(stored or DUMMY_HASH, password)
    except (VerificationError, InvalidHashError):
        return False


def new_session(conn, user_id, remember=False):
    token = secrets.token_urlsafe(32)
    now = int(time.time())
    conn.execute('DELETE FROM access_sessions WHERE expires_at<=?', (now,))
    lifetime = REMEMBER_SECONDS if remember else SESSION_SECONDS
    conn.execute('INSERT INTO access_sessions VALUES (?,?,?,?)', (digest(token), user_id, now, now+lifetime))
    return token


def throttle(conn, username, kind):
    now = int(time.time())
    account = digest(username.casefold())
    ip = digest(request.remote_addr or 'unknown')
    conn.execute('DELETE FROM access_attempts WHERE attempted_at<?', (now-WINDOW,))
    counts = conn.execute('SELECT SUM(account_key=?), SUM(ip_key=?) FROM access_attempts WHERE kind=? AND attempted_at>=?',
                          (account, ip, kind, now-WINDOW)).fetchone()
    if (counts[0] or 0) >= 5 or (counts[1] or 0) >= 20:
        return False
    conn.execute('INSERT INTO access_attempts(account_key,ip_key,attempted_at,kind) VALUES (?,?,?,?)',
                 (account, ip, now, kind))
    return True


def configure_secret(app):
    configured = os.environ.get('FLASK_SECRET_KEY')
    if configured:
        if len(configured) < 32 or configured == 'super_secret_performance_key':
            raise RuntimeError('FLASK_SECRET_KEY must be a strong random secret of at least 32 characters.')
        return configured
    folder = Path(app.instance_path)
    folder.mkdir(parents=True, exist_ok=True)
    path = folder/'session-secret'
    try:
        fd = os.open(str(path), os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
        with os.fdopen(fd, 'w', encoding='ascii') as handle:
            handle.write(secrets.token_hex(32))
    except FileExistsError:
        pass
    secret = path.read_text(encoding='ascii').strip()
    if len(secret) < 32:
        raise RuntimeError('The persisted session secret is invalid.')
    return secret


def malaysia_time(value):
    if isinstance(value, (int,float)):
        stamp = datetime.fromtimestamp(value,timezone.utc)
    else:
        stamp = datetime.fromisoformat(str(value).replace('Z','+00:00'))
        if stamp.tzinfo is None:
            stamp = stamp.replace(tzinfo=timezone.utc)
    return stamp.astimezone(timezone(timedelta(hours=8)))


def session_reference(token_hash):
    # The public action identifier is separate from both the cookie and its stored digest.
    return digest('session-management:' + token_hash)


def access_overview(conn):
    users = [dict(row) for row in conn.execute("""
        SELECT id, username, role, enabled, password_hash IS NOT NULL AS ready, last_login,
               (SELECT max(occurred_at) FROM access_audit a WHERE a.user_id=access_users.id
                AND a.action='sign_in_failed') AS last_failure
        FROM access_users ORDER BY role DESC,username""")]
    names = {u['id']: u['username'] for u in users}
    sessions = conn.execute("""
        SELECT s.token_hash,s.user_id,s.created_at,s.expires_at,s.token_hash=? AS is_current
        FROM access_sessions s JOIN access_users u ON u.id=s.user_id
        WHERE s.expires_at>? AND u.enabled=1 AND u.password_hash IS NOT NULL
        ORDER BY s.created_at DESC""", (digest(session['access_sid']), int(time.time()))).fetchall()
    for user in users:
        user['sessions'] = [dict(created_at=row['created_at'], expires_at=row['expires_at'],
                                 is_current=row['is_current'], reference=session_reference(row['token_hash']))
                            for row in sessions if row['user_id']==user['id']]
    page = max(1, min(1000000, request.args.get('page', 1, type=int)))
    events = []
    for row in conn.execute("""SELECT occurred_at,user_id,action FROM access_audit
            ORDER BY id DESC LIMIT 26 OFFSET ?""", ((page-1)*25,)):
        label, _, target = row['action'].partition('_for_')
        subject = names.get(int(target), 'Former account') if target.isdigit() else None
        events.append(dict(at=row['occurred_at'], user=names.get(row['user_id'], 'Console'),
                           action=label.replace('_',' ').capitalize(), subject=subject))
    return dict(users=users, events=events[:25], page=page, older=len(events)>25)


def register_access(app, get_db):
    @app.template_filter('my_time')
    def my_time(stamp):
        return malaysia_time(stamp).strftime('%d %b %Y, %H:%M') if stamp else 'Never'

    app.secret_key = configure_secret(app)
    app.session_interface = AccessCookieSessionInterface()
    app.config.update(SESSION_COOKIE_NAME='ae_access', SESSION_COOKIE_HTTPONLY=True,
                      SESSION_COOKIE_SECURE=os.environ.get('AE_LOCAL_HTTP') != '1',
                      SESSION_COOKIE_SAMESITE='Lax', SESSION_REFRESH_EACH_REQUEST=False,
                      PERMANENT_SESSION_LIFETIME=timedelta(seconds=REMEMBER_SECONDS),
                      AUTH_PUBLIC_ORIGIN=os.environ.get('AUTH_PUBLIC_ORIGIN','https://nkw.pythonanywhere.com'))

    def csrf_token():
        if '_access_csrf' not in session:
            session['_access_csrf'] = secrets.token_urlsafe(32)
        return session['_access_csrf']

    app.jinja_env.globals['csrf_token'] = csrf_token

    @app.before_request
    def require_access():
        g.access_user = None
        g.access_nonce = secrets.token_urlsafe(20)
        if app.config['SESSION_COOKIE_SECURE'] and not request.is_secure and not app.testing:
            return redirect(app.config['AUTH_PUBLIC_ORIGIN'].rstrip('/') + request.path, code=308)
        public = request.endpoint in ('access_login','access_forgot','access_reset') or (
            request.endpoint == 'static' and request.view_args.get('filename') in ('access.css','ae-mark.svg','ae-tab.svg'))
        # The webhook performs its own mandatory HMAC verification and fails closed.
        if request.endpoint == 'github_deploy':
            return None
        token = session.get('access_sid')
        if token:
            with closing(get_db()) as conn:
                row = conn.execute('SELECT u.id,u.username,u.role,s.expires_at FROM access_sessions s JOIN access_users u ON u.id=s.user_id '
                                   'WHERE s.token_hash=? AND s.expires_at>? AND u.enabled=1 AND u.password_hash IS NOT NULL',
                                   (digest(token), int(time.time()))).fetchone()
                if row:
                    g.access_user = dict(row)
                else:
                    with conn:
                        conn.execute('DELETE FROM access_sessions WHERE token_hash=?', (digest(token),))
                    session.clear()
        if not public and not g.access_user:
            if request.path.startswith('/api/') or request.is_json or request.method not in ('GET','HEAD','OPTIONS'):
                return jsonify(error='Sign in to continue.', login=url_for('access_login')), 401
            return redirect(url_for('access_login'))
        if not public and g.access_user['role'] != 'owner':
            if request.endpoint in ('upload', 'tat_adjustment_review', 'access_manage', 'correction_history',
                                    'export_pptx', 'export_quarterly_pptx'):
                abort(403)
            if request.method not in ('GET', 'HEAD', 'OPTIONS') and request.endpoint != 'access_logout':
                abort(403, 'Only the Owner can change tracker data.')
        if request.method not in ('GET','HEAD','OPTIONS'):
            supplied = request.headers.get('X-CSRF-Token') or request.form.get('_csrf','')
            expected = session.get('_access_csrf','')
            if not expected or not isinstance(supplied,str) or not hmac.compare_digest(expected, supplied):
                abort(400, 'This form expired. Refresh the page and try again.')
        return None

    @app.after_request
    def private_response(response):
        response.headers['Cache-Control'] = 'no-store, private'
        response.headers['Referrer-Policy'] = 'no-referrer'
        response.headers['X-Content-Type-Options'] = 'nosniff'
        response.headers['X-Frame-Options'] = 'DENY'
        if request.is_secure:
            response.headers['Strict-Transport-Security'] = 'max-age=31536000'
        if request.endpoint in ('access_login','access_forgot','access_reset'):
            nonce = g.get('access_nonce','')
            response.headers['Content-Security-Policy'] = f"default-src 'none'; img-src 'self'; style-src 'self'; script-src 'nonce-{nonce}'; form-action 'self'; base-uri 'none'; frame-ancestors 'none'"
        return response

    @app.context_processor
    def access_context():
        return dict(access_user=g.get('access_user'), can_edit=bool(g.access_user and g.access_user['role'] == 'owner'), access_nonce=g.get('access_nonce'))

    @app.route('/login', methods=['GET','POST'], endpoint='access_login')
    def login():
        if g.access_user:
            return redirect(url_for('management' if g.access_user['role']=='manager' else 'dashboard'))
        error, status = None, 200
        if request.method == 'POST':
            username = request.form.get('username','').strip()[:64]
            password = request.form.get('password','')
            with closing(get_db()) as conn:
                with conn:
                    conn.execute('BEGIN IMMEDIATE')
                    if not throttle(conn, username, 'login'):
                        error, status = 'Too many attempts. Please try again in 15 minutes.', 429
                    else:
                        user = conn.execute('SELECT * FROM access_users WHERE username=? COLLATE NOCASE', (username,)).fetchone()
                        checked = verify_password(user['password_hash'] if user else None, password if len(password)<=128 else '')
                        if user and user['enabled'] and user['password_hash'] and checked:
                            remember = request.form.get('remember') == '1'
                            sid = new_session(conn, user['id'], remember=remember)
                            expires = conn.execute('SELECT expires_at FROM access_sessions WHERE token_hash=?', (digest(sid),)).fetchone()[0]
                            conn.execute('UPDATE access_users SET last_login=? WHERE id=?', (int(time.time()),user['id']))
                            conn.execute('DELETE FROM access_attempts WHERE account_key=? AND kind=?', (digest(username.casefold()),'login'))
                            audit(conn, user['id'], 'sign_in')
                            session.clear()
                            session.permanent = True
                            session['access_sid'] = sid
                            session['access_expires'] = expires
                            csrf_token()
                            return redirect(url_for('management' if user['role']=='manager' else 'dashboard'))
                        if user:
                            audit(conn, user['id'], 'sign_in_failed')
                        error = 'Unable to sign in. Check your username and password.'
        return render_template('access_login.html', error=error), status

    @app.route('/auth/forgot', endpoint='access_forgot')
    def forgot():
        return render_template('access_forgot.html')

    @app.route('/auth/reset', methods=['GET','POST'], endpoint='access_reset')
    def reset():
        error, status = None, 200
        if request.method == 'POST':
            token = request.form.get('token','')
            password = request.form.get('password','')
            if not valid_password(password) or password != request.form.get('confirmation'):
                error = 'Use 12–128 characters and enter the same password twice.'
            else:
                with closing(get_db()) as conn:
                    with conn:
                        conn.execute('BEGIN IMMEDIATE')
                        if not throttle(conn, '', 'reset'):
                            error, status = 'Too many attempts. Please try again in 15 minutes.', 429
                        else:
                            row = conn.execute('SELECT t.user_id FROM access_reset_tokens t JOIN access_users u ON u.id=t.user_id WHERE t.token_hash=? AND t.used_at IS NULL AND t.expires_at>? AND u.enabled=1',
                                               (digest(token[:256]),int(time.time()))).fetchone()
                            if not row:
                                error = 'This link is invalid or expired. Request a new link.'
                            else:
                                conn.execute('UPDATE access_users SET password_hash=? WHERE id=?', (HASHER.hash(password),row[0]))
                                conn.execute('UPDATE access_reset_tokens SET used_at=? WHERE user_id=? AND used_at IS NULL', (int(time.time()),row[0]))
                                conn.execute('DELETE FROM access_sessions WHERE user_id=?', (row[0],))
                                audit(conn, row[0], 'password_set_and_sessions_revoked')
                                session.clear()
                                flash('Password saved. Sign in with your username and new password.', 'success')
                                return redirect(url_for('access_login'))
        return render_template('access_reset.html', error=error, reset_token=request.form.get('token','') if request.method=='POST' else ''), status

    @app.post('/logout', endpoint='access_logout')
    def logout():
        with closing(get_db()) as conn:
            with conn:
                conn.execute('DELETE FROM access_sessions WHERE token_hash=?', (digest(session.get('access_sid','')),))
                audit(conn, g.access_user['id'], 'sign_out')
        session.clear()
        return redirect(url_for('access_login'))

    @app.route('/access', methods=['GET','POST'], endpoint='access_manage')
    def manage():
        if g.access_user['role'] != 'owner':
            abort(403)
        if request.args.get('view') == 'publishing':
            import slide_publish
            with slide_publish.store(app.instance_path) as db:
                if request.method == 'POST':
                    try:
                        slide_publish.manage_recipient(db, request.form)
                    except slide_publish.PublishError as exc:
                        flash(str(exc), 'danger')
                    else:
                        flash('Report recipients updated.', 'success')
                    return redirect(url_for('access_manage', view='publishing'))
                return render_template('access_manage.html', recipients=slide_publish.contacts(db))
        link, error, target = None, None, None
        with closing(get_db()) as conn:
            if request.method == 'POST':
                with conn:
                    conn.execute('BEGIN IMMEDIATE')
                    user = conn.execute('SELECT * FROM access_users WHERE id=?', (g.access_user['id'],)).fetchone()
                    if not throttle(conn, user['username'], 'reauth'):
                        error = 'Too many attempts. Please try again in 15 minutes.'
                    elif not verify_password(user['password_hash'], request.form.get('password','')[:129]):
                        error = 'Your current password was not accepted.'
                    else:
                        conn.execute('DELETE FROM access_attempts WHERE account_key=? AND kind=?',
                                     (digest(user['username'].casefold()), 'reauth'))
                        target = conn.execute(
                            "SELECT * FROM access_users WHERE role='manager' AND id=?",
                            (request.form.get('manager_id', type=int),)
                        ).fetchone()
                        action = request.form.get('action')
                        if action == 'end_session':
                            user_id = request.form.get('account_id', type=int)
                            ref = request.form.get('reference','')
                            candidates = conn.execute('''SELECT token_hash FROM access_sessions
                                WHERE user_id=? AND expires_at>? AND token_hash<>?''',
                                (user_id, int(time.time()), digest(session['access_sid'])))
                            key = next((r[0] for r in candidates if session_reference(r[0])==ref), None)
                            if key:
                                conn.execute('DELETE FROM access_sessions WHERE token_hash=? AND user_id=?', (key,user_id))
                                audit(conn,user['id'],f"session_revoked_for_{user_id}")
                                flash('The selected session has ended.', 'success')
                            else:
                                error='This session has expired, is current or is no longer available.'
                        elif action == 'enable' and target and not target['enabled']:
                            conn.execute('UPDATE access_users SET enabled=1 WHERE id=?', (target['id'],))
                            audit(conn, user['id'], f"manager_reactivated_for_{target['id']}")
                            flash(f"Reactivated {target['username']}. No password link was created.", 'success')
                        elif target and not target['enabled']:
                            error = 'This account is disabled. Reactivate it separately before creating a link.'
                        elif action == 'reset' and target:
                            purpose = 'reset' if target['password_hash'] else 'setup'
                            link = reset_url(app.config['AUTH_PUBLIC_ORIGIN'], issue_reset(conn,target['id'],purpose,user['id']))
                        elif action == 'revoke' and target:
                            conn.execute('DELETE FROM access_sessions WHERE user_id=?', (target['id'],))
                            audit(conn,user['id'],f"manager_sessions_revoked_for_{target['id']}")
                            flash(f"Signed out {target['username']} on all devices.", 'success')
                        elif action == 'disable' and target:
                            conn.execute('UPDATE access_users SET enabled=0 WHERE id=?', (target['id'],))
                            conn.execute('DELETE FROM access_sessions WHERE user_id=?', (target['id'],))
                            conn.execute('UPDATE access_reset_tokens SET used_at=? WHERE user_id=? AND used_at IS NULL', (int(time.time()),target['id']))
                            audit(conn,user['id'],f"manager_disabled_for_{target['id']}")
                            flash(f"Disabled access for {target['username']}.", 'success')
                        else:
                            error = 'Choose an available manager action.'
            overview = access_overview(conn)
        return render_template('access_manage.html', **overview, reset_link=link, target=target, error=error)
