import hashlib
import hmac
import io
import json
import re
import sqlite3
import time
import unittest
from unittest.mock import patch
from contextlib import closing, redirect_stdout

from access_control import HASHER, digest, issue_reset, SESSION_SECONDS, REMEMBER_SECONDS
from test_regressions import RegressionTests


class AccessTests(unittest.TestCase):
    connection = RegressionTests.connection
    snapshot = RegressionTests.snapshot

    @classmethod
    def setUpClass(cls):
        RegressionTests.setUpClass.__func__(cls)

    @classmethod
    def tearDownClass(cls):
        RegressionTests.tearDownClass.__func__(cls)

    def setUp(self):
        RegressionTests.setUp(self)
        self.client = self.web.app.test_client()  # No auto-login or CSRF injection.
        self.password = 'Synthetic owner passphrase 2026!'
        with self.connection() as conn:
            conn.execute("UPDATE access_users SET username='ziyanang' WHERE role='owner'")
            conn.execute("INSERT INTO access_users(username,role,password_hash,created_at) VALUES ('markmich','manager',?,0)",(type(self).owner_test_hash,))
            self.owner = conn.execute("SELECT id FROM access_users WHERE role='owner'").fetchone()[0]
            self.manager = conn.execute("SELECT id FROM access_users WHERE role='manager'").fetchone()[0]
            conn.execute('DELETE FROM access_sessions')

    def csrf(self, client=None):
        client = client or self.client
        with client.session_transaction() as session:
            return session.get('_access_csrf','')

    def login(self, username='ziyanang', client=None, remember=False):
        client = client or self.client
        client.get('/login')
        return client.post('/login',data={'username':username,'password':self.password,'_csrf':self.csrf(client),'remember':'1' if remember else ''})

    def test_remember_me_survives_restart_and_expires_after_thirty_days(self):
        self.login(remember=True)
        with self.connection() as conn:
            created,expires=conn.execute('SELECT created_at,expires_at FROM access_sessions').fetchone()
        self.assertEqual(expires-created,REMEMBER_SECONDS)
        cookie=self.client.get_cookie('ae_access')
        self.assertAlmostEqual(cookie.expires.timestamp(),expires,delta=1)
        restarted=self.web.app.test_client()
        restarted.set_cookie('ae_access',cookie.value)
        with patch('access_control.time.time',return_value=created+2*SESSION_SECONDS):
            self.assertEqual(restarted.get('/team').status_code,200)
        with self.connection() as conn:
            self.assertEqual(conn.execute('SELECT expires_at FROM access_sessions').fetchone()[0],expires)
        with patch('access_control.time.time',return_value=expires+1):
            self.assertEqual(restarted.get('/team').status_code,302)

    def test_normal_cookie_expires_after_twenty_four_hours(self):
        self.login()
        with self.connection() as conn:
            expires=conn.execute('SELECT expires_at FROM access_sessions').fetchone()[0]
        self.assertAlmostEqual(self.client.get_cookie('ae_access').expires.timestamp(),expires,delta=1)

    def test_reset_revokes_remembered_device(self):
        self.login(remember=True)
        remembered_cookie=self.client.get_cookie('ae_access').value
        self.assertEqual(self.reset(self.token(self.owner)).status_code,302)
        restarted=self.web.app.test_client()
        restarted.set_cookie('ae_access',remembered_cookie)
        self.assertEqual(restarted.get('/').status_code,302)

    def test_management_landing_and_owner_closing_permissions(self):
        self.assertTrue(self.login('markmich').location.endswith('/management'))
        html=self.client.get('/management').text
        self.assertIn('Station performance',html)
        self.assertNotIn('data-health',html)
        self.assertEqual(self.client.get('/data-health').status_code,403)
        self.assertEqual(self.client.post('/data-health',data={'_csrf':self.csrf()}).status_code,403)
        results=self.client.get('/quick-find').json
        self.assertTrue(any(r['name']=='Test Engineer' for r in results))
        self.assertTrue(all(r['url'].startswith('/history?') for r in results))

    def test_navigation_links_keep_manager_out_of_owner_controls(self):
        self.login()
        for view,label in [('timeline','Employment timeline'),('display','Display preferences'),('kpi','KPI targets')]:
            response=self.client.get('/team?view='+view)
            self.assertEqual(response.status_code,200)
            self.assertIn('id="workspacePage">'+label,response.get_data(as_text=True))
        self.client.post('/logout',data={'_csrf':self.csrf()})
        self.login('markmich')
        html=self.client.get('/').get_data(as_text=True)
        self.assertIn('Display preferences',html)
        self.assertNotIn('Users &amp; access',html)
        self.assertNotIn('href="/access"',html)

    def test_manager_permissions_and_account_isolation(self):
        with self.connection() as conn:
            nadia = conn.execute("INSERT INTO access_users(username,role,password_hash,created_at) VALUES ('nadia','manager',?,0)", (type(self).owner_test_hash,)).lastrowid
        self.login('nadia')
        history = self.client.get('/history?mode=engineer&target=1').get_data(as_text=True)
        self.assertIn('TAT simulator', history)
        self.assertIn('Saved TAT adjustments', history)
        self.assertNotIn('apply scenario', history)
        self.assertNotIn('Add staff member', self.client.get('/team').get_data(as_text=True))
        self.assertEqual(self.client.get('/export_engineer_calibrations/1').status_code, 200)
        self.assertEqual(self.client.get('/activity').status_code, 403)
        self.assertEqual(self.client.get('/corrections').status_code, 403)
        dashboard = self.client.get('/').text
        self.assertNotIn('href="/corrections', dashboard)
        self.assertNotIn('data-type="quality"', dashboard)
        self.assertNotIn('id="editCellModal"', dashboard)
        self.assertEqual(self.client.get('/upload').status_code, 403)
        self.assertEqual(self.client.get('/history/tat-review/1').status_code, 403)
        for route in self.web.app.url_map.iter_rules():
            if 'POST' not in route.methods or route.endpoint in ('access_reset','access_login','access_logout','github_deploy'):
                continue
            path = re.sub(r'<[^>]+>', '1', route.rule).replace('/targets/1/', '/targets/station/')
            with self.subTest(path=path):
                self.assertEqual(self.client.post(path, data={'_csrf': self.csrf()}).status_code, 403)
        owner = self.web.app.test_client()
        self.login(client=owner)
        form = {'action':'disable', 'password':self.password, '_csrf':self.csrf(owner)}
        for invalid in (None, self.owner):
            owner.post('/access', data=dict(form, manager_id=invalid))
            self.assertEqual(owner.get('/access').status_code, 200)
            self.assertEqual(self.client.get('/').status_code, 200)
        owner.post('/access', data=dict(form, manager_id=nadia))
        self.assertEqual(self.client.get('/').status_code, 302)
        self.assertEqual(self.login('markmich').status_code, 302)
        self.assertEqual(self.client.post('/team', data={'_csrf':self.csrf()}).status_code, 403)
        response = owner.post('/access', data=dict(form, manager_id=nadia, action='reset'))
        self.assertNotIn('/auth/reset#', response.text)
        self.assertIn('Reactivate it separately', response.text)
        with self.connection() as conn:
            self.assertEqual(conn.execute('SELECT enabled FROM access_users WHERE id=?',(nadia,)).fetchone()[0],0)
            self.assertEqual(conn.execute('SELECT COUNT(*) FROM access_reset_tokens').fetchone()[0],0)
        response = owner.post('/access', data=dict(form, manager_id=nadia, action='enable'))
        self.assertNotIn('/auth/reset#', response.text)
        self.assertIn('Reactivated nadia', response.text)
        response = owner.post('/access', data=dict(form, manager_id=nadia, action='reset'))
        self.assertIn('link for nadia', response.get_data(as_text=True))
        with self.connection() as conn:
            self.assertEqual(conn.execute('SELECT user_id FROM access_reset_tokens').fetchone()[0], nadia)

    def test_account_activity_excludes_secrets_and_expired_sessions(self):
        self.login()
        self.login('markmich', client=self.web.app.test_client(), remember=True)
        with self.connection() as conn:
            conn.execute("INSERT INTO access_sessions VALUES ('expired',?,0,1)", (self.owner,))
            tokens = conn.execute('SELECT token_hash FROM access_sessions WHERE expires_at>1').fetchall()
        html = self.client.get('/access').text
        self.assertEqual(html.count('1 active'), 2)
        self.assertIn('This session', html)
        self.assertIn('Sign in', html)
        self.assertIn('Last sign-in (MYT)',html)
        for token, in tokens:
            self.assertNotIn(token,html)
        self.assertNotIn(self.password, html)

    def test_owner_can_end_one_session_only(self):
        from access_control import session_reference,digest
        self.login()
        first,second=self.web.app.test_client(),self.web.app.test_client()
        self.login('markmich',client=first)
        self.login('markmich',client=second)
        with first.session_transaction() as state:
            ref=session_reference(digest(state['access_sid']))
        payload=dict(action='end_session',account_id=self.manager,reference=ref,password=self.password)
        self.assertEqual(first.post('/access',data=dict(payload,_csrf=self.csrf(first))).status_code,403)
        self.assertIn(ref,self.client.get('/access').text)
        self.client.post('/access',data=dict(payload,_csrf=self.csrf(),password='incorrect'))
        self.assertEqual(first.get('/').status_code,200)
        self.client.post('/access',data=dict(payload,_csrf=self.csrf()))
        self.assertEqual(first.get('/').status_code,302)
        self.assertEqual(second.get('/').status_code,200)
        self.assertEqual(self.client.get('/access').status_code,200)

    def test_public_brand_and_private_readiness_details(self):
        for path in ('ae-tab.svg','ae-mark.svg'):
            with self.client.get('/static/'+path) as asset:
                self.assertEqual(asset.status_code,200)
        self.login('markmich')
        with self.connection() as conn:
            conn.execute("UPDATE calibrations SET model_id='HIDDEN-CHECK'")
        html=self.client.get('/?period=2026-11').text
        self.assertIn('Review pending',html)
        self.assertNotIn('HIDDEN-CHECK',html)
        self.assertNotIn('readiness-body',html)

    def test_console_recovery_cannot_reenable_manager(self):
        from manage_access import main
        from contextlib import redirect_stderr
        with self.connection() as conn:
            conn.execute('UPDATE access_users SET enabled=0 WHERE id=?',(self.manager,))
        with patch('sys.argv',['manage_access.py','--db',self.db_path,'recover','markmich']), redirect_stderr(io.StringIO()):
            with self.assertRaises(SystemExit):
                main()
        with self.connection() as conn:
            self.assertEqual(conn.execute('SELECT enabled FROM access_users WHERE id=?',(self.manager,)).fetchone()[0],0)
            self.assertEqual(conn.execute('SELECT COUNT(*) FROM access_reset_tokens').fetchone()[0],0)

    def test_legacy_account_upgrade(self):
        from access_control import init_access, USER_SCHEMA
        with closing(sqlite3.connect(':memory:')) as conn:
            conn.execute('PRAGMA foreign_keys=ON')
            conn.execute(USER_SCHEMA.replace('role TEXT NOT NULL', 'role TEXT NOT NULL UNIQUE'))
            conn.execute("INSERT INTO access_users VALUES (5,'ziyanang','owner','hash',1,0,NULL),(9,'markmich','manager','hash',1,0,NULL)")
            conn.execute("CREATE TABLE access_sessions(token_hash TEXT PRIMARY KEY,user_id INTEGER REFERENCES access_users(id),created_at INTEGER,expires_at INTEGER)")
            conn.execute("INSERT INTO access_sessions VALUES ('session',9,0,1)")
            init_access(conn)
            init_access(conn)
            self.assertEqual(conn.execute("SELECT username,password_hash FROM access_users ORDER BY id").fetchall(),
                             [('ziyanang','hash'), ('markmich','hash'), ('nadia',None)])
            self.assertEqual(conn.execute("SELECT user_id FROM access_sessions").fetchone(), (9,))
            self.assertEqual(conn.execute("PRAGMA foreign_keys").fetchone(), (1,))
            with self.assertRaises(sqlite3.IntegrityError):
                conn.execute("INSERT INTO access_users(username,role,created_at) VALUES ('another','owner',0)")

    def token(self, user_id, purpose='reset'):
        with self.connection() as conn:
            return issue_reset(conn,user_id,purpose)

    def reset(self, token, password='Another synthetic passphrase 2026!'):
        self.client.get('/auth/reset')
        return self.client.post('/auth/reset',data={'_csrf':self.csrf(),'token':token,'password':password,'confirmation':password})

    def test_every_application_route_is_guarded_including_exports_and_updates(self):
        before=self.snapshot()
        for rule in self.web.app.url_map.iter_rules():
            if rule.endpoint.startswith('access_') or rule.endpoint in ('static','github_deploy'):
                continue
            path=re.sub(r'<(?:[^:>]+:)?([^>]+)>','1',rule.rule)
            if 'GET' in rule.methods:
                response=self.client.get(path)
                self.assertIn(response.status_code,(302,401),path)
                if response.status_code==302:
                    self.assertTrue(response.location.endswith('/login'),path)
            for method in rule.methods & {'POST','PUT','PATCH','DELETE'}:
                self.assertEqual(self.client.open(path,method=method,json={}).status_code,401,path)
        self.assertEqual(before,self.snapshot())
        self.assertEqual(self.client.get('/static/app.js').status_code,302)
        self.assertEqual(self.client.get('/static/access.css').status_code,200)
        self.assertNotIn('Test Engineer',self.client.get('/login').get_data(as_text=True))

    def test_login_rotates_session_and_password_hash_stays_private(self):
        self.client.get('/login')
        old=self.csrf()
        self.assertEqual(self.login().status_code,302)
        self.assertNotEqual(old,self.csrf())
        self.assertEqual(self.client.get('/').status_code,200)
        with self.connection() as conn:
            stored=conn.execute('SELECT password_hash FROM access_users WHERE id=?',(self.owner,)).fetchone()[0]
        self.assertTrue(stored.startswith('$argon2id$'))
        self.assertNotIn(self.password,stored)
        response=self.client.get('/access')
        self.assertNotIn(stored,response.get_data(as_text=True))
        self.assertEqual(response.headers['Cache-Control'],'no-store, private')

    def test_absolute_24_hour_expiry_never_slides_with_activity(self):
        self.login()
        with self.connection() as conn:
            created,expires=conn.execute('SELECT created_at,expires_at FROM access_sessions').fetchone()
        self.assertEqual(expires-created,SESSION_SECONDS)
        with patch('access_control.time.time',return_value=expires-1):
            self.assertEqual(self.client.get('/team').status_code,200)
        with self.connection() as conn:
            self.assertEqual(conn.execute('SELECT expires_at FROM access_sessions').fetchone()[0],expires)
        with patch('access_control.time.time',return_value=expires+1):
            self.assertEqual(self.client.get('/team').status_code,302)
            self.assertEqual(self.client.post('/api/update_cell',json={}).status_code,401)

    def test_reset_is_single_use_expires_and_revokes_existing_sessions(self):
        self.login('markmich')
        old_cookie=self.client.get_cookie('ae_access').value
        token=self.token(self.manager)
        with self.connection() as conn:
            self.assertNotEqual(conn.execute('SELECT token_hash FROM access_reset_tokens').fetchone()[0],token)
        self.assertEqual(self.reset(token).status_code,302)
        replay=self.web.app.test_client()
        replay.set_cookie('ae_access',old_cookie)
        self.assertEqual(replay.get('/').status_code,302)
        self.assertIn('invalid or expired',self.reset(token).get_data(as_text=True))
        expired=self.token(self.manager)
        with self.connection() as conn:
            conn.execute('UPDATE access_reset_tokens SET expires_at=0 WHERE token_hash=?',(digest(expired),))
        self.assertIn('invalid or expired',self.reset(expired).get_data(as_text=True))
        self.assertEqual(self.reset('not-a-valid-token').status_code,200)

    def test_setup_and_reset_do_not_touch_performance_inputs(self):
        before=self.snapshot()
        with self.connection() as conn:
            conn.execute('UPDATE access_users SET password_hash=NULL WHERE id=?',(self.manager,))
        token=self.token(self.manager,'setup')
        self.assertEqual(self.reset(token).status_code,302)
        self.assertEqual(before,self.snapshot())
        with self.connection() as conn:
            stored=conn.execute('SELECT password_hash FROM access_users WHERE id=?',(self.manager,)).fetchone()[0]
        self.assertTrue(HASHER.verify(stored,'Another synthetic passphrase 2026!'))

    def test_password_minimum_is_twelve_characters(self):
        token=self.token(self.manager,'setup')
        response=self.reset(token,'a'*11)
        self.assertIn('Use 12–128 characters',response.get_data(as_text=True))
        response=self.reset(token,'a'*129)
        self.assertIn('Use 12–128 characters',response.get_data(as_text=True))
        self.assertEqual(self.reset(token,'Synthetic12!').status_code,302)
        with self.connection() as conn:
            stored=conn.execute('SELECT password_hash FROM access_users WHERE id=?',(self.manager,)).fetchone()[0]
        self.assertTrue(HASHER.verify(stored,'Synthetic12!'))

    def test_owner_only_management_requires_password_and_csrf(self):
        self.login('markmich')
        self.assertEqual(self.client.get('/access').status_code,403)
        self.assertEqual(self.client.post('/access',data={'action':'reset','manager_id':self.manager,'password':self.password,'_csrf':self.csrf()}).status_code,403)
        self.client.post('/logout',data={'_csrf':self.csrf()})
        self.login('ziyanang')
        self.assertEqual(self.client.post('/access',data={'action':'reset','manager_id':self.manager,'password':self.password}).status_code,400)
        response=self.client.post('/access',data={'action':'reset','manager_id':self.manager,'password':'wrong','_csrf':self.csrf()})
        self.assertNotIn('id="resetLink"',response.get_data(as_text=True))
        response=self.client.post('/access',data={'action':'reset','manager_id':self.manager,'password':self.password,'_csrf':self.csrf()})
        self.assertIn('/auth/reset#',response.get_data(as_text=True))
        self.assertEqual(self.client.get('/mute_technician?username=someone').status_code,405)
        self.assertEqual(self.client.post('/api/update_cell',json={}).status_code,400)

    def test_logout_and_disable_revoke_server_sessions(self):
        self.login('markmich')
        cookie=self.client.get_cookie('ae_access').value
        self.assertEqual(self.client.post('/logout',data={'_csrf':self.csrf()}).status_code,302)
        self.client.set_cookie('ae_access',cookie)
        self.assertEqual(self.client.get('/').status_code,302)
        self.login('markmich')
        other=self.web.app.test_client()
        self.login('ziyanang',other)
        self.assertEqual(other.post('/access',data={'action':'disable','manager_id':self.manager,'password':self.password,'_csrf':self.csrf(other)}).status_code,200)
        self.assertEqual(self.client.get('/').status_code,302)

    def test_login_throttle_and_generic_failures(self):
        self.client.get('/login')
        def attempt(username):
            return self.client.post('/login',data={'username':username,'password':'wrong','_csrf':self.csrf()})
        self.assertIn('Unable to sign in',attempt('unknown').get_data(as_text=True))
        self.assertIn('Unable to sign in',attempt('markmich').get_data(as_text=True))
        for _ in range(4):
            self.assertEqual(attempt('markmich').status_code,200)
        self.assertEqual(attempt('markmich').status_code,429)

    def test_console_recovery_issues_link_without_readable_password(self):
        from manage_access import main
        output=io.StringIO()
        with patch('sys.argv',['manage_access.py','--db',self.db_path,'recover','ziyanang']),redirect_stdout(output):
            main()
        self.assertIn('https://nkw.pythonanywhere.com/auth/reset#',output.getvalue())
        self.assertNotIn(self.password,output.getvalue())
        token=output.getvalue().split('#')[-1].strip()
        self.assertEqual(self.reset(token).status_code,302)

    def test_webhook_fails_closed_and_only_signed_main_push_deploys(self):
        with patch.dict('os.environ',{'GITHUB_WEBHOOK_SECRET':''}):
            self.assertEqual(self.client.post('/api/github-deploy',json={}).status_code,403)
        body=json.dumps({'ref':'refs/heads/main'}).encode()
        secret='Synthetic webhook secret 2026'
        signature='sha256='+hmac.new(secret.encode(),body,hashlib.sha256).hexdigest()
        with patch.dict('os.environ',{'GITHUB_WEBHOOK_SECRET':secret}),patch('subprocess.run') as run:
            self.assertEqual(self.client.post('/api/github-deploy',data=body,content_type='application/json').status_code,403)
            response=self.client.post('/api/github-deploy',data=body,content_type='application/json',headers={'X-Hub-Signature-256':signature,'X-GitHub-Event':'push'})
            self.assertEqual(response.status_code,200)
            self.assertEqual(run.call_count,1)
            self.assertEqual(run.call_args.args[0][-3:], ['--ff-only','origin','main'])
        from pathlib import Path
        with patch.dict('os.environ', {}, clear=True), patch.object(Path, 'home', return_value=Path('.')), \
                patch.object(Path, 'read_text', return_value=secret), patch('subprocess.run') as run:
            response=self.client.post('/api/github-deploy',data=body,content_type='application/json',headers={'X-Hub-Signature-256':signature,'X-GitHub-Event':'push'})
            self.assertEqual(response.status_code,200)
            run.assert_called_once()
            import subprocess
            run.side_effect = subprocess.CalledProcessError(1, 'git', stderr='local changes would be overwritten: confidential')
            failure = self.client.post('/api/github-deploy',data=body,content_type='application/json',
                headers={'X-Hub-Signature-256':signature,'X-GitHub-Event':'push'})
            self.assertEqual(failure.status_code, 500)
            self.assertIn('Local edits', failure.text)
            self.assertNotIn('confidential', failure.text)

    def test_secure_cookie_and_no_open_redirect(self):
        self.web.app.config['SESSION_COOKIE_SECURE']=True
        response=self.client.get('/login',base_url='https://localhost')
        cookie=response.headers['Set-Cookie']
        self.assertIn('Secure',cookie)
        self.assertIn('HttpOnly',cookie)
        self.assertIn('SameSite=Lax',cookie)
        response=self.client.post('/login?next=https://example.com',base_url='https://localhost',data={'username':'ziyanang','password':self.password,'_csrf':self.csrf()})
        self.assertEqual(response.location,'/')
