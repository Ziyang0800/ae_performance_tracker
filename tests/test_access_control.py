import hashlib
import hmac
import io
import json
import re
import sqlite3
import time
import unittest
from unittest.mock import patch
from contextlib import redirect_stdout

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
        self.assertEqual(self.client.post('/access',data={'action':'reset','password':self.password,'_csrf':self.csrf()}).status_code,403)
        self.client.post('/logout',data={'_csrf':self.csrf()})
        self.login('ziyanang')
        self.assertEqual(self.client.post('/access',data={'action':'reset','password':self.password}).status_code,400)
        response=self.client.post('/access',data={'action':'reset','password':'wrong','_csrf':self.csrf()})
        self.assertNotIn('id="resetLink"',response.get_data(as_text=True))
        response=self.client.post('/access',data={'action':'reset','password':self.password,'_csrf':self.csrf()})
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
        self.assertEqual(other.post('/access',data={'action':'disable','password':self.password,'_csrf':self.csrf(other)}).status_code,200)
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

    def test_secure_cookie_and_no_open_redirect(self):
        self.web.app.config['SESSION_COOKIE_SECURE']=True
        response=self.client.get('/login',base_url='https://localhost')
        cookie=response.headers['Set-Cookie']
        self.assertIn('Secure',cookie)
        self.assertIn('HttpOnly',cookie)
        self.assertIn('SameSite=Lax',cookie)
        response=self.client.post('/login?next=https://example.com',base_url='https://localhost',data={'username':'ziyanang','password':self.password,'_csrf':self.csrf()})
        self.assertEqual(response.location,'/')
