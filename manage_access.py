"""Run on the application server to initialise or recover the login accounts."""
import argparse
from contextlib import closing
from pathlib import Path
import sqlite3
import os

from access_control import audit, digest, ensure_accounts, init_access, issue_reset, reset_url


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--db', default=str(Path(__file__).with_name('performance_tracker.db')))
    parser.add_argument('--base-url', default=os.environ.get('AUTH_PUBLIC_ORIGIN','https://nkw.pythonanywhere.com'))
    sub = parser.add_subparsers(dest='command', required=True)
    setup = sub.add_parser('init', help='Create the pending accounts and an Owner setup link')
    setup.add_argument('--owner', default='ziyanang')
    setup.add_argument('--manager', default='markmich')
    recovery = sub.add_parser('recover', help='Revoke sessions and issue a 30-minute recovery link')
    recovery.add_argument('username')
    sub.add_parser('status', help='List account readiness without passwords or hashes')
    args = parser.parse_args()
    if not Path(args.db).is_file():
        parser.error('Database not found. Choose the existing application database.')
    try:
        reset_url(args.base_url, 'validate-origin')
        with closing(sqlite3.connect(args.db)) as conn:
            conn.row_factory = sqlite3.Row
            init_access(conn)
            if args.command == 'init':
                ensure_accounts(conn, args.owner, args.manager)
                owner = conn.execute("SELECT id FROM access_users WHERE role='owner'").fetchone()
                with conn:
                    token = issue_reset(conn, owner[0], 'setup')
                print(f'Owner: {args.owner}; Managers: {args.manager}, nadia')
                print('Owner setup link (single use, valid for 24 hours):')
                print(reset_url(args.base_url, token))
                print('After signing in, use Users & access to generate each Manager setup link.')
            elif args.command == 'recover':
                user = conn.execute('SELECT id,enabled FROM access_users WHERE username=? COLLATE NOCASE',(args.username,)).fetchone()
                if not user:
                    parser.error('Account not found. Run status to check the usernames.')
                if not user['enabled']:
                    parser.error('Account disabled. Reactivate the Manager in Users & access before recovery.')
                with conn:
                    conn.execute('DELETE FROM access_sessions WHERE user_id=?',(user[0],))
                    conn.execute('DELETE FROM access_attempts WHERE account_key=?', (digest(args.username.casefold()),))
                    token = issue_reset(conn,user[0],'reset')
                    audit(conn,user[0],'console_recovery')
                print('Recovery link (single use, valid for 30 minutes):')
                print(reset_url(args.base_url, token))
            else:
                for row in conn.execute('SELECT username,role,enabled,password_hash IS NOT NULL FROM access_users ORDER BY role DESC'):
                    print(f'{row[0]}: {row[1]}, {"enabled" if row[2] else "disabled"}, {"password set" if row[3] else "setup pending"}')
    except (ValueError,sqlite3.Error) as exc:
        parser.error(str(exc))


if __name__ == '__main__':
    main()
