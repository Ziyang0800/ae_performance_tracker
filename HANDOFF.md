# AE Performance Tracker

## Current state
- Branch main. Use git log -1 and the latest signed GitHub delivery to check current versions. Signed delivery succeeded for a3f0cd7. The b7db7df webhook returned 500, then a manual fast-forward and reload succeeded. The subsequent diagnostics release 3a931bd deployed automatically with a signed HTTP 200 response. Check the latest delivery and remote HEAD separately.
- Monthly publishing and owner-only slide exports shipped in b0b17eb. The signed deployment handler is in 9bbc658.
- Eleven focused checks passed with 56 unchanged KPI and incentive comparisons. Browser checks covered pause and resume. Use isolated databases for tests.
- Historical publishing starts January 2024, excludes the current month and uses silent viewer grants. Review missing or flagged months in Data Health. Check live progress in Dashboard → Export → Historical Publishing. A03, A04, A05 and incentive approval history remain deferred.

## Archive progress
- Production on 30 December 2026 had 35 completed months since January 2024. The November 2026 original moved with identical ID, checksum, permissions and URL. All 12 ready files uploaded once, without notification requests. All 12 grants remain unconfirmed. A silent retry for November 2024 returned a Google account requirement. Stop retries until the recipient has a Google-associated address or another route is approved. Use Verify access or Retry silently, never republish to fix sharing.
- Ten months through October 2024 had no reports. Twelve months are held for review. Use Historical publishing for current status and obtain explicit authorization before changing recipients or sending invitations.

## Map
- app.py hosts Flask routes. access_control.py handles roles and sessions. report_cache.py manages reporting revisions.
- pptx_generator.py and monthly_layout.py generate slides. slide_publish.py stores recipients and Drive publication state in instance/slide-publish.db outside the KPI database.
- templates/dashboard.html and static/publication.js provide publishing controls. publication_archive.py and static/archive.js process a single month per request and skip all existing department versions.
- See docs/BUSINESS_RULES.md for approved reporting behavior and docs/DEPLOYMENT.md for deployment checks.
