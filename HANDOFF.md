# AE Performance Tracker

## Current state
- Branch main. Use git log -1 and the latest signed GitHub delivery to check current versions. Signed automatic deployment verified with HTTP 200 for a3f0cd7. Confirm the latest SHA before assuming later code is live.
- Monthly publishing and owner-only slide exports shipped in b0b17eb. The signed deployment handler is in 9bbc658.
- Eleven focused checks passed with 56 unchanged KPI and incentive comparisons. Browser checks covered pause and resume. Use isolated databases for tests.
- Historical publishing starts January 2024, excludes the current month and uses silent viewer grants. Review missing or flagged months in Data Health. Check live progress in Dashboard → Export → Historical Publishing. A03, A04, A05 and incentive approval history remain deferred.

## Map
- app.py hosts Flask routes. access_control.py handles roles and sessions. report_cache.py manages reporting revisions.
- pptx_generator.py and monthly_layout.py generate slides. slide_publish.py stores recipients and Drive publication state in instance/slide-publish.db outside the KPI database.
- templates/dashboard.html and static/publication.js provide publishing controls. publication_archive.py and static/archive.js process a single month per request and skip all existing department versions.
- See docs/BUSINESS_RULES.md for approved reporting behavior and docs/DEPLOYMENT.md for deployment checks.
