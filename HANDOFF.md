# AE Performance Tracker

## Current state
- Branch main. Use git log -1 and the latest signed GitHub delivery to check current versions. Last manually pulled server revision was 9bbc658. Check for a successful delivery before assuming later code is live.
- Monthly publishing and owner-only slide exports shipped in b0b17eb. The signed deployment handler is in 9bbc658.
- The last focused run passed nine tests and the 56 cached KPI and incentive comparisons. Use isolated databases for tests.
- Next work is the historical archive release and production checks. A03, A04, A05 and incentive approval history remain deferred.

## Map
- app.py hosts Flask routes. access_control.py handles roles and sessions. report_cache.py manages reporting revisions.
- pptx_generator.py and monthly_layout.py generate slides. slide_publish.py stores recipients and Drive publication state in instance/slide-publish.db outside the KPI database.
- templates/dashboard.html and static/publication.js provide publishing controls.
- See docs/BUSINESS_RULES.md for approved reporting behavior and docs/DEPLOYMENT.md for deployment checks.
