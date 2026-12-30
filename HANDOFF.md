# AE Performance Tracker

## Current state
- Main deploys via signed webhook. Check git log -1, remote main, latest signed delivery and the authenticated site. See docs/DEPLOYMENT.md.
- Analytics shows Keysight fiscal spans (Nov-Jan, Feb-Apr, May-Jul, Aug-Oct). FY ends in October. Quarterly slides share the monthly charcoal palette.
- Owner quarterly publishing in Analytics uses Quarterly Reports / FY2027 / Q1 under the same restricted Drive root. History is separate from monthly publishing. Five focused checks passed with mocked Drive, including duplicate suppression and role checks.
- Previous reporting checks passed, 56 KPI and incentive comparisons unchanged. Quarterly exports now use a no-fill cover textbox, omit the segment coverage slide and show the TAT note only when explanations follow. Q4 FY26 sample rendered 16 slides, 18 tables and 12 series unchanged. Leave previously published decks intact. Use isolated databases for tests.
- A03, A04, A05 and incentive approval history remain deferred.

## Archive progress
- FY25-26 quarterly V1 previews acknowledge the 6543cbf layout change once when the reconstructed previous layout matches the publication key. The separate quarter_layout_6543cbf mapping preserves the original source records. Keep later warnings and never republish to clear a badge.
- Analytics > Export > Historical Quarterly Publishing covers Q1 FY25 through Q4 FY26 only. Revision 6258a61 deployed after manual pull and signed redelivery (HTTP 200). All eight V1 reports published silently, distinct links and manual labels verified. Each had one successful viewer grant and two failures requiring manual handling. Do not repeat the batch. Silent viewer requests preserve failures in event history. Manual verification does not confirm actual Drive access. Normal publishing remains separate.
- Dashboard > Export > Historical publishing starts November 2024 through the previous month. Review flagged months in Data Health. Never replace past versions.
- All 25 months through November 2026 were published. The 24 historical uploads through October 2026 have a one-time owner acknowledgement in slide_publish.py. Verified manually means the owner handles permissions outside the app. It does not establish actual Drive access. Preserve event history and do not retry or notify without approval. Future sharing checks remain live.

## Map
- app.py hosts Flask routes. access_control.py handles roles and sessions. report_cache.py manages reporting revisions.
- pptx_generator.py and monthly_layout.py generate slides. slide_publish.py stores recipients and Drive publication state in instance/slide-publish.db outside the KPI database.
- templates/dashboard.html and static/publication.js provide publishing controls. publication_archive.py and static/archive.js process a single month per request and skip all existing department versions.
- See docs/BUSINESS_RULES.md for approved reporting behavior and docs/DEPLOYMENT.md for deployment checks.
