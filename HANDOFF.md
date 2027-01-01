# AE Performance Tracker

## Current state
- Main deploys via signed webhook. Check git log -1, remote main, latest signed delivery and the authenticated site. See docs/DEPLOYMENT.md.
- Keysight FY runs November through October. Analytics and Excel show N/A for unavailable TAT and comparisons. Dashboard TAT uses assessed AEs. Station history uses each month's target. Incentive FY and compare views sum existing monthly awards.
- Historical imports and scoped closing build on desktop release 0095e31. Isolated suite passed 223 tests, followed by seven focused checks including pre-join filtering and audit rollback. Synthetic desktop preview verified. KPI parity against 0095e31 matched across 57 comparisons. Include root PNGs and the app.py fiscal baseline in isolated tests. Mobile optimization remains excluded.
- Management and Data Health apply the selected month across all stations. Analytics links back to the selected month if in range, otherwise the latest available month in that fiscal selection. History blocks export while a profile or date change is pending.
- Dashboard row filters affect the screen. Exports use the month and station. The Owner workflow links to review and publication steps without marking visits complete. Allow panel=daily and modal transitions to finish before testing Edit cells. Keep downloads outside the navigation loader.
- Owner import review selects whole months across uploaded sources. Silent past-month updates write compressed JSON lines under instance/import-backups and record the filename in Activity. Keep backups private and outside Git. Only complete standard imports allow global mutes and model choices. See docs/BUSINESS_RULES.md.
- Preserve existing month_closing records. Earlier 64-character digests are verified before upgrading. Silent updates refresh matching closures in the same transaction. Keep reporting_views free of implicit commits.
- Owner Publication centre (/publications) links to monthly and quarterly previews, sharing, recipients and archives. Select missing only checks recipients. Sharing uses the checked list. Published reports (/reports/published) stays read-only for both roles. Managers open existing Drive links only, including hours. Keep recipient history, slide generation, publishing and archives Owner-only. Preserve report keys, optional content digests, earlier files and acknowledgements. Never send live invitations in tests.
- Quarterly slides keep the charcoal styling, no-fill cover and TAT note. A03, A04, A05 from the original backlog and incentive approval history remain deferred.

- Light/Dark is a per-account browser preference, with a separate login page setting. Use static/workspace.css for shared report UI. Dashboard readiness details are Owner-only. Model notices use model_review_scope without changing KPI input frames.
- History uses span=3/6/12/fy/prev/custom/all, anchored to the selected reporting month. Compare only the immediately preceding non-overlapping range using the same engine. Suppress comparisons for missing source months. History downloads filter original unit rows by month.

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
