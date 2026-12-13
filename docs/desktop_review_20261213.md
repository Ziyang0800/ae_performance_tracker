# Desktop website review — 13 December 2026

Reviewed Dashboard, History, Analytics, Team (including Timeline and Display),
Import, login, and Users & access. Layout and interaction checks used synthetic
test data at 1366 × 768 and 1440 × 1000. This is a proposal for the next iteration;
the recommendations below have not changed KPI calculations or source data.

Implemented in this update: grouped dropdown navigation, direct links to Team
tabs, synchronised breadcrumbs and selected sections, account-menu expiry and
sign-out, and optional 30-day Remember me. Standard sign-in remains 24 hours.

| Priority | Area | Observation | Proposed improvement |
| --- | --- | --- | --- |
| High | Analytics and History | Empty categories can look like perfect compliance, and the appraisal text can describe a category with no qualifying work as a coaching concern. | Show an explicit “No assessed data” state and qualifying-unit count beside the existing result. Review whether narrative insights have enough supporting observations before displaying them. Agree any calculation changes separately. |
| High | Report context | Dashboard uses reporting month, Analytics has a fiscal-period selector and a separate chart window, while History has career and year views. | Use one consistent filter-bar design with clearly labelled scope, selected dates, and a visible reset. Carry applicable context when following report links; keep fiscal and chart windows visibly distinct. |
| High | Dashboard | The overview and large editable daily ledger compete for attention. Cell editing relies on double-click discovery. | Keep the overview and exceptions first. Give the daily ledger its own collapsible section, a clear Edit action, and visible save/error feedback. Preserve the current data and calculations. |
| Medium | Team and History | Roster uses “Departed”, while History still says “Show Resigned”. Lifecycle and monthly station assignments use different effective-date rules. | Standardise employment terminology. Keep effective-date explanations directly beside each action and show the resulting employment period or reporting month in its preview. |
| Medium | Import | The four-step review flow is useful, but the initial page is tall and the source-file boxes dominate the laptop viewport. | Use more compact file cards. During review, place periods, replacement counts, unmatched people and unmapped models in one summary with direct links to resolve each issue. Propose an import log with source filename, operator and timestamp separately. |
| Medium | Charts and tables | Some comparison text and labels are small, numeric alignment varies, and export naming differs between pages. | Standardise numeric alignment, chart-label sizing, legends and export wording. Group export formats in one menu where a page has several actions. Keep sticky headers and the identifying staff/station columns visible in long tables. |
| Medium | Account controls | Recovery and manager-session revocation exist, but an Owner cannot see a device/session list. | Add a simple active-session list with sign-in time, expiry, and individual revocation; provide an Owner self-service password change that asks for the current password. This needs a separate implementation review. |

Recommended next work: data-availability labels and report-scope consistency,
followed by dashboard/ledger hierarchy. Avoid floating action bars or deeper menu
levels; the revised header already makes the principal destinations accessible.
