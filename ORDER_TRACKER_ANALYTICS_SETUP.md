# Order Tracker Analytics

## Deploy

Upload the changed/new files listed below to the same paths in GitHub. Deploy the
application normally. Apply the new database migration before serving the new code:

```bash
python manage.py migrate
```

The new migration is `core.0034_tracker_analytics`. It adds a nullable confirmed
delivery date and an independent port ETA observation table, then attempts to
recover usable, timestamped forecasts from existing retained tracking updates.
It does not change existing requested dates, estimates, statuses, or archive
flags. Back up the production database before deployment. Do not replace the
production database with the SQLite file from the source archive.

## Use

Open **Order Tracker → Analytics**. The reporting period defaults to **Trailing
quarter** (the most recent 90 calendar days, including today). The **All time**
selector applies to all three sections. Archived orders remain included.

### Shipment performance

- **Containers delivered:** all-time counts the orders currently marked Delivered,
  including those without a confirmed actual date. Trailing quarter counts only
  delivered orders with an actual delivery date within the period.
- **On-time delivery:** actual delivery date on or before the order's exact
  requested date, divided by delivered orders having both dates. ASAP, text
  windows and missing dates are excluded.
- **Average delay:** mean actual-minus-requested days among late deliveries only.
- **Monthly volume:** count of confirmed delivery dates by calendar month;
  partial months only include dates within the selected period.

No ocean transit time is used, so a longer shipping route does not automatically
penalize a shipment or carrier.

### Carrier performance leaderboard

Ranks carriers by on-time delivery rate, using the same eligible deliveries as
the dashboard and reporting sample size, on-time and late counts, and average late
delay. Missing carriers are omitted. The configured shipping-line dropdown takes
priority; common legacy carrier aliases are normalized. Ties use the exact
on-time ratio and then sample size. The leaderboard measures end-to-end customer
delivery outcomes, not delays attributable exclusively to the shipping line.

### ETA volatility by discharge port

Existing successful JSONCargo syncs preserve a separate observation whenever a
forecast can be confidently associated with a reported ocean discharge port.
Inland ETAs, unknown/ambiguous port/date pairs, failed checks, and mismatched
container lookups are excluded. Common port aliases are normalized; the table
is not limited to a fixed set of named ports. Identical repeated checks on the
same day do not create extra records; real same-day revisions are retained.

The table shows observed shipments, comparable shipments, mean cumulative
absolute ETA movement (days), mean revisions, mean net slippage, the percentage
with an ETA revision, and the percentage whose net slippage exceeds seven days.
Comparisons are within the same order, physical container reference and reported
discharge port. A single observation is not assumed to be stable. For a quarter,
the most recent earlier observation is used as the opening baseline when
available. Port observations are independent of the existing pending update
approval and clear functions. No extra carrier/API calls are required.

### Confirmed delivery dates and historical coverage

When selecting **Mark delivered**, confirm the actual date (the date prompt
defaults to today, but may be corrected or left blank when unknown). You can
enter or correct the date in the full order editor for current or archived
delivered orders. Reopening an order clears its actual delivery date. If actual
dates for older delivered orders were never recorded, historical on-time and
monthly-volume statistics cannot be reconstructed until the dates are entered.
The migration deliberately does not substitute an estimated date, updated time,
or archived time for an actual date.

Only retained usable timestamped JSONCargo updates can be recovered when deploying
the migration; previously overwritten or cleared forecasts are unrecoverable.
Port volatility becomes more comprehensive over time as regular syncs run.

### Account isolation

All regular company accounts see only their own company data. Superuser analytics
follows the existing cross-company tracker behavior. LemonadeStandEx sees
read-only aggregate mirrored Retriever data (not other companies), without
customer names, order details, or arbitrary legacy carrier free text. Temporary
demo edits do not change the historical analytics. Demo analytics does not consume
any tracks or mutate production order records.

## File list for GitHub

New:
- `core/migrations/0034_tracker_analytics.py`
- `core/services/tracker_analytics.py`
- `core/tracker_analytics_views.py`
- `core/templates/core/order_tracker_analytics.html`
- `core/test_tracker_analytics.py`
- `ORDER_TRACKER_ANALYTICS_SETUP.md`

Changed:
- `core/models.py`
- `core/admin.py`
- `core/forms.py`
- `core/views.py`
- `core/demo_tracker_middleware.py`
- `core/services/jsoncargo_order_tracker.py`
- `core/templates/core/order_tracker.html`
- `core/templates/core/order_container_edit.html`
- `core/templates/core/order_tracker_archived.html`
- `core/templates/core/order_tracker_demo.html`
- `portal/urls.py`

## Verification

Django system checks and the 10 dedicated analytics tests passed. The tested
scenarios include period boundaries, archive inclusion, exact requested dates,
carrier ranking, demo/tenant isolation, date corrections and reopen behavior,
forecast extraction, migration backfill, and retention through update clearing.
The 16 accompanying order-content, archive, status-filter and recap-location tests
also passed. Tests used a temporary SQLite database with equivalent Django
schema operations substituted for two unrelated older Postgres-only migrations
(in test settings only); the production migrations were not changed. The actual
production PostgreSQL deployment was not exercised.

The original and updated project both have the same three existing demo-suite
failures relating to bulk-sync arguments, a mismatched test URL name, and the
demo recap content expectation. The original project also has two unrelated
model-versus-migration discrepancies (`OrderContainerTrackingUpdate.kind` and
`ProjectPlanEntry.id`); these were intentionally not changed in this release.
