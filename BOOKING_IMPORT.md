# Booking confirmations

This patch is based on the December 22 repository export. Commit the files together, preserving paths. No customer PDFs or database files are included.

## Replace

- core/models.py
- core/views.py
- core/templates/core/order_tracker.html
- portal/urls.py
- requirements.txt
- render.yaml

## Add

- core/booking_import.py
- core/migrations/0035_booking_import.py
- core/templates/core/booking_upload.html
- core/test_booking_import.py
- BOOKING_IMPORT.md (this guide, optional)

## Deploy

The existing database should have the tracker migrations through 0034 applied. Check with `python manage.py showmigrations core` if unsure. The new migration adds the booking history table. Existing orders do not need a backfill.

The included render.yaml removes the command that fakes migration history back to 0006. Repeating that step on a current database can make Django try to recreate existing tables. If the service uses a manually configured Build Command, check that it installs requirements and applies migrations normally. For this repository the updated build command is

```sh
pip install -r requirements.txt && python manage.py migrate --noinput && python manage.py collectstatic --noinput
```

Keep any unrelated custom build steps. Confirm the deploy log shows core.0035_booking_import applied. If migration history is inconsistent, inspect it before deploying. Do not reset or fake existing migrations.

## Use

1. Save outstanding dashboard edits. Drop up to 10 Denkers text PDFs (10 MB combined) into Import bookings above Active Orders, or click to select. Use one file per RPC per upload.
2. The app immediately updates the unique active order in the signed-in company. It uses pickup Date, Departure, Arrival, arrival city and the supported carrier. The reference in the pickup block must agree with the header. Top remarks append to existing notes with the import date in the portal time zone.
3. Read the receipt for each file. Successful uploads open Booking review. Click a booking reference for previous and new values. Review first sorts pending items above the rest. Booking review shows only pending orders.
4. Adjust estimated delivery if necessary, save using the existing dashboard button and then click Mark reviewed. This clears all pending revisions shown for that order. New imports flag it again. The manual checkbox and JSONCargo alert remain independent.

## Limits

- Demo and superuser views cannot import. Live company owners can update only their own orders.
- No original PDFs are stored. Reference, issue date, import time, field changes, duplicate check and review state persist. No JSONCargo requests are made by importing.
- Scanned, password-protected, ambiguous, missing, unrecognized or unsupported data is skipped. The importer targets the supplied layout and carrier dropdown. Check the receipt when the forwarder changes its format.
- Identical parsed revisions and older issue dates are skipped. If two different revisions have the same issue date, the PDF does not identify which came last. Import only the latest. An upload with multiple valid files for one RPC skips that RPC.
- Every accepted revision sets the active order to Booking Confirmed, even if it was already in transit. Equivalent existing spellings are preserved. Estimated delivery, actual delivery and the final destination stay unchanged.
- Carrier shipment number goes to Booking number. MB/L number goes to Bill of lading. HB/L and the forwarder reference are never substituted. Absent numbers leave existing values in place.
- A single distinct container ID updates the shipment. Repeated copies of that ID count once. When multiple IDs are found the other updates proceed, the original container field stays unchanged and the candidates appear under Booking review. Check the correct number before marking reviewed.
