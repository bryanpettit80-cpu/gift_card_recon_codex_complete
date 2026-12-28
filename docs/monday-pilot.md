# Monday Gift Card pilot

Windows Task Scheduler starts the weekly pilot at noon Eastern under the operator's signed-in account. A held run has up to three hourly retries that Monday. The pilot sends one digest to the operator's configured AOL inbox when both stores are ready or at the final attempt. It uses the existing AOL-to-Gmail installation and reporting runtime. The ordinary weekly and monthly launchers are available independently.

The pilot downloads only the Darden Activity reports for the expected Monday–Sunday period and configured store numbers. It uses each workbook's store and dates, validates daily MICROS coverage, and archives completed reports through the normal reconciliation service. Activity files are staged privately under `%LOCALAPPDATA%\GiftCardRecon\pilot`. Verified original attachments are saved before an unread message is marked read. The bridge verifies the same message in AOL and Gmail. Duplicate sources are compared by business content. Conflicting inputs, missing coverage, and unapproved corrections remain held.

For an operator-confirmed one-time closure, the week's local `confirmed-closures.json` records its ISO `week_end` and a `closures` list. Each entry names its `store`, ISO `business_date`, and `confirmed_by` source. The exception applies only to that store and date, and it requires zero Darden activity and MICROS tender movement in the available evidence.

The digest attaches the published Excel workbooks. The pilot verifies each attachment against its archived publication and sends the workbooks only to the configured AOL inbox. Variance summaries are separate PDF attachments with a JSON sidecar saved locally. The routine searches exact-date gift-card tender evidence after finding a variance. It shows daily and weekly differences, and it distinguishes reference-linked checks from unresolved candidates. The dossier is for the owner's review and forwarding to Darden. It excludes full card numbers and unrelated receipt lines. The reconciliation's existing explanation and correction controls apply.

The standard `DLYSYSTT.TXT` and `TENDER_DETAIL.TXT` exports do not carry journal check numbers. When reference-level MICROS Closed Check or Journal data is available, place its normalized CSV at `pilot\weeks\YYYY-MM-DD\closed-checks\<store>.csv`, using the reporting Sunday in the folder name. Required columns are `store`, `business_date` in ISO format, `check_number`, `tender`, and `amount`. Optional columns include `time_et`, `activity_transaction_no`, `authorization_code`, and `card_last4`. Exact amount alone is recorded as a candidate. Until a recurring check-level source is available, the PDF identifies the dates and amounts to request from MICROS. Keep the journal CSV on the operator workstation.

## Verify before registering

From the release's `_program` directory, substitute the operator's local paths and a completed reporting Sunday.

```powershell
.\run_monday_pilot.ps1 -OperationsRoot $OperationsRoot -DropboxRoot $DropboxRoot `
    -StateRoot $StateRoot -WeekEnding $WeekEnding -VerifyDelivery
```

The dry run reads Gmail and MICROS, verifies the AOL delivery destination, and saves `weeks\<Sunday>\dry-run.json`. It leaves source messages unread, uses temporary copies to validate inputs and render evidence, and leaves operational reports and archives untouched. A dry run with a missing required date is held. Use a verified completed week to check that the inputs and the delivery account work.

```powershell
.\register_monday_pilot.ps1 -OperationsRoot $OperationsRoot -DropboxRoot $DropboxRoot `
    -StateRoot $StateRoot -DryRunReceipt $DryRunReceipt -EnableDelivery
```

The registrar requires a verified dry-run receipt for both stores and the same paths. It verifies the next noon trigger after registering. The workstation and the operator session must be available during the start window. Inspect `weeks\<Sunday>\last-run.json` for store, evidence, and delivery outcomes. The last scheduled console output is in `last-scheduled-console.log` under the same state root. A delivery that lost its Gmail response is reconciled against Sent before the pilot considers its receipt complete. The prepared digest remains on hold if it cannot be confirmed.
