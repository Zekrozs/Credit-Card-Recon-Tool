
# Credit Card Reconciliation Tool

A browser-based tool for comparing credit-card payment data with journal postings and identifying matched and unmatched transactions.

The app uses SheetJS (XLSX) in the browser and the browser File System Access API to read source workbooks and pending-state JSON, append reconciliation results to an Excel workbook, and save changes.

## What the app does

### Loads reconciliation data

- Loads `excel/Journal.xlsx` as the journal/workbook source.
- Loads `excel/Merchant September.xlsx` as the merchant/payment source.
- Reads the first worksheet from each workbook.
- Converts Excel date serial values into readable `YYYY-MM-DD` values.
- Uses a hard-coded reconciliation card scheme of **VISA** for the current session.

### Selects transactions for a reconciliation date

The merchant data is searched for a selected posting date. The app:

- Includes POS transactions for the selected card scheme.
- Includes ECOM CREDIT transactions for the selected card scheme.
- Excludes ECOM debit transactions from the POS recon group.
- Uses journal entries approximately **three days before** the selected date for manual postings.
- Uses journal entries approximately **one day before** the selected date for POS/MICROS postings.
- Ignores manual journal entries whose remarks, card-supplement, or references contain `LINK`.

### Matches payments and postings

For each payment, the app finds an unused journal posting with the same numeric `PRINT_CASHIER_CREDIT` / `Transaction Amount` value.

The result contains three groups:

- **Matching transactions** - payment and journal posting matched by amount.
- **Unmatched payments** - merchant transactions that could not be matched.
- **Unmatched postings** - journal entries that could not be matched.

One journal row cannot be used for more than one payment.

Before matching, the app removes pairing corrections that have equal and opposite `PRINT_CASHIER_CREDIT` values. REFUND postings are not used to break a correction pair.

### Keeps transactions pending between reconciliation days

The app can load pending and deleted transaction information from a JSON file.

Pending unmatched payments and postings are retained and included in the next reconciliation. After each reconciliation, only unmatched transactions remain in the pending state.

Deleted transactions can be archived with:

- A deletion reason
- A deletion date
- A generated deletion ID
- The original transaction data
- The transaction type

The pending store keeps at most 50 entries in each deleted transaction group. It can also restore a deleted payment or posting by deletion ID and records:

- Restoration reason
- Restoration date
- The restored transaction

The `pendingTransactions` deletion/restoration functionality currently exists in the JavaScript classes, but there are no page controls for deleting or restoring individual transactions.

Deleted archive records keep both identifiers: `Deletion_ID` identifies the
archive entry, while `Transaction.Pending_ID` identifies the original pending
transaction. Restoring a deleted entry puts the original `Transaction` object,
with the same `Pending_ID`, back into the active pending array.

### Exports reconciliation results

The app appends one worksheet for each reconciled date to an existing Excel workbook. The worksheet has:

- Matching payment and posting amounts
- Variance between the posting and payment amounts
- Card number and channel details
- Unmatched journal reference, room, posting date, and amount
- Unmatched payment date, card number, authorization code, channel, and amount

Transactions are sorted by amount or date before export.

## Required files

### Excel sources

The journal and merchant workbook paths are currently fixed:

```text
excel/Journal.xlsx
excel/Merchant September.xlsx
```

The expected worksheet is the **first worksheet** in each workbook.

The merchant sheet is expected to contain fields such as:

- `Posting Date DD:MM:YYYY`
- `Transaction Date DD:MM:YYYY`
- `Card Type`
- `Channel`
- `Transaction Type`
- `Transaction Amount`
- `Card Number`
- `Authorization Code`

The journal sheet is expected to contain fields such as:

- `BUSINESS_DATE`
- `TRX_DESC`
- `PRINT_CASHIER_CREDIT`
- `REMARK`
- `CREDIT_CARD_SUPPLEMENT`
- `REFERENCE`
- `ROOM`

### Pending-state JSON

The pending JSON file must contain:

```json
{
  "pendingTransactions": {
    "previousPayments": [
      {
        "Pending_ID": "generated UUID",
        "Transaction Amount": 125
      }
    ],
    "previousPostings": [
      {
        "Pending_ID": "generated UUID",
        "PRINT_CASHIER_CREDIT": 125
      }
    ],
    "restoredTransactions": []
  },
  "deletedTransactions": {
    "payments": [],
    "postings": []
  }
}
```

An existing `restoredTransactions` array is also used if present.

Pending payment and posting rows are assigned a `Pending_ID` (UUID) in active
pending state. Loading an older pending file adds missing IDs automatically;
restored and deleted archive records retain the same ID carried by their
transaction. Unmatched rows export the `Pending_ID` in their corresponding
payment or journal column group.

## Running the app

Serve the project through a local web server. For example:

```bash
python3 -m http.server 8000
```

Open `http://localhost:8000` in a browser that supports the File System Access API, such as current desktop Chrome or Edge.

The app loads SheetJS from a CDN, so an internet connection is required for the library to load.

## Current workflow

1. Start from the web page.
2. Click **Upload Excel WorkBooks** to load the fixed journal and merchant files.
3. Click **upload pending transactions** and select the pending-state JSON file.
4. Click **Upload Output Workbook** and select the existing `.xlsx` workbook for reconciliation results.
5. Click **Reconcile one day**.
6. Select a date in the dialog and click **Confirm and Reconcile**.
7. Review the reconciliation output in the browser console.
8. Click **finish and download** to save the pending-state JSON and append the Excel results.

Before a reconciliation is confirmed, the app creates a timestamped JSON backup of the pending-state data.

## Current limitations

- Workbook paths are fixed and are not yet selected through the **Upload Excel WorkBooks** button.
- The card scheme is fixed to VISA.
- The pending JSON file, source workbooks, and output workbook are all browser-selected resources.
- Only one reconciliation date can be processed through the date dialog at a time.
- Deletion and restoration logic exists in the code but is not exposed in the page UI.
- The app is designed for browser APIs that are not supported by every browser.
