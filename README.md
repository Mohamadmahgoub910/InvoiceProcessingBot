# InvoiceProcessingBot

A UiPath automation that processes a batch of supplier invoices, applies three validation rules to each one, and writes an auditable result for every invoice.

## What it does

For each invoice row it checks:

1. **Approved supplier** - the supplier must be in the approved list (`Demo Office Supply`, `Demo Packaging`).
2. **Invoice number present** - `InvoiceNumber` must not be empty.
3. **Amount within limit** - `Amount` must be less than or equal to 5,000.

If all three pass the invoice is marked **Approved**. If any rule fails it is marked **Review**, and the exact failing rule is recorded in a `Reason` column so a human can act on it without re-checking the data.

## Input

Excel workbook with a sheet named `Invoices`:

| Supplier | InvoiceNumber | InvoiceDate | Amount |
|---|---|---|---|

## Output

A `Results` sheet written back into the same workbook:

| Supplier | InvoiceNumber | InvoiceDate | Amount | Status | Reason |
|---|---|---|---|---|---|

Sample run: 5 invoices processed, 2 Approved, 3 sent to Review.

## How to run

1. Open the project in UiPath Studio.
2. Set the workbook path when prompted (it is an input argument, not hardcoded).
3. Run `Main.xaml`.

## Built with

- UiPath Studio, Windows / VB.NET
- `UiPath.Excel.Activities` (Excel Process Scope, Use Excel File, For Each Excel Row)
- Logging of processed / approved / review counts at the end of the run
