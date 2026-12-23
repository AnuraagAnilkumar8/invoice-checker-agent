# Invoice Checker Agent

Reads every PDF invoice in `sample_invoices/`, checks the numbers, and writes an
Excel report showing which invoices are OK and what is wrong with the rest.

## Results

Real run with `gemini-3.5-flash-lite` on 23 December 2026, using the 20 sample invoices:

| Measure | Result |
|---|---|
| Planted mistakes caught | 5 of 5 |
| Other invoices marked OK | 14 of 15 |
| Total time | 113.2 seconds |

The one extra flag is `invoice_14.pdf`. It is dated 28 December 2026, so it really was
in the future on the day of the run. The answer key does not list it.

The samples are fictional, clean and share one layout, so this does not show how
accurate the tool would be on real invoices.

To compare your own run with the answer key:

```powershell
python check_results.py
```

## How to run it (Windows, PowerShell)

1. Install the packages (Python 3.10 or newer):

   ```powershell
   python -m pip install -r requirements.txt
   ```

2. Set your Gemini API key, which you can get from [Google AI Studio](https://aistudio.google.com/):

   ```powershell
   $env:GEMINI_API_KEY = "your-key-here"
   ```

   This lasts until you close the window. The script reads the key only from this
   environment variable. It does not load `.env` files.

3. Run it:

   ```powershell
   python invoice_checker.py
   ```

Close `results.xlsx` in Excel before running again, or Windows will block the save.

The default model is `gemini-3.5-flash-lite`. To use another one, set
`$env:GEMINI_MODEL`.

## How it works

1. **Extract:** `pdfplumber` pulls the text out of each PDF.
2. **Read:** Gemini turns the text into JSON: vendor, GSTIN, invoice number, date,
   line items, subtotal, GST and total. If the JSON is invalid, the script asks
   once more, then marks the invoice as `could not read`.
3. **Check:** plain Python does all the checking. The AI is told to copy values as
   printed and never decides whether an invoice is correct.
4. **Report:** the results go into `results.xlsx`, and the run time is printed.

## What is checked

| Check | Rule |
|---|---|
| Line items | Amounts add up to the subtotal |
| GST | 18% of the subtotal |
| Total | Subtotal + GST |
| Invoice number | Present, and not already used by an earlier file |
| GSTIN | Present and in the 15-character format |
| Date | Present, and not later than today |

Amounts may differ by 0.01 to allow for rounding.

## The report

- **Invoices** sheet: one row per invoice. `Status` is `OK` or lists every problem.
- **Summary** sheet: how many invoices had problems, and totals by vendor. The
  totals add up what is printed on all invoices, including those with problems.

## Good to know

- For duplicates, the first file (by file name) is accepted and later ones are flagged.
- "Not in the future" depends on the day you run it, so results can change over time.
- The GSTIN check covers the format only. It does not verify the check digit or
  whether the number is registered.
- Scanned PDFs contain no text, so they are marked `could not read`.
- If Gemini rejects the key or the quota runs out, the script stops with an error
  and writes no report.
- The invoice text is sent to Google's Gemini API. Check that this is acceptable
  before using real invoices.
- `answer_key.csv` lists the problems planted in the samples. Only
  `check_results.py` uses it.
