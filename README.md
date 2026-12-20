# stmtcat

Merge bank and credit-card CSV/OFX/QFX exports into one cleaned, categorized table with monthly summaries. It runs offline in a single Python file.

## The problem

Every bank exports a different file. The usual complaints:

- One bank uses `Amount`, another uses `Debit` and `Credit`, and a third uses semicolons and puts two lines of junk above the header.
- Credit-card exports show charges as positive numbers and bank exports show them as negative, so the totals don't add up.
- Merchant names look like `SQ *BLUE BOTTLE COFFEE #1234 SAN FRANCISCO CA`.
- Overlapping statement downloads double-count transactions.
- Budgeting apps want bank credentials or a subscription.
- Pasting everything into a spreadsheet by hand every month.

stmtcat reads only the files you give it. It needs no credentials. It uses the network only if you pass `--fx-fetch`.

## Quick start

Needs Python 3.9+. There is nothing to install, because it is one file that uses only the standard library.

```
python stmtcat.py statements/ --out-dir out
```

`INPUT` can be files or directories. Directories are scanned non-recursively for `.csv`, `.ofx`, `.qfx` and `.pdf`. PDFs are skipped (see Limits).

Outputs in `--out-dir`:

- `transactions.csv`
- `monthly_summary.csv`
- `monthly_pivot.csv`
- `run_report.json`
- `statement_summary.xlsx`, only with `--formats csv,xlsx`

## Example

This is a test file, `bank_a.csv`, which the test generator writes. It is synthetic data. Excerpt:

```
Date,Description,Amount
2026-03-01,ACME CORP PAYROLL,2500.00
2026-03-02,SQ *BLUE BOTTLE COFFEE #1234 SAN FRANCISCO CA,-4.50
2026-03-03,POS DEBIT 04/12 AMZN MKTP US*2K4 WA,-23.99
2026-03-04,CITY ELECTRIC UTILITY BILL,-85.20
```

```
python stmtcat.py bank_a.csv --out-dir out
```

The matching rows of `out/transactions.csv` (header: `date,merchant,description_raw,amount,currency,original_amount,original_currency,fx_rate,fx_rate_date,fx_status,account,category,source_file`):

```
2026-03-01,Acme Corp Payroll,ACME CORP PAYROLL,2500.00,USD,,,,,,bank_a,Income,bank_a.csv
2026-03-02,Blue Bottle Coffee,SQ *BLUE BOTTLE COFFEE #1234 SAN FRANCISCO CA,-4.50,USD,,,,,,bank_a,Restaurants,bank_a.csv
2026-03-03,Amazon,POS DEBIT 04/12 AMZN MKTP US*2K4 WA,-23.99,USD,,,,,,bank_a,Uncategorized,bank_a.csv
2026-03-04,City Electric Utility Bill,CITY ELECTRIC UTILITY BILL,-85.20,USD,,,,,,bank_a,Utilities,bank_a.csv
```

The full test file has 13 valid rows and one row with an unparseable date. That row is dropped and counted in `bad_rows`. For the full file, stdout ends with:

```
13 transactions, 0 duplicates removed, 4 uncategorized -> out/
```

FX example, from the tests. A EUR -100.00 row dated 2026-03-06 is converted with `rates.csv`:

```
date,currency,rate
2026-03-02,EUR,1.10
2026-03-06,EUR,1.20
```

```
python stmtcat.py eur_card.csv --out-dir out --fx-rates rates.csv --fx-lock fx_lock.csv
```

The row gets `amount` -120.00, `fx_rate` 1.20, `original_amount` -100.00 and `original_currency` EUR. A EUR row dated Sunday 2026-03-08 falls back to the 2026-03-06 rate, and `fx_rate_date` shows 2026-03-06. `fx_lock.csv` then holds:

```
date,currency,base,rate,source
2026-03-02,EUR,USD,1.10,rates-file
2026-03-06,EUR,USD,1.20,rates-file
```

## Command line

```
python stmtcat.py INPUT [INPUT ...] --out-dir DIR
  [--rules rules.json] [--profiles profiles.json]
  [--base-currency USD] [--fx-rates rates.csv] [--fx-lock fx_lock.csv] [--fx-fetch]
  [--formats csv,xlsx] [--date-order auto|mdy|dmy]
```

Defaults: `--formats csv`, `--base-currency USD`, `--date-order auto`.

### Exit codes

| Code | Meaning |
|---|---|
| 0 | All inputs processed and no missing FX rates |
| 3 | Finished, but a file was skipped or an FX rate was missing |
| 2 | Usage or config error (bad rules, profiles or flags, or no inputs found). No outputs are written. |

## Conventions

- Negative amount means money out. Positive means money in (income, refunds).
- Dates are written as `YYYY-MM-DD`. Amounts have 2 decimals and no thousands separators. Amounts use `Decimal`, never float.
- Rows are sorted by date, then account, then raw description. Two runs on the same input give byte-identical files (UTF-8, LF).
- Any text cell starting with `=`, `+`, `-`, `@`, tab or CR gets a leading `'` in CSV and XLSX. This covers merchant, description_raw, account and category. Numeric columns are not changed.

### CSV detection

- Header synonyms are case-insensitive.
  - Date: Date, Transaction Date, Posting Date, Posted Date, Post Date.
  - Description: Description, Details, Memo, Payee, Name.
  - Amount: Amount.
  - Split columns: Debit/Withdrawal and Credit/Deposit.
  - Currency: Currency.
- The header row is the first row with both a date column and a description column. Preamble lines and a UTF-8 BOM are tolerated.
- Comma, semicolon and tab delimiters are sniffed.
- Amounts accepted: `1,234.56`, `(12.30)`, `-12.30`, `$12.30`, `12.30-`.
- Rows with an unparseable date or amount are dropped and counted in `bad_rows`.

### Dates

- Accepted forms: ISO, `MM/DD/YYYY`, `DD/MM/YYYY`, `DD.MM.YYYY`, compact `YYYYMMDD`, and OFX timestamps.
- With `auto`, a file is read as day-first if any value has a first field above 12, and month-first otherwise.
- Precedence: profile `date_order`, then `--date-order`, then auto.

### OFX and QFX

- Both OFX 1.x (SGML, unclosed tags) and OFX 2.x (XML) are read.
- The description is NAME plus MEMO when MEMO differs from NAME.
- The account is the bank organization name or bank ID, followed by the last 4 digits of the account number.
- The currency comes from CURDEF.

## Configuration

### profiles.json

It maps filename glob patterns to overrides. The first matching pattern is used.

```json
{
  "card_b*": {"account": "Visa 4242", "sign": "invert"},
  "bank_c*": {"date_order": "dmy", "currency": "USD",
              "columns": {"date": "Booked", "description": "Text", "amount": "Sum"}}
}
```

Keys: `account`, `sign` (`normal` or `invert`), `date_order` (`mdy`, `dmy`, `ymd`), `currency`, and `columns` (`date`, `description`, `amount`, `debit`, `credit`). An unknown key exits with code 2. Use `sign: invert` for card exports where charges are positive.

Without a profile, a CSV's account name is the filename stem.

### rules.json

An ordered list. The first matching user rule wins. After that come the built-in defaults (Transfers, Income, Fees, Subscriptions, Utilities, Groceries, Restaurants, Transport). Anything else is `Uncategorized`.

```json
[
  {"match": "blue bottle", "category": "Coffee"},
  {"match": "^amazon", "regex": true, "category": "Online Shopping"},
  {"match": "payment", "account": "Visa*", "category": "Card Payments"},
  {"match": "market", "min_amount": 50, "category": "Big Shop"}
]
```

- `match` and `category` are required.
- `field` is `merchant` (default) or `description`.
- `regex` defaults to false, which means a case-insensitive substring match.
- `account` is an optional glob.
- `min_amount` and `max_amount` apply to the absolute value.
- A bad rules file exits with code 2 and names the rule by 0-based index (`rule index 1`).

### rates.csv

```
date,currency,rate
```

`rate` is the number of base-currency units per 1 foreign unit. A row is foreign if its currency differs from `--base-currency`. Rows with no currency information are assumed to be in the base currency. The lookup uses the transaction date, then falls back to the latest earlier date within 7 days.

### fx_lock.csv

`date,currency,base,rate,source`, where source is `rates-file` or `fetch`. Every rate used is recorded here. An existing entry is always preferred over `--fx-rates` and the network, so re-running with different rates never changes past conversions. Entries are only appended, never rewritten.

A foreign row with no rate is kept with an empty `amount` and `fx_status=missing_rate`. It is left out of the summaries, counted in `fx_missing`, and the exit code is 3.

### Environment variables

| Name | Used when | Meaning |
|---|---|---|
| `FX_API_URL` | `--fx-fetch` only | Rate API base URL. Default `https://api.frankfurter.dev/v1`. It must be https, or the run exits with code 2. |

`--fx-fetch` makes one GET per missing (date, currency) pair, to the address in the `FX_API_URL` environment variable, with the date appended and the query `?base=CURRENCY&symbols=BASE_CURRENCY`. The timeout is 10 seconds. It sends only dates and currency codes, never descriptions or amounts. Network errors or bad responses leave the rate missing, and the run continues.

## Limits

- PDF statements are not supported. A `.pdf` is skipped with `PDF not supported in this version: FILENAME` and listed in `skipped_files`.
- A file that can't be parsed is skipped with a reason and the others still run. The exit code is then 3.
- Without a profile, the account is the filename stem. So `bank_a.csv` and a later overlapping `bank_a_may.csv` are different accounts and are not deduplicated. Give them the same `account` in profiles.json. OFX rows are deduplicated by (account, FITID).
- Identical rows inside one file are all kept. A row is a duplicate only if an earlier file already had it.
- Decimal-comma amounts (`12,30`) are not guessed. The row is dropped as a bad row.
- With `auto`, a file whose dates are all ambiguous is read month-first, including `DD.MM.YYYY`. Pass `--date-order dmy` for those.
- Merchant cleanup is heuristic. It handles US-style state suffixes and a fixed list of prefixes. Check the `merchant` column on your own data, and keep using `description_raw` as the source of truth.
- The built-in categories are small. Add your own rules.
- Regexes with nested quantifiers, such as `(a+)+$`, are rejected at load. Other pathological patterns are not detected, because Python's `re` has no timeout. Matched text is capped at 500 characters.
- A profile `currency` overrides a CSV Currency column. A CSV can have only one currency per row. There are no multi-currency accounts beyond that.
- Directories are not scanned recursively.
- The test suite (84 tests, `python3 -m unittest discover tests`) was run on Python 3.15.2 only. 3.9 is the target, but it hasn't been run there.
- This tool does no payments and gives no financial advice. Check the totals against your statements.

## Tests

```
python3 -m unittest discover tests
```

The tests are offline and use only the standard library. They generate all of their own synthetic data, and no real financial data is included. The network tests mock `urllib.request.urlopen`.

## License

MIT
