# config.yaml - what to change

Everything environment-specific lives in `config.yaml`; the Python code never needs editing.
Lines marked `# <-- EDIT` are the ones you must set. Everything else has a working default.

## 1. Must change before the first live run
| Section / key | What to put | Example |
|---|---|---|
| `file_drop.s_drive_folder` | Network folder the bank system polls | `S:\QA\BAI2\Inbound` |
| `file_drop.sender_id / receiver_id / originator_id` | IDs written to the BAI2 01/02 records | `QATEST`, `BANK` |
| `aws.region`, `aws.profile` | Region and AWS profile (null = default credential chain / SSO) | `us-east-1` |
| `s3.bucket`, `s3.prefix` | Bucket and folder where the file lands (`{date}` = YYYYMMDD) | `inbound/bai2/` |
| `dynamodb.balance_control.table` | Balance Control table name (queried by `accountNumber`) | `AccountBalances` |
| `dynamodb.transactions.table` | Transactions table name (queried by `accountNumber`) | `AccountTransactions` |
| `bai_codes` | Every BAI / TypeCode you use: credit or debit, ACH or not | `"165": {type: credit, ach: true}` |
| `formulas` | Only if your balance rules differ from the defaults (section 4) | |
| `validations` | Which validation points to run (section 3) | |

## 2. Section by section
**excel** - `input_file`, `sheet`, `output_dir` (one `Run_<id>` folder per run is created inside), `bai_columns`, `result_column`.

**file_drop** - `filename_template` (`{date}`=YYYYMMDD, `{timestamp}`=HHMMSSmmm), `amount_style` (`decimal` = 832.98 in the BAI2 file),
`file_mode` (`per_round` = one file for all accounts of a round | `per_account`), `max_accounts_per_file`,
`include_opening_summary` (writes 010 / 040 opening balances, read from `openingLedgerBalance` / `openingAvailableBalance`, into the 03 record).

**random_amount** - range used when a `BAI_n` cell contains only a BAI code. `seed: null` = new amounts each run; `--seed N` repeats a run.

**s3** - `bucket`, `prefix`, `poll_seconds`, `timeout_seconds` (pick-up takes ~5 min, 900 s is safe), `match` (`exact` | `contains`).

**dynamodb (shared)** - `poll_seconds`, `timeout_seconds`, `tolerance` (amount difference allowed).

**dynamodb.transactions** - queried by `accountNumber`; then the row must match TypeCode and amount.
Columns used: `accountNumber`, `TypeCode`, `amount` (`attributes:` block - rename if your columns differ).
Amount format here has 2 implied decimals and no decimal point: `78895` = 788.95 -> `amount_scale: 100`. If the digits are zero-padded (`000078895`) set `amount_width: 9`.
A transaction counts as present when a NEW row with the same account, TypeCode and amount exists (or the file name matches, if `attributes.file_name` is set).
The ENTIRE matched row is shown in the report. Optional `filter_expression` pushes the TypeCode / amount filter into DynamoDB (placeholders `{Type Code}`, `{Amount Stored}`, `{Amount}`).

**dynamodb.balance_control** - queried by `accountNumber` (newest item when the table has a sort key). Amounts are plain decimals without commas (`89999.32`, `8823232.23`), stored as numbers or text; a non-numeric value stops that transaction with a clear message.
The report shows amounts in the same plain format; set `report.thousands_separator: true` for `89,999.32`.
The ENTIRE row is shown in the report, before and after the transaction.

**attribute_map** - the Balance Control columns that are read and validated:
`creditItemCount, achDebitItemCount, openingLedgerBalance, totalACHDebits, totalACHCredits, totalDebits, businessDate, currentAvailableBalance, currentLedgerBalance, debitItemCount, achCreditItemCount, openingAvailableBalance, totalCredits`.
Per column: `key`/`attribute` (column name; the key is used in formulas), `sheet_column` (header in the test sheet and report), `validate` (true/false), `kind` (`amount` | `count` | `date`).
`businessDate` (kind `date`) must equal today's date.

## 3. Choosing which validation points run
```yaml
validations:
  s3_file_present: true       # S3: file present
  transaction_present: true   # Transactions table: row present
  balance_control: true       # Balance Control: columns correct
```
Per test case, add optional columns to the sheet: `Verify_S3`, `Verify_Transaction`, `Verify_Balance` with `Y` / `N` (blank = use config).
A switched-off point shows SKIPPED in the report and is not queried. With S3 off, the tool waits on DynamoDB instead. If all three are off, the files are only dropped (result UNVERIFIED).
Individual balance columns can be switched off with `validate: false` in `attribute_map`.

## 4. Balance formulas (defaults follow your rules)
| Column (code) | Expected after the transaction |
|---|---|
| openingLedgerBalance (010), openingAvailableBalance (040) | unchanged |
| totalCredits (100) / totalDebits (400) | previous + this credit / debit amount |
| totalACHCredits (140) / totalACHDebits (450) | previous + amount if the code is ACH |
| creditItemCount (all credit items), debitItemCount (all debit items) | previous + 1 for a credit / debit |
| achCreditItemCount, achDebitItemCount | previous + 1 if the transaction is an ACH credit / debit |
| currentLedgerBalance (030) | `openingLedgerBalance + totalCredits - totalDebits` |
| currentAvailableBalance (060) | `openingAvailableBalance + totalCredits - totalDebits` |

Variables: `pre_<column>` (before), `act_<column>` (after, from the table), `exp_<column>` (expected value of another column), `credits`, `debits`, `ach_credits`, `ach_debits`,
`credit_count`, `debit_count`, `ach_credit_count`, `ach_debit_count`, `amount`, `net`, `bai_<code>`. Functions: `max`, `min`, `abs`, `round`.
030 / 060 use `exp_` values by default; use `act_` values instead to check only the table's internal arithmetic.
Override one test case with a sheet column `Formula_<column>` (e.g. `Formula_currentLedgerBalance`).

## 5. Test data sheet
`Test case No.`, `Processing_Window`, `Account No`, `BAI_1` ... `BAI_20` (just the BAI code, e.g. `165`), optional `Verify_*`, then the balance columns (filled by the tool) and `Result`.
BAI_1 of all accounts is sent first; BAI_2 only after BAI_1 is complete and validated, and so on.

## 6. Running
`python runner.py --simulate --simulate-bug --simulate-missing-txn --seed 42`  demo with fake AWS (shows PASS and FAIL)
`python runner.py --dry-run`  build files only | `python runner.py`  live | `--only TC001,TC002`  subset
Output: `results/Run_<id>/` with the HTML report, Excel results and `bai2_files/`.
