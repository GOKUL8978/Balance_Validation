# BAI2 Current-Day Balance Automation

Setup:  pip install -r requirements.txt   (AWS credentials via profile / SSO / env vars)
Run:    python runner.py --simulate [--simulate-bug]   # demo against an in-memory fake S3/DynamoDB -> see the report
        python runner.py --dry-run                     # only generate BAI2 files locally
        python runner.py [--seed N] [--only TC001,TC002]   # live run (seed repeats the same random amounts)

## Execution model (rounds)
Round 1 = BAI_1 of ALL test-case accounts, sent together (one file per processing window; file_mode: per_account for one file each).
Round 2 (BAI_2) starts ONLY after round 1 is complete: file in S3, DynamoDB changed, every transaction validated.
Each transaction is validated on its own: expected = balance before this transaction (latest DynamoDB state) + formula.
A failing transaction does not cascade into later ones; if the file never reaches S3 the test case's later transactions are SKIPPED.

## BAI_n cell formats
165 -> just the BAI code: random amount generated automatically (range in config.yaml random_amount)
165:RANDOM(10,500) random in a custom range | 165:832.98 fixed amount
The amount used is written back to the results workbook (BAI_n = CODE:AMOUNT, plus Amount_n columns).

## Counters vs amounts
Total ACH Debits / Total ACH Credits are COUNTERS: start at 0, +1 for every ACH debit / ACH credit (kind: count in config.yaml).
Total Debits / Total Credits remain amounts.

## Output (results/)
Report_<run>.html   dashboard: KPIs, per test case / per transaction before - expected - actual - difference
Results_<run>.xlsx  Summary, Transactions (flat, filterable), TestData (Result + amounts actually used), Legend
generated_bai2_<run>/ (dry-run/simulate only)

## Validation points
1. S3 bucket: BAI2 file present.   2. Transactions table: row for account + TypeCode + amount present (entire row shown in the report).
3. Balance Control table: businessDate, opening/current balances, totals and item counts correct (entire row shown, before and after).
Each point can be switched on/off in config.yaml (validations:) or per test case (Verify_S3 / Verify_Transaction / Verify_Balance = Y/N).
See CONFIG_GUIDE.md for what to edit in config.yaml.

## Output layout (one folder per run)
results/Run_<run id>/
    Report_<run id>.html     test cases listed; click one for its transaction history, validation points, DynamoDB rows, BAI2 download links
    Results_<run id>.xlsx    Summary, Transactions, Validation points, DynamoDB rows, TestData (Result + amounts used)
    bai2_files/              every BAI2 file generated in the run
