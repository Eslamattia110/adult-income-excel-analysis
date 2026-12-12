# Data folder

Nothing here is committed. Both files are rebuilt in one command:

```bash
python scripts/load_data.py
```

- `adult.zip` - the original download from UCI (dataset 2, Adult, CC BY 4.0)
- `adult_clean.csv` - the tidy version the workbook is built from

What `load_data.py` does to the raw file:

- `adult.data` (32,561 rows) and `adult.test` (16,281 rows) are stacked into one table.
- The test file starts with a junk line (`|1x3 Cross validator`), so the first row is dropped.
- Labels in the test file end with a dot (`>50K.`), so trailing dots are stripped.
- `?` means missing and is kept as `(unknown)` rather than dropped, so the distribution stays honest.
- `fnlwgt` is dropped: it is a census sampling weight, not a fact about the person.
- `income` becomes `Over 50K` / `50K or less`.

Result: 48,842 rows, 13 columns, 23.9% earning over $50k.
