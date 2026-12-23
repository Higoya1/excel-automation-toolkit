# Excel Automation Toolkit

[日本語](../README.md) · CSV Match · Preview for Excel on Windows

Compare multiple UTF-8 CSVs with one lookup table. Every input row stays in the report. If the same ID occurs in two input files, both rows show a count of two. If it occurs twice in the master, neither candidate is chosen.

## Try the example

1. Extract the archive. Create a blank macro-enabled workbook in desktop Excel for Windows. Review the source and follow your organization's macro policy.
2. Press Alt+F11, select your workbook and use File → Import File to import [CsvMatch.bas](../src/CsvMatch.bas).
3. Press Alt+F8 and run `RunCsvMatch`. Pick [master.csv](../examples/master.csv) first, then select both [input-a.csv](../examples/input-a.csv) and [input-b.csv](../examples/input-b.csv) in the second dialog.
4. Keep `id` as the key and `label` as the returned column. Compare the new, unsaved workbook with [expected.csv](../examples/expected.csv). File order follows the picker. The example assumes A then B.
5. Filter EAT_Status to inspect four rows requiring review. Clear that filter, then check EAT_Count for repeated input keys.

## Report contract

| Field | Meaning |
|---|---|
| EAT_Source | Input filename without the folder |
| EAT_Record | Logical record number within the file, counting the header as 1 |
| EAT_Status | MATCH for a unique master row, AMBIGUOUS for multiple candidates, NOT_FOUND for no candidates, BLANK_KEY for empty or ASCII-space-only keys |
| EAT_Count | Frequency across all input files, zero for blank keys |
| EAT_Value | Selected master field on MATCH, empty otherwise |

Matching is case-sensitive and preserves whitespace. Master keys must be nonblank. Each file needs a unique, nonempty header row and at least one data row. All input files must have identical headers in the same order. The five report names are reserved in inputs.

The parser accepts UTF-8 with or without BOM, comma delimiters, doubled quotes, quoted line breaks and trailing empty fields. Limits are 10 MiB combined, 128 columns per input file, 100,000 input rows combined, 100,000 master rows, 32,767 characters per field and 1,000,000 cells per table including the report. Available memory may impose lower limits.

The macro uses late-bound ADODB.Stream and Scripting.Dictionary. It writes text in a new workbook, verifies the values and checks for formulas. It does not save automatically. There are no network calls or startup macros.

## Verification and contributions

The eight example rows were checked independently with Python. Windows Excel compilation and runtime verification are pending. To check the fixtures with Python 3.10+, run `python tests/check_examples.py`. For in-memory VBA tests, import [CsvMatchTests.bas](../tests/CsvMatchTests.bas) alongside the main module, choose Debug → Compile VBAProject, then run `TestCsvMatch`. Also run the example to exercise file reading and Excel output.

When reporting issues, include your Excel version, the smallest synthetic example, expected output and observed behavior. Never upload personal or workplace data.

[MIT License](../LICENSE)
