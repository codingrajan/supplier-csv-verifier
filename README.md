# Supplier CSV to Excel

Convert supplier CSVs into Excel workbooks while preserving part numbers and other identifiers. Keep the original CSV and supplier configuration so the same identifier check can be run again after a workbook is edited.

## Quick start

Use Python 3.10 or newer. Run these commands from this directory to install the dependencies and convert the sample.

```sh
python -m pip install -r requirements.txt
python supplier_csv.py convert fixtures/sample.csv --config fixtures/sample.json --output sample.xlsx --report verification.json
python supplier_csv.py verify fixtures/sample.csv --config fixtures/sample.json --workbook sample.xlsx
```

Both commands print a JSON report and accept `--report path.json` to save it. Conversion reopens the generated workbook and reads the original CSV again before saving the verified workbook to the requested path. The commands run locally after dependency installation and require no AI service.

| Exit code | Meaning |
| --- | --- |
| 0 | Every protected field matches. |
| 1 | Verification found a mismatch. The report gives the first affected Excel row, column and header when there is a cell location. The header row is row 1. |
| 2 | Invalid input, configuration, workbook or output path. |

## Supported format and supplier configuration

Use a UTF-8, comma-delimited CSV with one header row. Headers must be nonempty and unique, and every record must have the same field count as the header. Put double quotes around a field containing a comma. The output is an `.xlsx` workbook with one sheet called `Supplier Data`.

For a new supplier, copy `fixtures/sample.json` and edit the column names to match that supplier's headers exactly. Pass the new CSV and JSON configuration to the same command.

- `protected_columns` lists one or more columns to store and verify as text.
- `numeric_columns` is optional. Use it for quantities and other values that can use Excel's numeric precision. A column can appear in only one list.
- All other columns are stored as text. Empty fields become blank cells.

Excel cell limits apply. Conversion rejects text longer than 32,767 UTF-16 code units, XML-incompatible characters and literal Excel escape tokens such as `_x0041_`. If a protected field changes during the round trip, conversion reports the difference and exits with code 1.

## Sample results

The included synthetic sample passes all nine checks across three rows and three protected columns. In [the sample workbook](sample.xlsx), `A2` contains the six-character text `000123`, and `B2` contains the number `12`. The fixture also covers a 16-digit ID, date-like text (`03-04`), empty fields and a quoted comma. See the [pass report](verification.json) and [expected values and cell types](fixtures/expected.json).

The altered demo workbook stores numeric `123` in `A2`. This command exits with code 1 and reports the first mismatch at row 2, column A, `Part Number`. See the [failure report](demo/verification-failed.json).

```sh
python supplier_csv.py verify fixtures/sample.csv --config fixtures/sample.json --workbook demo/altered.xlsx
```

Run `python -m unittest -v` to check the sample, the altered-cell failure and a simulated conversion reader that strips leading zeros.

See [Contributing](CONTRIBUTING.md) for fixture instructions, the [Changelog](CHANGELOG.md) for dated changes and the [Maintainer handoff](MAINTAINER_HANDOFF.md) for dependency provenance.

## License

The original code, documentation and synthetic fixtures are available under the [MIT License](LICENSE). Dependencies retain their own terms.
