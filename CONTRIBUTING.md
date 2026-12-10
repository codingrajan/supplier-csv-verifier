# Contributing

## Add a synthetic supplier fixture

1. Create a directory such as `fixtures/example-supplier/` with `input.csv`, `config.json` and `expected.json`. Invent the supplier, part numbers, descriptions and quantities. For a reported issue, reproduce the relevant pattern with made-up values.
2. Use the format in the [sample CSV](fixtures/sample.csv) and [configuration](fixtures/sample.json). Pick a protected identifier, a numeric quantity and the edge case the new fixture exercises. Include exact header names in the configuration. A supplier with different headers can use the same converter with a different config.
3. Write expectations by hand before running the converter. Follow the [sample expected results](fixtures/expected.json). Record the sheet name, headers, data rows and cell types. Represent text with a JSON string, a number with a JSON number and a blank cell with `null` and type `blank`.
4. Run the fixture with the commands below. Check that conversion and verification exit 0 and that `checked` equals the number of protected fields, including blanks. Extend `test_supplier_csv.py` to assert the new fixture's expected values and types. For a corruption regression, change a cell in a temporary workbook and assert exit 1 at the expected address.

```sh
python -m pip install -r requirements.txt
python supplier_csv.py convert fixtures/example-supplier/input.csv --config fixtures/example-supplier/config.json --output fixture-check.xlsx --report fixture-check.json
python supplier_csv.py verify fixtures/example-supplier/input.csv --config fixtures/example-supplier/config.json --workbook fixture-check.xlsx
python -m unittest -v
```

Keep generated check workbooks and reports out of fixture directories. Include the input, config, hand-written expectations and regression test with the change.

## Keep the records current

Update the README when commands, formats or user-visible behavior change. Update this guide when the fixture workflow changes. Add a dated changelog entry for completed work that was actually checked, with the result observed. Update the [maintainer handoff](MAINTAINER_HANDOFF.md) when dependency pins, provenance, the next milestone or the license decision changes.
