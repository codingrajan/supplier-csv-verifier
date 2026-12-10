# Changelog

## Licensing · 2026-12-10

- Prepared v0.1.0 under MIT.

## 2026-12-10

- Updated the quickstart and added the fixture contribution guide and maintainer handoff.
- Re-ran the documented conversion, standalone verification, altered-workbook check and three unit tests. The clean workbook passed nine protected fields, and the altered workbook failed at `A2` with exit code 1.
- Converted and verified a second synthetic supplier with a different header set using configuration alone.

## 2026-12-09

- Built the local CSV-to-`.xlsx` command with configurable protected text and numeric columns, JSON reports and a standalone verifier that rereads the original CSV.
- Created the synthetic sample, expected values, clean workbook and altered-workbook demo. The clean sample passed nine checks. Numeric `123` in `A2` failed against text `000123`.
- Verified the sample in a fresh Python environment using local copies of the pinned dependencies. The test suite also caught simulated leading-zero removal in the conversion reader.
