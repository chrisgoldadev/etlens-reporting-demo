# ETLens Reporting Demo

Status: **In preparation**.

The approved D1 requirements and architecture baseline are documented in [docs/requirements/D1-specification.md](docs/requirements/D1-specification.md).

This repository will contain an independent ETLens demonstration of a reporting-automation workflow using synthetic Excel data, Power Query, and Excel. The project is being prepared separately from the main ETLens website repository.

Synthetic source workbooks and isolated test scenarios are available for the D2 fixture stage. A working Excel report, Power Query implementation, and downloadable report artifacts have not yet been completed.

This project is not a client engagement and does not contain employer data or solutions.

## D1 and D2 documentation

- [D1 requirements and architecture](docs/requirements/D1-specification.md)
- [D2 baseline source workbooks](data/)
- [D2 isolated scenarios](scenarios/)
- [D2 machine-readable expected results](tests/expected_results.json)
- [D2 independent XLSX contract tests](tests/test_d2_fixtures.py)

## Developer fixture workflow

The D2 generator is a development tool and is not required by the eventual end-user report. Install the pinned development dependencies and write to an explicit, empty directory:

```bash
python -m pip install -r requirements-dev.txt
python scripts/generate_sources.py --output-dir /path/to/empty/output --scenario baseline
python scripts/generate_sources.py --output-dir /path/to/another/empty/output --scenario update
python scripts/generate_scenarios.py --output-dir /path/to/empty/scenarios
python -m pytest -q
```

The generator refuses to overwrite a non-empty directory unless `--force` is supplied explicitly. The repository `data/` baseline is never modified by tests; update and negative inputs are isolated below `scenarios/` and include restore instructions.

This D2 stage does not contain a working report, `ETLens_Weekly_Reporting.xlsx`, native Power Query M, or a native Excel refresh. Microsoft 365 Excel Desktop validation remains a later operator gate.
