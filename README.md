# ETLens Reporting Demo

Status: **In preparation**.

The approved D1 requirements and architecture baseline are documented in [docs/requirements/D1-specification.md](docs/requirements/D1-specification.md).

This repository will contain an independent ETLens demonstration of a reporting-automation workflow using synthetic Excel data, Power Query, and Excel. The project is being prepared separately from the main ETLens website repository.

Synthetic source workbooks, isolated test scenarios, versioned D3a Power Query M sources, and the D4 Excel dashboard builder are available. The final workbook is created locally on Windows from the accepted D3 technical workbook; it is not committed to this repository. Native Excel Desktop refresh and visual acceptance remain operator gates.

This project is not a client engagement and does not contain employer data or solutions.

## D1 and D2 documentation

- [D1 requirements and architecture](docs/requirements/D1-specification.md)
- [D2 baseline source workbooks](data/)
- [D2 isolated scenarios](scenarios/)
- [D2 machine-readable expected results](tests/expected_results.json)
- [D2 independent XLSX contract tests](tests/test_d2_fixtures.py)
- [D3a Power Query architecture](docs/architecture/D3a-power-query-engine.md)
- [D3a Formula Firewall source boundary](power-query/src_SourceFolder.m)
- [D3a native date representation cases](tests/d3a_date_representation_cases.json)
- [D3a output contract](docs/architecture/D3a-output-contract.md)
- [D3a Windows operator preparation guide](docs/architecture/D3a-operator-guide.md)
- [D3a native Windows validation harness](scripts/run_d3a_native_validation.ps1)
- [D3 short operator gate](scripts/run_d3a_d3_operator_gate.ps1)
- [D3a saved snapshot revalidation](scripts/validate_d3a_snapshot.ps1)
- [D3a harness contract tests](scripts/test_d3a_native_validation.ps1)
- [D3a formula round-trip regression tests](scripts/test_formula_roundtrip.ps1)
- [D3a Power Query manifest](power-query/manifest.json)
- [D3a scenario matrix](tests/d3a_scenario_matrix.json)
- [D3a configuration cases](tests/d3a_configuration_cases.json)
- [D3a native KPI and fact oracle](tests/d3a_native_kpi_oracle.json)
- [Isolated S27 native discovery query](tests/d3a_s27_discovery_test.m)
- [S27 isolated native runner](scripts/run_d3a_s27_native.ps1)
- [D3c Windows preflight](scripts/preflight_d3a_windows.ps1)
- [D4 Excel dashboard build guide](docs/architecture/D4-excel-dashboard.md)
- [D4 Windows dashboard builder](scripts/build_d4_excel_dashboard.ps1)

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

This project does not commit a generated workbook or `ETLens_Weekly_Reporting.xlsx`. The D3a M sources and Windows operator harness are versioned implementation inputs. The D4 builder creates `ETLens_Reporting_Demo.xlsx` on the operator's Windows machine; native Excel Desktop loading, Refresh All, visual acceptance, error recovery and cache behavior remain operator gates.
