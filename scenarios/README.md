# D2 scenario fixtures

Each scenario is isolated in its own folder and contains a README, machine-readable `expected.json`, and, where applicable, a `data/` source set.

Use the scenario `data/` directory as a temporary configured source folder. The repository `data/` baseline is never modified by scenario tests. S01 is the baseline; S02 is the five-week append update; S03-S25 cover the approved negative, warning, and robustness cases. S15 is intentionally corrupt and is documented as an exception.
