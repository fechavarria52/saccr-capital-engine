# saccr-capital-engine

A US counterparty credit risk capital engine implementing SA-CCR (12 CFR 217.132) and CEM (12 CFR 217.34) for a representative Category III/IV intermediate holding company (IHC), built on synthetic data. The goal is to show how a production calculation, an independent spreadsheet check and AI review agents can work together under clear governance, with every supervisory parameter traceable to its regulatory citation and every result reproducible.

## Architecture

1. **Python engine** (`engine/`): the production calculation of exposure amounts under SA-CCR and CEM.
2. **Excel EUC check** (`data/SA-CCR_Model_Representative_IHC.xlsx`, `reconciliation/`): an independent workbook run in parallel and tied out to the engine, giving reviewers cell-level transparency.
3. **Claude agents** (`agents/`): explain, challenge and rerun results. Claude never produces a capital number itself.

## Status

Step 2a of 6: settings and trade loader. See [docs/plan.md](docs/plan.md).

## Disclaimer

All data in this repository is synthetic. The work is illustrative only and is not regulatory, legal or accounting advice. It is not affiliated with, endorsed by, or based on the data of any institution. The March 2026 capital proposals referenced here are proposals and are not final rules.
