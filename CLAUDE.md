# CLAUDE.md: standing rules for this repository

## Project

A US SA-CCR and CEM counterparty credit risk capital engine for a representative Category III/IV IHC, built on synthetic data. Primary rule sources: 12 CFR 217.132 (SA-CCR) and 12 CFR 217.34 (CEM).

## Core principle

- The Python engine (`engine/`) is the production calculation.
- The Excel EUC in `data/SA-CCR_Model_Representative_IHC.xlsx` is the independent check. It is kept because it gives human reviewers cell-level transparency.
- Claude agents explain, challenge and rerun results. Claude never produces a capital number itself. Every number Claude reports must come from an engine run or the EUC, with its source stated.

## Rules

1. **One settings file for supervisory parameters.** Every supervisory parameter (supervisory factors, option volatilities, correlations, alpha, CEM conversion factors, and so on) lives in one settings file, with a regulatory citation for each value. Never hardcode a parameter in calculation logic.
2. **Every agent run is logged.** Each agent run writes a log to `runs/` recording inputs, the engine run it used, outputs and timestamp.
3. **Ask before anything that cannot be undone.** This includes deleting files, rewriting git history, force pushing, changing repository visibility, and overwriting the workbook in `data/`.
4. **Plain-English brackets.** The owner is new to Python. When using a technical term in prose, add a plain-English explanation in brackets after it, for example "commit (a saved snapshot of the files)".
5. **No em dashes** in any prose written for this project.
