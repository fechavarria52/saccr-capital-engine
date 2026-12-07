# Build plan

1. **Repository set-up.** Folder structure, standing rules, licence, and first push.
2. **Python engine.** SA-CCR (12 CFR 217.132) and CEM (12 CFR 217.34) calculations, with all supervisory parameters in one cited settings file.
   - 2a. Settings and trade loader: `engine/settings.toml` with a citation per value, `engine/settings.py`, `engine/load_trades.py`, the parameter cross-check against the workbook, and tests.
   - 2b. Calculation logic: SA-CCR and CEM exposure amounts from the loaded trades and settings.
3. **Dual run and tie-out.** Run the engine and the Excel EUC on the same synthetic portfolio and reconcile results to an agreed tolerance.
4. **Claude agents.**
   - Results commentary
   - 2LOD (second line of defence) review
   - Plain-English what-if
   - Rule-change impact
5. **Governance wrapper.** Run logging, approvals, change control and evidence for review.
6. **README and LinkedIn tie-in.** Final write-up of the project and a public summary.
