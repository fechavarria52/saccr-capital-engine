# workbook_changes

The LibreOffice scripts that produced each corrected version of the Excel EUC, one per audit finding. They are kept so every workbook change can be traced to the code that made it.

| Script | Audit finding | Workbook version produced |
|---|---|---|
| `apply_h1.py` | H1: start date after maturity, handled as a flagged assumption | 1.1 |
| `apply_h2.py` | H2: 10-day MPOR floor on own-account cleared trades | 1.2 |
| `apply_h3.py` | H3: Electricity inside the Energy commodity hedging set | 1.3 |
| `apply_h4.py` | H4: CEM Table 1 columns for gold and silver | 1.4 |
| `apply_m1.py` | M1: supervisory duration and unmargined maturity factor in business days | 1.5 |
| `apply_d1.py` | Data release D1: Exercise Date added to 2_Subledger for every option (prerequisite for M2); no exposure amount changes | 1.6 |

How they run: each script drives LibreOffice through its UNO scripting bridge, so charts and formatting in the workbook are kept. LibreOffice must be running in the background and listening on port 2002, and the scripts need LibreOffice's own Python (which provides the `uno` module), not the project `.venv`.

```
python3 apply_hN.py <input.xlsx> <output.xlsx>
```

The input is the previous version and the output is the new version. The previous version is then archived in `data/archive` with its version in the filename, and the change is logged on the workbook's `14_ChangeControl` tab. These scripts are not part of the engine and are not run by the tests.
