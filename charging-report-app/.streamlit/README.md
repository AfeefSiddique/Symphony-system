# Charging & Discharging Report Generator (web version)

Upload a charging test log (.csv / .xlsx), enter the test details, download the formatted Excel report
(Dashboard, Charging Summary, Test Data). The report is identical to the one the Colab notebook produces.

## Files
| File | Purpose |
|---|---|
| `app.py` | The web page (Streamlit). Upload, form, generate, download. |
| `report_engine.py` | All report logic: loading, analysis, Excel building. No web code in here. |
| `tests/test_engine.py` | Automatic checks, using a real helio 26 log in `tests/fixtures/`. |
| `requirements.txt` | Packages the app needs. |
| `setup.bat` / `setup.sh` | One-time setup: creates the virtual environment and installs the packages. |
| `run_app.bat` / `run_app.sh` | Starts the app inside the virtual environment. |

## Run it on your own computer (virtual environment)
The libraries are installed into a private folder called `.venv` inside the project, so nothing else on the
computer is changed. Install Python 3.10 or newer first (on Windows tick "Add python.exe to PATH").

**Windows**
1. Double-click `setup.bat` (once). It creates `.venv` and installs the libraries.
2. Double-click `run_app.bat` whenever you want to use the app. A browser tab opens at http://localhost:8501.

**macOS / Linux**
```bash
./setup.sh        # once
./run_app.sh      # every time
```

To remove everything the setup installed, delete the `.venv` folder. Do not copy `.venv` to another computer;
run `setup.bat` / `setup.sh` there instead.

## Run the tests
```bash
.venv\Scripts\python -m pip install -r requirements-dev.txt     # macOS/Linux: .venv/bin/python
.venv\Scripts\python -m pytest
```

## Test data and git
`tests/fixtures/*.csv` (a real log) and generated reports are listed in `.gitignore`, so they are not uploaded to GitHub.
Without the fixture file, the tests that need it are skipped; copy a log to `tests/fixtures/helio_26_sample_log.csv`
to run them all. If a real log was already committed, remove it with `git rm --cached <file>`.

## Changing the analysis
Targets and wording are at the top of `report_engine.py`: `MILESTONE_LEVEL`, `FULL_LEVEL`,
`SUMMARY_INTERVAL_MIN`, `STOP_STATUS_KEYWORDS`. Run the tests after any change.

## Next steps
1. Polish the page (layout, wording, validation messages).
2. Put the project in a company GitHub repository.
3. Deploy (Google Cloud Run is the planned host; a Dockerfile and deploy guide come next).
