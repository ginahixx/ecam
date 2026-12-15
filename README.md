# ECAM: Energy Charting and Metrics

ECAM is a Microsoft Excel add-in for analyzing building energy and
operations data: interval-data charting, metrics, operating schedules,
measurement and verification (M&V) models with weather normalization, and
the PNNL Re-Tuning charts. It was conceived and developed by Bill Koran at
SBW Consulting, with funding from BPA, NEEA, PNNL, NBI and the CEC (see
[NOTICE](NOTICE)).

This repository holds ECAM as plain-text source, with scripts that rebuild
the `.xlam` add-in from it.

> **Status:** private draft. ECAM is provided as-is under the Apache 2.0
> license and is community-maintained.

## What's here

| Path | Contents |
|------|----------|
| `src/vba/standard/` | Standard VBA modules (`.bas`) |
| `src/vba/forms/` | UserForms (`.frm` code and `.frx` binary layout) |
| `src/vba/document/` | Code behind the workbook and its worksheets |
| `src/ribbon/customUI.xml` | The ECAM ribbon |
| `src/references.json` | VBA library references |
| `scripts/` | Export and rebuild scripts (Python, Excel COM) |
| `data/ecam_sample.xlsx` | Small synthetic dataset for trying ECAM |

## Getting and building the add-in

To use ECAM, download the `.xlam` attached to the latest
[release](https://github.com/ginahixx/ecam/releases). Windows marks
downloaded files as coming from the internet, and Excel blocks their
macros: right-click the file, choose **Properties**, tick **Unblock**, then
add it in Excel under **File > Options > Add-ins > Excel Add-ins > Go >
Browse**.

To build it yourself: the worksheets ECAM ships with (station lists,
lookup tables, report templates) live in a seed `.xlam`. The rebuild copies
the seed, replaces all of its code and its ribbon with the contents of
`src/`, removes the sheets and printer settings that should not ship, and
saves the result as a new add-in. A released `.xlam` works as the seed.

Requirements: Windows, desktop Excel (Microsoft 365 or 2016 and later), and
Python 3.13 or later.

```powershell
python -m venv .venv
.venv\Scripts\pip install -r requirements.txt

# Let scripts reach the VBA project (sets the AccessVBOM registry value)
.venv\Scripts\python scripts\setup_accessvbom.py

# Point at the seed add-in, then record its baseline and rebuild
$env:ECAM_SEED_XLAM = "C:\path\to\ECAM_seed.xlam"
.venv\Scripts\python scripts\inspect.py
.venv\Scripts\python scripts\rebuild.py
```

Close Excel before running the scripts. The rebuilt add-in is written to
`scripts\_work\ECAM_rebuilt.xlam`. `scripts\export.py` goes the other way:
it writes the seed's code and ribbon into `src/`.

The rebuilt add-in is unsigned. Load it from a trusted location or allow
it in Excel's Trust Center.

## Weather data

ECAM downloads weather data from free services that need no account:

- **Historical hourly temperatures:** NOAA NCEI's Global Historical
  Climatology Network hourly (GHCNh) data, for stations with a WBAN number
  (mostly airports).
- **TMY3 typical-year data:** NREL's TMY3 data set (1,020 US stations), from
  the copy hosted at [climate.onebuilding.org](https://climate.onebuilding.org/).

## Known issues

- The VBA project has compile errors that a full *Debug > Compile*
  reports: `modSEMinterval` calls `DaytypingControl` with two arguments
  ([#1](https://github.com/ginahixx/ecam/issues/1)), and a test routine in
  `modWthrMisc` calls `MinBinsToGet_nHours` without its required arguments
  ([#2](https://github.com/ginahixx/ecam/issues/2)).
- Rolling hourly data up to daily can show "Error in Resample. 1004: That
  name is already taken" and leave an extra worksheet behind; the daily data
  is still produced ([#3](https://github.com/ginahixx/ecam/issues/3)).
- The data download form's state list does not include Puerto Rico, the
  U.S. Virgin Islands or Guam, although TMY3 data for those stations
  downloads correctly ([#4](https://github.com/ginahixx/ecam/issues/4)).

## License

Apache License 2.0. See [LICENSE](LICENSE) and [NOTICE](NOTICE).
