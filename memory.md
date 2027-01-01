# Memory: pyexcel-xls

Read alongside [AGENT.md](AGENT.md), including its existing changelog and version-bump rules. Some existing notes reference `pyexcel-io.yml` and `pyexcel/` paths rather than this repository's `pyexcel-xls.yml` and `pyexcel_xls/`; check the actual target before acting, while preserving the existing instructions.

## Purpose and registration
- `pyexcel_xls` is a pyexcel-io plugin for reading and writing XLS with `xlrd` and `xlwt`. It also exposes `get_data()` and `save_data()` wrappers; streams without an explicit file type default to `xls`.
- `pyexcel_xls/__init__.py` registers binary v2 readers for file, memory, and content locations, plus an XLS writer for file and memory. Reader registrations include XLSX and XLSM only when the installed `xlrd` major version is below 2. XLSX/XLSM support therefore depends on the installed `xlrd`; `pyexcel-xlsx` is an alternative. Writing here is XLS only.
- When several plugins support a format, explicitly select `library="pyexcel-xls"` in reading/integration tests where needed. `pyexcel-io` and pyexcel handle format dispatch and common filtering.

## Implementation and behavior
- `xlsr.py`: `XLSReader` opens a workbook via `xlrd.open_workbook`, forwards selected xlrd keywords, collects visible sheets by default, and releases workbook resources on close. `XLSInFile`, `XLSInMemory`, and `XLSInContent` provide the three input routes; the memory route seeks to the start and reads the stream into bytes.
- `XLSheet` converts Excel dates using the workbook date mode (values from 0 up to 1 are times, so 0 is midnight), preserves Boolean cells as Python booleans, optionally converts integral floats to integers, reads error cells as the text of the error, such as `#DIV/0!`, and supports hidden-row/column offsets and merged-cell value propagation. `detect_merged_cells` requests formatting information; XLS reads also load it by default for elapsed-time formats even when hidden rows and columns are included. With hidden filtering and merged-cell detection both off, an explicit formatting_info=False still opts out. Check option combinations and format limitations before changing this path; the README notes hidden-row/column support is for XLS, not XLSX.
- `xlsw.py`: `XLSWriter` creates an `xlwt.Workbook`, adds sheets through `XLSheetWriter`, and saves on close. An empty book raises `NotImplementedError`. The writer converts date, time, datetime, and timedelta values to Excel serial values with number formats. Timedelta values do not necessarily round-trip as timedeltas; the README notes they may be read as datetimes. XLS has a limited row count; it is not a substitute for large XLSX files.
- Fonts, colors, charts, and password-protected spreadsheet reading are outside the README's stated support. Do not assume the plugin preserves formatting or formulas.
- With xlrd `ragged_rows` enabled, missing trailing cells are treated as empty after mapping hidden indices, preserving the normal sheet width. See tests/test_hidden.py.
- The value of a merged range is read from its first cell in `XLSheet.__init__`, before hidden rows and columns are collected, so it survives when that cell is hidden. See tests/test_merged_hidden.py.

## Dependencies and tests
- Runtime dependencies in `requirements.txt` and `pyexcel-xls.yml` are `pyexcel-io>=0.6.2`, `xlrd`, and `xlwt`; project metadata declares Python >=3.6. `tests/requirements.txt` lists test dependencies including pyexcel and pytest.
- Tests under `tests/` cover writers, multiple sheets, filtering, formatters, hidden sheets/rows/columns, merged cells, binary streams, and regressions; workbooks are in `tests/fixtures/`. Some tests create files in the working directory. A network test runs only when `TRAVIS` is set, and an XLSX regression is skipped with xlrd >= 2.
- From the repository root, `test.sh` runs pytest; `pytest.ini` selects tests, source, README, and documentation for RST doctests. `Makefile`, `lint.sh`, and `format.sh` provide other development tooling.

## Generated files
- `.moban.yml` imports shared pyexcel-mobans configuration and uses `pyexcel-xls.yml`. Its explicit targets include `README.rst`, `setup.py`, `docs/source/conf.py`, `.gitignore`, `MANIFEST.in`, and `tests/requirements.txt`. Check the configuration, local `.moban.d/` templates, and inherited targets before editing generated outputs. Existing version-bump exclusions in [AGENT.md](AGENT.md) still apply.