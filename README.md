# DATACOLISA (v1.4.0)

Desktop application for importing, validating and exporting ichthyological collection data into DATACOLISA / COLISA workflows.

## 1. Metadata

| Field | Value |
|---|---|
| Name | DATACOLISA |
| Version | 1.4.0 |
| Date | December 2026 |
| Authors / Developers | Anatole Aubin, Quentin Godeaux |
| Contact | anatole.aubin@inrae.fr |
| Laboratory / Host Institution | UMR CARRTEL (INRAE / USMB) |
| License | GPL-3.0 (see file [LICENSE](LICENSE)) |
| Website | To be completed |
| Source code | https://github.com/Github-Carrtel/DATACOLISA_database_management |
| Scientific domain | Ichthyology, fish collection data management |
| Key functionalities | Import of source Excel files, business-rule validation, generation and update of "COLISA en cours" workbooks, export to Collect-Science and COLISA formats, UUID creation for samples, import history and duplicate handling |
| Technologies | Python 3, PySide6, openpyxl, xlrd, PyInstaller |
| Keywords | Fish collections, COLISA, Collect-Science, data import, UUID, Excel |

## 2. Context & History

**History**

- Pre-processing: Excel workbooks produced by field and laboratory teams.
- Previous releases: 1.3.0 (import and export workflow).
- Current release: 1.4.0, adds UUID creation for existing workbooks, a new README and an About window with partner logos.
- Integrated components & dependencies: PySide6 (desktop interface), openpyxl and xlrd (Excel I/O), python-dateutil, PyInstaller (Windows build).
- Roadmap: To be completed
- Equivalent software: To be completed

**Related projects**

- Collect-Science: data collection software that receives the Collect-Science exports.
- COLISA: national software for fish collection management, which receives the COLISA exports.

## 3. Objectives

**Scientific objectives**

Make the transfer of fish collection data from Excel field workbooks to the COLISA and Collect-Science software reliable, traceable and reproducible, by validating the data before integration and keeping a history of every import.

**Usage & dissemination objectives**

- Planned lifespan: To be completed
- Intended use: Internal use by the UMR CARRTEL teams, and by partners who need to load collection data into COLISA.
- Target audience: Ichthyologists, fish-collection managers, data managers.
- Dissemination goals: Share the tool under an open-source license.
- Collaboration community: Yes.
- Preservation: Deposit in a long-term repository (for example Software Heritage or HAL) is recommended.

## 4. Technical Features

- Technologies: Python 3.
- Dependencies:
  - Python 3 with the packages listed in `code/requirements.txt`.
  - PySide6, openpyxl, xlrd, python-dateutil.
  - PyInstaller, only to build the Windows executable.
- Reuse of existing blocks: standard Python libraries and the Qt framework (PySide6).
- Technical constraints: the workbook layouts (sheet names and column headers) must match the templates in `code/assets/`. Changing a COLISA template requires updating the matching mappings in `code/config/`.

## 5. Installation & Usage

**Repository layout**

```text
DATACOLISA_database_management/
  code/
    application/        application services (import, extraction, UUID creation)
    assets/             icons, logos, COLISA workbook template
    config/             constants, mappings, About window information (about.py)
    domain/             business rules, models, value objects
    infrastructure/     Excel I/O, paths, history, workbook headers
    presentation/       dialogs, table models, delegates, styles
    datacolisa_importer.py   command-line interface
    generer_collec_science.py
    generer_colisa_logiciel.py
    le_visage.py        desktop entry point
    DATACOLISA.spec     PyInstaller spec
    requirements.txt
  exemples/             sample workbooks for the UUID creation feature
  scripts/windows/      Windows build helpers
  LICENSE
  README.md
```

**Installation**

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r code/requirements.txt
```

**Run the application**

From the repository root:

```bash
python code/le_visage.py
```

**Command line**

```bash
python code/datacolisa_importer.py extract --source <source.xls> --start-ref <ref> --end-ref <ref>
python code/datacolisa_importer.py import --selection-csv <selection.csv> --target <COLISA en cours.xlsx>
python code/datacolisa_importer.py reimport --history import_history.json [--refs <ref> ...]
```

Run `python code/datacolisa_importer.py <command> --help` for all options.

**Input data**

- Source files: Excel workbooks (`.xls` or `.xlsx`) in the field format.
- Target file: a `COLISA en cours` workbook (`.xlsx`). Sample workbooks are in `exemples/`.

**Outputs**

- Updated `COLISA en cours` workbooks.
- Collect-Science and COLISA export files.
- Backups: before any write, a workbook is copied as `<name>_avant_uuid_<date>_<time>.xlsx`.
- Import history, kept in the application data folder.

**Build the Windows executable**

- PyInstaller spec: `cd code` then `python -m PyInstaller DATACOLISA.spec`, which produces `code\dist\DATACOLISA.exe`.
- Portable release: run `scripts\windows\LIVRER_VERSION_FINALE.bat`, which builds `code\dist\DATACOLISA_A_NE_PAS_TOUCHER\` with the `data\` and `exports\` folders.

**Troubleshooting**

- Missing package: run `pip install -r code/requirements.txt` again.
- Application does not start: check that `code/datacolisa.log` is not locked and that Python can import PySide6.
- Wrong or missing sample type: check the mappings in `code/config/mappings.py`.

## 6. Team & Development

**Governance**

- Responsible institution: UMR CARRTEL (INRAE / USMB).

**Team members**

Anatole Aubin, Quentin Godeaux.

**Development organisation**

- Methods & tools: desktop application with a Qt interface and a command-line interface sharing the same services.
- Version control: Git / GitHub.
- Documentation: this README and the in-code comments.

## 7. Distribution & Citation

**Reference repository**

- Main URL: https://github.com/Github-Carrtel/DATACOLISA_database_management
- Persistent identifier (DOI): To be completed

**Recommended citation**

Aubin, Anatole, and Quentin Godeaux. (2026). *DATACOLISA* (version 1.4.0). UMR CARRTEL (INRAE / USMB). https://github.com/Github-Carrtel/DATACOLISA_database_management

**Sample data**

The workbooks in `exemples/` are test files for the UUID creation feature. They contain no real collection data beyond the examples described in `exemples/LISEZ-MOI.md`.

## 8. Software Management Plan (SMP)

- SMP manager: To be completed
- Update frequency: At each release, or when the COLISA or Collect-Science formats change.
- Link to Data Management Plan (DMP): To be completed

## 9. Legal & IP

- Authors / Rights holders: Anatole Aubin, Quentin Godeaux.
- Code license: GNU General Public License v3.0 (GPL-3.0). See [LICENSE](LICENSE). Derived works that are distributed must also be released under GPL-3.0.
- Partner logos shown in the About window (CARRTEL, USMB, INRAE, Observatory on LAkes, Ministry) remain the property of their owners and are not covered by the GPL-3.0 license. Their use must be authorised separately.
- Planned opening date: Immediately (repository is public on GitHub).

**About window**

Information shown in the About window (organisation, authors, license, sponsor text, funding, logos) is kept in `code/config/about.py`.

This README follows the structure of the Research Software Management Plan Template, PRESOFT Project V3.2 (CNRS/IN2P3, 2018).
