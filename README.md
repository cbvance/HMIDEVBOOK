# HMIDEVBOOK

HMIDEVBOOK reads the documents of a controls project and writes the HMI Build Workbook.
It takes the Studio 5000 PLC exports, the IO list, the cause and effect matrix and the P&IDs from one folder.
It writes an Excel workbook of screens and devices, an Ignition tag import file, and a screen plan you edit.
It is a portable Windows program: no installer, no Python, no admin rights.
It makes no network calls and reads no gateway backup.

## Download and run

1. Download `HMIDEVBOOK-<version>-win64.zip` from the [Releases](../../releases) page.
2. Unzip it anywhere. Keep the whole folder together.
3. Double-click `HMIDEVBOOK.exe`, pick the folder that holds your project documents, press **Build Workbook**.

The exe is not code signed, so Windows SmartScreen may ask before the first run (More info, Run anyway).

## What goes in the folder

| File | Needed | How it is recognised |
|---|---|---|
| `*.L5X` | **Required.** One Studio 5000 export per controller | file extension |
| IO list `.xlsx` | optional | a sheet with `Instrument Tag` and `P&ID` columns in its first 15 rows |
| C&E `.xlsx` | optional | a sheet with a `FIELD DEVICE` column |
| P&ID `.pdf` | optional | any pdf; a name containing `PID` or `P&ID` wins if there are several |

**The PLC export is required.** Devices come from the controller tags; without an L5X there is nothing to build and the program stops and says so.

## What comes out

A subfolder named `hmi_build` inside your folder:

| File | What it is |
|---|---|
| `<project>_HMI_Build_Workbook.xlsx` | Screen Index, Screen Tags, Equipment Master, P&ID Cross Reference, Trips, Setpoints, IO Modules, Exceptions, Development Tracker, Sources |
| `<project>_ignition_tags.json` | Ignition tag import: one folder per screen, one UDT instance per device |
| `screen_plan.xlsx` | the one file you edit |
| `hmibuild_config.json` | data type to UDT map and other settings |
| `hmidevbook.log` | the log of the last run, with the full error if it stopped |

**UDT definitions must already exist in the gateway before the tag import.** The JSON holds instances only (`AI`, `AO`, `DI`, `DO`, `PIDi`, `MTR`, `MTR E300`, `VFD_753`, `Trip_16`, `Vlv`, `FireDetect`); it does not create the types.

## The screen plan

**Screen grouping is proposed, and the engineer finishes it in `screen_plan.xlsx`.** The first run places every device on a P&ID sheet and proposes one screen per group of related sheets, taken from the drawing titles. That proposal is a first guess. Open `hmi_build\screen_plan.xlsx`: each row is a P&ID sheet; give rows the same Screen Name to put them on one screen, set Area and Tag Folder if you want them, and use the Tag Overrides sheet to move single PLC tags (wildcards such as `ESD_*` work). Save, close Excel, and build again: the program reads your plan and never rewrites it. Delete the file to get a fresh proposal.

## Known limits

- Version 1.0.0 is the first packaged release. The reading and placement logic was scored against one real job from the Linux command line. The Windows exe and the window are exercised only by the automated tests in this repository, on an invented demo plant, on GitHub's Windows runners. Nobody has yet used the window by hand on a real job.
- The tests check that the window is built, runs a build, shows the log and enables its buttons. They do not check how it looks, and they do not click Browse or the three Open buttons.
- Drawing-only P&IDs (no text layer) are read with the bundled Tesseract, about 6 seconds a sheet the first time. OCR of drawings is imperfect; sheet numbers are corrected against the drawing index, but equipment title blocks can be missed. Check the Equipment Master.
- With no P&ID text at all, the workbook is still built: screens are named by P&ID number and the Equipment Master comes from the IO list.
- Only the layouts described above are recognised. An IO list or C&E with other column headings is reported as not found.
- Close the workbook and the screen plan in Excel before building again, or the build stops because it cannot write the file.
- Started with a folder argument the exe has no console: it says nothing on screen. Look at the exit code and `hmi_build\hmidevbook.log`.
- The exe is not code signed.
- PyMuPDF, used to read the pdf, is AGPL or commercially licensed. See `LICENSE.txt` before giving the zip to anyone outside the company.

## Build from source

Windows, Python 3.12:

```
py -m pip install -r requirements.txt pyinstaller
py tests\test_hmidevbook.py
py hmidevbook.py
py hmidevbook.py "C:\path\to\sources"
py hmidevbook.py --version
build_windows.bat
```

`build_windows.bat` runs the tests, freezes `dist\HMIDEVBOOK\HMIDEVBOOK.exe` with PyInstaller (one folder, windowed), copies Tesseract into `dist\HMIDEVBOOK\tesseract` if it is installed (`choco install tesseract`), and writes `dist\HMIDEVBOOK-<version>-win64.zip`. The bare freeze command is:

```
py -m PyInstaller --noconfirm --windowed --name HMIDEVBOOK hmidevbook.py
```

Linux (tests and command line):

```
sudo apt install tesseract-ocr python3-tk
python3 -m pip install -r requirements.txt
python3 tests/test_hmidevbook.py
python3 hmidevbook.py /path/to/sources
```

The test data in `tests/fixtures` is an invented plant written by `tests/make_fixtures.py` (needs `reportlab`). No client or job material belongs in this repository; `.gitignore` blocks the file types.

Release: set `VERSION` in `hmidevbook.py`, commit, then `git tag v<version> && git push origin v<version>`. GitHub Actions builds, tests the exe, publishes the release, then downloads it again on a clean machine and runs it.

## Licence

Proprietary. Copyright 2026 Innovative Control Solutions. See `LICENSE.txt`.
