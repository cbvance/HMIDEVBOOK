# HMIDEVBOOK

HMIDEVBOOK reads the documents of a controls project and writes the HMI Build Workbook.
It takes the Studio 5000 PLC exports, the IO list, the cause and effect matrix and the P&IDs from one folder.
It writes an Excel workbook of screens and devices, an Ignition tag import file, and a screen plan you edit.
It is a portable Windows program: no installer, no Python, no admin rights.
A second tab builds an upgrade / modification workbook: an Ignition gateway backup compared with the new documents.
It makes no network calls.

## Download and run

1. Download `HMIDEVBOOK-<version>-win64.zip` from the [Releases](../../releases) page.
2. Unzip it anywhere. Keep the whole folder together.
3. Double-click `HMIDEVBOOK.exe`, pick the folder that holds your project documents, press **Build Workbook**.

The exe is not code signed, so Windows SmartScreen may ask before the first run (More info, Run anyway).

## What goes in the folder

| File | Needed | How it is recognised |
|---|---|---|
| `*.L5X` | best source; one Studio 5000 export per controller. Without it an IO list is needed | file extension |
| IO list `.xlsx` | optional | a sheet whose heading row matches one of the IO list layouts |
| C&E `.xlsx` | optional | a sheet whose heading row matches one of the C&E layouts |
| IO list `.pdf` | optional | used when there is no `.xlsx` IO list: a pdf whose first pages hold a ruled table with an IO list heading row |
| P&ID `.pdf` | optional | any other pdf; a name containing `PID` or `P&ID` wins if there are several |
| `*.gwbk` | Upgrade / Mod tab only, **required there** | file extension; the newest if there are several |

**The PLC export is the best source, and no longer required.** With an L5X, devices come from the controller tags. Without one, the workbook is built from the IO list, C&E and P&ID: every IO list point becomes one device, its UDT taken from the signal type (AI, AO, DI, DO; `io_udt` in the config file), its topic from the IO list's system column. Motors, valves and PID loops are then not put together from their points, there is no IO Modules sheet, and tag names are the IO list tags with `_` for the dash. Build again when the L5X arrives; the screen plan is kept. With neither an L5X nor an IO list the program stops and says so.

## What comes out

A subfolder named `hmi_build` inside your folder:

| File | What it is |
|---|---|
| `<project>_HMI_Build_Workbook.xlsx` | Screen Index, Screen Tags, Equipment Master, P&ID Cross Reference, Trips, Setpoints, IO Modules, Exceptions, Development Tracker, Sources |
| `<project>_ignition_tags.json` | Ignition tag import: one folder per screen, one UDT instance per device |
| `screen_plan.xlsx` | the one file you edit |
| `hmibuild_config.json` | how this job's documents are laid out; see below |
| `hmidevbook.log` | the log of the last run, with the full error if it stopped |

**UDT definitions must already exist in the gateway before the tag import.** The JSON holds instances only (`AI`, `AO`, `DI`, `DO`, `PIDi`, `MTR`, `MTR E300`, `VFD_753`, `Trip_16`, `Vlv`, `FireDetect`); it does not create the types.

## Upgrade / Mod workbook

For a change to a plant that already has an HMI. Put the Ignition gateway backup (`.gwbk`) in the folder with whatever describes the change (new L5X exports, IO list as `.xlsx` or `.pdf`, C&E, P&IDs), choose the **Upgrade / Mod** tab and press **Build Upgrade Workbook**. Command line: `HMIDEVBOOK.exe <folder> --upgrade`.

It writes `hmi_build\<project>_Upgrade_Workbook.xlsx`. It does not write the HMI Build Workbook, the tag import or the screen plan. Every point is put in one category:

| Category | Meaning |
|---|---|
| New | on the IO list, not in the PLC export or the gateway: PLC and HMI work |
| HMI only | in the PLC export, not in the gateway: add the tag and show it |
| Modify | in both, but the UDT or the topic differs |
| Demo | in the gateway, not in the documents: delete after confirming |
| No change | in both and the same |
| Not compared | a gateway tag whose controller is not in the folder |

Sheets: Summary, IO Changes, HMI Tag Map, HMI Graphics (the work window by window), Gateway Findings (missing UDT definitions, duplicate tags, disabled device connections, window references to tags that do not exist, tags no window shows), Task List, Open Questions, Checkout, then the gateway as found: Gateway Tags, Gateway UDTs, Gateway Windows, Gateway Devices, and Documents.

Yellow cells are yours. They are read back and kept when the workbook is built again; anything typed against a row that no longer exists goes to a sheet named `Carried Over, No Row`.

The backup is only read. Tags, UDT definitions, device connections and window contents are read from it; user records, passwords and connection secrets are not, and nothing from it leaves the PC.

The PLC export is optional here. Without it the IO list alone is compared with the gateway, and HMI only cannot be told from New.

## The screen plan

**Screen grouping is proposed, and the engineer finishes it in `screen_plan.xlsx`.** The first run places every device on a P&ID sheet and proposes one screen per group of related sheets, taken from the drawing titles. That proposal is a first guess. Open `hmi_build\screen_plan.xlsx`: each row is a P&ID sheet; give rows the same Screen Name to put them on one screen, set Area and Tag Folder if you want them, and use the Tag Overrides sheet to move single PLC tags (wildcards such as `ESD_*` work). Save, close Excel, and build again: the program reads your plan and never rewrites it. Delete the file to get a fresh proposal.

## A job with different documents

How a job's documents are laid out is held in `hmi_build\hmibuild_config.json`, written with the built-in settings on the first build. Edit it, save, build again; copy it into the next job's `hmi_build` to reuse it. It holds:

- **PLC program:** `udt_map` (PLC data type to Ignition UDT; only mapped types are devices), `module_map`, `ignore_tags`, `topics`, `limit_members` (which structure members hold range and limits), `trip_suffix`, `udt_roles`, `udt_order`.
- **P&ID numbers:** `pid_regex`, `pid_prefix`, `pid_bare_regex`, `pid_drawing_regex`.
- **IO list:** `io_layouts`, a list of layouts tried in order; each names the headings used for tag, P&ID, description, range, limits and so on, and optionally the sheets to read. Built in: `instrument-tag` and `tag-drawing`.
- **C&E:** `ce_layouts`, a list of layouts tried in order; each names the cause column headings and the rows that hold each effect's tag, P&ID and description. Built in: `field-device` and `tag-number`.

On a job it has not seen, the program works out the device data types from the tag names (assuming the Ignition UDT has the same name as the PLC type) and the drawing numbering from the IO list, says so in the log, and saves both in the config file for you to correct.

The log names the layout used for each document. When a document is not recognised, or no PLC data type is mapped, the log says what was looked for and which setting to change. `USER-GUIDE.txt` describes every setting.

## Known limits

- The reading and placement logic was scored against one real job from the Linux command line. The Windows exe and the window are exercised only by the automated tests in this repository, on an invented demo plant, on GitHub's Windows runners. Nobody has yet used the window by hand on a real job.
- The tests check that the window is built, runs a build, shows the log and enables its buttons. They do not check how it looks, and they do not click Browse or the three Open buttons.
- Drawing-only P&IDs (no text layer) are read with the bundled Tesseract, about 6 seconds a sheet the first time. OCR of drawings is imperfect; sheet numbers are corrected against the drawing index, but equipment title blocks can be missed. Check the Equipment Master.
- With no P&ID text at all, the workbook is still built: screens are named by P&ID number and the Equipment Master comes from the IO list.
- A document is read only if a layout in the config file describes it. Layouts cover a heading row over one row per point (IO list) and one matrix with causes down and effects across (C&E). One C&E sheet is read; vendor package matrices in other forms are not.
- The second built-in layouts and the settings above were added in 1.1.0 and tried on one further real job from the command line; the result was not checked line by line against that job's documents.
- The upgrade workbook was added in 1.2.0. The gateway reader was tried on one real Ignition 8.1 backup (Vision project) from the Linux command line, and the counts looked right; the categories were not checked line by line against that plant. The Ignition 8.3 backup layout is written from its description and has never met a real 8.3 backup. Perspective views are searched for tag paths but only an invented one has been tried.
- Which window shows a tag is found by searching the window for the tag's path or name. A tag shown only through an indirect binding (a path built at run time) is listed as not shown. The folder and window suggested for a new tag are those its drawing or loop neighbours use today; they are a suggestion.
- A tag is matched between PLC, IO list and gateway by name. A renamed tag appears as one Demo and one New or HMI only.
- An IO list as a pdf is read only when it is a table with ruled lines or clear columns and a text layer. A scanned IO list is not read.
- The build without an L5X was added in 1.2.1 and tried on the demo plant and on one real job's IO list and P&IDs from the Linux command line; the result was not checked line by line.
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
