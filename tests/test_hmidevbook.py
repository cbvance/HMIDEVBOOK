"""Self-test. Plain asserts, no pytest needed.

  python tests/test_hmidevbook.py                 everything, from source
  python tests/test_hmidevbook.py --exe <path>    drive a built HMIDEVBOOK.exe instead

All data comes from tests/fixtures (an invented plant, see make_fixtures.py).
Set HMIDEVBOOK_REQUIRE_GUI=1 to fail instead of skipping when no window can
be opened (Windows always requires it).
"""
import hashlib
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
sys.path.insert(0, HERE)

import hmidevbook as h              # noqa: E402
import make_fixtures as fx          # noqa: E402

FIXTURES = os.path.join(HERE, "fixtures")
SHEETS = ["Screen Index", "Screen Tags", "Equipment Master", "P&ID Cross Reference", "Trips", "Setpoints",
          "IO Modules", "Exceptions", "Development Tracker", "Sources"]
QUIET = lambda s: None


def fixture_copy(td):
    d = os.path.join(td, "Demo Plant sources")      # a space in the path, as real folders have
    shutil.copytree(FIXTURES, d, ignore=shutil.ignore_patterns("hmi_build", "*.ocr.json"))
    return d


def table(ws):
    rows = list(ws.iter_rows(values_only=True))
    return [dict(zip(rows[0], r)) for r in rows[1:]]


def digest(path):
    with open(path, "rb") as f:
        return hashlib.sha256(f.read()).hexdigest()


# --------------------------------------------------------------------------
def test_units():
    cfg = h.DEFAULT_CONFIG
    assert h.expand_tags("XA-5125 & XA-5126") == ["XA5125", "XA5126"]
    assert h.expand_tags("XY-5120 A-D")[:4] == ["XY5120A", "XY5120B", "XY5120C", "XY5120D"]
    assert h.expand_tags("P-7020/21") == ["P7020", "P7021"]
    assert h.expand_tags("P-5125 / 5126") == ["P5125", "P5126"]
    assert h.expand_tags("XC-5000 \n(SOV-5000)") == ["XC5000", "SOV5000"]
    assert h.expand_tags("LIT 5140 A") == ["LIT5140A"]
    assert h.expand_tags("TE - 5340E/F")[:2] == ["TE5340E", "TE5340F"]
    assert h.pid_of("DEMO-DW-PD106A", cfg) == "PD106A"
    assert h.pid_of("106A", cfg) == "PD106A"
    assert h.pid_of("108/111", cfg) == "PD108"
    assert h.pid_of(None, cfg) == ""
    assert h.split_tag("FIC5170B1") == ("FIC", "5170", "B1")
    assert h.nice("ESD, FIRE & GAS DETECTION") == "ESD Fire and Gas Detection"
    assert h.camel("Fuel Gas and Flare") == "FuelGasAndFlare"

    # sheet numbering survives bad title block reads
    def page(no, title_idx=None):
        return {"lines": [[0.89, 0.947, 0.95, 0.954, no]] + (title_idx or [])}
    names = ["PD100", "PD101", "PD112", "PD113", "PD114", "PD115", "PD132", "PD133", "PD134", "PD135"]
    index = []
    for i, n in enumerate(names):
        index += [[0.1, 0.1 + i * 0.02, 0.2, 0.11 + i * 0.02, "DEMO-DW-" + n],
                  [0.25, 0.1 + i * 0.02, 0.5, 0.11 + i * 0.02, "TITLE " + n]]
    reads = list(names)
    reads[3], reads[7] = "PD115", "PD135"       # 113 read as 115, 133 read as 135
    pages = [page("DEMO-DW-" + r, index if i == 1 else None) for i, r in enumerate(reads)]
    sheets, eq = h.parse_pid(pages, cfg, h.Log(QUIET))
    got = {v["page"]: k for k, v in sheets.items() if v["page"]}
    assert [got.get(i) for i in range(1, 11)] == names, got


def test_version():
    assert h.VERSION.count(".") == 2, h.VERSION
    r = subprocess.run([sys.executable, os.path.join(os.path.dirname(HERE), "hmidevbook.py"), "--version"],
                       capture_output=True, text=True)
    assert r.returncode == 0 and r.stdout.strip() == f"HMIDEVBOOK {h.VERSION}", (r.stdout, r.stderr)


def check_outputs(folder, expect_pid=True):
    """The checks on a finished build of the fixture folder. Used on a build
    from source and on what the exe wrote."""
    import openpyxl
    out = os.path.join(folder, "hmi_build")
    xl = os.path.join(out, "DEMO_HMI_Build_Workbook.xlsx")
    tj = os.path.join(out, "DEMO_ignition_tags.json")
    plan = os.path.join(out, "screen_plan.xlsx")
    for p in (xl, tj, plan):
        assert os.path.isfile(p), f"missing output: {p}"
    wb = openpyxl.load_workbook(xl)
    assert wb.sheetnames == SHEETS, wb.sheetnames

    tags = {r["PLC Tag"]: r for r in table(wb["Screen Tags"])}
    udt_map = h.DEFAULT_CONFIG["udt_map"]
    for ctrl, name, dt, desc, limits, pid in fx.DEVICES:
        assert name in tags, f"{name} is not on Screen Tags"
        r = tags[name]
        assert r["UDT"] == udt_map[dt], (name, r["UDT"])
        assert r["Topic"] == f"[{ctrl.split('_')[-1]}]", (name, r["Topic"])
        if expect_pid:
            assert (r["P&ID"] or "") == pid, (name, r["P&ID"], pid)
    assert len(tags) == len(fx.DEVICES), sorted(set(tags) - {d[1] for d in fx.DEVICES})
    for t in [x[1] for x in fx.OTHER_TAGS] + [fx.PROGRAM_TAG[1]]:
        assert t not in tags, f"{t} must not be a device"
    placed = [r for r in tags.values() if r["Screen ID"]]
    assert len(placed) >= 0.9 * len(tags), f"only {len(placed)} of {len(tags)} placed"
    assert all(r["Tag Path"] == f"[default]{r['Tag Folder']}/{r['PLC Tag']}" for r in placed)

    index = table(wb["Screen Index"])
    folders = {r["Tag Folder"]: r for r in index if r["Devices"]}
    with open(tj, encoding="utf8") as f:
        doc = json.load(f)
    assert {t["name"] for t in doc["tags"]} == set(folders), (doc["tags"], set(folders))
    n = 0
    for folder_tag in doc["tags"]:
        assert folder_tag["tagType"] == "Folder"
        assert len(folder_tag["tags"]) == folders[folder_tag["name"]]["Devices"]
        for t in folder_tag["tags"]:
            n += 1
            r = tags[t["name"]]
            assert r["Tag Folder"] == folder_tag["name"]
            assert t["tagType"] == "UdtInstance" and t["typeId"] == r["UDT"]
            assert t["parameters"]["Topic"]["value"] == r["Topic"]
    assert n == len(placed)

    assert [r["PLC Tag"] for r in table(wb["IO Modules"])] == ["Rack1_Slot3", "Rack1_Slot2"]
    exc = {(r["Item"], r["Tag"]) for r in table(wb["Exceptions"])}
    assert (("PLC device not placed", "ZZ_9901") in exc) == (not tags["ZZ_9901"]["Screen ID"])
    assert ("PLC data type not mapped to a UDT", "DemoSequence") in exc
    built_by = [r for r in table(wb["Sources"]) if r["Source"] == "Built by"]
    assert built_by and built_by[0]["File"] == f"HMIDEVBOOK {h.VERSION}", built_by
    wb.close()
    return tags


def test_end_to_end():
    import openpyxl
    with tempfile.TemporaryDirectory() as td:
        d = fixture_copy(td)
        log1 = []
        r = h.build(d, h.Log(log1.append))
        assert log1[0] == f"HMIDEVBOOK {h.VERSION}", log1[0]
        assert any("3 sheets identified" in s and "3 equipment title blocks" in s for s in log1), log1
        assert any(s.startswith("Screen plan written") for s in log1)
        assert os.path.basename(r["workbook"]) == "DEMO_HMI_Build_Workbook.xlsx"
        tags = check_outputs(d)
        assert tags["TT_5103"]["Placed By"] == "IO list (alias)"
        assert tags["P_5101"]["Screen Name"] == tags["PIT_5101"]["Screen Name"] == "Feed Separator"
        wb = openpyxl.load_workbook(r["workbook"])
        eq = {x["Tag"]: x for x in table(wb["Equipment Master"])}
        assert eq["P-5101"]["PLC Tag"] == "P_5101" and eq["P-5101"]["HP/kW"] == "25 HP", eq
        assert eq["V-5100"]["Description"] == "Feed Separator"
        trips = table(wb["Trips"])
        assert len(trips) == sum(1 for c in fx.CE_CAUSES if len(c) > 1 for a in c[6] if a)
        assert {x["PLC Trip Tag"] for x in trips if x["Effect Tag"] == "P-5101"} == {"P5101_Trip1"}
        sp = {x["PLC Tag"]: x for x in table(wb["Setpoints"])}
        assert sp["TT_5402"]["Check"] == "range differs" and sp["PIT_5107"]["C&E Criteria"] == "HH > 275 PSIG"
        wb.close()

        # second run: the screen plan is read, not rewritten
        before = digest(r["plan_path"])
        log2 = []
        h.build(d, h.Log(log2.append))
        assert any(s.startswith("Screen plan read") for s in log2), log2
        assert not any(s.startswith("Screen plan written") for s in log2)
        assert digest(r["plan_path"]) == before
        check_outputs(d)

        # and what the engineer changes in it is what gets built
        wb = openpyxl.load_workbook(r["plan_path"])
        ws = wb["Screen Plan"]
        for row in ws.iter_rows(min_row=2):
            if row[0].value == "PD103":
                row[2].value, row[4].value = "Tank Farm", ""
        wb["Tag Overrides"].append(["ZZ_*", "Tank Farm"])
        wb.save(r["plan_path"])
        wb.close()
        edited = digest(r["plan_path"])
        h.build(d, h.Log(QUIET))
        assert digest(r["plan_path"]) == edited
        tags = check_outputs(d, expect_pid=False)
        assert tags["LIT_5302"]["Screen Name"] == "Tank Farm" and tags["LIT_5302"]["Tag Folder"] == "TankFarm"
        assert tags["ZZ_9901"]["Screen Name"] == "Tank Farm"
    assert not os.path.exists(os.path.join(FIXTURES, "hmi_build")), "the test wrote into tests/fixtures"


def test_run_and_log_file():
    with tempfile.TemporaryDirectory() as td:
        d = fixture_copy(td)
        seen = []
        r = h.run(d, seen.append)
        assert r and seen[-1] == "Done.", seen[-3:]
        with open(os.path.join(d, "hmi_build", h.LOG_NAME), encoding="utf8") as f:
            text = f.read()
        assert f"HMIDEVBOOK {h.VERSION}" in text and "Done." in text and "Traceback" not in text

        empty = os.path.join(td, "empty")
        os.makedirs(empty)
        seen = []
        assert h.run(empty, seen.append) is None
        assert seen[-1].startswith("STOPPED: No .L5X file found"), seen
        assert not any("Traceback" in s for s in seen)           # the window shows one plain line
        with open(os.path.join(empty, "hmi_build", h.LOG_NAME), encoding="utf8") as f:
            text = f.read()
        assert "STOPPED: No .L5X" in text and "Traceback (most recent call last)" in text, text

        # an unexpected error is caught the same way
        with open(os.path.join(empty, "BROKEN.L5X"), "w") as f:
            f.write("<RSLogix5000Content><Controller")
        seen = []
        assert h.run(empty, seen.append) is None and seen[-1].startswith("STOPPED: "), seen

        missing = os.path.join(td, "not there")
        seen = []
        assert h.run(missing, seen.append) is None and seen[-1].startswith("STOPPED: Folder not found"), seen
        assert not os.path.exists(missing), "a missing folder must not be created"
        assert h.main([empty]) == 1 and h.main([d]) == 0

    assert h.sources_line("").startswith("Pick the folder")
    line = h.sources_line(FIXTURES)
    for part in ("2 L5X", "IO list (Demo_Plant_IO_List.xlsx)", "C&E (Demo_Plant_CE.xlsx)", "P&ID (Demo_Plant_PID.pdf)"):
        assert part in line, line


def test_other_schema():
    """The same plant in another company's layouts, described by the config file alone."""
    import openpyxl
    with tempfile.TemporaryDirectory() as td:
        d = os.path.join(td, "alt")
        os.makedirs(d)
        fx.make_alt(d)
        line = h.sources_line(d)
        assert "IO list (Demo IO.xlsx)" in line and "C&E (Demo Cause Effect.xlsx)" in line, line
        seen = []
        r = h.run(d, seen.append)
        assert r, seen
        said = "\n".join(seen)
        assert "[CONTROLLER IO, SAFETY IO]" in said and "(layout: tag-drawing)" in said, said
        assert f"{sum(1 for c in fx.CE_CAUSES if len(c) > 1)} causes, {len(fx.CE_EFFECTS)} effects  (layout: tag-number)" in said
        wb = openpyxl.load_workbook(r["workbook"])
        tags = {x["PLC Tag"]: x for x in table(wb["Screen Tags"])}
        assert len(tags) == len(fx.DEVICES)
        for ctrl, name, dt, desc, limits, pid in fx.DEVICES:
            x = tags[fx.ALT_RENAME.get(name, name)]
            assert x["UDT"] == fx.ALT_CONFIG["udt_map"][fx.ALT_TYPES[dt]], (name, x["UDT"])
        t = tags["PIT_5101"]
        assert (t["P&ID"], t["Units"], t["EU Min"], t["EU Max"], t["LL"], t["HH"]) == ("101", "PSIG", 0, 300, 20, 270), t
        assert tags["TT_5103"]["Placed By"] == "IO list (alias)"
        assert tags["LSHH_5105"]["P&ID"] == "101" and tags["P_5303"]["P&ID"] == "103"
        index = table(wb["Screen Index"])
        assert "Analog In" in index[0] and "Interlock" in index[0], list(index[0])
        trips = table(wb["Trips"])
        assert len(trips) == sum(1 for c in fx.CE_CAUSES if len(c) > 1 for a in c[6] if a)
        assert {x["PLC Trip Tag"] for x in trips if x["Effect Tag"] == "P-5101"} == {"P_5101_FO"}, trips[0]
        assert any(x["Cause Tag"] == "PIT-5107" and x["Criterion"] == "HH > 275 PSIG" and x["P&ID"] == "102"
                   for x in trips), trips[0]
        sp = {x["PLC Tag"]: x for x in table(wb["Setpoints"])}
        assert sp["PIT_5101"]["HH (PLC)"] == 270 and sp["PIT_5101"]["HH (IO list)"] == 270, sp["PIT_5101"]
        assert sp["PIT_5107"]["HH (IO list)"] == 275            # from the second IO sheet
        assert sp["TT_5402"]["Check"] == "range differs"
        wb.close()

        # naming sheets limits the IO list to them
        cfgp = os.path.join(d, "hmi_build", "hmibuild_config.json")
        with open(cfgp, encoding="utf8") as f:
            cfg = json.load(f)
        lay = [dict(l) for l in h.DEFAULT_CONFIG["io_layouts"]]
        lay[1]["sheets"] = ["Safety IO"]
        cfg["io_layouts"] = lay
        with open(cfgp, "w", encoding="utf8") as f:
            json.dump(cfg, f)
        seen = []
        r = h.run(d, seen.append)
        n_scs = sum(1 for x in fx.IO_ROWS if x[4] == "SCS")
        assert r and any("[SAFETY IO]" in x and f"{n_scs} IO list points" in x for x in seen), seen
        assert next(x for x in r["devices"] if x["name"] == "PIT_5101")["rec"] is None

        # a job nothing is set up for: device types and drawing numbering are worked out
        os.remove(cfgp)
        seen = []
        r = h.run(d, seen.append)
        assert r, seen
        said = "\n".join(seen)
        assert "worked out from the tag names" in said and "pattern was" in said, said
        assert "[CONTROLLER IO, SAFETY IO]" in said, said
        got = {x["name"]: x for x in r["devices"]}
        on_io = {x[0] for x in fx.IO_ROWS}
        for ctrl, name, dt, desc, limits, pid in fx.DEVICES:
            x = got[fx.ALT_RENAME.get(name, name)]
            assert x["udt"] == fx.ALT_TYPES[dt], (name, x["udt"])
            if name.replace("_", "-") in on_io:     # this layout has no equipment column to place the rest by
                assert x["pid"] == pid[2:], (name, x["pid"], pid)
        assert len(got) == len(fx.DEVICES), sorted(set(got) - {fx.ALT_RENAME.get(x[1], x[1]) for x in fx.DEVICES})
        assert sum(1 for x in got.values() if x["screen"]) >= 0.9 * len(got)
        wb = openpyxl.load_workbook(r["workbook"])
        trips = table(wb["Trips"])
        assert {x["PLC Trip Tag"] for x in trips if x["Effect Tag"] == "P-5101"} == {"P_5101_FO"}, trips[0]
        assert len(table(wb["Setpoints"])) >= 14
        wb.close()
        with open(cfgp, encoding="utf8") as f:
            saved = json.load(f)
        assert saved["udt_map"]["AnalogInput"] == "AnalogInput" and saved["pid_prefix"] == "", saved["udt_map"]
        seen = []                       # the saved settings are then simply used
        assert h.run(d, seen.append) and "worked out" not in "\n".join(seen)
        with open(cfgp, "w") as f:
            f.write("{ not json")
        seen = []
        assert h.run(d, seen.append) is None and "not valid JSON" in seen[-1], seen
        # and a sheet in no known layout is reported, with what was looked for
        os.remove(cfgp)
        wb = openpyxl.load_workbook(os.path.join(d, "Demo IO.xlsx"))
        for ws in wb.worksheets:
            for c in ws[3]:
                c.value = "POINT" if c.value == "TAG" else c.value
        wb.save(os.path.join(d, "Demo IO.xlsx"))
        wb.close()
        seen = []
        h.run(d, seen.append)
        said = "\n".join(seen)
        assert "no IO list found" in said and "'TAG' + 'DRAWING NAME'" in said and "Demo IO.xlsx" in said, said


def drawing_only_copy(td):
    """The fixture folder with the P&ID turned into pictures: no text layer."""
    import pymupdf
    d = fixture_copy(td)
    pdf = os.path.join(d, "Demo_Plant_PID.pdf")
    src, dst = pymupdf.open(pdf), pymupdf.open()
    for page in src:
        pix = page.get_pixmap(dpi=150, colorspace=pymupdf.csGRAY)
        new = dst.new_page(width=page.rect.width, height=page.rect.height)
        new.insert_image(new.rect, pixmap=pix)
    src.close()
    os.remove(pdf)
    dst.save(pdf)
    dst.close()
    return d, pdf


def test_drawing_only_pid():
    with tempfile.TemporaryDirectory() as td:
        d, pdf = drawing_only_copy(td)
        # Tesseract missing (or switched off): said in plain words, build still completes
        real = h.find_tesseract
        h.find_tesseract = lambda: None
        try:
            seen = []
            assert h.run(d, seen.append) is not None, seen
        finally:
            h.find_tesseract = real
        said = " ".join(x.strip() for x in seen)
        assert "Tesseract text reader was not found on this computer" in said, seen
        assert seen[-1] == "Done."
        check_outputs(d, expect_pid=False)
        if not h.find_tesseract():
            return "no Tesseract on this machine: the OCR read itself was not run"
        seen = []
        assert h.run(d, seen.append) is not None, seen
        assert any("reading it with Tesseract" in s for s in seen), seen
        assert not any("could not read" in s for s in seen), seen
        assert os.path.isfile(pdf + ".ocr.json"), seen
        with open(pdf + ".ocr.json", encoding="utf8") as f:
            pages = json.load(f)
        text = " ".join(l[4] for p in pages for l in p["lines"]).upper()
        assert len(pages) == 3 and "SEPARATOR" in text, text[:300]
        check_outputs(d, expect_pid=False)


def test_window():
    must = os.name == "nt" or os.environ.get("HMIDEVBOOK_REQUIRE_GUI") == "1"
    try:
        import tkinter
        root, ui = h.make_window()
    except Exception as e:              # no tkinter, or no display
        if must:
            raise
        return f"no window could be opened here ({e})"

    def pump(cond, secs):
        end = time.time() + secs
        while time.time() < end:
            root.update()
            if cond():
                return True
            time.sleep(0.02)
        return False
    text = lambda: ui["log"].get("1.0", "end")
    opens = ("open_workbook", "open_plan", "open_output")
    try:
        assert root.title() == f"HMIDEVBOOK {h.VERSION}"
        root.update()
        assert str(ui["build"]["state"]) == "normal"
        assert all(str(ui[k]["state"]) == "disabled" for k in opens)
        with tempfile.TemporaryDirectory() as td:
            d = fixture_copy(td)
            ui["folder"].set(d)
            assert pump(lambda: "2 L5X" in ui["found"]["text"], 10), ui["found"]["text"]
            assert "Demo_Plant_PID.pdf" in ui["found"]["text"]
            ui["build"].invoke()
            assert str(ui["build"]["state"]) == "disabled"
            assert pump(lambda: not ui["state"]["busy"], 120), text()
            assert pump(lambda: "Done." in text(), 5), text()
            assert f"HMIDEVBOOK {h.VERSION}" in text() and "STOPPED" not in text()
            assert all(str(ui[k]["state"]) == "normal" for k in opens + ("build",))
            check_outputs(d)

            empty = os.path.join(td, "empty")
            os.makedirs(empty)
            ui["folder"].set(empty)
            ui["build"].invoke()
            assert pump(lambda: not ui["state"]["busy"], 60)
            assert pump(lambda: "STOPPED: No .L5X" in text(), 5), text()
            assert "Traceback" not in text()
            assert "no L5X (required)" in ui["found"]["text"]
            assert str(ui["open_workbook"]["state"]) == "disabled"
            assert str(ui["open_output"]["state"]) == "normal"
            with open(os.path.join(empty, "hmi_build", h.LOG_NAME), encoding="utf8") as f:
                assert "Traceback" in f.read()
    finally:
        root.destroy()


# --------------------------------------------------------------------------
def exe_tests(exe):
    """Drives a built exe the way a person without Python would: a folder in,
    files out. The exe is --windowed, so the exit code and the log file are
    the only things it can say."""
    exe = os.path.abspath(exe)
    assert os.path.isfile(exe), exe
    bundled = os.path.join(os.path.dirname(exe), "tesseract", "tesseract.exe")
    env = dict(os.environ)
    # keep any other Tesseract off PATH so the run shows what the bundle alone does
    env["PATH"] = os.pathsep.join(p for p in env.get("PATH", "").split(os.pathsep)
                                  if not os.path.exists(os.path.join(p, "tesseract.exe"))
                                  and not os.path.exists(os.path.join(p, "tesseract")))
    env.pop("TESSDATA_PREFIX", None)

    def go(folder):
        r = subprocess.run([exe, folder], env=env, timeout=900, stdin=subprocess.DEVNULL)
        logp = os.path.join(folder, "hmi_build", h.LOG_NAME)
        text = ""
        if os.path.isfile(logp):
            with open(logp, encoding="utf8") as f:
                text = f.read()
        return r.returncode, text
    with tempfile.TemporaryDirectory() as td:
        d = fixture_copy(td)
        rc, text = go(d)
        print(text)
        assert rc == 0, f"exit code {rc}"
        assert "3 sheets identified" in text and "Done." in text, "P&ID was not read by the exe"
        check_outputs(d)
        print("ok   exe built the fixture workbook, tags JSON and screen plan")

        empty = os.path.join(td, "empty")
        os.makedirs(empty)
        rc, text = go(empty)
        assert rc != 0, "exit code must be non-zero when the build stops"
        assert "STOPPED: No .L5X" in text and "Traceback" in text, text
        print("ok   exe exits non-zero and writes the log when it stops")

    with tempfile.TemporaryDirectory() as td:
        d, pdf = drawing_only_copy(td)
        rc, text = go(d)
        print(text)
        assert rc == 0, f"exit code {rc}"
        check_outputs(d, expect_pid=False)
        if os.path.isfile(bundled):
            assert "reading it with Tesseract" in text and os.path.dirname(bundled).lower() in text.lower(), \
                "the bundled Tesseract was not the one used"
            assert "could not read" not in text
            assert os.path.isfile(pdf + ".ocr.json"), "Tesseract read no text"
            with open(pdf + ".ocr.json", encoding="utf8") as f:
                words = " ".join(l[4] for p in json.load(f) for l in p["lines"]).upper()
            assert "SEPARATOR" in words, words[:300]
            print("ok   exe read a drawing-only P&ID with the bundled Tesseract")
        else:
            print("note no tesseract folder beside the exe: bundled OCR not tested")
    print("exe tests passed")


def main(argv):
    if "--exe" in argv:
        return exe_tests(argv[argv.index("--exe") + 1])
    for t in (test_units, test_version, test_end_to_end, test_other_schema, test_run_and_log_file, test_drawing_only_pid,
              test_window):
        note = t()
        print(f"{'skip' if note else 'ok  '} {t.__name__}" + (f": {note}" if note else ""))
    print("all tests passed")


if __name__ == "__main__":
    main(sys.argv[1:])
