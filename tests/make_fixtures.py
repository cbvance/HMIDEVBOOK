#!/usr/bin/env python3
"""
Generates the test fixtures: a small invented plant.

Everything here is made up. "Demo Plant" does not exist; the tag numbers,
drawing numbers and descriptions belong to no job. Nothing in this file or in
tests/fixtures may ever be replaced with real project material.

Run:  python tests/make_fixtures.py        (needs openpyxl and reportlab)

Writes into tests/fixtures/:
  DEMO_PCS.L5X, DEMO_SCS.L5X     two controller exports
  Demo_Plant_IO_List.xlsx        IO list, header on row 5
  Demo_Plant_CE.xlsx             cause and effect matrix
  Demo_Plant_PID.pdf             three sheets, with a text layer

The tables below are also what the tests check the workbook against.
"""
import os
from xml.sax.saxutils import escape, quoteattr

HERE = os.path.dirname(os.path.abspath(__file__))
FIXTURES = os.path.join(HERE, "fixtures")
DRAWING = "DEMO-DW-"            # drawing numbers look like DEMO-DW-PD101

# The drawing index. Only PD100, PD101 and PD102 are sheets in the pdf.
SHEETS = [
    ("PD100", "DRAWING INDEX"),
    ("PD101", "FEED SEPARATOR"),
    ("PD102", "FEED SEPARATOR PUMPS"),
    ("PD103", "PRODUCT STORAGE TANK"),
    ("PD104", "COOLING WATER SYSTEM"),
    ("PD105", "INSTRUMENT AIR PACKAGE"),
    ("PD106", "FLARE KNOCKOUT DRUM"),
    ("PD107", "ESD, FIRE & GAS DETECTION"),
    ("PD108", "CHEMICAL INJECTION"),
    ("PD109", "UTILITY WATER"),
    ("PD110", "LEGEND AND SYMBOLS"),
]

# Devices: controller, PLC tag, PLC data type, PLC description,
#          (EUMin, EUMax, LL, L, H, HH) for AI else None, P&ID the test expects ("" = not placed)
DEVICES = [
    ("DEMO_PCS", "PIT_5101", "AI", "Feed Separator Pressure", (0, 300, 20, 40, 240, 270), "PD101"),
    ("DEMO_PCS", "LIT_5102", "AI", "Feed Separator Level", (0, 100, 10, 20, 80, 90), "PD101"),
    ("DEMO_PCS", "TT_5103", "AI", "Feed Separator Temperature", (0, 250, 0, 40, 200, 225), "PD101"),
    ("DEMO_PCS", "LIC_5102", "PIDi", "Feed Separator Level Control", None, "PD101"),
    ("DEMO_PCS", "LV_5102", "AO", "Feed Separator Level Valve", None, "PD101"),
    ("DEMO_PCS", "XV_5104", "Vlv", "Feed Separator Inlet Valve", None, "PD101"),
    ("DEMO_PCS", "LSHH_5105", "DI", "Feed Separator Level High High", None, "PD101"),
    ("DEMO_PCS", "FIT_5110", "AI", "Feed Pump Discharge Flow", (0, 500, 0, 50, 450, 480), "PD102"),
    ("DEMO_PCS", "P_5101", "MTR", "Feed Pump A", None, "PD102"),
    ("DEMO_PCS", "P_5102", "MTR_E300", "Feed Pump B", None, "PD102"),
    ("DEMO_PCS", "PIT_5301", "AI", "Product Tank Pressure", (0, 15, 0, 1, 10, 12), "PD103"),
    ("DEMO_PCS", "LIT_5302", "AI", "Product Tank Level", (0, 32, 2, 4, 26, 28), "PD103"),
    ("DEMO_PCS", "P_5303", "VFD_753", "Product Transfer Pump", None, "PD103"),
    ("DEMO_PCS", "XL_5306", "DOut", "Product Tank High Level Beacon", None, "PD103"),
    ("DEMO_PCS", "FIT_5401", "AI", "Cooling Water Flow", (0, 800, 0, 100, 700, 760), "PD104"),
    ("DEMO_PCS", "FIC_5401", "PIDi", "Cooling Water Flow Control", None, "PD104"),
    ("DEMO_PCS", "FV_5401", "AO", "Cooling Water Flow Valve", None, "PD104"),
    ("DEMO_PCS", "TT_5402", "AI", "Cooling Water Return Temperature", (0, 200, 0, 40, 130, 150), "PD104"),
    ("DEMO_PCS", "P_5403", "MTR", "Cooling Water Pump", None, "PD104"),
    ("DEMO_PCS", "PIT_5501", "AI", "Instrument Air Header Pressure", (0, 150, 60, 80, 125, 135), "PD105"),
    ("DEMO_PCS", "PDIT_5502", "AI", "Instrument Air Filter Differential Pressure", (0, 25, 0, 0, 10, 15), "PD105"),
    ("DEMO_PCS", "ZZ_9901", "DI", "Unassigned Input", None, ""),
    ("DEMO_SCS", "PIT_5107", "AI", "Feed Separator Pressure Trip Transmitter", (0, 300, 0, 0, 250, 275), "PD101"),
    ("DEMO_SCS", "LSLL_5108", "DI", "Feed Separator Level Low Low", None, "PD101"),
    ("DEMO_SCS", "SDV_5109", "Vlv", "Feed Separator Inlet Shutdown Valve", None, "PD101"),
    ("DEMO_SCS", "P5101_Trip1", "Trip_16", "Feed Pump A Trips", None, "PD102"),
    ("DEMO_SCS", "SDV5109_Trip1", "Trip_16", "Feed Separator Inlet Shutdown Valve Trips", None, "PD101"),
    ("DEMO_SCS", "PIT_5601", "AI", "Flare Knockout Drum Pressure", (0, 50, 0, 0, 30, 40), "PD106"),
    ("DEMO_SCS", "LIT_5602", "AI", "Flare Knockout Drum Level", (0, 100, 0, 10, 70, 85), "PD106"),
    ("DEMO_SCS", "GD_5701", "AI", "Process Area Gas Detector", (0, 100, 0, 0, 20, 40), "PD107"),
    ("DEMO_SCS", "FD_5702", "DI", "Process Area Flame Detector", None, "PD107"),
    ("DEMO_SCS", "HS_5703", "DI", "ESD Pushbutton Control Room", None, "PD107"),
    ("DEMO_SCS", "XA_5704", "DOut", "ESD Horn", None, "PD107"),
]

# Controller tags that must NOT come out as devices: (controller, name, data type, description)
OTHER_TAGS = [
    ("DEMO_PCS", "AI_01", "AI", "Test tag"),                    # ignored: test tag name
    ("DEMO_PCS", "Help_Text", "STRING", "Operator help text"),  # ignored: help tag
    ("DEMO_PCS", "Sys_Heartbeat", "DINT", "Heartbeat counter"),
    ("DEMO_PCS", "Rack1_Slot3", "AI_MOD_8", "Rack 1 Slot 3 analog input module"),   # IO module
    ("DEMO_PCS", "Seq_Feed", "DemoSequence", "Feed sequence"),  # a type with no UDT: Exceptions
    ("DEMO_SCS", "Rack1_Slot2", "DI_MOD_16", "Rack 1 Slot 2 discrete input module"),
    ("DEMO_SCS", "First_Scan", "BOOL", "First scan bit"),
]
# A program-scope tag with a device type. Only controller tags are devices.
PROGRAM_TAG = ("DEMO_PCS", "Local_Scratch", "AI", "Program scope tag, not a device")

# IO list rows: Instrument Tag, Description, P&ID, Equipment, Control System, I/O Type,
#               EU Min, EU Max, EU Units, LL, L, H, HH
N = None
IO_ROWS = [
    ("PIT-5101", "FEED SEPARATOR PRESSURE", "PD101", "V-5100", "PCS", "AI", 0, 300, "PSIG", 20, 40, 240, 270),
    ("LIT-5102", "FEED SEPARATOR LEVEL", "PD101", "V-5100", "PCS", "AI", 0, 100, "%", 10, 20, 80, 90),
    ("TE-5103", "FEED SEPARATOR TEMPERATURE", "PD101", "V-5100", "PCS", "AI", 0, 250, "DEGF", 0, 40, 200, 225),
    ("LV-5102", "FEED SEPARATOR LEVEL VALVE", "PD101", "V-5100", "PCS", "AO", 0, 100, "%", N, N, N, N),
    ("XV-5104", "FEED SEPARATOR INLET VALVE", "PD101", "V-5100", "PCS", "DO", N, N, "", N, N, N, N),
    ("ZSO-5104", "FEED SEPARATOR INLET VALVE OPEN", "PD101", "V-5100", "PCS", "DI", N, N, "", N, N, N, N),
    ("ZSC-5104", "FEED SEPARATOR INLET VALVE CLOSED", "PD101", "V-5100", "PCS", "DI", N, N, "", N, N, N, N),
    ("LSHH-5105", "FEED SEPARATOR LEVEL HIGH HIGH", "PD101", "V-5100", "PCS", "DI", N, N, "", N, N, N, N),
    ("PIT-5107", "FEED SEPARATOR PRESSURE TRIP", "PD101", "V-5100", "SCS", "AI", 0, 300, "PSIG", N, N, 250, 275),
    ("LSLL-5108", "FEED SEPARATOR LEVEL LOW LOW", "PD101", "V-5100", "SCS", "DI", N, N, "", N, N, N, N),
    ("SDV-5109", "FEED SEPARATOR INLET SHUTDOWN VALVE", "PD101", "V-5100", "SCS", "DO", N, N, "", N, N, N, N),
    ("SPARE", "", "", "", "PCS", "AI", N, N, "", N, N, N, N),
    ("FIT-5110", "FEED PUMP DISCHARGE FLOW", "PD102", "P-5101/5102", "PCS", "AI", 0, 500, "GPM", 0, 50, 450, 480),
    ("XS-5101", "FEED PUMP A RUNNING", "PD102", "P-5101", "PCS", "DI", N, N, "", N, N, N, N),
    ("HS-5101", "FEED PUMP A START", "PD102", "P-5101", "PCS", "DO", N, N, "", N, N, N, N),
    ("XS-5102", "FEED PUMP B RUNNING", "PD102", "P-5102", "PCS", "DI", N, N, "", N, N, N, N),
    ("PIT-5301", "PRODUCT TANK PRESSURE", "PD103", "TK-5300", "PCS", "AI", 0, 15, "PSIG", 0, 1, 10, 12),
    ("LIT-5302", "PRODUCT TANK LEVEL", "PD103", "TK-5300", "PCS", "AI", 0, 32, "FT", 2, 4, 26, 28),
    ("SIC-5303", "PRODUCT TRANSFER PUMP SPEED", "PD103", "P-5303", "PCS", "AO", 0, 100, "%", N, N, N, N),
    ("XL-5306", "PRODUCT TANK HIGH LEVEL BEACON", "PD103", "TK-5300", "PCS", "DO", N, N, "", N, N, N, N),
    ("FIT-5401", "COOLING WATER FLOW", "PD104", "P-5403", "PCS", "AI", 0, 800, "GPM", 0, 100, 700, 760),
    ("FV-5401", "COOLING WATER FLOW VALVE", "PD104", "", "PCS", "AO", 0, 100, "%", N, N, N, N),
    ("TT-5402", "COOLING WATER RETURN TEMPERATURE", "PD104", "", "PCS", "AI", 0, 250, "DEGF", 0, 40, 130, 150),
    ("XS-5403", "COOLING WATER PUMP RUNNING", "PD104", "P-5403", "PCS", "DI", N, N, "", N, N, N, N),
    ("PIT-5501", "INSTRUMENT AIR HEADER PRESSURE", "PD105", "", "PCS", "AI", 0, 150, "PSIG", 60, 80, 125, 135),
    ("PDIT-5502", "INSTRUMENT AIR FILTER DP", "PD105", "F-5500", "PCS", "AI", 0, 25, "PSID", N, N, 10, 15),
    ("PIT-5601", "FLARE KNOCKOUT DRUM PRESSURE", "PD106", "V-5600", "SCS", "AI", 0, 50, "PSIG", N, N, 30, 40),
    ("LIT-5602", "FLARE KNOCKOUT DRUM LEVEL", "PD106", "V-5600", "SCS", "AI", 0, 100, "%", N, 10, 70, 85),
    ("GD-5701", "PROCESS AREA GAS DETECTOR", "PD107", "", "SCS", "AI", 0, 100, "%LEL", N, N, 20, 40),
    ("FD-5702", "PROCESS AREA FLAME DETECTOR", "PD107", "", "SCS", "DI", N, N, "", N, N, N, N),
    ("HS-5703", "ESD PUSHBUTTON CONTROL ROOM", "PD107", "", "SCS", "DI", N, N, "", N, N, N, N),
    ("XA-5704", "ESD HORN", "PD107", "", "SCS", "DO", N, N, "", N, N, N, N),
    ("PI-5801", "CHEMICAL INJECTION PRESSURE GAUGE POINT", "PD108", "", "PCS", "AI", 0, 600, "PSIG", N, N, N, N),
]
IO_HEADER = ["Instrument Tag", "Description", "P&ID", "Equipment", "Control System", "I/O Type",
             "EU Min", "EU Max", "EU Units", "LL", "L", "H", "HH"]

# C&E. Effects: tag, description, P&ID (bare number, as these matrices write it), system
CE_EFFECTS = [
    ("P-5101", "STOP FEED PUMP A", "102", "SCS"),
    ("SDV-5109", "CLOSE SEPARATOR INLET SHUTDOWN VALVE", "101", "SCS"),
    ("P-5303", "STOP PRODUCT TRANSFER PUMP", "103", "PCS"),
    ("XA-5704", "SOUND ESD HORN", "107", "SCS"),
]
# Causes: a one-item tuple is a group heading; else
#         field device, criterion, description, timer, P&ID, system, action per effect
CE_CAUSES = [
    ("FEED SEPARATOR",),
    ("PIT-5107", "HH > 275 PSIG", "FEED SEPARATOR PRESSURE HIGH HIGH", "2 s", "PD101", "SCS", ("X", "C", "", "X")),
    ("LSLL-5108", "LL", "FEED SEPARATOR LEVEL LOW LOW", "5 s", "PD101", "SCS", ("X", "", "", "")),
    ("LSHH-5105", "HH", "FEED SEPARATOR LEVEL HIGH HIGH", "", "PD101", "PCS", ("", "C", "", "")),
    ("PRODUCT STORAGE",),
    ("LIT-5302", "HH > 28 FT", "PRODUCT TANK LEVEL HIGH HIGH", "", "PD103", "PCS", ("", "", "X", "")),
    ("ESD, FIRE AND GAS",),
    ("HS-5703", "PUSHED", "ESD PUSHBUTTON CONTROL ROOM", "", "PD107", "SCS", ("X", "C", "X", "X")),
    ("GD-5701", "HH > 40 %LEL", "PROCESS AREA GAS DETECTED", "", "PD107", "SCS", ("X", "C", "X", "X")),
    ("FD-5702", "FLAME", "PROCESS AREA FLAME DETECTED", "3 s", "PD107", "SCS", ("X", "C", "X", "X")),
]

# Equipment title blocks on the two process sheets: sheet, tag line, lines under it
TITLE_BLOCKS = {
    "PD101": [("V-5100", ["FEED SEPARATOR", "SIZE: 60 IN ID X 20 FT", "DESIGN: 350 PSIG AT 250 F"])],
    "PD102": [("P-5101/5102", ["FEED PUMPS", "POWER: 25 HP", "RATED: 250 GPM AT 180 PSID"])],
}


# --------------------------------------------------------------------------
LIMIT_NAMES = ("EUMin", "EUMax", "LLLimit", "LLimit", "HLimit", "HHLimit")


def _tag_xml(name, dt, desc, limits, limit_names=LIMIT_NAMES):
    out = [f'<Tag Name={quoteattr(name)} TagType="Base" DataType={quoteattr(dt)} Constant="false" '
           f'ExternalAccess="Read/Write">',
           f"<Description>\n<![CDATA[{desc}]]>\n</Description>"]
    if dt in ("BOOL", "DINT", "STRING"):
        out.append('<Data Format="Decorated">\n<DataValue DataType="DINT" Radix="Decimal" Value="0"/>\n</Data>'
                   if dt != "STRING" else "")
    else:
        out.append(f'<Data Format="Decorated">\n<Structure DataType={quoteattr(dt)}>')
        out.append('<DataValueMember Name="Sts_Fault" DataType="BOOL" Value="0"/>')
        if limits:
            for member, v in zip(limit_names, limits):
                out.append(f'<DataValueMember Name="{member}" DataType="REAL" Radix="Float" Value="{float(v)}"/>')
        out.append("</Structure>\n</Data>")
    out.append("</Tag>")
    return "\n".join(x for x in out if x)


def make_l5x(controller, folder=None, types=None, limit_names=LIMIT_NAMES, rename=None):
    """types: PLC data type -> the name to write instead. rename: tag name -> new name."""
    types, rename = types or {}, rename or {}
    T, R = (lambda dt: types.get(dt, dt)), (lambda n: rename.get(n, n))
    tags = [_tag_xml(R(n), T(dt), d, lim, limit_names) for c, n, dt, d, lim, _ in DEVICES if c == controller]
    tags += [_tag_xml(n, dt, d, None) for c, n, dt, d in OTHER_TAGS if c == controller]
    local = _tag_xml(PROGRAM_TAG[1], T(PROGRAM_TAG[2]), PROGRAM_TAG[3], None) if PROGRAM_TAG[0] == controller else ""
    types = sorted({T(dt) for c, n, dt, d, lim, _ in DEVICES if c == controller})
    doc = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<RSLogix5000Content SchemaRevision="1.0" SoftwareRevision="33.01" TargetName="{controller}" TargetType="Controller" ContainsContext="false" ExportDate="Thu Jan 01 00:00:00 2026" ExportOptions="NoRawData L5KData DecoratedData ForceProtectedEncoding AllProjDocTrans">
<Controller Use="Target" Name="{controller}" ProcessorType="1756-L83E" MajorRev="33" MinorRev="11">
<Description>
<![CDATA[{escape("Demo Plant - invented test data, not a real controller")}]]>
</Description>
<DataTypes>
{chr(10).join(f'<DataType Name="{t}" Family="NoFamily" Class="User"><Members><Member Name="Sts_Fault" DataType="BOOL"/></Members></DataType>' for t in types)}
</DataTypes>
<Modules>
<Module Name="Local" CatalogNumber="1756-L83E" ParentModule="Local"/>
</Modules>
<Tags>
{chr(10).join(tags)}
</Tags>
<Programs>
<Program Name="MainProgram" MainRoutineName="MainRoutine">
<Tags>
{local}
</Tags>
<Routines>
<Routine Name="MainRoutine" Type="RLL"/>
</Routines>
</Program>
</Programs>
</Controller>
</RSLogix5000Content>
'''
    with open(os.path.join(folder or FIXTURES, controller + ".L5X"), "w", encoding="utf8", newline="\n") as f:
        f.write(doc)


def _stamp(wb):
    import datetime
    wb.properties.created = wb.properties.modified = datetime.datetime(2026, 1, 1)
    wb.properties.creator = "make_fixtures.py"


def make_iolist():
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "IO List"
    ws.append(["DEMO PLANT"])
    ws.append(["INSTRUMENT AND IO LIST"])
    ws.append(["Invented test data. Not a real plant."])
    ws.append([])
    ws.append(IO_HEADER)                # header row is row 5
    for r in IO_ROWS:
        r = list(r)
        if r[2]:
            r[2] = DRAWING + r[2]
        ws.append(r)
    _stamp(wb)
    wb.save(os.path.join(FIXTURES, "Demo_Plant_IO_List.xlsx"))


def make_ce():
    """Rows: 1 title, 2 blank, 3 effect descriptions, 4 effect P&IDs,
    5 effect systems (and the TIMER / P&ID / SYSTEM labels of the cause
    columns), 6 header row with FIELD DEVICE and the effect tags, then causes."""
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "C&E"
    lead = 7                            # columns A..G describe the cause
    ws.append(["DEMO PLANT CAUSE AND EFFECT MATRIX - invented test data"])
    ws.append([])
    ws.append([None] * (lead - 1) + ["EFFECT"] + [e[1] for e in CE_EFFECTS])
    ws.append([None] * lead + [e[2] for e in CE_EFFECTS])
    ws.append([None] * 4 + ["TIMER", "P&ID", "SYSTEM"] + [e[3] for e in CE_EFFECTS])
    ws.append(["NO.", "FIELD DEVICE", "CRITERION", "DESCRIPTION", None, None, None] + [e[0] for e in CE_EFFECTS])
    n = 0
    for c in CE_CAUSES:
        if len(c) == 1:
            ws.append([c[0]])
            continue
        n += 1
        dev, crit, desc, timer, pid, system, acts = c
        ws.append([n, dev, crit, desc, timer or None, DRAWING + pid, system] + [a or None for a in acts])
    _stamp(wb)
    wb.save(os.path.join(FIXTURES, "Demo_Plant_CE.xlsx"))


def make_pid():
    """Three 17 x 11 sheets with real text (no OCR needed): the drawing index,
    then two process sheets with an equipment title block each."""
    from reportlab.pdfgen import canvas
    W, H = 17 * 72, 11 * 72
    c = canvas.Canvas(os.path.join(FIXTURES, "Demo_Plant_PID.pdf"), pagesize=(W, H), invariant=1)
    c.setTitle("Demo Plant P&ID (invented test data)")
    c.setAuthor("make_fixtures.py")

    def frame(pid, title):
        c.setLineWidth(1)
        c.rect(24, 24, W - 48, H - 48)
        c.rect(W - 24 - 330, 24, 330, 96)                 # drawing title block, bottom right
        c.setFont("Helvetica", 9)
        c.drawString(W - 340, 100, "DEMO PLANT")
        c.drawString(W - 340, 84, title)
        c.drawString(W - 340, 68, "PIPING AND INSTRUMENT DIAGRAM")
        c.setFont("Helvetica-Bold", 12)
        c.drawString(W - 340, 40, DRAWING + pid)
        c.setFont("Helvetica", 8)
        notes = ["NOTES:",
                 "1. THIS DRAWING IS INVENTED TEST DATA FOR THE HMIDEVBOOK SELF TEST.",
                 "2. DEMO PLANT DOES NOT EXIST AND NO PART OF THIS SHEET DESCRIBES A REAL FACILITY.",
                 "3. ALL TAG NUMBERS AND EQUIPMENT NUMBERS ON THIS SHEET ARE MADE UP."]
        for i, t in enumerate(notes):
            c.drawString(40, 90 - i * 12, t)

    # sheet 1: drawing index
    frame(*SHEETS[0])
    c.setFont("Helvetica-Bold", 14)
    c.drawString(80, H - 90, "DRAWING INDEX")
    c.setFont("Helvetica", 10)
    for i, (pid, title) in enumerate(SHEETS):
        y = H - 130 - i * 20
        c.drawString(80, y, DRAWING + pid)
        c.drawString(260, y, title)
    c.showPage()

    def bubble(x, y, tag):
        c.circle(x, y, 20)
        c.setFont("Helvetica", 8)
        a, b = tag.split("-")
        c.drawCentredString(x, y + 2, a)
        c.drawCentredString(x, y - 9, b)

    for pid, title in SHEETS[1:3]:
        frame(pid, title)
        x = 220
        for tag, under in TITLE_BLOCKS[pid]:
            c.setFont("Helvetica-Bold", 11)
            c.drawCentredString(x, H - 70, tag)
            c.setFont("Helvetica", 10)
            for i, t in enumerate(under):
                c.drawCentredString(x, H - 84 - i * 13, t)
            x += 320
        c.setLineWidth(1.5)
        if pid == "PD101":
            c.roundRect(420, 300, 360, 150, 60)           # the separator
        else:
            c.circle(420, 360, 40)                        # the pumps
            c.circle(720, 360, 40)
            c.setFont("Helvetica", 9)
            c.drawString(900, 560, "SKID #1")
        tags = [r[0] for r in IO_ROWS if r[2] == pid and r[0] != "SPARE"]
        for i, t in enumerate(tags):
            bubble(380 + (i % 6) * 90, 560 - (i // 6) * 60, t)
        c.showPage()
    c.save()


# --------------------------------------------------------------------------
# The same invented plant, documented the way a different company would:
# other PLC type names, other member names, other spreadsheet layouts and
# another drawing numbering. Written into a temp folder by the tests (never
# committed) to prove that a job is described by its config file alone.
ALT_DRAWING = "7700-0000-0"          # drawing numbers look like 7700-0000-0101
ALT_TYPES = {"AI": "AnalogInput", "AO": "AnalogOutput", "DI": "DigitalInput", "DOut": "DigitalOutput",
             "PIDi": "LoopControl", "MTR": "Motor", "MTR_E300": "Motor", "VFD_753": "Drive",
             "Trip_16": "Interlock", "Vlv": "Valve"}
ALT_LIMITS = ("EUMin", "EUMax", "LimitLL", "LimitL", "LimitH", "LimitHH")
ALT_RENAME = {"P5101_Trip1": "P_5101_FO", "SDV5109_Trip1": "SDV_5109_FO"}
ALT_CONFIG = {
    "udt_map": {"AnalogInput": "Analog In", "AnalogOutput": "Analog Out", "DigitalInput": "Digital In",
                "DigitalOutput": "Digital Out", "LoopControl": "PID", "Motor": "Motor", "Drive": "Drive",
                "Interlock": "Interlock", "Valve": "Valve"},
    "udt_roles": {"analog": ["Analog In"], "pid": ["PID"], "motor": ["Motor", "Drive"], "valve": ["Valve"],
                  "output": ["Digital Out"], "trip": ["Interlock"]},
    "udt_order": ["Motor", "Drive", "Valve", "PID", "Analog Out", "Analog In", "Digital In", "Digital Out",
                  "Interlock"],
    "trip_suffix": "_FO$",
    "pid_regex": "\\d{4}-\\d{4}-0*(\\d{3,4}[A-Z]?)(?![0-9])",
    "pid_prefix": "",
    "pid_bare_regex": "^0*(\\d{3,4}[A-Z]?)\\b",
}


def make_alt(folder):
    """Writes the alternate-layout sources and their hmi_build/hmibuild_config.json."""
    import json
    import openpyxl
    make_l5x("DEMO_PCS", folder, ALT_TYPES, ALT_LIMITS, ALT_RENAME)
    make_l5x("DEMO_SCS", folder, ALT_TYPES, ALT_LIMITS, ALT_RENAME)

    # IO list: two sheets, TAG / DRAWING NAME headings, range in one cell, limits with units
    wb = openpyxl.Workbook()
    by_system = {"PCS": wb.active, "SCS": wb.create_sheet("SAFETY IO")}
    wb.active.title = "CONTROLLER IO"
    wb.create_sheet("SETTINGS").append(["TAG", "not an IO list: no drawing column"])
    for ws in by_system.values():
        ws.append([None, None, "Customer:", "Demo Plant (invented)"])
        ws.append([])
        ws.append(["DRAWING NAME", "TAG", "FUNCTION", "AREA", "DESCRIPTION", "SYSTEM", "SIGNAL TYPE ", "RANGE",
                   "HI HI ALARM", " HI ALARM", "LO ALARM", "LO LO ALARM"])
    for tag, desc, pid, equip, system, iotype, lo, hi, units, ll, l, h, hh in IO_ROWS:
        rng = f"{lo}-{hi} {units}" if lo is not None else "-"
        lim = lambda v: f"{v} {units}" if v is not None else "-"
        by_system[system].append([ALT_DRAWING + pid[2:] if pid else None, tag, tag.split("-")[0], equip, desc,
                                  system, iotype, rng, lim(hh), lim(h), lim(l), lim(ll)])
    _stamp(wb)
    wb.save(os.path.join(folder, "Demo IO.xlsx"))

    # C&E: effects stacked PID / DESC / TAG # / SIGNAL TYPE above a numbered header row
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "MATRIX"
    lead = [None] * 6
    ws.append(lead + ["PID"] + [e[2] for e in CE_EFFECTS])
    ws.append(lead + ["DESC"] + [e[1] for e in CE_EFFECTS])
    ws.append(lead + ["TAG #"] + [e[0] for e in CE_EFFECTS])
    ws.append(lead + ["SIGNAL TYPE"] + ["DO"] * len(CE_EFFECTS))
    ws.append(["PID", "SIGNAL TYPE", "TAG #", "CONDITION", "SETPOINT", "DESCRIPTION", "ITEM #"]
              + list(range(1, len(CE_EFFECTS) + 1)))
    n = 0
    for c in CE_CAUSES:
        if len(c) == 1:
            ws.append([c[0]])
            continue
        n += 1
        dev, crit, desc, timer, pid, system, acts = c
        cond, _, setpoint = crit.partition(" ")
        ws.append([pid[2:], "DI", dev, cond, setpoint or None, desc, n] + [a or None for a in acts])
    _stamp(wb)
    wb.save(os.path.join(folder, "Demo Cause Effect.xlsx"))

    os.makedirs(os.path.join(folder, "hmi_build"), exist_ok=True)
    cfg = dict(ALT_CONFIG)
    with open(os.path.join(folder, "hmi_build", "hmibuild_config.json"), "w", encoding="utf8") as f:
        json.dump(cfg, f, indent=2)


# --------------------------------------------------------------------------
# An invented gateway backup for the upgrade workbook tests: Demo Plant's HMI
# as it might stand before a modification. Written to a temp folder by the
# tests, never committed. The differences from DEVICES are the test:
GW_FOLDER = {"PD101": "Feed Separator", "PD102": "Feed Separator", "PD103": "Product Storage Tank",
             "PD104": "Cooling Water System", "PD105": "Instrument Air Package", "PD106": "Flare Knockout Drum",
             "PD107": "ESD Fire and Gas Detection"}
GW_MISSING = ["FIT_5110", "XA_5704", "P_5303", "ZZ_9901"]    # in the PLC, not in the gateway: HMI only
GW_WRONG_UDT = {"P_5102": "MTR"}                              # the PLC says MTR_E300: Modify
GW_EXTRA = [("Feed Separator", "TT_5199", "AI")]              # in the gateway only: Demo
GW_TYPES = ["AI", "AO", "DI", "DO", "PIDi", "MTR", "MTR E300", "Trip_16", "Vlv", "Modules/AI_MOD_8"]   # no VFD_753
GW_SECRET = "pbkdf2-NOT-A-REAL-HASH-0123456789abcdef"


def make_gateway(folder, name="Demo_Gateway.gwbk"):
    import gzip
    import json
    import sqlite3
    import tempfile
    import zipfile
    udt = {"AI": "AI", "AO": "AO", "DI": "DI", "DOut": "DO", "PIDi": "PIDi", "MTR": "MTR", "MTR_E300": "MTR E300",
           "VFD_753": "VFD_753", "Trip_16": "Trip_16", "Vlv": "Vlv"}
    with tempfile.TemporaryDirectory() as td:
        dbp = os.path.join(td, "db.idb")
        db = sqlite3.connect(dbp)
        db.executescript("""
            create table SYSPROPS (ID integer, SYSTEMNAME text);
            insert into SYSPROPS values (0, 'DemoGateway');
            create table TAGPROVIDERSETTINGS (TAGPROVIDERSETTINGS_ID integer, NAME text);
            insert into TAGPROVIDERSETTINGS values (1000002, 'default');
            create table DEVICESETTINGS (DEVICESETTINGS_ID integer, NAME text, TYPE text, ENABLED integer);
            insert into DEVICESETTINGS values (1, 'PCS', 'LogixDriver', 1);
            insert into DEVICESETTINGS values (2, 'SCS', 'LogixDriver', 0);
            create table LOGIXDRIVERSETTINGS (DEVICESETTINGSID integer, HOSTNAME text);
            insert into LOGIXDRIVERSETTINGS values (1, '192.0.2.10');
            insert into LOGIXDRIVERSETTINGS values (2, '192.0.2.11');
            create table INTERNALUSERTABLE (USERNAME text, PASSWORD text);
            create table TAGCONFIG (ID text, PROVIDERID integer, FOLDERID text, CFG text, RANK integer, NAME text);
        """)
        db.execute("insert into INTERNALUSERTABLE values ('admin', ?)", (GW_SECRET,))
        n = [0]

        def put(parent, cfg, provider=1000002, name=None):
            n[0] += 1
            i = f"id-{n[0]}"
            db.execute("insert into TAGCONFIG values (?,?,?,?,?,?)",
                       (i, provider, parent, json.dumps(cfg) if cfg is not None else None, n[0],
                        name if name is not None else (cfg or {}).get("name")))
            return i
        put(None, {"name": "Gateway", "tagType": "Folder"}, provider=1)
        types = put(None, None)                                  # the _types_ root has no config of its own
        made = {}
        for t in GW_TYPES:
            parent = types
            for part in t.split("/")[:-1]:
                parent = made.get(part) or made.setdefault(part, put(parent, {"name": part, "tagType": "Folder"}))
            tid = put(parent, {"name": t.split("/")[-1], "tagType": "UdtType",
                               "parameters": {"Topic": {"dataType": "String", "value": "[PCS]"}}})
            put(tid, {"name": "Value", "tagType": "AtomicTag", "valueSource": "opc",
                      "opcItemPath": {"bindType": "parameter", "binding": "ns=1;s={Topic}{InstanceName}.Value"}})
        folders = {}

        def inst(folder_name, tag, type_id, topic):
            f = folders.get(folder_name) or folders.setdefault(folder_name, put(None, {"name": folder_name, "tagType": "Folder"}))
            return put(f, {"name": tag, "typeId": type_id, "tagType": "UdtInstance",
                           "parameters": {"Topic": {"dataType": "String", "value": f"[{topic}]"}}})
        for ctrl, tag, dt, desc, limits, pid in DEVICES:
            if tag in GW_MISSING:
                continue
            i = inst(GW_FOLDER[pid], tag, GW_WRONG_UDT.get(tag, udt[dt]), ctrl.split("_")[-1])
            if tag == "PIT_5101":
                put(i, {"value": "Feed sep pressure (as typed in the gateway)"}, name="Description")
        for f, tag, t in GW_EXTRA:
            inst(f, tag, t, "PCS")
        inst("Old", "PIT_5101", "AI", "PCS")                      # the same tag twice
        inst("PCS IO", "Rack1_Slot3", "Modules/AI_MOD_8", "PCS")
        db.commit()
        db.close()

        def window(tags, extra=""):
            body = "".join(f'<c cls="com.demo.TemplateHolder"><c-comm><r2dd>10;20;80;40</r2dd><str>{t.split("/")[-1]}</str>'
                           f'</c-comm><str>[default]{t}</str></c>' for t in tags)
            return f'<objects><arraylist><c cls="com.demo.Window">{body}{extra}</c></arraylist></objects>'.encode("utf8")
        fs = [f"Feed Separator/{d[1]}" for d in DEVICES if GW_FOLDER.get(d[5]) == "Feed Separator" and d[1] not in GW_MISSING]
        with zipfile.ZipFile(os.path.join(folder, name), "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("backupinfo.xml", "<gateway-backup><version>8.1.99.0</version><timestamp>2026-01-01 00:00:00"
                                         "</timestamp><edition>standard</edition></gateway-backup>")
            z.write(dbp, "db_backup_sqlite.idb")
            base = "projects/Demo/com.inductiveautomation.vision/windows/"
            z.writestr("projects/Demo/project.json", "{}")
            z.writestr(base + "Process/Feed Separator/window.bin",
                       gzip.compress(window(fs + ["Feed Separator/TT_5199"],
                                            "<str>[default]Feed Separator/XX_0000/Value</str>"
                                            "<str>Process/Product Storage</str>")))
            z.writestr(base + "Process/Feed Separator/resource.json", "{}")
            # the other window format: not compressed, strings with a length in front
            z.writestr(base + "Process/Product Storage/window.bin",
                       b"\x00\x05Label\x00\x26[default]Product Storage Tank/LIT_5302\x00\x08PIT_5301\x00\x03end")
            z.writestr("projects/Demo/com.inductiveautomation.perspective/views/Overview/view.json",
                       json.dumps({"root": {"children": [{"props": {"path": "[default]Cooling Water System/P_5403"}}]}}))


def make_iolist_pdf(folder, name="Demo IO List.pdf"):
    """The IO list as a company would print it to pdf: a ruled table, the
    heading row repeated on each page. Drawn with PyMuPDF."""
    import pymupdf
    widths = [70, 150, 80, 60, 40, 36, 36, 36, 44, 28, 28, 28, 28]
    doc = pymupdf.open()
    rows = [list(r) for r in IO_ROWS]
    per_page = 18
    for start in range(0, len(rows), per_page):
        page = doc.new_page(width=792, height=612)
        page.insert_text((40, 40), "DEMO PLANT  INSTRUMENT AND IO LIST  (invented test data)", fontsize=10)
        y = 60
        for r in [IO_HEADER] + rows[start:start + per_page]:
            x = 30
            for w, v in zip(widths, r):
                page.draw_rect(pymupdf.Rect(x, y, x + w, y + 22), width=0.5)
                text = "" if v is None else str(v)
                if r is not IO_HEADER and v is not None and r.index(v) == 2 and text:
                    text = DRAWING + text
                page.insert_textbox(pymupdf.Rect(x + 2, y + 2, x + w - 1, y + 21), text, fontsize=5)
                x += w
            y += 22
    doc.save(os.path.join(folder, name))
    doc.close()


def main():
    os.makedirs(FIXTURES, exist_ok=True)
    make_l5x("DEMO_PCS")
    make_l5x("DEMO_SCS")
    make_iolist()
    make_ce()
    make_pid()
    print("fixtures written to", FIXTURES)


if __name__ == "__main__":
    main()
