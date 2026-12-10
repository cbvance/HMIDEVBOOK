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
