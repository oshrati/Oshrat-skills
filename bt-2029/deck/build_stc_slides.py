from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Pt

SRC = r"C:\Users\omelnik\.copilot\bt-2029\deck\2029 BT CDT.orig.pptx"
DST = r"C:\Users\omelnik\.copilot\bt-2029\deck\2029 BT CDT.stc-slides.pptx"
JIRA = "https://jira.idoc.intel.com/browse/"

WEEK = "WW50'26"
HEADERS = ["Key", "Estimation", "System / PHY Owner", "PHY Specs status", "PHY spec ETA",
           "SAS status", "SAS due", "Dev owner", "FC WW"]
COL_WIDTHS = [950000, 2300000, 2342000, 1000000, 1000000, 1000000, 800000, 1200000, 900000]

NAVY, BLUE, LIGHT_BLUE = "1C2F4A", "1B5DC1", "C9D8F0"
MID_BLUE, GREY_DARK, GREY = "3B82D9", "4A5260", "6B7587"
WHITE, STRIPE, DASH = "FFFFFF", "F7F9FC", "\u2014"

# Same colour states as the email's status cells.
STATE_STYLE = {
    "done": ("DFF6E7", "0F5A35"),
    "ontrack": (None, "1B4F9C"),
    "soon": ("FFF1CC", "7A5200"),
    "delayed": ("FBE3E3", "8A1F1F"),
    "nodate": ("FBE3E3", "8A1F1F"),
    "na": ("F3F5F7", "7B8494"),
    "plain": (None, NAVY),
}


def ST(text, state):
    """Status cell (PHY Specs / SAS status)."""
    return text, state, ""


def D(text, state, hint=""):
    """Date cell: work-week label, colour state, optional hint line such as '1 day late'."""
    return text, state, hint


def R(key, est, sys_owner, phy_owner, phy, eta, sas, due, dev, fc, epics=()):
    return dict(key=key, est=est, sys=sys_owner, phy_owner=phy_owner, phy=phy, eta=eta,
                sas=sas, due=due, dev=dev, fc=fc, epics=list(epics))


MILESTONES = [
    dict(
        name="EgP/CnJ STC RTL0.8", key="WCSP-6501", ww_line="Milestone WW4'27 \u00b7 6 WW to go",
        band="EgP/CnJ STC RTL0.8 \u00b7 milestone WW4'27 \u00b7 6 items", items="6",
        sas="4 uploaded \u00b7 2 due \u2264 2 wks", phy="All N/A",
        rows=[
            R("BT-515980", "CRF activation (short IFs)", "Shahar Michaelovich", None,
              ST("N/A", "na"), D(DASH, "na"), ST("Uploaded", "done"), D(DASH, "na"),
              "Aizyck Raccah", D("Missing", "nodate")),
            R("BT-515981", "BT2CNVio4", "Shahar Michaelovich", None,
              ST("N/A", "na"), D(DASH, "na"), ST("Uploaded", "done"), D("WW47'26", "done"),
              "Aizyck Raccah", D("Missing", "nodate")),
            R("BT-515985", "Debug", "Nir Goldfish", None,
              ST("N/A", "na"), D(DASH, "na"), ST("Uploaded", "done"), D("WW46'26", "done"),
              "Tal Maayan", D("Missing", "nodate")),
            R("BT-515986", "Reset Init Secure Boot (include ROM)", "Mahalingeshwara Chambarakatta", None,
              ST("N/A", "na"), D(DASH, "na"), ST("Uploaded", "done"), D("WW48'26", "done"),
              "Matan Unger", D("Missing", "nodate")),
            R("BT-515987", "Bluetooth Error Detection and Recovery", "Mahalingeshwara Chambarakatta", None,
              ST("N/A", "na"), D(DASH, "na"), ST("Pending", "ontrack"), D("WW3'27", "ontrack"),
              "Matan Unger", D("Missing", "nodate")),
            R("BT-515989", "Power Management", "Ohad Fenichel", None,
              ST("N/A", "na"), D(DASH, "na"), ST("Pending", "ontrack"), D("WW51'26", "soon", "in 10 days"),
              "Matan Unger", D("Missing", "nodate")),
        ],
    ),
    dict(
        name="EgP/CnJ STC RTL1.0", key="WCSP-6503", ww_line="Milestone WW22'27 \u00b7 24 WW to go",
        band="EgP/CnJ STC RTL1.0 \u00b7 milestone WW22'27 \u00b7 1 item", items="1",
        sas="N/A", phy="1 uploaded",
        rows=[
            R("BT-507915", "rCPU and mirror registers usage", "Aizyck Raccah", "Ziv Sofrin",
              ST("Uploaded", "done"), D("WW45'26", "done"), ST("N/A", "na"), D(DASH, "na"),
              "Yaron Gur", D("Missing", "nodate")),
        ],
    ),
    dict(
        name="EgP/CnJ STC TO", key="WCSP-6498", ww_line="Milestone WW25'27 \u00b7 27 WW to go",
        band="EgP/CnJ STC TO \u00b7 milestone WW25'27 \u00b7 1 item", items="1",
        sas="1 pending", phy="1 pending",
        rows=[
            R("BT-507912", "OTP restructure & PNVM", "Subbiah Ramakrishnan", "Ziv Sofrin",
              ST("Pending", "ontrack"), D("WW2'27", "ontrack"), ST("Pending", "ontrack"), D("WW2'27", "ontrack"),
              "Srinivasan Damodaran", D("Missing", "nodate")),
        ],
    ),
    dict(
        name="EgP/CnJ STC IH", key="WCSP-6587", ww_line="Milestone WW36'27 \u00b7 38 WW to go",
        band="EgP/CnJ STC IH \u00b7 milestone WW36'27 \u00b7 10 items", items="10",
        sas="3 missing date", phy="6 pending",
        rows=[
            R("BT-538425", "CPUR", None, None,
              ST("N/A", "na"), D(DASH, "na"), ST("N/A", "na"), D(DASH, "na"),
              "Yair Noymeier", D("WW3'27", "plain"),
              epics=[
                  ("BT-538426", "CPUR PHASE P0 \u2014 Foundation", "WW50'26"),
                  ("BT-538427", "CPUR PHASE P1 \u2014 OTA Model & Packet Flow (POR)", "WW3'27"),
                  ("BT-538428", "CPUR PHASE P2 \u2014 Non-RT: XVT, Calibration & Debug", "WW1'27"),
              ]),
            R("BT-507916", "Short IFS (25-30us) in LB/HB", "Udi Shtalrid", "Ziv Sofrin",
              ST("N/A", "na"), D(DASH, "na"), ST("N/A", "na"), D(DASH, "na"),
              "Aizyck Raccah", D("Missing", "nodate")),
            R("BT-507917", "rCPU and mirror registers usage for CS", "Ziv Sofrin", "Ziv Sofrin",
              ST("Pending", "ontrack"), D("WW16'27", "ontrack"), ST("N/A", "na"), D(DASH, "na"),
              "Yaron Gur", D("Missing", "nodate")),
            R("BT-507918", "HDTe support", "Shahar Michaelovich", "Ziv Sofrin",
              ST("Pending", "ontrack"), D("WW16'27", "ontrack"), ST("Pending", "ontrack"), D("Missing date", "nodate"),
              "Yaron Gur", D("Missing", "nodate")),
            R("BT-507919", "HW triggered RX_off", "Ziv Sofrin", "Ziv Sofrin",
              ST("Pending", "ontrack"), D("WW26'27", "ontrack"), ST("N/A", "na"), D(DASH, "na"),
              "Yaron Gur", D("Missing", "nodate")),
            R("BT-507920", "Wide RSSI", "Ira Raz", "Ziv Sofrin",
              ST("Pending", "ontrack"), D("WW12'27", "ontrack"), ST("N/A", "na"), D(DASH, "na"),
              "Yaron Gur", D("Missing", "nodate")),
            R("BT-507921", "Short IFS (18us) in UHB + LBT", "Ziv Sofrin", "Ziv Sofrin",
              ST("Pending", "ontrack"), D("WW10'27", "ontrack"), ST("N/A", "na"), D(DASH, "na"),
              "Yaron Gur", D("Missing", "nodate")),
            R("BT-507922", "LE hopping in Japan", "Ziv Sofrin", "Ziv Sofrin",
              ST("Pending", "ontrack"), D("WW16'27", "ontrack"), ST("N/A", "na"), D(DASH, "na"),
              "Yaron Gur", D("Missing", "nodate")),
            R("BT-535609", "TCL updates", "Erez Tavor", None,
              ST("N/A", "na"), D(DASH, "na"), ST("Pending", "ontrack"), D("Missing date", "nodate"),
              "Ester Kummer", D("Missing", "nodate")),
            R("BT-546752", "[STC] HB chain B flows", "Udi Shtalrid", None,
              ST("N/A", "na"), D(DASH, "na"), ST("Pending", "ontrack"), D("Missing date", "nodate"),
              DASH, D("Missing", "nodate")),
        ],
    ),
]


def add_box(slide, name, x, y, w, h, fill=None, anchor=MSO_ANCHOR.MIDDLE, margin_left=152400):
    box = slide.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h))
    box.name = name
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Emu(margin_left)
    tf.margin_right = Emu(0)
    tf.margin_top = Emu(0)
    tf.margin_bottom = Emu(0)
    if fill:
        box.fill.solid()
        box.fill.fore_color.rgb = RGBColor.from_string(fill)
    return box


def add_par(tf, runs, first=False, align=PP_ALIGN.LEFT):
    para = tf.paragraphs[0] if first else tf.add_paragraph()
    para.alignment = align
    for text, size, bold, color in runs:
        run = para.add_run()
        run.text = text
        run.font.name = "Calibri"
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = RGBColor.from_string(color)
    return para


def set_cell(cell, paras, fill=WHITE, align=PP_ALIGN.LEFT, indent=60000):
    """paras: (text, size, color, bold, italic, link) tuples, one per paragraph."""
    cell.margin_left = Emu(indent)
    cell.margin_right = Emu(40000)
    cell.margin_top = Emu(15000)
    cell.margin_bottom = Emu(15000)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.fill.solid()
    cell.fill.fore_color.rgb = RGBColor.from_string(fill)
    tf = cell.text_frame
    tf.word_wrap = True
    for n, (text, size, color, bold, italic, link) in enumerate(paras):
        para = tf.paragraphs[0] if n == 0 else tf.add_paragraph()
        para.alignment = align
        run = para.add_run()
        run.text = text
        run.font.name = "Calibri"
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = RGBColor.from_string(color)
        if link:
            run.hyperlink.address = link


def owner_paras(sys_owner, phy_owner):
    parts = [p for p in (sys_owner, f"PHY: {phy_owner}" if phy_owner else "") if p]
    return [(" \u00b7 ".join(parts) or DASH, 9, GREY_DARK, False, False, None)]


def status_cell(cell, value):
    text, state, hint = value
    fill, color = STATE_STYLE[state]
    paras = [(text, 9, color, True, False, None)]
    if hint:
        paras.append((hint, 8, color, False, False, None))
    set_cell(cell, paras, fill=fill or WHITE, align=PP_ALIGN.CENTER, indent=40000)


def fill_item_row(tbl, r, row):
    set_cell(tbl.cell(r, 0), [(row["key"], 9, MID_BLUE, True, False, JIRA + row["key"])])
    set_cell(tbl.cell(r, 1), [(row["est"], 9, NAVY, False, False, None)])
    set_cell(tbl.cell(r, 2), owner_paras(row["sys"], row["phy_owner"]))
    status_cell(tbl.cell(r, 3), row["phy"])
    status_cell(tbl.cell(r, 4), row["eta"])
    status_cell(tbl.cell(r, 5), row["sas"])
    status_cell(tbl.cell(r, 6), row["due"])
    set_cell(tbl.cell(r, 7), [(row["dev"], 9, GREY_DARK, False, False, None)])
    status_cell(tbl.cell(r, 8), row["fc"])


def fill_epic_row(tbl, r, key, summary, ww):
    set_cell(tbl.cell(r, 0), [(key, 9, MID_BLUE, True, False, JIRA + key)], fill=STRIPE, indent=200000)
    tbl.cell(r, 1).merge(tbl.cell(r, 7))
    set_cell(tbl.cell(r, 1), [(summary, 9, GREY, False, True, None)], fill=STRIPE)
    set_cell(tbl.cell(r, 8), [(ww, 9, NAVY, True, False, None)], fill=STRIPE, align=PP_ALIGN.CENTER)


def build_slide(prs, layout, specs):
    """One slide holding every STC milestone: a band row per milestone, then its items."""
    slide = prs.slides.add_slide(layout)
    for ph in list(slide.placeholders):
        ph._element.getparent().remove(ph._element)

    # Title bar and week badge, same geometry and style as slide 30 (TC1).
    title = add_box(slide, "STC summary title", 0, 120627, 7991011, 430000, fill=NAVY)
    add_par(title.text_frame, [("EgP STC weekly indicator", 15, True, WHITE)], first=True)
    add_par(title.text_frame, [("EgP/CnJ STC \u00b7 " + " \u00b7 ".join(s["name"].split()[-1] for s in specs),
                                8.25, False, LIGHT_BLUE)])
    badge = add_box(slide, "STC summary week", 7991011, 120627, 4200989, 430000, fill=BLUE, margin_left=0)
    add_par(badge.text_frame, [(WEEK, 12, True, WHITE)], first=True, align=PP_ALIGN.CENTER)

    n_rows = 1 + sum(1 + len(s["rows"]) + sum(len(r["epics"]) for r in s["rows"]) for s in specs)
    gf = slide.shapes.add_table(n_rows, len(HEADERS), Emu(350000), Emu(600000),
                                Emu(sum(COL_WIDTHS)), Emu(5000000))
    gf.name = "STC task table"
    tbl = gf.table
    tbl.first_row = False
    tbl.horz_banding = False
    for i, w in enumerate(COL_WIDTHS):
        tbl.columns[i].width = Emu(w)

    for c, h in enumerate(HEADERS):
        set_cell(tbl.cell(0, c), [(h, 10, WHITE, True, False, None)], fill=NAVY)
    tbl.rows[0].height = Emu(260000)

    r = 1
    for spec in specs:
        tbl.cell(r, 0).merge(tbl.cell(r, len(HEADERS) - 1))
        band = f"{spec['band']}   \u00b7   SAS: {spec['sas']}   \u00b7   PHY Specs: {spec['phy']}"
        set_cell(tbl.cell(r, 0), [(band, 9, NAVY, True, False, None)], fill=LIGHT_BLUE)
        tbl.rows[r].height = Emu(230000)
        r += 1
        for row in spec["rows"]:
            fill_item_row(tbl, r, row)
            tbl.rows[r].height = Emu(215000)
            r += 1
            for key, summary, ww in row["epics"]:
                fill_epic_row(tbl, r, key, summary, ww)
                tbl.rows[r].height = Emu(160000)
                r += 1


prs = Presentation(SRC)
assert len(prs.slides) == 31, "expected the 31-slide live deck copy (TC1 27, STC 28, CPUR 29-31)"
assert prs.slide_width == 12192000, prs.slide_width
layout = prs.slides[27].slide_layout  # slide 28 = STC

build_slide(prs, layout, MILESTONES)

# Put the new STC slide at position 28, replacing the old one.
sld_ids = prs.slides._sldIdLst
old_id = list(sld_ids)[27]
new_id = list(sld_ids)[-1]
sld_ids.remove(new_id)
sld_ids.insert(27, new_id)
old_rid = old_id.rId
sld_ids.remove(old_id)
prs.part.drop_rel(old_rid)

prs.save(DST)
print("saved", DST, "slides:", len(prs.slides))
