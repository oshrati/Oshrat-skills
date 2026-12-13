from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Pt

SRC = r"C:\Users\omelnik\.copilot\bt-2029\deck\2029 BT CDT.orig.pptx"
DST = r"C:\Users\omelnik\.copilot\bt-2029\deck\2029 BT CDT.tc1-slide.pptx"
JIRA = "https://jira.idoc.intel.com/browse/"

WEEK = "WW50'26"
MILESTONE = "EgP TC1 IH \u00b7 WCSP-6586"
MILESTONE_LINE = "Milestone WW11'27 \u00b7 13 WW to go"
BAND = "EgP TC1 IH \u00b7 milestone WW11'27 \u00b7 5 items"
SUMMARY_SAS = "2 uploaded"
SUMMARY_PHY = "2 pending"

HEADERS = ["Key", "Estimation", "System / PHY Owner", "PHY Specs status", "PHY spec ETA",
           "SAS status", "SAS due", "Dev owner", "FC WW"]
# Each row: key, estimation, (system owner, PHY owner), PHY status, PHY ETA, SAS status, SAS due, dev owner, FC WW
ROWS = [
    ("BT-507905", "[TC1] HB chain B support", ("Udi Shtalrid", "PHY: Ziv Sofrin"), "N/A", "WW45'26",
     "Uploaded", "\u2014", "Yaron Gur", "WW51'26"),
    ("BT-507909", "[TC1] Soft metrics", ("Ziv Sofrin", "PHY: Ziv Sofrin"), "Pending", "WW9'27",
     "N/A", "\u2014", "Yaron Gur", "Missing"),
    ("BT-507911", "[TC1] TX with half sample rate", ("Ziv Sofrin", "PHY: Ziv Sofrin"), "N/A", "\u2014",
     "N/A", "\u2014", "Yaron Gur", "Missing"),
    ("BT-507913", "HB Chain B support for factory calibrations", ("Ziv Sofrin", "PHY: Ziv Sofrin"),
     "Pending", "WW2'27", "N/A", "\u2014", "Elad Lifshitz", "Missing"),
    ("BT-515988", "[TC1] Shared Rx PLL", ("Ohad Fenichel", "PHY: Ziv Sofrin"), "N/A", "\u2014",
     "Uploaded", "WW47'26", "Elad Lifshitz", "Missing"),
]

NAVY, BLUE, LIGHT_BLUE = "1C2F4A", "1B5DC1", "C9D8F0"
GREEN, MID_BLUE, GREY_DARK, GREY = "2F9E62", "3B82D9", "4A5260", "6B7587"
RED, WHITE = "C00000", "FFFFFF"
FILL_OK, FILL_PENDING, FILL_MISSING = "E2F0D9", "DDEBF7", "FBE3E3"
SEP = " \u00b7 "

prs = Presentation(SRC)
assert len(prs.slides) == 31, "expected the 31-slide live deck copy (TC1 27, STC 28, CPUR 29-31)"
width = prs.slide_width
layout = prs.slides[26].slide_layout  # slide 27 = TC1
assert width == 12192000, width

new_slide = prs.slides.add_slide(layout)
for ph in list(new_slide.placeholders):
    ph._element.getparent().remove(ph._element)


def add_box(name, x, y, w, h, fill=None, anchor=MSO_ANCHOR.MIDDLE, margin_left=152400):
    box = new_slide.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h))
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


# Title bar and week badge, same geometry and style as the CPUR summary on slide 27.
title = add_box("TC1 summary title", 0, 120627, 7991011, 430000, fill=NAVY)
add_par(title.text_frame, [("EgP TC1 weekly indicator", 15, True, WHITE)], first=True)
add_par(title.text_frame, [("EgP TC1 IH \u00b7 WCSP-6586", 8.25, False, LIGHT_BLUE)])

badge = add_box("TC1 summary week", 7991011, 120627, 4200989, 430000, fill=BLUE, margin_left=0)
add_par(badge.text_frame, [(WEEK, 12, True, WHITE)], first=True, align=PP_ALIGN.CENTER)

# Summary as plain text boxes (not cells).
lbl = add_box("TC1 milestone label", 0, 640000, 3900000, 200000, anchor=MSO_ANCHOR.TOP)
add_par(lbl.text_frame, [("Program / milestone", 7.5, True, GREY)], first=True)
ms = add_box("TC1 milestone", 0, 840000, 3900000, 380000, anchor=MSO_ANCHOR.TOP)
add_par(ms.text_frame, [(MILESTONE, 11, True, NAVY)], first=True)
add_par(ms.text_frame, [(MILESTONE_LINE, 6.75, False, GREY)])

lbl = add_box("TC1 items label", 4300000, 640000, 1400000, 200000, anchor=MSO_ANCHOR.TOP)
add_par(lbl.text_frame, [("Items", 7.5, True, GREY)], first=True)
items = add_box("TC1 items", 4300000, 840000, 1400000, 330000)
add_par(items.text_frame, [("5", 11, True, GREY_DARK)], first=True)

lbl = add_box("TC1 SAS label", 5800000, 640000, 2500000, 200000, anchor=MSO_ANCHOR.TOP)
add_par(lbl.text_frame, [("SAS status", 7.5, True, GREY)], first=True)
sas = add_box("TC1 SAS status", 5800000, 840000, 2500000, 330000)
add_par(sas.text_frame, [(SUMMARY_SAS, 11, True, GREEN)], first=True)

lbl = add_box("TC1 PHY label", 8500000, 640000, 3692000, 200000, anchor=MSO_ANCHOR.TOP)
add_par(lbl.text_frame, [("PHY Specs status", 7.5, True, GREY)], first=True)
phy = add_box("TC1 PHY status", 8500000, 840000, 3692000, 330000)
add_par(phy.text_frame, [(SUMMARY_PHY, 11, True, MID_BLUE)], first=True)

# Table: band row, header row, one row per item.
col_widths = [1050000, 2642000, 1900000, 1000000, 1000000, 1000000, 800000, 1200000, 900000]
assert sum(col_widths) == 11492000
rows_n = 2 + len(ROWS)
gf = new_slide.shapes.add_table(rows_n, len(HEADERS), Emu(350000), Emu(1450000),
                                Emu(sum(col_widths)), Emu(3000000))
gf.name = "TC1 task table"
tbl = gf.table
tbl.first_row = False
tbl.horz_banding = False
for i, w in enumerate(col_widths):
    tbl.columns[i].width = Emu(w)


def set_cell(cell, lines, fill=None, color=GREY_DARK, bold=False, size=10, align=PP_ALIGN.LEFT, link=None):
    cell.margin_left = Emu(60000)
    cell.margin_right = Emu(40000)
    cell.margin_top = Emu(20000)
    cell.margin_bottom = Emu(20000)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    if fill:
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor.from_string(fill)
    tf = cell.text_frame
    tf.word_wrap = True
    for n, line in enumerate(lines):
        para = tf.paragraphs[0] if n == 0 else tf.add_paragraph()
        para.alignment = align
        run = para.add_run()
        run.text = line
        run.font.name = "Calibri"
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = RGBColor.from_string(color)
        if link and n == 0:
            run.hyperlink.address = link


# Band row.
band = tbl.cell(0, 0)
band.merge(tbl.cell(0, len(HEADERS) - 1))
set_cell(band, [BAND], fill=LIGHT_BLUE, color=NAVY, bold=True, size=10)
tbl.rows[0].height = Emu(300000)

# Header row.
for c, h in enumerate(HEADERS):
    set_cell(tbl.cell(1, c), [h], fill=NAVY, color=WHITE, bold=True, size=10)
tbl.rows[1].height = Emu(380000)

# Data rows.
STATUS_STYLE = {
    "Uploaded": (FILL_OK, GREEN, True),
    "Pending": (FILL_PENDING, MID_BLUE, True),
    "Missing": (FILL_MISSING, RED, True),
}
for r, (key, est, owners, phy_status, phy_eta, sas_status, sas_due, dev, fc) in enumerate(ROWS, start=2):
    set_cell(tbl.cell(r, 0), [key], color=MID_BLUE, bold=True, link=JIRA + key)
    set_cell(tbl.cell(r, 1), [est])
    set_cell(tbl.cell(r, 2), list(owners))
    for c, val in ((3, phy_status), (5, sas_status)):
        fill, color, bold = STATUS_STYLE.get(val, (None, GREY_DARK, False))
        set_cell(tbl.cell(r, c), [val], fill=fill, color=color, bold=bold)
    set_cell(tbl.cell(r, 4), [phy_eta])
    set_cell(tbl.cell(r, 6), [sas_due])
    set_cell(tbl.cell(r, 7), [dev])
    fill, color, bold = STATUS_STYLE.get(fc, (None, GREY_DARK, False))
    set_cell(tbl.cell(r, 8), [fc], fill=fill, color=color, bold=bold)
    tbl.rows[r].height = Emu(450000)

# Put the new TC1 slide at position 27, replacing the old one (deck order: TC1 27, STC 28, CPUR 29-31).
sld_ids = prs.slides._sldIdLst
old_id = list(sld_ids)[26]
new_id = list(sld_ids)[-1]
sld_ids.remove(new_id)
sld_ids.insert(26, new_id)
old_rid = old_id.rId
sld_ids.remove(old_id)
prs.part.drop_rel(old_rid)

prs.save(DST)
print("saved", DST, "slides:", len(prs.slides))
