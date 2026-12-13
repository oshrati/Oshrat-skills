import copy
import html
import re
import sys

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

# usage: build_cpur_slides.py <CPUR email html> <this week> <last week>
SRC = r"C:\Users\omelnik\.copilot\bt-2029\deck\2029 BT CDT.orig.pptx"
DST = r"C:\Users\omelnik\.copilot\bt-2029\deck\2029 BT CDT.cpur-slides.pptx"
EMAIL, THIS_WEEK, LAST_WEEK = sys.argv[1], sys.argv[2], sys.argv[3]

NAVY, BLUE, LIGHT_BLUE = "1C2F4A", "1B5DC1", "C9D8F0"
GREEN, MID_BLUE, GREY_DARK, GREY = "2F9E62", "3B82D9", "4A5260", "6B7587"
RED = "C0392B"
SEP = " \u00b7 "
ROWS_PER_SLIDE = 14

raw = open(EMAIL, encoding="utf-8").read()
text = html.unescape(raw).replace("\xa0", " ")


def clean(fragment):
    value = html.unescape(re.sub(r"<[^>]+>", "", fragment)).replace("\xa0", " ")
    return re.sub(r"\s+", " ", value).strip()


def summary(pattern):
    match = re.search(pattern, text)
    if not match:
        sys.exit(f"summary not found in email: {pattern}")
    return match.groups()


def count_of(label):
    """Any of the 3/4 summary-card categories may be omitted when its count is 0."""
    m = re.search(rf"(\d+) {re.escape(label)}(?=[ \u00b7<])", text)
    return str(int(m.group(1))) if m else "0"


done, in_progress, new = count_of("done"), count_of("in progress"), count_of("new")
pulled, no_change, no_dates = count_of("pulled in"), count_of("no change"), count_of("no dates")
(plan_finish,) = summary(r"font-size:24px;color:#1C2F4A;font-weight:bold;\">(WW[^<]+)<")
last_plan, plan_delta = summary(r"last week (WW[^<\u00b7]+?) \u00b7 (-?\d+) days")
total = int(done) + int(in_progress) + int(new)

email_rows = []
for tr in re.findall(r"<tr[^>]*>(.*?)</tr>", raw, re.S):
    cells = [clean(c) for c in re.findall(r"<t[dh][^>]*>(.*?)</t[dh]>", tr, re.S)]
    if len(cells) == 7 and cells[0].startswith("BT-"):
        email_rows.append(cells)
assert len(email_rows) == total == int(pulled) + int(no_change) + int(no_dates), "row/summary mismatch"
keys = [row[0] for row in email_rows]

prs = Presentation(SRC)
s27, s28, s29 = prs.slides[28], prs.slides[29], prs.slides[30]  # live positions 29, 30, 31 (TC1=27, STC=28)
tbl27 = next(sh for sh in s27.shapes if sh.name == "CPUR task table")
tbl28 = next(sh for sh in s28.shapes if sh.name == "CPUR task table")
tbl29 = next(sh for sh in s29.shapes if sh.name == "CPUR task table")
title28 = next(sh for sh in s28.shapes if sh.name == "Title 1")

# Row templates from the live deck layout, keyed by Jira key.
pool = {}
for shape, slide in ((tbl27, s27), (tbl28, s28), (tbl29, s29)):
    for tr in shape._element.iter(qn("a:tr")):
        cells = tr.findall(qn("a:tc"))
        key = "".join(t.text or "" for t in cells[0].iter(qn("a:t"))).strip()
        if key.startswith("BT-"):
            pool.setdefault(key, (tr, slide.part))
missing = [k for k in keys if k not in pool]
assert not missing, f"no template row for {missing}"


def copy_row(key, dst_part):
    tr, src_part = pool[key]
    new_tr = copy.deepcopy(tr)
    for link in new_tr.iter(qn("a:hlinkClick")):
        rid = link.get(qn("r:id"))
        if rid is None:
            continue
        target = src_part.rels[rid].target_ref
        link.set(qn("r:id"), dst_part.relate_to(target, RT.HYPERLINK, is_external=True))
    return new_tr


def set_text(shape, value, color=None):
    tf = shape.text_frame
    paragraphs = tf.paragraphs
    for extra in paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    para = paragraphs[0]
    runs = para.runs
    if runs:
        run = runs[0]
        run.text = value
        for other in runs[1:]:
            other._r.getparent().remove(other._r)
    else:
        run = para.add_run()
        run.text = value
    if color:
        run.font.color.rgb = RGBColor.from_string(color)


def new_slide(layout):
    slide = prs.slides.add_slide(layout)
    for ph in list(slide.placeholders):
        ph._element.getparent().remove(ph._element)
    return slide


def add_table(src_shape, dst_slide, row_keys, header_this, header_last):
    gf = copy.deepcopy(src_shape._element)
    tbl = gf.find(".//" + qn("a:tbl"))
    header = copy.deepcopy(next(tbl.iter(qn("a:tr"))))
    for tr in tbl.findall(qn("a:tr")):
        tbl.remove(tr)
    tbl.append(header)
    for key in row_keys:
        tbl.append(copy_row(key, dst_slide.part))
    gf.find(".//" + qn("p:cNvPr")).set("id", str(dst_slide.shapes._next_shape_id))
    gf.find(".//" + qn("p:cNvPr")).set("name", "CPUR task table")
    dst_slide.shapes._spTree.append(gf)
    table = next(sh for sh in dst_slide.shapes if sh.name == "CPUR task table").table
    set_text(table.cell(0, 4), header_this)
    set_text(table.cell(0, 5), header_last)
    for r, key in enumerate(row_keys, start=1):
        values = next(row for row in email_rows if row[0] == key)
        for c, value in enumerate(values):
            color = None
            if c == 6 and value.startswith("-"):
                color = GREEN
            elif c == 6 and value.startswith("+"):
                color = RED
            set_text(table.cell(r, c), value, color)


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
    for value, size, bold, color in runs:
        run = para.add_run()
        run.text = value
        run.font.name = "Calibri"
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = RGBColor.from_string(color)
    return para


# Slide 27: summary text boxes plus the first 14 rows.
slide_a = new_slide(s27.slide_layout)
title = add_box(slide_a, "CPUR summary title", 0, 120627, 7991011, 430000, fill=NAVY)
add_par(title.text_frame, [("CPUR weekly indicator", 15, True, "FFFFFF")], first=True)
add_par(title.text_frame, [("BT-538425 CPUR", 8.25, False, LIGHT_BLUE)])
badge = add_box(slide_a, "CPUR summary week", 7991011, 120627, 4200989, 430000, fill=BLUE, margin_left=0)
add_par(badge.text_frame, [(THIS_WEEK, 12, True, "FFFFFF")], first=True, align=PP_ALIGN.CENTER)

status_lbl = add_box(slide_a, "CPUR status label", 0, 640000, 3900000, 200000, anchor=MSO_ANCHOR.TOP)
add_par(status_lbl.text_frame, [(f"Task status ({total} tasks)", 7.5, True, GREY)], first=True)
status = add_box(slide_a, "CPUR task status", 0, 840000, 3900000, 330000)
add_par(status.text_frame, [
    (f"{done} done", 11, True, GREEN), (SEP, 11, False, GREY),
    (f"{in_progress} in progress", 11, True, MID_BLUE), (SEP, 11, False, GREY),
    (f"{new} new", 11, True, GREY_DARK),
], first=True)

end_lbl = add_box(slide_a, "CPUR end date label", 4300000, 640000, 3500000, 200000, anchor=MSO_ANCHOR.TOP)
add_par(end_lbl.text_frame, [("End date vs last week", 7.5, True, GREY)], first=True)
end_box = add_box(slide_a, "CPUR end date changes", 4300000, 840000, 3500000, 330000)
add_par(end_box.text_frame, [
    (f"{pulled} pulled in", 11, True, GREEN), (SEP, 11, False, GREY),
    (f"{no_change} no change", 11, True, MID_BLUE), (SEP, 11, False, GREY),
    (f"{no_dates} no dates", 11, True, GREY_DARK),
], first=True)

plan_lbl = add_box(slide_a, "CPUR plan finish label", 8000000, 640000, 4192000, 200000, anchor=MSO_ANCHOR.TOP)
add_par(plan_lbl.text_frame, [("Plan finish (latest task end)", 7.5, True, GREY)], first=True)
plan = add_box(slide_a, "CPUR plan finish", 8000000, 840000, 4192000, 480000, anchor=MSO_ANCHOR.TOP)
add_par(plan.text_frame, [(plan_finish, 13.5, True, NAVY)], first=True)
add_par(plan.text_frame, [(f"last week {last_plan}{SEP}{plan_delta} days", 6.75, False, GREY)])

add_table(tbl27, slide_a, keys[0:ROWS_PER_SLIDE], f"This week {THIS_WEEK}", f"Last week {LAST_WEEK}")

# Slide 28: next 14 rows, same title layout as the live slide.
slide_b = new_slide(s28.slide_layout)
slide_b.shapes._spTree.append(copy.deepcopy(title28._element))
set_text(slide_b.shapes[0], f"CPUR ({THIS_WEEK}) - P0 & P1 (2 of 3)")
add_table(tbl28, slide_b, keys[ROWS_PER_SLIDE:2 * ROWS_PER_SLIDE],
          f"This week {THIS_WEEK}", f"Last week {LAST_WEEK}")

# Slide 29: the remaining rows (P1 and P2 only; P3/P4 are not committed).
slide_c = new_slide(s29.slide_layout)
slide_c.shapes._spTree.append(copy.deepcopy(title28._element))
set_text(slide_c.shapes[0], f"CPUR ({THIS_WEEK}) - P1 to P2 (3 of 3)")
add_table(tbl29, slide_c, keys[2 * ROWS_PER_SLIDE:], f"This week {THIS_WEEK}", f"Last week {LAST_WEEK}")

# Replace old slides 29-31 with the new ones (deck order: TC1 27, STC 28, CPUR 29-31).
sld_ids = prs.slides._sldIdLst
ids = list(sld_ids)
old_ids, new_ids = ids[28:31], ids[31:34]
for el in old_ids:
    rid = el.rId
    sld_ids.remove(el)
    prs.part.drop_rel(rid)
for i, el in enumerate(new_ids):
    sld_ids.remove(el)
    sld_ids.insert(28 + i, el)

prs.save(DST)
print("rows:", total, "| summary:", done, in_progress, new, "|", pulled, no_change, no_dates,
      "| plan:", plan_finish, last_plan, plan_delta)
print("saved", DST, "slides:", len(prs.slides))
