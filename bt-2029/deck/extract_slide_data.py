"""Dump this week's TC1 / STC data as the row/milestone structures the deck builder scripts expect.

Usage: extract_slide_data.py <tc1|stc> [--today YYYY-MM-DD]
Reuses the shared script's fetch/analyse pipeline so states and colours match the email exactly.
"""
import argparse
import importlib.util
import re
import sys
from datetime import date, timedelta

HERE = r"c:\Users\omelnik\.copilot\bt-2029"
spec = importlib.util.spec_from_file_location("ind", HERE + r"\2029_indicators_email.py")
ind = importlib.util.module_from_spec(spec)
sys.modules["ind"] = ind
spec.loader.exec_module(ind)

DASH = "\u2014"


def owner_text(item):
    return item.system_owner or None, item.phy_owner or None


def phy_status(item):
    text = {"NA": "N/A"}.get(item.psr, item.psr or DASH)
    return text, item.psr_state


def phy_eta(item, today):
    state = item.eta_state
    if not item.phy_eta:
        return ("Missing date" if state == "nodate" else DASH), ("nodate" if state == "nodate" else "na"), ""
    hint = ind.rel_days((item.phy_eta - today).days) if state in ("delayed", "soon") else ""
    return ind.ww_label(item.phy_eta), state, hint


def sas_status(item):
    text = {"NA": "N/A"}.get(item.sas, item.sas or DASH)
    state = item.state if item.state in ("done", "reviewed", "na") else "ontrack"
    return text, state


def sas_due(item, today):
    state = item.state
    if not item.sas_due:
        return ("Missing date" if state == "nodate" else DASH), ("nodate" if state == "nodate" else "na"), ""
    hint = ind.rel_days((item.sas_due - today).days) if state in ("delayed", "soon") else ""
    return ind.ww_label(item.sas_due), state, hint


def fc_ww(item):
    return (ind.ww_label(item.fc_date), "plain") if item.fc_date else ("Missing", "nodate")


def row_tuple(item, today):
    sys_owner, phy_owner = owner_text(item)
    phy_t, phy_s = phy_status(item)
    eta_t, eta_s, eta_hint = phy_eta(item, today)
    sas_t, sas_s = sas_status(item)
    due_t, due_s, due_hint = sas_due(item, today)
    fc_t, fc_s = fc_ww(item)
    epics = []
    for epic, epic_summary, end, _ea, _es, _ef in item.epic_dates:
        epics.append((epic, epic_summary, ind.ww_label(end)))
    return dict(key=item.key, est=item.summary, sys=sys_owner, phy_owner=phy_owner,
                phy=(phy_t, phy_s), eta=(eta_t, eta_s, eta_hint), sas=(sas_t, sas_s),
                due=(due_t, due_s, due_hint), dev=item.assignee or DASH, fc=(fc_t, fc_s), epics=epics)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("product", choices=["tc1", "stc"])
    ap.add_argument("--today")
    args = ap.parse_args()
    today = date.fromisoformat(args.today) if args.today else date.today()
    label = "EgP TC1" if args.product == "tc1" else "EgP STC"

    items = ind.fetch_items(ind.MILESTONE_KEYS)
    groups_by_product = {}
    for item in items:
        name = re.sub(r"\s*ww\s*\d{1,2}\s*'\s*\d{2}\s*$", "", item.milestone, flags=re.I)
        groups_by_product.setdefault(ind.product_of(name), []).append(item)
    group = groups_by_product.get(label, [])
    if not group:
        sys.exit(f"no items for {label}")
    report = ind.analyse(group, today)

    print(f"# THIS_WEEK = {ind.ww_label(today)!r}")
    for p in report.programs:
        sas = ind.counts_of(p.items, lambda i: i.state)
        psr = ind.counts_of(p.items, lambda i: i.psr_state)
        sas_caption = ind.caption(sas).replace("&middot;", "\u00b7").replace("&nbsp;", " ")
        psr_caption = ind.caption(psr).replace("&middot;", "\u00b7").replace("&nbsp;", " ")
        sas_caption = re.sub(r"<[^>]+>", "", sas_caption).strip()
        psr_caption = re.sub(r"<[^>]+>", "", psr_caption).strip()
        weeks = ""
        if p.ww:
            w = (ind.ww_start(*p.ww) - (today - timedelta(days=(today.weekday() + 1) % 7))).days // 7
            weeks = f"Milestone {ind.ww_label(ind.ww_start(*p.ww))} \u00b7 {w} WW to go" if w >= 0 else f"Milestone {ind.ww_label(ind.ww_start(*p.ww))} \u00b7 passed"
        print(f"\n## {p.name}  key={p.milestone_key}  items={len(p.items)}")
        print(f"   ww_line={weeks!r}")
        print(f"   sas={sas_caption!r}")
        print(f"   psr={psr_caption!r}")
        for item in sorted(p.items, key=ind.item_sort_key):
            r = row_tuple(item, today)
            print(f"   ROW {r}")


if __name__ == "__main__":
    main()
