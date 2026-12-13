#!/usr/bin/env python3
"""
2029 BT Delivery Plan - management indicator (HTML email).

Pulls the Jira estimations labelled BCP_2029 that belong to one Target Product
Milestones (default: the WCSP-6440 / WCSP-6586 and Eagle Peak STC ones in MILESTONE_KEYS; "not requested" ones are left out), computes the
SAS / PHY Specs (Jira "PSR Status") delivery indicators and renders an Outlook-safe HTML email.

FC WW = "end date (migrated 2)" of the estimation's DEV feature(s), found by walking
Estimation -> Epic -> Feature (or Epic -> Story -> Feature) (the estimation itself carries no end date);
shown as "Missing" when none of them has one.

Usage:
    python 2029_indicators_email.py               # build, save HTML, send to REPORT_TO
    python 2029_indicators_email.py --no-send     # build + save HTML only
    python 2029_indicators_email.py --display     # open the mail in Outlook without sending
    python 2029_indicators_email.py --to a@x.com;b@y.com
    python 2029_indicators_email.py --milestone WCSP-6587   # another milestone ("all" = no filter)
    python 2029_indicators_email.py --today 2026-11-10      # simulate another date

Requires: requests, python-dotenv, pywin32 (Outlook), and in .env:
    JIRA_URL (or JIRA_CLOUD_URL), JIRA_EMAIL, JIRA_API_TOKEN
"""
from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys
import warnings
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from html import escape
from urllib.parse import quote
from zoneinfo import ZoneInfo

import requests
import urllib3
from dotenv import load_dotenv

warnings.filterwarnings("ignore")
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.abspath(os.path.join(HERE, "..", ".."))
OUT_DIR = os.path.join(HERE, "output")
load_dotenv(os.path.join(ROOT, ".env"))
load_dotenv()


def _shared_env(path: str = r"C:\temp\Oshrat_VS\.env") -> dict:
    """Fallback credentials: 'Jira Cloud' (URL) and 'Jira_PAT_TOKEN' (Cloud API token) lines of the shared .env."""
    found = {}
    try:
        with open(path, encoding="utf-8") as fh:
            for line in fh:
                key, sep, value = line.partition("=")
                if sep and not key.lstrip().startswith("#"):
                    found[key.strip().lower()] = value.strip().strip("\"'")
    except OSError:
        pass
    return found


_SHARED = _shared_env()
JIRA_BASE = (os.getenv("JIRA_CLOUD_URL") or _SHARED.get("jira cloud") or os.getenv("JIRA_URL") or "").strip().rstrip("/")
JIRA_EMAIL = (os.getenv("JIRA_EMAIL") or "oshrat.dotan@intel.com").strip()
JIRA_API_TOKEN = (os.getenv("JIRA_API_TOKEN") or _SHARED.get("jira_pat_token") or "").strip()
MILESTONE_KEYS = ["WCSP-6440", "WCSP-6586", "WCSP-6593", "WCSP-6500", "WCSP-6529", "WCSP-6530", "WCSP-6501",
                  "WCSP-6531", "WCSP-6502", "WCSP-6503", "WCSP-6498", "WCSP-6587"]
REPORT_TO = (os.getenv("REPORT_TO") or "").strip()  # CPUR report default recipient(s): empty - fill in the draft
PRODUCT_TO = (os.getenv("PRODUCT_TO") or
              "Vainroj, Eduardo <eduardo.vainroj@intel.com>; Noymeier, Yair <yair.noymeier@intel.com>; "
              "Gur, Yaron <yaron.gur@intel.com>; Sofrin, Ziv <ziv.sofrin@intel.com>; "
              "Shtalrid, Udi <udi.shtalrid@intel.com>").strip()  # product (STC/TC1/A0) reports default recipients
REPORT_CC = (os.getenv("REPORT_CC") or JIRA_EMAIL).strip()  # product reports default CC: the report runner
EXTRA_EPIC_DATES_KEYS = {"BT-538425"}  # also show each epic's own end date under the FC WW cell for these estimations

LABEL = "BCP_2029"
JQL = f'labels = "{LABEL}" ORDER BY key ASC'
DUE_SOON_DAYS = 14
INACTIVE_STATUSES = {"not requested", "not committed", "closed", "canceled", "cancelled"}  # not part of the plan -> left out
STRUCTURE_TITLE = "2029 BT Delivery Plan - Structure - Jira"
STRUCTURE_URL = ("https://jira.idoc.intel.com/jira/apps/94d5de1a-112d-4549-bd03-5f910d5fd27b/"
                 "880424a7-af14-4c77-b446-5ef9feee797a/structure/board/2086?layout=single")

# Jira field display name -> key used below (ids are resolved at runtime, they differ per site)
FIELD_NAMES = {
    "sas": "SAS Status",
    "psr": "PSR Status",
    "sas_due": "SAS Due Date",
    "system_owner": "System Owner",
    "phy_owner": "PHY owner",
    "phy_eta": "PHY Spec ETA",
    "milestone": "Target Product Milestone Summary",
    "milestone_key": "Target Product Milestone",
    "comment": "High-level_comment",
    "end_date": "end date (migrated 2)",  # lives on the Feature level
}

# --------------------------------------------------------------------------- palette
NAVY, BLUE, INK, MUTED = "#1C2F4A", "#1B5DC1", "#1F2430", "#6B7587"
BORDER, HEAD_BG, STRIPE, PAGE_BG = "#DFE6F1", "#EDF4FF", "#F8FAFC", "#F3F5F7"
FONT = "Calibri, Arial, sans-serif"
PAGE_WIDTH = 1220                 # email width in px
INNER_WIDTH = PAGE_WIDTH - 48     # content width inside the 24px side paddings
TABLE_FONT = 14                   # base text size of the data table
BAR_WIDTH = 280                   # SAS / PHY Specs stacked bars
STATUS_COL = BAR_WIDTH + 24       # a bar column = bar + side paddings

# state -> (label, bar colour, bar text, soft fill, soft text)
STATE = {
    "done":     ("uploaded",      "#2F9E62", "#FFFFFF", "#DFF6E7", "#0F5A35"),
    "reviewed": ("reviewed",      "#8FD0A8", "#0F3F27", "#EAF8EF", "#1B6B43"),
    "ontrack":  ("pending",       "#3B82D9", "#FFFFFF", "#EAF2FF", "#1B4F9C"),
    "soon":     ("due \u2264 2 wks", "#F2B134", "#3D2A00", "#FFF1CC", "#7A5200"),
    "delayed":  ("delayed",       "#D64545", "#FFFFFF", "#FBE3E3", "#8A1F1F"),
    "nodate":   ("missing date",  "#A33232", "#FFFFFF", "#FBE3E3", "#8A1F1F"),
    "na":       ("N/A",           "#C9D1DC", "#4A5260", "#F3F5F7", "#7B8494"),
}
BAR_ORDER = ["done", "reviewed", "ontrack", "soon", "delayed", "nodate"]  # N/A is not counted in the bars


# --------------------------------------------------------------------------- Intel work weeks
def _wk1_start(year: int) -> date:
    """Intel WW01 is the Sunday-start week that contains January 1st."""
    jan1 = date(year, 1, 1)
    return jan1 - timedelta(days=(jan1.weekday() + 1) % 7)


def intel_ww(d: date) -> tuple[int, int]:
    year = d.year + 1 if d >= _wk1_start(d.year + 1) else d.year
    return year, (d - _wk1_start(year)).days // 7 + 1


def ww_label(d: date | None) -> str:
    if not d:
        return "\u2014"
    year, week = intel_ww(d)
    return f"WW{week}'{year % 100:02d}"


def ww_start(year: int, week: int) -> date:
    return _wk1_start(year) + timedelta(weeks=week - 1)


def parse_milestone_ww(text: str) -> tuple[int, int] | None:
    m = re.search(r"ww\s*0?(\d{1,2})\s*'\s*(\d{2})", text or "", re.I)
    return (2000 + int(m.group(2)), int(m.group(1))) if m else None


# --------------------------------------------------------------------------- Jira access
def _proxies(url: str) -> dict:
    cmd = f"[System.Net.WebRequest]::DefaultWebProxy.GetProxy([Uri]'{url}').AbsoluteUri"
    try:
        out = subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", cmd],
            capture_output=True, check=True, text=True, timeout=10,
        ).stdout.strip()
    except (OSError, subprocess.SubprocessError):
        return {}
    return {} if not out or out.rstrip("/") == url.rstrip("/") else {"https": out}


class Jira:
    def __init__(self) -> None:
        if not (JIRA_BASE and JIRA_EMAIL and JIRA_API_TOKEN):
            sys.exit("Missing JIRA_URL / JIRA_EMAIL / JIRA_API_TOKEN in .env")
        self.proxies = _proxies(JIRA_BASE)
        tenant = requests.get(f"{JIRA_BASE}/_edge/tenant_info", headers={"Accept": "application/json"},
                              verify=False, proxies=self.proxies, timeout=30)
        tenant.raise_for_status()
        self.api = f"https://api.atlassian.com/ex/jira/{tenant.json()['cloudId']}/rest/api/3/"

    def get(self, resource: str, **params):
        r = requests.get(self.api + resource, params=params, headers={"Accept": "application/json"},
                         auth=(JIRA_EMAIL, JIRA_API_TOKEN), verify=False, proxies=self.proxies, timeout=120)
        r.raise_for_status()
        return r.json()

    def search(self, jql: str, fields: list[str]) -> list[dict]:
        issues, token = [], None
        while True:
            params = {"jql": jql, "fields": ",".join(fields), "maxResults": 100}
            if token:
                params["nextPageToken"] = token
            page = self.get("search/jql", **params)
            issues += page.get("issues", [])
            token = page.get("nextPageToken")
            if page.get("isLast", True) or not token:
                return issues


# --------------------------------------------------------------------------- data model
@dataclass
class Item:
    key: str
    summary: str
    status: str
    sas: str
    psr: str
    sas_due: date | None
    system_owner: str
    phy_owner: str
    assignee: str
    phy_eta: date | None
    milestone: str
    milestone_key: str
    comment: str
    epics: list = field(default_factory=list)
    fc_date: date | None = None
    epic_dates: list = field(default_factory=list)  # [(epic_key, epic_summary, end_date, epic_assignee, epic_status, features)]
    # features = [(feature_key, feature_summary, end_date, feature_assignee, feature_status)] - only for EXTRA_EPIC_DATES_KEYS
    state: str = ""
    psr_state: str = ""
    eta_state: str = ""

    @property
    def inactive(self) -> bool:
        return self.status.strip().lower() in INACTIVE_STATUSES


@dataclass
class Program:
    name: str
    milestone_text: str
    milestone_key: str
    ww: tuple[int, int] | None
    items: list
    tag: str = ""


def _first(fields: dict, ids: list[str]):
    for fid in ids:
        value = fields.get(fid)
        if value not in (None, "", [], {}):
            return value
    return None


def _person(v) -> str:
    return v.get("displayName", "") if isinstance(v, dict) else ""


def _option(v) -> str:
    return v.get("value", "") if isinstance(v, dict) else (str(v) if v else "")


def _date(v) -> date | None:
    try:
        return date.fromisoformat(str(v)[:10]) if v else None
    except ValueError:
        return None


def _adf_text(node) -> str:
    if node is None:
        return ""
    if isinstance(node, list):
        return "".join(_adf_text(n) for n in node)
    kind = node.get("type")
    if kind == "text":
        return node.get("text", "")
    if kind == "hardBreak":
        return "\n"
    return _adf_text(node.get("content")) + ("\n" if kind in ("paragraph", "heading", "listItem") else "")


def _local_tz(jira: Jira):
    """End dates are stored as UTC instants (= local midnight), so convert with the Jira profile time zone."""
    try:
        return ZoneInfo(jira.get("myself").get("timeZone") or "")
    except Exception:  # profile zone unknown / no tz database -> machine time zone
        return datetime.now().astimezone().tzinfo


def _local_date(value, tz) -> date | None:
    if not value:
        return None
    for fmt in ("%Y-%m-%dT%H:%M:%S.%f%z", "%Y-%m-%dT%H:%M:%S%z"):
        try:
            return datetime.strptime(str(value), fmt).astimezone(tz).date()
        except ValueError:
            continue
    return _date(value)


def _linked(issues: list[dict], child_type: str) -> dict[str, list[str]]:
    """issue key -> keys of its outward-linked children of the given issue type."""
    children = defaultdict(list)
    for issue in issues:
        for link in issue["fields"].get("issuelinks") or []:
            target = link.get("outwardIssue")
            if target and target["fields"]["issuetype"]["name"] == child_type:
                children[issue["key"]].append(target["key"])
    return children


def _fetch_keys(jira: Jira, keys, fields: list[str]) -> list[dict]:
    keys, found = sorted(set(keys)), []
    for start in range(0, len(keys), 50):
        found += jira.search(f"key in ({','.join(keys[start:start + 50])})", fields)
    return found


def _not_in_plan(fields: dict) -> bool:
    """Epics that are not requested/committed: by Jira status, or marked in the title, e.g. 'CPUR PHASE P3 ... (Not Committed)'."""
    status = (fields.get("status") or {}).get("name", "")
    return status.strip().lower() in INACTIVE_STATUSES or bool(re.search(r"\((not committed|not requested)\)", fields.get("summary") or "", re.I))


def attach_fc_dates(jira: Jira, items: list[Item], end_ids: list[str]) -> None:
    """FC date = latest end date of the item's DEV features (any dated feature if none is a DEV one)."""
    tz = _local_tz(jira)
    epics = _fetch_keys(jira, {e for i in items for e in i.epics}, ["issuelinks", "summary", "assignee", "status"] + end_ids)
    epic_fields = {e["key"]: e["fields"] for e in epics}
    not_in_plan = {k for k, f in epic_fields.items() if _not_in_plan(f)}
    epic_features = _linked(epics, "Feature")  # some epics link their features directly
    epic_stories = _linked(epics, "Story")
    stories = _fetch_keys(jira, {s for v in epic_stories.values() for s in v}, ["issuelinks"])
    story_features = _linked(stories, "Feature")
    feature_keys = {k for v in epic_features.values() for k in v} | {k for v in story_features.values() for k in v}
    features = {f["key"]: f["fields"] for f in _fetch_keys(jira, feature_keys, ["summary", "assignee", "status"] + end_ids)}

    def linked_features(epic: str) -> list[str]:
        return epic_features.get(epic, []) + [k for s in epic_stories.get(epic, []) for k in story_features.get(s, [])]

    for item in items:
        dated = []
        for epic in item.epics:
            if epic in not_in_plan:
                continue
            for key in linked_features(epic):
                end = _local_date(_first(features.get(key, {}), end_ids), tz)
                if end:
                    dated.append((features[key].get("summary") or "", end))
        dev = [end for summary, end in dated if re.match(r"\s*\[DEV\]", summary, re.I)]
        item.fc_date = max(dev or [end for _, end in dated], default=None)
        if item.key in EXTRA_EPIC_DATES_KEYS:
            item.epic_dates = []
            for epic in item.epics:
                if epic in not_in_plan:
                    continue
                epic_end = _local_date(_first(epic_fields.get(epic, {}), end_ids), tz)
                if not epic_end:
                    continue
                epic_feature_list = [
                    (fkey, features.get(fkey, {}).get("summary") or "", _local_date(_first(features.get(fkey, {}), end_ids), tz),
                     _person(features.get(fkey, {}).get("assignee")), (features.get(fkey, {}).get("status") or {}).get("name", ""))
                    for fkey in linked_features(epic)
                ]
                item.epic_dates.append((epic, epic_fields.get(epic, {}).get("summary") or "", epic_end,
                                         _person(epic_fields.get(epic, {}).get("assignee")),
                                         (epic_fields.get(epic, {}).get("status") or {}).get("name", ""), epic_feature_list))


def fetch_items(milestone_keys: list[str] | None) -> list[Item]:
    jira = Jira()
    by_name = defaultdict(list)
    for f in jira.get("field"):
        by_name[f["name"]].append(f["id"])
    ids = {key: by_name.get(name, []) for key, name in FIELD_NAMES.items()}
    for key, found in ids.items():
        if not found:
            print(f"\u26a0\ufe0f  Jira field '{FIELD_NAMES[key]}' not found - column will be empty")

    wanted = ["summary", "status", "assignee", "issuelinks"] + \
             [i for key, found in ids.items() if key != "end_date" for i in found]
    items = []
    for raw in jira.search(JQL, wanted):
        f = raw["fields"]
        epics = [link[side]["key"] for link in f.get("issuelinks") or [] for side in ("outwardIssue", "inwardIssue")
                 if side in link and link[side]["fields"]["issuetype"]["name"] == "Epic"]
        comment = _first(f, ids["comment"])
        milestone_ids = _first(f, ids["milestone_key"]) or []
        items.append(Item(
            key=raw["key"],
            summary=f.get("summary") or "",
            status=(f.get("status") or {}).get("name", ""),
            sas=_option(_first(f, ids["sas"])),
            psr=_option(_first(f, ids["psr"])),
            sas_due=_date(_first(f, ids["sas_due"])),
            system_owner=_person(_first(f, ids["system_owner"])),
            phy_owner=_person(_first(f, ids["phy_owner"])),
            assignee=_person(f.get("assignee")),
            phy_eta=_date(_first(f, ids["phy_eta"])),
            milestone=str(_first(f, ids["milestone"]) or "").strip(),
            milestone_key=milestone_ids[0] if isinstance(milestone_ids, list) and milestone_ids else "",
            comment=" ".join(_adf_text(comment.get("content")).split()) if isinstance(comment, dict) else "",
            epics=epics,
        ))
    print(f"   {len(items)} items carry the label", end="")
    if milestone_keys:
        wanted_keys = {k.upper() for k in milestone_keys}
        items = [i for i in items if i.milestone_key.upper() in wanted_keys]
        print(f", {len(items)} belong to {', '.join(milestone_keys)}", end="")
    left_out = [i for i in items if i.inactive]
    items = [i for i in items if not i.inactive]
    print(f", {len(left_out)} 'not requested' left out" if left_out else "")
    attach_fc_dates(jira, items, ids["end_date"])
    return items


# --------------------------------------------------------------------------- analysis
def sas_state(item: Item, today: date) -> str:
    if item.sas == "Uploaded":
        return "done"
    if item.sas == "Reviewed":
        return "reviewed"
    if item.sas == "Pending":
        if not item.sas_due:
            return "nodate"
        days = (item.sas_due - today).days
        return "delayed" if days < 0 else "soon" if days <= DUE_SOON_DAYS else "ontrack"
    return "na"


def psr_state(item: Item) -> str:
    return {"Uploaded": "done", "Reviewed": "reviewed", "Pending": "ontrack"}.get(item.psr, "na")


def eta_state(item: Item, today: date) -> str:
    """Colour state of the PHY spec ETA: the same rules as the SAS due date, driven by the PHY Specs status."""
    state = psr_state(item)
    if state != "ontrack":
        return state
    if not item.phy_eta:
        return "nodate"
    days = (item.phy_eta - today).days
    return "delayed" if days < 0 else "soon" if days <= DUE_SOON_DAYS else "ontrack"


def build_programs(items: list[Item]) -> list[Program]:
    groups = defaultdict(list)
    for item in items:
        groups[item.milestone].append(item)
    programs = []
    for text, members in groups.items():
        ww = parse_milestone_ww(text)
        name = re.sub(r"\s*ww\s*\d{1,2}\s*'\s*\d{2}\s*$", "", text, flags=re.I).strip() or text or "No milestone"
        comments = Counter(i.comment for i in members if i.comment)
        tag, count = comments.most_common(1)[0] if comments else ("", 0)
        programs.append(Program(
            name=name, milestone_text=text, ww=ww, items=members,
            milestone_key=next((i.milestone_key for i in members if i.milestone_key), ""),
            tag=tag if count >= 3 else "",  # a comment shared by most items is program-level, not shown per row
        ))
    far = date(2100, 1, 1)
    programs.sort(key=lambda p: ww_start(*p.ww) if p.ww else far)
    return programs


def item_sort_key(item: Item):
    """Table order: by FC work week (earliest first); estimations without an FC date come last."""
    return item.fc_date or date(2100, 1, 1), item.key


def rel_days(days: int) -> str:
    if days == 0:
        return "today"
    if days == 1:
        return "tomorrow"
    if days == -1:
        return "1 day late"
    if days > 0:
        return f"in {days} days" if days < 14 else f"in {days // 7} wks"
    return f"{-days} days late" if days > -14 else f"{-days // 7} wks late"


# --------------------------------------------------------------------------- html helpers
def esc(text) -> str:
    return escape(str(text if text is not None else ""), quote=True)


def fs(size=13, color=INK, bold=False, extra="") -> str:
    weight = "font-weight:bold;" if bold else ""
    return f"font-family:{FONT};font-size:{size}px;color:{color};{weight}{extra}"


def apportion(counts: list[int], total_px: int, min_px: int = 20) -> list[int]:
    total = sum(counts)
    px = [max(min_px, int(c * total_px / total)) for c in counts]
    px[px.index(max(px))] += total_px - sum(px)
    return px


def stacked_bar(counts: dict, width: int, height: int = 22) -> str:
    segments = [(s, counts[s]) for s in BAR_ORDER if counts.get(s)]
    if not segments:
        return f'<span style="{fs(12, MUTED)}">\u2014</span>'
    widths = apportion([n for _, n in segments], width)
    cells = "".join(
        f'<td width="{w}" height="{height}" align="center" bgcolor="{STATE[s][1]}" '
        f'style="{fs(12, STATE[s][2], True, f"line-height:{height}px;")}">{n}</td>'
        for (s, n), w in zip(segments, widths))
    return (f'<table cellpadding="0" cellspacing="0" border="0" width="{width}" style="border-collapse:collapse;">'
            f"<tr>{cells}</tr></table>")


def para(content: str, size=13, color=INK, bold=False, before=0, after=0, extra="") -> str:
    """Outlook (Word engine) ignores padding on div/p, so spacing is done with margins on <p>."""
    return f'<p style="margin:{before}px 0 {after}px 0;{fs(size, color, bold, extra)}">{content}</p>'


def tint(row_html: str, bg: str) -> str:
    """Outlook ignores <tr bgcolor>; put the colour on every cell that has none of its own."""
    return re.sub(r"<td(?![^>]*bgcolor)", f'<td bgcolor="{bg}"', row_html)


def caption(counts: dict) -> str:
    """Counts under a bar, in the same order / wording / colours as the bar segments (N/A is not counted)."""
    parts = [f"{counts[s]} {STATE[s][0]}".replace(" ", "&nbsp;") for s in BAR_ORDER if counts.get(s)]  # wrap between items only
    return para(" &middot; ".join(parts), 11, MUTED, before=4) if parts else ""


def link(item_key: str) -> str:
    return (f'<a href="{JIRA_BASE}/browse/{esc(item_key)}" style="{fs(TABLE_FONT, BLUE, True)}text-decoration:none;">'
            f"{esc(item_key)}</a>")


def section(title: str, sub: str = "") -> str:
    return f"""
<tr><td style="padding:28px 24px 10px 24px;">
  <table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;">
    <tr><td style="{fs(17, NAVY, True)}">{title}</td>
        <td align="right" style="{fs(12, MUTED)}">{sub}</td></tr>
    <tr><td colspan="2" height="2" bgcolor="{BORDER}" style="font-size:1px;line-height:2px;">&nbsp;</td></tr>
  </table>
</td></tr>"""


# --------------------------------------------------------------------------- email sections
@dataclass
class Report:
    items: list
    programs: list
    today: date


def counts_of(items, getter) -> dict:
    return dict(Counter(getter(i) for i in items))


def analyse(items: list[Item], today: date) -> Report:
    for item in items:
        item.state, item.psr_state, item.eta_state = sas_state(item, today), psr_state(item), eta_state(item, today)
    return Report(items=items, programs=build_programs(items), today=today)


def product_of(name: str) -> str:
    """'EgP STC RTL0.8', 'EgP STC/CnJ IH' or 'EgP/CnJ STC IH' -> 'EgP STC' (the product a milestone belongs to)."""
    m = re.match(r"\s*(EgP)(?:/\S+)?\s+([^\s/]+)", name or "", re.I)
    return f"{m.group(1)} {m.group(2)}" if m else (name or "Other").strip()


def report_title(programs: list) -> str:
    """'2029 BT Delivery Plan - EgP STC' when all milestones belong to one product."""
    products = {product_of(p.name) for p in programs}
    if len(products) == 1:
        return f"2029 BT Delivery Plan - {products.pop()}"
    return "2029 BT Delivery Plan"


def render_header(r: Report) -> str:
    return f"""
<tr><td bgcolor="{NAVY}" style="padding:0;">
  <table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;">
    <tr>
      <td bgcolor="{NAVY}" valign="middle" style="padding:16px 24px;{fs(26, '#FFFFFF', True)}">{esc(report_title(r.programs))}</td>
      <td bgcolor="{NAVY}" width="170" align="right" valign="middle" style="padding:12px 24px 12px 0;">
        <table cellpadding="0" cellspacing="0" border="0" align="right" style="border-collapse:collapse;">
          <tr><td bgcolor="{BLUE}" align="center" style="padding:6px 18px;{fs(18, '#FFFFFF', True)}">{esc(ww_label(r.today))}</td></tr>
          <tr><td align="right" style="padding-top:5px;{fs(11, '#C9D8F0')}">{r.today.strftime('%A, %d %b %Y')}</td></tr>
        </table>
      </td>
    </tr>
  </table>
</td></tr>"""


def render_programs(r: Report) -> str:
    def row(title_html: str, items: list, bg: str) -> str:
        sas = counts_of(items, lambda i: i.state)
        psr = counts_of(items, lambda i: i.psr_state)
        return tint(f"""
    <tr bgcolor="{bg}">
      <td valign="top" style="padding:12px 12px;border-bottom:1px solid {BORDER};">{title_html}</td>
      <td valign="top" align="center" style="padding:12px 4px;border-bottom:1px solid {BORDER};{fs(15, NAVY, True)}">{len(items)}</td>
      <td valign="top" style="padding:12px 10px;border-bottom:1px solid {BORDER};">{stacked_bar(sas, BAR_WIDTH)}{caption(sas)}</td>
      <td valign="top" style="padding:12px 10px;border-bottom:1px solid {BORDER};">{stacked_bar(psr, BAR_WIDTH)}{caption(psr)}</td>
    </tr>""", bg)

    single = len(r.programs) == 1  # one milestone -> the "All programs" total would just repeat the program row
    rows = [] if single else [row(para("All programs", 14, NAVY, True) + para(f"{len(r.items)} estimations", 12, MUTED), r.items, HEAD_BG)]
    for p in r.programs:
        key_link = (f' <a href="{JIRA_BASE}/browse/{esc(p.milestone_key)}" style="{fs(11, BLUE)}font-weight:normal;text-decoration:none;">'
                    f"{esc(p.milestone_key)}</a>" if p.milestone_key else "")
        lines = [para(f"{esc(p.name)}{key_link}", 14, NAVY, True)]
        if p.ww:
            weeks = (ww_start(*p.ww) - (r.today - timedelta(days=(r.today.weekday() + 1) % 7))).days // 7
            lines.append(para(f"Milestone <b>{esc(ww_label(ww_start(*p.ww)))}</b>"
                              f'{f" &middot; {weeks} WW to go" if weeks >= 0 else " &middot; passed"}', 12, MUTED))
        rows.append(row("".join(lines), p.items, "#FFFFFF"))
    return section("SAS &amp; Specs status" if single else "SAS &amp; Specs status by program") + f"""
<tr><td style="padding:0 24px;">
  <table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;border:1px solid {BORDER};">
    {tint(f'''<tr bgcolor="{HEAD_BG}">
      <td width="{INNER_WIDTH - 56 - 2 * STATUS_COL}" style="padding:9px 12px;{fs(12, NAVY, True)}">Program / milestone</td>
      <td width="56" align="center" style="padding:9px 4px;{fs(12, NAVY, True)}">Items</td>
      <td width="{STATUS_COL}" style="padding:9px 10px;{fs(12, NAVY, True)}">SAS status</td>
      <td width="{STATUS_COL}" style="padding:9px 10px;{fs(12, NAVY, True)}">PHY Specs status</td>
    </tr>''', HEAD_BG)}{"".join(rows)}
  </table>
</td></tr>"""


def _cell(text_html: str, state: str, bold=True) -> str:
    _, _, _, soft, color = STATE[state]
    bg = "" if state == "ontrack" else f' bgcolor="{soft}"'
    return (f'<td align="center" valign="middle"{bg} style="padding:8px 6px;border-bottom:1px solid {BORDER};'
            f'{fs(TABLE_FONT, color, bold)}">{text_html}</td>')


def _date_cell(day: date | None, state: str, today: date) -> str:
    """Work-week cell coloured by its state (SAS due and PHY spec ETA share this); due-soon / late ones get a hint."""
    if not day:
        missing = state == "nodate"
        return _cell("Missing date" if missing else "&mdash;",
                     "nodate" if missing else state if state in ("done", "reviewed") else "na", missing)
    hint = rel_days((day - today).days) if state in ("delayed", "soon") else ""
    return _cell(esc(ww_label(day)) + (para(hint, TABLE_FONT - 2, STATE[state][4]) if hint else ""), state)


def render_detail(r: Report, programs: list) -> str:
    fixed = (  # header, width in px (None = takes the remaining width), alignment
        ("Key", 94, "left"), ("Estimation", None, "left"), ("System / PHY Owner", 148, "left"),
        ("PHY Specs status", 80, "center"), ("PHY spec ETA", 74, "center"), ("SAS status", 80, "center"),
        ("SAS due", 74, "center"), ("Dev owner", 116, "left"), ("FC WW", 76, "center"),
    )
    spare = INNER_WIDTH - sum(w for _, w, _ in fixed if w)
    columns = [(h, w or spare, a) for h, w, a in fixed]
    header = tint("".join(
        f'<td width="{w}" align="{a}" style="padding:9px 8px;{fs(TABLE_FONT, NAVY, True)}">{h}</td>' for h, w, a in columns), HEAD_BG)
    dash = f'<span style="{fs(TABLE_FONT, "#9AA3B2")}">&mdash;</span>'
    body = []
    for p in programs:
        sub = f" &middot; milestone {esc(ww_label(ww_start(*p.ww)))}" if p.ww else ""
        body.append(tint(f'<tr bgcolor="#E3ECFA"><td colspan="{len(columns)}" style="padding:8px 10px;{fs(TABLE_FONT + 1, NAVY, True)}">{esc(p.name)}'
                         f'<span style="{fs(TABLE_FONT, MUTED)}">{sub} &middot; {len(p.items)} items</span></td></tr>', "#E3ECFA"))
        for n, item in enumerate(sorted(p.items, key=item_sort_key)):
            bg = "#FFFFFF" if n % 2 == 0 else STRIPE
            owners = []  # system owner first, the PHY owner (always labelled) under it
            if item.system_owner:
                owners.append(para(esc(item.system_owner), TABLE_FONT, INK))
            if item.phy_owner:
                owners.append(para(f"PHY: {esc(item.phy_owner)}", TABLE_FONT - 1, MUTED if item.system_owner else INK))
            owner_html = "".join(owners) or dash

            sas_text = {"NA": "N/A"}.get(item.sas, item.sas or "\u2014")
            psr_text = {"NA": "N/A"}.get(item.psr, item.psr or "\u2014")
            sas_state_for_cell = item.state if item.state in ("done", "reviewed", "na") else "ontrack"
            fc = (f'<td align="center" valign="middle" style="padding:8px 6px;border-bottom:1px solid {BORDER};'
                  f'{fs(TABLE_FONT, INK, True)}">{esc(ww_label(item.fc_date))}</td>') if item.fc_date else \
                _cell("Missing", "nodate")  # same red cell as a missing SAS due / PHY ETA date
            body.append(tint(f"""
    <tr bgcolor="{bg}">
      <td valign="middle" style="padding:8px 8px;border-bottom:1px solid {BORDER};">{link(item.key)}</td>
      <td valign="middle" style="padding:8px 8px;border-bottom:1px solid {BORDER};{fs(TABLE_FONT + 1, INK)}">{esc(item.summary)}</td>
      <td valign="middle" style="padding:8px 8px;border-bottom:1px solid {BORDER};">{owner_html}</td>
      {_cell(esc(psr_text), item.psr_state)}
      {_date_cell(item.phy_eta, item.eta_state, r.today)}
      {_cell(esc(sas_text), sas_state_for_cell)}
      {_date_cell(item.sas_due, item.state, r.today)}
      <td valign="middle" style="padding:8px 8px;border-bottom:1px solid {BORDER};{fs(TABLE_FONT, INK)}">{esc(item.assignee) if item.assignee else dash}</td>
      {fc}
    </tr>""", bg))
            for epic, epic_summary, end, _epic_assignee, _epic_status, _epic_features in item.epic_dates:  # one extra row per epic, indented under its estimation
                body.append(tint(f"""
    <tr bgcolor="{bg}">
      <td valign="middle" style="padding:4px 8px 4px 24px;border-bottom:1px solid {BORDER};">{link(epic)}</td>
      <td valign="middle" style="padding:4px 8px;border-bottom:1px solid {BORDER};{fs(TABLE_FONT - 1, MUTED, False, "font-style:italic;")}">{esc(epic_summary)}</td>
      <td colspan="6" style="padding:4px 8px;border-bottom:1px solid {BORDER};">&nbsp;</td>
      <td align="center" valign="middle" style="padding:4px 6px;border-bottom:1px solid {BORDER};{fs(TABLE_FONT - 1, INK)}">{esc(ww_label(end))}</td>
    </tr>""", bg))
    items = [i for p in programs for i in p.items]
    jql = f'labels = "{LABEL}" AND key in ({",".join(i.key for i in items)})'
    jira_link = f'<a href="{JIRA_BASE}/issues/?jql={quote(jql)}" style="color:{BLUE};text-decoration:none;">Open in Jira</a>'
    p = programs[0]
    key_link = (f' <a href="{JIRA_BASE}/browse/{esc(p.milestone_key)}" style="{fs(12, BLUE)}font-weight:normal;text-decoration:none;">'
                f"{esc(p.milestone_key)}</a>" if p.milestone_key else "")
    ww = f" &middot; Milestone {esc(ww_label(ww_start(*p.ww)))}" if p.ww else ""
    title = f"{esc(p.name)}{key_link}<span style=\"{fs(13, MUTED)}font-weight:normal;\">{ww} &middot; {len(items)} items</span>"
    return section(title, jira_link) + f"""
<tr><td style="padding:0 24px;">
  <table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;border:1px solid {BORDER};">
    <tr bgcolor="{HEAD_BG}">{header}</tr>{"".join(body)}
  </table>
</td></tr>"""


def render_footer() -> str:
    return f"""
<tr><td style="padding:24px 24px 26px 24px;">
  <a href="{STRUCTURE_URL}" style="{fs(13, BLUE, True)}text-decoration:none;">{esc(STRUCTURE_TITLE)}</a>
</td></tr>"""


# --------------------------------------------------------------------------- CPUR-only week-over-week report
HISTORY_PATH = os.path.join(HERE, "cpur_history.json")
CPUR_PAGE_WIDTH = 1118             # narrower than PAGE_WIDTH - fewer, more compact columns
CPUR_INNER_WIDTH = CPUR_PAGE_WIDTH - 48


def _load_history() -> dict[str, dict[str, str | None]]:
    try:
        with open(HISTORY_PATH, encoding="utf-8") as fh:
            return json.load(fh)
    except (OSError, ValueError):
        return {}


def _save_history(history: dict, today: date, snapshot: dict[str, dict]) -> None:
    history[today.isoformat()] = {
        k: {"end": v["end"].isoformat() if v.get("end") else None, "status": v.get("status") or ""}
        for k, v in snapshot.items()
    }
    with open(HISTORY_PATH, "w", encoding="utf-8") as fh:
        json.dump(history, fh, indent=2, sort_keys=True)


def _last_snapshot(history: dict, today: date) -> tuple[date, dict] | None:
    """Latest snapshot at least 6 days old (closest match to 'a week ago')."""
    cutoff = today - timedelta(days=6)
    best = None
    for day_str, snap in history.items():
        day = date.fromisoformat(day_str)
        if day <= cutoff and (best is None or day > best[0]):
            best = (day, snap)
    return best


def _last_week_value(history: dict, today: date, key: str) -> date | None:
    best = _last_snapshot(history, today)
    if not best:
        return None
    v = best[1].get(key)
    end = v.get("end") if isinstance(v, dict) else v  # dict = current schema, plain string = pre-status snapshot
    return date.fromisoformat(end) if end else None


def _last_week_status(history: dict, today: date, key: str) -> str | None:
    best = _last_snapshot(history, today)
    if not best:
        return None
    v = best[1].get(key)
    return v.get("status") if isinstance(v, dict) else None


def _last_snapshot_date(history: dict, today: date) -> date | None:
    """The date of the snapshot `_last_week_value` would use, for the 'Last week' column header."""
    best = _last_snapshot(history, today)
    return best[0] if best else None


def _status_badge(status: str, prev_status: str | None = None) -> str:
    s = (status or "").strip().lower()
    was = (f'<p style="margin:2px 0 0 0;{fs(TABLE_FONT - 3, MUTED)}">was {esc(prev_status)}</p>'
           if prev_status and prev_status.strip().lower() != s else "")
    if s in ("done", "closed", "resolved", "complete", "completed"):
        bg, color = STATE["done"][3], STATE["done"][4]
    elif s in ("in progress", "in review", "ongoing"):
        bg, color = STATE["ontrack"][3], STATE["ontrack"][4]
    else:  # "New" / anything else -> plain text, no badge
        return (f'<td align="center" valign="middle" style="padding:8px 6px;border-bottom:1px solid {BORDER};'
                f'{fs(TABLE_FONT, MUTED)}">{esc(status) if status else "&mdash;"}{was}</td>')
    return (f'<td align="center" valign="middle" bgcolor="{bg}" style="padding:6px 10px;border-bottom:1px solid {BORDER};'
            f'{fs(TABLE_FONT - 1, color, True)}">{esc(status)}{was}</td>')


def _change_cell(end: date | None, prev: date | None) -> str:
    if not end or not prev:
        return (f'<td align="center" valign="middle" style="padding:8px 6px;border-bottom:1px solid {BORDER};">'
                f'<span style="{fs(TABLE_FONT, "#9AA3B2")}">&mdash;</span></td>')
    diff = (end - prev).days
    if diff == 0:
        return (f'<td align="center" valign="middle" style="padding:8px 6px;border-bottom:1px solid {BORDER};'
                f'{fs(TABLE_FONT - 1, MUTED)}">0d</td>')
    bg, color = (STATE["delayed"][3], STATE["delayed"][4]) if diff > 0 else (STATE["done"][3], STATE["done"][4])
    return (f'<td align="center" valign="middle" bgcolor="{bg}" style="padding:6px 10px;border-bottom:1px solid {BORDER};'
            f'{fs(TABLE_FONT - 1, color, True)}">{"+" if diff > 0 else ""}{diff}d</td>')


def render_cpur_table(items: list[Item], today: date, history: dict, snapshot: dict[str, dict]) -> str:
    """Key, Task, Assignee, Status, end date this/last week and the day-delta between them."""
    last_week = _last_snapshot_date(history, today)
    fixed = (("Key", 116, "left"), ("Task", None, "left"), ("Assignee", 140, "left"), ("Status", 100, "center"),
             ("This week", 90, "center"), ("Last week", 90, "center"), ("End change", 90, "center"))
    spare = CPUR_INNER_WIDTH - sum(w for _, w, _ in fixed if w)
    columns = [(h, w or spare, a) for h, w, a in fixed]
    sub_header = {
        "This week": f'<p style="margin:2px 0 0 0;{fs(TABLE_FONT - 1, BLUE, True)}">{esc(ww_label(today))}</p>',
        "Last week": f'<p style="margin:2px 0 0 0;{fs(TABLE_FONT - 1, MUTED)}">{esc(ww_label(last_week)) if last_week else "no data"}</p>',
    }
    header = tint("".join(
        f'<td width="{w}" align="{a}" style="padding:9px 8px;{fs(TABLE_FONT, NAVY, True)}">{h}{sub_header.get(h, "")}</td>'
        for h, w, a in columns), HEAD_BG)
    dash = f'<span style="{fs(TABLE_FONT, "#9AA3B2")}">&mdash;</span>'

    def end_cell(end: date | None, bold=True) -> str:
        return (f'<td align="center" valign="middle" style="padding:8px 6px;border-bottom:1px solid {BORDER};'
                f'{fs(TABLE_FONT, INK, bold)}">{esc(ww_label(end))}</td>') if end else _cell("Missing", "nodate")

    def last_week_cell(key: str, end: date | None, status: str) -> tuple[str, str]:
        snapshot[key] = {"end": end, "status": status}
        prev = _last_week_value(history, today, key)
        cell = (f'<td align="center" valign="middle" style="padding:8px 6px;border-bottom:1px solid {BORDER};'
                f'{fs(TABLE_FONT, MUTED)}">{esc(ww_label(prev)) if prev else dash}</td>')
        return cell, _change_cell(end, prev)

    body, keys = [], []
    for n, item in enumerate(items):
        bg = "#FFFFFF" if n % 2 == 0 else STRIPE
        keys.append(item.key)
        last_week_td, change_td = last_week_cell(item.key, item.fc_date, item.status)
        body.append(tint(f"""
    <tr bgcolor="{bg}">
      <td valign="middle" style="padding:8px 8px;border-bottom:1px solid {BORDER};">{link(item.key)}</td>
      <td valign="middle" style="padding:8px 8px;border-bottom:1px solid {BORDER};{fs(TABLE_FONT + 1, INK, True)}">{esc(item.summary)}</td>
      <td valign="middle" style="padding:8px 8px;border-bottom:1px solid {BORDER};{fs(TABLE_FONT, INK)}">{esc(item.assignee) if item.assignee else dash}</td>
      {_status_badge(item.status, _last_week_status(history, today, item.key))}
      {end_cell(item.fc_date)}
      {last_week_td}
      {change_td}
    </tr>""", bg))
        for epic, epic_summary, end, epic_assignee, epic_status, epic_features in item.epic_dates:  # one extra row per epic, indented under its estimation
            keys.append(epic)
            last_week_td, change_td = last_week_cell(epic, end, epic_status)
            body.append(tint(f"""
    <tr bgcolor="{bg}">
      <td valign="middle" style="padding:4px 8px 4px 24px;border-bottom:1px solid {BORDER};">{link(epic)}</td>
      <td valign="middle" style="padding:4px 8px;border-bottom:1px solid {BORDER};{fs(TABLE_FONT, INK)}">{esc(epic_summary)}</td>
      <td valign="middle" style="padding:4px 8px;border-bottom:1px solid {BORDER};{fs(TABLE_FONT, INK)}">{esc(epic_assignee) if epic_assignee else dash}</td>
      {_status_badge(epic_status, _last_week_status(history, today, epic))}
      {end_cell(end, bold=False)}
      {last_week_td}
      {change_td}
    </tr>""", bg))
            for fkey, fsummary, fend, fassignee, fstatus in epic_features:  # one extra row per feature, indented under its epic
                keys.append(fkey)
                last_week_td, change_td = last_week_cell(fkey, fend, fstatus)
                body.append(tint(f"""
    <tr bgcolor="{bg}">
      <td valign="middle" style="padding:4px 8px 4px 40px;border-bottom:1px solid {BORDER};">{link(fkey)}</td>
      <td valign="middle" style="padding:4px 8px;border-bottom:1px solid {BORDER};{fs(TABLE_FONT - 1, MUTED, False, "font-style:italic;")}">{esc(fsummary)}</td>
      <td valign="middle" style="padding:4px 8px;border-bottom:1px solid {BORDER};{fs(TABLE_FONT - 1, MUTED)}">{esc(fassignee) if fassignee else dash}</td>
      {_status_badge(fstatus, _last_week_status(history, today, fkey))}
      {end_cell(fend, bold=False)}
      {last_week_td}
      {change_td}
    </tr>""", bg))
    jql = f'key in ({",".join(keys)})'
    jira_link = f'<a href="{JIRA_BASE}/issues/?jql={quote(jql)}" style="color:{BLUE};text-decoration:none;">Open in Jira</a>'
    title = f"Plan details<span style=\"{fs(13, MUTED)}font-weight:normal;\"> ({len(keys)} items)</span>"
    return section(title, jira_link) + f"""
<tr><td style="padding:0 24px;">
  <table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;border:1px solid {BORDER};">
    <tr bgcolor="{HEAD_BG}">{header}</tr>{"".join(body)}
  </table>
</td></tr>"""


def render_cpur_header(items: list[Item], today: date) -> str:
    subtitle = " &middot; ".join(f"{esc(i.key)} {esc(i.summary)}" for i in items)
    return f"""
<tr><td bgcolor="{NAVY}" style="padding:0;">
  <table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;">
    <tr>
      <td bgcolor="{NAVY}" valign="middle" style="padding:16px 24px;">
        {para("2029 BT Delivery Plan &ndash; CPUR weekly indicator", 24, "#FFFFFF", True)}
        {para(subtitle, 13, "#C9D8F0", before=4) if subtitle else ""}
      </td>
      <td bgcolor="{NAVY}" width="170" align="right" valign="middle" style="padding:12px 24px 12px 0;">
        <table cellpadding="0" cellspacing="0" border="0" align="right" style="border-collapse:collapse;">
          <tr><td bgcolor="{BLUE}" align="center" style="padding:6px 18px;{fs(18, '#FFFFFF', True)}">{esc(ww_label(today))}</td></tr>
          <tr><td align="right" style="padding-top:5px;{fs(11, '#C9D8F0')}">{today.strftime('%A, %d %b %Y')}</td></tr>
        </table>
      </td>
    </tr>
  </table>
</td></tr>"""


def _walk_cpur_rows(items: list[Item]) -> list[tuple[str, str, date | None]]:
    """Flatten estimation -> epic -> feature into (key, status, end date) rows, for the summary cards."""
    rows = []
    for item in items:
        rows.append((item.key, item.status, item.fc_date))
        for epic, _epic_summary, end, _epic_assignee, epic_status, epic_features in item.epic_dates:
            rows.append((epic, epic_status, end))
            for fkey, _fsummary, fend, _fassignee, fstatus in epic_features:
                rows.append((fkey, fstatus, fend))
    return rows


def _status_bucket(status: str) -> str:
    s = (status or "").strip().lower()
    if s in ("done", "closed", "resolved", "complete", "completed"):
        return "done"
    if s in ("in progress", "in review", "ongoing"):
        return "in progress"
    return "new"


def _mini_bar(segments: list[tuple[str, int, str, str]], width: int, height: int = 22) -> str:
    """segments: (label, count, bar colour, bar text colour); zero-count segments are skipped."""
    present = [(label, n, bg, color) for label, n, bg, color in segments if n]
    if not present:
        return f'<span style="{fs(12, MUTED)}">&mdash;</span>'
    widths = apportion([n for _, n, _, _ in present], width)
    cells = "".join(
        f'<td width="{w}" height="{height}" align="center" bgcolor="{bg}" '
        f'style="{fs(12, color, True, f"line-height:{height}px;")}">{n}</td>'
        for (_, n, bg, color), w in zip(present, widths))
    return (f'<table cellpadding="0" cellspacing="0" border="0" width="{width}" style="border-collapse:collapse;">'
            f"<tr>{cells}</tr></table>")


def _mini_caption(segments: list[tuple[str, int, str, str]]) -> str:
    parts = [f"{n} {label}".replace(" ", "&nbsp;") for label, n, *_ in segments if n]
    return para(" &middot; ".join(parts), 11, MUTED, before=6) if parts else ""


def _cpur_card(title: str, body_html: str, last: bool) -> str:
    """One of 3 side-by-side cards, each its own bordered box inside a 33%-wide cell."""
    return (f'<td width="33%" valign="top" style="padding:0 {"0" if last else "12px"} 0 0;">'
            f'<table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;border:1px solid {BORDER};">'
            f'<tr><td style="padding:14px 16px;">{para(title, 13, MUTED, True)}{body_html}</td></tr></table></td>')


def render_cpur_cards(rows: list[tuple[str, str, date | None]], history: dict, today: date) -> str:
    bar_width = 260  # fixed width that comfortably fits inside a 33%-wide card at CPUR_PAGE_WIDTH

    status_counts = Counter(_status_bucket(status) for _key, status, _end in rows)
    status_segments = [
        ("done", status_counts.get("done", 0), STATE["done"][1], STATE["done"][2]),
        ("in progress", status_counts.get("in progress", 0), STATE["ontrack"][1], STATE["ontrack"][2]),
        ("new", status_counts.get("new", 0), STATE["na"][1], STATE["na"][2]),
    ]
    status_card = _cpur_card(f"Task status ({len(rows)} tasks)",
                              _mini_bar(status_segments, bar_width) + _mini_caption(status_segments), last=False)

    change_counts = Counter()
    for key, _status, end in rows:
        prev = _last_week_value(history, today, key)
        if not end or not prev:
            change_counts["no dates"] += 1
        elif end > prev:
            change_counts["end later"] += 1
        elif end < prev:
            change_counts["pulled in"] += 1
        else:
            change_counts["no change"] += 1
    change_segments = [
        ("pulled in", change_counts.get("pulled in", 0), STATE["done"][1], STATE["done"][2]),
        ("no change", change_counts.get("no change", 0), STATE["ontrack"][1], STATE["ontrack"][2]),
        ("end later", change_counts.get("end later", 0), STATE["delayed"][1], STATE["delayed"][2]),
        ("no dates", change_counts.get("no dates", 0), STATE["na"][1], STATE["na"][2]),
    ]
    change_card = _cpur_card("End date vs last week",
                             _mini_bar(change_segments, bar_width) + _mini_caption(change_segments), last=False)

    latest = max((end for _key, _status, end in rows if end), default=None)
    prev_latest = max((d for d in (_last_week_value(history, today, key) for key, *_ in rows) if d), default=None)
    if not latest:
        finish_html = para("&mdash;", 22, MUTED, True)
    else:
        finish_html = para(esc(ww_label(latest)), 24, NAVY, True)
        if prev_latest:
            diff = (latest - prev_latest).days
            color = STATE["delayed"][4] if diff > 0 else STATE["done"][4] if diff < 0 else MUTED
            sign = "+" if diff > 0 else ""
            finish_html += para(f"last week {esc(ww_label(prev_latest))} &middot; {sign}{diff} days", 12, color, before=4)
        else:
            finish_html += para("no history yet", 12, MUTED, before=4)
    finish_card = _cpur_card("Plan finish (latest task end)", finish_html, last=True)

    return f"""
<tr><td style="padding:20px 24px 0 24px;">
  <table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;">
    <tr>{status_card}{change_card}{finish_card}</tr>
  </table>
</td></tr>"""


def build_cpur_html(items: list[Item], today: date) -> str:
    history = _load_history()
    snapshot: dict[str, dict] = {}
    rows = _walk_cpur_rows(items)
    cards_html = render_cpur_cards(rows, history, today)
    section_html = render_cpur_table(items, today, history, snapshot)
    _save_history(history, today, snapshot)
    return f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><meta http-equiv="X-UA-Compatible" content="IE=edge">
<title>2029 BT Delivery Plan - CPUR</title></head>
<body style="margin:0;padding:0;background:{PAGE_BG};">
<p style="margin:0;padding:8px 8px 0 8px;{fs(13, INK)}">&nbsp;</p>
<table width="100%" cellpadding="0" cellspacing="0" border="0" bgcolor="{PAGE_BG}"><tr><td align="center" style="padding:18px 8px;">
<table width="{CPUR_PAGE_WIDTH}" cellpadding="0" cellspacing="0" border="0" bgcolor="#FFFFFF" style="border-collapse:collapse;border:1px solid {BORDER};width:{CPUR_PAGE_WIDTH}px;">
{render_cpur_header(items, today)}{cards_html}{section_html}{render_footer()}
</table>
</td></tr></table>
</body></html>"""


def build_html(items: list[Item], today: date) -> str:
    report = analyse(items, today)
    sections = (render_header(report), render_programs(report),
                *(render_detail(report, [p]) for p in report.programs), render_footer())
    return f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><meta http-equiv="X-UA-Compatible" content="IE=edge">
<title>{esc(report_title(report.programs))}</title></head>
<body style="margin:0;padding:0;background:{PAGE_BG};">
<p style="margin:0;padding:8px 8px 0 8px;{fs(13, INK)}">&nbsp;</p>
<table width="100%" cellpadding="0" cellspacing="0" border="0" bgcolor="{PAGE_BG}"><tr><td align="center" style="padding:18px 8px;">
<table width="{PAGE_WIDTH}" cellpadding="0" cellspacing="0" border="0" bgcolor="#FFFFFF" style="border-collapse:collapse;border:1px solid {BORDER};width:{PAGE_WIDTH}px;">
{"".join(sections)}
</table>
</td></tr></table>
</body></html>"""


# --------------------------------------------------------------------------- output
def send_outlook(subject: str, html: str, to: str, cc: str, display: bool, attach: str | None = None) -> None:
    import win32com.client  # pywin32

    mail = win32com.client.Dispatch("Outlook.Application").CreateItem(0)
    mail.To, mail.CC, mail.Subject, mail.HTMLBody = to, cc, subject, html
    if attach:
        mail.Attachments.Add(attach)  # the saved HTML report rides along with every draft
    if display:
        mail.Save()  # keeps a copy in Drafts even if the window is closed
        mail.Display()
        print("\U0001f4e7 Draft opened in Outlook (not sent)")
    else:
        mail.Send()
        print(f"\u2705 Email sent to {to}")


def main() -> None:
    parser = argparse.ArgumentParser(description="2029 BT Delivery Plan management indicator email")
    parser.add_argument("--to", default=None,
                        help="recipients, ';' separated (default: empty for --cpur, otherwise the product report distribution list)")
    parser.add_argument("--cc", default=None, help="CC, ';' separated (default: empty for --cpur, otherwise the report runner)")
    parser.add_argument("--milestone", default=",".join(MILESTONE_KEYS),
                        help=f"Target Product Milestone key(s), comma separated (default {','.join(MILESTONE_KEYS)}; 'all' = every item with the label)")
    parser.add_argument("--product", help="only this product's email, e.g. 'EgP STC', 'EgP TC1', 'EgP A0' (default: all)")
    parser.add_argument("--cpur", action="store_true",
                        help="CPUR-only report: BT-538425 and its epics, with a week-over-week end-date column, instead of the full product emails")
    parser.add_argument("--no-send", action="store_true", help="only save the HTML file")
    parser.add_argument("--display", action="store_true", help="open the mail in Outlook instead of sending")
    parser.add_argument("--today", help="simulate another date (YYYY-MM-DD)")
    args = parser.parse_args()
    to = args.to if args.to is not None else (REPORT_TO if args.cpur else PRODUCT_TO)
    cc = args.cc if args.cc is not None else ("" if args.cpur else REPORT_CC)
    today = date.fromisoformat(args.today) if args.today else date.today()
    milestones = None if args.milestone.strip().lower() == "all" else [k.strip() for k in args.milestone.split(",") if k.strip()]

    print(f"\U0001f50e Fetching Jira items: {JQL}" + (f"  [milestones {', '.join(milestones)}]" if milestones else ""))
    items = fetch_items(milestones)
    if not items:
        sys.exit(f"No items found for milestone(s) {args.milestone}")
    print(f"   {len(items)} items in the report, {sum(1 for i in items if i.fc_date)} with an FC date")

    if args.cpur:
        cpur_items = [i for i in items if i.key in EXTRA_EPIC_DATES_KEYS]
        if not cpur_items:
            sys.exit(f"None of {', '.join(sorted(EXTRA_EPIC_DATES_KEYS))} found among BCP_2029 items")
        html = build_cpur_html(cpur_items, today)
        os.makedirs(OUT_DIR, exist_ok=True)
        path = os.path.join(OUT_DIR, f"2029_Indicators_CPUR_{datetime.now():%Y%m%d_%H%M%S}.html")
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(html)
        rows = sum(1 + len(i.epic_dates) + sum(len(f) for _, _, _, _, _, f in i.epic_dates) for i in cpur_items)
        print(f"\U0001f4be CPUR: {rows} rows -> {path}")
        if args.no_send:
            return
        subject = f"2029 BT Delivery Plan - CPUR | {ww_label(today)}"
        try:
            send_outlook(subject, html, to, cc, args.display, attach=path)
        except ImportError:
            print("pywin32 not installed - HTML file was saved but the email was not sent.")
        return

    groups = defaultdict(list)  # one email per product (STC / TC1 / A0 ...)
    for item in items:
        groups[product_of(re.sub(r"\s*ww\s*\d{1,2}\s*'\s*\d{2}\s*$", "", item.milestone, flags=re.I))].append(item)
    os.makedirs(OUT_DIR, exist_ok=True)
    stamp = f"{datetime.now():%Y%m%d_%H%M%S}"
    for product, group in sorted(groups.items()):
        if args.product and product.lower() != args.product.strip().lower():
            continue
        html = build_html(group, today)
        path = os.path.join(OUT_DIR, f"2029_Indicators_{re.sub(r'[^A-Za-z0-9.-]+', '_', product)}_{stamp}.html")
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(html)
        print(f"\U0001f4be {product}: {len(group)} items -> {path}")
        if args.no_send:
            continue
        subject = f"{report_title(build_programs(group))} | {ww_label(today)}"
        try:
            send_outlook(subject, html, to, cc, args.display, attach=path)
        except ImportError:
            print("pywin32 not installed - HTML file was saved but the email was not sent.")
            return


if __name__ == "__main__":
    main()
