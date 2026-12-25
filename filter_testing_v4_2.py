"""
KCC FILTER TESTING AUTOMATION - V4.2

Default:
    python filter_testing_v4_2.py

Inventory only:
    python filter_testing_v4_2.py --dashboard inventory

Picking only:
    python filter_testing_v4_2.py --dashboard picking

Dependencies:
    pip install playwright openpyxl python-docx
    python -m playwright install chromium
"""

from datetime import datetime
from pathlib import Path
from collections import Counter
from time import monotonic
from urllib.parse import urlsplit

import re
import uuid
import argparse

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from playwright.sync_api import sync_playwright, expect

from docx import Document
from docx.shared import Inches, Pt


# ============================================================
# CONFIGURATION
# ============================================================

URL = "https://nonprod-qai-soneparcz.ode.addverb.com/#/"

TABLE = "table.mat-mdc-table:visible"

MAX_PAGES = 200

DASHBOARDS = {
    "picking": "Picking",
    "inventory": "Inventory"
}

OPS = {
    "≃": "Contains",
    "=": "Equals",
    "≠": "Not Equal"
}

COLORS = {
    "PASS": "D9EAD3",
    "FAIL": "F4CCCC",
    "REVIEW": "FFF2CC",
    "ERROR": "FCE5CD",
    "SKIP": "D9E1F2"
}


# ============================================================
# CUSTOM EXCEPTION
# ============================================================

class Review(Exception):
    pass


# ============================================================
# DASHBOARD SELECTION - V4.2
# ============================================================

def selected(argv=None):

    parser = argparse.ArgumentParser(
        description="KCC dashboard filter tests"
    )

    parser.add_argument(
        "--dashboard",
        type=str.lower,
        default="all",
        choices=["all", *DASHBOARDS]
    )

    key = parser.parse_args(argv).dashboard

    if key == "all":
        return list(DASHBOARDS.values())

    return [DASHBOARDS[key]]


# ============================================================
# NORMALIZE VALUES
# ============================================================

def normalize(k, s):

    s = s.strip()

    if k.endswith("number"):
        return s.replace(",", "")

    return s


# ============================================================
# SELECT FILTER OPERATOR
# ============================================================

def choose(page, header, op):

    button = header.locator("button").filter(
        has_text=re.compile(r"^\s*[≃=≠<>≥≤]\s*$")
    )

    if button.count() != 1:
        raise ValueError(
            "Cannot uniquely identify operator"
        )

    if button.inner_text().strip() == op:
        return True

    button.click()

    item = page.get_by_role(
        "menuitem",
        name=re.compile(
            r"^\s*"
            + re.escape(op)
            + r"\s*"
            + OPS[op]
            + r"\s*$",
            re.I
        )
    )

    if not page.get_by_role(
        "menuitem"
    ).first.is_visible():

        page.get_by_role(
            "menuitem"
        ).first.wait_for()

    if item.count() != 1 or not item.is_enabled():

        page.keyboard.press("Escape")
        return False

    item.click()

    page.wait_for_function(
        "(b)=>b.innerText.trim()=== " + repr(op),
        arg=button.element_handle()
    )

    return True


# ============================================================
# AUTOMATIC TEST CASE GENERATION
# ============================================================

def plan(fields, baseline):

    for k, f in fields.items():

        vals = list(
            dict.fromkeys(
                r[k]
                for r in baseline
                if r[k] not in ("", "-")
            )
        )

        cases = []

        # DROPDOWN FILTERS

        if f["select"]:

            cases.extend(
                ("Select", v)
                for v in f["options"]
            )

        elif vals:

            v = vals[0]

            # DATE AND TIME FILTERS

            if "time" in k.lower():

                cases.extend(
                    ("≃", x.split()[0])
                    for x in vals[:2]
                )

                cases.append(
                    ("≃", v.split("/")[0] + "/")
                )

            else:

                # EQUALS AND NOT EQUAL

                cases.extend([
                    ("=", v),
                    ("≠", v)
                ])

                if len(vals) > 1:

                    cases.append(
                        ("=", vals[1])
                    )

                # ZERO VALUE TESTING

                if "0" in vals:

                    cases.append(
                        ("=", "0")
                    )

                # TEXT FILTER TESTING

                if not k.endswith("number"):

                    cases.append(
                        ("≃", v)
                    )

                    for x in vals[:2]:

                        if len(x) > 1:

                            prefix = x[
                                :min(3, len(x) - 1)
                            ]

                            cases.extend([
                                ("≃", prefix),
                                ("=", prefix)
                            ])

                    # CASE SENSITIVITY TESTING

                    if v.lower() != v.upper():

                        cases.extend([
                            ("≃", v.lower()),
                            ("≃", v.upper()),
                            (
                                "=",
                                "ZZQA"
                                + uuid.uuid4().hex[:8]
                            )
                        ])

        # ADDITIONAL SPECIFIC TEST CASES

        extra = {

            "client_idstring": [
                ("≃", "3"),
                ("≃", "30")
            ],

            "quantitystring": [
                ("≃", "2"),
                ("=", "2")
            ],

            "port_idstring": [
                ("=", "0")
            ]
        }

        cases.extend(
            extra.get(k, [])
        )

        # NO USABLE VALUES

        if not cases:

            yield [
                (k, "", "")
            ]

        # REMOVE DUPLICATE TEST CASES

        for op, q in dict.fromkeys(cases):

            yield [
                (k, op, q)
            ]

    # MULTIPLE FILTER TESTING

    combinations = [

        (
            "client_idstring",
            "skustring"
        ),

        (
            "pl_UDF2string",
            "picklist_statusstring"
        ),

        (
            "line_idstring",
            "client_idstring"
        )
    ]

    for a, b in combinations:

        if a in fields and b in fields:

            for r in baseline:

                if all(
                    r[k] not in ("", "-")
                    for k in (a, b)
                ):

                    yield [
                        (a, "=", r[a]),
                        (b, "=", r[b])
                    ]

                    break


# ============================================================
# VALIDATE FILTER RESULTS
# ============================================================

def evaluate(test, baseline, actual, fields=None):

    def matches(row):

        for k, op, q in test:

            v = row[k].casefold()

            q = q.casefold()

            # CONTAINS

            if op == "≃":

                if q not in v:
                    return False

            # EQUALS, NOT EQUAL AND SELECT

            elif (v == q) == (op == "≠"):

                return False

        return True

    def blank(row):

        return any(
            row[k] in ("", "-")
            for k, _, _ in test
        )

    expected = [
        r for r in baseline
        if not blank(r)
        and matches(r)
    ]

    bad = [
        r for r in actual
        if not blank(r)
        and not matches(r)
    ]

    # CONFIRMED FILTER FAILURE

    if bad:

        unexpected = [

            r[k]

            for k, _, _ in test

            for r in bad[:2]
        ]

        return (
            "FAIL",
            len(expected),
            "Unexpected: " + str(unexpected)
        )

    # IGNORE UNRELATED UPDATE TIME CHANGES

    def stable(k):

        label = (
            fields or {}
        ).get(k, {}).get("name", k)

        cleaned = re.sub(
            "[^a-z]",
            "",
            label.lower()
        )

        return cleaned not in (
            "updatetime",
            "updatetimestring",
            "updatedat"
        )

    def counts(rows):

        return Counter(

            tuple(
                sorted(
                    (k, v)

                    for k, v in r.items()

                    if stable(k)
                )
            )

            for r in rows
        )

    # HANDLE MISSING VALUES

    missing = [
        r for r in baseline
        if blank(r)
    ]

    if missing and any(
        op == "≠"
        for _, op, _ in test
    ):

        if counts(actual) == counts(
            expected + missing
        ):

            return (
                "REVIEW",
                len(expected),

                "Missing values included by Not Equal. "
                "Confirm intended blank handling."
            )

    if any(blank(r) for r in actual):

        return (
            "REVIEW",
            len(expected),

            "Returned blank or dash. "
            "Check the missing-value rule."
        )

    wanted = counts(expected)

    got = counts(actual)

    # COMPARE EXPECTED AND ACTUAL RECORDS

    if wanted != got:

        missing_count = sum(
            (wanted - got).values()
        )

        extra_count = sum(
            (got - wanted).values()
        )

        return (
            "REVIEW",
            len(expected),

            f"{missing_count} missing and "
            f"{extra_count} extra rows versus baseline. "
            "Check live changes or incomplete results."
        )

    return (
        "PASS",
        len(expected),

        "All matching rows verified against baseline "
        "(Update Time checked only as a filter)."
    )


# ============================================================
# DASHBOARD CLASS
# ============================================================

class Dashboard:

    def __init__(self, p, name):

        self.p = p

        p.set_default_timeout(8000)

        self.t = p.locator(TABLE)

        self.t.wait_for(
            state="visible"
        )

        # VERIFY PICKING DASHBOARD

        if (
            name == "Picking"
            and not self.t.locator(
                "#pl_idstring"
            ).count()
        ):

            raise Review(
                "Picking table not found"
            )

        # VERIFY INVENTORY DASHBOARD

        if (
            name == "Inventory"

            and not p.get_by_text(
                "Inventory Dashboard",
                exact=True
            ).count()

            and "inventory" not in p.url.lower()
        ):

            raise Review(
                "Cannot verify Inventory Dashboard "
                "title or URL"
            )

        # PAGINATION

        self.nav = p.locator(
            "mat-paginator:visible"
        )

        self.nav.wait_for(
            state="visible"
        )

        self.unpaged = False

        self.label = self.nav.locator(
            ".mat-mdc-paginator-range-label, "
            ".mat-paginator-range-label"
        )

        # AUTOMATIC FILTER DETECTION

        self.fields = self.t.locator(
            "thead th"
        ).evaluate_all(

            r"""
            hs => Object.fromEntries(

                hs.flatMap(h => {

                    const i = h.querySelector(
                        'input,select'
                    );

                    const c = [...h.classList].find(
                        x => x.startsWith('mat-column-')
                    );

                    if (
                        !i ||
                        !i.id ||
                        i.disabled ||
                        /action/i.test(i.id) ||
                        !c
                    ) return [];

                    const btn = [
                        ...h.querySelectorAll('button')
                    ].find(

                        b => /^[≃=≠<>≥≤]$/.test(
                            b.innerText.trim()
                        )
                    );

                    return [[

                        i.id,

                        {

                            name: h.innerText
                                .split('\n')[0]
                                .trim(),

                            cls: c,

                            value: i.value,

                            op: btn?.innerText.trim(),

                            select: !!i.options,

                            options: i.options
                                ? [...i.options]
                                    .filter(
                                        o => o.value &&
                                        !o.disabled
                                    )
                                    .map(o => o.value)
                                : []

                        }

                    ]];

                })

            )
            """
        )

        if (
            not self.fields

            or any(
                f["value"]
                for f in self.fields.values()
            )
        ):

            raise Review(
                "Clear all filters before starting."
            )

        self.requests = []

        self.net = 0

        self.resets = 0

        # TRACK DASHBOARD API REQUESTS

        def track(req):

            if (
                req.method != "POST"

                or urlsplit(
                    req.url
                ).path.rstrip("/")

                != "/autostore/dashboard/get-data"
            ):

                return

            try:

                if req.post_data_json.get("name"):

                    self.requests.append(req)

            except Exception:

                return

        p.on("request", track)


    # ========================================================
    # WAIT FOR TABLE REFRESH
    # ========================================================

    def change(self, action):

        self.requests.clear()

        self.t.evaluate(

            """
            t => {

                window.qaWatch?.disconnect();

                window.qaTime = 0;

                window.qaWatch = new MutationObserver(

                    () => window.qaTime =
                        performance.now()
                );

                window.qaWatch.observe(

                    t.querySelector('tbody') || t,

                    {
                        subtree: true,
                        childList: true,
                        characterData: true
                    }

                );

            }
            """
        )

        action()

        end = monotonic() + 15

        quiet = None

        finished = set()

        while monotonic() < end:

            self.p.wait_for_timeout(75)

            for req in self.requests.copy():

                if req in finished:
                    continue

                if req.failure:

                    raise Review(
                        "Dashboard request failed"
                    )

                if req.timing.get(
                    "responseEnd", -1
                ) < 0:

                    continue

                res = req.response()

                if not res or not res.ok:

                    raise Review(
                        "Dashboard response HTTP "

                        + str(
                            res.status
                            if res
                            else "unknown"
                        )
                    )

                finished.add(req)

                self.net += 1

                quiet = None

            if len(finished) != len(self.requests):

                quiet = None

                continue

            age = self.p.evaluate(

                """
                () => window.qaTime
                    ? performance.now() - window.qaTime
                    : -1
                """
            )

            if self.p.locator(

                "mat-progress-spinner:visible,"
                "mat-progress-bar:visible"

            ).count():

                quiet = None

                continue

            if finished or age >= 0:

                if quiet is None:

                    quiet = monotonic()

                if (
                    monotonic() - quiet > 0.55
                    and (age < 0 or age > 200)
                ):

                    return

        raise Review(
            "No confirmed refresh in 15 seconds"
        )


    # ========================================================
    # CHECK EMPTY RESULTS
    # ========================================================

    def empty(self):

        return (

            self.p.get_by_text(

                re.compile(
                    r"^\s*No Data Found[.!]?\s*$",
                    re.I
                )

            ).first.is_visible()

            and not self.t.locator(
                "tbody tr td.mat-mdc-cell"
            ).count()
        )


    # ========================================================
    # SET PAGE SIZE TO 250
    # ========================================================

    def size(self):

        box = self.nav.get_by_role(
            "combobox"
        )

        if box.count() != 1:

            return "Existing page size"

        if box.inner_text().strip() != "250":

            box.click()

            dropdown = self.p.locator(
                '[role="listbox"]:visible'
            )

            dropdown.wait_for()

            option = dropdown.get_by_role(
                "option",
                name="250",
                exact=True
            )

            if option.count() != 1:

                self.p.keyboard.press("Escape")

                return (
                    "Existing page size "
                    "(250 unavailable)"
                )

            self.change(option.click)

            expect(box).to_contain_text(
                "250"
            )

        return "250"


    # ========================================================
    # RETURN TO FIRST PAGE
    # ========================================================

    def first(self):

        btn = self.nav.get_by_role(
            "button",
            name="First page",
            exact=True
        )

        if btn.count() == 1 and btn.is_enabled():

            self.change(btn.click)


    # ========================================================
    # READ TABLE ROWS
    # ========================================================

    def rows(self):

        batch = self.t.evaluate(

            """
            (t, fields) => [

                ...t.querySelectorAll('tbody tr')

            ]

            .filter(

                r => r.querySelector(
                    'td.mat-mdc-cell'
                )
            )

            .map(

                r => Object.fromEntries(

                    Object.entries(fields).map(

                        ([k, f]) => [

                            k,

                            r.querySelector(

                                'td.' +
                                CSS.escape(f.cls)

                            )?.innerText ?? null

                        ]

                    )

                )

            )
            """,

            self.fields
        )

        if any(
            None in r.values()
            for r in batch
        ):

            raise Review(
                "Missing table cells"
            )

        return batch


    # ========================================================
    # READ ALL PAGES
    # ========================================================

    def snapshot(self, filtered=False):

        self.unpaged = False

        try:

            self.label.wait_for(
                state="visible",
                timeout=1800
            )

        except Exception:

            # HANDLE HIDDEN PAGINATION

            if (
                filtered
                and not self.label.is_visible()
                and not self.empty()
            ):

                batch = self.rows()

                self.p.wait_for_timeout(450)

                if not self.label.is_visible():

                    if (
                        not batch
                        or self.rows() != batch
                    ):

                        raise Review(
                            "No stable results "
                            "or paginator"
                        )

                    self.unpaged = True

                    return [

                        {
                            k: normalize(k, v)
                            for k, v in row.items()
                        }

                        for row in batch

                    ], 1

        # EMPTY RESULTS

        if self.empty():

            if self.label.is_visible():

                numbers = re.findall(
                    r"\d+",

                    self.label.inner_text().replace(
                        ",", ""
                    )
                )

                if (
                    not numbers
                    or int(numbers[-1]) != 0
                ):

                    raise Review(
                        "Empty results but nonzero "
                        "or unreadable pagination"
                    )

            return [], 0

        if not self.label.is_visible():

            raise Review(
                "Missing pagination without "
                "verified empty results"
            )

        self.first()

        data = []

        total = None

        for page_no in range(1, MAX_PAGES + 1):

            label = self.label.inner_text()

            digits = [
                int(x)

                for x in re.findall(
                    r"\d+",
                    label.replace(",", "")
                )
            ]

            if digits in (
                [0, 0],
                [0, 0, 0]
            ):

                start = stop = n = 0

            elif len(digits) == 3:

                start, stop, n = digits

            else:

                raise Review(
                    "Unknown pagination label: "
                    + label
                )

            if total is None:

                total = n

            if (
                total != n
                or (n and start != len(data) + 1)
            ):

                raise Review(
                    "Unexpected pagination range: "
                    + label
                )

            batch = self.rows()

            if len(batch) != (
                stop - start + 1 if n else 0
            ):

                raise Review(
                    f"Paginator {label}, but "
                    f"{len(batch)} HTML rows. "
                    "Check virtual scrolling "
                    "or stale total."
                )

            if any(
                None in r.values()
                for r in batch
            ):

                raise Review(
                    "Missing table cells"
                )

            data.extend(

                {
                    k: normalize(k, v)
                    for k, v in r.items()
                }

                for r in batch
            )

            nxt = self.nav.get_by_role(
                "button",
                name="Next page",
                exact=True
            )

            if len(data) == total:

                if (
                    nxt.count() == 1
                    and nxt.is_enabled()
                ):

                    raise Review(
                        "Next enabled beyond "
                        "reported total"
                    )

                if (
                    not total

                    and not self.p.get_by_text(
                        re.compile(
                            "No Data Found",
                            re.I
                        )

                    ).first.is_visible()
                ):

                    raise Review(
                        "Zero total without confirmed "
                        "No Data Found"
                    )

                return data, page_no

            if (
                nxt.count() != 1
                or not nxt.is_enabled()
            ):

                raise Review(
                    "Next unavailable before "
                    "reported total"
                )

            self.change(nxt.click)

        raise Review(
            "200-page limit reached"
        )


    # ========================================================
    # APPLY AND CLEAR FILTERS
    # ========================================================

    def set_filter(self, k, v):

        if v == "":

            self.resets += 1

        field = self.t.locator(
            "#" + k
        )

        def submit():

            if self.fields[k]["select"]:

                field.select_option(
                    value=v
                )

            else:

                field.fill(v)

                field.press("Enter")

        self.change(submit)

        expect(field).to_have_value(v)


    # ========================================================
    # CHANGE OPERATOR
    # ========================================================

    def operator(self, k, op):

        return choose(

            self.p,

            self.t.locator(
                "thead th."
                + self.fields[k]["cls"]
            ),

            op
        )


# ============================================================
# SAFE FILE SAVING - V4.1
# ============================================================

def save_report(folder, filename, writer):

    target = folder / filename

    stamp = datetime.now().strftime(
        "%H%M%S_%f"
    )

    backup = folder / (

        f"{target.stem}_"
        f"{stamp}_"
        f"{uuid.uuid4().hex[:6]}"
        f"{target.suffix}"
    )

    # FIRST SAVE A SEPARATE COPY

    try:

        writer(backup)

    except OSError as exc:

        print(
            f"WARNING: Could not save {filename}: "
            f"{exc}. Check free space and "
            "folder permissions.",
            flush=True
        )

        return None

    # TRY REPLACING THE ORIGINAL FILE

    try:

        backup.replace(target)

    except OSError as exc:

        # IF EXCEL OR WORD IS OPEN,
        # KEEP THE SEPARATE COPY

        print(
            f"Could not replace {filename} "
            f"({exc}). Latest copy saved as "
            f"{backup}",
            flush=True
        )

        return backup

    return target


# ============================================================
# REPORT ERROR HANDLING - V4.2
# ============================================================

def safe_report(writer, folder, runs):

    try:

        return writer(folder, runs)

    except Exception as exc:

        print(
            f"WARNING: Report generation failed: "
            f"{exc}",
            flush=True
        )

        return None


# ============================================================
# EXCEL REPORT GENERATION
# ============================================================

def report(folder, runs):

    book = Workbook()

    summary = book.active

    summary.title = "Summary"

    summary.append([
        "Dashboard",
        "State",
        "Baseline rows",
        "Planned",
        "Recorded",
        *COLORS,
        "Seconds"
    ])

    # SUMMARY SHEET

    for name, (records, info) in runs.items():

        counts = Counter(
            r[4]
            for r in records
        )

        summary.append([
            name,
            info["State"],
            info.get("Starting rows"),
            info.get("Planned entries"),
            len(records),
            *[counts[x] for x in COLORS],
            info.get("Elapsed seconds")
        ])

    for i in range(1, 12):

        summary.column_dimensions[
            get_column_letter(i)
        ].width = 65 if i == 2 else 18

    for row in list(summary.rows)[1:]:

        row[1].alignment = Alignment(
            wrap_text=True
        )

        summary.row_dimensions[
            row[0].row
        ].height = 65

    # INDIVIDUAL DASHBOARD SHEETS

    for title, (records, info) in runs.items():

        ws = book.create_sheet(title)

        ws.append([
            "Case",
            "Filter",
            "Operator",
            "Input",
            "Result",
            "Expected rows",
            "Actual rows",
            "Pages",
            "Details",
            "Seconds",
            "Screenshot",
            "Read pages (s)",
            "Reset (s)",
            "Dashboard responses",
            "Clears"
        ])

        for r in records:

            ws.append(r)

            for cell in ws[ws.max_row]:

                if isinstance(cell.value, str):

                    cell.data_type = "s"

                cell.alignment = Alignment(
                    wrap_text=True,
                    vertical="top"
                )

            ws.row_dimensions[
                ws.max_row
            ].height = 48

            # COLOUR CODE TEST RESULTS

            ws.cell(
                ws.max_row, 5

            ).fill = PatternFill(
                "solid",
                fgColor=COLORS[r[4]]
            )

            # ADD CLICKABLE SCREENSHOT LINKS

            if r[10]:

                ws.cell(
                    ws.max_row, 11
                ).hyperlink = r[10]

                ws.cell(
                    ws.max_row, 11
                ).style = "Hyperlink"

        widths = [
            8, 31, 24, 32, 13,
            16, 14, 10, 64, 12,
            23, 18, 15, 21, 12
        ]

        for i, width in enumerate(widths, 1):

            ws.column_dimensions[
                get_column_letter(i)
            ].width = width

        ws.auto_filter.ref = ws.dimensions

    # HEADER FORMATTING

    for ws in book:

        ws.freeze_panes = "A2"

        for cell in ws[1]:

            cell.fill = PatternFill(
                "solid",
                fgColor="174561"
            )

            cell.font = Font(
                bold=True,
                color="FFFFFF"
            )

    return save_report(
        folder,
        "results.xlsx",
        book.save
    )


# ============================================================
# WORD REPORT GENERATION
# ============================================================

def word_report(folder, runs):

    doc = Document()

    sec = doc.sections[0]

    sec.left_margin = Inches(0.7)

    sec.right_margin = Inches(0.7)

    sec.top_margin = Inches(0.65)

    sec.bottom_margin = Inches(0.65)

    doc.styles["Normal"].font.size = Pt(11)

    # TITLE

    doc.add_heading(
        "KCC filter test report",
        0
    )

    doc.add_paragraph(
        datetime.now().strftime(
            "%d %B %Y   |   %H:%M"
        )
    )

    # DASHBOARD SUMMARY

    for name, (rows, info) in runs.items():

        doc.add_heading(
            name + " Dashboard",
            1
        )

        doc.add_paragraph(
            info["State"]
        )

        counts = Counter(
            r[4]
            for r in rows
        )

        doc.add_paragraph(

            "   •   ".join(
                f"{x} {counts[x]}"
                for x in COLORS
            )
        )

    doc.add_paragraph(
        "FAIL indicates a returned value that "
        "violates the filter. REVIEW needs "
        "verification. ERROR indicates an "
        "automation or reset problem. "
        "See the latest Excel workbook for "
        "all cases and skipped checks."
    )

    # INDIVIDUAL DISCREPANCIES

    for state in (
        "FAIL",
        "REVIEW",
        "ERROR"
    ):

        for name, (rows, info) in runs.items():

            for r in rows:

                if r[4] != state:

                    continue

                # ONE PAGE PER TEST CASE

                doc.add_page_break()

                doc.add_heading(
                    f"{name} Dashboard  |  "
                    f"Case {r[0]}  |  {state}",
                    1
                )

                # FILTER DETAILS

                doc.add_paragraph(
                    f"Filter: {r[1]}   •   "
                    f"{r[2]}   •   {r[3]}"
                )

                def number(n):

                    if n is not None:

                        return str(n)

                    return "unverified"

                # EXPECTED RESULT

                doc.add_paragraph(
                    f"Expected: {number(r[5])} rows "
                    "matching the filter across "
                    "the starting data."
                )

                # ACTUAL RESULT AND DESCRIPTION

                doc.add_paragraph(
                    f"Actual: {number(r[6])} rows. "
                    f"{r[8][:450]}"
                )

                # EMBED SCREENSHOT

                if (
                    r[10]
                    and (folder / r[10]).exists()
                ):

                    try:

                        pic = doc.add_picture(
                            str(folder / r[10]),
                            width=Inches(7)
                        )

                        if pic.height > Inches(5):

                            pic.width = int(
                                pic.width
                                * Inches(5)
                                / pic.height
                            )

                            pic.height = Inches(5)

                        doc.add_paragraph(
                            r[10],
                            style="Caption"
                        )

                        continue

                    except Exception:

                        pass

                doc.add_paragraph(
                    "Screenshot unavailable."
                )

    return save_report(
        folder,
        "failure_report.docx",
        doc.save
    )


# ============================================================
# GROUP TEST CASES FOR FASTER EXECUTION
# ============================================================

def grouped(tests):

    groups = {}

    combos = []

    for test in tests:

        if len(test) == 1:

            groups.setdefault(
                test[0][:2],
                []
            ).append(test)

        else:

            combos.append(test)

    return [

        x

        for g in groups.values()

        for x in g

    ] + combos


# ============================================================
# EXECUTE INDIVIDUAL DASHBOARD
# ============================================================

def run(page, folder, name, runs):

    page.bring_to_front()

    records = []

    info = {
        "State": "Running"
    }

    runs[name] = (
        records,
        info
    )

    start = monotonic()

    try:

        d = Dashboard(page, name)

        # SET PAGE SIZE

        info["Page size"] = d.size()

        # CAPTURE ORIGINAL UNFILTERED DATA

        baseline, pages = d.snapshot()

        if not baseline:

            raise Review(
                "No starting records. "
                "Check dashboard and filters."
            )

        d.first()

        info.update({
            "Starting rows": len(baseline),
            "Starting pages": pages,
            "Fields found": len(d.fields)
        })

        # GENERATE TEST CASES

        tests = grouped(
            list(
                plan(d.fields, baseline)
            )
        )

        info["Version"] = (
            f"V4.2 | {name} | all pages"
        )

        info["Unfiltered scan seconds"] = round(
            monotonic() - start,
            2
        )

        info["Planned entries"] = len(tests)

        print(info)

        # START TEST EXECUTION

        for num, test in enumerate(tests, 1):

            t = monotonic()

            before_net = d.net

            before_resets = d.resets

            scan = 0

            names = " + ".join(
                d.fields[k]["name"]
                for k, _, _ in test
            )

            operators = " + ".join(
                OPS.get(o, o)
                for _, o, _ in test
            )

            inputs = " + ".join(
                q
                for _, _, q in test
            )

            expected = None

            actual = None

            pages = None

            shot = ""

            status = "SKIP"

            d.unpaged = False

            reason = (
                "No usable values across starting pages"
            )

            stop = False

            print(
                num,
                "/",
                len(tests),
                names,
                operators,
                inputs,
                flush=True
            )

            try:

                if test[0][1]:

                    # APPLY FILTERS

                    for k, op, q in test:

                        if (
                            op != "Select"
                            and not d.operator(k, op)
                        ):

                            reason = (
                                "Operator unavailable"
                            )

                            break

                        d.set_filter(k, q)

                    else:

                        scan_start = monotonic()

                        # READ FILTERED RESULTS

                        result, pages = d.snapshot(
                            filtered=True
                        )

                        scan = round(
                            monotonic() - scan_start,
                            2
                        )

                        # VERIFY FILTER REMAINS ACTIVE

                        for key, operation, value in test:

                            if (
                                d.t.locator(
                                    "#" + key
                                ).input_value()

                                != value
                            ):

                                raise Review(
                                    "Filter value changed "
                                    "during pagination"
                                )

                        actual = len(result)

                        # VALIDATE TEST CASE

                        status, expected, reason = evaluate(
                            test,
                            baseline,
                            result,
                            d.fields
                        )

                        if d.unpaged:

                            reason += (
                                " Paginator hidden. "
                                "Checked all loaded rows "
                                "against the full baseline."
                            )

            except Review as exc:

                status = "REVIEW"

                reason = str(exc)

            except Exception as exc:

                status = "ERROR"

                reason = str(exc)[:350]

            # ================================================
            # SCREENSHOT CAPTURE
            # ================================================

            if status in (
                "REVIEW",
                "FAIL",
                "ERROR"
            ):

                # SCROLL FILTER COLUMN INTO VIEW

                try:

                    d.t.locator(
                        "#" + test[0][0]

                    ).evaluate(

                        """
                        e => e.scrollIntoView({

                            block: 'center',

                            inline: 'center'

                        })
                        """
                    )

                except Exception:

                    pass

                # SAVE SCREENSHOT

                try:

                    shot = (
                        f"{name}_case_{num}.png"
                    )

                    page.screenshot(
                        path=folder / shot,
                        timeout=4000
                    )

                except Exception:

                    shot = ""

            # ================================================
            # OPTIMIZE FILTER RESET
            # ================================================

            keep = (

                status == "PASS"

                and len(test) == 1

                and num < len(tests)

                and len(tests[num]) == 1

                and test[0][:2]
                == tests[num][0][:2]
            )

            reset_start = monotonic()

            try:

                if not keep:

                    if status == "ERROR":

                        page.keyboard.press(
                            "Escape"
                        )

                    # CLEAR FILTER VALUES

                    for k, op, q in reversed(test):

                        if d.t.locator(
                            "#" + k
                        ).input_value():

                            d.set_filter(k, "")

                        # RESTORE ORIGINAL OPERATOR

                        original = d.fields[k].get(
                            "op"
                        )

                        if (
                            original in OPS

                            and not d.operator(
                                k,
                                original
                            )
                        ):

                            raise Review(
                                "Operator restore failed"
                            )

                    # VERIFY FILTERS ARE CLEARED

                    if any(

                        d.t.locator(
                            "#" + k
                        ).input_value()

                        for k, _, _ in test
                    ):

                        raise Review(
                            "Residual input"
                        )

                    d.first()

                    digits = re.findall(

                        r"\d+",

                        d.label.inner_text().replace(
                            ",",
                            ""
                        )
                    )

                    # VERIFY BASELINE IS RESTORED

                    if (
                        not digits

                        or int(digits[-1])
                        != len(baseline)

                        or digits[0] != "1"
                    ):

                        raise Review(
                            "Baseline count or page changed"
                        )

            except Exception as exc:

                # STOP ONLY THE CURRENT DASHBOARD
                # IF A CLEAN RESET CANNOT BE VERIFIED

                stop = True

                info["State"] = (
                    "Stopped. Reset unconfirmed: "
                    + str(exc)[:160]
                )

                if status != "FAIL":

                    status = "ERROR"

                reason = (
                    info["State"]
                    + " | "
                    + reason
                )

                print(info["State"])

            # SCREENSHOT FOR RESET ERRORS

            if stop and not shot:

                try:

                    shot = (
                        f"{name}_case_{num}_reset.png"
                    )

                    page.screenshot(
                        path=folder / shot,
                        timeout=4000
                    )

                except Exception:

                    shot = ""

            # ================================================
            # STORE TEST RESULT
            # ================================================

            records.append([
                num,
                names,
                operators,
                inputs,
                status,
                expected,
                actual,
                pages,
                reason,
                round(monotonic() - t, 2),
                shot,
                scan,
                round(
                    monotonic() - reset_start,
                    2
                ),
                d.net - before_net,
                d.resets - before_resets
            ])

            print(
                status,
                reason[:120],
                flush=True
            )

            if stop:

                break

            # SAVE CHECKPOINT EVERY 10 TEST CASES

            if num % 10 == 0:

                safe_report(
                    report,
                    folder,
                    runs
                )

        else:

            info["State"] = "Finished"

    except Exception as exc:

        # RECORD DASHBOARD FAILURE

        info["State"] = (
            "Stopped: "
            + str(exc)[:300]
        )

        print(info["State"])

    finally:

        # FINAL DASHBOARD STATISTICS

        info["Elapsed seconds"] = round(
            monotonic() - start,
            1
        )

        info["Recorded entries"] = len(records)

        info["Clears performed"] = sum(
            r[14]
            for r in records
        )

        info["Total reset seconds"] = round(
            sum(
                r[12]
                for r in records
            ),
            2
        )

        info["Read pages seconds"] = round(
            sum(
                r[11]
                for r in records
            ),
            2
        )

        safe_report(
            report,
            folder,
            runs
        )

        print(
            info["State"],
            folder
        )


# ============================================================
# MULTIPLE DASHBOARD EXECUTION - V4.2
# ============================================================

def execute(ctx, names, folder):

    runs = {

        name: (
            [],
            {"State": "Pending"}
        )

        for name in names
    }

    tabs = {}

    # RECORD DASHBOARD ERRORS

    def stopped(name, exc):

        state = (
            "Stopped: "
            + str(exc)[:300]
        )

        runs[name][1]["State"] = state

        print(
            name,
            state,
            flush=True
        )

        safe_report(
            report,
            folder,
            runs
        )

    try:

        # ================================================
        # OPEN SELECTED DASHBOARDS
        # ================================================

        for name in names:

            try:

                tab = ctx.new_page()

                tab.goto(
                    URL,
                    wait_until="domcontentloaded"
                )

                if not tabs:

                    prompt = (
                        "Log in and configure the port "
                        "if needed. "
                    )

                else:

                    prompt = ""

                input(

                    prompt

                    + f"Open {name} Dashboard "
                    "in this tab. Clear filters, "
                    "wait for data, then press Enter "
                    "here. Leave tabs open. "
                )

                tabs[name] = tab

            except Exception as exc:

                # CONTINUE OPENING OTHER DASHBOARDS

                stopped(name, exc)

        # ================================================
        # EXECUTE DASHBOARDS SEQUENTIALLY
        # ================================================

        for name, tab in tabs.items():

            print(
                f"Starting {name} Dashboard",
                flush=True
            )

            try:

                # CHECK IF TAB WAS CLOSED

                if tab.is_closed():

                    raise Review(
                        "Dashboard tab closed"
                    )

                # PREVENT PICKING FROM BEING TESTED
                # AS INVENTORY

                if (

                    name == "Inventory"

                    and tab.locator(

                        TABLE + " #pl_idstring"

                    ).count()
                ):

                    raise Review(

                        "Picking table detected "
                        "in Inventory tab"
                    )

                # EXECUTE CURRENT DASHBOARD

                run(
                    tab,
                    folder,
                    name,
                    runs
                )

            except Exception as exc:

                # RECORD FAILURE AND MOVE TO NEXT DASHBOARD

                stopped(name, exc)

    finally:

        # ================================================
        # GENERATE FINAL REPORTS INDEPENDENTLY
        # ================================================

        for label, writer in [

            ("Excel", report),

            ("Word", word_report)
        ]:

            path = safe_report(
                writer,
                folder,
                runs
            )

            print(
                f"Final {label} report:",
                path or "SAVE FAILED"
            )

        # DISPLAY FINAL DASHBOARD STATUS

        for name, (_, info) in runs.items():

            print(
                name,
                info["State"]
            )

    return runs


# ============================================================
# MAIN PROGRAM
# ============================================================

if __name__ == "__main__":

    # READ COMMAND-LINE ARGUMENT

    names = selected()

    # CREATE UNIQUE OUTPUT FOLDER

    folder = (

        Path(__file__).resolve().parent

        / datetime.now().strftime(
            "KCC_v4_2_%Y%m%d_%H%M%S"
        )
    )

    folder.mkdir()

    print(
        "Dashboards:",
        ", ".join(names)
    )

    # START PLAYWRIGHT

    with sync_playwright() as p:

        browser = p.chromium.launch(
            headless=False
        )

        try:

            # SHARED BROWSER SESSION

            ctx = browser.new_context(

                viewport={
                    "width": 1600,
                    "height": 950
                }
            )

            # START AUTOMATION

            execute(
                ctx,
                names,
                folder
            )

        finally:

            browser.close()