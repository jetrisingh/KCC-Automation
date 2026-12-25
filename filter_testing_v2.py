"""KCC Picking Dashboard Filter Testing V2"""

from datetime import datetime
from pathlib import Path
from collections import Counter
from time import monotonic

import re
import uuid

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from playwright.sync_api import sync_playwright, expect


# ==================================================
# PORTAL CONFIGURATION
# ==================================================

URL = "https://nonprod-qai-soneparcz.ode.addverb.com/#/"

TABLE = "table.mat-mdc-table:visible"

OPS = {
    "≃": "Contains",
    "=": "Equals",
    "≠": "Not Equal"
}

MAX_PAGES = 200

COLORS = {
    "PASS": "D9EAD3",
    "FAIL": "F4CCCC",
    "REVIEW": "FFF2CC",
    "ERROR": "FCE5CD",
    "SKIP": "D9E1F2"
}


class Review(Exception):
    pass


# ==================================================
# SELECT FILTER OPERATOR
# ==================================================

def choose(page, header, op):

    button = header.locator("button").filter(
        has_text=re.compile(r"^\s*[≃=≠<>≥≤]\s*$")
    )

    if button.count() != 1:
        raise ValueError("Cannot uniquely identify operator")

    if button.inner_text().strip() == op:
        return True

    button.click()

    item = page.get_by_role(
        "menuitem",
        name=re.compile(
            r"^\s*" + re.escape(op)
            + r"\s*" + OPS[op] + r"\s*$",
            re.I
        )
    )

    if not page.get_by_role("menuitem").first.is_visible():
        page.get_by_role("menuitem").first.wait_for()

    if item.count() != 1 or not item.is_enabled():
        page.keyboard.press("Escape")
        return False

    item.click()

    page.wait_for_function(
        "(b)=>b.innerText.trim()=== " + repr(op),
        arg=button.element_handle()
    )

    return True


# ==================================================
# NORMALISE NUMERIC VALUES
# ==================================================

def normalize(k, s):

    s = s.strip()

    if k.endswith("number"):
        return s.replace(",", "")

    return s


# ==================================================
# AUTOMATIC TEST CASE GENERATION
# ==================================================

def plan(fields, baseline):

    for k, f in fields.items():

        vals = list(
            dict.fromkeys(
                r[k] for r in baseline
                if r[k] not in ("", "-")
            )
        )

        cases = []

        # Dropdown testing

        if f["select"]:

            cases.extend(
                ("Select", v)
                for v in f["options"]
            )

        elif vals:

            v = vals[0]

            # Date and time testing

            if "time" in k.lower():

                cases.extend(
                    ("≃", x.split()[0])
                    for x in vals[:2]
                )

                cases.append(
                    ("≃", v.split("/")[0] + "/")
                )

            else:

                # Equals and Not Equal testing

                cases.extend([
                    ("=", v),
                    ("≠", v)
                ])

                # Second distinct value

                if len(vals) > 1:
                    cases.append(("=", vals[1]))

                # Zero value testing

                if "0" in vals:
                    cases.append(("=", "0"))

                if not k.endswith("number"):

                    # Contains testing

                    cases.append(("≃", v))

                    # Partial matching

                    for x in vals[:2]:

                        if len(x) > 1:

                            prefix = x[:min(3, len(x) - 1)]

                            cases.extend([
                                ("≃", prefix),
                                ("=", prefix)
                            ])

                    # Uppercase, lowercase
                    # and invalid inputs

                    if v.lower() != v.upper():

                        cases.extend([
                            ("≃", v.lower()),
                            ("≃", v.upper()),
                            ("=", "ZZQA" + uuid.uuid4().hex[:8])
                        ])

        # Previously reported regression cases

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

        cases.extend(extra.get(k, []))

        # Empty columns

        if not cases:
            yield [(k, "", "")]

        # Remove duplicate test cases

        for op, q in dict.fromkeys(cases):
            yield [(k, op, q)]


    # Multiple filter combination testing

    combinations = [

        ("client_idstring", "skustring"),

        ("pl_UDF2string", "picklist_statusstring"),

        ("line_idstring", "client_idstring")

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


# ==================================================
# COMPARE EXPECTED AND ACTUAL RESULTS
# ==================================================

def evaluate(test, baseline, actual):

    def matches(row):

        for k, op, q in test:

            v = row[k].casefold()

            q = q.casefold()

            if op == "≃":

                if q not in v:
                    return False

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

        if not blank(r) and matches(r)

    ]

    bad = [

        r for r in actual

        if not blank(r) and not matches(r)

    ]


    # Incorrect records returned

    if bad:

        return (

            "FAIL",

            len(expected),

            "Unexpected: " + str([

                r[k]

                for k, _, _ in test

                for r in bad[:2]

            ])

        )


    # Blank or placeholder values

    if (

        any(blank(r) for r in actual)

        or (

            any(o == "≠" for _, o, _ in test)

            and any(map(blank, baseline))

        )

    ):

        return (

            "REVIEW",

            len(expected),

            "Blank or dash values. Confirm how "
            "the portal treats missing data."

        )


    # Compare complete records across all pages

    def counts(rows):

        return Counter(

            tuple(sorted(r.items()))

            for r in rows

        )


    if counts(expected) != counts(actual):

        return (

            "REVIEW",

            len(expected),

            "Different rows or count from initial "
            "snapshot. Check live changes and "
            "missing matches."

        )


    return (

        "PASS",

        len(expected),

        "All pages match initial snapshot"

    )


# ==================================================
# DASHBOARD AUTOMATION CLASS
# ==================================================

class Dashboard:

    def __init__(self, p):

        self.p = p

        p.set_default_timeout(8000)

        self.t = p.locator(TABLE).filter(

            has=p.locator("#client_idstring")

        )

        if (

            self.t.count() != 1

            or self.t.locator("#pl_idstring").count() != 1

        ):

            raise Review(

                "Open Picking Dashboard and wait for records."

            )


        # Identify pagination section

        self.nav = p.locator("mat-paginator:visible")

        if self.nav.count() != 1:

            raise Review(

                "Expected one visible Angular paginator."

            )

        self.label = self.nav.locator(

            ".mat-mdc-paginator-range-label, "
            ".mat-paginator-range-label"

        )


        # Automatically identify filters

        self.fields = self.t.locator(

            "thead th"

        ).evaluate_all(r"""

        hs => Object.fromEntries(

            hs.flatMap(h => {

                const i = h.querySelector('input,select');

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

                        name: h.innerText.split('\n')[0].trim(),

                        cls: c,

                        value: i.value,

                        op: btn?.innerText.trim(),

                        select: !!i.options,

                        options: i.options

                            ? [...i.options]

                                .filter(
                                    o => o.value && !o.disabled
                                )

                                .map(o => o.value)

                            : []

                    }

                ]];

            })

        )

        """)


        if not self.fields or any(

            f["value"]

            for f in self.fields.values()

        ):

            raise Review(

                "Clear all filters before starting."

            )


        # Track API requests

        self.pending = set()

        self.finished = 0


        def start(req):

            if req.resource_type in ("xhr", "fetch"):

                self.pending.add(req)


        def done(req):

            if req in self.pending:

                self.pending.discard(req)

                self.finished += 1


        p.on("request", start)

        p.on("requestfinished", done)

        p.on("requestfailed", done)


    # ==============================================
    # WAIT FOR DASHBOARD REFRESH
    # ==============================================

    def change(self, action):

        self.t.evaluate("""

        t => {

            window.qaWatch?.disconnect();

            window.qaTime = 0;

            window.qaWatch = new MutationObserver(

                () => window.qaTime = performance.now()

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

        """)

        before = self.finished

        action()

        end = monotonic() + 12

        quiet = None

        while monotonic() < end:

            self.p.wait_for_timeout(100)

            age = self.p.evaluate(

                "()=>window.qaTime "
                "? performance.now()-window.qaTime : -1"

            )

            if self.pending or self.p.locator(

                "mat-progress-spinner:visible,"
                "mat-progress-bar:visible"

            ).count():

                quiet = None

                continue

            if age >= 0 or self.finished > before:

                if quiet is None:

                    quiet = monotonic()

                if (

                    monotonic() - quiet > 0.35

                    and (age < 0 or age > 300)

                ):

                    return

        raise Review(

            "No confirmed table refresh within 12 seconds"

        )


    # ==============================================
    # AUTOMATICALLY SELECT 250 ROWS
    # ==============================================

    def size(self):

        box = self.nav.get_by_role("combobox")

        if box.count() != 1:
            return "Existing page size"

        if box.inner_text().strip() == "250":
            return "250"

        box.click()

        # Identify the visible pagination dropdown

        dropdown = self.p.locator(
            '[role="listbox"]:visible'
        )

        dropdown.wait_for(
            state="visible",
            timeout=5000
        )

        # Select 250 from pagination dropdown

        option = dropdown.get_by_role(
            "option",
            name="250",
            exact=True
        )

        if option.count() == 1:

            self.change(option.click)

            expect(box).to_contain_text("250")

            print("Successfully selected 250 rows")

            return "250"

        else:

            self.p.keyboard.press("Escape")

            print("250 unavailable. Using existing page size.")

            return "Existing page size"
    # ==============================================
    # NAVIGATE TO FIRST PAGE
    # ==============================================

    def first(self):

        btn = self.nav.get_by_role(

            "button",

            name="First page",

            exact=True

        )

        if btn.count() == 1 and btn.is_enabled():

            self.change(btn.click)


    # ==============================================
    # READ ALL RECORDS ACROSS ALL PAGES
    # ==============================================

    def snapshot(self):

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

            if digits in ([0, 0], [0, 0, 0]):

                start = stop = n = 0

            elif len(digits) == 3:

                start, stop, n = digits

            else:

                raise Review(

                    "Unknown pagination label: " + label

                )

            if total is None:

                total = n

            if total != n or (

                n and start != len(data) + 1

            ):

                raise Review(

                    "Unexpected pagination range: " + label

                )


            # Read all table cells together

            batch = self.t.evaluate("""

            (t, fields) =>

                [...t.querySelectorAll('tbody tr')]

                .filter(

                    r => r.querySelector('td.mat-mdc-cell')

                )

                .map(

                    r => Object.fromEntries(

                        Object.entries(fields).map(

                            ([k, f]) => [

                                k,

                                r.querySelector(

                                    'td.' + CSS.escape(f.cls)

                                )?.innerText ?? null

                            ]

                        )

                    )

                )

            """, self.fields)


            # Validate pagination count

            if len(batch) != (

                stop - start + 1 if n else 0

            ):

                raise Review(

                    f"Paginator {label}, but {len(batch)} "
                    "HTML rows. Check virtual scrolling "
                    "or stale total."

                )


            # Check for missing columns

            if any(

                None in r.values()

                for r in batch

            ):

                raise Review("Missing table cells")


            data.extend(

                {

                    k: normalize(k, v)

                    for k, v in r.items()

                }

                for r in batch

            )


            # Identify Next Page button

            nxt = self.nav.get_by_role(

                "button",

                name="Next page",

                exact=True

            )


            # Check whether all records are collected

            if len(data) == total:

                if nxt.count() == 1 and nxt.is_enabled():

                    raise Review(

                        "Next enabled beyond reported total"

                    )

                if not total and not self.p.get_by_text(

                    re.compile("No Data Found", re.I)

                ).first.is_visible():

                    raise Review(

                        "Zero total without confirmed "
                        "No Data Found"

                    )

                return data, page_no


            if nxt.count() != 1 or not nxt.is_enabled():

                raise Review(

                    "Next unavailable before reported total"

                )


            # Move to next page

            self.change(nxt.click)


        raise Review("200-page limit reached")


    # ==============================================
    # APPLY OR CLEAR FILTER
    # ==============================================

    def set_filter(self, k, v):

        field = self.t.locator("#" + k)

        def submit():

            if self.fields[k]["select"]:

                field.select_option(value=v)

            else:

                field.fill(v)

                field.press("Enter")

        self.change(submit)

        expect(field).to_have_value(v)


    # ==============================================
    # CHANGE FILTER OPERATOR
    # ==============================================

    def operator(self, k, op):

        return choose(

            self.p,

            self.t.locator(

                "thead th." + self.fields[k]["cls"]

            ),

            op

        )


# ==================================================
# GENERATE EXCEL REPORT
# ==================================================

def report(folder, records, info):

    book = Workbook()

    summary = book.active

    summary.title = "Summary"

    counts = Counter(r[4] for r in records)

    summary.append([

        "Picking Dashboard",

        "Run details"

    ])


    # Summary information

    for k, v in info.items():

        summary.append([k, v])


    # Status-wise count

    for status, color in COLORS.items():

        summary.append([status, counts[status]])

        summary.cell(

            summary.max_row, 1

        ).fill = PatternFill(

            "solid",

            fgColor=color

        )


    # Pass percentage

    decided = counts["PASS"] + counts["FAIL"]

    summary.append([

        "Pass rate (PASS and FAIL only)",

        f"{counts['PASS']/decided:.1%}"

        if decided else "No decisions"

    ])

    summary.append([

        "Matching assumption",

        "Case insensitive. Dashes and empty "
        "values treated as missing."

    ])

    summary.column_dimensions["A"].width = 36

    summary.column_dimensions["B"].width = 86


    # Detailed Results and Discrepancies sheets

    for title in (

        "Detailed Results",

        "Discrepancies"

    ):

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

            "Screenshot"

        ])


        for r in records:

            if (

                title == "Discrepancies"

                and r[4] in ("PASS", "SKIP")

            ):

                continue

            ws.append(r)


            # Preserve leading zeros and text values

            for cell in ws[ws.max_row]:

                if isinstance(cell.value, str):

                    cell.data_type = "s"

                cell.alignment = Alignment(

                    wrap_text=True,

                    vertical="top"

                )


            ws.row_dimensions[ws.max_row].height = 48


            # Colour-code results

            ws.cell(

                ws.max_row, 5

            ).fill = PatternFill(

                "solid",

                fgColor=COLORS[r[4]]

            )


            # Screenshot hyperlinks

            if r[-1]:

                ws.cell(

                    ws.max_row, 11

                ).hyperlink = r[-1]

                ws.cell(

                    ws.max_row, 11

                ).style = "Hyperlink"


        # Set column widths

        widths = [

            8, 31, 24, 32, 13, 16,

            14, 10, 64, 12, 23

        ]

        for i, width in enumerate(widths, 1):

            ws.column_dimensions[

                get_column_letter(i)

            ].width = width


        ws.auto_filter.ref = ws.dimensions


    # Format headers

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


    book.save(folder / "results.xlsx")


# ==================================================
# MAIN AUTOMATION EXECUTION
# ==================================================

def run(page, folder):

    records = []

    info = {"State": "Running"}

    start = monotonic()

    try:

        d = Dashboard(page)

        print("\nIdentifying dashboard filters...")

        # Automatically set page size

        info["Page size"] = d.size()

        print("Page size:", info["Page size"])

        print("Reading all dashboard records...")

        # Capture original unfiltered data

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


        # Generate test cases

        tests = list(

            plan(d.fields, baseline)

        )

        info["Planned entries"] = len(tests)

        print("\nDASHBOARD INFORMATION")

        print("=" * 60)

        print(info)

        print("=" * 60)

        print("\nStarting automated filter testing...")

        print("Do not interact with the browser.\n")


        # Execute individual test cases

        for num, test in enumerate(tests, 1):

            t = monotonic()

            names = " + ".join(

                d.fields[k]["name"]

                for k, _, _ in test

            )

            operators = " + ".join(

                OPS.get(o, o)

                for _, o, _ in test

            )

            inputs = " + ".join(

                q for _, _, q in test

            )

            expected = actual = pages = None

            shot = ""

            status = "SKIP"

            reason = "No usable values across starting pages"

            stop = False


            print(

                num, "/", len(tests),

                names,

                operators,

                inputs,

                flush=True

            )


            try:

                if test[0][1]:

                    for k, op, q in test:

                        # Select the operator

                        if (

                            op != "Select"

                            and not d.operator(k, op)

                        ):

                            reason = "Operator unavailable"

                            break


                        # Apply the filter

                        d.set_filter(k, q)


                    else:

                        # Collect all filtered records

                        result, pages = d.snapshot()

                        actual = len(result)


                        # Validate actual and expected data

                        status, expected, reason = evaluate(

                            test,

                            baseline,

                            result

                        )


            except Review as exc:

                status = "REVIEW"

                reason = str(exc)


            except Exception as exc:

                status = "ERROR"

                reason = str(exc)[:350]


            # ==========================================
            # CAPTURE SCREENSHOT FOR DISCREPANCIES
            # ==========================================

            if status in ("REVIEW", "FAIL", "ERROR"):

                try:

                    page.screenshot(

                        path=folder / f"case_{num}.png",

                        timeout=4000

                    )

                    shot = f"case_{num}.png"

                except Exception:

                    pass


            # ==========================================
            # CLEAR FILTERS AND RESTORE ORIGINAL STATE
            # ==========================================

            try:

                d.first()

                for k, op, q in reversed(test):

                    if d.t.locator(

                        "#" + k

                    ).input_value():

                        d.set_filter(k, "")


                    # Restore original operator

                    original = d.fields[k].get("op")

                    if (

                        original in OPS

                        and not d.operator(k, original)

                    ):

                        raise Review(

                            "Operator restore failed"

                        )


                # Check whether filters are cleared

                if any(

                    d.t.locator("#" + k).input_value()

                    for k, _, _ in test

                ):

                    raise Review("Residual input")


                # Verify original pagination count

                digits = re.findall(

                    r"\d+",

                    d.label.inner_text().replace(",", "")

                )

                if (

                    not digits

                    or int(digits[-1]) != len(baseline)

                    or digits[0] != "1"

                ):

                    raise Review(

                        "Baseline count or page changed"

                    )


            except Exception as exc:

                stop = True

                info["State"] = (

                    "Stopped. Reset unconfirmed: "

                    + str(exc)[:160]

                )

                print(info["State"])


            # ==========================================
            # STORE INDIVIDUAL TEST RESULTS
            # ==========================================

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

                shot

            ])

            print(

                status,

                reason[:120],

                flush=True

            )


            # Stop if dashboard reset fails

            if stop:

                break


            # Save intermediate report every 10 cases

            if num % 10 == 0:

                report(folder, records, info)


        else:

            info["State"] = "Finished"


    except Exception as exc:

        info["State"] = "Stopped: " + str(exc)[:300]

        print(info["State"])


    finally:

        # Calculate total execution time

        info["Elapsed seconds"] = round(

            monotonic() - start, 1

        )

        info["Recorded entries"] = len(records)


        # Generate final Excel report

        report(folder, records, info)

        print("\n" + "=" * 60)

        print("Execution status:", info["State"])

        print("Total test entries:", len(records))

        print("Execution time:", info["Elapsed seconds"])

        print("Report location:", folder / "results.xlsx")

        print("=" * 60)


# ==================================================
# OPEN BROWSER AND START TESTING
# ==================================================

if __name__ == "__main__":

    with sync_playwright() as p:

        browser = p.chromium.launch(

            headless=False

        )

        try:

            page = browser.new_page(

                no_viewport=True

            )

            page.goto(

                URL,

                wait_until="domcontentloaded"

            )


            # Manual login and port configuration

            print("\nComplete the following steps:")

            print("1. Login to the KCC portal.")

            print("2. Configure your port.")

            print("3. Open the Picking Dashboard.")

            print("4. Clear all existing filters.")

            print("5. Wait for records to load.")


            input(

                "\nPress ENTER to start automated testing..."

            )


            # Create timestamped output folder

            folder = (

                Path(__file__).resolve().parent

                / datetime.now().strftime(

                    "Picking_v2_%Y%m%d_%H%M%S"

                )

            )

            folder.mkdir()


            print("\nResults folder:", folder)

            run(page, folder)


        finally:

            browser.close()