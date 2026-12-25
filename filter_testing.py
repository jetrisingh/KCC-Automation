from datetime import datetime
from pathlib import Path
import re
import uuid

from openpyxl import Workbook
from openpyxl.styles import Font
from playwright.sync_api import sync_playwright


# --------------------------------------------------
# PORTAL CONFIGURATION
# --------------------------------------------------

URL = "https://nonprod-qai-soneparcz.ode.addverb.com/#/"

TABLE = "table.mat-mdc-table:visible"

OPS = {
    "≃": "Contains",
    "=": "Equals",
    "≠": "Not Equal"
}


# --------------------------------------------------
# AUTOMATIC TEST CASE GENERATION
# --------------------------------------------------

def cases(key, values, dropdown):

    # Dropdown filters
    if dropdown:

        for val in dropdown:
            yield "Select", val

        return

    # Skip columns without usable values
    if not values:
        return

    v = values[0]

    # Date and time filters
    if "time" in key.lower():

        yield "≃", v.split()[0]

        yield "≃", v.split("/")[0] + "/"

        return

    # Equals test
    yield "=", v

    # Not Equal test
    yield "≠", v

    # Numeric filters
    if key.endswith("number"):
        return

    # Contains test
    yield "≃", v

    # Partial input testing
    if len(v) > 1:

        prefix = v[:min(3, len(v) - 1)]

        yield "≃", prefix

        yield "=", prefix

    # Lowercase and uppercase testing
    if v.lower() != v.upper():

        yield "≃", v.lower()

        yield "≃", v.upper()

    # Zero value testing
    if "0" in values:

        yield "=", "0"

    # Invalid input testing
    if any(c.isalpha() for c in v):

        yield "=", "ZZQA" + uuid.uuid4().hex[:8]


# --------------------------------------------------
# VALIDATE FILTER RESULTS
# --------------------------------------------------

def check(op, query, baseline, actual):

    def matches(s):

        if op == "≃":

            return query.casefold() in s.casefold()

        if op == "≠":

            return query.casefold() != s.casefold()

        return query.casefold() == s.casefold()

    # Identify incorrect records

    wrong = [
        s for s in actual
        if s not in ("", "-") and not matches(s)
    ]

    if wrong:

        return (
            "FAIL",
            "Unexpected values: " + ", ".join(wrong[:3])
        )

    # Check for blank values

    if any(s in ("", "-") for s in actual):

        return (
            "REVIEW",
            "Blank or placeholder cells in results"
        )

    # Check whether known matching records are missing

    if len(actual) < sum(matches(s) for s in baseline):

        return (
            "FAIL",
            "Fewer rows than matches already seen "
            "on the starting page"
        )

    if actual:

        return "PASS", "Displayed rows match"

    return "PASS", "No matching rows shown"


# --------------------------------------------------
# AUTOMATICALLY SELECT FILTER OPERATOR
# --------------------------------------------------

def choose(page, header, op):

    button = header.locator("button").filter(
        has_text=re.compile(
            r"^\s*[≃=≠<>≥≤]\s*$"
        )
    )

    if button.count() != 1:

        raise ValueError(
            "Cannot uniquely identify operator"
        )

    # Check whether desired operator is already selected

    if button.inner_text().strip() == op:

        return True

    button.click()

    item = page.get_by_role(

        "menuitem",

        name=re.compile(

            r"^\s*" +
            re.escape(op) +
            r"\s*" +
            OPS[op] +
            r"\s*$",

            re.I
        )
    )

    if not page.get_by_role(
        "menuitem"
    ).first.is_visible():

        page.get_by_role(
            "menuitem"
        ).first.wait_for()

    # Skip unsupported operators

    if item.count() != 1 or not item.is_enabled():

        page.keyboard.press("Escape")

        return False

    item.click()

    page.wait_for_function(

        "(b)=>b.innerText.trim()=== " + repr(op),

        arg=button.element_handle()
    )

    return True


# --------------------------------------------------
# APPLY FILTER AND WAIT FOR RESULTS
# --------------------------------------------------

def apply(page, table, field, value, dropdown):

    # Monitor changes in the dashboard table

    table.evaluate("""
    t => {

        window.qaObserver?.disconnect();

        window.qaChanged = false;

        window.qaObserver = new MutationObserver(ms => {

            if(ms.some(m =>

                m.target.parentElement?.closest('tbody') ||

                m.target.nodeName === 'TBODY' ||

                m.target === t

            ))

            window.qaChanged = true;

        });

        window.qaObserver.observe(t, {

            subtree: true,

            childList: true,

            characterData: true

        });

    }
    """)

    # Apply dropdown filter

    if dropdown:

        field.select_option(value=value)

    # Apply text or numeric filter

    else:

        field.fill(value)

        field.press("Enter")

    # Wait for table refresh

    try:

        page.wait_for_function(

            "()=>window.qaChanged",

            timeout=4500
        )

    except Exception:

        return False

    page.wait_for_timeout(350)

    # Wait for loading indicators to disappear

    page.locator(

        "mat-progress-spinner:visible, "
        "mat-progress-bar:visible"

    ).first.wait_for(state="hidden")

    return True


# --------------------------------------------------
# MAIN FILTER TESTING FUNCTION
# --------------------------------------------------

def run(page, folder):

    page.set_default_timeout(6000)

    # Identify Picking Dashboard table

    table = page.locator(TABLE).filter(

        has=page.locator("#client_idstring")

    )

    if (
        table.count() != 1
        or not table.locator("#pl_idstring").count()
    ):

        raise ValueError(

            "Open the Picking Dashboard "
            "and wait for it to load."

        )

    # Identify actual data rows

    rows = table.locator("tbody tr").filter(

        has=page.locator("td.mat-mdc-cell")

    )

    rows.first.wait_for()

    start_count = rows.count()

    print("\nOriginal row count:", start_count)


    # --------------------------------------------------
    # AUTOMATIC FILTER IDENTIFICATION
    # --------------------------------------------------

    fields = table.locator("thead th").evaluate_all("""

    hs => hs.flatMap(h => {

        const i = h.querySelector('input, select');

        const c = [...h.classList].find(

            x => x.startsWith('mat-column-')

        );

        if(

            !i ||

            !i.id ||

            i.disabled ||

            /action/i.test(i.id) ||

            !c

        ) return [];

        return [[

            i.id,

            h.innerText.split('\\n')[0].trim(),

            c,

            i.value,

            i.options

                ? [...i.options]

                    .filter(o => o.value && !o.disabled)

                    .map(o => o.value)

                : [],

            h.querySelector('button')?.innerText.trim()

        ]];

    })

    """)

    # Check for existing applied filters

    if not fields or any(f[3] for f in fields):

        raise ValueError(

            "Clear all filters and start on page 1."

        )


    # --------------------------------------------------
    # CREATE EXCEL REPORT
    # --------------------------------------------------

    book = Workbook()

    sheet = book.active

    sheet.title = "Picking"

    sheet.append([

        "Filter",

        "Operator",

        "Input",

        "Result",

        "Details",

        "Screenshot"

    ])

    # Excel formatting

    for cell, width in zip(

        sheet[1],

        [26, 18, 26, 14, 68, 24]

    ):

        cell.font = Font(

            bold=True,

            color="125574"

        )

        sheet.column_dimensions[
            cell.column_letter
        ].width = width

    sheet.freeze_panes = "A2"


    # --------------------------------------------------
    # SAVE TEST RESULTS AND SCREENSHOTS
    # --------------------------------------------------

    def log(status, message):

        shot = ""

        # Capture screenshot for discrepancies

        if status in ("FAIL", "REVIEW", "ERROR"):

            try:

                shot = f"case_{sheet.max_row}.png"

                table.screenshot(

                    path=folder / shot,

                    timeout=2500

                )

            except Exception:

                shot = ""

        # Add result to Excel

        sheet.append([

            name,

            OPS.get(op, op),

            q,

            status,

            message[:400],

            shot

        ])

        # Preserve leading zeros and text formatting

        for cell in sheet[sheet.max_row]:

            cell.data_type = "s"

        sheet.auto_filter.ref = sheet.dimensions

        # Save after every test case

        book.save(folder / "results.xlsx")

        # Display result in terminal

        print(

            name,

            OPS.get(op, op),

            q,

            status,

            message[:100]

        )


    # --------------------------------------------------
    # START AUTOMATIC TESTING
    # --------------------------------------------------

    print("\nTotal filters detected:", len(fields))

    print("Starting automatic filter testing...")

    print("Do not interact with the browser.")

    print("=" * 70)


    for key, name, cls, _, options, original in fields:

        print("\nTesting Filter:", name)

        print("-" * 60)

        field = table.locator("#" + key)

        header = table.locator("thead th." + cls)

        numeric = key.endswith("number")


        # --------------------------------------------------
        # READ EXISTING COLUMN VALUES
        # --------------------------------------------------

        def read():

            cells = rows.locator(

                "td." + cls

            ).all_inner_texts()

            if len(cells) != rows.count():

                raise ValueError(

                    "Column mapping changed"

                )

            return [

                x.strip().replace(",", "")

                if numeric

                else x.strip()

                for x in cells

            ]


        # Extract original data

        starting = read()

        base = list(

            dict.fromkeys(

                x for x in starting

                if x not in ("", "-")

            )

        )

        # Generate test cases dynamically

        tests = list(

            dict.fromkeys(

                cases(key, base, options)

            )

        )

        op = q = ""

        # Skip empty columns

        if not tests:

            log(

                "SKIP",

                "No usable sample on starting page"

            )

            continue


        # --------------------------------------------------
        # EXECUTE EACH TEST CASE
        # --------------------------------------------------

        for op, q in tests:

            try:

                # Select required operator

                if not options and not choose(

                    page, header, op

                ):

                    log(

                        "SKIP",

                        "Operator unavailable"

                    )

                    continue

                # Apply filter

                refreshed = apply(

                    page,

                    table,

                    field,

                    q,

                    bool(options)

                )

                # Read filtered results

                actual = read()

                # Verify table refresh

                if (
                    not refreshed
                    or field.input_value() != q
                ):

                    log(

                        "REVIEW",

                        "Could not confirm refresh or input"

                    )

                # Verify No Data Found scenario

                elif (
                    not actual
                    and not page.get_by_text(

                        re.compile("No Data Found", re.I)

                    ).first.is_visible()
                ):

                    log(

                        "REVIEW",

                        "Empty table without a confirmed "
                        "no-data message"

                    )

                # Validate expected and actual results

                else:

                    log(

                        *check(

                            op,

                            q,

                            [
                                x for x in starting

                                if x not in ("", "-")
                            ],

                            actual

                        )

                    )


            # Handle automation errors

            except Exception as exc:

                page.keyboard.press("Escape")

                log("ERROR", str(exc))


            # --------------------------------------------------
            # CLEAR FILTER AFTER EVERY TEST
            # --------------------------------------------------

            finally:

                if field.input_value():

                    reset = apply(

                        page,

                        table,

                        field,

                        "",

                        bool(options)

                    )

                    # Confirm reset was successful

                    if (

                        field.input_value()

                        or rows.count() != start_count

                        or (
                            not reset
                            and read() != starting
                        )

                    ):

                        log(

                            "ERROR",

                            "Reset unconfirmed. Stopping "
                            "to avoid mixing filters."

                        )

                        return


        # Restore original filter operator

        if not options and original in OPS:

            choose(page, header, original)


    print("\n" + "=" * 70)

    print("FILTER TESTING COMPLETED")

    print("Excel report generated successfully.")

    print("Report location:", folder / "results.xlsx")

    print("=" * 70)


# --------------------------------------------------
# OPEN BROWSER AND START EXECUTION
# --------------------------------------------------

if __name__ == "__main__":

    with sync_playwright() as p:

        browser = p.chromium.launch(

            headless=False

        )

        page = browser.new_page(

            no_viewport=True

        )

        page.goto(

            URL,

            wait_until="domcontentloaded"

        )

        print("\nComplete the following steps manually:")

        print("1. Login to KCC.")

        print("2. Configure your port.")

        print("3. Open the Picking Dashboard.")

        print("4. Navigate to the first page.")

        print("5. Clear all existing filters.")

        print("6. Wait for all records to load.")

        input(

            "\nPress ENTER to start automatic testing..."

        )


        # Create separate results folder for every run

        folder = (

            Path(__file__).resolve().parent

            / datetime.now().strftime(

                "Picking_%Y%m%d_%H%M%S"

            )

        )

        folder.mkdir()

        print("\nResults folder:", folder)

        try:

            run(page, folder)

        finally:

            browser.close()