import re
from collections import defaultdict
from copy import copy
from io import BytesIO

import streamlit as st
from openpyxl import Workbook, load_workbook
from openpyxl.styles import (
    Alignment,
    Border,
    Font,
    PatternFill,
    Side,
)
from openpyxl.utils import get_column_letter


# =========================================================
# הגדרות המסך
# =========================================================

st.set_page_config(
    page_title="מערכת דוחות CRM",
    page_icon="📊",
    layout="wide",
)


# =========================================================
# פונקציות עזר
# =========================================================

def normalize_policy_number(value):
    """
    מאחדת מספרי פוליסה לצורך השוואה בין גיליונות.
    מסירה רווחים, מקפים, קווים וסיומת .0.
    """

    if value is None:
        return ""

    if isinstance(value, float) and value.is_integer():
        value = int(value)

    value = str(value).strip()
    value = re.sub(r"\.0$", "", value)
    value = re.sub(r"[\s\-_/]", "", value)

    return value.upper()


def clean_text(value):
    """הופכת ערך לטקסט נקי."""

    if value is None:
        return ""

    return str(value).strip()


def safe_value(row, index):
    """מחזירה ערך מתוך שורה בלי לזרוק שגיאה."""

    if row is None or index >= len(row):
        return None

    return row[index]


def get_sheet(workbook, possible_names, required=True):
    """
    מחפשת גיליון לפי כמה שמות אפשריים.

    required=False מאפשר להמשיך גם כשהגיליון אינו קיים.
    """

    for name in possible_names:
        if name in workbook.sheetnames:
            return workbook[name]

    if required:
        raise ValueError(
            "לא נמצא גיליון מתאים. חיפשתי אחד מהשמות: "
            + ", ".join(possible_names)
        )

    return None


def sheet_rows(sheet):
    """מחזירה את כל נתוני הגיליון כרשימת שורות."""

    if sheet is None:
        return []

    rows = list(sheet.iter_rows(values_only=True))

    while rows and all(value in (None, "") for value in rows[-1]):
        rows.pop()

    return rows


def aggregate_by_policy(rows, policy_column, formatter):
    """
    מאחדת כמה רשומות של אותה פוליסה לטקסט אחד.
    כל רשומה מופיעה בשורה נפרדת בתוך התא.
    """

    results = defaultdict(list)

    for row in rows:
        if not row:
            continue

        if all(value in (None, "") for value in row):
            continue

        policy_number = normalize_policy_number(
            safe_value(row, policy_column)
        )

        if not policy_number:
            continue

        formatted_value = formatter(row)

        if (
            formatted_value
            and formatted_value not in results[policy_number]
        ):
            results[policy_number].append(formatted_value)

    return {
        policy_number: "\n".join(values)
        for policy_number, values in results.items()
    }


def format_beneficiary_share(value):
    """מציגה חלק של מוטב באחוזים."""

    if value in (None, ""):
        return ""

    if isinstance(value, (int, float)):
        if value <= 1:
            return f"{value * 100:g}%"

        return f"{value:g}%"

    return clean_text(value)


def detect_track_data_rows(rows):
    """
    מאתרת את שורת הכותרות בגיליון מסלולי השקעה
    ומחזירה רק את שורות הנתונים.
    """

    if not rows:
        return []

    for index, row in enumerate(rows[:6]):
        row_text = [
            clean_text(value)
            for value in row
        ]

        if any(
            "מספר פוליסה" in value
            for value in row_text
        ):
            return rows[index + 1:]

    # ברוב דוחות ה-CRM:
    # שורה 1 היא כותרת כללית,
    # שורה 2 היא שמות העמודות.
    return rows[2:] if len(rows) > 2 else []


# =========================================================
# העתקת גיליון תמצית התיק
# =========================================================

def copy_summary_sheet(source_sheet, target_sheet):
    """מעתיקה את תמצית התיק ואת העיצוב המקורי שלה."""

    for row in source_sheet.iter_rows():
        for source_cell in row:
            target_cell = target_sheet[source_cell.coordinate]
            target_cell.value = source_cell.value

            if source_cell.has_style:
                target_cell.font = copy(source_cell.font)
                target_cell.fill = copy(source_cell.fill)
                target_cell.border = copy(source_cell.border)
                target_cell.alignment = copy(source_cell.alignment)
                target_cell.number_format = (
                    source_cell.number_format
                )
                target_cell.protection = copy(
                    source_cell.protection
                )

    for column_letter, dimension in (
        source_sheet.column_dimensions.items()
    ):
        target_sheet.column_dimensions[
            column_letter
        ].width = dimension.width

    for row_number, dimension in (
        source_sheet.row_dimensions.items()
    ):
        target_sheet.row_dimensions[
            row_number
        ].height = dimension.height

    for merged_range in source_sheet.merged_cells.ranges:
        target_sheet.merge_cells(str(merged_range))

    target_sheet.sheet_view.rightToLeft = True


# =========================================================
# עיצוב תמצית התיק
# =========================================================

def style_summary_sheet(sheet):
    """מעצבת את תמצית התיק כך שתהיה מוכנה להדפסה."""

    navy = "1F4E78"
    light_blue = "DCE6F1"
    white = "FFFFFF"
    border_color = "A6B8C5"

    thin_side = Side(
        style="thin",
        color=border_color,
    )

    cell_border = Border(
        left=thin_side,
        right=thin_side,
        top=thin_side,
        bottom=thin_side,
    )

    sheet.sheet_view.rightToLeft = True
    sheet.sheet_view.showGridLines = False

    for row_number in range(1, sheet.max_row + 1):
        for cell in sheet[row_number]:
            cell.font = Font(
                name="Arial",
                size=11,
                color="000000",
            )

            cell.alignment = Alignment(
                horizontal="right",
                vertical="center",
                wrap_text=True,
            )

            cell.border = cell_border

            if row_number % 2 == 0:
                cell.fill = PatternFill(
                    fill_type="solid",
                    fgColor=light_blue,
                )

    if sheet.max_row >= 1:
        for cell in sheet[1]:
            cell.fill = PatternFill(
                fill_type="solid",
                fgColor=navy,
            )

            cell.font = Font(
                name="Arial",
                size=12,
                bold=True,
                color=white,
            )

            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True,
            )

        sheet.row_dimensions[1].height = 34

    for row_number in range(2, sheet.max_row + 1):
        sheet.row_dimensions[row_number].height = 28

    for column_number in range(1, sheet.max_column + 1):
        column_letter = get_column_letter(column_number)
        sheet.column_dimensions[column_letter].width = 24

    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 1

    sheet.page_margins.left = 0.3
    sheet.page_margins.right = 0.3
    sheet.page_margins.top = 0.5
    sheet.page_margins.bottom = 0.5
    sheet.page_margins.header = 0.2
    sheet.page_margins.footer = 0.2

    sheet.print_area = sheet.dimensions
    sheet.print_options.horizontalCentered = True

    sheet.oddHeader.center.text = "&Bתמצית התיק"
    sheet.oddHeader.center.size = 10

    sheet.oddFooter.center.text = "עמוד &P מתוך &N"
    sheet.oddFooter.center.size = 9


# =========================================================
# עיצוב גיליונות הדוח
# =========================================================

def style_output_sheet(sheet, currency_column=None):
    """עיצוב מקצועי ומוכן להדפסה."""

    navy = "17365D"
    blue = "1F4E78"
    alternate = "F4F7FA"
    white = "FFFFFF"
    border_color = "A6B8C5"

    thin_side = Side(
        style="thin",
        color=border_color,
    )

    cell_border = Border(
        left=thin_side,
        right=thin_side,
        top=thin_side,
        bottom=thin_side,
    )

    sheet.sheet_view.rightToLeft = True
    sheet.sheet_view.showGridLines = False
    sheet.freeze_panes = "A2"

    if sheet.max_row >= 1 and sheet.max_column >= 1:
        sheet.auto_filter.ref = sheet.dimensions
        sheet.print_area = sheet.dimensions

    # כותרות
    for cell in sheet[1]:
        cell.fill = PatternFill(
            fill_type="solid",
            fgColor=blue,
        )

        cell.font = Font(
            name="Arial",
            size=11,
            bold=True,
            color=white,
        )

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True,
        )

        cell.border = cell_border

    sheet.row_dimensions[1].height = 36

    headers = {
        clean_text(cell.value): cell.column
        for cell in sheet[1]
        if cell.value is not None
    }

    centered_headers = {
        "מס'",
        "מספר פוליסה",
        "תאריך הצטרפות",
        "תאריך נכונות",
        "סטטוס",
        "דמי ניהול מהפקדה",
        "דמי ניהול מצבירה",
        "סך היתרות",
        "שכר מדווח",
        "תגמולים עובד",
        "תגמולים מעביד",
        "פיצויים",
        "פרמיה חודשית/דמי ביטוח לתשלום",
    }

    # תוכן
    for row_number in range(2, sheet.max_row + 1):
        maximum_lines = 1

        for cell in sheet[row_number]:
            text = (
                ""
                if cell.value is None
                else str(cell.value)
            )

            line_count = max(
                1,
                len(text.splitlines()),
            )

            maximum_lines = max(
                maximum_lines,
                line_count,
            )

            header_name = clean_text(
                sheet.cell(
                    row=1,
                    column=cell.column,
                ).value
            )

            horizontal_alignment = (
                "center"
                if header_name in centered_headers
                else "right"
            )

            long_text_headers = {
                "הערת הלוואה",
                "כיסויים ומבוטחים",
                "מוטבים",
                "מסלולי השקעה",
            }

            font_size = (
                9
                if header_name in long_text_headers
                else 11
            )

            cell.font = Font(
                name="Arial",
                size=font_size,
                color="000000",
            )

            cell.alignment = Alignment(
                horizontal=horizontal_alignment,
                vertical="center",
                wrap_text=True,
                shrink_to_fit=False,
            )

            cell.border = cell_border

            if row_number % 2 == 0:
                cell.fill = PatternFill(
                    fill_type="solid",
                    fgColor=alternate,
                )

        # התאמת גובה השורה לפי מספר הרשומות בתא
        calculated_height = 22 + (
            (maximum_lines - 1) * 14
        )

        sheet.row_dimensions[row_number].height = min(
            max(calculated_height, 30),
            240,
        )

    # רוחבי עמודות
    width_by_header = {
        "מס'": 7,
        "סוג מוצר": 16,
        "שם יצרן": 14,
        "שם תוכנית": 24,
        "מספר פוליסה": 17,
        "תאריך הצטרפות": 14,
        "תאריך נכונות": 14,
        "סטטוס": 11,
        "סך היתרות": 16,
        "דמי ניהול מהפקדה": 15,
        "דמי ניהול מצבירה": 15,
        "מעמד התוכנית": 14,
        "מעסיק": 24,
        "שכר מדווח": 14,
        "תגמולים עובד": 14,
        "תגמולים מעביד": 14,
        "פיצויים": 12,
        "פרמיה חודשית/דמי ביטוח לתשלום": 19,
        "הערת הלוואה": 30,
        "כיסויים ומבוטחים": 42,
        "מוטבים": 34,
        "מסלולי השקעה": 42,
    }

    for column_number in range(
        1,
        sheet.max_column + 1,
    ):
        header_name = clean_text(
            sheet.cell(
                row=1,
                column=column_number,
            ).value
        )

        column_letter = get_column_letter(
            column_number
        )

        sheet.column_dimensions[
            column_letter
        ].width = width_by_header.get(
            header_name,
            15,
        )

    # פורמט כספי
    if currency_column:
        for row_number in range(
            2,
            sheet.max_row + 1,
        ):
            sheet.cell(
                row=row_number,
                column=currency_column,
            ).number_format = '₪#,##0.00'

    premium_column = headers.get(
        "פרמיה חודשית/דמי ביטוח לתשלום"
    )

    if premium_column:
        for row_number in range(
            2,
            sheet.max_row + 1,
        ):
            sheet.cell(
                row=row_number,
                column=premium_column,
            ).number_format = '₪#,##0.00'

    salary_column = headers.get("שכר מדווח")

    if salary_column:
        for row_number in range(
            2,
            sheet.max_row + 1,
        ):
            sheet.cell(
                row=row_number,
                column=salary_column,
            ).number_format = '₪#,##0.00'

    # אחוזים
    percentage_headers = [
        "דמי ניהול מהפקדה",
        "דמי ניהול מצבירה",
        "תגמולים עובד",
        "תגמולים מעביד",
        "פיצויים",
    ]

    for header_name in percentage_headers:
        column_number = headers.get(header_name)

        if column_number:
            for row_number in range(
                2,
                sheet.max_row + 1,
            ):
                sheet.cell(
                    row=row_number,
                    column=column_number,
                ).number_format = "0.00%"

    # הגדרות הדפסה
    sheet.sheet_properties.pageSetUpPr.fitToPage = True

    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4

    # כל עמודות הטבלה נכנסות לרוחב דף אחד
    sheet.page_setup.fitToWidth = 1

    # מותר לדוח להתפרס על כמה דפים לגובה
    sheet.page_setup.fitToHeight = 0

    sheet.page_margins.left = 0.15
    sheet.page_margins.right = 0.15
    sheet.page_margins.top = 0.45
    sheet.page_margins.bottom = 0.45
    sheet.page_margins.header = 0.2
    sheet.page_margins.footer = 0.2

    # שורת הכותרות חוזרת בכל דף
    sheet.print_title_rows = "1:1"

    sheet.print_options.horizontalCentered = True

    sheet.oddHeader.center.text = (
        f"&B{sheet.title}"
    )
    sheet.oddHeader.center.size = 10

    sheet.oddFooter.center.text = (
        "עמוד &P מתוך &N"
    )
    sheet.oddFooter.center.size = 9


# =========================================================
# עיבוד הדוח
# =========================================================

def process_excel(uploaded_file):
    source_workbook = load_workbook(
        uploaded_file,
        data_only=True,
    )

    # גיליונות חובה
    summary_sheet = get_sheet(
        source_workbook,
        ["תמצית התיק"],
    )

    pension_sheet = get_sheet(
        source_workbook,
        [
            "מוצרים פנסיונים",
            "מוצרים פנסיוניים",
        ],
    )

    private_sheet = get_sheet(
        source_workbook,
        ["ביטוחי פרט"],
    )

    # גיליונות אופציונליים
    loans_sheet = get_sheet(
        source_workbook,
        ["הלוואות"],
        required=False,
    )

    covers_sheet = get_sheet(
        source_workbook,
        ["כיסויים ביטוחיים"],
        required=False,
    )

    beneficiaries_sheet = get_sheet(
        source_workbook,
        ["מוטבים"],
        required=False,
    )

    tracks_sheet = get_sheet(
        source_workbook,
        ["מסלולי השקעה"],
        required=False,
    )

    pension_data = sheet_rows(pension_sheet)
    private_data = sheet_rows(private_sheet)
    loans_data = sheet_rows(loans_sheet)
    covers_data = sheet_rows(covers_sheet)
    beneficiaries_data = sheet_rows(
        beneficiaries_sheet
    )
    tracks_data = sheet_rows(tracks_sheet)

    if not pension_data:
        raise ValueError(
            "גיליון מוצרים פנסיוניים ריק."
        )

    if not private_data:
        raise ValueError(
            "גיליון ביטוחי פרט ריק."
        )

    pension_headers = list(pension_data[0])
    pension_rows = pension_data[1:]

    private_headers = list(private_data[0])
    private_rows = private_data[1:]

    loan_rows = (
        loans_data[1:]
        if len(loans_data) > 1
        else []
    )

    cover_rows = (
        covers_data[1:]
        if len(covers_data) > 1
        else []
    )

    beneficiary_rows = (
        beneficiaries_data[1:]
        if len(beneficiaries_data) > 1
        else []
    )

    track_rows = detect_track_data_rows(
        tracks_data
    )

    # -----------------------------------------------------
    # הלוואות
    # -----------------------------------------------------

    loan_map = aggregate_by_policy(
        loan_rows,
        policy_column=2,
        formatter=lambda row: " | ".join(
            value
            for value in [
                "הלוואה קיימת",
                (
                    f"סכום הלוואה: "
                    f"{safe_value(row, 4)}"
                    if safe_value(row, 4)
                    not in (None, "")
                    else ""
                ),
                (
                    f"יתרה לתשלום: "
                    f"{safe_value(row, 7)}"
                    if safe_value(row, 7)
                    not in (None, "")
                    else ""
                ),
                (
                    f"תאריך סיום: "
                    f"{clean_text(safe_value(row, 6))}"
                    if safe_value(row, 6)
                    not in (None, "")
                    else ""
                ),
            ]
            if value
        ),
    )

    # -----------------------------------------------------
    # כיסויים ומבוטחים
    # -----------------------------------------------------

    cover_map = aggregate_by_policy(
        cover_rows,
        policy_column=2,
        formatter=lambda row: " | ".join(
            value
            for value in [
                (
                    clean_text(
                        safe_value(row, 4)
                    )
                    or clean_text(
                        safe_value(row, 3)
                    )
                ),
                (
                    f"מבוטח/ת: "
                    f"{clean_text(safe_value(row, 11))}"
                    if safe_value(row, 11)
                    not in (None, "")
                    else ""
                ),
                (
                    f"ת״ז: "
                    f"{clean_text(safe_value(row, 10))}"
                    if safe_value(row, 10)
                    not in (None, "")
                    else ""
                ),
                (
                    f"סכום ביטוח: "
                    f"{safe_value(row, 8)}"
                    if safe_value(row, 8)
                    not in (None, "", 0)
                    else ""
                ),
                (
                    f"פרמיה: "
                    f"{safe_value(row, 6)}"
                    if safe_value(row, 6)
                    not in (None, "")
                    else ""
                ),
            ]
            if value
        ),
    )

    # -----------------------------------------------------
    # מוטבים
    # -----------------------------------------------------

    def beneficiary_formatter(row):
        first_name = clean_text(
            safe_value(row, 5)
        )

        last_name = clean_text(
            safe_value(row, 6)
        )

        if (
            first_name
            and last_name
            and first_name == last_name
        ):
            full_name = first_name
        else:
            full_name = (
                f"{first_name} {last_name}"
            ).strip()

        return " | ".join(
            value
            for value in [
                full_name,
                (
                    f"זיקה: "
                    f"{clean_text(safe_value(row, 7))}"
                    if safe_value(row, 7)
                    not in (None, "")
                    else ""
                ),
                (
                    f"חלק: "
                    f"{format_beneficiary_share(safe_value(row, 8))}"
                    if safe_value(row, 8)
                    not in (None, "")
                    else ""
                ),
                (
                    f"סוג: "
                    f"{clean_text(safe_value(row, 3))}"
                    if safe_value(row, 3)
                    not in (None, "")
                    else ""
                ),
            ]
            if value
        )

    beneficiary_map = aggregate_by_policy(
        beneficiary_rows,
        policy_column=2,
        formatter=beneficiary_formatter,
    )

    # -----------------------------------------------------
    # מסלולי השקעה
    # -----------------------------------------------------

    def track_formatter(row):
        return_value = safe_value(row, 9)

        if isinstance(
            return_value,
            (int, float),
        ):
            return_text = (
                "תשואה מתחילת שנה: "
                f"{return_value * 100:.2f}%"
            )
        else:
            return_text = ""

        return " | ".join(
            value
            for value in [
                clean_text(
                    safe_value(row, 3)
                ),
                (
                    f"צבירה במסלול: "
                    f"{safe_value(row, 5)}"
                    if safe_value(row, 5)
                    not in (None, "")
                    else ""
                ),
                return_text,
            ]
            if value
        )

    track_map = aggregate_by_policy(
        track_rows,
        policy_column=2,
        formatter=track_formatter,
    )

    # -----------------------------------------------------
    # זיהוי פוליסות פרטיות
    # -----------------------------------------------------

    private_product_terms = [
        "ביטוח משכנתא",
        "ריסק למקרה מוות",
        "חיסכון טהור",
    ]

    def is_private_pension_product(row):
        searchable_text = " ".join(
            clean_text(
                safe_value(row, index)
            )
            for index in [0, 2, 9]
        ).lower()

        return any(
            term.lower() in searchable_text
            for term in private_product_terms
        )

    extra_headers = [
        "הערת הלוואה",
        "כיסויים ומבוטחים",
        "מוטבים",
        "מסלולי השקעה",
    ]

    # -----------------------------------------------------
    # מוצרים פנסיוניים: A-O וגם W
    # -----------------------------------------------------

    pension_output_headers = (
        pension_headers[:15]
        + [safe_value(pension_headers, 22)]
        + extra_headers
    )

    pension_output_rows = []
    moved_private_rows = []

    for row in pension_rows:
        if is_private_pension_product(row):
            moved_private_rows.append(row)
            continue

        policy_number = normalize_policy_number(
            safe_value(row, 3)
        )

        output_row = (
            list(row[:15])
            + [safe_value(row, 22)]
            + [
                loan_map.get(
                    policy_number,
                    "",
                ),
                cover_map.get(
                    policy_number,
                    "",
                ),
                beneficiary_map.get(
                    policy_number,
                    "",
                ),
                track_map.get(
                    policy_number,
                    "",
                ),
            ]
        )

        pension_output_rows.append(
            output_row
        )

    # -----------------------------------------------------
    # ביטוחי פרט: A-D וגם F
    # -----------------------------------------------------

    private_output_headers = (
        private_headers[:4]
        + [safe_value(private_headers, 5)]
        + extra_headers
    )

    private_output_rows = []

    for row in private_rows:
        policy_number = normalize_policy_number(
            safe_value(row, 2)
        )

        output_row = (
            list(row[:4])
            + [safe_value(row, 5)]
            + [
                loan_map.get(
                    policy_number,
                    "",
                ),
                cover_map.get(
                    policy_number,
                    "",
                ),
                beneficiary_map.get(
                    policy_number,
                    "",
                ),
                track_map.get(
                    policy_number,
                    "",
                ),
            ]
        )

        private_output_rows.append(
            output_row
        )

    # העברת פוליסות פרטיות
    for row in moved_private_rows:
        policy_number = normalize_policy_number(
            safe_value(row, 3)
        )

        output_row = [
            safe_value(row, 0),
            safe_value(row, 1),
            safe_value(row, 3),
            safe_value(row, 16),
            safe_value(row, 22),
            loan_map.get(policy_number, ""),
            cover_map.get(policy_number, ""),
            beneficiary_map.get(
                policy_number,
                "",
            ),
            track_map.get(policy_number, ""),
        ]

        private_output_rows.append(
            output_row
        )
    # -----------------------------------------------------
    # מיון לפי סוג מוצר והוספת מספור
    # -----------------------------------------------------

    # מיון מת׳ לא׳ לפי עמודת סוג מוצר
    pension_output_rows.sort(
        key=lambda row: clean_text(
            safe_value(row, 0)
        ),
        reverse=True,
    )

    private_output_rows.sort(
        key=lambda row: clean_text(
            safe_value(row, 0)
        ),
        reverse=True,
    )

    # הוספת עמודת מספור בתחילת הטבלה
    pension_output_headers = [
        "מס'"
    ] + pension_output_headers

    private_output_headers = [
        "מס'"
    ] + private_output_headers

    pension_output_rows = [
        [row_number] + row
        for row_number, row in enumerate(
            pension_output_rows,
            start=1,
        )
    ]

    private_output_rows = [
        [row_number] + row
        for row_number, row in enumerate(
            private_output_rows,
            start=1,
        )
    ]
    # -----------------------------------------------------
    # בקרת התאמות
    # -----------------------------------------------------

    final_policy_numbers = {
        normalize_policy_number(
            safe_value(row, 3)
        )
        for row in pension_rows
        if not is_private_pension_product(row)
    }

    final_policy_numbers.update(
        normalize_policy_number(
            safe_value(row, 2)
        )
        for row in private_rows
    )

    final_policy_numbers.update(
        normalize_policy_number(
            safe_value(row, 3)
        )
        for row in moved_private_rows
    )

    audit_rows = [
        [
            "מקור",
            "מספר פוליסה",
            "הערה",
        ]
    ]

    audit_sources = [
        ("הלוואות", loan_rows, 2),
        ("כיסויים ביטוחיים", cover_rows, 2),
        ("מוטבים", beneficiary_rows, 2),
        ("מסלולי השקעה", track_rows, 2),
    ]

    for (
        source_name,
        rows,
        policy_index,
    ) in audit_sources:
        already_added = set()

        for row in rows:
            raw_policy_number = safe_value(
                row,
                policy_index,
            )

            normalized_policy_number = (
                normalize_policy_number(
                    raw_policy_number
                )
            )

            if (
                normalized_policy_number
                and normalized_policy_number
                not in final_policy_numbers
                and normalized_policy_number
                not in already_added
            ):
                audit_rows.append(
                    [
                        source_name,
                        raw_policy_number,
                        (
                            "לא נמצאה פוליסה תואמת "
                            "בגיליונות הסופיים"
                        ),
                    ]
                )

                already_added.add(
                    normalized_policy_number
                )

    # -----------------------------------------------------
    # יצירת קובץ הפלט
    # -----------------------------------------------------

    output_workbook = Workbook()

    default_sheet = output_workbook.active
    output_workbook.remove(default_sheet)

    output_summary_sheet = (
        output_workbook.create_sheet(
            "תמצית התיק"
        )
    )

    output_pension_sheet = (
        output_workbook.create_sheet(
            "מוצרים פנסיוניים"
        )
    )

    output_private_sheet = (
        output_workbook.create_sheet(
            "ביטוחי פרט"
        )
    )

    output_audit_sheet = (
        output_workbook.create_sheet(
            "בקרת התאמות"
        )
    )

    copy_summary_sheet(
        summary_sheet,
        output_summary_sheet,
    )

    style_summary_sheet(
        output_summary_sheet
    )

    output_pension_sheet.append(
        pension_output_headers
    )

    for row in pension_output_rows:
        output_pension_sheet.append(row)

    output_private_sheet.append(
        private_output_headers
    )

    for row in private_output_rows:
        output_private_sheet.append(row)

    for row in audit_rows:
        output_audit_sheet.append(row)

    # G היא עמודת סך היתרות
    style_output_sheet(
        output_pension_sheet,
        currency_column=8,
    )

    style_output_sheet(
        output_private_sheet,
    )

    style_output_sheet(
        output_audit_sheet,
    )

    output_buffer = BytesIO()

    output_workbook.save(
        output_buffer
    )

    output_buffer.seek(0)

    return (
        output_buffer,
        len(audit_rows) - 1,
    )


# =========================================================
# ממשק המערכת
# =========================================================

st.markdown(
    """
    <style>
    html, body, [class*="css"] {
        direction: rtl;
        text-align: right;
    }

    [data-testid="stFileUploader"] {
        direction: rtl;
    }

    [data-testid="stFileUploader"] section {
        direction: rtl;
    }

    .block-container {
        padding-top: 2rem;
        padding-bottom: 3rem;
        max-width: 1200px;
    }

    .stButton button {
        font-size: 18px;
        font-weight: bold;
        min-height: 48px;
    }

    .stDownloadButton button {
        font-size: 18px;
        font-weight: bold;
        min-height: 48px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("📊 מערכת הפקת דוחות CRM")

st.write(
    "העלי את דוח ה־CRM המקורי והמערכת תפיק "
    "דוח מצומצם, מאוחד ומוכן להדפסה."
)

uploaded_file = st.file_uploader(
    "בחרי קובץ Excel",
    type=["xlsx"],
)

if uploaded_file is not None:
    st.success("הקובץ נטען בהצלחה.")

    if st.button(
        "הפקת הדוח",
        type="primary",
        use_container_width=True,
    ):
        try:
            with st.spinner(
                "המערכת מעבדת ומעצבת את הדוח..."
            ):
                output_file, unmatched_count = (
                    process_excel(
                        uploaded_file
                    )
                )

            st.success(
                "הדוח הופק ועוצב בהצלחה!"
            )

            if unmatched_count > 0:
                st.warning(
                    f"נמצאו {unmatched_count} "
                    "מספרי פוליסה ללא התאמה. "
                    "הם מופיעים בגיליון "
                    "בקרת התאמות."
                )
            else:
                st.info(
                    "כל הרשומות הותאמו "
                    "למספרי הפוליסה."
                )

            original_name = (
                uploaded_file.name.rsplit(
                    ".",
                    1,
                )[0]
            )

            output_name = (
                f"{original_name}_מעובד_ומעוצב.xlsx"
            )

            st.download_button(
                label="⬇️ הורדת הדוח המעוצב",
                data=output_file,
                file_name=output_name,
                mime=(
                    "application/vnd.openxmlformats-"
                    "officedocument.spreadsheetml.sheet"
                ),
                use_container_width=True,
            )

        except Exception as error:
            st.error(
                "לא ניתן היה לעבד את הקובץ."
            )

            st.exception(error)