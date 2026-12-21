
from pathlib import Path
from decimal import Decimal, InvalidOperation
import re
import logging
import traceback
import os
import csv
from datetime import datetime

from openpyxl import load_workbook
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


# =========================================================
# تنظیمات
# =========================================================
BASE_DIR = Path(
    r"C:\Users\Kashefi.Mahdi\Desktop\ارسالی دی ماه 1405 برای شوراها\شعبه 2671 مجتمع 27"
)

EXCEL_FILE = BASE_DIR / "data.xlsx"
TEMPLATE_FILE = BASE_DIR / "template.docx"
OUTPUT_DIR = BASE_DIR / "خروجی"
LOG_FILE = BASE_DIR / "گزارش_اجرای_برنامه.txt"
ERROR_CSV = BASE_DIR / "ردیف‌های_ناموفق.csv"

SHEET_NAME = "Sheet1"
FONT_NAME = "B Zar"
FONT_SIZE = 12

# ردیف و ستون‌های جدول قالب (اندیس از صفر)
DEFENDANT_ROW_INDEX = 2
FIRST_NAME_CELL_INDEX = 1
SURNAME_CELL_INDEX = 2
NATIONAL_ID_CELL_INDEX = 4

COL_NATIONAL_ID = "کد ملی"
COL_FULL_NAME = "نام و نام خانوادگی"
COL_AMOUNT = "مبلغ"

BIDI_CHARS = "\u200e\u200f\u202a\u202b\u202c\u202d\u202e\u2066\u2067\u2069"

DIGIT_TRANSLATION = str.maketrans(
    "0123456789٠١٢٣٤٥٦٧٨٩",
    "۰۱۲۳۴۵۶۷۸۹۰۱۲۳۴۵۶۷۸۹"
)

ASCII_DIGITS = str.maketrans(
    "۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩",
    "01234567890123456789"
)

BASE_DIR.mkdir(parents=True, exist_ok=True)

logging.basicConfig(
    filename=str(LOG_FILE),
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    encoding="utf-8",
    force=True,
)


# =========================================================
# نرمال‌سازی
# =========================================================
def to_persian_digits(value):
    return str(value).translate(DIGIT_TRANSLATION)


def normalize_persian_text(value):
    text = str(value or "")
    text = text.replace("ي", "ی").replace("ك", "ک")
    text = text.replace("\u200c", " ")
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def normalize_national_id(value, number_format=None):
    if value is None or isinstance(value, bool):
        raise ValueError("کد ملی خالی یا نامعتبر است.")

    if isinstance(value, float):
        if not value.is_integer():
            raise ValueError(f"کد ملی عدد صحیح نیست: {value}")
        value = int(value)

    if isinstance(value, int):
        result = str(value)

        if re.fullmatch(r"0{10}", str(number_format or "").strip()):
            result = result.zfill(10)

    else:
        result = str(value).strip().translate(ASCII_DIGITS)

        if result.endswith(".0") and result[:-2].isdigit():
            result = result[:-2]

    if not result.isdigit():
        raise ValueError(f"کد ملی باید فقط شامل رقم باشد: {value}")

    if len(result) < 10:
        result = result.zfill(10)

    if len(result) != 10:
        raise ValueError(
            f"کد ملی باید ده‌رقمی باشد؛ مقدار موجود: {result}"
        )

    return to_persian_digits(result)


# =========================================================
# اصلاح نمایش مبلغ
# =========================================================
def format_amount(value):
    if value is None or str(value).strip() == "":
        raise ValueError("مبلغ خالی است.")

    if isinstance(value, bool):
        raise ValueError("مبلغ نامعتبر است.")

    text = str(value).strip()

    text = (
        text.replace(",", "")
        .replace("٬", "")
        .replace("،", "")
    )

    text = re.sub(r"\s+", "", text).translate(ASCII_DIGITS)

    try:
        amount = Decimal(text)
    except (InvalidOperation, ValueError):
        raise ValueError(f"مبلغ قابل تبدیل به عدد نیست: {value}")

    if not amount.is_finite() or amount != amount.to_integral_value():
        raise ValueError(f"مبلغ باید عدد صحیح و معتبر باشد: {value}")

    amount = int(amount)

    if amount < 0:
        raise ValueError("مبلغ منفی مجاز نیست.")

    formatted_amount = f"{amount:,}"
    formatted_amount = to_persian_digits(formatted_amount)
    formatted_amount = formatted_amount.replace(",", "\u200e,\u200e")

    return f"{formatted_amount} ریال"


def split_full_name(full_name):
    parts = normalize_persian_text(full_name).split()

    if len(parts) < 2:
        raise ValueError(
            f"نام و نام خانوادگی کامل نیست: {full_name}"
        )

    return parts[0], " ".join(parts[1:])


# =========================================================
# فونت فقط برای متن جایگزین‌شده
# =========================================================
def set_run_font(run):
    run.font.name = FONT_NAME
    run.font.size = Pt(FONT_SIZE)

    r_pr = run._element.get_or_add_rPr()

    r_fonts = r_pr.rFonts

    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)

    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        r_fonts.set(qn(f"w:{attr}"), FONT_NAME)

    for tag in ("w:sz", "w:szCs"):
        element = r_pr.find(qn(tag))

        if element is None:
            element = OxmlElement(tag)
            r_pr.append(element)

        element.set(qn("w:val"), str(FONT_SIZE * 2))

    rtl = r_pr.find(qn("w:rtl"))

    if rtl is None:
        rtl = OxmlElement("w:rtl")
        r_pr.append(rtl)

    rtl.set(qn("w:val"), "1")


# =========================================================
# ابزار ساخت فیلد شرطی Word
# =========================================================
def append_field_char(paragraph, field_type):
    run = OxmlElement("w:r")
    field_char = OxmlElement("w:fldChar")
    field_char.set(qn("w:fldCharType"), field_type)
    run.append(field_char)
    paragraph._p.append(run)


def append_instruction(paragraph, instruction):
    run = OxmlElement("w:r")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = instruction
    run.append(instr)
    paragraph._p.append(run)


def append_field_result(paragraph, value):
    run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")

    r_fonts = OxmlElement("w:rFonts")

    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        r_fonts.set(qn(f"w:{attr}"), FONT_NAME)

    r_pr.append(r_fonts)

    for tag in ("w:sz", "w:szCs"):
        element = OxmlElement(tag)
        element.set(qn("w:val"), str(FONT_SIZE * 2))
        r_pr.append(element)

    rtl = OxmlElement("w:rtl")
    rtl.set(qn("w:val"), "1")
    r_pr.append(rtl)

    run.append(r_pr)

    text = OxmlElement("w:t")
    text.text = value
    run.append(text)

    paragraph._p.append(run)


def add_page_two_conditional_field(paragraph, case_number):
    """
    ساخت فیلد شرطی Word:

    اگر PAGE برابر 2 باشد، شماره پرونده نمایش داده شود.
    در غیر این صورت خروجی خالی باشد.
    """

    number_text = to_persian_digits(case_number)

    # شروع فیلد IF
    append_field_char(paragraph, "begin")
    append_instruction(paragraph, " IF ")

    # فیلد داخلی PAGE
    append_field_char(paragraph, "begin")
    append_instruction(paragraph, " PAGE ")
    append_field_char(paragraph, "separate")
    append_field_result(paragraph, "2")
    append_field_char(paragraph, "end")

    # ادامه دستور IF
    append_instruction(
        paragraph,
        f' = 2 "{number_text}" "" '
    )

    # نتیجه اولیه خالی
    append_field_char(paragraph, "separate")
    append_field_char(paragraph, "end")


# =========================================================
# درج شماره فقط در صفحه دوم
# =========================================================
def add_case_number_footer(doc, case_number):
    """
    شماره پرونده فقط در صفحه دوم نمایش داده می‌شود.

    صفحه اول: بدون شماره
    صفحه دوم: شماره فارسی پرونده
    صفحه سوم به بعد: بدون شماره

    محل درج: سمت راست پابرگ.
    فاصله پابرگ و حاشیه‌های قالب تغییر نمی‌کنند.
    """

    processed_parts = set()

    for section in doc.sections:

        footers = (
            section.footer,
            section.first_page_footer,
            section.even_page_footer,
        )

        for footer in footers:

            part_id = str(footer.part.partname)

            if part_id in processed_parts:
                continue

            processed_parts.add(part_id)

            # ساخت پاراگراف جدید در انتهای پابرگ
            paragraph = footer.add_paragraph()

            paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.line_spacing = 1

            # راست‌به‌چپ
            p_pr = paragraph._p.get_or_add_pPr()

            bidi = p_pr.find(qn("w:bidi"))

            if bidi is None:
                bidi = OxmlElement("w:bidi")
                p_pr.append(bidi)

            bidi.set(qn("w:val"), "1")

            # فیلد شرطی شماره صفحه دوم
            add_page_two_conditional_field(
                paragraph,
                case_number
            )

            logging.info(
                "فیلد شماره %s برای نمایش در صفحه دوم "
                "در پابرگ %s درج شد.",
                case_number,
                part_id
            )

    # درخواست به‌روزرسانی فیلدها هنگام باز شدن در Word
    settings = doc.settings._element

    update_fields = settings.find(qn("w:updateFields"))

    if update_fields is None:
        update_fields = OxmlElement("w:updateFields")
        settings.append(update_fields)

    update_fields.set(qn("w:val"), "true")


# =========================================================
# پیمایش پاراگراف‌ها و جدول‌های تو در تو
# =========================================================
def iter_table_paragraphs(table):
    for row in table.rows:
        for cell in row.cells:
            yield from iter_cell_paragraphs(cell)


def iter_cell_paragraphs(cell):
    for paragraph in cell.paragraphs:
        yield paragraph

    for table in cell.tables:
        yield from iter_table_paragraphs(table)


def iter_document_paragraphs(doc):
    for paragraph in doc.paragraphs:
        yield paragraph

    for table in doc.tables:
        yield from iter_table_paragraphs(table)

    for section in doc.sections:
        for paragraph in section.header.paragraphs:
            yield paragraph

        for table in section.header.tables:
            yield from iter_table_paragraphs(table)

        for paragraph in section.footer.paragraphs:
            yield paragraph

        for table in section.footer.tables:
            yield from iter_table_paragraphs(table)


def unique_paragraphs(paragraphs):
    """جلوگیری از پردازش تکراری پاراگراف‌های سلول‌های ادغام‌شده."""

    seen = set()

    for paragraph in paragraphs:
        element = paragraph._p

        if element in seen:
            continue

        seen.add(element)
        yield paragraph


# =========================================================
# جایگزینی امن بازه متن در چند Run
# =========================================================
def replace_run_range(paragraph, start, end, replacement):
    runs = list(paragraph.runs)

    if not runs:
        raise ValueError("پاراگراف فاقد Run قابل ویرایش است.")

    original_texts = [run.text or "" for run in runs]
    full_text = "".join(original_texts)

    if start < 0 or end < start or end > len(full_text):
        raise ValueError("محدوده جایگزینی متن معتبر نیست.")

    offsets = []
    pos = 0

    for txt in original_texts:
        offsets.append((pos, pos + len(txt)))
        pos += len(txt)

    if start == end:
        for i, (a, b) in enumerate(offsets):
            if a <= start <= b:
                local = start - a

                runs[i].text = (
                    original_texts[i][:local]
                    + replacement
                    + original_texts[i][local:]
                )

                set_run_font(runs[i])
                return

        target = runs[0]
        target.text = replacement
        set_run_font(target)
        return

    first = None
    last = None

    for i, (a, b) in enumerate(offsets):
        if b > start and a < end:
            if first is None:
                first = i

            last = i

    if first is None or last is None:
        raise ValueError("Runهای محل جایگزینی پیدا نشدند.")

    first_start = start - offsets[first][0]
    last_end = end - offsets[last][0]

    if first == last:
        txt = original_texts[first]

        runs[first].text = (
            txt[:first_start] + replacement + txt[last_end:]
        )

        set_run_font(runs[first])
        return

    runs[first].text = (
        original_texts[first][:first_start] + replacement
    )

    set_run_font(runs[first])

    for i in range(first + 1, last):
        runs[i].text = ""

    runs[last].text = original_texts[last][last_end:]


def replace_cell_content(cell, value):
    value = str(value)

    if not cell.paragraphs:
        raise ValueError("خانه جدول پاراگراف قابل ویرایش ندارد.")

    paragraph = cell.paragraphs[0]

    if paragraph.runs:
        first_run = paragraph.runs[0]
        first_run.text = value
        set_run_font(first_run)

        for run in paragraph.runs[1:]:
            run.text = ""

    else:
        run = paragraph.add_run(value)
        set_run_font(run)


# =========================================================
# پیدا کردن مبلغ در متن دادخواست
# =========================================================
PETITION_PATTERN = re.compile(
    r"تخصیص[\s" + BIDI_CHARS + r"]*"
    r"اعتبار[\s" + BIDI_CHARS + r"]*"
    r"خرید[\s" + BIDI_CHARS + r"]*"
    r"مبلغ"
    r"(?P<middle>[\s\S]{0,160}?)"
    r"طلبکار[\s" + BIDI_CHARS + r"]*است",
    flags=re.IGNORECASE,
)


def insert_amount_into_petition(doc, amount_text):
    for paragraph in unique_paragraphs(
        iter_document_paragraphs(doc)
    ):
        text = paragraph.text or ""

        if "تخصیص" not in text or "طلبکار" not in text:
            continue

        match = PETITION_PATTERN.search(text)

        if not match:
            continue

        replace_run_range(
            paragraph,
            match.start("middle"),
            match.end("middle"),
            " " + amount_text + " ",
        )

        return True

    return False


# =========================================================
# خواندن Excel
# =========================================================
def find_column(headers, expected_name):
    expected = normalize_persian_text(expected_name)

    for index, header in enumerate(headers):
        if normalize_persian_text(header) == expected:
            return index

    return None


def read_excel_records():
    if not EXCEL_FILE.exists():
        raise FileNotFoundError(
            f"فایل Excel پیدا نشد:\n{EXCEL_FILE}"
        )

    workbook = load_workbook(
        EXCEL_FILE,
        data_only=True,
        read_only=True
    )

    try:
        if SHEET_NAME in workbook.sheetnames:
            sheet = workbook[SHEET_NAME]

        else:
            sheet = workbook.active

            logging.warning(
                "برگه '%s' پیدا نشد؛ از برگه فعال '%s' استفاده شد.",
                SHEET_NAME,
                sheet.title
            )

        header_row = next(
            sheet.iter_rows(min_row=1, max_row=1),
            ()
        )

        headers = [cell.value for cell in header_row]

        national_id_col = find_column(headers, COL_NATIONAL_ID)
        full_name_col = find_column(headers, COL_FULL_NAME)
        amount_col = find_column(headers, COL_AMOUNT)

        missing = [
            name
            for name, idx in (
                (COL_NATIONAL_ID, national_id_col),
                (COL_FULL_NAME, full_name_col),
                (COL_AMOUNT, amount_col),
            )
            if idx is None
        ]

        if missing:
            raise ValueError(
                "ستون‌های ضروری پیدا نشدند: "
                + "، ".join(missing)
                + "\nستون‌های موجود: "
                + "، ".join(
                    str(h) for h in headers if h is not None
                )
            )

        records = []

        needed = max(
            national_id_col,
            full_name_col,
            amount_col
        )

        for row_number, row in enumerate(
            sheet.iter_rows(min_row=2),
            start=2
        ):

            if len(row) <= needed:
                row = tuple(row) + (None,) * (
                    needed + 1 - len(row)
                )

            id_cell = row[national_id_col]
            name_cell = row[full_name_col]
            amount_cell = row[amount_col]

            id_value = id_cell.value
            name_value = name_cell.value
            amount_value = amount_cell.value

            if all(
                v is None or str(v).strip() == ""
                for v in (id_value, name_value, amount_value)
            ):
                continue

            records.append({
                "excel_row": row_number,
                "national_id_raw": id_value,
                "national_id_format": id_cell.number_format,
                "full_name": normalize_persian_text(name_value),
                "amount": amount_value,
            })

        return records

    finally:
        workbook.close()


# =========================================================
# نام یکتای خروجی
# =========================================================
def safe_filename(name):
    name = re.sub(
        r'[<>:"/\\|?*\x00-\x1F]',
        "_",
        str(name)
    )

    return (name.strip().rstrip(". ") or "بدون_نام")[:120]


def unique_output_path(name, national_id):
    base = safe_filename(name)

    path = OUTPUT_DIR / (
        f"{base}_{safe_filename(national_id)}.docx"
    )

    counter = 2

    while path.exists():
        path = OUTPUT_DIR / (
            f"{base}_{safe_filename(national_id)}_{counter}.docx"
        )

        counter += 1

    return path


# =========================================================
# تولید یک دادخواست
# =========================================================
def create_petition(record, case_number):

    full_name = record["full_name"]

    if not full_name:
        raise ValueError("نام و نام خانوادگی خالی است.")

    national_id = normalize_national_id(
        record["national_id_raw"],
        record["national_id_format"]
    )

    first_name, surname = split_full_name(full_name)

    amount_text = format_amount(record["amount"])

    doc = Document(TEMPLATE_FILE)

    if not doc.tables:
        raise ValueError("قالب Word جدول ندارد.")

    table = doc.tables[0]

    if DEFENDANT_ROW_INDEX >= len(table.rows):
        raise IndexError(
            f"ردیف خوانده با اندیس {DEFENDANT_ROW_INDEX} وجود ندارد."
        )

    row = table.rows[DEFENDANT_ROW_INDEX]

    required = max(
        FIRST_NAME_CELL_INDEX,
        SURNAME_CELL_INDEX,
        NATIONAL_ID_CELL_INDEX
    )

    if required >= len(row.cells):
        raise IndexError(
            "تعداد ستون‌های جدول با تنظیمات برنامه مطابقت ندارد."
        )

    # جایگزینی مشخصات خوانده
    replace_cell_content(
        row.cells[FIRST_NAME_CELL_INDEX],
        to_persian_digits(first_name)
    )

    replace_cell_content(
        row.cells[SURNAME_CELL_INDEX],
        to_persian_digits(surname)
    )

    replace_cell_content(
        row.cells[NATIONAL_ID_CELL_INDEX],
        national_id
    )

    # جایگزینی مبلغ
    if not insert_amount_into_petition(doc, amount_text):
        raise ValueError(
            "محل مبلغ پیدا نشد: عبارت "
            "«تخصیص اعتبار خرید مبلغ ... طلبکار است» "
            "در پاراگراف‌های Word پیدا نشد."
        )

    # درج شماره فقط در صفحه دوم
    add_case_number_footer(doc, case_number)

    # تعیین مسیر خروجی
    output_path = unique_output_path(
        full_name,
        national_id
    )

    temp_path = output_path.with_name(
        output_path.stem + ".tmp.docx"
    )

    try:
        doc.save(temp_path)

        # بررسی قابل‌خواندن بودن فایل Word
        Document(temp_path)

        # انتقال اتمیک فایل موقت به خروجی نهایی
        os.replace(temp_path, output_path)

    finally:
        if temp_path.exists():
            try:
                temp_path.unlink()

            except OSError:
                logging.warning(
                    "پاک کردن فایل موقت ممکن نشد: %s",
                    temp_path
                )

    logging.info(
        "موفق | شماره ردیف: %s | ردیف اکسل: %s | "
        "نام: %s | کد ملی: %s | مبلغ: %s | فایل: %s",
        case_number,
        record["excel_row"],
        full_name,
        national_id,
        amount_text,
        output_path.name
    )

    return output_path


# =========================================================
# گزارش مدیریتی تولید دادخواست
# =========================================================
def create_generation_report(report_rows, run_stamp):
    """
    هر اجرا یک گزارش مستقل می‌سازد تا گزارش‌های قبلی دست‌نخورده بمانند.
    وضعیت چاپ عمداً «در انتظار اتصال برنامه چاپ» است؛
    این برنامه فقط تولید Word را انجام می‌دهد و صف چاپ را کنترل نمی‌کند.
    """
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    report_path = BASE_DIR / f"گزارش_تولید_دادخواست_{run_stamp}.xlsx"

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "گزارش تولید"

    headers = [
        "شماره دادخواست",
        "ردیف اکسل",
        "نام و نام خانوادگی",
        "کد ملی",
        "مبلغ",
        "نام فایل Word",
        "مسیر فایل Word",
        "وضعیت تولید",
        "وضعیت ارسال به صف چاپ",
        "زمان شروع تولید",
        "زمان پایان تولید",
        "شرح خطا",
    ]
    sheet.append(headers)

    for item in report_rows:
        sheet.append([item.get(header, "") for header in headers])

    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in sheet[1]:
        cell.font = Font(name="Arial", bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="center", wrap_text=True)

    widths = [16, 13, 28, 18, 20, 42, 65, 18, 28, 23, 23, 55]
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.row_dimensions[1].height = 34

    workbook.save(report_path)
    workbook.close()
    return report_path


# =========================================================
# اجرای اصلی
# =========================================================
def main():

    print("=" * 68)
    print("تولید دادخواست شورای حل اختلاف")
    print(
        "قالب اصلی حفظ می‌شود؛ مشخصات خوانده و مبلغ جایگزین می‌شوند "
        "و شماره ردیف فقط در صفحه دوم نمایش داده خواهد شد."
    )
    print("=" * 68)

    if not TEMPLATE_FILE.exists():
        raise FileNotFoundError(f"قالب Word پیدا نشد:\n{TEMPLATE_FILE}")

    if not EXCEL_FILE.exists():
        raise FileNotFoundError(f"فایل Excel پیدا نشد:\n{EXCEL_FILE}")

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    records = read_excel_records()

    print(f"رکوردهای دارای داده که از اکسل خوانده شدند: {len(records)}")

    if not records:
        print("هیچ رکوردی در فایل Excel وجود ندارد.")
        return

    run_stamp = datetime.now().astimezone().strftime("%Y%m%d_%H%M%S")
    report_rows = []
    success_count = 0
    failures = []

    # شماره‌ها مطابق ترتیب رکوردهای اکسل تخصیص داده می‌شوند.
    for case_number, record in enumerate(records, start=1):
        started_at = datetime.now().astimezone().isoformat(timespec="seconds")
        report_item = {
            "شماره دادخواست": to_persian_digits(case_number),
            "ردیف اکسل": record.get("excel_row", ""),
            "نام و نام خانوادگی": record.get("full_name", ""),
            "کد ملی": "",
            "مبلغ": str(record.get("amount", "") or ""),
            "نام فایل Word": "",
            "مسیر فایل Word": "",
            "وضعیت تولید": "ناموفق",
            "وضعیت ارسال به صف چاپ": "غیرقابل ارسال - تولید ناموفق",
            "زمان شروع تولید": started_at,
            "زمان پایان تولید": "",
            "شرح خطا": "",
        }

        try:
            # ثبت کد ملی نرمال‌شده در گزارش، مستقل از موفقیت تولید
            report_item["کد ملی"] = normalize_national_id(
                record["national_id_raw"],
                record.get("national_id_format")
            )

            output_path = create_petition(record, case_number)

            report_item["نام فایل Word"] = output_path.name
            report_item["مسیر فایل Word"] = str(output_path)
            report_item["وضعیت تولید"] = "موفق"
            report_item["وضعیت ارسال به صف چاپ"] = "در انتظار اتصال برنامه چاپ"
            success_count += 1

            print(
                f"موفق | شماره {to_persian_digits(case_number)} | "
                f"ردیف اکسل {record['excel_row']} | {output_path.name}"
            )

        except Exception as exc:
            message = str(exc)
            report_item["شرح خطا"] = message

            failures.append({
                "شماره ردیف": case_number,
                "ردیف اکسل": record.get("excel_row", ""),
                "نام": record.get("full_name", ""),
                "کد ملی خام": record.get("national_id_raw", ""),
                "مبلغ خام": record.get("amount", ""),
                "خطا": message,
            })

            logging.error(
                "ناموفق | شماره ردیف: %s | ردیف اکسل: %s | "
                "نام: %s | کد ملی خام: %r | مبلغ خام: %r | خطا: %s",
                case_number,
                record.get("excel_row"),
                record.get("full_name"),
                record.get("national_id_raw"),
                record.get("amount"),
                message
            )
            logging.debug(traceback.format_exc())

            print(
                f"ناموفق | شماره {to_persian_digits(case_number)} | "
                f"ردیف اکسل {record.get('excel_row')} | "
                f"{record.get('full_name')} | {message}"
            )

        finally:
            report_item["زمان پایان تولید"] = (
                datetime.now().astimezone().isoformat(timespec="seconds")
            )
            report_rows.append(report_item)

    # گزارش خطا با نام مستقل؛ گزارش اجرای قبلی جایگزین نمی‌شود.
    error_csv_path = None
    if failures:
        error_csv_path = BASE_DIR / f"ردیف‌های_ناموفق_{run_stamp}.csv"
        with error_csv_path.open("w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=list(failures[0].keys()))
            writer.writeheader()
            writer.writerows(failures)

    report_path = create_generation_report(report_rows, run_stamp)
    failed_count = len(failures)

    print()
    print("=" * 68)
    print("پایان اجرا")
    print(f"رکوردهای خوانده‌شده: {len(records)}")
    print(f"فایل‌های موفق در این اجرا: {success_count}")
    print(f"رکوردهای ناموفق: {failed_count}")
    print(f"گزارش مدیریتی اکسل: {report_path}")
    print(f"پوشه خروجی: {OUTPUT_DIR}")
    print(f"گزارش اجرا: {LOG_FILE}")
    if error_csv_path:
        print(f"فهرست ردیف‌های ناموفق: {error_csv_path}")
    print("=" * 68)

    logging.info(
        "پایان اجرا | خوانده‌شده: %s | موفق: %s | ناموفق: %s | گزارش: %s",
        len(records),
        success_count,
        failed_count,
        report_path
    )


# =========================================================
# نقطه شروع برنامه
# =========================================================
if __name__ == "__main__":

    try:
        main()

    except Exception as exc:

        logging.exception("خطای اصلی برنامه")

        print("\nبرنامه با خطا متوقف شد:")
        print(exc)

    input("\nبرای بستن پنجره Enter را بزنید...")
