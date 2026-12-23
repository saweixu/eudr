import streamlit as st
import pandas as pd

import re

from pathlib import Path
from io import BytesIO
from copy import copy
from decimal import Decimal, ROUND_HALF_UP
from zipfile import ZipFile, ZIP_DEFLATED

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.styles import Border, Side
from openpyxl.utils import get_column_letter


# ============================================================
# CONFIGURATION
# ============================================================

ROOT = Path(__file__).resolve().parent

TEMPLATE_FILE = ROOT / "Template_Invoice.xlsx"


# ============================================================
# LANGUE
# ============================================================

from html import escape as html_escape


class DutyCard:
    colors = {
        "blue": ("#DCEBFF", "#1956A7"),
        "violet": ("#EDE2FF", "#6736A6"),
        "teal": ("#CFF4F3", "#096A72"),
        "amber": ("#FFE6C1", "#924600"),
        "green": ("#D4F5DE", "#13663D"),
    }

    def __init__(self, column, tone):
        self.slot = column.empty()
        self.bg, self.ink = self.colors[tone]

    def metric(self, label, value, delta=None, delta_color=None):
        sign = ""
        if delta is not None:
            number = str(delta).strip()
            arrow = "↓" if number.startswith("-") else "↑"
            if not number.strip("+-0.,"):
                arrow = "="
            sign = arrow + " " + html_escape(number)
        self.slot.markdown(
            f'<div style="background:{self.bg} !important;color:{self.ink} !important;'
            f'border:1px solid {self.ink}40;border-left:4px solid {self.ink};'
            'border-radius:12px;padding:10px 13px;min-height:98px;'
            'box-sizing:border-box;overflow-wrap:anywhere;line-height:1.28;">'
            f'<div style="font-size:14px;font-weight:600;">{html_escape(str(label))}</div>'
            '<div style="font-size:clamp(18px,1.45vw,25px);font-weight:750;'
            'font-variant-numeric:tabular-nums;margin:4px 0;">'
            f'{html_escape(str(value))}</div>'
            f'<div style="font-size:13px;font-weight:500;">{sign}</div></div>',
            unsafe_allow_html=True
        )


def tr(en, cn):

    return (
        en
        if st.session_state.get("language", "CN") == "EN"
        else cn
    )


def clean(value):

    return "" if value is None else str(value).strip()


def D(value):

    return Decimal(str(value))


# ============================================================
# TOTALS
# ============================================================

FIELDS = [

    "Cartons",
    "Pieces",
    "Value",
    "Net",
    "Gross"

]


def totals(items):

    return {

        key: sum(

            (D(item[key]) for item in items),

            Decimal("0")

        )

        for key in FIELDS

    }


# ============================================================
# NUMERO DU CONTENEUR
# ============================================================

def extract_container():

    pattern = r"(?<![A-Z0-9])[A-Z]{4}\d{7}(?!\d)"

    filename = st.session_state.get(
        "invoice_name", ""
    ).upper()

    match = re.search(pattern, filename)

    if match:

        return match.group(0)

    raw = st.session_state.get("invoice_raw")

    if raw:

        wb = load_workbook(

            BytesIO(raw),

            read_only=True,

            data_only=True

        )

        sheet = st.session_state.get(
            "selected_sheet"
        )

        ws = (

            wb[sheet]

            if sheet in wb.sheetnames

            else wb.active

        )

        for row in ws.iter_rows(

            min_row=1,

            max_row=19,

            values_only=True

        ):

            for value in row:

                match = re.search(

                    pattern,

                    clean(value).upper()

                )

                if match:

                    result = match.group(0)

                    wb.close()

                    return result

        wb.close()

    return ""


# ============================================================
# LECTURE DES SOCIETES
# ============================================================

def normalize_field(value):

    return re.sub(

        r"[\s\.\-_:：/]+",

        "",

        clean(value).casefold()

    )


def get_field(record, *names):

    if not record:
        return ""

    normalized = {

        normalize_field(key): clean(value)

        for key, value in record.items()

    }

    for name in names:

        value = normalized.get(

            normalize_field(name),

            ""

        )

        if value:
            return value

    return ""


def company_name(record):

    if not record:
        return ""

    name = get_field(

        record,

        "Company Name",

        "Company",

        "Name",

        "Consignor Name",

        "Consignee Name",

        "Exporter",

        "Importer",

        "Exportateur",

        "Importateur",

        "公司名称",

        "出口商名称",

        "进口商名称"

    )

    if name:
        return name

    return next(

        (

            clean(value)

            for value in record.values()

            if clean(value)

        ),

        ""

    )


def company_data(record):

    return {

        "name": company_name(record),

        "address": get_field(

            record,

            "Address",

            "Street and No.",

            "Street",

            "Adresse",

            "详细地址",

            "地址"

        ),

        "postcode": get_field(

            record,

            "Postcode",

            "Postal Code",

            "ZIP",

            "Code postal",

            "邮编"

        ),

        "city": get_field(

            record,

            "City",

            "Ville",

            "城市"

        ),

        "country": get_field(

            record,

            "Country",

            "Pays",

            "国家"

        ),

        "vat": get_field(

            record,

            "VAT",

            "VAT Number",

            "Consignee VAT",

            "TVA",

            "增值税号"

        ),

        "eori": get_field(

            record,

            "EORI",

            "EORI Number",

            "Consignee EORI",

            "进口商登记号"

        ),

        "email": get_field(

            record,

            "Email",

            "E-mail",

            "邮箱",

            "进口商电邮"

        )

    }


# ============================================================
# DETECTION DU MODELE
# ============================================================

def find_sheet(wb, name):

    target = name.strip().upper()

    for ws in wb.worksheets:

        if ws.title.strip().upper() == target:

            return ws

    raise ValueError(

        tr(

            f"Sheet {name} not found.",

            f"找不到工作表 {name}。"

        )

    )


def find_article_header(ws):

    for row in ws.iter_rows(

        min_row=1,

        max_row=min(ws.max_row, 50)

    ):

        text = " ".join(

            clean(cell.value).upper()

            for cell in row

        )

        if (

            "DESCRIPTION OF GOODS" in text

            or (

                "ARTICLE" in text

                and "QUANTITY" in text

            )

        ):

            return row[0].row

    raise ValueError(

        tr(

            f"Item header not found in {ws.title}.",

            f"无法识别 {ws.title} 商品标题行。"

        )

    )


def find_sum_row(ws, start):

    for i in range(start, ws.max_row + 1):

        for col in range(1, 5):

            value = clean(
                ws.cell(i, col).value
            ).upper()

            if value in ["SUM", "TOTAL", "GRAND TOTAL"]:

                return i

    return None


# ============================================================
# COPIE DE LA PRESENTATION
# ============================================================

def copy_style(source, target):

    target.font = copy(source.font)

    target.fill = copy(source.fill)

    target.border = copy(source.border)

    target.alignment = copy(source.alignment)

    target.number_format = source.number_format

    target.protection = copy(source.protection)


def copy_dimensions(source, target, max_col):

    for col in range(1, max_col + 1):

        letter = get_column_letter(col)

        dimension = source.column_dimensions[letter]

        if dimension.width:

            target.column_dimensions[letter].width = (
                dimension.width
            )

        target.column_dimensions[letter].hidden = False


def copy_header(source, target, header_row, max_col):

    copy_dimensions(source, target, max_col)

    for row in range(1, header_row + 1):

        target.row_dimensions[row].height = (

            source.row_dimensions[row].height

        )

        for col in range(1, max_col + 1):

            src = source.cell(row, col)

            dst = target.cell(row, col)

            copy_style(src, dst)

            # Ne copier que les titres de colonnes
            # Les coordonnées seront reconstruites

            if row == header_row:

                dst.value = src.value

    for merged in source.merged_cells.ranges:

        if (

            merged.max_row <= header_row

            and merged.max_col <= max_col

        ):

            target.merge_cells(str(merged))


def write_cell(ws, row, col, value):

    cell = ws.cell(row, col)

    # Rechercher la cellule principale
    # si la cellule appartient à une fusion

    for merged in ws.merged_cells.ranges:

        if cell.coordinate in merged:

            cell = ws.cell(

                merged.min_row,

                merged.min_col

            )

            break

    if isinstance(value, Decimal):

        value = float(value)

    cell.value = value

    if isinstance(value, str):

        cell.data_type = "s"

    return cell


# ============================================================
# EN-TETE INVOICE
# ============================================================

def fill_invoice_header(

    source,

    ws,

    header_row,

    invoice_number,

    partner,

    draft

):

    exporter = company_data(

        partner.get("exporter")

    )

    importer = company_data(

        partner.get("importer")

    )

    currency = partner.get("currency", "EUR")

    procedure = partner.get("procedure", "4200")

    terms = partner.get("terms", "CIF")

    label_rules = {

        "consignorname": exporter["name"],

        "referencenumber": invoice_number,

        "invoiceno": invoice_number,

        "invoicedate": partner["invoice_date"],

        "consigneename": importer["name"],

        "arrivaltransportmeansid": "",

        "consigneevat": importer["vat"],

        "consigneeeori": importer["eori"],

        "currency": currency,

        "deliveryterms": terms,

        "deliverycity": partner.get("delivery_city", "Rotterdam"),

        "deliverycountry": partner.get("delivery_country", "DE"),

        "procedure": procedure,

        "email": importer["email"]

    }

    importer_section = False

    # Les deux lignes de titre précèdent Consignor Name.
    anchor = next((
        r for r in range(1, header_row)
        if normalize_field(source.cell(r, 1).value).startswith("consignorname")
        or any(normalize_field(source.cell(r, c).value).startswith("invoiceno")
               for c in range(7, 13))
    ), None)
    if not anchor or anchor < 3:
        raise ValueError(tr("Unrecognized INVOICE header.", "无法识别发票表头。"))

    write_cell(ws, anchor - 2, 1, exporter["name"])
    title = {"1": "COMMERCIAL INVOICE", "6": "PROFORMA INVOICE"}[partner["calculation_method"]]
    write_cell(ws, anchor - 1, 1, ("DRAFT - " if draft else "") + title)
    label = clean(source.cell(anchor, 1).value)
    if not normalize_field(label).startswith("consignorname"):
        label = "Consignor Name：\n出口商名称 :"
    write_cell(ws, anchor, 1, label)
    write_cell(ws, anchor, 3, exporter["name"])

    for row in range(1, header_row):

        for col in range(1, 13):

            source_cell = source.cell(row, col)

            original = clean(source_cell.value)

            if not original:
                continue

            key = normalize_field(original)

            if row < anchor or (row == anchor and col < 8):
                continue

            if "consigneename" in key:

                importer_section = True

            company = (

                importer

                if importer_section

                else exporter

            )

            value = None

            for label, content in label_rules.items():

                if key.startswith(label):

                    value = content

                    break

            if value is None:

                if key.startswith("streetandno"):

                    value = company["address"]

                elif key.startswith("postcode"):

                    value = company["postcode"]

                elif key.startswith("city"):

                    value = company["city"]

                elif key.startswith("country"):

                    value = company["country"]

            if value is None:
                continue

            write_cell(

                ws,

                row,

                col,

                original

            )

            # Détecter la colonne de valeur
            # après le libellé fusionné

            value_col = col + 2

            for merged in source.merged_cells.ranges:

                if source_cell.coordinate in merged:

                    value_col = merged.max_col + 1

                    break

            if value_col <= 12:

                written = write_cell(

                    ws,

                    row,

                    value_col,

                    value

                )
                if key.startswith("invoicedate"):
                    written.number_format = 'dd"/"mm"/"yyyy'


# ============================================================
# EN-TETE PACKING LIST
# ============================================================

def fill_packing_header(

    source,

    ws,

    header_row,

    invoice_number,

    partner,

    draft

):

    exporter = company_data(

        partner.get("exporter")

    )

    ref = next((
        (r, c) for r in range(1, header_row) for c in range(1, 11)
        if normalize_field(source.cell(r, c).value) in
        {"invoice", "invoiceno", "invoicenumber"}
    ), None)
    if not ref or ref[0] < 3:
        raise ValueError(tr("Unrecognized PACKING LIST header.", "无法识别装箱单表头。"))
    row, col = ref
    title_row = next((
        r for r in range(2, row)
        if "packinglist" in normalize_field(source.cell(r, 1).value)
    ), row - 1)
    write_cell(ws, title_row - 1, 1, exporter["name"])
    write_cell(ws, title_row, 1, "DRAFT - PACKING LIST" if draft else "PACKING LIST")
    cell = source.cell(row, col)
    write_cell(ws, row, col, clean(cell.value))
    value_col = next((m.max_col + 1 for m in source.merged_cells.ranges
                      if cell.coordinate in m), col + 1)
    write_cell(ws, row, value_col, invoice_number)


# ============================================================
# ARTICLES INVOICE
# ============================================================

def fill_invoice_articles(

    source,

    ws,

    header_row,

    items

):

    start = header_row + 1

    source_sum = find_sum_row(source, start)

    for index, item in enumerate(items):

        row = start + index

        values = [

            index + 1,

            item["Description"],

            str(item["HS"]),

            item["UnitPrice"],

            item["Chinese"],

            item["Material"],

            item["Mark"],

            item["Pieces"],

            item["Value"],

            item["Net"],

            item["Gross"],

            item.get("Link", "")

        ]

        ws.row_dimensions[row].height = max(

            source.row_dimensions[start].height or 24,

            24

        )

        for col, value in enumerate(values, 1):

            cell = write_cell(

                ws,

                row,

                col,

                value

            )

            copy_style(

                source.cell(start, col),

                cell

            )

            if col == 3:

                cell.number_format = "@"

            elif col == 4:

                cell.number_format = "0.00####"

            elif col == 8:

                cell.number_format = "0"

            elif col in [9, 10, 11]:

                cell.number_format = "#,##0.00####"

            if col == 12:

                link = clean(value)

                if link.startswith(

                    ("https://", "http://")

                ) and "," not in link:

                    cell.hyperlink = link


    # Totaux

    last = start + len(items)

    data = totals(items)

    for col in range(1, 13):

        cell = ws.cell(last, col)

        if source_sum:

            copy_style(

                source.cell(source_sum, col),

                cell

            )

        else:

            cell.font = Font(bold=True)

    write_cell(ws, last, 2, "SUM")

    write_cell(ws, last, 8, int(data["Pieces"]))

    write_cell(ws, last, 9, data["Value"])

    write_cell(ws, last, 10, data["Net"])

    write_cell(ws, last, 11, data["Gross"])

    for col in [9, 10, 11]:

        ws.cell(last, col).number_format = "#,##0.00####"

    # Pied de page

    footer = last + 2

    write_cell(ws, footer, 3, "SIGNATURE:")

    write_cell(

        ws,

        footer,

        6,

        "European shipping costs:"

    )

    write_cell(ws, footer, 7, "内陆运费")

    write_cell(ws, footer, 8, "Delivery Address :")

    ws.row_dimensions[footer].height = 40

    ws.print_area = f"A1:K{footer+3}"

    return last


# ============================================================
# ARTICLES PACKING LIST
# ============================================================

def fill_packing_articles(

    source,

    ws,

    header_row,

    items

):

    start = header_row + 1

    source_sum = find_sum_row(source, start)

    mixed_rows = {}

    for index, item in enumerate(items):

        row = start + index

        pieces = int(item["Pieces"])

        unit_weight = (

            D(item["Net"]) / D(pieces)

            if pieces > 0

            else Decimal("0")

        )

        cartons = int(item["Cartons"])

        values = [

            index + 1,

            item["Description"],

            item["UnitPrice"],

            item["Chinese"],

            item["Mark"],

            unit_weight,

            cartons if cartons > 0 else None,

            pieces,

            item["Net"],

            item["Gross"]

        ]

        ws.row_dimensions[row].height = max(

            source.row_dimensions[start].height or 24,

            24

        )

        for col, value in enumerate(values, 1):

            cell = write_cell(

                ws,

                row,

                col,

                value

            )

            copy_style(

                source.cell(start, col),

                cell

            )

            if col == 3:

                cell.number_format = "0.00####"

            elif col in [6, 9, 10]:

                cell.number_format = "0.00####"

            elif col in [7, 8]:

                cell.number_format = "0"

        if item.get("MixedCarton"):

            gid = item["SplitGroup"]

            mixed_rows.setdefault(

                gid,

                []

            ).append(row)

    # Fusion des cartons mixtes

    for gid, rows in mixed_rows.items():

        if len(rows) <= 1:
            continue

        first = min(rows)

        last = max(rows)

        if rows != list(range(first, last + 1)):

            raise ValueError(

                tr(

                    "Mixed carton rows must be consecutive.",

                    "混装商品行不连续。"

                )

            )

        carton_total = sum(

            int(ws.cell(row, 7).value or 0)

            for row in rows

        )

        ws.merge_cells(

            start_row=first,

            start_column=7,

            end_row=last,

            end_column=7

        )

        cell = ws.cell(first, 7)

        cell.value = carton_total

        cell.alignment = Alignment(

            horizontal="center",

            vertical="center"

        )


    # Totaux

    last = start + len(items)

    data = totals(items)

    for col in range(1, 11):

        cell = ws.cell(last, col)

        if source_sum:

            copy_style(

                source.cell(source_sum, col),

                cell

            )

        else:

            cell.font = Font(bold=True)

    write_cell(ws, last, 2, "SUM")

    write_cell(ws, last, 7, int(data["Cartons"]))

    write_cell(ws, last, 8, int(data["Pieces"]))

    write_cell(ws, last, 9, data["Net"])

    write_cell(ws, last, 10, data["Gross"])

    ws.cell(last, 9).number_format = "#,##0.00####"

    ws.cell(last, 10).number_format = "#,##0.00####"

    # Pied de page

    footer = last + 2

    write_cell(ws, footer, 2, "SIGNATURE:")

    write_cell(ws, footer, 5, "STAMP:")

    ws.row_dimensions[footer].height = 45

    ws.print_area = f"A1:J{footer+3}"

    return last


# ============================================================
# IMPRESSION
# ============================================================

def configure_print(ws, header_row):

    ws.sheet_view.showGridLines = False

    ws.page_setup.orientation = "landscape"

    ws.page_setup.paperSize = ws.PAPERSIZE_A4

    ws.sheet_properties.pageSetUpPr.fitToPage = True

    ws.page_setup.fitToWidth = 1

    ws.page_setup.fitToHeight = 0

    ws.print_title_rows = f"{header_row}:{header_row}"

    ws.page_margins.left = 0.25

    ws.page_margins.right = 0.25

    ws.page_margins.top = 0.5

    ws.page_margins.bottom = 0.5


# ============================================================
# GENERATION EXCEL
# ============================================================

def generate_excel(

    template,

    items,

    partner,

    invoice_number,

    draft

):

    source_invoice = find_sheet(

        template,

        "INVOICE"

    )

    source_packing = find_sheet(

        template,

        "PACKING LIST"

    )

    invoice_header = find_article_header(

        source_invoice

    )

    packing_header = find_article_header(

        source_packing

    )

    wb = Workbook()

    invoice = wb.active

    invoice.title = "INVOICE"

    packing = wb.create_sheet("PACKING LIST")

    # En-tête INVOICE

    copy_header(

        source_invoice,

        invoice,

        invoice_header,

        12

    )

    fill_invoice_header(

        source_invoice,

        invoice,

        invoice_header,

        invoice_number,

        partner,

        draft

    )

    if partner["calculation_method"] == "1":
        items = [dict(item, Link="") for item in items]
    invoice_sum = fill_invoice_articles(

        source_invoice,

        invoice,

        invoice_header,

        items

    )

    # En-tête PACKING LIST

    copy_header(

        source_packing,

        packing,

        packing_header,

        10

    )

    fill_packing_header(

        source_packing,

        packing,

        packing_header,

        invoice_number,

        partner,

        draft

    )

    packing_sum = fill_packing_articles(

        source_packing,

        packing,

        packing_header,

        items

    )

    configure_print(invoice, invoice_header)

    configure_print(packing, packing_header)

    # Vérification des totaux

    expected = totals(items)

    if (

        invoice.cell(invoice_sum, 8).value

        != int(expected["Pieces"])

    ):

        raise ValueError(tr("Invoice quantity error", "发票件数有误"))

    if (

        packing.cell(packing_sum, 7).value

        != int(expected["Cartons"])

    ):

        raise ValueError(tr("Packing cartons error", "装箱单箱数有误"))

    if (

        packing.cell(packing_sum, 8).value

        != int(expected["Pieces"])

    ):

        raise ValueError(tr("Packing quantity error", "装箱单件数有误"))

    # Vérifier la référence dans les deux feuilles

    for sheet in [invoice, packing]:

        found = any(

            clean(cell.value) == invoice_number

            for row in sheet.iter_rows()

            for cell in row

        )

        if not found:

            raise ValueError(

                tr(

                    f"Invoice number missing from {sheet.title}. Check the Excel template.",

                    f"{sheet.title} 缺少发票编号，请检查模板。"

                )

            )

    if draft:

        for sheet in [invoice, packing]:

            sheet.oddHeader.center.text = "DRAFT"

            sheet.oddHeader.center.size = 18

            sheet.oddHeader.center.color = "FF0000"

    output = BytesIO()

    wb.save(output)

    wb.close()

    output.seek(0)

    return output.getvalue()


# ============================================================
# RECAPITULATIF EXCEL
# ============================================================

def generate_summary(rows):

    output = BytesIO()

    df = pd.DataFrame(rows)

    with pd.ExcelWriter(

        output,

        engine="openpyxl"

    ) as writer:

        df.to_excel(

            writer,

            sheet_name="SUMMARY",

            index=False

        )

        ws = writer.book["SUMMARY"]
        for cell in ws["B"][1:]:
            cell.number_format = 'dd"/"mm"/"yyyy'

        ws.freeze_panes = "B2"

        ws.auto_filter.ref = ws.dimensions

        for cell in ws[1]:

            cell.fill = PatternFill(

                "solid",

                fgColor="17365D"

            )

            cell.font = Font(

                bold=True,

                color="FFFFFF"

            )

            cell.alignment = Alignment(

                horizontal="center"

            )

        ws.row_dimensions[1].height = 28

        for column in ws.columns:

            width = max(

                len(clean(cell.value))

                for cell in column

            )

            ws.column_dimensions[

                column[0].column_letter

            ].width = min(max(width + 4, 14), 50)

            for cell in column:

                if cell.data_type == "f":

                    cell.data_type = "s"

    return output.getvalue()


# ============================================================
# INTERFACE ETAPE 4
# ============================================================

def render_step4():

    st.header(

        tr(

            "📥 Export invoices",

            "📥 发票导出"

        )

    )

    invoices = st.session_state.get(

        "final_invoices",

        []

    )

    partners = st.session_state.get(

        "final_partners",

        []

    )

    if st.button(

        tr(

            "← Back to invoice split",

            "← 返回发票拆分"

        )

    ):

        st.session_state.step = 3

        st.rerun()

    if not invoices:

        st.warning(

            tr(

                "No invoice available.",

                "暂无可导出的发票。"

            )

        )

        st.stop()

    if not TEMPLATE_FILE.exists():

        st.error(

            tr(

                "Template_Invoice.xlsx is missing from the GitHub repository.",

                "GitHub中缺少Template_Invoice.xlsx文件。"

            )

        )

        st.stop()

    if len(partners) != len(invoices):

        st.error(

            tr(

                "Company records do not match the invoice count.",

                "公司信息与发票数量不一致。"

            )

        )

        st.stop()

    # --------------------------------------------------------
    # CONTENEUR
    # --------------------------------------------------------

    container = extract_container()

    if not container:

        container = st.text_input(

            tr(

                "Container number",

                "集装箱编号"

            )

        ).strip().upper()

        if not re.fullmatch(

            r"[A-Z]{4}\d{7}",

            container

        ):

            st.warning(

                tr(

                    "Enter a valid container number.",

                    "请输入正确的集装箱编号。"

                )

            )

            st.stop()

    st.success(

        tr(

            f"Container {container}",

            f"集装箱编号：{container}"

        )

    )

    # --------------------------------------------------------
    # VERIFICATION GENERALE
    # --------------------------------------------------------

    original = st.session_state.get(

        "regrouped_articles",

        []

    )

    all_items = [

        item

        for invoice in invoices

        for item in invoice

    ]

    if not original or totals(original) != totals(all_items):

        st.error(

            tr(

                "Totals do not match the corrected invoice.",

                "拆分后总数与修改后的发票不一致。"

            )

        )

        st.stop()

    if any(not invoice for invoice in invoices):

        st.error(

            tr(

                "An invoice is empty.",

                "存在空发票。"

            )

        )

        st.stop()

    # --------------------------------------------------------
    # VERIFICATION DES SOCIETES
    # --------------------------------------------------------

    missing = []

    used_importers = set()

    for index, partner in enumerate(partners):
        if not partner.get("invoice_date"):
            st.error(tr(f"Invoice {index+1} — enter the date in step 3.",
                        f"发票 {index+1} 请返回第三步填写日期。"))
            st.stop()
        if partner.get("calculation_method") not in ("1", "6"):
            st.error(tr(f"Invoice {index+1} — select the valuation method in step 3.",
                        f"发票 {index+1} 请返回第三步选择估价方法。"))
            st.stop()

        exporter = company_data(

            partner.get("exporter")

        )

        importer = company_data(

            partner.get("importer")

        )

        if not exporter["name"] or not importer["name"]:

            missing.append(index + 1)

        importer_id = (

            importer["eori"]

            or importer["vat"]

            or importer["name"]

        ).strip().casefold()

        if importer_id:

            if importer_id in used_importers:

                st.error(

                    tr(

                        "An importer appears on multiple invoices.",

                        "多张发票使用了同一个进口商。"

                    )

                )

                st.stop()

            used_importers.add(importer_id)

    draft = bool(missing)

    if draft:

        st.warning(

            tr(

                "DRAFT — missing company details for invoices ",

                "草稿模式 — 以下发票缺少公司信息 "

            )

            + ", ".join(map(str, missing))

        )

    # --------------------------------------------------------
    # INDICATEURS
    # --------------------------------------------------------

    data = totals(all_items)

    m1, m2, m3, m4, m5, m6 = st.columns([1, 1, 1, 1.2, 1.2, 1.6])

    DutyCard(m1, "violet").metric(

        tr("Invoices", "发票数量"),

        len(invoices)

    )

    DutyCard(m2, "blue").metric(

        tr("Cartons", "总箱数"),

        int(data["Cartons"])

    )

    DutyCard(m3, "violet").metric(

        tr("Units", "总件数"),

        int(data["Pieces"])

    )


    DutyCard(m4, "teal").metric(

        tr("Net kg", "净重 kg"),

        f'{data["Net"]:,.2f}'

    )

    DutyCard(m5, "amber").metric(

        tr("Gross kg", "毛重 kg"),

        f'{data["Gross"]:,.2f}'

    )

    from step3_split import invoice_duties
    duties, missing_rates = invoice_duties(invoices)
    duty_box = DutyCard(m6, "green")
    usd = [i for i, p in enumerate(partners) if p.get("currency", "EUR") == "USD"]
    fx = None
    if any(duties[i] != 0 and i not in missing_rates for i in usd):
        token = st.session_state.get("split_id", container)
        saved_fx = st.session_state.setdefault("usd_eur_inputs", {})
        raw_rate = st.text_input(
            tr("Exchange rate for the duty estimate · 1 USD = … EUR",
               "预估关税换算汇率 · 1 美元 = … 欧元"),
            value=saved_fx.get(token, ""),
            placeholder=tr("Enter the applicable rate", "请输入适用汇率"),
            key="duty_fx_" + str(token)
        ).strip()
        saved_fx[token] = raw_rate
        if re.fullmatch(r"[0-9]{1,4}(?:[.,][0-9]{1,12})?", raw_rate):
            candidate = Decimal(raw_rate.replace(",", "."))
            if candidate > 0:
                fx = candidate
        if fx is None:
            st.info(tr("Enter a positive rate to include USD invoices in the euro total.",
                       "请输入有效的正数汇率，以欧元汇总美元发票的关税。"))
    if missing_rates:
        refs = ", ".join(f"INV {idx+1:02d}" for idx in sorted(missing_rates))
        st.warning(tr(f"Missing duty rates in {refs}. Complete them in step 2.",
                      f"{refs} 缺少税率，请返回第二步补充。"))
    total_label = tr("Pre-duty total (€)", "预估关税合计 (€)")
    if missing_rates or (fx is None and any(duties[i] != 0 for i in usd)):
        duty_box.metric(total_label, "—")
    else:
        eur_total = sum(
            (value * (fx if i in usd and value else Decimal("1"))).quantize(
                Decimal("0.01"), rounding=ROUND_HALF_UP
            )
            for i, value in enumerate(duties)
        )
        duty_box.metric(total_label, f"€ {eur_total:,.2f}")

    # --------------------------------------------------------
    # TABLEAU RECAPITULATIF
    # --------------------------------------------------------

    st.divider()

    st.subheader(

        tr(

            "📊 Invoice summary",

            "📊 发票汇总"

        )

    )

    summary = []

    for index, items in enumerate(invoices):

        partner = partners[index]

        invoice_number = f"{container}-{index+1}"

        values = totals(items)

        summary.append({

            "Invoice No.": invoice_number,
            tr("Invoice date", "发票日期"): partner["invoice_date"],
            tr("Valuation method", "估价方法"): partner["calculation_method"],
            tr("Invoice type", "发票类型"): (
                "COMMERCIAL INVOICE" if partner["calculation_method"] == "1"
                else "PROFORMA INVOICE"
            ),

            tr("Exporter", "出口商"):

                company_name(

                    partner.get("exporter")

                ),

            tr("Importer", "进口商"):

                company_name(

                    partner.get("importer")

                ),

            tr("Items", "商品行数"):

                len(items),

            tr("Cartons", "箱数"):

                int(values["Cartons"]),

            tr("Units", "件数"):

                int(values["Pieces"]),

            tr("Net kg", "净重 kg"):

                float(values["Net"]),

            tr("Gross kg", "毛重 kg"):

                float(values["Gross"]),

            tr("Value", "货值"):

                float(values["Value"]),

            tr("Currency", "币种"):

                partner.get("currency", "EUR"),

            tr("Procedure", "递延方式"):

                partner.get("procedure", "4200"),

            tr("Incoterm", "运输条款"):

                partner.get("terms", "CIF"),

            tr("Delivery country", "收货国家"):

                partner.get("delivery_country", "DE"),

            tr("Delivery city", "交货城市"):

                partner.get("delivery_city", "Rotterdam")

        })

    st.dataframe(

        pd.DataFrame(summary),
        column_config={tr("Invoice date", "发票日期"):
                       st.column_config.DateColumn(format="DD/MM/YYYY")},

        hide_index=True,

        use_container_width=True

    )

    st.success(

        tr(

            "✅ Allocation totals match the corrected items.",

            "✅ 拆分后的总数与修改后的商品数据一致。"

        )

    )

    # --------------------------------------------------------
    # GENERATION DES FICHIERS
    # --------------------------------------------------------

    st.divider()

    st.subheader(

        tr(

            "📁 Excel files",

            "📁 Excel文件"

        )

    )

    if not draft:

        st.caption(

            tr(

                "Verify companies, goods, values and customs settings before use.",

                "使用前请核实公司信息、商品、"
                "申报货值及海关参数。"

            )

        )

    generated_files = {}

    progress = st.progress(0)

    try:

        template = load_workbook(

            TEMPLATE_FILE,

            data_only=False

        )

        for index, items in enumerate(invoices):

            invoice_number = f"{container}-{index+1}"

            filename = f"{invoice_number}.xlsx"

            content = generate_excel(

                template,

                items,

                partners[index],

                invoice_number,

                draft

            )

            generated_files[filename] = content

            progress.progress(

                (index + 1) / len(invoices)

            )

        template.close()

    except Exception as error:

        st.error(

            tr(

                "Could not generate Excel files.",

                "生成Excel文件时发生错误。"

            )

        )

        st.exception(error)

        st.stop()

    # --------------------------------------------------------
    # ZIP
    # --------------------------------------------------------

    zip_buffer = BytesIO()

    with ZipFile(

        zip_buffer,

        "w",

        ZIP_DEFLATED

    ) as archive:

        for filename, content in generated_files.items():

            archive.writestr(

                filename,

                content

            )

    summary_file = generate_summary(summary)

    st.success(

        tr(

            f"✅ Generated {len(generated_files)} files.",

            f"✅ 已生成 {len(generated_files)} 个文件。"

        )

    )

    c1, c2 = st.columns(2)

    with c1:

        st.download_button(

            tr(

                "📦 Download all invoices (ZIP)",

                "📦 下载全部发票ZIP"

            ),

            data=zip_buffer.getvalue(),

            file_name=f"{container}_Invoices.zip",

            mime="application/zip",

            type="primary",

            use_container_width=True

        )

    with c2:

        st.download_button(

            tr(

                "📊 Download summary",

                "📊 下载汇总表"

            ),

            data=summary_file,

            file_name=f"{container}_Summary.xlsx",

            mime=(

                "application/vnd.openxmlformats-officedocument."

                "spreadsheetml.sheet"

            ),

            use_container_width=True

        )

    # --------------------------------------------------------
    # TELECHARGEMENTS INDIVIDUELS
    # --------------------------------------------------------

    st.subheader(

        tr(

            "📥 Individual downloads",

            "📥 单独下载"

        )

    )

    for index, (filename, content) in enumerate(

        generated_files.items()

    ):

        left, right = st.columns([3, 1])

        with left:

            st.write(f"📄 **{filename}**")

        with right:

            st.download_button(

                tr(

                    "Download",

                    "下载"

                ),

                data=content,

                file_name=filename,

                mime=(

                    "application/vnd.openxmlformats-officedocument."

                    "spreadsheetml.sheet"

                ),

                key=f"download_invoice_{index}",

                use_container_width=True

            )

    # --------------------------------------------------------
    # NOUVELLE FACTURE
    # --------------------------------------------------------

    st.divider()

    with st.expander(

        tr(

            "🔄 Process another invoice",

            "🔄 处理新的原始发票"

        )

    ):

        confirmation = st.checkbox(

            tr(

                "I have finished and downloaded the files.",

                "已完成并下载所需文件。"

            )

        )

        if st.button(

            tr(

                "New original invoice",

                "新建发票"

            ),

            disabled=not confirmation,

            use_container_width=True

        ):

            language = st.session_state.get(

                "language",

                "CN"

            )

            st.session_state.clear()
            st.session_state.show_home = False

            st.session_state.language = language

            st.session_state.step = 1

            st.rerun()
