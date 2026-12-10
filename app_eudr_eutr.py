"""Contrôle des factures Excel par codes SH. Lancer avec streamlit run app_eudr_eutr.py."""

import io
import re
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import urlsplit

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


EUDR_ANNEX = "https://eur-lex.europa.eu/legal-content/FR/TXT/?uri=CELEX%3A02023R1115-20260918"
EUTR_ANNEX = "https://eur-lex.europa.eu/eli/reg/2010/995/2020-01-01/fra/pdf#page=13"
HS_CORRELATIONS = ("https://www.wcoomd.org/en/topics/nomenclature/instrument-and-tools/"
                   "hs-nomenclature-2022-edition/correlation-tables-hs-2017-2022.aspx")
FIRST_ITEM_ROW = 20
LOGO_PATH = Path(__file__).with_name("logo.png")
INVOICE_COLUMNS = (2, 3, 5, 6, 12)  # B = anglais, C = HS, E = chinois, F = matière, L = lien
OUT_COLUMNS = ("HS", "Description anglaise", "Description chinoise", "Material", "Lien",
               "Code EUDR", "Code EUTR", "Facture")
HS_LENGTHS = {4, 6, 8, 10}
TOTAL_LABEL = re.compile(r"(?:sum|total|grand\s+total|subtotal|合计|总计)\s*[:：]?", re.I)
HYPERLINK_FORMULA = re.compile(r'^=\s*(?:_xlfn\.)?HYPERLINK\s*\(\s*"((?:[^"]|"")*)"', re.I)


@dataclass(frozen=True)
class AnnexCode:
    label: str
    successors: tuple[str, ...] = ()

    @property
    def prefix(self):
        return self.label.removeprefix("ex ").replace(" ", "")


# Périmètre demandé : caoutchouc naturel, bois, pâte, papier et articles bois.
# Les autres familles de l'annexe EUDR sont volontairement absentes.
EUDR_CODES = tuple(AnnexCode(f"ex {code}") for code in (
    "4001", "4005", "4006", "4007", "4008", "4011", "4012 90 30",
    "4013", "4015", "4017",
    *(str(code) for code in range(4401, 4422)), "47", "48",
    "9401 31 00", "9401 41 00", "9401 61 00", "9401 69 00",
    "9401 80 00", "9401 91 90",
    "9403 30", "9403 40", "9403 50", "9403 60", "9403 91", "9406 10 00",
))
EUTR_CODES = (
    *(AnnexCode(code) for code in (
        "4401", "4403", "4406", "4407", "4408", "4409", "4410", "4411",
        "4412", "4413 00 00",
    )),
    AnnexCode("4414 00", ("441410", "441490")),
    *(AnnexCode(code) for code in (
        "4415", "4416 00 00", "4418", "47", "48",
        "9403 30", "9403 40", "9403 50 00", "9403 60",
    )),
    AnnexCode("9403 90 30", ("940391",)),
    AnnexCode("9406 00 20", ("94061000",)),
)


def cell_text(value):
    return "" if value is None else str(value).strip()


def invoice_reference(filename):
    match = re.match(
        r"^([A-Z]{4}[0-9]{7})\s*-+\s*INV\s*&\s*PL\b.*?\bHBL\s*[-#: ]*\s*([0-9]+)\b",
        Path(filename).stem,
        re.IGNORECASE,
    )
    if match:
        return f"{match[1].upper()}-{match[2]}"
    return filename


def clean_hs(value, number_format=""):
    """Garde les chiffres et ignore les espaces, y compris les espaces insécables."""
    if isinstance(value, bool):
        return ""
    if isinstance(value, (int, float)):
        if value < 0 or value >= 10**10 or (isinstance(value, float) and not value.is_integer()):
            return ""
        value = str(int(value))
        if re.fullmatch(r"0{4}|0{6}|0{8}|0{10}", number_format):
            value = value.zfill(len(number_format))
    hs = re.sub(r"\s+", "", cell_text(value))
    return hs if len(hs) in HS_LENGTHS and re.fullmatch(r"[0-9]+", hs) else ""


def annex_matches(hs, codes):
    results = []
    for entry in codes:
        if hs.startswith(entry.prefix):
            results.append(entry.label)
        elif any(hs.startswith(prefix) for prefix in entry.successors):
            results.append(f"{entry.label} (correspondance)")
        elif any(prefix.startswith(hs) for prefix in (entry.prefix, *entry.successors)):
            results.append(f"{entry.label} (code à préciser)")
    return "\n".join(results)


def http_url(value):
    url = cell_text(value)
    if url.lower().startswith("www."):
        url = f"https://{url}"
    if not url or any(char.isspace() or ord(char) < 32 for char in url):
        return ""
    try:
        parts = urlsplit(url)
        if parts.scheme in {"http", "https"} and parts.hostname:
            return url
    except ValueError:
        pass
    return ""


def product_link(cached_cell, formula_cell):
    if formula_cell.hyperlink:
        url = http_url(formula_cell.hyperlink.target)
        if url:
            return url
    if isinstance(formula_cell.value, str):
        match = HYPERLINK_FORMULA.match(formula_cell.value)
        if match:
            return http_url(match[1].replace('""', '"'))
    return http_url(cached_cell.value)


def find_end_row(sheet):
    for row in range(FIRST_ITEM_ROW, sheet.max_row + 1):
        if TOTAL_LABEL.fullmatch(cell_text(sheet.cell(row, 2).value)):
            return row
    return sheet.max_row + 1


def merged_anchors(sheet, end):
    anchors = {}
    for area in sheet.merged_cells.ranges:
        if area.min_col == area.max_col and area.min_col in INVOICE_COLUMNS:
            for row in range(max(FIRST_ITEM_ROW, area.min_row), min(end, area.max_row + 1)):
                anchors[row, area.min_col] = area.min_row
    return anchors


def scan_invoice(data, filename):
    # Le classeur des valeurs lit les résultats calculés. Le second permet de
    # récupérer les liens Excel, y compris HYPERLINK() avec une URL littérale.
    values_book = load_workbook(io.BytesIO(data), data_only=True)
    links_book = None
    try:
        invoice_sheet = next(
            (name for name in values_book.sheetnames if name.strip().casefold() == "invoice"),
            None,
        )
        if invoice_sheet is None:
            raise ValueError("Onglet INVOICE introuvable.")
        sheet = values_book[invoice_sheet]
        links_book = load_workbook(io.BytesIO(data), data_only=False)
        links_sheet = links_book[invoice_sheet]
        end = find_end_row(sheet)
        anchors = merged_anchors(sheet, end)
        hits = {}
        checked = 0
        warnings = []
        for row in range(FIRST_ITEM_ROW, end):
            english, hs_cell, chinese, material, link_cell = [
                sheet.cell(anchors.get((row, col), row), col)
                for col in INVOICE_COLUMNS
            ]
            hs = clean_hs(hs_cell.value, hs_cell.number_format)
            if not hs:
                if english.value or chinese.value or hs_cell.value is not None:
                    warnings.append(f"C{row}")
                continue
            checked += 1
            eudr = annex_matches(hs, EUDR_CODES)
            eutr = annex_matches(hs, EUTR_CODES)
            if eudr or eutr:
                link = product_link(link_cell, links_sheet[link_cell.coordinate])
                result = (hs, cell_text(english.value), cell_text(chinese.value),
                          cell_text(material.value), link, eudr, eutr, filename)
                hits[result] = None
        return list(hits), checked, warnings
    finally:
        values_book.close()
        if links_book is not None:
            links_book.close()


def export_excel(rows):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Contrôle EUDR EUTR"
    sheet.append(OUT_COLUMNS)
    for result in rows:
        sheet.append(result)
    sheet.freeze_panes = "B2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.sheet_view.showGridLines = False
    sheet.row_dimensions[1].height = 30
    for column, width in enumerate((16, 40, 35, 28, 44, 32, 34, 30), start=1):
        sheet.column_dimensions[get_column_letter(column)].width = width
    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor="17394B")
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    for row in sheet.iter_rows(min_row=2, max_row=sheet.max_row):
        for cell in row:
            # Empêche Excel d'interpréter le texte d'une facture comme formule.
            cell.data_type = "s"
            cell.number_format = "@"
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        _, _, _, _, link, eudr, eutr, _ = row
        for cell in (eudr, eutr):
            if cell.value:
                cell.fill = PatternFill("solid", fgColor="FFF1C7")
        if link.value:
            link.hyperlink = link.value
            link.font = Font(color="0563C1", underline="single")
        rule_lines = max(len(eudr.value.splitlines()), len(eutr.value.splitlines()), 1)
        sheet.row_dimensions[row[0].row].height = max(31, rule_lines * 16)
    notes = workbook.create_sheet("Sources")
    notes.column_dimensions["A"].width = 110
    for line in (
        "EUDR : caoutchouc naturel, bois, pâte, papier, carton et articles en bois sélectionnés.",
        "EUTR : annexe historique. « correspondance » indique un rapprochement avec un code actuel.",
        "ex : seule la partie décrite dans l’annexe est visée. Confirmer matière, état et usage.",
        "Code à préciser : le code de la facture est plus court que l’entrée de l’annexe.",
        "Le rapprochement de codes sert au tri. L’obligation DDS dépend du produit et de la date.",
    ):
        notes.append([line])
    for title, url in (("Annexe I EUDR", EUDR_ANNEX), ("Annexe EUTR", EUTR_ANNEX),
                       ("Correspondances SH 2017–2022 (OMD)", HS_CORRELATIONS)):
        notes.append([title])
        cell = notes.cell(notes.max_row, 1)
        cell.hyperlink = url
        cell.style = "Hyperlink"
    output = io.BytesIO()
    workbook.save(output)
    workbook.close()
    return output.getvalue()


def main():
    import streamlit as st

    logo = str(LOGO_PATH) if LOGO_PATH.is_file() else None
    st.set_page_config(page_title="Contrôle HS • EUDR / EUTR", page_icon=logo, layout="wide")
    if logo:
        st.sidebar.image(logo, width=200)
    st.sidebar.markdown("### Athina Logistics")
    st.sidebar.caption("Global Access")
    st.sidebar.markdown("### Contrôle des factures")
    st.sidebar.markdown(f"[Annexe I EUDR]({EUDR_ANNEX})")
    st.sidebar.markdown(f"[Annexe EUTR]({EUTR_ANNEX})")
    st.title("Contrôle HS · EUDR / EUTR")
    st.caption("Caoutchouc naturel, bois, pâte, papier, carton et articles en bois sélectionnés.")
    uploads = st.file_uploader("Factures Excel (.xlsx)", type=["xlsx"], accept_multiple_files=True)
    if not uploads:
        return

    results = {}
    summary = []
    for upload in uploads:
        try:
            rows, checked, warnings = scan_invoice(upload.getvalue(), upload.name)
        except Exception as error:
            st.error(f"{upload.name} — impossible de lire la facture ({error}).")
            continue
        results.update(dict.fromkeys(rows))
        summary.append({"Facture": upload.name, "Lignes HS lues": checked, "Résultats uniques": len(rows)})
        if warnings:
            remainder = "…" if len(warnings) > 10 else ""
            st.warning(f"{upload.name} — HS absent ou invalide sur {len(warnings)} ligne(s) : "
                       f"{', '.join(warnings[:10])}{remainder}")
    if not summary:
        return

    rows = [(*row[:-1], invoice_reference(row[-1])) for row in results]
    st.dataframe(summary, hide_index=True)
    st.subheader(f"{len(rows)} ligne(s) unique(s) à vérifier")
    if rows:
        st.caption("« ex » : vérifier le produit. « code à préciser » : vérifier la sous-position.")
        st.dataframe(
            [dict(zip(OUT_COLUMNS, row)) for row in rows],
            hide_index=True,
            column_config={"Lien": st.column_config.LinkColumn("Lien")},
        )
    else:
        st.info("Aucun des codes lus ne correspond aux listes sélectionnées.")
    st.download_button(
        "Télécharger le récapitulatif Excel",
        export_excel(rows),
        file_name="Recap_EUDR_EUTR.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    main()
"""Contrôle des factures Excel par codes SH. Lancer avec streamlit run app_eudr_eutr.py."""

import io
import re
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import urlsplit

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


EUDR_ANNEX = "https://eur-lex.europa.eu/legal-content/FR/TXT/?uri=CELEX%3A02023R1115-20260918"
EUTR_ANNEX = "https://eur-lex.europa.eu/eli/reg/2010/995/2020-01-01/fra/pdf#page=13"
HS_CORRELATIONS = ("https://www.wcoomd.org/en/topics/nomenclature/instrument-and-tools/"
                   "hs-nomenclature-2022-edition/correlation-tables-hs-2017-2022.aspx")
FIRST_ITEM_ROW = 20
LOGO_PATH = Path(__file__).with_name("logo.png")
INVOICE_COLUMNS = (2, 3, 5, 6, 12)  # B = anglais, C = HS, E = chinois, F = matière, L = lien
OUT_COLUMNS = ("HS", "Description anglaise", "Description chinoise", "Material", "Lien",
               "Code EUDR", "Code EUTR", "Facture")
HS_LENGTHS = {4, 6, 8, 10}
TOTAL_LABEL = re.compile(r"(?:sum|total|grand\s+total|subtotal|合计|总计)\s*[:：]?", re.I)
HYPERLINK_FORMULA = re.compile(r'^=\s*(?:_xlfn\.)?HYPERLINK\s*\(\s*"((?:[^"]|"")*)"', re.I)


@dataclass(frozen=True)
class AnnexCode:
    label: str
    successors: tuple[str, ...] = ()

    @property
    def prefix(self):
        return self.label.removeprefix("ex ").replace(" ", "")


# Périmètre demandé : caoutchouc naturel, bois, pâte, papier et articles bois.
# Les autres familles de l'annexe EUDR sont volontairement absentes.
EUDR_CODES = tuple(AnnexCode(f"ex {code}") for code in (
    "4001", "4005", "4006", "4007", "4008", "4011", "4012 90 30",
    "4013", "4015", "4017",
    *(str(code) for code in range(4401, 4422)), "47", "48",
    "9401 31 00", "9401 41 00", "9401 61 00", "9401 69 00",
    "9401 80 00", "9401 91 90",
    "9403 30", "9403 40", "9403 50", "9403 60", "9403 91", "9406 10 00",
))
EUTR_CODES = (
    *(AnnexCode(code) for code in (
        "4401", "4403", "4406", "4407", "4408", "4409", "4410", "4411",
        "4412", "4413 00 00",
    )),
    AnnexCode("4414 00", ("441410", "441490")),
    *(AnnexCode(code) for code in (
        "4415", "4416 00 00", "4418", "47", "48",
        "9403 30", "9403 40", "9403 50 00", "9403 60",
    )),
    AnnexCode("9403 90 30", ("940391",)),
    AnnexCode("9406 00 20", ("94061000",)),
)


def cell_text(value):
    return "" if value is None else str(value).strip()


def invoice_reference(filename):
    match = re.match(
        r"^([A-Z]{4}[0-9]{7})\s*-+\s*INV\s*&\s*PL\b.*?\bHBL\s*[-#: ]*\s*([0-9]+)\b",
        Path(filename).stem,
        re.IGNORECASE,
    )
    if match:
        return f"{match[1].upper()}-{match[2]}"
    return filename


def clean_hs(value, number_format=""):
    """Garde les chiffres et ignore les espaces, y compris les espaces insécables."""
    if isinstance(value, bool):
        return ""
    if isinstance(value, (int, float)):
        if value < 0 or value >= 10**10 or (isinstance(value, float) and not value.is_integer()):
            return ""
        value = str(int(value))
        if re.fullmatch(r"0{4}|0{6}|0{8}|0{10}", number_format):
            value = value.zfill(len(number_format))
    hs = re.sub(r"\s+", "", cell_text(value))
    return hs if len(hs) in HS_LENGTHS and re.fullmatch(r"[0-9]+", hs) else ""


def annex_matches(hs, codes):
    results = []
    for entry in codes:
        if hs.startswith(entry.prefix):
            results.append(entry.label)
        elif any(hs.startswith(prefix) for prefix in entry.successors):
            results.append(f"{entry.label} (correspondance)")
        elif any(prefix.startswith(hs) for prefix in (entry.prefix, *entry.successors)):
            results.append(f"{entry.label} (code à préciser)")
    return "\n".join(results)


def http_url(value):
    url = cell_text(value)
    if url.lower().startswith("www."):
        url = f"https://{url}"
    if not url or any(char.isspace() or ord(char) < 32 for char in url):
        return ""
    try:
        parts = urlsplit(url)
        if parts.scheme in {"http", "https"} and parts.hostname:
            return url
    except ValueError:
        pass
    return ""


def product_link(cached_cell, formula_cell):
    if formula_cell.hyperlink:
        url = http_url(formula_cell.hyperlink.target)
        if url:
            return url
    if isinstance(formula_cell.value, str):
        match = HYPERLINK_FORMULA.match(formula_cell.value)
        if match:
            return http_url(match[1].replace('""', '"'))
    return http_url(cached_cell.value)


def find_end_row(sheet):
    for row in range(FIRST_ITEM_ROW, sheet.max_row + 1):
        if TOTAL_LABEL.fullmatch(cell_text(sheet.cell(row, 2).value)):
            return row
    return sheet.max_row + 1


def merged_anchors(sheet, end):
    anchors = {}
    for area in sheet.merged_cells.ranges:
        if area.min_col == area.max_col and area.min_col in INVOICE_COLUMNS:
            for row in range(max(FIRST_ITEM_ROW, area.min_row), min(end, area.max_row + 1)):
                anchors[row, area.min_col] = area.min_row
    return anchors


def scan_invoice(data, filename):
    # Le classeur des valeurs lit les résultats calculés. Le second permet de
    # récupérer les liens Excel, y compris HYPERLINK() avec une URL littérale.
    values_book = load_workbook(io.BytesIO(data), data_only=True)
    links_book = None
    try:
        invoice_sheet = next(
            (name for name in values_book.sheetnames if name.strip().casefold() == "invoice"),
            None,
        )
        if invoice_sheet is None:
            raise ValueError("Onglet INVOICE introuvable.")
        sheet = values_book[invoice_sheet]
        links_book = load_workbook(io.BytesIO(data), data_only=False)
        links_sheet = links_book[invoice_sheet]
        end = find_end_row(sheet)
        anchors = merged_anchors(sheet, end)
        hits = {}
        checked = 0
        warnings = []
        for row in range(FIRST_ITEM_ROW, end):
            english, hs_cell, chinese, material, link_cell = [
                sheet.cell(anchors.get((row, col), row), col)
                for col in INVOICE_COLUMNS
            ]
            hs = clean_hs(hs_cell.value, hs_cell.number_format)
            if not hs:
                if english.value or chinese.value or hs_cell.value is not None:
                    warnings.append(f"C{row}")
                continue
            checked += 1
            eudr = annex_matches(hs, EUDR_CODES)
            eutr = annex_matches(hs, EUTR_CODES)
            if eudr or eutr:
                link = product_link(link_cell, links_sheet[link_cell.coordinate])
                result = (hs, cell_text(english.value), cell_text(chinese.value),
                          cell_text(material.value), link, eudr, eutr, filename)
                hits[result] = None
        return list(hits), checked, warnings
    finally:
        values_book.close()
        if links_book is not None:
            links_book.close()


def export_excel(rows):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Contrôle EUDR EUTR"
    sheet.append(OUT_COLUMNS)
    for result in rows:
        sheet.append(result)
    sheet.freeze_panes = "B2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.sheet_view.showGridLines = False
    sheet.row_dimensions[1].height = 30
    for column, width in enumerate((16, 40, 35, 28, 44, 32, 34, 30), start=1):
        sheet.column_dimensions[get_column_letter(column)].width = width
    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor="17394B")
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    for row in sheet.iter_rows(min_row=2, max_row=sheet.max_row):
        for cell in row:
            # Empêche Excel d'interpréter le texte d'une facture comme formule.
            cell.data_type = "s"
            cell.number_format = "@"
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        _, _, _, _, link, eudr, eutr, _ = row
        for cell in (eudr, eutr):
            if cell.value:
                cell.fill = PatternFill("solid", fgColor="FFF1C7")
        if link.value:
            link.hyperlink = link.value
            link.font = Font(color="0563C1", underline="single")
        rule_lines = max(len(eudr.value.splitlines()), len(eutr.value.splitlines()), 1)
        sheet.row_dimensions[row[0].row].height = max(31, rule_lines * 16)
    notes = workbook.create_sheet("Sources")
    notes.column_dimensions["A"].width = 110
    for line in (
        "EUDR : caoutchouc naturel, bois, pâte, papier, carton et articles en bois sélectionnés.",
        "EUTR : annexe historique. « correspondance » indique un rapprochement avec un code actuel.",
        "ex : seule la partie décrite dans l’annexe est visée. Confirmer matière, état et usage.",
        "Code à préciser : le code de la facture est plus court que l’entrée de l’annexe.",
        "Le rapprochement de codes sert au tri. L’obligation DDS dépend du produit et de la date.",
    ):
        notes.append([line])
    for title, url in (("Annexe I EUDR", EUDR_ANNEX), ("Annexe EUTR", EUTR_ANNEX),
                       ("Correspondances SH 2017–2022 (OMD)", HS_CORRELATIONS)):
        notes.append([title])
        cell = notes.cell(notes.max_row, 1)
        cell.hyperlink = url
        cell.style = "Hyperlink"
    output = io.BytesIO()
    workbook.save(output)
    workbook.close()
    return output.getvalue()


def main():
    import streamlit as st

    logo = str(LOGO_PATH) if LOGO_PATH.is_file() else None
    st.set_page_config(page_title="Contrôle HS • EUDR / EUTR", page_icon=logo, layout="wide")
    if logo:
        st.sidebar.image(logo, width=200)
    st.sidebar.markdown("### Athina Logistics")
    st.sidebar.caption("Global Access")
    st.sidebar.markdown("### Contrôle des factures")
    st.sidebar.markdown(f"[Annexe I EUDR]({EUDR_ANNEX})")
    st.sidebar.markdown(f"[Annexe EUTR]({EUTR_ANNEX})")
    st.title("Contrôle HS · EUDR / EUTR")
    st.caption("Caoutchouc naturel, bois, pâte, papier, carton et articles en bois sélectionnés.")
    uploads = st.file_uploader("Factures Excel (.xlsx)", type=["xlsx"], accept_multiple_files=True)
    if not uploads:
        return

    results = {}
    summary = []
    for upload in uploads:
        try:
            rows, checked, warnings = scan_invoice(upload.getvalue(), upload.name)
        except Exception as error:
            st.error(f"{upload.name} — impossible de lire la facture ({error}).")
            continue
        results.update(dict.fromkeys(rows))
        summary.append({"Facture": upload.name, "Lignes HS lues": checked, "Résultats uniques": len(rows)})
        if warnings:
            remainder = "…" if len(warnings) > 10 else ""
            st.warning(f"{upload.name} — HS absent ou invalide sur {len(warnings)} ligne(s) : "
                       f"{', '.join(warnings[:10])}{remainder}")
    if not summary:
        return

    rows = [(*row[:-1], invoice_reference(row[-1])) for row in results]
    st.dataframe(summary, hide_index=True)
    st.subheader(f"{len(rows)} ligne(s) unique(s) à vérifier")
    if rows:
        st.caption("« ex » : vérifier le produit. « code à préciser » : vérifier la sous-position.")
        st.dataframe(
            [dict(zip(OUT_COLUMNS, row)) for row in rows],
            hide_index=True,
            column_config={"Lien": st.column_config.LinkColumn("Lien")},
        )
    else:
        st.info("Aucun des codes lus ne correspond aux listes sélectionnées.")
    st.download_button(
        "Télécharger le récapitulatif Excel",
        export_excel(rows),
        file_name="Recap_EUDR_EUTR.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    main()
