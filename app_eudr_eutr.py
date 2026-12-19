import streamlit as st
import pandas as pd

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from rapidfuzz import fuzz, process
from decimal import Decimal, ROUND_HALF_UP
from collections import defaultdict
from copy import copy
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
import hashlib
import re

st.set_page_config(
    page_title="Customs Invoice Manager",
    page_icon="📦",
    layout="wide"
)

st.title("📦 Customs Invoice Manager")
st.caption("Contrôle HS • Correction • Répartition • Export Excel")

COLS = [
    "Article", "Description", "HS", "Unit price",
    "Chinese", "Material", "Mark", "Cartons",
    "Pieces", "Value", "Net", "Gross", "Link"
]

def clean(v):
    return "" if v is None else str(v).strip()

def hs(v):
    s = re.sub(r"\.0+$", "", clean(v))
    s = re.sub(r"[\s.-]", "", s)
    return s.zfill(10) if s.isdigit() and len(s) == 9 else s

def dec(v):
    return Decimal(clean(v).replace(",", "."))

def normalize(v):
    return " ".join(
        re.findall(r"\w+", clean(v).upper())
    )

def risk_icon(v):
    return {
        "très élevé": "🔴",
        "élevé": "🟠",
        "moyen": "🟡",
        "faible": "🟢"
    }.get(clean(v).lower(), "⚪")

@st.cache_data(show_spinner=False)
def read_reference(raw):
    wb = load_workbook(
        BytesIO(raw), read_only=True, data_only=True
    )

    ws = wb["ALL HS"] if "ALL HS" in wb.sheetnames else wb.active

    headers = None
    records = set()
    risks = defaultdict(set)
    controls = defaultdict(set)

    for row in ws.iter_rows(values_only=True):
        if headers is None:
            labels = [normalize(x) for x in row]

            if "DESCRIPTION EN" in labels and "HS CODE" in labels:
                headers = {
                    name: i for i, name in enumerate(labels)
                }
            continue

        def get(name):
            i = headers.get(name)
            return row[i] if i is not None and i < len(row) else None

        d = clean(get("DESCRIPTION EN"))
        h = hs(get("HS CODE"))
        m = clean(get("MATERIAL"))
        r = clean(get("NIVEAU DE RISQUE"))

        if not h:
            continue

        if r:
            risks[h].add(r)

        for col in [
            "CONTRÔLE", "CONTROLE", "CONTROL",
            "CONTRÔLÉ", "CONTROLLED"
        ]:
            c = clean(get(col))
            if c:
                controls[h].add(c)

        if d:
            records.add((d, h, m, r))

    wb.close()

    if not headers or not records:
        raise ValueError("Base All_HS non reconnue.")

    return sorted(records), dict(risks), dict(controls)

@st.cache_data(show_spinner=False)
def read_invoice(raw, sheet):
    wb = load_workbook(BytesIO(raw), data_only=True)
    ws = wb[sheet]

    rows = []
    group = -1
    groups = {}
    totals = None

    for i, values in enumerate(
        ws.iter_rows(min_row=20, max_col=13, values_only=True),
        start=20
    ):
        v = list(values)

        if normalize(v[1]) in ["SUM", "TOTAL", "GRAND TOTAL"]:
            totals = v[7:12]
            break

        if not any(x is not None for x in v):
            continue

        if not clean(v[1]):
            if any(clean(v[j]) for j in [2, 7, 8, 9, 10, 11]):
                raise ValueError(f"Description absente ligne {i}")
            continue

        if not clean(v[2]):
            raise ValueError(f"HS absent ligne {i}")

        try:
            if clean(v[7]):
                n = dec(v[7])

                if n <= 0 or n != int(n):
                    raise ValueError()

                group += 1
                groups[group] = int(n)

            elif group < 0:
                raise ValueError()

            pieces = dec(v[8])

            if pieces <= 0 or pieces != int(pieces):
                raise ValueError()

            v[2] = hs(v[2])
            v[3] = dec(v[3])
            v[7] = groups[group] if clean(v[7]) else 0
            v[8] = int(pieces)

            for j in [9, 10, 11]:
                v[j] = dec(v[j])

            if min(v[3], v[9], v[10], v[11]) < 0:
                raise ValueError()

            if v[11] < v[10]:
                raise ValueError()

        except Exception:
            raise ValueError(
                f"Vérifier cartons, pièces, valeur et poids ligne {i}."
            )

        item = dict(zip(COLS, v))
        item["Group"] = group
        item["Source"] = i
        rows.append(item)

    wb.close()

    if not rows:
        raise ValueError("Aucun article trouvé à partir de la ligne 20.")

    return rows, groups, totals

def split_amount(value, allocations, digits=2):
    value = Decimal(str(value))
    digits = max(digits, -value.as_tuple().exponent)
    unit = Decimal(1).scaleb(-digits)

    total = sum(allocations)
    result = []
    cumulative = 0
    previous = Decimal(0)

    for count in allocations:
        cumulative += count
        target = (
            value * cumulative / total
        ).quantize(unit, rounding=ROUND_HALF_UP)

        result.append(target - previous)
        previous = target

    return result

def make_excel(raw, sheet, items, title):
    source = load_workbook(BytesIO(raw), data_only=True)[sheet]
    wb = Workbook()
    ws = wb.active
    ws.title = "INVOICE"

    for row in source.iter_rows(
        min_row=1, max_row=19, max_col=13
    ):
        for c in row:
            t = ws.cell(c.row, c.column, c.value)
            t.font = copy(c.font)
            t.fill = copy(c.fill)
            t.border = copy(c.border)
            t.alignment = copy(c.alignment)
            t.number_format = c.number_format

    for merged in source.merged_cells.ranges:
        if merged.max_row <= 19 and merged.max_col <= 13:
            ws.merge_cells(str(merged))

    for i in range(1, 20):
        ws.row_dimensions[i].height = source.row_dimensions[i].height

    widths = [10, 32, 17, 15, 23, 24, 20, 12, 12, 18, 16, 16, 35]

    for i, width in enumerate(widths, 1):
        ws.column_dimensions[chr(64 + i)].width = width

    for i, item in enumerate(items, 20):
        for j, key in enumerate(COLS, 1):
            value = item[key]

            if isinstance(value, Decimal):
                value = float(value)

            if key == "Article":
                value = i - 19

            if key == "Cartons" and value == 0:
                value = None

            cell = ws.cell(i, j, value)

            if isinstance(value, str):
                cell.data_type = "s"

            template = source.cell(item["Source"], j)
            cell.font = copy(template.font)
            cell.fill = copy(template.fill)
            cell.border = copy(template.border)
            cell.alignment = Alignment(
                vertical="center", wrap_text=True
            )

            if key == "HS":
                cell.number_format = "@"

            if key in ["Value", "Net", "Gross", "Unit price"]:
                cell.number_format = "#,##0.00####"

        ws.row_dimensions[i].height = 36

    last = 20 + len(items)
    ws.cell(last, 2, "SUM")

    for j, key in enumerate(COLS[7:12], 8):
        ws.cell(last, j, float(sum(x[key] for x in items)))
        ws.cell(last, j).number_format = (
            "#,##0" if j in [8, 9] else "#,##0.00####"
        )

    for c in ws[last]:
        c.fill = PatternFill("solid", fgColor="183B61")
        c.font = Font(bold=True, color="FFFFFF")

    ws.cell(last + 2, 2, title)
    ws.cell(last + 2, 2).font = Font(bold=True)

    ws.freeze_panes = "D20"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_area = f"A1:L{last + 2}"

    output = BytesIO()
    wb.save(output)
    return output.getvalue()

with st.sidebar:
    st.header("📂 Fichiers")

    invoice = st.file_uploader(
        "Facture OG", type=["xlsx"]
    )

    reference = st.file_uploader(
        "Base All_HS_2026", type=["xlsx"]
    )

    st.divider()

    number_suggestions = st.slider(
        "Nombre de suggestions", 3, 10, 5
    )

    threshold = st.slider(
        "Similarité minimale (%)", 0, 100, 55
    )

if not invoice:
    st.info("Charge ta facture OG dans le menu de gauche.")
    st.stop()

raw = invoice.getvalue()

if reference:
    ref_raw = reference.getvalue()
elif Path("All_HS_2026.xlsx").exists():
    ref_raw = Path("All_HS_2026.xlsx").read_bytes()
else:
    st.info("Charge également la base All_HS_2026.xlsx.")
    st.stop()

try:
    book = load_workbook(BytesIO(raw), read_only=True)
    names = book.sheetnames
    book.close()

    sheet = st.sidebar.selectbox(
        "Feuille de facture",
        names,
        index=names.index("INVOICE") if "INVOICE" in names else 0
    )

    with st.spinner("Analyse des fichiers…"):
        records, risks, controls = read_reference(ref_raw)
        rows, groups, totals = read_invoice(raw, sheet)

except Exception as error:
    st.error(str(error))
    st.stop()

uid = hashlib.sha256(
    raw + ref_raw + sheet.encode()
).hexdigest()[:16]

st.header("1. Facture originale")

metrics = st.columns(5)
metrics[0].metric("Articles", len(rows))
metrics[1].metric("Cartons", sum(groups.values()))
metrics[2].metric("Pièces", sum(x["Pieces"] for x in rows))
metrics[3].metric("Net kg", f'{sum(x["Net"] for x in rows):,.2f}')
metrics[4].metric("Brut kg", f'{sum(x["Gross"] for x in rows):,.2f}')

st.write(f'**Valeur totale** {sum(x["Value"] for x in rows):,.4f}')

if totals:
    for key, original in zip(COLS[7:12], totals):
        if clean(original):
            try:
                difference = abs(
                    sum(x[key] for x in rows) - dec(original)
                )
                if difference > Decimal("0.01"):
                    st.error(
                        f"Écart avec le total original pour {key} "
                        f"({difference}). Vérifier la facture."
                    )
                    st.stop()
            except Exception:
                st.warning(f"Total {key} non vérifiable.")

def show_risk(code):
    values = risks.get(code, set())
    return " / ".join(
        risk_icon(v) + " " + v for v in sorted(values)
    ) or "⚪ Non renseigné"

def show_control(code):
    return " / ".join(
        sorted(controls.get(code, set()))
    ) or "Non renseigné"

preview = []

for x in rows:
    preview.append({
        "Ligne": x["Source"],
        "Description": x["Description"],
        "HS": x["HS"],
        "Risque": show_risk(x["HS"]),
        "Contrôle historique": show_control(x["HS"]),
        "Matière": x["Material"],
        "Cartons": x["Cartons"],
        "Pièces": x["Pieces"],
        "Net": float(x["Net"]),
        "Brut": float(x["Gross"])
    })

st.dataframe(preview, use_container_width=True, hide_index=True)

if not controls:
    st.warning(
        "Aucune colonne explicite d'historique de contrôle détectée. "
        "Les niveaux de risque restent affichés."
    )

st.header("2. Vérification et correction des articles")

st.caption(
    "Les suggestions sont basées sur le texte. "
    "Vérifie la nature, la matière et la fonction du produit avant "
    "de modifier son classement tarifaire."
)

lookup = defaultdict(list)

for record in records:
    lookup[normalize(record[0])].append(record)

choices = list(lookup)
corrected = []

for x in rows:
    item = x.copy()
    query = normalize(x["Description"])

    matches = process.extract(
        query,
        choices,
        scorer=fuzz.WRatio,
        limit=30,
        score_cutoff=threshold
    )

    candidates = []

    for name, score, _ in matches:
        for record in lookup[name]:
            material_score = fuzz.ratio(
                normalize(x["Material"]),
                normalize(record[2])
            )

            candidates.append(
                (score, material_score, record)
            )

    candidates.sort(
        key=lambda z: (z[0], z[1]), reverse=True
    )

    options = {
        f'Original • {x["Description"]} • {x["HS"]}':
        (x["Description"], x["HS"])
    }

    seen = set()

    for score, _, (d, h, m, risk) in candidates:
        if (d, h) in seen:
            continue

        seen.add((d, h))

        label = (
            f"{score:.0f}% | {d} | {h} | "
            f"{m} | {risk_icon(risk)} {risk}"
        )

        options[label] = (d, h)

        if len(seen) >= number_suggestions:
            break

    with st.expander(
        f'{x["Article"]} — {x["Description"]} | '
        f'{x["HS"]} | {show_risk(x["HS"])}'
    ):
        st.write(
            f'Matière : {x["Material"]} · '
            f'Description CN : {x["Chinese"]}'
        )

        selected = st.selectbox(
            "Correspondance All_HS",
            list(options),
            key=f'{uid}_select_{x["Source"]}'
        )

        d, h = options[selected]

        manual = st.checkbox(
            "Correction manuelle",
            key=f'{uid}_manual_{x["Source"]}'
        )

        if manual:
            d = st.text_input(
                "Description EN", d,
                key=f'{uid}_desc_{x["Source"]}'
            )

            h = st.text_input(
                "HS Code", h,
                key=f'{uid}_hs_{x["Source"]}'
            )

        item["Description"] = clean(d)
        item["HS"] = hs(h)

        st.write("Risque du HS retenu", show_risk(item["HS"]))
        st.write("Historique", show_control(item["HS"]))

    corrected.append(item)

changes = [
    {
        "Article": a["Article"],
        "Ancienne description": a["Description"],
        "Nouvelle description": b["Description"],
        "Ancien HS": a["HS"],
        "Nouveau HS": b["HS"]
    }
    for a, b in zip(rows, corrected)
    if a["Description"] != b["Description"] or a["HS"] != b["HS"]
]

st.info(f"{len(changes)} article(s) modifié(s).")

if changes:
    st.dataframe(changes, hide_index=True, use_container_width=True)

for x in corrected:
    if not x["Description"] or not re.fullmatch(r"\d{10}", x["HS"]):
        st.error(f'Vérifier le HS ou la description article {x["Article"]}.')
        st.stop()

st.download_button(
    "📥 Facture OG corrigée",
    make_excel(raw, sheet, corrected, "OG CORRIGÉE"),
    "OG_corrigee.xlsx"
)

st.header("3. Répartition des cartons")

n = st.number_input(
    "Combien de factures souhaites-tu créer ?",
    min_value=1,
    max_value=sum(groups.values()),
    value=min(2, sum(groups.values())),
    step=1,
    key=f"{uid}_number"
)

invoice_cols = [f"Facture {i+1}" for i in range(n)]
allocation_rows = []
shared = []

for g, count in groups.items():
    members = [x for x in corrected if x["Group"] == g]

    descriptions = " + ".join(
        str(x["Description"]) for x in members
    )

    if len(members) > 1:
        shared.append(descriptions)

    r = {
        "Groupe": g + 1,
        "Articles": descriptions,
        "Mark": clean(members[0]["Mark"]),
        "Disponible": count
    }

    for col in invoice_cols:
        r[col] = 0

    allocation_rows.append(r)

if shared:
    st.warning(
        "Certaines lignes ont une cellule cartons vide. "
        "Elles sont regroupées avec la ligne précédente."
    )

    with st.expander("Voir les cartons partagés"):
        for s in shared:
            st.write(s)

    confirmed = st.checkbox(
        "Je confirme les regroupements de cartons.",
        key=f"{uid}_shared"
    )

    if not confirmed:
        st.stop()

auto_last = st.checkbox(
    "Affecter automatiquement le solde à la dernière facture",
    value=True,
    key=f"{uid}_auto"
)

editable_cols = invoice_cols[:-1] if auto_last else invoice_cols

initial = pd.DataFrame(allocation_rows)
fixed = ["Groupe", "Articles", "Mark", "Disponible"]

edited = st.data_editor(
    initial[fixed + editable_cols],
    disabled=fixed,
    hide_index=True,
    use_container_width=True,
    height=550,
    key=f"{uid}_allocation_{n}_{auto_last}",
    column_config={
        col: st.column_config.NumberColumn(
            min_value=0,
            step=1,
            required=True,
            format="%d"
        )
        for col in editable_cols
    }
)

allocations = {}
remaining = []
invalid = False

for i, r in edited.iterrows():
    values = [r[c] for c in editable_cols]

    if any(pd.isna(v) or v < 0 or int(v) != v for v in values):
        st.error("Les cartons doivent être des entiers positifs ou nuls.")
        st.stop()

    values = [int(v) for v in values]
    balance = groups[i] - sum(values)

    if auto_last:
        values.append(max(0, balance))
        balance = groups[i] - sum(values)

    allocations[i] = values
    remaining.append(balance)

    if balance != 0:
        invalid = True

summary = initial[fixed].copy()

for j, col in enumerate(invoice_cols):
    summary[col] = [allocations[g][j] for g in groups]

summary["Restant"] = remaining

st.subheader("Suivi de la répartition")

st.dataframe(
    summary,
    hide_index=True,
    use_container_width=True
)

a, b, c = st.columns(3)
a.metric("Total cartons", sum(groups.values()))
b.metric("À répartir", sum(max(0, v) for v in remaining))
c.metric("En dépassement", sum(max(0, -v) for v in remaining))

if invalid:
    st.error("Corrige les cartons restants ou en dépassement.")
    st.stop()

outputs = [[] for _ in range(n)]

for x in corrected:
    alloc = allocations[x["Group"]]

    pieces = split_amount(x["Pieces"], alloc, 0)
    net = split_amount(x["Net"], alloc, 2)

    packaging = split_amount(
        x["Gross"] - x["Net"], alloc, 2
    )

    values = split_amount(
        x["Value"], [int(p) for p in pieces], 4
    )

    for i, cartons in enumerate(alloc):
        if cartons == 0:
            continue

        if pieces[i] <= 0:
            st.error(
                f'Article {x["Article"]} : cette répartition produit '
                "une ligne sans pièce. Modifier la répartition."
            )
            st.stop()

        item = x.copy()
        item["Cartons"] = cartons if x["Cartons"] else 0
        item["Pieces"] = int(pieces[i])
        item["Net"] = net[i]
        item["Gross"] = net[i] + packaging[i]
        item["Value"] = values[i]

        outputs[i].append(item)

if any(not items for items in outputs):
    st.warning("Au moins une facture est vide.")
    st.stop()

for key in ["Cartons", "Pieces", "Net", "Gross", "Value"]:
    before = sum(x[key] for x in corrected)
    after = sum(x[key] for items in outputs for x in items)

    if before != after:
        st.error(f"Erreur de conservation du total {key}.")
        st.stop()

st.header("4. Résultats et téléchargement")

recap = []

for i, items in enumerate(outputs):
    recap.append({
        "Facture": i + 1,
        "Articles": len(items),
        "Cartons": sum(x["Cartons"] for x in items),
        "Pièces": sum(x["Pieces"] for x in items),
        "Valeur": float(sum(x["Value"] for x in items)),
        "Net kg": float(sum(x["Net"] for x in items)),
        "Brut kg": float(sum(x["Gross"] for x in items))
    })

st.dataframe(recap, hide_index=True, use_container_width=True)

st.success(
    "Répartition complète. Les totaux cartons, pièces, "
    "poids et valeur sont conservés."
)

st.warning(
    "Vérifie les quantités réelles par carton, les valeurs unitaires "
    "et les références commerciales avant utilisation douanière."
)

zip_buffer = BytesIO()

with ZipFile(zip_buffer, "w", ZIP_DEFLATED) as z:
    for i, items in enumerate(outputs):
        filename = f"Facture_{i+1:02d}.xlsx"

        data = make_excel(
            raw, sheet, items,
            f"Répartition {i+1}/{n}"
        )

        z.writestr(filename, data)

        with st.expander(f"Facture {i+1}"):
            st.dataframe(
                pd.DataFrame(items)[COLS],
                hide_index=True,
                use_container_width=True
            )

            st.download_button(
                f"📥 Télécharger facture {i+1}",
                data,
                filename,
                key=f"{uid}_download_{i}"
            )

    report = BytesIO()

    with pd.ExcelWriter(report, engine="openpyxl") as writer:
        pd.DataFrame(recap).to_excel(
            writer, sheet_name="Résumé", index=False
        )
        summary.to_excel(
            writer, sheet_name="Répartition", index=False
        )
        pd.DataFrame(changes).to_excel(
            writer, sheet_name="Corrections HS", index=False
        )

    z.writestr("Recapitulatif.xlsx", report.getvalue())

st.download_button(
    "📦 Télécharger toutes les factures ZIP",
    zip_buffer.getvalue(),
    "Factures.zip",
    mime="application/zip",
    type="primary",
    use_container_width=True
)
