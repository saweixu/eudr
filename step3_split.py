import streamlit as st
import pandas as pd
import random
from datetime import datetime
from zoneinfo import ZoneInfo
import hashlib
import json
from decimal import Decimal, ROUND_HALF_UP
from collections import Counter
from pathlib import Path
from copy import deepcopy
ROOT = Path(__file__).resolve().parent
EXPORTERS_FILE = ROOT / "Exportateurs.xlsx"
IMPORTERS_FILE = ROOT / "Importateurs.xlsx"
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


def normalize(value):
    return " ".join(clean(value).split()).casefold()


def D(value):
    return Decimal(str(value))
# ============================================================
# TOTALS
# ============================================================
FIELDS = ["Cartons", "Pieces", "Value", "Net", "Gross"]


def totals(items):
    return {
        key: sum(
            (D(x[key]) for x in items),
            Decimal("0")
        )
        for key in FIELDS
    }
# ============================================================
# DEUXIEME REGROUPEMENT
# ============================================================


def regroup_articles(articles):
    mixed_groups = {
        x["CartonGroup"]
        for x in articles
        if x.get("Shared", False)
    }
    groups = {}
    for index, original in enumerate(articles):
        item = deepcopy(original)
        is_mixed = (
            item["CartonGroup"] in mixed_groups
        )
        can_merge = (
            not is_mixed
            and bool(clean(item.get("HS")))
            and bool(clean(item.get("Description")))
            and bool(clean(item.get("Chinese")))
        )
        if can_merge:
            key = (
                clean(item["HS"]),
                normalize(item["Description"]),
                normalize(item["Chinese"]),
                clean(item.get("Link"))
            )
        else:
            key = ("single", index)
        if key not in groups:
            item["Step2Articles"] = [
                original["Article"]
            ]
            item["OriginalRows"] = list(
                original.get(
                    "OriginalRows",
                    [original["ExcelRow"]]
                )
            )
            groups[key] = item
        else:
            target = groups[key]
            for field in FIELDS:
                target[field] += item[field]
            for field in ["Material", "Mark"]:
                values = []
                for content in [
                    target.get(field),
                    item.get(field)
                ]:
                    for value in clean(content).split(" | "):
                        if value and value not in values:
                            values.append(value)
                target[field] = " | ".join(values)
            target["Step2Articles"].append(
                original["Article"]
            )
            target["OriginalRows"].extend(
                original.get(
                    "OriginalRows",
                    [original["ExcelRow"]]
                )
            )
            target["MergedCount"] = (
                target.get("MergedCount", 1)
                + item.get("MergedCount", 1)
            )
    result = list(groups.values())
    for index, item in enumerate(result, start=1):
        item["Article"] = index
        if len(item["Step2Articles"]) > 1:
            item["UnitPrice"] = (
                D(item["Value"])
                / D(item["Pieces"])
            )
    if totals(result) != totals(articles):
        raise ValueError(
            tr(
                "Totals changed after grouping.",
                "合并后总数不一致。"
            )
        )
    return result
# ============================================================
# CONSTRUCTION DES GROUPES DE CARTONS
# ============================================================


def build_groups(articles):
    mixed = {
        x["CartonGroup"]
        for x in articles
        if x.get("Shared", False)
    }
    grouped = {}
    for index, item in enumerate(articles):
        if item["CartonGroup"] in mixed:
            key = ("mix", item["CartonGroup"])
        else:
            key = ("normal", index)
        if key not in grouped:
            grouped[key] = {
                "items": [],
                "mixed": key[0] == "mix",
                "cartons": 0
            }
        grouped[key]["items"].append(item)
        grouped[key]["cartons"] += int(item["Cartons"])
    result = []
    mix_id = 0
    for index, group in enumerate(grouped.values()):
        if group["mixed"]:
            mix_id += 1
        group["mix_id"] = mix_id if group["mixed"] else 0
        if group["cartons"] <= 0:
            raise ValueError(
                tr(
                    "Group has no cartons.",
                    "发现没有箱数的商品组。"
                )
            )
        group["id"] = index
        group["description"] = " + ".join(
            clean(x["Description"])
            for x in group["items"]
        )
        group["hs"] = " / ".join(
            dict.fromkeys(
                clean(x["HS"])
                for x in group["items"]
            )
        )
        group["mark"] = " / ".join(
            dict.fromkeys(
                clean(x["Mark"])
                for x in group["items"]
                if clean(x["Mark"])
            )
        )
        # Eviter les fractions sans aucune pièce
        group["locked"] = (
            group["mixed"]
            or any(
                int(x["Pieces"]) < group["cartons"]
                for x in group["items"]
            )
        )
        result.append(group)
    return result
# ============================================================
# CALCUL AU PRORATA
# ============================================================


def proportional_split(value, allocation, precision):
    value = D(value)
    total_cartons = sum(allocation)
    if total_cartons <= 0:
        raise ValueError(tr("Invalid allocation", "分配无效"))
    precision = max(
        precision,
        -value.as_tuple().exponent
    )
    unit = Decimal(1).scaleb(-precision)
    result = []
    previous = Decimal("0")
    cumulative = 0
    for cartons in allocation:
        cumulative += cartons
        target = (
            value * D(cumulative)
            / D(total_cartons)
        ).quantize(
            unit,
            rounding=ROUND_HALF_UP
        )
        result.append(target - previous)
        previous = target
    return result
# ============================================================
# GENERATION DES ARTICLES PAR FACTURE
# ============================================================


def generate_invoices(groups, matrix):
    count = len(matrix)
    invoices = [[] for _ in range(count)]
    for group in groups:
        gid = group["id"]
        allocation = [
            int(matrix[i][gid])
            for i in range(count)
        ]
        remaining = group["cartons"] - sum(allocation)
        if remaining < 0:
            raise ValueError(tr("Too many cartons", "分配箱数超出可用数量"))
        if group["locked"]:
            for value in allocation:
                if value not in (0, group["cartons"]):
                    raise ValueError(
                        tr(
                            "Mixed cartons must stay together.",
                            "混装箱不可拆分。"
                        )
                    )
        # Ajouter le solde pour les aperçus manuels
        full_allocation = allocation + [remaining]
        for item in group["items"]:
            pieces = proportional_split(
                item["Pieces"],
                full_allocation,
                0
            )
            net = proportional_split(
                item["Net"],
                full_allocation,
                2
            )
            packaging = proportional_split(
                D(item["Gross"]) - D(item["Net"]),
                full_allocation,
                2
            )
            values = proportional_split(
                item["Value"],
                [int(v) for v in pieces],
                4
            )
            for invoice_index, cartons in enumerate(allocation):
                if cartons == 0:
                    continue
                if pieces[invoice_index] <= 0:
                    raise ValueError(
                        tr(
                            "Not enough units.",
                            "商品件数不足。"
                        )
                    )
                new_item = deepcopy(item)
                new_item["Cartons"] = (
                    cartons
                    if item["Cartons"] > 0
                    else 0
                )
                new_item["Pieces"] = int(
                    pieces[invoice_index]
                )
                new_item["Net"] = net[invoice_index]
                new_item["Gross"] = (
                    net[invoice_index]
                    + packaging[invoice_index]
                )
                new_item["Value"] = values[invoice_index]
                new_item["SplitGroup"] = gid
                new_item["MixedCarton"] = group["mixed"]
                new_item["MixNumber"] = group["mix_id"]
                new_item["SourceArticle"] = item["Article"]
                new_item["Article"] = (
                    len(invoices[invoice_index]) + 1
                )
                invoices[invoice_index].append(new_item)
    # Modifier uniquement les copies destinées aux factures.
    for i, rows in enumerate(invoices):
        if st.session_state.split_partners[i].get("calculation_method") == "1":
            for row in rows:
                row["Link"] = ""
    return invoices
# ============================================================
# REPARTITION AUTOMATIQUE
# ============================================================


def automatic_split(groups, invoice_count):
    rng = random.Random()
    matrix = [
        [0] * len(groups)
        for _ in range(invoice_count)
    ]
    loads = [0] * invoice_count
    total_cartons = sum(
        group["cartons"] for group in groups
    )
    base, extra = divmod(
        total_cartons,
        invoice_count
    )
    targets = [
        base + (1 if i < extra else 0)
        for i in range(invoice_count)
    ]
    rng.shuffle(targets)
    locked_groups = [
        g for g in groups if g["locked"]
    ]
    normal_groups = [
        g for g in groups if not g["locked"]
    ]
    rng.shuffle(locked_groups)
    locked_groups.sort(
        key=lambda g: g["cartons"],
        reverse=True
    )
    rng.shuffle(normal_groups)
    # Placer les groupes indivisibles en premier
    for group in locked_groups:
        minimum = min(loads)
        candidates = [
            i for i in range(invoice_count)
            if loads[i] == minimum
        ]
        chosen = rng.choice(candidates)
        matrix[chosen][group["id"]] = group["cartons"]
        loads[chosen] += group["cartons"]
    # Distribuer les autres cartons
    for group in normal_groups:
        remaining = group["cartons"]
        while remaining > 0:
            empty = [
                i for i in range(invoice_count)
                if loads[i] == 0
            ]
            if empty:
                chosen = rng.choice(empty)
                # Réserver au moins un carton
                # aux autres factures vides
                future_cartons = (
                    total_cartons - sum(loads)
                )
                maximum = min(
                    remaining,
                    max(1, targets[chosen]),
                    future_cartons - len(empty) + 1
                )
                maximum = max(1, maximum)
            else:
                available = [
                    i for i in range(invoice_count)
                    if loads[i] < targets[i]
                ]
                if available:
                    chosen = rng.choice(available)
                    maximum = min(
                        remaining,
                        targets[chosen] - loads[chosen]
                    )
                else:
                    minimum = min(loads)
                    candidates = [
                        i for i in range(invoice_count)
                        if loads[i] == minimum
                    ]
                    chosen = rng.choice(candidates)
                    maximum = 1
            # Choisir aléatoirement un lot entier
            # ou une partie du lot disponible
            if maximum > 1 and rng.random() < 0.60:
                amount = rng.randint(1, maximum)
            else:
                amount = maximum
            matrix[chosen][group["id"]] += amount
            loads[chosen] += amount
            remaining -= amount
    return matrix
# ============================================================
# PARTENAIRES COMMERCIAUX
# ============================================================
@st.cache_data(show_spinner=False)


def read_partners(path, modified_time):
    df = pd.read_excel(
        path,
        dtype=str,
        keep_default_na=False
    )
    df = df.loc[
        df.apply(
            lambda row: any(clean(v) for v in row),
            axis=1
        )
    ]
    return df.to_dict("records")


def partner_selector(path, label, invoice_index, field):
    partners = st.session_state.split_partners
    if not path.exists():
        st.selectbox(
            label,
            [tr("Coming soon", "即将开放")],
            disabled=True,
            key=f"disabled_{field}_{invoice_index}"
        )
        return
    try:
        records = read_partners(
            str(path),
            path.stat().st_mtime_ns
        )
    except Exception as error:
        st.error(str(error))
        return
    def company_name(record):
        if not record:
            return ""
        return next(
            (
                clean(value)
                for value in record.values()
                if clean(value)
            ),
            ""
        )
    # Exclure les importateurs déjà sélectionnés
    used_importers = set()
    if field == "importer":
        for index, partner in enumerate(partners):
            if index == invoice_index:
                continue
            importer = partner.get("importer")
            if importer:
                used_importers.add(
                    normalize(company_name(importer))
                )
    available = []
    for record in records:
        name = company_name(record)
        if not name:
            continue
        if (
            field == "importer"
            and normalize(name) in used_importers
        ):
            continue
        available.append(record)
    previous = partners[invoice_index].get(field)
    options = [None] + list(range(len(available)))
    default = 0
    if previous in available:
        default = available.index(previous) + 1
    def display(index):
        if index is None:
            return tr("Select…", "请选择...")
        record = available[index]
        name = company_name(record)
        if field == "importer":
            from step4_export import company_data
            data = company_data(record)
            vat = data.get("vat") or "—"
            eori = data.get("eori") or "—"
            return (
                f"{name} | VAT: {vat} | EORI: {eori}"
            )
        return name
    selected = st.selectbox(
        label,
        options,
        index=default,
        format_func=display,
        key=(
            f"partner_{field}_{invoice_index}_"
            f"{st.session_state.split_id}"
        )
    )
    partners[invoice_index][field] = (
        available[selected]
        if selected is not None
        else None
    )
    if field == "importer" and not available:
        st.warning(
            tr(
                "No importers available.",
                "没有可用的进口商。"
            )
        )


def browser_day():
    zone = getattr(st.context, "timezone", None)
    if zone:
        try:
            return datetime.now(ZoneInfo(zone)).date()
        except (KeyError, ValueError):
            pass
    st.error(tr("Browser time zone unavailable. Check Streamlit and tzdata, then reload.",
                "无法读取浏览器时区，请检查 Streamlit 和 tzdata 后刷新页面。"))
    st.stop()


def show_partners(invoice_index):
    partner = st.session_state.split_partners[invoice_index]
    mode = st.session_state.saved_split_mode
    c1, c2 = st.columns(2)
    with c1:
        partner_selector(
            EXPORTERS_FILE,
            tr("🏭 Exporter", "🏭 出口商"),
            invoice_index,
            "exporter"
        )
    with c2:
        partner_selector(
            IMPORTERS_FILE,
            tr("🏢 Importer", "🏢 进口商"),
            invoice_index,
            "importer"
        )
    c3, c4, c5, method_col, c6, c7, date_col, today_col = st.columns(
        [1, 1, 1.15, 1.85, 1.15, 1.25, 1.4, 1.1],
        gap="small", vertical_alignment="bottom"
    )
    currencies = ["EUR", "USD"]
    procedures = ["4200", "4000"]
    terms = ["CIF", "CIP", "FOB", "DAP", "DDP", "EXW"]
    automatic = mode == "auto" or (
        mode == "semi" and invoice_index >= st.session_state.manual_count
    )
    if automatic:
        partner["currency"] = "EUR"
        partner["procedure"] = "4200"
        partner["terms"] = "CIF"
    with c3:
        partner["currency"] = st.selectbox(
            tr("💶 Currency", "💶 申报货币"),
            currencies,
            index=currencies.index(
                partner.get("currency", "EUR")
            ),
            disabled=automatic,
            key=(
                f"currency_{invoice_index}_"
                f"{st.session_state.split_id}"
            )
        )
    with c4:
        partner["procedure"] = st.selectbox(
            tr("📋 Procedure", "📋 递延方式"),
            procedures,
            index=procedures.index(
                partner.get("procedure", "4200")
            ),
            disabled=automatic,
            key=(
                f"procedure_{invoice_index}_"
                f"{st.session_state.split_id}"
            )
        )
    with c5:
        partner["terms"] = st.selectbox(
            tr("🚢 Delivery terms", "🚢 运输条款"),
            terms,
            index=terms.index(
                partner.get("terms", "CIF")
            ),
            disabled=automatic,
            key=(
                f"terms_{invoice_index}_"
                f"{st.session_state.split_id}"
            )
        )
    # Date propre à la facture, indépendante du mode de répartition
    day = partner.get("creation_day") or browser_day()
    partner["creation_day"] = day
    stamp = f"{st.session_state.split_id}_{invoice_index}_{day.isoformat()}"
    use_day = today_col.checkbox(
        tr("Use creation date", "使用创建日期"),
        value=partner.get("use_creation_day", True),
        key=f"use_day_{stamp}"
    )
    partner["use_creation_day"] = use_day
    chosen = date_col.date_input(
        tr("Invoice date", "发票日期"),
        value=day if use_day else partner.get("custom_day", day),
        format="DD/MM/YYYY",
        disabled=use_day,
        key=f"creation_day_{stamp}" if use_day else f"custom_day_{stamp}"
    )
    if not use_day:
        partner["custom_day"] = chosen
    partner["invoice_date"] = day if use_day else chosen

    methods = ["1", "6"]
    current = partner.get("calculation_method", "1" if automatic else None)
    if current not in methods:
        current = "1" if automatic else None
    partner["calculation_method"] = method_col.selectbox(
        tr("Valuation method", "估价方法"),
        methods,
        index=methods.index(current) if current else None,
        placeholder=tr("Select 1 or 6", "请选择 1 或 6"),
        format_func=lambda m: (
            tr("1 — Commercial Invoice", "1 — 商业发票")
            if m == "1" else tr("6 — Proforma Invoice", "6 — 形式发票")
        ),
        help=tr("1 removes sales links. 6 keeps them.", "方法 1 移除销售链接，方法 6 保留销售链接。"),
        key=f"calc_{st.session_state.split_id}_{invoice_index}"
    )
    # Livraison par facture, modifiable dans les deux modes
    countries = ["DE", "FR", "IT", "ES"]
    country = partner.get("delivery_country", "DE")
    suffix = f"{st.session_state.split_id}_{invoice_index}"
    with c6:
        partner["delivery_country"] = st.selectbox(
            tr("Delivery country", "收货国家"),
            countries,
            index=countries.index(country) if country in countries else 0,
            key=f"delivery_country_{suffix}"
        )
    with c7:
        partner["delivery_city"] = st.text_input(
            tr("Delivery city", "交货城市"),
            value=partner.get("delivery_city", "Rotterdam"),
            key=f"delivery_city_{suffix}"
        ).strip()
# ============================================================
# AFFICHAGE DES TOTAUX
# ============================================================


def show_totals(items):
    data = totals(items)
    columns = st.columns(5)
    labels = [
        tr("Cartons", "箱数"),
        tr("Units", "件数"),
        tr("Net kg", "净重 kg"),
        tr("Gross kg", "毛重 kg"),
        tr("Value", "货值")
    ]
    colors = ["blue", "violet", "teal", "amber", "green"]
    for i, key in enumerate(["Cartons", "Pieces", "Net", "Gross", "Value"]):
        value = data[key]
        if key in ["Cartons", "Pieces"]:
            formatted = f"{int(value):,}"
        else:
            formatted = f"{value:,.2f}"
        DutyCard(columns[i], colors[i]).metric(labels[i], formatted)
# ============================================================
# APERCU DES ARTICLES
# ============================================================


def mixed_table(items, selected=None):
    from itertools import groupby
    palette = ["DCEBFF", "FFE6C1", "D4F5DE", "EDE2FF", "CFF4F3", "FFDFE5"]
    choosing = selected is not None
    headers = [tr("Group", "混装组"), tr("Item", "序号"),
               tr("English description", "英文品名"), tr("Chinese description", "中文品名"),
               "HS Code", tr("Material", "材质"), tr("Mark", "箱唛"), tr("Units", "件数")]
    if choosing:
        headers.extend([tr("Available", "可用箱数"), tr("Selected cartons", "分配箱数")])
    else:
        headers.extend([tr("Net kg", "净重 kg"), tr("Gross kg", "毛重 kg"),
                        tr("Value", "货值"), tr("Cartons", "箱数")])
    out = ["""<style>
    .saw3mix {max-height:450px;overflow:auto;border:1px solid #90a4b855;border-radius:10px;}
    .saw3mix table {border-collapse:separate;border-spacing:0;width:100%;font-size:14px;}
    .saw3mix td,.saw3mix th {white-space:nowrap;vertical-align:middle;padding:8px 10px;
        border:0;border-bottom:1px solid #90a4b84d;border-right:1px solid #90a4b840;}
    .saw3mix th {position:sticky;top:0;background:#e8eef6;color:#233851;text-align:left;z-index:1;}
    .saw3mix td.box {text-align:center;font-weight:700;vertical-align:middle;}
    </style><div class="saw3mix"><table><thead><tr>"""]
    out.extend(f"<th>{html_escape(h)}</th>" for h in headers)
    out.append("</tr></thead><tbody>")
    for gid, batch in groupby(items, key=lambda x: x["SplitGroup"]):
        batch = list(batch)
        num = batch[0]["MixNumber"]
        cartons = sum(int(x["Cartons"]) for x in batch)
        shade = palette[(num - 1) % len(palette)]
        style = f' style="background:#{shade};color:#172941"' if num else ""
        span = f'class="box" rowspan="{len(batch)}"{style}'
        label = f"🔒 MIX-{num:02d}" if num else "—"
        for j, x in enumerate(batch):
            out.append(f"<tr{style}>")
            if j == 0:
                out.append(f"<td {span}>{label}</td>")
            values = [x["Article"], x["Description"], x["Chinese"], x["HS"],
                      x["Material"], x["Mark"], x["Pieces"]]
            if not choosing:
                values.extend([x["Net"], x["Gross"], x["Value"]])
            out.extend(f"<td>{html_escape(clean(v))}</td>" for v in values)
            if j == 0:
                out.append(f"<td {span}>{cartons}</td>")
                if choosing:
                    assigned = cartons if gid in selected else 0
                    out.append(f"<td {span}>{assigned}</td>")
            out.append("</tr>")
    out.append("</tbody></table></div>")
    st.html("".join(out))


def show_articles(items):
    if any(x.get("MixedCarton") for x in items):
        mixed_table(items)
        return
    if not items:
        st.info(
            tr(
                "No items selected.",
                "尚未选择商品。"
            )
        )
        return
    rows = []
    for item in items:
        rows.append({
            tr("Item", "序号"):
                item["Article"],
            tr("English description", "英文品名"):
                item["Description"],
            tr("Chinese description", "中文品名"):
                item["Chinese"],
            "HS Code":
                item["HS"],
            tr("Material", "材质"):
                item["Material"],
            tr("Mark", "箱唛"):
                item["Mark"],
            tr("Cartons", "箱数"):
                item["Cartons"],
            tr("Units", "件数"):
                item["Pieces"],
            tr("Net kg", "净重 kg"):
                float(item["Net"]),
            tr("Gross kg", "毛重 kg"):
                float(item["Gross"]),
            tr("Value", "货值"):
                float(item["Value"]),
            tr("Mixed", "混装"):
                "🔒" if item["MixedCarton"] else ""
        })
    st.dataframe(
        pd.DataFrame(rows),
        hide_index=True,
        use_container_width=True
    )
# ============================================================
# MODE MANUEL
# ============================================================


def remaining_groups(groups, matrix, first_auto):
    # Les colonnes restent alignées sur les groupes de la facture OG.
    remaining = []
    capacity = 0
    for g in groups:
        used = sum(row[g["id"]] for row in matrix[:first_auto])
        left = g["cartons"] - used
        if left < 0 or (g["locked"] and left not in (0, g["cartons"])):
            raise ValueError(tr("Invalid manual split.", "手动分配无效。"))
        remaining.append(dict(g, cartons=left))
        capacity += int(left > 0) if g["locked"] else left
    return remaining, capacity


def allocate_balance(groups, first_auto):
    state = st.session_state
    matrix = state.split_matrix
    count = len(matrix) - first_auto
    remaining, capacity = remaining_groups(groups, matrix, first_auto)
    if capacity < count or any(sum(row) == 0 for row in matrix[:first_auto]):
        st.error(tr("Check the manual invoices and remaining cartons.",
                    "请检查手动发票和剩余箱数。"))
        st.stop()
    tail = automatic_split(remaining, count)
    if any(not sum(row) for row in tail) or any(
        sum(row[g["id"]] for row in tail) != g["cartons"] for g in remaining
    ):
        st.error(tr("Incomplete split.", "分配未完成。"))
        st.stop()
    matrix[first_auto:] = tail
    state.semi_ready = True
    state.split_revision += 1
    st.rerun()


def manual_mode(groups, invoice_count, first_auto=0):
    matrix = st.session_state.split_matrix
    position = st.session_state.split_position
    st.subheader(
        tr(
            f"📄 Invoice {position+1} / {invoice_count}",
            f"📄 发票 {position+1} / {invoice_count}"
        )
    )
    show_partners(position)
    available = []
    for group in groups:
        gid = group["id"]
        used_elsewhere = sum(
            matrix[i][gid]
            for i in range(invoice_count)
            if i != position
        )
        available.append(
            group["cartons"] - used_elsewhere
        )
    def refresh_editor():
        st.session_state.split_revision += 1
        st.rerun()
    if not first_auto and position == invoice_count - 1:
        if st.button(
            tr(
                "📦 Allocate all remaining cartons",
                "📦 分配全部剩余商品"
            ),
            use_container_width=True
        ):
            matrix[position] = available.copy()
            refresh_editor()
    mixes = [g for g in groups if g["mixed"] and available[g["id"]] > 0]
    proposal = [0] * len(groups)
    if mixes:
        st.markdown(tr("#### 📦 Mixed cartons", "#### 📦 混装箱"))
        options = [g["id"] for g in mixes]
        chosen = st.multiselect(
            tr("Select entire groups for this invoice", "选择整组混装箱分配到当前发票"),
            options, default=[i for i in options if matrix[position][i]],
            format_func=lambda i: "MIX-%02d · %d %s" % (
                groups[i]["mix_id"], available[i], tr("cartons", "箱")),
            key=f"mix3_{st.session_state.split_id}_{position}_{st.session_state.split_revision}"
        )
        for gid in chosen:
            proposal[gid] = available[gid]
        mixed_table([dict(item, SplitGroup=g["id"], MixNumber=g["mix_id"])
                     for g in mixes for item in g["items"]], set(chosen))
        if any(not g["mixed"] and available[g["id"]] for g in groups):
            st.markdown(tr("#### Other items", "#### 其他商品"))
    if any(not g["mixed"] and available[g["id"]] for g in groups):
        st.caption(
            tr(
            "Enter the carton count. For a locked group, select all cartons or none.",
            "请输入需要分配的箱数。"
            "锁定的混装商品必须全部选择或不选择。"
        )
    )
    rows = []
    for group in groups:
        gid = group["id"]
        if group["mixed"] or available[gid] <= 0:
            continue
        rows.append({
            "ID": gid + 1,
            "Description": (
                ("🔒 " if group["locked"] else "")
                + group["description"]
            ),
            "HS": group["hs"],
            "Mark": group["mark"],
            "Available": available[gid],
            "Selected": matrix[position][gid]
        })
    if rows:
        editor_key = (
            f"split_editor_"
            f"{st.session_state.split_id}_"
            f"{position}_"
            f"{st.session_state.split_revision}"
        )
        if st.session_state.get("editor_base_key") != editor_key:
            st.session_state.editor_base_key = editor_key
            st.session_state.editor_base_rows = deepcopy(rows)
        edited = st.data_editor(
            pd.DataFrame(
                st.session_state.editor_base_rows
            ),
            disabled=[
                "ID",
                "Description",
                "HS",
                "Mark",
                "Available"
            ],
            column_config={
                "ID": st.column_config.NumberColumn(
                    tr("No.", "序号")
                ),
                "Description": st.column_config.TextColumn(
                    tr("Description", "商品名称"),
                    width="large"
                ),
                "Mark": st.column_config.TextColumn(
                    tr("Mark", "箱唛")
                ),
                "Available": st.column_config.NumberColumn(
                    tr("Available", "可用箱数")
                ),
                "Selected": st.column_config.NumberColumn(
                    tr("Selected cartons", "分配箱数"),
                    min_value=0,
                    step=1,
                    required=True,
                    format="%d"
                )
            },
            hide_index=True,
            use_container_width=True,
            height=460,
            key=editor_key
        )
        errors = []
        for _, row in edited.iterrows():
            gid = int(row["ID"]) - 1
            value = row["Selected"]
            if (
                pd.isna(value)
                or value < 0
                or value != int(value)
            ):
                errors.append(
                    tr(
                        f"Item {gid+1} — invalid quantity.",
                        f"商品 {gid+1}：箱数错误。"
                    )
                )
                continue
            value = int(value)
            if value > available[gid]:
                errors.append(
                    tr(
                        f"Item {gid+1} — maximum {available[gid]} cartons.",
                        f"商品 {gid+1}："
                        f"最多可分配 {available[gid]} 箱。"
                    )
                )
                continue
            if (
                groups[gid]["locked"]
                and value not in (
                    0, groups[gid]["cartons"]
                )
            ):
                errors.append(
                    tr(
                        f"Item {gid+1} — this group cannot be split.",
                        f"商品 {gid+1}：混装箱不可拆分。"
                    )
                )
                continue
            proposal[gid] = value
        if errors:
            for error in errors:
                st.error(error)
            return False
    if not rows and not mixes:
        st.info(
            tr(
                "No cartons available for this invoice.",
                "当前发票没有可用箱数。"
            )
        )
    matrix[position] = proposal
    invoices = generate_invoices(groups, matrix)
    st.subheader(
        tr(
            "📊 Current invoice",
            "📊 当前发票汇总"
        )
    )
    show_totals(invoices[position])
    with st.expander(
        tr(
            "View selected items",
            "查看已选商品"
        )
    ):
        show_articles(invoices[position])
    nav1, nav2, nav3 = st.columns(3)
    if nav1.button(
        tr(
            "← Previous invoice",
            "← 上一张发票"
        ),
        disabled=position == 0,
        use_container_width=True
    ):
        st.session_state.split_position -= 1
        refresh_editor()
    if nav2.button(
        tr(
            "Clear this invoice",
            "清空当前发票"
        ),
        use_container_width=True
    ):
        matrix[position] = [0] * len(groups)
        refresh_editor()
    if nav3.button(
        tr(
            "Confirm and continue →",
            "确认并进入下一张 →"
        ),
        disabled=position == (first_auto or invoice_count) - 1,
        type="primary",
        use_container_width=True
    ):
        if sum(matrix[position]) <= 0:
            st.warning(
                tr(
                    "Select at least one carton.",
                    "请至少选择一箱。"
                )
            )
        else:
            st.session_state.split_position += 1
            refresh_editor()
    if first_auto:
        balance, capacity = remaining_groups(groups, matrix, first_auto)
        count = invoice_count - first_auto
        left = sum(g["cartons"] for g in balance)
        st.info(tr(f"{left} cartons left for {count} automatic invoices · average {left/count:.2f}",
                   f"剩余 {left} 箱，自动分配至 {count} 张发票，平均 {left/count:.2f} 箱。"))
        if capacity < count:
            st.warning(tr(f"Only {capacity} more invoices can be filled. Release some cartons.",
                          f"剩余商品最多可分配至 {capacity} 张非空发票，请减少手动分配的箱数。"))
        if position == first_auto - 1:
            missing = [str(i+1) for i in range(first_auto)
                       if not sum(matrix[i]) or not st.session_state.split_partners[i].get("calculation_method")]
            if missing:
                st.warning(tr("Check cartons and valuation methods for invoices ",
                              "请检查以下发票的箱数和估价方法：") + ", ".join(missing))
            if st.button(tr(f"Confirm and split the balance across {count} invoices →",
                            f"确认并自动分配至剩余 {count} 张发票 →"),
                         disabled=bool(missing) or capacity < count, type="primary"):
                allocate_balance(groups, first_auto)
    return True
# ============================================================
# MODE AUTOMATIQUE
# ============================================================


def automatic_mode(groups, invoice_count, first_auto=0):
    if first_auto:
        st.success(tr(f"Invoices 1 to {first_auto} are locked. Only invoices {first_auto+1} to {invoice_count} will be recalculated.",
                      f"保留前 {first_auto} 张手动发票，仅重新分配第 {first_auto+1} 至 {invoice_count} 张发票。"))
        if st.button(tr("Edit manual invoices and release automatically allocated cartons",
                        "返回手动分配并释放自动分配的箱数")):
            state = st.session_state
            state.split_matrix[first_auto:] = [[0] * len(groups) for _ in range(invoice_count-first_auto)]
            state.semi_ready = False
            state.split_position = first_auto - 1
            state.split_revision += 1
            st.rerun()
    if st.button(
        tr(
            "🔄 Shuffle allocations",
            "🔄 重新随机分配"
        ),
        use_container_width=True
    ):
        if first_auto:
            allocate_balance(groups, first_auto)
        st.session_state.split_matrix = automatic_split(
            groups,
            invoice_count
        )
        st.session_state.split_revision += 1
        st.rerun()
    matrix = st.session_state.split_matrix
    selected = st.selectbox(
        tr(
            "View invoice",
            "查看发票"
        ),
        range(first_auto, invoice_count),
        format_func=invoice_reference,
        key=f"auto_invoice_{st.session_state.split_id}"
    )
    show_partners(selected)
    invoices = generate_invoices(groups, matrix)
    show_totals(invoices[selected])
    show_articles(invoices[selected])
# ============================================================
# RECAPITULATIF GENERAL
# ============================================================


def invoice_duties(invoices):
    # Reuse the saved Step 2 estimates, including verified manual rates.
    from step2_hs import line_duty, step1_rates
    originals = st.session_state.articles
    manual = step1_rates(originals)
    estimates = {
        row["Article"]: line_duty(row, og, manual)
        for row, og in zip(st.session_state.corrected_articles, originals)
    }
    by_article = {}
    for i, invoice in enumerate(invoices):
        for row in invoice:
            by_article.setdefault(row["SourceArticle"], []).append((i, int(row["Pieces"])))
    amounts = [Decimal("0.00") for _ in invoices]
    incomplete = set()
    for source in st.session_state.regrouped_articles:
        entries = by_article.get(source["Article"], [])
        if not entries:
            continue
        duties = [estimates.get(n) for n in source["Step2Articles"]]
        if any(value is None for value in duties):
            incomplete.update(i for i, _ in entries)
            continue
        # Reserve the duty on unallocated units while editing a manual split.
        counts = [qty for _, qty in entries]
        remainder = int(source["Pieces"]) - sum(counts)
        if remainder < 0:
            raise ValueError(tr("Too many units allocated.", "分配件数超出可用数量。"))
        shares = proportional_split(sum(duties), counts + [remainder], 2)
        for (i, _), share in zip(entries, shares):
            amounts[i] += share
    return amounts, incomplete


def show_summary(invoices):
    rows = []
    duty_col = tr("Estimated duty", "预估关税")
    amounts, incomplete = invoice_duties(invoices)
    for i, items in enumerate(invoices):
        values = totals(items)
        rows.append({
            tr("Invoice", "发票"):
                invoice_reference(i),
            tr("Invoice date", "发票日期"):
                st.session_state.split_partners[i]["invoice_date"].strftime("%d/%m/%Y")
                if st.session_state.split_partners[i].get("invoice_date") else "—",
            tr("Valuation method", "估价方法"):
                st.session_state.split_partners[i].get("calculation_method") or "—",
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
            duty_col: None if i in incomplete else float(amounts[i])
        })
    st.dataframe(
        pd.DataFrame(rows),
        column_config={duty_col: st.column_config.NumberColumn(duty_col, format="%.2f")},
        hide_index=True,
        use_container_width=True
    )
    if incomplete:
        refs = ", ".join(invoice_reference(idx) for idx in sorted(incomplete))
        st.warning(tr(
            f"Missing duty rates for {refs}. Complete them in step 2 to see the estimate.",
            f"{refs} 存在缺失税率，请返回第二步补充后查看预估关税。"
        ))


# ============================================================
# PAGE PRINCIPALE
# ============================================================


def invoice_reference(index):
    container = st.session_state.get("split_container_number")
    if not container:
        container = tr("Container", "集装箱")
    return f"{container}-{index+1}"


def missing_invoice_fields(p):
    from datetime import date
    checks = [
        (bool(p.get("exporter")), tr("Exporter", "出口商")),
        (bool(p.get("importer")), tr("Importer", "进口商")),
        (p.get("currency") in ("EUR", "USD"), tr("Currency", "申报货币")),
        (p.get("procedure") in ("4200", "4000"), tr("Procedure", "递延方式")),
        (p.get("terms") in ("CIF", "CIP", "FOB", "DAP", "DDP", "EXW"), tr("Delivery terms", "运输条款")),
        (p.get("calculation_method") in ("1", "6"), tr("Valuation method", "估价方法")),
        (p.get("delivery_country") in ("DE", "FR", "IT", "ES"), tr("Delivery country", "收货国家")),
        (bool((p.get("delivery_city") or "").strip()), tr("Delivery city", "交货城市")),
        (isinstance(p.get("invoice_date"), date), tr("Invoice date", "发票日期")),
    ]
    return [label for valid, label in checks if not valid]


def render_step3():
    from step4_export import extract_container
    st.session_state.split_container_number = extract_container()

    st.header(
        tr(
            "📦 Split invoices",
            "📦 发票拆分"
        )
    )
    if not st.session_state.get("corrected_articles"):
        st.warning(
            tr(
                "Complete step 2 first.",
                "请先完成第二步。"
            )
        )
        if st.button(tr("← Back", "← 上一步")):
            st.session_state.step = 2
            st.rerun()
        st.stop()
    source = st.session_state.corrected_articles
    articles = regroup_articles(source)
    groups = build_groups(articles)
    st.session_state.regrouped_articles = articles
    total_cartons = sum(
        group["cartons"]
        for group in groups
    )
    max_invoices = sum(
        1 if group["locked"] else group["cartons"]
        for group in groups
    )
    if max_invoices < 1:
        st.error(
            tr(
                "No cartons available.",
                "没有可分配的箱数。"
            )
        )
        st.stop()
    st.caption(
        tr(
            f"{len(source)} items after edits • {len(articles)} before splitting • {sum(g['mixed'] for g in groups)} mixed groups",
            f"修改后 {len(source)} 行商品 • "
            f"分配前 {len(articles)} 行商品 • "
            f"{sum(g['mixed'] for g in groups)} 组混装箱"
        )
    )
    show_totals(articles)
    st.divider()
    params1, params2 = st.columns(2)
    with params1:
        invoice_count = int(st.number_input(
            tr(
                "Number of invoices",
                "需要生成的发票数量"
            ),
            min_value=1,
            max_value=max_invoices,
            value=min(
                st.session_state.get(
                    "saved_invoice_count", 2
                ),
                max_invoices
            ),
            step=1,
            key="split_count"
        ))
    with params2:
        modes = ["manual", "auto", "semi"]
        labels = [tr("Manual", "手动"), tr("Automatic", "自动"), tr("Semi-automatic", "半自动")]
        mode = st.radio(
            tr("Split mode", "拆分方式"), modes,
            format_func=lambda value: labels[modes.index(value)],
            index=modes.index(st.session_state.get("saved_split_mode", "manual")),
            horizontal=True, key="split_mode"
        )
    first_auto = 0
    if mode == "semi":
        if invoice_count < 2:
            st.info(tr("Select at least two invoices.", "请至少选择两张发票。"))
            if st.button(tr("← Back to step 2", "← 返回第二步")):
                st.session_state.step = 2
                st.rerun()
            st.stop()
        first_auto = int(st.number_input(
            tr("Number of invoices to prepare manually first", "前几张发票手动分配"),
            min_value=1, max_value=invoice_count-1,
            value=min(invoice_count-1, st.session_state.get("manual_count", 2)),
            step=1, key=f"semi_count_{invoice_count}"
        ))
        st.session_state.manual_count = first_auto
        st.caption(tr(f"{first_auto} manual + {invoice_count-first_auto} automatic",
                      f"手动 {first_auto} 张 + 自动 {invoice_count-first_auto} 张"))
    st.session_state.saved_invoice_count = invoice_count
    st.session_state.saved_split_mode = mode
    average = total_cartons / invoice_count
    st.info(
        tr(
            f"Target average of {average:.2f} cartons per invoice.",
            f"平均每张发票 {average:.2f} 箱。"
        )
    )
    # --------------------------------------------------------
    # IDENTIFIANT DE LA REPARTITION
    # --------------------------------------------------------
    signature = json.dumps(
        {
            "invoice": st.session_state.invoice_id,
            "sheet": st.session_state.selected_sheet,
            "articles": articles,
            "count": invoice_count,
            "mode": mode,
            "first_auto": first_auto,
            "allow_merge": True
        },
        sort_keys=True,
        default=str,
        ensure_ascii=False
    )
    split_id = hashlib.sha256(
        signature.encode("utf-8")
    ).hexdigest()[:20]
    previous_id = st.session_state.get("split_id")
    if previous_id != split_id:
        if previous_id is not None:
            st.warning(
                tr(
                    "The settings or items have changed. Creating a new split will replace the previous one.",
                    "参数或商品已更改。"
                    "重新创建将替换之前的分配结果。"
                )
            )
        if st.button(
            tr(
                "Create split",
                "开始拆分"
            ),
            type="primary",
            use_container_width=True
        ):
            st.session_state.split_id = split_id
            st.session_state.split_position = 0
            st.session_state.split_revision = 0
            st.session_state.semi_ready = False
            st.session_state.pop("editor_base_key", None)
            creation_day = browser_day()
            st.session_state.split_partners = [
                {
                    "exporter": None,
                    "importer": None,
                    "currency": "EUR",
                    "procedure": "4200",
                    "terms": "CIF",
                    "delivery_country": "DE",
                    "delivery_city": "Rotterdam",
                    "creation_day": creation_day,
                    "invoice_date": creation_day,
                    "use_creation_day": True,
                    "calculation_method": "1" if (mode == "auto" or (mode == "semi" and i >= first_auto)) else None
                }
                for i in range(invoice_count)
            ]
            if mode == "auto":
                st.session_state.split_matrix = (
                    automatic_split(
                        groups,
                        invoice_count
                    )
                )
            else:
                st.session_state.split_matrix = [
                    [0] * len(groups)
                    for _ in range(invoice_count)
                ]
            st.session_state.pop("final_invoices", None)
            st.rerun()
        if st.button(
            tr(
                "← Back to step 2",
                "← 返回第二步"
            )
        ):
            st.session_state.step = 2
            st.rerun()
        st.stop()
    # --------------------------------------------------------
    # AFFICHAGE DU MODE
    # --------------------------------------------------------
    st.divider()
    if mode == "manual" or (mode == "semi" and not st.session_state.get("semi_ready", False)):
        valid_editor = manual_mode(
            groups,
            invoice_count,
            first_auto
        )
        if not valid_editor:
            st.stop()
    else:
        automatic_mode(
            groups,
            invoice_count,
            first_auto
        )
    # --------------------------------------------------------
    # VERIFICATION DE LA REPARTITION
    # --------------------------------------------------------
    matrix = st.session_state.split_matrix
    invoices = generate_invoices(
        groups,
        matrix
    )
    distributed = sum(
        sum(row) for row in matrix
    )
    remaining = total_cartons - distributed
    st.divider()
    st.subheader(
        tr(
            "📊 Allocation summary",
            "📊 发票汇总"
        )
    )
    t1, t2, t3 = st.columns(3)
    DutyCard(t1, "blue").metric(
        tr("Total cartons", "总箱数"),
        total_cartons
    )
    DutyCard(t2, "green").metric(
        tr("Allocated", "已分配"),
        distributed
    )
    DutyCard(t3, "amber").metric(
        tr("Remaining", "剩余箱数"),
        remaining
    )
    st.progress(
        min(
            1.0,
            distributed / total_cartons
        )
    )
    show_summary(invoices)
    complete = True
    if remaining != 0:
        complete = False
        st.warning(
            tr(
                f"{remaining} cartons left to allocate.",
                f"还有 {remaining} 箱未分配。"
            )
        )
    empty_invoices = [
        i + 1
        for i, items in enumerate(invoices)
        if not items
    ]
    if empty_invoices:
        complete = False
        st.warning(
            tr(
                "Empty invoices — ",
                "空发票："
            )
            + ", ".join(map(str, empty_invoices))
        )
    for group in groups:
        gid = group["id"]
        allocated = sum(
            row[gid] for row in matrix
        )
        if allocated != group["cartons"]:
            complete = False
    if complete:
        all_items = [
            item
            for invoice in invoices
            for item in invoice
        ]
        if totals(all_items) != totals(articles):
            complete = False
            st.error(
                tr(
                    "Totals do not match.",
                    "拆分前后总数不一致。"
                )
            )
    missing_details = []
    for i, partner in enumerate(st.session_state.split_partners):
        fields = missing_invoice_fields(partner)
        if fields:
            missing_details.append(f"- **{invoice_reference(i)}** — " + tr(", ", "、").join(fields))
    if missing_details:
        complete = False
        st.warning(tr("Complete these fields before exporting:", "请补全以下发票信息后再导出：")
                   + "\n\n" + "\n".join(missing_details))
    if complete:
        st.success(
            tr(
                "✅ All items allocated. Cartons, units, weights and value match.",
                "✅ 所有商品已分配，箱数、件数、"
                "重量和货值核对一致。"
            )
        )
    # --------------------------------------------------------
    # NAVIGATION
    # --------------------------------------------------------
    st.divider()
    left, middle, right = st.columns([1, 2, 1])
    if left.button(
        tr(
            "← Back",
            "← 上一步"
        ),
        use_container_width=True
    ):
        st.session_state.step = 2
        st.rerun()
    if right.button(
        tr(
            "Next → Export",
            "下一步 → 导出"
        ),
        type="primary",
        disabled=not complete,
        use_container_width=True
    ):
        if not complete:
            st.stop()
        st.session_state.final_invoices = deepcopy(
            invoices
        )
        st.session_state.final_partners = deepcopy(
            st.session_state.split_partners
        )
        st.session_state.step = 4
        st.rerun()
