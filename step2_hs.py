import streamlit as st
import pandas as pd
import re

import hashlib
from decimal import Decimal, ROUND_HALF_UP
from openpyxl import load_workbook
from openpyxl.styles.colors import COLOR_INDEX
from rapidfuzz import fuzz, process


# ============================================================
# LANGUE
# ============================================================

def tr(en, cn):

    return (
        en
        if st.session_state.get("language", "CN") == "EN"
        else cn
    )


# ============================================================
# FONCTIONS GENERALES
# ============================================================

def clean(value):

    return "" if value is None else str(value).strip()


def normalize(value):

    return " ".join(
        re.findall(r"\w+", clean(value).upper())
    )


def normalize_hs(value):

    code = clean(value)

    code = re.sub(r"\.0+$", "", code)

    code = re.sub(r"[\s.\-]", "", code)

    if code.isdigit() and len(code) == 9:
        code = code.zfill(10)

    return code


# ============================================================
# DETECTION DU FOND BLANC
# ============================================================

def is_white(cell):

    fill = getattr(cell, "fill", None)

    if fill is None:
        return True

    if fill.patternType is None:
        return True

    if fill.patternType != "solid":
        return False

    color = fill.fgColor

    if color.type == "rgb":

        return str(color.rgb)[-6:].upper() == "FFFFFF"

    if color.type == "indexed":

        index = color.indexed

        if (
            isinstance(index, int)
            and 0 <= index < len(COLOR_INDEX)
        ):

            return (
                COLOR_INDEX[index][-6:].upper()
                == "FFFFFF"
            )

    if color.type == "theme":

        return color.theme == 0 and color.tint == 0

    return False


# ============================================================
# CHARGEMENT DES SUGGESTIONS ALL HS
# ============================================================

@st.cache_data(show_spinner=False)
def load_suggestions(path, modified_time, include_checked):

    wb = load_workbook(
        path,
        read_only=True,
        data_only=True
    )

    ws = (
        wb["ALL HS"]
        if "ALL HS" in wb.sheetnames
        else wb.active
    )

    headers = None

    records = set()

    for row in ws.iter_rows():

        if headers is None:

            labels = [
                clean(cell.value).upper()
                for cell in row
            ]

            if (
                "DESCRIPTION EN" in labels
                and "HS CODE" in labels
                and "MATERIAL" in labels
            ):

                headers = {
                    value: i
                    for i, value in enumerate(labels)
                }

            continue

        hs_cell = row[headers["HS CODE"]]

        if not include_checked and not is_white(hs_cell):
            continue

        code = normalize_hs(hs_cell.value)

        description = clean(
            row[headers["DESCRIPTION EN"]].value
        )

        material = clean(
            row[headers["MATERIAL"]].value
        )

        if not description:
            continue

        if not re.fullmatch(r"\d{10}", code):
            continue

        records.add(
            (description, code, material)
        )

    wb.close()

    if headers is None:
        raise ValueError(tr("All HS headers not found", "未找到 All HS 表头"))

    return sorted(records)


# ============================================================
# INDEX DE RECHERCHE
# ============================================================

@st.cache_data(show_spinner=False)
def build_index(path, modified_time, include_checked):

    records = load_suggestions(path, modified_time, include_checked)

    index = {}

    for description, code, material in records:

        key = normalize(description)

        if not key:
            continue

        if key not in index:
            index[key] = []

        index[key].append(
            (description, code, material)
        )

    return index


# ============================================================
# RECHERCHE DES DESCRIPTIONS SIMILAIRES
# ============================================================

def search_suggestions(
    description,
    material,
    index,
    all_db,
    taric_db,
    lookup_hs,
    limit,
    include_checked=False
):

    query = normalize(description)

    material_query = normalize(material)

    if not query:
        return []

    matches = process.extract(

        query,

        index.keys(),

        scorer=fuzz.WRatio,

        limit=100,

        score_cutoff=55
    )

    candidates = []

    for name, description_score, _ in matches:

        for desc, hs, mat in index[name]:

            info = all_db.get(hs, {})

            # Ne pas proposer un HS également marqué jaune
            # dans une autre occurrence de All HS.

            if not include_checked and info.get("controlled") is True:
                continue

            if material_query and normalize(mat):

                material_score = fuzz.token_set_ratio(
                    material_query,
                    normalize(mat)
                )

                score = (
                    description_score * 0.80
                    + material_score * 0.20
                )

            else:

                score = description_score

            customs = lookup_hs(
                hs,
                all_db,
                taric_db
            )

            candidates.append({

                "Description": desc,

                "HS": hs,

                "Material": mat,

                "Score": round(score, 1),

                "Controlled": customs.get("Controlled"),
                "Duty": customs.get("Duty", ""),

                "Risk": customs.get("Risk", ""),

                "Antidumping":
                    customs.get("Antidumping", ""),

                "EUDR": customs.get("EUDR", ""),

                "EUTR": customs.get("EUTR", ""),

                "CBAM": customs.get("CBAM", "")

            })

    candidates.sort(
        key=lambda x: (
            -x["Score"],
            x["Description"],
            x["HS"],
            x["Material"]
        )
    )

    result = []
    seen = set()

    for candidate in candidates:

        key = (

            normalize(candidate["Description"]),

            candidate["HS"],

            normalize(candidate["Material"])

        )

        if key in seen:
            continue

        seen.add(key)

        result.append(candidate)

        if len(result) >= limit:
            break

    return result


# ============================================================
# VERIFIER SI UN ARTICLE A ETE MODIFIE
# ============================================================

def is_modified(original, current):

    fields = [

        "Description",
        "HS",
        "Material",
        "UnitPrice",
        "Value"

    ]

    return any(

        original.get(field) != current.get(field)

        for field in fields

    )


# ============================================================
# ARTICLES A RISQUE
# ============================================================

def is_risky(article):

    return (

        article.get("Controlled") is True

        or not article.get("Valid", True)

        or normalize(article.get("Risk"))
        in {"TRÈS ÉLEVÉ", "ÉLEVÉ"}

        or bool(article.get("Antidumping"))

        or bool(article.get("EUDR"))

        or bool(article.get("EUTR"))

        or bool(article.get("CBAM"))

        or article.get("DutyConflict", False)

    )


# ============================================================
# AFFICHAGE DES INFORMATIONS DOUANIERES
# ============================================================

def localize_measure(value):
    text = clean(value)
    for pattern, en, cn in (
        ("Selon conditions TARIC", "Subject to TARIC conditions", "按 TARIC 条件确定"),
        ("à vérifier", "check required", "待核实"),
        ("dès le", "from", "起始日期："),
        ("Aucune mesure relevée", "No measure found", "未发现相关措施"),
    ):
        text = re.sub(re.escape(pattern), tr(en, cn), text, flags=re.IGNORECASE)
    return text


def rate_number(value):
    m = re.fullmatch(r"(\d+(?:[.,]\d+)?)\s*%", clean(value))
    return Decimal(m[1].replace(",", ".")) if m else None


def step1_rates(originals):
    missing = [x for x in originals if rate_number(x.get("Duty")) is None]
    signature = repr((st.session_state.invoice_id, st.session_state.selected_sheet,
                      [(x["OriginalRows"], x["HS"], x["Duty"], x.get("TaricDuty")) for x in missing]))
    token = hashlib.sha256(signature.encode()).hexdigest()
    return st.session_state.get("manual_duty_rates", {}).get(token, {})


def item_rate(item, original, manual):
    rate = rate_number(item.get("Duty"))
    if rate is None and item["HS"] == original["HS"]:
        value = manual.get(original["Article"])
        if value is not None:
            rate = Decimal(str(value))
    if rate is None and item.get("VerifiedRateHS") == item["HS"]:
        return item.get("VerifiedRate")
    return rate


def line_duty(item, original, manual):
    rate = item_rate(item, original, manual)
    if rate is None:
        return None
    base = Decimal(str(item["UnitPrice"])) * int(item["Pieces"])
    return (base * rate / Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def money(value):
    return "—" if value is None else f"{value:,.2f}"


def duty_summary(rows, originals, manual):
    amounts = [line_duty(x, o, manual) for x, o in zip(rows, originals)]
    missing = [str(i + 1) for i, v in enumerate(amounts) if v is None]
    return sum((v for v in amounts if v is not None), Decimal(0)), missing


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


def metric_panel(column, tone, name):
    return DutyCard(column, tone)


def rate_text(item, original, manual):
    rate = item_rate(item, original, manual)
    return f"{rate:f}%" if rate is not None else "—"


def customs_fields(article, original, manual):
    risk = article.get("Risk", "")

    risk_labels = {

        "TRÈS ÉLEVÉ": tr("🔴 Very high", "🔴 极高"),

        "ÉLEVÉ": tr("🟠 High", "🟠 高"),

        "MOYEN": tr("🟡 Medium", "🟡 中等"),

        "FAIBLE": tr("🟢 Low", "🟢 低")

    }

    controlled = article.get("Controlled")

    if controlled is True:

        control = tr(
            "🟡 Previously inspected",
            "🟡 已查验"
        )

    elif controlled is False:

        control = tr(
            "🟢 Never inspected",
            "🟢 从未查验"
        )

    else:

        control = tr(
            "⚪ Unknown",
            "⚪ 未知"
        )

    return {
        tr("Duty rate", "税率"): rate_text(article, original, manual),
        tr("Item duty", "本项关税"): money(line_duty(article, original, manual)),
        tr("Inspection risk", "查验等级"): risk_labels.get(normalize(risk), risk or "—"),
        tr("Inspection history", "查验记录"): control,
    }


def show_customs(article, original, manual, section="current"):
    if section == "preview":
        st.dataframe(pd.DataFrame([customs_fields(article, original, manual)]),
                     hide_index=True, use_container_width=True)
    if item_rate(article, original, manual) is None and article.get("Duty"):
        st.text(tr("Reference duty", "参考税率") + " · " + localize_measure(article["Duty"]))
    alerts = []

    for field in [

        "Antidumping",
        "EUDR",
        "EUTR",
        "CBAM"

    ]:

        value = article.get(field)

        if value:

            label = (
                tr("Anti-dumping", "反倾销")
                if field == "Antidumping"
                else field
            )

            alerts.append(f"{label} · {localize_measure(value)}")

    if not article.get("Valid", True):

        alerts.append(tr("Invalid HS code", "无效海关编码"))

    if article.get("DutyConflict"):

        alerts.append(

            tr(
                "Duty rates differ between sources",
                "两个数据库的关税不一致"
            )

        )

    if alerts:

        st.warning(" | ".join(alerts))


# ============================================================
# INTERFACE PRINCIPALE
# ============================================================

def render_step2(

    all_hs_file,

    all_db,

    taric_db,

    lookup_hs

):


    st.header(

        tr(

            "🔍 Review and edit items",

            "🔍 商品审核与修改"

        )

    )

    if not st.session_state.get("articles"):

        st.warning(
            tr(
                "No invoice available.",
                "暂无发票。"
            )
        )

        if st.button(tr("← Back", "← 上一步")):

            st.session_state.step = 1

            st.rerun()

        st.stop()

    originals = st.session_state.articles

    session_id = (

        st.session_state.invoice_id,

        st.session_state.selected_sheet

    )

    if (

        st.session_state.get("step2_session")

        != session_id

    ):

        st.session_state.step2_session = session_id

        st.session_state.corrected_articles = [

            item.copy() for item in originals

        ]

        st.session_state.step2_position = 0

        st.session_state.step2_revision = 0


    corrected = st.session_state.corrected_articles

    manual_rates = step1_rates(originals)
    preview_rows = list(corrected)
    dirty = False
    scope = st.session_state.invoice_id + "_" + st.session_state.selected_sheet
    settings = st.session_state.setdefault("limits_by_invoice", {}).setdefault(
        scope, {"enabled": False, "limit": 3000.0, "include": False}
    )

    # --------------------------------------------------------
    # RESUME
    # --------------------------------------------------------

    modified_count = sum(

        is_modified(a, b)

        for a, b in zip(originals, corrected)

    )

    original_value = sum(
        x["Value"] for x in originals
    )

    current_value = sum(
        x["Value"] for x in corrected
    )

    m1, m2, m3, m4, duty_left, duty_right = st.columns([1, 1, 1.4, 1.5, 1.4, 1.7])

    metric_panel(m1, "blue", "m1").metric(

        tr("Items", "商品行数"),

        len(originals)

    )

    metric_panel(m2, "violet", "m2").metric(

        tr("Edited items", "已修改"),

        modified_count

    )

    metric_panel(m3, "blue", "m3").metric(

        tr("Original value", "原始货值"),

        f"{original_value:,.2f}"

    )

    metric_panel(m4, "teal", "m4").metric(

        tr("Updated value", "修改后货值"),

        f"{current_value:,.2f}",

        delta=f"{current_value-original_value:,.2f}",

        delta_color="off"

    )

    og_total, og_missing = duty_summary(originals, originals, manual_rates)
    saved_total, saved_missing = duty_summary(corrected, originals, manual_rates)
    partial = tr(" (partial)", "（部分）")
    metric_panel(duty_left, "amber", "duty_left").metric(tr("Original duty", "原始关税") + (partial if og_missing else ""), money(og_total))
    total_box = metric_panel(duty_right, "green", "duty_right")
    settings["enabled"] = st.toggle(
        tr("Limit estimated duty", "启用关税上限"), value=settings["enabled"], key="cap_on_" + scope)
    if settings["enabled"]:
        settings["limit"] = st.number_input(
            tr("Maximum duty in invoice currency", "关税上限（发票币种）"),
            min_value=0.0, value=settings["limit"], step=0.01, format="%.2f", key="cap_value_" + scope)
    limit = Decimal(str(settings["limit"]))
    status_box = st.empty()
    st.caption(tr("All items, before VAT and anti-dumping duties. Edits are previewed until saved.",
                  "按全部商品计算，不含增值税及反倾销税。保存前显示修改预览。"))
    include_checked = st.checkbox(
        tr("Include previously inspected HS codes in suggestions", "推荐中包含已查验的海关编码"),
        value=settings["include"], key="s2_include_" + scope)
    settings["include"] = include_checked
    index = build_index(str(all_hs_file), all_hs_file.stat().st_mtime_ns, include_checked)
    st.divider()

    # --------------------------------------------------------
    # FILTRES
    # --------------------------------------------------------

    f1, f2, f3 = st.columns([1, 1.5, 2])

    with f1:

        suggestion_count = st.selectbox(

            tr(

                "Number of suggestions",

                "推荐数量"

            ),

            [3, 5, 7, 9],

            index=1,

            key="step2_suggestion_count"

        )

    with f2:

        filter_options = [

            tr("All items", "全部商品"),

            tr("Items at risk", "风险商品"),

            tr("Previously inspected", "已查验"),

            tr("Invalid HS codes", "无效编码"),

            tr("Edited items", "已修改"),

            tr("Unedited items", "未修改")

        ]

        filter_choice = st.selectbox(

            tr("Filter", "筛选"),

            range(len(filter_options)),

            format_func=lambda i: filter_options[i],

            key="step2_filter"

        )

    with f3:

        search = st.text_input(

            tr(

                "Find an item",

                "搜索商品"

            ),

            placeholder=tr(

                "HS code, description, material…",

                "编码、品名、材质..."

            ),

            key="step2_search"

        )

    positions = []

    for i, item in enumerate(corrected):

        modified = is_modified(originals[i], item)

        if filter_choice == 1 and not is_risky(item):
            continue

        if filter_choice == 2 and item.get("Controlled") is not True:
            continue

        if filter_choice == 3 and item.get("Valid", True):
            continue

        if filter_choice == 4 and not modified:
            continue

        if filter_choice == 5 and modified:
            continue

        searchable = normalize(

            " ".join([

                clean(item.get("Description")),

                clean(item.get("Chinese")),

                clean(item.get("HS")),

                clean(item.get("Material")),

                clean(item.get("Mark"))

            ])

        )

        if search and normalize(search) not in searchable:
            continue

        positions.append(i)

    # --------------------------------------------------------
    # SELECTION ARTICLE
    # --------------------------------------------------------

    if positions:

        current_position = (
            st.session_state.step2_position
        )

        if current_position not in positions:
            current_position = positions[0]

        def article_label(i):

            item = corrected[i]

            symbol = ""

            if is_modified(originals[i], item):
                symbol = "✏️ "

            elif is_risky(item):
                symbol = "⚠️ "

            # Informations principales

            label = (

                f"{symbol}{i+1} — "

                f"{item['Description']} | "

                f"{item['HS']} | "

                f"{item['Chinese']}"

            )

            label += " | " + tr("Duty", "关税") + " " + rate_text(item, originals[i], manual_rates)
            label += " · " + money(line_duty(item, originals[i], manual_rates))

            # Mesures douanières

            alerts = []

            if item.get("EUDR"):

                alerts.append("🌳 EUDR")

            if item.get("CBAM"):

                alerts.append("🏭 CBAM")

            if item.get("Antidumping"):

                alerts.append(
                    tr("🔴 ANTI-DUMPING", "🔴 反倾销")
                )

            # Ajouter uniquement les mesures concernées

            if alerts:

                label += " | " + " | ".join(alerts)

            return label

        selected = st.selectbox(

            tr("Select an item", "选择商品"),

            positions,

            index=positions.index(current_position),

            format_func=article_label,

            key=(
                f"article_selector_"
                f"{st.session_state.step2_revision}"
            )

        )

        st.session_state.step2_position = selected

        original = originals[selected]

        article = corrected[selected]

        revision = st.session_state.step2_revision

        prefix = (

            f"s2_{st.session_state.invoice_id}_"

            f"{selected}_{revision}"

        )

        st.progress(

            (positions.index(selected) + 1)

            / len(positions)

        )

        st.subheader(

            tr(

                f"Item {selected+1} — {article['Description']}",

                f"商品 {selected+1} — {article['Description']}"

            )

        )

        # ----------------------------------------------------
        # INFORMATIONS ORIGINALES
        # ----------------------------------------------------

        def detail_row(row, version):
            return {
                tr("Version", "版本"): version,
                tr("English description", "英文品名"): row["Description"],
                tr("Chinese description", "中文品名"): row["Chinese"],
                "HS Code": row["HS"],
                tr("Material", "材质"): row["Material"],
                tr("Cartons", "箱数"): row["Cartons"],
                tr("Units", "件数"): row["Pieces"],
                tr("Unit price", "单价"): float(row["UnitPrice"]),
                tr("Total value", "总货值"): float(row["Value"]),
                **customs_fields(row, original, manual_rates),
            }

        details = [detail_row(original, tr("Original", "原始"))]
        saved_row = detail_row(article, tr("Original", "原始"))
        if saved_row != details[0]:
            saved_row[tr("Version", "版本")] = tr("Saved", "已保存")
            details.append(saved_row)
        st.dataframe(pd.DataFrame(details), hide_index=True, use_container_width=True)

        link = clean(original.get("Link"))

        if link.startswith(("https://", "http://")):

            st.link_button(

                tr(

                    "🔗 View product",

                    "🔗 查看商品链接"

                ),

                link

            )

        show_customs(article, original, manual_rates)

        # ----------------------------------------------------
        # SUGGESTIONS
        # ----------------------------------------------------

        st.subheader(

            tr(

                "💡 All HS suggestions",

                "💡 商品数据库推荐"

            )

        )

        query = st.text_input(

            tr(

                "Search description",

                "搜索英文品名"

            ),

            value=article["Description"],

            key=prefix + "_query"

        )

        suggestions = search_suggestions(

            query,

            article["Material"],

            index,

            all_db,

            taric_db,

            lookup_hs,

            suggestion_count, include_checked

        )

        options = [None] + list(
            range(len(suggestions))
        )

        def format_suggestion(i):

            if i is None:

                return tr(

                    "Keep current details",

                    "保留当前商品信息"

                )

            s = suggestions[i]
            tags = []
            if s.get("EUDR"):
                tags.append("🌳 EUDR")
            if s.get("Antidumping"):
                tags.append(tr("🔴 Anti-dumping", "🔴 反倾销"))
            if s.get("CBAM"):
                tags.append("🏭 CBAM")
            if s.get("Controlled") is True:
                tags.append(tr("🟡 Previously inspected", "🟡 已查验"))
            suffix = "".join(" | " + text for text in tags)

            return (

                f"{s['Score']:.1f}%  |  "

                f"{s['Description']}  |  "

                f"{s['HS']}  |  "

                f"{s['Material']}  |  "

                f"{tr('Duty', '关税')} {localize_measure(s['Duty']) or '—'}{suffix}"

            )

        if suggestions:

            selected_suggestion = st.radio(

                tr(

                    "Select a suggestion",

                    "选择推荐商品"

                ),

                options,

                format_func=format_suggestion,

                key=prefix + f"_suggestion_{include_checked}_{suggestion_count}_" + query

            )

        else:

            selected_suggestion = None

            st.info(

                tr(

                    "No close matches found.",

                    "未找到足够相似的商品。"

                )

            )

        st.caption(

            tr(

                "Suggestions use text similarity. Verify the actual function, material and product characteristics.",

                "推荐仅基于文字相似度，请核实商品的实际用途、"
                "材质及产品特征。"

            )

        )

        # ----------------------------------------------------
        # MODIFICATION
        # ----------------------------------------------------

        st.subheader(

            tr(

                "✏️ Edit item",

                "✏️ 修改商品信息"

            )

        )

        if selected_suggestion is not None:

            suggestion = suggestions[selected_suggestion]

            default_description = suggestion["Description"]

            default_hs = suggestion["HS"]

            default_material = (

                suggestion["Material"]

                or article["Material"]

            )

        else:

            default_description = article["Description"]

            default_hs = article["HS"]

            default_material = article["Material"]

        edit_key = (

            prefix + f"_edit_{include_checked}_{suggestion_count}_"

            + str(selected_suggestion)

            + "_" + query

        )

        c1, c2 = st.columns(2)

        with c1:

            new_description = st.text_input(

                tr("English description", "英文品名"),

                value=default_description,

                key=edit_key + "_description"

            )

            new_material = st.text_input(

                tr("Material", "材质"),

                value=default_material,

                key=edit_key + "_material"

            )

        with c2:

            new_hs = st.text_input(

                "HS Code",

                value=default_hs,

                key=edit_key + "_hs"

            )

            new_price_text = st.text_input(

                tr(

                    "Unit customs value",

                    "申报单价"

                ),

                value=format(article["UnitPrice"], "f"),

                key=prefix + "_price"

            )

        # ----------------------------------------------------
        # RECALCUL VALEUR
        # ----------------------------------------------------

        valid_price = True

        try:

            new_price = Decimal(

                new_price_text.strip().replace(",", ".")

            )

            if not new_price.is_finite() or new_price < 0:
                raise ValueError()

        except Exception:

            valid_price = False

            new_price = article["UnitPrice"]

            st.error(

                tr(

                    "Invalid unit price.",

                    "单价格式错误。"

                )

            )

        if new_price == original["UnitPrice"]:

            new_value = original["Value"]

        elif new_price == article["UnitPrice"]:

            new_value = article["Value"]

        else:

            new_value = (

                new_price * Decimal(article["Pieces"])

            )

        v1, v2, v3, old_box, new_box = st.columns([1, 1.5, 1.5, 1.5, 1.5])

        metric_panel(v1, "blue", "v1").metric(

            tr("Quantity", "数量"),

            article["Pieces"]

        )

        metric_panel(v2, "blue", "v2").metric(

            tr("Original value", "原始货值"),

            f'{original["Value"]:,.4f}'

        )

        metric_panel(v3, "teal", "v3").metric(

            tr("Updated value", "新申报货值"),

            f"{new_value:,.4f}",

            delta=f'{new_value-original["Value"]:,.4f}',

            delta_color="off"

        )

        new_hs = normalize_hs(new_hs)

        new_customs = lookup_hs(

            new_hs,

            all_db,

            taric_db

        )

        preview = article.copy()
        preview.update(new_customs)
        preview.update(HS=new_hs, UnitPrice=new_price, Value=new_value,
                       Description=clean(new_description), Material=clean(new_material))
        if new_hs != article["HS"]:
            preview.pop("VerifiedRate", None)
            preview.pop("VerifiedRateHS", None)
        if (rate_number(preview.get("Duty")) is None
                and not (new_hs == original["HS"] and original["Article"] in manual_rates)
                and re.fullmatch(r"\d{10}", new_hs)):
            prior_rate = preview.get("VerifiedRate")
            verified = st.number_input(
                tr("Verified effective rate (%) — leave blank if unknown", "已核实的实际税率 (%)，未知请留空"),
                value=float(prior_rate) if prior_rate is not None else None,
                min_value=0.0, step=0.0001, format="%.4f", key=prefix + "_verified_" + new_hs)
            preview["VerifiedRate"] = Decimal(str(verified)) if verified is not None else None
            preview["VerifiedRateHS"] = new_hs
        preview_rows[selected] = preview
        dirty = (not valid_price or is_modified(article, preview)
                 or preview.get("VerifiedRate") != article.get("VerifiedRate"))
        before = line_duty(original, original, manual_rates)
        after = line_duty(preview, original, manual_rates) if valid_price else None
        metric_panel(old_box, "amber", "old_box").metric(tr("Original item duty", "原始商品关税"), money(before))
        metric_panel(new_box, "green", "new_box").metric(tr("Updated item duty", "修改后商品关税"), money(after),
                       delta=f"{after-before:+,.2f}" if before is not None and after is not None else None,
                       delta_color="off")

        if new_hs != article["HS"]:

            st.caption(

                tr(

                    "New HS code details",

                    "新海关编码信息"

                )

            )

            show_customs(preview, original, manual_rates, "preview")

        # ----------------------------------------------------
        # BOUTONS
        # ----------------------------------------------------

        b1, b2, b3 = st.columns(3)

        restore = b1.button(

            tr(

                "↩️ Restore original",

                "↩️ 恢复原始数据"

            ),

            use_container_width=True

        )

        save = b2.button(

            tr(

                "💾 Save",

                "💾 保存修改"

            ),

            use_container_width=True

        )

        save_next = b3.button(

            tr(

                "Save and next →",

                "保存并查看下一条 →"

            ),

            type="primary",

            use_container_width=True

        )

        if restore:

            corrected[selected] = original.copy()



            st.session_state.step2_revision += 1

            st.rerun()

        if save or save_next:

            if not clean(new_description):

                st.error(

                    tr(

                        "Enter a description.",

                        "请输入英文品名。"

                    )

                )

            elif not re.fullmatch(r"\d{10}", new_hs):

                st.error(

                    tr(

                        "The HS code must have 10 digits.",

                        "海关编码必须为10位数字。"

                    )

                )

            elif not valid_price:

                st.error(

                    tr(

                        "Check the unit value.",

                        "请检查申报单价。"

                    )

                )


            else:

                corrected[selected] = preview.copy()



                st.session_state.corrected_articles = (
                    corrected
                )

                if save_next:

                    position = positions.index(selected)

                    if position + 1 < len(positions):

                        st.session_state.step2_position = (
                            positions[position + 1]
                        )

                st.session_state.step2_revision += 1

                st.toast(

                    tr(

                        "✅ Item saved",

                        "✅ 商品已保存"

                    )

                )

                st.rerun()

    else:

        st.info(

            tr(

                "No items match this filter.",

                "没有符合筛选条件的商品。"

            )

        )

    # --------------------------------------------------------
    # HISTORIQUE DES MODIFICATIONS
    # --------------------------------------------------------

    st.divider()

    with st.expander(

        tr(

            "📋 Edit summary",

            "📋 修改记录"

        )

    ):

        changes = []

        for i, (a, b) in enumerate(

            zip(originals, corrected)

        ):

            if not is_modified(a, b):
                continue

            changes.append({

                tr("Item", "序号"): i + 1,

                tr("Original description", "原品名"):
                    a["Description"],

                tr("New description", "新品名"):
                    b["Description"],

                tr("Original HS code", "原编码"):
                    a["HS"],

                tr("New HS code", "新编码"):
                    b["HS"],

                tr("Original material", "原材质"):
                    a["Material"],

                tr("New material", "新材质"):
                    b["Material"],

                tr("Previous value", "原货值"):
                    float(a["Value"]),

                tr("Updated value", "新货值"):
                    float(b["Value"]),
                tr("Original rate", "原税率"): rate_text(a, a, manual_rates),
                tr("New rate", "新税率"): rate_text(b, a, manual_rates),
                tr("Original duty", "原关税"): money(line_duty(a, a, manual_rates)),
                tr("New duty", "新关税"): money(line_duty(b, a, manual_rates)),



            })

        if changes:

            st.dataframe(

                pd.DataFrame(changes),

                hide_index=True,

                use_container_width=True

            )

        else:

            st.info(

                tr(

                    "No saved changes.",

                    "暂无修改记录。"

                )

            )

    # --------------------------------------------------------
    # NAVIGATION
    # --------------------------------------------------------

    st.caption(

        tr(

            "Save changes before switching items or steps.",

            "切换商品或进入下一步前，请先保存修改。"

        )

    )

    total, missing = duty_summary(preview_rows, originals, manual_rates)
    title = tr("Updated duty", "修改后关税")
    if dirty:
        title += tr(" · Preview", " · 预览")
    total_box.metric(title + (partial if missing else ""), money(total),
                     delta=f"{total-og_total:+,.2f}" if not missing and not og_missing else None,
                     delta_color="off")
    blocked = False
    if settings["enabled"]:
        blocked = bool(missing or saved_missing or total > limit or saved_total > limit or dirty)
        if missing:
            status_box.warning(tr("Missing duty rates for items ", "以下商品缺少税率：") + ", ".join(missing))
        elif total > limit:
            status_box.error(tr(f"Over the duty limit by {total-limit:,.2f}. Step 3 is locked.",
                                f"预估关税超出上限 {total-limit:,.2f}，无法进入第三步。"))
        elif dirty:
            status_box.warning(tr("Save the current edit before continuing.", "请先保存当前修改。"))
        elif not blocked:
            status_box.success(tr(f"Within limit · remaining {limit-total:,.2f}",
                                  f"未超过上限，剩余额度 {limit-total:,.2f}"))
        if blocked:
            st.warning(tr("Step 3 is locked. Check the duty summary and save your changes.",
                          "第三步已锁定，请检查关税汇总并保存修改。"))
    elif missing:
        status_box.info(tr("Partial total. Missing rates for items ", "仅统计已知关税，以下商品缺少税率：") + ", ".join(missing))

    left, middle, right = st.columns([1, 2, 1])

    if left.button(

        tr("← Back", "← 上一步"),

        use_container_width=True

    ):

        st.session_state.step = 1

        st.rerun()

    if right.button(

        tr(

            "Next → Split invoices",

            "下一步 → 发票拆分"

        ),

        type="primary",

        use_container_width=True,
        disabled=blocked

    ) and not blocked:

        st.session_state.step = 3

        st.rerun()
