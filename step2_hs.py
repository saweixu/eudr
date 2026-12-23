import streamlit as st
import pandas as pd
import re

from decimal import Decimal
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
def load_suggestions(path, modified_time):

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

        if not is_white(hs_cell):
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
def build_index(path, modified_time):

    records = load_suggestions(path, modified_time)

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
    limit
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

            if info.get("controlled") is True:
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


def show_customs(article):

    c1, c2, c3 = st.columns(3)

    c1.metric(

        tr("Customs duty", "进口关税"),

        localize_measure(article.get("Duty")) or "—"

    )

    risk = article.get("Risk", "")

    risk_labels = {

        "TRÈS ÉLEVÉ": tr("🔴 Very high", "🔴 极高"),

        "ÉLEVÉ": tr("🟠 High", "🟠 高"),

        "MOYEN": tr("🟡 Medium", "🟡 中等"),

        "FAIBLE": tr("🟢 Low", "🟢 低")

    }

    c2.metric(

        tr("Inspection risk", "查验等级"),

        risk_labels.get(normalize(risk), risk or "—")

    )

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

    c3.metric(

        tr("Inspection history", "查验记录"),

        control

    )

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

        st.session_state.step2_reasons = {}

    corrected = st.session_state.corrected_articles

    with st.spinner(

        tr(

            "Loading All HS descriptions…",

            "正在加载商品数据库..."

        )

    ):

        index = build_index(

            str(all_hs_file),

            all_hs_file.stat().st_mtime_ns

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

    m1, m2, m3, m4 = st.columns(4)

    m1.metric(

        tr("Items", "商品行数"),

        len(originals)

    )

    m2.metric(

        tr("Edited items", "已修改"),

        modified_count

    )

    m3.metric(

        tr("Original value", "原始货值"),

        f"{original_value:,.2f}"

    )

    m4.metric(

        tr("Updated value", "修改后货值"),

        f"{current_value:,.2f}",

        delta=f"{current_value-original_value:,.2f}",

        delta_color="off"

    )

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

        st.caption(

            tr(

                "Original invoice details",

                "原始发票商品信息"

            )

        )

        original_table = pd.DataFrame([{

            tr("English description", "英文品名"):
                original["Description"],

            tr("Chinese description", "中文品名"):
                original["Chinese"],

            "HS Code":
                original["HS"],

            tr("Material", "材质"):
                original["Material"],

            tr("Cartons", "箱数"):
                original["Cartons"],

            tr("Units", "件数"):
                original["Pieces"],

            tr("Unit price", "单价"):
                float(original["UnitPrice"]),

            tr("Total value", "总货值"):
                float(original["Value"])

        }])

        st.dataframe(

            original_table,

            hide_index=True,

            use_container_width=True

        )

        link = clean(original.get("Link"))

        if link.startswith(("https://", "http://")):

            st.link_button(

                tr(

                    "🔗 View product",

                    "🔗 查看商品链接"

                ),

                link

            )

        show_customs(article)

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

            suggestion_count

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

            return (

                f"{s['Score']:.1f}%  |  "

                f"{s['Description']}  |  "

                f"{s['HS']}  |  "

                f"{s['Material']}  |  "

                f"{tr('Duty', '关税')} {localize_measure(s['Duty']) or '—'}"

            )

        if suggestions:

            selected_suggestion = st.radio(

                tr(

                    "Select a suggestion",

                    "选择推荐商品"

                ),

                options,

                format_func=format_suggestion,

                key=prefix + "_suggestion_" + query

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

            prefix + "_edit_"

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

        v1, v2, v3 = st.columns(3)

        v1.metric(

            tr("Quantity", "数量"),

            article["Pieces"]

        )

        v2.metric(

            tr("Original value", "原始货值"),

            f'{original["Value"]:,.4f}'

        )

        v3.metric(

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

        if new_hs != article["HS"]:

            st.caption(

                tr(

                    "New HS code details",

                    "新海关编码信息"

                )

            )

            show_customs(new_customs)

        # ----------------------------------------------------
        # JUSTIFICATION DES CORRECTIONS
        # ----------------------------------------------------

        changes_sensitive = (

            new_hs != original["HS"]

            or new_price != original["UnitPrice"]

        )

        reason = st.session_state.step2_reasons.get(
            selected, ""
        )

        if changes_sensitive:

            reason = st.text_input(

                tr(

                    "Reason for changing the HS code or value",

                    "修改海关编码或申报价值的依据"

                ),

                value=reason,

                placeholder=tr(

                    "Example — supplier invoice, technical data sheet",

                    "例如：供应商发票、产品技术资料..."

                ),

                key=prefix + "_reason"

            )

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

            st.session_state.step2_reasons.pop(
                selected, None
            )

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

                updated = article.copy()

                updated.update({

                    "Description":
                        clean(new_description),

                    "HS":
                        new_hs,

                    "Material":
                        clean(new_material),

                    "UnitPrice":
                        new_price,

                    "Value":
                        new_value

                })

                updated.update(new_customs)

                corrected[selected] = updated

                st.session_state.step2_reasons[selected] = (
                    reason if changes_sensitive else ""
                )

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

                tr("Reason", "修改依据"):
                    st.session_state.step2_reasons.get(i, "")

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

        use_container_width=True

    ):

        st.session_state.step = 3

        st.rerun()
