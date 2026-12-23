import streamlit as st
import pandas as pd
import re
import hashlib

from pathlib import Path
from openpyxl.styles import Font
from io import BytesIO
from decimal import Decimal, ROUND_HALF_UP
from openpyxl import load_workbook
from openpyxl.styles.colors import COLOR_INDEX
from step2_hs import render_step2
from step3_split import render_step3
from step4_export import render_step4

# ============================================================
# CONFIGURATION
# ============================================================

st.set_page_config(
    page_title="Customs Invoice Manager — SaW-X",
    page_icon="📦",
    layout="wide"
)

ROOT = Path(__file__).resolve().parent

ALL_HS_FILE = ROOT / "All_HS_2026_COMPLET.xlsx"

TARIC_FILE = ROOT / "TARIC_2026_Chine_EUDR_EUTR_CBAM.xlsx"


# ============================================================
# LANGUE
# ============================================================

if st.session_state.get("language") not in ("EN", "CN"):
    st.session_state.language = "CN"
st.session_state.setdefault("step", 1)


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
    return en if st.session_state.language == "EN" else cn


def scroll_on_navigation():
    screen = "home" if st.session_state.get("show_home", True) else str(st.session_state.step)
    if st.session_state.get("_last_screen") == screen:
        return
    st.session_state["_last_screen"] = screen
    import streamlit.components.v1 as components
    components.html("""
    <script>
    (() => {
        const w = window.parent;
        function topOfPage() {
            const d = w.document;
            const main = d.querySelector('[data-testid="stMain"]') ||
                         d.querySelector('section.main') || d.scrollingElement;
            if (main) main.scrollTop = 0;
            w.scrollTo(0, 0);
        }
        try {
            topOfPage();
            w.requestAnimationFrame(topOfPage);
            w.setTimeout(topOfPage, 120);
        } catch (e) { console.warn("Scroll unavailable", e); }
    })();
    </script>
    """, height=0, scrolling=False)


scroll_on_navigation()


def open_invoices():
    st.session_state.show_home = False


def open_home():
    st.session_state.show_home = True


def switch_language():
    st.session_state.language = (
        "EN" if st.session_state.get("language", "CN") == "CN" else "CN"
    )


def render_home():
    cn = st.session_state.get("language", "CN") == "CN"
    st.markdown("""
    <style>
    .block-container, [data-testid="stMainBlockContainer"] {
        max-width: 1190px; padding-top: 5rem !important;
    }
    .saw-brand {font-size:21px; font-weight:800; letter-spacing:1px;
        padding-top:5px;}
    .saw-brand span {color:#139b91;}
    .saw-heading {text-align:center; margin:clamp(38px,9vh,112px) 0 42px;}
    .saw-heading h1 {font-size:clamp(30px,4vw,48px); line-height:1.3;
        padding:0; font-weight:750; letter-spacing:.03em;}
    .saw-heading p {opacity:.72; margin:12px 0 0; font-size:16px;}
    .st-key-saw_create button, .st-key-saw_exporter button,
    .st-key-saw_importer button {
        min-height:235px; border-radius:22px; padding:24px 12px;
        border:1px solid #d5e0ec; background:#f3f6fa; color:#30435c;
        opacity:1 !important; box-shadow:0 6px 20px #132f5009;
    }
    .st-key-saw_create button {
        color:white; background:linear-gradient(135deg,#123759,#086b72);
        border-color:transparent; transition:transform .18s,box-shadow .18s;
    }
    .st-key-saw_create button:hover {
        color:white; transform:translateY(-3px); box-shadow:0 12px 26px #12586233;
    }
    .st-key-saw_create button p, .st-key-saw_exporter button p,
    .st-key-saw_importer button p {font-size:15px; line-height:1.65; color:inherit;}
    .st-key-saw_create strong, .st-key-saw_exporter strong,
    .st-key-saw_importer strong {font-size:clamp(19px,1.8vw,25px);}
    .st-key-saw_create button span[data-testid="stIconMaterial"],
    .st-key-saw_exporter button span[data-testid="stIconMaterial"],
    .st-key-saw_importer button span[data-testid="stIconMaterial"] {font-size:38px;}
    @media(max-width: 700px) {
        .saw-heading {margin:24px 0;}
        .st-key-saw_create button, .st-key-saw_exporter button,
        .st-key-saw_importer button {min-height:145px; padding:14px;}
    }
    </style>
    """, unsafe_allow_html=True)
    brand, lang = st.columns([4, 1])
    brand.markdown('<div class="saw-brand">SaW<span>-X</span></div>', unsafe_allow_html=True)
    lang.button("English" if cn else "中文", key="saw_lang",
                on_click=switch_language, use_container_width=True)
    title = "发票制作系统" if cn else "Invoice Creation System"
    subtitle = "请选择要办理的业务" if cn else "Choose a task to get started"
    st.markdown(f'<div class="saw-heading"><h1>{title}</h1><p>{subtitle}</p></div>',
                unsafe_allow_html=True)
    cards = [
        ("saw_create", "description", "制作发票", "Create Invoices"),
        ("saw_exporter", "outbox", "出口商登记", "Exporter Registration"),
        ("saw_importer", "move_to_inbox", "进口商登记", "Importer Registration"),
    ]
    for col, (key, icon, zh, en) in zip(st.columns(3, gap="medium"), cards):
        active = key == "saw_create"
        note = ("进入系统 →" if cn else "Open →") if active else (
            "即将开放" if cn else "Coming soon"
        )
        label = f":material/{icon}:  \n**{zh if cn else en}**  \n{note}"
        col.button(label, key=key, disabled=not active, use_container_width=True,
                   on_click=open_invoices if active else None)


if st.session_state.get("show_home", True):
    render_home()
    st.stop()


# DESIGN
# ============================================================

st.markdown("""
<style>

.block-container, [data-testid="stMainBlockContainer"] {
    padding-top: 5rem !important;
    padding-bottom: 3rem;
}

[data-testid="stMetric"] {
    border: 1px solid #DCE4EF;
    border-radius: 12px;
    padding: 16px;
}

[data-testid="stMetricValue"] {
    font-size: 25px;
    font-weight: 650;
}

.stButton button {
    border-radius: 8px;
    font-weight: 600;
}

</style>
""", unsafe_allow_html=True)


# ============================================================
# FONCTIONS GENERALES
# ============================================================

def clean(value):

    if value is None:
        return ""

    return str(value).strip()


def normalize(value):

    return " ".join(clean(value).split()).casefold()


def normalize_header(value):

    return " ".join(clean(value).upper().split())


def normalize_hs(value):

    code = clean(value)

    code = re.sub(r"\.0+$", "", code)

    code = re.sub(r"[\s.\-]", "", code)

    if code.isdigit() and len(code) == 9:
        code = code.zfill(10)

    return code


def number(value):

    if value is None or clean(value) == "":
        raise ValueError(tr("Missing number", "缺少数值"))

    value = clean(value).replace(" ", "").replace(",", ".")

    result = Decimal(value)

    if not result.is_finite() or result < 0:
        raise ValueError(tr("Invalid number", "数值无效"))

    return result


def display_value(cell):

    if cell is None or cell.value is None:
        return ""

    value = cell.value

    if isinstance(value, (float, int)):

        if "%" in str(cell.number_format):

            result = f"{value * 100:.6f}".rstrip("0").rstrip(".")

            return result + "%"

    return clean(value)


def has_measure(value):

    value = normalize(value)

    return value not in {
        "", "-", "/", "non", "no", "false",
        "0", "0%", "0.00%", "n/a", "néant",
        "aucune mesure relevée", "否"
    }


# ============================================================
# DETECTION DU FOND JAUNE EXCEL
# ============================================================

def is_yellow(cell):

    if cell is None:
        return False

    fill = getattr(cell, "fill", None)

    if fill is None or fill.patternType != "solid":
        return False

    color = fill.fgColor

    rgb = ""

    if color.type == "rgb":
        rgb = str(color.rgb)[-6:].upper()

    elif color.type == "indexed":

        index = color.indexed

        if isinstance(index, int) and 0 <= index < len(COLOR_INDEX):
            rgb = COLOR_INDEX[index][-6:].upper()

    yellow_colors = {
        "FFFF00",
        "FFFF99",
        "FFFFCC",
        "FFF2CC",
        "FFEB9C",
        "FFF200",
        "FFFF66",
        "FFFF33"
    }

    return rgb in yellow_colors


# ============================================================
# NIVEAU DE CONTROLE
# ============================================================

def risk_priority(value):

    return {
        "très élevé": 4,
        "élevé": 3,
        "moyen": 2,
        "faible": 1
    }.get(normalize(value), 0)


def display_risk(value):

    levels = {
        "très élevé": tr("🔴 Very high", "🔴 极高"),
        "élevé": tr("🟠 High", "🟠 高"),
        "moyen": tr("🟡 Medium", "🟡 中等"),
        "faible": tr("🟢 Low", "🟢 低")
    }

    return levels.get(
        normalize(value),
        value or "—"
    )


# ============================================================
# LECTURE DES BASES EXCEL
# ============================================================

def find_header(ws, required):

    for row_number, row in enumerate(
        ws.iter_rows(min_row=1, max_row=30),
        start=1
    ):

        headers = {
            normalize_header(cell.value): i
            for i, cell in enumerate(row)
            if cell.value is not None
        }

        if required in headers:
            return row_number, headers

    raise ValueError(
        f"Header not found: {required} / {ws.title}"
    )


def get_cell(row, headers, name):

    index = headers.get(name)

    if index is None or index >= len(row):
        return None

    return row[index]


def add_unique(current, value):

    if not value:
        return current

    if not current:
        return value

    if value in current.split(" | "):
        return current

    return current + " | " + value


@st.cache_data(show_spinner=False)
def load_databases(all_path, taric_path, all_time, taric_time):

    all_db = {}
    taric_db = {}

    # --------------------------------------------------------
    # ALL HS
    # --------------------------------------------------------

    wb = load_workbook(
        all_path,
        read_only=True,
        data_only=True
    )

    ws = wb["ALL HS"] if "ALL HS" in wb.sheetnames else wb.active

    header_row, headers = find_header(ws, "HS CODE")

    for row in ws.iter_rows(min_row=header_row + 1):

        hs_cell = get_cell(row, headers, "HS CODE")

        if hs_cell is None:
            continue

        code = normalize_hs(hs_cell.value)

        if not code:
            continue

        def get(name):
            return display_value(get_cell(row, headers, name))

        risk = get("NIVEAU DE RISQUE")

        controlled = is_yellow(hs_cell)

        if code not in all_db:

            all_db[code] = {
                "controlled": False,
                "risk": "",
                "duty": "",
                "ad": "",
                "eudr": "",
                "eutr": "",
                "cbam": "",
                "status": ""
            }

        entry = all_db[code]

        # Si au moins une occurrence du HS est jaune

        entry["controlled"] = (
            entry["controlled"] or controlled
        )

        # Conserver le niveau de contrôle maximal

        if risk_priority(risk) > risk_priority(entry["risk"]):
            entry["risk"] = risk

        elif not entry["risk"]:
            entry["risk"] = risk

        fields = {
            "duty": "DUTY CN",
            "ad": "ANTIDUMPING CN",
            "eudr": "EUDR",
            "eutr": "ANCIEN EUTR",
            "cbam": "CBAM",
            "status": "STATUT TARIC"
        }

        for key, label in fields.items():

            entry[key] = add_unique(
                entry[key],
                get(label)
            )

    wb.close()

    # --------------------------------------------------------
    # TARIC
    # --------------------------------------------------------

    wb = load_workbook(
        taric_path,
        read_only=True,
        data_only=True
    )

    ws = (
        wb["Origine Chine"]
        if "Origine Chine" in wb.sheetnames
        else wb.active
    )

    header_row, headers = find_header(ws, "CODE TARIC")

    for row in ws.iter_rows(min_row=header_row + 1):

        code_cell = get_cell(row, headers, "CODE TARIC")

        if code_cell is None:
            continue

        code = normalize_hs(code_cell.value)

        if not code:
            continue

        def get(name):
            return display_value(get_cell(row, headers, name))

        if code not in taric_db:

            taric_db[code] = {
                "duty": "",
                "ad": "",
                "eudr": "",
                "eutr": "",
                "cbam": "",
                "measure": "",
                "duty_source": ""
            }

        fields = {
            "duty": "DROIT DE BASE CN",
            "ad": "ANTIDUMPING CN",
            "eudr": "EUDR",
            "eutr": "ANCIEN EUTR",
            "cbam": "CBAM (MACF)",
            "measure": "TYPE DE MESURE",
            "duty_source": "SOURCE DU DROIT DE BASE"
        }

        for key, label in fields.items():

            taric_db[code][key] = add_unique(
                taric_db[code][key],
                get(label)
            )

    wb.close()

    if not all_db or not taric_db:
        raise ValueError(tr("Empty database", "数据库为空"))

    return all_db, taric_db


# ============================================================
# RECHERCHE DU HS
# ============================================================

def simple_percent(value):
    match = re.fullmatch(r"(\d+(?:[.,]\d+)?)\s*%", clean(value))
    return Decimal(match[1].replace(",", ".")) if match else None


def lookup_hs(code, all_db, taric_db):

    a = all_db.get(code, {})
    t = taric_db.get(code, {})

    if code in all_db:
        source = "ALL HS"

    elif code in taric_db:
        source = "TARIC"

    else:
        source = "HS CODE NO VALID"

    valid = (
        bool(re.fullmatch(r"\d{10}", code))
        and (code in all_db or code in taric_db)
    )

    if not valid:
        source = "HS CODE NO VALID"

    # Prefer the All HS rate, including an explicit zero.
    duty = clean(a.get("duty"))
    from_all = duty not in ("", "-", "—", "/", "N/A")
    if not from_all:
        duty = clean(t.get("duty"))
    if re.fullmatch(r"0(?:[.,]0+)?", duty):
        duty = "0%"

    def measure(key):

        first = a.get(key, "")
        second = t.get(key, "")

        if has_measure(first):
            return first

        if has_measure(second):
            return second

        return ""

    return {
        "Valid": valid,
        "Source": source,
        "Duty": duty,
        "Controlled": a.get("controlled", None),
        "Risk": a.get("risk", ""),
        "Antidumping": measure("ad"),
        "EUDR": measure("eudr"),
        "EUTR": measure("eutr"),
        "CBAM": measure("cbam"),
        "Measure": t.get("measure", ""),
        "TaricStatus": a.get("status", ""),
        "DutySource": "ALL HS" if from_all else t.get("duty_source", ""),
        "DutyConflict": False,
        "TaricDuty": "" if from_all else duty
    }


# ============================================================
# EXTRACTION FACTURE OG
# ============================================================

def extract_invoice(raw, sheet_name):

    wb = load_workbook(
        BytesIO(raw),
        data_only=True
    )

    ws = wb[sheet_name]

    articles = []
    errors = []

    previous_group = None
    original_totals = None

    for row in ws.iter_rows(
        min_row=20,
        max_col=13
    ):

        row_number = row[0].row

        values = [cell.value for cell in row]

        description = clean(values[1])

        if normalize(description) in {
            "sum", "total", "grand total"
        }:

            original_totals = values[7:12]
            break

        if not any(clean(v) for v in values):
            continue

        if not description:

            if any(clean(values[j]) for j in [2, 7, 8, 9, 10, 11]):
                errors.append(row_number)

            continue

        if "signature" in normalize(description):
            break

        try:

            code = normalize_hs(values[2])

            if clean(values[7]):

                cartons = number(values[7])

                if cartons != int(cartons) or cartons <= 0:
                    raise ValueError()

                cartons = int(cartons)

                previous_group = row_number
                shared = False

            else:

                if previous_group is None:
                    raise ValueError()

                cartons = 0
                shared = True

            pieces = number(values[8])

            if pieces <= 0 or pieces != int(pieces):
                raise ValueError()

            pieces = int(pieces)

            unit_price = number(values[3])
            total_value = number(values[9])
            net = number(values[10])
            gross = number(values[11])

            if gross < net:
                raise ValueError()

            link = clean(values[12])

            if row[12].hyperlink and row[12].hyperlink.target:
                link = row[12].hyperlink.target.strip()

            articles.append({

                "Article": clean(values[0]),
                "Description": description,
                "HS": code,
                "UnitPrice": unit_price,
                "Chinese": clean(values[4]),
                "Material": clean(values[5]),
                "Mark": clean(values[6]),
                "Cartons": cartons,
                "Pieces": pieces,
                "Value": total_value,
                "Net": net,
                "Gross": gross,
                "Link": link,
                "ExcelRow": row_number,
                "CartonGroup": previous_group,
                "Shared": shared

            })

        except Exception:

            errors.append(row_number)

    wb.close()

    if errors:

        raise ValueError(
            tr(
                "Check the data in Excel rows ",
                "请检查以下 Excel 行的数据 "
            ) + ", ".join(map(str, errors))
        )

    if not articles:

        raise ValueError(
            tr("No items found.", "未找到商品。")
        )

    return articles, original_totals


# ============================================================
# REGROUPEMENT DES ARTICLES
# ============================================================

def group_articles(articles, allow_merge=True):

    groups = {}

    # Identifier les cartons mixtes
    shared_groups = {
        x["CartonGroup"]
        for x in articles
        if x["Shared"]
    }

    for article in articles:

        # Colonne M absente ou vide = chaîne vide
        link = clean(article.get("Link", ""))

        # Conditions de regroupement
        can_merge = (
            allow_merge
            and bool(article["HS"])
            and bool(article["Description"])
            and bool(article["Chinese"])
            and article["CartonGroup"] not in shared_groups
        )

        if can_merge:

            key = (
                article["HS"],
                normalize(article["Description"]),
                normalize(article["Chinese"]),
                link
            )

        else:

            # Protection des cartons mixtes
            key = ("individual", article["ExcelRow"])

        if key not in groups:

            item = article.copy()

            item["OriginalArticles"] = [article["Article"]]
            item["OriginalRows"] = [article["ExcelRow"]]
            item["OriginalPrices"] = [article["UnitPrice"]]
            item["MergedCount"] = 1

            groups[key] = item

        else:

            item = groups[key]

            # Addition des quantités et valeurs
            for field in [
                "Cartons",
                "Pieces",
                "Value",
                "Net",
                "Gross"
            ]:
                item[field] += article[field]

            # Conserver les différentes matières
            item["Material"] = add_unique(
                item["Material"],
                article["Material"]
            )

            # Conserver les différents marks
            item["Mark"] = add_unique(
                item["Mark"],
                article["Mark"]
            )

            # Conserver la traçabilité
            item["OriginalArticles"].append(
                article["Article"]
            )

            item["OriginalRows"].append(
                article["ExcelRow"]
            )

            item["OriginalPrices"].append(
                article["UnitPrice"]
            )

            item["MergedCount"] += 1

    result = list(groups.values())

    for index, item in enumerate(result, start=1):

        item["Article"] = index

        # Recalcul de la valeur unitaire moyenne pondérée
        if item["MergedCount"] > 1 and item["Pieces"] > 0:

            item["UnitPrice"] = (
                item["Value"] / Decimal(item["Pieces"])
            )

    return result


# ============================================================
# VERIFICATION DES TOTAUX
# ============================================================

def get_totals(articles):

    return {
        key: sum(x[key] for x in articles)
        for key in ["Cartons", "Pieces", "Value", "Net", "Gross"]
    }


def check_totals(original, grouped):

    before = get_totals(original)
    after = get_totals(grouped)

    for key in before:

        if before[key] != after[key]:

            raise ValueError(
                tr(
                    f"Totals changed after grouping for {key}",
                    f"合并后总数不一致 {key}"
                )
            )


# ============================================================
# TABLEAU DES RESULTATS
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


def build_table(articles):

    result = []

    for x in articles:

        if x["Controlled"] is True:
            control = tr("🟡 Previously inspected", "🟡 已查验")

        elif x["Controlled"] is False:
            control = tr("🟢 Never inspected", "🟢 从未查验")

        else:
            control = tr("Unknown", "未知")

        duty = x["Duty"] or "—"


        result.append({

            tr("Item", "序号"): x["Article"],

            tr("English description", "英文品名"):
                x["Description"],

            "HS Code": x["HS"],

            tr("HS check", "编码核验"): (
                "✅ ALL HS" if x["Valid"] and x["Source"] == "ALL HS"
                else "✅ TARIC 2026" if x["Valid"] and x["Source"] == "TARIC"
                else tr("🔴 Check", "🔴 待核实")
            ),

            tr("Chinese description", "中文品名"):
                x["Chinese"],

            tr("Duty (CN)", "中国进口关税"):
                localize_measure(duty),

            tr("Inspection history", "查验记录"):
                control,

            tr("Inspection risk", "查验等级"):
                display_risk(x["Risk"]),

            tr("Anti-dumping", "反倾销税"):
                "🔴 " + localize_measure(x["Antidumping"])
                if x["Antidumping"] else "—",

            "EUDR":
                "🟠 " + localize_measure(x["EUDR"])
                if x["EUDR"] else "—",

            tr("Former EUTR", "原EUTR"):
                "🟠 " + localize_measure(x["EUTR"])
                if x["EUTR"] else "—",

            "CBAM":
                "🟠 " + localize_measure(x["CBAM"])
                if x["CBAM"] else "—",

            tr("Cartons", "箱数"):
                x["Cartons"],

            tr("Units", "件数"):
                x["Pieces"],

            tr("Unit price", "单价"):
                float(x["UnitPrice"]),

            tr("Value", "总货值"):
                float(x["Value"]),

            tr("Net kg", "净重 kg"):
                float(x["Net"]),

            tr("Gross kg", "毛重 kg"):
                float(x["Gross"]),

            tr("Material", "材质"):
                x["Material"],

            tr("Mark", "箱唛"):
                x["Mark"],

            tr("Link", "销售链接"):
                x["Link"],

            tr("Rows grouped", "合并行数"):
                x["MergedCount"],

        })

    return pd.DataFrame(result)


# ============================================================
# EN-TETE
# ============================================================

title_col, lang_col = st.columns([7, 1.2], vertical_alignment="center")

with title_col:
    title = tr("Customs Invoice Manager", "海关发票管理系统")
    st.markdown(
        f"""
        <div style="line-height:1.3;">
            <div role="heading" aria-level="1"
                 style="font-size:clamp(23px,3vw,32px);font-weight:700;margin-bottom:5px;">
                {title}
            </div>
            <div style="font-size:13px;font-weight:500;color:#8492A6;letter-spacing:1.5px;">
                <strong>SaW-X</strong>
            </div>
        </div>
        """,
        unsafe_allow_html=True
    )

with lang_col:
    st.button(tr("Home", "首页"), icon=":material/home:", on_click=open_home,
              key="saw_back", use_container_width=True)

    st.button(
        "🇨🇳 中文"
        if st.session_state.language == "EN"
        else "English",
        on_click=switch_language,
        use_container_width=True
    )


# ============================================================
# NAVIGATION
# ============================================================

steps = [

    tr("1. Import", "1. 导入发票"),

    tr("2. HS review", "2. 海关编码审核"),

    tr("3. Split invoices", "3. 发票拆分"),

    tr("4. Export", "4. 导出")

]

step_columns = st.columns(4)

for i, label in enumerate(steps, start=1):

    if i == st.session_state.step:

        step_columns[i-1].success("🟢 " + label)

    elif i < st.session_state.step:

        step_columns[i-1].success("✅ " + label)

    else:

        step_columns[i-1].info("⚪ " + label)

st.progress(st.session_state.step / 4)

st.divider()


# ============================================================
# CHARGEMENT AUTOMATIQUE DES BASES
# ============================================================

missing = [

    file.name

    for file in [ALL_HS_FILE, TARIC_FILE]

    if not file.exists()

]

if missing:

    st.error(
        tr(
            "Missing reference files",
            "缺少数据库文件"
        )
    )

    for filename in missing:
        st.code(filename)

    st.stop()


try:

    with st.spinner(
        tr(
            "Loading customs data…",
            "正在加载海关数据库..."
        )
    ):

        all_db, taric_db = load_databases(

            str(ALL_HS_FILE),
            str(TARIC_FILE),

            ALL_HS_FILE.stat().st_mtime_ns,
            TARIC_FILE.stat().st_mtime_ns

        )

except Exception as error:

    st.error(str(error))
    st.stop()


    d1, d2, d3 = st.columns(3)

    DutyCard(d1, "blue").metric(
        "ALL HS",
        f"{len(all_db):,}"
    )

    DutyCard(d2, "teal").metric(
        "TARIC 2026",
        f"{len(taric_db):,}"
    )

    yellow_count = sum(

        1 for x in all_db.values()
        if x["controlled"]

    )

    DutyCard(d3, "amber").metric(
        tr("🟡 Previously inspected HS codes", "🟡 已查验编码"),
        f"{yellow_count:,}"
    )

    if yellow_count == 0:

        st.warning(
            tr(
                "No yellow cells detected. Check the Excel formatting.",
                "未检测到黄色背景，请检查Excel颜色格式。"
            )
        )


# ============================================================
# ETAPE 2 - VERIFICATION HS
# ============================================================

if st.session_state.step == 2:

    render_step2(

        ALL_HS_FILE,

        all_db,

        taric_db,

        lookup_hs

    )

    st.stop()


# ============================================================
# ETAPE 3 - REPARTITION
# ============================================================

if st.session_state.step == 3:

    render_step3()

    st.stop()


# ============================================================
# ETAPE 4 - EXPORTATION
# ============================================================

if st.session_state.step == 4:

    render_step4()

    st.stop()

# ============================================================
# ETAPE 1 - UPLOAD
# ============================================================

st.header(
    tr(
        "📂 Import original invoice",
        "📂 导入原始发票"
    )
)

uploaded = st.file_uploader(

    tr(
        "Upload your original invoice",
        "请上传原始发票"
    ),

    type=["xlsx"],

    key="invoice_upload"

)

if uploaded is not None:

    raw = uploaded.getvalue()

    fingerprint = hashlib.sha256(raw).hexdigest()

    if st.session_state.get("invoice_id") != fingerprint:

        for key in [
            "original_articles",
            "articles",
            "corrected_articles",
            "allocation",
            "selected_sheet",
            "step2_session",
            "merge_applied",
            "merge_preview"
        ]:

            st.session_state.pop(key, None)

        st.session_state.invoice_id = fingerprint

    st.session_state.invoice_raw = raw
    st.session_state.invoice_name = uploaded.name


if "invoice_raw" not in st.session_state:

    st.info(
        tr(
            "Waiting for the original invoice.",
            "等待上传原始发票。"
        )
    )

    st.stop()


raw = st.session_state.invoice_raw

st.success(
    "📄 " + st.session_state.invoice_name
)

if st.button(
    tr("🗑️ Remove invoice", "🗑️ 删除当前发票")
):

    language = st.session_state.language

    st.session_state.clear()
    st.session_state.show_home = False
    st.session_state.step = 1

    st.session_state.language = language

    st.rerun()


# ============================================================
# SELECTION DE LA FEUILLE
# ============================================================

try:

    wb = load_workbook(
        BytesIO(raw),
        read_only=True
    )

    sheet_names = wb.sheetnames

    wb.close()

    default_sheet = next(

        (
            name for name in sheet_names
            if name.strip().upper() == "INVOICE"
        ),

        sheet_names[0]

    )

    sheet = default_sheet

    st.session_state.selected_sheet = sheet

except Exception as error:

    st.error(str(error))

    st.stop()


# ============================================================
# ANALYSE AUTOMATIQUE
# ============================================================

merge_enabled = st.toggle(
    tr("Group identical items on import", "导入时合并相同商品"),
    value=st.session_state.get("merge_preview", False),
    key="merge_switch_" + st.session_state.invoice_id
)
st.session_state.merge_preview = merge_enabled
if merge_enabled:
    st.caption(tr("Group items on import and after edits. Mixed cartons stay together.",
                  "导入时及修改后合并相同商品。混装箱保持完整。"))
else:
    st.caption(tr("Keep rows separate for editing. Step 3 groups identical items automatically, except those in mixed cartons.",
                  "保留原始商品行，方便逐行修改。第三步自动合并相同商品，混装箱除外。"))

merge_changed = (
    "corrected_articles" in st.session_state
    and merge_enabled != st.session_state.get("merge_applied", False)
)
if merge_changed:
    st.warning(tr("Continuing will reset your edits and invoice split. Restore the previous setting to keep them.",
                  "点击下一步将重置商品修改和发票分配。恢复原设置可保留已有数据。"))

try:

    with st.spinner(
        tr(
            "Extracting items and checking HS codes…",
            "正在提取商品并核对海关编码..."
        )
    ):

        original, original_totals = extract_invoice(
            raw,
            sheet
        )

        articles = group_articles(original, allow_merge=merge_enabled)

        check_totals(original, articles)

        for article in articles:

            article.update(

                lookup_hs(
                    article["HS"],
                    all_db,
                    taric_db
                )

            )

        st.session_state.original_articles = original

        st.session_state.articles = articles

except Exception as error:

    st.error(str(error))

    st.stop()


# ============================================================
# RESUME
# ============================================================

totals = get_totals(articles)

st.subheader(
    tr(
        "📊 Invoice summary",
        "📊 发票汇总"
    )
)

m1, m2, m3, m4 = st.columns(4)

DutyCard(m1, "blue").metric(
    tr("Original rows", "原始商品行数"),
    len(original)
)

DutyCard(m2, "violet").metric(
    tr("After grouping", "合并后商品行数") if merge_enabled else tr("Ungrouped rows", "未合并商品行数"),
    len(articles)
)

DutyCard(m3, "blue").metric(
    tr("Cartons", "总箱数"),
    f'{totals["Cartons"]:,}'
)

DutyCard(m4, "violet").metric(
    tr("Units", "总件数"),
    f'{totals["Pieces"]:,}'
)

m5, m6, m7, m8 = st.columns(4)
duty_slot = m8

DutyCard(m5, "teal").metric(
    tr("Net weight (kg)", "净重 kg"),
    f'{totals["Net"]:,.2f}'
)

DutyCard(m6, "amber").metric(
    tr("Gross weight (kg)", "毛重 kg"),
    f'{totals["Gross"]:,.2f}'
)

DutyCard(m7, "green").metric(
    tr("Total value", "总货值"),
    f'{totals["Value"]:,.2f}'
)


# ============================================================
# CONTROLE DES TOTAUX EXCEL
# ============================================================

total_errors = []

if original_totals is not None:

    for key, excel_value in zip(

        ["Cartons", "Pieces", "Value", "Net", "Gross"],

        original_totals

    ):

        if clean(excel_value):

            try:

                delta = abs(
                    totals[key] - number(excel_value)
                )

                if delta > Decimal("0.01"):

                    total_errors.append(
                        f"{key} / {delta}"
                    )

            except Exception:

                total_errors.append(key)

if total_errors:

    st.error(

        tr(
            "Differences from original invoice totals ",
            "与原始发票合计存在差异 "
        )

        + ", ".join(total_errors)

    )

else:

    st.success(

        tr(
            "✅ Item totals match.",
            "✅ 商品总数核对一致。"
        )

    )


# ============================================================
# CARTONS PARTAGES
# ============================================================

# Identify groups before filtering, including the first item of each group.
mix_ids = {g: i for i, g in enumerate(dict.fromkeys(
    x["CartonGroup"] for x in original if x["Shared"]
), start=1)}
mix_palette = ["DCEBFF", "FFE6C1", "D4F5DE", "EDE2FF", "CFF4F3", "FFDFE5"]
mix_header = tr("Mixed group", "混装组")

def mix_number(item):
    return mix_ids.get(item["CartonGroup"], 0)

def mix_color(number):
    return mix_palette[(number - 1) % len(mix_palette)]

def mix_table(items, screen=False):
    df = build_table(items)
    if not mix_ids:
        return df
    numbers = [mix_number(item) for item in items]
    df.insert(1, mix_header, [
        (("📦 " if screen else "") + f"MIX-{n:02d}") if n else ""
        for n in numbers
    ])
    if not screen:
        return df
    def highlight(row):
        n = numbers[row.name]
        if not n:
            return [""] * len(row)
        css = f"background-color: #{mix_color(n)}; color: #172941;"
        return [css] * len(row)
    return df.style.apply(highlight, axis=1)

def mixed_spans(items):
    start = 0
    while start < len(items):
        number = mix_number(items[start])
        end = start + 1
        while number and end < len(items) and mix_number(items[end]) == number:
            end += 1
        yield start, end, number
        start = end


def render_excel_view(items, by_item, editable, merge):
    from urllib.parse import urlsplit
    from collections import Counter
    df = mix_table(items)
    carton = tr("Cartons", "箱数")
    link = tr("Link", "销售链接")
    group_sizes = Counter(mix_number(x) for x in articles)
    counts = Counter()
    for x in articles:
        counts[mix_number(x)] += int(x["Cartons"])
    rate_col = tr("Rate (%)", "税率 (%)")
    amount = tr("Estimated duty", "预估关税")
    reference_col = tr("Duty (CN)", "中国进口关税")
    idx = df.columns.get_loc(reference_col)
    references = df.pop(reference_col).tolist()
    for offset, field in enumerate((rate_col, amount)):
        df.insert(idx + offset, field, [by_item[x["Article"]][field] for x in items])
    cols = list(df.columns)
    html = ["""<style>
    .saw-mix {overflow:auto;max-height:550px;border:1px solid #90a4b855;border-radius:10px;}
    .saw-mix table {border-collapse:separate;border-spacing:0;width:100%;font-size:14px;}
    .saw-mix td,.saw-mix th {border:0;border-bottom:1px solid #90a4b84d;
        border-right:1px solid #90a4b840;padding:8px 10px;vertical-align:middle;white-space:nowrap;}
    .saw-mix th {position:sticky;top:0;background:#e8eef6;color:#233851;text-align:left;z-index:1;}
    .saw-mix td.bundle {text-align:center;font-weight:700;vertical-align:middle;}
    .saw-mix td.num {text-align:right;font-variant-numeric:tabular-nums;}
    .saw-mix td a {color:inherit;text-decoration:underline;}
    .saw-mix tbody tr:hover td:not([rowspan]) {background:#809bbc22;}
    </style><div class="saw-mix"><table><thead><tr>"""]
    html.extend(f'<th>{html_escape(str(col))}</th>' for col in cols)
    html.append("</tr></thead><tbody>")
    values = df.to_numpy(dtype=object)
    partial = False
    for start, end, num in mixed_spans(items):
        size = end - start
        short = bool(num and size < group_sizes[num])
        partial = partial or short
        style = f' style="background:#{mix_color(num)};color:#172941"' if num else ""
        for pos in range(start, end):
            html.append(f"<tr{style}>")
            for col, val in zip(cols, values[pos]):
                if merge and num and col in (mix_header, carton):
                    if pos == start:
                        label = f"MIX-{num:02d}" if col == mix_header else str(counts[num])
                        if short and col == carton:
                            label += " *"
                        html.append(f'<td class="bundle" rowspan="{size}"{style}>{label}</td>')
                    continue
                if col in (rate_col, amount):
                    n = int(items[pos]["Article"])
                    v = by_item[n][col]
                    if col == rate_col and n in editable:
                        initial = "" if v is None else f"{v:.4f}".rstrip("0").rstrip(".")
                        hint = html_escape(clean(references[pos]), quote=True)
                        html.append(f'<td><input title="{hint}" data-item="{n}" aria-label="{rate_col} {n}" '
                                    f'inputmode="decimal" pattern="[0-9]{{1,8}}([.,][0-9]{{1,4}})?" '
                                    f'placeholder="—" value="{initial}"></td>')
                    else:
                        label = "—" if v is None else (f"{v:,.2f}" if col == amount else f"{v:g}")
                        html.append(f'<td class="num"><b>{label}</b></td>')
                    continue
                raw = clean(val)
                text = html_escape(raw)
                if col == link and raw:
                    try:
                        url = urlsplit(raw)
                        if url.scheme in ("https", "http") and url.hostname:
                            text = f'<a href="{html_escape(raw, quote=True)}" target="_blank" rel="noopener noreferrer">{tr("Open", "打开")}</a>'
                    except ValueError:
                        pass
                cls = "num" if isinstance(val, (float, int, Decimal)) else ""
                html.append(f'<td class="{cls}">{text}</td>')
            html.append("</tr>")
    html.append("</tbody></table></div>")
    if partial:
        st.caption(tr("* Cartons for the entire mixed group. Some rows are hidden by the filter.",
                      "* 箱数为整组混装箱总数，部分商品已被筛选隐藏。"))
    return "".join(html)


if mix_ids:
    mixed_count = sum(bool(mix_number(x)) for x in articles)
    st.info(tr(
        f"📦 {len(mix_ids)} mixed groups · {mixed_count} items. Rows with the same MIX number stay together. Each mixed group shares one carton count.",
        f"📦 共 {len(mix_ids)} 组混装，涉及 {mixed_count} 行商品。同一 MIX 编号的商品不可拆分，每组混装箱共用一个箱数。"
    ))

filters = {

    tr("All items", "全部商品"):
        lambda x: True,

    tr("📦 Mixed cartons only", "📦 仅显示混装箱"):
        lambda x: bool(mix_number(x)),

    tr("🔴 HS codes to check", "🔴 待核实编码"):
        lambda x: not x["Valid"],

    tr("🟡 Previously inspected", "🟡 已查验"):
        lambda x: x["Controlled"] is True,

    tr("🔴 Very high", "🔴 极高"):
        lambda x: risk_priority(x["Risk"]) == 4,

    tr("🟠 High", "🟠 高"):
        lambda x: risk_priority(x["Risk"]) == 3,

    tr("🟡 Medium", "🟡 中等"):
        lambda x: risk_priority(x["Risk"]) == 2,

    tr("Anti-dumping", "反倾销"):
        lambda x: bool(x["Antidumping"]),

    "EUDR":
        lambda x: bool(x["EUDR"]),

    "EUTR":
        lambda x: bool(x["EUTR"]),

    "CBAM":
        lambda x: bool(x["CBAM"]),

    tr("Grouped items", "已合并商品"):
        lambda x: x["MergedCount"] > 1,

    tr("Found only in TARIC", "仅TARIC匹配"):
        lambda x: x["Source"] == "TARIC",

    tr("Check duty rate", "关税待核实"):
        lambda x: simple_percent(x["Duty"]) is None

}

f1, f2 = st.columns([1, 2])

with f1:

    selected_filter = st.selectbox(

        tr("Filter results", "筛选结果"),

        list(filters.keys())

    )

with f2:

    search = st.text_input(

        tr(
            "Search by HS code, description or mark",
            "搜索海关编码、品名或箱唛"
        ),

        placeholder=tr(
            "Example — backpack",
            "例如：背包"
        )

    )

filtered = [

    x for x in articles

    if filters[selected_filter](x)

]

if search:

    query = normalize(search)

    filtered = [

        x for x in filtered

        if query in normalize(

            " ".join([

                x["HS"],
                x["Description"],
                x["Chinese"],
                x["Mark"],
                x["Material"]

            ])

        )

    ]

st.write(

    tr(

        f"**Showing {len(filtered)} of {len(articles)} items**",

        f"**共 {len(articles)} 行，当前显示 {len(filtered)} 行**"

    )

)


# ============================================================
# AFFICHAGE DU TABLEAU
# ============================================================


@st.cache_resource
def rate_grid():
    import tempfile
    from pathlib import Path
    import streamlit.components.v1 as components
    folder = Path(tempfile.mkdtemp(prefix="saw_grid_"))
    (folder / "index.html").write_text(r"""<!doctype html><meta charset="utf-8">
<style>body{margin:0;font:14px sans-serif;background:#fff;color:#172941}
input{width:90px;padding:5px;border:1px solid #dca632;background:#fff5cb;
border-radius:5px;text-align:right;color:#172941}input:invalid{outline:2px solid #bc2544}</style>
<div id="grid"></div><script>
const grid=document.getElementById("grid");
const send=(name,data)=>parent.postMessage({isStreamlitMessage:true,type:"streamlit:"+name,...data},"*");
let last="", values={};
window.addEventListener("message",e=>{
 if(e.source!==parent||e.data.type!=="streamlit:render")return;
 const markup=e.data.args.markup;
 if(markup!==last){
   const old=grid.querySelector(".saw-mix"), active=document.activeElement;
   const key=active?.dataset?.item, draft=active?.value;
   const top=old?.scrollTop||0, left=old?.scrollLeft||0;
   grid.innerHTML=markup;
   last=markup;
   const box=grid.querySelector(".saw-mix");
   if(old)box.scrollTo(left,top);
   if(key){
     const next=grid.querySelector('input[data-item="'+key+'"]');
     if(next){next.value=draft;next.focus({preventScroll:true});}
   }
 }
 send("setFrameHeight",{height:grid.offsetHeight+3});
});
grid.addEventListener("keydown",e=>{if(e.key==="Enter"&&e.target.matches("input"))e.target.blur()});
grid.addEventListener("change",e=>{
 const field=e.target;
 if(!field.matches("input")||!field.reportValidity())return;
 values[field.dataset.item]=field.value.replace(",",".");
 send("setComponentValue",{dataType:"json",value:{id:Date.now()+"-"+Math.random(),values}});
});
send("componentReady",{apiVersion:1});
</script>""", encoding="utf-8")
    return components.declare_component("saw_invoice_rates", path=str(folder))

def estimated_rates(items):
    rates, missing = {}, []
    for item in items:
        n = item["Article"]
        rate = simple_percent(item.get("Duty"))
        if rate is not None:
            rates[n] = rate
        else:
            missing.append(item)
    return rates, missing


def duty_panel(items):

    st.caption(tr(
        "Includes all items regardless of filters. Units × unit value × rate / 100. Amounts use the invoice currency and exclude VAT and anti-dumping duties.",
        "按全部商品计算，不受筛选影响。件数 × 申报单价 × 税率 ÷ 100。金额使用发票币种，不含增值税及反倾销税。"
    ))
    rates, missing = estimated_rates(items)
    a = tr("Item", "序号")
    desc = tr("English description", "英文品名")
    rate_col = tr("Rate (%)", "税率 (%)")
    amount = tr("Estimated duty", "预估关税")
    manual = {}
    if missing:
        st.caption(tr("Enter verified rates in the yellow cells (6.5 for 6.5%). Leave unknown rates blank.",
                      "请在黄色单元格中填写核实后的税率（6.5 表示 6.5%），未知请留空。"))
        signature = repr((st.session_state.invoice_id, st.session_state.selected_sheet,
                          [(x["OriginalRows"], x["HS"], x["Duty"], x.get("TaricDuty")) for x in missing]))
        token = hashlib.sha256(signature.encode()).hexdigest()
        saved = st.session_state.setdefault("manual_duty_rates", {}).setdefault(token, {})
        manual = {n: Decimal(str(v)) for n, v in saved.items()}

    rows = []
    total = Decimal("0")
    pending = 0
    for x in items:
        n = x["Article"]
        rate = rates.get(n, manual.get(n))
        unit = Decimal(str(x["UnitPrice"]))
        qty = int(x["Pieces"])
        base = unit * qty
        duty = None
        if rate is None:
            pending += 1
        else:
            duty = (base * rate / Decimal("100")).quantize(
                Decimal("0.01"), rounding=ROUND_HALF_UP)
            total += duty
        rows.append({
            a:n, desc:x["Description"], tr("Chinese description", "中文品名"):x["Chinese"],
            "HS Code":x["HS"], tr("Units", "件数"):qty,
            tr("Unit value", "申报单价"):float(unit),
            tr("Calculation base", "计税金额"):float(base),
            rate_col:float(rate) if rate is not None else None,
            amount:float(duty) if duty is not None else None
        })
    title = (tr("Partial total", "已计算关税小计") if pending
             else tr("Total estimated duty", "预估关税合计"))
    formatted = f"{total:,.2f}"

    DutyCard(duty_slot, "green").metric(title, formatted)
    if pending:
        st.warning(tr("Missing rates are excluded from the total. A 0% rate is included.",
                      "合计不包括税率为空的商品。0% 税率已计入。"))
    by_item = {r[a]:r for r in rows}
    if filtered:
        merge = not mix_ids or st.toggle(tr("Merge mixed carton cells", "合并混装箱单元格"),
                                         value=True, key="mix_excel_view")
        editable = {int(x["Article"]) for x in missing}
        markup = render_excel_view(filtered, by_item, editable, merge)
        if any(x["Article"] in editable for x in filtered):
            event = rate_grid()(markup=markup, key="invoice_rates_" + token, default=None)
            if isinstance(event, dict) and event.get("id") != st.session_state.get("last_grid_event_" + token):
                st.session_state.last_grid_event = event.get("id")
                for n in editable:
                    value = event.get("values", {}).get(str(n))
                    if value == "":
                        saved.pop(n, None)
                    elif isinstance(value, str) and re.fullmatch(r"[0-9]{1,8}(?:[.][0-9]{1,4})?", value):
                        saved[n] = float(value)
                st.rerun()
        else:
            st.html(markup)
    else:
        st.info(tr("No matching results.", "没有符合筛选条件的商品。"))
    rows.append({desc:title, amount:float(total)})
    return pd.DataFrame(rows)


duty_report = duty_panel(articles)


# ============================================================
# TELECHARGER LE RESULTAT DE L'ANALYSE
# ============================================================

export_df = mix_table(articles)

buffer = BytesIO()

with pd.ExcelWriter(

    buffer,
    engine="openpyxl"

) as writer:

    export_df.to_excel(

        writer,

        index=False,

        sheet_name="Analysis"

    )

    if mix_ids:
        from openpyxl.styles import PatternFill
        analysis = writer.book["Analysis"]
        for row_idx, item in enumerate(articles, start=2):
            number = mix_number(item)
            if number:
                fill = PatternFill("solid", fgColor="FF" + mix_color(number))
                for cell in analysis[row_idx]:
                    cell.fill = fill
        from openpyxl.styles import Alignment
        for start, end, number in mixed_spans(articles):
            if not number or end - start < 2:
                continue
            for field in (mix_header, tr("Cartons", "箱数")):
                col_idx = export_df.columns.get_loc(field) + 1
                analysis.merge_cells(start_row=start + 2, end_row=end + 1,
                                     start_column=col_idx, end_column=col_idx)
                cell = analysis.cell(start + 2, col_idx)
                if field != mix_header:
                    cell.value = sum(int(x["Cartons"]) for x in articles[start:end])
                cell.alignment = Alignment(horizontal="center", vertical="center")
        analysis.freeze_panes = "C2"

    original_df = pd.DataFrame(original)

    original_df.to_excel(

        writer,

        index=False,

        sheet_name="Original"

    )

    duty_report.to_excel(writer, sheet_name="Duty Estimate", index=False)
    duty_ws = writer.book["Duty Estimate"]
    for row in duty_ws.iter_rows(min_row=2, min_col=duty_ws.max_column):
        row[0].number_format = "#,##0.00"
    for cell in duty_ws[duty_ws.max_row]:
        cell.font = Font(bold=True)

    for ws in writer.book.worksheets:

        ws.freeze_panes = "C2"

        ws.auto_filter.ref = (f"A1:I{ws.max_row-1}" if ws.title == "Duty Estimate" else ws.dimensions)

        for column in ws.columns:

            width = max(

                len(str(c.value or ""))

                for c in column

            )

            ws.column_dimensions[
                column[0].column_letter
            ].width = min(max(width + 3, 12), 45)

            for cell in column:

                if cell.data_type == "f":
                    cell.data_type = "s"


st.download_button(

    tr(

        "📥 Download Excel analysis",

        "📥 下载Excel分析结果"

    ),

    data=buffer.getvalue(),

    file_name="OG_Analysis.xlsx",

    mime=(
        "application/vnd.openxmlformats-officedocument."
        "spreadsheetml.sheet"
    )

)


# ============================================================
# BOUTON SUIVANT
# ============================================================

st.divider()

st.caption(

    tr(

        "Rates and measures come from local files. Verify them before filing a declaration.",

        "以上税率及监管措施来自本地数据库，正式申报前请核实。"

    )

)

left, right = st.columns([3, 1])

with right:

    if st.button(

        tr(

            "Next → HS review",

            "下一步 → 海关编码审核"

        ),

        type="primary",

        use_container_width=True,

        disabled=bool(total_errors)

    ):

        if merge_changed:
            for field in ("step2_session", "corrected_articles", "step2_reasons",
                          "split_id", "split_matrix", "split_partners", "regrouped_articles",
                          "final_invoices", "final_partners", "editor_base_key"):
                st.session_state.pop(field, None)
        st.session_state.merge_applied = merge_enabled
        st.session_state.step = 2

        st.rerun()
