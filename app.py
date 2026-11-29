"""
קופה — ניהול הכנסות וחייבים (Streamlit + Google Sheets)
=========================================================
אפליקציית קופה לחנות יין שמתחברת ישירות לקובץ wine_inventory ב-Google Sheets.
כל הנתונים נשמרים בגיליון עצמו — לא תלוי ב-Claude, נגיש מכל מכשיר/דפדפן.

הערה על ביצועים: ל-Google Sheets API יש מגבלה של 60 בקשות קריאה בדקה למשתמש.
כדי לא לחרוג ממנה, כל הקריאות לגיליון עוברות דרך שכבת קאשינג (cache_data עם TTL קצר) —
כך שריצות חוזרות של הסקריפט (שקורות ב-Streamlit עם כל קליק) לא שולחות בקשה חדשה בכל פעם.
"""

import uuid
from datetime import datetime

import gspread
import pandas as pd
import streamlit as st
from google.oauth2.service_account import Credentials

# ----------------------------------------------------------------------------
# הגדרות בסיס
# ----------------------------------------------------------------------------
SHEET_ID = "1c0LCm5BGPyEfU5q48NgiRqYHIw7iDqIi8l0rXejbaTE"  # wine_inventory
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

INVENTORY_SHEET = "גיליון1"
SALES_LOG_SHEET = "sales_log"
CUSTOMERS_SHEET = "customers"
PAYMENTS_SHEET = "payments_log"

CUSTOMERS_COLS = ["מזהה", "שם", "טלפון", "יתרת חוב"]
CUSTOMERS_EXTRA_COLS = ["כתובת"]
PAYMENTS_COLS = ["תאריך", "לקוח", "סכום"]
SALES_LOG_BASE_COLS = ["תאריך", "שם היין", "סוג", "מחיר", "כמות"]
SALES_LOG_EXTRA_COLS = ["אופן תשלום", "לקוח", "מזהה לקוח"]

NO_CUSTOMER = "ללא לקוח"
REPORT_START = pd.Timestamp("2026-11-01")  # תחילת המדידה — נתונים לפני כן לא נכללים בדוחות
DATA_TTL = 30  # שניות — כמה זמן לשמור נתונים בזיכרון לפני שקוראים שוב מהגיליון

st.set_page_config(page_title="קופה — ניהול הכנסות וחייבים", page_icon="🍷", layout="centered")

st.markdown("""
<style>
html, body, [class*="css"] { direction: rtl; text-align: right; }
div[data-testid="stMetricValue"] { direction: ltr; text-align: right; }
.stTabs [data-baseweb="tab-list"] { direction: rtl; }
thead tr th { text-align: right !important; }
</style>
""", unsafe_allow_html=True)

# ----------------------------------------------------------------------------
# חיבור ל-Google Sheets — קאשינג "resource" (נשאר חי בין ריצות, לא נוצר מחדש)
# ----------------------------------------------------------------------------
@st.cache_resource(show_spinner=False)
def get_client():
    info = dict(st.secrets["gcp_service_account"])
    creds = Credentials.from_service_account_info(info, scopes=SCOPES)
    return gspread.authorize(creds)


@st.cache_resource(show_spinner=False)
def get_spreadsheet():
    return get_client().open_by_key(SHEET_ID)


def _get_or_create_ws(sh, name, headers):
    try:
        ws = sh.worksheet(name)
    except gspread.exceptions.WorksheetNotFound:
        ws = sh.add_worksheet(title=name, rows=200, cols=max(10, len(headers)))
        ws.append_row(headers)
        return ws
    existing_headers = ws.row_values(1)
    if not existing_headers:
        ws.append_row(headers)
    return ws


def _ensure_extra_columns(ws, extra_cols):
    """מוסיף עמודות חדשות בסוף אם עדיין לא קיימות (בלי לפגוע בעמודות הקיימות)."""
    headers = [h.strip() for h in ws.row_values(1)]
    for col in extra_cols:
        if col not in headers:
            ws.update_cell(1, len(headers) + 1, col)
            headers = [h.strip() for h in ws.row_values(1)]
    return headers


@st.cache_resource(show_spinner=False)
def setup_worksheets(_sh):
    """כל ההכנה החד-פעמית (יצירת טאבים חסרים, הוספת עמודות) — רצה פעם אחת בלבד לכל הפעלה."""
    inv_ws = _sh.worksheet(INVENTORY_SHEET)
    _ensure_extra_columns(inv_ws, ["מחיר פתוח"])

    sales_ws = _get_or_create_ws(_sh, SALES_LOG_SHEET, SALES_LOG_BASE_COLS + SALES_LOG_EXTRA_COLS)
    _ensure_extra_columns(sales_ws, SALES_LOG_EXTRA_COLS)

    cust_ws = _get_or_create_ws(_sh, CUSTOMERS_SHEET, CUSTOMERS_COLS + CUSTOMERS_EXTRA_COLS)
    _ensure_extra_columns(cust_ws, CUSTOMERS_EXTRA_COLS)

    pay_ws = _get_or_create_ws(_sh, PAYMENTS_SHEET, PAYMENTS_COLS)

    return {"inv": inv_ws, "sales": sales_ws, "cust": cust_ws, "pay": pay_ws}


def this_month_label():
    return datetime.now().strftime("%m-%Y")


def now_str():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def clear_data_cache():
    """קוראים לזה אחרי כל שינוי (מכירה/תשלום/הוספת פריט) כדי לרענן את הנתונים בפעם הבאה."""
    fetch_raw_values.clear()


def reset_fields(keys):
    """מנקה שדות טופס (לפי מפתח) כדי שהמסך יתאפס אחרי פעולה מוצלחת — סימן ברור שהיא בוצעה."""
    for k in keys:
        st.session_state.pop(k, None)


# ----------------------------------------------------------------------------
# שכבת קריאה מהגיליון — עם קאש קצר-טווח, כדי לא לחרוג ממכסת הקריאות של גוגל
# ----------------------------------------------------------------------------
@st.cache_data(ttl=DATA_TTL, show_spinner=False)
def fetch_raw_values(_ws, cache_key):
    """קורא את כל הערכים מגיליון מסוים. _cache_key רק כדי להבדיל בין הגיליונות בקאש."""
    values = _ws.get_all_values()
    if values:
        values[0] = [h.strip() for h in values[0]]  # מנקה רווחים נסתרים משמות העמודות
    return values


def load_inventory_df(ws):
    values = fetch_raw_values(ws, "inventory")
    if len(values) <= 1:
        return pd.DataFrame(columns=["_row"])
    headers = values[0]
    df = pd.DataFrame(values[1:], columns=headers)
    df["_row"] = range(2, 2 + len(df))

    if "שם היין" not in df.columns:
        return pd.DataFrame(columns=["_row"])
    df = df[df["שם היין"].astype(str).str.strip() != ""].copy()

    for col in ["יקב", "שנה"]:
        if col not in df.columns:
            df[col] = ""

    for col in ["מחיר מכירה", "מלאי", "נמכר", "נמכר החודש"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
        else:
            df[col] = 0

    if "מחיר פתוח" not in df.columns:
        df["מחיר פתוח"] = ""
    df["is_open_price"] = df["מחיר פתוח"].astype(str).str.strip().isin(
        ["TRUE", "True", "true", "1", "כן", "✓"]
    )
    df["display_name"] = (df["יקב"].astype(str).str.strip() + " — " +
                          df["שם היין"].astype(str).str.strip() + " " +
                          df["שנה"].astype(str).str.strip()).str.strip()
    return df.reset_index(drop=True)


def _customer_labels(df):
    """short = השם להצגה (שם, ואם אין — טלפון, ואם אין — כתובת). label = ייחודי, לשימוש בתפריטי בחירה."""
    if df.empty:
        df["short"] = pd.Series(dtype="object")
        df["label"] = pd.Series(dtype="object")
        return df

    def short_of(r):
        name = str(r["שם"]).strip()
        phone = str(r["טלפון"]).strip()
        addr = str(r["כתובת"]).strip()
        return name or phone or addr or f"לקוח {str(r['מזהה']).strip()}"

    def label_of(r):
        parts = [str(r["שם"]).strip(), str(r["טלפון"]).strip()]
        joined = " · ".join(p for p in parts if p)
        return joined or short_of(r)

    df["short"] = df.apply(short_of, axis=1)
    labels = df.apply(label_of, axis=1)
    dup = labels.duplicated(keep=False)
    df["label"] = [f"{lab} ({str(cid).strip()})" if d else lab
                   for lab, d, cid in zip(labels, dup, df["מזהה"])]
    return df


def load_customers_df(ws):
    values = fetch_raw_values(ws, "customers")
    all_cols = CUSTOMERS_COLS + CUSTOMERS_EXTRA_COLS
    if len(values) <= 1:
        df = pd.DataFrame(columns=all_cols + ["_row"])
    else:
        df = pd.DataFrame(values[1:], columns=values[0])
        df["_row"] = range(2, 2 + len(df))
        for col in all_cols:
            if col not in df.columns:
                df[col] = 0 if col == "יתרת חוב" else ""
        # מדלגים על שורות ריקות לגמרי (בלי מזהה, שם, טלפון וכתובת)
        non_blank = (df[["מזהה", "שם", "טלפון", "כתובת"]].astype(str)
                     .apply(lambda s: s.str.strip()).ne("").any(axis=1))
        df = df[non_blank].copy()
    df["יתרת חוב"] = pd.to_numeric(df["יתרת חוב"], errors="coerce").fillna(0)
    df = df.reset_index(drop=True)
    return _customer_labels(df)


def load_sales_log_df(ws):
    values = fetch_raw_values(ws, "sales_log")
    all_cols = SALES_LOG_BASE_COLS + SALES_LOG_EXTRA_COLS
    if len(values) <= 1:
        return pd.DataFrame(columns=all_cols)
    headers = values[0]
    df = pd.DataFrame(values[1:], columns=headers)
    for col in all_cols:
        if col not in df.columns:
            df[col] = ""
    return df


def prep_log(df):
    """מוסיף עמודות מספריות/תאריך ללוג המכירות לצורך חישובים."""
    df = df.copy()
    df["תאריך_dt"] = pd.to_datetime(df["תאריך"], errors="coerce")
    df["מחיר"] = pd.to_numeric(df["מחיר"], errors="coerce").fillna(0)
    df["כמות"] = pd.to_numeric(df["כמות"], errors="coerce").fillna(0)
    df["סה\"כ"] = df["מחיר"] * df["כמות"]
    return df


def customer_purchases(log_df, cust):
    """שורות הלוג של לקוח: לפי מזהה, ובמכירות ישנות (בלי מזהה) — לפי שם זהה."""
    cid = str(cust["מזהה"]).strip()
    name = str(cust["שם"]).strip()
    ids = log_df["מזהה לקוח"].astype(str).str.strip()
    names = log_df["לקוח"].astype(str).str.strip()
    mask = pd.Series(False, index=log_df.index)
    if cid:
        mask = mask | (ids == cid)
    if name:
        mask = mask | ((ids == "") & (names == name))
    return log_df[mask]


# ----------------------------------------------------------------------------
# פעולות כתיבה (לא מקוששות בכוונה — צריכות לקרות מיד)
# ----------------------------------------------------------------------------
def sheet_headers(ws):
    return [h.strip() for h in ws.row_values(1)]


def append_by_headers(ws, mapping):
    """כותב שורה לפי שמות העמודות בפועל — לא תלוי בסדר העמודות בגיליון."""
    headers = sheet_headers(ws)
    ws.append_row([mapping.get(h, "") for h in headers], value_input_option="RAW")


def add_inventory_row(ws, producer, name, year, buy_price, sell_price, stock, wtype, open_price):
    ws.append_row([
        producer, name, year,
        buy_price if buy_price else "",
        0 if open_price else sell_price,
        stock, 0, 0, "", wtype,
        "TRUE" if open_price else "",
    ])


def record_sale_in_inventory(ws, row_num, new_stock, new_sold, new_sold_month):
    ws.update(f"F{row_num}:I{row_num}", [[new_stock, new_sold, new_sold_month, this_month_label()]])


def append_sales_log_rows(ws, cart_lines, method, customer_name, customer_id):
    """כותב שורה ללוג לכל פריט בעגלה, בקריאה אחת — כולן עם אותה חותמת זמן (= אותה מכירה)."""
    headers = sheet_headers(ws)
    ts = now_str()
    method_label = "בהקפה" if method == "credit" else "מזומן/אשראי"
    rows = []
    for line in cart_lines:
        mapping = {
            "תאריך": ts, "שם היין": line["wine_name"], "סוג": line["wine_type"],
            "מחיר": line["unit_price"], "כמות": line["qty"],
            "אופן תשלום": method_label,
            "לקוח": customer_name or "", "מזהה לקוח": customer_id or "",
        }
        rows.append([mapping.get(h, "") for h in headers])
    ws.append_rows(rows, value_input_option="RAW")


def add_customer(ws, name, phone, address):
    cid = str(uuid.uuid4())[:8]
    append_by_headers(ws, {"מזהה": cid, "שם": name, "טלפון": phone, "יתרת חוב": 0, "כתובת": address})
    return cid


def update_customer_details(ws, row_num, name, phone, address):
    headers = sheet_headers(ws)
    for col_name, value in (("שם", name), ("טלפון", phone), ("כתובת", address)):
        a1 = gspread.utils.rowcol_to_a1(row_num, headers.index(col_name) + 1)
        ws.update(range_name=a1, values=[[value]])


def adjust_customer_balance(ws, row_num, delta):
    cell = ws.cell(row_num, 4)
    current = float(cell.value or 0)
    new_balance = max(0, current + delta)
    ws.update_cell(row_num, 4, new_balance)
    return new_balance


def append_payment(ws, customer_name, amount):
    ws.append_row([now_str(), customer_name, amount])


# ----------------------------------------------------------------------------
# UI
# ----------------------------------------------------------------------------
st.title("🍷 קופה — ניהול הכנסות וחייבים")
st.caption("מחובר ישירות לקובץ wine_inventory ב-Google Drive — נגיש מכל מכשיר, בלי תלות ב-Claude.")

try:
    sh = get_spreadsheet()
    ws_map = setup_worksheets(sh)
except Exception as e:
    st.error("שגיאה בהתחברות ל-Google Sheets. ודא שהגדרת נכון את ה-secrets ושיתפת את הגיליון עם חשבון השירות.")
    st.exception(e)
    st.stop()

inv_ws, sales_ws, cust_ws, pay_ws = ws_map["inv"], ws_map["sales"], ws_map["cust"], ws_map["pay"]

if st.session_state.get("flash_msg"):
    st.success(st.session_state["flash_msg"])
    del st.session_state["flash_msg"]

if st.button("🔄 רענן נתונים מהגיליון"):
    clear_data_cache()
    st.rerun()

inv_df = load_inventory_df(inv_ws)
cust_df = load_customers_df(cust_ws)
log_df = prep_log(load_sales_log_df(sales_ws))  # קריאה אחת, משמשת את לשונית הלקוחות ואת הדוחות


def render_add_customer(prefix, select_in_sale=False):
    """טופס הוספת לקוח — כל השדות אופציונליים, אבל חייבים לפחות אחד כדי שיהיה מה לשמור."""
    n = st.text_input("שם (לא חובה)", key=f"{prefix}_name")
    p = st.text_input("טלפון (לא חובה)", key=f"{prefix}_phone")
    a = st.text_input("כתובת (לא חובה)", key=f"{prefix}_addr")
    if st.button("הוסף לקוח", key=f"{prefix}_btn"):
        if not (n.strip() or p.strip() or a.strip()):
            st.warning("מלא לפחות שדה אחד (שם, טלפון או כתובת)")
        else:
            cid = add_customer(cust_ws, n.strip(), p.strip(), a.strip())
            clear_data_cache()
            reset_fields([f"{prefix}_name", f"{prefix}_phone", f"{prefix}_addr"])
            if select_in_sale:
                st.session_state["pending_sale_customer_id"] = cid
            st.session_state["flash_msg"] = f"✅ נוסף לקוח: {n.strip() or p.strip() or a.strip()}"
            st.rerun()


tab_register, tab_inventory, tab_debtors, tab_customers, tab_reports = st.tabs(
    ["🧾 קופה", "📦 מלאי", "📒 חייבים", "👥 לקוחות", "📊 דוחות"]
)

# ---- קופה ----
with tab_register:
    st.subheader("מכירה חדשה")

    if "cart" not in st.session_state:
        st.session_state["cart"] = []
    cart = st.session_state["cart"]

    if inv_df.empty:
        st.info("אין עדיין פריטים במלאי — עבור ללשונית 'מלאי' והוסף פריט ראשון.")
    else:
        # --- בחירת פריט והוספה לעגלה ---
        options = ["בחר פריט…"] + inv_df["display_name"].tolist()
        choice = st.selectbox("פריט", options, key="sale_item")

        if choice != "בחר פריט…":
            row = inv_df[inv_df["display_name"] == choice].iloc[0]
            qty = st.number_input("כמות", min_value=1, value=1, step=1, key="sale_qty")

            if row["is_open_price"]:
                unit_price = st.number_input(
                    "מחיר מכירה לבקבוק הזה (₪) — נקבע כעת", min_value=0.0, step=1.0, key="open_price_input"
                )
            else:
                unit_price = float(row["מחיר מכירה"])
                st.write(f"מחיר ליחידה: **₪{unit_price:,.0f}** | מלאי זמין: **{int(row['מלאי'])}**")

            if st.button("➕ הוסף לעגלה", key="add_to_cart"):
                if row["is_open_price"] and (not unit_price or unit_price <= 0):
                    st.error("הזן מחיר מכירה לפריט הזה")
                else:
                    row_num = int(row["_row"])
                    for line in cart:
                        # אותו פריט באותו מחיר — מאחדים לשורה אחת במקום לכפול
                        if line["row_num"] == row_num and line["unit_price"] == unit_price:
                            line["qty"] += int(qty)
                            break
                    else:
                        cart.append({
                            "id": uuid.uuid4().hex[:8],
                            "row_num": row_num,
                            "display_name": row["display_name"],
                            "wine_name": str(row["שם היין"]).strip(),
                            "wine_type": str(row.get("סוג", "")),
                            "unit_price": unit_price,
                            "qty": int(qty),
                        })
                    reset_fields(["sale_item", "sale_qty", "open_price_input"])
                    st.rerun()

        # --- העגלה ---
        if cart:
            st.divider()
            st.markdown("#### 🛒 העגלה")
            for line in list(cart):
                c1, c2, c3 = st.columns([5, 2, 1])
                c1.write(f"**{line['display_name']}**  \n{line['qty']} × ₪{line['unit_price']:,.0f}")
                c2.write(f"₪{line['unit_price'] * line['qty']:,.0f}")
                if c3.button("🗑", key=f"rm_{line['id']}"):
                    cart[:] = [l for l in cart if l["id"] != line["id"]]
                    st.rerun()

            cart_total = sum(l["unit_price"] * l["qty"] for l in cart)
            st.metric("סה\"כ לתשלום", f"₪{cart_total:,.0f}")

            # אזהרה (לא חסימה) אם מבקשים יותר ממה שרשום במלאי
            stock_by_row = {int(r["_row"]): int(r["מלאי"]) for _, r in inv_df.iterrows()}
            needed = {}
            names = {}
            for l in cart:
                needed[l["row_num"]] = needed.get(l["row_num"], 0) + l["qty"]
                names[l["row_num"]] = l["display_name"]
            for rn, need in needed.items():
                have = stock_by_row.get(rn, 0)
                if need > have:
                    st.warning(f"{names[rn]}: בעגלה {need} אבל במלאי רשום {have}. המלאי יתאפס ל-0.")

            # --- אופן תשלום ---
            method = st.radio("אופן תשלום", ["מזומן / אשראי", "בהקפה (חוב)"], horizontal=True, key="sale_method")
            method_key = "credit" if method == "בהקפה (חוב)" else "cash"

            # --- לקוח (אופציונלי; חובה רק בהקפה) ---
            cust_options = [NO_CUSTOMER] + cust_df["label"].tolist()

            # אחרי הוספת לקוח חדש מתוך המכירה — בוחרים אותו אוטומטית
            pending_id = st.session_state.pop("pending_sale_customer_id", None)
            if pending_id is not None:
                found = cust_df[cust_df["מזהה"].astype(str).str.strip() == str(pending_id)]
                if not found.empty:
                    st.session_state["sale_customer"] = found.iloc[0]["label"]
            if st.session_state.get("sale_customer") not in cust_options:
                st.session_state.pop("sale_customer", None)

            cust_choice = st.selectbox(
                "לקוח (לא חובה" + (" — בהקפה חובה לבחור)" if method_key == "credit" else ")"),
                cust_options, key="sale_customer",
            )

            customer_name = None
            customer_id = ""
            customer_row_num = None
            if cust_choice != NO_CUSTOMER:
                crow = cust_df[cust_df["label"] == cust_choice].iloc[0]
                customer_name = crow["short"]
                customer_id = str(crow["מזהה"]).strip()
                customer_row_num = int(crow["_row"])
                if method_key == "credit":
                    st.caption(f"חוב נוכחי: ₪{crow['יתרת חוב']:,.0f} ← אחרי המכירה: "
                               f"₪{crow['יתרת חוב'] + cart_total:,.0f}")

            with st.expander("+ הוסף לקוח חדש"):
                render_add_customer("reg", select_in_sale=True)

            b1, b2 = st.columns([3, 1])
            checkout = b1.button("💾 רשום מכירה", type="primary", width="stretch", key="checkout")
            if b2.button("נקה עגלה", width="stretch", key="clear_cart"):
                cart.clear()
                st.rerun()

            if checkout:
                if method_key == "credit" and customer_row_num is None:
                    st.error("בהקפה חובה לבחור לקוח (או להוסיף לקוח חדש)")
                else:
                    try:
                        # קוראים מחדש מהגיליון כדי לעבוד על הנתונים העדכניים ולא על עותק ישן בקאש
                        clear_data_cache()
                        fresh_inv = load_inventory_df(inv_ws)
                        fresh_by_row = {int(r["_row"]): r for _, r in fresh_inv.iterrows()}

                        problems = []
                        qty_by_row = {}
                        for l in cart:
                            fr = fresh_by_row.get(l["row_num"])
                            if fr is None or str(fr["שם היין"]).strip() != l["wine_name"]:
                                problems.append(l["display_name"])
                            else:
                                qty_by_row[l["row_num"]] = qty_by_row.get(l["row_num"], 0) + l["qty"]

                        if customer_id:
                            fresh_cust = load_customers_df(cust_ws)
                            fc = fresh_cust[fresh_cust["מזהה"].astype(str).str.strip() == customer_id]
                            if fc.empty:
                                problems.append("הלקוח שנבחר")
                            else:
                                customer_row_num = int(fc.iloc[0]["_row"])

                        if problems:
                            st.error("הגיליון השתנה מאז שהוספת לעגלה עבור: " + ", ".join(problems) +
                                     " — לא נרשם כלום. נקה עגלה והוסף מחדש.")
                        else:
                            # 1) עדכון מלאי — פעם אחת לכל פריט (גם אם הופיע כמה פעמים בעגלה)
                            for rn, q in qty_by_row.items():
                                fr = fresh_by_row[rn]
                                new_stock = max(0, int(fr["מלאי"]) - q)
                                same_month = str(fr.get("חודש מעקב", "")) == this_month_label()
                                new_sold_month = (int(fr["נמכר החודש"]) + q) if same_month else q
                                new_sold = int(fr["נמכר"]) + q
                                record_sale_in_inventory(inv_ws, rn, new_stock, new_sold, new_sold_month)

                            # 2) לוג מכירות — שורה לכל פריט, בקריאה אחת, כולל הלקוח אם נבחר
                            append_sales_log_rows(sales_ws, cart, method_key, customer_name, customer_id)

                            # 3) חוב ללקוח — סכום העגלה כולה (רק בהקפה)
                            if method_key == "credit" and customer_row_num:
                                adjust_customer_balance(cust_ws, customer_row_num, cart_total)

                            clear_data_cache()
                            items_count = sum(l["qty"] for l in cart)
                            summary = f"✅ נרשמה מכירה: {len(cart)} פריטים ({items_count} יחידות) — ₪{cart_total:,.0f}"
                            if customer_name:
                                summary += f" — {customer_name}"
                            cart.clear()
                            reset_fields(["sale_item", "sale_qty", "open_price_input", "sale_method", "sale_customer"])
                            st.session_state["flash_msg"] = summary
                            st.rerun()
                    except Exception as e:
                        clear_data_cache()
                        st.error("אירעה שגיאה באמצע הרישום. ייתכן שחלק מהעדכונים כבר נכתבו — "
                                 "בדוק בגיליון (מלאי ולוג מכירות) לפני שמנסים שוב.")
                        st.exception(e)

# ---- מלאי ----
with tab_inventory:
    st.subheader("מלאי ומחירים")
    if not inv_df.empty:
        show_cols = ["display_name", "מחיר מכירה", "מלאי", "is_open_price", "סוג"]
        pretty = inv_df[show_cols].rename(columns={
            "display_name": "יין", "מחיר מכירה": "מחיר (₪)",
            "מלאי": "מלאי", "is_open_price": "מחיר פתוח", "סוג": "סוג"
        })
        st.dataframe(pretty, width="stretch", hide_index=True)
    else:
        st.info("המלאי ריק כרגע.")

    with st.expander("+ הוסף פריט חדש"):
        c1, c2 = st.columns(2)
        producer = c1.text_input("יקב / יצרן", key="inv_producer")
        wine_name = c2.text_input("שם היין", key="inv_wine_name")
        c3, c4 = st.columns(2)
        year = c3.text_input("שנה", key="inv_year")
        wtype = c4.text_input("סוג (למשל: אדום יבש)", key="inv_wtype")
        open_price = st.checkbox("מחיר משתנה — ייקבע בזמן המכירה", key="inv_open_price")
        c5, c6, c7 = st.columns(3)
        buy_price = c5.number_input("מחיר קניה (₪)", min_value=0.0, step=1.0, key="inv_buy_price")
        sell_price = c6.number_input("מחיר מכירה (₪)", min_value=0.0, step=1.0, disabled=open_price, key="inv_sell_price")
        stock = c7.number_input("מלאי התחלתי", min_value=0, step=1, key="inv_stock")
        if st.button("הוסף למלאי"):
            if not wine_name.strip():
                st.warning("הזן שם יין")
            elif not open_price and sell_price <= 0:
                st.warning("הזן מחיר מכירה, או סמן 'מחיר משתנה'")
            else:
                add_inventory_row(inv_ws, producer.strip(), wine_name.strip(), year.strip(),
                                  buy_price, sell_price, stock, wtype.strip(), open_price)
                clear_data_cache()
                reset_fields(["inv_producer", "inv_wine_name", "inv_year", "inv_wtype",
                              "inv_open_price", "inv_buy_price", "inv_sell_price", "inv_stock"])
                st.session_state["flash_msg"] = f"✅ נוסף: {wine_name}"
                st.rerun()

# ---- חייבים ----
with tab_debtors:
    st.subheader("חייבים / הקפה")
    total_debt = cust_df["יתרת חוב"].sum() if not cust_df.empty else 0
    st.metric("סה\"כ חובות פתוחים", f"₪{total_debt:,.0f}")

    if not cust_df.empty:
        debtors = cust_df[cust_df["יתרת חוב"] > 0].sort_values("יתרת חוב", ascending=False)
        if not debtors.empty:
            for _, c in debtors.iterrows():
                col1, col2, col3 = st.columns([3, 2, 2])
                contact = " · ".join(x for x in [str(c["טלפון"]).strip(), str(c["כתובת"]).strip()] if x)
                col1.write(f"**{c['short']}** \n{contact or 'ללא פרטי קשר'}")
                col2.write(f"חייב ₪{c['יתרת חוב']:,.0f}")
                with col3:
                    with st.popover("קבל תשלום"):
                        amt = st.number_input("סכום שהתקבל (₪)", min_value=0.0,
                                              value=float(c["יתרת חוב"]), key=f"pay_{c['_row']}")
                        if st.button("רשום תשלום", key=f"paybtn_{c['_row']}"):
                            adjust_customer_balance(cust_ws, int(c["_row"]), -amt)
                            append_payment(pay_ws, c["short"], amt)
                            clear_data_cache()
                            reset_fields([f"pay_{c['_row']}"])
                            st.session_state["flash_msg"] = f"✅ נרשם תשלום ₪{amt:,.0f}"
                            st.rerun()
        else:
            st.write("כל הלקוחות מסודרים 🎉")
    else:
        st.info("אין עדיין לקוחות רשומים.")

    with st.expander("+ הוסף לקוח חדש"):
        render_add_customer("debt")

# ---- לקוחות ----
with tab_customers:
    st.subheader("לקוחות")

    if cust_df.empty:
        st.info("אין עדיין לקוחות. אפשר להוסיף כאן, או תוך כדי מכירה.")
    else:
        q = st.text_input("חיפוש לפי שם / טלפון / כתובת", key="cust_search").strip().lower()
        view = cust_df
        if q:
            hay = (cust_df["שם"].astype(str) + " " + cust_df["טלפון"].astype(str) + " " +
                   cust_df["כתובת"].astype(str)).str.lower()
            view = cust_df[hay.str.contains(q, regex=False)]

        if view.empty:
            st.info("לא נמצאו לקוחות מתאימים.")
        else:
            stat_rows = []
            for _, c in view.iterrows():
                p = customer_purchases(log_df, c)
                last = p["תאריך_dt"].max() if not p.empty else pd.NaT
                stat_rows.append({
                    "לקוח": c["short"],
                    "טלפון": str(c["טלפון"]).strip(),
                    "כתובת": str(c["כתובת"]).strip(),
                    "קניות": int(p["תאריך"].nunique()) if not p.empty else 0,
                    "סה\"כ קניות (₪)": float(p["סה\"כ"].sum()) if not p.empty else 0.0,
                    "קנייה אחרונה": last.strftime("%d/%m/%Y") if pd.notna(last) else "—",
                    "חוב (₪)": float(c["יתרת חוב"]),
                })
            stats_df = pd.DataFrame(stat_rows).sort_values("סה\"כ קניות (₪)", ascending=False)
            st.dataframe(stats_df, width="stretch", hide_index=True)

            # --- כרטיס לקוח ---
            card_options = ["בחר לקוח…"] + view["label"].tolist()
            if st.session_state.get("cust_card_select") not in card_options:
                st.session_state.pop("cust_card_select", None)
            card_choice = st.selectbox("כרטיס לקוח", card_options, key="cust_card_select")

            if card_choice != "בחר לקוח…":
                c = view[view["label"] == card_choice].iloc[0]
                cid = str(c["מזהה"]).strip()
                p = customer_purchases(log_df, c)

                st.markdown(f"### {c['short']}")
                st.write(f"📞 {str(c['טלפון']).strip() or '—'}  \n📍 {str(c['כתובת']).strip() or '—'}")

                card_total = float(p["סה\"כ"].sum()) if not p.empty else 0.0
                card_count = int(p["תאריך"].nunique()) if not p.empty else 0
                last = p["תאריך_dt"].max() if not p.empty else pd.NaT
                last_label = last.strftime("%d/%m/%Y") if pd.notna(last) else "—"
                card_debt = float(c["יתרת חוב"])

                m1, m2, m3, m4 = st.columns(4)
                m1.metric("סה\"כ קניות", f"₪{card_total:,.0f}")
                m2.metric("מס' קניות", f"{card_count}")
                m3.metric("קנייה אחרונה", last_label)
                m4.metric("חוב פתוח", f"₪{card_debt:,.0f}")

                if p.empty:
                    st.info("עדיין אין קניות רשומות ללקוח הזה.")
                else:
                    hist = p.sort_values("תאריך_dt", ascending=False)[
                        ["תאריך", "שם היין", "כמות", "מחיר", "סה\"כ", "אופן תשלום"]
                    ]
                    st.dataframe(hist, width="stretch", hide_index=True)

                with st.expander("✏️ עריכת פרטים"):
                    e_name = st.text_input("שם", value=str(c["שם"]), key=f"edit_name_{cid}")
                    e_phone = st.text_input("טלפון", value=str(c["טלפון"]), key=f"edit_phone_{cid}")
                    e_addr = st.text_input("כתובת", value=str(c["כתובת"]), key=f"edit_addr_{cid}")
                    if st.button("שמור פרטים", key=f"edit_save_{cid}"):
                        update_customer_details(cust_ws, int(c["_row"]), e_name.strip(), e_phone.strip(), e_addr.strip())
                        clear_data_cache()
                        reset_fields([f"edit_name_{cid}", f"edit_phone_{cid}", f"edit_addr_{cid}"])
                        st.session_state["flash_msg"] = "✅ פרטי הלקוח עודכנו"
                        st.rerun()

    with st.expander("+ הוסף לקוח חדש"):
        render_add_customer("cust")

# ---- דוחות ----
with tab_reports:
    TOTAL = "סה\"כ"
    st.subheader("דוחות מכירה")
    st.caption(f"המדידה מתחילה ב-{REPORT_START.strftime('%d/%m/%Y')} — נתונים קודמים לא נכללים.")

    rep_all = log_df[log_df["תאריך_dt"] >= REPORT_START].copy() if not log_df.empty else log_df.copy()
    today = pd.Timestamp.now().normalize()

    d1, d2 = st.columns(2)
    from_d = d1.date_input("מתאריך", value=REPORT_START.date(), min_value=REPORT_START.date(), key="rep_from")
    to_d = d2.date_input("עד תאריך", value=today.date(), min_value=REPORT_START.date(), key="rep_to")

    if rep_all.empty:
        rep = rep_all
    else:
        rep = rep_all[(rep_all["תאריך_dt"] >= pd.Timestamp(from_d)) &
                      (rep_all["תאריך_dt"] < pd.Timestamp(to_d) + pd.Timedelta(days=1))].copy()

    if rep.empty:
        st.info("אין מכירות בטווח שנבחר.")
    else:
        rep["אופן"] = rep["אופן תשלום"].astype(str).str.strip().replace("", "לא צוין")
        rep["_sale"] = rep["תאריך"].astype(str) + "|" + rep["לקוח"].astype(str)

        # עלות לפי שם יין (מהמלאי). רק שורות שנמצאה להן עלות חיובית נכללות ברווח.
        cost_col = next((c for c in inv_df.columns if str(c).strip() == "מחיר קניה"), None) if not inv_df.empty else None
        if cost_col:
            cost_map = {}
            for _, r in inv_df.iterrows():
                nm = str(r["שם היין"]).strip()
                cst = pd.to_numeric(r[cost_col], errors="coerce")
                if pd.notna(cst) and cst > 0 and nm not in cost_map:
                    cost_map[nm] = float(cst)
            rep["_cost"] = rep["שם היין"].astype(str).str.strip().map(cost_map)
        else:
            rep["_cost"] = float("nan")
        has_cost = rep["_cost"].notna()
        rep["_profit"] = (rep["מחיר"] - rep["_cost"]) * rep["כמות"]

        revenue = rep[TOTAL].sum()
        bottles = int(rep["כמות"].sum())
        n_sales = rep["_sale"].nunique()
        credit_rev = rep[rep["אופן"].str.contains("הקפה")][TOTAL].sum()

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("הכנסות", f"₪{revenue:,.0f}")
        m2.metric("בקבוקים", f"{bottles:,}")
        m3.metric("מספר מכירות", f"{n_sales:,}")
        m4.metric("ממוצע למכירה", f"₪{(revenue / n_sales if n_sales else 0):,.0f}")

        m5, m6, m7 = st.columns(3)
        m5.metric("מזומן/אשראי", f"₪{revenue - credit_rev:,.0f}")
        m6.metric("בהקפה", f"₪{credit_rev:,.0f}")
        m7.metric("חובות פתוחים (כרגע)", f"₪{total_debt:,.0f}")

        if has_cost.any():
            cov = rep.loc[has_cost, TOTAL].sum() / revenue * 100 if revenue else 0
            st.metric("רווח גולמי (על שורות עם מחיר קניה)", f"₪{rep.loc[has_cost, '_profit'].sum():,.0f}")
            st.caption(f"הרווח מחושב רק על {cov:.0f}% מההכנסות — ליינות בלי מחיר קניה בגיליון אין חישוב רווח. "
                       "העלות היא מחיר הקניה הנוכחי במלאי.")
        else:
            st.caption("אין מחירי קניה תואמים — לא ניתן לחשב רווח.")

        zero_rows = rep[rep["מחיר"] <= 0]
        if not zero_rows.empty:
            st.warning(f"{len(zero_rows)} שורות במחיר 0 בטווח (מתנה/טעות?): " +
                       ", ".join(zero_rows["שם היין"].astype(str).str.strip().unique()))

        st.markdown("#### לפי יום")
        daily = rep.assign(יום=rep["תאריך_dt"].dt.strftime("%Y-%m-%d")).groupby("יום").agg(
            מכירות=("_sale", "nunique"), בקבוקים=("כמות", "sum"), הכנסות=(TOTAL, "sum")).reset_index()
        st.dataframe(daily.sort_values("יום", ascending=False), width="stretch", hide_index=True)

        st.markdown("#### לפי יין")
        by_wine = rep.groupby("שם היין").agg(בקבוקים=("כמות", "sum"), הכנסות=(TOTAL, "sum")).reset_index()
        st.dataframe(by_wine.sort_values("הכנסות", ascending=False), width="stretch", hide_index=True)

        if not inv_df.empty:
            st.markdown("#### לפי יקב")
            winery_map = {str(r["שם היין"]).strip(): str(r["יקב"]).strip() for _, r in inv_df.iterrows()}
            rep["יקב"] = rep["שם היין"].astype(str).str.strip().map(winery_map).fillna("לא ידוע")
            by_w = rep.groupby("יקב").agg(בקבוקים=("כמות", "sum"), הכנסות=(TOTAL, "sum")).reset_index()
            st.dataframe(by_w.sort_values("הכנסות", ascending=False), width="stretch", hide_index=True)

        st.markdown("#### לפי לקוח")
        rep["לקוח להצגה"] = rep["לקוח"].astype(str).str.strip().replace("", NO_CUSTOMER)
        by_c = rep.groupby("לקוח להצגה").agg(מכירות=("_sale", "nunique"), בקבוקים=("כמות", "sum"),
                                              הכנסות=(TOTAL, "sum")).reset_index()
        st.dataframe(by_c.sort_values("הכנסות", ascending=False), width="stretch", hide_index=True)

        st.markdown("#### תנועות בטווח")
        shown = rep.drop(columns=["תאריך_dt", TOTAL, "מזהה לקוח", "אופן", "_sale", "_cost", "_profit",
                                  "יקב", "לקוח להצגה"], errors="ignore").iloc[::-1]
        st.dataframe(shown, width="stretch", hide_index=True)
