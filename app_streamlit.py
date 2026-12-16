# -*- coding: utf-8 -*-
# تشغيل:  streamlit run app_streamlit.py   (يجب أن يكون matcher_core.py بجانبه)
import re
from datetime import date

import pandas as pd
import streamlit as st

import matcher_core as mc
import balanced as be

st.set_page_config(page_title="مطابقة الأسماء", layout="wide")
st.markdown("### 👨‍💻 برمجة: محمد عبدالجليل")
st.title("🔐 نظام مطابقة الأسماء")

VERSION = "3.5"
st.caption(f"الإصدار {VERSION}")
_old = [f"{n} ({getattr(mod, 'VERSION', 'أقدم من 3.5')})"
        for n, mod in (("matcher_core.py", mc), ("balanced.py", be)) if getattr(mod, "VERSION", None) != VERSION]
if _old:
    st.error(f"❌ ملفات من إصدار مختلف: {'، '.join(_old)}. ارفع الملفات الثلاثة معاً من نفس الحزمة ثم اضغط Reboot app.")


def keep_long_numbers():
    """رقم بطاقة في خلية منسّقة كتاريخ: openpyxl يستبدله بخطأ فيضيع الرقم. نعيد الرقم نفسه"""
    from openpyxl.worksheet import _reader
    old = getattr(_reader, "from_excel", None)
    if old is None or getattr(old, "keeps_numbers", False):
        return

    def from_excel(value, *args, **kwargs):
        try:
            return old(value, *args, **kwargs)
        except (OverflowError, ValueError):
            return value
    from_excel.keeps_numbers = True
    _reader.from_excel = from_excel


@st.cache_data(show_spinner="جاري قراءة الملف...")
def load_excel(data: bytes, _name: str, sheet=0):
    from io import BytesIO
    keep_long_numbers()
    return pd.read_excel(BytesIO(data), sheet_name=sheet, dtype=object)


@st.cache_data(show_spinner=False)
def sheet_names(data: bytes, _name: str):
    from io import BytesIO
    return pd.ExcelFile(BytesIO(data)).sheet_names


# ============ طريقة عرض التاريخ (التاب الأخير) ============

DATE_ORIGINAL = "كما في ملفاتي الأصلية"
DATE_ORDERS = {                        # النص الظاهر في القائمة -> أجزاء التاريخ بالترتيب
    "سنة / شهر / يوم": ("yyyy", "mm", "dd"),
    "يوم / شهر / سنة": ("dd", "mm", "yyyy"),
    "شهر / يوم / سنة": ("mm", "dd", "yyyy"),
    "سنة / شهر": ("yyyy", "mm"),
    "شهر / سنة": ("mm", "yyyy"),
    "السنة فقط": ("yyyy",),
    DATE_ORIGINAL: None,
}
DATE_SEPS = {"/  مائلة": "/", "-  شارحة": "-", ".  نقطة": ".", "مسافة": " ", "بدون فاصل": ""}
TEXT_AUTO, TEXT_MDY, TEXT_DMY = "تلقائي", "شهر/يوم/سنة (7/28/1992)", "يوم/شهر/سنة (28/7/1992)"


def build_format(order, sep):
    """تنسيق الإكسل. الشرطة \\ قبل الفاصل تثبّته، وإلا بدّله ويندوز حسب إعدادات الجهاز"""
    parts = DATE_ORDERS[order]
    return None if parts is None else (f"\\{sep}" if sep else "").join(parts)


DEFAULT_DATE = "yyyy\\/mm\\/dd"
SYSTEM_DATE = "mm-dd-yy"               # تنسيق الإكسل الافتراضي: شكله يتبع إعدادات ويندوز


@st.cache_data(show_spinner=False)
def date_formats_of(data: bytes, _name: str):
    """تنسيق التاريخ لكل عمود في الورقة الأولى: {رقم العمود: تنسيق الإكسل}"""
    from io import BytesIO
    from openpyxl import load_workbook
    wb = load_workbook(BytesIO(data), read_only=True)
    found = {}
    for row in wb.worksheets[0].iter_rows(min_row=2, max_row=2000):
        for i, cell in enumerate(row):
            if i not in found and isinstance(cell.value, date):
                found[i] = cell.number_format
    wb.close()
    return found


def original_formats(file, df):
    """{اسم العمود: تنسيقه في الملف الأصلي}"""
    return {df.columns[i]: f for i, f in date_formats_of(file.getvalue(), file.name).items()
            if i < len(df.columns)}


def render_date(v, fmt):
    """عرض التاريخ على الشاشة بنفس تنسيق الإكسل"""
    if not isinstance(v, date) or pd.isna(v):
        return v
    if fmt == SYSTEM_DATE:
        fmt = DEFAULT_DATE
    fmt = re.sub(r'\[[^\]]*\]|[\\"]', "", fmt.split(";")[0])
    codes = {"yyyy": "%Y", "yy": "%y", "mmmm": "%B", "mmm": "%b", "mm": "%m", "dddd": "%A",
             "ddd": "%a", "dd": "%d", "hh": "%H", "ss": "%S", "am/pm": "%p"}

    def one(m):
        t = m.group(0).lower()
        if re.match(r"h+:mm", t):
            return v.strftime("%H:%M")
        if t in ("d", "m"):
            return str(v.day if t == "d" else v.month)
        return v.strftime(codes[t]) if t in codes else t
    return re.sub(r"(?i)am/pm|h+:mm|y+|m+|d+|h+|s+", one, fmt)


# ---- التواريخ المكتوبة كنص مثل 7/28/1992 ----

_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")
_HIDDEN = re.compile("[\u200e\u200f\u202a-\u202e\u2066-\u2069]")
_TEXT_DATE = re.compile(r"(\d{1,4})\s*([/\\.-])\s*(\d{1,2})\s*\2\s*(\d{1,4})(?:\s+0?0:00(?::00)?)?")


# مع «تصحيح التواريخ»: حرف L أو | مكان الشرطة المائلة، أو فاصلان مختلفان، مثل 23L7L2018 و8 l3l 1998
_SEP = r"(?:\s*([/\\.,،|lLI-])\s*|\s+)"
_LOOSE_DATE = re.compile(r"(\d{1,4})" + _SEP + r"(\d{1,2})" + _SEP + r"(\d{1,4})(?:\s+0?0:00(?::00)?)?")


def split_text_date(v, loose=False):
    """(الجزء الأول, الثاني, الثالث, الفاصل) أو None. السنة أربعة أرقام حصراً"""
    if not isinstance(v, str):
        return None
    if loose and split_text_date(v) is None:
        m = _LOOSE_DATE.fullmatch(_HIDDEN.sub("", v).translate(_DIGITS).strip())
        if not m:
            return None
        return split_text_date(f"{m[1]}/{m[3]}/{m[5]}")
    m = _TEXT_DATE.fullmatch(_HIDDEN.sub("", v).translate(_DIGITS).strip())
    if not m or (len(m[1]) == 4) == (len(m[4]) == 4) or len(m[1]) == 3 or len(m[4]) == 3:
        return None
    return int(m[1]), int(m[3]), int(m[4]), m[2]


def to_date(parts, month_first):
    a, b, c, _ = parts
    if a > 31:                         # السنة أولاً: سنة/شهر/يوم
        y, mo, d = a, b, c
    else:
        y, mo, d = (c, a, b) if month_first else (c, b, a)
        if mo > 12 >= d:               # رقم أكبر من 12 لا يكون شهراً: الترتيب محسوم
            mo, d = d, mo
    try:
        return pd.Timestamp(y, mo, d) if y >= 1900 else None
    except ValueError:
        return None


MIN_PROOF = 3                          # أقل عدد تواريخ من كل نوع قبل تصحيح المقلوب تلقائياً
FIX_SWAP = "🔄 قُلب اليوم والشهر"
FIX_SEP = "✏️ فاصل خاطئ"
FIX_YEAR = "⚠️ سنة فقط - أكمل اليوم والشهر"
FIX_ODD = "⚠️ سنة غير معقولة - راجع"
FIX_LEFT = "⚠️ غير مفهوم - صحّحه يدوياً"


def typed_year(v):
    """من كتب 2006 في خلية تاريخ يحفظها الإكسل 1905/06/28. يعيد 2006 أو None"""
    if isinstance(v, date) and v.year == 1905:
        n = (date(v.year, v.month, v.day) - date(1899, 12, 30)).days
        return n if 1950 <= n <= 2100 else None
    return None


def day_text(v):
    return f"{v.year}/{v.month:02d}/{v.day:02d}" if isinstance(v, date) else str(v)


@st.cache_data(show_spinner=False)
def file_order(_df, key):
    """ترتيب التواريخ النصية في الملف كله: True شهر أولاً، False يوم أولاً، None لا دليل.
    يُستعمل لعمود كل أرقامه 12 أو أقل، فمن كتب 28/7 في عمود يكتب بنفس الترتيب في غيره"""
    mdy = dmy = 0
    for i in range(_df.shape[1]):
        for v in _df.iloc[:, i]:
            if isinstance(v, str) and 8 <= len(v) <= 24:
                x = split_text_date(v, True)
                if x and x[0] <= 31:
                    mdy += x[1] > 12
                    dmy += x[0] > 12
    return None if mdy == dmy else mdy > dmy


@st.cache_data(show_spinner=False)
def read_text_dates(_values, key, order, fix=False, hint=None):
    """يحوّل عموداً فيه تواريخ نصية، ومع fix يصحح أخطاءه.
    key لتمييز العمود في الذاكرة. يعيد None إن لم يكن عمود تواريخ أو لا شيء فيه للتحويل"""
    filled = [v for v in _values if not pd.isna(v) and str(v).strip()]
    real = [v for v in filled if isinstance(v, date)]
    good = [v for v in real if typed_year(v) is None]
    parsed = [x for x in (split_text_date(v, fix) for v in filled) if x]
    if (len(parsed) + len(real)) * 2 < len(filled) or not (parsed or (fix and real)):
        return None
    short = [x for x in parsed if x[0] <= 31]
    mdy = sum(x[1] > 12 for x in short)
    dmy = sum(x[0] > 12 for x in short)
    # الدليل: العمود نفسه، ثم بقية الملف، ثم يوم/شهر مع تحذير
    auto = mdy > dmy if mdy != dmy else bool(hint)
    month_first = order == TEXT_MDY or (order == TEXT_AUTO and auto)
    # إكسل حوّل ما فهمه (اليوم ≤ 12) بعد قلب اليوم والشهر، وترك الباقي نصاً
    swapped = bool(good) and bool(short) and (mdy == len(short) or dmy == len(short)) \
        and all(v.day <= 12 for v in good)
    proven = swapped and len(short) >= MIN_PROOF and len(good) >= MIN_PROOF
    out, done, left, log = [], 0, 0, []
    limit = date.today().year + 1
    for i, v in enumerate(_values):
        new, kind = v, None
        if isinstance(v, str) and v.strip():
            x = split_text_date(v, fix)
            d = to_date(x, month_first) if x else None
            if d is None:
                left += 1
                kind = FIX_LEFT
            else:
                done += 1
                new = d
                kind = FIX_SEP if split_text_date(v) is None else None
        elif isinstance(v, date) and not pd.isna(v) and fix:
            if typed_year(v):
                new, kind = typed_year(v), FIX_YEAR
            elif proven and v.day != v.month:
                new, kind = v.replace(month=v.day, day=v.month), FIX_SWAP
        elif not pd.isna(v) and not isinstance(v, (str, date)):
            left += 1
            kind = FIX_LEFT
        if isinstance(new, date) and not pd.isna(new) and new.year > limit:
            kind = FIX_ODD
        out.append(new)
        if fix and kind:
            log.append((i, day_text(v), "" if kind == FIX_LEFT else day_text(new), kind))
    if not parsed and not log:
        return None
    sep = parsed[0][3] if parsed else "/"
    parts = ("yyyy", "m", "d") if not short else ("m", "d", "yyyy") if month_first else ("d", "m", "yyyy")
    return dict(
        values=out, done=done, left=left, month_first=month_first,
        short=bool(short), fmt=f"\\{sep}".join(parts),
        unsure=order == TEXT_AUTO and bool(short) and not mdy and not dmy and hint is None,
        mixed=bool(mdy and dmy), swapped=swapped, proven=proven, log=log)


def convert_text_dates(df, columns, file, order, fix=False):
    """يعيد (نسخة من الجدول بتواريخ حقيقية, {العمود: معلومات التحويل})"""
    info = {}
    hint = file_order(df, file.file_id) if columns else None
    for c in columns:
        if c in df.columns and not pd.api.types.is_numeric_dtype(df[c]) \
                and not pd.api.types.is_datetime64_any_dtype(df[c]):
            x = read_text_dates(df[c].tolist(), (file.file_id, str(c)), order, fix, hint)
            if x:
                info[c] = x
    if info:
        df = df.copy()
        for c, x in info.items():
            df[c] = pd.Series(x["values"], index=df.index, dtype=object)
    return df, info


def fix_report(parts):
    """جدول كل خلية صُححت أو تحتاج مراجعة. parts = [(اسم الملف, الجدول, عمود الاسم, info)]"""
    return pd.DataFrame(
        [{"الملف": where, "العمود": str(c), "رقم الصف": i + 2, "الاسم": df[name_col].iat[i],
          "قبل": old, "بعد": new, "التصحيح": kind}
         for where, df, name_col, info in parts for c, x in info.items() for i, old, new, kind in x["log"]],
        columns=["الملف", "العمود", "رقم الصف", "الاسم", "قبل", "بعد", "التصحيح"])


# ============ حذف صفوف قبل المطابقة (مثل العقود) ============

NO_COL = "— بدون حذف —"
BLANK = "(فارغ)"


def group_keys(series):
    """قيمة كل خلية بعد التطبيع: «ملاك » و«ملاك» قيمة واحدة"""
    keys = {v: mc.normalize_name(v) for v in series.dropna().unique()}
    return series.map(lambda v: keys.get(v, "") if not pd.isna(v) else "")


@st.cache_data(show_spinner=False)
def contract_column(_df, key):
    """عمود نوع التعيين إن وُجد: قيمه قليلة وفيها «عقد»"""
    for i, c in enumerate(_df.columns):
        values = _df.iloc[:, i].dropna().unique()
        if len(values) <= 20 and any("عقد" in mc.normalize_name(v).split() or "عقود" in mc.normalize_name(v)
                                     for v in values):
            return i
    return None


def choose_rows(box, df, file, where, key):
    """يعيد قائمة (True لكل صف يُحذف, اسم العمود) أو None"""
    auto = contract_column(df, file.file_id)
    cols = [NO_COL] + df.columns.tolist()
    # المفتاح يتبع الملف: عند رفع ملف آخر يُعاد اكتشاف العمود
    col = box.selectbox(f"العمود في {where}:", cols, index=0 if auto is None else auto + 1,
                        key=f"{key}_col_{file.file_id}")
    if col == NO_COL:
        return None
    keys = group_keys(df[col])
    counts = keys.value_counts()
    if len(counts) > 50:
        box.caption("⚠️ قيم هذا العمود كثيرة. اختر عموداً مثل «ملاك / عقد».")
        return None
    names = {"": BLANK}
    for k_, v in zip(keys, df[col]):
        names.setdefault(k_, str(v).strip())
    drop = box.multiselect("احذف الصفوف التي قيمتها:", counts.index.tolist(),
                           format_func=lambda x: f"{names[x]} ({counts[x]:,})",
                           key=f"{key}_val_{file.file_id}_{col}")
    if not drop:
        return None
    mask = keys.isin(drop)
    box.caption(f"🧹 يُحذف {int(mask.sum()):,} ويبقى {int((~mask).sum()):,}")
    return mask, col


def show_text_date_notes(info, where, fix=False):
    for c, x in info.items():
        msg = f"📅 «{c}» في {where}: حُوّل {x['done']:,} تاريخ مكتوب كنص"
        if x["short"]:
            msg += " (قُرئ: " + ("شهر/يوم/سنة" if x["month_first"] else "يوم/شهر/سنة") + ")"
        if x["left"]:
            msg += f"، وبقي {x['left']:,} كما هو لأنه غير مفهوم"
        if x["done"]:
            st.caption(msg)
        if x["unsure"]:
            st.warning(f"⚠️ «{c}» في {where}: كل الأرقام 12 أو أقل، فلا يمكن معرفة اليوم من الشهر، فقُرئ يوم/شهر/سنة. "
                       "حدّد الترتيب من «ترتيب التواريخ النصية».")
        if x["mixed"]:
            st.warning(f"⚠️ «{c}» في {where}: فيه ترتيبان مختلطان (7/28 و28/7). "
                       "التواريخ التي يومها 12 أو أقل تحتاج تدقيقاً.")
        if x["swapped"] and not (fix and x["proven"]):
            st.warning(f"⚠️ «{c}» في {where}: خليط من تواريخ حقيقية يومها كله 12 أو أقل وتواريخ نصية. "
                       "غالباً قلب الإكسل اليوم والشهر في الحقيقية عند إدخالها. "
                       + ("شغّل «تصحيح التواريخ» لإعادتها." if x["proven"] else
                          "عددها قليل لا يكفي للتصحيح التلقائي، فدقّقها مع الأصل."))


def show_table(container, df, fmt_of=None):
    """عرض فقط: تحويل لنص لتجنب أخطاء Arrow مع الأعمدة المختلطة (لا يؤثر على ملف الإكسل)"""
    view = df.copy()
    for i, c in enumerate(view.columns if fmt_of else []):
        if view.dtypes.iloc[i] == object or pd.api.types.is_datetime64_any_dtype(view.dtypes.iloc[i]):
            view[c] = view[c].astype(object).map(lambda v, f=fmt_of(c): render_date(v, f))
    for c in view.columns:
        if pd.api.types.is_datetime64_any_dtype(view[c]):
            view[c] = view[c].dt.strftime("%Y/%m/%d")
    for i, c in enumerate(view.columns):    # 197379622563.0 ← 197379622563
        if view.dtypes.iloc[i] == object or pd.api.types.is_float_dtype(view.dtypes.iloc[i]):
            view[c] = pd.Series([int(v) if isinstance(v, float) and v.is_integer() else v for v in view[c]],
                                index=view.index, dtype=object)
    view = view.astype(str).replace({"nan": "", "None": "", "NaT": ""})
    try:
        container.dataframe(view, width="stretch")
    except TypeError:  # إصدارات Streamlit القديمة
        container.dataframe(view, use_container_width=True)


def lead_columns(df):
    """الاسم الأصلي، ثم الاسم المطابق، ثم نسبة تشابه الاسم (اسم عمودها يختلف بين المحركين)"""
    return [c for c in ("الاسم الأصلي", "الاسم المطابق", "تشابه الاسم", "نسبة التطابق", "نسبة تطابق الاسم")
            if c in df.columns]


def names_first(df):
    """الاسم المطابق والنسبة بجانب الاسم الأصلي مباشرة"""
    if df is None or "الاسم الأصلي" not in df.columns:
        return df
    lead = lead_columns(df)
    pos = list(df.columns).index("الاسم الأصلي")
    before = [c for c in df.columns[:pos] if c not in lead]
    return df[before + lead + [c for c in df.columns[pos:] if c not in lead]]


def file_columns_pos(df):
    """موضع أعمدة ملف الأسماء: بعد الاسمين والنسبة"""
    return list(df.columns).index(lead_columns(df)[-1]) + 1


def add_file_columns(res, names_df, cols):
    """إدراج أعمدة ملف الأسماء بعد الاسمين والنسبة (صفوف النتائج بنفس ترتيب ملف الأسماء)"""
    out = res.copy()
    pos = file_columns_pos(out)
    for i, c in enumerate(cols):
        name = c if c not in out.columns else f"{c} (ملف الأسماء)"
        while name in out.columns:
            name += " "
        out.insert(pos + i, name, names_df[c].values)
    return out


def finish_excel(xls_bytes, fmt_of, reports=()):
    """تنسيق التواريخ حسب الاختيار (تبقى تواريخ حقيقية) + الورقة من اليمين لليسار"""
    from io import BytesIO
    from openpyxl import load_workbook
    wb = load_workbook(BytesIO(xls_bytes))
    for ws in wb.worksheets:
        ws.sheet_view.rightToLeft = True
        fmts = [fmt_of(cell.value) for cell in ws[1]]
        for row in ws.iter_rows(min_row=2):
            for cell, fmt in zip(row, fmts):
                if cell.is_date:
                    cell.number_format = fmt
                elif isinstance(cell.value, (int, float)) and abs(cell.value) >= 1e9 and cell.value % 1 == 0:
                    cell.number_format = "0"      # رقم بطاقة أو حساب: كاملاً بدل 1.98E+11
    for title, report in reports:
        if report is None or report.empty:
            continue
        ws = wb.create_sheet(title)
        ws.sheet_view.rightToLeft = True
        ws.freeze_panes = "A2"
        ws.append(list(report.columns))
        for row in report.itertuples(index=False, name=None):
            ws.append(["" if pd.isna(v) else v for v in row])
            fill = mc.ORANGE if "⚠️" in str(row[-1]) else mc.YELLOW
            for cell in ws[ws.max_row]:
                cell.fill = fill
                if cell.data_type == "f":
                    cell.data_type = "s"
        mc._autofit(ws)
    out = BytesIO()
    wb.save(out)
    return out.getvalue()


def names_section(prefix="", with_file_cols=False):
    """التاب الأول (prefix فارغ) والتاب الرابع (with_file_cols=True) بنفس المنطق تماماً"""
    k = lambda s: prefix + s

    if with_file_cols:
        st.subheader("📑 مطابقة مع جلب أعمدة من الملفين")
        st.caption("نفس مطابقة التاب الأول، وتختار أيضاً أعمدة من ملف الأسماء لتظهر بجانب أعمدة القاعدة.")
    else:
        st.subheader("📋 مطابقة الأسماء العامة")

    c1, c2, c3 = st.columns(3)
    with c1:
        file1 = st.file_uploader("📄 ملف الأسماء", type="xlsx", key=k("file1_name"))
    with c2:
        file2 = st.file_uploader("📊 القاعدة الأولى (الملاك)", type="xlsx", key=k("file2_name"))
    with c3:
        file3 = st.file_uploader("📊 القاعدة الثانية (العقود) - اختياري", type="xlsx", key=k("file3_name"))

    if file1 and file2:
        try:
            names_df = load_excel(file1.getvalue(), file1.name)
            db1 = load_excel(file2.getvalue(), file2.name)
            db2 = load_excel(file3.getvalue(), file3.name) if file3 else None
        except Exception as e:
            st.error(f"❌ تعذّرت قراءة أحد الملفات: {e}")
            return

        two_db = db2 is not None
        st.markdown("---")
        st.subheader("⚙️ إعدادات المطابقة")

        if two_db:
            l1, l2 = st.columns(2)
            label1 = l1.text_input("اسم القاعدة الأولى:", "الملاك", key=k("label1")).strip() or "الملاك"
            label2 = l2.text_input("اسم القاعدة الثانية:", "العقود", key=k("label2")).strip() or "العقود"
            if label1 == label2:
                label2 += " 2"
        else:
            label1, label2 = "الملاك", "العقود"

        cols = st.columns(3 if two_db else 2)
        name_col_file = cols[0].selectbox("🔹 عمود الاسم في ملف الأسماء:",
                                          names_df.columns.tolist(), key=k("name_col_file_tab1"))
        name_col_db = cols[1].selectbox(f"🔹 عمود الاسم في {label1}:",
                                        db1.columns.tolist(), key=k("name_col_db_tab1"))
        name_col_db2 = cols[2].selectbox(f"🔹 عمود الاسم في {label2}:",
                                         db2.columns.tolist(), key=k("name_col_db2")) if two_db else None

        st.markdown("---")
        use_second_column = st.checkbox("➕ إضافة عمود ثانٍ للمطابقة (مثل اسم المدرسة)",
                                        key=k("use_second_col_tab1"))
        second_col_file = second_col_db = second_col_db2 = None
        if use_second_column:
            cols = st.columns(3 if two_db else 2)
            second_col_file = cols[0].selectbox(
                "🔸 العمود الثاني في ملف الأسماء:",
                [c for c in names_df.columns if c != name_col_file], key=k("second_col_file_tab1"))
            second_col_db = cols[1].selectbox(
                f"🔸 العمود الثاني في {label1}:",
                [c for c in db1.columns if c != name_col_db], key=k("second_col_db_tab1"))
            if two_db:
                second_col_db2 = cols[2].selectbox(
                    f"🔸 العمود الثاني في {label2}:",
                    [c for c in db2.columns if c != name_col_db2], key=k("second_col_db2"))

        st.markdown("---")
        file_columns = []
        if with_file_cols:
            excl_f = {name_col_file, second_col_file if use_second_column else None}
            file_columns = st.multiselect("📎 اختر الأعمدة المراد إبقاؤها من ملف الأسماء:",
                                          [c for c in names_df.columns if c not in excl_f],
                                          key=k("file_cols"))

        excl1 = {name_col_db, second_col_db}
        available = [c for c in db1.columns if c not in excl1]
        if two_db:
            excl2 = {name_col_db2, second_col_db2}
            available += [c for c in db2.columns if c not in excl2 and c not in available]
        selected_columns = st.multiselect("📌 اختر الأعمدة المراد جلبها من قاعدة البيانات:",
                                          available, key=k("cols_tab1"))
        if two_db and selected_columns:
            only1 = [c for c in selected_columns if c not in db2.columns]
            only2 = [c for c in selected_columns if c not in db1.columns]
            if only1:
                st.caption(f"ℹ️ موجودة في {label1} فقط: {'، '.join(map(str, only1))}")
            if only2:
                st.caption(f"ℹ️ موجودة في {label2} فقط: {'، '.join(map(str, only2))}")

        text_order, info_f, info_1, info_2 = None, {}, {}, {}
        fix_dates, date_log, dropped, drop_sig = False, None, None, None
        masks = {}
        if with_file_cols and st.toggle("🧹 حذف صفوف قبل المطابقة (مثل العقود)", key=k("drop_rows"),
                                        help="لا يغيّر ملفاتك الأصلية. الصفوف المحذوفة تُرفق في ورقة مستقلة للمراجعة."):
            sources = [("ملف الأسماء", names_df, file1), (label1, db1, file2)] + ([(label2, db2, file3)] if two_db else [])
            for i, (box, (where, df, f)) in enumerate(zip(st.columns(len(sources)), sources)):
                masks[i] = choose_rows(box, df, f, where, k(f"drop{i}"))
        if with_file_cols:
            d1, d2, d3 = st.columns(3)
            date_order = d1.selectbox("📅 طريقة عرض التاريخ:", list(DATE_ORDERS), key=k("date_fmt"),
                                      help="للجدول وملف الإكسل. يمكن تغييرها بعد المطابقة بدون إعادتها.")
            date_sep = d2.selectbox("➗ الفاصل:", list(DATE_SEPS), key=k("date_sep"),
                                    disabled=date_order in (DATE_ORIGINAL, "السنة فقط"))
            text_order = d3.selectbox("🔤 ترتيب التواريخ النصية في ملفاتك:",
                                      [TEXT_AUTO, TEXT_MDY, TEXT_DMY], key=k("text_order"),
                                      help="للتواريخ المكتوبة كنص فقط. تغييره يتطلب إعادة المطابقة.")
            fix_dates = st.toggle(
                "🛠️ تصحيح التواريخ", key=k("fix_dates"),
                help="يعيد التواريخ التي قلب الإكسل يومها وشهرها (عند وجود دليل كافٍ في العمود)، "
                     "ويفهم الفاصل الخاطئ مثل 23L7L2018، ويكشف السنة المكتوبة وحدها والسنة غير المعقولة. "
                     "يعمل على الأعمدة المختارة، ولا يغيّر ملفاتك الأصلية.")
            names_df, info_f = convert_text_dates(names_df, file_columns, file1, text_order, fix_dates)
            db1, info_1 = convert_text_dates(db1, selected_columns, file2, text_order, fix_dates)
            if two_db:
                db2, info_2 = convert_text_dates(db2, selected_columns, file3, text_order, fix_dates)
            show_text_date_notes(info_f, "ملف الأسماء", fix_dates)
            show_text_date_notes(info_1, label1, fix_dates)
            show_text_date_notes(info_2, label2, fix_dates)
            if fix_dates:
                date_log = fix_report([("ملف الأسماء", names_df, name_col_file, info_f),
                                       (label1, db1, name_col_db, info_1)]
                                      + ([(label2, db2, name_col_db2, info_2)] if two_db else []))

            # الحذف بعد تصحيح التواريخ: الصفوف المحذوفة تفيد كدليل على ترتيب التاريخ. الفهرس يبقى ليدل على رقم الصف
            lost = []
            for i, choice in masks.items():
                if choice is None:
                    continue
                mask, col = choice
                where, df, name_col = [("ملف الأسماء", names_df, name_col_file), (label1, db1, name_col_db),
                                       (label2, db2, name_col_db2)][i]
                gone = df[mask]
                lost.append(pd.DataFrame({"الملف": where, "رقم الصف": gone.index + 2,
                                          "الاسم": gone[name_col].values, "العمود": str(col),
                                          "القيمة": gone[col].values}))
                if date_log is not None:
                    date_log = date_log[~((date_log["الملف"] == where)
                                          & date_log["رقم الصف"].isin(gone.index + 2))]
                if i == 0:
                    names_df = df[~mask]
                elif i == 1:
                    db1 = df[~mask]
                else:
                    db2 = df[~mask]
            if lost:
                dropped = pd.concat(lost, ignore_index=True)
                drop_sig = tuple(zip(dropped["الملف"], dropped["رقم الصف"]))
            if date_log is not None:
                if date_log.empty:
                    st.caption("🛠️ لا توجد أخطاء تواريخ في الأعمدة المختارة.")
                else:
                    counts = date_log["التصحيح"].value_counts()
                    with st.expander("🛠️ نتيجة التصحيح: " + "، ".join(f"{t} ({n:,})" for t, n in counts.items())):
                        st.caption("راجعها قبل المطابقة. تُرفق كاملة في ورقة «تصحيح التواريخ» داخل ملف التحميل.")
                        show_table(st, date_log.head(1000))

        st.markdown("---")
        dual = bool(use_second_column and second_col_file and second_col_db
                    and (second_col_db2 or not two_db))

        engine=st.radio("محرك المطابقة", [be.PLUS,be.BASE,be.COMPARE],horizontal=True,key=k("engine"))
        inline=False
        if engine!=be.BASE:
            inline=st.checkbox("عرض أقوى منافس بجانب النتيجة الرئيسية",key=k("inline"))
            st.caption("ورقة تفاصيل المنافسين تُرفق تلقائياً عند وجود بدائل. في التعادل تعرض كل السجلات وتُترك بيانات الاختيار فارغة. اختر الآيبان ضمن الأعمدة المطلوبة.")
            if engine==be.COMPARE:
                st.info("المقارنة تشغّل المحرك الأصلي أيضاً وقد تستغرق وقتاً أطول. تشمل الفروق جميع الأعمدة المختارة.")
        sig = (engine,inline,file1.file_id, file2.file_id, file3.file_id if file3 else None, label1, label2,
               name_col_file, name_col_db, name_col_db2, dual, second_col_file, second_col_db,
               second_col_db2, tuple(selected_columns), tuple(file_columns), text_order, fix_dates, drop_sig)

        if st.button("🚀 بدء المطابقة", key=k("match_names_btn")):
            bar = st.progress(0.0, text="جاري المطابقة...")

            def cb(done, total):
                bar.progress(min(done / max(total, 1), 1.0), text=f"جاري المطابقة... {done:,} / {total:,}")

            try:
                extras=[]
                if names_df.empty:
                    raise ValueError("ملف الأسماء فارغ" if dropped is None else "لم يبقَ أي صف في ملف الأسماء بعد الحذف")
                if db1.empty or (two_db and db2.empty):
                    raise ValueError("لم يبقَ أي صف في إحدى القاعدتين")
                if use_second_column and not dual:
                    raise ValueError("اختر العمود الثاني في كل الملفات أو ألغِ تفعيله")
                if engine!=be.BASE:
                    dbs=[(label1,db1,name_col_db,second_col_db)]
                    if two_db:
                        dbs.append((label2,db2,name_col_db2,second_col_db2))
                    res,rivals,conf=be.run(names_df,dbs,name_col_file,second_col_file,selected_columns,
                        mc._sub_progress(cb,0,2) if engine==be.COMPARE else cb,inline)
                    extras.append((be.OPTIONS,rivals))
                    if two_db:
                        com=mc.cross_database_names(db1,db2,name_col_db,name_col_db2,label1,label2,second_col_db,second_col_db2)
                        extras.extend([("تعارض بين القاعدتين",conf),("أسماء مشتركة بين القاعدتين",com)])
                    else:
                        com=None
                    if engine==be.COMPARE:
                        old=be.original(names_df,dbs,name_col_file,second_col_file,selected_columns,mc._sub_progress(cb,1,2))
                        delta=be.compare(old,res,selected_columns,label1)
                        extras.extend([("مقارنة المحركين",delta),("نتائج الأصلي",old)])
                    res = names_first(res)
                    if file_columns:
                        res=add_file_columns(res,names_df,file_columns)
                    bar.progress(1.,text="تجهيز أوراق النتائج...")
                    extras=[(t,names_first(d)) for t,d in extras]
                    xls=be.export([("النتائج",res)]+extras)
                elif two_db:
                    res, conf, com = mc.match_two_databases(
                        names_df, db1, db2, name_col_file, name_col_db, name_col_db2,
                        label1, label2,
                        second_col_file if dual else None, second_col_db if dual else None,
                        second_col_db2 if dual else None, selected_columns, cb)
                    res = names_first(res)
                    if file_columns:
                        res = add_file_columns(res, names_df, file_columns)
                    bar.progress(1.0, text="جاري تجهيز ملف الإكسل...")
                    xls = mc.to_excel_two_db(res, conf, com, dual).getvalue()
                elif dual:
                    res = mc.match_names_dual(names_df, db1, name_col_file, name_col_db,
                                              second_col_file, second_col_db, selected_columns, cb)
                    res = names_first(res)
                    if file_columns:
                        res = add_file_columns(res, names_df, file_columns)
                    conf = com = None
                    xls = mc.to_excel_dual(res).getvalue()
                else:
                    res = mc.match_names(names_df, db1, name_col_file, name_col_db,
                                         selected_columns, cb)
                    res = names_first(res)
                    if file_columns:
                        res = add_file_columns(res, names_df, file_columns)
                    conf = com = None
                    xls = mc.to_excel_basic(res).getvalue()
                orig = {}
                if with_file_cols:   # تنسيقات الأعمدة الأصلية لخيار «كما في ملفاتي الأصلية»
                    f1, f2 = original_formats(file2, db1), original_formats(file3, db2) if two_db else {}
                    f1 = {**{c: x["fmt"] for c, x in info_1.items()}, **f1}
                    f2 = {**{c: x["fmt"] for c, x in info_2.items()}, **f2}
                    orig = {**f2, **f1}
                    orig.update({f"{c} - {label1}": f for c, f in f1.items()})
                    orig.update({f"{c} - {label2}": f for c, f in f2.items()})
                    ff = {**{c: x["fmt"] for c, x in info_f.items()}, **original_formats(file1, names_df)}
                    for key,fmt in list(orig.items()):
                        for pre in ("بيانات | ","قديم | ","مطور | ","المنافس | بيانات | "):
                            orig[pre+str(key)]=fmt
                    pos = file_columns_pos(res)
                    for c, shown in zip(file_columns, res.columns[pos:]):
                        orig[shown] = ff.get(c, DEFAULT_DATE)
                st.session_state[k("result")] = dict(res=res, conf=conf, com=com, xls=xls,
                                                     dual=dual, two_db=two_db, sig=sig,
                                                     orig=orig, ready={}, extras=extras)
                bar.empty()
            except Exception as e:
                bar.empty()
                st.session_state.pop(k("result"), None)
                st.error(f"❌ حدث خطأ أثناء المطابقة: {e}")

        # النتائج محفوظة في الجلسة: لا تختفي عند الضغط على زر التحميل
        r = st.session_state.get(k("result"))
        if r and r["sig"] != sig:
            st.info("ℹ️ تغيّرت الإعدادات أو الملفات - اضغط «بدء المطابقة» لإعادة المطابقة.")
            r = None
        if r:
            st.success("✅ تمت المطابقة بنجاح!")
            if engine!=be.BASE:
                stats={"عدد الصفوف":len(r["res"]),**r["res"][be.LEVEL].value_counts().to_dict()}
                for metric,(key_,v) in zip(st.columns(len(stats)),stats.items()):
                    metric.metric(key_,f"{v:,}")
                st.caption("تشابه الاسم نسبة نصية. راجع كل ترشيح أو تعارض قبل استخدام البيانات. عدد المنافسين عند التعادل يشمل جميع الخيارات.")
                for title,table in r["extras"]:
                    if title=="مقارنة المحركين":
                        st.write("نتيجة المقارنة",table["المقارنة"].value_counts().to_dict())
            else:
                stats = mc.summary(r["res"], r["dual"], r["two_db"])
                for col, (key_, v) in zip(st.columns(len(stats)), stats.items()):
                    col.metric(key_, f"{v:,}")
                legend = "🟢 تطابق الاثنين &nbsp; 🟡 تطابق واحد &nbsp; " if r["dual"] else ""
                legend += "🟠 تحقق يدوي &nbsp; 🔵 مرشح قريب &nbsp; 🔴 لا تطابق"
                if r["two_db"]:
                    legend += " &nbsp; 🟣 موجود في القاعدتين"
                st.markdown("💡 **ألوان الإكسل:** " + legend)
    
            fmt_of, xls = None, r["xls"]
            if with_file_cols:
                chosen = build_format(date_order, DATE_SEPS[date_sep])
                fmt_of = lambda c: chosen or r["orig"].get(c, DEFAULT_DATE)
                if chosen not in r["ready"]:
                    with st.spinner("جاري تنسيق التواريخ..."):
                        r["ready"] = {chosen: finish_excel(r["xls"], fmt_of, [
                            ("تصحيح التواريخ", date_log), ("الصفوف المحذوفة", dropped)])}
                xls = r["ready"][chosen]

            if engine!=be.BASE:
                tables=[("النتائج",r["res"])]+r["extras"]
                tabs=st.tabs([f"{t} ({len(d):,})" for t,d in tables])
                for tab,(title,table) in zip(tabs,tables):
                    if table.empty:
                        tab.caption("لا توجد نتائج")
                        continue
                    if title=="النتائج":
                        filt=tab.multiselect("تصفية الثقة للعرض فقط",table[be.LEVEL].unique(),key=k("levels"))
                        if filt:
                            table=table[table[be.LEVEL].isin(filt)]
                    if title=="مقارنة المحركين" and tab.checkbox("الفروقات فقط",True,key=k("diff")):
                        table=table[table["المقارنة"]!="نفس البيانات"]
                    if len(table)>1000:
                        tab.caption("معاينة أول 1000 صف من التحديد. التحميل يشمل جميع الصفوف.")
                    show_table(tab,table.head(1000),fmt_of)
            elif r["two_db"]:
                t1, t2, t3 = st.tabs([
                    "📋 النتائج",
                    f"🟣 تعارض بين القاعدتين ({len(r['conf']):,})",
                    f"👥 أسماء مشتركة بين القاعدتين ({len(r['com']):,})"])
                show_table(t1, r["res"], fmt_of)
                show_table(t2, r["conf"], fmt_of)
                show_table(t3, r["com"], fmt_of)
            else:
                show_table(st, r["res"], fmt_of)

            st.download_button("⬇️ تحميل النتائج", xls,
                               file_name="نتائج_المطابقة.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               key=k("download"))



def duplicates_section():
    st.subheader("🔁 استخراج المكررات")
    st.caption("نفس التطبيع ونفس منطق المطابقة: أحمد/احمد، عبدالله/عبد الله، الكشيدة والتشكيل، "
               "فرق النقاط وتبديل الحرفين، والاسم مع لقب زائد.")
    mode = st.radio("نوع الفحص:", ["📄 ملف واحد (المكررات داخل الملف)",
                                   "📄📄 ملفان (المشترك بينهما + المكررات داخل كل ملف)"],
                    horizontal=True, key="dup_mode")
    two = mode.startswith("📄📄")

    c = st.columns(2)
    f1 = c[0].file_uploader("📄 الملف الأول", type="xlsx", key="dup_file1")
    f2 = c[1].file_uploader("📄 الملف الثاني", type="xlsx", key="dup_file2") if two else None
    if not f1 or (two and not f2):
        return
    try:
        d1 = load_excel(f1.getvalue(), f1.name)
        d2 = load_excel(f2.getvalue(), f2.name) if two else None
    except Exception as e:
        st.error(f"❌ تعذّرت قراءة أحد الملفات: {e}")
        return

    st.markdown("---")
    if two:
        l1, l2 = st.columns(2)
        label1 = l1.text_input("اسم الملف الأول:", "الملف الأول", key="dup_l1").strip() or "الملف الأول"
        label2 = l2.text_input("اسم الملف الثاني:", "الملف الثاني", key="dup_l2").strip() or "الملف الثاني"
        if label1 == label2:
            label2 += " 2"
    c = st.columns(2)
    col1 = c[0].selectbox("🔹 عمود الاسم في الملف الأول:", d1.columns.tolist(), key="dup_col1")
    col2 = c[1].selectbox("🔹 عمود الاسم في الملف الثاني:", d2.columns.tolist(),
                          key="dup_col2") if two else None
    check_near = st.checkbox("≈ البحث عن الأسماء المتشابهة أيضاً (أبطأ في الملفات الكبيرة)",
                             value=True, key="dup_near")

    sig = (mode, f1.file_id, f2.file_id if f2 else None, col1, col2, check_near,
           (label1, label2) if two else None)

    if st.button("🚀 استخراج المكررات", key="dup_btn"):
        bar = st.progress(0.0, text="جاري الفحص...")

        def cb(done, total):
            bar.progress(min(done / max(total, 1), 1.0), text=f"جاري الفحص... {done:,} / {total:,}")

        try:
            if two:
                sheets, stats = mc.compare_files(d1, d2, col1, col2, label1, label2, check_near, cb)
            else:
                sheets, stats = mc.duplicates_report(d1, col1, check_near, cb)
            bar.progress(1.0, text="جاري تجهيز ملف الإكسل...")
            xls = mc.to_excel_sheets(sheets).getvalue()
            st.session_state["dup_result"] = dict(sheets=sheets, stats=stats, xls=xls, sig=sig)
            bar.empty()
        except Exception as e:
            bar.empty()
            st.session_state.pop("dup_result", None)
            st.error(f"❌ حدث خطأ أثناء الفحص: {e}")

    r = st.session_state.get("dup_result")
    if r and r["sig"] != sig:
        st.info("ℹ️ تغيّرت الإعدادات أو الملفات - اضغط «استخراج المكررات» لإعادة الفحص.")
        r = None
    if not r:
        return

    st.success("✅ تم الفحص بنجاح!")
    items = list(r["stats"].items())
    for i in range(0, len(items), 5):
        for col, (k, v) in zip(st.columns(5), items[i:i + 5]):
            col.metric(k, f"{v:,}")
    st.markdown("💡 **ألوان الإكسل:** 🟠 مكرر تام / تحقق يدوي &nbsp; 🔵 مشابه أو مرشح قريب &nbsp; "
                "🟢 موجود في الاثنين &nbsp; 🔴 غير موجود &nbsp; 🟡 زوج متشابه")
    tabs = st.tabs([f"{name} ({len(df):,})" for name, df, _, _ in r["sheets"]])
    for t, (_, df, _, _) in zip(tabs, r["sheets"]):
        show_table(t, df)
    st.download_button("⬇️ تحميل النتائج", r["xls"], file_name="المكررات.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       key="dup_download")


ADD_ONE = "📄 ملف واحد بورقتين"
ADD_TWO = "📄📄 ملفان منفصلان"


def added_section():
    st.subheader("➕ استخراج المضاف وتدقيق الشهر")
    st.caption("للحالة: نسخة قديمة، ونسخة جديدة فيها القديم + إضافات لا تعرف مكانها. "
               "يستخرج الإضافات تلقائياً ثم يفحص كل اسم مضاف: جديد فعلاً، أم مكرر، أم تعديل إملائي لاسم قديم.")
    mode = st.radio("مصدر النسختين:", [ADD_ONE, ADD_TWO], horizontal=True, key="add_mode")

    if mode == ADD_ONE:
        f = st.file_uploader("📄 الملف (فيه الورقتان)", type="xlsx", key="add_file")
        if not f:
            return
        try:
            names = sheet_names(f.getvalue(), f.name)
        except Exception as e:
            st.error(f"❌ تعذّرت قراءة الملف: {e}")
            return
        if len(names) < 2:
            st.warning("⚠️ الملف فيه ورقة واحدة فقط - اختر «ملفان منفصلان» أو أضف الورقة الثانية.")
            return
        c = st.columns(2)
        s_old = c[0].selectbox("🗂️ الورقة القديمة:", names, index=0, key="add_s_old")
        s_new = c[1].selectbox("🗂️ الورقة الجديدة:", names, index=1, key="add_s_new")
        if s_old == s_new:
            st.warning("⚠️ اختر ورقتين مختلفتين.")
            return
        src_old, src_new = (f, s_old), (f, s_new)
    else:
        c = st.columns(2)
        f_old = c[0].file_uploader("📄 الملف القديم", type="xlsx", key="add_f_old")
        f_new = c[1].file_uploader("📄 الملف الجديد", type="xlsx", key="add_f_new")
        if not f_old or not f_new:
            return
        src_old, src_new = (f_old, 0), (f_new, 0)

    try:
        old = load_excel(src_old[0].getvalue(), src_old[0].name, src_old[1])
        new = load_excel(src_new[0].getvalue(), src_new[0].name, src_new[1])
    except Exception as e:
        st.error(f"❌ تعذّرت قراءة البيانات: {e}")
        return

    st.markdown("---")
    c = st.columns(2)
    c[0].caption(f"القديم: {len(old):,} صف")
    c[1].caption(f"الجديد: {len(new):,} صف")
    col_old = c[0].selectbox("🔹 عمود الاسم في القديم:", old.columns.tolist(), key="add_col_old")
    new_cols = new.columns.tolist()
    col_new = c[1].selectbox("🔹 عمود الاسم في الجديد:", new_cols,
                             index=new_cols.index(col_old) if col_old in new_cols else 0,
                             key="add_col_new")
    if len(new) < len(old):
        st.warning("⚠️ الورقة «الجديدة» أصغر من «القديمة» - تأكد أنك لم تعكسهما.")
    full = st.checkbox("🧾 تدقيق شهري كامل لقائمة الجديد (المكرر داخل القائمة كلها، أخطاء الكتابة، "
                       "الأسماء الثلاثية، من خرج من القائمة)", value=True, key="add_full")
    check_near = st.checkbox("≈ البحث عن الأسماء المتشابهة أيضاً"
                             + (" (عدة دقائق في الملفات الكبيرة)" if full else ""),
                             value=True, key="add_near")

    ids=(None,None)
    if st.checkbox("استخدم معرفاً ثابتاً للموظف لتحديد المضاف والمحذوف",key="use_id"):
        ai,bi=st.columns(2)
        ia=ai.selectbox("المعرف في القديم",list(old.columns),key="oldid")
        ib=bi.selectbox("المعرف في الجديد",list(new.columns),index=list(new.columns).index(ia) if ia in new else 0,key="newid")
        ids=(ia,ib)
        if any(df[c].astype("string").fillna("").str.strip().eq("").any() for df,c in ((old,ia),(new,ib))):
            st.warning("توجد معرفات فارغة. أكملها أو ألغِ استخدام المعرف لتجنب فروق وهمية.")
            return
    st.caption("بدون معرّف تتم المقارنة بالاسم. عند تكرار المفتاح يكون رقم الصف الزائد تقديرياً. تغييرات الحقول تُفحص للمفاتيح الفريدة في الشهرين فقط.")
    fields=st.multiselect("حقول تدقيق التغييرات مثل الآيبان والمدرسة والراتب", [x for x in old if x in new and x not in ids],key="changes")
    sig = (ids,tuple(fields),mode, src_old[0].file_id, src_old[1], src_new[0].file_id, src_new[1],
           col_old, col_new, check_near, full)

    if st.button("🚀 استخراج المضاف", key="add_btn"):
        bar = st.progress(0.0, text="جاري الفحص...")

        def cb(done, total):
            bar.progress(min(done / max(total, 1), 1.0), text=f"جاري الفحص... {done:,} / {total:,}")

        try:
            fn = mc.monthly_audit if full else mc.extract_added
            sheets, stats = fn(old, new, col_old, col_new, "القديم", "الجديد", check_near, cb,ids,[(x,x) for x in fields])
            bar.progress(1.0, text="جاري تجهيز ملف الإكسل...")
            xls = mc.to_excel_sheets(sheets).getvalue()
            st.session_state["add_result"] = dict(sheets=sheets, stats=stats, xls=xls, sig=sig, full=full)
            bar.empty()
        except Exception as e:
            bar.empty()
            st.session_state.pop("add_result", None)
            st.error(f"❌ حدث خطأ أثناء الفحص: {e}")

    r = st.session_state.get("add_result")
    if r and r["sig"] != sig:
        st.info("ℹ️ تغيّرت الإعدادات أو الملفات - اضغط «استخراج المضاف» لإعادة الفحص.")
        r = None
    if not r:
        return

    st.success("✅ تم الفحص بنجاح!")
    s = r["stats"]
    items = list(s.items())
    for i in range(0, len(items), 5):
        for col, (k, v) in zip(st.columns(5), items[i:i + 5]):
            col.metric(k, f"{v:,}")
    if s["➕ المضاف"] - s["➖ محذوف أو معدّل"] != s["📐 الفرق في العدد"]:
        st.warning("⚠️ المضاف ناقص المحذوف لا يساوي فرق العدد: توجد خلايا اسم فارغة في إحدى النسختين.")
    st.markdown("💡 **ألوان الإكسل:** 🟢 جديد فعلاً &nbsp; 🟠 مكرر / تحقق &nbsp; "
                "🟡 تغيّرت الكتابة &nbsp; 🔵 مرشح أو مشابه ضعيف &nbsp; 🔴 خطأ أو خرج من القائمة")
    if r.get("full"):
        st.caption("أرقام الصفوف في أوراق المكرر والمشابه والأخطاء تشير إلى صفوف قائمة الجديد.")
    else:
        st.caption("أرقام الصفوف في ورقتي «مكررات/متشابهة داخل المضاف» تشير إلى صفوف ورقة المضاف.")
    tabs = st.tabs([f"{name} ({len(df):,})" for name, df, _, _ in r["sheets"]])
    for t, (_, df, _, _) in zip(tabs, r["sheets"]):
        show_table(t, df)
    st.download_button("⬇️ تحميل النتائج", r["xls"],
                       file_name="تدقيق_الشهر.xlsx" if r.get("full") else "المضاف.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       key="add_download")


password = st.text_input("أدخل كلمة المرور:", type="password")

if password == "mjaleel":
    st.success("✅ تم التحقق من كلمة المرور.")
    tab_match, tab_dup, tab_add, tab_both = st.tabs(["📋 مطابقة الأسماء", "🔁 استخراج المكررات",
                                                     "➕ استخراج المضاف", "📑 مطابقة + أعمدة الملف"])
    with tab_match:
        names_section()
    with tab_dup:
        duplicates_section()
    with tab_add:
        added_section()
    with tab_both:
        names_section(prefix="t4_", with_file_cols=True)
elif password:
    st.error("❌ كلمة المرور غير صحيحة.") 
