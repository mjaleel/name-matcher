# -*- coding: utf-8 -*-
# تشغيل:  streamlit run app_streamlit.py   (يجب أن يكون matcher_core.py بجانبه)
import pandas as pd
import streamlit as st

import matcher_core as mc

st.set_page_config(page_title="مطابقة الأسماء", layout="wide")
st.markdown("### 👨‍💻 برمجة: محمد عبدالجليل")
st.title("🔐 نظام مطابقة الأسماء")


@st.cache_data(show_spinner="جاري قراءة الملف...")
def load_excel(data: bytes, _name: str, sheet=0):
    from io import BytesIO
    return pd.read_excel(BytesIO(data), sheet_name=sheet)


@st.cache_data(show_spinner=False)
def sheet_names(data: bytes, _name: str):
    from io import BytesIO
    return pd.ExcelFile(BytesIO(data)).sheet_names


def show_table(container, df):
    """عرض فقط: تحويل لنص لتجنب أخطاء Arrow مع الأعمدة المختلطة (لا يؤثر على ملف الإكسل)"""
    view = df.copy()
    for c in view.columns:
        if pd.api.types.is_datetime64_any_dtype(view[c]):
            view[c] = view[c].dt.strftime("%Y/%m/%d")
    view = view.astype(str).replace({"nan": "", "None": "", "NaT": ""})
    try:
        container.dataframe(view, width="stretch")
    except TypeError:  # إصدارات Streamlit القديمة
        container.dataframe(view, use_container_width=True)


def add_file_columns(res, names_df, cols):
    """إدراج أعمدة ملف الأسماء بعد «الاسم الأصلي» (صفوف النتائج بنفس ترتيب ملف الأسماء)"""
    out = res.copy()
    pos = list(out.columns).index("الاسم الأصلي") + 1
    for i, c in enumerate(cols):
        name = c if c not in out.columns else f"{c} (ملف الأسماء)"
        while name in out.columns:
            name += " "
        out.insert(pos + i, name, names_df[c].values)
    return out


def finish_excel(xls_bytes):
    """التواريخ: سنة يسار، شهر وسط، يوم يمين + الورقة من اليمين لليسار"""
    from io import BytesIO
    from openpyxl import load_workbook
    wb = load_workbook(BytesIO(xls_bytes))
    for ws in wb.worksheets:
        ws.sheet_view.rightToLeft = True
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                if cell.is_date:
                    cell.number_format = "yyyy/mm/dd"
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

        st.markdown("---")
        dual = bool(use_second_column and second_col_file and second_col_db
                    and (second_col_db2 or not two_db))

        sig = (file1.file_id, file2.file_id, file3.file_id if file3 else None, label1, label2,
               name_col_file, name_col_db, name_col_db2, dual, second_col_file, second_col_db,
               second_col_db2, tuple(selected_columns), tuple(file_columns))

        if st.button("🚀 بدء المطابقة", key=k("match_names_btn")):
            bar = st.progress(0.0, text="جاري المطابقة...")

            def cb(done, total):
                bar.progress(min(done / max(total, 1), 1.0), text=f"جاري المطابقة... {done:,} / {total:,}")

            try:
                if two_db:
                    res, conf, com = mc.match_two_databases(
                        names_df, db1, db2, name_col_file, name_col_db, name_col_db2,
                        label1, label2,
                        second_col_file if dual else None, second_col_db if dual else None,
                        second_col_db2 if dual else None, selected_columns, cb)
                    if file_columns:
                        res = add_file_columns(res, names_df, file_columns)
                    bar.progress(1.0, text="جاري تجهيز ملف الإكسل...")
                    xls = mc.to_excel_two_db(res, conf, com, dual).getvalue()
                elif dual:
                    res = mc.match_names_dual(names_df, db1, name_col_file, name_col_db,
                                              second_col_file, second_col_db, selected_columns, cb)
                    if file_columns:
                        res = add_file_columns(res, names_df, file_columns)
                    conf = com = None
                    xls = mc.to_excel_dual(res).getvalue()
                else:
                    res = mc.match_names(names_df, db1, name_col_file, name_col_db,
                                         selected_columns, cb)
                    if file_columns:
                        res = add_file_columns(res, names_df, file_columns)
                    conf = com = None
                    xls = mc.to_excel_basic(res).getvalue()
                if with_file_cols:
                    xls = finish_excel(xls)
                st.session_state[k("result")] = dict(res=res, conf=conf, com=com, xls=xls,
                                                     dual=dual, two_db=two_db, sig=sig)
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
            stats = mc.summary(r["res"], r["dual"], r["two_db"])
            for col, (key_, v) in zip(st.columns(len(stats)), stats.items()):
                col.metric(key_, f"{v:,}")
            legend = "🟢 تطابق الاثنين &nbsp; 🟡 تطابق واحد &nbsp; " if r["dual"] else ""
            legend += "🟠 تحقق يدوي &nbsp; 🔵 مرشح قريب &nbsp; 🔴 لا تطابق"
            if r["two_db"]:
                legend += " &nbsp; 🟣 موجود في القاعدتين"
            st.markdown("💡 **ألوان الإكسل:** " + legend)

            if r["two_db"]:
                t1, t2, t3 = st.tabs([
                    "📋 النتائج",
                    f"🟣 تعارض بين القاعدتين ({len(r['conf']):,})",
                    f"👥 أسماء مشتركة بين القاعدتين ({len(r['com']):,})"])
                show_table(t1, r["res"])
                show_table(t2, r["conf"])
                show_table(t3, r["com"])
            else:
                show_table(st, r["res"])

            st.download_button("⬇️ تحميل النتائج", r["xls"],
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

    sig = (mode, src_old[0].file_id, src_old[1], src_new[0].file_id, src_new[1],
           col_old, col_new, check_near, full)

    if st.button("🚀 استخراج المضاف", key="add_btn"):
        bar = st.progress(0.0, text="جاري الفحص...")

        def cb(done, total):
            bar.progress(min(done / max(total, 1), 1.0), text=f"جاري الفحص... {done:,} / {total:,}")

        try:
            fn = mc.monthly_audit if full else mc.extract_added
            sheets, stats = fn(old, new, col_old, col_new, "القديم", "الجديد", check_near, cb)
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
