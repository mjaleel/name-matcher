# -*- coding: utf-8 -*-
"""
نواة المطابقة المشتركة بين نسخة Streamlit ونسخة سطح المكتب — الإصدار 2.

نفس الدوال ونفس الوسائط ونفس شكل النتائج والألوان، فلا يحتاج app_streamlit.py أي تعديل.

ما تغيّر عن الإصدار الأول:
1. التطبيع: حذف الكشيدة (ـ) والتشكيل، وتوحيد الحروف الفارسية (چ گ ک پ ڤ ی) و(ؤ ← و: رؤى = روى).
2. لا يُقبل تطابق تقريبي إلا إذا تقابلت الكلمات كلمة بكلمة؛ الفرق المسموح فرق نقاط
   أو حرفين متبادلين (حصاد/حماد، هيلم/هليم). كان شرط "النسبة ≥ 85 وأول ثلاث كلمات"
   يقبل «علي نجم عبدالله جويج» على أنه «علي نجم عبدالله حسين».
3. المطابقة بالبادئة على حدود الكلمات فقط، ويُشترط أن يكون اسم القاعدة رباعياً على الأقل
   (الورقة فيها اللقب والقاعدة بدونه).
4. إذا تقارب أكثر من شخص بنفس الدرجة: ⚠️ تحقق يدوياً بدل اختيار أحدهم بصمت.
5. عمود جديد «تشابه قريب»: الكلمات التي اختلفت بين الاسمين، وأي شخص آخر قريب جداً،
   أو مرشح قريب إذا لم يوجد تطابق مؤكد (❔). العتبات صارمة: لا يظهر إلا القريب فعلاً.
6. القاعدتان: إذا وُجد الاسم في قاعدة ووُجد اسم قريب جداً في الأخرى يُعلَّم ⚠️ بنفس لون
   التعارض، ويُضاف لورقة التعارضات.
"""
import bisect
import re
from collections import Counter
from io import BytesIO

import pandas as pd
from openpyxl.styles import PatternFill
from rapidfuzz import fuzz, process

VERSION = "3.5"   # يجب أن يطابق VERSION في app_streamlit.py و balanced.py

# ============ التطبيع ============

_NOISE = re.compile(r'[ـً-ٰٟ]')          # كشيدة وتشكيل
_PERSIAN = str.maketrans({'چ': 'ج', 'گ': 'ك', 'ک': 'ك', 'پ': 'ب', 'ڤ': 'ف', 'ی': 'ي', 'ؤ': 'و'})


def normalize_name(name):
    """تطبيع الاسم للمطابقة: قواعد الأصل + حذف الكشيدة والتشكيل + الحروف الفارسية"""
    if pd.isnull(name):
        return ""
    name = _NOISE.sub('', str(name).strip()).translate(_PERSIAN)
    name = name.replace("ه", "ة").replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
    name = name.replace("ى", "ي").replace("ئ", "ي")
    name = re.sub(r'(عبد)([^\s])', r'\1 \2', name)
    return " ".join(name.split()).lower()


def normalize_school_name(name):
    """تطبيع أسماء المدارس (الأصل + حذف الكشيدة والحروف الفارسية)"""
    if pd.isnull(name):
        return ""
    name = _NOISE.sub('', str(name).strip()).translate(_PERSIAN)
    name = re.sub(r'\bش\s*\.\s*', 'الشهيد ', name)
    name = re.sub(r'\b[اعمثبتر]\s*\.\s*', '', name)
    name = name.replace("ه", "ة").replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
    name = name.replace("ى", "ي").replace("ئ", "ي")
    name = re.sub(r'(عبد)([^\s])', r'\1 \2', name)
    return " ".join(name.split()).lower()


def get_first_three_words(name):
    if pd.isnull(name) or name == "":
        return ""
    words = str(name).split()
    return " ".join(words[:3]) if len(words) >= 3 else " ".join(words)


def is_first_three_words_match(name1, name2):
    words1 = name1.split()
    words2 = name2.split()
    length = min(len(words1), len(words2), 3)
    if length == 0:
        return False
    return all(words1[i] == words2[i] for i in range(length))


def school_similarity(a, b):
    """(بدون أي تعديل عن الأصل)"""
    if not a or not b:
        return 0
    return max(fuzz.ratio(a, b), fuzz.token_set_ratio(a, b))


SCHOOL_THRESHOLD = 70
PROGRESS_EVERY = 250

# عتبات التشابه القريب (صارمة عمداً)
CANDIDATE_THRESHOLD = 85     # مرشح قريب لاسم لم يُطابَق
OTHER_CLOSE_THRESHOLD = 92   # شخص آخر قريب جداً من اسم مطابَق
CROSS_DB_THRESHOLD = 88      # اسم قريب في القاعدة الأخرى
WORD_THRESHOLD = 70          # أدنى تشابه لكلمة تُعدّ مقابلة لكلمة (فرق نقاط أو حرفان)
STRONG_DIFF_COST = 0.6       # فرق كلمة لا يمنع التطابق التلقائي: نقطتان أو تبديل حرفين فقط

NOTE_CANDIDATE = "❔ مرشح قريب - تحقق"
NOTE_CLOSE_RIVALS = "⚠️ أكثر من اسم قريب بنفس الدرجة - تحقق يدوياً"


def _tick(progress_cb, done, total):
    if progress_cb is not None and (done % PROGRESS_EVERY == 0 or done == total):
        try:
            progress_cb(done, total)
        except Exception:
            pass  # تحديث الواجهة لا يجوز أن يوقف المطابقة


# ============ تشابه الكلمات ============

_CLS = {}
for _k, _v in (('ب', 'بتثنيى'), ('ح', 'جحخ'), ('د', 'دذ'), ('ر', 'رز'), ('س', 'سش'),
               ('ص', 'صض'), ('ط', 'طظ'), ('ع', 'عغ'), ('ف', 'فق'), ('ه', 'هة')):
    for _c in _v:
        _CLS[_c] = _k


def _word_cost(a, b):
    """تكلفة التحويل بين كلمتين: حرف متشابه بالنقاط 0.3، حرفان متبادلان 0.5، حرف مختلف فعلاً 1"""
    if a == b:
        return 0.0
    n, m = len(a), len(b)
    if not n or not m:
        return float(max(n, m))
    prev2 = None
    prev = list(range(m + 1))
    for i in range(1, n + 1):
        cur = [i] + [0] * m
        x = a[i - 1]
        for j in range(1, m + 1):
            y = b[j - 1]
            sub = 0 if x == y else (0.3 if _CLS.get(x, x) == _CLS.get(y, y) else 1)
            v = min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + sub)
            if prev2 is not None and j > 1 and x == b[j - 2] and a[i - 2] == y and x != y:
                v = min(v, prev2[j - 2] + 0.5)
            cur[j] = v
        prev2, prev = prev, cur
    return prev[m]


def _word_sim(a, b):
    """تشابه كلمتين 0-100"""
    if a == b:
        return 100.0
    n, m = len(a), len(b)
    if not n or not m:
        return 0.0
    return 100.0 * (1 - _word_cost(a, b) / max(n, m))


def _words_agree(qw, cw):
    """تقابل كلمة بكلمة على الجزء المشترك. يعيد (عدد الكلمات المختلفة, عدد الكلمات المقارنة, الفروق) أو None"""
    k = min(len(qw), len(cw))
    diffs = []
    for i in range(k):
        if qw[i] == cw[i]:
            continue
        if _word_sim(qw[i], cw[i]) < WORD_THRESHOLD:
            return None
        diffs.append((qw[i], cw[i]))
    if len(diffs) > 2:
        return None
    return len(diffs), k, diffs


def _weak(diffs):
    """هل في الفروق حرف مختلف فعلاً (لا مجرد نقاط أو تبديل)؟ مثل جاسب/جاسم"""
    return any(_word_cost(a, b) > STRONG_DIFF_COST for a, b in diffs)


def _align_score(qw, cw):
    """تشابه اسمين 0-100 يتحمل كلمة ناقصة أو كلمتين ملتصقتين؛ الاسم الأول وزنه مضاعف"""
    n, m = len(qw), len(cw)
    INF = 1e9
    C = [[INF] * (m + 1) for _ in range(n + 1)]
    C[0][0] = 0.0
    for i in range(n + 1):
        for j in range(m + 1):
            c0 = C[i][j]
            if c0 >= INF:
                continue
            w = 2 if (i == 0 and j == 0) else 1
            if i < n and j < m:
                C[i + 1][j + 1] = min(C[i + 1][j + 1], c0 + w * (1 - _word_sim(qw[i], cw[j]) / 100))
            if i < n:   # كلمة في الورقة فقط
                C[i + 1][j] = min(C[i + 1][j], c0 + (0.15 if j == m else (2 if i == 0 else 0.6)))
            if j < m:   # كلمة في القاعدة فقط
                C[i][j + 1] = min(C[i][j + 1], c0 + (0.3 if i == n else (2 if j == 0 else 0.6)))
            if i + 1 < n and j < m:
                C[i + 2][j + 1] = min(C[i + 2][j + 1], c0 + 0.1 + (1 - _word_sim(qw[i] + qw[i + 1], cw[j]) / 100))
            if i < n and j + 1 < m:
                C[i + 1][j + 2] = min(C[i + 1][j + 2], c0 + 0.1 + (1 - _word_sim(qw[i], cw[j] + cw[j + 1]) / 100))
    return max(0.0, 100 * (1 - C[n][m] / max(3, min(n, m) + 1)))


# ============ فهرس القاعدة ============

class _Index:
    """يُبنى مرة واحدة لكل قاعدة: بحث سريع بدون مقارنة كل اسم بكل اسم"""

    def __init__(self, names_in_order):
        self.names = list(names_in_order)
        self.set = set(self.names)
        self.sorted = sorted(self.names)
        self.first3 = {}
        for nm in self.names:
            self.first3.setdefault(get_first_three_words(nm), []).append(nm)

    def _starting_with(self, n):
        key = n + " "
        lo = bisect.bisect_left(self.sorted, key)
        out = []
        for i in range(lo, min(lo + 50, len(self.sorted))):
            if not self.sorted[i].startswith(key):
                break
            out.append(self.sorted[i])
        return out

    def _pool(self, n, qw):
        pool = set(self.first3.get(get_first_three_words(n), []))
        pool.update(self._starting_with(n))
        for k in range(len(qw) - 1, 2, -1):          # الورقة فيها لقب والقاعدة بدونه
            p = " ".join(qw[:k])
            if p in self.set:
                pool.add(p)
        # أقرب الأسماء بالحروف، للاسم كاملاً وبدون آخر كلمة وآخر كلمتين
        for k in (len(qw), len(qw) - 1, len(qw) - 2):
            if k >= 3:
                for c, _, _ in process.extract(" ".join(qw[:k]), self.names, scorer=fuzz.ratio,
                                               limit=12, score_cutoff=70):
                    pool.add(c)
        return sorted(pool)

    def find(self, n):
        """
        يعيد dict:
          best: الاسم المطابق (مطبّعاً) أو None
          score: النسبة
          rivals: أسماء بنفس الدرجة تقريباً (تحتاج تحقق يدوي)
          diffs: الكلمات المختلفة بين الورقة والقاعدة
          candidate: (اسم, نسبة) مرشح قريب حين لا يوجد تطابق مؤكد
          close: [(اسم, نسبة)] أشخاص آخرون قريبون جداً
        """
        res = dict(best=None, score=0, rivals=[], diffs=[], candidate=None, close=[], paper_longer=False)
        if not n:
            return res
        qw = n.split()
        if n in self.set:
            res.update(best=n, score=100)
            pool = self._pool(n, qw)
        else:
            pool = self._pool(n, qw)
            ok = []
            for c in pool:
                cw = c.split()
                if len(cw) < 3:
                    continue
                g = _words_agree(qw, cw)
                if not g or g[1] < 3:
                    continue
                if len(cw) < len(qw) and len(cw) < 4:     # القاعدة أقصر: يجب أن تكون رباعية على الأقل
                    continue
                shared = fuzz.ratio(" ".join(qw[:g[1]]), " ".join(cw[:g[1]]))
                # (فرق قوي؟, كلمات مقارنة, عدد الفروق, نسبة الجزء المشترك, الاسم, الفروق)
                ok.append((_weak(g[2]), g[1], g[0], shared, c, g[2]))
            # الفروق القوية (نقاط/تبديل) أولاً، ثم الأكثر كلمات مقارنة، ثم الأقل فروقاً
            ok.sort(key=lambda t: (t[0], -t[1], t[2], -t[3]))
            if ok:
                weak, k, soft, sc, c, diffs = ok[0]
                res.update(diffs=diffs, paper_longer=len(c.split()) < len(qw))
                if weak:
                    # حرف مختلف فعلاً (جاسب/جاسم): لا يُقبل تلقائياً، يُعرض مرشحاً قريباً فقط
                    if sc >= CANDIDATE_THRESHOLD:
                        res["candidate"] = (c, round(sc))
                else:
                    res.update(best=c, score=sc)
                    res["rivals"] = [o[4] for o in ok[1:] if not o[0] and o[1] == k
                                     and o[2] <= soft + 1 and sc - o[3] < 6]
        # تشابه قريب: أشخاص آخرون، أو مرشح لاسم لم يُطابَق
        scored = []
        for c in pool:
            if c == res["best"] or c in res["rivals"] or (res["candidate"] and c == res["candidate"][0]):
                continue
            cw = c.split()
            if _word_sim(qw[0], cw[0]) < 80:               # الاسم الأول مختلف = شخص آخر
                continue
            if len(qw) > 1 and len(cw) > 1 and _word_sim(qw[1], cw[1]) < WORD_THRESHOLD:
                continue                                    # اسم الأب مختلف = شخص آخر (لا مرشح بعيد)
            scored.append((c, round(_align_score(qw, cw))))
        scored.sort(key=lambda t: -t[1])
        if res["best"] is None:
            if res["candidate"]:
                res["close"] = [s for s in scored[:2] if s[1] >= CANDIDATE_THRESHOLD]
            elif scored and scored[0][1] >= CANDIDATE_THRESHOLD:
                res["candidate"] = scored[0]
                res["close"] = [s for s in scored[1:3] if s[1] >= CANDIDATE_THRESHOLD]
        else:
            res["close"] = [s for s in scored[:2] if s[1] >= OTHER_CLOSE_THRESHOLD]
        return res


def _show(w):
    """الكلمة المطبّعة للعرض: التطبيع يحوّل ه إلى ة، فنعيدها كما يكتبها الناس"""
    return w.replace("ة", "ه")


def _similarity_note(res, label_of):
    """نص عمود «تشابه قريب»"""
    parts = []
    if res["diffs"]:
        parts.append("اختلاف حرفي: " + "، ".join(f"{_show(a)} ← {_show(b)}" for a, b in res["diffs"]))
    if res["paper_longer"]:
        parts.append("في الورقة كلمات زائدة (اللقب)")
    if res["candidate"]:
        c, s = res["candidate"]
        parts.append(f"مرشح قريب: {label_of(c)} ({s}%)")
    for c, s in res["close"]:
        parts.append(f"اسم قريب آخر: {label_of(c)} ({s}%)")
    return " | ".join(parts)


# ============ المطابقة ============

def match_names(names_df, database_df, name_column_file, name_column_db,
                selected_columns=None, progress_cb=None):
    names_df = names_df.copy()
    database_df = database_df.copy()

    names_df["normalized_name"] = names_df[name_column_file].apply(normalize_name)
    database_df["normalized_name"] = database_df[name_column_db].apply(normalize_name)

    duplicate_names = set(
        database_df["normalized_name"][database_df["normalized_name"].duplicated(keep=False)]
    )
    database_df = database_df.drop_duplicates(subset=["normalized_name"])
    database_df = database_df[database_df["normalized_name"] != ""]

    columns_to_get = [name_column_db]
    if selected_columns:
        columns_to_get.extend([col for col in selected_columns if col != name_column_db])

    database_map = database_df.set_index("normalized_name")[columns_to_get].to_dict(orient="index")
    index = _Index(database_map.keys())
    label_of = lambda c: database_map[c][name_column_db]

    matched_results = []
    total = len(names_df)
    for n, (original_name, normalized_name) in enumerate(
            zip(names_df[name_column_file], names_df["normalized_name"]), 1):
        res = index.find(normalized_name)
        result = {"الاسم الأصلي": original_name, "الاسم المطابق": "", "نسبة التطابق": "", "ملاحظة": ""}
        data = None
        if res["best"] and not res["rivals"]:
            data = database_map[res["best"]]
            result["ملاحظة"] = ("⚠️ تطابق لكن يوجد أكثر من شخص بنفس الاسم - تحقق يدوياً"
                               if res["best"] in duplicate_names else "✅ تطابق")
            result["نسبة التطابق"] = f"{round(res['score'])}%"
        elif res["best"]:
            result["ملاحظة"] = NOTE_CLOSE_RIVALS
            res["close"] = [(c, round(_align_score(normalized_name.split(), c.split())))
                            for c in [res["best"]] + res["rivals"]][:3]
            res["diffs"] = []
        elif res["candidate"]:
            data = database_map[res["candidate"][0]]
            result["ملاحظة"] = NOTE_CANDIDATE
            result["نسبة التطابق"] = f"{res['candidate'][1]}%"
        else:
            result["ملاحظة"] = "❌ لم يتم العثور على تطابق"
        if data:
            result["الاسم المطابق"] = data[name_column_db]
        result["تشابه قريب"] = _similarity_note(res, label_of)
        if selected_columns:
            for col in selected_columns:
                result[col] = data.get(col, "") if data else ""
        matched_results.append(result)
        _tick(progress_cb, n, total)

    return pd.DataFrame(matched_results)


def match_names_dual(names_df, database_df, name_column_file, name_column_db,
                     second_col_file, second_col_db, selected_columns=None, progress_cb=None):
    names_df = names_df.copy()
    database_df = database_df.copy()

    names_df["normalized_name"] = names_df[name_column_file].apply(normalize_name)
    database_df["normalized_name"] = database_df[name_column_db].apply(normalize_name)
    names_df["normalized_school"] = names_df[second_col_file].apply(normalize_school_name)
    database_df["normalized_school"] = database_df[second_col_db].apply(normalize_school_name)

    columns_to_keep = [name_column_db, second_col_db, "normalized_school"]
    if selected_columns:
        columns_to_keep.extend([c for c in selected_columns if c not in columns_to_keep])

    name_groups = {}
    cols_idx = {c: database_df.columns.get_loc(c) for c in columns_to_keep if c in database_df.columns}
    name_idx = database_df.columns.get_loc("normalized_name")
    for row in database_df.itertuples(index=False, name=None):
        key = row[name_idx]
        if not key:
            continue
        entry = {c: row[idx] for c, idx in cols_idx.items()}
        name_groups.setdefault(key, []).append(entry)

    index = _Index(name_groups.keys())
    label_of = lambda c: name_groups[c][0][name_column_db]

    matched_results = []
    file_cols = [name_column_file, "normalized_name", second_col_file, "normalized_school"]
    file_idx = {c: names_df.columns.get_loc(c) for c in file_cols}
    total = len(names_df)

    for n, row in enumerate(names_df.itertuples(index=False, name=None), 1):
        original_name = row[file_idx[name_column_file]]
        normalized_name = row[file_idx["normalized_name"]]
        original_school = row[file_idx[second_col_file]]
        normalized_school = row[file_idx["normalized_school"]]

        res = index.find(normalized_name)
        chosen = None
        note_name = "❌ لم يتم العثور على تطابق"
        note_school = "❌ لم يتم العثور على تطابق"
        matched_school_display = school_score_display = ""
        score_display = ""

        target, candidate_mode = None, False
        if res["best"] and not res["rivals"]:
            target = res["best"]
        elif res["best"]:
            note_name = NOTE_CLOSE_RIVALS
            note_school = "⚠️ بانتظار تحقق يدوي"
            res["close"] = [(c, round(_align_score(normalized_name.split(), c.split())))
                            for c in [res["best"]] + res["rivals"]][:3]
            res["diffs"] = []
        elif res["candidate"]:
            target, candidate_mode = res["candidate"][0], True

        if target:
            candidates = name_groups[target]
            if len(candidates) == 1:
                chosen = candidates[0]
                note_name = NOTE_CANDIDATE if candidate_mode else "✅ تطابق"
            else:
                scored = [(c, school_similarity(normalized_school, c["normalized_school"])) for c in candidates]
                qualified = [c for c, s in scored if s >= SCHOOL_THRESHOLD]
                if len(qualified) == 1:
                    chosen = qualified[0]
                    note_name = NOTE_CANDIDATE if candidate_mode else "✅ تطابق (تم الفصل بواسطة المدرسة)"
                else:
                    note_name = "⚠️ تطابق الاسم لكن يوجد أكثر من شخص بنفس الاسم - تحقق يدوياً"
                    note_school = "⚠️ بانتظار تحقق يدوي"
            score_display = f"{res['candidate'][1]}%" if candidate_mode else f"{round(res['score'])}%"

        if chosen:
            sc = school_similarity(normalized_school, chosen["normalized_school"])
            matched_school_display = chosen[second_col_db]
            school_score_display = f"{round(sc)}%"
            note_school = "✅ تطابق" if sc >= SCHOOL_THRESHOLD else "❌ لم يتم العثور على تطابق"

        result = {
            "الاسم الأصلي": original_name,
            "الاسم المطابق": chosen[name_column_db] if chosen else "",
            "نسبة تطابق الاسم": score_display,
            "ملاحظة الاسم": note_name,
            "تشابه قريب": _similarity_note(res, label_of),
            f"{second_col_file} (الأصلي)": original_school,
            f"{second_col_db} (المطابق)": matched_school_display,
            "نسبة تطابق المدرسة": school_score_display,
            "ملاحظة المدرسة": note_school,
        }
        if selected_columns:
            for col in selected_columns:
                result[col] = chosen.get(col, "") if chosen else ""

        matched_results.append(result)
        _tick(progress_cb, n, total)

    return pd.DataFrame(matched_results)


# ============ القاعدتان ============

CONFLICT_MARK = "القاعدتين"
NOT_FOUND = "❌ لم يتم العثور على تطابق"


def _found(note):
    """هل وُجد الاسم في هذه القاعدة؟ (✅ تطابق أو ⚠️ تحقق داخل نفس القاعدة)"""
    note = str(note)
    return ("✅" in note) or ("⚠️" in note)


def _is_candidate(note):
    return "❔" in str(note)


def _sub_progress(progress_cb, part, parts):
    if progress_cb is None:
        return None

    def cb(done, total):
        progress_cb(part * total + done, parts * total)
    return cb


def cross_database_names(db1, db2, name_col1, name_col2, label1, label2,
                         school_col1=None, school_col2=None):
    """أسماء موجودة حرفياً (بعد التطبيع) في القاعدتين معاً - فحص للقاعدتين نفسيهما"""
    a = pd.DataFrame({"normalized_name": db1[name_col1].apply(normalize_name),
                      f"الاسم في {label1}": db1[name_col1]})
    b = pd.DataFrame({"normalized_name": db2[name_col2].apply(normalize_name),
                      f"الاسم في {label2}": db2[name_col2]})
    if school_col1:
        a[f"المدرسة في {label1}"] = db1[school_col1].values
    if school_col2:
        b[f"المدرسة في {label2}"] = db2[school_col2].values
    a = a[a["normalized_name"] != ""]
    b = b[b["normalized_name"] != ""]
    common = a.merge(b, on="normalized_name", how="inner")
    return common.drop(columns=["normalized_name"]).reset_index(drop=True)


def _pct(v):
    try:
        return int(str(v).rstrip("%"))
    except ValueError:
        return 0


def match_two_databases(names_df, db1, db2, name_col_file, name_col1, name_col2,
                        label1="الملاك", label2="العقود",
                        second_col_file=None, second_col1=None, second_col2=None,
                        selected_columns=None, progress_cb=None):
    """
    يعيد: (النتائج الموحدة, جدول التعارضات, جدول الأسماء المشتركة بين القاعدتين)
    كل قاعدة تُطابق منفصلة ثم تُدمج:
      * في قاعدة واحدة فقط                     -> نتيجتها + عمود "المصدر"
      * في القاعدتين                           -> ⚠️ تعارض، لا يُختار أي منهما تلقائياً
      * في قاعدة، ومرشح قريب جداً في الأخرى     -> نتيجة القاعدة + ⚠️ تنبيه تشابه بين القاعدتين
      * لا تطابق مؤكد، ومرشح قريب في إحداهما     -> ❔ مرشح قريب
      * لا شيء                                 -> ❌
    """
    selected_columns = list(selected_columns or [])
    dual = bool(second_col_file and second_col1 and second_col2)

    excl1 = {name_col1} | ({second_col1} if dual else set())
    excl2 = {name_col2} | ({second_col2} if dual else set())
    sel1 = [c for c in selected_columns if c in db1.columns and c not in excl1]
    sel2 = [c for c in selected_columns if c in db2.columns and c not in excl2]

    if dual:
        r1 = match_names_dual(names_df, db1, name_col_file, name_col1, second_col_file,
                              second_col1, sel1, _sub_progress(progress_cb, 0, 2))
        r2 = match_names_dual(names_df, db2, name_col_file, name_col2, second_col_file,
                              second_col2, sel2, _sub_progress(progress_cb, 1, 2))
        note_col, score_col = "ملاحظة الاسم", "نسبة تطابق الاسم"
        r1 = r1.rename(columns={f"{second_col_file} (الأصلي)": "المدرسة (الأصلية)",
                                f"{second_col1} (المطابق)": "المدرسة (المطابقة)"})
        r2 = r2.rename(columns={f"{second_col_file} (الأصلي)": "المدرسة (الأصلية)",
                                f"{second_col2} (المطابق)": "المدرسة (المطابقة)"})
        base_cols = ["الاسم الأصلي", "المصدر", "الاسم المطابق", "نسبة تطابق الاسم", "ملاحظة الاسم",
                     "تشابه قريب", "المدرسة (الأصلية)", "المدرسة (المطابقة)", "نسبة تطابق المدرسة",
                     "ملاحظة المدرسة"]
    else:
        r1 = match_names(names_df, db1, name_col_file, name_col1, sel1,
                         _sub_progress(progress_cb, 0, 2))
        r2 = match_names(names_df, db2, name_col_file, name_col2, sel2,
                         _sub_progress(progress_cb, 1, 2))
        note_col, score_col = "ملاحظة", "نسبة التطابق"
        base_cols = ["الاسم الأصلي", "المصدر", "الاسم المطابق", "نسبة التطابق", "ملاحظة", "تشابه قريب"]

    out_cols = base_cols + selected_columns + [f"مطابقة {label1}", f"مطابقة {label2}"]
    rows, conflicts = [], []
    recs1 = r1.to_dict("records")
    recs2 = r2.to_dict("records")

    def brief(rec):
        if not (_found(rec[note_col]) or _is_candidate(rec[note_col])):
            return ""
        nm = rec["الاسم المطابق"] or "(عدة أشخاص بنفس الاسم)"
        tag = " - مرشح" if _is_candidate(rec[note_col]) else ""
        return f"{nm} ({rec[score_col]}){tag}"

    def conflict_row(a, b, kind):
        c = {"نوع التعارض": kind, "الاسم الأصلي": a["الاسم الأصلي"]}
        if dual:
            c["المدرسة (الأصلية)"] = a["المدرسة (الأصلية)"]
        for lbl, rec, sel in ((label1, a, sel1), (label2, b, sel2)):
            c[f"الاسم المطابق - {lbl}"] = rec["الاسم المطابق"]
            c[f"النسبة - {lbl}"] = rec[score_col]
            c[f"الملاحظة - {lbl}"] = rec[note_col]
            if dual:
                c[f"المدرسة - {lbl}"] = rec["المدرسة (المطابقة)"]
                c[f"نسبة المدرسة - {lbl}"] = rec["نسبة تطابق المدرسة"]
            for col in sel:
                c[f"{col} - {lbl}"] = rec.get(col, "")
        return c

    def copy_rec(out, rec, lbl):
        for col in base_cols:
            if col in rec:
                out[col] = rec[col]
        out["المصدر"] = lbl
        for col in selected_columns:
            if col in rec:
                out[col] = rec[col]

    for a, b in zip(recs1, recs2):
        f1, f2 = _found(a[note_col]), _found(b[note_col])
        c1, c2 = _is_candidate(a[note_col]), _is_candidate(b[note_col])
        out = {c: "" for c in out_cols}
        out["الاسم الأصلي"] = a["الاسم الأصلي"]
        out[f"مطابقة {label1}"] = brief(a)
        out[f"مطابقة {label2}"] = brief(b)
        if dual:
            out["المدرسة (الأصلية)"] = a["المدرسة (الأصلية)"]

        if f1 and f2:
            out["المصدر"] = f"{label1} + {label2}"
            out[note_col] = f"⚠️ الاسم موجود في القاعدتين ({label1} و{label2}) - تحقق يدوياً"
            if dual:
                s1 = "✅" in str(a["ملاحظة المدرسة"])
                s2 = "✅" in str(b["ملاحظة المدرسة"])
                where = [lbl for lbl, ok in ((label1, s1), (label2, s2)) if ok]
                out["ملاحظة المدرسة"] = ("⚠️ المدرسة تطابق في: " + " و".join(where)) if where \
                    else "⚠️ بانتظار تحقق يدوي"
            conflicts.append(conflict_row(a, b, "موجود في القاعدتين"))
        elif f1 or f2:
            rec, lbl = (a, label1) if f1 else (b, label2)
            other, olbl = (b, label2) if f1 else (a, label1)
            copy_rec(out, rec, lbl)
            # مرشح قريب جداً في القاعدة الأخرى: يجب الانتباه له
            if _is_candidate(other[note_col]) and _pct(other[score_col]) >= CROSS_DB_THRESHOLD:
                out[note_col] = (f"⚠️ موجود في {lbl}، ويوجد اسم قريب جداً في {olbl}: "
                                 f"{other['الاسم المطابق']} ({other[score_col]}) - تشابه بين {CONFLICT_MARK}")
                conflicts.append(conflict_row(a, b, f"موجود في {lbl} وقريب في {olbl}"))
            elif _is_candidate(other[note_col]):
                # مرشح في القاعدة الأخرى أبعد قليلاً: معلومة فقط في «تشابه قريب» بدون تغيير اللون
                extra = f"في {olbl} مرشح: {other['الاسم المطابق']} ({other[score_col]})"
                out["تشابه قريب"] = " | ".join(x for x in (out.get("تشابه قريب", ""), extra) if x)
        elif c1 or c2:
            if c1 and c2:
                rec, lbl = (a, label1) if _pct(a[score_col]) >= _pct(b[score_col]) else (b, label2)
                copy_rec(out, rec, lbl)
                out[note_col] = f"{NOTE_CANDIDATE} (مرشحان في {CONFLICT_MARK})"
                conflicts.append(conflict_row(a, b, "مرشح قريب في القاعدتين"))
            else:
                rec, lbl = (a, label1) if c1 else (b, label2)
                copy_rec(out, rec, lbl)
        else:
            out[note_col] = NOT_FOUND
            if dual:
                out["ملاحظة المدرسة"] = NOT_FOUND
            near = " | ".join(x for x in (a.get("تشابه قريب", ""), b.get("تشابه قريب", "")) if x)
            out["تشابه قريب"] = near
        rows.append(out)

    results = pd.DataFrame(rows, columns=out_cols)
    conflicts_df = pd.DataFrame(conflicts)
    common_df = cross_database_names(db1, db2, name_col1, name_col2, label1, label2,
                                     second_col1 if dual else None, second_col2 if dual else None)
    return results, conflicts_df, common_df


# ============ دوال التصدير ============

RED = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
GREEN = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
YELLOW = PatternFill(start_color="FFFACD", end_color="FFFACD", fill_type="solid")
ORANGE = PatternFill(start_color="FFE0B2", end_color="FFE0B2", fill_type="solid")
PURPLE = PatternFill(start_color="E1BEE7", end_color="E1BEE7", fill_type="solid")
BLUE = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")   # ❔ مرشح قريب


def _long_number(v):
    """رقم صحيح طويل (بطاقة، حساب): الإكسل يعرضه 1.97E+11 ما لم يُحدد تنسيقه"""
    return isinstance(v, (int, float)) and not isinstance(v, bool) and abs(v) >= 1e9 and v == v // 1


def _autofit(ws):
    for column in ws.columns:
        for cell in column:
            if _long_number(cell.value):
                cell.number_format = "0"
        max_length = max(len(str(cell.value)) if cell.value else 0 for cell in column)
        ws.column_dimensions[column[0].column_letter].width = min(max_length + 2, 60)


def _color_sheet(ws, dual):
    hdr = {cell.value: i for i, cell in enumerate(ws[1])}
    if dual:
        ni, si = hdr.get("ملاحظة الاسم"), hdr.get("ملاحظة المدرسة")
    else:
        ni, si = hdr.get("ملاحظة"), None
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        name_val = str(row[ni].value) if ni is not None else ""
        school_val = str(row[si].value) if si is not None else ""
        if CONFLICT_MARK in name_val:
            fill = PURPLE
        elif "❔" in name_val:
            fill = BLUE
        elif dual:
            if "⚠️" in name_val or "⚠️" in school_val:
                fill = ORANGE
            elif "✅" in name_val and "✅" in school_val:
                fill = GREEN
            elif "✅" in name_val or "✅" in school_val:
                fill = YELLOW
            else:
                fill = RED
        else:
            if "⚠️" in name_val:
                fill = ORANGE
            elif "❌" in name_val:
                fill = RED
            else:
                continue
        for cell in row:
            cell.fill = fill


def to_excel_basic(df):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False)
        ws = writer.book.active
        _autofit(ws)
        _color_sheet(ws, dual=False)
    output.seek(0)
    return output


def to_excel_dual(df):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False)
        ws = writer.book.active
        _autofit(ws)
        _color_sheet(ws, dual=True)
    output.seek(0)
    return output


def to_excel_two_db(results, conflicts_df, common_df, dual):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        results.to_excel(writer, index=False, sheet_name="النتائج")
        ws = writer.sheets["النتائج"]
        ws.sheet_view.rightToLeft = True
        _autofit(ws)
        _color_sheet(ws, dual)
        for df, name in ((conflicts_df, "تعارض بين القاعدتين"),
                         (common_df, "أسماء مشتركة بين القاعدتين")):
            if df is not None and not df.empty:
                df.to_excel(writer, index=False, sheet_name=name)
                w = writer.sheets[name]
                w.sheet_view.rightToLeft = True
                _autofit(w)
                for row in w.iter_rows(min_row=2, max_row=w.max_row):
                    for cell in row:
                        cell.fill = PURPLE
    output.seek(0)
    return output


# ============ ملخص الإحصائيات ============

def summary(results, dual, two_db):
    nc = "ملاحظة الاسم" if dual else "ملاحظة"
    notes = results[nc].astype(str)
    s = {"📊 الإجمالي": len(results)}
    conflict = notes.str.contains(CONFLICT_MARK, regex=False)
    warn = notes.str.contains("⚠️", regex=False) & ~conflict
    ok = notes.str.contains("✅", regex=False)
    cand = notes.str.contains("❔", regex=False) & ~conflict
    s["✅ متطابق" if not dual else "✅ تطابق الاسم"] = int(ok.sum())
    if dual:
        sch = results["ملاحظة المدرسة"].astype(str).str.contains("✅", regex=False)
        s["✅ تطابق المدرسة"] = int(sch.sum())
        s["🎯 تطابق الاثنين"] = int((ok & sch).sum())
    s["⚠️ تحقق يدوي"] = int(warn.sum())
    s["❔ مرشح قريب"] = int(cand.sum())
    if two_db:
        s["🟣 القاعدتين"] = int(conflict.sum())
    s["❌ غير متطابق"] = int(notes.str.contains("❌", regex=False).sum())
    return s

# ============ استخراج المكررات (ملف واحد أو ملفان) ============
# نفس التطبيع ونفس منطق المطابقة أعلاه:
#   * مكرر تام  = نفس الاسم بعد التطبيع (أحمد/احمد، عبدالله/عبد الله، كشيدة، تشكيل...)
#   * مشابه     = تقابل كلمة بكلمة مع فرق نقاط/تبديل حرفين، أو نفس الاسم مع لقب زائد
#                 (الاسم الأقصر رباعي على الأقل)، أو حرف مختلف فعلاً بنسبة عالية (❔ تحقق)

DUP_EXACT = "🔁 مكرر تام"
DUP_NEAR = "≈ مشابه لاسم آخر"
DUP_UNIQUE = "فريد"
KIND_EXTRA = "نفس الاسم مع كلمة زائدة (لقب)"
KIND_STRONG = "فرق نقاط أو تبديل حرفين"
KIND_WEAK = "❔ حرف مختلف - تحقق"


def _excel_row(pos):
    """رقم الصف كما يظهر في الإكسل (الصف 1 للعناوين)"""
    return pos + 2


def _fmt_rows(rows, limit=15):
    s = "، ".join(map(str, rows[:limit]))
    return s + (f" ... (+{len(rows) - limit})" if len(rows) > limit else "")


def _groups(norms):
    """الاسم المطبّع -> أرقام صفوفه في الإكسل (بترتيب الظهور)"""
    g = {}
    for pos, n in enumerate(norms):
        if n:
            g.setdefault(n, []).append(_excel_row(pos))
    return g


def _first_original(originals, norms):
    out = {}
    for o, n in zip(originals, norms):
        if n and n not in out:
            out[n] = o
    return out


def _insert_after(df, col, new_cols):
    """إدراج أعمدة جديدة بعد عمود الاسم مباشرة"""
    out = df.copy()
    pos = list(out.columns).index(col) + 1
    for i, (k, v) in enumerate(new_cols.items()):
        name = k
        while name in out.columns:
            name = f"{name} "
        out.insert(pos + i, name, v)
    return out


def _near_pairs(index, n):
    """أسماء أخرى قريبة من n بنفس قواعد المطابقة. يعيد [(الاسم, النوع, النسبة, الفروق)]"""
    qw = n.split()
    out = []
    if len(qw) < 3:           # الاسم الثنائي لا يكفي للحكم بالتشابه
        return out
    for c in index._pool(n, qw):
        if c == n:
            continue
        cw = c.split()
        if len(cw) < 3:
            continue
        g = _words_agree(qw, cw)
        if not g or g[1] < 3:
            continue
        if len(cw) != len(qw) and min(len(cw), len(qw)) < 4:
            continue
        k, diffs = g[1], g[2]
        sc = round(fuzz.ratio(" ".join(qw[:k]), " ".join(cw[:k])))
        if not diffs:
            kind = KIND_EXTRA
        elif not _weak(diffs):
            kind = KIND_STRONG
        elif sc >= CANDIDATE_THRESHOLD:
            kind = KIND_WEAK
        else:
            continue
        out.append((c, kind, sc, diffs))
    return out


def find_duplicates(df, name_col, check_near=True, progress_cb=None):
    """
    مكررات عمود واحد. يعيد dict:
      marked: الملف الأصلي + أعمدة التكرار بعد عمود الاسم
      exact:  مجموعات المكرر التام
      pairs:  أزواج الأسماء المتشابهة
      status: حالة كل صف (قائمة)
      stats:  أرقام الملخص
    """
    originals = df[name_col].tolist()
    norms = df[name_col].apply(normalize_name).tolist()
    groups = _groups(norms)
    first = _first_original(originals, norms)

    group_no, exact_rows = {}, []
    for n, rows in groups.items():
        if len(rows) > 1:
            group_no[n] = len(group_no) + 1
            variants = list(dict.fromkeys(str(originals[r - 2]).strip() for r in rows))
            exact_rows.append({
                "رقم المجموعة": group_no[n],
                "الاسم": first[n],
                "عدد التكرار": len(rows),
                "أرقام الصفوف": _fmt_rows(rows, 100),
                "طرق الكتابة المختلفة": " / ".join(variants) if len(variants) > 1 else "",
            })

    near, pairs = {}, []
    if check_near and groups:
        index = _Index(groups.keys())
        seen, total = set(), len(groups)
        for i, n in enumerate(groups, 1):
            for c, kind, sc, diffs in _near_pairs(index, n):
                key = (n, c) if n < c else (c, n)
                if key in seen:
                    continue
                seen.add(key)
                near.setdefault(n, []).append((c, kind, sc, diffs))
                near.setdefault(c, []).append((n, kind, sc, [(b, a) for a, b in diffs]))
                pairs.append({
                    "الاسم الأول": first[n], "صفوف الأول": _fmt_rows(groups[n]),
                    "الاسم الثاني": first[c], "صفوف الثاني": _fmt_rows(groups[c]),
                    "نوع التشابه": kind, "النسبة": f"{sc}%",
                    "الفرق": "، ".join(f"{_show(a)} ← {_show(b)}" for a, b in diffs),
                })
            _tick(progress_cb, i, total)
    elif progress_cb:
        _tick(progress_cb, 1, 1)

    status, pct, notes, grp, cnt, other_rows, similar = [], [], [], [], [], [], []
    for pos, n in enumerate(norms):
        if not n:
            for lst in (status, pct, grp, cnt, other_rows, similar):
                lst.append("")
            notes.append("⬜ خلية فارغة")
            continue
        e, s = n in group_no, near.get(n, [])
        status.append(" + ".join(t for t, ok in ((DUP_EXACT, e), (DUP_NEAR, bool(s))) if ok) or DUP_UNIQUE)
        grp.append(group_no.get(n, ""))
        cnt.append(len(groups[n]) if e else "")
        other_rows.append(_fmt_rows([r for r in groups[n] if r != _excel_row(pos)]) if e else "")
        similar.append(" | ".join(f"{first[c]} (صف {_fmt_rows(groups[c], 5)}) - {k}" for c, k, _, _ in s[:3]))
        s = sorted(s, key=lambda t: -t[2])
        pct.append("100%" if e else (f"{s[0][2]}%" if s else ""))
        parts = []
        if e:
            parts.append(f"🔁 مكرر {len(groups[n])} مرات - المجموعة {group_no[n]}")
            variants = list(dict.fromkeys(str(originals[r - 2]).strip() for r in groups[n]))
            if len(variants) > 1:
                parts.append("كُتب بأكثر من شكل")
        for c, k, sc, diffs in s[:3]:
            d = "، ".join(f"{_show(a)} ← {_show(b)}" for a, b in diffs)
            parts.append(f"≈ يشبه {first[c]} (صف {_fmt_rows(groups[c], 5)}) {sc}% - {k}"
                         + (f": {d}" if d else ""))
        notes.append(" | ".join(parts) or "✔ غير مكرر")

    marked = _insert_after(df, name_col, {
        "حالة التكرار": status, "نسبة التشابه": pct, "ملاحظة": notes, "رقم المجموعة": grp, "عدد التكرار": cnt,
        "صفوف التكرار الأخرى": other_rows, "أسماء متشابهة": similar,
    })
    filled = sum(1 for n in norms if n)
    stats = {
        "📊 عدد الصفوف": len(norms),
        "👤 أسماء فريدة": len(groups),
        "🔁 مجموعات مكررة": len(group_no),
        "📄 صفوف زائدة (مكررة)": filled - len(groups),
        "≈ أزواج متشابهة": len(pairs),
    }
    if filled < len(norms):
        stats["⬜ خلايا فارغة"] = len(norms) - filled
    return dict(marked=marked, exact=pd.DataFrame(exact_rows), pairs=pd.DataFrame(pairs),
                status=status, stats=stats)


def duplicates_report(df, name_col, check_near=True, progress_cb=None):
    """ملف واحد: يعيد (الأوراق, الإحصائيات). الورقة = (اسم, جدول, عمود اللون, لون افتراضي)"""
    d = find_duplicates(df, name_col, check_near, progress_cb)
    sheets = [("الملف مع التعليم", d["marked"], "حالة التكرار", None),
              ("المكررات التامة", d["exact"], None, ORANGE)]
    if check_near:
        sheets.append(("أسماء متشابهة", d["pairs"], "نوع التشابه", YELLOW))
    return sheets, d["stats"]


def compare_files(df1, df2, col1, col2, label1="الملف الأول", label2="الملف الثاني",
                  check_near=True, progress_cb=None):
    """
    ملفان: كل اسم في الأول يُبحث عنه في الثاني بنفس منطق match_names،
    + الأسماء الموجودة في الثاني فقط، + المكررات داخل كل ملف.
    يعيد (الأوراق, الإحصائيات)
    """
    norms1 = df1[col1].apply(normalize_name).tolist()
    norms2 = df2[col2].apply(normalize_name).tolist()
    groups2 = _groups(norms2)
    first2 = _first_original(df2[col2].tolist(), norms2)
    index = _Index(groups2.keys())
    label_of = lambda c: first2[c]

    cols = {k: [] for k in ("st", "m", "sc", "rw", "note")}
    confirmed, maybe, cache = set(), {}, {}
    cnt = dict(ok=0, warn=0, cand=0, none=0)
    cb0 = _sub_progress(progress_cb, 0, 3)
    total = len(norms1)
    for i, n in enumerate(norms1, 1):
        st_ = m = sc = rw = note = ""
        if n:
            if n not in cache:
                cache[n] = index.find(n)
            res = cache[n]
            if res["best"] and not res["rivals"]:
                b = res["best"]
                confirmed.add(b)
                times = len(groups2[b])
                st_ = f"✅ موجود في {label2}" + (f" ({times} مرات)" if times > 1 else "")
                m, sc, rw = first2[b], f"{round(res['score'])}%", _fmt_rows(groups2[b])
                note = _similarity_note(res, label_of)
                cnt["ok"] += 1
            elif res["best"]:
                cands = [res["best"]] + res["rivals"]
                for c in cands:
                    maybe.setdefault(c, []).append(_excel_row(i - 1))
                st_ = NOTE_CLOSE_RIVALS
                note = " | ".join(f"{first2[c]} (صف {_fmt_rows(groups2[c], 5)})" for c in cands[:3])
                cnt["warn"] += 1
            elif res["candidate"]:
                c, s = res["candidate"]
                maybe.setdefault(c, []).append(_excel_row(i - 1))
                st_ = NOTE_CANDIDATE
                m, sc, rw = first2[c], f"{s}%", _fmt_rows(groups2[c])
                note = _similarity_note(res, label_of)
                cnt["cand"] += 1
            else:
                st_ = f"❌ غير موجود في {label2}"
                note = _similarity_note(res, label_of)
                cnt["none"] += 1
        for k, v in zip(("st", "m", "sc", "rw", "note"), (st_, m, sc, rw, note)):
            cols[k].append(v)
        _tick(cb0, i, total)

    d1 = find_duplicates(df1, col1, check_near, _sub_progress(progress_cb, 1, 3))
    d2 = find_duplicates(df2, col2, check_near, _sub_progress(progress_cb, 2, 3))

    main = _insert_after(df1, col1, {
        "ملاحظة": cols["st"], f"الاسم في {label2}": cols["m"], "نسبة التطابق": cols["sc"],
        f"الصفوف في {label2}": cols["rw"], "تشابه قريب": cols["note"],
        f"التكرار داخل {label1}": d1["status"],
    })

    keep, st2 = [], []
    for pos, n in enumerate(norms2):
        if n and n not in confirmed:
            keep.append(pos)
            st2.append(f"❔ قد يقابل صف {_fmt_rows(maybe[n], 5)} في {label1} - تحقق"
                       if n in maybe else f"❌ موجود في {label2} فقط")
    only2 = df2.iloc[keep].reset_index(drop=True)
    only2.insert(0, "رقم الصف", [_excel_row(p) for p in keep])
    only2 = _insert_after(only2, col2, {"ملاحظة": st2,
                                        f"التكرار داخل {label2}": [d2["status"][p] for p in keep]})

    sheets = [(f"{label1} مقابل {label2}", main, "ملاحظة", None),
              (f"في {label2} فقط", only2, "ملاحظة", None),
              (f"مكررات {label1}", d1["exact"], None, ORANGE),
              (f"مكررات {label2}", d2["exact"], None, ORANGE)]
    if check_near:
        sheets += [(f"متشابهة {label1}", d1["pairs"], "نوع التشابه", YELLOW),
                   (f"متشابهة {label2}", d2["pairs"], "نوع التشابه", YELLOW)]
    stats = {
        f"📊 {label1}": len(norms1),
        f"📊 {label2}": len(norms2),
        "✅ موجود في الاثنين": cnt["ok"],
        "⚠️ تحقق يدوي": cnt["warn"],
        "❔ مرشح قريب": cnt["cand"],
        f"❌ في {label1} فقط": cnt["none"],
        f"➕ في {label2} فقط": len(keep),
        f"🔁 مجموعات مكررة - {label1}": d1["stats"]["🔁 مجموعات مكررة"],
        f"🔁 مجموعات مكررة - {label2}": d2["stats"]["🔁 مجموعات مكررة"],
    }
    return sheets, stats


_FILL_RULES = (("✏️", YELLOW), ("🔁", ORANGE), ("⚠️", ORANGE), ("❔", BLUE), ("≈", BLUE), ("✅", GREEN), ("❌", RED))


def _sheet_title(name, used):
    t = re.sub(r'[\[\]:*?/\\]', '', str(name)).strip()[:31] or "ورقة"
    base, i = t, 2
    while t in used:
        suffix = f" {i}"
        t = base[:31 - len(suffix)] + suffix
        i += 1
    used.add(t)
    return t


def to_excel_sheets(sheets):
    """كتابة عدة أوراق ملوّنة: كل ورقة (اسم, جدول, عمود اللون, لون افتراضي)"""
    output = BytesIO()
    used = set()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for name, df, status_col, default_fill in sheets:
            if df is None:
                continue
            if df.empty:
                df = pd.DataFrame({"ملاحظة": ["لا توجد نتائج"]})
                status_col, default_fill = None, None
            title = _sheet_title(name, used)
            df.to_excel(writer, index=False, sheet_name=title)
            ws = writer.sheets[title]
            ws.sheet_view.rightToLeft = True
            _autofit(ws)
            hdr = {cell.value: i for i, cell in enumerate(ws[1])}
            si = hdr.get(status_col) if status_col else None
            for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
                val = str(row[si].value or "") if si is not None else ""
                fill = next((f for mark, f in _FILL_RULES if mark in val), default_fill)
                if fill is not None:
                    for cell in row:
                        cell.fill = fill
    output.seek(0)
    return output

# ============ استخراج المضاف بين نسختين (قديمة وجديدة) ============
# النسخة الجديدة = القديمة + زيادة. لا نعرف أي الصفوف هي الزيادة، فنستخرجها بعدّ الأسماء:
#   لكل اسم (بعد التطبيع): عدد مرات ظهوره في الجديد - عدد مرات ظهوره في القديم = الزيادة.
#   المرور من أسفل الجديد للأعلى، لأن الإضافات تكون غالباً في آخر الملف.
# ثم يُفحص كل اسم مضاف مقابل القديم بنفس منطق match_names.

ADD_DUP = "🔁 الاسم موجود أصلاً في القديم - مكرر أو شخص بنفس الاسم"
ADD_EDIT = "✏️ تعديل إملائي محتمل لاسم قديم"
ADD_SIMILAR = "⚠️ مشابه لاسم موجود في القديم - تحقق"
ADD_NEW = "✅ جديد - غير موجود في القديم"
REM_EDIT = "✏️ ربما عُدّل إملاؤه في الجديد"
REM_GONE = "❌ موجود في القديم ومحذوف من الجديد"


def split_added_removed(old_norms, new_norms):
    """يعيد (مواقع الصفوف المضافة في الجديد, مواقع الصفوف المحذوفة/المعدّلة في القديم)"""
    from collections import deque, defaultdict
    queues=defaultdict(deque)
    for i,n in enumerate(old_norms):
        if n:
            queues[n].append(i)
    added=[]
    for i,n in enumerate(new_norms):
        if n and queues[n]:
            queues[n].popleft()
        elif n:
            added.append(i)
    return added, sorted(i for rows in queues.values() for i in rows)


def monthly_keys(old_df,new_df,old_norms,new_norms,id_cols,changes):
    def val(x):
        return "" if pd.isna(x) else str(x).strip()
    def keys(df,names,col):
        ids=df[col].map(val).tolist() if col is not None else [""]*len(names)
        return [("id",x) if x else ("name",n) if n else None for n,x in zip(names,ids)]
    old,new=[keys(df,ns,c) for df,ns,c in zip((old_df,new_df),(old_norms,new_norms),id_cols)]
    co,cn=Counter(old),Counter(new)
    uncertain={k for k in co.keys() & cn.keys() if k and max(co[k],cn[k])>1}
    detail=[]
    from collections import defaultdict
    positions=defaultdict(lambda:[[],[]])
    for side,ks in enumerate((old,new)):
        for i,k in enumerate(ks):
            if k in uncertain:
                positions[k][side].append(i+2)
    for k,(aa,bb) in positions.items():
        detail.append({"القيمة":k[1],"صفوف القديم":_fmt_rows(aa,100),"صفوف الجديد":_fmt_rows(bb,100),
                       "فرق العدد":len(bb)-len(aa),"التفسير":"⚠️ تعدد الصفوف. تحديد الصف الزائد أو الناقص تقديري"})
    index={k:i for i,k in enumerate(old) if k and co[k]==1}
    edits=[]
    for j,k in enumerate(new):
        if k not in index or cn[k]!=1:
            continue
        i=index[k]
        pairs=[(str(a),val(old_df[a].iat[i]),val(new_df[b].iat[j])) for a,b in changes]
        if k[0]=='id':
            pairs.append(("الاسم بعد التطبيع",old_norms[i],new_norms[j]))
        for field,x,y in pairs:
            if x!=y:
                edits.append({"صف القديم":i+2,"صف الجديد":j+2,"المفتاح":k[1],"أساس الربط":"معرف" if k[0]=="id" else "اسم فريد فقط",
                              "الحقل":field,"قبل":x,"بعد":y})
    return old,new,uncertain,pd.DataFrame(detail),pd.DataFrame(edits)


def extract_added(old_df, new_df, old_col, new_col, label_old="القديم", label_new="الجديد",
                  check_near=True, progress_cb=None, id_cols=(None,None), changes=()):
    """يعيد (الأوراق, الإحصائيات) بنفس شكل compare_files"""
    old_norms = old_df[old_col].apply(normalize_name).tolist()
    new_norms = new_df[new_col].apply(normalize_name).tolist()
    ko,kn,uncertain,amb,edits=monthly_keys(old_df,new_df,old_norms,new_norms,id_cols,changes)
    added, removed = split_added_removed(ko,kn)

    groups_old = _groups(old_norms)
    first_old = _first_original(old_df[old_col].tolist(), old_norms)
    removed_set = {old_norms[i] for i in removed}
    index = _Index(groups_old.keys())
    label_of = lambda c: first_old[c]
    new_originals = new_df[new_col].tolist()

    cols = {k: [] for k in ("st", "m", "sc", "rw", "note")}
    edited_to = {}          # اسم قديم اختفى -> [(صف في الجديد, الاسم الجديد)]
    cnt = dict(dup=0, edit=0, sim=0, cand=0, new=0)
    cache = {}
    cb0 = _sub_progress(progress_cb, 0, 2)
    total = len(added)

    def link(c, i):
        if id_cols[0] is None and c in removed_set:
            edited_to.setdefault(c, []).append((_excel_row(i), new_originals[i]))
            return True
        return False

    for j, i in enumerate(added, 1):
        n = new_norms[i]
        if n not in cache:
            cache[n] = index.find(n)
        res = cache[n]
        m = sc = rw = ""
        note = _similarity_note(res, label_of)
        target = None
        if res["best"] and not res["rivals"]:
            target = res["best"]
            if target == n:
                st_ = ADD_DUP
                cnt["dup"] += 1
            elif link(target, i):
                st_ = ADD_EDIT
                cnt["edit"] += 1
            else:
                st_ = ADD_SIMILAR
                cnt["sim"] += 1
            sc = f"{round(res['score'])}%"
        elif res["best"]:
            cands = [res["best"]] + res["rivals"]
            for c in cands:
                link(c, i)
            st_ = NOTE_CLOSE_RIVALS
            note = " | ".join(f"{first_old[c]} (صف {_fmt_rows(groups_old[c], 5)})" for c in cands[:3])
            cnt["sim"] += 1
        elif res["candidate"]:
            target, s = res["candidate"]
            if link(target, i):
                st_ = ADD_EDIT + " (❔ تحقق)"
                cnt["edit"] += 1
            else:
                st_ = NOTE_CANDIDATE
                cnt["cand"] += 1
            sc = f"{s}%"
        else:
            st_ = ADD_NEW
            cnt["new"] += 1
        if kn[i] in uncertain:
            st_="⚠️ صف زائد تقديري | "+st_
        if target:
            m, rw = first_old[target], _fmt_rows(groups_old[target])
        for k, v in zip(("st", "m", "sc", "rw", "note"), (st_, m, sc, rw, note)):
            cols[k].append(v)
        _tick(cb0, j, total)
    if not total:
        _tick(cb0, 1, 1)

    added_df = new_df.iloc[added].reset_index(drop=True)
    d = find_duplicates(added_df, new_col, check_near, _sub_progress(progress_cb, 1, 2))

    main = _insert_after(added_df, new_col, {
        "الحالة": cols["st"], f"الاسم في {label_old}": cols["m"], "نسبة التطابق": cols["sc"],
        f"الصفوف في {label_old}": cols["rw"], "تشابه قريب": cols["note"],
        "التكرار داخل المضاف": d["status"],
    })
    main.insert(0, f"رقم الصف في {label_new}", [_excel_row(i) for i in added])

    rst, rnew = [], []
    for i in removed:
        hits = edited_to.get(old_norms[i])
        if hits:
            shorter = len(normalize_name(hits[0][1]).split()) < len(old_norms[i].split())
            rst.append(f"{REM_EDIT} (صف {_fmt_rows([r for r, _ in hits], 5)})"
                       + (" - حُذفت كلمات من الاسم" if shorter else " - تغيّر حرف"))
            rnew.append(" / ".join(dict.fromkeys(str(nm) for _, nm in hits)))
        else:
            rst.append(REM_GONE)
            rnew.append("")
    for j,i in enumerate(removed):
        if ko[i] in uncertain:
            rst[j]+=" | ⚠️ صف تقديري"
    rem = old_df.iloc[removed].reset_index(drop=True)
    rem = _insert_after(rem, old_col, {"الحالة": rst, f"الاسم في {label_new}": rnew})
    rem.insert(0, f"رقم الصف في {label_old}", [_excel_row(i) for i in removed])

    sheets = [(f"المضاف في {label_new}", main, "الحالة", None),
              ("المحذوف أو المعدّل", rem, "الحالة", None),
              ("مكررات داخل المضاف", d["exact"], None, ORANGE)]
    if check_near:
        sheets.append(("متشابهة داخل المضاف", d["pairs"], "نوع التشابه", YELLOW))
    stats = {
        f"📊 {label_old}": len(old_df),
        f"📊 {label_new}": len(new_df),
        "📐 الفرق في العدد": len(new_df) - len(old_df),
        "➕ المضاف": len(added),
        "➖ محذوف أو معدّل": len(removed),
        "✅ جديد فعلاً": cnt["new"],
        "🔁 اسمه موجود في القديم": cnt["dup"],
        "✏️ تعديل إملائي محتمل": cnt["edit"],
        "⚠️ مشابه - تحقق": cnt["sim"],
        "❔ مرشح قريب": cnt["cand"],
        "🔁 مجموعات مكررة داخل المضاف": d["stats"]["🔁 مجموعات مكررة"],
    }
    sheets.extend([("التباس الصفوف",amb,None,ORANGE),("تغييرات الحقول",edits,None,YELLOW)])
    stats.update({"مجموعات تحتاج تمييزاً":len(amb),"تغييرات الحقول":len(edits),
                  "أسماء فارغة في الجديد":new_norms.count(""),"أسماء فارغة في القديم":old_norms.count("")})
    return sheets, stats


# ============ تدقيق شهري كامل: الشهر الماضي مقابل هذا الشهر ============

ERR_SHORT = "❌ اسم ثنائي - كلمتان ملتصقتان غالباً"
ERR_ABD = "❌ الاسم ينتهي بـ«عبد» - مبتور"
ERR_HIDDEN = "⚠️ رمز مخفي أو حرف غير عربي"
THREE_WORDS = "⚠️ اسم ثلاثي - لا يكفي لتمييز الشخص"
_NON_AR = re.compile(r'[^\u0600-\u06FF\s]')


def name_errors(df, name_col):
    """أخطاء الكتابة + الأسماء الثلاثية. يعيد (جدول الأخطاء, جدول الثلاثية)"""
    errs, three = [], []
    for pos, o in enumerate(df[name_col].tolist()):
        n = normalize_name(o)
        if not n:
            continue
        row, w, issues = _excel_row(pos), len(n.split()), []
        if w <= 2:
            issues.append(ERR_SHORT)
        if n.endswith(" عبد"):
            issues.append(ERR_ABD)
        if _NON_AR.search(str(o)):
            issues.append(ERR_HIDDEN)
        if issues:
            errs.append({"رقم الصف": row, "الاسم": o, "الخطأ": " | ".join(issues)})
        if w == 3:
            three.append({"رقم الصف": row, "الاسم": o, "الحالة": THREE_WORDS})
    return pd.DataFrame(errs), pd.DataFrame(three)


def monthly_audit(old_df, new_df, old_col, new_col, label_old="الشهر الماضي", label_new="هذا الشهر",
                  check_near=True, progress_cb=None, id_cols=(None,None), changes=()):
    """
    تدقيق قائمة هذا الشهر قبل الصرف:
      المكرر التام والمشابه داخل القائمة الجديدة كلها، أخطاء الكتابة، الأسماء الثلاثية،
      المضاف (جديد/مكرر/تعديل)، ومن خرج من القائمة أو تغيّرت كتابة اسمه.
    """
    a_sheets, a_stats = extract_added(old_df, new_df, old_col, new_col, label_old, label_new,
                                      False, _sub_progress(progress_cb, 0, 3), id_cols, changes)
    main, rem = a_sheets[0][1], a_sheets[1][1]
    added_rows = set(main[f"رقم الصف في {label_new}"].tolist())

    d = find_duplicates(new_df, new_col, check_near, _sub_progress(progress_cb, 1, 3))
    rows_of = lambda s: [int(x) for x in str(s).replace("،", " ").replace("+", " ").split() if x.isdigit()]
    kind_of = lambda s: "مضاف" if any(r in added_rows for r in rows_of(s)) else "قديم"

    ex = d["exact"].copy()
    if not ex.empty:
        ex.insert(0, "الحالة", "🔁 مكرر تام - راجع إن كان التكرار مقصوداً")
        ex["مضاف/قديم"] = [kind_of(s) for s in ex["أرقام الصفوف"]]
    pairs = d["pairs"].copy()
    strong = weak = pd.DataFrame()
    if not pairs.empty:
        pairs["الأول"] = [kind_of(s) for s in pairs["صفوف الأول"]]
        pairs["الثاني"] = [kind_of(s) for s in pairs["صفوف الثاني"]]
        is_weak = pairs["نوع التشابه"] == KIND_WEAK
        strong = pairs[~is_weak].copy()
        strong["نوع التشابه"] = "⚠️ " + strong["نوع التشابه"]
        strong = strong.sort_values("نوع التشابه", ascending=False).reset_index(drop=True)
        weak = pairs[is_weak].reset_index(drop=True)

    errs, three = name_errors(new_df, new_col)
    _tick(_sub_progress(progress_cb, 2, 3), 1, 1)

    st_ = rem["الحالة"].astype(str) if not rem.empty else pd.Series(dtype=str)
    gone = int(st_.str.startswith("❌").sum())
    shortened = int(st_.str.contains("حُذفت كلمات", regex=False).sum())
    edited = int(st_.str.startswith("✏️").sum())

    stats = {
        f"📊 {label_old}": len(old_df),
        f"📊 {label_new}": len(new_df),
        "📐 الفرق في العدد": len(new_df) - len(old_df),
        "🔁 مكرر تام": d["stats"]["🔁 مجموعات مكررة"],
        "⚠️ مشابه قوي": len(strong),
        "❔ مشابه ضعيف": len(weak),
        "❌ أخطاء كتابة": len(errs),
        "⚠️ أسماء ثلاثية": len(three),
        "✅ جدد فعلاً": a_stats["✅ جديد فعلاً"],
        f"❌ خرجوا من {label_new}": gone,
        "✏️ تغيّرت كتابة الاسم": edited,
        "✂️ منها قُصّر الاسم": shortened,
        "➕ المضاف": a_stats["➕ المضاف"],
        "➖ محذوف أو معدّل": a_stats["➖ محذوف أو معدّل"],
    }
    for key in ("مجموعات تحتاج تمييزاً","تغييرات الحقول","أسماء فارغة في الجديد","أسماء فارغة في القديم"):
        stats[key]=a_stats[key]
    notes = {
        "🔁 مكرر تام": "تكرار الاسم قد يكون مقصوداً",
        "⚠️ مشابه قوي": "نفس الاسم مع لقب زائد، أو فرق نقاط - غالباً نفس الشخص بكتابتين",
        "❔ مشابه ضعيف": "حرف مختلف (احمد/محمد) - غالباً أشخاص مختلفون",
        "❌ أخطاء كتابة": "كلمات ملتصقة، اسم مبتور بـ«عبد»، رموز مخفية",
        "⚠️ أسماء ثلاثية": "ناقصة - لا تكفي للتمييز",
        "✅ جدد فعلاً": f"لم يعثر البحث على مقابل في {label_old}",
        f"❌ خرجوا من {label_new}": "تأكد أن حذفهم مقصود",
        "✏️ تغيّرت كتابة الاسم": f"تعديل محتمل لاسم في {label_old}",
    }
    summ = pd.DataFrame([{"البند": k, "العدد": v, "الشرح": notes.get(k, "")} for k, v in stats.items()])

    sheets = [("الملخص", summ, None, None),
              ("1 مكرر تام", ex, "الحالة", None),
              ("2 مشابه قوي", strong, "نوع التشابه", None),
              ("3 أخطاء كتابة", errs, "الخطأ", None),
              (f"4 المضاف في {label_new}", main, "الحالة", None),
              ("5 خرجوا أو تغيرت كتابتهم", rem, "الحالة", None),
              ("6 أسماء ثلاثية", three, "الحالة", None)]
    if check_near:
        sheets.append(("7 مشابه ضعيف", weak, "نوع التشابه", None))
    sheets.extend(a_sheets[-2:])
    return sheets, stats
