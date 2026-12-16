"""Rank source rows without consuming them. Scores describe text, not identity."""
from collections import defaultdict, Counter
from functools import lru_cache
import re
import pandas as pd
import matcher_core as m

VERSION='3.5'   # يجب أن يطابق VERSION في app_streamlit.py و matcher_core.py

OK='✅ تطابق كامل'
STRONG='🟡 ترشيح قوي'
CHECK='⚠️ مراجعة'
NEAR='❔ مرشح قريب'
TIE='🟣 تعادل'
MISS='❌ غير موجود'
SAME='سجل مكرر بنفس الحساب، مُلئت الحقول المتفقة'
ROW='صف الأصل'
SRC='المصدر'
NAME='الاسم المطابق'
NOTE='سبب القرار'
LEVEL='الثقة'
DBROW='صف القاعدة'
SCORE='تشابه الاسم'
SCH='مدرسة القاعدة'
MULTI='عدد المنافسين'
OPTIONS='تفاصيل المنافسين'
COLORS={OK:m.GREEN,STRONG:m.YELLOW,CHECK:m.ORANGE,NEAR:m.BLUE,TIE:m.PURPLE,MISS:m.RED}
PLUS='المطور المتوازن'
BASE='الأصلي'
COMPARE='مقارنة المحركين'

def norm(v):
    return m.normalize_name(re.sub('[\u200b-\u200f\ufeff\u202a-\u202e\u2066-\u2069]', '', str(v))) if not pd.isna(v) else ''

def length(n):
    return len(n.replace('عبد ', 'عبد').split())

# كلمات تصف المدرسة ولا تميّزها. حذفها من أحد الاسمين اختصار، وليس مدرسة أخرى
GENERIC=set(m.normalize_school_name('مدرسة مدارس م بنين بنات مختلطة ابتدائية متوسطة اعدادية ثانوية صباحي صباحية مسائي مسائية').split())
SHORT=1.5   # اسم مدرسة مختصر: يكفي للقبول، ويبقى التطابق الكامل (2) أولى منه

def bare(w):
    for pre in ('لل','ال'):
        if w.startswith(pre) and len(w)>len(pre)+2:
            return w[len(pre):]
    return w

def core_words(s):
    """الكلمات المميزة فقط: «مدرسة النور الابتدائية للبنين» ← نور"""
    return [w for w in (bare(x) for x in re.split(r'[\s.،,()/-]+',s) if x) if w not in GENERIC]

def school(a,b):
    a,b=map(m.normalize_school_name,(a,b))
    if not a or not b:
        return 0,'غير متوفرة'
    if a==b:
        return 2,'متطابقة'
    for words in ('بنين بنات','الاولي الثانية الثالثة الرابعة الخامسة','ابتدائية متوسطة اعدادية ثانوية','صباحي مسائي'):
        keys=m.normalize_name(words).split()
        x,y=({k for k in keys if k in s} for s in (a,b))
        if x and y and x!=y:
            return -1,'تعارض في وصف المدرسة'
    x,y=core_words(a),core_words(b)
    if x and x==y:
        return SHORT,'متطابقة (اسم مختصر)'
    pct=m.fuzz.ratio(a,b)
    return (1,'متقاربة') if pct>=85 else (-1,'مختلفة')

def account(vals,fields):
    """الآيبان (أو رقم الحساب إن لم يُختر آيبان) في السجل. يعيد نصاً فارغاً إذا لم يكن موثوقاً"""
    names={f:m.normalize_name(f) for f in fields}
    cols=[f for f,n in names.items() if 'iban' in n or 'ايبان' in n]
    if not cols:
        cols=[f for f,n in names.items() if 'حساب' in n and 'رقم' in n]
    found=set()
    for f in cols:
        v=vals.get(f,'')
        if pd.isna(v) or not str(v).strip():
            continue
        # إكسل يحفظ 15 خانة فقط في الأرقام، فما زاد عنها قد يكون مبتوراً
        if not isinstance(v,str) and abs(v)>=1e15:
            return ''
        found.add(re.sub(r'[\W_]','',str(v)).upper())
    v=found.pop() if len(found)==1 else ''
    digits=re.sub(r'\D','',v)
    return v if len(digits)>=6 and len(set(digits))>1 else ''

def same_account(top,fields):
    """سجلات متعادلة لنفس الاسم ونفس الحساب: سجل موحد بالحقول المتفقة فقط، أو None"""
    if len({x[3] for x in top})!=1:
        return None
    accounts={account({f:x[1]['بيانات | '+str(f)] for f in fields},fields) for x in top}
    if len(accounts)!=1 or '' in accounts:
        return None
    rec,differ={},[]
    for key in top[0][1]:
        vals={}
        for x in top:
            v=x[1].get(key,'')
            if not pd.isna(v) and str(v).strip():
                vals.setdefault(re.sub(r'\s','',str(v)).upper(),v)
        rec[key]=next(iter(vals.values())) if len(vals)==1 else ''
        if len(vals)>1 and key.startswith('بيانات | '):
            differ.append(key[len('بيانات | '):])
    labels=list(dict.fromkeys(x[1][SRC] for x in top))
    rec[SRC]=' + '.join(labels)
    rec[DBROW]='، '.join((x[1][SRC]+' ' if len(labels)>1 else '')+str(x[1][DBROW]) for x in top)
    rec[NAME]=top[0][1][NAME]
    return rec,differ

def signatures(n):
    w=n.split()
    if len(w)<3:
        return
    yield ('dots',''.join(m._CLS.get(c,c) for c in n))
    yield ('flat',n.replace(' ',''))
    for i in range(len(w)):
        yield (i,' '.join(w[:i]+w[i+1:]))

class Search(m._Index):
    def __init__(self, names):
        super().__init__(names)
        self.blocks=defaultdict(list)
        self.freq=Counter()
        for n in self.names:
            self.freq[' '.join(n.split()[1:])]+=1
            for key in signatures(n):
                self.blocks[key].append(n)
    def pool(self,n):
        w=n.split()
        if len(w)<3:
            return {n} & self.set
        if n in self.set:
            pool=set(self.first3.get(' '.join(w[:3]),[]))
            for i in range(3,len(w)):
                prefix=' '.join(w[:i])
                if prefix in self.set:
                    pool.add(prefix)
        else:
            pool=set(self._pool(n,w))
        for key in signatures(n):
            pool.update(self.blocks.get(key,()))
        return pool

def word(a,b):
    return m._word_sim(a,b)

def assess(n,c):
    if n==c:
        return 100.,'تام','الاسم كامل بعد التطبيع'
    q,w=n.split(),c.split()
    if min(len(q),len(w))<3:
        return None
    g=m._words_agree(q,w)
    if g and not (len(w)<len(q) and len(w)<4):
        diffs=g[2]
        desc='، '.join(m._show(a)+' ← '+m._show(b) for a,b in diffs)
        if len(q)!=len(w):
            desc+=' | طول مختلف' if desc else 'تطابق الجزء المشترك فقط'
        if not m._weak(diffs):
            score=100-5*abs(len(w)-len(q))-sum(100-word(a,b) for a,b in diffs)/g[1]
            return min(99.,score),'قوي',desc
        shared=m.fuzz.ratio(' '.join(q[:g[1]]),' '.join(w[:g[1]]))
        if shared>=85:
            return min(98.,shared-4*abs(len(q)-len(w))),'قريب',desc
    if word(q[0],w[0])>=80 and word(q[1],w[1])>=70:
        sc=round(m._align_score(q,w))
        if sc>=85:
            return min(98,sc),'قريب','تشابه بعد محاذاة الكلمات'
    return None

def run(query, databases, col, school_col, fields, cb=None, inline=False):
    # databases = [(label, frame, name column, school column or None)]
    groups=defaultdict(list)
    for label,df,nc,sc in databases:
        needed=list(dict.fromkeys([nc]+([sc] if sc is not None else [])+[x for x in fields if x in df]))
        for i,vals in zip((x+2 for x in df.index),df[needed].itertuples(index=False,name=None)):  # الفهرس يحفظ رقم الصف الأصلي بعد حذف صفوف
            data=dict(zip(needed,vals))
            n=norm(data[nc])
            if n:
                groups[n].append((label,i,data[nc],data.get(sc,''),data))
    idx=Search(groups)
    @lru_cache(20000)
    def lookup(n):
        out=[]
        for c in sorted(idx.pool(n)):
            match=assess(n,c)
            if match:
                out.append((c,*match))
        return out
    main,others,conf=[],[],[]
    for at,(i,raw) in enumerate(zip((x+2 for x in query.index),query[col].tolist())):
        n=norm(raw)
        sch=query[school_col].iat[at] if school_col is not None else ''
        ranked=[]
        for c,score,kind,reason in lookup(n) if n else ():
            for label,j,name,s,vals in groups[c]:
                bonus,sm=school(sch,s) if school_col is not None else (0,'')
                rec={SRC:label,DBROW:j,NAME:name,SCORE:f'{m.fuzz.ratio(n,c):.1f}%', 'نوع التشابه':kind,'فرق الاسم':reason}
                if school_col is not None:
                    rec.update({SCH:s,'فحص المدرسة':sm,'نسبة المدرسة':f'{m.school_similarity(m.normalize_school_name(sch),m.normalize_school_name(s)):.0f}%' if bonus else ''})
                rec.update({'بيانات | '+str(x):vals.get(x,'') for x in fields})
                # Exact names outrank fuzzy ones. Never break a tie by source order.
                rank=(dict(تام=3,قوي=2,قريب=1)[kind],round(score+bonus*1.5,3))
                ranked.append((rank,rec,bonus,c))
        ranked.sort(key=lambda x:x[0],reverse=True)
        out={ROW:i,'الاسم الأصلي':raw}
        if school_col is not None:
            out['المدرسة الأصلية']=sch
        tied=len(ranked)>1 and ranked[0][0]==ranked[1][0]
        out[MULTI]=len(ranked) if tied else max(0,len(ranked)-1)
        labels={r[1][SRC] for r in ranked}
        if not ranked:
            level,why=MISS,'الاسم فارغ' if not n else 'لا يوجد مرشح ضمن شروط البحث'
        elif tied and (same:=same_account([x for x in ranked if x[0]==ranked[0][0]],fields)):
            rec,differ=same
            out.update(rec)
            level,why=CHECK,SAME
            if differ:
                why+=' | حقول مختلفة تُركت فارغة: '+'، '.join(differ)
            if any(x[0]!=ranked[0][0] for x in ranked):
                why+=' | توجد بدائل أخرى في التفاصيل'
            if rec['نوع التشابه']!='تام':
                why+=' | '+rec['فرق الاسم']
            if school_col is not None and ranked[0][2]<SHORT:
                why+=' | المدرسة '+(rec['فحص المدرسة'] or 'غير مؤكدة')
        elif tied:
            level,why=TIE,'تساوى أفضل المرشحين، راجع كل السجلات في التفاصيل'
        else:
            rank,r,bonus,c=ranked[0]
            out.update(r)
            why=r['فرق الاسم']
            kind=r['نوع التشابه']
            significant=any(x[1]['نوع التشابه']!='قريب' or x[0][1]>= (88 if x[1][SRC]!=r[SRC] else 92) for x in ranked[1:])
            if len(ranked)>1 and (significant or kind!='تام'):
                level=CHECK
                why+=' | منافس في قاعدة أخرى' if len(labels)>1 else ' | يوجد منافس داخل القاعدة'
            elif length(n)<3 or not re.search('[ء-ي]',n):
                level=CHECK
                why+=' | اسم قصير أو غير عربي'
            elif kind=='تام':
                level=OK
            elif kind=='قريب':
                level=NEAR
            else:
                tail=' '.join(n.split()[1:])
                count=idx.freq[tail]
                level=STRONG if min(length(c),length(n))>=4 and count<=1 and len(c.split())==len(n.split()) else CHECK
                if c.split()[1:]==n.split()[1:]:
                    why+=f' | صيغ تشترك ببقية الاسم في الفهرس: {count}'
            if level==OK and len(ranked)>1:
                why+=' | بدائل أقل تشابهاً في التفاصيل'
            if school_col is not None and bonus<SHORT:
                level=CHECK
                why+=' | المدرسة '+r['فحص المدرسة']
        out[LEVEL],out[NOTE]=level,why
        alts=ranked if tied else ranked[1:]
        if inline and alts and not tied:
            out.update({'المنافس | '+str(k):v for k,v in alts[0][1].items()})
        for pos,(rank,r,_,_) in enumerate(alts,1):
            others.append({ROW:i,'الاسم الأصلي':raw,'ترتيب العرض':pos,'الوضع':'متساوٍ' if tied and rank==ranked[0][0] else 'بديل',**r})
        if len(labels)>1:
            for _,r,_,_ in ranked:
                conf.append({ROW:i,'الاسم الأصلي':raw,**r})
        main.append(out)
        m._tick(cb,at+1,len(query))
    fixed=[ROW,'الاسم الأصلي',LEVEL,NOTE,MULTI,SRC,DBROW,NAME,SCORE]+['بيانات | '+str(x) for x in fields]
    df=pd.DataFrame(main)
    return df.reindex(columns=fixed+[x for x in df if x not in fixed],fill_value=''),pd.DataFrame(others),pd.DataFrame(conf)

def original(q,dbs,col,sc,fields,cb):
    label,d,n,s=dbs[0]
    if len(dbs)==2:
        l2,d2,n2,s2=dbs[1]
        return m.match_two_databases(q,d,d2,col,n,n2,label,l2,sc,s,s2,fields,cb)[0]
    if sc is not None:
        return m.match_names_dual(q,d,col,n,sc,s,fields,cb)
    return m.match_names(q,d,col,n,fields,cb)

def compare(old,new,fields,label):
    def clean(v):
        return '' if pd.isna(v) else str(v).strip()
    diff=[]
    for a,b in zip(old.to_dict('records'),new.to_dict('records')):
        x,y=clean(a[NAME]),clean(b[NAME])
        before=clean(a.get(SRC,label)) if x else ''
        after=clean(b[SRC])
        changes=[str(c) for c in fields if clean(a.get(c,''))!=clean(b['بيانات | '+str(c)])]
        typ=('فقد من الرئيسي' if x and not y else 'استرجاع إضافي' if y and not x else
             'تغيّر الاختيار أو البيانات' if changes or x!=y or before!=after else 'نفس البيانات')
        row={ROW:b[ROW],'الاسم الأصلي':b['الاسم الأصلي'],'المقارنة':typ,'الحقول المتغيرة':'، '.join(changes),
             'مطابق القديم':x,'مطابق المطور':y,'مصدر القديم':before,'مصدر المطور':after,
             'قرار القديم':a.get('ملاحظة الاسم',a.get('ملاحظة','')),LEVEL:b[LEVEL]}
        for c in fields:
            row['قديم | '+str(c)]=a.get(c,'')
            row['مطور | '+str(c)]=b['بيانات | '+str(c)]
        diff.append(row)
    return pd.DataFrame(diff)

def export(tables):
    buf=m.BytesIO()
    with pd.ExcelWriter(buf,engine='openpyxl') as writer:
        for title,df in tables:
            if df is None or df.empty:
                continue
            df.to_excel(writer,index=False,sheet_name=title)
            ws=writer.sheets[title]
            ws.sheet_view.rightToLeft=True
            ws.freeze_panes='C2'
            ws.auto_filter.ref=ws.dimensions
            m._autofit(ws)
            ci=list(df).index(LEVEL) if LEVEL in df else None
            for row in ws:
                fill=COLORS.get(row[ci].value) if ci is not None else None
                for cell in row:
                    if cell.data_type=='f':
                        cell.data_type='s'
                    if fill:
                        cell.fill=fill
    return buf.getvalue()
