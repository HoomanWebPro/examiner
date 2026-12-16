import pypdfium2 as P, pypdf, re, json, glob, os
D='/mnt/user-data/uploads'
DG={'0':'1','1':'0','2':'2','۰':'3','4':'4','۹':'6','۷':'7','۸':'8'}
AN={'0':1,'2':2,'۰':3,'4':4}
NUM=re.compile(r'(?<![A-Za-z$0-9۰۷۸۹])[0-9۰۷۸۹]+(?:[٫,.][0-9۰۷۸۹]+)?(?![A-Za-z])')
EXC='میلیون|میلیارد|میان|میانگین|میزان|میدان|میدانی|میوه|میز|میراث|میل|میخ|میکروب|میکرو|میانه|میثاق|میانی|میهن'
EXA=['میلیون','میلیارد','میانگین','میان','میزان','میدان','میراث','میثاق','میهن','میکرو']
EXE={'میز','میل','میخ','میوه','میم'}
R=re.compile('[آ-ی]+')
S=set()
for f in glob.glob(D+'/*.pdf'): S|=set(R.findall(' '.join(p.extract_text() for p in pypdf.PdfReader(f).pages)))
import itertools
def word(w):
    if w not in S and 'ال' in w:
        idx=[m.start() for m in re.finditer('ال',w)][:4]
        for k in range(1,len(idx)+1):
            for c in itertools.combinations(idx,k):
                v=list(w)
                for i in c: v[i],v[i+1]='ل','ا'
                v=''.join(v)
                if v in S: w=v;break
            else: continue
            break
    m=re.match(r'^(ن?می)([آ-ی]{2,})$',w)
    if m and w not in EXE and not any(w.startswith(e) for e in EXA): w=m.group(1)+'\u200c'+m.group(2)
    return w
def zw(s):
    s=re.sub(r'\(Literacy Information\s*\)',' (Information Literacy) ',s)
    s=R.sub(lambda m:word(m.group()),s)
    s=re.sub(r'ه(?=ها(?:ی|یی)?(?![آ-ی]))','ه\u200c',s)
    for a,b in {'کسبوکار':'کسب\u200cوکار','دادهکاوی':'داده\u200cکاوی','پسانداز':'پس\u200cانداز'}.items(): s=s.replace(a,b)
    return s
def dec(s):
    def f(m):
        t=''.join(DG.get(c,c) for c in m.group()).replace('٫','.').replace(',','.')
        return t
    return NUM.sub(f,s)
def clean(s): return re.sub(r'[\u200e\u200f\u202a-\u202e\u2066-\u2069]','',s).strip()
def fix(q,o):
    if 'SUM' in q:
        q='فرمول =SUM(A1:A10) در Excel چه عملی انجام می\u200cدهد؟'; o=[re.sub(r'(\d+)A',r'A\1',x) for x in o]
    elif 'سلول' in q and 'کپی' in q:
        q='اگر در سلول C2 فرمول =A2*$B$1 نوشته شده باشد و آن را به سلول C3 کپی کنیم، فرمول جدید چه خواهد بود؟'
        o=[re.sub(r'^=(A\d)\$B',r'=\1*$B',x) for x in o]
    q=re.sub(r'در(Word|Excel)\s*،',r'در \1،',q); o=[x.replace('$1A$','$A$1') for x in o]
    return q,o
OV=[('زیربنای تولیدی',None,['18 هزار مترمربع','80 هزار مترمربع','180 هزار مترمربع','500 هزار مترمربع']),
('چه سالی آغاز',None,['1375','1380','1390','1384']),
('شبکه فروش گروه',None,['100 فروشگاه','500 فروشگاه','1000 فروشگاه','5000 فروشگاه']),
('چه تعداد تکنسین',None,['1700 نفر','2000 نفر','2500 نفر','3000 نفر']),
('تعداد مراکز تخصصی',None,['4 مرکز','5 مرکز','6 مرکز','8 مرکز']),
('چه سهمی از کار',None,['60 درصد','70 درصد','80 درصد','90 درصد']),
('چه درصدی از کل درآمد',None,['5 درصد','15 درصد','20 درصد','10 درصد']),
('صندوق اضطراری به ',('به 1 برابر','به 9 برابر'),None),
('اندازه صندوق اضطراری',None,['1 و 3 برابر','5 و 10 برابر','3 و 9 برابر','6 و 12 برابر']),
('بهره مرکب سالانه',None,['11 میلیون تومان','11.5 میلیون تومان','12 میلیون تومان','12.1 میلیون تومان']),
('قیمت کالایی',('3 میلیون','5 میلیون'),['5.5 میلیون تومان','6 میلیون تومان','6.5 میلیون تومان','7 میلیون تومان']),
('سهم زبان بدن',None,['55 درصد','38 درصد','7 درصد','65 درصد'])]
subs=[];rep=[]
for f in sorted(glob.glob(D+'/*.pdf')):
    title=os.path.basename(f)[:-4].replace('_',' ');qs=[];drop=[]
    doc=P.PdfDocument(f)
    for pg in range(len(doc)):
        lines=[clean(l) for l in doc[pg].get_textpage().get_text_range().split('\n')]
        cur={'s':[],'o':[]}
        def close(ans):
            global cur
            s=' '.join(cur['s']);s=re.sub(r'^\.\S{1,3}\s+','',s)
            ok=s and len(cur['o'])==4 and ans in (1,2,3,4)
            if ok: qs.append((s,cur['o'],ans))
            else: drop.append((pg+1,(s or '‹بدون صورت سؤال›')[:38],len(cur['o']),ans))
            cur={'s':[],'o':[]}
        for l in lines:
            if not l or 'پیگرد قانونی' in l or 'حق الناس' in l or '@azmooniha' in l or re.match(r'^بخش .*:$',l): continue
            m=re.search(r'گزینه\s*(\S)',l)
            if 'پاسخ کانال' in l and m: close(AN.get(m.group(1))); continue
            if l.startswith('•') or l.endswith('•'):
                cur['o'].append(' — '.join(x.strip() for x in l.split('•') if x.strip()))
            elif cur['o']: cur['o'][-1]+=' '+l
            else: cur['s'].append(l)
        if cur['s'] or cur['o']: close(None)
    out=[]
    for s,o,a in qs:
        s,o=fix(s,o); w=int(bool(re.search('[0۰]',' '.join(NUM.findall(s+' '.join(o))))))
        s=zw(dec(s)).replace('30/70','70/30'); o=[zw(dec(x)) for x in o]
        o=[re.sub(r'،(\d+) ،(\d+) (\d+) و',r'\1، \2، \3 و',x) for x in o]
        for k,rp,ops in OV:
            if k in s:
                if rp: s=s.replace(*rp)
                if ops: o=ops
        out.append({'q':s,'o':o,'a':a,'w':0})
    subs.append({'t':title,'qs':out}); rep.append((title,len(out),sum(x['w'] for x in out),drop))
json.dump(subs,open('/home/claude/data.json','w'),ensure_ascii=False,separators=(',',':'))
for t,n,w,d in rep:
    print(t,'| kept',n,'| numeric-flag',w,'| dropped',len(d))
    for x in d: print('   -',x)
print('TOTAL',sum(r[1] for r in rep))
