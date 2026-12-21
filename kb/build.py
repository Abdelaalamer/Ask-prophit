"""يبني kb-extra.js (الدفعات 35 فما بعدها) من ملفات الدفعات في هذا المجلد.
التشغيل من جذر المستودع: python3 kb/build.py
القاعدة الأصلية (حتى الدفعة 34) مضمّنة في index.html، فلا تُكرَّر مستنداتها."""
import json,os,re,glob,sys
R=os.path.dirname(os.path.abspath(__file__))
ROOT=os.path.dirname(R)
_line=next(l for l in open(os.path.join(ROOT,'index.html'),encoding='utf-8') if l.startswith('const DATA = '))
base=json.loads(_line[len('const DATA = '):].rstrip().rstrip(';'))
have={d['code'] for d in base['docs']}
docs=[];appends=[];skipped=[]
TARGET={'HBE-00':'HBE-00','LM-00':'LM-00','MKI-00':'MKI-00','RG-00':'RG-00','RP-00':'RP-00','SD-00':'SD-00','verification-method':'GOV-02','sources-register':'GOV-01'}
def first_h1(md):
    m=re.search(r'^#\s+(.+)$',md,re.M); return m.group(1).strip() if m else ''
def fm_title(md):
    m=re.search(r'^title:\s*(.+)$',md,re.M); return m.group(1).strip() if m else ''
def clipt(s,n=70): return s if len(s)<=n else s[:n-1].rstrip()+'…'
batches=sorted((int(os.path.basename(p).split('-')[1]),p) for p in glob.glob(os.path.join(R,'batch-*')))
for b,p in batches:
    for f in sorted(os.listdir(p)):
        fp=os.path.join(p,f)
        if not f.endswith('.md'): continue
        md=open(fp,encoding='utf-8').read().strip()
        m=re.match(r'(HBE-00|LM-00|MKI-00|RG-00|RP-00|SD-00|verification-method|sources-register)-(additions|changes)-batch-(\d+)\.md$',f)
        if m:
            appends.append({'code':TARGET[m.group(1)],'batch':b,'md':md}); continue
        m=re.match(r'(HKB-SHR-\d+|FQH-\d+|RP-\d+)\.md$',f)
        if not m: skipped.append(fp); continue
        code=m.group(1)
        if code in have: skipped.append(fp+' (exists)'); continue
        h1=first_h1(md)
        if code.startswith('HKB-SHR'):
            sec='03'; t=fm_title(md) or h1; short=clipt(t.replace('الشروح — ','الشروح: ',1)); title=h1 or t
        elif code.startswith('FQH'):
            sec='14'; title=h1; short=clipt('الفقه: '+h1)
        else:
            sec='13'; n=int(code.split('-')[1]); title=h1 or ('تقرير الدفعة %d'%n); short='تقرير الدفعة %d'%n
        docs.append({'code':code,'slug':code.lower(),'sec':sec,'title':title,'short':short,'md':md}); have.add(code)
codes=[d['code'] for d in docs]
assert len(codes)==len(set(codes))
LB=max(b for b,_ in batches)
import datetime
_M=['يناير','فبراير','مارس','أبريل','مايو','يونيو','يوليو','أغسطس','سبتمبر','أكتوبر','نوفمبر','ديسمبر']
_d=datetime.date.today()
X={'batch':str(LB),'date':'%d %s %d'%(_d.day,_M[_d.month-1],_d.year),'lastReport':'RP-%d'%LB,'docs':docs,'appends':appends}
js='/* إضافات قاعدة المعرفة: الدفعات 35 إلى %d */'%LB+'\nwindow.KB_EXTRA='+json.dumps(X,ensure_ascii=False)+';\n'
open(os.path.join(ROOT,'kb-extra.js'),'w',encoding='utf-8').write(js)
from collections import Counter
print('docs',len(docs),Counter(d['sec'] for d in docs),'appends',len(appends),Counter(a['code'] for a in appends))
print('skipped',skipped)
print('bytes',len(js.encode()))
