"""Baca semula fail Word akhir dan sahkan setiap tarikh, minggu dan label kursus."""
import sys,re,os,datetime as D
sys.path.insert(0,os.path.dirname(os.path.abspath(__file__)))
from docx import Document; import data
from docx.oxml.ns import qn
def kal(t):
    n=0; rows=[[(''.join(x.text or '' for p in c.iter(qn('w:p')) for r in p.iter(qn('w:r')) if r.find('.//'+qn('w:vertAlign')) is None for x in r.iter(qn('w:t')))) for c in tr.findall(qn('w:tc'))] for tr in t._tbl.findall(qn('w:tr'))]
    for b in range(3):
        for i in range(4):
            m=b*4+i+1; o=i*9; assert rows[b*9][i*2].startswith(data.BULAN[m-1].upper()); got=[]
            assert ''.join(rows[b*9+1][o:o+8])=='MISRKJSA'
            for w in range(6):
                r=rows[b*9+2+w][o:o+8]
                for k,x in enumerate(r[1:]):
                    if x.strip():
                        d=D.date(2027,m,int(x)); assert d.weekday()==k and d.isocalendar()[1]==int(r[0]),(d,r); got.append(d)
            assert [d.day for d in got]==list(range(1,len(got)+1)) and (got[-1]+D.timedelta(1)).month!=m; n+=len(got)
    return n
for f in sorted(os.listdir(sys.argv[1])):
    if f.endswith('.docx'):
        d=Document(os.path.join(sys.argv[1],f)); ts=[t for t in d.tables if len(t._tbl.findall(qn('w:tr')))==27]
        txt=' '.join(x.text or '' for x in d.element.body.iter(qn('w:t')))
        print(f,'hari setiap kalendar:',[kal(t) for t in ts],'| (Jangkaan):',txt.count('(Jangkaan)'),'| kursus lengkap:',all(k[2] in txt or k[1] in txt for k in data.KURSUS),'| sebutan 2026:',re.findall(r'.{25}2026.{12}',txt))
