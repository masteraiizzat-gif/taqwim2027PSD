"""Banding data.HIJRI/ISLAM dengan takwim rasmi JAKIM e-Solat (fail JSON takwimsolat 2027)."""
import json,sys,datetime as D
sys.path.insert(0,__file__.rsplit('/',1)[0]); import data
BL=dict(zip("Jan Feb Mac Apr Mei Jun Jul Ogos Sep Okt Nov Dis".split(),range(1,13)));BL.update(Mar=3,May=5,Aug=8,Ogo=8,Oct=10,Dec=12)
def tk(s): a,b,c=s.split('-'); return D.date(int(c),BL[b],int(a))
j={tk(x['date']):x['hijri'] for x in json.load(open(sys.argv[1]))['prayerTime']}
print('hari',len(j)); off=[k for k,v in j.items() if v.endswith('-01')]; ours=[x for _,x in data.HIJRI if x.year==2027]
print('JAKIM',[(str(k),j[k]) for k in off]); print('SEPADAN' if off==ours else ('BEZA',set(off)^set(ours)))
for k,n in data.ISLAM+[(c[0],c[1]) for c in data.CUTI if any(w in c[1] for w in('Aidil','Rama','Muharam','Maulid'))]: print(k,n,j[k])
