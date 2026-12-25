"""Jana TAQWIM 2027 PSD (Word + PDF). Guna: python3 src/build.py   (perlu python-docx dan LibreOffice)"""
import calendar, itertools, os, re, shutil, subprocess, sys, uuid, zipfile
from datetime import date
from xml.sax.saxutils import escape
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from data import *

OUT = os.path.join(os.path.dirname(HERE), "TAQWIM_2027")
NAVY, BLUE, BABY, GOLD, INK, GREY = "0B1F3A", "1565C0", "BDE3F5", "C9A227", "202020", "F2F4F7"
RED, LINE = "A61C1C", "8FA3B8"
HEAD, BODY, NARROW = "Montserrat", "Arial", "Arial Narrow"
NS = nsdecls("w")
PW, PH = 16838, 11906          # A4 melintang (twip)

# ---------- blok asas ----------
def R(t, sz=8, b=False, i=False, c=INK, f=NARROW, sup=False, u=False):
    if t == "\t": body = "<w:tab/>"
    else: body = f'<w:t xml:space="preserve">{escape(t)}</w:t>'
    return (f'<w:r><w:rPr><w:rFonts w:ascii="{f}" w:hAnsi="{f}" w:cs="{f}" w:eastAsia="{f}"/>' + ("<w:b/>" if b else "") + ("<w:i/>" if i else "")
            + f'<w:color w:val="{c}"/><w:sz w:val="{round(sz*2)}"/><w:szCs w:val="{round(sz*2)}"/>' + ('<w:u w:val="single"/>' if u else "")
            + ('<w:vertAlign w:val="superscript"/>' if sup else "") + f'</w:rPr>{body}</w:r>')
def PAR(runs="", al="left", line=None, bef=0, aft=0, style=None, tabs="", bot=None, dot=False, ind=0, keep=False, brk=False):
    if isinstance(runs, (list, tuple)): runs = "".join(runs)
    s = '<w:p><w:pPr>' + (f'<w:pStyle w:val="{style}"/>' if style else "") + ("<w:keepNext/>" if keep else "") + ("<w:pageBreakBefore/>" if brk else "")
    if bot: s += f'<w:pBdr><w:bottom w:val="single" w:sz="{bot[1]}" w:space="2" w:color="{bot[0]}"/></w:pBdr>'
    if dot: s += "<w:pBdr>" + "".join(f'<w:{k} w:val="dotted" w:sz="4" w:space="0" w:color="8A97A6"/>' for k in ("bottom", "between")) + "</w:pBdr>"
    if tabs: s += f"<w:tabs>{tabs}</w:tabs>"
    s += f'<w:spacing w:before="{bef}" w:after="{aft}"' + (f' w:line="{line}" w:lineRule="exact"' if line else ' w:line="240" w:lineRule="auto"') + "/>"
    if ind: s += f'<w:ind w:left="{ind}"/>'
    return s + f'<w:jc w:val="{al}"/></w:pPr>{runs}</w:p>'
def TINY(h=20): return PAR(R("", 1), line=h)
def B(col=LINE, sz=4, sides="top left bottom right"):
    return "".join(f'<w:{s} w:val="single" w:sz="{sz}" w:space="0" w:color="{col}"/>' for s in "top left bottom right".split() if s in sides.split())
def C(w, paras="", fill=None, span=1, bd=None, va="center", mar=None):
    if isinstance(paras, (list, tuple)): paras = "".join(paras)
    s = f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/>' + (f'<w:gridSpan w:val="{span}"/>' if span > 1 else "")
    if bd: s += f"<w:tcBorders>{bd}</w:tcBorders>"
    if fill: s += f'<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/>'
    if mar: s += "<w:tcMar>" + "".join(f'<w:{k} w:w="{v}" w:type="dxa"/>' for k, v in zip("top left bottom right".split(), mar)) + "</w:tcMar>"
    return s + f'<w:vAlign w:val="{va}"/></w:tcPr>{paras or PAR(R("",4),line=80)}</w:tc>'
def ROW(cells, h=None, exact=True, head=False):
    return ('<w:tr><w:trPr><w:cantSplit/>' + (f'<w:trHeight w:val="{h}" w:hRule="{"exact" if exact else "atLeast"}"/>' if h else "") + ("<w:tblHeader/>" if head else "")
            + "</w:trPr>" + "".join(cells) + "</w:tr>")
def TBL(cols, rows, bd=None, mar=(0, 0, 0, 0)):
    b = f"<w:tblBorders>{B()}" + "".join(f'<w:{s} w:val="single" w:sz="4" w:space="0" w:color="{LINE}"/>' for s in ("insideH", "insideV")) + "</w:tblBorders>" if bd else ""
    return (f'<w:tbl {NS}><w:tblPr><w:tblW w:w="{sum(cols)}" w:type="dxa"/><w:jc w:val="center"/>{b}<w:tblLayout w:type="fixed"/><w:tblCellMar>'
            + "".join(f'<w:{k} w:w="{v}" w:type="dxa"/>' for k, v in zip("top left bottom right".split(), mar)) + "</w:tblCellMar></w:tblPr><w:tblGrid>"
            + "".join(f'<w:gridCol w:w="{c}"/>' for c in cols) + "</w:tblGrid>" + "".join(rows) + "</w:tbl>")

# ---------- logik tarikh ----------
CUTI_D = {}
for t, n, s, *_ in CUTI: CUTI_D.setdefault(t, s)
GANTI_D = {t: n for t, n in GANTI}
KUR_D = {k[0]: i + 1 for i, k in enumerate(KURSUS)}
OPS_D = {}
SAH_D = {}
for s_ in SAH:
    for t in s_[1]: SAH_D.setdefault(t, []).append(s_)
for n, _, _, ts, k in OPS:
    for t in ts: OPS_D.setdefault(t, []).append((n, k))
FILL = {k: (h, tx) for k, h, _, tx in WARNA if k}
def kod(t, ops=True):
    out = []
    if t in CUTI_D or t in GANTI_D: out.append("C")
    if t in GGMC: out.append("A")
    if t in KUR_D: out.append("K")
    if t in SAH_D: out += sorted(s[4] for s in SAH_D[t])
    if ops and t in OPS_D: out.append(OPS_D[t][0][1])
    return out
def hijri_label(m):
    a, z = date(Y, m, 1), date(Y, m, calendar.monthrange(Y, m)[1])
    names = [n for i, (n, t) in enumerate(HIJRI) if t <= z and (i + 1 == len(HIJRI) or HIJRI[i + 1][1] > a)]
    yrs = sorted({n.split()[-1] for n in names})
    if len(yrs) == 1: return "–".join(n.split()[0] for n in names) + " " + yrs[0]
    return "–".join(n.replace("H", "") if i < len(names) - 1 else n for i, n in enumerate(names))
def julat(ts):
    """[6,7,10] -> '6–7, 10'"""
    o = []
    for x in sorted(ts):
        if o and x == o[-1][1] + 1: o[-1][1] = x
        else: o.append([x, x])
    return ", ".join(str(a) if a == b else f"{a}–{b}" for a, b in o)
def cuti_bulan(m):
    g = {}
    for t, s in CUTI_D.items():
        if t.month == m: g.setdefault(s, []).append(t.day)
    it = [(v[0], f"{julat(v)} – {k}") for k, v in g.items()]
    it += [(t.day, f"{t.day} – Cuti Ganti*") for t in GANTI_D if t.month == m]
    return [x for _, x in sorted(it)]

# ---------- kalendar 12 bulan ----------
W0, WD, GAP = 412, 480, 250
BLK = W0 + 7 * WD
GRID = sum(([W0] + [WD] * 7 + ([GAP] if i < 3 else []) for i in range(4)), [])
CW = sum(GRID)
SZN, LN = 7, 160
def nota(runs): return PAR(runs, line=LN)
def garis(lbl="Catatan:"):
    return PAR(R(lbl or " ", 6.5, i=True, c="5F6B7A"), line=LN, dot=True)
def nota_induk(m):
    L_ = []
    cu = cuti_bulan(m)
    lines, cur = [], ""
    for x in cu:
        if cur and len(cur) + len(x) > 57: lines.append(cur); cur = x
        else: cur = f"{cur}; {x}" if cur else x
    if cur: lines.append(cur)
    items = [(int(re.match(r"\d+", l)[0]), nota(R(l, SZN, b=True, c=RED))) for l in lines]
    for t, n, s, *_ in KURSUS:
        if t.month == m: items.append((t.day, nota([R(f"{t.day} – {s} ", SZN, b=True, c="0D4F96"), R("(Jangkaan)", SZN, i=True, c="0D4F96")])))
    g = {}
    for _, ts, _, s, _ in SAH:
        if ts[0].month == m: g.setdefault(julat([t.day for t in ts]), []).append(s)
    satu = [(k, v) for k, v in g.items() if "–" not in k]; dua = [(k, v) for k, v in g.items() if "–" in k]
    sah = lambda x: nota([R("; ".join(f"{k} – {'; '.join(v)}" for k, v in x) + " ", SZN, b=True, c="0D4F96"), R("(Disahkan)", SZN, b=True, i=True)])
    for x in (satu, dua):
        if x: items.append((int(re.match(r"\d+", x[0][0])[0]), sah(x)))
    if m == 5: items.append((1, nota(R("1–2 – GGMC 2027 (Juri Antarabangsa Pak Su Den)", SZN, b=True, c="5B2C83"))))
    for t, n in [(BUKA, "Majlis Berbuka Puasa"), (RAYA, "Jamuan Hari Raya"), (CSR[0], "Program CSR"), (CSR[1], "Program CSR"), (TEAM, "Team Building"), (P2028, f"Mesy. Perancangan 2028; {HARGA.day} – Majlis Penghargaan")]:
        if t.month == m: items.append((t.day, nota([R(f"{t.day} – {n} ", SZN), R("(Cadangan)", SZN, i=True)])))
    for a, b in zip(NILAI, AUDIT):
        if a.month == m: items.append((a.day, nota([R(f"{a.day} – Penilaian Prestasi; {b.day} – Audit Dalaman ", SZN), R("(Cadangan)", SZN, i=True)])))
    items.sort(key=lambda x: x[0])
    rutin = nota([R(f"{M[m-1].day} – Pengurusan; {L[m-1].day} – Terapis; {PR[m-1].day} – Premis ", SZN), R("(Cadangan)", SZN, i=True)])
    out = [x for _, x in items] + [rutin]
    assert len(out) <= 5, (m, len(out))
    return out + [garis("Catatan:" if i == 0 else "") for i in range(max(0, NL1 - len(out)))]
NL1 = 6
def nota_kursus(m):
    k = KUR_D; t, n, s, jenis, alt = next(x for x in KURSUS if x[0].month == m)
    masa = "9.00 pagi–1.00 tengah hari" if m == 2 else "9.00 pagi–5.00 petang"
    kod_ = f"K{KUR_D[t]:02d}"
    out = [nota([R(f"{t.day} – {n} ", SZN, b=True, c="0D4F96")]),
           nota([R(f"{kod_} (Jangkaan)", SZN, b=True, i=True), R(f" · {HARI[t.weekday()]} · {jenis}", SZN)]),
           nota(R(masa + (" (Ramadan)" if m == 2 else ""), SZN))]
    lain = [x for x in SAH if x[1][0].month == m]
    if lain:
        blok = [(t.day, [out[0], nota([R(f"{kod_} (Jangkaan)", SZN, b=True, i=True), R(f" · {HARI[t.weekday()]} · {masa}", SZN)])])]
        for dk, ts, _, s, _ in lain:
            blok.append((ts[0].day, [nota([R(f"{julat([x.day for x in ts])} – {s} ", SZN, b=True, c="0D4F96"), R(f"{dk} (Disahkan)", SZN, b=True, i=True)])]))
        out = [p for _, ps in sorted(blok, key=lambda x: x[0]) for p in ps] + [garis("Program tambahan:")]
        assert len(out) <= NL2
        return out + [garis("") for _ in range(NL2 - len(out))]
    if m == 5: out.append(nota(R("1–2 – GGMC 2027 (Juri Antarabangsa Pak Su Den)", SZN, b=True, c="5B2C83")))
    out += [garis("Program tambahan:"), garis("Tenaga pengajar:")]
    return out + [garis("") for _ in range(NL2 - len(out))]
NL2 = 7
def kalendar(ops, notes, nl, rh, mh, dh):
    rows = []
    cal = calendar.Calendar(0)
    none = '<w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/>'
    def gap(h=20): return C(GAP, TINY(), bd=none)
    def across(ms, fn):
        cells = []
        for i, m in enumerate(ms):
            cells += fn(m)
            if i < 3: cells.append(gap())
        return cells
    for band in range(3):
        ms = [band * 4 + i + 1 for i in range(4)]
        rows.append(ROW(across(ms, lambda m: [C(BLK, PAR([R(BULAN[m-1].upper(), 9, b=True, c="FFFFFF", f=HEAD), R("\t"), R(hijri_label(m), 6.5, c="FFFFFF")], line=mh-40, tabs=f'<w:tab w:val="right" w:pos="{BLK-140}"/>'), fill=BLUE, span=8, bd=B(BLUE), mar=(0, 70, 0, 70))]), mh))
        rows.append(ROW(across(ms, lambda m: [C(W0 if i == 0 else WD, PAR(R(h, 7.5, b=True, i=(i == 0), c=NAVY), "center", line=dh-20), fill=BABY, bd=B()) for i, h in enumerate("MISRKJSA")]), dh))
        weeks = {m: cal.monthdatescalendar(Y, m) for m in ms}
        for w in range(6):
            def f(m):
                if w >= len(weeks[m]): return [C(W0 if i == 0 else WD, TINY(), bd=B("D5DCE4")) for i in range(8)]
                wk = weeks[m][w]
                cells = [C(W0, PAR(R(str(wk[0].isocalendar()[1]), 7, i=True, c="4A5A6C"), "center", line=rh-20), fill=GREY, bd=B())]
                for t in wk:
                    if t.month != m: cells.append(C(WD, TINY(), bd=B())); continue
                    ks = kod(t, ops); fill, tx, bd = ("FCE4D6" if t.weekday() > 4 else None), INK, B()
                    if ks: fill, tx = FILL[ks[0]]
                    if len(ks) > 1: bd = B("5B2C83" if "A" in ks else NAVY, 12)
                    runs = [R(str(t.day), 8, b=bool(ks), c=tx)]
                    if ks: runs.append(R("·".join(ks), 7, b=True, c=tx, sup=True))
                    cells.append(C(WD, PAR(runs, "center", line=rh-20), fill=fill, bd=bd))
                return cells
            rows.append(ROW(across(ms, f), rh))
        rows.append(ROW(across(ms, lambda m: [C(BLK, notes(m), span=8, bd=none, va="top", mar=(20, 30, 0, 30))]), LN * nl + 50))
    return TBL(GRID, rows)

def kepala(tajuk2=None):
    g1, l, r, g2 = 1420, 3800, 4180, 1040; m_ = CW - g1 - l - r - g2
    g = '<w:bottom w:val="single" w:sz="12" w:space="0" w:color="%s"/>' % GOLD
    ls = lambda a, b: PAR([R(a + " ", 6.5, b=True, c=NAVY) if a else "", R(b, 6.5)], line=150)
    rs = lambda a, b: PAR([R(a + " ", 6.5, b=True, c=NAVY), R(b, 6.5)], "right", line=150)
    left = [ls("Akademik & Pusat Rawatan Tradisional & Komplementari Pak Su Den", ""), ls("Alamat:", "22G, Jalan Permas 15/1, Bandar Baru Permas Jaya,"), ls("", "81750 Masai, Johor Bahru, Johor"), ls("Pusat rawatan:", "9.00 pagi hingga 10.00 malam"), ls("Kursus pendek (1 hari):", "9.00 pagi hingga 5.00 petang")]
    right = [rs("Kod dokumen:", "PSD/TAQWIM/2027/01"), rs("Versi:", "1.0"), rs("Status:", "Draf Perancangan"), rs("", "Warisan Tradisional, Sentuhan Profesional")]
    mid = [PAR(R(tajuk2 or "TAQWIM TAHUNAN 2027", 18 if not tajuk2 else 16, b=True, c=NAVY, f=HEAD), "center", line=400, style="Heading1"),
           PAR(R("ACADEMY & PUSAT RAWATAN & HOLISTIK PAK SU DEN", 9, b=True, c=BLUE, f=HEAD), "center", line=230),
           PAR(R("PERMAS JAYA, JOHOR BAHRU", 8, b=True, c="7A6110", f=HEAD), "center", line=190)]
    return TBL([g1, l, m_, r, g2], [ROW([C(g1, PAR(R("@@logo_pusat@@", 6)), bd=g), C(l, left, bd=g, mar=(0, 60, 0, 0)), C(m_, mid, bd=g), C(r, right, bd=g, mar=(0, 0, 0, 130)), C(g2, PAR(R("@@logo_academy@@", 6), "center"), bd=g)], 930)]) + TINY(50)

def petunjuk():
    sw, lb, gp = 460, 2560, 147
    cols = sum(([sw, lb] + ([gp] if i < 4 else []) for i in range(5)), [])
    rows = []
    for r in range(2):
        cells = []
        for i in range(5):
            k, h, n, tx = WARNA[r * 5 + i]
            cells += [C(sw, PAR(R(k or "S/A", 7, b=True, c=tx), "center", line=170), fill=h, bd=B()), C(lb, PAR(R(n, 7.5, b=True), line=170, ind=80), bd=B())]
            if i < 4: cells.append(C(gp, TINY(), bd='<w:top w:val="nil"/><w:bottom w:val="nil"/>'))
        rows.append(ROW(cells, 205))
    return TBL(cols, rows)

NOTA1 = "Segala tarikh kursus, latihan, aktiviti, program kolaborasi dan perancangan yang dinyatakan dalam takwim ini adalah tertakluk kepada perubahan semasa serta kelulusan pihak pengurusan Academy & Pusat Rawatan & Holistik Pak Su Den."
NOTA2 = "Program yang ditandakan sebagai (JANGKAAN) merupakan perancangan awal dan akan dimaklumkan secara rasmi setelah mendapat pengesahan pihak pengurusan."
KUNCI = "M (lajur pertama) = nombor minggu ISO 8601; 1–3 Januari 2027 berada dalam Minggu 53 tahun 2026. Sempadan tebal = dua aktiviti pada tarikh sama. * Cuti ganti dikira mengikut peraturan Kerajaan Negeri Johor. Tarikh Islam tertakluk kepada pengisytiharan rasmi. Status operasi pada cuti umum ditentukan oleh pengurusan."
def nota_penting(sz=6.5, ln=150):
    return PAR(R(KUNCI, sz, i=True), "both", line=ln, bef=50) + PAR([R("NOTA PENTING: ", sz, b=True, c=RED), R(NOTA1 + " " + NOTA2, sz)], "both", line=ln, bef=20)
TT = [("DISEDIAKAN OLEH", "Muhammad Izzat Bin Ahamad Murad", "Admin"), ("DISEMAK OLEH", "Mohd Abiddin Bin Ahmad", "Pengurus Pusat"), ("DISAHKAN OLEH", "Abu Mansor Bin Kasin", "Pengarah Pusat")]
def tandatangan(big=False, w=CW):
    k = 1.25 if big else 1
    c3 = [w // 3] * 3; none = '<w:top w:val="nil"/>'
    def cell(a, n, j):
        f = lambda t, s, b=False, l=165, bf=0, c=INK: PAR(R(t, s * k, b=b, c=c, f=BODY), "center", line=int((l if big else 155) * k), bef=bf)
        return C(c3[0], [f(a, 7.5, True, c=NAVY), f("_" * 38, 7, bf=(620 if big else 230)), f(n, 8, True), f(j, 7.5), f("Pusat Rawatan Terapi PSD", 7.5), f("Tarikh: ____________________", 7.5, bf=40)], va="top", bd=none)
    return TBL(c3, [ROW([cell(*x) for x in TT], 2300 if big else 1200)])

def hal_induk():
    return kepala() + kalendar(True, nota_induk, NL1, 198, 245, 180) + petunjuk() + nota_penting() + TINY(60) + tandatangan()
def hal_kursus():
    kat = [("Kursus pendek satu hari", "Kursus pendek"), ("Bengkel kemahiran", "Bengkel kemahiran"), ("Masterclass", "Masterclass"), ("Tenaga pengajar jemputan", None),
           ("Pembangunan profesional terapis", "Pembangunan profesional"), ("Keusahawanan dan pemasaran", "Keusahawanan"), ("Peningkatan kemahiran", "Peningkatan kemahiran")]
    w = [CW // 7] * 6; w.append(CW - sum(w))
    def ks(j):
        v = [f"K{i+1:02d}" for i, x in enumerate(KURSUS) if x[3] == j]
        return ", ".join(v) if v else "Belum ditetapkan"
    t = TBL(w, [ROW([C(w[i], PAR(R(a, 7.5, b=True, c="FFFFFF"), "center", line=180), fill=NAVY) for i, (a, _) in enumerate(kat)], 225),
                ROW([C(w[i], PAR(R(ks(j), 7.5), "center", line=180), fill=GREY) for i, (_, j) in enumerate(kat)], 225)], bd=1)
    return (kepala("TAQWIM KURSUS PENDEK 2027") + kalendar(False, nota_kursus, NL2, 198, 245, 180) + petunjuk() + TINY(80) + t
            + PAR(R("D01–D04 telah DISAHKAN. K01–K12 berstatus JANGKAAN dan kategorinya di atas ialah cadangan. Tenaga pengajar belum disahkan dan yuran belum ditetapkan. Kursus satu hari ialah peringkat pengenalan, bukan kelayakan profesional penuh.", 7, b=True), "both", line=165, bef=60)
            + nota_penting())

# ---------- halaman terperinci ----------
MX = 700; IW = PW - 2 * MX
def tajuk(t, sub=None, first=False):
    s = PAR(R(t, 16, b=True, c=NAVY, f=HEAD), aft=60 if sub else 120, style="Heading1", brk=not first, bot=None if sub else (GOLD, 12), keep=True)
    if sub: s += PAR(R(sub, 9, c="4A5A6C", f=BODY), aft=120, bot=(GOLD, 12))
    return s
def sub(t, bef=160): return PAR(R(t, 11, b=True, c=BLUE, f=HEAD), bef=bef, aft=70, style="Heading2", keep=True)
def teks(t, sz=9, aft=60, b=False, i=False): return PAR(R(t, sz, b=b, i=i, f=BODY), aft=aft)
def jadual(cols, heads, data, sz=8.5, h=300, al=None, hh=None, fills=None, font=BODY):
    al = al or ["left"] * len(cols)
    rows = [ROW([C(cols[i], PAR(R(x, sz, b=True, c="FFFFFF", f=font), "center"), fill=NAVY) for i, x in enumerate(heads)], hh or h, False, True)]
    for r, d_ in enumerate(data):
        cells = []
        for i, x in enumerate(d_):
            fl = (fills or {}).get((r, i)) or (GREY if r % 2 else None)
            cells.append(C(cols[i], x if x.startswith("<w:p>") else PAR(R(x, sz, f=font), al[i]), fill=fl))
        rows.append(ROW(cells, h, False))
    return TBL(cols, rows, bd=1, mar=(30, 70, 30, 70))
def tl(t, y=True): return f"{t.day} {BULAN[t.month-1]}" + (f" {Y}" if y else "")
def tp(t): return f"{t.day} {BLN3[t.month-1]} ({HARI3[t.weekday()]})"

def hal_senarai():
    cols = [520, 1130, 1700, 800, 3300, 850, 1600, 1500, 1500, 1050]; cols.append(IW - sum(cols))
    data = []
    for i, (t, n, s, j, a) in enumerate(KURSUS):
        rm = t.month == 2
        data.append([f"{i+1:02d}", BULAN[t.month-1], tl(t), HARI[t.weekday()], n, "1 hari", "9.00 pagi–1.00 tengah hari" if rm else "9.00 pagi–5.00 petang", "Belum disahkan", "Academy Pak Su Den Permas Jaya", "(Jangkaan)", "Ramadan" if rm else ""])
    F = {(r, 9): BABY for r in range(12)}
    sc = [620, 1900, 1250, 4750, 850, 1750, 1750, 1150]; sc.append(IW - sum(sc))
    sd = [[k, f"{julat([t.day for t in ts])} {BULAN[ts[0].month-1]} {Y}", "–".join(HARI[t.weekday()] for t in ts), n, f"{len(ts)} hari", "Akan dimaklumkan", "Akan dimaklumkan", "(Disahkan)",
           "Serentak: " + ", ".join(x[0] for x in SAH if x[0] != k and set(x[1]) & set(ts)) if any(x[0] != k and set(x[1]) & set(ts) for x in SAH) else ""] for k, ts, n, _, _ in SAH]
    return (tajuk("SENARAI TERPERINCI KURSUS PENDEK 2027", "Empat kelas Januari telah disahkan. Dua belas kursus satu hari yang lain ialah jangkaan awal dan boleh dipinda oleh pihak pengurusan.", True)
        + sub("Kelas disahkan", 0) + jadual(sc, ["Kod", "Tarikh", "Hari", "Nama kelas", "Tempoh", "Masa dan lokasi", "Tenaga pengajar", "Status", "Catatan"], sd, 8.5, 310, ["center", "left", "left", "left", "center", "left", "left", "center", "left"], fills={(r, 7): "92D050" for r in range(len(sd))})
        + sub("Kursus jangkaan", 140)
        + jadual(cols, ["Bil.", "Bulan", "Tarikh", "Hari", "Nama kursus", "Tempoh", "Masa", "Tenaga pengajar", "Lokasi", "Status", "Catatan"], data, 8, 400, ["center", "left", "left", "left", "left", "center", "left", "left", "left", "center", "left"], fills=F)
        + PAR(R("", 2), line=80)
        + teks("Yuran belum ditetapkan dan memerlukan arahan pihak pengurusan. Nama tenaga pengajar hanya dimasukkan selepas kehadiran disahkan.")
        + teks("Kursus satu hari ialah peringkat pengenalan. Kursus ini bukan kelayakan profesional penuh dan tiada pengiktirafan atau akreditasi rasmi dinyatakan.")
        + teks("Semakan pertindihan dan tarikh simpanan bagi setiap kursus terdapat dalam Lampiran C."))

def hal_ops():
    c0 = [430, 2500, 1130, 1750]; mw = (IW - sum(c0) - 950) // 12
    cols = c0 + [mw] * 12; cols.append(IW - sum(cols))
    data, F = [], {}
    for r, (n, k, ms, ts, kd) in enumerate(OPS):
        row = [str(r + 1), n, k, ms]
        for m in range(1, 13):
            v = [t for t in ts if t.month == m]
            if v:
                h, tx = FILL[kd]; F[(r, 3 + m)] = h
                row.append("".join(PAR(R(f"{t.day} {HARI3[t.weekday()]}", 8, b=True, c=tx, f=NARROW), "center") for t in v))
            else: row.append("")
        row.append(PAR(R("(Cadangan)", 8, f=NARROW, b=True), "center"))
        data.append(row)
    return (tajuk("PERANCANGAN OPERASI DAN PENGURUSAN 2027", "Semua tarikh dan masa di bawah ialah (CADANGAN) untuk pertimbangan pihak pengurusan.")
        + jadual(cols, ["Bil.", "Aktiviti", "Kekerapan", "Masa"] + BLN3 + ["Status"], data, 8, 450, ["center", "left", "left", "left"] + ["center"] * 13, fills=F, font=NARROW)
        + PAR([R("Warna: ", 8, b=True)] + [R(x, 8) for x in ["biru gelap (M) = program pengurusan; hijau (L) = latihan dan mesyuarat terapis; kelabu (P) = premis dan stok; emas (G) = majlis. Hari: Isn, Sel, Rab, Kha, Jum, Sab, Ahd."]], bef=60)
        + sub("Asas pemilihan tarikh", 140)
        + teks("Aktiviti rutin dijadualkan pada waktu pagi hari bekerja, supaya sesi petang dan malam pusat rawatan boleh diteruskan. Aktiviti yang berkongsi tarikh disusun berturutan mengikut masa.", aft=40)
        + teks("Tiada aktiviti jatuh pada tarikh kelas disahkan, kursus pendek, cuti umum, cuti ganti atau GGMC 2027. Mesyuarat Pengurusan Mei diletakkan pada 11 Mei, selepas GGMC pada 1–2 Mei.", aft=40)
        + teks("Untuk CSR, Team Building, Jamuan Hari Raya dan Majlis Penghargaan, pengurusan perlu menetapkan giliran terapis atau penutupan sementara pusat.", aft=40))

def hal_cuti():
    lw = [450, 1620, 800, 3400, 1200, 2080, 800]; GP = 240; rw = [1950, 1900, IW - sum(lw) - GP - 3850]
    data = [[str(i + 1), tl(t), HARI[t.weekday()], n, p, c, ""] for i, (t, n, s, p, c) in enumerate(CUTI)]
    F = {(r, 4): BABY for r, x in enumerate(CUTI) if x[3] == N}
    kiri = jadual(lw, ["Bil.", "Tarikh", "Hari", "Cuti umum", "Peringkat", "Catatan", "Operasi"], data, 8, 350, ["center"] + ["left"] * 6, fills=F)
    hj = [[n, tl(t) , HARI[t.weekday()]] for n, t in HIJRI if t.year == Y]
    kanan = (jadual(rw, ["Awal bulan Hijrah", "Tarikh", "Hari"], hj, 8, 315)
             + PAR(R("Cuti ganti", 10, b=True, c=BLUE, f=HEAD), bef=120, aft=50)
             + jadual([1250, sum(rw) - 1250], ["Tarikh", "Menggantikan"], [[tp(t), n] for t, n in GANTI], 8, 315)
             + PAR(R("Tarikh Islam lain (bukan cuti umum di Johor)", 10, b=True, c=BLUE, f=HEAD), bef=120, aft=50)
             + jadual([1250, sum(rw) - 1250], ["Tarikh", "Peristiwa"], [[tp(t), n] for t, n in ISLAM], 8, 315) + TINY())
    nn = '<w:top w:val="nil"/>'
    luar = TBL([sum(lw), GP, sum(rw)], [ROW([C(sum(lw), kiri + PAR(
        R("Peraturan cuti ganti Kerajaan Negeri Johor: cuti yang jatuh pada hari Ahad atau pada cuti lain diganti dengan hari bekerja berikutnya. Cuti yang jatuh pada hari Sabtu tidak diganti. Tarikh cuti ganti di sebelah dikira daripada peraturan ini.", 8, f=BODY), bef=100, aft=60)
        + PAR(R("1 Januari 2027 (Jumaat) bukan cuti umum di Johor.", 8, f=BODY), aft=60)
        + PAR([R("Status operasi: ", 8, b=True, f=BODY), R("cuti umum tidak bermaksud pusat rawatan ditutup. Pengurusan mengisi Buka atau Tutup dalam lajur Operasi.", 8, f=BODY)], aft=0), va="top", bd=nn),
        C(GP, bd=nn), C(sum(rw), kanan, va="top", bd=nn)], None)])
    return (tajuk("CUTI UMUM DAN PERAYAAN 2027", "Cuti Persekutuan dan Negeri Johor. Tarikh perayaan Islam tertakluk kepada pengisytiharan rasmi.") + luar
        + PAR([R("Sumber: ", 8, b=True, f=BODY), R("Kerajaan Negeri Johor, Hari Kelepasan Am 2027 (surat edaran bertarikh 7 Disember 2026), johor.gov.my/rakyat/cuti-umum-2-2; takwim Hijrah JAKIM, e-solat.gov.my. Disemak pada 25 Disember 2026.", 8, f=BODY)], bef=80))

def hal_sah():
    a = [600, 1700, 4300, 4300, 2500]; a.append(IW - sum(a))
    dk = [("Kod dokumen", "PSD/TAQWIM/2027/01"), ("Versi", "1.0"), ("Status", "Draf Perancangan"), ("Tahun", "2027"), ("Tarikh kemas kini", "____________________"), ("Tarikh kelulusan", "____________________"), ("Cawangan", "Permas Jaya")]
    kw = [2100, 3000]; g = 300; rw = IW - 5100 - g; nn = '<w:top w:val="nil"/>'
    kaw = TBL(kw, [ROW([C(kw[0], PAR(R(x, 8.5, b=True, c=NAVY, f=BODY)), fill=BABY), C(kw[1], PAR(R(y, 8.5, f=BODY)))], 290) for x, y in dk], bd=1, mar=(0, 80, 0, 80))
    dots = "".join(PAR(R(" ", 9), line=330, dot=True) for _ in range(5))
    kep = PAR(R("Keputusan pengurusan (tandakan satu)", 9, b=True, c=NAVY, f=BODY), bef=60, aft=40) + PAR(R("[   ] Diluluskan          [   ] Diluluskan dengan pindaan          [   ] Dikemukakan semula", 9, f=BODY))
    luar = TBL([5100, g, rw], [ROW([C(5100, PAR(R("Kawalan dokumen", 10, b=True, c=BLUE, f=HEAD), aft=50) + kaw + TINY(), va="top", bd=nn), C(g, bd=nn), C(rw, PAR(R("Catatan pengurusan", 10, b=True, c=BLUE, f=HEAD)) + dots + kep, va="top", bd=nn)], None)])
    return (tajuk("PERANCANGAN DAN PENGESAHAN PENGURUSAN") + luar + sub("Rekod pindaan", 100)
        + jadual(a, ["Bil.", "Tarikh", "Perkara asal", "Pindaan", "Diluluskan oleh", "Tandatangan"], [[str(i + 1)] + [""] * 5 for i in range(6)], 8.5, 390, ["center"] + ["left"] * 5)
        + sub("Nota penting", 100) + teks(NOTA1, 8.5, 30) + teks(NOTA2, 8.5, 200) + tandatangan(True, IW))

def lamp_a():
    cols = [600, 4900, 2100]; cols.append(IW - sum(cols))
    s = tajuk("LAMPIRAN A: BANK CADANGAN KURSUS TAMBAHAN", "Kursus di bawah ialah (CADANGAN), kecuali yang bertanda D03 dan D04. Senarai ini tidak menggantikan 12 kursus utama. Tempoh dan prasyarat perlu disahkan.")
    n = 0
    for gi, (g, items) in enumerate(BANK):
        if gi == 2: s += PAR(R("", 2), line=20, brk=True)
        rows = []
        for x in items: n += 1; rows.append([str(n), *x])
        s += sub(g, 100 if gi not in (0, 2) else 0) + jadual(cols, ["Bil.", "Kursus", "Tempoh dicadangkan", "Prasyarat, penilaian dan catatan"], rows, 8.5, 300 if gi > 1 else 330, ["center", "left", "center", "left"])
    return s + PAR(R("Kursus pengenalan satu hari bukan kelayakan profesional penuh. Kursus dengan penilaian kompetensi memerlukan latihan lebih panjang dan amali berpenyelia.", 8.5, b=True, f=BODY), bef=90)

def lamp_b():
    a = [500, 1900, 3900, 2700, 2600, 1900]; a.append(IW - sum(a))
    k = [["1", "1–2 Mei 2027 (Sabtu–Ahad)", "GGMC 2027", "Juri Antarabangsa Pak Su Den", "", "Rujukan perancangan awal", "1 Mei juga Hari Pekerja"],
         ["2", "Belum disahkan", "Germany International Massage Championship Competition 2027", "", "", "Menunggu pengesahan", ""]] + [[str(i), "", "", "", "", "", ""] for i in range(3, 7)]
    b = [500, 4300, 2100, 2700, 2700, 1500]; b.append(IW - sum(b))
    r = [[str(i + 1), x, "", "", "", "", ""] for i, x in enumerate(ANTARA)]
    return (tajuk("LAMPIRAN B: PROGRAM ANTARABANGSA DAN KOLABORASI", "Ruangan kosong diisi selepas tarikh, lokasi, penganjur dan status disahkan. Program kolaborasi 2026 tidak dibawa masuk.")
        + sub("Komitmen dan program menunggu pengesahan", 0) + jadual(a, ["Bil.", "Tarikh", "Program", "Peranan", "Lokasi dan penganjur", "Status", "Catatan"], k, 8.5, 360, ["center"] + ["left"] * 6, fills={(0, 1): "C9A0DC"})
        + sub("Rekod mengikut jenis program", 180) + jadual(b, ["Bil.", "Jenis program", "Tarikh", "Lokasi", "Penganjur atau rakan", "Status", "Catatan"], r, 8.5, 350, ["center"] + ["left"] * 6))

def semak(t):
    """Pertindihan langsung pada satu tarikh."""
    x = []
    if t in CUTI_D: x.append(CUTI_D[t])
    if t in GANTI_D: x.append("cuti ganti")
    if t in GGMC: x.append("GGMC 2027")
    if t in SAH_D: x += [s[2] for s in SAH_D[t]]
    if t in OPS_D: x += [n for n, _ in OPS_D[t]]
    return x
def lamp_c():
    cols = [600, 1900, 3900, 1700, 5000]; cols.append(IW - sum(cols))
    ket = {1: "Antara kelas disahkan 9 Jan dan 23–24 Jan.", 2: "Berada dalam Ramadan. Masa dipendekkan kepada 9.00 pagi–1.00 tengah hari.", 3: "Dalam bulan Syawal, 16 hari selepas cuti Aidilfitri.", 4: "Dua minggu sebelum GGMC 2027 (1–2 Mei).", 5: "Sembilan hari selepas Hari Wesak (20 Mei).",
           6: "Sebelas hari selepas cuti ganti Awal Muharam (8 Jun).", 7: "Lima hari selepas cuti ganti Hari Hol (12 Jul).", 8: "Lima hari selepas cuti ganti Maulidur Rasul (16 Ogos).", 9: "Sembilan hari selepas Hari Malaysia (16 Sep).", 10: "Dua belas hari sebelum Deepavali (28 Okt).", 11: "Tiada cuti umum pada bulan November.", 12: "Dua minggu sebelum Krismas (25 Dis)."}
    rows, F = [], {}
    for i, (t, n, s, j, a) in enumerate(KURSUS):
        c = semak(t); assert not c, (t, c); assert not semak(a) and a.weekday() == 5 and a not in KUR_D
        if t.month == 2: F[(i, 3)] = "FFD966"
        rows.append([f"K{i+1:02d}", tp(t), n, "Perlu perhatian" if t.month == 2 else "Tiada", ket[i + 1], tp(a)])
    return (tajuk("LAMPIRAN C: SEMAKAN PERTINDIHAN DAN TARIKH SIMPANAN", "Setiap kursus jangkaan dibandingkan dengan kelas disahkan, cuti umum, cuti ganti, GGMC 2027 dan aktiviti pengurusan.")
        + jadual(cols, ["Kod", "Tarikh jangkaan", "Kursus", "Pertindihan", "Hasil semakan", "Tarikh simpanan (Cadangan)"], rows, 8.5, 350, ["center", "left", "left", "center", "left", "left"], fills=F)
        + sub("Perkara untuk keputusan pengurusan", 180)
        + teks("1. Kursus Februari (20 Feb): kekalkan dalam Ramadan dengan masa pendek, atau pindah ke 10 April, selepas Aidilfitri.")
        + teks("2. GGMC 2027 (1–2 Mei) bertembung dengan Hari Pekerja pada 1 Mei. Pastikan tugas Pak Su Den di pusat diganti sepanjang perjalanan.")
        + teks("3. Tarikh Germany International Massage Championship Competition 2027 belum disahkan. Semak semula kursus dan aktiviti apabila tarikh diterima.")
        + teks("4. Cuti sekolah KPM 2027 tidak dimasukkan. Semak kalendar KPM jika sasaran peserta melibatkan ibu bapa atau guru.")
        + teks("5. Dua kelas disahkan berlangsung serentak pada 23–24 Januari (D02 dan D03), sehari selepas cuti Thaipusam. Pastikan ruang, tenaga pengajar dan bantuan terapis mencukupi.")
        + teks("6. Kursus Asas Bekam (D04) dan Asas Bekam Kering (K10) hampir sama. Tentukan sama ada K10 dikekalkan sebagai ulangan atau lanjutan."))

# ---------- pemasangan dokumen ----------
NID = itertools.count(100)
def logo(doc):
    """Ganti token @@nama@@ dalam kepala halaman dengan logo sebaris."""
    for r in list(doc.element.body.iter(qn("w:r"))):
        m = re.fullmatch(r"@@(\w+)@@", "".join(t.text or "" for t in r.iter(qn("w:t"))))
        if m:
            il = doc.part.new_pic_inline(os.path.join(HERE, m[1] + ".png"), height=Emu(int(1.4 * 360000)))
            dp = il.find(qn("wp:docPr")); dp.set("id", str(next(NID))); dp.set("descr", "Logo " + ("Pusat Rawatan" if "pusat" in m[1] else "Academy") + " Pak Su Den")
            for t in list(r.iter(qn("w:t"))): r.remove(t)
            dr = parse_xml(f"<w:drawing {NS}/>"); dr.append(il); r.append(dr)

def sect(kind, margins, hdr, ftr, last=False):
    t, r_, b, l = margins
    x = (f'<w:sectPr {nsdecls("w","r")}><w:headerReference w:type="default" r:id="{hdr}"/><w:footerReference w:type="default" r:id="{ftr}"/>' + ('<w:type w:val="nextPage"/>')
         + f'<w:pgSz w:w="{PW}" w:h="{PH}" w:orient="landscape"/><w:pgMar w:top="{t}" w:right="{r_}" w:bottom="{b}" w:left="{l}" w:header="150" w:footer="280" w:gutter="0"/></w:sectPr>')
    return x
def anchor(par, img, cm, pos=None, nama="Logo Pak Su Den sebagai tera air"):
    """Imej terapung: tera air di tengah halaman, atau pada kedudukan pos=(x, y) dalam cm."""
    run = par.add_run(); run.add_picture(img, width=Emu(int(cm * 360000)))
    px, py = [f"<wp:posOffset>{int(v * 360000)}</wp:posOffset>" for v in pos] if pos else ["<wp:align>center</wp:align>"] * 2
    inline = run._r.find(".//{*}inline"); g = inline.find("{*}graphic"); ext = inline.find("{*}extent")
    xml = (f'<wp:anchor {nsdecls("wp","a","pic","r")} distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>'
           f'<wp:positionH relativeFrom="page">{px}</wp:positionH><wp:positionV relativeFrom="page">{py}</wp:positionV><wp:extent cx="{ext.get("cx")}" cy="{ext.get("cy")}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="{next(NID)}" name="{nama}" descr="{nama}"/><wp:cNvGraphicFramePr/></wp:anchor>')
    a = parse_xml(xml); a.append(g); inline.getparent().replace(inline, a)

def bina(parts, fn, title):
    """parts: [(xml_body, margins, footer?)] satu seksyen setiap satu"""
    doc = Document(); body = doc.element.body
    st = doc.styles
    st["Normal"].font.name = BODY; st["Normal"].font.size = Pt(9)
    st["Normal"].paragraph_format.space_after = Pt(0)
    for h in ("Heading 1", "Heading 2"):
        s = st[h]; s.font.name = HEAD; s.font.bold = True; s.paragraph_format.space_before = Pt(0)
        rf = s.element.rPr.rFonts
        for k in list(rf.attrib):
            if "Theme" in k: del rf.attrib[k]
    lang = parse_xml(f'<w:lang {NS} w:val="ms-MY"/>'); st["Normal"].element.get_or_add_rPr().append(lang)
    cp = doc.core_properties; cp.title = title; cp.author = "Academy & Pusat Rawatan & Holistik Pak Su Den"; cp.subject = "PSD/TAQWIM/2027/01"; cp.language = "ms-MY"; cp.comments = "Draf Perancangan, Versi 1.0"; cp.keywords = "taqwim, 2027"
    while len(doc.sections) < len(parts): doc.add_section()
    ids = []
    for i, (x, mg, ft) in enumerate(parts):
        s = doc.sections[i]
        s.header.is_linked_to_previous = False; s.footer.is_linked_to_previous = False
        hp = s.header.paragraphs[0]; hp.paragraph_format.line_spacing = Pt(1); anchor(hp, os.path.join(HERE, "tera_air_psd.jpg"), 20.5)
        if ft:
            anchor(hp, os.path.join(HERE, "logo_pusat.png"), 1.5, (25.95, 0.5), "Logo Pusat Rawatan Pak Su Den"); anchor(hp, os.path.join(HERE, "logo_academy.png"), 0.9, (27.55, 0.46), "Logo Academy Pak Su Den")
        fp = s.footer.paragraphs[0]
        if ft:
            f = lambda c: f'<w:fldSimple {NS} w:instr="{c}"><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="15"/></w:rPr><w:t>1</w:t></w:r></w:fldSimple>'
            src = PAR([R("PSD/TAQWIM/2027/01 · Versi 1.0 · Draf Perancangan", 7.5, f=BODY, c="4A5A6C"), R("\t"), R("Halaman ", 7.5, f=BODY), "@1@", R(" daripada ", 7.5, f=BODY), "@2@"], tabs=f'<w:tab w:val="right" w:pos="{IW}"/>')
            src = src.replace("@1@", f("PAGE")).replace("@2@", f("NUMPAGES")).replace("<w:p>", f"<w:p {NS}>", 1)
            fp._p.getparent().replace(fp._p, parse_xml(src))
        else: fp.paragraph_format.line_spacing = Pt(1)
        ref = s._sectPr
        rid = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
        ids.append((ref.find("{*}headerReference").get(rid), ref.find("{*}footerReference").get(rid)))
    for e in list(body): body.remove(e)
    for i, (x, mg, ft) in enumerate(parts):
        frag = parse_xml(f"<w:body {nsdecls('w','r')}>{x}</w:body>")
        for e in list(frag): body.append(e)
        sp = parse_xml(sect("", mg, *ids[i]))
        if i < len(parts) - 1:
            p = parse_xml(f'<w:p {NS}><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr></w:p>'); p.pPr.append(sp); body.append(p)
        else:
            body.append(parse_xml(TINY().replace("<w:p>", f"<w:p {NS}>", 1))); body.append(sp)
    logo(doc)
    out = os.path.join(OUT, fn + ".docx"); doc.save(out); benam_fon(out)
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf:writer_pdf_Export:{\"Quality\":{\"type\":\"long\",\"value\":\"100\"},\"ReduceImageResolution\":{\"type\":\"boolean\",\"value\":\"false\"},\"ExportBookmarks\":{\"type\":\"boolean\",\"value\":\"true\"}}", "--outdir", OUT, out], check=True, capture_output=True)

def benam_fon(path):
    """Benam Montserrat Bold (lesen SIL OFL) supaya tajuk sama pada komputer tanpa fon itu."""
    g = str(uuid.uuid4()).upper(); key = bytes.fromhex(g.replace("-", ""))[::-1]
    raw = bytearray(open(os.path.join(HERE, "fonts", "Montserrat_700Bold.ttf"), "rb").read())
    for i in range(32): raw[i] ^= key[i % 16]
    tmp = path + ".tmp"
    with zipfile.ZipFile(path) as zi, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
        names = zi.namelist()
        for n in names:
            b = zi.read(n)
            if n == "[Content_Types].xml": b = b.replace(b"<Default ", b'<Default Extension="odttf" ContentType="application/vnd.openxmlformats-officedocument.obfuscatedFont"/><Default ', 1)
            if n == "word/fontTable.xml":
                e = f'<w:font w:name="Montserrat"><w:charset w:val="00"/><w:family w:val="auto"/><w:pitch w:val="variable"/><w:embedBold r:id="rIdF1" w:fontKey="{{{g}}}"/></w:font></w:fonts>'.encode()
                b = b.replace(b"</w:fonts>", e)
                if b"xmlns:r=" not in b: b = b.replace(b"<w:fonts ", b'<w:fonts xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ', 1)
            if n == "word/settings.xml" and b"embedTrueTypeFonts" not in b:
                b = re.sub(rb"<w:zoom[^>]*/>", b'<w:zoom w:percent="100"/><w:embedTrueTypeFonts/>', b, count=1)
            if not n.endswith("/"): zo.writestr(n, b)
        zo.writestr("word/fonts/font1.odttf", bytes(raw))
        zo.writestr("word/_rels/fontTable.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdF1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/font1.odttf"/></Relationships>')
    shutil.move(tmp, path)

def uji():
    assert (date(Y+1,1,1)-date(Y,1,1)).days == 365 and date(Y,1,1).weekday() == 4 and calendar.monthrange(Y,2)[1] == 28
    assert len(KURSUS) == 12 and all(t.weekday() == 5 for t, *_ in KURSUS) and len(CUTI) == 18
    for n, _, _, ts, _ in OPS:
        for t in ts: assert t not in CUTI_D and t not in GANTI_D and t not in KUR_D and t not in GGMC and t not in SAH_D, (n, t)
    semua = set(CUTI_D)
    for t, n in GANTI: # semula daripada peraturan Johor
        s = max(x for x in CUTI_D if x.weekday() == 6 and x < t); y = s
        while y in semua or y.weekday() > 4: y = date.fromordinal(y.toordinal() + 1)
        assert y == t, (n, y, t)
    assert len(GANTI) == sum(1 for t in CUTI_D if t.weekday() == 6)
    assert date(2027,2,8) <= BUKA < date(2027,3,10) <= RAYA < date(2027,4,9)
    print("Semakan data: LULUS")

if __name__ == "__main__":
    uji(); os.makedirs(OUT, exist_ok=True)
    kal, det = (360, 480, 300, 480), (640, MX, 640, MX)
    T = "Taqwim Tahunan 2027 – Academy & Pusat Rawatan & Holistik Pak Su Den, Permas Jaya"
    bina([(hal_induk(), kal, False)], "TAQWIM_INDUK_PSD_2027_A4", T)
    isi = hal_senarai() + hal_ops() + hal_cuti() + hal_sah() + lamp_a() + lamp_b() + lamp_c()
    bina([(hal_induk(), kal, False), (hal_kursus(), kal, False), (isi, det, True)], "TAQWIM_2027_ACADEMY_PAK_SU_DEN_PERMAS_JAYA", T)
