"""Writes the benchmark workbooks the way Excel lays a file out (shared strings, cached values)."""
import zipfile,sys,random,os
from xml.sax.saxutils import escape
out=sys.argv[1]; os.makedirs(out,exist_ok=True); scale=float(sys.argv[2]) if len(sys.argv)>2 else 1
def col(c):
    s=''; c+=1
    while c: c,r=divmod(c-1,26); s=chr(65+r)+s
    return s
class F:  # formula with its cached value
    def __init__(s,f,v): s.f,s.v=f,v
def write(name,sheets):
    sst={}; total=0
    with zipfile.ZipFile(f'{out}/{name}.xlsx','w',zipfile.ZIP_DEFLATED,compresslevel=6) as z:
        z.writestr('[Content_Types].xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'+''.join(f'<Override PartName="/xl/worksheets/sheet{i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for i in range(len(sheets)))+'<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>')
        z.writestr('_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr('xl/workbook.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'+''.join(f'<sheet name="{n}" sheetId="{i+1}" r:id="rId{i+1}"/>' for i,(n,_) in enumerate(sheets))+'</sheets></workbook>')
        k=len(sheets)
        z.writestr('xl/_rels/workbook.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+''.join(f'<Relationship Id="rId{i+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i+1}.xml"/>' for i in range(k))+f'<Relationship Id="rId{k+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId{k+2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>')
        z.writestr('xl/styles.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')
        for i,(n,rows) in enumerate(sheets):
            with z.open(f'xl/worksheets/sheet{i+1}.xml','w') as w:
                w.write(b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>')
                for r,row in enumerate(rows,1):
                    o=[f'<row r="{r}">']
                    for c,v in enumerate(row):
                        if v is None: continue
                        ref=f'{col(c)}{r}'
                        f=''
                        if isinstance(v,F): f=f'<f>{escape(v.f)}</f>'; v=v.v; fx=True
                        else: fx=False
                        if isinstance(v,str):
                            if fx: o.append(f'<c r="{ref}" t="str">{f}<v>{escape(v)}</v></c>')
                            else:
                                total+=1; o.append(f'<c r="{ref}" t="s"><v>{sst.setdefault(v,len(sst))}</v></c>')
                        else: o.append(f'<c r="{ref}">{f}<v>{v!r}</v></c>')
                    o.append('</row>'); w.write(''.join(o).encode())
                w.write(b'</sheetData></worksheet>')
        z.writestr('xl/sharedStrings.xml',f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{total}" uniqueCount="{len(sst)}">'+''.join(f'<si><t>{escape(s)}</t></si>' for s in sst)+'</sst>')
R=random.Random(7); N=lambda n:max(50,int(n*scale))
cust=['Nguyễn Văn An','Trần Thị Bình','Công ty Minh Phát','Lê Hoàng Cường','Acme Ltd','Phạm Thu Dung']
def ledger(n):
    for r in range(n):
        k=r+1; q=r%40+1; p=(r%90)*1500+12000; g=q*p; v=int(g*0.08+0.5); t=g+v
        yield [f'DH-{r:06d}',45000+r%365,f'{cust[r%6]} {r%700}',f'SP-{r%300}',q,p,F(f'E{k}*F{k}',g),F(f'ROUND(G{k}*0.08,0)',v),F(f'G{k}+H{k}',t),F(f'IF(I{k}>1000000,"Lớn","Nhỏ")','Lớn' if t>1000000 else 'Nhỏ')]
write('ledger',[('Sheet1',ledger(N(100_000)))])
write('numbers',[('Sheet1',([R.randint(1,10**6)/100 for _ in range(10)]+([F('SUM(A1:J1)',0.0)] if r==0 else []) for r in range(N(100_000))))])
def lookup(kind,n):
    ids=list(range(n)); R.shuffle(ids); price={i:(i*37)%9973 for i in ids}
    q=[R.randrange(n) for _ in range(n)]
    for r in range(n):
        k=r+1; key=f'SP-{ids[r]:06d}' if kind!='numeric' else ids[r]; want=f'SP-{q[r]:06d}' if kind!='numeric' else q[r]
        f={'vlookup':f'VLOOKUP(E{k},$A$1:$B${n},2,FALSE)','xlookup':f'XLOOKUP(E{k},$A$1:$A${n},$B$1:$B${n})','numeric':f'INDEX($B$1:$B${n},MATCH(E{k},$A$1:$A${n},0))'}[kind]
        yield [key,price[ids[r]],None,None,want,F(f.replace('XLOOKUP','_xlfn.XLOOKUP'),price[q[r]])]
for kind in('vlookup','xlookup','numeric'): write('lookup_'+kind,[('Sheet1',lookup(kind,N(20_000)))])
def approx(n):
    for r in range(n):
        k=r+1; x=R.randrange(n*10); yield [r*10,r,None,x+0.5,F(f'VLOOKUP(D{k},$A$1:$B${n},2,TRUE)',int((x+0.5)//10))]
write('lookup_sorted',[('Sheet1',approx(N(20_000)))])
def ifs(n,kind):
    d=[(cust[R.randrange(6)],R.randrange(1000),R.randrange(1,500)) for _ in range(n)]
    agg={}; cnt={}
    for a,b,v in d: agg[a,b]=agg.get((a,b),0)+v; cnt[b]=cnt.get(b,0)+1
    for r,(a,b,v) in enumerate(d):
        k=r+1
        yield [a,b,v,F(f'SUMIFS($C$1:$C${n},$A$1:$A${n},A{k},$B$1:$B${n},B{k})',agg[a,b]) if kind=='sumifs' else F(f'COUNTIF($B$1:$B${n},B{k})',cnt[b])]
write('sumifs',[('Sheet1',ifs(N(20_000),'sumifs'))]); write('countif',[('Sheet1',ifs(N(20_000),'countif'))])
def window(n):
    d=[(45000+R.randrange(700),R.randrange(1,500)) for _ in range(n)]
    for r,(a,v) in enumerate(d):
        k=r+1; s=sum(y for x,y in d if a<=x<=a+30) if r<2000 else None
        yield [a,v,F(f'SUMIFS($B$1:$B${n},$A$1:$A${n},">="&A{k},$A$1:$A${n},"<="&A{k}+30)',s)] if r<2000 else [a,v]
write('sumifs_dates',[('Sheet1',window(N(20_000)))])
def running(n):
    t=0
    for r in range(n): v=R.randrange(1,500); t+=v; yield [v,F(f'SUM(A$1:A{r+1})',t)]
write('running_sum',[('Sheet1',running(N(20_000)))])
write('chain',[('Sheet1',([1] if r==0 else [F(f'A{r}+1',r+1)] for r in range(N(100_000))))])
def funcs(n):
    import math
    for r in range(n):
        k=r+1; x=R.randrange(1,10**5)/100; s=f'{cust[r%6]} {r}'
        yield [x,s,F(f'SQRT(A{k})+LN(A{k})',math.sqrt(x)+math.log(x)),F(f'UPPER(LEFT(B{k},5))',s[:5].upper()),F(f'LEN(SUBSTITUTE(B{k}," ",""))',len(s.replace(' ',''))),F(f'MOD(INT(A{k}),7)*2',int(x)%7*2),F(f'AND(A{k}>10,LEN(B{k})>3)*1',int(x>10 and len(s)>3)),F(f'YEAR(DATE(2020,1,1)+INT(A{k}))',0)]
write('functions',[('Sheet1',funcs(N(50_000)))])
def arrays(n):
    rows=[[R.randrange(10**6),R.randrange(500)] for _ in range(n)]
    rows[0]+=[None,F('SUM(_xlfn._xlws.SORT(A1:A%d))'%n,sum(r[0] for r in rows)),F('ROWS(_xlfn.UNIQUE(B1:B%d))'%n,len({r[1] for r in rows})),F('SUM(_xlfn._xlws.FILTER(A1:A%d,B1:B%d=7))'%(n,n),sum(r[0] for r in rows if r[1]==7)),F('SUMPRODUCT((B1:B%d=7)*A1:A%d)'%(n,n),sum(r[0] for r in rows if r[1]==7))]
    return rows
write('arrays',[('Sheet1',arrays(N(50_000)))])
