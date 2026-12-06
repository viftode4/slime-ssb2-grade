#!/usr/bin/env python3
"""Golden-free: give data-table anchor cells (<f t="dataTable"> with empty <v>) values.
usage: fill_datatable_anchors.py IN.xlsx OUT.xlsx   (env SOFFICE, SOFFICE_LIBRARY_PATH)
For each 2D table ref=TL:BR, r1=row-input cell, r2=col-input cell, corner = (row above TL, col left of TL):
anchor = corner formula evaluated with r1:=header above TL, r2:=header left of TL, via LO convert."""
import re,sys,zipfile,subprocess,tempfile,os,shutil
import openpyxl
from openpyxl.utils import get_column_letter as L, column_index_from_string as CI
src,dst=sys.argv[1:3]
tmp=tempfile.mkdtemp()
def lo(path,outdir):
    subprocess.run([os.environ.get('SOFFICE','soffice'),'-env:UserInstallation=file://'+tmp+'/profile','--headless','--convert-to','xlsx:Calc MS Excel 2007 XML','--outdir',outdir,path],check=True,capture_output=True,env=dict(os.environ,LD_LIBRARY_PATH=os.environ.get('SOFFICE_LIBRARY_PATH','')))
    return os.path.join(outdir,os.path.basename(path))
def split(a):
    m=re.match(r'([A-Z]+)(\d+)$',a); return CI(m.group(1)),int(m.group(2))
zi=zipfile.ZipFile(src)
wbx=zi.read('xl/workbook.xml').decode(); rels=zi.read('xl/_rels/workbook.xml.rels').decode()
sheets={}
for m in re.finditer(r'<sheet [^>]*name="([^"]*)"[^>]*r:id="([^"]*)"',wbx):
    t=re.search(r'<Relationship [^>]*Id="%s"[^>]*>'%m.group(2),rels).group(0)
    tg=re.search(r'Target="([^"]*)"',t).group(1).lstrip('/'); sheets[m.group(1)]=tg if tg.startswith('xl/') else 'xl/'+tg
base=lo(src,os.path.join(tmp,'b')) if os.makedirs(os.path.join(tmp,'b')) is None else None
bv=openpyxl.load_workbook(base,data_only=True)
jobs=[]
for name,p in sheets.items():
    t=zi.read(p).decode()
    for m in re.finditer(r'<c r="([A-Z]+\d+)"([^>]*)><f t="dataTable"([^>]*)></f><v></v></c>',t):
        a=dict(re.findall(r'(\w+)="([^"]*)"',m.group(3)))
        if a.get('dt2D')!='1': print('skip non-2D',name,m.group(1),a); continue
        c,r=split(m.group(1))
        jobs.append((name,p,m.group(1),c,r,a['r1'],a['r2']))
vals={}
for k,(name,p,anc,c,r,r1,r2) in enumerate(jobs):
    ws=bv[name]
    hv_row=ws.cell(r-1,c).value; hv_col=ws.cell(r,c-1).value
    corner=f'{L(c-1)}{r-1}'
    # build variant: set r1,r2 cells to constants
    out={}
    for n,pp in sheets.items(): out[pp]=zi.read(pp).decode()
    def setconst(x,cell,val):
        pat=re.compile(r'<c r="%s"([^>]*?)(?: t="\w+")?>.*?</c>|<c r="%s"([^>]*?)/>'%(cell,cell),re.S)
        def f(m):
            s=(m.group(1) or m.group(2) or '')
            s=re.sub(r' t="\w+"','',s)
            if isinstance(val,str): return f'<c r="{cell}"{s} t="inlineStr"><is><t>{val}</t></is></c>'
            return f'<c r="{cell}"{s}><v>{val!r}</v></c>'
        return pat.sub(f,x,count=1)
    out[p]=setconst(out[p],r1,hv_row); out[p]=setconst(out[p],r2,hv_col)
    d=os.path.join(tmp,f'v{k}'); os.makedirs(d)
    fn=os.path.join(d,'v.xlsx')
    zo=zipfile.ZipFile(fn,'w',zipfile.ZIP_DEFLATED)
    for i in zi.infolist(): zo.writestr(i.filename,out[i.filename].encode() if i.filename in out else zi.read(i.filename))
    zo.close()
    res=lo(fn,os.path.join(d,'o')) if os.makedirs(os.path.join(d,'o')) is None else None
    v=openpyxl.load_workbook(res,data_only=True)[name][corner].value
    vals[(p,anc)]=v; print(name,anc,'corner',corner,'->',v)
outz=zipfile.ZipFile(dst,'w',zipfile.ZIP_DEFLATED)
cache={}
for i in zi.infolist():
    d=zi.read(i.filename)
    for (p,anc),v in vals.items():
        if p==i.filename:
            t=d.decode()
            pat=re.compile(r'(<c r="%s"[^>]*?)><f t="dataTable"[^>]*></f><v></v></c>'%anc)
            if isinstance(v,str): rep=r'\1 t="inlineStr"><is><t>%s</t></is></c>'%v
            else: rep=r'\1><v>%r</v></c>'%v
            t=pat.sub(rep,t); d=t.encode()
    outz.writestr(i.filename,d)
outz.close()
shutil.rmtree(tmp)
