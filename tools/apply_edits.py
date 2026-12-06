#!/usr/bin/env python3
"""apply_edits.py IN.xlsx EDITS.json OUT.xlsx  -- XML-level cell edits (keeps data tables, styles).
EDITS.json: [{"sheet":"WACC","cell":"D7","formula":"=AVERAGE(...)"}  or {"sheet":..,"cell":..,"value":123}]"""
import re,sys,json,zipfile
from xml.sax.saxutils import escape
src,ed,dst=sys.argv[1:4]; edits=json.load(open(ed))
zi=zipfile.ZipFile(src)
wbx=zi.read('xl/workbook.xml').decode(); rels=zi.read('xl/_rels/workbook.xml.rels').decode()
path={}
for m in re.finditer(r'<sheet [^>]*name="([^"]*)"[^>]*r:id="([^"]*)"',wbx):
    t=re.search(r'<Relationship [^>]*Id="%s"[^>]*>'%m.group(2),rels).group(0)
    tg=re.search(r'Target="([^"]*)"',t).group(1).lstrip('/'); path[m.group(1).replace('&amp;','&').replace('&apos;',"'")]=tg if tg.startswith('xl/') else 'xl/'+tg
files={}
for e in edits:
    p=path[e['sheet']]; t=files.get(p) or zi.read(p).decode()
    cell=e['cell']
    pat=re.compile(r'<c r="%s"((?: [a-z]+="[^"]*")*?)(?:/>|>(.*?)</c>)'%cell,re.S)
    m=pat.search(t)
    if not m: print('NOT FOUND',e); continue
    attrs=re.sub(r' t="\w+"','',m.group(1))
    if 'formula' in e:
        f=e['formula'].lstrip('='); old=m.group(2) or ''
        arr=re.search(r'<f t="array"[^>]*>',old)
        ftag=arr.group(0) if arr else '<f>'
        new=f'<c r="{cell}"{attrs}>{ftag}{escape(f)}</f><v></v></c>'
    else:
        v=e['value']
        new=(f'<c r="{cell}"{attrs} t="inlineStr"><is><t>{escape(v)}</t></is></c>' if isinstance(v,str) else f'<c r="{cell}"{attrs}><v>{v!r}</v></c>')
    t=t[:m.start()]+new+t[m.end():]; files[p]=t; print('edited',e['sheet'],cell)
zo=zipfile.ZipFile(dst,'w',zipfile.ZIP_DEFLATED)
for i in zi.infolist(): zo.writestr(i.filename,files[i.filename].encode() if i.filename in files else zi.read(i.filename))
zo.close()
