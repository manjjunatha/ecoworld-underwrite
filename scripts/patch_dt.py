import sys, json, zipfile, re, shutil
f=sys.argv[1]; lay=json.load(open(sys.argv[2]))
cache=dict(lay['CACHE'])
for row,key,bad,good in lay['TORN']:
    cache[f"G{row}"]=abs(cache[f"F{row}"]-cache[f"E{row}"])*10000
zin=zipfile.ZipFile(f); tmp=f+'.tmp'; zout=zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED)
wbx=zin.read('xl/workbook.xml').decode(); rels=zin.read('xl/_rels/workbook.xml.rels').decode()
rid=re.search(r'<sheet[^>]*name="5_Sensitivity"[^>]*r:id="([^"]+)"',wbx).group(1)
t=re.search(r'<Relationship[^>]*Id="%s"[^>]*>'%rid,rels).group(0)
target='xl/'+re.search(r'Target="([^"]+)"',t).group(1).lstrip('/').replace('xl/','')
n=0
for item in zin.infolist():
    data=zin.read(item.filename)
    if item.filename==target:
        x=data.decode()
        for a,v in cache.items():
            m=re.search(r'<c r="%s"(?=[\s>/])([^>]*?)(/>|>(.*?)</c>)'%a, x, re.S); assert m, a
            attrs=re.sub(r'\st="[^"]*"','',m.group(1)); inner=m.group(3) or ''
            fm=re.search(r'<f[^>]*(/>|>.*?</f>)',inner,re.S)
            x=x[:m.start()]+'<c r="%s"%s>%s<v>%r</v></c>'%(a,attrs,fm.group(0) if fm else '',float(v))+x[m.end():]; n+=1
        data=x.encode()
    zout.writestr(item,data)
zout.close(); shutil.move(tmp,f); print('patched cells',n)
