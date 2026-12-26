# Checks every out/ file against its in/ file: XML, element order, relationships, content types, lost parts. Written by the outside reviewer (2026-12-26). Run inside a folder with in/ and out/
import zipfile,sys,os,posixpath,re
from lxml import etree
O='sheetPr dimension sheetViews sheetFormatPr cols sheetData sheetCalcPr sheetProtection protectedRanges scenarios autoFilter sortState dataConsolidate customSheetViews mergeCells phoneticPr conditionalFormatting dataValidations hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks customProperties cellWatches ignoredErrors smartTags drawing drawingHF legacyDrawing legacyDrawingHF picture oleObjects controls webPublishItems tableParts extLst'.split()
for f in sorted(os.listdir('out')):
    A=zipfile.ZipFile('in/'+f);Z=zipfile.ZipFile('out/'+f);ns=Z.namelist();e=[]
    T={}
    for n in ns:
        if n.endswith(('.xml','.rels','.vml')):
            try:T[n]=etree.fromstring(Z.read(n))
            except Exception as x:e.append(f'{n}: {x}')
    ct=T.get('[Content_Types].xml')
    if ct is not None:
        d=[x.get('Extension').lower() for x in ct if x.tag.endswith('Default')];o=[x.get('PartName') for x in ct if x.tag.endswith('Override')]
        if len(set(d))<len(d) or len(set(o))<len(o):e.append('dup content type')
        for n in ns:
            if '/'+n not in o and n.split('.')[-1].lower() not in d and n!='[Content_Types].xml':e.append('no CT '+n)
    for n,x in T.items():
        if n.endswith('.rels'):
            base=n.replace('_rels/','')[:-5]
            for r in x:
                if r.get('TargetMode')!='External':
                    t=r.get('Target').split('#')[0];p=posixpath.normpath(posixpath.join('/'+posixpath.dirname(base),t)).lstrip('/')
                    if t and p not in ns:e.append(f'{n} dangling {p}')
        elif n.startswith('xl/worksheets/'):
            k=[etree.QName(c).localname for c in x if isinstance(c.tag,str)];k=[c for c in k if c in O]
            if [O.index(c) for c in k]!=sorted(O.index(c) for c in k):e.append(n+' order '+str(k))
            for c in x.iter('{*}drawing'):
                if c.getparent() is not x:e.append(n+' <drawing> INSIDE '+c.getparent().tag.split('}')[1])
                rr=T.get(posixpath.dirname(n)+'/_rels/'+posixpath.basename(n)+'.rels');i=[v for a,v in c.attrib.items() if a.endswith('}id')][0]
                if rr is None or i not in [r.get('Id') for r in rr]:e.append(n+' drawing id missing in rels')
        elif 'drawings/drawing' in n:
            ids=[c.get('id') for c in x.iter('{*}cNvPr')]
            if len(ids)!=len(set(ids)):e.append(n+' dup ids')
    ch=[n for n in A.namelist() if n not in ns or A.read(n)!=Z.read(n)]
    print(f,'OK' if not e else e,'| changed',ch)
