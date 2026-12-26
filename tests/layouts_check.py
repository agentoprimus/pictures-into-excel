import sys, io, glob, os, re, subprocess, zipfile, openpyxl
import xml.etree.ElementTree as E
ORDER = 'sheetPr dimension sheetViews sheetFormatPr cols sheetData sheetCalcPr sheetProtection protectedRanges scenarios autoFilter sortState dataConsolidate customSheetViews mergeCells phoneticPr conditionalFormatting dataValidations hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks customProperties cellWatches ignoredErrors smartTags drawing legacyDrawing legacyDrawingHF drawingHF picture oleObjects controls webPublishItems tableParts extLst'.split()
def legal(p):
    z = zipfile.ZipFile(p); [E.fromstring(z.read(n)) for n in z.namelist() if n.endswith(('.xml', '.rels'))]
    k = [ORDER.index(c.tag.split('}')[1]) for c in E.fromstring(z.read(next(n for n in z.namelist() if 'worksheets/sheet1' in n and not n.endswith('.rels'))))]; ids = re.findall(rb'cNvPr id="(\d+)"', b''.join(z.read(n) for n in z.namelist() if 'drawings/drawing' in n and n.endswith('.xml')))
    return k == sorted(k) and len(ids) == len(set(ids)) and len(z.namelist()) == len(set(z.namelist()))
from PIL import Image
D = sys.argv[1] + '/layouts/out'; subprocess.run(['soffice', '--headless', '--convert-to', 'xlsx', '--outdir', D + '/lo'] + glob.glob(D + '/*.xlsx'), capture_output=True)
for p in sorted(glob.glob(D + '/*.xlsx') + glob.glob(D + '/lo/*.xlsx')):
    s = openpyxl.load_workbook(p).worksheets[0]; ok = [(i.anchor._from.row, Image.open(io.BytesIO(i._data())).convert('L').getpixel((5, 5))) for i in s._images]
    print(('LO ' if '/lo/' in p else 'our ') + os.path.basename(p), 'OK' if sorted((r, round((v-40)/50)) for r, v in ok) == [(1, 0), (2, 1), (3, 2), (4, 3)] else ('BAD', ok), 'legal' if legal(p) else 'ORDER WRONG', 'height', s.row_dimensions[2].height, 'comment', bool(s['A2'].comment), 'tables', len(s.tables), 'merged', len(s.merged_cells.ranges))
