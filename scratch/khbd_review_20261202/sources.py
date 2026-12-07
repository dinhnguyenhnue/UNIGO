from scan import *
import re,pypdfium2 as pdf
from docx.oxml import parse_xml
from docx.oxml.ns import qn
db={}
for p in sorted(Path('KHBD_Tin_học').rglob('*.docx')):
 with ZipFile(p) as z:
  d=parse_xml(z.read('word/document.xml'));rel=E.fromstring(z.read('word/_rels/document.xml.rels'));rels={i.get('Id'):i.get('Target') for i in rel}
  for b in d.xpath('//w:body//a:blip'):
   pp=b.xpath('ancestor::w:p')[0];n=pp.getnext()
   if n is None:continue
   t=''.join(n.xpath('.//w:t/text()'));m=re.match(r'Hình SGK Tin học (\d), trang (\d+)',t)
   if m:
    g,pg=map(int,m.groups()); h=key(z.read('word/'+rels[b.get(qn('r:embed'))]));db[h]=[g,pg]
(D/'sources.json').write_text(json.dumps(db))
for g in sorted({v[0] for v in db.values()}):
 pages=sorted({v[1] for v in db.values() if v[0]==g})
 book=pdf.PdfDocument(str(next(Path(f'SGK/Lớp_{g}').glob('*.pdf'))))
 # use approved crop manifests to identify offset
 offs=[]
 for f in Path('scripts/khbd/figures').glob(f'L{g}_*.json'):
  for v in json.loads(f.read_text('utf8'))['figures'].values():
   src=v.get('src') or (v.get('srcs') or [''])[0]
   m=re.search(r'/p(\d+)_img',src)
   if m and 'printed_page' in v:offs.append(int(m[1])-int(v['printed_page']))
 off=collections.Counter(offs).most_common(1)[0][0] if offs else 1
 print(g,pages,off,flush=True)
 for i,p in enumerate(pages):
  im=book[p+off-1].render(scale=2).to_pil().convert('RGB');im.save(D/f'full{g}_{p}.jpg',quality=93)
  if i%24==0:sheet=Image.new('RGB',(6*155,4*229),'#ddd');draw=ImageDraw.Draw(sheet)
  x=i%6*155;y=i%24//6*229;draw.text((x,y),str(p),fill='black');sheet.paste(im.resize((150,210)),(x,y+16))
  if i%24==23 or i==len(pages)-1:sheet.save(D/f'book{g}_{i//24}.jpg',quality=90)

