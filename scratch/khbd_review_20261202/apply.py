from scan import *
from docx.oxml import parse_xml,OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.enum.text import WD_TAB_ALIGNMENT,WD_TAB_LEADER
from docx.shared import Twips
import re,os,tempfile
from copy import copy
src=json.loads((D/'sources.json').read_text());boxes=json.loads((D/'boxes.json').read_text());bounds={}
for g,bb in boxes.items():
 pages=sorted({v[1] for v in src.values() if v[0]==int(g)})
 assert len(bb)==len(pages)
 bounds.update({(int(g),p):box for p,box in zip(pages,bb)})
def tx(n):return ''.join(n.xpath('.//w:t/text()'))
def replace(p,t):
 ns=p.xpath('.//w:t')
 ns[0].text=t
 for n in ns[1:]:n.text=''
def rm(n):n.getparent().remove(n)
def put(n,k,v):n.set(qn('w:'+k),str(v))
def run(p):
 with ZipFile(p) as z: data={k:z.read(k) for k in z.namelist()};infos=z.infolist()
 d=parse_xml(data['word/document.xml']);body=d.body; stats=collections.Counter()
 m=body.sectPr.pgMar
 for k,v in zip(('left','right','top','bottom'),(1701,1134,1134,1134)):put(m,k,v)
 width=body.sectPr.pgSz.w.twips-2835
 for tb in list(body.tbl_lst):
  t=tx(tb).lower()
  if ('duyệt của bgh' in t and 'người soạn' in t) or ('mục tiêu' in t[:150] and 'sản phẩm' in t[:150] and t.startswith('hoạt động')):
   stats['signature' if 'duyệt của bgh' in t else 'matrix']+=1;rm(tb);continue
  cols=tb.tblGrid.gridCol_lst;old=[int(c.get(qn('w:w'))) for c in cols];pos=[round(width*sum(old[:i])/sum(old)) for i in range(len(old)+1)]
  for i,c in enumerate(cols):put(c,'w',pos[i+1]-pos[i])
  pref=tb.tblPr.find(qn('w:tblW'));put(pref,'w',width);put(pref,'type','dxa')
  for row in tb.tr_lst:
   i=0
   for tc in row.tc_lst:
    end=i+tc.grid_span;put(tc.tcPr.tcW,'w',pos[end]-pos[i]);i=end
 active=False
 for q in list(body.p_lst):
  t=tx(q).strip()
  if t.startswith('II.'):active=True
  if t.startswith('III.'):active=False
  if re.search(r'ma trận kết nối',t,re.I):rm(q);continue
  if active and ('Hình SGK đã trích' in t or 'sgk_img' in t or re.search(r'Hình .+đã trích',t)):
   replace(q,'- '+('Bài trình chiếu và hình minh họa phục vụ hoạt động học tập.' if 'Slide' in t else 'Máy chiếu và hình minh họa trong SGK.' if 'Máy chiếu' in t else 'Hình minh họa trong SGK.'));stats['equipment']+=1
  if re.fullmatch(r'[. …_]{10,}',t):
   par=Paragraph(q,None);par.clear();par.paragraph_format.left_indent=Twips(0);par.paragraph_format.first_line_indent=Twips(0);par.paragraph_format.tab_stops.add_tab_stop(Twips(width-120),WD_TAB_ALIGNMENT.RIGHT,WD_TAB_LEADER.DOTS);par.add_run().add_tab();stats['lines']+=1
 rel={i.get('Id'):i.get('Target') for i in E.fromstring(data['word/_rels/document.xml.rels'])}
 for dr in body.xpath('.//w:drawing'):
  bl=dr.xpath('.//a:blip')
  if not bl:continue
  name='word/'+rel[bl[0].get(qn('r:embed'))];h=key(data[name])
  cap=dr.xpath('ancestor::w:p')[0].getnext()
  cw=dr.xpath('ancestor::w:tc[1]/w:tcPr/w:tcW/@w:w');limit=(int(cw[0])-200 if cw else width)*635
  ext=dr.xpath('.//wp:extent')[0];w=int(ext.get('cx'));ht=int(ext.get('cy'));neww=min(w,limit);newh=round(ht*neww/w)
  if h in src:
   g,pg=src[h];im=Image.open(D/f'full{g}_{pg}.jpg');bb=bounds[g,pg];im=im.crop(tuple(round(v*(im.width/150 if i%2==0 else im.height/210)) for i,v in enumerate(bb)));out=BytesIO();im.save(out,'PNG' if name.lower().endswith('.png') else 'JPEG');data[name]=out.getvalue();neww=min(limit,round(6.8*360000));newh=round(neww*im.height/im.width);stats['crops']+=1
   if cap is not None and tx(cap).startswith('Hình SGK'):replace(cap,f'Trích SGK Tin học {g}, trang {pg}.')
  for el in [ext]+dr.xpath('.//pic:spPr/a:xfrm/a:ext'):el.set('cx',str(neww));el.set('cy',str(newh))
 # Remove blank text-only paragraphs caused by double soft returns in prose.
 for br in list(body.xpath('.//w:br[not(@w:type)]')):
  prev=br.getprevious()
  if prev is not None and prev.tag==qn('w:br') and br.xpath('ancestor::w:p//w:t'):rm(br)
 assert 'DUYỆT CỦA BGH' not in tx(body) and 'ma trận kết nối' not in tx(body).lower()
 data['word/document.xml']=E.tostring(d,encoding='UTF-8',xml_declaration=True,standalone=True)
 with tempfile.NamedTemporaryFile(dir=p.parent,delete=False,suffix='.tmp') as f:tmp=Path(f.name)
 try:
  with ZipFile(tmp,'w') as out:
   for inf in infos:out.writestr(copy(inf),data[inf.filename])
  with ZipFile(tmp) as z:assert z.testzip() is None
  tmp.replace(p)
 finally:tmp.unlink(missing_ok=True)
 return stats
log=D/'checkpoint.jsonl'
done={json.loads(l)['file'] for l in log.read_text('utf8').splitlines()} if log.exists() else set()
for p in sorted(Path('KHBD_Tin_học').rglob('*.docx')):
 if str(p) in done:continue
 try:
  stats=run(p)
  with log.open('a',encoding='utf8') as f:f.write(json.dumps(dict(file=str(p),stats=stats),ensure_ascii=False)+'\n')
 except Exception as e:print('ERROR',p,repr(e),flush=True)
print('DONE',len(log.read_text('utf8').splitlines()))
