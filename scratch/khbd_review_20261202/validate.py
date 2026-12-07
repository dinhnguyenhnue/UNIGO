from scan import *
from docx.oxml import parse_xml,OxmlElement
from docx.oxml.ns import qn
from copy import deepcopy,copy
from tempfile import NamedTemporaryFile
import re
from docx.text.paragraph import Paragraph
from docx.shared import Twips
def text(n):return ''.join(n.xpath('.//w:t/text()'))
def verify(d):
 assert not re.search('DUYỆT CỦA BGH|Ma trận kết nối|sgk_img|infographic_trong_tam[.]png',text(d.body),re.I)
 assert [d.body.sectPr.pgMar.get(qn('w:'+k)) for k in ('left','right','top','bottom')]==['1701','1134','1134','1134']
 for tb in d.body.tbl_lst:
  assert sum(c.w.twips for c in tb.tblGrid.gridCol_lst)==d.body.sectPr.pgSz.w.twips-2835
def check(p):
 with ZipFile(p) as z:doc=z.read('word/document.xml')
 d=parse_xml(doc); dirty=False
 for pp in d.body.p_lst:
  t=text(pp)
  if t.startswith('- Hệ thống Slide bài giảng') and '.png' in t:
   a=pp.xpath('.//w:t');a[0].text='- Bài trình chiếu và hình minh họa phục vụ hoạt động học tập.'
   for n in a[1:]:n.text=''
   dirty=True
  if re.match(r'^\s*[a-e]\)\s',t):
   pf=Paragraph(pp,None).paragraph_format
   if (pf.first_line_indent or 0)>0:
    pf.left_indent=pf.first_line_indent;pf.first_line_indent=Twips(0);dirty=True
 for pp in list(d.body.xpath('.//w:tc/w:p[w:r/w:br]')):
  if not text(pp).strip() or pp.xpath('.//w:drawing|.//w:fldChar|.//w:br[@w:type]') or pp.xpath('w:*[not(self::w:pPr or self::w:r)]'):continue
  new=deepcopy(pp)
  for e in list(new):
   if e.tag!=qn('w:pPr'):new.remove(e)
  pp.addprevious(new);empty=deepcopy(new)
  for run in pp.r_lst:
   rr=deepcopy(run)
   for e in list(rr):
    if e.tag!=qn('w:rPr'):rr.remove(e)
   base=deepcopy(rr);new.append(rr)
   for e in run:
    if e.tag==qn('w:rPr'):continue
    if e.tag==qn('w:br'):
     if text(new).strip():new=deepcopy(empty);pp.addprevious(new)
     rr=deepcopy(base);new.append(rr)
    else:rr.append(deepcopy(e))
  pp.getparent().remove(pp);dirty=True
 verify(d)
 if dirty:
  with NamedTemporaryFile(dir=p.parent,delete=False,suffix='.tmp') as f:tmp=Path(f.name)
  try:
   with ZipFile(p) as z,ZipFile(tmp,'w') as out:
    for i in z.infolist():out.writestr(copy(i),E.tostring(d,encoding='UTF-8',xml_declaration=True,standalone=True) if i.filename=='word/document.xml' else z.read(i))
   with ZipFile(tmp) as z:verify(parse_xml(z.read('word/document.xml')));assert z.testzip() is None
   tmp.replace(p)
  finally:tmp.unlink(missing_ok=True)
errors=[]
for p in sorted(Path('KHBD_Tin_học').rglob('*.docx')):
 try:check(p)
 except Exception as e:errors.append((str(p),repr(e)))
print('ERRORS',errors)
(D/'validation.json').write_text(json.dumps({'files':len(list(Path('KHBD_Tin_học').rglob('*.docx'))),'errors':errors},ensure_ascii=False),encoding='utf8')
