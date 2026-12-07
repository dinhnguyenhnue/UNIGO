from pathlib import Path
from zipfile import ZipFile
from tempfile import NamedTemporaryFile
from copy import copy
import json
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls,qn
from lxml import etree
fs=sorted(Path('KHBD_Tin_học').rglob('*.docx')); ok=[];err=[]
def txt(p):return ''.join(p.xpath('.//w:t/text()')).strip()
def rule():return parse_xml(('<w:p '+nsdecls('w')+'><w:pPr><w:keepNext w:val="0"/><w:keepLines/><w:pBdr><w:bottom w:val="dotted" w:sz="6" w:space="1" w:color="555555"/><w:between w:val="dotted" w:sz="6" w:space="1" w:color="555555"/></w:pBdr><w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="0" w:line="460" w:lineRule="exact"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="left"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="26"/></w:rPr><w:t xml:space="preserve"> </w:t></w:r></w:p>').encode('utf8'))
def process(p):
 with ZipFile(p) as z:d=parse_xml(z.read('word/document.xml'))
 labels=[q for q in d.body.p_lst if txt(q).upper().startswith(('RÚT KINH NGHIỆM','V. ĐIỀU CHỈNH'))]; assert labels,p
 q=labels[-1];after=list(q.itersiblings()); assert all(a.tag in (qn('w:p'),qn('w:sectPr')) for a in after)
 keep=q
 for a in after:
  if a.tag==qn('w:p'):
   if txt(a) or a.xpath('.//w:drawing'):keep=a
   else:d.body.remove(a)
 for a in [q,keep]:a.get_or_add_pPr().get_or_add_keepNext().val=True
 for i in range(3):
  a=rule();a.pPr.keepNext.val=i<2;keep.addnext(a);keep=a
 with NamedTemporaryFile(dir=p.parent,suffix='.tmp',delete=False) as f:tmp=Path(f.name)
 try:
  with ZipFile(p) as z,ZipFile(tmp,'w') as out:
   for info in z.infolist():out.writestr(copy(info),etree.tostring(d,encoding='UTF-8',xml_declaration=True,standalone=True) if info.filename=='word/document.xml' else z.read(info))
  with ZipFile(tmp) as z:
   assert z.testzip() is None; last=parse_xml(z.read('word/document.xml')).body.p_lst[-3:];assert all(a.xpath('w:pPr/w:pBdr/w:bottom[@w:val="dotted"]') and a.xpath('w:pPr/w:pBdr/w:between[@w:val="dotted"]') for a in last)
  tmp.replace(p)
 finally:tmp.unlink(missing_ok=True)
for p in fs:
 try:process(p);ok.append(str(p))
 except Exception as e:err.append([str(p),repr(e)])
out=Path('scratch/khbd_review_20261202/reflection_lines.json');out.write_text(json.dumps(dict(verified=ok,errors=err),ensure_ascii=False),encoding='utf8');print(len(ok),err)
