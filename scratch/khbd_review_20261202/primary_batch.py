import sys,json,re,os,hashlib
from pathlib import Path
from copy import deepcopy
from tempfile import NamedTemporaryFile
from zipfile import ZipFile
from docx import Document
from docx.shared import Pt,Twips
from docx.enum.text import WD_ALIGN_PARAGRAPH as A
from docx.oxml.ns import qn
sys.path.insert(0,str(Path('scripts/khbd').resolve()))
import render_khbd as r
D=Path('scratch/khbd_review_20261202')
def groups(key):
 out={}
 for line in (D/f'primary_{key}.txt').read_text(encoding='utf-8-sig').splitlines():
  if line.isdigit():g=int(line);out[g]=[]
  elif line.strip():out[g].append(line)
 return out
K=groups('knowledge');Q=groups('qa')
def replace(p,txt,bold=False):
 p.clear();run=p.add_run(txt);r.font(run,13,bold=bold);p.alignment=A.JUSTIFY
def insert(p,txt,bold=False):
 new=p.insert_paragraph_before();replace(new,txt,bold);new.paragraph_format.space_after=Pt(3);return new
def remove(p):p._p.getparent().remove(p._p)
def nominal(t):
 t=t.strip(' -+')
 if re.match(r'^(Mở |Tạo |Đổi tên |Xoá |Xóa |Nhập |Thêm |Lưu (?!ý)|Chèn |Điều chỉnh |Thay đổi |Trình chiếu:|Khám phá |Chọn |Chia |Sao chép |Di chuyển |Soạn |Thoát |Chạy |Chỉnh sửa |Đọc |Dùng )',t):return 'Cách '+t[:1].lower()+t[1:]
 return t
def setblock(ps,h,texts):
 i=ps.index(h);stop=next((j for j in range(i+1,len(ps)) if re.match(r'^\d+[.)]|^[IVX]+\.',ps[j].text)),len(ps))
 old=[p for p in ps[i+1:stop] if p.text.strip()]
 for i,t in enumerate(texts):
  if i<len(old):replace(old[i],'- '+t)
  else:insert(ps[stop],'- '+t)
 for p in old[len(texts):]:remove(p)
def keep_save(d,target):
 with NamedTemporaryFile(dir=target.parent,suffix='.tmp',delete=False) as f:tmp=Path(f.name)
 try:
  d.save(tmp);assert ZipFile(tmp).testzip() is None;v=Document(tmp);assert v.sections[0].left_margin and abs(v.sections[0].left_margin.cm-3)<.02
  assert all('dotted' in p._p.xml or '...' in p.text for p in v.paragraphs[-3:])
  os.replace(tmp,target)
 finally:tmp.unlink(missing_ok=True)
def lessons():
 ck=D/'QA_PRIMARY.json';records=json.loads(ck.read_text(encoding='utf8')) if ck.exists() else [];done={x['file'] for x in records}
 for g in range(1,6):
  pool={}
  for path in Path(f'scripts/khbd/specs/lop{g}').glob('*.json'):
   s=json.loads(path.read_text(encoding='utf8'));pool[Path(s['output']).name]=(path,s)
  for f in sorted(Path(f'KHBD_Tin_học/Lớp_{g}').rglob('*.docx')):
   if f.as_posix() in done:continue
   d=Document(f);ps=d.paragraphs; n=int(re.search(r'Tiet(\d+)',f.name)[1]);spec=pool.get(f.name);h=next((p for p in ps if re.match(r'^1\.\s*Kiến thức',p.text,re.I)),None)
   old_sha=hashlib.sha256(f.read_bytes()).hexdigest();fig=len(d.inline_shapes);dirty=False
   if spec:
    path,s=spec;items=[nominal(x) for x in s['knowledge']]
    if items!=s['knowledge']:s['knowledge']=items;path.write_text(json.dumps(s,indent=2,ensure_ascii=False)+'\n',encoding='utf8')
   elif n<len(K[g]):items=[K[g][n]]
   else:
    topics={3:{27:'Cây thư mục, bảo vệ thông tin cá nhân và các bước tạo bài trình chiếu.',33:'Thao tác chuột, thế giới tự nhiên và trình tự giải quyết công việc.'},4:{27:'Hiệu ứng chuyển trang, soạn thảo và chỉnh sửa văn bản.',33:'Môi trường Scratch, nhóm lệnh và các bước thử chương trình.'},5:{27:'Trình tự khối lệnh, cấu trúc tuần tự và cấu trúc lặp trong Scratch.',33:'Cấu trúc tuần tự, lặp, rẽ nhánh và vai trò của biến trong chương trình.'}}
    items=[topics[g][n]] if n in topics.get(g,{}) else None
   exam='Chủ đề / Nội dung' in ' '.join(t.cell(0,0).text for t in d.tables)
   if exam and h is not None:items=None
   if items:
    if h is None:
     anchor=next((p for p in ps if re.match(r'^1\.\s*Ph',p.text)),next(p for p in ps if p.text.startswith(('II.','2. Năng lực','1. Năng lực'))))
     insert(anchor,'Kiến thức',True)
     for v in items:insert(anchor,'- '+v)
     dirty=True
    else:
     i=ps.index(h);current=[]
     for p in ps[i+1:]:
      if re.match(r'^2\.',p.text):break
      if p.text.strip():current.append(p.text.strip(' -+'))
     if current!=items:setblock(ps,h,items);dirty=True
   if not spec and not exam:
    for i,p in enumerate(ps):
     if p.text.startswith('2.4.') and 'AI' in p.text and g>=3:
      for x in ps[i+1:]:
       if x.text.startswith('3.'):break
       remove(x)
      remove(p);dirty=True
    if g in (1,2) and n and len(d.tables)>1 and len(d.tables[1].rows)==9:
     prompt,ans=Q[g][n].split('|');table=d.tables[1];topic=items[0].rstrip('.')
     labels=['Mở đầu','Hình thành kiến thức','Luyện tập','Vận dụng'];times=[5,15,10,5]
     for j in range(4):
      row=table.rows[2*j+2]; head=table.rows[2*j+1].cells[0]
      cs=[head,*row.cells]
      vals=[[f'{j+1}. {labels[j]} ({times[j]} phút)'],[
       ['Bước 1. GV giới thiệu tình huống: '+prompt,'Bước 2. HS dự đoán kết quả trước khi thử.','Bước 3. Hai HS trình bày cách nghĩ.','Bước 4. GV ghi lại hai ý kiến để đối chiếu ở hoạt động tiếp theo.'],
       ['Bước 1. GV giao câu hỏi: '+prompt,'Bước 2. HS quan sát mẫu hoặc dùng thẻ để thử từng bước.','Bước 3. Một bạn trình bày, một bạn chỉ chi tiết làm căn cứ.','Bước 4. GV đối chiếu và chốt: '+ans],
       ['Bước 1. GV yêu cầu HS thực hiện độc lập: '+prompt,'Bước 2. HS làm trên máy hoặc với bộ thẻ, sau đó đối chiếu theo cặp.','Bước 3. Bạn quan sát chỉ ra bước hoặc chi tiết cần sửa.','Bước 4. HS thực hiện lại; GV ghi nhận kết quả theo tiêu chí bên cạnh.'],
       ['Bước 1. GV thay đổi một chi tiết của ví dụ vừa làm và yêu cầu HS dự đoán.','Bước 2. HS chọn cách xử lí, thử lại bằng vật mẫu, thẻ hoặc máy tính.','Bước 3. HS giải thích kết quả nào đã thay đổi.','Bước 4. GV xác nhận quy tắc còn áp dụng được trong tình huống mới.']][j],
       [['Dự đoán ban đầu của học sinh về tình huống: '+prompt],['Chốt kiến thức: '+ans],['Mức cơ bản: '+ans,'Mức nâng cao: HS tự phát hiện và giải thích một trường hợp làm sai.'],['Căn cứ đối chiếu trong tình huống mới: '+ans]][j]]
      for cell,lines in zip(cs,vals):
       for pp in list(cell.paragraphs):
        if not pp._p.xpath('.//w:drawing'):remove(pp)
       for k,txt in enumerate(lines):replace(cell.add_paragraph(),txt,bold=(cell is head))
     dirty=True
     for p in d.paragraphs:
      if 'SGK Tin học' in p.text and p.text.startswith('2. Học sinh'):replace(p,'2. Học sinh: máy tính thực hành theo cặp, thẻ học tập và vở ghi.')
    if g==4 and n==2:
     wrong='EM CÓ THỂ LÀM GÌ VỚI MÁY TÍNH?';correct='PHẦN CỨNG VÀ PHẦN MỀM MÁY TÍNH'
     for e in d.element.body.xpath('.//w:t'):
      if wrong.lower() in (e.text or '').lower():e.text=re.sub(re.escape(wrong),correct,e.text,flags=re.I)
     for i,p in enumerate(d.paragraphs):
      if p.text.startswith('+'):replace(p,'+ '+['Phân biệt phần cứng và phần mềm qua ví dụ chụp ảnh.','Giải thích cách camera và ứng dụng máy ảnh phối hợp.','Nêu một việc bảo vệ phần cứng và phần mềm.'][sum(x.text.startswith('+') for x in d.paragraphs[:i])%3])
     dirty=True
    if g>=3 and not exam and len(d.tables)>=5:
     # Keep concrete classroom procedures and figures. Align generic activity descriptions to their own table.
     heads=[p for p in d.paragraphs if p.text.startswith('Hoạt động ')]
     for j,(heading,tab) in enumerate(zip(heads,d.tables[1:5])):
      if len(tab.rows)!=2 or len(tab.columns)!=2:continue
      left=tab.cell(1,0);right=tab.cell(1,1)
      step=next((p.text.split(':',1)[1].strip() for p in left.paragraphs if re.match(r'Bước 1[^:]*:',p.text,re.I) and ':' in p.text and len(p.text.split(':',1)[1].strip())>16),'')
      prod=next((p.text.strip(' -*') for p in right.paragraphs if len(p.text.strip())>14 and not p.text.startswith(('*','#','Tiêu chí','Minh chứng'))),'')
      pos=d.paragraphs; start=next(i for i,x in enumerate(pos) if x._p is heading._p)
      if not step or not prod:continue
      for p in pos[start+1:start+5]:
       if p.text.startswith('b)') and any(w in p.text for w in ('Các hoạt động Khám phá','Hệ thống câu hỏi','Tình huống mở đầu và câu hỏi','Nhiệm vụ vận dụng')):replace(p,'b) Nội dung: '+step);dirty=True
       if p.text.startswith('c)') and any(w in p.text for w in ('thực tiễn','thực tế','kênh hình','phân hóa','phát biểu chốt Hộp','đáp án bài tập','Đáp án bài tập')):replace(p,'c) Sản phẩm: '+prod);dirty=True
   if dirty:keep_save(d,f)
   records.append(dict(file=f.as_posix(),grade=g,ppct=n,changed=dirty,figures=fig,spec=spec[0].as_posix() if spec else None,sha256=hashlib.sha256(f.read_bytes()).hexdigest()))
   (D/'QA_PRIMARY.json').write_text(json.dumps(records,indent=1,ensure_ascii=False),encoding='utf8')
 print('DONE',len(records),sum(r['changed'] for r in records))
if __name__=='__main__':lessons()

