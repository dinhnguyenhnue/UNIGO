from batch_finalize import *
from PIL import Image
from io import BytesIO
import csv
def audit():
 records=[];allerrors=Counter()
 for g in (6,7,8):
  pool={str(p):json.loads(p.read_text(encoding='utf8')) for p in Path(f'scripts/khbd/specs/lop{g}').glob('*.json')};byname={Path(z['output']).name:(f,z) for f,z in pool.items()}
  for p in sorted(Path(f'KHBD_Tin_học/Lớp_{g}').glob('Tuần*/*.docx')):
   n=int(re.search(r'_Tiet(\d+)_',p.name)[1]);d=Document(p);body=extract(d.element.body);kn=[plain(x) for x in knowledge(d)]
   f,z=byname.get(p.name,('',{}));errors=[];warn=[];legacy=[];kind=z.get('kind','special')
   ck=lambda ok,msg:None if ok else errors.append(msg)
   with ZipFile(p) as pack:ck(pack.testzip() is None,'DOCX hỏng')
   ck(not re.search('DUYỆT CỦA BGH|Ma trận kết nối|chờ crosswalk|pending_NLS|chưa gán mã',body,re.I),'Nội dung cũ')
   ck(all(abs(getattr(d.sections[0],k).cm-cm)<.015 for k,cm in [('left_margin',3),('right_margin',2),('top_margin',2),('bottom_margin',2)]),'Lề trang')
   ck(all('dot' in q._p.xml or '...' in q.text for q in d.paragraphs[-3:]),'Rút kinh nghiệm')
   ck(all(not re.match(r'^(Giải thích|Nêu|Chỉ ra|Nhận biết|Làm|Biết|Hiểu|Phân biệt|Đánh giá|Tạo |Dùng |Nhập |Áp dụng|Tìm kiếm|Kiểm tra|Đọc |Mã hoá|Mã hóa|Thực hiện|Sử dụng|Trình bày|Vận dụng)',x,re.I) for x in kn),'Kiến thức bắt đầu bằng động từ')
   ck('Tiết theo PPCT: '+str(n) in body or 'PPCT: '+str(n) in body,'PPCT')
   avail=d.sections[0].page_width.twips-d.sections[0].left_margin.twips-d.sections[0].right_margin.twips
   for t in d.tables:ck(sum(c.width.twips for c in t.columns)<=avail+4,'Bảng vượt lề')
   for b in d.element.body.xpath('.//a:blip'):
    with Image.open(BytesIO(d.part.related_parts[b.get(qn('r:embed'))].blob)) as img:img.verify()
   e,w,num=check.check_docx(p,'THCS',kind);legacy+=e
   for err in e:
    if err!='bảng chữ ký phải không viền':errors.append(err)
   if z:
    ck(z['knowledge']==kn,'Spec và DOCX khác Kiến thức')
    _,e,w=check.check_spec(f,pool);legacy+=e;warn+=w
    for msg in e:
     if kind!='kiem_tra' or 'Chốt kiến thức' not in msg:errors.append(msg)
    ck(sum(x['minutes'] for x in z['activities'])==45 and len(z['activities'])==4,'Thời lượng hoặc số hoạt động')
    if z.get('batch_version'):
     ck(all(len(a['steps'])==4 for a in z['activities']),'Thiếu bước')
     ck(exercises[g,n][-1] in body,'Đáp án khác spec')
     ck(advanced[g,n][1] in body,'Đáp án vận dụng khác spec')
     goal,pr=goals[g,n];ck(goal in body and pr in body,'Thiếu mục tiêu hoặc sản phẩm cụ thể')
     ck(num>=1,'Thiếu hình ở tiết nội dung')
   records.append(dict(lop=g,ppct=n,docx=p.as_posix(),spec=f,so_hinh=num,kien_thuc=kn,kiem_tra=errors,check_khbd=legacy,canh_bao=warn,sha256=hashlib.sha256(p.read_bytes()).hexdigest()));allerrors.update(errors)
 (D/'QA_THCS_108.json').write_text(json.dumps(records,ensure_ascii=False,indent=1),encoding='utf8')
 print('count',len(records),'specs',sum(bool(row['spec']) for row in records),'pictures',sum(row['so_hinh'] for row in records),'errors',allerrors)
 print([(r['lop'],r['ppct'],r['kiem_tra']) for r in records if r['kiem_tra']][:20])
 print('legacy',Counter(m for r in records for m in r['check_khbd']))
if __name__=='__main__':audit()

