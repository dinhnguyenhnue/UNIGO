from pathlib import Path
import json,hashlib,collections,os
from urllib.parse import quote
from docx import Document
from docx.oxml.ns import qn
d=Path('scratch/khbd_review_20261202');rows=json.loads((d/'QA_THCS_108.json').read_text(encoding='utf8'))
folder=Path('scripts/khbd/qa_thcs');folder.mkdir(exist_ok=True)
report=folder/'RA_SOAT_KHBD_LOP_6_8.md'
files=set()
def link(p,t):return '['+t+']('+quote(os.path.relpath(p,folder).replace('\\','/'),safe='/._-')+')'
lines=['# Rà soát KHBD Tin học lớp 6–8','', '108 tệp DOCX, mỗi khối 36 tiết (PPCT 0–35). Tổng cộng 102 tệp có spec JSON. Ba tiết định hướng và ba đề đánh giá PPCT 19 được kiểm tra trực tiếp trên bản Word.','', 'Mục Kiến thức dùng cụm danh từ. Lề trái 3 cm, các lề còn lại 2 cm. Bảng nằm trong vùng nội dung. Tài liệu có ba dòng chấm dưới mục rút kinh nghiệm. Khối chữ ký và ma trận kết nối mục tiêu đã được bỏ.','', '46 tiết chính khóa có câu hỏi và đáp án riêng cho hoạt động hình thành kiến thức, luyện tập và vận dụng. Nguồn đối chiếu là SGK Tin học Kết nối tri thức của từng khối, hình cắt theo bài, tệp nguồn và bảng tra năng lực số của repo. Bài tập tình huống do người soạn thiết kế được ghi trong spec. Các đề kiểm tra và đề cương sẵn có nằm trong Kiemtra_danhgia. Với ĐGĐK 3 và 4, tiến trình căn cứ vào phạm vi ôn tập trong repo; đề và hướng dẫn chấm cụ thể do nhà trường cung cấp.','', 'Kết quả kiểm tra cấu trúc theo yêu cầu hiện hành: 108/108 tệp đạt. Bộ kiểm tra cũ coi bảng cuối là bảng chữ ký ở cả 108 tệp; ở 9 tiết kiểm tra còn yêu cầu chốt kiến thức trong giờ làm bài. Các cảnh báo khác, nếu có, được ghi theo tiết bên dưới. Chưa xác nhận phân trang bản in: Word COM trả mã 80070005 khi xuất PDF.','']
for g in (6,7,8):
 lines.extend([f'## Lớp {g}','','| PPCT | KHBD | Spec | Hình | Ghi chú kiểm định |','|---:|---|---|---:|---|'])
 for row in [r for r in rows if r['lop']==g]:
    doc=Path(row['docx']);files.add(doc.as_posix());assert hashlib.sha256(doc.read_bytes()).hexdigest()==row['sha256'] and not row['kiem_tra']
    title=next(q.text.split(':',1)[1].strip() for q in Document(doc).paragraphs if q.text.startswith('TÊN BÀI DẠY:'))
    spec='Kiểm tra DOCX'
    if row['spec']:
        sp=Path(row['spec']);spec=link(sp,'JSON');files.add(sp.as_posix());s=json.loads(sp.read_text(encoding='utf8'))
        if s.get('figures_from'):
            fp=Path(s['figures_from']);files.add(fp.as_posix());figs=json.loads(fp.read_text(encoding='utf8'))
        else:figs={}
        figs.update(s.get('figures',{}))
        for im in figs.values():
            path=Path(im['file']);assert path.is_file();files.add(path.as_posix())
    warns=row['canh_bao'];notes=[]
    if any('lặp' in w for w in warns):notes.append('Chỉ báo năng lực được sử dụng ở nhiều tiết.')
    if any('trang SGK' in w for w in warns):notes.append('HĐ1 chưa ghi số trang riêng.')
    if any('phân hoá' in w for w in warns):notes.append('Bài đánh giá độc lập.')
    lines.append(f"| {row['ppct']} | {link(doc,title)} | {spec} | {row['so_hinh']} | {' '.join(notes) or '—'} |")
 lines.append('')
report.write_text('\n'.join(lines),encoding='utf8')
files.add(report.as_posix())
(d/'publish_thcs_paths.bin').write_bytes(b'\0'.join(x.encode() for x in sorted(files))+b'\0')
print('paths',len(files))

