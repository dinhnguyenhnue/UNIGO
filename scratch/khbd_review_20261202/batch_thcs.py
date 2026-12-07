import json,re,sys,os,hashlib
from pathlib import Path
from tempfile import NamedTemporaryFile
from zipfile import ZipFile
from collections import Counter
from docx import Document
from docx.shared import Pt,Twips
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
sys.path.insert(0,str(Path('scripts/khbd').resolve()))
import render_khbd as r
D=Path(__file__).parent
def load_rows(name):
    rows=[x.split('|') for x in (D/f'batch_{name}.txt').read_text(encoding='utf-8-sig').splitlines() if x.strip()]
    return {(int(g),int(n)):vals for g,n,*vals in rows}
kg=load_rows('kg'); exercises=load_rows('ex')
def spelling(x):
    return x[:1].upper()+x[1:]
def nominal(x):
    if x.startswith('Hệ thống hóa kiến thức về '):return 'Các kiến thức trọng tâm về '+x[24:].lstrip()
    if x.startswith('Tìm kiếm:'):return x.replace('Tìm kiếm:', 'Công cụ tìm kiếm:',1)
    if x.startswith('Thay thế:'):return x.replace('Thay thế:', 'Công cụ thay thế:',1)
    if x.startswith('Tổng hợp sản phẩm:'):return x.replace('Tổng hợp sản phẩm:', 'Quy trình tổng hợp sản phẩm:',1)
    if x.startswith(('Tạo ','Lưu ','In văn bản','Căn giữa','Nhập dữ liệu','Gộp ô','Chèn ','Tập hợp nội dung','Bổ sung,','Xem lại','Sao chép','Kẻ đường','Biên tập','Biểu diễn','Chỉnh sửa','Định dạng trang','Định dạng cột','Định dạng hình','Định dạng thống nhất')):
        return 'Cách '+x[0].lower()+x[1:]
    return x
def settext(p,t):
    p.clear()
    r.write(p,t,size=13)
    p.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
def put(cell,t):
    p=cell.add_paragraph();r.fmt(p);r.write(p,t,size=13);return p
def plain(p):return p.text.lstrip(' -•').strip()
def extract(p):return ''.join(p.xpath('.//w:t/text()'))
def knowledge(d):
    ps=d.paragraphs
    a=next(i for i,p in enumerate(ps) if re.match(r'^1\.\s*Kiến thức',p.text.strip(),re.I));b=next(i for i,p in enumerate(ps[a+1:],a+1) if re.match(r'^2\.\s*Năng lực',p.text.strip(),re.I))
    return [p for p in ps[a+1:b] if plain(p)]
def following(ps,prefix):
    i=next(i for i,p in enumerate(ps) if p.text.startswith(prefix))
    return ps[i+1]
def remove(p):p._element.getparent().remove(p._element)
def markup_text(x):return x.replace('**','').replace('*','')
def batch():
    ck=D/'batch_thcs_checkpoint.json'
    records=json.loads(ck.read_text(encoding='utf8')) if ck.exists() else []
    done={row['file'] for row in records}
    for g in (6,7,8):
        specs={}
        for sp in Path(f'scripts/khbd/specs/lop{g}').glob('*.json'):
            s=json.loads(sp.read_text(encoding='utf8'));specs[Path(s['output']).name]=(sp,s)
        for target in sorted(Path(f'KHBD_Tin_học/Lớp_{g}').glob('Tuần*/*.docx')):
            if str(target) in done:continue
            n=int(re.search(r'_Tiet(\d+)_',target.name)[1]);key=(g,n);doc=Document(target);ps=doc.paragraphs
            old=knowledge(doc);before=[plain(p) for p in old]
            after=kg.get(key,[nominal(x) for x in before])
            if n in (9,18):after=[re.sub('^Hệ thống hóa kiến thức về ', 'Các kiến thức trọng tâm về ', x) for x in before]
            assert len(old)==len(after),(key,before,after)
            dirty=False
            for p,oldval,v in zip(old,before,after):
                if oldval!=v:
                    settext(p,'- '+v);dirty=True
            if target.name in specs:
                sp,s=specs[target.name]
                if s['knowledge']!=after:
                    s['knowledge']=after
                    sp.write_text(json.dumps(s,ensure_ascii=False,indent=2)+'\n',encoding='utf8')
            if key in exercises:
                c,desc,prompt,answer=exercises[key]
                obs=prompt.split('?')[0].rstrip('.')
                if not any(p.text.startswith('2.2.') for p in ps):
                    anchor=next(p for p in ps if 'Chưa gán mã' in p.text)
                    for p in ps:
                        if p.text.startswith('- Miền '):remove(p)
                    r.write(anchor.insert_paragraph_before(),'2.2. Năng lực số:',bold=True)
                    general=next(p for p in ps if p.text.startswith('- Tự chủ'))
                    r.write(general.insert_paragraph_before(),'2.3. Năng lực chung:',bold=True)
                    nls=anchor
                else:nls=following(ps,'2.2.')
                nls_item={'code':c,'desc':int(desc),'acts':[3],'text':obs}
                original=nls.text
                msg=r.nls_line(nls_item,g)
                settext(nls,msg.replace('*',''))
                for p in ps:
                    if p is not nls and p.text.startswith(('AI:','- AI:')) and ('không' in p.text.lower()):remove(p)
                if key==(8,2) and 'AI:' in original:
                    p=nls.insert_paragraph_before();settext(p,'Liên hệ AI: HS nêu ví dụ nhận dạng giọng nói khi tìm hiểu máy tính thế hệ thứ năm (HĐ2).')
                    nls._p.addnext(p._p)
                subject=following(ps,'2.1.')
                if 'NLa' not in subject.text and 'NLc' not in subject.text and not re.search(r'NL[bde]',subject.text):
                    content=re.sub(r'^(Biểu hiện năng lực Tin học|Tin học)\s*:\s*','',plain(subject),flags=re.I)
                    settext(subject,'- '+('NLa' if c in ('5.1','1.3') else 'NLc')+' – '+spelling(content))
                head=[i for i,p in enumerate(ps) if p.text.startswith('a)')][2]-1
                for p in ps[head+1:head+6]:
                    if p.text.startswith('a)'):settext(p,'a) Mục tiêu: '+obs.rstrip('.')+'.')
                    if p.text.startswith('b)'):settext(p,'b) Nội dung: '+prompt)
                    if p.text.startswith('c)'):settext(p,'c) Sản phẩm: '+('Bài thực hành và lời giải thích của học sinh.' if any(w in prompt for w in ['tệp','mở','trang','nhập','Tạo','bảng tính']) else 'Phiếu trả lời có căn cứ để đối chiếu.'))
                table=doc.tables[3]
                assert 'HOẠT ĐỘNG' in table.cell(0,0).text.upper(),(key,table.cell(0,0).text)
                l,rr=table.rows[1].cells
                def refresh(cell,items):
                    keep=[i for i,p in enumerate(cell.paragraphs) if p._p.xpath('.//w:drawing')]
                    preserve=set(keep+[i+1 for i in keep if i+1<len(cell.paragraphs) and cell.paragraphs[i+1].text.startswith(('Trích','Hình','Nguồn'))])
                    for i,p in enumerate(cell.paragraphs):
                        if i not in preserve:remove(p)
                    for t in items:put(cell,t)
                refresh(l,['Bước 1. GV giao nhiệm vụ. '+prompt,'Bước 2. HS thực hiện cá nhân, ghi kết quả và căn cứ đã dùng.','Bước 3. Hai HS đổi kết quả, chỉ ra chi tiết khớp hoặc khác và giải thích.','Bước 4. GV đối chiếu kết quả; HS sửa chi tiết còn sai và trình bày lại.'])
                refresh(rr,[answer,'Mức cơ bản: hoàn thành yêu cầu, đối chiếu được kết quả. Mức nâng cao: thay đổi một dữ kiện của nhiệm vụ và giải thích kết quả mới.'])
                # Remove process notes and identical objectives from the other activities.
                for i,p in enumerate(ps[:-1]):
                    if p.text.startswith('a)') and ps[i+1].text.startswith('b)') and p.text.partition(':')[2].strip()==ps[i+1].text.partition(':')[2].strip():
                        product=ps[i+2].text.partition(':')[2].strip()
                        if product:settext(p,'a) Mục tiêu: Hoàn thành và giải thích được '+product[:1].lower()+product[1:])
                dirty=True
            if dirty:
                with NamedTemporaryFile(dir=target.parent,suffix='.tmp',delete=False) as f:tmp=Path(f.name)
                try:
                    doc.save(tmp);v=Document(tmp)
                    assert [plain(x) for x in knowledge(v)]==after and len(v.inline_shapes)==len(doc.inline_shapes)
                    assert ZipFile(tmp).testzip() is None
                    os.replace(tmp,target)
                finally:tmp.unlink(missing_ok=True)
            v=Document(target);body=extract(v.element.body)
            assert [plain(x) for x in knowledge(v)]==after
            assert not re.search('DUYỆT CỦA BGH|Ma trận kết nối|pending_NLS_verification|chờ crosswalk|chưa gán mã',body,re.I),(key,'boilerplate')
            assert all(abs(getattr(v.sections[0],k).cm-cm)<0.015 for k,cm in [('left_margin',3),('right_margin',2),('top_margin',2),('bottom_margin',2)])
            assert len(v.paragraphs)>=4 and all('dot' in p._p.xml or '...' in p.text for p in v.paragraphs[-3:])
            records.append(dict(grade=g,ppct=n,file=str(target),knowledge=after,edited=dirty,exercise=key in exercises,figures=len(v.inline_shapes),sha256=hashlib.sha256(target.read_bytes()).hexdigest()))
            (D/'batch_thcs_checkpoint.json').write_text(json.dumps(records,ensure_ascii=False,indent=1),encoding='utf8')
    print(len(records),Counter(r['grade'] for r in records),sum(r['edited'] for r in records),sum(r['exercise'] for r in records))
if __name__=='__main__':batch()

