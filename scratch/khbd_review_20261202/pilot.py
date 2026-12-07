import json, sys, copy, os
from pathlib import Path
from PIL import Image
from docx import Document
from docx.shared import Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
sys.path.insert(0,str(Path('scripts/khbd').resolve()))
import render_khbd as r
root=Path.cwd()
scratch=Path('scratch/khbd_review_20261202')
data=json.loads((scratch/'pilot_content.json').read_text(encoding='utf-8-sig'))
specdir=Path('scripts/khbd/specs/lop6')
targets=sorted(Path('KHBD_Tin_học/Lớp_6/Tuần_06').glob('KHBD*Bai_3*.docx'))
assert len(targets)==2
figdir=Path('KHBD_Tin_học/Lớp_6/_hinh_SGK/Bai_03')
figdir.mkdir(exist_ok=True,parents=True)
def figure(name,page,box,caption):
    path=figdir/(name+'.png')
    Image.open(scratch/f'full6_{page}.jpg').crop(box).save(path)
    return dict(file=path.as_posix(),caption=caption)
figs=[{'A':figure('h1_4',14,(157,773,945,1050),'Hình 1.4. Mã hoá chữ A theo từng hàng (SGK Tin học 6, tr. 14).')},
{'disk':figure('h1_7',16,(200,582,521,765),'Hình 1.7. Dung lượng ổ đĩa (SGK Tin học 6, tr. 16).'),'files':figure('h1_8',16,(570,582,898,765),'Hình 1.8. Kích thước tệp ảnh (SGK Tin học 6, tr. 16).')}]
names=['Chuyển giao nhiệm vụ','Thực hiện nhiệm vụ','Báo cáo, thảo luận','Kết luận, nhận định']
for idx,(z,target) in enumerate(zip(data,targets)):
    n=idx+1
    s=dict(grade=6,kind='bai_hoc',classes=['6A1'],teach_dates={'6A1':'11/09/2026'},teach_date='11/09/2026',prep_date='05/09/2026',subject='Tin học',topic='Chủ đề 1. Máy tính và cộng đồng',lesson_no='3',lesson_title='Thông tin trong máy tính',tiet_in_lesson=n,tiet_total=2,ppct=5+idx,week=6,duration=45,sgk_pages=z['pages'],output=target.as_posix(),figures=figs[idx],knowledge=z['knowledge'],yccd=z['knowledge'])
    s['nl_dac_thu']=[dict(code=k,text=t,acts=a) for k,t,a in zip(['NLa','NLc'],z['nl'],[[3,4],[2,3]] if not idx else [[2],[3,4]])]
    s['nls']=[dict(code=['3.1','1.1'][idx],desc=idx,text=z['nls'],acts=[[3,4],[2]][idx])]
    s['nl_chung']=[dict(name=k,text=t,acts=a) for k,t,a in zip(['Tự chủ và tự học','Giao tiếp và hợp tác','Giải quyết vấn đề và sáng tạo'],z['common'],[[2],[3,4],[4]] if not idx else [[3],[2],[4]])]
    s['pham_chat']=[dict(name=k,text=t,acts=a) for k,t,a in zip(['Trung thực','Trách nhiệm'],z['qualities'],[[3],[3,4]] if not idx else [[2],[3,4]])]
    s['equipment']=dict(gv=['Máy chiếu và máy tính cho từng cặp học sinh, có '+['phần mềm bảng tính.','trình quản lí tệp.'][idx]],hs=[z['materials']])
    s['activities']=[]
    for j,(mt,nd,sp,b1,b2,b3,b4,kq,dg) in enumerate(z['acts']):
        steps=[dict(name=f'Bước {k}. {name}',lines=[v]) for k,(name,v) in enumerate(zip(names,[b1,b2,b3,b4]),1)]
        if j==1: steps[1]['lines'].append({'fig':['A','files'][idx]})
        if idx and j==0: steps[0]['lines'].append({'fig':'disk'})
        s['activities'].append(dict(minutes=[5,15,15,10][j],muc_tieu=mt,noi_dung=nd,san_pham=sp,danh_gia=dg,steps=steps,ket_qua=kq.split('|')))
    spec=specdir/f'L6_B03_T{n}.json'
    spec.write_text(json.dumps(s,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    old=Document(target)
    assert 'RÚT KINH NGHIỆM' in old.paragraphs[-4].text.upper()
    temp=scratch/f'pilot{n}.docx'
    d=Document(r.render(str(spec),str(temp)))
    def drop(el): el.getparent().remove(el)
    drop(d.tables[-1]._tbl)
    for p in d.paragraphs[-2:]: drop(p._p)
    for p in old.paragraphs[-3:]: d._element.body.sectPr.addprevious(copy.deepcopy(p._p))
    sec=d.sections[0]
    for key in ['left_margin','right_margin','top_margin','bottom_margin','page_width','page_height','header_distance','footer_distance']:
        setattr(sec,key,getattr(old.sections[0],key))
    for j,t in enumerate(d.tables):
        r.widths(t,[8.4,7.6] if j==0 else [8.8,7.2])
        t.autofit=False
        if j:
            t.rows[0]._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
            for cell in t.rows[1].cells:
                for p in cell.paragraphs:
                    if p.alignment!=WD_ALIGN_PARAGRAPH.CENTER:
                        p.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
                    if p.text.startswith('Bước '): p.paragraph_format.keep_with_next=True
    for pic in d.inline_shapes:
        width=Cm(7.6 if not idx else 6.6)
        ratio=width/pic.width
        pic.height=int(pic.height*ratio)
        pic.width=width
    for p in d.paragraphs:
        if p.text.startswith(('1. Hoạt động','2. Hoạt động','3. Hoạt động','4. Hoạt động','d) Tổ chức','RÚT KINH NGHIỆM')):p.paragraph_format.keep_with_next=True
    d.save(temp)
    d=Document(temp)
    assert len(d.tables)==5 and len(d.inline_shapes)==len(figs[idx]) and all(abs(getattr(d.sections[0],k).cm-v)<0.02 for k,v in [('left_margin',3),('right_margin',2),('top_margin',2),('bottom_margin',2)])
    assert [p._p.xml for p in d.paragraphs[-3:]]==[p._p.xml for p in old.paragraphs[-3:]] or [p.text for p in d.paragraphs[-3:]]==[p.text for p in old.paragraphs[-3:]]
    os.replace(temp,target)
    print(target)

