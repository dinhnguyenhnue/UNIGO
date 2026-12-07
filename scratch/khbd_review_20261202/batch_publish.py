from batch_thcs import *
from copy import deepcopy
from docx.oxml import OxmlElement
from docx.shared import Cm
from docx.enum.table import WD_TABLE_ALIGNMENT
import check_khbd as check
def grouped(file):
    out={}; ns=[1,2,3,4,5,6,7,8,11,12,13,14,15,16,17,20]
    for line in (D/f'batch_{file}.txt').read_text(encoding='utf-8-sig').splitlines():
        if line.isdigit():g=int(line);i=0
        elif line.strip():out[g,ns[i]]=line.split('|');i+=1
    return out
goals=grouped('goals'); advanced=grouped('advanced')
picks={6:[0,2,0,1,0,1,1,2,1,0,0,2,1,2,2,3],7:[0,3,0,3,1,3,1,2,0,1,1,3,0,2,0,1],8:[0,2,0,1,0,1,0,0,1,0,1,0,1,0,1,1]}
nums=[1,2,3,4,5,6,7,8,11,12,13,14,15,16,17,20]
page8={1:'5–7',2:'7–9',3:'10–11',4:'12–13',5:'14–15',6:'16–17',7:'18–20',8:'21–23',11:'23–26',12:'27–30',13:'30–32',14:'33–35',15:'35–37',16:'38–40',17:'40–42',20:'43–45'}
def pages(g,n,d):
    if g==8:
        nums0=re.findall(r'(?:tr\.|trang)\s*(\d+)[–-](\d+)',extract(d.element.body),re.I)
        return '–'.join(nums0[0]) if nums0 else page8[n]
    hits=re.findall(r'Trích SGK Tin học \d, trang (\d+)',extract(d.element.body))
    if hits:return '–'.join(dict.fromkeys(hits))
    return '39–43'
def para_text(x):
    return x.strip().strip('- ').replace('thay vì dùng lại tình huống thời tiết ở tiết khác','qua sơ đồ bốn hoạt động').replace('`','')
def get_acts(d):
    out=[{} for _ in range(4)];i=-1
    for p in d.paragraphs:
        t=p.text.strip()
        if t.startswith('a)'):i+=1
        if not 0<=i<=3:continue
        for tag,key in [('a)','m'),('b)','b'),('c)','c')]:
            if t.startswith(tag) and key not in out[i]:out[i][key]=para_text(t.partition(':')[2])
    return out
def looks_generic(x):
    return any(k in x.lower() for k in ('hào hứng','tâm thế','ý tưởng giải pháp','các khái niệm, quy tắc và thao tác cốt lõi','tình huống thực tế/hình ảnh','phiếu học tập cá nhân/nhóm đã hoàn thành','ý tưởng ban đầu','tạo hứng thú'))
def save_figure(d,target,g,no,part,imgs):
    fdir=Path(f'KHBD_Tin_học/Lớp_{g}/_hinh_SGK')/f'Bai_{no}'
    fdir.mkdir(parents=True,exist_ok=True)
    refs=[]
    for b in d.element.body.xpath('.//a:blip'):
        img=d.part.related_parts[b.get(qn('r:embed'))]
        digest=hashlib.sha256(img.blob).hexdigest()
        if digest in imgs:continue
        if (g,no) in ((6,'01'),(7,'02')) and part==2 and refs:continue
        pp=b.xpath('ancestor::w:p')[0];nxt=pp.getnext()
        cap=extract(nxt).strip() if nxt is not None else ''
        if not cap.startswith(('Hình','Trích','Nguồn')) or len(cap)>180:cap=''
        imgpath=fdir/f't{part}_{digest[:12]}{Path(str(img.partname)).suffix}'
        if not imgpath.exists():imgpath.write_bytes(img.blob)
        imgs[digest]=dict(file=imgpath.as_posix(),caption=cap)
        refs.append(digest)
    return refs
def steps(lines):return [dict(name=f'Bước {i}. {k}',lines=[x] if isinstance(x,str) else x) for i,(k,x) in enumerate(zip(['Chuyển giao nhiệm vụ','Thực hiện nhiệm vụ','Báo cáo, thảo luận','Kết luận, nhận định'],lines),1)]
def activity(time,mt,nd,sp,ev,st,ans):return dict(minutes=time,muc_tieu=mt,noi_dung=nd,san_pham=sp,danh_gia=ev,steps=steps(st),ket_qua=ans)
def clean(n):return n.rstrip('.?!')
def lower(n):return n[0].lower()+n[1:]
def normalized_render(sp,s,old,target):
    temp=D/'batch_preview.docx'; d=Document(r.render(str(sp),str(temp)))
    def drop(el):el.getparent().remove(el)
    drop(d.tables[-1]._tbl)
    for p in d.paragraphs[-2:]:drop(p._p)
    for p in old.paragraphs[-3:]:d.element.body.sectPr.addprevious(deepcopy(p._p))
    sec=d.sections[0]
    for k in ['left_margin','right_margin','top_margin','bottom_margin','header_distance','footer_distance','page_width','page_height']:setattr(sec,k,getattr(old.sections[0],k))
    width=sec.page_width.twips-sec.left_margin.twips-sec.right_margin.twips
    for j,t in enumerate(d.tables):
        t.alignment=WD_TABLE_ALIGNMENT.LEFT;t.autofit=False
        w1=round(width*(.55 if j else .53));ww=[w1,width-w1]
        for col,v in zip(t.columns,ww):col.width=Twips(v)
        pref=t._tbl.tblPr.find(qn('w:tblW'));pref.set(qn('w:type'),'dxa');pref.set(qn('w:w'),str(width))
        for row in t.rows:
            for cell,v in zip(row.cells,ww):cell.width=Twips(v)
        if j:
            t.rows[0]._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
            for c in t.rows[1].cells:
                for p in c.paragraphs:
                    if p.alignment!=WD_ALIGN_PARAGRAPH.CENTER:p.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
                    if p.text.startswith('Bước '):p.paragraph_format.keep_with_next=True
    for i,a in enumerate(s['activities'],1):
        if 'title' in a:
            h=next(p for p in d.paragraphs if p.text.startswith(f'{i}. Hoạt động {i}.'))
            h.clear();r.write(h,f"{i}. {a['title']} ({a['minutes']} phút)",bold=True)
    for p in d.paragraphs:
        if p.text.startswith(('1. Hoạt động','2. Hoạt động','3. Hoạt động','4. Hoạt động','d) Tổ chức','RÚT KINH NGHIỆM')):p.paragraph_format.keep_with_next=True
        if re.match(r'^[a-e]\)',p.text):
            p.paragraph_format.left_indent=Cm(.5);p.paragraph_format.first_line_indent=Twips(0)
    d.save(temp);v=Document(temp);assert len(v.tables)==5 and len(v.inline_shapes)==len(s['figures'])
    a,b,c=check.check_docx(temp,'THCS',s['kind'])
    assert a==['bảng chữ ký phải không viền'] and not b,(sp,a,b)
    assert [plain(x) for x in knowledge(v)]==s['knowledge']
    os.replace(temp,target)
def run():
    report=[]
    for (g,n),(code,idx,task,answer) in exercises.items():
        target=next(Path(f'KHBD_Tin_học/Lớp_{g}').rglob(f'*Tiet{n:02d}_*.docx'))
        d=Document(target); no=re.search(r'_Bai_(\d+[ab]?)_',target.name)[1];no=no.zfill(2) if no.isdigit() else '0'+no
        term=re.search(r'_Tiet_([12])',target.name);part=int(term[1]) if term else 1
        sp=Path(f'scripts/khbd/specs/lop{g}/L{g}_B{no}_T{part}.json')
        if sp.exists() and json.loads(sp.read_text(encoding='utf8')).get('batch_version')==1:continue
        old=get_acts(d);imgs={};refs=save_figure(d,target,g,no,part,imgs)
        sgk=next(Path('SGK/SGK_json/thcs-full').glob(f'0{g}*'));book=json.loads(sgk.read_text(encoding='utf8'))
        lesson=next(x for x in book['lessons'] if x['metadata']['lesson_id'].endswith('BAI'+no.upper()))
        concepts=lesson['core_knowledge'];concept=concepts[min(len(concepts)-1,picks[g][nums.index(n)])]
        pg=pages(g,n,d);source=f'SGK Tin học {g}, tr. {pg}'
        title=lesson['metadata']['lesson_title']; mt,sp3=goals[g,n]; adv,key=advanced[g,n]
        for img in imgs.values():
            if not img['caption'] or 'minh họa trực quan' in img['caption']:img['caption']=f'{title} – học liệu dùng để đối chiếu trong hoạt động khám phá.'
        info=d.tables[0]; value=lambda i:info.cell(i,1).text.split(':',1)[1].strip()
        cl=value(2);date=value(1);know=[plain(p) for p in knowledge(d)]
        s=dict(grade=g,kind='bai_hoc',classes=[cl],teach_dates={cl:date},teach_date=date,prep_date=value(0),subject='Tin học',topic=lesson['metadata']['topic'],lesson_no=no.lstrip('0'),lesson_title=title,tiet_in_lesson=part,tiet_total=2 if term else 1,ppct=n,week=int(target.parent.name[-2:]),duration=45,sgk_pages=pg,output=target.as_posix(),knowledge=know,yccd=[mt],figures=imgs,batch_version=1,sources=dict(sgk=sgk.as_posix(),lesson_id=lesson['metadata']['lesson_id'],exercise='Tình huống và đáp án do giáo viên thiết kế theo nội dung bài.'))
        cur=old[0];q=cur['b'];prod=cur['c']
        if looks_generic(q) or (g,n)==(7,20):q='Quan sát bốn khoản chi bằng nhau. Để tìm số tiền chi trung bình, có cần cộng từng khoản rồi chia bằng tay không?' if (g,n)==(7,20) else 'Quan sát ví dụ mở đầu của bài và chỉ ra chi tiết liên quan đến '+lower(know[0])
        if looks_generic(prod):prod='Dự đoán của học sinh kèm một lí do.'
        ib=old[1]['b'];ip=old[1]['c']
        if looks_generic(ib) or (g,n)==(7,20):ib='Đối chiếu SUM và AVERAGE trên cùng một vùng giá trị; sửa địa chỉ ô cuối của vùng rồi quan sát kết quả.'
        if looks_generic(ip):ip='Bảng đối chiếu chức năng, phạm vi tham chiếu và kết quả của hai hàm.'
        namesrc=concept['concept'];statement=concept['statement']
        if (g,n)==(8,2):statement='Năm thế hệ máy tính có những đặc trưng công nghệ khác nhau. Khi nói về thế hệ thứ năm, SGK đề cập đến khả năng xử lí tri thức và trí tuệ nhân tạo.'
        s['nl_dac_thu']=[dict(code='NLb' if code in ('2.5','3.3','4.2','4.3') else ('NLa' if code in ('5.1','1.3') else 'NLc'),text=clean(mt),acts=[3,4])]
        s['nls']=[dict(code=code,desc=int(idx),text=clean(mt)+'; minh chứng là '+lower(clean(sp3)),acts=[3])]
        s['nl_chung']=[dict(name='Tự chủ và tự học',text='Tự hoàn thiện và kiểm tra sản phẩm: '+clean(sp3),acts=[3]),dict(name='Giao tiếp và hợp tác',text='Trao đổi với bạn về tình huống “'+clean(adv)+'” và bảo vệ kết luận bằng dữ kiện',acts=[4])]
        s['pham_chat']=[dict(name='Trung thực',text='Ghi kết quả quan sát của bản thân khi thực hiện nhiệm vụ “'+clean(mt)+'”, đánh dấu chỗ đã sửa sau khi đối chiếu',acts=[3]),dict(name='Trách nhiệm',text='Kiểm tra đủ các chi tiết trước khi nộp sản phẩm: '+clean(sp3),acts=[3])]
        s['equipment']=dict(gv=['Máy tính giáo viên, máy chiếu và máy tính cho học sinh thực hành theo cặp.'],hs=[source+'. Hình trích theo bài, phiếu ghi kết quả và vở học sinh.'])
        steps2=['GV giao nhiệm vụ. '+ib,[{'fig':ref,'width_cm':7.4} for ref in refs]+['HS đối chiếu hình với nội dung đang học; ghi lại một chi tiết giúp giải thích kết quả.'],'Các cặp trình bày '+lower(ip),'GV đối chiếu câu trả lời với SGK và chốt ý chính.']
        s['activities']=[activity(5,'Xác định vấn đề cần giải thích từ tình huống mở đầu.',q+' ('+source+').',prod,'GV nghe lí do và ghi lại điểm HS còn phân vân.',[q,'HS ghi dự đoán trước khi trao đổi.','Hai HS so sánh căn cứ đã dùng.','GV liên hệ dự đoán với nội dung cần khám phá: '+clean(know[0])+'.'],[prod,'Căn cứ thảo luận: '+know[0]]),activity(17,'Giải thích được '+lower(clean(know[0]))+'.',ib+' ('+source+').',ip,'GV đối chiếu sản phẩm với dấu hiệu và quy tắc trong SGK.',steps2,[ip,'Chốt kiến thức: '+statement]),activity(15,mt,task+' (Vận dụng nội dung '+source+').',sp3,'Đối chiếu bài làm với đáp án và yêu cầu HS giải thích một quyết định.',[task,'Mức cơ bản: HS thực hiện nhiệm vụ, ghi kết quả và căn cứ.','Các cặp kiểm tra chéo sản phẩm. Mức nâng cao: dự đoán kết quả trong tình huống tiếp theo. '+adv,'GV đối chiếu kết quả; HS chỉ rõ điểm đã sửa nếu có.'],[answer]),activity(8,'Vận dụng quy tắc đã học để giải thích một trường hợp mới.',adv+' (Liên hệ '+source+').','Câu trả lời cá nhân có căn cứ cho trường hợp thay đổi.','Đạt khi kết luận phù hợp với tình huống và có căn cứ.',[adv,'HS suy nghĩ độc lập, đánh dấu dữ kiện thay đổi so với bài luyện tập.','Một HS trình bày; bạn khác kiểm tra bằng ví dụ hoặc thao tác.','GV xác nhận đáp án, yêu cầu HS ghi điều kiện để kết luận đúng.'],[key])]
        sp.write_text(json.dumps(s,indent=2,ensure_ascii=False)+'\n',encoding='utf8')
        try:normalized_render(sp,s,d,target)
        except:sp.unlink();raise
        report.append(str(target))
        print(g,n,flush=True)
    return report
if __name__=='__main__':run()

