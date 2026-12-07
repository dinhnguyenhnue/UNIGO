from batch_finalize import *
rev=load_rows('review')
focus={(6,10):'quy đổi dung lượng và giải bài toán lưu trữ',(7,10):'tạo cây thư mục, tạo tệp văn bản và sao chép tệp',(8,10):'tạo bảng điểm, lưu tệp bảng tính và tìm thông tin theo yêu cầu',(6,28):'biểu diễn quan hệ bằng sơ đồ tư duy và định dạng đoạn văn',(7,28):'hoàn thiện bảng tính và tổ chức nội dung trình chiếu theo cấp',(8,28):'sử dụng bản mẫu trình chiếu và mô tả thuật toán bằng sơ đồ khối',(6,34):'trình bày dữ liệu dạng bảng, tìm kiếm và thay thế, tổng hợp văn bản',(7,34):'định dạng bài trình chiếu và mô phỏng tìm kiếm tuần tự',(8,34):'giải thích thuật toán Scratch, theo dõi giá trị biểu thức và liên hệ nghề nghiệp'}
def run_special():
 for g in (6,7,8):
  for n in (9,10,18,28,34,35):
   target=next(Path(f'KHBD_Tin_học/Lớp_{g}').rglob(f'*Tiet{n:02d}_*.docx'));d=Document(target)
   is_exam=n in (10,28,34); sp=Path(f'scripts/khbd/specs/lop{g}')/f"L{g}_{ {9:'OT1',10:'DG1',18:'OT2',28:'DG3',34:'DG4',35:'TK'}[n]}.json"
   existing=json.loads(sp.read_text(encoding='utf8')) if sp.exists() else None
   if existing:assert existing.get('special_batch');continue
   info=d.tables[0];value=lambda i:info.cell(i,1).text.split(':',1)[1].strip()
   know=[plain(p) for p in knowledge(d)];title=next(p.text.split(':',1)[1].strip().capitalize() for p in d.paragraphs if p.text.startswith('TÊN BÀI DẠY:'))
   s=dict(grade=g,kind='kiem_tra' if is_exam else ('tong_ket' if n==35 else 'on_tap'),classes=[value(2)],teach_date=value(1),teach_dates={value(2):value(1)},prep_date=value(0),subject='Tin học',topic='',lesson_no='',lesson_title=title,tiet_total=1,tiet_in_lesson=1,ppct=n,week=int(target.parent.name[-2:]),duration=45,output=target.as_posix(),knowledge=know,figures={},special_batch=True)
   activity_list=[]
   if not is_exam:
    row=rev[g,n]; qs=row[::2];ans=row[1::2]
    if n==9:src=Path(f'Kiemtra_danhgia/De_on_tap_va_kiem_tra_DGDK1_Tin_hoc/De_on_tap_DGDK1_Tin_hoc_Lop_{g}.docx')
    elif n==18:src=Path(f'Kiemtra_danhgia/Cuoi_ki_1_Tin_hoc/De_cuong_on_tap_Cuoi_ki_1/De_cuong_on_tap_Cuoi_ki_1_Tin_hoc_Lop_{g}.docx')
    else:src=next(Path('SGK/SGK_json/thcs-full').glob(f'0{g}*'))
    assert src.exists();s['sources']=[src.as_posix()]; usage=src.stem
    s['equipment']=dict(gv=['Máy chiếu và máy tính có phần mềm phù hợp với sản phẩm của học sinh.'],hs=['Vở ghi, phiếu tự đối chiếu và '+('sản phẩm học tập đã lưu trong năm.' if n==35 else f'đề cương ôn tập Tin học {g} tương ứng với kì đánh giá.')])
    forms=['Câu trả lời mở đầu có căn cứ.','Phiếu đối chiếu giữa các khái niệm và ví dụ.','Bài làm đã kiểm tra và ghi chỗ cần sửa.','Lời giải thích cá nhân trong tình huống mới.']
    for i,(q,a) in enumerate(zip(qs,ans)):
     k=activity([5,15,17,8][i],['Xác định kiến thức cần dùng để giải thích tình huống.','Hệ thống hoá mối liên hệ giữa kiến thức và ví dụ.','Kiểm tra kết quả bằng dữ kiện hoặc thao tác thực tế.','Giải thích cách điều chỉnh trong tình huống thay đổi.'][i],q,forms[i],'Đối chiếu với kết quả dự kiến; yêu cầu HS nêu căn cứ.',[q,'Mức cơ bản: thực hiện nhiệm vụ và ghi kết quả.' if i==2 else 'HS tự ghi câu trả lời trước khi trao đổi.','Mức nâng cao: kiểm tra kết quả bằng cách thay một dữ kiện.' if i==2 else 'Hai HS đối chiếu căn cứ, thống nhất điểm còn khác nhau.','GV nhận xét dựa trên kết quả dự kiến; HS đánh dấu chỗ cần sửa.'],[('Chốt kiến thức: ' if i==1 else '')+a]);activity_list.append(k)
    outcome=qs[2]; pc='Ghi đúng kết quả cá nhân trước và sau khi tự kiểm tra trong nhiệm vụ: '+lower(qs[2])
    skill='5.4'; desc=0;manifest='Xác định một kĩ năng còn cần rèn sau nhiệm vụ: '+lower(qs[2])
    activity_list[2]['steps'][3]['lines'].append('HS ghi một kĩ năng còn cần rèn và minh chứng từ bài làm.')
   else:
    f=focus[g,n];exam={10:1,28:3,34:4}[n]
    if n==10:
     src=Path(f'Kiemtra_danhgia/De_on_tap_va_kiem_tra_DGDK1_Tin_hoc/De_kiem_tra_DGDK1_Tin_hoc_Lop_{g}.docx');assert src.exists()
     s['sources']=[src.as_posix()]; testdesc='Đề đánh giá định kì 1 của trường gồm 20 câu trắc nghiệm (5 điểm) và hai câu ở phần thực hành và bài tập (5 điểm).'
    else:
     src=Path(f'scripts/khbd/specs/lop{g}/L{g}_OT{exam}.json');assert src.exists();s['sources']=[src.as_posix()];testdesc=f'Phạm vi ôn tập của lần đánh giá {exam} gồm {f}. Giáo viên sử dụng đề và hướng dẫn chấm của kì kiểm tra.'
    s['equipment']=dict(gv=['Đề kiểm tra, hướng dẫn chấm, danh sách lớp và thiết bị theo yêu cầu của đề.'],hs=['Giấy làm bài, bút và máy tính khi đề yêu cầu thực hành.'])
    qs=['GV phát đề, hướng dẫn ghi thông tin và quy cách nộp bài.','HS đọc yêu cầu, xác định sản phẩm phải nộp và phân bổ thời gian.','HS làm bài cá nhân theo đề. Trọng tâm kiểm tra gồm '+f+'.','HS rà soát bài, kiểm tra thông tin nhận diện và nộp sản phẩm theo hướng dẫn.']
    ops=['Tiếp nhận đề và quy định','Đọc đề và chuẩn bị bài làm','Thực hiện bài kiểm tra','Rà soát và nộp bài'];pr=['Đề và giấy làm bài đúng lớp.','Danh mục các phần cần hoàn thành theo đề.','Bài làm cá nhân và tệp thực hành nếu đề yêu cầu.','Bài hoặc tệp đã nộp, có thể đối chiếu người nộp.']
    for i,(q,k) in enumerate(zip(qs,ops)):
     st=[q,['HS kiểm tra số trang và mã đề nếu có.','HS tự đọc đề, chỉ hỏi lại nếu có lỗi in hoặc thiếu dữ liệu.','HS thực hiện độc lập, lưu bài trong quá trình làm.','HS kiểm tra đủ phần trả lời, mở lại tệp đã lưu nếu có.'][i],['GV xác nhận cả lớp đã nhận đủ đề.','GV giải đáp về hình thức làm bài.','GV ghi nhận sự cố thiết bị và hỗ trợ theo quy định của buổi kiểm tra.','GV đối chiếu số bài thu với danh sách học sinh dự kiểm tra.'][i],['GV thông báo thời điểm bắt đầu và kết thúc.','HS bắt đầu làm bài sau hiệu lệnh.','HS kết thúc thao tác và chuyển sang kiểm tra việc nộp bài.','GV lưu bài và chấm theo hướng dẫn của đề đã sử dụng.'][i]]
     aa=activity([3,2,37,3][i],k+'.',q,pr[i],'GV kiểm tra việc thực hiện theo yêu cầu của đề và đối chiếu danh sách bài nộp.',st,[testdesc if i==1 else pr[i]])
     aa['title']=k;activity_list.append(aa)
    outcome='Hoàn thành độc lập nhiệm vụ '+f+' theo đề kiểm tra.';pc='Nộp đúng sản phẩm cá nhân trong phần '+f+'.';skill='5.4';desc=0;manifest='Tự xác định nội dung cần kiểm tra lại khi rà soát phần '+f+'.'
    activity_list[3]['steps'][1]['lines'].append('HS ghi riêng một kĩ năng cần rèn sau bài kiểm tra; nội dung tự nhận xét dùng để phản hồi sau tiết.')
   s['activities']=activity_list;s['yccd']=[outcome]
   s['nl_dac_thu']=[dict(code='NLc',text=outcome,acts=[3])]
   s['nls']=[dict(code=skill,desc=desc,text=manifest,acts=[4 if is_exam else 3])]
   s['nl_chung']=[dict(name='Tự chủ và tự học',text='Tự phân bổ thời gian cho nhiệm vụ '+lower(outcome),acts=[2,3])]
   s['pham_chat']=[dict(name='Trung thực',text=pc,acts=[3,4])]
   sp.write_text(json.dumps(s,ensure_ascii=False,indent=2)+'\n',encoding='utf8')
   try:normalized_render(sp,s,d,target)
   except:sp.unlink();raise
   print(g,n)
if __name__=='__main__':run_special()

