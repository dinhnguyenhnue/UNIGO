from batch_finalize import *
sets={(6,9):('L6_B03_T2','disk',2,'Relever'.replace('Relever','Đọc số dung lượng còn trống trên ổ đĩa rồi so sánh với dung lượng tổng.')),(7,9):('L7_B01_T1',0,0,'Chỉ micro, loa và chiều dữ liệu qua mỗi thiết bị.'),(8,9):('L8_B01_T1',0,1,'Xác định vị trí của máy tính cơ khí trên trục thời gian.'),(6,18):('L6_B08_T2',0,2,'Chỉ dấu hiệu giúp nhận biết tệp đã được đính kèm trong giao diện thư.'),(7,18):('L7_B07_T2',0,1,'Chỉ một tham chiếu đến ô trong ví dụ công thức.'),(8,18):('L8_B06_T2',0,1,'Phân biệt hàng hiển thị sau lọc với hàng bị xoá.'),(6,35):('L6_B12_T1','5.11',0,'Đối chiếu thông tin về thành viên trên hình với cấu trúc bảng nhóm đề xuất.'),(7,35):('L7_B09_T1','9.1',0,'Chọn một cột số liệu trong bảng dự án để đối chiếu với trang chiếu.'),(8,35):('L8_B12_T2','12.4',0,'Tìm số lần lặp và góc quay trong chương trình mẫu.')}
for (g,n),(stem,k,i,q) in sets.items():
 sd=Path(f'scripts/khbd/specs/lop{g}')
 a=json.loads((sd/(stem+'.json')).read_text(encoding='utf8'))
 figs=json.loads(Path(a['figures_from']).read_text(encoding='utf8')) if a.get('figures_from') else a['figures']
 f=sd/('L%d_%s.json'%(g,{9:'OT1',18:'OT2',35:'TK'}[n]))
 s=json.loads(f.read_text(encoding='utf8'));s['figures']={'minh_hoa':list(figs.values())[k] if isinstance(k,int) else figs[k]};lines=s['activities'][i]['steps'][0]['lines'];lines.extend([q,{'fig':'minh_hoa','width_cm':6.5}])
 s['sources'].append((sd/(stem+'.json')).as_posix())
 f.write_text(json.dumps(s,ensure_ascii=False,indent=2)+'\n',encoding='utf8')
 target=Path(s['output']);normalized_render(f,s,Document(target),target)

