from batch_finalize import *
for row in (D/'batch_hinhthanh.txt').read_text(encoding='utf-8-sig').splitlines():
    gs,ns,question,key=row.split('|');g=int(gs);n=int(ns)
    folder=Path(f'scripts/khbd/specs/lop{g}')
    sp,s=next((p,z) for p in folder.glob('*.json') if (z:=json.loads(p.read_text(encoding='utf8')))['ppct']==n)
    h=s['activities'][1];h['ket_qua']=['Câu hỏi đối chiếu: '+question,'Chốt kiến thức: '+key]
    h['steps'][2]['lines']=[question,'HS chỉ vào chi tiết của hình hoặc kết quả thao tác làm căn cứ cho câu trả lời.']
    h['danh_gia']='GV đối chiếu câu trả lời với kiến thức cần chốt và yêu cầu HS giải thích bằng ví dụ của tiết học.'
    out=Path(s['output']);normalized_render(sp,s,Document(out),out)
    sp.write_text(json.dumps(s,ensure_ascii=False,indent=2)+'\n',encoding='utf8')

