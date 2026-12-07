from batch_publish import *
def literal_write(p,text,size=13,bold=False,italic=False):
    # Only authored emphasis spans use markup. Multiplication within a formula is literal.
    for part in re.split(r'(\*\*[^*]+?\*\*|(?<![\w$])\*[^*]+?\*(?![\w$]))',str(text)):
        if not part:continue
        b,i=bold,italic
        if part.startswith('**') and part.endswith('**') and len(part)>4:part=part[2:-2];b=True
        elif part.startswith('*') and part.endswith('*') and len(part)>2:part=part[1:-1];i=True
        r.font(p.add_run(part),size,b,i)
    return p
r.write=literal_write
def updates():
    replace={'8-4':'Tình huống kiểm chứng thông tin từ nguồn số (SGK Tin học 8, tr. 12–13).','8-5':'Nhiệm vụ tìm thông tin về năng lượng tái tạo (SGK Tin học 8, tr. 14–15).','8-6':'Hướng dẫn tổ chức và trình bày thông tin tìm được (SGK Tin học 8, tr. 16–17).','8-7':'Tình huống lựa chọn cách ứng xử trong môi trường số (SGK Tin học 8, tr. 18–20).','8-8':'Bảng dữ liệu cho bài toán tính doanh thu (SGK Tin học 8, tr. 21–23).'}
    for g in (6,7,8):
        for f in Path(f'scripts/khbd/specs/lop{g}').glob('*.json'):
            s=json.loads(f.read_text(encoding='utf8'))
            if not s.get('batch_version'):continue
            for im in s['figures'].values():
                if 'học liệu dùng để đối chiếu' in im['caption'] and f"{g}-{s['ppct']}" in replace:im['caption']=replace[f"{g}-{s['ppct']}"]
            # Use separate performance and knowledge statements, and a specific expected answer at the opening.
            c=s['activities'];x=c[0]
            if x['muc_tieu'].startswith('Xác định vấn đề'):x['muc_tieu']='Nêu được nhận xét ban đầu về '+lower(clean(s['knowledge'][0]))+'.'
            c[1]['ket_qua'][0]='Dấu hiệu cần đối chiếu: '+s['knowledge'][-1]
            # Anchor the conclusion to the focus of this particular session as well as the source concept.
            c[1]['ket_qua'][1]+=' '+s['knowledge'][-1] if len(s['knowledge'])>1 else ''
            if (g,s['ppct'])==(8,2):
                c[1]['ket_qua'].append('Ví dụ nhận dạng tiếng nói: hệ thống phân tích âm thanh để nhận ra từ được nói. Việc chỉ lưu bản ghi âm trên mạng chưa cho thấy chức năng nhận dạng.')
            f.write_text(json.dumps(s,indent=2,ensure_ascii=False)+'\n',encoding='utf8')
            out=Path(s['output']);old=Document(out);normalized_render(f,s,old,out)
    # Update the pilot source data as well, so a rerun of the pilot cannot revert the nominal wording.
    f=D/'pilot_content.json';z=json.loads(f.read_text(encoding='utf-8-sig'))
    for i,lesson in enumerate(z):lesson['knowledge']=kg[6,i+5]
    f.write_text(json.dumps(z,indent=2,ensure_ascii=False),encoding='utf8')
if __name__=='__main__':updates()

