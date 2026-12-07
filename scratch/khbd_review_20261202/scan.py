from pathlib import Path
from zipfile import ZipFile
from lxml import etree as E
from PIL import Image, ImageDraw
from io import BytesIO
import hashlib,json,collections
D=Path(__file__).parent
def key(b):return hashlib.sha256(b).hexdigest()
def grab():
 seen={};cand={};others=collections.Counter()
 for p in sorted(Path('KHBD_Tin_học').rglob('*.docx')):
  with ZipFile(p) as z:
   for n in z.namelist():
    if not n.startswith('word/media/'):continue
    b=z.read(n);h=key(b)
    if h in seen:continue
    seen[h]=1
    try:im=Image.open(BytesIO(b))
    except:continue
    w,ht=im.size
    if 0.53<w/ht<0.88 and ht>=450:
     idx=len(cand);cand[h]=[idx,str(p),n,w,ht];im.thumbnail((164,218));im.convert('RGB').save(D/f'i{idx}.jpg')
    else: others[(w,ht)]+=1
 (D/'pages.json').write_text(json.dumps(cand,ensure_ascii=False),encoding='utf8')
 print('Candidates',len(cand),'others',others.most_common(40))
 for a in range(0,len(cand),24):
  sheet=Image.new('RGB',(6*169,4*241),'#dddddd');d=ImageDraw.Draw(sheet)
  for i in range(a,min(a+24,len(cand))):
   x=(i-a)%6*169;y=(i-a)//6*241;sheet.paste(Image.open(D/f'i{i}.jpg'),(x,y+17));d.text((x,y),str(i),fill='black')
  sheet.save(D/f's{a}.jpg',quality=86)
if __name__=='__main__':grab()
