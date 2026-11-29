import pymupdf as f,json,os
from PIL import Image,ImageChops
d=f.open('cat.pdf');P=json.load(open('prods.json'));Z=2.5
from lines import lines
LC={}
def LL(i):
  if i not in LC: LC[i]=lines(d[i-1])
  return LC[i]
os.makedirs('img',exist_ok=True);cache={}
def page(i):
  if i not in cache:
    cache.clear();pm=d[i-1].get_pixmap(matrix=f.Matrix(Z,Z));cache[i]=Image.frombytes('RGB',(pm.width,pm.height),pm.samples)
  return cache[i]
def trim(im):
  bg=Image.new('RGB',im.size,(255,255,255));diff=ImageChops.difference(im,bg).convert('L').point(lambda x:255 if x>18 else 0)
  b=diff.getbbox();return im.crop(b) if b else im
for k,o in enumerate(P):
  if o['img']:
    x0=min(b[0] for b in o['img']);y0=min(b[1] for b in o['img']);x1=max(b[2] for b in o['img']);y1=max(b[3] for b in o['img'])
  else:
    x0,x1,y0,y1=o['cx']-75,o['cx']+75,o['top']-115,o['top']-3
  L=LL(o['page'])
  ab=[l['y1'] for l in L if l['y1']<o['top']-2 and l['x1']>x0+5 and l['x0']<x1-5 and l['size']>=8]
  if ab: y0=max(y0,max(ab)+2)
  im=trim(page(o['page']).crop((int(x0*Z),int(y0*Z),int(x1*Z),int(y1*Z))))
  im.thumbnail((500,500));o['file']=f'img/{k}.jpg';im.save(o['file'],quality=85)
json.dump(P,open('prods.json','w'),ensure_ascii=False)
