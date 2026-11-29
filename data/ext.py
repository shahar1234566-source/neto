import pymupdf as f,re,json
from lines import lines,d
HEB=r"[א-ת][א-ת\"״׳']*"
TOK=re.compile(rf"{HEB}(?:\s+{HEB})*|[0-9A-Za-z]+(?:[./+%x×*][0-9A-Za-z]+)*|\S")
def fix(s):
  t=TOK.findall(s);t.reverse();o=' '.join(t)
  o=re.sub(r"\s+([,׳'])",r"\1",o);o=re.sub(r"\s+"," ",o).strip()
  o=re.sub(r"^[׳']\s*","",o);o=re.sub(r'([״"])\s+(\d+)',r'\2\1',o)
  return o
SKUL=re.compile(r"^(?:(\d{12,13})\s*\|\s*)?(\d{2,6})([\u05d0-\u05ea ]*)$")
out=[]
for pi,p in enumerate(d):
  if pi<3:continue
  L=lines(p);W=p.rect.width
  heads=[l for l in L if l['size']>=16 and not l['t'].isdigit()]
  imgs=p.get_image_info()
  for s in L:
    m=SKUL.match(s['t'].replace(' ',''))
    if not m or s['size']>12 or s['size']<8 or 'Bold' in s['font']:continue
    cx=(s['x0']+s['x1'])/2
    skuys=[t['y0'] for t in L if SKUL.match(t['t'].replace(' ','')) and 'Bold' not in t['font'] and 8<=t['size']<=12 and abs((t['x0']+t['x1'])/2-cx)<60]
    above=[l for l in L if l is not s and l['y0']<s['y0']-4 and s['y0']-l['y0']<140 and (abs((l['x0']+l['x1'])/2-cx)<70 or l['x0']-10<=cx<=l['x1']+10) and 8<=l['size']<14]
    above.sort(key=lambda l:-l['y0'])
    carton='';name=[];last=s['y0']
    for l in above:
      if any(abs(l['y0']-y)<4 for y in skuys):
        if name: break
        last=l['y0'];continue
      if 'בקרטון' in l['t'] and 'Bold' not in l['font']:
        if not carton: carton=re.sub(r'\D','',l['t'])
        if last-l['y0']<16: last=l['y0']
        continue
      if 'Bold' in l['font'] and last-l['y0']<16 if name else ('Bold' in l['font'] and s['y0']-l['y0']<140 and (last-l['y0']<16 or not name)):
        name.append(l);last=l['y0']
      elif name: break
      elif s['y0']-l['y0']>40 and not any(abs(l['y0']-y)<4 for y in skuys): break
    name.sort(key=lambda l:l['y0'])
    if not name: print('NONAME',pi+1,s['t']);continue
    var=(m.group(3) or '').strip()
    if not var:
      vs=[l for l in L if abs(l['y0']-s['y0'])<4 and 'Bold' in l['font'] and l['x0']>=s['x1']-2 and l['x0']-s['x1']<150 and 8<=l['size']<14]
      if vs and len(vs[0]['t'].split())<=2 and not re.search(r'\d',vs[0]['t']): var=fix(vs[0]['t'])
    top=name[0]['y0']
    hs=[h for h in heads if h['y0']<top and ((h['x0']+h['x1'])/2<W/2)==(cx<W/2)]
    head=fix(max(hs,key=lambda h:h['y0'])['t']) if hs else ''
    nx0=min(l['x0'] for l in name);nx1=max(l['x1'] for l in name)
    cand=[i['bbox'] for i in imgs if i['bbox'][3]<=top+6 and top-i['bbox'][3]<45 and abs((i['bbox'][0]+i['bbox'][2])/2-cx)<80 and i['bbox'][3]-i['bbox'][1]>20]
    out.append(dict(page=pi+1,sku=m.group(2),bc=m.group(1) or '',carton=carton,name=' / '.join(fix(l['t']) for l in name)+(' – '+var if var else ''),head=head,img=cand,cx=cx,top=top,nx=(nx0,nx1)))
json.dump(out,open('prods.json','w'),ensure_ascii=False)
print(len(out),len({o['sku'] for o in out}),sum(1 for o in out if o['img']))
