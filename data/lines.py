import pymupdf as f,re,json,sys
d=f.open('cat.pdf')
def lines(p):
  L=[]
  for b in p.get_text('dict')['blocks']:
    for l in b.get('lines',[]):
      sp=[s for s in l['spans'] if s['text'].strip()]
      if not sp:continue
      x0=min(s['bbox'][0] for s in sp);x1=max(s['bbox'][2] for s in sp);y0=min(s['bbox'][1] for s in sp);y1=max(s['bbox'][3] for s in sp)
      L.append(dict(t=''.join(s['text'] for s in sp).strip(),x0=x0,x1=x1,y0=y0,y1=y1,font=sp[0]['font'],size=round(max(s['size'] for s in sp),1)))
  return L
if __name__=='__main__':
  for i in map(int,sys.argv[1:]):
    print('=== page',i+1,d[i].rect.width)
    for l in sorted(lines(d[i]),key=lambda l:(round(l['y0']),-l['x0'])):print(round(l['x0']),round(l['y0']),l['font'][-6:],l['size'],l['t'])
