# porównanie: oryginał w LO  vs  plik po przejściu przez Office (w LO)
import sys,os,subprocess,glob,re
from PIL import Image,ImageChops,ImageDraw
import numpy as np
R=os.path.join(os.path.dirname(os.path.abspath(__file__)),'..','dist','cli.mjs')
src,out=sys.argv[1],sys.argv[2];exts=sys.argv[3].split(',');os.makedirs(out,exist_ok=True)
files=sorted(sum([glob.glob(src+'/*.'+e) for e in sys.argv[4].split(',')],[]))
only=sys.argv[5] if len(sys.argv)>5 else ''
files=[f for f in files if only in f]
def pdf(fs,d):
    os.makedirs(d,exist_ok=True)
    subprocess.run(['soffice','--headless','--convert-to','pdf','--outdir',d]+fs,capture_output=True,timeout=500)
def pages(p):
    for f in glob.glob(p[:-4]+'-*.png'):os.remove(f)
    subprocess.run(['pdftoppm','-r','60','-png',p,p[:-4]]);return sorted(glob.glob(p[:-4]+'-*.png'))
def words(p):return subprocess.run(['pdftotext','-layout',p,'-'],capture_output=True,text=True).stdout.split()
pdf(files,out+'/orig')
for e in exts:
    conv=[]
    d=out+'/'+e;os.makedirs(d,exist_ok=True)
    for f in files:
        n=os.path.basename(f);o=f'{d}/{n.rsplit(".",1)[0]}.{e}'
        r=subprocess.run(['node',R,f,o],capture_output=True,text=True)
        if r.returncode:print('ERR',n,e,r.stderr[:300]);continue
        conv.append(o)
    pdf(conv,d)
    for o in conv:
        n=os.path.basename(o)[:-len(e)-1];a,b=f'{out}/orig/{n}.pdf',f'{d}/{n}.pdf'
        if not os.path.exists(b):print('NOPDF',n,e);continue
        pa,pb=pages(a),pages(b);wa,wb=words(a),words(b);ds=[]
        sheet=[]
        for i in range(max(len(pa),len(pb))):
            x=Image.open(pa[i]).convert('RGB') if i<len(pa) else None;y=Image.open(pb[i]).convert('RGB') if i<len(pb) else None
            if x and y:
                if x.size!=y.size:y2=y.resize(x.size)
                else:y2=y
                ds.append(round(float((np.asarray(ImageChops.difference(x,y2)).max(2)>60).mean()*100),2))
            sheet.append((x,y))
        sheet=sheet[:6];W=max([i.width for s in sheet for i in s if i]);H=max([i.height for s in sheet for i in s if i])
        S=Image.new('RGB',((W+6)*len(sheet),(H+6)*2),'#888')
        for i,(x,y) in enumerate(sheet):
            if x:S.paste(x,(i*(W+6),0))
            if y:S.paste(y,(i*(W+6),H+6))
        S.save(f'{d}/{n}.cmp.png')
        print(f'{n:40.40} {e} strony {len(pa)}/{len(pb)} słowa {len(wa)}/{len(wb)}{"" if wa==wb else " RÓŻNE"} różnica% {ds[:8]}')
