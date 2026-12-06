"""Shrink base64 pptx files (.pptx.txt): RGB PNGs with few colours (legend strips, flat charts) are re-saved as 128-colour palette PNGs.
Usage: python3 tools/dtf/shrink.py decks/*.pptx.txt"""
import sys,io,zipfile,base64
from PIL import Image
def shrink(path):
    raw=base64.b64decode(open(path).read());zi=zipfile.ZipFile(io.BytesIO(raw));out=io.BytesIO();ch=0
    with zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED) as zo:
        for i in zi.infolist():
            d=zi.read(i.filename)
            if i.filename.startswith('ppt/media/') and i.filename.lower().endswith('.png') and len(d)>3000:
                im=Image.open(io.BytesIO(d))
                if im.mode=='RGB' and im.getcolors(4096) is not None:
                    b=io.BytesIO();im.quantize(128,method=Image.MEDIANCUT,dither=Image.NONE).save(b,'PNG',optimize=True)
                    if len(b.getvalue())<len(d)*0.8: d=b.getvalue();ch+=1
            zo.writestr(i,d)
    if ch: open(path,'w').write(base64.b64encode(out.getvalue()).decode())
    return len(raw),len(out.getvalue()) if ch else len(raw)
if __name__=='__main__':
    a=b=0
    for f in sys.argv[1:]:
        x,y=shrink(f);a+=x;b+=y
    print(round(a/1e6,1),round(b/1e6,1))
