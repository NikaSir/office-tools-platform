"""Generate original Office Tools glyphs, matching Agenda's charcoal/white/yellow palette."""
from PIL import Image, ImageDraw
from pathlib import Path
import io, struct
HERE=Path(__file__).parent
SIZES=[16,20,24,32,40,48,64,128,256]
def draw(kind,size):
    im=Image.new('RGBA',(256,256),(0,0,0,0)); d=ImageDraw.Draw(im)
    dark='#20262E'; light='#FFFFFF'; yellow='#F5C443'
    d.rounded_rectangle((8,8,247,247),radius=42,fill=dark,outline='#838E9B',width=7)
    def line(points,fill=light,width=19): d.line(points,fill=fill,width=width,joint='curve')
    if kind=='launcher':
        for x,y,c in [(51,51,light),(140,51,light),(51,140,light),(140,140,yellow)]:
            d.rounded_rectangle((x,y,x+65,y+65),radius=10,fill=c)
    elif kind=='ticker':
        d.rounded_rectangle((40,65,215,192),radius=15,outline=light,width=17)
        line([(49,78),(128,137),(206,78)],width=16)
        d.ellipse((174,43,222,91),fill=yellow,outline=dark,width=6)
    elif kind=='link':
        d.rounded_rectangle((43,97,145,184),radius=32,outline=light,width=18)
        d.rounded_rectangle((112,70,214,157),radius=32,outline=light,width=18)
        line([(99,144),(159,111)],yellow,19)
    elif kind=='folder':
        d.rounded_rectangle((42,83,214,196),radius=13,fill=yellow)
        d.rounded_rectangle((42,60,125,109),radius=10,fill=yellow)
    elif kind=='web':
        d.ellipse((48,48,208,208),outline=light,width=16)
        d.ellipse((98,48,158,208),outline=light,width=13);line([(54,128),(202,128)],width=13)
        d.ellipse((170,171,210,211),fill=yellow)
    elif kind=='file':
        d.rounded_rectangle((66,44,190,212),radius=12,outline=light,width=16)
        line([(92,98),(164,98)],width=11);line([(92,130),(164,130)],width=11);line([(92,162),(149,162)],yellow,11)
    else:
        d.rounded_rectangle((42,59,214,197),radius=13,outline=light,width=16)
        line([(47,96),(208,96)],width=13)
        d.rounded_rectangle((141,137,182,178),radius=5,fill=yellow)
    return im.resize((size,size),Image.Resampling.LANCZOS)
def save_ico(kind):
    blobs=[]
    for s in SIZES:
        b=io.BytesIO();draw(kind,s).save(b,format='PNG');blobs.append((s,b.getvalue()))
    offset=6+16*len(blobs); payload=bytearray(struct.pack('<HHH',0,1,len(blobs)))
    for s,b in blobs:
        payload+=struct.pack('<BBBBHHII',s%256,s%256,0,0,1,32,len(b),offset);offset+=len(b)
    for _,b in blobs:payload+=b
    (HERE/(kind+'.ico')).write_bytes(payload)
if __name__=='__main__':
    for kind in ['launcher','ticker','link','folder','web','file','app']:save_ico(kind)
