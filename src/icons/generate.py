"""Generate original Office Tools glyphs, matching the approved multicolor Office Tools palette."""
from PIL import Image, ImageDraw
from pathlib import Path
import io, struct
HERE=Path(__file__).parent
SIZES=[16,20,24,32,40,48,64,128,256]
def draw(kind,size):
    im=Image.new('RGBA',(256,256),(0,0,0,0)); d=ImageDraw.Draw(im)
    dark='#20262E'; light='#FFFFFF'; yellow='#F5C443'
    palette={'launcher':'#2563EB','agenda':'#2B63B1','ticker':'#16857D','link':'#B88520'}
    color=palette.get(kind,dark)
    d.rounded_rectangle((8,8,247,247),radius=55,fill=color)
    def line(points,fill=light,width=13): d.line(points,fill=fill,width=width,joint='curve')
    if kind=='launcher':
        for x,y in [(98,98),(158,98),(98,158),(158,158)]:
            d.ellipse((x-19,y-19,x+19,y+19),outline=light,width=11)
    elif kind=='agenda':
        d.rounded_rectangle((65,66,191,195),radius=14,outline=light,width=12)
        line([(68,107),(188,107)])
        for x in (100,156): d.rounded_rectangle((x-6,49,x+6,91),radius=6,fill=light)
        for x in (98,128,158):
            for y in (134,162):d.ellipse((x-7,y-7,x+7,y+7),fill=light)
    elif kind=='ticker':
        d.rounded_rectangle((59,80,197,177),radius=13,outline=light,width=12)
        line([(65,87),(128,132),(191,87)],width=13)
    elif kind=='link':
        # Two diagonal links with a visible gap at their crossing.
        mask=Image.new('RGBA',(256,256)); m=ImageDraw.Draw(mask)
        m.arc((55,100,111,156),90,270,fill=light,width=12)
        m.line([(83,105),(115,105)],fill=light,width=12)
        m.line([(83,151),(115,151)],fill=light,width=12)
        m.arc((145,100,201,156),270,90,fill=light,width=12)
        m.line([(141,105),(173,105)],fill=light,width=12)
        m.line([(141,151),(173,151)],fill=light,width=12)
        m.rounded_rectangle((101,122,155,134),radius=6,fill=light)
        im.alpha_composite(mask.rotate(45,resample=Image.Resampling.BICUBIC))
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
    for kind in ['launcher','agenda','ticker','link','folder','web','file','app']:save_ico(kind)
