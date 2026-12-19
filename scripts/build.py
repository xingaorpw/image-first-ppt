from itertools import groupby
import json, sys
from pathlib import Path
from PIL import Image
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_AUTO_SIZE, MSO_ANCHOR, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement

def unit(n):
    return Pt(n * .6)

def rgb(c):
    return RGBColor.from_string(c.lstrip("#").upper())

def photo(sl, src, box, focus=None):
    x,y,w,h=box
    with Image.open(src) as im:
        ratio=im.width/im.height
    if focus is None:
        width=min(w,h*ratio)
        height=width/ratio
        x,y,w,h=x+(w-width)/2,y+(h-height)/2,width,height
    sh=sl.shapes.add_picture(str(src),*map(unit,(x,y,w,h)))
    if focus is not None:
        fx,fy=focus
        assert 0<=fx<=1 and 0<=fy<=1
        dx=max(0,1-w/h/ratio)
        dy=max(0,1-ratio*h/w)
        sh.crop_left,sh.crop_right=dx*fx,dx*(1-fx)
        sh.crop_top,sh.crop_bottom=dy*fy,dy*(1-fy)
    return sh

def layer(sl,b,root):
    box=[b[k] for k in ('x','y','w','h')]
    x,y,w,h=box
    if min(w,h)<=0 or min(x,y)<0 or x+w>1600 or y+h>900:
        raise ValueError(f"Invalid layer bounds {box}")
    args=list(map(unit,box))
    if b['type']=='image':
        return photo(sl,root/b['src'],box)
    if b['type']=='rect':
        sh=sl.shapes.add_shape(MSO_SHAPE.RECTANGLE,*args)
        sh.line.fill.background()
        sh.shadow.inherit=False
        sh.fill.solid()
        sh.fill.fore_color.rgb=rgb(b['color'])
        alpha=OxmlElement('a:alpha')
        opacity=b.get('opacity',1)
        assert 0<=opacity<=1
        alpha.set('val',str(round(opacity*100000)))
        sh._element.spPr.solidFill[0].append(alpha)
        return sh
    if b['type']!='text':
        raise ValueError(b['type'])
    sh=sl.shapes.add_textbox(*args)
    tf=sh.text_frame
    tf.auto_size=MSO_AUTO_SIZE.NONE
    tf.word_wrap=False
    tf.vertical_anchor=MSO_ANCHOR.MIDDLE
    tf.margin_left=tf.margin_right=tf.margin_top=tf.margin_bottom=0
    for i,s in enumerate(b['text'].split('\n')):
        p=tf.add_paragraph() if i else tf.paragraphs[0]
        p.alignment=getattr(PP_ALIGN,b.get('align','left').upper())
        p.space_before=p.space_after=Pt(0)
        run=p.add_run()
        run.text=s
        run.font.name=b.get('font','微软雅黑')
        run.font.size=Pt(b.get('size',30))
        run.font.bold=b.get('bold',False)
        run.font.color.rgb=rgb(b.get('color','FFFFFF'))
        ea=OxmlElement('a:ea')
        ea.set('typeface',run.font.name)
        run._r.get_or_add_rPr().append(ea)
    return sh

if __name__=='__main__':
    cfg,target=map(Path,sys.argv[1:])
    deck=Presentation()
    deck.slide_width,deck.slide_height=unit(1600),unit(900)
    pages=json.loads(cfg.read_text('utf-8-sig'))['slides']
    if not pages: raise ValueError('No slides')
    for i,page in enumerate(pages,1):
        sl=deck.slides.add_slide(deck.slide_layouts[6])
        photo(sl,cfg.parent/page['bg'],(0,0,1600,900),page.get('focus',[.5,.5])).name='背景'
        for name, items in groupby(enumerate(page['layers'],1), lambda pair: pair[1].get('group')):
            shapes=[]
            for j,b in items:
                sh=layer(sl,b,cfg.parent)
                sh.name=b.get('name',str(j)+' '+b.get('text',b['type'])[:24])
                shapes.append(sh)
            if name and len(shapes)>1:
                sl.shapes.add_group_shape(shapes).name=str(name)
        sl.notes_slide.notes_text_frame.text=page.get('notes','')
    target.parent.mkdir(exist_ok=True,parents=True)
    deck.save(target)
    assert len(Presentation(target).slides)==len(pages)
