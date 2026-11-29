"""Components copied from each original template; no reconstructed geometry."""
import json
import math
from pathlib import Path
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.util import Inches, Pt
from pptx.oxml.xmlchemy import OxmlElement
from academic_native import (copy_object, copied_text, replace_text, apply_font,
                             resize_visual, font_for, BODY_FONT, TITLE_FONT)
from local_generate import lines, text_units

def style_profile(theme):
    style=int(theme.get('style',1))
    if style not in (1,2,3,4):raise ValueError('Component style must be 1–4')
    return json.loads((Path(__file__).resolve().parents[1]/f'assets/component-styles/style-{style}.json').read_text(encoding='utf8'))

def east_asian_font(paragraph,font):
    for prop in [paragraph._p.get_or_add_pPr().get_or_add_defRPr(),*paragraph._p.xpath('./a:r/a:rPr')]:
        for old in prop.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}ea'):prop.remove(old)
        e=OxmlElement('a:ea');e.set('typeface',font);prop.append(e)

def native_band(slide,theme,box,kind='lead'):
    return copy_object(slide,int(theme['style']),style_profile(theme)['native'][kind],box)

def cover_metadata(slide,theme,presenter='XXX',report_time='XXX'):
    """Copy the current template's presenter group and auxiliary cover textbox.

    Unknown values remain literal XXX; never substitute the clock or paper author.
    """
    if any(s.name.startswith('academic-cover-') for s in slide.shapes):
        raise ValueError('Cover metadata already exists; edit those objects instead of duplicating')
    values={}
    for key,value in [('presenter',presenter),('report_time',report_time)]:
        if value is None:value='XXX'
        if not isinstance(value,str):raise ValueError(f'{key} must be text')
        values[key]=value.strip() or 'XXX'
    def leaves(shape):
        if shape.shape_type==6:
            for child in shape.shapes:yield from leaves(child)
        elif shape.has_text_frame and shape.text.strip():yield shape
    result=[]
    for spec in style_profile(theme)['cover_metadata']['objects']:
        q=copy_object(slide,int(theme['style']),spec['source'],spec.get('box'),clear_text=False)
        q.name='academic-cover-'+spec['key']
        if 'format' in spec:
            targets=list(leaves(q))
            if len(targets)!=1:raise ValueError('Cover source must contain exactly one metadata textbox')
            target=targets[0]
            replace_text(target,spec['format'].format(**values),theme,'body',spec['maximum'],spec['minimum'],spec['ink'])
            target.text_frame.vertical_anchor=MSO_ANCHOR.MIDDLE
            if spec.get('center'):
                for p in target.text_frame.paragraphs:p.alignment=PP_ALIGN.CENTER
        result.append(q)
    return result

def panel(slide,theme,box,emphasis=False,frame=None):
    profile=style_profile(theme);frame=frame or profile['default_frame']
    spec=profile['native']['frames'].get(frame)
    if spec is None:raise ValueError(f'{frame!r} has no native source in style {theme["style"]}')
    if not spec['body']:return None
    q=copy_object(slide,int(theme['style']),spec['body'],box);q.name='academic-panel:'+frame
    # Only the body is visible until card() has added its native heading.
    family={'dashed':'dashed','white_shadow':'shadow','capsule_tab':'shadow',
            'flat_band':'tint'}.get(frame,'outline')
    q._element.set('data-frame-family',family)
    return q

def _native_number(slide,theme,box,value,kind='badge'):
    native=style_profile(theme)['native'];style=int(theme['style'])
    sel=native['markers'].get(kind) or native['markers'].get('badge') or native['markers'].get('flag')
    if sel:
        q=copy_object(slide,style,sel,clear_text=False)
        def leaves(shapes):
            for child in shapes:
                if child.shape_type==6:yield from leaves(child.shapes)
                elif child.has_text_frame and child.text.strip():yield child
        targets=list(leaves(q.shapes)) if q.shape_type==6 else [q]
        for t in targets:replace_text(t,str(value),theme,'label',20,10,bullet=False)
        resize_visual(q,box);q.name='academic-native-local-number';return q
    q=copied_text(slide,theme,native['markers'].get('number',native['body_text']),box,str(value),'label',20,10,theme['accent'])
    q.text_frame.paragraphs[0].alignment=PP_ALIGN.CENTER
    return q

def badge(slide,theme,x,y,number,size=.43,active=True,ink=None):
    if not isinstance(number,int) or isinstance(number,bool) or not 1<=number<=99:raise ValueError('number must be 1–99')
    return _native_number(slide,theme,(x,y,size,size),number)

def _bullet(shape,kind,index,theme):
    pr=shape.text_frame.paragraphs[0]._p.get_or_add_pPr()
    if kind in {'triangle','dot','square'}:
        if kind=='triangle' and pr.find('{http://schemas.openxmlformats.org/drawingml/2006/main}buChar') is not None:return
        for e in list(pr):
            if e.tag.split('}')[-1].startswith('bu'):pr.remove(e)
        e=OxmlElement('a:buFont');e.set('typeface','Arial' if kind in {'dot','square'} else 'Wingdings');pr.append(e)
        e=OxmlElement('a:buChar');e.set('char',{'triangle':'Ø','dot':'•','square':'▪'}[kind]);pr.append(e)
    else:
        for e in list(pr):
            if e.tag.split('}')[-1].startswith('bu'):pr.remove(e)
        e=OxmlElement('a:buFont');e.set('typeface',font_for(theme,'label'));pr.append(e)
        e=OxmlElement('a:buAutoNum');e.set('type',{'circled':'circleNumDbPlain','roman':'romanUcPeriod','number':'arabicPeriod','alpha':'alphaLcParenBoth'}[kind]);e.set('startAt',str(index));pr.append(e)
    pr.set('marL','365760');pr.set('indent','-365760')

def text_height(value,width,size=21,indent=0):
    """Comfortable copied-text height, including margins and paragraph spacing."""
    paragraphs=lines(value)
    capacity=max(1,(width-.08-indent)*72/size)
    rows=sum(max(1,math.ceil(text_units(v)/capacity)) for v in paragraphs)
    return max(.52,(rows*size*1.15+4*len(paragraphs))/72+.18)

def card_height(theme,item,width):
    """Estimate a compact native card; explicit card() boxes remain untouched."""
    profile=style_profile(theme)
    frame=item.get('frame',profile['default_frame'])
    spec=profile['native']['frames'].get(frame)
    if spec is None:raise ValueError(f'{frame} has no template source')
    mode=spec['mode'];body_width=width-(1.10 if mode=='side' else .40)
    if item.get('items'):
        needed=sum(text_height(v,body_width,indent=.48) for v in item['items'])
    elif item.get('content'):
        needed=text_height(item['content'],body_width)
    else:needed=0
    overhead=.40 if mode=='side' else (.95 if mode in {'capsule','tab','ribbon','top'} else 1.11)
    title_height=len(item['title'].replace('\n',''))*.40+.36 if mode=='side' else 1.25
    return max(2.15 if needed else 1.35,title_height,needed+overhead)

def item_list(slide,theme,box,items,marker='auto',item_relation='parallel',maximum=21,minimum=17,spacing='auto'):
    if not isinstance(items,list) or not 1<=len(items)<=6 or not all(isinstance(v,str) and v.strip() for v in items):raise ValueError('items requires 1–6 nonempty points')
    if item_relation not in {'parallel','labeled','steps'}:raise ValueError('Unknown item relation')
    profile=style_profile(theme);native=profile['native']
    if marker=='auto':marker=profile[{'parallel':'parallel_marker','labeled':'labeled_marker','steps':'step_marker'}[item_relation]]
    if marker not in {'number','circled','alpha','roman','dot','triangle','square','badge','flag','none'}:raise ValueError('Unknown local marker')
    if spacing not in {'auto','spread'}:raise ValueError('spacing must be auto or spread')
    x,y,w,h=box;result=[]
    heights=[text_height(v,w,maximum,0 if marker=='none' else .48) for v in items]
    if spacing=='spread' or sum(heights)>h:heights=[h/len(items)]*len(items)
    graphic=marker in {'badge','flag'} or (marker=='circled' and int(theme['style'])==1)
    yy=y
    for i,item in enumerate(items):
        pitch=heights[i]
        if graphic:
            _native_number(slide,theme,(x,yy+.025,.36,.40),i+1,'flag' if marker=='flag' else 'badge')
            q=copied_text(slide,theme,native['body_text'],(x+.48,yy,w-.48,pitch-.04),item,'body',maximum,minimum,theme['text'])
        else:
            selector=native['markers'].get(marker,native['markers'].get('triangle',native['body_text']))
            q=copy_object(slide,int(theme['style']),selector,(x,yy,w,pitch-.04),clear_text=False)
            if marker!='none':_bullet(q,marker,i+1,theme)
            replace_text(q,item,theme,'body',maximum,minimum,theme['text'],marker!='none')
        q.name='academic-native-item-text';result.append(q)
        yy+=pitch
    return result

def card(slide,theme,box,title,body='',number=None,emphasis=False,frame=None,
         items=None,marker='auto',item_relation='parallel'):
    if not isinstance(title,str) or not title.strip():raise ValueError('Every panel needs a title')
    if items is not None and body:raise ValueError('Use body or items, never both')
    profile=style_profile(theme);native=profile['native'];frame=frame or profile['default_frame']
    spec=native['frames'].get(frame)
    if spec is None:raise ValueError(f'{frame} has no template source')
    x,y,w,h=box;mode=spec['mode'];style=int(theme['style'])
    node=panel(slide,theme,box,emphasis,frame)
    title_box=(x+.22,y+.15,w-.44,.57);body_box=(x+.20,y+.94,w-.40,h-1.11)
    title_ink=theme['accent'];heading=None
    if mode in {'capsule','tab','ribbon','top'}:
        hw=w if mode=='top' else min(w-.30,max(1.8,len(title)*.31+.50))
        if mode=='ribbon':hw=w*.88
        hx=x if mode in {'top','tab'} else x+(w-hw)/2;hy=y if mode=='top' else y-.12
        heading=copy_object(slide,style,spec['heading'],(hx,hy,hw,.56))
        title_box=(hx+.12,hy+.025,hw-.24,.50);title_ink='FFFFFF'
        body_box=(x+.20,y+.77,w-.40,h-.95)
    elif mode=='side':
        heading=copy_object(slide,style,spec['heading'],(x,y,.67,h))
        title_box=(x+.10,y+.18,.47,h-.36);title='\n'.join(title.replace('\n',''))
        title_ink='FFFFFF';body_box=(x+.90,y+.20,w-1.10,h-.40)
    if spec.get('combined_title'):
        title_shape=heading
        replace_text(title_shape,title,theme,'title',20 if mode=='side' else 22,16,title_ink)
        title_shape.text_frame.vertical_anchor=MSO_ANCHOR.MIDDLE
        for p in title_shape.text_frame.paragraphs:p.alignment=PP_ALIGN.CENTER
    else:
        title_shape=copied_text(slide,theme,spec['title'],title_box,title,'title',22,17,title_ink)
        if mode in {'capsule','ribbon','top'}:
            for p in title_shape.text_frame.paragraphs:p.alignment=PP_ALIGN.CENTER
    title_shape.name='academic-native-heading-text'
    if node is not None and heading is not None:
        node._element.set('data-frame-family',mode)
    if number is not None:badge(slide,theme,x+.10,y+.72,number,.32)
    if items is not None:item_list(slide,theme,body_box,items,marker,item_relation)
    elif body:copied_text(slide,theme,native['body_text'],body_box,body,'body',21,17,theme['text'])
    return node

def connect(slide,theme,source,target,direction='right',feedback=False,elbow=False):
    if source is None or target is None or source is target:raise ValueError('Connect distinct framed native nodes')
    choices={'right':(3,1),'down':(2,0),'left':(1,3),'up':(0,2)}
    if direction not in choices:raise ValueError('Unknown direction')
    q=copy_object(slide,int(theme['style']),style_profile(theme)['native']['line'])
    begin,end=choices[direction];horizontal=direction in {'right','left'}
    aligned=(abs((source.top+source.height/2)-(target.top+target.height/2))<Inches(.02) if horizontal else abs((source.left+source.width/2)-(target.left+target.width/2))<Inches(.02))
    q._element.xpath('./p:spPr/a:prstGeom')[0].set('prst','bentConnector3' if elbow or not aligned else 'straightConnector1')
    q.begin_connect(source,begin);q.end_connect(target,end)
    ln=q._element.spPr.get_or_add_ln()
    for old in list(ln.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}headEnd')):ln.remove(old)
    tail=ln.find('{http://schemas.openxmlformats.org/drawingml/2006/main}tailEnd')
    if tail is None:tail=OxmlElement('a:tailEnd');ln.append(tail)
    tail.set('type','triangle')
    if feedback:q.line.dash_style=MSO_LINE_DASH_STYLE.DASH
    q.name='academic-native-feedback' if feedback else 'academic-native-connector'
    tree=q._element.getparent();tree.remove(q._element)
    tree.insert(min(tree.index(source._element),tree.index(target._element)),q._element)
    return q

def relation(slide,theme,source,target,direction='right',arrow_style=None):
    profile=style_profile(theme);kind=arrow_style or profile['default_arrow']
    if kind not in profile['arrows']:raise ValueError(f'{kind} has no native source in this style')
    if kind in {'line','elbow','feedback'}:return connect(slide,theme,source,target,direction,kind=='feedback',kind=='elbow')
    if source is None or target is None:raise ValueError('Native arrows need two framed nodes')
    sx,sy,sw,sh=[v/914400 for v in (source.left,source.top,source.width,source.height)]
    tx,ty,tw,th=[v/914400 for v in (target.left,target.top,target.width,target.height)]
    if direction in {'right','left'}:
        if abs(sy+sh/2-ty-th/2)>.02:raise ValueError('Use a copied elbow connector for unaligned nodes')
        start,end=(sx+sw,tx) if direction=='right' else (tx+tw,sx);cx=(start+end)/2;cy=sy+sh/2;gap=end-start
    elif direction in {'down','up'}:
        if abs(sx+sw/2-tx-tw/2)>.02:raise ValueError('Use an elbow for unaligned nodes')
        start,end=(sy+sh,ty) if direction=='down' else (ty+th,sy);cx=sx+sw/2;cy=(start+end)/2;gap=end-start
    else:raise ValueError('Unknown direction')
    if gap<.20:raise ValueError('Reserve at least .20 inches for an arrow')
    length=min(gap-.08,.62);height=.26
    q=copy_object(slide,int(theme['style']),profile['native']['arrows'][kind])
    q.rotation=(q.rotation+{'right':0,'down':90,'left':180,'up':270}[direction])%360
    w,h=(length,height) if direction in {'right','left'} else (height,length)
    resize_visual(q,(cx-w/2,cy-h/2,w,h));q.name='academic-native-geometric-arrow'
    return q

def panels(slide,theme,items,box,numbered=False,layout='columns'):
    if not isinstance(items,list) or not 2<=len(items)<=4:raise ValueError('Use 2–4 panels')
    if layout not in {'columns','rows','grid','main_side'}:raise ValueError('Unknown panel_layout')
    x,y,w,h=box;gap=.32
    if layout=='main_side':
        if len(items)!=3:raise ValueError('main_side needs a main section and two related sections')
        mw=(w-gap)*.56;sw=w-gap-mw;rh=(h-gap)/2
        slots=[(x,y,mw,h),(x+mw+gap,y,sw,rh),(x+mw+gap,y+rh+gap,sw,rh)]
    else:
        cols={'columns':len(items),'rows':1,'grid':2}[layout];rows=(len(items)+cols-1)//cols
        cw=(w-gap*(cols-1))/cols;rh=(h-gap*(rows-1))/rows
        slots=[(x+i%cols*(cw+gap),y+i//cols*(rh+gap),cw,rh) for i in range(len(items))]
    nodes=[]
    for i,(item,(xx,yy,cw,rh)) in enumerate(zip(items,slots)):
        need=card_height(theme,item,cw)
        if layout!='columns' and need>rh+.02:raise ValueError('分区高度不足，请精简正文或更换排列')
        ch=min(rh,need if layout!='columns' else max(card_height(theme,it,cw) for it in items))
        nodes.append(card(slide,theme,(xx,yy+(rh-ch)/2,cw,ch),item['title'],item.get('content',''),i+1 if numbered else None,item.get('emphasis',False),item.get('frame'),item.get('items'),item.get('marker','auto'),item.get('item_relation','parallel')))
    return nodes

def flow(slide,theme,data,box):
    if not isinstance(data,dict):raise ValueError('Flow requires nodes')
    items=data.get('nodes')
    if not isinstance(items,list) or not 2<=len(items)<=4:raise ValueError('Use 2–4 flow nodes')
    x,y,w,h=box;gap=.58;cw=(w-gap*(len(items)-1))/len(items)
    profile=style_profile(theme)
    ch=min(h,max(card_height(theme,{**item,'frame':item.get('frame',profile['flow_frame'])},cw) for item in items));cy=y+(h-ch)/2
    nodes=[card(slide,theme,(x+i*(cw+gap),cy,cw,ch),item['title'],item.get('content',''),i+1 if data.get('numbered',False) else None,item.get('emphasis',False),item.get('frame',profile['flow_frame']),item.get('items'),item.get('marker','auto'),item.get('item_relation','parallel')) for i,item in enumerate(items)]
    for a,b in zip(nodes,nodes[1:]):relation(slide,theme,a,b,arrow_style=data.get('arrow'))
    return nodes

def clear_template_page_numbers(prs):
    containers=list(prs.slides)+list(prs.slide_masters)
    for master in prs.slide_masters:containers.extend(master.slide_layouts)
    removed=0
    for obj in containers:
        for shape in list(obj._element.xpath('.//p:sp')):
            match=any(e.get('type')=='sldNum' for e in shape.xpath('.//p:ph')) or any(e.get('type')=='slidenum' for e in shape.xpath('.//a:fld'))
            if match:shape.getparent().remove(shape);removed+=1
    return removed

def page_number(slide,theme,index,total):
    q=copied_text(slide,theme,style_profile(theme)['native']['title_text'],(12.05,7.11,.74,.29),f'{index:02d} / {total:02d}','body',10,8,theme['muted'])
    q.name='academic-page-number';q.text_frame.paragraphs[0].alignment=PP_ALIGN.RIGHT
    return q
