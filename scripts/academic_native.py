"""Copy actual template objects; never approximate their visual geometry."""
from copy import deepcopy
from functools import lru_cache
from hashlib import sha256
from io import BytesIO
import json
import math
from pathlib import Path
from pptx import Presentation
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from local_generate import color, lines, text_units

ROOT=Path(__file__).resolve().parents[1]
BODY_FONT='思源黑体 CN Medium'
TITLE_FONT='思源黑体 CN Bold'

@lru_cache(maxsize=4)
def emphasis_color(style):
    profiles=json.loads((ROOT/'assets/style-library.json').read_text(encoding='utf8'))['styles']
    return next(p['emphasis'] for p in profiles if p['id']==int(style))

def highlight_text(shape,terms,theme,include_white=False):
    """Color exact phrases across runs without losing fonts, bullets or layout.

    Call after all text/font edits. White text on dark template bars is protected;
    place that keyword in a light-background explanation instead.
    """
    if not isinstance(terms,list) or any(not isinstance(t,str) or not t.strip() for t in terms):
        raise ValueError('highlights must be a list of nonempty exact phrases')
    matched=set()
    if shape.shape_type==6:
        for child in shape.shapes:matched.update(highlight_text(child,terms,theme,include_white))
        return matched
    frames=([shape.text_frame] if shape.has_text_frame else [])
    if shape.has_table:frames += [c.text_frame for row in shape.table.rows for c in row.cells]
    for tf in frames:
        for para in tf.paragraphs:
            entries=[];full=''
            for elem in para._p:
                tag=elem.tag.split('}')[-1]
                if tag=='r':
                    value=''.join(elem.xpath('./a:t/text()'))
                    entries.append((elem,len(full),len(full)+len(value)));full+=value
                elif tag in {'br','fld'}:full+='\n'
            spans=[]
            for term in terms:
                start=0
                while (pos:=full.find(term,start))>=0:
                    spans.append((pos,pos+len(term),term));start=pos+len(term)
            for elem,start,end in entries:
                value=''.join(elem.xpath('./a:t/text()'))
                colors=elem.xpath('./a:rPr/a:solidFill/a:srgbClr/@val') or para._p.xpath('./a:pPr/a:defRPr/a:solidFill/a:srgbClr/@val')
                if not include_white and colors and colors[0].upper() in {'FFFFFF','FEFFFF'}:continue
                overlaps=[(max(a,start)-start,min(b,end)-start,t) for a,b,t in spans if a<end and b>start]
                if not overlaps:continue
                points=sorted({0,len(value),*(v for a,b,_ in overlaps for v in (a,b))})
                for a,b in zip(points,points[1:]):
                    if a==b:continue
                    clone=deepcopy(elem);clone.find('{http://schemas.openxmlformats.org/drawingml/2006/main}t').text=value[a:b]
                    hits=[t for x,y,t in overlaps if x<b and y>a]
                    if hits:
                        prop=clone.get_or_add_rPr()
                        for old in list(prop):
                            if old.tag.split('}')[-1] in {'solidFill','gradFill','noFill','pattFill','blipFill','grpFill'}:prop.remove(old)
                        fill=OxmlElement('a:solidFill');rgb=OxmlElement('a:srgbClr')
                        rgb.set('val',theme.get('emphasis',emphasis_color(theme['style'])))
                        fill.append(rgb)
                        # Fill precedes typefaces in DrawingML CT_TextCharacterProperties.
                        after_line=1 if len(prop) and prop[0].tag.split('}')[-1]=='ln' else 0
                        prop.insert(after_line,fill);matched.update(hits)
                    elem.addprevious(clone)
                para._p.remove(elem)
    return matched

def highlight_slide(slide,theme,terms,required=True):
    """Apply author-selected semantic emphasis; never guess significance from numbers."""
    if not isinstance(terms,list) or any(not isinstance(t,str) or not t.strip() for t in terms):
        raise ValueError('highlights must be a list of nonempty exact phrases')
    if required and not terms:raise ValueError('Select highlights for each content page')
    matched=set()
    for shape in slide.shapes:
        if shape.name in {'academic-page-number','academic-source-note','academic-page-title'}:continue
        matched.update(highlight_text(shape,terms,theme))
    missing=set(terms)-matched
    if missing:raise ValueError('Highlights not found in eligible light-background text: '+', '.join(sorted(missing)))
    return matched

def font_for(theme, role='body'):
    if role not in {'body','title','label'}:raise ValueError('Unknown font role')
    return theme.get('font_title',TITLE_FONT) if role in {'title','label'} else theme.get('font_body',BODY_FONT)

def apply_font(paragraph, theme, role='body', size=None, ink=None):
    font=font_for(theme,role)
    paragraph.font.name=font
    # The installed font face supplies the weight; do not synthesize bold Medium.
    paragraph.font.bold=False
    if size is not None:paragraph.font.size=Pt(size)
    if ink:paragraph.font.color.rgb=color(ink)
    for prop in [paragraph._p.get_or_add_pPr().get_or_add_defRPr(),*paragraph._p.xpath('./a:r/a:rPr|./a:endParaRPr')]:
        prop.set('b','0')
        if size is not None:prop.set('sz',str(round(size*100)))
        for name in ('latin','ea','cs'):
            for old in prop.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}'+name):prop.remove(old)
            e=OxmlElement('a:'+name);e.set('typeface',font);prop.append(e)
    for run in paragraph.runs:
        run.font.name=font;run.font.bold=False
        if size is not None:run.font.size=Pt(size)
        if ink:run.font.color.rgb=color(ink)

def set_theme_fonts(prs,theme):
    """Set Office major/minor roles as well as the explicit run fonts."""
    from lxml import etree
    for part in prs.part.package.iter_parts():
        if '/theme/theme' not in str(part.partname):continue
        root=etree.fromstring(part.blob)
        ns={'a':'http://schemas.openxmlformats.org/drawingml/2006/main'}
        for tag,role in [('majorFont','title'),('minorFont','body')]:
            for node in root.xpath(f'.//a:fontScheme/a:{tag}/*',namespaces=ns):
                if node.tag.split('}')[-1] in {'latin','ea','cs'} or node.get('script') in {'Hans','Hant'}:
                    node.set('typeface',font_for(theme,role))
        part._blob=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True)

@lru_cache(maxsize=4)
def source_deck(style):
    return Presentation(ROOT/f'assets/reference-decks/style-{style}.pptx')

def source_object(style, selector):
    slide=source_deck(style).slides[selector['slide']-1]
    shapes=slide.shapes
    for sid in selector['path']:
        shape=next((s for s in shapes if s.shape_id==sid),None)
        if shape is None:raise ValueError(f'Missing template object: style {style}, {selector}')
        shapes=shape.shapes if shape.shape_type==6 else []
    return slide,shape

def resize_visual(shape,box):
    """Size around the visual center, retaining native rotations and group chExt."""
    x,y,w,h=box
    angle=shape.rotation%180
    if abs(angle-90)<.1:
        shape.left=Inches(x+(w-h)/2);shape.top=Inches(y+(h-w)/2)
        shape.width=Inches(h);shape.height=Inches(w)
    else:
        shape.left=Inches(x);shape.top=Inches(y)
        shape.width=Inches(w);shape.height=Inches(h)
    return shape

def copy_object(slide,style,selector,box=None,clear_text=True):
    """Deep-copy p:sp/p:grpSp/p:cxnSp, including custom paths, fills and effects."""
    src_slide,src=source_object(style,selector)
    element=deepcopy(src._element)
    if 'keep' in selector:
        for child in list(element):
            found=child.xpath('./p:nvSpPr/p:cNvPr|./p:nvGrpSpPr/p:cNvPr|./p:nvCxnSpPr/p:cNvPr')
            if found and int(found[0].get('id')) not in selector['keep']:element.remove(child)
        kept=[s for s in src.shapes if s.shape_id in selector['keep']]
        x0=min(s.left for s in kept);y0=min(s.top for s in kept)
        w=max(s.left+s.width for s in kept)-x0;h=max(s.top+s.height for s in kept)-y0
        xf=element.xpath('./p:grpSpPr/a:xfrm')[0]
        for tag,attrs in [('off',{'x':x0,'y':y0}),('ext',{'cx':w,'cy':h}),('chOff',{'x':x0,'y':y0}),('chExt',{'cx':w,'cy':h})]:
            for k,v in attrs.items():xf.find('{http://schemas.openxmlformats.org/drawingml/2006/main}'+tag).set(k,str(v))
    ids={};next_id=slide.shapes._next_shape_id
    for e in element.xpath('.//p:cNvPr'):
        old=e.get('id');ids[old]=str(next_id);e.set('id',str(next_id));next_id+=1
        e.set('name','academic-native-'+e.get('name','object'))
    # Copy image fills safely, avoiding cross-package image part-name collisions.
    for e in element.iter():
        for key,val in list(e.attrib.items()):
            if not key.startswith('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'):continue
            rel=src_slide.part.rels[val]
            if rel.reltype.endswith('/image') and not rel.is_external:
                _,rid=slide.part.get_or_add_image_part(BytesIO(rel.target_part.blob));e.set(key,rid)
            elif rel.reltype.endswith('/hyperlink'):
                e.attrib.pop(key,None)
            elif rel.reltype.endswith('/tags'):
                # Template authoring tags have no visual function or content role.
                e.attrib.pop(key,None)
                if e.getparent() is not None:e.getparent().remove(e)
            else:raise ValueError('Unsupported relationship in component: '+rel.reltype)
    for e in list(element.xpath('.//a:hlinkClick|.//a:hlinkMouseOver')):e.getparent().remove(e)
    for e in list(element.xpath('.//a:stCxn|.//a:endCxn')):
        if e.get('id') in ids:e.set('id',ids[e.get('id')])
        else:e.getparent().remove(e)
    if clear_text:
        for e in element.xpath('.//a:t'):e.text=''
    meta={'style':style,**selector,'sha256':sha256(src._element.xml.encode()).hexdigest()}
    element.xpath('.//p:cNvPr')[0].set('descr','academic-source:'+json.dumps(meta,ensure_ascii=False))
    slide.shapes._spTree.insert_element_before(element,'p:extLst')
    shape=slide.shapes[-1]
    if selector.get('rotate'):shape.rotation=(shape.rotation+selector['rotate'])%360
    if box is not None:resize_visual(shape,box)
    return shape

def replace_text(shape,value,theme,role='body',maximum=21,minimum=17,ink=None,bullet=False):
    """Replace content in a copied textbox while preserving the native bullet seed."""
    if not shape.has_text_frame:raise ValueError('Text target is not a textbox')
    tf=shape.text_frame
    seed=deepcopy(tf.paragraphs[0]._p)
    seed_run=seed.find('{http://schemas.openxmlformats.org/drawingml/2006/main}r')
    seed_rpr=deepcopy(seed_run.find('{http://schemas.openxmlformats.org/drawingml/2006/main}rPr')) if seed_run is not None and seed_run.find('{http://schemas.openxmlformats.org/drawingml/2006/main}rPr') is not None else None
    paras=lines(value)
    # Leave enough room for template list indentation and Chinese punctuation.
    indent=.40 if bullet else 0
    usable_width=(shape.width/914400-.08-indent)*72
    usable_height=(shape.height/914400-.04)*72
    size=None
    for candidate in range(maximum,minimum-1,-1):
        rows=sum(max(1,math.ceil(text_units(v)/max(1,usable_width/candidate))) for v in paras)
        if rows*candidate*1.15+4*len(paras)<=usable_height:
            size=candidate;break
    if size is None:raise ValueError('Copied text does not fit; enlarge its box or revise the layout')
    for p in list(tf._txBody.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}p')):tf._txBody.remove(p)
    for value_line in paras:
        p=deepcopy(seed)
        for child in list(p):
            if child.tag.split('}')[-1]!='pPr':p.remove(child)
        tf._txBody.append(p)
        para=tf.paragraphs[-1];pr=para._p.get_or_add_pPr()
        if not bullet:
            for child in list(pr):
                if child.tag.split('}')[-1].startswith('bu'):pr.remove(child)
            pr.set('marL','0');pr.set('indent','0');pr.append(OxmlElement('a:buNone'))
        pr.set('hangingPunct','1');pr.set('eaLnBrk','1');pr.set('latinLnBrk','0')
        para.text=value_line
        if seed_rpr is not None:
            for run in para.runs:run._r.insert(0,deepcopy(seed_rpr))
        para.space_before=Pt(0);para.space_after=Pt(4);para.line_spacing=1.15
        apply_font(para,theme,role,size,ink)
    tf.word_wrap=True;tf.vertical_anchor=MSO_ANCHOR.TOP
    tf.margin_left=tf.margin_right=Inches(.04);tf.margin_top=tf.margin_bottom=Inches(.02)
    for n in list(tf._txBody.bodyPr):
        if n.tag.split('}')[-1] in {'spAutoFit','normAutofit'}:tf._txBody.bodyPr.remove(n)
    return shape

def copied_text(slide,theme,selector,box,value,role='body',maximum=21,minimum=17,ink=None,bullet=False):
    q=copy_object(slide,int(theme['style']),selector,box,clear_text=False)
    return replace_text(q,value,theme,role,maximum,minimum,ink,bullet)
