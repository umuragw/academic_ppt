"""Local academic PPTX authoring using four native, content-free template shells."""
import argparse
from copy import deepcopy
import json
import os
from functools import lru_cache
import re
import warnings
from pathlib import Path

from pptx import Presentation
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

from local_generate import textbox, rectangle, color, lines, add_assets, text_units
from academic_components import (badge, panels, flow, page_number,
                                 clear_template_page_numbers, east_asian_font, item_list, native_band, cover_metadata,
                                 card, card_height, style_profile)
from academic_native import BODY_FONT, TITLE_FONT, apply_font, set_theme_fonts, highlight_slide

ROOT = Path(__file__).resolve().parents[1]


def library():
    return json.loads((ROOT / 'assets/style-library.json').read_text(encoding='utf-8'))


def clone_slide(prs, source):
    """Duplicate a native shell in the same package, retaining its image relationships."""
    target = prs.slides.add_slide(source.slide_layout)
    target._element.clear()
    target._element.attrib.update(source._element.attrib)
    for child in source._element:
        target._element.append(deepcopy(child))
    # add_slide() initializes lazy shape/placeholder wrappers for its old spTree.
    # Refresh them after replacing the XML tree so newly added content is saved.
    for cached in ('shapes', 'placeholders', 'background'):
        target.__dict__.pop(cached, None)
    remap = {}
    for rel in source.part.rels.values():
        if rel.reltype.endswith(('/slideLayout', '/notesSlide', '/comments')):
            continue
        remap[rel.rId] = target.part.relate_to(
            rel.target_ref if rel.is_external else rel.target_part,
            rel.reltype, is_external=rel.is_external)
    for element in target._element.iter():
        for key, value in list(element.attrib.items()):
            if key.startswith('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}') and value in remap:
                element.set(key, remap[value])
    return target


def discard_slide(prs, index):
    item = prs.slides._sldIdLst[index]
    prs.part.drop_rel(item.rId)
    prs.slides._sldIdLst.remove(item)


def optional_statement(page,key):
    value=page.get(key)
    if value is None:return ''
    if not isinstance(value,str):raise ValueError(f'{key} must be a string or null')
    return value.strip()


@lru_cache(maxsize=1)
def _lead_font():
    from PIL import ImageFont
    for root in (Path(os.environ.get('LOCALAPPDATA', ''))/'Microsoft/Windows/Fonts',
                 Path(os.environ.get('WINDIR', 'C:/Windows'))/'Fonts'):
        try:
            return ImageFont.truetype(str(root/'SourceHanSansCN-Medium.otf'), 88)
        except OSError:
            pass
    return None


def _lead_width(text):
    font = _lead_font()
    return font.getlength(text)/4 if font else text_units(text)*22


def _statement_layout(page, key):
    label = '顶部' if key == 'lead' else '底部'
    raw = optional_statement(page, key).rstrip('。．')
    parts = [s.strip() for s in raw.splitlines() if s.strip()]
    flat = ''
    for part in parts:
        if flat and flat[-1].isascii() and flat[-1].isalnum() and part[0].isascii() and part[0].isalnum():
            flat += ' '
        flat += part
    max_width = 12.27
    # Reserve symmetric margins and a little room for PowerPoint's shaping.
    capacity = (max_width-.20)*72-5
    width = _lead_width(flat)
    if width < .80*capacity:
        return '', None
    if width > 2*capacity+5:
        raise ValueError(f'{label}总结超过两行，请精简或将补充条件放到正文')
    if width <= capacity:
        rows = [flat]
    elif len(parts)==2 and all(_lead_width(v)<=capacity for v in parts):
        rows = parts
    else:
        best = None
        for i in range(1,len(flat)):
            a,b = flat[:i].rstrip(),flat[i:].lstrip()
            if not a or not b or b[0] in '，。；：、）】％%,.;:)]' or a[-1] in '（【([':
                continue
            if not flat[i-1].isspace() and not flat[i].isspace() and a[-1].isascii() and b[0].isascii() and a[-1].isalnum() and b[0].isalnum():
                continue
            # Prefer a clause boundary; never cut inside a model name, number or unit.
            natural = flat[i-1] in '，；：、,;: ' or flat[i].isspace()
            if not natural:
                continue
            wa,wb = _lead_width(a),_lead_width(b)
            if max(wa,wb)<=capacity and (best is None or abs(wa-wb)<best[0]):
                best = abs(wa-wb),[a,b]
        if best is None:
            raise ValueError(f'请将{label}总结精简为一行，或在语义边界手动分为两行（每行须能放入 22 pt 原框）')
        rows = best[1]
    w = min(max_width, (max(map(_lead_width,rows))+5)/72+.20)
    h = .50 if len(rows)==1 else .91
    return '\n'.join(rows), (.53+(max_width-w)/2,1.03 if key=='lead' else 7.02-h,w,h)


def lead_layout(page):
    return _statement_layout(page,'lead')


def takeaway_layout(page):
    return _statement_layout(page,'takeaway')


def lead_box(page):
    return lead_layout(page)[1]


def header_text(slide, theme, box, value, *, lead=False):
    x, y, w, h = box
    size = 22 if lead else 36
    if not lead and (len(lines(value)) != 1 or text_units(value)*size > w*72-6):
        raise ValueError('36 pt 页顶标题超过一行：请精简标题或调整版式')
    shape = slide.shapes.add_textbox(*[Inches(v) for v in box])
    shape.name = 'academic-page-lead' if lead else 'academic-page-title'
    frame = shape.text_frame
    from pptx.enum.text import MSO_AUTO_SIZE
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.word_wrap = lead
    frame.margin_left = frame.margin_right = Inches(.10) if lead else Pt(2)
    frame.margin_top = frame.margin_bottom = Pt(0)
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    frame.text = value
    for p in frame.paragraphs:
        p.alignment = PP_ALIGN.CENTER if lead else PP_ALIGN.LEFT
        p.space_before = p.space_after = Pt(0)
        p.line_spacing = 1.0
        p.font.size = Pt(size)
        p.font.color.rgb = color(theme['text'] if lead else (theme['accent'] if theme['style']==1 else 'FFFFFF'))
        apply_font(p, theme, 'body' if lead else 'title')
    return shape


def finish_slide_copy(slide):
    """Trim sentence stops across styled runs without flattening their formatting."""
    for p in slide._element.xpath('.//a:p'):
        nodes = p.xpath('.//a:t')
        text = ''.join(n.text or '' for n in nodes)
        end = re.search(r'''[。．.]([”’」』）】)\]"']*\s*)$''', text)
        if not end:
            continue
        prefix = text[:end.start()+1]
        if prefix.endswith('.') and re.search(r'(?:\.\.|\b(?:[A-Za-z]\.)+|\b(?:et al|e\.g|i\.e|etc|Fig|Dr|Prof|Inc)\.)$', prefix, re.I):
            continue
        pos = end.start()
        for n in nodes:
            part = n.text or ''
            if pos < len(part):
                n.text = part[:pos] + part[pos+1:]
                break
            pos -= len(part)


def content_area(page):
    """Only reserve space for statements actually needed on this page."""
    box = lead_box(page)
    top=box[1]+box[3]+.18 if box else 1.10
    foot = takeaway_layout(page)[1]
    bottom=foot[1]-.18 if foot else 6.90
    return (.58,top,12.17,bottom-top)


def write_text(slide, theme, box, value, maximum=22, minimum=17, ink=None, bold=False, centered=False, role=None):
    result = textbox(slide, *box, value, theme, maximum, minimum, ink=ink, bold=bold)
    for p in result.text_frame.paragraphs:
        apply_font(p,theme,role or ('title' if bold else 'body'))
        p._p.get_or_add_pPr().set('hangingPunct', '1')
        if centered:
            p.alignment = PP_ALIGN.CENTER
    return result


def body_section(slide, theme, box, value, *, heading=None, beside_figure=False,
                 marker='auto', relation='parallel', force=False, frame=None, frame_style=None):
    """Borrow only the native frame geometry; text and markers belong to the host."""
    from academic_components import panel, text_height
    from academic_native import copied_text
    x,y,w,h=box
    points=[line.strip() for entry in lines(value) for line in entry.splitlines() if line.strip()]
    if not points:return
    longest=max(text_units(v) for v in points)
    size=24 if beside_figure else 26
    heading = (heading or '').strip()
    if not (heading or force or frame or frame_style or len(points)>1 or longest*size>w*72-12):
        return write_text(slide,theme,box,points,size,17)
    if not beside_figure:
        width=min(w,max(4.8,longest*21/72+1.12))
        x+=(w-width)/2
        w=width
    donor=dict(theme,style=int(frame_style if frame_style is not None else theme['style']))
    profile=style_profile(donor)
    frame=frame or profile['default_frame']
    spec=profile['native']['frames'].get(frame)
    if not spec or not spec['body']:raise ValueError('Choose a native frame with a visible body')
    use_items=1<len(points)<=6
    before=len(slide.shapes)
    if heading:
        data={'title':heading,'frame':frame,'items' if use_items else 'content':points}
        height=min(h,card_height(donor,data,w))
        yy=y+(h-height)/2
        node=card(slide,donor,(x,yy,w,height),heading,frame=frame)
        mode=spec['mode']
        if mode=='side':inner=(x+.90,yy+.20,w-1.10,height-.40)
        elif mode=='plain':inner=(x+.20,yy+.94,w-.40,height-1.11)
        else:inner=(x+.20,yy+.77,w-.40,height-.95)
    else:
        needed=(sum(text_height(v,w-.4,indent=.48) for v in points) if use_items else text_height(points,w-.4))+.22
        height=min(h,needed)
        yy=y+(h-height)/2
        node=panel(slide,donor,(x,yy,w,height),frame=frame)
        inner=(x+.20,yy+.11,w-.40,height-.22)
    if donor['style']!=theme['style']:
        # Recolour only frame surfaces, before adding the host's body text. Keep dash and geometry.
        accent=theme['accent']; rgb=bytes.fromhex(accent)
        tint=''.join(f'{round(v*.08+255*.92):02X}' for v in rgb)
        node.fill.solid();node.fill.fore_color.rgb=color(tint)
        node.line.color.rgb=color(accent)
        for deco in list(slide.shapes)[before+1:]:
            if deco.name=='academic-native-heading-text' and not spec.get('combined_title'):continue
            deco.fill.solid();deco.fill.fore_color.rgb=color(accent)
            deco.line.color.rgb=color(accent)
    if use_items:item_list(slide,theme,inner,points,marker,relation)
    else:copied_text(slide,theme,style_profile(theme)['native']['body_text'],inner,points,'body',21,17,theme['text'])
    return node


def evidence_groups(slide,theme,groups,base,box,layout):
    """Lay out each image/table and its own reading note as one unit."""
    if not isinstance(groups,list) or not 1<=len(groups)<=4:raise ValueError('evidence_groups requires 1–4 entries')
    if layout not in ('columns','rows','grid'):raise ValueError('Unknown evidence layout')
    x,y,w,h=box; gap=.24
    cols=1 if layout=='rows' else (min(2,len(groups)) if layout=='grid' else len(groups))
    rows=(len(groups)+cols-1)//cols
    cw=(w-gap*(cols-1))/cols;ch=(h-gap*(rows-1))/rows
    for i,group in enumerate(groups):
        if not isinstance(group,dict) or bool(group.get('path'))==bool(group.get('table')):
            raise ValueError('Each evidence group needs exactly one image path or editable table')
        xx=x+i%cols*(cw+gap);yy=y+i//cols*(ch+gap)
        note=group.get('content','');has_note=any(v.strip() for v in lines(note))
        media=(xx,yy,cw,ch)
        if has_note:
            if layout=='rows' or len(groups)==1:
                mw=cw*.61
                media=(xx,yy,mw,ch);nb=(xx+mw+gap,yy,cw-mw-gap,ch)
            else:
                from academic_components import text_height
                # Leave room for actual text rather than reserving a fixed caption strip.
                ht=sum(text_height(v,cw-.4,indent=.48 if len(lines(note))>1 else 0) for v in lines(note))
                nh=ht+(1.12 if group.get('body_heading') else .22)
                if nh>ch-1.0:raise ValueError('Evidence notes leave too little space for the figure: use rows or revise layout')
                media=(xx,yy,cw,ch-nh-.12);nb=(xx,yy+ch-nh,cw,nh)
            body_section(slide,theme,nb,note,heading=group.get('body_heading'),frame=group.get('body_frame'),
                         frame_style=group.get('frame_style'),beside_figure=True,force=True)
        if group.get('table'):
            tx,ty,tw,th=media
            th2=min(th,.65*(len(group['table']['rows'])+1))
            table(slide,theme,group['table'],(tx,ty+(th-th2)/2,tw,th2))
        else:add_assets(slide,[group],base,media,theme)


def table(slide, theme, data, box):
    columns, rows = data.get('columns'), data.get('rows')
    if not isinstance(columns, list) or not columns or not isinstance(rows, list) or not rows:
        raise ValueError('table requires nonempty columns and rows')
    if any(len(row) != len(columns) for row in rows):
        raise ValueError('Table row width must match columns')
    x, y, w, h = box
    if len(rows) > 8 or len(columns) > 6:
        raise ValueError('Dense tables need a custom layout; no rows or columns were dropped')
    values = [columns, *rows]
    obj = slide.shapes.add_table(len(values), len(columns), Inches(x), Inches(y), Inches(w), Inches(h)).table
    from local_generate import fitted_size
    for i, row in enumerate(values):
        for j, value in enumerate(row):
            cell = obj.cell(i,j)
            value = str(value)
            size = fitted_size(lines(value), w/len(columns)-.12, h/len(values), 19, 15)
            cell.text = value
            cell.margin_left = cell.margin_right = Inches(.06)
            cell.margin_top = cell.margin_bottom = Inches(.02)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            cell.fill.fore_color.rgb = color(theme['accent'] if i==0 else ('E5EDF4' if i%2 else 'FFFFFF'))
            for p in cell.text_frame.paragraphs:
                p.font.name=theme['font'];p.font.size=Pt(size)
                p.font.bold=False
                p.font.color.rgb=color('FFFFFF' if i==0 else theme['text'])
                p.alignment=PP_ALIGN.LEFT if j==0 else PP_ALIGN.CENTER
                apply_font(p,theme,'title' if i==0 else 'body')


def build(spec, destination, base=None):
    destination=Path(destination)
    if destination.exists():raise FileExistsError(f'Output already exists: {destination}')
    if destination.suffix.lower()!='.pptx':raise ValueError('Output must be .pptx')
    pages=spec.get('pages')
    if not isinstance(pages,list) or not pages:raise ValueError('pages must be a nonempty list')
    design=spec.get('design',{})
    if design.get('aspect_ratio','16:9')!='16:9':raise ValueError('These native templates are 16:9; do not stretch them')
    if design.get('page_count',len(pages))!=len(pages):raise ValueError('Declared page count does not match pages')
    if spec.get('template'):raise ValueError('Use a custom local authoring script for another native template')
    catalog=library()
    style=int(spec.get('style',catalog['default_style']))
    profile=next((s for s in catalog['styles'] if s['id']==style),None)
    if not profile:raise ValueError('style must be 1, 2, 3, or 4')
    theme={'font':BODY_FONT,'font_body':BODY_FONT,'font_title':TITLE_FONT,'text':profile['text'],'muted':profile['muted'],'accent':profile['accent'],'emphasis':profile['emphasis'],'background':'FFFFFF','style':style}
    theme.update(spec.get('theme',{}))
    theme['style']=style
    prs=Presentation(ROOT/profile['native_shells'])
    set_theme_fonts(prs,theme)
    clear_template_page_numbers(prs)
    shells=list(prs.slides)
    base=Path(base or '.')
    all_families=set()
    previous=set()
    for index,page in enumerate(pages,1):
        try:
            title=page.get('title')
            if not isinstance(title,str) or not title.strip():raise ValueError('Every page needs a title')
            kind=page.get('kind','content')
            if kind in {'cover','thanks','agenda','chapter'}:
                previous=set()
            elif re.search(r'[？?！!。；;，,]|如何|为什么|怎么办',title):
                raise ValueError('内容页标题请改成简短主题词组，例如「知识库更新机制」')
            content=page.get('content','')
            lines(content)
            groups = [page, *(page.get('panels') or []), *((page.get('flow') or {}).get('nodes') or [])]
            for group in groups:
                width = 4.65 if page.get('assets') or group is not page else 12.0
                paragraphs = lines(group.get('content','')) + list(group.get('items') or [])
                if group is page and page.get('assets') and any(text_units(v)>20 for v in paragraphs):
                    warnings.warn(f'第 {index} 页图旁说明偏长：请按需要拆分，每句一个动作或判断', stacklevel=2)
                if any(text_units(v)*22 > width*72*3 for v in paragraphs):
                    warnings.warn(f'第 {index} 页有长段落，请检查是否需要拆成要点、改用对照布局或移入备注', stacklevel=2)
            structured=sum(page.get(key) is not None for key in ('panels','flow','items'))
            if 'evidence_groups' in page and (structured or any(lines(content)) or page.get('assets') or page.get('table') or kind in {'cover','thanks','agenda','chapter'}):
                raise ValueError('Put body content, pictures and tables inside evidence_groups for this layout')
            if structured:
                if (structured>1
                    or page.get('assets') or page.get('table') or any(lines(content))
                    or kind in {'cover','thanks','agenda','chapter'}):
                    raise ValueError('panels/flow/items require a content page without other body fields; use lead/takeaway or a custom layout')
            if kind in {'cover','thanks'}:
                if page.get('assets') or page.get('table'):
                    raise ValueError('Cover image/table needs a custom layout; it will not be silently discarded')
                slide=clone_slide(prs,shells[0])
                title_ink='FFFFFF' if style in (1,2) else theme['accent']
                meta_ink='FFFFFF' if style in (1,3) else theme['text']
                write_text(slide,theme,(.8,1.65,11.73,2.5),title,60,32,title_ink,True,True)
                if kind=='cover':
                    if any(lines(content)):
                        raise ValueError('Use presenter/report_time for cover metadata; additional cover content needs a custom layout')
                    cover_metadata(slide,theme,page.get('presenter','XXX'),page.get('report_time','XXX'))
                elif any(lines(content)):
                    write_text(slide,theme,(1.1,5.52,11.1,1.38),content,23,17,meta_ink,False,True)
            elif kind in {'agenda','chapter'}:
                entries=lines(content)
                if not 1<=len(entries)<=6:raise ValueError('Agenda layout accepts 1-6 entries')
                slide=clone_slide(prs,shells[1])
                x={1:2.0,2:2.15,3:2.7,4:1.45}[style]
                write_text(slide,theme,(x,1.45,1.45,4.7),'\n'.join(title),46,22,'FFFFFF' if style in (1,4) else theme['accent'],True,True)
                pitch=min(1.4,5.55/len(entries))
                start=(7.5-len(entries)*pitch)/2
                active=page.get('active_index')
                for i,entry in enumerate(entries):
                    ink=theme['accent'] if active is None or active==i+1 else theme['text']
                    if active==i+1:ink=theme['emphasis']
                    row_y=start+i*pitch
                    badge(slide,theme,5.02,row_y+.12,i+1,.53,
                          active=active is None or active==i+1,ink=ink)
                    write_text(slide,theme,(5.80,row_y,5.65,pitch-.05),entry,28,18,ink,True)
                page_number(slide,theme,index,len(pages))
            else:
                eg=page.get('evidence_groups') or []
                if (page.get('assets') and not any(v.strip() for v in lines(content))) or (any(g.get('path') for g in eg) and not any(any(v.strip() for v in lines(g.get('content',''))) for g in eg)):
                    raise ValueError('图片页需要图外可编辑的实质解读，请提供 content；标题、图名、来源和备注不代替正文')
                slide=clone_slide(prs,shells[2])
                title_x=.72 if style==4 else .38
                if page.get('section_number') is not None:
                    badge(slide,theme,title_x,.17,page['section_number'],.43,active=style==1)
                    title_x+=.66
                header_text(slide,theme,(title_x,.02,12.7-title_x,.80),title)
                lead,box=lead_layout(page)
                takeaway,foot=takeaway_layout(page)
                _,y,_,h=content_area(page)
                if lead:
                    # An introductory statement needs a quiet band, not another heavy frame.
                    native_band(slide,theme,box,'lead')
                    header_text(slide,theme,box,lead,lead=True)
                assets=page.get('assets',[])
                frame_args=dict(frame=page.get('body_frame'),frame_style=page.get('frame_style'))
                if 'evidence_groups' in page:
                    evidence_groups(slide,theme,page['evidence_groups'],base,(.58,y,12.17,h),page.get('evidence_layout','grid'))
                elif page.get('flow') is not None:
                    flow(slide,theme,page['flow'],(.58,y,12.17,h))
                elif page.get('panels') is not None:
                    panels(slide,theme,page['panels'],(.58,y,12.17,h),page.get('numbered',False),layout=page.get('panel_layout','columns'))
                elif page.get('items') is not None:
                    items=page['items']
                    if not isinstance(items,list) or not 1<=len(items)<=6 or not all(isinstance(v,str) and v.strip() for v in items):
                        raise ValueError('items requires 1–6 nonempty points')
                    body_section(slide,theme,(.65,y,12.0,h),items,heading=page.get('body_heading'),marker=page.get('marker','auto'),relation=page.get('item_relation','parallel'),force=True,**frame_args)
                elif page.get('table'):
                    if assets:raise ValueError('For a table and figures on the same page use evidence_groups')
                    text_present=any(lines(content))
                    th=h-1.0 if text_present else h
                    table(slide,theme,page['table'],(.58,y,12.17,th))
                    if text_present:write_text(slide,theme,(.62,y+th+.18,12.0,.8),content,20,17)
                elif assets:
                    if any(v.strip() for v in lines(content)):
                        body_section(slide,theme,(.62,y,4.65,h),content,heading=page.get('body_heading'),beside_figure=True,**frame_args)
                        add_assets(slide,assets,base,(5.62,y,7.08,h),theme)
                    else:
                        add_assets(slide,assets,base,(.62,y,12.08,h),theme)
                else:
                    body_section(slide,theme,(.65,y,12.0,h),content,heading=page.get('body_heading'),**frame_args)
                if takeaway:
                    native_band(slide,theme,foot,'band')
                    note=header_text(slide,theme,foot,takeaway,lead=True)
                    note.name='academic-page-takeaway'
                    for p in note.text_frame.paragraphs:p.font.color.rgb=color('FFFFFF')
                page_number(slide,theme,index,len(pages))
                if source:=page.get('source'):
                    source_shape=write_text(slide,theme,(.55,7.10,11.25,.40),source,10,9,theme['muted'])
                    source_shape.name='academic-source-note'
                highlight_slide(slide,theme,page.get('highlights',[]))
                families={s._element.get('data-frame-family') for s in slide.shapes} - {None}
                for shape in slide.shapes:shape._element.attrib.pop('data-frame-family',None)
                if previous & families:
                    raise ValueError('与上一页重复的分区框：'+', '.join(sorted(previous & families)))
                previous=families
                all_families.update(families)
            finish_slide_copy(slide)
            slide.notes_slide.notes_text_frame.text=json.dumps(page,ensure_ascii=False,indent=2)
        except (ValueError,KeyError,TypeError,OSError) as error:
            raise ValueError(f'Page {index}: {error}') from error
    if any(p.get('kind','content') not in {'cover','thanks','agenda','chapter'} for p in pages) and len(all_families)<5:
        raise ValueError(f'整套须有至少 5 种可见分区框，目前 {len(all_families)} 种：'+', '.join(sorted(all_families))+'；请按内容调整 outline 的分区设计')
    for _ in range(3):discard_slide(prs,0)
    prs.core_properties.title=spec.get('title',pages[0]['title'])
    prs.core_properties.author=spec.get('author','')
    prs.core_properties.last_modified_by=''
    destination.parent.mkdir(parents=True,exist_ok=True)
    stream=destination.open('xb')
    try:
        with stream:prs.save(stream)
    except Exception:
        destination.unlink(missing_ok=True)
        raise
    return {'path':str(destination.resolve()),'pages':len(pages),'style':style,'backend':'local'}


def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('spec',type=Path)
    p.add_argument('output',type=Path)
    args=p.parse_args()
    try:
        spec=json.loads(args.spec.read_text(encoding='utf-8-sig'))
        print(json.dumps(build(spec,args.output,args.spec.resolve().parent),ensure_ascii=False))
    except (ValueError,TypeError,OSError,KeyError) as error:p.exit(1,f'{error}\n')


if __name__=='__main__':main()
