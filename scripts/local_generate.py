"""Build editable PPTX locally from an outline. No service, credentials or quota."""
import argparse
import json
import math
from pathlib import Path
import unicodedata

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR
from pptx.util import Inches, Pt


def color(value):
    return RGBColor.from_string(value.lstrip('#'))


def lines(value):
    if isinstance(value, str):
        return value.splitlines() or ['']
    if isinstance(value, list) and all(isinstance(item, str) for item in value):
        return value
    raise ValueError('content must be a string or a list of strings')


def text_units(text):
    return sum(1 if unicodedata.east_asian_width(c) in 'WF' else .62 for c in text)


def fitted_size(paragraphs, width, height, maximum, minimum):
    # Conservative estimate; actual rendering remains the final QA step.
    for size in range(maximum, minimum - 1, -1):
        capacity = max(1, (width * 72 - 8) / size)
        row_count = sum(max(1, math.ceil(text_units(p) / capacity)) for p in paragraphs)
        if row_count * size * 1.35 + len(paragraphs) * 7 <= height * 72 - 8:
            return size
    raise ValueError('Text does not fit at a readable size; revise the layout or split the page')


def textbox(slide, x, y, w, h, value, theme, maximum=26, minimum=17,
            ink=None, bold=False):
    paragraphs = lines(value)
    size = fitted_size(paragraphs, w, h, maximum, minimum)
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    frame = shape.text_frame
    frame.word_wrap = True
    frame.vertical_anchor = MSO_ANCHOR.TOP
    frame.margin_left = frame.margin_right = Pt(2)
    frame.margin_top = frame.margin_bottom = Pt(2)
    for i, text in enumerate(paragraphs):
        p = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        p.text = text
        p.font.name = theme.get('font_title', '思源黑体 CN Bold') if bold else theme.get('font_body', '思源黑体 CN Medium')
        p.font.size = Pt(size)
        p.font.bold = False
        from pptx.oxml.xmlchemy import OxmlElement
        props = p._p.get_or_add_pPr().get_or_add_defRPr()
        for tag in ('ea', 'cs'):
            node = OxmlElement('a:' + tag)
            node.set('typeface', p.font.name)
            props.append(node)
        p.font.color.rgb = color(ink or theme['text'])
        p.line_spacing = 1.25
        p.space_after = Pt(7)
    return shape


def rectangle(slide, x, y, w, h, fill):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color(fill)
    shape.line.fill.background()


def add_assets(slide, assets, base, box, theme):
    if len(assets) > 4:
        raise ValueError('This layout supports up to four images; use a custom layout for more')
    x, y, w, h = box
    cols = 1 if len(assets) == 1 else 2
    rows = math.ceil(len(assets) / cols)
    gap = .22
    cw, ch = (w - gap * (cols - 1)) / cols, (h - gap * (rows - 1)) / rows
    for i, asset in enumerate(assets):
        path = Path(asset['path'])
        if not path.is_absolute():
            path = base / path
        if not path.is_file():
            raise ValueError(f'Missing image: {path}')
        with Image.open(path) as img:
            iw, ih = img.size
        caption = asset.get('caption', '')
        caption_height = .68 if caption else 0
        available_h = ch - caption_height
        scale = min(cw / iw, available_h / ih)
        px = x + (i % cols) * (cw + gap)
        py = y + (i // cols) * (ch + gap)
        slide.shapes.add_picture(str(path), Inches(px + (cw - iw * scale) / 2),
                                 Inches(py + (available_h - ih * scale) / 2),
                                 width=Inches(iw * scale), height=Inches(ih * scale))
        if caption:
            textbox(slide, px, py + available_h, cw, caption_height, caption, theme,
                    maximum=13, minimum=11, ink=theme['muted'])


def build(spec, destination, base=None):
    destination = Path(destination)
    if destination.suffix.lower() != '.pptx':
        raise ValueError('Output must have a .pptx extension')
    if destination.exists():
        raise FileExistsError(f'Output already exists: {destination}')
    base = Path(base or '.')
    pages = spec.get('pages')
    if not isinstance(pages, list) or not pages:
        raise ValueError('pages must be a nonempty list')
    design = spec.get('design', {})
    if 'page_count' in design and design['page_count'] != len(pages):
        raise ValueError('design.page_count must match the actual pages; no quota is applied')
    ratio = design.get('aspect_ratio', '16:9')
    if ratio not in {'16:9', '4:3'}:
        raise ValueError('The built-in layouts support 16:9 and 4:3')
    if spec.get('template'):
        raise ValueError('Native templates require a custom authoring script; this renderer does not apply them')
    theme = {'background': 'F6F8FC', 'text': '000000', 'accent': '187E91',
             'muted': '000000', 'font': '思源黑体 CN Medium',
             'font_body': '思源黑体 CN Medium', 'font_title': '思源黑体 CN Bold'}
    theme.update(spec.get('theme', {}))
    for field in ('background', 'text', 'accent', 'muted'):
        color(theme[field])
    pres = Presentation()
    sw, sh = (13.333333, 7.5) if ratio == '16:9' else (10, 7.5)
    pres.slide_width, pres.slide_height = Inches(sw), Inches(sh)
    pres.core_properties.title = spec.get('title', pages[0].get('title', 'Presentation'))
    pres.core_properties.subject = 'Locally generated editable presentation'
    pres.core_properties.author = spec.get('author', '')
    for index, page in enumerate(pages, 1):
        try:
            title = page.get('title')
            if not isinstance(title, str) or not title.strip():
                raise ValueError('Each page requires a nonempty title')
            content = page.get('content', '')
            lines(content)
            assets = page.get('assets', [])
            slide = pres.slides.add_slide(pres.slide_layouts[6])
            slide.background.fill.solid()
            slide.background.fill.fore_color.rgb = color(theme['background'])
            rectangle(slide, 0, 0, .14, sh, theme['accent'])
            kind = page.get('kind', 'content')
            special = kind in {'cover', 'thanks', 'chapter'} and not assets
            if special:
                textbox(slide, .8, 1.45, sw - 1.6, 1.6, title, theme, 44, 26, bold=True)
                rectangle(slide, .84, 3.22, 1.0, .07, theme['accent'])
                textbox(slide, .8, 3.65, sw - 1.6, 2.7, content, theme, 24, 17)
            else:
                textbox(slide, .65, .4, sw - 1.3, 1.2, title, theme, 32, 24, bold=True)
                rectangle(slide, .7, 1.75, sw - 1.4, .025, theme['accent'])
                body_width = (sw - 1.7) * .46 if assets else sw - 1.4
                textbox(slide, .7, 2.03, body_width, 4.65, content, theme, 26, 17)
                if assets:
                    asset_x = .7 + body_width + .4
                    add_assets(slide, assets, base, (asset_x, 2.03, sw - asset_x - .7, 4.65), theme)
            textbox(slide, sw - 1.7, 7.03, 1.0, .4, f'{index} / {len(pages)}', theme,
                    10, 10, ink=theme['muted'])
            slide.notes_slide.notes_text_frame.text = json.dumps(page, ensure_ascii=False, indent=2)
        except (KeyError, TypeError, ValueError, OSError) as error:
            raise ValueError(f'Page {index}: {error}') from error
    destination.parent.mkdir(parents=True, exist_ok=True)
    stream = destination.open('xb')
    try:
        with stream:
            pres.save(stream)
    except Exception:
        destination.unlink(missing_ok=True)
        raise
    return {'path': str(destination.resolve()), 'pages': len(pages), 'backend': 'local'}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('spec', type=Path, help='UTF-8 JSON outline')
    parser.add_argument('output', type=Path, help='New PPTX output file')
    args = parser.parse_args()
    try:
        spec = json.loads(args.spec.read_text(encoding='utf-8-sig'))
        print(json.dumps(build(spec, args.output, args.spec.resolve().parent), ensure_ascii=False))
    except (OSError, ValueError, KeyError, TypeError) as error:
        parser.exit(1, f'{error}\n')


if __name__ == '__main__':
    main()
