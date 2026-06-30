# -*- coding: utf-8 -*-
"""Convert text.docx to Ukrainian HTML and update index.html."""
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

from deep_translator import GoogleTranslator
from docx import Document
from docx.oxml.ns import qn

TRANSLATOR = GoogleTranslator(source='ru', target='uk')
CACHE = {}

IMAGE_FILES = [
    'pic1.jpg', 'pic2.jpg', 'pic3.jpg', 'pic4.jpeg', 'pic5.webp', 'pic6.jpg',
    'pic7.webp', 'PIC8.webp', 'PIC9.webp', 'pic10.webp', 'pic11.webp', 'pic12.jpeg',
]

INDENT = '\t' * 12


def translate(text: str) -> str:
    text = text.strip()
    if not text:
        return text
    if re.fullmatch(r'[\W\d_]+', text, re.UNICODE):
        return text
    if text not in CACHE:
        CACHE[text] = TRANSLATOR.translate(text)
    return CACHE[text]


def get_relationships(z):
    with z.open('word/_rels/document.xml.rels') as f:
        tree = ET.parse(f)
    return {rel.get('Id'): rel.get('Target') for rel in tree.getroot()}


def run_flags(run):
    rPr = run._element.find(qn('w:rPr'))
    color = '0f1115'
    font_size = '12.0pt'
    bold = bool(run.bold)
    italic = bool(run.italic)
    if rPr is not None:
        c = rPr.find(qn('w:color'))
        if c is not None and c.get(qn('w:val')):
            color = c.get(qn('w:val'))
        sz = rPr.find(qn('w:sz'))
        if sz is not None:
            font_size = f"{int(sz.get(qn('w:val'))) / 2:.1f}pt"
        if rPr.find(qn('w:b')) is not None:
            bold = True
        if rPr.find(qn('w:i')) is not None:
            italic = True
    return color, font_size, bold, italic


def run_html(run):
    text = run.text
    if not text:
        return ''
    translated = translate(text) if re.search(r'[а-яА-ЯёЁіІїЇєЄґҐ]', text) else text
    color, font_size, bold, italic = run_flags(run)
    escaped = (
        translated.replace('&', '&amp;')
        .replace('<', '&lt;')
        .replace('>', '&gt;')
    )
    inner = f'<span style="color: #{color}; font-size: {font_size}">{escaped}</span>'
    if bold:
        inner = f'<b>{inner}</b>'
    if italic:
        inner = f'<i>{inner}</i>'
    return inner


def para_style(para):
    pPr = para._element.find(qn('w:pPr'))
    style = {}
    if pPr is None:
        return style
    pStyle = pPr.find(qn('w:pStyle'))
    if pStyle is not None:
        style['pStyle'] = pStyle.get(qn('w:val'))
    numPr = pPr.find(qn('w:numPr'))
    if numPr is not None:
        ilvl = numPr.find(qn('w:ilvl'))
        numId = numPr.find(qn('w:numId'))
        style['list'] = (
            numId.get(qn('w:val')) if numId is not None else None,
            ilvl.get(qn('w:val')) if ilvl is not None else '0',
        )
    return style


def images_in_para(para, rels):
    images = []
    for drawing in para._element.iter(qn('w:drawing')):
        for blip in drawing.iter(
            '{http://schemas.openxmlformats.org/drawingml/2006/main}blip'
        ):
            embed = blip.get(
                '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed'
            )
            if embed and embed in rels:
                images.append(rels[embed])
    return images


def img_block(src):
    return (
        f'{INDENT}<p style="text-align: center;">\n'
        f'{INDENT}\t<img src="{src}" style="max-width: 700px; width: 100%;" loading="lazy">\n'
        f'{INDENT}</p>'
    )


def build_article(doc, rels):
    parts = []
    in_ul = False
    list_num_id = None
    img_idx = 0
    main_title = ''

    for pi, para in enumerate(doc.paragraphs):
        pstyle = para_style(para)
        imgs = images_in_para(para, rels)
        if imgs:
            for _ in imgs:
                if img_idx < len(IMAGE_FILES):
                    parts.append(img_block(IMAGE_FILES[img_idx]))
                    img_idx += 1
            continue

        runs_html = ''.join(run_html(r) for r in para.runs)
        if not runs_html.strip() and 'list' not in pstyle:
            continue

        if pi == 0:
            main_title = translate(para.text.strip())
            continue

        is_heading = pstyle.get('pStyle') in ('Heading3', 'Heading2', 'Heading1')
        is_list = 'list' in pstyle

        if is_list:
            num_id = pstyle['list'][0]
            if not in_ul or list_num_id != num_id:
                if in_ul:
                    parts.append(f'{INDENT}</ul>')
                parts.append(f'{INDENT}<ul>')
                in_ul = True
                list_num_id = num_id
            parts.append(
                f'{INDENT}<li style="background-color: #ffffff">{runs_html}</li>'
            )
        else:
            if in_ul:
                parts.append(f'{INDENT}</ul>')
                in_ul = False
                list_num_id = None
            if is_heading:
                if '<b>' in runs_html:
                    parts.append(
                        f'{INDENT}<h1 style="background-color: #ffffff">{runs_html}</h1>'
                    )
                else:
                    parts.append(
                        f'{INDENT}<h1 style="background-color: #ffffff"><b>{runs_html}</b></h1>'
                    )
            else:
                parts.append(
                    f'{INDENT}<p style="background-color: #ffffff">{runs_html}</p>'
                )

    if in_ul:
        parts.append(f'{INDENT}</ul>')

    return main_title, '\n'.join(parts)


def update_index(html_path: Path, main_title: str, article_html: str):
    content = html_path.read_text(encoding='utf-8')

    content = re.sub(
        r'<title>.*?</title>',
        "<title>Інтерв'ю з доктором Василем Чайкою про паразитів і Toxilife</title>",
        content,
        count=1,
    )

    content = re.sub(
        r'(<h1 style="text-align: left; font-weight: normal;">).*?(</h1>)',
        rf'\1{main_title}\2',
        content,
        count=1,
    )

    start_marker = '<p style="text-align: center;">\n\t\t\t\t\t\t\t\t\t\t\t\t\t\t\t\t\t<img src="pic1.jpg"'
    end_marker = '<br>\n<span id="oneform"></span>'

    start_idx = content.find(start_marker)
    end_idx = content.find(end_marker)
    if start_idx == -1 or end_idx == -1:
        raise RuntimeError('Could not find article boundaries in index.html')

    prefix = content[:start_idx]
    suffix = content[end_idx:]
    new_content = prefix + article_html + '\n' + suffix
    html_path.write_text(new_content, encoding='utf-8')


def main():
    doc = Document('/workspace/text.docx')
    with zipfile.ZipFile('/workspace/text.docx', 'r') as z:
        rels = get_relationships(z)

    main_title, article_html = build_article(doc, rels)
    update_index(Path('/workspace/index.html'), main_title, article_html)
    print(f'Title: {main_title[:80]}...')
    print(f'Article blocks generated, cache size: {len(CACHE)}')


if __name__ == '__main__':
    main()
