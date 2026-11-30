"""한국어 과학 보고서 JSON 원고를 DOCX로 조판한다."""
import argparse
import json
import re
from pathlib import Path
from urllib.parse import urlsplit

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.shared import Cm, Pt, RGBColor


FONT = '맑은 고딕'
INK, TEAL, MUTED = '19344A', '007471', '486374'


def fields(obj, required, optional, path):
    if not isinstance(obj, dict):
        raise ValueError(f'{path}: 객체가 필요합니다.')
    missing = set(required) - obj.keys()
    extra = obj.keys() - set(required) - set(optional)
    if missing or extra:
        raise ValueError(f'{path}: 누락 {sorted(missing)}, 미지원 {sorted(extra)}')


def text(value, path):
    if not isinstance(value, str) or not value.strip():
        raise ValueError(f'{path}: 빈 문자열은 사용할 수 없습니다.')


def items(value, path):
    if not isinstance(value, list) or not value:
        raise ValueError(f'{path}: 비어 있지 않은 배열이 필요합니다.')
    return enumerate(value, 1)


def validate(m):
    fields(m, ['title', 'summary', 'sections', 'references'], ['subtitle', 'author', 'date'], '원고')
    for key in ('title', 'summary', 'subtitle', 'author', 'date'):
        if key in m:
            text(m[key], key)
    for i, ref in items(m['references'], 'references'):
        path = f'참고문헌 {i}'
        fields(ref, ['label', 'url'], [], path)
        text(ref['label'], path)
        text(ref['url'], path)
        try:
            url = urlsplit(ref['url'])
            port = url.port  # Reading this property validates its syntax and range.
            if port == 0 or url.netloc.endswith(':'):
                raise ValueError('empty or zero port')
        except ValueError as exc:
            raise ValueError(f'{path}: URL의 호스트와 포트(1–65535)를 확인하세요.') from exc
        if url.scheme not in ('http', 'https') or not url.hostname or re.search(r'\s', ref['url']):
            raise ValueError(f'{path}: 절대 HTTP(S) URL을 입력하세요.')
    for i, sec in items(m['sections'], 'sections'):
        path = f'절 {i}'
        fields(sec, ['heading', 'paragraphs'], ['table'], path)
        text(sec['heading'], path)
        for j, p in items(sec['paragraphs'], path):
            text(p, f'{path} 문단 {j}')
        if 'table' in sec:
            table = sec['table']
            fields(table, ['caption', 'headers', 'rows'], [], path)
            text(table['caption'], path)
            for _, h in items(table['headers'], path):
                text(h, path)
            for j, row in items(table['rows'], path):
                if not isinstance(row, list) or len(row) != len(table['headers']):
                    raise ValueError(f'{path} 표 {j}행: 열 수가 머리글과 다릅니다.')
                for cell in row:
                    text(cell, path)


def element(tag, **attrs):
    node = OxmlElement(f'w:{tag}')
    for name, value in attrs.items():
        node.set(qn(f'w:{name}'), value)
    return node


def typography(target, size, color):
    target.font.name = FONT
    target.font.size = Pt(size)
    target.font.color.rgb = RGBColor.from_string(color)
    fonts = target._element.get_or_add_rPr().rFonts
    for attr in ('asciiTheme', 'hAnsiTheme', 'eastAsiaTheme'):
        fonts.attrib.pop(qn('w:' + attr), None)
    fonts.set(qn('w:eastAsia'), FONT)


def link(p, label, url):
    node = element('hyperlink')
    node.set(qn('r:id'), p.part.relate_to(url, RT.HYPERLINK, is_external=True))
    r = p.add_run(label)
    r.font.color.rgb = RGBColor.from_string(TEAL)
    r.font.underline = True
    node.append(r._r)
    p._p.append(node)


def prose(p, value, refs):
    for token in re.split(r'(\[[1-9][0-9]*\])', value):
        if re.fullmatch(r'\[[1-9][0-9]*\]', token):
            n = int(token[1:-1])
            if n > len(refs):
                raise ValueError(f'{token}: 해당 번호의 참고문헌이 없습니다.')
            link(p, token, refs[n - 1]['url'])
        else:
            p.add_run(token)


def render_table(doc, data, refs):
    caption = doc.add_paragraph(data['caption'], style='Caption')
    caption.paragraph_format.keep_with_next = True
    table = doc.add_table(rows=0, cols=len(data['headers']))
    table.style = 'Light Shading Accent 1'
    for i, row in enumerate([data['headers'], *data['rows']]):
        tr = table.add_row()
        if i == 0:
            tr._tr.get_or_add_trPr().append(element('tblHeader', val='true'))
        for cell, value in zip(tr.cells, row):
            cell._tc.get_or_add_tcPr().append(element('shd', fill=('D9EEED' if i == 0 else 'F2F6F8' if i % 2 == 0 else 'FFFFFF')))
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.space_before = Pt(3)
            prose(p, value, refs)
            for r in p.runs:
                typography(r, 10, INK)
                r.bold = i == 0


def render(m):
    validate(m)
    doc = Document()
    doc.core_properties.title = m['title']
    doc.core_properties.author = m.get('author', '')
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin = s.right_margin = Cm(2.4)
    s.top_margin = s.bottom_margin = Cm(2.35)
    for name, size, color in [('Normal', 11, INK), ('Title', 28, INK), ('Subtitle', 14, MUTED), ('Heading 1', 17, TEAL), ('Caption', 10, MUTED)]:
        typography(doc.styles[name], size, color)
    normal = doc.styles['Normal'].paragraph_format
    normal.line_spacing, normal.space_after = 1.45, Pt(7)
    header = s.header.paragraphs[0]
    typography(header.add_run('탐구 기록   /   과학 보고서'), 9, MUTED)
    footer = s.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    typography(footer.add_run('과학 보고서   ·   '), 9, MUTED)
    footer._p.append(element('fldSimple', instr='PAGE'))
    doc.add_paragraph(m['title'], style='Title')
    if 'subtitle' in m:
        doc.add_paragraph(m['subtitle'], style='Subtitle')
    meta = '   /   '.join(m[key] for key in ('author', 'date') if key in m)
    if meta:
        typography(doc.add_paragraph().add_run(meta), 10, MUTED)
    refs = m['references']
    doc.add_heading('핵심 요약', level=1)
    prose(doc.add_paragraph(), m['summary'], refs)
    for n, sec in enumerate(m['sections'], 1):
        doc.add_heading(f'{n:02d}   {sec["heading"]}', level=1)
        for value in sec['paragraphs']:
            prose(doc.add_paragraph(), value, refs)
        if 'table' in sec:
            render_table(doc, sec['table'], refs)
    doc.add_heading('참고문헌', level=1)
    for n, ref in enumerate(refs, 1):
        p = doc.add_paragraph()
        p.add_run(f'[{n}]  ')
        link(p, ref['label'], ref['url'])
    return doc


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('input', type=Path, help='UTF-8 JSON 원고')
    parser.add_argument('output', type=Path, help='생성할 .docx 파일')
    args = parser.parse_args()
    try:
        if args.output.suffix.lower() != '.docx' or args.input.resolve() == args.output.resolve():
            raise ValueError('원고와 다른 경로에 .docx로 저장하세요.')
        manuscript = json.loads(args.input.read_text(encoding='utf-8-sig'))
        doc = render(manuscript)
        args.output.parent.mkdir(parents=True, exist_ok=True)
        doc.save(args.output)
    except (OSError, ValueError) as exc:
        parser.exit(1, f'보고서 생성 실패: {exc}\n')
    print(args.output)


if __name__ == '__main__':
    main()
