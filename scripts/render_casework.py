"""Render already reviewed teaching text; performs no medical inference or AI calls."""
import argparse
import json
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


def font(run, size=10.5, bold=False, face='宋体'):
    run.font.name = 'Times New Roman'
    run.font.size = Pt(size)
    run.bold = bold
    rfonts = run._element.get_or_add_rPr().get_or_add_rFonts()
    for key in ('ascii', 'hAnsi'):
        rfonts.set(qn('w:' + key), 'Times New Roman')
    rfonts.set(qn('w:eastAsia'), face)
    run.font.color.rgb = RGBColor(0, 0, 0)


def load_case(path):
    data = json.loads(Path(path).read_text(encoding='utf-8'))
    if data.get('schema_version') != 1 or not data.get('documents'):
        raise ValueError('schema_version must be 1; documents must be nonempty')
    for part in data['documents']:
        if not part.get('title') or not part.get('blocks'):
            raise ValueError('Each document needs title and blocks')
        for block in part['blocks']:
            if block.get('type') not in {'heading', 'paragraph', 'item', 'signature'}:
                raise ValueError('Unknown block type')
            if block['type'] != 'signature' and not isinstance(block.get('text'), str):
                raise ValueError('Each text block needs a string')
    return data


def export(data, docx_path=None, markdown_path=None):
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.top_margin = section.bottom_margin = Cm(2.5)
    section.left_margin = section.right_margin = Cm(2.5)
    section.footer_distance = section.header_distance = Cm(1.25)
    normal = doc.styles['Normal']
    normal.font.name = 'Times New Roman'
    normal.font.size = Pt(10.5)
    normal._element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), '宋体')
    fmt = normal.paragraph_format
    fmt.line_spacing, fmt.space_after, fmt.space_before = 1.25, Pt(3), Pt(0)
    fmt.first_line_indent = Cm(0.74)
    fmt.widow_control = True
    for name in ('Heading 1', 'Heading 2'):
        style = doc.styles[name]
        style.paragraph_format.first_line_indent = Cm(0)
        style.paragraph_format.space_before = Pt(6)
        style.paragraph_format.space_after = Pt(2)
        style.paragraph_format.line_spacing = 1
        style.paragraph_format.keep_with_next = True
        style.paragraph_format.keep_together = True

    note = ('完全虚构的教学示例；由模型按技能整理，尚未经独立临床审阅。'
            if data.get('example_type') == 'fully-fictional' else '教学作业草稿；须核对输入事实并经相应审核。')
    md = ['<!-- ' + note + ' -->', '']
    for part_index, part in enumerate(data['documents']):
        title = doc.add_paragraph()
        pf = title.paragraph_format
        pf.first_line_indent, pf.space_after, pf.line_spacing = Cm(0), Pt(12), 1
        pf.keep_with_next = True
        pf.page_break_before = part_index > 0
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        font(title.add_run(part['title']), 18, True, '黑体')
        md += ['# ' + part['title'], '']
        for block in part['blocks']:
            kind = block['type']
            text = block.get('text', '')
            label = block.get('label', '')
            if kind == 'heading':
                level = block.get('level', 1)
                if level not in (1, 2):
                    raise ValueError('Heading level must be 1 or 2')
                p = doc.add_paragraph(style=f'Heading {level}')
                font(p.add_run(text), bold=True, face='黑体')
                md += ['#' * (level + 1) + ' ' + text, '']
            elif kind == 'signature':
                p = doc.add_paragraph()
                p.paragraph_format.first_line_indent = Cm(0)
                p.paragraph_format.keep_together = True
                font(p.add_run('书写者：__________    带教审核：__________'))
                md += ['书写者：__________　带教审核：__________', '']
            else:
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                if kind == 'item':
                    n = block.get('number')
                    if not isinstance(n, int) or n < 1:
                        raise ValueError('List item number must be a positive integer')
                    p.paragraph_format.left_indent = Cm(1)
                    p.paragraph_format.first_line_indent = Cm(-1)
                    p.paragraph_format.tab_stops.add_tab_stop(Cm(1))
                    font(p.add_run(f'{n}、\t'))
                    md_prefix = f'{n}. '
                else:
                    md_prefix = ''
                    if block.get('indent') is False:
                        p.paragraph_format.first_line_indent = Cm(0)
                if label:
                    font(p.add_run(label), bold=True)
                font(p.add_run(text))
                md += [md_prefix + (f'**{label}**' if label else '') + text, '']
            if block.get('keep_together'):
                p.paragraph_format.keep_together = True
            if block.get('keep_with_next'):
                p.paragraph_format.keep_with_next = True

    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.paragraph_format.first_line_indent = Cm(0)
    font(footer.add_run('第 '), 9)
    field = OxmlElement('w:fldSimple')
    field.set(qn('w:instr'), 'PAGE')
    run = OxmlElement('w:r')
    text = OxmlElement('w:t')
    text.text = '1'
    run.append(text)
    field.append(run)
    footer._p.append(field)
    font(footer.add_run(' 页'), 9)
    zoom = doc.settings.element.find(qn('w:zoom'))
    if zoom is not None:
        zoom.set(qn('w:percent'), '100')
    doc.core_properties.title = data.get('title', '病历教学作业')
    doc.core_properties.subject = '教学作业草稿'
    doc.core_properties.author = ''
    doc.core_properties.last_modified_by = ''
    doc.core_properties.comments = ''
    if docx_path:
        target = Path(docx_path)
        target.parent.mkdir(parents=True, exist_ok=True)
        doc.save(target)
    if markdown_path:
        target = Path(markdown_path)
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text('\n'.join(md), encoding='utf-8', newline='\n')
    return {'documents':len(data['documents']), 'paragraphs':len(doc.paragraphs)}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('input', type=Path, help='Reviewed casework JSON')
    parser.add_argument('--docx', type=Path)
    parser.add_argument('--markdown', type=Path)
    args = parser.parse_args()
    if not args.docx and not args.markdown:
        parser.error('Specify --docx and/or --markdown')
    print(json.dumps(export(load_case(args.input), args.docx, args.markdown), ensure_ascii=False))


if __name__ == '__main__':
    main()
