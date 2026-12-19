"""Recover editable text from one trusted Publisher file, without recreating its layout."""
import argparse
import csv
import re
import shutil
import tempfile
from pathlib import Path
from xml.etree import ElementTree as ET

from docx import Document
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.shared import Inches, Pt, RGBColor

from check_pub import convert, pdf, words


def plain(node):
    value = node.text or ''
    for child in node:
        name = child.tag.split('}')[-1]
        if name == 's':
            value += ' ' * int(child.get('{urn:oasis:names:tc:opendocument:xmlns:text:1.0}c', 1))
        elif name in ('tab', 'line-break'):
            value += '\t' if name == 'tab' else '\n'
        else:
            value += plain(child)
        value += child.tail or ''
    return value


def position(frame):
    svg = '{urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0}'
    def cm(axis):
        size = re.fullmatch(r'(-?[\d.]+)(cm|mm|in|pt)', frame.get(svg + axis, ''))
        if not size:
            return 0
        return float(size[1]) * {'cm': 1, 'mm': .1, 'in': 2.54, 'pt': 2.54 / 72}[size[2]]
    return cm('y'), cm('x')


def draft(drawing, dest):
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Inches(8.5), Inches(11)
    section.left_margin = section.right_margin = Inches(1)
    section.top_margin = section.bottom_margin = Inches(1)
    body = doc.styles['Normal']
    body.font.name, body.font.size = 'Times New Roman', Pt(12)
    body.paragraph_format.space_after = Pt(6)
    body.paragraph_format.line_spacing = 1.1
    body.paragraph_format.tab_stops.add_tab_stop(Inches(6.4), WD_TAB_ALIGNMENT.RIGHT)
    head = doc.styles['Heading 1']
    head.font.name, head.font.size = 'Times New Roman', Pt(15)
    head.font.color.rgb = RGBColor(0, 0, 0)
    head.paragraph_format.space_before = Pt(12)
    pages = []
    for i, page in enumerate(ET.parse(drawing).findall('.//{*}drawing/{*}page'), 1):
        doc.add_heading(f'Source page {i}', 1)
        # Keep paragraphs from each text box together in the reading sequence.
        blocks = [box for box in page.iter() if box.find('./{*}p') is not None]
        parents = {child: frame for frame in page.iter() for child in frame}
        def location(box):
            while box is not page and not box.tag.endswith('}frame'):
                box = parents[box]
            return position(box)

        text = []
        for box in sorted(blocks, key=location):
            for p in box.findall('./{*}p'):
                line = plain(p).strip()
                if line:
                    text.append(doc.add_paragraph(line).text)
        pages.append(text)
    if not any(pages):
        raise ValueError('No editable paragraphs found. Check the original or try OCR.')
    doc.save(dest)
    return pages


FIELDS = ['Source page', 'Reference', 'Paragraphs', 'Unmatched PDF words', 'Review']


def recover(office, root, src, dest):
    dest.mkdir(parents=True, exist_ok=False)
    with tempfile.TemporaryDirectory(dir=root) as tmp:
        work = Path(tmp)
        drawing = convert(office, root, src, work, 'fodg')
        ref = src.with_suffix('.pdf')
        baseline = 'Sibling PDF (verify version)'
        if not ref.is_file():
            ref = convert(office, root, src, work, 'pdf')
            baseline = 'LibreOffice import only'
        shutil.copyfile(ref, dest / 'reference.pdf')
        pages = draft(drawing, dest / src.with_suffix('.docx').name)
        rows = []
        with pdf.PdfDocument(ref) as source:
            for i in range(max(len(source), len(pages))):
                if i >= min(len(source), len(pages)):
                    rows.append([i + 1, baseline, '', '', 'Source page count mismatch'])
                    continue
                page = source[i]
                before = words(page.get_textpage().get_text_range())
                page.close()
                missing = sum((before - words('\n'.join(pages[i]))).values())
                review = 'Check reading order'
                if not pages[i]:
                    review = 'No editable paragraphs'
                elif not before:
                    review = 'No PDF text for comparison'
                elif missing:
                    review = 'Check unmatched words and reading order'
                rows.append([i + 1, baseline, len(pages[i]), missing if before else '', review])
        return rows


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('publication', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument('--office', default=shutil.which('soffice') or
                        r'C:\Program Files\LibreOffice\program\soffice.com')
    args = parser.parse_args()
    src, out = args.publication.resolve(), args.output.resolve()
    if not src.is_file() or src.suffix.lower() != '.pub' or out.exists():
        parser.error('Choose one .pub file and a new output folder.')
    with tempfile.TemporaryDirectory() as tmp:
        rows = recover(args.office, Path(tmp), src, out)
    with (out / 'word-review.csv').open('w', encoding='utf-8-sig', newline='') as report:
        csv.writer(report).writerows([FIELDS, *rows])
    print(f'Check {out / "word-review.csv"} and compare the Word text with reference.pdf.')
