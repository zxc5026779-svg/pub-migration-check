"""Offline single-file trial. Requires LibreOffice, Python 3.10+ and pypdfium2."""
import argparse
import csv
import re
import shutil
import subprocess
import tempfile
import zipfile
from collections import Counter
from pathlib import Path
from xml.etree import ElementTree as ET

import pypdfium2 as pdf


def convert(office, root, src, folder, fmt):
    folder.mkdir(exist_ok=True)
    dest = folder / src.with_suffix('.' + fmt).name
    run = subprocess.run([office, '-env:UserInstallation=' + (root / 'profile').as_uri(),
                          '--headless', '--norestore', '--convert-to', fmt,
                          '--outdir', folder, src], capture_output=True, timeout=180)
    if run.returncode or not dest.is_file():
        raise ValueError(f'LibreOffice failed to create {fmt}')
    return dest


def words(text):
    return Counter(re.findall(r'\w+', text.casefold()))


def inspect(reference, rendered, deck):
    with zipfile.ZipFile(deck) as z:
        slides = [n for n in z.namelist() if re.fullmatch(r'ppt/slides/slide\d+\.xml', n)]
        count = len(slides)
        runs = [ET.fromstring(z.read(f'ppt/slides/slide{i}.xml')).findall('.//{*}t')
                for i in range(1, count + 1)]
    with pdf.PdfDocument(reference) as a, pdf.PdfDocument(rendered) as b:
        for i in range(max(len(a), len(b), count)):
            if i >= min(len(a), len(b), count):
                yield i + 1, '', '', '', 'Page count mismatch'
                continue
            left, right = a[i], b[i]
            original, result = [p.get_textpage().get_text_range() for p in (left, right)]
            missing = sum((words(original) - words(result)).values())
            editable = sum(bool(t.text and t.text.strip()) for t in runs[i])
            flags = []
            if missing:
                flags.append('Check missing or reflowed words')
            if not editable:
                flags.append('No slide text runs found')
            x, y = [p.render(scale=1, grayscale=True) for p in (left, right)]
            change = ''
            if (x.width, x.height) != (y.width, y.height):
                flags.append('Page dimensions differ')
            else:
                changed = sum(abs(v - w) > 32 for v, w in zip(bytes(x.buffer), bytes(y.buffer)))
                change = round(100 * changed / (x.width * x.height), 2)
                if change >= 2:
                    flags.append('Compare layout')
            yield i + 1, editable, missing, change, ' / '.join(flags) or 'Spot check'
            left.close()
            right.close()


def migrate(office, root, src, dest):
    dest.mkdir(parents=True, exist_ok=False)
    with tempfile.TemporaryDirectory(dir=root) as tmp:
        work = Path(tmp)
        drawing = convert(office, root, src, work, 'fodg')
        xml = drawing.read_text(encoding='utf-8')
        if '<office:drawing>' not in xml:
            raise ValueError('Unexpected drawing format')
        slides = drawing.with_suffix('.fodp')
        slides.write_text(xml.replace('office:drawing>', 'office:presentation>')
                          .replace('application/vnd.oasis.opendocument.graphics"',
                                   'application/vnd.oasis.opendocument.presentation"', 1),
                          encoding='utf-8')
        deck = convert(office, root, slides, work, 'pptx')
        reference = src.with_suffix('.pdf')
        baseline = 'Sibling PDF (verify version)'
        if not reference.exists():
            reference = convert(office, root, src, work, 'pdf')
            baseline = 'LibreOffice import only'
        rendered = convert(office, root, deck, work / 'render', 'pdf')
        rows = list(inspect(reference, rendered, deck))
        shutil.copyfile(deck, dest / deck.name)
        shutil.copyfile(drawing, dest / drawing.name)
        shutil.copyfile(reference, dest / 'reference.pdf')
        shutil.copyfile(rendered, dest / 'converted.pdf')
        return [(baseline, *row) for row in rows]


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('publication', type=Path)
    parser.add_argument('output', type=Path, help='A new folder')
    parser.add_argument('--office', default=shutil.which('soffice') or
                        r'C:\Program Files\LibreOffice\program\soffice.com')
    args = parser.parse_args()
    src, out = args.publication.resolve(), args.output.resolve()
    if not src.is_file() or src.suffix.lower() != '.pub' or out.exists():
        parser.error('Choose one .pub file and a new output folder.')
    with tempfile.TemporaryDirectory() as tmp:
        rows = migrate(args.office, Path(tmp), src, out)
    with (out / 'review.csv').open('w', encoding='utf-8-sig', newline='') as report:
        writer = csv.writer(report)
        writer.writerow(['Reference', 'Page', 'Text runs', 'Missing word count',
                         'Changed pixels %', 'Review'])
        writer.writerows(rows)
    print(f'Open {out / "review.csv"} and compare the two PDFs.')


if __name__ == '__main__':
    main()
