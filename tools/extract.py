"""One-time: split the original single-file editor into src/ and vendor/.

Usage: python tools/extract.py <original.html> <repo root>
"""
import base64
import pathlib
import re
import sys

src, root = pathlib.Path(sys.argv[1]), pathlib.Path(sys.argv[2])
html = src.read_text(encoding='utf-8')

# Order of blocks in the original file -> (target file, encoding)
targets = [
    ('vendor/pdf_viewer.css', 'raw'),
    ('src/style.css', 'raw'),
    ('vendor/pdf-lib.min.js', 'raw'),
    ('vendor/pdf.min.js', 'raw'),
    ('vendor/fflate.min.js', 'raw'),
    ('vendor/pdf.worker.min.js', 'b64'),
    ('vendor/assets.json', 'json'),
    ('src/app.js', 'raw'),
]
blocks = list(re.finditer(r'(<(style|script)[^>]*>)(.*?)(</\2>)', html, re.S))
assert len(blocks) == len(targets), f'expected {len(targets)} blocks, found {len(blocks)}'

out, pos = [], 0
for m, (path, enc) in zip(blocks, targets):
    out.append(html[pos:m.start(3)])
    body = m.group(3)
    f = root / path
    f.parent.mkdir(parents=True, exist_ok=True)
    if enc == 'b64':
        f.write_bytes(base64.b64decode(body))
        out.append(f'<!--inline-b64:{path}-->')
    else:
        f.write_bytes(body.encode('utf-8'))
        out.append(f'<!--inline:{path}-->')
    pos = m.end(3)
out.append(html[pos:])
(root / 'src/index.html').write_bytes(''.join(out).encode('utf-8'))
print('extracted', len(blocks), 'blocks')
