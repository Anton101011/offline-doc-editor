"""Inline src/ and vendor/ into one offline HTML file.

python build.py                         -> dist/文档编辑器.html
python build.py --check-original FILE   -> exit 0 if the build equals FILE byte for byte
"""
import base64
import pathlib
import re
import sys

ROOT = pathlib.Path(__file__).resolve().parent
OUT = ROOT / 'dist' / '文档编辑器.html'


def build() -> bytes:
    page = (ROOT / 'src/index.html').read_text(encoding='utf-8')

    def inline(m):
        kind, path = m.group(1), m.group(2)
        data = (ROOT / path).read_bytes()
        if kind == '-b64':
            return base64.b64encode(data).decode('ascii')
        text = data.decode('utf-8')
        # keep inlined JS from closing its own <script> element
        return text.replace('</script', '<\\/script') if path.endswith('.js') and '</script' in text else text

    return re.sub(r'<!--inline(-b64)?:([^>]+?)-->', inline, page).encode('utf-8')


def main():
    data = build()
    if len(sys.argv) > 2 and sys.argv[1] == '--check-original':
        orig = pathlib.Path(sys.argv[2]).read_bytes()
        if data == orig:
            print('identical')
            return
        i = next((i for i, (a, b) in enumerate(zip(data, orig)) if a != b), min(len(data), len(orig)))
        print(f'differs at byte {i} (build {len(data)} bytes, original {len(orig)} bytes)')
        print('build:', data[max(0, i - 60):i + 60])
        print('orig :', orig[max(0, i - 60):i + 60])
        sys.exit(1)
    OUT.parent.mkdir(exist_ok=True)
    OUT.write_bytes(data)
    print(f'wrote {OUT.relative_to(ROOT)} ({len(data) // 1024} KB)')


if __name__ == '__main__':
    main()
