"""Generate an actual Skill workbook and local evidence with no private inputs."""

from argparse import Namespace
from pathlib import Path
import struct
import subprocess
import sys
import zlib

from pypdf import PdfReader, PdfWriter

SKILL = Path(__file__).resolve().parents[2] / 'wly-invoice-organization'
sys.path.insert(0, str(SKILL / 'scripts'))
from invoice import finish, prepare, preview, save_json, scan, verify


def png(height=580):
    def chunk(kind, content):
        return (struct.pack('>I', len(content)) + kind + content
                + struct.pack('>I', zlib.crc32(kind + content)))

    width = 360
    rows = []
    for y in range(height):
        color = (42, 81, 102) if y % 580 < 70 else (246, 249, 251) if y % 580 < 290 else (226, 236, 242)
        rows.append(b'\0' + bytes(color) * width)
    return (b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>2I5B', width, height, 8, 2, 0, 0, 0))
            + chunk(b'IDAT', zlib.compress(b''.join(rows))) + chunk(b'IEND', b''))


def main(root, business_review=False):
    source = root / 'input'
    source.mkdir(parents=True)
    (source / '00 订单截图.png').write_bytes(png(1500))
    (source / '01 多页').mkdir()
    (source / '02 单页').mkdir()
    (source / '03 待审核发票').mkdir()
    sample = SKILL / 'assets/invoice-templates/electronic-ordinary-invoice/sample-redacted.pdf'
    name = '中文 发票 #%&.pdf'
    writer = PdfWriter()
    page = PdfReader(sample).pages[0]
    writer.add_page(page)
    writer.add_page(page)
    writer.write(source / '01 多页' / name)
    (source / '02 单页' / name).write_bytes(sample.read_bytes())
    (source / '03 待审核发票' / '不通过回归.pdf').write_bytes(sample.read_bytes())
    (source / '04 待分类.png').write_bytes(png())
    if business_review:
        from PIL import Image
        from pillow_heif import from_pillow

        with Image.new('RGB', (240, 320), '#f3f6fa') as first, Image.new('RGB', (320, 240), '#deebf2') as second:
            first.save(source / '05 多帧订单.tiff', save_all=True, append_images=[second])
            from_pillow(first).save(str(source / '06 手机截图.heic'))

    run = root / 'run'
    manifest = scan(Namespace(input=source, run=run, output_parent=root / 'output'))
    classifications, parsed = {}, {}
    for entry in manifest['files']:
        ident = entry['id']
        path = entry['path']
        if path.startswith('00'):
            classifications[ident] = {'kind': 'screenshot'}
            parsed[ident] = {'platform': '示例平台', 'orders': [
                {'amount': '0.10', 'merchant': '示例店铺', 'products': ['笔记本', '办公用品'], 'boundary': '0-290'},
                {'amount': None, 'merchant': '第二店铺', 'products': ['文件夹'], 'boundary': '290-580',
                 'reason': '截图下半部未显示实付金额'},
            ]}
        elif path.endswith('.pdf'):
            classifications[ident] = {'kind': 'invoice'}
            is_first = path.startswith('01')
            items = ['文具', '办公耗材']
            if is_first:
                items.extend(['货号' + 'AB1234' * 15, *[f'采购明细第 {index} 项' for index in range(1, 9)]])
            parsed[ident] = {'number': f'{int(path[:2]) + 1:05d}',
                             'items': items, 'amount': '125.30' if is_first else '0.07'}
        elif path.endswith(('.heic', '.tiff')):
            nonstandard = path.endswith('.tiff')
            classifications[ident] = {'kind': 'nonstandard' if nonstandard else 'screenshot'}
            parsed[ident] = {'platform': '示例平台', 'orders': [
                {'amount': '0.09', 'merchant': '示例店铺', 'products': ['商品'], 'business_type': '商品采购'},
            ]}
            if nonstandard:
                parsed[ident]['orders'].append({'amount': None, 'merchant': '第二店铺', 'products': ['另一商品']})
        else:
            classifications[ident] = {'kind': 'unclassified', 'reason': '测试待分类图片'}
    classification = run / 'classification.json'
    results = run / 'parsed.json'
    save_json(classification, classifications)
    save_json(results, parsed)
    prepare(Namespace(run=run, classification=classification))
    if business_review:
        subprocess.run([sys.executable, '-B', str(SKILL / 'scripts' / 'invoice.py'), 'preview',
                        '--run', str(run), '--parsed', str(results)], check=True, stdout=subprocess.DEVNULL)
    else:
        preview(Namespace(run=run, parsed=results, review_compatible=True))
    final = finish(Namespace(run=run))
    assert verify(Namespace(run=run)) == final
    assert 'review_workbench_import' in final
    print(final['workbook'])


if __name__ == '__main__':
    main(Path(sys.argv[1]).resolve(), '--business-review' in sys.argv[2:])
