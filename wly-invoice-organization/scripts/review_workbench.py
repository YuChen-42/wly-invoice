"""Render the offline review entry point from the normalized Skill result."""

from base64 import b64encode
from hashlib import sha256
import json
from pathlib import PurePosixPath

from workbook import EDITABLE, REVIEW, REVIEW_FIELDS, evidence_link_target


PAYLOAD_SLOT = '<script id="preloaded-review" type="application/json"></script>'
WORKBOOK_SLOT = '<script id="preloaded-xlsx" type="application/octet-stream"></script>'
IMAGE_CONVERSIONS = {'.tif', '.tiff', '.heic', '.heif'}


def pdf_previews(source, folder):
    import pypdfium2 as pdfium

    pages = []
    try:
        with pdfium.PdfDocument(source) as document:
            folder.mkdir(parents=True, exist_ok=True)
            for index in range(len(document)):
                page = document[index]
                try:
                    width, height = page.get_size()
                    scale = min(3, 4096 / max(width, height), (10_000_000 / (width * height)) ** 0.5)
                    bitmap = page.render(scale=scale, rev_byteorder=True)
                    try:
                        name = f'{index + 1}.png'
                        bitmap.to_pil().save(folder / name)
                        pages.append(name)
                    finally:
                        bitmap.close()
                finally:
                    page.close()
        if not pages:
            raise ValueError('PDF 没有可预览页面')
    except (OSError, ValueError, pdfium.PdfiumError) as error:
        # Corrupt or password-protected source files still have review records and Excel links.
        for path in folder.glob('*.png'):
            path.unlink()
        return {'error': f'PDF 页面转换失败：{getattr(error, "strerror", None) or error}'}
    return {'pages': [f'preview/{folder.name}/{name}' for name in pages]}


def image_previews(source, folder):
    from PIL import Image, ImageOps, ImageSequence

    if source.suffix.lower() in {'.heic', '.heif'}:
        from pillow_heif import register_heif_opener

        register_heif_opener()

    pages = []
    try:
        with Image.open(source) as image:
            folder.mkdir(parents=True, exist_ok=True)
            for index, frame in enumerate(ImageSequence.Iterator(image), 1):
                with ImageOps.exif_transpose(frame) as oriented:
                    oriented.thumbnail((4096, 4096))
                    name = f'{index}.png'
                    with oriented.convert('RGBA') as converted:
                        converted.save(folder / name)
                    pages.append(f'preview/{folder.name}/{name}')
    except (OSError, ValueError, SyntaxError, Image.DecompressionBombError) as error:
        for path in folder.glob('*.png'):
            path.unlink()
        return {'error': f'图片转换失败：{getattr(error, "strerror", None) or type(error).__name__}'}
    return {'pages': pages}


def review_payload(canonical, workbook, output, workbook_name):
    for source_id, source in canonical['sources'].items():
        path = source['path']
        suffix = PurePosixPath(path).suffix.lower()
        if not path:
            resource = {'error': '此记录没有可用的证据文件。'}
        elif suffix == '.pdf':
            resource = pdf_previews(output / path, output / 'preview' / source_id)
        elif suffix in IMAGE_CONVERSIONS:
            resource = image_previews(output / path, output / 'preview' / source_id)
        else:
            resource = {'pages': [path]}
        source.update(resource)
    records = []
    for kind, rows in canonical['records'].items():
        fields = REVIEW_FIELDS[kind]
        for record in rows:
            cells, entry = record['cells'], record['entry']
            path = record['source']['path']
            records.append({
                'key': f"{kind}:{cells['记录编号']}",
                'id': cells['记录编号'],
                'kind': kind,
                'source': cells.get('来源文件编号', cells['记录编号']),
                'sourceId': entry['id'],
                'target': evidence_link_target(path).replace('/', '\\') if path else '',
                'split': cells.get('订单拆分状态') == '待人工拆分',
                'original': {field: cells[EDITABLE[kind][header]] for field, header in fields.items()},
                'values': {field: cells[header] for field, header in fields.items()},
                'status': cells[REVIEW],
                'unknown': record['unknown'],
                'excel': record['excel'],
            })
    return {
        'schema': 1,
        'datasetId': sha256(workbook).hexdigest(),
        'workbookName': workbook_name,
        'records': records,
        'sources': canonical['sources'],
    }


def render_preloaded_workbench(template, destination, canonical, workbook, output, workbook_name):
    html = template.read_text(encoding='utf-8')
    if html.count(PAYLOAD_SLOT) != 1 or html.count(WORKBOOK_SLOT) != 1:
        raise ValueError('审核工作台模板缺少唯一的数据注入位置')
    payload = review_payload(canonical, workbook, output, workbook_name)
    # Prevent source text such as </script> from closing the JSON container.
    data = json.dumps(payload, ensure_ascii=False, allow_nan=False, separators=(',', ':')).replace('<', '\\u003c')
    xlsx = b64encode(workbook).decode('ascii')
    # Inject XLSX first so marker-like strings in invoice fields cannot be replaced.
    html = html.replace(WORKBOOK_SLOT, WORKBOOK_SLOT.replace('></script>', f'>{xlsx}</script>'))
    html = html.replace(PAYLOAD_SLOT, PAYLOAD_SLOT.replace('></script>', f'>{data}</script>'))
    destination.write_text(html, encoding='utf-8')
