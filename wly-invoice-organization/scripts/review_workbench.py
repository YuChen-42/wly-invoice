"""Render the offline review entry point from the normalized Skill result."""

from base64 import b64encode
from hashlib import sha256
import json
from pathlib import PurePosixPath
import re
import shutil

from workbook import BATCH_NUMBER, DUPLICATE_ISSUE, EDITABLE, INCLUDE, RECORD_GROUP, REVIEW, REVIEW_FIELDS, evidence_link_target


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


def read_preloaded(path):
    if not path.is_file():
        return {}
    with path.open(encoding='utf-8') as stream:
        slot = '<script id="preloaded-review" type="application/json">'
        for line in stream:
            if slot in line:
                return json.loads(line.split(slot, 1)[1].split('</script>', 1)[0])
    return {}


def review_payload(canonical, workbook, output, workbook_name, *, previous=None, evidence_root=None,
                   preview_directory='preview'):
    sources = {}
    previous = previous or {}
    prior_sources = previous.get('sources', {})
    for source_id, data in canonical['sources'].items():
        source = sources[source_id] = dict(data)
        path = source['path']
        suffix = PurePosixPath(path).suffix.lower()
        asset = output / path
        if evidence_root is not None and not asset.is_file():
            asset = evidence_root / path
        preview_folder = output / preview_directory / source_id
        prior = prior_sources.get(source_id, {})
        prior_pages = prior.get('pages') or []
        if not path:
            resource = {'error': '此记录没有可用的证据文件。'}
        elif (evidence_root is not None and prior.get('path') == path and prior_pages
              and all(PurePosixPath(page).parts[:-1] == (*PurePosixPath(preview_directory).parts, source_id)
                      and (evidence_root / page).is_file() for page in prior_pages)):
            from invoice import safe_evidence

            for relative in prior_pages:
                destination = output / relative
                destination.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(safe_evidence(evidence_root, relative), destination)
            resource = {'pages': prior_pages}
        elif suffix == '.pdf' or suffix in IMAGE_CONVERSIONS:
            convert = pdf_previews if suffix == '.pdf' else image_previews
            resource = convert(asset, preview_folder)
            if 'pages' in resource:
                resource['pages'] = [preview_directory + page[len('preview'):] for page in resource['pages']]
        elif suffix == '.ofd':
            resource = {'error': '请通过 Excel 源文件链接打开 OFD 原件。'}
        else:
            resource = {'pages': [path]}
        source.update(resource)
    dataset = sha256(workbook).hexdigest()
    predecessors = [previous.get('datasetId'), *previous.get('previousDatasets', [])]
    return {
        'schema': 1,
        'datasetId': dataset,
        **({'previousDatasets': list(dict.fromkeys(value for value in predecessors
              if isinstance(value, str) and re.fullmatch(r'[a-f0-9]{64}', value) and value != dataset))}
           if previous else {}),
        'workbookName': workbook_name,
        'records': review_records(canonical),
        'sources': sources,
    }


def review_records(canonical):
    records = []
    for kind, rows in canonical['records'].items():
        for record in rows:
            cells, entry = record['cells'], record['entry']
            fields = {field: header for field, header in REVIEW_FIELDS[kind].items()
                      if field in record['excel']['cells']}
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
                **({'batch': cells[BATCH_NUMBER], 'duplicateGroup': cells[RECORD_GROUP],
                    'duplicateIssue': cells[DUPLICATE_ISSUE], 'included': cells[INCLUDE]}
                   if BATCH_NUMBER in cells else {}),
            })
    return records


def render_preloaded_workbench(template, destination, canonical, workbook, output, workbook_name, *,
                              previous=None, evidence_root=None):
    html = template.read_text(encoding='utf-8')
    if html.count(PAYLOAD_SLOT) != 1 or html.count(WORKBOOK_SLOT) != 1:
        raise ValueError('审核工作台模板缺少唯一的数据注入位置')
    preview_directory = f'{destination.parent.name}/preview' if workbook_name == '完成表.xlsx' else 'preview'
    payload = review_payload(canonical, workbook, output, workbook_name, previous=previous,
                             evidence_root=evidence_root, preview_directory=preview_directory)
    # Prevent source text such as </script> from closing the JSON container.
    data = json.dumps(payload, ensure_ascii=False, allow_nan=False, separators=(',', ':')).replace('<', '\\u003c')
    xlsx = b64encode(workbook).decode('ascii')
    # Inject XLSX first so marker-like strings in invoice fields cannot be replaced.
    html = html.replace(WORKBOOK_SLOT, WORKBOOK_SLOT.replace('></script>', f'>{xlsx}</script>'))
    html = html.replace(PAYLOAD_SLOT, PAYLOAD_SLOT.replace('></script>', f'>{data}</script>'))
    destination.write_text(html, encoding='utf-8')
