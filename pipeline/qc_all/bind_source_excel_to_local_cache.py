"""Bind a supplied source workbook index to already reviewed local PDF caches.

Match unique decoded filenames, verify local SHA-256 and report SKU evidence,
then replay each PDF's extraction for every current source/color relationship.
The old run is read-only; ambiguity or missing files stops the binding.
"""
import argparse
import copy
import hashlib
import json
from collections import defaultdict
from pathlib import Path
from urllib.parse import unquote, urlparse

SOURCE_FIELDS = {
    'sku', 'subcategory', 'color', 'source_order_no', 'source_workbook',
    'source_sheet', 'source_row', 'source_cell', 'sample_type',
    'source_relationship_id', 'source_binding_note', 'source_binding_evidence',
}


def read(path):
    return json.loads(path.read_text(encoding='utf-8'))


def write_new(path, payload):
    with path.open('x', encoding='utf-8') as handle:
        json.dump(payload, handle, ensure_ascii=False, indent=2)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('previous_run', type=Path)
    parser.add_argument('new_run', type=Path)
    args = parser.parse_args()
    previous, work = args.previous_run.resolve(), args.new_run.resolve()
    if previous == work:
        raise ValueError('Use a new run directory')
    source = read(work / 'source_records.json')
    manifest = read(previous / 'download_manifest.json')
    docs = {doc['url']: doc for doc in read(previous / 'pdf_text.json')}
    old_records = defaultdict(list)
    for rec in read(previous / 'source_records.json')['selected_records']:
        for url in rec['urls']:
            old_records[url].append(rec)
    files = defaultdict(list)
    for entry in manifest:
        files[Path(entry['path']).name].append(entry)
    by_url = defaultdict(list)
    for rec in source['selected_records']:
        for url in rec['urls']:
            by_url[url].append(rec)
    outputs, document_outputs, cache_outputs, bindings = [], [], {}, []
    matched_old = set()
    for url, records in by_url.items():
        filename = unquote(Path(urlparse(url).path).name)
        candidates = files[filename]
        if len(candidates) != 1:
            raise ValueError(f'Expected one local file for {filename}; got {len(candidates)}')
        entry = candidates[0]
        digest = hashlib.sha256(Path(entry['path']).read_bytes()).hexdigest()
        if digest != entry['sha256']:
            raise ValueError(f'Local PDF changed: {entry["path"]}')
        old_url = entry['url']
        doc = copy.deepcopy(docs[old_url])
        for rec in records:
            if rec['sku'] not in doc.get('report_product_codes', []):
                raise ValueError(f'Source/report SKU conflict: {filename}: {rec["sku"]}')
        matched_old.add(old_url)
        outputs.append({**entry, 'url': url, 'final_url': url, 'status': 'cached',
                        'original_local_url': old_url,
                        'acquisition_method': 'source_excel_link_matched_user_supplied_pdf',
                        'source_binding_basis': 'unique exact decoded filename; local SHA-256 unchanged; report SKU verified'})
        doc.update(url=url, original_local_url=old_url,
                   source_binding_previous_records=old_records[old_url])
        document_outputs.append(doc)
        old_cache = previous / 'table_items_results' / (hashlib.sha1(old_url.encode()).hexdigest() + '.json')
        cache = read(old_cache)
        if cache.get('pdf_sha256') != digest:
            raise ValueError(f'Cached PDF identity mismatch: {filename}')
        base_rows = []
        seen = set()
        for row in cache['rows']:
            base = {key: value for key, value in row.items() if key not in SOURCE_FIELDS}
            identity = json.dumps(base, ensure_ascii=False, sort_keys=True)
            if identity not in seen:
                seen.add(identity)
                base_rows.append(base)
        new_rows = []
        for rec in records:
            prior_colors = sorted({c for r in old_records[old_url] for c in r.get('selected_colors', [])})
            prior_types = sorted({r.get('sample_type', '') for r in old_records[old_url]})
            notes = []
            if set(prior_colors) != set(rec['selected_colors']):
                notes.append(f"来源表颜色：{rec['color_raw'] or '未标明颜色'}；报告正文提取颜色：{'、'.join(prior_colors)}")
            if prior_types != [rec['sample_type']]:
                notes.append(f"来源表样品类型：{rec['sample_type']}；报告正文提取样品类型：{'、'.join(prior_types)}")
            note = '来源核对：' + '；'.join(notes) + '。业务归属按来源Excel保留。' if notes else ''
            binding = {
                'source_workbook': rec['source_workbook'], 'source_sheet': rec['source_sheet'],
                'source_row': rec['source_row'], 'source_cell': rec['source_cell'],
                'source_order_no': rec['order_no'], 'url': url, 'local_path': entry['path'],
                'pdf_sha256': digest, 'pdf_id': entry['pdf_id'], 'previous_local_url': old_url,
                'sku': rec['sku'], 'selected_colors': rec['selected_colors'],
                'source_sample_type': rec['sample_type'], 'previous_colors': prior_colors,
                'previous_sample_types': prior_types, 'note': note,
                'base_extracted_rows': len(base_rows),
            }
            bindings.append(binding)
            for color in rec['selected_colors']:
                for base in base_rows:
                    row = {**base, 'url': url, 'source_order_no': rec['order_no'], 'color': color,
                           'source_binding_note': note, 'source_binding_evidence': binding}
                    row.update({key: rec.get(key, '') for key in SOURCE_FIELDS
                                if key in {'sku', 'subcategory', 'source_workbook', 'source_sheet', 'source_row', 'source_cell', 'sample_type'}})
                    new_rows.append(row)
        cache = {**cache, 'url': url, 'rows': new_rows,
                 'stats': {**cache['stats'], 'rows': len(new_rows)},
                 'source_binding_prior_cache': str(old_cache)}
        cache_outputs[hashlib.sha1(url.encode()).hexdigest() + '.json'] = cache
    if matched_old != {m['url'] for m in manifest}:
        raise ValueError('The source workbook does not cover every prior local PDF')
    for name in ('download_manifest.json', 'pdf_text.json', 'source_binding_audit.json', 'table_items_rows.jsonl', 'table_items_results'):
        if (work / name).exists():
            raise FileExistsError(f'Refusing to overwrite {work / name}')
    (work / 'table_items_results').mkdir()
    write_new(work / 'download_manifest.json', outputs)
    write_new(work / 'pdf_text.json', document_outputs)
    for name, cache in cache_outputs.items():
        write_new(work / 'table_items_results' / name, cache)
    with (work / 'table_items_rows.jsonl').open('x', encoding='utf-8') as handle:
        for cache in cache_outputs.values():
            for row in cache['rows']:
                handle.write(json.dumps(row, ensure_ascii=False) + '\n')
    audit = {'source_workbook_sha256': {path: hashlib.sha256(Path(path).read_bytes()).hexdigest()
                                      for path in source['source_workbooks']},
             'prior_run': str(previous), 'source_records': len(source['selected_records']),
             'pdfs': len(outputs), 'relationships_after_color_split': sum(len(b['selected_colors']) for b in bindings),
             'different_source_assignments': sum(bool(b['note']) for b in bindings), 'bindings': bindings}
    write_new(work / 'source_binding_audit.json', audit)
    print(json.dumps({k: v for k, v in audit.items() if k != 'bindings'}, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
