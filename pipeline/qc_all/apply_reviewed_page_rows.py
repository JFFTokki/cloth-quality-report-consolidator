"""Replay source-backed page corrections before business mapping and export.

Input is an auditable list of pdf_id/page/pdf_sha256/rows records. Existing
parser output is retained in a backup directory, and PDF hashes are verified.
"""
import argparse
import hashlib
import json
from pathlib import Path
from pipeline_versions import TABLE_PARSER_VERSION


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('work_dir', type=Path)
    parser.add_argument('reviews', nargs='+', type=Path)
    args = parser.parse_args()
    work = args.work_dir
    manifest = {m['pdf_id']: m for m in json.loads((work / 'download_manifest.json').read_text())}
    docs = {d['url']: d for d in json.loads((work / 'pdf_text.json').read_text())}
    source = json.loads((work / 'source_records.json').read_text())['selected_records']
    by_pdf = {}
    for path in args.reviews:
        content = json.loads(path.read_text())
        reviews = content.get('pages', []) if isinstance(content, dict) else content
        for review in reviews:
            m = manifest[review['pdf_id']]
            if isinstance(content, dict) and content.get('adapter') == 'native-chemical-appendices-v1':
                review['pdf_sha256'] = m['sha256']
                review['mode'] = 'replace_tables'
            actual_hash = hashlib.sha256(Path(m['path']).read_bytes()).hexdigest()
            if actual_hash != review['pdf_sha256'] or actual_hash != m['sha256']:
                raise ValueError(f"PDF changed: {m['path']}")
            if not 1 <= review['page'] <= m['page_count']:
                raise ValueError('Page out of bounds')
            review['review_source'] = str(path.resolve())
            by_pdf.setdefault(m['url'], []).append(review)
    backup = work / ('table_items_before_page_review_' + TABLE_PARSER_VERSION)
    backup.mkdir(exist_ok=True)
    total_added = 0
    for m in manifest.values():
        path = work / 'table_items_results' / (hashlib.sha1(m['url'].encode()).hexdigest() + '.json')
        payload = json.loads(path.read_text())
        prior = backup / path.name
        if not prior.exists():
            prior.write_bytes(path.read_bytes())
        # Replay from the preserved parser output so repeated runs are idempotent.
        payload = json.loads(prior.read_text())
        doc = docs[m['url']]
        rows = payload['rows']
        for r in rows:
            r['report_no'] = doc['report_no']
        for review in by_pdf.get(m['url'], []):
            if review.get('mode', 'replace_page') == 'replace_page':
                rows = [r for r in rows if r['page'] != review['page']]
            elif review['mode'] == 'replace_tables':
                reviewed_tables = {r['table'] for r in review['rows']}
                rows = [r for r in rows if not (r['page'] == review['page'] and r.get('table') in reviewed_tables)]
            for rec in source:
                if m['url'] not in rec.get('urls', []):
                    continue
                for color in rec.get('selected_colors') or ['未标明颜色']:
                    for reviewed_row in review['rows']:
                        row = {key: '' for key in ['result_detail', 'item_detail', 'cas_number', 'detection_limit']}
                        row.update({key: rec.get(key, '') for key in ['sku', 'source_workbook', 'source_sheet', 'source_row', 'source_cell', 'sample_type', 'subcategory']})
                        row.update(source_order_no=rec.get('order_no', ''), color=color, url=m['url'], report_no=doc['report_no'], page=review['page'], table=1)
                        row.update(reviewed_row)
                        row.setdefault('item', row['raw_item'])
                        row.setdefault('verdict_raw', row.get('verdict', ''))
                        row['page_review_evidence'] = {key: review[key] for key in ['pdf_sha256', 'page', 'review_source']}
                        rows.append(row)
                        total_added += 1
        # A supplied PDF may bind several reports; preserve each page's heading.
        for row in rows:
            per_page = doc.get('reviewed_page_report_numbers') or {}
            row['report_no'] = per_page.get(str(row['page']), row['report_no'])
        payload['rows'] = sorted(rows, key=lambda r: r['page'])
        payload['stats']['rows'] = len(rows)
        payload['reviewed_pages'] = [r['page'] for r in by_pdf.get(m['url'], [])]
        path.write_text(json.dumps(payload, ensure_ascii=False))
    with (work / 'table_items_rows.jsonl').open('w') as handle:
        for path in sorted((work / 'table_items_results').glob('*.json')):
            for row in json.loads(path.read_text())['rows']:
                handle.write(json.dumps(row, ensure_ascii=False) + '\n')
    print(json.dumps({'reviewed_pdfs': len(by_pdf), 'source_rows_applied': total_added, 'backups': str(backup)}, ensure_ascii=False))


if __name__ == '__main__':
    main()
