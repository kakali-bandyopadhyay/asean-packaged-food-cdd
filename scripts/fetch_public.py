"""Fetch registered public observations and compare them with the curated file.

The command is read-only with respect to CSV files. ``--save-raw`` only saves
the unmodified HTTP response under data/public/raw.
"""
import argparse
import csv
import json
import math
import re
import sys
import time
from datetime import date
from pathlib import Path
from urllib.error import URLError
from urllib.parse import urlencode
from urllib.request import Request, urlopen

ROOT = Path(__file__).resolve().parents[1]
PUBLIC = ROOT / 'data' / 'public'
HEADER = ['id', 'metric', 'country', 'year', 'value', 'unit', 'currency', 'source_name', 'url', 'publication_year', 'page_or_table', 'accessed_date']
UA = 'asean-packaged-food-cdd/0.1 (research script)'
TOLERANCE = 1e-6


class ParseError(ValueError):
    pass


def request_url(entry):
    return entry['endpoint'] + ('&' if '?' in entry['endpoint'] else '?') + urlencode(entry.get('params', {}))


def _label_for(record, entry):
    fields = entry.get('label_fields', ['DataSeries', 'Dollar', 'indicator', 'division', 'series_id'])
    for field in fields:
        if field in record and record[field] is not None:
            return str(record[field]).strip()
    return ''


def _allowed(entry, label, year):
    years = entry.get('years')
    if years is not None and year not in years:
        return False
    rows = entry.get('rows')
    return rows is None or label in rows or 'prefix' in entry


def slug(label):
    """Convert a source label to the stable id component used by registry prefixes."""
    return re.sub(r'[^a-z0-9]+', '_', str(label).lower()).strip('_')


def records_for(method, payload, entry):
    """Parse a source payload into (label, year, value) observations."""
    out = []
    if method == 'worldbank_api':
        if not isinstance(payload, list) or len(payload) < 2 or not isinstance(payload[1], list):
            raise ParseError('expected World Bank [metadata, records] JSON')
        for record in payload[1]:
            if not isinstance(record, dict) or 'date' not in record or 'value' not in record:
                raise ParseError('World Bank record missing date/value')
            if record['value'] is None:
                continue
            year, value = int(record['date']), float(record['value'])
            if _allowed(entry, _label_for(record, entry), year):
                out.append((_label_for(record, entry), year, value))
        return out

    if method == 'datagovsg_datastore':
        try:
            rows = payload['result']['records']
        except (TypeError, KeyError):
            raise ParseError('expected data.gov.sg result.records')
        if not isinstance(rows, list):
            raise ParseError('result.records must be a list')
        for record in rows:
            if not isinstance(record, dict):
                raise ParseError('record must be an object')
            label = _label_for(record, entry)
            if 'rows' in entry and 'prefix' not in entry and label not in entry['rows']:
                continue
            year_field = next((record[k] for k in ('year', 'Year', 'financial_year', 'period', 'date') if k in record), None)
            value_field = next((record[k] for k in ('value', 'Value', 'total', 'TOTAL', 'Total1', 'households', 'average_monthly_expenditure') if k in record), None)
            if year_field is None:
                columns = [k for k in record if str(k).strip().isdigit() and 1900 <= int(str(k).strip()) <= 2100]
                for key in columns:
                    raw = record[key]
                    if str(raw).strip().lower() in ('', '-', 'na', 'nan', 'none'):
                        continue
                    year, value = int(str(key).strip()), float(raw)
                    if _allowed(entry, label, year):
                        out.append((label, year, value))
                if not columns and len(entry.get('years', [])) == 1 and value_field is not None:
                    if str(value_field).strip().lower() not in ('', '-', 'na', 'nan', 'none'):
                        year, value = entry['years'][0], float(value_field)
                        if _allowed(entry, label, year):
                            out.append((label, year, value))
                continue
            match = re.search(r'(\d{4})', str(year_field))
            if not match or value_field is None:
                raise ParseError(f'unrecognized year/value in {record!r}')
            if str(value_field).strip().lower() not in ('', '-', 'na', 'nan', 'none'):
                year, value = int(match.group(1)), float(value_field)
                if _allowed(entry, label, year):
                    out.append((label, year, value))
        return out

    if method == 'opendosm_api':
        rows = payload if isinstance(payload, list) else payload.get('data') if isinstance(payload, dict) else None
        if not isinstance(rows, list):
            raise ParseError('expected OpenDOSM list or {data: list}')
        for record in rows:
            if not isinstance(record, dict):
                raise ParseError('record must be an object')
            label = _label_for(record, entry)
            period = str(record.get('date', record.get('year', '')))
            match = re.match(r'(\d{4})', period)
            if not match:
                raise ParseError('OpenDOSM record requires YYYY date/year')
            year = int(match.group(1))
            if entry['metric'] == 'food_cpi':
                div = str(record.get('division', '')).strip().lower()
                if div not in ('01', '1', 'food & non-alcoholic beverages', 'food and non-alcoholic beverages'):
                    continue
                value = record.get('index', record.get('value'))
            else:
                value = record.get('households', record.get('value', record.get('population')))
                if entry['metric'] == 'population':
                    if str(record.get('sex', 'both')).lower() not in ('both', 'overall', 'total'):
                        continue
                    if str(record.get('age', 'overall')).lower() not in ('overall', 'all', 'total'):
                        continue
                    if str(record.get('ethnicity', 'overall')).lower() not in ('overall', 'all', 'total'):
                        continue
            if value is None:
                continue
            if value is not None and _allowed(entry, label, year):
                out.append((label, year, float(value)))
        if entry['metric'] == 'food_cpi':
            from collections import defaultdict
            grouped = defaultdict(list)
            for _label, year, value in out:
                grouped[year].append(value)
            return [('01', year, sum(vals) / len(vals)) for year, vals in sorted(grouped.items()) if vals]
        return out
    raise ParseError(f'unsupported method: {method}')


def rows_from(entry, payload, url):
    """Build output rows from the single source-type parser."""
    method = entry['method']
    parsed = records_for(method, payload, entry)
    macro_path = PUBLIC / 'macro_food_fx.csv'
    with macro_path.open(encoding='utf-8-sig', newline='') as handle:
        existing_ids = {record['id'] for record in csv.DictReader(handle)}

    candidates = {}
    for label, year, value in parsed:
        if entry.get('prefix') is not None:
            stem = entry['prefix'] + slug(label)
        elif entry.get('rows'):
            stem = entry['rows'].get(label)
            if stem is None and len(entry['rows']) == 1:
                stem = next(iter(entry['rows'].values()))
            if stem is None:
                raise ParseError(f'no registry row mapping for source label {label!r}')
        else:
            stem = entry['series_id']
        identifier = f'{stem}_{year}'
        if identifier not in existing_ids:
            continue
        candidates.setdefault(identifier, []).append((label, value))

    result = []
    for identifier, observations in candidates.items():
        values = {float(value) for _, value in observations}
        if len(values) > 1:
            detail = ', '.join(f'{label!r}={value}' for label, value in observations)
            print(f'CONFLICT {identifier}: {detail}', file=sys.stderr)
            continue
        label, value = observations[0]
        result.append(_make_row(entry, int(identifier.rsplit('_', 1)[1]), float(value), url, label))
    return result


def _make_row(entry, year, value, url, label):
    if entry.get('prefix') is not None:
        stem = entry['prefix'] + slug(label)
    elif entry.get('rows'):
        stem = entry['rows'].get(label)
        if stem is None and len(entry['rows']) == 1:
            stem = next(iter(entry['rows'].values()))
        if stem is None:
            raise ParseError(f'no registry row mapping for source label {label!r}')
    else:
        stem = entry['series_id']
    return {'id': f'{stem}_{year}', 'metric': entry['metric'], 'country': entry['country'], 'year': year, 'value': value,
            'unit': entry['unit'], 'currency': entry.get('currency', ''), 'source_name': entry.get('source_name', ''),
            'url': url, 'publication_year': '', 'page_or_table': entry['dataset'], 'accessed_date': date.today().isoformat()}


def fetch(entry, offline=False, save_raw=False):
    path = PUBLIC / 'raw' / f"{entry['series_id']}.json"
    url = request_url(entry)
    if offline:
        if not path.exists():
            raise ParseError(f'missing offline response: {path}')
        payload = json.loads(path.read_text(encoding='utf-8'))
    else:
        last = None
        for attempt in range(3):
            try:
                req = Request(url, headers={'User-Agent': UA})
                with urlopen(req, timeout=30) as response:
                    raw = response.read()
                if save_raw:
                    path.parent.mkdir(parents=True, exist_ok=True)
                    path.write_bytes(raw)
                payload = json.loads(raw)
                break
            except Exception as exc:
                last = exc
                if attempt < 2:
                    time.sleep(1)
        else:
            raise ParseError(f'request failed after 3 attempts: {last}')
    return rows_from(entry, payload, url)


def _numeric_equal(left, right):
    try:
        a, b = float(left), float(right)
    except (TypeError, ValueError):
        return False
    if math.isnan(a) or math.isnan(b):
        return math.isnan(a) and math.isnan(b)
    scale = max(abs(a), abs(b), 1e-300)
    return abs(a - b) / scale <= TOLERANCE


def compare(current, observed, uncovered=()):
    expected = {record['id']: record['value'] for record in current}
    actual = {record['id']: record['value'] for record in observed}
    matched, differs = [], []
    for identifier in sorted(expected.keys() & actual.keys()):
        if _numeric_equal(expected[identifier], actual[identifier]):
            matched.append(identifier)
        else:
            differs.append((identifier, expected[identifier], actual[identifier]))
    missing = sorted(expected.keys() - actual.keys())
    added = sorted(actual.keys() - expected.keys())
    print(f'Per-ID comparison: {len(matched)} matched, {len(differs)} value differs, {len(missing)} not returned, {len(uncovered)} not covered by API')
    for identifier, expected_value, actual_value in differs:
        print(f'  value differs {identifier}: CSV={expected_value}, API={actual_value}')
    for identifier in missing:
        print(f'  not returned {identifier}')
    for identifier in added:
        print(f'  not in CSV {identifier}={actual[identifier]}')
    for identifier in uncovered:
        print(f'  not covered by API {identifier}')


def api_reachable_ids(current, registry):
    """Return ids owned by the most specific registered API prefix or row map."""
    reachable = set()
    prefix_entries = [entry for entry in registry if entry['status'] == 'ready' and entry.get('prefix') is not None]
    for entry in registry:
        if entry['status'] != 'ready':
            continue
        for stem in entry.get('rows', {}).values():
            reachable.update(f"{stem}_{year}" for year in entry.get('years', []))
    for record in current:
        identifier = record['id']
        year = int(record['year'])
        matches = [entry for entry in prefix_entries
                   if year in entry.get('years', []) and identifier.startswith(entry['prefix'])]
        if matches:
            owner = max(matches, key=lambda entry: len(entry['prefix']))
            prefix = owner['prefix']
            # A short country prefix describes only the source series named by
            # that registry entry. For example, sg_ resident-household ids do
            # not cover Singapore food CPI ids.
            series_stem = owner['series_id'] if owner['series_id'].startswith(prefix) else None
            if series_stem is None or identifier.startswith(series_stem + '_'):
                reachable.add(identifier)
    # Series-id registries without row maps or prefixes can return that exact id family.
    for entry in registry:
        if entry['status'] != 'ready' or entry.get('rows') or entry.get('prefix') is not None:
            continue
        reachable.update(f"{entry['series_id']}_{year}" for year in entry.get('years', []))
    return reachable


def run(offline=False, save_raw=False):
    registry = json.loads((PUBLIC / 'source_registry.json').read_text(encoding='utf-8'))
    rows, skipped, failed, counts = [], [], [], {}
    for entry in registry:
        if entry['status'] != 'ready':
            skipped.append(entry['series_id'])
            continue
        try:
            got = fetch(entry, offline=offline, save_raw=save_raw)
            rows.extend(got)
            counts[entry['series_id']] = got
        except Exception as exc:
            print(f"FAILED {entry['series_id']}: {exc}", file=sys.stderr)
            failed.append(entry['series_id'])
    with (PUBLIC / 'manual_entries.csv').open(encoding='utf-8-sig', newline='') as handle:
        for record in csv.DictReader(handle):
            if (record.get('value') or '').strip():
                rows.append({key: record.get(key, '') for key in HEADER})
    with (PUBLIC / 'macro_food_fx.csv').open(encoding='utf-8-sig', newline='') as handle:
        current = list(csv.DictReader(handle))
    covered = {record['id'] for record in rows}
    api_ids = api_reachable_ids(current, registry)
    uncovered = sorted(record['id'] for record in current if record['id'] not in covered and record['id'] not in api_ids and record['id'] not in {f"{e['series_id']}_{y}" for e in registry if e['status'] == 'ready' for y in e.get('years', [])})
    compare(current, rows, uncovered)
    for series_id, records in counts.items():
        print(f"{series_id}: {len(records)} rows; years {', '.join(str(record['year']) for record in records)}")
    print('Skipped TO_FIND: ' + (', '.join(skipped) or 'none'))
    print(f"Blank manual rows: {sum(1 for record in csv.DictReader((PUBLIC / 'manual_entries.csv').open(encoding='utf-8-sig', newline='')) if not (record.get('value') or '').strip())}")
    print('Failed series: ' + (', '.join(failed) or 'none'))
    return failed


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--offline', action='store_true', help='use saved raw responses')
    parser.add_argument('--save-raw', action='store_true', help='save raw responses under data/public/raw')
    arguments = parser.parse_args()
    sys.exit(bool(run(offline=arguments.offline, save_raw=arguments.save_raw)))
