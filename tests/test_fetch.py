import json
from pathlib import Path
import subprocess
import sys

import pytest

ROOT = Path(__file__).resolve().parents[1]

from scripts import fetch_public


def fixture(name):
    return json.loads((ROOT / 'tests' / 'fixtures' / name).read_text(encoding='utf-8'))


def registry():
    return json.loads((ROOT / 'data' / 'public' / 'source_registry.json').read_text(encoding='utf-8'))


def test_registry_rows_map_to_unique_macro_ids_and_excludes_unavailable_series():
    entries = registry()
    assert not {'sg_hes_decile_total', 'my_population'} & {entry['series_id'] for entry in entries}
    ids = []
    for entry in entries:
        if entry.get('prefix') is not None:
            continue
        ids.extend(f"{stem}_{year}" for stem in entry.get('rows', {}).values() for year in entry['years'])
    assert len(ids) == len(set(ids))
    assert all(entry['years'] and isinstance(entry.get('rows', {}), dict) for entry in entries)
    by_id = {entry['series_id']: entry for entry in entries}
    assert by_id['my_cpi_food']['years'] == [2019, 2021, 2022, 2023, 2024, 2025]
    assert by_id['my_households']['years'] == [2019, 2021, 2022, 2023, 2024]


def test_wide_datagov_fixture_keeps_stripped_labels_and_requested_years_only():
    entry = next(e for e in registry() if e['series_id'] == 'sg_food_expenditure')
    rows = fetch_public.rows_from(entry, fixture('fetch_sg_wide.json'), 'fixture://wide')
    assert [(r['id'], r['value']) for r in rows] == [
        ('sg_hes_food_and_non_alcoholic_beverages_2018', 250.5),
        ('sg_hes_food_and_non_alcoholic_beverages_2023', 424.4),
    ]


def test_detailed_datagov_fixture_uses_slugged_labels_fixed_2023_year_and_total1():
    entry = next(e for e in registry() if e['series_id'] == 'sg_hes_2023_detailed')
    rows = fetch_public.rows_from(entry, fixture('fetch_sg_detailed.json'), 'fixture://detailed')
    assert [(r['id'], r['year'], r['value']) for r in rows] == [
        ('sg_hes_d_milk_other_dairy_products_and_eggs_2023', 2023, 44.4),
        ('sg_hes_d_chocolate_cocoa_and_cocoa_based_food_products_2023', 2023, 2.8),
        ('sg_hes_d_sugar_confectionery_and_desserts_n_e_c_2023', 2023, 1.7),
    ]


def test_resident_households_fixture_uses_slugged_label_and_registered_years():
    entry = next(e for e in registry() if e['series_id'] == 'sg_resident_households')
    rows = fetch_public.rows_from(entry, fixture('fetch_sg_households.json'), 'fixture://households')
    assert [(r['id'], r['value']) for r in rows] == [
        ('sg_resident_households_2021', 1500000.0),
        ('sg_resident_households_2025', 1600000.0),
    ]


def test_conflicting_duplicate_slugged_labels_are_reported_and_omitted(capsys):
    entry = next(e for e in registry() if e['series_id'] == 'sg_hes_2023_detailed')
    payload = {'result': {'records': [
        {'Dollar': '  Chocolate, cocoa, and cocoa-based food products', 'Total1': '2.8'},
        {'Dollar': 'Chocolate cocoa and cocoa-based food products', 'Total1': '3.1'},
    ]}}
    assert fetch_public.rows_from(entry, payload, 'fixture://conflict') == []
    assert 'CONFLICT sg_hes_d_chocolate_cocoa_and_cocoa_based_food_products_2023' in capsys.readouterr().err


def test_every_singapore_label_id_in_macro_csv_is_reachable_by_slug():
    import csv
    with (ROOT / 'data' / 'public' / 'macro_food_fx.csv').open(encoding='utf-8-sig', newline='') as handle:
        ids = [row['id'] for row in csv.DictReader(handle)]
    prefixes = ('sg_hes_d_', 'sg_hes_food_', 'sg_resident_households_')
    for identifier in (value for value in ids if value.startswith(prefixes)):
        prefix = next(value for value in prefixes if identifier.startswith(value))
        tail = identifier[len(prefix):]
        if prefix == 'sg_resident_households_':
            suffix, year = 'resident_households', tail
            assert 'sg_' + fetch_public.slug(suffix) + '_' + year == identifier
        else:
            suffix, year = tail.rsplit('_', 1)
            assert year.isdigit()
            assert prefix + fetch_public.slug(suffix.replace('_', ' ')) + '_' + year == identifier


def test_short_singapore_prefix_only_covers_its_registered_series():
    entries = [
        {'series_id': 'sg_resident_households', 'prefix': 'sg_', 'years': [2023], 'status': 'ready'},
        {'series_id': 'sg_cpi_food', 'prefix': None, 'years': [2023], 'status': 'ready', 'rows': {'Food': 'sg_cpi_food'}},
    ]
    current = [
        {'id': 'sg_resident_households_2023', 'year': 2023},
        {'id': 'sg_cpi_food_2023', 'year': 2023},
        {'id': 'sg_cpi_food_excl_services_2023', 'year': 2023},
    ]
    reachable = fetch_public.api_reachable_ids(current, entries)
    assert 'sg_resident_households_2023' in reachable
    assert 'sg_cpi_food_2023' in reachable
    assert 'sg_cpi_food_excl_services_2023' not in reachable


def test_numeric_compare_is_by_id_and_uses_relative_tolerance(capsys):
    current = [{'id': 'a_2023', 'value': '10'}, {'id': 'b_2023', 'value': '4'}]
    observed = [{'id': 'a_2023', 'value': 10.000005}, {'id': 'b_2023', 'value': 5.0}]
    fetch_public.compare(current, observed, ['c_2023'])
    result = capsys.readouterr().out
    assert '1 matched, 1 value differs, 0 not returned, 1 not covered by API' in result
    assert 'value differs b_2023' in result
    assert 'not covered by API c_2023' in result


def test_run_never_changes_any_csv(tmp_path, monkeypatch):
    public = tmp_path / 'public'
    public.mkdir()
    (public / 'source_registry.json').write_text(json.dumps([{
        'series_id': 'fixture', 'dataset': 'fixture', 'metric': 'x', 'country': 'SG',
        'method': 'fixture', 'endpoint': '', 'params': {}, 'unit': 'u', 'rows': {'': 'fixture'},
        'years': [2023], 'status': 'ready'
    }]), encoding='utf-8')
    for name, body in {
        'manual_entries.csv': 'id,metric,country,year,value,unit,currency,source_name,url,publication_year,page_or_table,accessed_date\n',
        'macro_food_fx.csv': 'id,metric,country,year,value,unit,currency,source_name,url,publication_year,page_or_table,accessed_date\nfixture_2023,x,SG,2023,2,u,,,,,,\n'
    }.items():
        (public / name).write_text(body, encoding='utf-8')
    before = {path.name: path.read_bytes() for path in public.glob('*.csv')}
    monkeypatch.setattr(fetch_public, 'PUBLIC', public)
    monkeypatch.setattr(fetch_public, 'fetch', lambda *args, **kwargs: [{
        'id': 'fixture_2023', 'metric': 'x', 'country': 'SG', 'year': 2023, 'value': 2.0,
        'unit': 'u', 'currency': '', 'source_name': '', 'url': '', 'publication_year': '',
        'page_or_table': 'fixture', 'accessed_date': '2026-12-23'
    }])
    assert fetch_public.run() == []
    assert before == {path.name: path.read_bytes() for path in public.glob('*.csv')}


def test_write_flag_is_removed_from_cli():
    result = subprocess.run(
        [sys.executable, str(ROOT / 'scripts' / 'fetch_public.py'), '--write'],
        cwd=ROOT, capture_output=True, text=True, check=False
    )
    assert result.returncode == 2
    assert 'unrecognized arguments: --write' in result.stderr

