from pathlib import Path

import numpy as np
import pandas as pd
import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.table import Table

from similarpanda import SimilarPanda, get_all_tables_in_excel, open_file

ROOT = Path(__file__).parent.parent


def read_report(path):
    """Return the rows of the differences table, including the header."""
    ws = load_workbook(path).active
    return list(ws.iter_rows(min_row=8, min_col=2, values_only=True))


def test_example_matches_committed_report(tmp_path):
    tables = {
        name: get_all_tables_in_excel(ROOT / 'input' / f'example-data-{name}.xlsx')['Table_data']
        for name in ('new', 'old')
    }
    tables = {name: df.replace({np.nan: None}) for name, df in tables.items()}
    output_file = tmp_path / 'report.xlsx'

    SimilarPanda(tables['new'], tables['old'], 'Part number').output_excel(output_file)

    expected = ROOT / 'output' / 'example_output_differences.xlsx'
    assert read_report(output_file) == read_report(expected)


def test_rows_follow_new_order_then_deleted_rows_in_old_order():
    new = pd.DataFrame({'id': ['c', 'a', 'd'], 'qty': [1, 2, 3]})
    old = pd.DataFrame({'id': ['z', 'a', 'b', 'c'], 'qty': [8, 5, 9, 1]})

    changes = SimilarPanda(new, old, 'id').df_changes

    assert changes['id'].tolist() == ['c', 'a', 'd', 'z', 'b']
    assert changes['Row status'].tolist() == [
        '-', 'Row updated', 'Row added', 'Row deleted', 'Row deleted']


def test_rows_match_by_position_without_a_key():
    new = pd.DataFrame({'id': ['b', 'b', 'a']})
    old = pd.DataFrame({'id': ['b', 'c']})

    changes = SimilarPanda(new, old).df_changes

    assert changes['id'].tolist() == ['b', 'b', 'a']
    assert changes['Row status'].tolist() == ['-', 'Row updated', 'Row added']


@pytest.mark.parametrize('repeated_in', ['new', 'old'])
@pytest.mark.parametrize('keys', [['a', 'a', 'b'], [None, None, 'b'], [None, np.nan, 'b']])
def test_repeated_keys_raise(repeated_in, keys):
    frames = {
        'new': pd.DataFrame({'id': ['a', 'b', 'c'], 'qty': [1, 2, 3]}),
        'old': pd.DataFrame({'id': ['a', 'b', 'c'], 'qty': [1, 2, 3]}),
    }
    frames[repeated_in]['id'] = pd.Series(keys, dtype=object)

    with pytest.raises(ValueError, match=f"'id' .* '{repeated_in}' data"):
        SimilarPanda(key_column='id', **frames)


def test_single_blank_key_is_allowed():
    new = pd.DataFrame({'id': ['a', None], 'qty': [1, 2]})

    changes = SimilarPanda(new, new, 'id').df_changes

    assert changes['Row status'].tolist() == ['-', '-']


def test_large_integer_change_is_detected():
    new = pd.DataFrame({'id': [1, 2], 'qty': [2**53 + 1, 5]})
    old = pd.DataFrame({'id': [1, 3], 'qty': [2**53, 5]})

    changes = SimilarPanda(new, old, 'id').df_changes

    assert changes['Row status'].tolist() == ['Row updated', 'Row added', 'Row deleted']
    assert changes['Value changes'].tolist() == [
        {'qty': {2**53: 2**53 + 1}}, {'qty': {None: 5}}, {'qty': {5: None}}]


@pytest.mark.parametrize('name', ['row_id', 'row_id_old', '_merge', 'key', 'new_row', 'old_row'])
def test_column_names_do_not_clash_with_internal_names(name):
    new = pd.DataFrame({name: ['a', 'b'], 'qty': [1, 2]})
    old = pd.DataFrame({name: ['b', 'a'], 'qty': [2, 5]})

    by_key = SimilarPanda(new, old, name).df_changes
    by_position = SimilarPanda(new, old).df_changes

    assert by_key[name].tolist() == ['a', 'b']
    assert by_key['Row status'].tolist() == ['Row updated', '-']
    assert by_position['Value changes'].tolist() == [
        {name: {'b': 'a'}, 'qty': {2: 1}}, {name: {'a': 'b'}, 'qty': {5: 2}}]


def test_column_and_same_name_with_old_suffix():
    new = pd.DataFrame({'id': ['a'], 'X': [1], 'X_old': [2]})
    old = pd.DataFrame({'id': ['a'], 'X': [1], 'X_old': [3]})

    changes = SimilarPanda(new, old, 'id').df_changes

    assert changes['Value changes'].tolist() == [{'X_old': {3: 2}}]


@pytest.mark.parametrize('name', ['Row status', 'Value changes'])
def test_report_column_names_are_reserved(name):
    df = pd.DataFrame({'id': ['a'], name: ['x']})

    with pytest.raises(ValueError, match=name):
        SimilarPanda(df, df, 'id')


def test_missing_nullable_values(tmp_path):
    new = pd.DataFrame({'id': ['a', 'b', 'c'], 'qty': pd.array([1, None, None], dtype='Int64')})
    old = pd.DataFrame({'id': ['a', 'b', 'c'], 'qty': pd.array([None, None, 3], dtype='Int64')})
    output_file = tmp_path / 'report.xlsx'

    sp = SimilarPanda(new, old, 'id')
    sp.output_excel(output_file)

    assert sp.df_changes['Value changes'].tolist() == [{'qty': {None: 1}}, {}, {'qty': {3: None}}]
    assert [row[1] for row in read_report(output_file)] == ['qty', 1, None, None]


def test_non_text_column_names(tmp_path):
    new = pd.DataFrame({0: ['a'], 1: [2]})
    old = pd.DataFrame({0: ['a'], 1: [3]})
    output_file = tmp_path / 'report.xlsx'

    SimilarPanda(new, old, 0).output_excel(output_file)

    assert read_report(output_file) == [
        ('0', '1', 'Row status', 'Value changes'), ('a', 2, 'Row updated', '{1: {3: 2}}')]


@pytest.mark.parametrize('key_column', ['id', None])
@pytest.mark.parametrize('ids', [[1, 2], ['a', 'b']])
@pytest.mark.parametrize('new_rows, old_rows, statuses', [
    (0, 0, []),
    (0, 2, ['Row deleted'] * 2),
    (2, 0, ['Row added'] * 2),
])
def test_empty_tables(tmp_path, key_column, ids, new_rows, old_rows, statuses):
    def table(rows):
        # Built from lists, as in get_all_tables_in_excel, so empty columns have no real type
        return pd.DataFrame([[i, 5] for i in ids[:rows]], columns=['id', 'qty'])
    output_file = tmp_path / 'report.xlsx'

    sp = SimilarPanda(table(new_rows), table(old_rows), key_column)
    sp.output_excel(output_file)

    assert sp.df_changes['Row status'].tolist() == statuses
    # Excel tables need at least one row below the header
    ref = load_workbook(output_file).active.tables['TableDifferences'].ref
    assert ref == f'B8:E{8 + max(len(statuses), 1)}'


def test_text_starting_with_equals_is_not_a_formula(tmp_path):
    new = pd.DataFrame({'id': ['a'], '=1+1': ['=2+2']})
    output_file = tmp_path / 'report.xlsx'

    SimilarPanda(new, new, 'id', df_new_title='=3+3', df_old_title='=4+4').output_excel(output_file)

    ws = load_workbook(output_file).active
    assert {ref: (ws[ref].value, ws[ref].data_type) for ref in ('C3', 'C4', 'C8', 'C9')} == {
        'C3': ('=3+3', 's'), 'C4': ('=4+4', 's'), 'C8': ('=1+1', 's'), 'C9': ('=2+2', 's')}
    assert ws['B6'].data_type == 'f'  # The link to the project is still a formula


def test_open_file_on_windows(monkeypatch):
    opened = []
    monkeypatch.setattr('os.startfile', opened.append, raising=False)

    open_file('report.xlsx')

    assert opened == ['report.xlsx']


def test_open_file_on_other_systems(monkeypatch, capsys):
    monkeypatch.delattr('os.startfile', raising=False)

    open_file('report.xlsx')

    assert 'report.xlsx' in capsys.readouterr().out


def write_table(path, rows):
    """Save rows, including the header, as an Excel table called Table_data."""
    wb = Workbook()
    for row in rows:
        wb.active.append(row)
    wb.active.add_table(Table(displayName='Table_data', ref=wb.active.dimensions))
    wb.save(path)


def test_whole_numbers_stay_whole_when_a_column_has_blanks(tmp_path):
    write_table(tmp_path / 'data.xlsx', [['id', 'qty', 'price'], [1, 6, 1.5], [None, None, None], [3, 7, 2]])

    df = get_all_tables_in_excel(tmp_path / 'data.xlsx')['Table_data']

    assert [repr(value) for value in df['qty']] == ['6', 'None', '7']
    assert [repr(value) for value in df['price']] == ['1.5', 'None', '2']


def test_loaded_number_keys_match_when_one_is_blank(tmp_path):
    write_table(tmp_path / 'new.xlsx', [['id', 'qty'], [2, 5], [None, 6], [1, 7]])
    write_table(tmp_path / 'old.xlsx', [['id', 'qty'], [1, 7], [2, 4]])
    new, old = (get_all_tables_in_excel(tmp_path / name)['Table_data'] for name in ('new.xlsx', 'old.xlsx'))

    changes = SimilarPanda(new, old, 'id').df_changes

    assert changes['Row status'].tolist() == ['Row updated', 'Row added', '-']


def test_loaded_number_and_text_keys_raise(tmp_path):
    write_table(tmp_path / 'new.xlsx', [['id', 'qty'], [1, 5]])
    write_table(tmp_path / 'old.xlsx', [['id', 'qty'], ['1', 5]])
    new, old = (get_all_tables_in_excel(tmp_path / name)['Table_data'] for name in ('new.xlsx', 'old.xlsx'))

    with pytest.raises(ValueError, match='merge'):
        SimilarPanda(new, old, 'id')
