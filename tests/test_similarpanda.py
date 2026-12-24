from pathlib import Path

import numpy as np
import pandas as pd
import pytest
from openpyxl import load_workbook

from similarpanda import SimilarPanda, get_all_tables_in_excel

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
