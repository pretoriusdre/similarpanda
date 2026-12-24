# -*- coding: utf-8 -*-
"""
Created on Tue Dec 14 20:00:39 2021

@author: Andre Pretorius
"""


from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
import pandas as pd
import numpy as np
from datetime import date
import os
from pathlib import Path

START_ROW = 8
START_COL = 2
CUSTOM_LINE = r'=HYPERLINK("https://github.com/pretoriusdre/similarpanda")'

class SimilarPanda:
    """A class to check for differences between pandas Dataframes, and generate a report.

    Inputs:
        new: DataFrame
        old: DataFrame
        key_column: A reference to a common DataFrame column, with a unique value
            in each row. If omitted, the data will be matched on the row position.

    Returns:
        Use output_excel to generate an Excel report.
    """
    
    def __init__(self,
                 new,
                 old,
                 key_column=None,
                 df_new_title='Not specified',
                 df_old_title='Not specified'
                 ):
        
        self.df_new_title = df_new_title
        self.df_old_title = df_old_title
        
        self.df_changes, (self.added_cols, self. deleted_cols) = (
            self.compare_dataframe_changes(new, old, key_column)
            )

    def compare_dataframe_changes(self, new, old, key_column=None):
        """ A function to compare two dataframes and return a summary of the changes
        Inputs:
        new: new dataframe
        old: old dataframe
        key_column: a column which is used to to match the data rows. If omitted, the rows will be matched by position.
            Raises a ValueError if a key is repeated in either dataframe.
        
        Returns:
        A dataframe with two columns to describe the changed cells across each row.
        A list of added columns
        A list of deleted columns
        """
        # new, old are dataframes
        # key_column is a dataframe column
        
        def check_keys_are_unique(df, name):
            """ A helper function to reject repeated keys, as their rows can't be matched reliably.
            More than one blank key also counts as repeated, because blanks match each other."""
            keys = df[key_column]
            blank = keys.isna()
            repeated = keys[keys.duplicated() & ~blank].unique().tolist()
            if blank.sum() > 1:
                repeated.append('(blank)')
            if repeated:
                examples = ', '.join(str(key) for key in repeated[:5])
                raise ValueError(
                    f"Key column '{key_column}' has repeated values in the '{name}' data, "
                    f"for example: {examples}. Use a column with unique values, "
                    "or omit key_column to match rows by position."
                    )

        def match_rows():
            """ A helper function to pair up the row positions of the new and old data.
            Follows the order of the new data, then deleted rows in the order of the old data.
            A position is None where the row is missing from that data."""
            if key_column is None:
                new_keys, old_keys = pd.Series(range(len(new))), pd.Series(range(len(old)))
            else:
                new_keys, old_keys = new[key_column], old[key_column]
                # An empty column has no meaningful type, which could prevent the merge
                if new_keys.empty:
                    new_keys = new_keys.astype(old_keys.dtype)
                elif old_keys.empty:
                    old_keys = old_keys.astype(new_keys.dtype)

            # Only the keys are merged. Merging the other columns could change their
            # values (eg integers to floats) or cause clashes between column names.
            matches = pd.merge(
                pd.DataFrame({'key': new_keys.array, 'new_row': np.arange(len(new))}),
                pd.DataFrame({'key': old_keys.array, 'old_row': np.arange(len(old))}),
                on='key', how='outer'
                ).sort_values(['new_row', 'old_row'], na_position='last')

            return [
                [None if pd.isna(row) else int(row) for row in matches[side]]
                for side in ('new_row', 'old_row')
                ]

        def get_values(df, col, rows):
            """ A helper function to get the values of a column at the given row positions.
            Anything missing is returned as None"""
            values = [None if pd.isna(value) else value for value in df[col].astype(object)]
            return [None if row is None else values[row] for row in rows]

        for col in ('Row status', 'Value changes'):
            if col in new.columns or col in old.columns:
                raise ValueError(f"Column '{col}' is added by the report. Rename or remove it from the input data.")

        if key_column is not None:
            check_keys_are_unique(new, 'new')
            check_keys_are_unique(old, 'old')

        new_cols = list(new.columns)
        old_cols = list(old.columns)

        added_cols = [col for col in new_cols if col not in old_cols]
        deleted_cols = [col for col in old_cols if col not in new_cols]

        new_rows, old_rows = match_rows()
        value_changes = [{} for _ in new_rows]
        columns = {}

        for col in new_cols:
            new_vals = get_values(new, col, new_rows)
            old_vals = get_values(old, col, old_rows) if col in old_cols else [None] * len(old_rows)

            if col == key_column:
                # The key always matches, so only fill it in for the deleted rows
                new_vals = [old_val if row is None else new_val
                            for row, new_val, old_val in zip(new_rows, new_vals, old_vals)]
            else:
                for changes, new_val, old_val in zip(value_changes, new_vals, old_vals):
                    if new_val != old_val:
                        changes[col] = {old_val: new_val}
            columns[col] = new_vals

        for col in deleted_cols:
            columns[col] = get_values(old, col, old_rows)

        row_status = []
        for new_row, old_row, changes in zip(new_rows, old_rows, value_changes):
            if old_row is None:
                row_status.append('Row added')
            elif new_row is None:
                row_status.append('Row deleted')
            else:
                row_status.append('Row updated' if changes else '-')

        columns['Row status'] = row_status
        columns['Value changes'] = value_changes

        # Keep the values exactly as they are, rather than letting pandas choose a type
        return pd.DataFrame(columns, dtype=object), (added_cols, deleted_cols)

    def output_excel(self, output_file, worksheet_title='Data changes'):
        """Generates an output Excel file to explain the data changes
        Makes use of inbuilt styles: 'Good', 'Bad', and 'Neutral'. Might need to be changed in other languages"""
        
        def xlref(row, column, zero_indexed=True):
            if zero_indexed:
                row += 1
                column += 1
            return get_column_letter(column) + str(row)

        def set_value(cell, value):
            """ Writes a value from the input data, keeping text such as '=1+1' as text"""
            cell.value = value
            if cell.data_type == 'f':
                cell.data_type = 's'

        cols = self.df_changes.columns
        wb = Workbook()
        ws1 = wb.active
        ws1.title = worksheet_title

        for col_index, col in enumerate(cols):
            cell = ws1.cell(column=(col_index + START_COL), row=START_ROW)
            set_value(cell, str(col))  # Excel table headers must be text
            if col in self.added_cols:
                cell.style = 'Good'
            if col in self.deleted_cols:
                cell.style = 'Bad'
    
        for row_index, record in self.df_changes.iterrows():

            for col_index, col in enumerate(cols):
                val_to_print = record[col]
                if type(val_to_print) == dict:
                    val_to_print = str(val_to_print).replace('},', '},\n')
                cell = ws1.cell(column=(col_index + START_COL), row=(row_index + START_ROW + 1))
                set_value(cell, val_to_print)
                if col in record['Value changes'].keys():
                    cell.style = 'Neutral'

                if  col =='Value changes' and len(record['Value changes']) > 0:
                    cell.style = 'Neutral'
                    
                if col in self.added_cols:
                    cell.style = 'Good'
                if col in self.deleted_cols:
                    cell.style = 'Bad'
                
                if record['Row status'] == 'Row added':
                    cell.style = 'Good'
                if record['Row status'] == 'Row deleted':
                    cell.style = 'Bad'
                if cell.value == 'Row updated':
                    cell.style = 'Neutral'

        ws1.cell(column=2, row=2).value = 'Data comparison tool'
        for col_ref in range(2, 6):
            ws1.cell(column=col_ref, row=2).style = 'Headline 1'
        ws1.cell(column=2, row=3).value = 'New:'
        set_value(ws1.cell(column=3, row=3), self.df_new_title)

        ws1.cell(column=2, row=4).value = 'Old:'
        set_value(ws1.cell(column=3, row=4), self.df_old_title)

        ws1.cell(column=2, row=5).value = 'Generated:'
        ws1.cell(column=3, row=5).value = date.today().strftime("%Y-%m-%d")

        ws1.cell(column=2, row=6).value = CUSTOM_LINE
        ws1.cell(column=2, row=6).style = 'Hyperlink'

        table_style = TableStyleInfo(
            name='TableStyleMedium9',
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False)

        top_left_cell = xlref(START_ROW, START_COL, zero_indexed=False)
        # Excel tables need at least one row below the header
        top_right_cell = xlref(START_ROW + max(len(self.df_changes), 1), START_COL + len(cols) - 1, zero_indexed=False)
        table_ref = top_left_cell + ':' + top_right_cell
        tab = Table(displayName='TableDifferences', ref=table_ref)
        tab.tableStyleInfo = table_style    
        ws1.add_table(tab)
        
        wb.save(filename=output_file)


def get_all_tables_in_excel(filename):
    """ A helper function to extract all Named DataTables from an Excel file,
    and store these in a dictionary (key = Table name, value = Dataframe)"""
    
    wb = load_workbook(filename, data_only=True)
    mapping = {}

    for ws in wb.worksheets:

        for entry, data_boundary in ws.tables.items():
            # Parse the data within the ref boundary
            data = ws[data_boundary]
            # The inner list comprehension gets the values for each cell in the table
            content = [[cell.value for cell in ent] for ent in data]

            header = content[0]
            rest = content[1:]

            df = pd.DataFrame(rest, columns=header)

            # A blank cell makes pandas turn a column of whole numbers into decimals.
            # In that case, keep the original values.
            for col_index, col in enumerate(header):
                values = [row[col_index] for row in rest]
                if pd.api.types.is_float_dtype(df[col]) and any(isinstance(value, int) for value in values):
                    df[col] = pd.Series(values, dtype=object)

            mapping[entry] = df
        
    return mapping


def open_file(path):
    """ A helper function to open a file in its default program.
    This is only supported on Windows. On other systems, the location is printed instead."""
    if hasattr(os, 'startfile'):
        os.startfile(path)
    else:
        print(f'File saved to {path}')


def example():
    input_folder_path = Path('input')
    input_filename_old = input_folder_path / 'example-data-old.xlsx'
    input_filename_new = input_folder_path / 'example-data-new.xlsx'
    all_dfs_old = get_all_tables_in_excel(input_filename_old)
    all_dfs_new = get_all_tables_in_excel(input_filename_new)

    # The following table names need to be defined in the Excel file
    df_old = all_dfs_old['Table_data']
    df_new = all_dfs_new['Table_data']
    output_folder_path = Path('output')
    output_filename = 'example_output_differences.xlsx'
    output_path = output_folder_path / output_filename
    key_column = 'Part number'
    df_old_title = '5004-PL-2021 Rev 1 (example data)'
    df_new_title = '5004-PL-2021 Rev 2 (example data)'

    df_new.replace({np.nan: None}, inplace=True)
    df_old.replace({np.nan: None}, inplace=True)

    sp = SimilarPanda(new = df_new,
                      old = df_old,
                      key_column = key_column,
                      df_new_title = df_new_title,
                      df_old_title = df_old_title)
    sp.output_excel(output_path)
    open_file(output_path)
    print("done")

if __name__ == '__main__':
    print('Running the file directly gives sample data)')
    example()

