import pytest
import sys
import os
import re

sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

from xlslices_proc import mapping_fnc, XlRef, XlErrors, flatten_iters, cell_address


@pytest.mark.parametrize("isDelete, shift, map_error, items, required", [
    # insert, 'row'  --> 0
    [False, 'row', False, ('5', '6', '7', '8', '9', '10'), ('5', '7', '11', '12', '13', '14')],
    # insert, 'col'  --> 1
    [False, 'col', False, ('F', 'G', 'H', 'I', 'J', 'N', 'O', 'P'), ('F', 'J', 'K', 'L', 'M', 'Q', 'S', 'T')],
    # insert, 'right' --> 2
    [False, 'right', False, None, [['F5'], ['J6', 'M6', 'Q6'], ['S7', 'T7'], ['M8'], ['H9', 'J9', 'Q9']]],
    # insert, 'down' --> 3
    [False, 'down', False, None, [['F5'], ['G9', 'J6', 'N6'], ['O10', 'P7'], ['J8'], ['H12', 'J9', 'P9']]],
    # delete, 'row' --> 4
    [True, 'row', True, ('5', '6', '7', '8', '9', '10'), ('5', '#REF!', '#REF!', '#REF!', '#REF!', '6')],
    # delete, 'col' --> 5
    [True, 'col', True, ('F', 'G', 'H', 'I', 'J', 'N', 'O', 'P'), ('F', '#REF!', '#REF!', '#REF!', 'G', 'K', '#REF!', 'L')],
    # delete, 'left' --> 6
    [True, 'left', True, None, [['F5'], ['#REF!', 'G6', 'K6'], ['#REF!', 'L7'], ['G8'], ['H9', 'J9', 'O9']]],
    # delete, 'up' --> 7
    [True, 'up', True, None, [['F5'], ['#REF!', 'J6', 'N6'], ['#REF!', 'P7'], ['J8'], ['H6', 'J9', 'P9']]],
])
def test_mapping_fnc_cells(isDelete, shift, map_error, items, required):
    special_cells = [['F5'], ['G6', 'J6', 'N6'], ['O7', 'P7'], ['J8'], ['H9', 'J9', 'P9']]
    items = items or special_cells

    all_cells = [
        *[[f'{col}{row}' for col in list('FGHIJ')] for row in range(5, 10)],
        *[[f'{col}{row}' for col in list('NOP')] for row in range(6, 11)]
    ]
    cell_slices = ['G6:I8', 'O7:O9']
 
    keys = ('cell_slices', 'isDelete', 'shift', 'map_error')
    vals = (cell_slices, isDelete, shift, map_error)
    kwargs = dict(zip(keys, vals))
    xlref_type = 1 if shift in ('col', 'right') else 2
    cells = all_cells if shift in ('row' 'col') else special_cells

    cell_mapping_fnc, mask_fnc = mapping_fnc(**kwargs)
    cells_map = [[(cell, cell_mapping_fnc(cell, isDelete=kwargs['isDelete'])) for cell in row] for row in cells]

    mask_fnc = mask_fnc or (lambda cell: True)
    pair_fnc = lambda cell: (
        cell_address(cell)[xlref_type % 2] 
        if cell != str(XlErrors.REF_ERROR) and shift in ('row', 'col') else 
        cell
    )

    items_in = items
    if shift not in ('row', 'col'):
        items_in, required = map(lambda x: flatten_iters(x, tuple), (items, required))

    items_out, calculated = zip(*sorted(
        set(tuple(map(pair_fnc, tpl))  for tpl in flatten_iters(cells_map, list)),
        key=lambda tpl: XlRef(tpl[0])._coords[:2]
    ))
    assert items_in == items_out and required == calculated



@pytest.mark.parametrize("isDelete, shift, map_error, required", [
    [True, 'col', True, ('G5:K8', 'F5:F6', 'G5:G6', 'F8:F9', 'G8:G9', 'G7:K7')],
    [True, 'row', True, ('J5:N5', 'F5:G5', 'I5:J5', '#REF!', '#REF!', '#REF!')],
    [True, 'left', True, ('J5:N8', 'F5:G6', 'I5:J6', 'F8:G9', 'I8:J9', 'G7:K7')],
    [True, 'up', True, ('J5:N8', 'F5:G6', 'I5:J6', 'F8:G9', 'I8:J9', 'J7:N7')],
])
def test_mapping_fnc_ranges(isDelete, shift, map_error, required):
    xlrefs = ['G6:I8', 'O7:O9']
    xlref_in = ('J5:N8', 'F5:G6', 'I5:J6', 'F8:G9', 'I8:J9', 'I7:O7')

    keys = ['cell_slices', 'isDelete', 'shift', 'map_error']
    vals = (xlrefs, isDelete, shift, map_error, required)
    kwargs = dict(zip(keys, vals))

    cell_mapping_fnc, mask_fnc = mapping_fnc(**kwargs)
    
    calculated = tuple(cell_mapping_fnc(xlref) for xlref in xlref_in)

    assert required == calculated
