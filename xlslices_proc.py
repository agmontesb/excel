
import itertools
from typing import Literal, Callable
from bisect import bisect_right

from xlpatterns import tbl_address, cell_pattern, cell_address, alpha_code, code_alpha, pass_anchors
from xlobjects import XlRef, XlErrors


def transform_xlslices(xlslices, xlref_type):
    """
    xlrefs = ['E4:E7', 'F4', 'E9:E12', 'G6:G10', 'G15:G18']
    xlslices = list(map(XlRef, xlrefs))
    transform_xlslices(xlslices,  2) =>
    [XlRef('4:5'), XlRef('6:8'), XlRef('9:12'), XlRef('15:18')]

    transform_xlslices(xlslices,  1) =>
    [XlRef('E:E'), XlRef('F:F'), XlRef('G:G')]
    """
    code_fnc, alpha_fnc = (code_alpha, alpha_code) if xlref_type == 1 else (int, str)
    pairs = sorted([xlref._coords[xlref_type % 2::2] for xlref in xlslices], key=lambda tpl: tuple(map(code_fnc, tpl)))

    xlrefs = []
    pairs = sorted([xlref._coords[xlref_type % 2::2] for xlref in xlslices], key=lambda tpl: tuple(map(code_fnc, tpl)))
    while pairs:
        pbase, *pairs = pairs
        ndx = 0
        while ndx + 1 < len(pairs) and pairs[0][0] == pairs[ndx + 1][0]:
            ndx += 1
        pairs = pairs[ndx:]

        if not pairs:
            xlrefs.append(pbase)
            break

        if pairs[0][0] == pbase[0]:
            continue
        # en este punto tenemos seguro que pbase[0] < pairs[0][0] y pairs[0][1] es el más grande
        # de todos los pairs que se tenían
        if pbase[1] < pairs[0][0]:
            xlrefs.append(pbase)
            continue
        
        if pbase[1] < pairs[0][1]:
            pair = (pbase[0], alpha_fnc(code_fnc(pairs[0][0]) - 1))
            xlrefs.append(pair)
            continue

        if pbase[1] >= pairs[0][1]:
            pairs[0] = pbase
            continue

    xlslices = [XlRef(f'{c1.strip()}:{c2.strip()}') for c1, c2 in xlrefs]
    return xlslices

flatten_iters = lambda items, fnc: fnc(itertools.chain(*items))
flatten_sets = lambda items: flatten_iters(items, fnc=set)


def srch_tbl(xlslices: list[XlRef], axis: Literal[0, 1]) -> tuple[list[str], list[tuple[str, set[int]]]]:
    """
    Dada una lista de XlRef (xlslices) y una dimensión (ncase = 0 para rows y ncase = 1 columns) 
    entrega un índice 'ndxs' (lista de strings según el axis formateado según coords de XlRef) y una 
    tabla 'tbl' (arreglo de 2-tuples donde el primer elemento es el límite superior para la franja 
    delimitada por ndxs[k] y tbl[k][0], el segundo elemento entrega las XlRef en xlslices que son 
    interceptadas por la zona mencionada)
    Ejemplo:

    xlrefs = ['L3:M4', 'P3:Q4', 'L10:M11', 'P10:Q11']
    xlslices = list(map(XlRef, xlrefs))

    rndxs, rtbl = srch_tbl(xlslices, 0)
    assert rndxs, rtbl == (('      3', '     10'), (('      4', {1, 2}), ('     11', {3, 4})))

    cndxs, ctbl = srch_tbl(xlslices, 1)
    assert cndxs, ctbl == (('      L', '      P'), (('      M', {1, 3}), ('      Q', {2, 4})))

    #######
    xlrefs = ['L:M', 'P:Q']
    xlslices = list(map(XlRef, xlrefs))

    cndxs, ctbl = srch_tbl(xlslices, 1)
    assert cndxs, ctbl == (('      L', '      P'), (('      M', {1}), ('      Q', {2})))
    
    ######
    xlrefs = ['3:4', '10:11']
    xlslices = list(map(XlRef, xlrefs))

    rndxs, rtbl = srch_tbl(xlslices, 0)
    assert rndxs, rtbl == (('      3', '     10'), (('      4', {1}), ('     11', {2})))

    
    """
    tpls = [((xlref._coords[axis], 1, adr), (xlref._coords[axis + 2], 2, adr)) for xlref in xlslices if (adr:=xlref.adr.replace('$', ''))]
    tpls = sorted(flatten_iters(tpls, list))
    alpha_fnc, code_fnc = (str, int) if axis == 0 else (alpha_code, code_alpha)
    move_coord = lambda coord, inc: XlRef._coord_fmt.format(alpha_fnc(code_fnc(coord) + inc))

    answ = []
    head, ids = None, set()
    while tpls:
        (tail, _, id), *tpls = tpls
        if not ids:
            head = tail
            ids = {id}
            if answ:
                # Nos aseguramos que no hayan gaps entre las franjas a identificar
                left, right = move_coord(answ[-1][1][0], 1), move_coord(head, -1)
                if right >= left:
                    answ.append((left, (right, set())))
        elif id in ids:
            if head <= tail:
                answ.append((head, (tail, ids.copy())))
                head = move_coord(tail, 1)
            ids.remove(id)
        else:
            if head < tail:
                answ.append((head, (move_coord(tail, -1), ids.copy())))
            ids.add(id)
            head = tail
    ndxs, tbl = zip(*answ) if answ else ([], [])
    return ndxs, tbl

def zoom_out_xlref(xlref, rsrch_tpl, csrch_tpl):
    srch_tpls = [rsrch_tpl, csrch_tpl]
    xlslice = XlRef(xlref)
    xlref_type = xlslice.xlref_type
    coords = xlslice._coords

    for case in ((1, 3), (2, 3)):
        if xlref_type not in case:
            continue
        k = case[0] % 2
        srch_tpl = srch_tpls[k]
        ndxs, tbl = srch_tpl

        for npos, inc in zip((k, k+2), (-1, 1)):
            ndx = bisect_right(ndxs, coords[npos]) - 1
            ndx += inc
            while 0 <= ndx < len(ndxs) and tbl[ndx][1]:
                coords[npos] = ndxs[ndx] if inc < 0 else tbl[ndx][0]
                ndx += inc

    if xlref_type < 3:
        answ = list(map(str.strip, coords[xlref_type%2::2]))
    else:
        answ = [f'{col}{row}' for k in range(0, 4, 2) if (row:=coords[k].strip()) and (col:=coords[k+1].strip())]
    return ':'.join(answ)


def gap_between(xlref1, xlref2, xlref_type=3):
    """
    Entrega un entero entre 0 y 3 que indica lo siguiente:
        0: No existe gap entre las filas o columnas de xlref1 y  xlref2
        1: Existe gap entre las columnas
        2: Existe gap entre las filas
        3: Existe gap entre las filas o columnas de xlref1 y  xlref2

    Ejemplo:
        gap_between('B10:D20', 'C12:E18') == 0
        gap_between('B10:D20', 'F12:G18') == 1
        gap_between('B10:D20', 'C25:E30') == 2
        gap_between('B10:D20', 'F25:G30') == 3

        gap_between('B10:D20', None) == 3
        gap_between('B:D', 'C:E') == 0
        gap_between('B:D', 'F:G') == 1
        gap_between('B:D', None) == 1
        gap_between('10:20', '12:18') == 0
        gap_between('10:20', '25:30') == 0
        gap_between('10:20', None) == 2

        gap_between(None, None) == 3

    """
    xlslices = [XlRef(xlref) for xlref in (xlref1, xlref2) if xlref is not None]
    if len(xlslices) < 2:
        return xlref_type
    answ = 0
    for case in ((1, 3), (2, 3)):
        if xlref_type not in case:
            continue
        ncase = case[0]%2
        lst = flatten_iters([zip(xlslice._coords[ncase::2], (1, 2)) for xlslice in xlslices], list)
        lst = sorted(lst, key=lambda tpl: tpl[0])
        if (lst[1][1], lst[2][1]) == (2, 1):
            answ += case[0]
    return answ


def mapping_fnc(cell_slices: str|list[str], isDelete:bool=False, shift: Literal['row', 'col', 'up', 'down', 'left', 'right']='col', map_error: bool=False) -> Callable[[str, bool], str]:
    """
all_cells = [
    *[[f'{col}{row}' for col in list('FGHIJ')] for row in range(5, 10)],
    *[[f'{col}{row}' for col in list('NOP')] for row in range(6, 11)]
]
special_cells = [['F5'], ['G6', 'J6', 'N6'], ['O7', 'P7'], ['J8'], ['H9', 'J9', 'P9']]

xlrefs = ['G6:I8', 'O7:O9']

params = ['cell_slices', 'isDelete', 'shift', 'map_error', 'items', 'required']
cases = [
    # insert, 'row'  --> 0
    [xlrefs, False, 'row', False, ('5', '6', '7', '8', '9', '10'), ('5', '7', '11', '12', '13', '14')],
    # insert, 'col'  --> 1
    [xlrefs, False, 'col', False, ('F', 'G', 'H', 'I', 'J', 'N', 'O', 'P'), ('F', 'J', 'K', 'L', 'M', 'Q', 'S', 'T')],
    # insert, 'right' --> 2
    [xlrefs, False, 'right', False, special_cells, [['F5'], ['J6', 'M6', 'Q6'], ['S7', 'T7'], ['M8'], ['H9', 'J9', 'Q9']]],
    # insert, 'down' --> 3
    [xlrefs, False, 'down', False, special_cells, [['F5'], ['G9', 'J6', 'N6'], ['O10', 'P7'], ['J8'], ['H12', 'J9', 'P9']]],
    # delete, 'row' --> 4
    [xlrefs, True, 'row', True, ('5', '6', '7', '8', '9', '10'), ('5', '#REF!', '#REF!', '#REF!', '#REF!', '6')],
    # delete, 'col' --> 5
    [xlrefs, True, 'col', True, ('F', 'G', 'H', 'I', 'J', 'N', 'O', 'P'), ('F', '#REF!', '#REF!', '#REF!', 'G', 'K', '#REF!', 'L')],
    # delete, 'left' --> 6
    [xlrefs, True, 'left', True, special_cells, [['F5'], ['#REF!', 'G6', 'K6'], ['#REF!', 'L7'], ['G8'], ['H9', 'J9', 'O9']]],
    # delete, 'up' --> 7
    [xlrefs, True, 'up', True, special_cells, [['F5'], ['#REF!', 'J6', 'N6'], ['#REF!', 'P7'], ['J8'], ['H6', 'J9', 'P9']]],
]

items = range(len(cases))
for ncase in items:
    keys, vals = params[:4], cases[ncase][:4]
    kwargs = dict(zip(keys, vals))
    xlref_type = 1 if kwargs['shift'] in ('col', 'right') else 2
    cells = all_cells if kwargs['shift'] in ('row' 'col') else special_cells

    cell_mapping_fnc, mask_fnc = mapping_fnc(**kwargs)
    cells_map = [[(cell, cell_mapping_fnc(cell, isDelete=kwargs['isDelete'])) for cell in row] for row in cells]

    items_in, required = cases[ncase][4:6]
    mask_fnc = mask_fnc or (lambda cell: True)
    pair_fnc = lambda cell: (
        cell_address(cell)[xlref_type % 2] 
        if cell != str(XlErrors.REF_ERROR) and kwargs['shift'] in ('row', 'col') else 
        cell
    )
    if kwargs['shift'] not in ('row', 'col'):
        items_in, required = map(lambda x: flatten_iters(x, tuple), (items_in, required))
    items_out, calculated = zip(*sorted(
        set(tuple(map(pair_fnc, tpl))  for tpl in flatten_iters(cells_map, list)),
        key=lambda tpl: XlRef(tpl[0])._coords[:2]
    ))
    try:
        assert items_in == items_out and required == calculated
        print(f'case {ncase} = OK')
    except AssertionError:
        print(ncase, kwargs)
        print(required, calculated)

        """
    def gen_xlref_mapping_fnc(xlref, isDelete: bool, mask_fnc:Callable, ndxs: list[str], incs:list[tuple[str, int]], map_error:bool) -> str:
        """
        xlref:      Referencia excel del tipo 'A20' (cell) o 'B10:D11' (range)te
        isDelete:   El mapeo se realiza durante una operación 'delete' (isDelete=True) o 
                    'insert' (isDelete=False)
        shift:      Uno de los siguientes valores: ('row', 'up', 'down', 'col', 'left', 'right)
        map_error:  XlErrors.REF_ERROR.code (map_error=False) o str(XErrors.REF_ERROR) (map_error=True)
        cell_mapping_fnc, mask_fnc: Callables entregados por la funci'on mapping_fnc.
        """
        error_repr = str(XlErrors.REF_ERROR) if map_error else XlErrors.REF_ERROR.code
        sht, xlrng = tbl_address(xlref)
        prefix = f"'{sht}'!" if sht else ''
        anchors = xlrng.split(':')
        cells = list(map(lambda cell: cell.replace('$', ''), anchors))

        # alpha_fnc, code_fnc = (alpha_code, code_alpha) if xlref_type == 1 else (str, int) 
        # move_coord = lambda coord, inc: XlRef._coord_fmt.format(alpha_fnc(code_fnc(coord) + inc))

        fncs = (str, alpha_code, int, code_alpha)
        trn_fncs= lambda xlref_type, fncs=fncs: fncs[xlref_type%2::2]
        move_coord = lambda coord, inc, xlref_type: (
            (fncs := trn_fncs(xlref_type)) and
            XlRef._coord_fmt.format(fncs[0](fncs[1](coord) + inc))
        )
 
        if isDelete and len(cells) == 1 and not mask_fnc(cells[0]):
            return error_repr

        if not isDelete or len(cells) == 1:
            anchor_cells = cells
        else:
            lims = [mask_fnc(cell, asBool=False) for cell in cells]
            if len(lims) == 1 and lims[0] is not None:
                return error_repr

            if len(lims) == 2 and lims[0] == lims[1] != None:
                return error_repr

            ngap = xlref_type
            if shift in ('left', 'up') and (len(lims) == 2):
                ngap = gap_between(*lims, xlref_type=3)
                if ngap == 3:
                    return xlref

            grps = list(zip(*map(lambda cell: cell_pattern.match(cell).groups(), cells)))
            coords = list(grps[ngap])
                            
            for k, lim in enumerate(lims):
                if lim is None:
                    continue
                vals = XlRef(lim)._coords[ngap%2::2]
                coords[k] = move_coord(vals[(k+1)%2], (-1)**k, ngap).strip() 
            pairs = (coords, grps[-1]) if ngap == 1 else (grps[-2], coords)
            anchor_cells = [f'{col}{row}' for col, row in zip(*pairs)]

        anchor_mappings = []
        for cell in anchor_cells:
            coords = XlRef(cell)._coords[:2]
            srch = coords[(xlref_type+1)%2]
            key = coords[xlref_type%2]
            ndx = bisect_right(ndxs, srch) - 1
            inc = 0
            if -1 < ndx < len(ndxs) - 1:
                ksrch = bisect_right(incs[ndx][0], key) - 1
                inc = int((ksrch >= 0) and incs[ndx][1][ksrch])
            # key = alpha_fnc(code_fnc(key) + (1 - 2 * isDelete) * inc) if inc else key
            key = move_coord(key, (1 - 2 * isDelete) * inc, xlref_type) if inc else key
            coords[xlref_type%2] = key
            row, col = map(str.strip, coords)
            anchor_mappings.append(f'{col}{row}')

        anchor_mappings = list(map(pass_anchors, anchors, anchor_mappings))
        return f'{prefix}{":".join(anchor_mappings)}'
    
    def gen_mask_fnc(cell, rsrch_tpl, csrch_tpl, asInt):
        coords = XlRef(cell)._coords[:2]

        srch_tpls = [rsrch_tpl, csrch_tpl]
        nxlref = None
        tpls = list(zip(coords, srch_tpls))
        nflags = 0
        ntpls = 0
        for npos in (1, 0):
            axis, srch_tpl = tpls[(xlref_type + npos)%2]
            if srch_tpl is None:
                continue
            ntpls += 1 
            ndxs, tbl = srch_tpl

            ndx = bisect_right(ndxs, axis) - 1
            bflag = ndx >= 0 and tbl[ndx][0] >= axis
            if bflag:
                nflags += bool(tbl[ndx][1])
                nxlref = tbl[ndx][1] if nxlref is None else nxlref & tbl[ndx][1]

        if asInt:
            answ = -1 if (not nxlref and nflags in (0, 2)) else int(not (bflag and bool(nxlref)) if ntpls == 1 else nflags % ntpls)
            return answ
        answ = None
        if nxlref:
            xlref = nxlref.copy().pop()
            answ = zoom_out_xlref(xlref, rsrch_tpl, csrch_tpl)
        return answ

    if isinstance(cell_slices, str):
        cell_slices = [cell_slices]

    xlslices = [XlRef(x) for x in cell_slices]
    xlref_type = set(xlref.xlref_type for xlref in xlslices)
    if len(xlref_type) >  1:
        raise Exception(f"Differents types of cell_slice: {cell_slices}")
    xlref_type = xlref_type.pop()

    assert shift in ['row', 'col', 'up', 'down', 'left', 'right'], "Not a valid option for shift parameter"
    mask_fnc = None
    if xlref_type < 3:
        shift = 'col' if xlref_type == 1 else 'row'
    else:   # xlref_type = 3
        if shift in ('right', 'down', 'left', 'up'):
            if shift in ('right', 'down'):
                assert not isDelete, f"shift={shift}, not a valid option for Insert action"
                xlref_type = 1 if shift == 'right' else 2
            else:
                assert isDelete, f"shift={shift}, not a valid option for Delete action"
                xlref_type = 1 if shift == 'left' else 2
        
            alpha_fnc, code_fnc = (alpha_code, code_alpha) if xlref_type == 1 else (str, int) 
            rsrch_tpl = srch_tbl(xlslices, axis=0)
            csrch_tpl =  srch_tbl(xlslices, axis=1)

            mask_fnc = lambda cell, *, rsrch_tpl=rsrch_tpl, csrch_tpl=csrch_tpl, asBool=True: gen_mask_fnc(cell, rsrch_tpl, csrch_tpl, asBool)
        else:
            xlref_type = 1 if shift == 'col' else 2
            xlslices = transform_xlslices(xlslices, xlref_type)

    alpha_fnc, code_fnc = (alpha_code, code_alpha) if xlref_type == 1 else (str, int) 

    if isDelete and mask_fnc is None:
        ndxs, tbl = srch_tbl(xlslices, axis=xlref_type%2)
        rsrch_tpl, csrch_tpl = (None, (ndxs, tbl)) if xlref_type == 1 else ((ndxs, tbl), None)
        mask_fnc = lambda cell, *, rsrch_tpl=rsrch_tpl, csrch_tpl=csrch_tpl, asBool=True: gen_mask_fnc(cell, rsrch_tpl, csrch_tpl, asBool)

    move_coord = lambda coord, inc: XlRef._coord_fmt.format(alpha_fnc(code_fnc(coord) + inc))
    ndxs, tbl = srch_tbl(xlslices, axis=(xlref_type+1)%2)
    incs = []
    cache = {xlslice.adr.replace('$', ''): xlslice for xlslice in xlslices}
    for _, nxlrefs in tbl:
        xlrefs = [xlslice for nxlref in nxlrefs if (xlslice:=cache.setdefault(nxlref, XlRef(nxlref)))]
        lims, tlims = srch_tbl(xlrefs, (xlref_type)%2)
        total = 0
        deltas = []
        for left, (right, aset) in zip(lims, tlims):
            if aset:
                total += code_fnc(right) - code_fnc(left) + 1
            deltas.append(total)
        incs.append((lims, deltas))
    alpha_fnc, code_fnc = (alpha_code, code_alpha) if (xlref_type+1)%2 == 1 else (str, int)
    move_coord = lambda coord, inc: XlRef._coord_fmt.format(alpha_fnc(code_fnc(coord) + inc)) 
    ndxs += (move_coord(tbl[-1][0], 1),)

    xlref_mapping_fnc = lambda cell, *, isDelete=isDelete, mask_fnc=mask_fnc, ndxs=ndxs, incs=incs, map_error=map_error: gen_xlref_mapping_fnc(cell, isDelete, mask_fnc, ndxs, incs, map_error)
    return xlref_mapping_fnc, mask_fnc


