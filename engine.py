"""口径引擎：按预设口径清洗 Excel 并聚合为看板数据。
与前端 prototype 的口径完全一致，供后端复用。
"""
import re
from collections import defaultdict
from datetime import date, datetime, timedelta

import openpyxl


def short_name(s):
    if not s:
        return '其他'
    s = str(s)
    m = re.search(r'(\d+)\s*[""]', s)
    size = (m.group(1) + '"') if m else ''
    c = re.search(r'([SWZ]\d{2})', s)
    code = c.group(1) if c else ''
    return (size + ' ' + code) if (size and code) else s[:24]


def size_label(s):
    if not s:
        return '其他'
    s = str(s)
    m = re.search(r'(\d+)"?\s*[Aa]\s*(\d+)"?', s)
    return (m.group(1) + '"–' + m.group(2) + '"') if m else s


TECH = {'LED - QLED - QNED': 'QLED', 'LED - BASICO': 'BASIC',
        'LED - MINILED': 'Mini LED', 'OLED': 'OLED'}


def tech_label(s):
    return TECH.get(s, s)


def edate(n):
    if isinstance(n, datetime):
        return n.strftime('%Y-%m-%d')
    if isinstance(n, date):
        return n.strftime('%Y-%m-%d')
    try:
        return (datetime(1899, 12, 30) + timedelta(days=float(n))).strftime('%Y-%m-%d')
    except Exception:
        return str(n)


def _agg(rows, keyfn):
    d = defaultdict(lambda: [0.0, 0.0, 0.0])
    for r in rows:
        k = keyfn(r)
        v = float(r.get('Cantidad') or 0)
        d[k][0] += v
        if v > 0:
            d[k][1] += v
        elif v < 0:
            d[k][2] += -v
    return d


def _pack(d):
    out = [{'name': k, 'net': int(round(v[0])), 'gross': int(round(v[1])), 'ret': int(round(v[2]))}
           for k, v in d.items()]
    out.sort(key=lambda x: -x['net'])
    return out


def analyze_sales(rows):
    """rows: list of dict with 标准表头字段。返回 {month_key: month_obj}。"""
    # 整行完全重复去重
    seen = set()
    clean = []
    for r in rows:
        k = tuple(r.get(h) for h in HEADERS)
        if k in seen:
            continue
        seen.add(k)
        clean.append(r)

    by_month = defaultdict(list)
    for r in clean:
        mk = edate(r.get('Fecha'))[:7]
        by_month[mk].append(r)

    result = {}
    for mk, mrows in by_month.items():
        q = lambda r: float(r.get('Cantidad') or 0)
        daily = _agg(mrows, lambda r: edate(r.get('Fecha')))
        daily_list = [{'date': k, 'net': int(round(v[0])), 'gross': int(round(v[1])), 'ret': int(round(v[2]))}
                      for k, v in sorted(daily.items())]
        store_chain = {r.get('UN NEG'): r.get('UN') for r in mrows}
        store_city = {r.get('UN NEG'): r.get('Cuidad') for r in mrows}
        stores = _pack(_agg(mrows, lambda r: r.get('UN NEG')))
        for x in stores:
            x['chain'] = store_chain.get(x['name'], '')
            x['city'] = store_city.get(x['name'], '')
        on = _agg(mrows, lambda r: 'online' if r.get('UN') == 'Internet' else 'offline')
        result[mk] = {
            'meta': {
                'date_start': daily_list[0]['date'], 'date_end': daily_list[-1]['date'],
                'days': len(daily_list), 'rows': len(mrows),
                'dup_removed': len(rows) - len(clean),
                'total_net': int(round(sum(q(r) for r in mrows))),
                'total_gross': int(round(sum(q(r) for r in mrows if q(r) > 0))),
                'total_ret': int(round(sum(-q(r) for r in mrows if q(r) < 0))),
            },
            'daily': daily_list,
            'models': _pack(_agg(mrows, lambda r: short_name(r.get('Producto')))),
            'chains': _pack(_agg(mrows, lambda r: r.get('UN'))),
            'stores': stores,
            'size': _pack(_agg(mrows, lambda r: size_label(r.get('SubLinea')))),
            'tech': _pack(_agg(mrows, lambda r: tech_label(r.get('SubCategoria')))),
            'city': _pack(_agg(mrows, lambda r: r.get('Cuidad'))),
            'online': {'online': int(round(on['online'][0])), 'offline': int(round(on['offline'][0]))},
        }
    return result


HEADERS = ['UN NEG', 'Zona', 'Nit', 'Cliente', 'Factura', 'Cuidad', 'Fecha', 'Tp Entrada',
           'Motivo', 'EAN', 'Producto', 'Nº Kit', 'Cantidad', 'Neto', 'IVA', 'Tipo De Negocio',
           'Grupo Art', 'Código División', 'Subdirección', 'Categoria', 'SubCategoria',
           'Linea', 'SubLinea', 'Municipio', 'Proveedor', 'UN']


def analyze_inventory(rows):
    """rows: list of dict with Inv 表头字段。返回库存快照对象。"""
    seen = set()
    clean = []
    for r in rows:
        k = (r.get('UN'), r.get('Artículo'))
        if k in seen:
            continue
        seen.add(k)
        clean.append(r)
    num = lambda r, h: float(r.get(h) or 0)
    im, ic = defaultdict(lambda: [0.0, 0.0]), defaultdict(lambda: [0.0, 0.0])
    tot = av = rs = 0.0
    for r in clean:
        t, a, v = num(r, 'Total saldo'), num(r, 'Saldo disponible'), num(r, 'Saldo reservado')
        tot += t; av += a; rs += v
        nm = short_name(r.get('Descripcion') or r.get('Artículo'))
        ch = str(r.get('UN (cadena)') or '')
        im[nm][0] += t; im[nm][1] += a
        ic[ch][0] += t; ic[ch][1] += a
    models = [{'name': k, 'total': int(round(v[0])), 'avail': int(round(v[1]))} for k, v in im.items()]
    models.sort(key=lambda x: -x['total'])
    chains = [{'name': k, 'total': int(round(v[0])), 'avail': int(round(v[1]))} for k, v in ic.items()]
    chains.sort(key=lambda x: -x['total'])
    return {'total': int(round(tot)), 'avail': int(round(av)), 'res': int(round(rs)),
            'rows': len(clean), 'models': models, 'chains': chains}


def parse_workbook(path):
    """解析 xlsx，返回 (months_dict, inv_dict)。"""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    sales_ws = wb['Sales'] if 'Sales' in wb.sheetnames else wb.worksheets[0]
    it = sales_ws.iter_rows(values_only=True)
    hdr = [str(x).strip() if x is not None else '' for x in next(it)]
    sales_rows = [dict(zip(hdr, row)) for row in it if any(c is not None for c in row)]
    months = analyze_sales(sales_rows)

    inv = None
    if 'Inv' in wb.sheetnames:
        iit = wb['Inv'].iter_rows(values_only=True)
        ihdr = [str(x).strip() if x is not None else '' for x in next(iit)]
        inv_rows = []
        for row in iit:
            if not any(c is not None for c in row):
                continue
            d = dict(zip(ihdr, row))
            # Inv 表有两个名为 UN 的列：第一个是卖场编码，最后一个是连锁名
            un_cols = [i for i, h in enumerate(ihdr) if h == 'UN']
            if len(un_cols) >= 2:
                d['UN'] = row[un_cols[0]]
                d['UN (cadena)'] = row[un_cols[-1]]
            inv_rows.append(d)
        inv = analyze_inventory(inv_rows)
    wb.close()
    return months, inv
