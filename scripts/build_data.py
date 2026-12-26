#!/usr/bin/env python3
"""Собирает data.json из Excel-файлов в папке input/.

Файлы определяются по СОДЕРЖИМУ, а не по имени:
  * баланс БМТС: книга с листом «баланс» (+ листы поступление / выдача / итого / цеха);
  * ME2N: книга, у которой на первом листе есть колонка «Год плана закупа».
Если в input/ есть несколько файлов одного вида, берётся самый свежий (по дате последнего коммита).
После успешной сборки распознанные файлы удаляются из input/ (в репозитории это фиксирует workflow).
Если файла какого-то вида нет, соответствующая часть data.json остаётся прежней.
Колонки ищутся по заголовкам. Цены и суммы в data.json не попадают.
"""
import datetime, glob, json, os, re, subprocess, sys
from openpyxl import load_workbook

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
INPUT = os.path.join(ROOT, 'input')
OUT = os.path.join(ROOT, 'data.json')


def s(v):
    return '' if v is None else str(v).strip()


def n(v):
    try:
        x = round(float(v), 3)
    except (TypeError, ValueError):
        return 0
    return int(x) if x == int(x) else x


def _serial_date(v):
    """число похоже на дату Excel (серийный номер дня) -> дата, иначе None"""
    if isinstance(v, (int, float)) and not isinstance(v, bool) and 30000 < v < 80000:
        return datetime.datetime(1899, 12, 30) + datetime.timedelta(days=float(v))
    return None


def d(v):
    if isinstance(v, (datetime.datetime, datetime.date)):
        return v.strftime('%Y-%m-%d')
    sd = _serial_date(v)
    if sd is not None:
        return sd.strftime('%Y-%m-%d')
    return s(v)[:10]


def date_share(R, j, limit=300):
    """доля ячеек колонки j, похожих на дату (дата, серийный номер Excel, текст ГГГГ-ММ-ДД / ДД.ММ.ГГГГ)"""
    vals = [r[j] for r in R[1:1 + limit] if j < len(r) and r[j] not in (None, '')]
    if not vals:
        return 0.0
    ok = 0
    for v in vals:
        if isinstance(v, (datetime.datetime, datetime.date)) or _serial_date(v) is not None:
            ok += 1
        elif isinstance(v, str) and re.match(r'^\s*(\d{4}-\d{2}-\d{2}|\d{1,2}\.\d{1,2}\.\d{4})', v):
            ok += 1
    return ok / len(vals)


def _is_date_val(v):
    if isinstance(v, (datetime.datetime, datetime.date)) or _serial_date(v) is not None:
        return True
    return isinstance(v, str) and bool(re.match(r'^\s*(\d{4}-\d{2}-\d{2}|\d{1,2}\.\d{1,2}\.\d{4})', v))


def row_shifts(R, c, date_key, what):
    """в части строк данных могла появиться лишняя колонка без заголовка, и тогда всё правее неё сдвинуто:
    для каждой строки смотрим, где лежит дата (по заголовку или на 1-2 колонки правее), и возвращаем сдвиг строки"""
    base = c.get(date_key)
    sh = {}
    if base is None:
        return sh
    for k, r in enumerate(R[1:], start=1):
        v = r[base] if base < len(r) else None
        if v in (None, '') or _is_date_val(v):
            continue
        for sft in (1, 2):
            if base + sft < len(r) and _is_date_val(r[base + sft]):
                sh[k] = sft
                break
        else:
            # дата правее пустая, а по заголовку «даты» стоит служебный текст (UPTOK и т.п.): это та же лишняя колонка
            nxt = r[base + 1] if base + 1 < len(r) else None
            if isinstance(v, str) and len(v) <= 12 and nxt in (None, ''):
                sh[k] = 1
    # значения лишней колонки (например UPTOK), замеченные в уже определённых сдвинутых строках, считаем признаком сдвига и в остальных
    marks = {R[k][base] for k in sh if isinstance(R[k][base], str)}
    for k, r in enumerate(R[1:], start=1):
        if k not in sh and base < len(r) and isinstance(r[base], str) and r[base] in marks:
            sh[k] = 1
    if sh:
        print('ВНИМАНИЕ: %s: в %d строках данных сдвиг колонок (лишняя колонка без заголовка), даты и примечание взяты со сдвигом' % (what, len(sh)))
    return sh


def hn(x):
    """нормализация заголовка: регистр, ё/е, знаки препинания и лишние пробелы не важны"""
    x = s(x).lower().replace('ё', 'е')
    x = re.sub(r'[^0-9a-zа-я]+', ' ', x)
    return x.strip()


def rows(ws):
    return [r for r in ws.iter_rows(values_only=True) if any(c not in (None, '') for c in r)]


def commit_time(path):
    try:
        out = subprocess.run(['git', 'log', '-1', '--format=%ct', '--', path], cwd=ROOT,
                             capture_output=True, text=True).stdout.strip()
        if out:
            return int(out)
    except Exception:
        pass
    return int(os.path.getmtime(path))


def sheet_by_name(wb, *names):
    low = {hn(x): x for x in wb.sheetnames}
    for nm in names:
        if hn(nm) in low:
            return wb[low[hn(nm)]]
    raise KeyError('нет листа: ' + ' / '.join(names))


def header_map(R):
    return {hn(x): i for i, x in enumerate(R[0]) if x not in (None, '')}


def _known(names):
    return {hn(x) for nm in _expand(names) for x in (nm,)}


def with_header(R, names):
    """находит строку заголовков среди первых 15 строк (по числу узнанных названий колонок) и отбрасывает всё выше неё"""
    want = _known(names)
    best, best_i = 0, 0
    for i, r in enumerate(R[:15]):
        sc = sum(1 for c in r if c not in (None, '') and hn(c) in want)
        if sc > best:
            best, best_i = sc, i
    return R[best_i:]


def table(wb, sheet_names, need, taken=(), extra=()):
    """лист + строки с заголовком в первой строке + карта колонок.
    Лист ищется по имени; если имя изменилось, то по содержимому: тот лист, где есть все колонки из need."""
    ws = None
    try:
        ws = sheet_by_name(wb, *sheet_names)
    except KeyError:
        for nm in wb.sheetnames:
            if nm in taken:
                continue
            R0 = with_header(rows(wb[nm]), list(need) + list(extra))
            if R0 and all(colo(header_map(R0), k) is not None for k in need):
                ws = wb[nm]
                print('ВНИМАНИЕ: лист «%s» не найден по имени, взят «%s» по содержимому' % (sheet_names[0], nm))
                break
    if ws is None:
        raise KeyError('нет листа: ' + ' / '.join(sheet_names))
    R = with_header(rows(ws), list(need) + list(extra))
    return ws, R, header_map(R)


# Запасные названия колонок: в файле их переименовывают (например «Базовая ЕИ» -> «ЕИ», в резервах «Объем потребности» -> «Заложено»)
AL = {
    'базовая еи': ('ЕИ', 'Ед. изм.', 'Единица измерения'),
    'обозначение склада': ('Склады Цехов', 'Склад цеха'),
    'объем потребности': ('Заложено',),
    'сокращ. количество': ('Получено',),
    'размер разницы': ('Неполучено',),
    'материал': ('Код материала', 'Код'),
    'длинтекстматер': ('Краткий текст материала', 'Наименование', 'Описание материала'),
    'доступный запас': ('Свободный запас', 'Остаток', 'Количество'),
    'краткий текст материала': ('ДлинТекстМатер', 'Наименование'),
    'код материала': ('Материал',),
    'дата поставки': ('Срок поставки',),
    'еще поставить количество': ('Еще поставить', 'Осталось поставить'),
    'поступило': ('Получено',),
}
AL = {hn(k): v for k, v in AL.items()}


def _expand(names):
    out = []
    for nm in names:
        out.append(nm)
        out.extend(AL.get(hn(nm), ()))
    return out


def _stems(x):
    return {w[:5] for w in hn(x).split() if len(w) > 1}


def _fuzzy(H, names):
    """заголовок слегка переписан: ищем по основам слов (Jaccard >= 0.67), только если однозначно"""
    best, cand = 0.0, []
    for nm in _expand(names):
        a = _stems(nm)
        if not a:
            continue
        for k, i in H.items():
            b = _stems(k)
            if not b:
                continue
            sc = len(a & b) / len(a | b)
            if sc > best + 1e-9:
                best, cand = sc, [i]
            elif abs(sc - best) <= 1e-9 and i not in cand:
                cand.append(i)
    return cand[0] if best >= 0.67 and len(cand) == 1 else None


def colo(H, *names):
    """необязательная колонка: индекс или None, если такой колонки нет"""
    for nm in _expand(names):
        if hn(nm) in H:
            return H[hn(nm)]
    return _fuzzy(H, names)


def col(H, *names):
    i = colo(H, *names)
    if i is None:
        raise KeyError('нет колонки: ' + ' / '.join(names))
    return i


def gv(r, i, conv=s):
    """безопасно взять значение ячейки (если колонки нет, пусто / 0)"""
    return conv(r[i]) if i is not None and i < len(r) else conv(None)


_RX_CODE = re.compile(r'^\d{3}-\d{5}$')
_RX_PLAN = re.compile(r'^[GГ]\d{2}(?:\b|$)')
_RX_SUP = re.compile(r'^\d{5,}\s+\S')


def _is_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def col_stats(R, limit=400):
    """доли ячеек разных видов по каждой колонке (по первым строкам данных, без заголовка)"""
    S = R[1:1 + limit]
    nc = max((len(r) for r in R[:1 + limit]), default=0)
    out = []
    for j in range(nc):
        vals = [r[j] for r in S if j < len(r) and r[j] not in (None, '')]
        k = max(len(vals), 1)
        strs = [s(v) for v in vals if isinstance(v, str)]
        out.append(dict(
            cnt=len(vals),
            code=sum(1 for v in strs if _RX_CODE.match(v)) / k,
            plan=sum(1 for v in strs if _RX_PLAN.match(v)) / k,
            sup=sum(1 for v in strs if _RX_SUP.match(v)) / k,
            date=sum(1 for v in vals if isinstance(v, (datetime.datetime, datetime.date))) / k,
            num=sum(1 for v in vals if _is_num(v)) / k,
            stat=sum(1 for v in strs if 'постав' in v.lower()) / k,
            unit=(sum(1 for v in strs if len(v) <= 5 and v.upper() == v and re.search(r'[A-ZА-Я]', v)) / k
                  if len(set(strs)) <= 60 else 0)))
    return out


def rows_head(ws, limit=300):
    out = []
    for r in ws.iter_rows(values_only=True, max_row=limit):
        if any(c not in (None, '') for c in r):
            out.append(r)
    return out


def is_balance_sheet(ws):
    R = with_header(rows_head(ws, 30), ['Материал', 'Доступный запас'])
    H = header_map(R) if R else {}
    return colo(H, 'Материал') is not None and colo(H, 'Доступный запас') is not None


def looks_like_me(R):
    st = col_stats(R, 60)
    has = lambda key: any(x[key] >= 0.6 for x in st)
    return has('code') and has('plan') and has('sup')


def me_columns(R, H):
    """колонки ME2N: сначала по названию (точно / синонимы / близко), если нет, то по содержимому"""
    st = col_stats(R)
    c, used = {}, set()

    def put(key, i):
        if i is not None:
            c[key] = i
            used.add(i)

    def best(key, thr=0.6):
        cand = [(x[key], j) for j, x in enumerate(st) if j not in used and x[key] >= thr]
        if not cand:
            return None
        return min(j for _, j in cand) if key == 'unit' else max(cand)[1]  # единица измерения: самая левая из похожих

    names = dict(plan='Год плана закупа', sup='Имя поставщика', mat='Материал', st='Статус поставки',
                 txt='Краткий текст', unit='ЕИ заказа на постав.', ord='Объем заказа', got='Поступило',
                 rem='еще поставить (количество)', dd='Дата поставки', act='Дата акта ответхранения',
                 why='Причина ответхранения')
    for k, nm in names.items():
        put(k, colo(H, nm))
    for k, kind in (('mat', 'code'), ('plan', 'plan'), ('sup', 'sup'), ('st', 'stat'), ('unit', 'unit')):
        if k not in c:
            i = best(kind)
            if i is not None:
                print('ВНИМАНИЕ: ME2N «%s» определена по содержимому (колонка %d)' % (names[k], i + 1))
                put(k, i)
    num_after = lambda j, step=1: next((x for x in range(j + step, len(st)) if st[x]['num'] >= 0.6 and x not in used), None)
    if 'ord' not in c and 'unit' in c:
        i = num_after(c['unit'])
        if i is not None:
            print('ВНИМАНИЕ: ME2N «Объем заказа» взята как первая числовая колонка после единицы измерения')
            put('ord', i)
    if 'txt' not in c and 'unit' in c and c['unit'] > 0 and (c['unit'] - 1) not in used:
        put('txt', c['unit'] - 1)
    if 'dd' not in c:
        cand = [j for j, x in enumerate(st) if j not in used and x['date'] >= 0.6 and j < len(R[0])
                and ('срок' in hn(R[0][j]) or 'поставк' in hn(R[0][j]))]
        if len(cand) == 1:
            print('ВНИМАНИЕ: ME2N «Дата поставки» определена по датам и слову в заголовке (колонка %d)' % (cand[0] + 1))
            put('dd', cand[0])
    # «Поступило» и «еще поставить» в выгрузке SAP стоят на 3 и 5 колонок правее «Объема заказа»
    for k, off in (('got', 3), ('rem', 5)):
        if k not in c and 'ord' in c:
            j = c['ord'] + off
            if j < len(st) and j not in used and st[j]['num'] >= 0.6:
                print('ВНИМАНИЕ: ME2N «%s» взята по положению (колонка %d)' % (names[k], j + 1))
                put(k, j)
    missing = [names[k] for k in ('plan', 'sup', 'mat', 'ord') if k not in c]
    if missing:
        raise KeyError('ME2N: не найдены колонки: ' + ', '.join(missing))
    return c


def find_files():
    bal, me = [], []
    for f in sorted(glob.glob(os.path.join(INPUT, '*.xls*'))):
        if os.path.basename(f).startswith('~$'):
            continue
        try:
            wb = load_workbook(f, read_only=True, data_only=True)
        except Exception as e:
            print('пропуск (не открывается):', f, e)
            continue
        names = [hn(x) for x in wb.sheetnames]
        first = None
        for r in wb.worksheets[0].iter_rows(values_only=True, max_row=3):
            if any(c not in (None, '') for c in r):
                first = [hn(c) for c in r]
                break
        if 'баланс' in names and any('поступление' in x for x in names):
            bal.append(f)
        elif first and 'год плана закупа' in first:
            me.append(f)
        elif len(wb.sheetnames) >= 3 and any(is_balance_sheet(ws) for ws in wb.worksheets):
            bal.append(f)
        elif looks_like_me(with_header(rows_head(wb.worksheets[0]), ['Год плана закупа', 'Имя поставщика', 'Материал'])):
            me.append(f)
        else:
            print('пропуск (не похож ни на баланс, ни на ME2N):', f)
    pick = lambda L: max(L, key=commit_time) if L else None
    return pick(bal), pick(me), bal + me


def build_balance(f):
    wb = load_workbook(f, read_only=True, data_only=True)
    out = {}
    BAL_COLS = ['Материал', 'ДлинТекстМатер', 'Базовая ЕИ', 'Обозначение склада', 'Доступный запас',
                'Партия', 'Имя 1', 'Складское место', 'Склад', 'Старый номер КБМ']
    ws, R, H = table(wb, ('баланс',), ['Материал', 'Доступный запас'], extra=BAL_COLS)
    c = {k: col(H, k) for k in BAL_COLS[:5]}
    c.update({k: colo(H, k) for k in BAL_COLS[5:]})
    # Группировка (вид материала) = ПОСЛЕДНИЙ столбец листа «баланс», какой бы заголовок у него ни был
    # (сейчас «Поставщик»). Берём самый правый столбец с заголовком, который не занят известной колонкой.
    used = {i for i in c.values() if i is not None}
    heads = [i for i, x in enumerate(R[0]) if x not in (None, '')]
    grp = next((i for i in reversed(heads) if i not in used), None)
    out['bal_grp_title'] = s(R[0][grp]) if grp is not None else ''
    print('баланс: колонка групп (вид материала):', out['bal_grp_title'] or 'нет')
    out['bal'] = [[s(r[c['Материал']]), s(r[c['ДлинТекстМатер']]), s(r[c['Базовая ЕИ']]), s(r[c['Обозначение склада']]),
                   n(r[c['Доступный запас']]), gv(r, c['Партия']), gv(r, c['Имя 1']), gv(r, c['Складское место']),
                   gv(r, c['Склад']), gv(r, c['Старый номер КБМ']), gv(r, grp)]
                  for r in R[1:] if s(r[c['Материал']])]

    INC = ['Код материала', 'Описание по БД SAP', 'Ед. изм. заказа по БД SAP', 'Кол-во получено',
           'Дата оформления Акта первичной приемки', 'Договор №', 'PO №', 'ТМЦ размещено на полке',
           'Акт первичной приемки №', 'Примечание']
    _, R, H = table(wb, ('поступление (вне баланса)',), ['Код материала', 'Кол-во получено'], taken=(ws.title,), extra=INC)
    c = dict(code=col(H, INC[0]), qty=col(H, INC[3]), desc=colo(H, INC[1]), unit=colo(H, INC[2]), date=colo(H, INC[4]),
             dog=colo(H, INC[5]), po=colo(H, INC[6]), shelf=colo(H, INC[7]), act=colo(H, INC[8]), note=colo(H, INC[9]))
    shf = row_shifts(R, c, 'date', 'поступление (вне баланса)')
    def sv(k, r, key, conv=s):
        i = c[key]
        if i is not None and i >= c['date']:  # колонки от даты и правее могли сдвинуться в этой строке
            i += shf.get(k, 0)
        return gv(r, i, conv)
    out['inc'] = [[s(r[c['code']]), gv(r, c['desc']), gv(r, c['unit']), n(r[c['qty']]), sv(k, r, 'date', d),
                   gv(r, c['dog']), gv(r, c['po']), gv(r, c['shelf']), gv(r, c['act']), sv(k, r, 'note')]
                  for k, r in enumerate(R) if k > 0]

    ISS = ['Дата документа', 'Инициатор', 'Склад', 'Материал', 'Наименование', 'ЕИ', 'кол-во', 'Причина', 'Примечание']
    _, R, H = table(wb, ('выдача (МТ)',), ['Материал', 'кол-во'], taken=(ws.title,), extra=ISS)
    c = dict(code=col(H, 'Материал'), qty=col(H, 'кол-во'), date=colo(H, ISS[0]), ini=colo(H, ISS[1]), wh=colo(H, ISS[2]),
             name=colo(H, ISS[4]), unit=colo(H, ISS[5]), why=colo(H, ISS[7]), note=colo(H, ISS[8]))
    out['iss'] = [[gv(r, c['date'], d), gv(r, c['ini']), gv(r, c['wh']), s(r[c['code']]), gv(r, c['name']), gv(r, c['unit']),
                   n(r[c['qty']]), gv(r, c['why']), gv(r, c['note'])] for r in R[1:] if s(r[c['code']])]

    try:
        _, R, H = table(wb, ('баланс+поступление-выдача МТ',), ['Материал', 'Доступный запас'], extra=['ДлинТекстМатер'])
        ci, cn, cq = col(H, 'Материал'), colo(H, 'ДлинТекстМатер'), col(H, 'Доступный запас')
    except KeyError:
        R = rows(sheet_by_name(wb, 'баланс+поступление-выдача МТ')); ci, cn, cq = 0, 1, 2
    out['tot'] = [[s(r[ci]), gv(r, cn), n(r[cq])] for r in R[1:] if s(r[ci])]

    VIR = ['Материал', 'Краткий текст материала', 'Базовая ЕИ', 'Обозначение склада', 'Доступный запас', 'Партия', 'Имя 1']
    _, R, H = table(wb, ('баланс Цехов (Virtual)',), ['Материал', 'Доступный запас'], taken=(ws.title,), extra=VIR)
    c = {k: colo(H, k) for k in VIR}
    out['vir'] = [[s(r[c['Материал']]), gv(r, c['Краткий текст материала']), gv(r, c['Базовая ЕИ']),
                   gv(r, c['Обозначение склада']), n(r[c['Доступный запас']]), gv(r, c['Партия']), gv(r, c['Имя 1'])]
                  for r in R[1:] if s(r[c['Материал']])]

    # актуальные резервы цехов (лист ищется по слову «резерв» в названии: «актуальные резервы цехов 2026», в 2027 название сменится).
    # Обязательны только «Обозначение склада» и «Материал»; остальные колонки необязательны (их состав в файле меняется).
    # Если лист не прочитался, остаются прежние данные резервов, а остальное всё равно обновляется.
    res_name = next((nm for nm in wb.sheetnames if 'резерв' in hn(nm)), None)
    if res_name is None:
        print('ВНИМАНИЕ: лист резервов не найден, остаются прежние данные резервов')
    else:
        try:
            R = with_header(rows(wb[res_name]), ['Обозначение склада', 'Материал', 'Объем потребности', 'Размер разницы']); H = header_map(R)
            c = dict(shop=col(H, 'Обозначение склада'), code=col(H, 'Материал'),
                     plan=colo(H, 'Имя плановика'), wh=colo(H, 'Принимающий склад'), no=colo(H, 'Резервирование'),
                     name=colo(H, 'Краткий текст материала'), unit=colo(H, 'Базовая ЕИ'),
                     need=col(H, 'Объем потребности'), red=colo(H, 'Сокращ. количество'),
                     diff=col(H, 'Размер разницы'), mv=colo(H, 'Вид движения'), date=colo(H, 'Дата потребности'))
            out['res'] = [[gv(r, c['shop']), gv(r, c['plan']), gv(r, c['wh']), gv(r, c['no']), gv(r, c['code']),
                           gv(r, c['name']), gv(r, c['unit']), gv(r, c['need'], n), gv(r, c['red'], n),
                           gv(r, c['diff'], n), gv(r, c['mv']), gv(r, c['date'], d)]
                          for r in R[1:] if gv(r, c['code'])]
        except Exception as e:
            print('ВНИМАНИЕ: лист резервов не прочитан, остаются прежние данные резервов:', e)

    m = re.search(r'(\d{2})[_.-](\d{2})[_.-](\d{4})', os.path.basename(f))
    out['asof'] = f'{m.group(1)}.{m.group(2)}.{m.group(3)}' if m else \
        datetime.datetime.fromtimestamp(commit_time(f)).strftime('%d.%m.%Y')
    return out


def build_me(f):
    wb = load_workbook(f, read_only=True, data_only=True)
    R = with_header(rows(wb.worksheets[0]), ['Год плана закупа', 'Имя поставщика', 'Материал', 'Объем заказа']); H = header_map(R)
    c = me_columns(R, H)
    for k in ('st', 'txt', 'unit', 'got', 'rem', 'dd', 'act', 'why'):
        c.setdefault(k, None)
    for k, nm in (('dd', 'Дата поставки'), ('got', 'Поступило'), ('rem', 'еще поставить (количество)')):
        if c[k] is None:
            print('ВНИМАНИЕ: в ME2N нет колонки «%s», столбец останется пустым' % nm)
    me = [[s(r[c['plan']]), re.sub(r'^\d+\s+', '', s(r[c['sup']])), gv(r, c['st']), s(r[c['mat']]), gv(r, c['txt']),
           gv(r, c['unit']), n(r[c['ord']]), gv(r, c['got'], n), gv(r, c['rem'], n), gv(r, c['dd'], d), gv(r, c['act'], d),
           gv(r, c['why'])] for r in R[1:] if s(r[c['mat']])]
    m = re.search(r'(\d{2})[_.-](\d{2})', os.path.basename(f))
    asof = f'{m.group(1)}.{m.group(2)}' if m else \
        datetime.datetime.fromtimestamp(commit_time(f)).strftime('%d.%m')
    return {'me': me, 'me_asof': asof}


def main():
    data = {}
    if os.path.exists(OUT):
        data = json.load(open(OUT, encoding='utf-8'))
    fb, fm, used = find_files()
    print('баланс:', fb and os.path.basename(fb), '| ME2N:', fm and os.path.basename(fm))
    if not fb and not fm:
        print('В input/ нет подходящих файлов, data.json не меняю.')
        return 0
    if fb:
        new = build_balance(fb)
        nb, ob = len(new.get('bal', [])), len(data.get('bal', []))
        if nb == 0 or (ob and nb < ob * 0.3):
            # файл выгрузили до того, как в нём обновились данные (листы с заголовками, но без строк): прежние данные не трогаем
            print('ВНИМАНИЕ: в файле баланса %s почти нет данных (строк баланса: %d, было %d). '
                  'Оставляю прежние данные от %s, ждём следующую выгрузку.' % (os.path.basename(fb), nb, ob, data.get('asof')))
        else:
            data.update(new)
    if fm:
        new = build_me(fm)
        nm, om = len(new.get('me', [])), len(data.get('me', []))
        if nm == 0 or (om and nm < om * 0.3):
            print('ВНИМАНИЕ: в файле ME2N почти нет данных (строк: %d, было %d). Оставляю прежние данные.' % (nm, om))
        else:
            data.update(new)
    with open(OUT, 'w', encoding='utf-8') as fh:
        json.dump(data, fh, ensure_ascii=False, separators=(',', ':'))
    print({k: len(v) for k, v in data.items() if isinstance(v, list)}, data.get('asof'), data.get('me_asof'))
    try:  # каждая сборка данных поднимает версию и время обновления в шапке сайта
        import bump_version
        bump_version.bump()
    except Exception as e:
        print('ВНИМАНИЕ: версию сайта поднять не удалось:', e)
    # как в КБМ: после успешной сборки input/ очищается (README и нераспознанные файлы остаются)
    for f in used:
        try:
            os.remove(f)
            print('удалён из input/:', os.path.basename(f))
        except OSError as e:
            print('не удалось удалить', f, e)
    return 0


if __name__ == '__main__':
    sys.exit(main())
