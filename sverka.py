# -*- coding: utf-8 -*-
"""Сверка топлива (для бухгалтера): ведомость заправки x рапорт диспетчера.

Бухгалтер вносит в ведомость выдачу топлива по накладным-требованиям (машина x день месяца),
диспетчер ведёт свой журнал, из которого собирается рапорт. Программа сопоставляет машины
двух файлов и показывает по каждой машине и по каждому дню, где числа не сошлись.

Результат — файл «Сверка топлива.xlsx» рядом с программой:
  «Сверка»                по каждой машине: выдано по ведомости, записано в рапорте, расхождение, результат
  «Расхождения по дням»   машина и день, где числа разные
  «Сторонние организации» топливо, выданное чужой технике (колонка «Чье ТС» ведомости)
  «Соответствие машин»    как машины ведомости сопоставлены с машинами рапорта
  «Замечания»             что насторожило (если есть)
Запуск: двойной щелчок по exe — файлы берутся из папки с программой; из командной строки: sverka.py <папка>.
Настройки (если нужно поправить соответствие машин, своих/чужих, цены на сторону) — «Настройки_сверка.xlsx»
рядом с программой, создаётся при первом запуске.
"""
import os, sys, re, glob, datetime, difflib, collections
import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter

HEAD = PatternFill('solid', fgColor='DDE6F0'); BOLD = Font(bold=True)
RED = PatternFill('solid', fgColor='F8CBCB'); YEL = PatternFill('solid', fgColor='FFF2CC')
ORG = PatternFill('solid', fgColor='FCE4D6'); GRN = PatternFill('solid', fgColor='E2EFDA'); GREY = PatternFill('solid', fgColor='EDEDED')
THIN = Border(*[Side('thin', color='B0B0B0')]*4)
OUT_NAME = 'Сверка топлива.xlsx'; SET_NAME = 'Настройки_сверка.xlsx'
LAT = str.maketrans('ABEKMHOPCTYXabekmhopctyx', 'АВЕКМНОРСТУХАВЕКМНОРСТУХ')

DEFAULT_SOURCES = [('кушва', 'Кушва база'), ('нижн', 'Кушва база'), ('уаз', 'Кушва база'), ('качканар', 'Качканар база'),
                   ('гп цхх', 'ГП ЦХХ'), ('гп', 'ГП'), ('союзник', 'Союзник'), ('лукойл', 'Лукойл')]
SERVICE = ('приход', 'остаток', 'ведомост', 'проверк', 'итог', 'заправк', 'данные', 'всего', 'топливозаправщик', 'заправщик')


def num(v):
    """число из ячейки: 268 / '268' / '268,5' / '1 268' -> float; пустое и текст -> 0"""
    if v is None: return 0.0
    if isinstance(v, (int, float)): return float(v)
    try: return float(str(v).replace('\xa0', '').replace(' ', '').replace(',', '.'))
    except Exception: return 0.0


def nz(v): return v is not None and str(v).strip() != ''


def norm(s):
    """гос.номер без пробелов и знаков, латинские буквы-двойники -> русские: 'а 925 ху' -> 'А925ХУ'"""
    return re.sub(r'[^А-Я0-9]', '', str(s or '').upper().translate(LAT))


def nd(s): return re.sub(r'\D', '', str(s or ''))


def nname(s): return str(s or '').lower().translate(LAT)


_PH = dict(zip('abcdefghijklmnopqrstuvwxyz', 'абсдефгхижклмнопкрстуввксуз')); _PH['x'] = 'кс'
PHON = {ord(k): v for k, v in _PH.items()}
PHON.update({ord(k.upper()): v.upper() for k, v in _PH.items()})

def tokens(s, phonetic=False):
    """слова и числа из текста: '66 ЕК 0638' -> ['66','ек','0638'].
    phonetic=True: латиницу читаем по-русски (Zoomlion -> зуомлион, Sany -> сану) - для сравнения названий"""
    t = str(s or '').lower().translate(PHON if phonetic else LAT)
    return [x for x in re.split(r'[^А-Яа-я0-9]+', t) if x]


def parse_date(v):
    if isinstance(v, datetime.datetime): return v.date()
    if isinstance(v, datetime.date): return v
    if v is None: return None
    m = re.search(r'(\d{1,2})[.,-/](\d{1,2})[.,-/](\d{2,4})', str(v))
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if y < 100: y += 2000
        try: return datetime.date(y, mo, d)
        except Exception: return None
    return None


# ---------- ведомость ----------
def ved_layout(ws):
    """ищем шапку: строка с «Марка…» и «Гос.№», дальше по ней дни 1..31"""
    for r in range(1, min(ws.max_row, 8) + 1):
        cells = [str(c.value).strip().lower() if c.value is not None else '' for c in ws[r]]
        ic = [i for i, v in enumerate(cells) if v.startswith('марк')]
        ig = [i for i, v in enumerate(cells) if v.startswith('гос')]
        if not ic or not ig: continue
        days = {}
        for i in range(ig[0] + 1, len(cells)):
            c = ws.cell(r, i + 1)
            if isinstance(c.value, (int, float)) and float(c.value) == int(c.value) and 1 <= c.value <= 31:
                days[int(c.value)] = i + 1
        if len(days) >= 28:
            io = [i for i, v in enumerate(cells) if v.startswith('чь') or v.startswith('че ')]
            return dict(hdr=r, name=ic[0] + 1, own=(io[0] + 1) if io else None, plate=ig[0] + 1, days=days)
    return None


def read_ved(path):
    """машины ведомости: [{name, own, plate, sheet, title, days{день: л}, total}] по листам с шапкой машина x день"""
    wb = openpyxl.load_workbook(path, data_only=True)
    out = []; notes = []
    for ws in wb.worksheets:
        L = ved_layout(ws)
        if not L: continue
        title = ' '.join(str(ws.cell(r, 1).value) for r in range(1, L['hdr']) if ws.cell(r, 1).value)
        for r in range(L['hdr'] + 1, ws.max_row + 1):
            name = ws.cell(r, L['name']).value; plate = ws.cell(r, L['plate']).value
            own = ws.cell(r, L['own']).value if L['own'] else None
            if not nz(name): continue                                        # без названия - служебная строка (итог за день, остаток, план)
            sname = str(name).strip().lower()
            if any(k in sname for k in SERVICE): continue                     # служебные строки: приход, остаток, итог; сам заправщик
            days = {}
            bad = []
            for d, col in L['days'].items():
                c = ws.cell(r, col); raw = c.value
                if raw is None or str(raw).strip() == '': continue
                v = num(raw) if isinstance(raw, (int, float)) else None
                if v is None:
                    try: v = float(str(raw).replace('\xa0', '').replace(' ', '').replace(',', '.'))
                    except Exception:
                        if not str(raw).startswith('='): bad.append(d)     # формула без значения - молча
                        continue
                if v: days[d] = days.get(d, 0) + v
            if not days: continue
            if bad: notes.append('%s, лист «%s», строка %d (%s): не числовые значения в днях %s' % (
                os.path.basename(path), ws.title, r, str(name or '')[:30], ', '.join(str(b) for b in bad)))
            out.append(dict(file=os.path.basename(path), sheet=ws.title, title=title, name=str(name or '').strip(),
                            own=str(own or '').strip(), plate=str(plate or '').strip(), days=days, total=sum(days.values())))
    return out, notes


# ---------- рапорт ----------
def rap_layout(ws):
    for r in range(1, min(ws.max_row, 6) + 1):
        cells = [str(c.value).strip().lower() if c.value is not None else '' for c in ws[r]]
        if 'дата' in cells and 'марка' in cells and any(v.startswith('гос') for v in cells):
            idx = {v: i for i, v in enumerate(cells) if v}
            plate = next(i for i, v in enumerate(cells) if v.startswith('гос'))
            sup = {}
            if 'гп' in idx and 'заправка общая' in idx:
                for i in range(idx['гп'], idx['заправка общая']):
                    if cells[i] and not cells[i].startswith('вид'): sup[cells[i]] = i + 1
            else:
                for i, v in enumerate(cells):
                    if v and i > plate and v not in ('вид топлива', 'заправка по глонасс', 'расхождение (чек-глонасс)') \
                       and not v.startswith(('бак', 'м/ч', 'пробег', 'расход', 'экономия', 'стоимость', 'вид работ', 'часы', 'маршрут', 'заправка')):
                        sup[v] = i + 1
            return dict(date=idx['дата'] + 1, fio=(idx['ф.и.о.'] + 1) if 'ф.и.о.' in idx else None,
                        name=idx['марка'] + 1, plate=plate + 1, sup=sup,
                        disp={k: str(ws.cell(r, c).value).strip() for k, c in sup.items()})
    return None


def read_raport(path):
    """строки рапорта по месяцам: {месяц: [{date, name, plate, lit{поставщик: л}}]}"""
    wb = openpyxl.load_workbook(path, data_only=True)
    rows = []; disp = {}
    for ws in wb.worksheets:
        L = rap_layout(ws)
        if not L: continue
        for k, d in L['disp'].items(): disp.setdefault(k, d)
        last = None
        for r in range(next(i for i in range(1, 8) if str(ws.cell(i, L['name']).value or '').strip().lower() == 'марка') + 1, ws.max_row + 1):
            fio = ws.cell(r, L['fio']).value if L['fio'] else None
            if isinstance(fio, str) and fio.strip().upper().startswith('ИТОГО'): continue   # итоги не считаем, чтобы не задвоить
            d = parse_date(ws.cell(r, L['date']).value) or last
            if d: last = d
            lit = {k: num(ws.cell(r, c).value) for k, c in L['sup'].items()}
            if not any(lit.values()): continue
            rows.append(dict(date=d, name=str(ws.cell(r, L['name']).value or '').strip(), plate=str(ws.cell(r, L['plate']).value or '').strip(), lit=lit))
    bym = collections.defaultdict(list)
    for x in rows:
        if x['date']: bym[(x['date'].year, x['date'].month)].append(x)
    return bym, disp


# ---------- сопоставление машин ----------
def dig_score(v, rkey):
    """сколько гос.номер ведомости похож на ключ машины рапорта: 80 точный, 70 ключ внутри номера,
    65 слово номера равно цифрам ключа, 52 численно равно (638 = 0638); 0 - непохож"""
    pv = norm(v['plate']); kv = norm(rkey); kd = nd(rkey)
    if not pv or not kv: return 0
    if pv == kv: return 80
    if len(kv) >= 5 and kv in pv: return 70
    toks = tokens(v['plate'])
    if len(kd) >= 3:
        if kd in toks: return 65
        try:
            if any(t.isdigit() and int(t) == int(kd) for t in toks): return 52
        except Exception: pass
    return 0


def name_sim(v, r):
    """доля слов названия рапорта, найденных в названии ведомости (рапорт обычно короче: «Скания» <-> «Скания грузовой ...»)"""
    rt = [t for t in tokens(r['name'], True) if len(re.sub(r'\d', '', t)) >= 3]
    if not rt: return 0.0
    vt = [t for t in tokens(v['name'], True) if len(re.sub(r'\d', '', t)) >= 3]
    vd = [nd(t) for t in tokens(v['name'], True) + tokens(v['plate'])]
    hit = 0
    for t in rt:
        td = nd(t)
        tl = re.sub(r'\d', '', t)
        if any(x == t or (len(tl) >= 4 and (x.startswith(tl) or x.endswith(tl))) for x in vt): hit += 1
        elif len(tl) >= 5 and any(difflib.SequenceMatcher(None, a, b).ratio() >= 0.8 for a in vt for b in (t,)): hit += 1
        elif td and td in vd: hit += 1
    return hit / len(rt)


def match(ved, rap, manual):
    """ведомость -> рапорт. manual: {(марка, гос.№): ключ рапорта или '' (искать не нужно)}"""
    res = {}
    for v in ved:
        m = manual.get((v['name'].lower(), norm(v['plate']))) or manual.get((v['name'].lower(), ''))
        if m is not None:
            if m == '': res[id(v)] = (None, 'вручную: в рапорте нет', 200, []); continue
            r = next((x for x in rap if norm(x['key']) == norm(m) or x['name'].lower() == m.lower()), None)
            res[id(v)] = (r, 'вручную', 200, []); continue
        cands = []
        for r in rap:
            ds = dig_score(v, r['key'])
            if not ds: continue
            ns = name_sim(v, r)
            if ds < 70 and ns < 0.3: continue
            cands.append((ds + 30 * ns, r, ds, ns))
        cands.sort(key=lambda x: -x[0])
        if cands and (cands[0][2] >= 70 or cands[0][0] >= 55):
            best = cands[0]
            if len(cands) > 1 and cands[0][0] - cands[1][0] < 5 and cands[0][2] == cands[1][2]:
                res[id(v)] = (None, 'не однозначно', 0, [(c[1], c[0]) for c in cands[:3]]); continue
            how = {80: 'гос.номер', 70: 'часть гос.номера', 65: 'цифры номера', 52: 'цифры номера (без нуля)'}[best[2]]
            res[id(v)] = (best[1], how, best[0], [(c[1], c[0]) for c in cands[1:2]])
        else:
            weak = sorted([(r, dig_score(v, r['key']) + 30 * name_sim(v, r)) for r in rap], key=lambda x: -x[1])[:2]
            weak = [w for w in weak if w[1] >= 40]
            res[id(v)] = (None, 'не найдена', 0, weak)
    return res


# ---------- настройки ----------
def load_settings(folder):
    """Настройки_сверка.xlsx (создаётся при первом запуске): источники, свои, соответствие, цены на сторону"""
    p = os.path.join(folder, SET_NAME)
    if not os.path.exists(p):
        wb = openpyxl.Workbook()
        ws = wb.active; ws.title = 'Источники'
        ws.append(['Что написано в названии файла или листа ведомости', 'Колонка рапорта, с которой сверяем'])
        for a, b in DEFAULT_SOURCES: ws.append([a, b])
        ws.append(['', ''])
        ws.append(['Если лист ведомости не подходит ни под одну строку, сверка идёт с колонкой «Заправка общая».'])
        ws2 = wb.create_sheet('Свои'); ws2.append(['Значение колонки «Чье ТС» для своей техники (всё остальное - сторонние организации)']); ws2.append(['РЭМ'])
        ws3 = wb.create_sheet('Соответствие'); ws3.append(['Машина (ведомость)', 'Гос.№ (ведомость)', 'Гос.№ (рапорт)'])
        ws3.append(['', '', ''])
        ws3.append(['Сюда вписывают руками, если программа сопоставила неверно или не нашла машину: слева машина из ведомости, справа - гос.номер той же машины из рапорта. Чтобы машина считалась отсутствующей в рапорте, справа поставьте прочерк (-).'])
        ws4 = wb.create_sheet('Цены на сторону'); ws4.append(['Организация (как в «Чье ТС», достаточно части названия)', 'Цена, руб/л'])
        for w in (ws, ws2, ws3, ws4):
            w.column_dimensions['A'].width = 58; w.column_dimensions['B'].width = 34
            for c in w[1]: c.font = BOLD; c.fill = HEAD
        wb.save(p)
    wb = openpyxl.load_workbook(p, data_only=True)
    def rows(title, n):
        if title not in wb.sheetnames: return []
        out = []
        for r in wb[title].iter_rows(min_row=2, values_only=True):
            vals = [r[i] if i < len(r) else None for i in range(n)]
            if any(nz(x) for x in vals[:n - 1]) or (n == 3 and len(vals) > 2 and nz(vals[1])): out.append(vals)
        return out
    sources = [(str(a).strip().lower(), str(b).strip()) for a, b in rows('Источники', 2) if nz(a) and nz(b)]
    own = [str(a).strip().lower() for (a,) in rows('Свои', 1) if nz(a)]
    manual = {}
    for a, b, c in rows('Соответствие', 3):
        if nz(c):                                            # правая колонка заполнена: номер машины рапорта или прочерк
            manual[(str(a or '').strip().lower(), norm(b))] = '' if str(c).strip() in ('-', '—') else str(c).strip()
    prices = [(str(a).strip().lower(), num(b)) for a, b in rows('Цены на сторону', 2) if nz(a) and num(b) > 0]
    return dict(sources=sources or [(a.lower(), b) for a, b in DEFAULT_SOURCES], own=own or ['рэм'], manual=manual, prices=prices)


# ---------- сверка ----------
def reconcile(ved, bym, settings, disp=None):
    notes = []; disp = disp or {}
    if not bym: return None, ['В рапорте не нашёл строк с датами и заправками']
    month = max(bym, key=lambda m: sum(sum(x['lit'].values()) for x in bym[m]))
    other = [m for m in bym if m != month and bym[m]]
    if other: notes.append('В рапорте есть строки других месяцев (%s); сверка сделана только за %s' % (
        ', '.join('%02d.%d' % (m[1], m[0]) for m in other), '%02d.%d' % (month[1], month[0])))
    rows = bym[month]
    suppliers = collections.OrderedDict()
    for x in rows:
        for k, v in x['lit'].items():
            if v: suppliers.setdefault(k, 0); suppliers[k] += v
    # лист ведомости -> колонка рапорта
    colof = {}
    for v in ved:
        sig = ' '.join([v['file'], v['sheet'], v['title']]).lower()
        rule = next((b for a, b in settings['sources'] if a in sig), None)
        if rule is None:
            notes.append('Лист «%s» (%s): не понял, с какой колонкой рапорта сверять, взял «Заправка общая»' % (v['sheet'], v['file']))
            rule = 'Заправка общая'
        if rule.lower() not in suppliers and rule.lower() != 'заправка общая':
            notes.append('В рапорте нет колонки «%s» (нужна для листа «%s»)' % (rule, v['sheet']))
        colof[(v['file'], v['sheet'])] = rule
    # машины рапорта
    rap = {}
    for x in rows:
        key = norm(x['plate']) or ('имя:' + nname(x['name']))
        r = rap.setdefault(key, dict(key=x['plate'] if norm(x['plate']) else x['name'], norm=key, name=x['name'], days=collections.defaultdict(lambda: collections.defaultdict(float))))
        for k, v in x['lit'].items():
            if v: r['days'][x['date'].day][k] += v
    rap = list(rap.values())
    mm = match(ved, rap, settings['manual'])
    for v in ved: v['col'] = colof[(v['file'], v['sheet'])]
    groups = []   # группы сравнения: машина рапорта (+ машины ведомости) либо одна машина ведомости без пары
    seen_r = set()
    byv = {id(v): v for v in ved}
    pending = list(ved)
    # сначала закреплённые за рапортом
    gmap = {}
    for v in pending:
        r, how, sc, weak = mm[id(v)]
        if r is not None:
            g = gmap.get(r['norm'])
            if g is None:
                g = dict(rap=r, ved=[], how=how, weak=[], ved_how=[]); gmap[r['norm']] = g; groups.append(g); seen_r.add(r['norm'])
            g['ved'].append(v); g['ved_how'].append(how)
    lone = {}
    for v in pending:
        r, how, sc, weak = mm[id(v)]
        if r is None:
            k = (nname(v['name']), norm(v['plate']))
            if k in lone: lone[k]['ved'].append(v); lone[k]['ved_how'].append(how)   # та же машина на втором листе
            else:
                g = dict(rap=None, ved=[v], how=how, weak=weak, ved_how=[how]); lone[k] = g; groups.append(g)
    maincols = collections.Counter(v['col'] for v in ved if v['total']).most_common(1)[0][0]
    for r in rap:
        if r['norm'] not in seen_r and sum(lit.get(maincols.lower(), 0) for lit in r['days'].values()) > 0.005:
            groups.append(dict(rap=r, ved=[], how='только рапорт', weak=[], col=maincols))   # только с литрами в нужной колонке
    # расчёт по группам
    out = []; daydiff = []
    for g in groups:
        cols = sorted({v['col'] for v in g['ved']}) or [g.get('col') or 'Заправка общая']
        ckey = cols[0].lower()                       # колонки рапорта внутри программы - в нижнем регистре
        vd = collections.defaultdict(float)
        for v in g['ved']:
            for d, q in v['days'].items(): vd[d] += q
        vtot = sum(vd.values())
        rd = collections.defaultdict(float)
        if g['rap']:
            for d, lit in g['rap']['days'].items():
                rd[d] += lit.get(ckey, 0) if ckey != 'заправка общая' else sum(lit.values())
        rtot = sum(rd.values())
        diff = vtot - rtot
        nd_ = sum(1 for d in range(1, 32) if abs(vd.get(d, 0) - rd.get(d, 0)) > 0.005) if (g['rap'] and g['ved']) else 0
        for d in (range(1, 32) if (g['rap'] and g['ved']) else []):
            a, b = vd.get(d, 0), rd.get(d, 0)
            if abs(a - b) > 0.005:
                daydiff.append(dict(day=d, names='; '.join(v['name'] for v in g['ved']) or (g['rap']['name'] if g['rap'] else ''),
                                    plates='; '.join(v['plate'] for v in g['ved'] if v['plate']) or (g['rap']['key'] if g['rap'] else ''), ved=a, rap=b))
        if not g['rap']:
            st = 'нет в рапорте'
        elif not g['ved']:
            st = 'нет в ведомости'
        elif abs(diff) <= 0.005 and nd_ == 0: st = 'совпадает'
        elif abs(diff) <= 0.005: st = 'совпадает за месяц, расходится по дням'
        else: st = 'расхождение'
        other = ''
        if g['rap'] and ckey != 'заправка общая':
            o = {k: sum(l.get(k, 0) for l in g['rap']['days'].values()) for k in set().union(*(l.keys() for l in g['rap']['days'].values())) if k}
            o = {disp.get(k, k): round(x, 2) for k, x in o.items() if x and k != ckey}
            if o and (abs(diff) > 0.005 or not g['ved']): other = '; '.join('%s %.10g л' % (k, x) for k, x in o.items())
        out.append(dict(names='; '.join(v['name'] for v in g['ved']), plates='; '.join(dict.fromkeys(v['plate'] for v in g['ved'] if v['plate'])),
                        owns='; '.join(dict.fromkeys(v['own'] for v in g['ved'])), sheets='; '.join(dict.fromkeys(v['sheet'] for v in g['ved'])),
                        vtot=vtot, vd=vd, per_sheet={s: sum(sum(v['days'].values()) for v in g['ved'] if v['sheet'] == s) for s in {v['sheet'] for v in g['ved']}},
                        rname=g['rap']['name'] if g['rap'] else '', rkey=g['rap']['key'] if g['rap'] else '', rtot=rtot, rd=rd,
                        diff=diff, ndays=nd_, status=st, how=g['how'], other=other, col=cols[0],
                        weak='; '.join('%s (%s)' % (w[0]['name'], w[0]['key']) for w in g['weak']),
                        ved=g['ved'], ved_how=g.get('ved_how', [g['how']] * len(g['ved'])), nved=len(g['ved'])))
    order = {'расхождение': 0, 'нет в рапорте': 1, 'нет в ведомости': 2, 'совпадает за месяц, расходится по дням': 3, 'совпадает': 4}
    out.sort(key=lambda o: (order.get(o['status'], 9), -abs(o['diff']), o['names'] or o['rname']))
    for s in suppliers: disp.setdefault(s, s)
    return dict(month=month, out=out, daydiff=daydiff, suppliers=suppliers, notes=notes, rap=rap, disp=disp), notes


def update_settings(folder, out, ved, settings):
    """дописывает в настройки: машины, которые не нашлись в рапорте (чтобы вписать номер вручную),
    и сторонние организации из ведомости (чтобы поставить цену). Ничего не перезаписывает."""
    p = os.path.join(folder, SET_NAME); notes = []
    try:
        wb = openpyxl.load_workbook(p)
        if 'Соответствие' not in wb.sheetnames: wb.create_sheet('Соответствие')
        ws = wb['Соответствие']
        have = set()
        for row in ws.iter_rows(min_row=2, values_only=True):
            if nz(row[0]) or nz(row[1]): have.add((str(row[0] or '').strip().lower(), norm(row[1])))
        add = 0
        for o in out['out']:
            if o['nved'] and not o['rkey'] and o['how'] != 'вручную: в рапорте нет':
                for v in o['ved']:
                    k = (v['name'].lower(), norm(v['plate']))
                    if k in have: continue
                    ws.append([v['name'], v['plate'], '', 'не нашлась в рапорте автоматически' + ('; похожие: ' + o['weak'] if o['weak'] else '')])
                    have.add(k); add += 1
        if 'Цены на сторону' not in wb.sheetnames: wb.create_sheet('Цены на сторону')
        w4 = wb['Цены на сторону']
        if w4.max_row < 1: w4.append(['Организация (как в «Чье ТС», достаточно части названия)', 'Цена, руб/л'])
        havep = [str(r[0]).strip().lower() for r in w4.iter_rows(min_row=2, values_only=True) if nz(r[0])]
        addp = 0
        for ownv in dict.fromkeys(v['own'] for v in ved if v['total']):
            if not ownv or ownv.lower() in settings['own']: continue
            if not any(ownv.lower().startswith(h) or h in ownv.lower() for h in havep):
                w4.append([ownv, '']); havep.append(ownv.lower()); addp += 1
        if add or addp: wb.save(p)
        if add: notes.append('В настройки (лист «Соответствие») дописано машин без пары в рапорте: %d' % add)
        if addp: notes.append('В настройки (лист «Цены на сторону») дописаны организации: %d' % addp)
    except PermissionError:
        notes.append('Файл настроек открыт в Excel - список ненайденных машин в него не дописан')
    except Exception as e:
        notes.append('Не получилось дописать настройки: %s' % str(e)[:80])
    return notes


def build(out, path, ved, settings):
    """книга «Сверка топлива.xlsx»"""
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = 'Сверка'
    mon = '%02d.%d' % (out['month'][1], out['month'][0])
    tot_v = sum(o['vtot'] for o in out['out']); tot_r = sum(o['rtot'] for o in out['out'])
    n = {k: [0, 0.0] for k in ('расхождение', 'нет в рапорте', 'нет в ведомости', 'совпадает за месяц, расходится по дням', 'совпадает')}
    for o in out['out']:
        n[o['status']][0] += 1; n[o['status']][1] += o['diff']
    ws['A1'] = 'Сверка топлива за %s' % mon; ws['A1'].font = Font(bold=True, size=14)
    ws['A2'] = 'Ведомость: %s' % ', '.join(sorted({v['file'] for v in ved}))
    ws['A3'] = 'Рапорт: %s' % out.get('rapname', '')
    ws['A4'] = 'Сверяем с колонкой рапорта: %s' % '; '.join(sorted({o['col'] for o in out['out'] if o['ved']}))
    ws['A5'] = 'Выдано по ведомости: %.10g л   Записано в рапорте: %.10g л   Расхождение: %+.10g л' % (tot_v, tot_r, tot_v - tot_r); ws['A5'].font = BOLD
    ws['A6'] = 'Расхождения: %d (маш.) %+.10g л   Нет в рапорте: %d, %.10g л   Нет в ведомости: %d, %.10g л   Совпадает: %d' % (
        n['расхождение'][0], n['расхождение'][1], n['нет в рапорте'][0], n['нет в рапорте'][1],
        n['нет в ведомости'][0], -n['нет в ведомости'][1], n['совпадает'][0] + n['совпадает за месяц, расходится по дням'][0])
    hdr = ['Машина (ведомость)', 'Гос.№', 'Чьё ТС', 'Лист ведомости', 'Выдано по ведомости, л', 'Записано в рапорте, л',
           'Расхождение, л (ведомость - рапорт)', 'Расхождений по дням', 'Машина (рапорт)', 'Гос.№ (рапорт)', 'Результат',
           'По листам ведомости, л', 'Другие колонки рапорта по этой машине', 'Кандидаты при отсутствии соответствия']
    hr = 8
    for i, h in enumerate(hdr, 1):
        c = ws.cell(hr, i, h); c.font = BOLD; c.fill = HEAD; c.border = THIN; c.alignment = Alignment(wrap_text=True, vertical='center')
    fill = {'расхождение': RED, 'нет в рапорте': YEL, 'нет в ведомости': ORG, 'совпадает за месяц, расходится по дням': YEL}
    r = hr + 1
    for o in out['out']:
        vals = [o['names'] or '', o['plates'], o['owns'], o['sheets'], o['vtot'] or None, o['rtot'] or None,
                (round(o['diff'], 2) or None), o['ndays'] or None, o['rname'], o['rkey'], o['status'],
                '; '.join('%s: %.10g' % (k, x) for k, x in o['per_sheet'].items()) or None, o['other'] or None, o['weak'] or None]
        for i, val in enumerate(vals, 1):
            c = ws.cell(r, i, val); c.border = THIN
            if i in (5, 6, 7): c.number_format = '#,##0.##'
        if o['status'] in fill: ws.cell(r, 11).fill = fill[o['status']]
        elif o['status'] == 'совпадает': ws.cell(r, 11).fill = GRN
        r += 1
    for i, val in enumerate(['ИТОГО', '', '', '', round(tot_v, 2), round(tot_r, 2), round(tot_v - tot_r, 2)], 1):
        c = ws.cell(r, i, val); c.font = BOLD; c.border = THIN; c.fill = GREY
        if i in (5, 6, 7): c.number_format = '#,##0.##'
    for col, w in zip('ABCDEFGHIJKLMN', (44, 18, 26, 18, 14, 14, 16, 12, 30, 14, 22, 26, 34, 34)): ws.column_dimensions[col].width = w
    ws.freeze_panes = ws.cell(hr + 1, 1)
    ws.auto_filter.ref = 'A%d:N%d' % (hr, r - 1)
    # --- по дням
    w2 = wb.create_sheet('Расхождения по дням')
    w2['A1'] = 'По дням, где числа не сошлись (машины, которые сопоставлены). Положительная разница: по ведомости больше, чем в рапорте.'; w2['A1'].font = Font(italic=True)
    h2 = ['День', 'Машина', 'Гос.№', 'Выдано по ведомости, л', 'Записано в рапорте, л', 'Разница, л']
    for i, h in enumerate(h2, 1):
        c = w2.cell(3, i, h); c.font = BOLD; c.fill = HEAD; c.border = THIN
    rr = 4
    for d in sorted(out['daydiff'], key=lambda d: (d['day'], d['names'])):
        for i, val in enumerate([d['day'], d['names'], d['plates'], d['ved'], d['rap'], round(d['ved'] - d['rap'], 2)], 1):
            c = w2.cell(rr, i, val); c.border = THIN
            if i >= 4: c.number_format = '#,##0.##'
        rr += 1
    if rr == 4: w2['A4'] = 'Расхождений по дням нет.'
    for col, w in zip('ABCDEF', (8, 50, 18, 16, 16, 12)): w2.column_dimensions[col].width = w
    # --- сторонние организации
    w3 = wb.create_sheet('Сторонние организации')
    w3['A1'] = 'Топливо, выданное по ведомости технике сторонних организаций (колонка «Чье ТС»). Сумма считается по цене из настроек.'; w3['A1'].font = Font(italic=True)
    h3 = ['Организация (Чье ТС)', 'Машина', 'Гос.№', 'Лист ведомости', 'Литров', 'Цена, руб/л', 'Сумма, руб']
    for i, h in enumerate(h3, 1):
        c = w3.cell(3, i, h); c.font = BOLD; c.fill = HEAD; c.border = THIN
    rr = 4; tot_l = 0.0
    for v in sorted(ved, key=lambda v: (v['own'].lower(), v['name'])):
        if not v['own'] or v['own'].lower() in settings['own'] or not v['total']: continue
        price = next((p for k, p in settings['prices'] if k in v['own'].lower()), None)
        for i, val in enumerate([v['own'], v['name'], v['plate'], v['sheet'], v['total'], price], 1):
            c = w3.cell(rr, i, val); c.border = THIN
            if i in (5, 6, 7): c.number_format = '#,##0.##'
        if price: w3.cell(rr, 7, '=E%d*F%d' % (rr, rr)).number_format = '#,##0.##'
        tot_l += v['total']; rr += 1
    if rr == 4: w3['A4'] = 'Сторонней техники в ведомости нет.'
    else:
        c = w3.cell(rr, 1, 'ИТОГО'); c.font = BOLD
        c = w3.cell(rr, 5, round(tot_l, 2)); c.font = BOLD; c.number_format = '#,##0.##'
        if settings['prices']: c = w3.cell(rr, 7, '=SUM(G4:G%d)' % (rr - 1)); c.font = BOLD; c.number_format = '#,##0.##'
    for col, w in zip('ABCDEFG', (40, 46, 18, 18, 12, 12, 14)): w3.column_dimensions[col].width = w
    # --- соответствие машин
    w4 = wb.create_sheet('Соответствие машин')
    w4['A1'] = 'Как машины ведомости сопоставлены с машинами рапорта. Если неверно или не найдено: впишите пару в настройки, лист «Соответствие».'; w4['A1'].font = Font(italic=True)
    h4 = ['Машина (ведомость)', 'Гос.№ (ведомость)', 'Лист', 'Машина (рапорт)', 'Гос.№ (рапорт)', 'Как сопоставлено']
    for i, h in enumerate(h4, 1):
        c = w4.cell(3, i, h); c.font = BOLD; c.fill = HEAD; c.border = THIN
    rr = 4
    for o in out['out']:
        for v, hv in zip(o['ved'], o['ved_how']):
            for i, val in enumerate([v['name'], v['plate'], v['sheet'], o['rname'], o['rkey'], hv if o['rkey'] else o['how']], 1):
                w4.cell(rr, i, val).border = THIN
            if o['status'] == 'совпадает': w4.cell(rr, 6).fill = GRN
            elif o['status'] in fill: w4.cell(rr, 6).fill = fill[o['status']]
            rr += 1
    for o in out['out']:
        if o['nved'] == 0:
            for i, val in enumerate(['', '', '', o['rname'], o['rkey'], 'в рапорте есть, в ведомости нет'], 1):
                c = w4.cell(rr, i, val); c.border = THIN
            c.fill = ORG
            rr += 1
    for col, w in zip('ABCDEF', (50, 18, 16, 34, 14, 26)): w4.column_dimensions[col].width = w
    # --- итоги по источникам
    w5 = wb.create_sheet('Итоги по источникам')
    h5 = ['Источник', 'Литров']
    for i, h in enumerate(h5, 1):
        c = w5.cell(2, i, h); c.font = BOLD; c.fill = HEAD; c.border = THIN
    rr = 3
    for f, s in sorted({(v['file'], v['sheet']) for v in ved}):
        c = w5.cell(rr, 1, 'Ведомость: %s, лист «%s»' % (f, s)); c.border = THIN
        c = w5.cell(rr, 2, round(sum(v['total'] for v in ved if v['file'] == f and v['sheet'] == s), 2)); c.border = THIN; c.number_format = '#,##0.##'; rr += 1
    c = w5.cell(rr, 1, 'Всего по ведомости'); c.font = BOLD; c.border = THIN
    c = w5.cell(rr, 2, round(tot_v, 2)); c.font = BOLD; c.border = THIN; c.number_format = '#,##0.##'; rr += 2
    for k, x in out['suppliers'].items():
        c = w5.cell(rr, 1, 'Рапорт: %s' % out['disp'].get(k, k)); c.border = THIN
        c = w5.cell(rr, 2, round(x, 2)); c.border = THIN; c.number_format = '#,##0.##'; rr += 1
    c = w5.cell(rr, 1, 'Рапорт: всего заправлено'); c.font = BOLD; c.border = THIN
    c = w5.cell(rr, 2, round(sum(out['suppliers'].values()), 2)); c.font = BOLD; c.border = THIN; c.number_format = '#,##0.##'
    w5.column_dimensions['A'].width = 62; w5.column_dimensions['B'].width = 14
    # --- замечания
    if out['notes']:
        w6 = wb.create_sheet('Замечания')
        w6.column_dimensions['A'].width = 120
        for i, t in enumerate(out['notes'], 1): w6.cell(i, 1, t)
    wb.save(path)


def run(folder, log=print):
    notes = []
    files = [f for f in glob.glob(os.path.join(folder, '*.xlsx')) if not os.path.basename(f).startswith('~$')]
    rapf, vedf = [], []
    for f in files:
        b = os.path.basename(f).lower()
        if b.startswith(OUT_NAME[:-5].lower()) or b.startswith(SET_NAME[:-5].lower()): continue
        try: wb = openpyxl.load_workbook(f, read_only=True)
        except Exception as e:
            notes.append('Не открыть файл %s: %s' % (os.path.basename(f), str(e)[:80])); continue
        names = wb.sheetnames
        is_rap = 'рапорт' in b or any(rap_layout(wb[n]) for n in names if hasattr(wb[n], 'cell') and wb[n].max_row)
        wb.close()
        (rapf if is_rap else vedf).append(f)
    if not rapf: raise Exception('В папке не нашёл рапорт диспетчера (файл с названием «Рапорт» или листами «АТ»/«ТТ»).')
    if not vedf: raise Exception('В папке не нашёл ведомость заправки (таблица «Марка техники / Чье ТС / Гос.№» и дни месяца).')
    if len(rapf) > 1: notes.append('Рапортов несколько, взят последний по дате изменения: %s' % os.path.basename(max(rapf, key=os.path.getmtime)))
    rap = max(rapf, key=os.path.getmtime)
    settings = load_settings(folder)
    ved = []
    for f in vedf:
        v, n = read_ved(f); ved += v; notes += n
    if not ved: raise Exception('В ведомости не нашёл строк с выдачей топлива (числа по дням месяца).')
    bym, disp = read_raport(rap)
    out, n = reconcile(ved, bym, settings, disp)
    notes += n
    out['rapname'] = os.path.basename(rap)
    upd = update_settings(folder, out, ved, settings)      # замечения о дополнении настроек - в журнал и на лист «Замечания»
    notes += upd
    settings = load_settings(folder)
    out['notes'] = [n for n in out['notes'] if not n.startswith('В настройки')] + upd
    outp = os.path.join(folder, OUT_NAME)
    build(out, outp, ved, settings)
    tot_v = sum(o['vtot'] for o in out['out']); tot_r = sum(o['rtot'] for o in out['out'])
    st = collections.Counter(o['status'] for o in out['out'])
    log('ведомость: %d машин, рапорт: %s, групп: %d' % (len(ved), out['rapname'], len(out['out'])))
    return dict(out=out, path=outp, tot_v=tot_v, tot_r=tot_r, st=st, notes=notes)


def build_gui():
    import tkinter as tk
    root = tk.Tk(); root.withdraw()
    return root


def selftest(outfile):
    """самопроверка внутри exe: собирает маленькую ведомость и рапорт, сверяет, сверяет ответ с ожидаемым"""
    import tempfile, shutil
    d = tempfile.mkdtemp()
    try:
        wv = openpyxl.Workbook(); ws = wv.active; ws.title = 'УАЗ'
        ws['A1'] = 'Заправочная ведомость, с УАЗ С122ОС г. Кушва'
        ws.append([]); ws.append(['Марка техники', 'Чье ТС', 'Гос.№'] + list(range(1, 32)))
        ws.append(['Экскаватор DOOSAN', 'РЭМ', 'ТА 1261'] + [500, 0, 300] + [None] * 28)       # 800 = 800 -> совпадает
        ws.append(['Экскаватор SANY', 'РЭМ', '2697 (638)'] + [100, 0, 0] + [None] * 28)          # 100 против 153 -> расхождение
        ws.append(['Генератор № 1 (107)', '', ''] + [50, 0, 0] + [None] * 28)                   # в рапорте нет
        ws.append(['Экскаватор ПКС', 'ООО ПКС', '1632 ТА 66'] + [0, 200, 0] + [None] * 28)       # сторонняя
        ws.append(['Приход Дубов Кушва', '', ''] + [650, 200, 300] + [None] * 28)               # служебная
        wv.save(os.path.join(d, 'Ведомость.xlsx'))
        wr = openpyxl.Workbook(); w = wr.active; w.title = 'ТТ'
        w.append(['Рапорт (собран из единой записи)'])
        w.append([None, 'Дата', 'Ф.И.О.', 'Марка', 'Гос.№', None, None, None, None, None, 'ГП', 'ГП ЦХХ', 'Качканар база', 'Кушва база', None, 'Лукойл', 'Союзник', 'Заправка общая', 'Вид топлива'])
        w.append([None, datetime.date(2026, 11, 1), 'Иванов И.И.', 'Экскаватор DOOSAN-340', 'ТА1261', None, None, None, None, None, None, None, None, 500, None, None, None, 500, 'ДТ'])
        w.append([None, datetime.date(2026, 11, 3), 'Иванов И.И.', 'Экскаватор DOOSAN-340', 'ТА1261', None, None, None, None, None, None, None, None, 300, None, None, None, 300, 'ДТ'])
        w.append([None, datetime.date(2026, 11, 1), 'ИТОГО ТА1261', 'Экскаватор DOOSAN-340', 'ТА1261', None, None, None, None, None, None, None, None, 800, None, None, None, 800])
        w.append([None, datetime.date(2026, 11, 1), 'Петров П.П.', 'Экскаватор SANY 169', 'ЕК2697', None, None, None, None, None, None, None, None, 153, None, None, None, 153, 'ДТ'])
        w.append([None, datetime.date(2026, 11, 2), 'Петров П.П.', 'Манипулятор Камаз', 'Т585ОТ', None, None, None, None, None, None, None, None, 70, None, None, None, 70, 'ДТ'])
        wr.save(os.path.join(d, 'Рапорт (собран).xlsx'))
        res = run(d, log=lambda *a: None)
        got = {(o['rname'] or o['names']): (o['status'], round(o['diff'], 2)) for o in res['out']['out']}
        exp = {'Экскаватор DOOSAN-340': ('совпадает', 0.0), 'Экскаватор SANY 169': ('расхождение', -53.0),
               'Генератор № 1 (107)': ('нет в рапорте', 50.0), 'Экскаватор ПКС': ('нет в рапорте', 200.0), 'Манипулятор Камаз': ('нет в ведомости', -70.0)}
        assert got == exp, 'несовпадение: %s' % got
        wb = openpyxl.load_workbook(res['path']); assert 'Сторонние организации' in wb.sheetnames
        assert os.path.exists(os.path.join(d, SET_NAME))
        txt = 'OK: сверка %d групп, статусы %s' % (len(res['out']['out']), dict(res['st']))
        if outfile: open(outfile, 'w', encoding='utf-8').write(txt)
        print(txt)
    finally:
        shutil.rmtree(d, ignore_errors=True)


def main():
    if '--selftest' in sys.argv:
        i = sys.argv.index('--selftest')
        selftest(sys.argv[i + 1] if len(sys.argv) > i + 1 else None)
        return
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    if args: folder = args[0]
    elif getattr(sys, 'frozen', False): folder = os.path.dirname(sys.executable)
    else: folder = os.getcwd()
    gui = getattr(sys, 'frozen', False)
    def show(title, text, err=False):
        if gui:
            from tkinter import messagebox
            build_gui()
            (messagebox.showerror if err else messagebox.showinfo)(title, text)
        else: print(text)
    try:
        res = run(folder, log=lambda *a: None)
        st = res['st']
        show('Сверка топлива',
             'Готово за %02d.%d.\n\n'
             'Выдано по ведомости: %.10g л\nЗаписано в рапорте: %.10g л\nРасхождение: %+.10g л\n\n'
             'Совпадает машин: %d\nРасхождения: %d\nНет в рапорте: %d\nНет в ведомости: %d\n\n'
             'Файл создан рядом с программой:\n  %s\n\n'
             'Расхождения - вверху листа «Сверка» и на листе «Расхождения по дням».'
             % (res['out']['month'][1], res['out']['month'][0], res['tot_v'], res['tot_r'], res['tot_v'] - res['tot_r'],
                st.get('совпадает', 0) + st.get('совпадает за месяц, расходится по дням', 0), st.get('расхождение', 0),
                st.get('нет в рапорте', 0), st.get('нет в ведомости', 0), OUT_NAME))
        try:
            if sys.platform.startswith('win'): os.startfile(res['path'])   # окно с итогом закрыли - открываем файл
        except Exception: pass
    except PermissionError as pe:
        fn = os.path.basename(getattr(pe, 'filename', '') or '') or OUT_NAME
        show('Сверка топлива', 'Файл "%s" сейчас открыт в Excel, поэтому программа не может его перезаписать.\n\n'
             'Закройте его в Excel и запустите программу снова.' % fn, err=True)
    except Exception as e:
        show('Сверка топлива', 'Ошибка: %s' % e, err=True)


if __name__ == '__main__':
    main()
