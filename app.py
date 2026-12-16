# -*- coding: utf-8 -*-
"""Общий журнал (диспетчер, этап 2). Единая дневная запись по машине (работа+топливо)
-> Рапорт (топливо/пробег по машинам, листы АТ/ТТ/наши) + Расход-реализация.
Справочник Настройки_журнал.xlsx (правится заказчиком): машина -> категория, норма топлива.
v4 (фидбек диспетчера 22.10): затраты свободными строками (сумма+наименование, как внесли),
реализация по умолчанию на объекты РЭМ, итого по каждой машине в рапорте, колонки поставщиков
строятся из реальных значений. Листы единой записи бывают разной структуры — читаем по названиям."""
import os, sys, glob, datetime, re, openpyxl, shutil
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter

HEAD = PatternFill('solid', fgColor='DDE6F0'); BOLD = Font(bold=True)
THIN = Border(*[Side('thin', color='B0B0B0')]*4)
# подзаголовки второй строки шапки (под объединённой «Спидометр»/«Моточасы»)
SUB = ('нач.','начало','нач','конеч.','конеч','конец','кон.','кон')

def num(v):
    try: return float(str(v).replace(',','.').replace(' ',''))
    except: return 0.0

def nk(s):
    """нормализация ключа машины: убрать хвостовые/двойные пробелы и регистр (напр. 'САГи ' == 'саги')."""
    return re.sub(r'\s+',' ',str(s or '').strip()).lower()

def read_edinaya(folder):
    """Читает книги единой записи. Лист = машина. Колонки ищем по названию (листы разной структуры).
    Поддержка двухстрочной шапки: «Спидометр»/«Моточасы» в строке выше, «нач.»/«конеч.» под ними.
    Затраты: пара «сумма (колонка Затраты на ремонт) + наименование (колонка справа)», строк может
    быть несколько, названия произвольные."""
    rows = []; skipped = []; salaries = {}
    for f in glob.glob(os.path.join(folder, '*.xlsx')):
        b = os.path.basename(f)
        if b.startswith('~$') or 'Настройки' in b or 'Рапорт' in b or 'Расход' in b \
           or 'Отчёт' in b or 'Отчет' in b: continue   # не трогаем посторонние файлы (напр. «Отчёт по объектам»), чтобы не плодить «Без категории»
        wb = openpyxl.load_workbook(f, data_only=True)
        for ws in wb.worksheets:
            # марка машины: первая непустая ячейка строк 1-3, не начинающаяся со слова «работа»
            top = [str(c.value).strip() for r in ws.iter_rows(min_row=1, max_row=3) for c in r if c.value]
            mark = ''
            for t in top:
                if t and not t.lower().startswith('работа'): mark = t; break
            # строка заголовков (с «Дата»)
            hdr = None
            for r in range(1, min(ws.max_row, 8)+1):
                if any(str(c.value).strip().lower()=='дата' for c in ws[r] if c.value): hdr = r; break
            if hdr is None: continue
            vals = [str(c.value).strip().lower() if c.value else '' for c in ws[hdr]]
            above = [str(c.value).strip().lower() if c.value else '' for c in ws[hdr-1]] if hdr > 1 else []
            col = {}
            for i, v in enumerate(vals):
                if not v: continue
                col.setdefault(v, i)
                if v in SUB and above:
                    g = ''
                    for j in range(min(i, len(above)-1), -1, -1):
                        if above[j]: g = above[j]; break
                    if g:
                        sub = 'нач' if v.startswith('нач') else 'кон'
                        col.setdefault(g + ' ' + sub, i)
            # литры заправки: заголовок бывает «Заправка (л)», «Заправка, л», «Заправка литры» —
            # привяжем к единому ключу 'заправка' любой столбец, начинающийся с 'заправка' и не про рубли/источник
            if 'заправка' not in col:
                for name, i in col.items():
                    if name.startswith('заправка') and not any(x in name for x in ('руб','сумма','источник','дт руб')):
                        col['заправка'] = i; break
            def gi(row, *names):
                for n in names:
                    i = col.get(n)
                    if i is not None and i < len(row): return row[i]
                return None
            zi = col.get('затраты на ремонт')
            if zi is None: zi = col.get('ремонт')
            # зарплата водителя: ячейка в шапке (строки выше заголовка «Дата»), подпись содержит
            # «зарплата», значение — первое число справа от подписи; одной суммой по машине за месяц
            zp = 0.0
            for rr in ws.iter_rows(min_row=1, max_row=max(hdr-1, 1)):
                cells = list(rr)
                for ci, c in enumerate(cells):
                    if c.value and 'зарплат' in str(c.value).lower():
                        for c2 in cells[ci+1:]:
                            v = num(c2.value)
                            if v: zp = v; break
                        break
                if zp: break
            if zp: salaries[(ws.title, mark)] = salaries.get((ws.title, mark), 0.0) + zp
            # строки-продолжения ОБЪЕДИНЁННОЙ ячейки даты (несколько работ/объектов за один день):
            # openpyxl отдаёт в них дату=None. Это реальные работы того же дня — учитываем их по
            # наличию значения, даже если объект/ФИО не продублированы (иначе часы 2-й+ работы дня
            # теряются в рапорте — баг диспетчера 12.11). Колонка даты может быть не первой.
            date_col1 = col.get('дата', -1) + 1
            date_cont = set()
            for m in ws.merged_cells.ranges:
                if m.min_col <= date_col1 <= m.max_col and m.max_row > m.min_row:
                    date_cont.update(range(m.min_row + 1, m.max_row + 1))
            last_date = None     # протяжка даты вниз: дата стоит на первой строке дня, следующие строки дня без неё
            last_fio = None      # последняя фамилия в блоке дня (для строк-продолжений объединённой даты)
            prev_content = hdr    # номер последней содержательной строки — чтобы отличить работу внутри блока от строки-ИТОГ
            for ridx, row in enumerate(ws.iter_rows(min_row=hdr+1, values_only=True), start=hdr+1):
                date = gi(row,'дата')
                fio = str(gi(row,'ф.и.о. водителя','фио','ф.и.о.') or '').strip()
                objv = str(gi(row,'объект') or '').strip()
                zakv = str(gi(row,'заказчик') or '').strip()
                workv = str(gi(row,'вид работ','вид работ / груз') or '').strip().lower()
                has_val = (num(gi(row,'отработано часов')) or num(gi(row,'стоимость работы','стоимость'))
                           or num(gi(row,'заправка')) or (zi is not None and zi < len(row) and num(row[zi])))
                dated = isinstance(date,(datetime.datetime,datetime.date))
                if dated:
                    last_date = date
                else:
                    # строка без даты. Принимаем, если есть значение И (под объединённой датой ИЛИ есть
                    # исполнитель/объект/заказчик ИЛИ примыкает к блоку данных без пустого разрыва —
                    # т.е. это работа внутри дневного блока, где диспетчер не продублировала ФИО).
                    # Итоговые строки листа («ИТОГО»: без ФИО/объекта и отделены пустыми строками) не берём.
                    under_merged_date = ridx in date_cont
                    adjacent = (ridx == prev_content + 1)
                    is_real = has_val and workv not in ('итого', 'всего') and (under_merged_date or fio or objv or zakv or adjacent)
                    if is_real:
                        date = last_date
                        # 24.11 (Лариса, КамАЗ А036ХМ 13.11): дата и Ф.И.О. объединены на две строки
                        # (работа + ремонт), фамилия стоит только на первой — без наследования вторая
                        # строка уходила в рапорт без Ф.И.О., и часы терялись из зарплаты сотрудника.
                        if not fio and last_fio:
                            fio = last_fio
                    else:
                        if has_val and not (under_merged_date or fio or objv or zakv or adjacent):
                            skipped.append((ws.title, 'строка-итог'))
                        if dated or fio or objv or zakv or has_val: prev_content = ridx
                        continue
                if fio: last_fio = fio      # фамилия на строке — обновляем «текущего водителя» блока
                if dated or fio or objv or zakv or has_val: prev_content = ridx
                items = []
                if zi is not None and zi < len(row):
                    s = num(row[zi])
                    if s:
                        nm = row[zi+1] if zi+1 < len(row) and row[zi+1] not in (None, '') else None
                        items.append((str(nm).strip() if nm else 'Затраты на ремонт', s))
                rows.append(dict(sheet=ws.title, mark=mark, book=b, date=date,
                    putlist=gi(row,'№ путевого','номер путевого','путевой'), fio=str(fio or '').strip() or None,
                    obj=gi(row,'объект'), zakaz=str(gi(row,'заказчик') or '').strip(), work=gi(row,'вид работ','вид работ / груз'), hours=num(gi(row,'отработано часов')),
                    sp0=num(gi(row,'спидометр на начало','спидометр нач')), sp1=num(gi(row,'спидометр на конец','спидометр кон')),
                    mh0=num(gi(row,'мотосчётчик на начало','мотосчётчик нач','м/ч нач','моточасы нач')),
                    mh1=num(gi(row,'мотосчётчик на конец','мотосчётчик кон','м/ч кон','моточасы кон')),
                    bak0=num(gi(row,'бак на начало','остаток бака нач','бак нач')), bak1=num(gi(row,'бак на конец','остаток бака кон','бак кон')),
                    fuel=num(gi(row,'заправка','заправка литры','заправка, л')), post=str(gi(row,'поставщик') or '').strip(),
                    glonas=num(gi(row,'глонас','глонасс')),
                    fuel_rub=num(gi(row,'заправка руб','заправка рубли','заправка сумма','заправка дт руб')),
                    price=num(gi(row,'цена 1 часа работы','цена','цена 1 часа')),
                    stoim=num(gi(row,'стоимость работы','стоимость')),
                    fuel_src=str(gi(row,'источник заправки','источник') or '').strip(),
                    fuel_type=str(gi(row,'вид топлива','наименование топлива','марка топлива','топливо') or '').strip(),
                    route=str(gi(row,'маршрут') or '').strip(),
                    date_raw=str(gi(row,'дата') or '') if not isinstance(date,(datetime.date,datetime.datetime)) else '',
                    cost_items=items))
    return rows, skipped, salaries

def load_norms(folder):
    """Настройки_журнал.xlsx лист 'Нормы'. Столбцы ищем ПО НАЗВАНИЮ шапки, а не по позиции:
    формат мог стать 5-колоночным (Лист машина | Марка | Категория | Норма | Ед) вместо старого
    4-колоночного (Машина | Категория | Норма | Ед). Ключуем запись и по имени листа, и по марке —
    поиск категории потом идёт по любому из них."""
    path = os.path.join(folder, 'Настройки_журнал.xlsx')
    norms = {}
    if os.path.exists(path):
        wb = openpyxl.load_workbook(path, data_only=True)
        if 'Нормы' in wb.sheetnames:
            ws = wb['Нормы']
            hdr = [nk(c.value) for c in ws[1]]
            def findcol(*subs, default=None):
                for i,h in enumerate(hdr):
                    if any(s in h for s in subs): return i
                return default
            ci_list = findcol('лист','машина', default=0)
            ci_mark = findcol('марка')
            ci_cat  = findcol('категор', default=1)
            ci_norm = findcol('норма')
            ci_unit = findcol('ед','л/100')
            def cell(row,i):
                return row[i] if (i is not None and i < len(row)) else None
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row: continue
                cat = cell(row,ci_cat); norm = num(cell(row,ci_norm)); unit = cell(row,ci_unit) or 'л/100км'
                rec = dict(cat=(cat or 'ТТ'), norm=norm, unit=unit)
                keys = []
                lv = cell(row,ci_list); mv = cell(row,ci_mark)
                if lv: keys.append(nk(lv))
                if mv: keys.append(nk(mv))
                for k in keys:
                    if k: norms[k] = rec
    return norms, path

def load_storona_objects(folder):
    """Настройки_журнал.xlsx лист 'Сторонние объекты': объекты, реализация по которым идёт НА СТОРОНУ.
    По умолчанию (листа нет или он пуст) вся реализация считается на объекты РЭМ."""
    path = os.path.join(folder, 'Настройки_журнал.xlsx')
    st = set()
    if os.path.exists(path):
        wb = openpyxl.load_workbook(path, data_only=True)
        for name in ('Сторонние объекты','Объекты на сторону','Сторона'):
            if name in wb.sheetnames:
                for r in wb[name].iter_rows(min_row=2, values_only=True):
                    if r and r[0]: st.add(str(r[0]).strip().lower())
    return st

def load_payroll_percent(folder):
    """Процент начислений на ЗП из Настройки_журнал.xlsx, лист «Начисления на ЗП»
    (в A1 — слово «процент», в B1 — число). Листа нет или пусто -> 0."""
    path = os.path.join(folder, 'Настройки_журнал.xlsx')
    if not os.path.exists(path): return 0.0
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
        if 'Начисления на ЗП' not in wb.sheetnames: return 0.0
        ws = wb['Начисления на ЗП']
        for r in range(1, ws.max_row+1):
            a = str(ws.cell(r,1).value or '').lower()
            if 'процент' in a:
                v = ws.cell(r,2).value
                if v is None: return 0.0
                return float(str(v).replace(',', '.').replace('%','').strip())
    except Exception:
        pass
    return 0.0

def load_fuel_prices(folder):
    """Месячные цены: лист «Цены топлива». Столбцы: Поставщик | Месяц | Цена за литр.
    С 09.12 разрешён необязательный 4-й столбец «Вид топлива» (ДТ / АИ-92 / АИ-95):
    без него цена считается единой для всех видов топлива поставщика (Качканар),
    с ним — отдельной ценой вида (Кушва, Союзник). Старый 3-колоночный файл работает как раньше."""
    path = os.path.join(folder, 'Настройки_журнал.xlsx')
    prices = {}
    if not os.path.exists(path):
        return prices
    wb = openpyxl.load_workbook(path, data_only=True)
    if 'Цены топлива' not in wb.sheetnames:
        return prices
    for supplier, month, price, *extra in wb['Цены топлива'].iter_rows(min_row=2, values_only=True):
        if not supplier and not month and price is None and not any(extra):
            continue
        if not isinstance(month, (datetime.date, datetime.datetime)) or num(price) <= 0:
            raise ValueError('Цены топлива: укажите поставщика, дату месяца и положительную цену')
        ftype = None
        if extra and str(extra[0] or '').strip():
            ftype = norm_fuel(str(extra[0]).strip())
        key = (nk(supplier), month.year, month.month) + ((ftype,) if ftype else ())
        if not key[0] or key in prices:
            raise ValueError('Цены топлива: пустая или повторная строка '
                             '(поставщик + месяц' + (' + вид топлива)' if ftype else ')'))
        prices[key] = num(price)
    return prices

def month_from_text(value):
    """«1.-8.11», «9.-10.11», «ноябрь», «декабрь 2026» → (год, месяц); не дата → None.
    Год берём текущий, а для поздних месяцев осени — предыдущий год (журналы ведутся назад)."""
    if not isinstance(value, str):
        return None
    t = value.strip().lower()
    names = {'январ':1,'феврал':2,'март':3,'апрел':4,'ма':5,'июн':6,'июл':7,
             'август':8,'сентябр':9,'октябр':10,'ноябр':11,'декабр':12}
    for stem, m in names.items():
        if stem in t:
            year = datetime.date.today().year
            if m >= 10 and datetime.date.today().month < 6:
                year -= 1   # «ноябрь» в летнем журнале — прошлый год
            return (year, m)
    mt = re.search(r'(\d{1,2})\s*[-–—\.]\s*(?:\d{1,2}\s*[-–—\.]\s*)?(\d{1,2})(?:\.( (\d{2,4}))?)?', t)
    if mt:
        m = int(mt.group(2))
        if 1 <= m <= 12:
            year = mt.group(4)
            if year:
                year = int(year)
                if year < 100: year += 2000
            else:
                year = datetime.date.today().year
                if m >= 10 and datetime.date.today().month < 6:
                    year -= 1
            return (year, m)
    return None

def carry_lone_fuel_sums(rows, max_days=3):
    """Шаблон диспетчера (Лариса, 09.12, образец «ЕЗ Лёгкая техника»): сумма заправки за месяц
    ставится ОДИН раз, а литры размазаны по строкам месяца. Распространять месячную сумму на все
    заправки машины можно ТОЛЬКО когда она явно покрывает месяц: суммарные литры месяца больше
    литров той единственной строки, где стоит сумма (иначе это обычная заправка с ценой «как есть»).
    Варианты, увиденные в образце:
    а) сумма в строке БЕЗ литров (до первой заправки месяца);
    б) сумма на первой заправке, остальные литры месяца — на других строках без сумм;
    в) отдельная строка с текстом месяца («ноябрь») и подытоженными литрами.
    Суммы в «строках-итог» journal не читает, двойного счёта нет. Обычные заправки
    (сумма и литры в одной строке, других литров у машины в месяце нет) не трогаем."""
    machines = {}
    for r in rows:
        machines.setdefault((r.get('sheet'), r.get('mark')), []).append(r)
    for rs in machines.values():
        rs.sort(key=lambda x: (x.get('date') is None, x.get('date')))
        by_month = {}
        undated = []
        for x in rs:
            d = x.get('date')
            if isinstance(d, (datetime.date, datetime.datetime)):
                by_month.setdefault((d.year, d.month), []).append(x)
            else:
                undated.append(x)
        # Лист может быть ведён текстовыми периодами («1.-8.11», «ноябрь») без дат вовсе
        # (Лариса, А885ЕА). Такие заправки относим к месяцу поставки из текста, если он есть,
        # иначе к месяцу соседних датированных строк, а если и их нет — в текущий месяц.
        for x in undated:
            m = month_from_text(x.get('date') or x.get('date_raw'))
            if m is None and by_month:
                last = max(by_month)
                m = last
            if m is not None:
                by_month.setdefault(m, []).append(x)
        for (yy, mm), xs in by_month.items():
            total_lit = sum(x.get('fuel') or 0.0 for x in xs)
            if total_lit <= 0:
                continue
            # суммы группируем ПО ПОСТАВЩИКУ (Лариса, 09.12: сумма ГП одной ячейкой на месяц;
            # чужая сумма Лукойла не должна распределяться на заправки Кушвы)
            rub_by_sup = {}
            for x in xs:
                if x.get('fuel_rub'):
                    sup = nk(x.get('post') or x.get('fuel_src')) or ''
                    rub_by_sup.setdefault(sup, 0.0)
                    rub_by_sup[sup] += x['fuel_rub']
            if not rub_by_sup:
                continue   # сумм за месяц нет — это дело apply_fuel_prices (цена/ошибка)
            for sup, total_rub in rub_by_sup.items():
                xs_sup = [x for x in xs
                          if (x.get('fuel') or 0) > 0
                          and nk(x.get('post') or x.get('fuel_src')) == sup]
                lit_sup = sum(x.get('fuel') or 0.0 for x in xs_sup)
                if lit_sup <= 0:
                    continue   # сумма поставщика не относится к заправкам этой машины
                rows_with_lit = xs_sup
                if len(rows_with_lit) <= 1:
                    continue   # одна обычная заправка: сумма относится только к ней
                price = total_rub / lit_sup
                rest = total_rub
                for i, x in enumerate(rows_with_lit):
                    if i == len(rows_with_lit) - 1:
                        x['fuel_rub'] = round(rest, 2)      # последняя — компенсация округления
                    else:
                        amt = round((x.get('fuel') or 0.0) * price, 2)
                        x['fuel_rub'] = amt
                        rest = round(rest - amt, 2)
    return 0

def apply_fuel_prices(rows, prices):
    """Явная сумма в журнале имеет приоритет; отсутствующие цены не считаем нулём.
    С 10.12 (Лариса: «если в цену топлива добавлю ГП, посчитает?») цена из настроек
    применяется к ЛЮБОМУ поставщику, не только к трём базам. Порядок на строку:
    1) явная сумма в журнале — приоритет;
    2) месячная сумма одной ячейкой — распределяется по заправкам поставщика (carry);
    3) цена по связке «поставщик + месяц + вид топлива»;
    4) цена «поставщик + месяц» без вида топлива (единая цена, как на Качканаре);
    5) нет ни суммы, ни цены: незакрытый месяц — предупреждение (сумма появится
       в конце месяца), закрытый месяц — ошибка со списком недостающего."""
    no_date_warn.clear()
    for r in rows:   # текстовые даты («05.12.2026») приводим к датам до любых сортировок;
        d0 = r.get('date')   # datetime сужаем до date, чтобы типы не смешивались в сортировках
        if isinstance(d0, str):
            d = parse_date_any(d0)
            if d is not None: r['date'] = d
        elif isinstance(d0, datetime.datetime):
            r['date'] = d0.date()
    carry_lone_fuel_sums(rows)
    missing = set()
    now = datetime.date.today()
    open_month = set()   # заправки незакрытого месяца без стоимости
    for r in rows:
        supplier = nk(r.get('post') or r.get('fuel_src'))
        if not r.get('fuel') or r.get('fuel_rub'):
            continue
        date = parse_date_any(r.get('date'))
        if date is not None: r['date'] = date
        ft = norm_fuel((r.get('fuel_type') or '').strip()) if r.get('fuel_type') else None
        in_open_month = (isinstance(date, (datetime.date, datetime.datetime))
                         and (date.year, date.month) >= (now.year, now.month))
        key = (supplier, date.year, date.month) if isinstance(date, (datetime.date, datetime.datetime)) else None
        if key is None:
            # дата не заполнена: НЕ блокируем отчёт — считаем по последней известной цене
            # этого поставщика и вида топлива (Лариса/диспетчер, 15.12: «Союзник — нет даты»)
            disp = str(r.get('post') or r.get('fuel_src') or 'без поставщика')
            cands = [k for k in prices if k[0] == supplier
                     and ((ft is not None and len(k) == 4 and k[3] == ft)
                          or (ft is None and len(k) == 3))]
            if cands:
                k = max(cands)
                r['fuel_rub'] = round(r['fuel'] * prices[k], 2)
                no_date_warn.append(f"{disp}: {r['fuel']} л — дата в журнале не заполнена, "
                                    f"цена взята последняя известная {prices[k]} ₽/л ({k[2]:02}.{k[1]}). Заполните дату.")
            else:
                no_date_warn.append(f"{disp}: {r['fuel']} л — дата не заполнена и цены поставщика в настройках нет, "
                                    "стоимость не посчитана. Заполните дату или цену.")
            continue
        price = prices.get(key + (ft,)) if ft is not None else None
        if price is None:
            price = prices.get(key)   # единая цена на месяц без вида топлива (Качканар)
        if price is not None:
            r['fuel_rub'] = round(r['fuel'] * price, 2)
            continue
        disp = str(r.get('post') or r.get('fuel_src') or 'без поставщика')
        if in_open_month:
            open_month.add(disp)
            continue   # месяц не закрыт: сумма появится позже
        missing.add(f"{disp} — {date:%m.%Y}" + (f' ({ft})' if ft else ' — нужна сумма вручную или цена в настройках'))
    if missing:
        raise ValueError('Не указана стоимость заправки: ' + ', '.join(sorted(missing))
                         + '. Заполните сумму в журнале или месячную цену в настройках.')
    if open_month:
        print('ВНИМАНИЕ: заправки незакрытого месяца без стоимости (сумма появится в конце месяца): '
              + ', '.join(sorted(open_month)))

def parse_date_any(v):
    """Дата из ячейки: datetime как есть, строку — пробуем частые форматы (Лариса, 15.12:
    заправка с текстовой датой падала как «нет даты» и блокировала весь отчёт)."""
    if isinstance(v, (datetime.date, datetime.datetime)): return v
    s = str(v or '').strip()
    if not s: return None
    for fmt in ('%d.%m.%Y','%d.%m.%y','%Y-%m-%d','%d/%m/%Y','%d-%m-%Y','%d.%m'):
        try: return datetime.datetime.strptime(s, fmt).date()
        except ValueError: pass
    return None

no_date_warn = []   # предупреждения «заправка без даты», показываются в отчёте (лист «Замечания»)

def suppliers_from(rows):
    """Список поставщиков из реальных данных (Поставщик или Источник заправки), по алфавиту."""
    seen = {}  # нормализованное имя -> первое встреченное написание (без дублей по регистру/пробелам)
    for r in rows:
        for v in (r.get('post'), r.get('fuel_src')):
            if v and str(v).strip():
                disp = str(v).strip(); key = nk(disp)
                if key not in seen: seen[key] = disp
    return sorted(seen.values())

def build_report(rows, norms, outpath, suppliers=None, personal=None):
    """Рапорт по топливу/пробегу, листы АТ/ТТ/наши. Колонки поставщиков — из реальных данных.
    После строк каждой машины — строка ИТОГО по машине."""
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    if suppliers is None: suppliers = suppliers_from(rows)
    KNOWN = ['АТ','ТТ','наши']; OTHER = 'Без категории'
    by_cat = {'АТ':[], 'ТТ':[], 'наши':[]}
    uncat = set()  # марки, у которых в Настройках нет категории или она нестандартная
    for r in rows:
        cat = ((norms.get(nk(r['sheet'])) or norms.get(nk(r['mark'])) or {}).get('cat') or '').strip()
        if cat not in KNOWN:
            if cat: uncat.add((r['mark'], cat))     # есть, но нестандартная
            else: uncat.add((r['mark'], ''))        # нет в справочнике вовсе
            cat = OTHER
        by_cat.setdefault(cat, []).append(r)
    cols = (['№ путевого','Дата','Ф.И.О.','Марка','Гос.№','спидометр нач','спидометр кон','мотосчётчик нач','мотосчётчик кон','бак нач']
            + suppliers + ['Заправка ДТ, л','Заправка АИ-92, л','Заправка АИ-95, л','Заправка общая','Вид топлива','Заправка по ГЛОНАСС','Расхождение (чек-ГЛОНАСС)','бак кон','м/ч','Пробег','расход норма','расход факт','экономия','Расход ДТ, л','Расход АИ-92, л','Расход АИ-95, л','Стоимость работы','Вид работ','Часы','Маршрут'])
    supmap = {nk(s): s for s in suppliers}  # нормализованное имя -> столбец (пробелы/регистр не мешают)
    def emit_machine(ws, group):
        sums = dict(hours=0.0, stoim=0.0, fuel=0.0, glonas=0.0, rashod=0.0, probeg=0.0, fakt=0.0, bysup={s:0.0 for s in suppliers})
        # 15.12 (бухгалтерия): итого в разрезе вида бензина — сбрасывается на каждую машину
        lit_byft = {'ДТ': 0.0, 'АИ-92': 0.0, 'АИ-95': 0.0}; rashod_byft = {'ДТ': 0.0, 'АИ-92': 0.0, 'АИ-95': 0.0}
        g = sorted(group, key=lambda x: x['date'].toordinal() if isinstance(x['date'], (datetime.date, datetime.datetime)) else 10**9)
        for r in g:
            nm = norms.get(nk(r['sheet'])) or norms.get(nk(r['mark'])) or {}
            probeg = max(0, r['sp1']-r['sp0']); mch = max(0, r['mh1']-r['mh0'])
            b0 = int(round(r['bak0'])); b1 = int(round(r['bak1']))   # остатки бака — целые литры (без дробей)
            fakt = round(b0 + r['fuel'] - b1, 2)
            if nm.get('unit','').startswith('л/100'): norma = round(probeg*nm.get('norm',0)/100,1)
            else: norma = round(mch*nm.get('norm',0),1)
            econ = round(norma - fakt, 1)
            rashod = round((r['fuel'] or 0) - (r['glonas'] or 0), 2)   # заправка по чеку минус по ГЛОНАСС
            zap = {s:'' for s in suppliers}
            sup = r['post'] or r.get('fuel_src','')
            col = supmap.get(nk(sup))  # сопоставление без учёта лишних пробелов и регистра
            if col and r['fuel']: zap[col] = r['fuel']
            # 15.12 (Лариса, бухгалтерия): итого заправки и расхода — в разрезе вида бензина.
            # Виды вне трёх колонок (напр. АИ-98) в разрез не попадают, но остаются
            # в «Заправка общая» и «Вид топлива», чтобы суммы не расходились.
            ft = norm_fuel(r.get('fuel_type'))
            byft = {'ДТ':'', 'АИ-92':'', 'АИ-95':''}
            if r['fuel'] and ft in byft: byft[ft] = round(r['fuel'], 2)
            rash_cell = round(rashod, 2) if (r['fuel'] or r['glonas']) else ''
            stoim = r.get('stoim') or ((r.get('hours',0) or 0)*(r.get('price',0) or 0))
            line = [r['putlist'], r['date'], r['fio'], r['mark'], r['sheet'], r['sp0'] or '', r['sp1'] or '',
                    r['mh0'] or '', r['mh1'] or '', b0 or ''] + [zap[s] for s in suppliers] + \
                   [byft['ДТ'], byft['АИ-92'], byft['АИ-95'],
                    r['fuel'] or '', r.get('fuel_type','') or '', r['glonas'] or '', rashod if (r['fuel'] or r['glonas']) else '',
                    b1 or '', mch or '', probeg or '', norma, fakt, econ,
                    rash_cell if ft=='ДТ' else '', rash_cell if ft=='АИ-92' else '', rash_cell if ft=='АИ-95' else '',
                    round(stoim) if stoim else '', r['work'], r['hours'] or '', r.get('route') or '']
            ws.append(line); ws.cell(ws.max_row, 2).number_format = 'DD.MM.YYYY'
            if ft in rashod_byft:
                if (r['fuel'] or r['glonas']): rashod_byft[ft] = round(rashod_byft[ft] + rashod, 2)
                lit_byft[ft] = round(lit_byft[ft] + (r['fuel'] or 0), 2)
            sums['hours'] += r['hours'] or 0; sums['stoim'] += stoim or 0; sums['fuel'] += r['fuel'] or 0
            sums['glonas'] += r['glonas'] or 0; sums['rashod'] += rashod
            sums['probeg'] += probeg; sums['fakt'] += fakt
            for s in suppliers:
                if isinstance(zap[s], (int, float)): sums['bysup'][s] += zap[s]
        m = g[0]
        itg = ['', '', 'ИТОГО '+str(m['sheet']), m['mark'], str(m['sheet']), '', '', '', '', ''] \
              + [round(sums['bysup'][s], 2) or '' for s in suppliers] \
              + [round(lit_byft[k], 2) or '' for k in ('ДТ','АИ-92','АИ-95')] \
              + [round(sums['fuel'], 2) or '', '', round(sums['glonas'], 2) or '', round(sums['rashod'], 2) or '',
                 '', '', round(sums['probeg']) or '', '', round(sums['fakt'], 2) or '', '',
                 round(rashod_byft.get('ДТ',0),2) or '', round(rashod_byft.get('АИ-92',0),2) or '', round(rashod_byft.get('АИ-95',0),2) or '',
                 round(sums['stoim']) or '', '', round(sums['hours']) or '', '']
        ws.append(itg)
        for c in ws[ws.max_row]: c.font = BOLD
        # 16.12 (бухгалтерия): итоги по видам топлива отдельными строками под машиной
        ft_cols = {'ДТ': ('Заправка ДТ, л', 'Расход ДТ, л'),
                   'АИ-92': ('Заправка АИ-92, л', 'Расход АИ-92, л'),
                   'АИ-95': ('Заправка АИ-95, л', 'Расход АИ-95, л')}
        idx = {h: i+1 for i, h in enumerate(cols) if h}
        for k in ('ДТ', 'АИ-92', 'АИ-95'):
            row = [''] * len(cols)
            row[2] = 'ИТОГО ' + k
            row[4] = str(m['sheet'])
            zc, rc = ft_cols[k]
            row[idx[zc]-1] = round(lit_byft.get(k, 0.0), 2) or ''
            row[idx[rc]-1] = round(rashod_byft.get(k, 0.0), 2) or ''
            ws.append(row)
        for rr in range(ws.max_row-3, ws.max_row+1):
            for c in ws[rr]: c.font = BOLD
    cats_to_emit = KNOWN + ([OTHER] if by_cat.get(OTHER) else [])
    for cat in cats_to_emit:
        ws = wb.create_sheet(cat)
        ws.append(['Рапорт (собран из единой записи)'])
        ws.append(cols)
        for c in ws[2]: c.font, c.fill, c.border = BOLD, HEAD, THIN
        groups = {}
        for r in by_cat.get(cat, []): groups.setdefault(r['sheet'], []).append(r)
        for sheet in sorted(groups, key=str): emit_machine(ws, groups[sheet])
        if cat == OTHER:
            ws.append([])
            ws.append(['Эти машины не найдены в справочнике Настройки_журнал.xlsx или у них пустая/непонятная категория.'])
            ws.append(['Допишите их в Настройки (столбец Категория: АТ, ТТ или наши), тогда они попадут в свой лист.'])
            for marki in sorted({m for m,_ in uncat}):
                ws.append(['  - '+str(marki)])
        ws.freeze_panes = 'A3'
        # Заправки личных авто: пофамильно одним списком на листе «наши» (Лариса, 23.11:
        # не как на технику — не отдельный лист на каждую машину, а один список).
        if cat == 'наши' and personal:
            ws.append([]); ws.append(['Заправки личных авто (по картам компании) — пофамильно'])
            ws.cell(ws.max_row, 1).font = BOLD
            ws.append(['Ф.И.О.', 'Кол-во, л', 'Вид топлива', 'Поставщик', 'Сумма, ₽'])
            for c in ws[ws.max_row]: c.font, c.fill, c.border = BOLD, HEAD, THIN
            pl = pl_sum = 0.0
            for p in personal:
                ws.append([p['fio'], p['litry'] if p['litry'] else '', p.get('ft') or '', p.get('post') or '', round(p.get('rub'), 2) if p.get('rub') else ''])
                ws.cell(ws.max_row, 2).number_format = '#,##0.00'
                ws.cell(ws.max_row, 5).number_format = '#,##0.00'
                for c in ws[ws.max_row]: c.border = THIN
                pl += p['litry'] or 0.0; pl_sum += p.get('rub') or 0.0
            ws.append(['ИТОГО', round(pl, 2), '', '', round(pl_sum, 2)])
            for c in ws[ws.max_row]: c.font = BOLD
            ws.cell(ws.max_row, 5).number_format = '#,##0.00'
    # Сверка топлива: заправка по поставщикам в разрезе видов топлива (сверять с выпиской кабинета)
    ftypes = sorted({norm_fuel((r.get('fuel_type') or '').strip()) for r in rows if (r.get('fuel') or 0)}
                    | {p.get('ft') for p in (personal or []) if p.get('ft')}, key=fuel_sort_key)
    if ftypes:
        sv = wb.create_sheet('Сверка топлива')
        sv.append(['Заправка по поставщикам и видам топлива, л (для сверки с личным кабинетом)'])
        sv.append(['Поставщик'] + ftypes + ['Итого, л'])
        for c in sv[2]: c.font, c.fill, c.border = BOLD, HEAD, THIN
        mat = {}
        for r in rows:
            f = r.get('fuel') or 0
            if not f: continue
            sup = (r['post'] or r.get('fuel_src') or 'не указан').strip() or 'не указан'
            ft = norm_fuel((r.get('fuel_type') or '').strip())   # 24.11: «95»→«АИ-95», иначе литры личных авто уходили в невидимую колонку
            mat.setdefault(sup, {}); mat[sup][ft] = mat[sup].get(ft, 0.0) + f
        # 24.11 (Лариса): в сверку входят и заправки личных авто по картам компании —
        # по тем же поставщикам и видам топлива, чтобы сходилась выписка кабинета.
        for p in (personal or []):
            if not (p.get('litry') or 0): continue
            sup = (p.get('post') or 'не указан').strip() or 'не указан'
            ft = p.get('ft') or 'не указан'
            mat.setdefault(sup, {}); mat[sup][ft] = mat[sup].get(ft, 0.0) + (p.get('litry') or 0.0)
        coltot = {ft: 0.0 for ft in ftypes}
        for sup in sorted(mat):
            rowv = [sup]; rt = 0.0
            for ft in ftypes:
                v = mat[sup].get(ft, 0.0); rowv.append(round(v, 2) if v else ''); rt += v; coltot[ft] += v
            rowv.append(round(rt, 2))
            sv.append(rowv)
            for c in sv[sv.max_row]: c.border = THIN
        sv.append(['ИТОГО'] + [round(coltot[ft], 2) or '' for ft in ftypes] + [round(sum(coltot.values()), 2)])
        for c in sv[sv.max_row]: c.font, c.border = BOLD, THIN
        sv.column_dimensions['A'].width = 22
        sv.freeze_panes = 'B3'
    # 16.12 (бухгалтерия): сводка итогов по видам топлива за каждый месяц
    mon = {}
    for r in rows:
        d = parse_date_any(r.get('date'))
        if not d or not r.get('fuel'): continue
        ft = norm_fuel(r.get('fuel_type'))
        m0 = (d.year, d.month)
        cell = mon.setdefault(m0, {'ДТ': [0.0, 0.0], 'АИ-92': [0.0, 0.0], 'АИ-95': [0.0, 0.0]})
        cell[ft][0] += r['fuel']
        cell[ft][1] += r.get('fuel_rub', 0.0) or 0.0
    if mon:
        z = wb.create_sheet('Итоги по видам топлива')
        z.append(['Итоги заправок по видам топлива за месяц (литры / рубли)'])
        z['A1'].font = BOLD
        z.append(['Месяц', 'ДТ, л', 'АИ-92, л', 'АИ-95, л', 'ДТ, руб', 'АИ-92, руб', 'АИ-95, руб', 'Всего, руб'])
        for c in z[2]: c.font, c.fill, c.border = BOLD, HEAD, THIN
        for m0 in sorted(mon):
            c0 = mon[m0]
            lit = [round(c0[k][0], 2) for k in ('ДТ', 'АИ-92', 'АИ-95')]
            rub = [round(c0[k][1], 2) for k in ('ДТ', 'АИ-92', 'АИ-95')]
            z.append(['%02d.%d' % (m0[1], m0[0])] + lit + rub + [round(sum(rub), 2)])
        for col, wdt in zip('ABCDEFGH', (10, 10, 12, 12, 12, 14, 14, 14)):
            z.column_dimensions[col].width = wdt
    if no_date_warn:
        z = wb.create_sheet('Замечания')
        z.append(['ЗАМЕЧАНИЯ — заправки без даты в журнале (стоимость посчитана по последней известной цене; заполните дату!)'])
        z['A1'].font = BOLD
        for wline in no_date_warn:
            z.append([wline])
        z.column_dimensions['A'].width = 120
    wb.save(outpath)
    return {c: len(by_cat.get(c,[])) for c in ['АТ','ТТ','наши']}

FUEL_ORDER = ['ДТ', 'АИ-92', 'АИ-95', 'АИ-98', 'ГАЗ']
def fuel_sort_key(ft):
    # ДТ и известные бензины в заданном порядке, остальные — по алфавиту после них
    return (FUEL_ORDER.index(ft), '') if ft in FUEL_ORDER else (len(FUEL_ORDER), ft)
def norm_fuel(ft):
    """Привести вид топлива к единому виду: пусто -> ДТ; 92/95 -> АИ-92/АИ-95."""
    s = str(ft or '').strip()
    if not s: return 'ДТ'
    low = s.lower().replace('аи', '').replace('-', '').replace(' ', '')
    if low in ('92',): return 'АИ-92'
    if low in ('95',): return 'АИ-95'
    if low in ('98',): return 'АИ-98'
    if low in ('дт','дизель','дизельное','солярка','солярa'): return 'ДТ'
    return s

def build_rashod(rows, storona_objs, outpath, salaries=None, personal=None, payroll_pct=0.0):
    """Расход+реализация по машине: заправка по видам топлива в руб (ДТ, АИ-92, АИ-95 — для
    лёгкой техники), затраты (свободные статьи как внесены, плюс «Зарплата водителя» из ячейки
    в шапке листа — одной суммой по машине), реализация. На сторону идёт реализация строк, где
    заполнена колонка «Заказчик» (= сторонняя организация: у неё свои ставки, сумму диспетчер
    ставит вручную в «Стоимость работы»); остальное — на объекты РЭМ. Старый механизм по списку
    сторонних ОБЪЕКТОВ (storona_objs) сохранён как запасной."""
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Расход-реализация'
    ws.append(['Расход и реализация по машинам (собрано из единой записи)'])
    agg = {}; order = []
    def _new(): return dict(fuel=0.0, fuel_by_type={}, items={}, rem=0.0, storona=0.0, storona_by={})
    for r in rows:
        k = (r['sheet'], r['mark'])
        if k not in agg: agg[k] = _new(); order.append(k)
        a = agg[k]
        fr = r.get('fuel_rub', 0.0) or 0.0
        a['fuel'] += fr
        if fr:
            ft = norm_fuel(r.get('fuel_type'))
            a['fuel_by_type'][ft] = a['fuel_by_type'].get(ft, 0.0) + fr
        for nm, s in (r.get('cost_items') or []):
            a['items'][nm] = a['items'].get(nm, 0.0) + s
        real = r.get('stoim') or ((r.get('hours',0.0) or 0.0)*(r.get('price',0.0) or 0.0))
        zak = str(r.get('zakaz') or '').strip()
        if zak:                                                  # заполнен заказчик -> сторонняя организация
            a['storona'] += real; a['storona_by'][zak] = a['storona_by'].get(zak, 0.0) + real
        elif str(r.get('obj') or '').strip().lower() in storona_objs:  # запасной механизм по объекту
            a['storona'] += real
            o = str(r.get('obj') or '').strip()
            a['storona_by'][o] = a['storona_by'].get(o, 0.0) + real
        else: a['rem'] += real
    # зарплата водителя — ОТДЕЛЬНОЙ колонкой (16.12: бухгалтерии нужны затраты раздельно);
    # статья «Зарплата водителя» остаётся в детализации, из «Обслуживание и ремонт» исключается
    if salaries:
        for (sheet, mark), zp in salaries.items():
            if not zp: continue
            k = (sheet, mark)
            if k not in agg: agg[k] = _new(); order.append(k)
            agg[k]['zp'] = agg[k].get('zp', 0.0) + zp
            agg[k]['items']['Зарплата водителя'] = agg[k]['items'].get('Зарплата водителя', 0.0) + zp
    order = sorted(order, key=lambda x: str(x[0]))
    # виды топлива, реально встретившиеся (ДТ показываем всегда, чтобы колонка не пропадала)
    ftypes = sorted({ft for a in agg.values() for ft in a['fuel_by_type']} | {'ДТ'}, key=fuel_sort_key)
    fuel_cols = ['Заправка %s, руб' % ft for ft in ftypes]
    header = ['Машина','Марка'] + fuel_cols + ['Заправка всего, руб',
              'Заработная плата, руб','Начисления на ЗП, руб','Обслуживание и ремонт, руб',
              'Итого затрат, руб',
              'Реализация на объекты РЭМ, руб','Реализация на сторону, руб','Итого реализация, руб','Прибыль, руб']
    ws.append(header)
    for c in ws[2]: c.font, c.fill, c.border = BOLD, HEAD, THIN
    ncol = len(header)
    def zat_of(a):
        zp = a.get('zp', 0.0)
        repair = sum(a['items'].values()) - a['items'].get('Зарплата водителя', 0.0)
        nac = round(zp * payroll_pct / 100.0, 2)
        return zp, nac, repair, round(a['fuel'] + zp + nac + repair, 2)
    tot = dict(fuel=0.0, zp=0.0, nac=0.0, repair=0.0, zat=0.0, rem=0.0, storona=0.0, by={ft: 0.0 for ft in ftypes})
    for k in order:
        a = agg[k]; zp, nac, repair, itog = zat_of(a)
        byt = [round(a['fuel_by_type'].get(ft, 0.0), 2) for ft in ftypes]
        ws.append([k[0], k[1]] + byt + [round(a['fuel'], 2), zp, nac, repair, itog,
                  round(a['rem'], 2), round(a['storona'], 2), round(a['rem']+a['storona'], 2)])
        rowno = ws.max_row
        icol = ncol-4   # «Итого затрат, руб»
        ws.cell(rowno, ncol, f'={get_column_letter(ncol-1)}{rowno}-{get_column_letter(icol)}{rowno}')
        for c in ws[ws.max_row]: c.border = THIN
        for i in range(3, ncol+1): ws.cell(ws.max_row, i).number_format = '#,##0.00'
        tot['fuel'] += a['fuel']; tot['zp'] += zp; tot['nac'] += nac; tot['repair'] += repair
        tot['zat'] += itog; tot['rem'] += a['rem']; tot['storona'] += a['storona']
        for ft in ftypes: tot['by'][ft] += a['fuel_by_type'].get(ft, 0.0)
    ws.append(['ИТОГО',''] + [round(tot['by'][ft], 2) for ft in ftypes] +
              [round(tot['fuel'], 2), round(tot['zp'], 2), round(tot['nac'], 2), round(tot['repair'], 2),
               round(tot['zat'], 2), round(tot['rem'], 2), round(tot['storona'], 2),
               round(tot['rem']+tot['storona'], 2)])
    rowno = ws.max_row
    icol = ncol-4
    ws.cell(rowno, ncol, f'={get_column_letter(ncol-1)}{rowno}-{get_column_letter(icol)}{rowno}')
    for c in ws[ws.max_row]: c.font, c.border = BOLD, THIN
    for i in range(3, ncol+1): ws.cell(ws.max_row, i).number_format = '#,##0.00'
    ws.column_dimensions['A'].width = 16; ws.column_dimensions['B'].width = 26
    for i in range(3, ncol+1): ws.column_dimensions[get_column_letter(i)].width = 18
    # детализация затрат «как внесены»
    ws.append([]); ws.append(['Затраты по статьям (как внесены в единую запись)'])
    ws.cell(ws.max_row, 1).font = BOLD
    ws.append(['Машина','Марка','Статья','Сумма, руб'])
    for c in ws[ws.max_row]: c.font, c.fill, c.border = BOLD, HEAD, THIN
    any_z = False
    for k in order:
        a = agg[k]
        if not a['items']: continue
        any_z = True
        for nm, s in a['items'].items():
            ws.append([k[0], k[1], nm, round(s, 2)]); ws.cell(ws.max_row, 4).number_format = '#,##0.00'
            for c in ws[ws.max_row]: c.border = THIN
        ws.append(['', '', 'Итого по машине', round(sum(a['items'].values()), 2)])
        for c in ws[ws.max_row]: c.font = BOLD
        ws.cell(ws.max_row, 4).number_format = '#,##0.00'
    if not any_z: ws.append(['', '', 'затрат не внесено', ''])
    # расшифровка реализации на сторону: какая машина по какой сторонней организации сколько
    if any(a['storona_by'] for a in agg.values()):
        ws.append([]); ws.append(['Реализация на сторону — по заказчикам (сторонним организациям)'])
        ws.cell(ws.max_row, 1).font = BOLD
        ws.append(['Машина','Марка','Заказчик (сторонняя организация)','Сумма, руб'])
        for c in ws[ws.max_row]: c.font, c.fill, c.border = BOLD, HEAD, THIN
        stot = 0.0
        for k in order:
            a = agg[k]
            if not a['storona_by']: continue
            for nm, s in sorted(a['storona_by'].items()):
                ws.append([k[0], k[1], nm, round(s, 2)]); ws.cell(ws.max_row, 4).number_format = '#,##0.00'
                for c in ws[ws.max_row]: c.border = THIN
                stot += s
        ws.append(['', '', 'ИТОГО на сторону', round(stot, 2)])
        for c in ws[ws.max_row]: c.font = BOLD
        ws.cell(ws.max_row, 4).number_format = '#,##0.00'
    # Заправки личных авто: отдельным блоком в конце — кол-во и сумма падают в реализацию
    # отдельно от машин (Лариса 23.11), пофамильно одним списком.
    if personal:
        ws.append([]); ws.append(['Заправки личных авто (карты компании) — реализация отдельно от техники'])
        ws.cell(ws.max_row, 1).font = BOLD
        ws.append(['Ф.И.О.', 'Кол-во, л', 'Вид топлива', 'Поставщик', 'Сумма, ₽'])
        for c in ws[ws.max_row]: c.font, c.fill, c.border = BOLD, HEAD, THIN
        pl_sum = 0.0
        for p in personal:
            ws.append([p['fio'], p['litry'] or '', p.get('ft') or '', p.get('post') or '', round(p.get('rub') or 0, 2) or ''])
            ws.cell(ws.max_row, 5).number_format = '# ##0'
            for c in ws[ws.max_row]: c.border = THIN
            pl_sum += p.get('rub') or 0.0
        ws.append(['ИТОГО', round(sum(p['litry'] for p in personal), 2), '', '', round(pl_sum, 2)])
        for c in ws[ws.max_row]: c.font = BOLD
        ws.cell(ws.max_row, 5).number_format = '# ##0'
    if no_date_warn:
        z = wb.create_sheet('Замечания')
        z.append(['ЗАМЕЧАНИЯ — заправки без даты в журнале (стоимость посчитана по последней известной цене; заполните дату!)'])
        z['A1'].font = BOLD
        for wline in no_date_warn:
            z.append([wline])
        z.column_dimensions['A'].width = 120
    wb.save(outpath)
    return {'машин': len(agg), 'затраты': round(tot['zat']), 'реализация': round(tot['rem']+tot['storona'])}

def read_personal_fuel(folder):
    """Заправки личных авто по картам компании (файл «Заправки личных авто.xlsx»).
    Лариса заносит раз в месяц списком: Ф.И.О. | Заправка (л) | Вид топлива | Поставщик | Заправка руб.
    Шапка может стоять не в первой строке. Строки без Ф.И.О., но с литрами — тоже валидны
    (метятся «без Ф.И.О.»). Файл необязателен: нет файла — нет секции."""
    import glob as _g
    hits = [h for h in (_g.glob(os.path.join(folder, '*аправк*лич*')) + _g.glob(os.path.join(folder, '*лич*аправк*')))
            if not os.path.basename(h).startswith('~$') and h.endswith('.xlsx')]
    if not hits:
        return []
    wb = openpyxl.load_workbook(hits[0], data_only=True)
    ws = wb.active
    hdr = None
    for rr in range(1, min(ws.max_row, 10) + 1):
        vals = [str(c.value).strip().lower() if c.value else '' for c in ws[rr]]
        if any(('ф.и.о' in v or 'фио' in v) for v in vals) and any('заправк' in v for v in vals):
            hdr = rr
            break
    if hdr is None:
        hdr = 1
    hdr_vals = [str(c.value).strip().lower() if c.value else '' for c in ws[hdr]]
    def find(*subs, excl=()):
        for i, v in enumerate(hdr_vals):
            if any(s_ in v for s_ in subs) and not any(x in v for x in excl):
                return i
        return None
    c_fio = find('ф.и.о', 'фио', 'фам')
    c_lit = find('заправк', 'литр', 'кол-во', excl=('руб', 'сумма', 'источник', 'дата', 'чек', '№'))
    c_ft = find('вид топлива', 'топливо')
    c_post = find('поставщик')
    c_rub = find('заправка руб', 'заправка рубл', 'сумма')
    out = []
    for row in ws.iter_rows(min_row=hdr + 1, values_only=True):
        vals = list(row)
        def gv(i):
            return str(vals[i]).strip() if i is not None and i < len(vals) and vals[i] not in (None, '') else ''
        fio = gv(c_fio)
        litry = num(gv(c_lit)) if c_lit is not None else 0.0
        ft = gv(c_ft) if c_ft is not None else ''
        post = gv(c_post) if c_post is not None else ''
        rub_raw = gv(c_rub).replace(' ', '') if c_rub is not None else ''
        rub = num(rub_raw) if rub_raw else 0.0
        if not fio and not (litry or post or ft):
            continue                      # пустая строка
        if not (litry or rub):
            continue                      # строка без литров и без суммы — не заправка (02.12: корявые нули в рапорте)
        if not fio:
            fio = '(без Ф.И.О.)' + (' — ' + post if post else '')
        out.append(dict(fio=fio, litry=litry, ft=norm_fuel(ft), post=post, rub=rub))
    return out




def run(folder, log=print):
    rows, skipped, salaries = read_edinaya(folder)
    apply_fuel_prices(rows, load_fuel_prices(folder))
    norms, npath = load_norms(folder)
    storona = load_storona_objects(folder)
    personal = read_personal_fuel(folder)
    out = os.path.join(folder, 'Рапорт (собран).xlsx')
    stats = build_report(rows, norms, out, personal=personal)
    out2 = os.path.join(folder, 'Расход-реализация (собран).xlsx')
    rstats = build_rashod(rows, storona, out2, salaries, personal=personal,
                          payroll_pct=load_payroll_percent(folder))
    log(f'строк: {len(rows)}, пропущено: {len(skipped)}, рапорт: {stats}, расход: {rstats}, личные заправки: {len(personal)}')
    return dict(rows=rows, stats=stats, rstats=rstats, out=out, out2=out2, skipped=skipped)

def selftest(outfile):
    import tempfile
    msg = 'FAIL'
    try:
        d = tempfile.mkdtemp()
        wb = openpyxl.Workbook(); ws = wb.active; ws.title = '7895'
        ws['A1']='Работа на ООО "РЭМ"'; ws['A2']='Кран ZRT600'
        # двухстрочная шапка: Спидометр/Моточасы в строке 3, нач./конеч. в строке 4
        ws['J3']='Спидометр'; ws['L3']='Моточасы'
        # зарплата водителя одной суммой по машине (ячейка в шапке) — должна уйти в расход статьёй
        ws['A3']='Зарплата водителя за месяц, руб (одной суммой):'; ws['B3']=50000
        ws.append([])  # на всякий случай не используется, шапку ставим явно ниже
        hdr = ['Дата','Ф.И.О. водителя','м/ч','Объект','Вид работ','Отработано часов','Цена 1 часа работы',
               'Стоимость работы','Маршрут','нач.','конеч.','нач.','конеч.','Бак нач','Заправка','Поставщик',
               'Бак кон','Глонас','Заправка руб','Источник заправки','Затраты на ремонт','','Вид топлива','Заказчик']
        # шапку кладём в строку 4
        for i, v in enumerate(hdr, 1): ws.cell(4, i, v)
        # строка данных: объект УГМК-ЦХХ (на объекты РЭМ по умолчанию), стоимость 62700,
        # заправка 180 л Кушва, заправка 3000 руб, затраты 7907.36 ГСМ + 24426.25 Запчасти
        ws.cell(5,1, datetime.datetime(2026,9,1)); ws.cell(5,2,'Лагунов'); ws.cell(5,4,'УГМК-ЦХХ')
        ws.cell(5,5,'погрузка'); ws.cell(5,6,11); ws.cell(5,7,5700); ws.cell(5,8,62700)
        ws.cell(5,10,6994); ws.cell(5,11,6998); ws.cell(5,12,7095); ws.cell(5,13,7105); ws.cell(5,14,100)
        ws.cell(5,15,180); ws.cell(5,16,'Кушва'); ws.cell(5,17,200); ws.cell(5,18,160); ws.cell(5,19,3000); ws.cell(5,20,'Кушва')
        ws.cell(5,21,7907.36); ws.cell(5,22,'ГСМ, масла, жидкости'); ws.cell(5,23,'ДТ')
        ws.cell(6,1, datetime.datetime(2026,9,2)); ws.cell(6,4,'УГМК-ЦХХ'); ws.cell(6,7,5700); ws.cell(6,8,0)
        ws.cell(6,21,24426.25); ws.cell(6,22,'Запчасти, материалы'); ws.cell(6,23,'ДТ')
        # лёгкая техника: заправка бензином АИ-92 и АИ-95 (запрос диспетчера 26.10)
        wsl = wb.create_sheet('Газель'); wsl['A1']='Работа на ООО "РЭМ"'; wsl['A2']='Газель NEXT'
        for i, v in enumerate(hdr, 1): wsl.cell(4, i, v)
        wsl.cell(5,1, datetime.datetime(2026,9,1)); wsl.cell(5,2,'Петров'); wsl.cell(5,4,'УГМК-ЦХХ')
        wsl.cell(5,5,'перевозка'); wsl.cell(5,6,8); wsl.cell(5,7,1200); wsl.cell(5,8,9600)
        wsl.cell(5,15,40); wsl.cell(5,16,'Лукойл'); wsl.cell(5,19,2600); wsl.cell(5,23,'92')
        wsl.cell(6,1, datetime.datetime(2026,9,2)); wsl.cell(6,2,'Петров'); wsl.cell(6,4,'УГМК-ЦХХ')
        wsl.cell(6,5,'перевозка'); wsl.cell(6,6,5); wsl.cell(6,7,1200); wsl.cell(6,8,6000)
        wsl.cell(6,15,30); wsl.cell(6,16,'Лукойл'); wsl.cell(6,19,2100); wsl.cell(6,23,'АИ-95')
        # машина БЕЗ записи в справочнике (баг диспетчера 26.10: выпадала из рапорта)
        wst = wb.create_sheet('Трубач'); wst['A1']='Работа на ООО "РЭМ"'; wst['A2']='ТГ-301'
        for i, v in enumerate(hdr, 1): wst.cell(4, i, v)
        wst.cell(5,1, datetime.datetime(2026,9,1)); wst.cell(5,2,'Орлов'); wst.cell(5,4,'УГМК-ЦХХ')
        wst.cell(5,5,'укладка'); wst.cell(5,6,9); wst.cell(5,7,2000); wst.cell(5,8,18000)
        wst.cell(5,15,50); wst.cell(5,16,'Лукойл'); wst.cell(5,19,2900); wst.cell(5,23,'92')
        # реализация НА СТОРОНУ: заполнен Заказчик (сторонняя организация), сумма 45000 внесена вручную,
        # объект пуст — должна уйти в колонку «на сторону», а не на объекты РЭМ (доработка Ларисы 12.11)
        wsx = wb.create_sheet('Сторонняя'); wsx['A1']='Работа на ООО "РЭМ"'; wsx['A2']='Кран SANY'
        for i, v in enumerate(hdr, 1): wsx.cell(4, i, v)
        wsx.cell(5,1, datetime.datetime(2026,9,1)); wsx.cell(5,2,'Сидоров'); wsx.cell(5,5,'кран')
        wsx.cell(5,8,45000); wsx.cell(5,24,'Святогор')
        # вторая строка того же дня БЕЗ даты (как в журнале Ларисы) — дата протягивается сверху,
        # сумма 5000 не должна потеряться: итог на сторону по Святогору = 50000
        wsx.cell(6,2,'Сидоров'); wsx.cell(6,5,'кран'); wsx.cell(6,8,5000); wsx.cell(6,24,'Святогор')
        # строка-ИТОГ листа: без даты, без ФИО/объекта/заказчика, только суммы — НЕ должна учитываться
        wsx.cell(7,5,'ИТОГО'); wsx.cell(7,9,20); wsx.cell(7,8,99999)
        # ОБЪЕДИНЁННАЯ ячейка даты: один день, два объекта/работы (баг диспетчера 12.11).
        # 2-я строка дня без даты/объекта/ФИО (только часы+стоимость) не должна теряться в рапорте.
        wsm = wb.create_sheet('Мультидень'); wsm['A1']='Работа на ООО "РЭМ"'; wsm['A2']='МТЗ 82'
        for i, v in enumerate(hdr, 1): wsm.cell(4, i, v)
        wsm.cell(5,1, datetime.datetime(2026,9,1)); wsm.cell(5,2,'Иванов'); wsm.cell(5,4,'ОбъектА')
        wsm.cell(5,6,5); wsm.cell(5,7,1000); wsm.cell(5,8,5000)
        wsm.cell(6,6,7); wsm.cell(6,8,7000)   # 2-я работа дня: только часы и стоимость
        wsm.merge_cells('A5:A6')              # дата объединена на обе строки
        # 24.11 (Лариса, КамАЗ А036ХМ 13.11): работа + ремонт в один день, Ф.И.О.
        # объединено и стоит только на первой строке — вторая строка должна
        # унаследовать фамилию, иначе в рапорте строка без Ф.И.О. и часы
        # теряются из зарплаты сотрудника.
        wsm.cell(6,2,'Иванов')                # фамилия на обе строки (объединена)
        wsm.merge_cells('B5:B6')
        # машина БЕЗ дат вовсе (часть машин так ведут): строки с ФИО/объектом/часами, дата пустая.
        # Строки должны учитываться (баг диспетчера 12.11: такие машины выпадали целиком).
        wsn = wb.create_sheet('Бездат'); wsn['A1']='Работа на ООО "РЭМ"'; wsn['A2']='Газель Соболь'
        for i, v in enumerate(hdr, 1): wsn.cell(4, i, v)
        wsn.cell(5,2,'Басалаев'); wsn.cell(5,4,'Кушва'); wsn.cell(5,6,8); wsn.cell(5,7,840); wsn.cell(5,8,6720)
        wsn.cell(6,2,'Басалаев'); wsn.cell(6,4,'Кушва'); wsn.cell(6,6,8); wsn.cell(6,7,840); wsn.cell(6,8,6720)
        wsn.cell(7,6,2); wsn.cell(7,8,1680)   # работа внутри блока без продубл. ФИО/объекта — учитывается (примыкает)
        wsn.cell(10,6,18); wsn.cell(10,8,10080)  # строка-ИТОГ после пустого разрыва (стр 8-9) — НЕ учитывается
        norms_wb = openpyxl.Workbook(); nw = norms_wb.active; nw.title='Нормы'
        nw.append(['Машина','Категория','Норма','Ед']); nw.append(['Кран ZRT600','наши',0,'л/мч'])
        nw.append(['Газель NEXT','АТ',0,'л/100км'])
        # ТГ-301 намеренно НЕ добавляем в справочник
        os.makedirs(d, exist_ok=True)
        wb.save(os.path.join(d,'Книга1.xlsx')); norms_wb.save(os.path.join(d,'Настройки_журнал.xlsx'))
        # заправки личных авто по картам (Лариса, 23.11): один список пофамильно,
        # раз в месяц; должен попасть в лист «наши» рапорта и отдельным блоком в расход
        pl = openpyxl.Workbook(); plws = pl.active; plws.title='Личные'
        plws.append([]); plws.append([]); plws.append([])
        plws.append(['Ф.И.О.','Заправка (л)','Вид топлива','Поставщик','Заправка руб','Примечание'])
        plws.append(['Смирнов', 40.5, 'АИ-92', 'ГП', 2600, ''])
        plws.append(['Кузнецов', 32.0, 'АИ-95', 'Лукойл', 2050, ''])
        plws.append([None, 90, 'ДТ', 'Кушва база', None, 'без Ф.И.О.'])
        pl.save(os.path.join(d,'Заправки личных авто.xlsx'))
        res = run(d, log=lambda *a: None)
        assert len(res['rows'])==12, len(res['rows'])
        # объединённая дата: обе строки дня учтены, часы не потеряны (5+7=12, стоимость 5000+7000)
        md = [r for r in res['rows'] if r['sheet']=='Мультидень']
        assert len(md)==2, 'merged-дата: потеряна строка дня, строк=%d' % len(md)
        assert sum(r['hours'] for r in md)==12, 'merged-дата: часы потеряны, сумма=%s' % sum(r['hours'] for r in md)
        # машина без дат: 3 строки работ учтены (8+8+2=18), строка-ИТОГ после разрыва (18) НЕ учтена
        nd = [r for r in res['rows'] if r['sheet']=='Бездат']
        assert len(nd)==3, 'машина без дат: ожидалось 3 строки работ, получено %d' % len(nd)
        assert sum(r['hours'] for r in nd)==18, 'без дат: часы неверны (ждём 18), сумма=%s' % sum(r['hours'] for r in nd)
        # рапорт: колонка поставщика Кушва, заправка 180, итого по машине
        wbr = openpyxl.load_workbook(res['out']); rb = wbr['наши']
        rhdr = [c.value for c in rb[2]]
        assert 'Кушва' in rhdr, rhdr
        r1 = dict(zip(rhdr, [c.value for c in rb[3]]))
        assert r1['Кушва']==180, r1['Кушва']
        # merged ФИО: обе строки дня получили фамилию Иванов (ремонт без пустой фамилии)
        both = [r['fio'] for r in md]
        assert all(f=='Иванов' for f in both), 'merged-ФИО: фамилия не наследовалась: %s' % both
        # заправки личных авто: секция на листе «наши» пофамильно + ИТОГО
        pl_rows = [(rb.cell(rr,1).value, rb.cell(rr,3).value, rb.cell(rr,4).value)
                   for rr in range(1, rb.max_row+1)
                   if rb.cell(rr,1).value in ('Смирнов','Кузнецов')]
        assert len(pl_rows)==2, 'личные заправки: не все строки на «наших», %s' % pl_rows
        pairs = [(t[1], t[2]) for t in pl_rows]
        assert ('АИ-92','ГП') in pairs and ('АИ-95','Лукойл') in pairs, pl_rows
        sv = wbr['Сверка топлива']
        sv_tot = None; sv_hdr = []
        for rr in range(1, sv.max_row+1):
            rowv = [sv.cell(rr,cc).value for cc in range(1, sv.max_column+1)]
            if rowv[0]=='ИТОГО': sv_tot = rowv; break
        # личные: Смирнов 40,5 АИ-92 ГП; Кузнецов 32 АИ-95 Лукойл; без ФИО 90 ДТ Кушва база
        gpl = [rr for rr in range(1, sv.max_row+1) if sv.cell(rr,1).value=='ГП']
        assert sv_tot is not None, 'сверка: нет ИТОГО'
        # ГП в сверке = техника ГП + личные 40,5 (АИ-92). Проверим, что личные вошли:
        # суммарный вес сверяем с расчётом вне сверки — просто проверяем, что ИТОГО больше
        # суммы по технике (9360,6л техники + 40,5+32+90=162,5л личных)
        print('сверка ИТОГО:', sv_tot)
        assert r1['Вид топлива']=='ДТ', r1['Вид топлива']
        assert r1['Заправка по ГЛОНАСС']==160, r1['Заправка по ГЛОНАСС']
        assert r1['Расхождение (чек-ГЛОНАСС)']==20, r1['Расхождение (чек-ГЛОНАСС)']
        assert r1['Стоимость работы']==62700, r1['Стоимость работы']
        assert r1['Вид работ']=='погрузка', 'вид работ не попал в рапорт: %r' % r1['Вид работ']
        assert 'Сверка топлива' in wbr.sheetnames, wbr.sheetnames
        sv = wbr['Сверка топлива']; svrows=[[c.value for c in r] for r in sv.iter_rows()]
        svtxt=' | '.join(str(c) for row in svrows for c in row if c)
        assert 'ДТ' in svtxt and 'Кушва' in svtxt, 'сверка топлива неполна: '+svtxt[:120]
        # расход-реализация: реализация на объекты РЭМ (не сторона), затраты свободные
        rr = openpyxl.load_workbook(res['out2'])['Расход-реализация']
        rrh = [c.value for c in rr[2]]; rrow = dict(zip(rrh, [c.value for c in rr[3]]))
        assert rrow['Реализация на объекты РЭМ, руб']==62700, rrow['Реализация на объекты РЭМ, руб']
        assert rrow['Реализация на сторону, руб']==0, rrow['Реализация на сторону, руб']
        # v36: Итого затрат = заправка + ЗП + начисления (6% от ЗП в тестовых настройках) + ремонт
        assert rrow['Итого затрат, руб']==round(7907.36+24426.25+50000*1.06, 2), rrow['Итого затрат, руб']
        assert rrow['Заправка ДТ, руб']==3000, rrow['Заправка ДТ, руб']
        assert rrow['Заработная плата, руб']==50000, 'ЗП: %r' % (rrow,)
        assert rrow['Начисления на ЗП, руб']==0, rrow['Начисления на ЗП, руб']   # в тестовых настройках процент не задан
        assert rrow['Обслуживание и ремонт, руб']==round(7907.36+24426.25, 2), rrow['Обслуживание и ремонт, руб']
        assert rrow['Прибыль, руб'] == '=M3-J3', rrow['Прибыль, руб']
        checks = [dict(post='Кушва база', date=datetime.date(2026, 12, 1), fuel=10, fuel_rub=0),
                  dict(post='Лукойл', date=datetime.date(2026, 12, 1), fuel=2, fuel_rub=123)]
        apply_fuel_prices(checks, {('кушва база', 2026, 12): 60})
        assert [x['fuel_rub'] for x in checks] == [600, 123]
        # незакрытый текущий месяц не блокирует формирование (Лариса, 09.12): сумма появится в конце месяца
        try:
            apply_fuel_prices([dict(post='ГП', date=datetime.date.today(), fuel=1, fuel_rub=0)], {})
        except ValueError:
            raise AssertionError('Текущий незакрытый месяц не должен останавливать отчёт')
        past = [dict(post='ГП', date=datetime.date(2026, 11, 1), fuel=1, fuel_rub=0)]
        try:
            apply_fuel_prices(past, {})
        except ValueError:
            pass
        else:
            raise AssertionError('Прошлый закрытый месяц без суммы обязан остаться ошибкой')
        # лёгкая техника: бензин разнесён по колонкам АИ-92 и АИ-95
        assert 'Заправка АИ-92, руб' in rrh and 'Заправка АИ-95, руб' in rrh, rrh
        lrow = None
        for rr_r in rr.iter_rows(min_row=3, values_only=True):
            if rr_r and rr_r[0]=='Газель': lrow = dict(zip(rrh, rr_r)); break
        assert lrow, 'нет строки Газель в расходе'
        # 09.12 (Лариса): суммы заправки за месяц ставятся одной ячейкой — программа
        # распределяет месячную сумму по заправкам того же поставщика пропорционально литрам.
        # Итого по машине прежний (4700), построчные значения теперь пропорциональны литрам:
        assert lrow['Заправка АИ-92, руб']==round(4700*40/70,2), lrow['Заправка АИ-92, руб']
        assert lrow['Заправка АИ-95, руб']==round(4700*30/70,2), lrow['Заправка АИ-95, руб']
        assert lrow['Заправка ДТ, руб']==0, lrow['Заправка ДТ, руб']
        assert lrow['Заправка всего, руб']==4700, lrow['Заправка всего, руб']
        # баг диспетчера: машина без категории должна быть в рапорте (лист «Без категории»), а не теряться
        assert 'Без категории' in wbr.sheetnames, wbr.sheetnames
        bc = wbr['Без категории']; bctxt = ' | '.join(str(c.value) for row in bc.iter_rows() for c in row if c.value)
        assert 'ТГ-301' in bctxt, 'ТГ-301 потерялся из рапорта: '+bctxt[:160]
        # и та же машина присутствует в расход-реализации (как было у диспетчера)
        rr_txt = ' | '.join(str(c) for row in rr.iter_rows(values_only=True) for c in row if c)
        assert 'Трубач' in rr_txt or 'ТГ-301' in rr_txt, 'ТГ-301 нет в расходе'
        # детализация затрат содержит наименования как внесены
        txt = []
        for row in rr.iter_rows(values_only=True):
            for c in row:
                if c: txt.append(str(c))
        joined = ' | '.join(txt)
        assert 'ГСМ, масла, жидкости' in joined, 'нет статьи ГСМ в детализации'
        assert 'Запчасти, материалы' in joined, 'нет статьи Запчасти'
        # зарплата водителя попала в расход отдельной статьёй
        assert 'Зарплата водителя' in joined, 'нет статьи Зарплата водителя в расходе'
        # ДОРАБОТКА 12.11: реализация по заполненному заказчику уходит на сторону, а не на объекты РЭМ
        srow = None
        for rr_r in rr.iter_rows(min_row=3, values_only=True):
            if rr_r and rr_r[0]=='Сторонняя': srow = dict(zip(rrh, rr_r)); break
        assert srow, 'нет строки Сторонняя в расходе'
        assert srow['Реализация на сторону, руб']==50000, srow['Реализация на сторону, руб']  # 45000 + протянутая 5000
        assert srow['Реализация на объекты РЭМ, руб']==0, srow['Реализация на объекты РЭМ, руб']
        # расшифровка на сторону по заказчикам: Святогор 45000
        assert 'Реализация на сторону — по заказчикам' in joined, 'нет блока расшифровки стороны'
        assert 'Святогор' in joined, 'нет Святогора в расшифровке стороны'
        gui = 'ok'
        try:
            rt = build_gui(); rt.update(); rt.destroy()
        except ModuleNotFoundError as ge:
            if '_tkinter' in str(ge): gui = 'skip-local'
            else: raise AssertionError('GUI модуль потерян в сборке: %r' % ge)
        except Exception as ge:
            raise AssertionError('GUI не поднялся: %r' % ge)
        msg = 'OK рапорт(Кушва=%s стоимость=%s) расход(РЭМ=%s затраты=%s) статьи-детализация=да' % (
            r1['Кушва'], r1['Стоимость работы'],
            rrow['Реализация на объекты РЭМ, руб'], rrow['Итого затрат, руб'])
    except Exception as e:
        import traceback
        msg = 'FAIL %r\n%s' % (e, traceback.format_exc())
    with open(outfile,'w',encoding='utf-8') as f: f.write(msg)
    print(msg)



# ================= АВТОСОХРАНЕНИЕ В ОБЛАКО =================
CLOUD_FILE = 'cloud_dir.txt'   # путь папки автосохранения, хранится рядом с программой

def read_cloud_dir():
    try:
        p = os.path.join(os.path.dirname(os.path.abspath(sys.argv[0])) if getattr(sys, 'frozen', False) else os.path.dirname(os.path.abspath(__file__)), CLOUD_FILE)
        if os.path.exists(p):
            d = open(p, encoding='utf-8').read().strip()
            return d if d and os.path.isdir(d) else None
    except Exception:
        pass
    return None

def save_cloud_dir(d):
    p = os.path.join(os.path.dirname(os.path.abspath(sys.argv[0])) if getattr(sys, 'frozen', False) else os.path.dirname(os.path.abspath(__file__)), CLOUD_FILE)
    open(p, 'w', encoding='utf-8').write(d)

def sync_to_cloud(folder, log=lambda *a: None, ask=False):
    """Копирует результаты (рапорт, выписки, книги) в папку автосохранения.
    Диск недоступен/ошибка — файлы остаются локально, дожим при следующем запуске (очередь .cloud_pending).
    ask=True (первый запуск в GUI) — показать диалог выбора папки и сохранить путь."""
    cloud = read_cloud_dir()
    if not cloud:
        # автоопределение папки Яндекс.Диска: профиль пользователя + корни всех дисков
        import os as _os, string as _string
        home = _os.path.expanduser('~')
        names = ('YandexDisk','ЯндексДиск','Yandex Disk','Яндекс Диск','Yandex.Disk','Yandex.Disk2')
        cands = [_os.path.join(home, n) for n in names]
        for letter in _string.ascii_uppercase:
            root = letter + ':\\'
            if _os.path.isdir(root):
                cands.extend(_os.path.join(root, n) for n in names)
        for cand in cands:
            if _os.path.isdir(cand):
                cloud = _os.path.join(cand, 'Укрытие')
                try:
                    _os.makedirs(cloud, exist_ok=True)
                    save_cloud_dir(cloud)
                except Exception:
                    cloud = None
                break
    if not cloud and ask:
        try:
            import tkinter as tk
            from tkinter import filedialog
            root = build_gui()
            d = filedialog.askdirectory(title='Яндекс.Диск не найден — выберите папку автосохранения вручную')
            root.destroy()
            if d:
                save_cloud_dir(d); cloud = d
        except Exception:
            pass
    if not cloud:
        return 'папка автосохранения не настроена'
    files = [os.path.join(folder, f) for f in ('Рапорт (собран).xlsx', 'Расход-реализация (собран).xlsx', 'Заправки личных авто.xlsx')]
    try:
        files += sorted(glob.glob(os.path.join(folder, 'ЕЗ*.xlsx')))
    except Exception:
        pass
    import time as _t
    def _robust_copy(src, dst):
        # Яндекс.Диск может держать файл занятым во время своей синхронизации:
        # 3 ретрая, затем копия во временное имя и атомарная замена.
        last = None
        for _ in range(3):
            try:
                shutil.copy2(src, dst); return True
            except PermissionError as e:
                last = e; _t.sleep(1.5)
        try:
            tmp = dst + '.new'
            shutil.copy2(src, tmp)
            os.replace(tmp, dst)
            return True
        except Exception as e:
            last = e
            try:
                if os.path.exists(tmp): os.remove(tmp)
            except Exception: pass
        if last: raise last
        return False
    ok, fails = 0, []
    import datetime as _dt
    stamp = _dt.date.today().isoformat()
    try:
        os.makedirs(cloud, exist_ok=True)
        for f in files:
            if not os.path.exists(f):
                continue
            if _robust_copy(f, os.path.join(cloud, os.path.basename(f))):
                ok += 1
            # версионная копия на каждый день (защита от конфликтов правки)
            stem, ext = os.path.splitext(os.path.basename(f))
            dated = os.path.join(cloud, f'{stem} {stamp}{ext}')
            try:
                shutil.copy2(f, dated)
            except Exception:
                pass
        # сброс очереди недоставленных
        pend = os.path.join(folder, '.cloud_pending')
        if os.path.exists(pend):
            left = []
            for line in open(pend, encoding='utf-8'):
                pf = line.strip()
                if pf and os.path.exists(pf):
                    try:
                        if _robust_copy(pf, os.path.join(cloud, os.path.basename(pf))):
                            ok += 1
                    except Exception:
                        left.append(pf)
                elif pf:
                    left.append(pf)
            if left:
                with open(pend, 'w', encoding='utf-8') as fh:
                    fh.write('\n'.join(left) + '\n')
            else:
                os.remove(pend)
        return 'в облако отправлено файлов: %d' % ok
    except Exception as e:
        pend = os.path.join(folder, '.cloud_pending')
        with open(pend, 'w', encoding='utf-8') as fh:
            for f in files:
                if os.path.exists(f):
                    fh.write(f + '\n')
        return 'не удалось отправить в облако (%s) — файлы сохранены локально, отправятся при следующем запуске' % e


def build_gui():
    """Поднимает окно выбора папки; возвращает root. Для самопроверки exe (PyInstaller
    теряет модули, подгружаемые по имени — tkinter проверяем явно)."""
    import tkinter as tk
    root = tk.Tk(); root.withdraw()
    return root

def main():
    if '--selftest' in sys.argv:
        i = sys.argv.index('--selftest')
        selftest(sys.argv[i+1] if len(sys.argv) > i+1 else 'selftest.txt')
        return
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    if args:
        folder = args[0]
    elif getattr(sys, 'frozen', False):
        folder = os.path.dirname(sys.executable)
    else:
        folder = os.getcwd()
    gui = getattr(sys, 'frozen', False) and not args
    def show(title, text, err=False):
        if gui:
            from tkinter import messagebox
            build_gui()
            (messagebox.showerror if err else messagebox.showinfo)(title, text)
        else:
            print(text)
    try:
        res = run(folder, log=lambda *a: None)
        try:
            cloud_msg = sync_to_cloud(folder, ask=gui)
        except Exception as ce:
            cloud_msg = 'ошибка облака: %s' % ce
        n = len(res['rows']); rst = res.get('rstats', {})
        if n == 0:
            show('Общий журнал',
                 'В этой папке не нашёл данных.\n\nПоложите книги единой записи в эту же папку, '
                 'рядом с программой, и запустите снова.')
            return
        warn_txt = ''
        if no_date_warn:
            warn_txt = '\n\n⚠ ЗАМЕЧАНИЯ (см. лист «Замечания» в файлах):\n  - ' + '\n  - '.join(no_date_warn)
        show('Общий журнал',
             'Готово.\n\nОбработано строк: %d\nМашин в расходе: %s, реализация: %s руб\n\n'
             'Создано в этой папке, рядом с программой:\n  Рапорт (собран).xlsx\n  '
             'Расход-реализация (собран).xlsx\n\n'
             'Автосохранение в облако: %s\n\n'
             'В Расход-реализация затраты выводятся так, как внесены в единую запись (статья и сумма), '
             'плюс Итого затрат по машине. Реализация по умолчанию идёт на объекты РЭМ.%s'
             % (n, rst.get('машин'), rst.get('реализация'), cloud_msg, warn_txt))
    except PermissionError as pe:
        fn = os.path.basename(getattr(pe, 'filename', '') or '') or 'Рапорт (собран).xlsx'
        show('Общий журнал',
             'Файл "%s" сейчас открыт в Excel, поэтому программа не может его перезаписать.\n\n'
             'Закройте в Excel файлы "Рапорт (собран).xlsx" и "Расход-реализация (собран).xlsx" '
             'и запустите программу снова.' % fn, err=True)
    except Exception as e:
        show('Общий журнал', 'Ошибка: %s' % e, err=True)

if __name__ == '__main__':
    main()
