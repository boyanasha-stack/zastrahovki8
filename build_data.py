#!/usr/bin/env python3
"""Чете Excel файла (Zastrahovki8 Agent.xlsx) и генерира data.json за приложението.
Структура на Excel (Sheet1): месечни блокове, редове = полици.
Колони: 0 Клиент | 1 Марка и модел | 2 Рег.номер | 3 Сума полица | 4 Полица номер
        | 5 Поредна вноска | 6 Валидна до | 7 Сума клиент | 8 2% ДЗП | 9 Вноска ГФ/ОФ
        | 10 Комисион | 11 Задържан комисион | 12 Сума отчет | 13 Печалба | ...
"""
import json, sys, os, re
from datetime import datetime, date

try:
    from openpyxl import load_workbook
except ImportError:
    print("Нужен е openpyxl: pip install openpyxl"); sys.exit(1)

EXCEL = os.path.expanduser('~/Documents/Zastrahovki8 Agent.xlsx')
OUT = os.path.expanduser('~/zastrahovki-app/data.json')

# ⭐ СКРИТИ КОЛИ — остават в Excel, но НЕ се показват в приложението.
#    Съпоставя се по марка+модел (без значение от главни/малки букви или кирилица).
#    За да върнеш кола: махни реда от този списък.
HIDDEN_CARS = [
    'Аston Martin',   # Kosyo — вече не се застрахова (2026-12)
]

def norm_key(s):
    """Нормализира текст за сравнение: кирилица→латиница, малки букви, без интервали."""
    if s is None: return ''
    t = str(s)
    # кирилски букви, които изглеждат като латински
    t = t.translate(str.maketrans({
        'А':'A','В':'B','С':'C','Е':'E','Н':'H','К':'K','М':'M','О':'O','Р':'P',
        'Т':'T','Х':'X','У':'Y','а':'a','в':'b','с':'c','е':'e','о':'o','р':'p','х':'x','у':'y',
    }))
    return re.sub(r'\s+', '', t).lower()

HIDDEN_KEYS = [norm_key(h) for h in HIDDEN_CARS]

def is_hidden(make, model):
    k = norm_key(f'{make or ""}{model or ""}')
    for h in HIDDEN_KEYS:
        if h and (h in k or k in h):
            return True
    return False

MONTHS = ['януари','февруари','март','април','май','юни','юли','август',
          'септември','октомври','ноември','декември']

# За разпознаване на месечни редове: нормализираме латиница↔кирилица,
# защото в Excel често има 'Oктомври' (латинско O) вместо 'Октомври'.
_LOOKALIKE = str.maketrans({
    'A':'А','B':'В','C':'С','E':'Е','H':'Н','K':'К','M':'М','O':'О','P':'Р',
    'T':'Т','X':'Х','Y':'У','a':'а','c':'с','e':'е','o':'о','p':'р','x':'х','y':'у',
    'O':'О', '0':'О',
})

def norm_month(s):
    """Връща канонично име на месец или None."""
    if not isinstance(s, str): return None
    t = s.strip().translate(_LOOKALIKE).lower().replace(' ', '')
    for m in MONTHS:
        if t == m:
            return m.capitalize()
    return None

def translit(s):
    TR = {'а':'a','б':'b','в':'v','г':'g','д':'d','е':'e','ж':'zh','з':'z','и':'i','й':'y',
          'к':'k','л':'l','м':'m','н':'n','о':'o','п':'p','р':'r','с':'s','т':'t','у':'u',
          'ф':'f','х':'h','ц':'ts','ч':'ch','ш':'sh','щ':'sht','ъ':'a','ь':'','ю':'yu','я':'ya',
          'А':'A','Б':'B','В':'V','Г':'G','Д':'D','Е':'E','Ж':'Zh','З':'Z','И':'I','Й':'Y',
          'К':'K','Л':'L','М':'M','Н':'N','О':'O','П':'P','Р':'R','С':'S','Т':'T','У':'U',
          'Ф':'F','Х':'H','Ц':'Ts','Ч':'Ch','Ш':'Sh','Щ':'Sht','Ъ':'A','Ь':'','Ю':'Yu','Я':'Ya'}
    return ''.join(TR.get(ch, ch) for ch in s)

def clean_name(s):
    """Нормализира име: маха ГО/GO, транслитерира, маха излишни интервали."""
    if s is None: return None
    n = str(s).strip()
    if not n: return None
    low = n.lower()
    if norm_month(n) or low in ('имущество','оръжия'):
        return None
    # махни ГО/GO суфикс
    parts = n.split()
    while parts and parts[-1].upper() in ('ГО','GO','ГO','GО'):
        parts.pop()
    n = ' '.join(parts).strip()
    n = translit(n)
    n = re.sub(r'\s+', ' ', n).strip()
    return n or None

def to_date(v):
    if v is None: return None
    if hasattr(v, 'strftime'):
        return v.strftime('%Y-%m-%d')
    s = str(v).strip()
    # dd.mm.yyyy или yyyy-mm-dd
    m = re.match(r'(\d{1,2})\.(\d{1,2})\.(\d{2,4})', s)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if y < 100: y += 2000
        return f'{y:04d}-{mo:02d}-{d:02d}'
    m = re.match(r'(\d{4})-(\d{2})-(\d{2})', s)
    if m: return s[:10]
    return None

def minus_months(iso, months):
    """Връща дата (iso) N месеца назад."""
    from datetime import date
    y, mo, d = int(iso[0:4]), int(iso[5:7]), int(iso[8:10])
    mo2 = mo - months
    y2 = y
    while mo2 <= 0:
        mo2 += 12; y2 -= 1
    # коригирай деня ако месецът е по-кратък
    import calendar
    last = calendar.monthrange(y2, mo2)[1]
    d2 = min(d, last)
    return f'{y2:04d}-{mo2:02d}-{d2:02d}'

def add_months(iso, months):
    """Връща дата (iso) N месеца напред."""
    import calendar
    y, mo, d = int(iso[0:4]), int(iso[5:7]), int(iso[8:10])
    mo2 = mo + months
    y2 = y
    while mo2 > 12:
        mo2 -= 12; y2 += 1
    last = calendar.monthrange(y2, mo2)[1]
    return f'{y2:04d}-{mo2:02d}-{min(d,last):02d}'

def parse_vnoska(v):
    """Разчита 'Поредна вноска' в какъвто и да е вид.
    Връща (списък_номера, общо) или ([], 0) при еднократна/невалидна.
      '1/4'      → ([1], 4)
      '2,3,4/4'  → ([2,3,4], 4)      (един ред описва няколко вноски)
      '3,4/4'    → ([3,4], 4)
      '1/1'      → ([], 0)           (еднократна)
      0.25       → ([1], 4)          (Excel превърнал 1/4 в число!)
      0.5        → ([2], 4)
    """
    if v is None: return ([], 0)
    # числов вид (0.25 = 1/4, 0.5 = 2/4, 0.75 = 3/4)
    if isinstance(v, (int, float)):
        f = float(v)
        if f <= 0: return ([], 0)
        if f >= 1: return ([], 0)          # 1.0 ≈ еднократна
        for den in (2, 3, 4, 6, 12):
            k = round(f * den)
            if k >= 1 and abs(f - k / den) < 1e-9:
                if den <= 1: return ([], 0)
                return ([k], den)
        return ([], 0)
    s = str(v).strip().replace(' ', '')
    if not s: return ([], 0)
    # низ, който е само число: '0.25' / '0,5' → третирай като число
    if '/' not in s:
        try:
            f = float(s.replace(',', '.'))
        except Exception:
            return ([], 0)
        return parse_vnoska(f)
    try:
        left, right = s.split('/')
        den = int(right)
        nums = [int(x) for x in left.replace('.', ',').split(',') if x.strip() != '']
    except Exception:
        return ([], 0)
    if den <= 1: return ([], 0)            # 1/1 = еднократно
    nums = [n for n in nums if 1 <= n <= den]
    if not nums: return ([], 0)
    return (nums, den)


def gen_installments(polica_id, enddate, vnoska):
    """Връща ВСИЧКИ вноски (1..N) за полицата, за да показва и предстоящите.
    Логика: крайна дата → начало = край − 1 година.
    Вноска K от N: падеж = начало + (K−1)×3 месеца.
    '1/1' / 0.25-подобни еднократни → без вноски."""
    nums, den = parse_vnoska(vnoska)
    if not nums or not enddate:
        return []
    start = minus_months(enddate, 12)
    out = []
    step = 12 // den if den and 12 % den == 0 else 3
    for k in range(1, den + 1):
        due = add_months(start, (k - 1) * step)
        out.append({'no': k, 'of': den, 'dueDate': due})
    return out

def dedup_policies(policies):
    """Премахва дублирани полици по (кола + крайна дата + тип),
    като запазва записа с най-много информация (номер на полица/вноска).
    ВАЖНО 1: печалбата на дублираните редове се СЪБИРА (всеки ред = реална печалба).
    ВАЖНО 2: номерата на вноските от ВСИЧКИ редове се запазват — напр. полица,
             записана като '0.25' в Октомври и '0.5' в Ноември, трябва да знае
             и двете (1/4 и 2/4), иначе губи графика на вноските."""
    best = {}
    order = []
    for p in policies:
        key = (p.get('carId'), p.get('endDate'), p.get('type'))
        score = (1 if p.get('polica') else 0) + (1 if p.get('vnoska') else 0) + (1 if p.get('suma_client') else 0)
        nums, den = parse_vnoska(p.get('vnoska'))
        if key not in best:
            p['_profit_sum'] = num_or0(p.get('profit'))
            p['_inst_nums'] = list(nums)
            p['_inst_den'] = den
            best[key] = (score, p); order.append(key)
        else:
            p['_profit_sum'] = num_or0(p.get('profit'))
            acc = best[key][1].get('_profit_sum', 0) + p['_profit_sum']
            # обедини номерата на вноските от всички редове
            cur = best[key][1]
            merged = sorted(set(cur.get('_inst_nums', []) + nums))
            den_best = max(cur.get('_inst_den', 0), den)
            if score > best[key][0]:
                if den >= cur.get('_inst_den', 0):
                    cur['_inst_den'] = den
                best[key] = (score, p)
            best[key][1]['_inst_nums'] = merged
            best[key][1]['_inst_den'] = den_best
            best[key][1]['_profit_sum'] = acc
    out = [best[k][1] for k in order]
    for p in out:
        if '_profit_sum' in p:
            p['profit'] = str(round(p.pop('_profit_sum'), 6))
        # възстанови/попълни 'X/N' от обединените номера
        nums = p.pop('_inst_nums', [])
        den = p.pop('_inst_den', 0)
        if den > 1 and nums:
            p['vnoska'] = ','.join(str(n) for n in nums) + '/' + str(den)
        elif den > 1:
            p['vnoska'] = '1/' + str(den)
    for i, p in enumerate(out):
        p['id'] = 'p' + str(i)
    return out


def num_or0(x):
    try:
        return float(str(x).replace(',', '.'))
    except Exception:
        return 0.0

def dedup_events(events):
    """Премахва дублирани вноски: едно събитие за (кола + номер вноска + падеж).
    НЕ включва 'of' в ключа — '2/2' и '2/4' на една и съща дата за същата кола
    са СЪЩОТО събитие, записано по различен начин (Excel понякога дели вноските
    в различни редове с различна крайна дата). Запазваме този с по-голямо 'of'."""
    seen = {}
    out = []
    for e in events:
        key = (e.get('carId'), e.get('type'), e.get('no'), e.get('date'))
        if key in seen:
            prev = seen[key]
            if (e.get('of') or 0) > (prev.get('of') or 0):
                out[out.index(prev)] = e
                seen[key] = e
            continue
        seen[key] = e
        out.append(e)
    for i, e in enumerate(out):
        e['id'] = 'i' + str(i)
    return out


def drop_impossible_installments(events):
    """Маха вноски, които са невъзможни спрямо максималния брой вноски на полицата.
    Напр. ако полицата е '1/4', не може да има '2/2' — това е грешно разчетен ред.
    Правилото: за всяка (кола + дата), ако има две вноски с различни 'of',
    запази тази с НАЙ-ГОЛЯМОТО 'of' (най-информативното), тъй като по-малкото
    'of' идва от погрешно разчетен числов запис (0.5 → '2/2' вместо '2/4')."""
    groups = {}
    for e in events:
        k = (e.get('carId'), e.get('date'))
        groups.setdefault(k, []).append(e)
    out = []
    for k, lst in groups.items():
        if len(lst) == 1:
            out.append(lst[0]); continue
        maxof = max((x.get('of') or 0) for x in lst)
        # запази само тези с максимално 'of'
        keep = [x for x in lst if (x.get('of') or 0) == maxof]
        out.append(keep[0])
    for i, e in enumerate(out):
        e['id'] = 'i' + str(i)
    return out

def pick_sheet(wb):
    """Намира листа с полиците. Името може да е Sheet1/Застраховки/др. —
    затова търсим листа, чийто първи ред съдържа 'Клиент' и 'Полица номер'."""
    # 1) приоритет: лист, който има заглавен ред с Клиент + Полица
    for name in wb.sheetnames:
        ws = wb[name]
        try:
            head = [str(ws.cell(row=1, column=c).value or '') for c in range(1, 20)]
        except Exception:
            continue
        h = ' | '.join(head)
        if 'Клиент' in h and 'Полица' in h:
            return ws
    # 2) fallback: първият лист
    return wb[wb.sheetnames[0]]


def main():
    wb = load_workbook(EXCEL, data_only=True)
    ws = pick_sheet(wb)

    clients = {}   # name -> {id,name,phone,notes}
    cars = {}      # plate -> {id, clientId, make, model, year, plate, vin, notes, address}
    policies = []
    events = []
    finance = []   # ЗА ФИНАНСИТЕ: всеки ред с печалба, БЕЗ дедупликация
    table_rows = []  # 📋 ЕДНО КЪМ ЕДНО от Excel — без филтри, като е снимано
    table_months = []
    cseq = 0; carseq = 0; pseq = 0
    month = None

    # ⭐ АВТОМАТИЧЕН ОБХВАТ: чете се до последния ред, който има ИМЕ в колона A
    #    (или текст в B..G). Няма фиксиран лимит — добавяш ред, той се вижда.
    #    Редове с празна A и само нули в H..Q се прескачат (не са клиенти).
    last_data_row = 1
    for r in range(2, ws.max_row + 1):
        a = ws.cell(row=r, column=1).value
        if a is not None and str(a).strip():
            last_data_row = r
            continue
        # без име — виж дали има поне кола в B/C (иначе е празен/фантомен ред)
        b = ws.cell(row=r, column=2).value
        c = ws.cell(row=r, column=3).value
        if (b is not None and str(b).strip()) or (c is not None and str(c).strip()):
            last_data_row = r

    print(f'Чета до ред {last_data_row} (последния с име/кола)')

    for row in ws.iter_rows(min_row=2, max_row=last_data_row, max_col=17):
        v = [c.value for c in row]
        name = v[0]
        if name is None: continue
        name_s = str(name).strip()
        if not name_s: continue
        mo = norm_month(name_s)
        if mo:
            month = mo
            if mo not in table_months: table_months.append(mo)
            continue
        cname = clean_name(name_s)
        if cname is None: continue

        # клиент
        if cname not in clients:
            clients[cname] = {'id': 'c'+str(cseq), 'name': cname, 'phone': '', 'notes': ''}
            cseq += 1
        cid = clients[cname]['id']

        # кола по рег.номер
        plate = str(v[2]).strip() if v[2] else ''
        make_model = str(v[1]).strip() if v[1] else ''
        parts = make_model.split(' ', 1)
        make = parts[0] if parts else ''
        model = parts[1] if len(parts) > 1 else ''

        # ⭐ Скрита кола (напр. Aston Martin) → пропусни целия ред
        if is_hidden(make, model):
            continue
        if plate:
            if plate not in cars:
                cars[plate] = {'id':'car'+str(carseq), 'clientId':cid, 'make':make, 'model':model,
                               'year':'', 'plate':plate, 'vin':'', 'notes':'', 'address':''}
                carseq += 1
            carid = cars[plate]['id']
        else:
            # без рег.номер — създай кола без номер (рядко)
            key = make_model+'|'+cname
            if key not in cars:
                cars[key] = {'id':'car'+str(carseq), 'clientId':cid, 'make':make, 'model':model,
                             'year':'', 'plate':'', 'vin':'', 'notes':'', 'address':''}
                carseq += 1
            carid = cars[key]['id']

        # 📋 ЗАПАЗИ СУРОВИЯ РЕД за секцията „Таблица" (без филтри)
        _pol = str(v[4]).strip() if v[4] else ''
        _end = to_date(v[6])
        _vn  = str(v[5]).strip() if v[5] else ''
        _sum = v[7] if v[7] not in (None, '') else (v[3] if v[3] not in (None, '') else '')
        table_rows.append({
            'month': month or '',
            'client': cname,
            'car': make_model,
            'plate': plate,
            'polica': _pol,
            'vnoska': (_vn if _vn and _vn != '1.0' else ''),
            'date': _end or '',
            'suma': str(_sum) if _sum != '' else '',
            'type': ('ГО' if _pol.startswith('BG/') else ('КАСКО' if _pol else '')),
            'carId': carid,
            'row': v[0] is not None and len(table_rows) + 2 or (len(table_rows) + 2)
        })

        # полица
        polno = str(v[4]).strip() if v[4] else ''
        endd = to_date(v[6])
        vnoska = str(v[5]).strip() if v[5] else ''
        suma = v[3] if v[3] is not None else ''
        suma_client = v[7] if v[7] is not None else ''
        profit = v[13] if len(v) > 13 and v[13] is not None else ''   # колона N = „Печалба" (секцията в Excel)
        commission = v[10] if len(v) > 10 and v[10] is not None else ''

        ptype = 'ГО' if polno.startswith('BG/') else ('КАСКО' if polno else '')
        pid = 'p'+str(pseq)

        # ЗА ФИНАНСИТЕ: всеки ред с числова печалба се брои (без дедуп) —
        # така месечните суми съвпадат 1:1 с колона N в Excel.
        if isinstance(v[13], (int, float)):
            finance.append({'month': month or '', 'profit': float(v[13])})

        policies.append({
            'id':pid, 'clientId':cid, 'carId':carid, 'type':ptype,
            'polica':polno, 'endDate':endd or '', 'vnoska':vnoska,
            'suma':str(suma), 'suma_client':str(suma_client),
            'profit':str(profit), 'commission':str(commission), 'month':month or ''
        })
        # вноската за ТОЗИ ред/месец → събитие (от суровия ред, преди дедуп на полиците)
        for inst in gen_installments(pid, endd, vnoska):
            events.append({
                'id':'i'+str(len(events)), 'policyId':pid, 'clientId':cid, 'carId':carid,
                'type':'Вноска', 'no':inst['no'], 'of':inst['of'],
                'date':inst['dueDate'], 'note':'',
                'amount':str(suma_client) if suma_client not in (None,'') else str(suma)
            })
        pseq += 1

    # дедупликирай полиците за досиетата (маха дублирани редове от Excel)
    policies = dedup_policies(policies)

    # ⭐ „Следя" = име + кола + крайна дата, но БЕЗ полица и БЕЗ сума.
    #    Клиентът има кола, но полицата НЕ е сключена от нас — само следим дата.
    def _n(x):
        try:
            return float(str(x).replace(',', '.'))
        except Exception:
            return 0.0
    for p in policies:
        p['watchOnly'] = bool(
            p.get('endDate')
            and not str(p.get('polica') or '').strip()
            and _n(p.get('suma')) == 0
            and _n(p.get('suma_client')) == 0
        )

    # обобщена печалба по месеци — от СУРОВИТЕ редове (без дедуп), за да е точно колкото Excel
    fin_by_month = {}
    for f in finance:
        m = f['month']
        fin_by_month[m] = fin_by_month.get(m, 0.0) + f['profit']

    data = {
        'clients': list(clients.values()),
        'cars': list(cars.values()),
        'policies': policies,
        'events': drop_impossible_installments(dedup_events(events)),
        'tableRows': table_rows,
        'tableMonths': table_months,
        'finance': {
            'byMonth': {k: round(v, 2) for k, v in fin_by_month.items()},
            'total': round(sum(fin_by_month.values()), 2),
            'rows': len(finance)
        }
    }
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    json.dump(data, open(OUT, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print('data.json записан:', OUT)
    print('Клиенти:', len(data['clients']), '| Коли:', len(data['cars']), '| Полици:', len(data['policies']))
    print('Печалба общо:', data['finance']['total'], '€ от', data['finance']['rows'], 'реда')
    for m, s in sorted(fin_by_month.items(), key=lambda x: -x[1]):
        print(f'   {m:<12} {s:>12.2f} €')

    # ⭐ КОНТРОЛ НА ДАННИТЕ: една кола, записана на РАЗЛИЧНИ клиенти.
    #   Това е най-честата причина за "грешно име" в приложението.
    by_plate = {}
    for p in policies:
        pl = ''
        for c in data['cars']:
            if c['id'] == p['carId']:
                pl = str(c.get('plate') or '').upper().replace(' ', '')
                break
        if not pl or p.get('watchOnly'):
            continue
        for c in data['clients']:
            if c['id'] == p['clientId']:
                nm = str(c.get('name') or '').strip()
                if nm and pl not in by_plate.setdefault('_seen', {}):
                    pass
                by_plate.setdefault(pl, set()).add(nm)
                break
    conflicts = {k: v for k, v in by_plate.items() if k != '_seen' and len(v) > 1}
    if conflicts:
        print(f'\n⚠️  ВНИМАНИЕ: {len(conflicts)} коли са записани на различни клиенти:')
        for pl, nms in sorted(conflicts.items()):
            print(f'   {pl}:  {"  |  ".join(sorted(nms))}')
        print('   → Провери тези редове в Excel (една кола трябва да е на един клиент).')

if __name__ == '__main__':
    main()
