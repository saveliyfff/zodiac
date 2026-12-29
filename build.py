import openpyxl, re, json, datetime, os
from openpyxl.styles import Font

SRC = '/mnt/user-data/uploads/Знаки__по_годам.xlsx'
ANIMALS = [  # index = (year-4) % 12
 ('rat','Крыса'),('ox','Бык'),('tiger','Тигр'),('rabbit','Кролик'),
 ('dragon','Дракон'),('snake','Змея'),('horse','Лошадь'),('goat','Коза'),
 ('monkey','Обезьяна'),('rooster','Петух'),('dog','Собака'),('pig','Свинья (Кабан)')]
# Lunar New Year dates 1960-2000 (start of the zodiac year)
LNY = {1960:(1,28),1961:(2,15),1962:(2,5),1963:(1,25),1964:(2,13),1965:(2,2),1966:(1,21),
1967:(2,9),1968:(1,30),1969:(2,17),1970:(2,6),1971:(1,27),1972:(2,15),1973:(2,3),1974:(1,23),
1975:(2,11),1976:(1,31),1977:(2,18),1978:(2,7),1979:(1,28),1980:(2,16),1981:(2,5),1982:(1,25),
1983:(2,13),1984:(2,2),1985:(2,20),1986:(2,9),1987:(1,29),1988:(2,17),1989:(2,6),1990:(1,27),
1991:(2,15),1992:(2,4),1993:(1,23),1994:(2,10),1995:(1,31),1996:(2,19),1997:(2,7),1998:(1,28),
1999:(2,16),2000:(2,5),2001:(1,24)}
MONTHS = {'января':1,'февраля':2,'марта':3,'апреля':4,'мая':5,'июня':6,'июля':7,'августа':8,
'сентября':9,'октября':10,'ноября':11,'декабря':12}

def parse_date(s):
    d, m, y = s.split()[:3]
    return int(d), MONTHS[m.lower()], int(y)

def zodiac_index(day, month, year):
    # по условию: китайский Новый год = 1 января, поэтому знак только по году
    return (year - 4) % 12

ws = openpyxl.load_workbook(SRC).worksheets[0]
people, flagged = [], []
for row in ws.iter_rows(min_row=3, values_only=True):
    name, bdate, year, note = row[1], row[2], row[3], row[5]
    if not name or not bdate:
        continue
    name = name.strip()
    d, m, y = parse_date(str(bdate).strip())
    idx = zodiac_index(d, m, y)
    key = ANIMALS[idx][0]
    p = {'name': name, 'date': f'{d:02d}.{m:02d}.{y}', 'animal': ANIMALS[idx][1], 'key': key}
    people.append(p)
    # compare with the sheet's own column F label
    if note and ANIMALS[idx][1].split()[0].lower() not in str(note).lower():
        flagged.append((name, p['date'], str(note), ANIMALS[idx][1]))

groups = {k: [] for k, _ in ANIMALS}
for p in people:
    groups[p['key']].append(p)
for k in groups:
    groups[k].sort(key=lambda p: p['name'])

# --- Excel: one sheet per animal + check sheet
out = openpyxl.Workbook(); out.remove(out.active)
for k, title in ANIMALS:
    s = out.create_sheet(title.replace('(', '').replace(')', '')[:31])
    s.append(['№', 'ФИО', 'Дата рождения', 'Знак'])
    for c in s[1]: c.font = Font(bold=True)
    for i, p in enumerate(groups[k], 1):
        s.append([i, p['name'], p['date'], p['animal']])
    s.column_dimensions['B'].width = 40; s.column_dimensions['C'].width = 16
    s.append([]); s.append(['', f'Всего: {len(groups[k])}'])
chk = out.create_sheet('Проверка')
chk.append(['ФИО', 'Дата', 'Пометка в исходной таблице', 'Знак по дате'])
for c in chk[1]: c.font = Font(bold=True)
for f in flagged: chk.append(list(f))
for col, w in zip('ABCD', (40, 14, 50, 20)): chk.column_dimensions[col].width = w
out.save('/mnt/user-data/outputs/zodiac/Знаки_по_группам.xlsx')

# --- 12 HTML pages, each with its own photo folder and name list
TPL = open('template.html', encoding='utf-8').read()
os.makedirs('photos', exist_ok=True)
for k, title in ANIMALS:
    files = [f'{p["name"]}.jpg' for p in groups[k]]
    os.makedirs(f'photos/{k}', exist_ok=True)
    html = (TPL.replace('{{TITLE}}', title)
              .replace('{{SLUG}}', k)
              .replace('{{FILES}}', json.dumps(files, ensure_ascii=False)))
    with open(f'{k}.html', 'w', encoding='utf-8') as f: f.write(html)

print('total people:', len(people))
for k, t in ANIMALS: print(f'{t}: {len(groups[k])}')
print('flagged:', len(flagged))
for f in flagged: print(f)
