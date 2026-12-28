#!/usr/bin/env python3
"""Empty the publish copy of all institution/personal data, in place.

Run from publish-empty/ AFTER copying a fresh app/ from the full program:
    python3 tools/make-empty.py
Rules:
- Every formula cell keeps its formula; its cached value is dropped
  (the engine recomputes from the emptied inputs).
- Input/data zones are cleared (institution data, hajz rows, student
  rows, suppliers, council names, invoice refs, narrative paragraphs,
  selectors/dates/amounts typed in documents).
- Structure is kept: sheet/document labels, budget nomenclature,
  wilaya reference list, helper mappings (واجهة سجلات / chiffre words),
  general parameters (financial year 2026, school year, budget type,
  finance-law refs, 934 rates), formulas and design.
Idempotent: running it on an already-empty copy changes nothing.
"""
import json, os, re, sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'app', 'data')

def load(p):
    s = open(p, encoding='utf-8').read()
    i = s.index('={')
    return s[:i + 1], json.loads(s[i + 1:].rstrip().rstrip(';'))

styles = json.loads(open(os.path.join(DATA, 'styles.js'), encoding='utf-8')
                    .read().split('=', 1)[1].rstrip().rstrip(';'))

def editable(cell):
    if cell[3] is not None:
        return False
    st = styles[cell[4]] if cell[4] is not None and cell[4] < len(styles) else None
    if not st:
        return False
    if st.get('locked') == 0:
        return True
    fill = st['fill'][1] if st['fill'] and st['fill'][0] else None
    return fill in ('#ffff00', '#ffcc99')

# hard-coded sensitive text anywhere (locked labels copied from the file)
def scrub_text(v):
    if not isinstance(v, str):
        return v
    if 'أذكر إسم المؤسسة' in v and (':' in v or '：' in v):
        return v.split(':')[0].split('：')[0].rstrip() + ' :'
    v = re.sub(r"مديرية التربية لولاية \S+$", 'مديرية التربية لولاية', v.strip())
    v = re.sub(r"حرر ب\S+ بتاريخ", 'حرر بـ بتاريخ', v)
    v = re.sub(r"WILAYA D' [A-Z][A-Z\- ]*", "WILAYA D'", v)
    if re.search(r'\d{3} \d{5} \d{10}', v):
        return None
    t = v.strip()
    if t.startswith(('متوسطة ', 'ثانوية ', 'ابتدائية ')) and len(t.split()) > 2 \
            and t != 'ثانوية متعددة الأطوار':
        return None
    return v

HOME_KEEP = {(2, 12), (2, 14), (3, 3), (3, 5), (3, 9), (3, 11), (7, 4)}
HOME_LABELS = {(3, 4), (3, 8), (3, 14), (4, 6), (4, 10), (4, 14), (6, 6),
               (6, 9), (6, 11), (7, 6), (7, 9), (8, 8), (10, 8), (10, 11),
               (10, 14), (10, 15), (10, 16), (11, 6), (11, 8), (11, 10),
               (12, 7), (12, 11), (12, 14), (12, 16), (13, 5), (13, 6),
               (13, 7), (13, 8), (13, 9), (13, 10), (13, 11), (13, 13),
               (13, 14), (13, 15), (14, 7), (14, 11), (15, 7), (15, 11),
               (16, 8), (16, 11), (17, 4), (17, 6), (17, 7), (17, 8),
               (17, 10), (17, 11), (17, 14), (17, 15)}

def clear_home(r, c, cell):
    """True if this home-sheet cell is institution data to clear."""
    if c >= 17:
        return False            # wilaya reference list (cols 22-26)
    if (r, c) in HOME_KEEP or (r, c) in HOME_LABELS:
        return False
    if r <= 16:
        return editable(cell) and c != 0
    if 18 <= r <= 22:           # council members' names
        return c in (4, 8, 14)
    if r >= 23:                 # suppliers / funds / cheques / electricity
        if c == 0:
            return False
        if r == 24 or (r in (39, 71) and c >= 9):   # header rows
            return False
        if r == 70 and c == 9:
            return False
        if 33 <= r <= 38 and c == 9:
            return False        # subscription questions (labels)
        if r == 102 and c in (9, 14):
            return False
        return True
    return False

def should_clear(n, r, c, cell):
    if n == 0:
        return clear_home(r, c, cell)
    if n == 1:                  # حجز معلومات الميزانية: amounts only,
        return editable(cell) and isinstance(cell[2], (int, float))
    if n == 2:                  # حجز الايرادات: data rows
        return editable(cell) and r >= 2
    if n == 3:                  # حجز النفقات: data rows
        return editable(cell) and r >= 3
    if n == 6:                  # حجز معلومات جدول تصفية المنح: student rows
        return editable(cell) and r >= 1
    if n in (8, 27, 29, 36):    # helpers: mappings / amount-in-words
        return False
    if n == 4:                  # بطاقة الالتزام: selectors, keep mapping cols>=40
        return editable(cell) and c < 40 and isinstance(cell[2], (int, float))
    if n == 12:                 # ملاحق إداري A4: narrative paragraphs
        return editable(cell)
    if n == 17:                 # 933: inventory data
        if not editable(cell):
            return False
        if isinstance(cell[2], (int, float)):
            return True
        return (r, c) in {(22, 1), (22, 15), (24, 1), (24, 4), (24, 13)} \
            or cell[2] in ('نعم', 'لا')
    if n == 20:                 # ملاحق ميزانية: dates/names/phrases
        if not editable(cell):
            return False
        if isinstance(cell[2], (int, float)):
            return True
        return r in (51, 108, 125, 131)
    if n == 24:                 # ملاحق تسيير A4
        return editable(cell)
    if n == 33:                 # إشعار بالدفع: invoice references
        return editable(cell)
    # remaining docs/registers: clear typed numbers (dates, cheque
    # numbers, amounts, selectors) except small structural sequences
    if editable(cell) and isinstance(cell[2], (int, float)):
        if n == 11:
            return False        # annex row numbers
        if n == 34 and c == 7:
            return False        # transfer sequence
        if n == 5 and c == 43:
            return False
        return True
    return False

total = 0
for n in range(41):
    path = os.path.join(DATA, 'sheet-%02d.js' % n)
    prefix, d = load(path)
    cleared = 0
    for cell in d['cells']:
        r, c, v, f = cell[0], cell[1], cell[2], cell[3]
        if v in (None, ''):
            continue
        if f is not None:
            cell[2] = None      # drop cached value, keep formula
            # amounts typed as constant arithmetic in input sheets
            # (e.g. =29988.08+23405.02) are data, not structure
            formula = d['formulas'][f] if isinstance(f, int) else f
            if n in (1, 2, 3, 6) and isinstance(formula, str) and \
                    re.fullmatch(r'[0-9.\+\-\*/\(\) ]+', formula):
                cell[3] = '0'
            cleared += 1
            continue
        nv = scrub_text(v)
        if nv is None or should_clear(n, r, c, cell):
            cell[2] = None
            cleared += 1
        elif nv != v:
            cell[2] = nv
            cleared += 1
    # حوالة selector defaults to 1 in an empty program
    if n == 32:
        for cell in d['cells']:
            if (cell[0], cell[1]) == (7, 10):
                cell[2] = 1
    with open(path, 'w', encoding='utf-8') as fh:
        fh.write(prefix + json.dumps(d, ensure_ascii=False, separators=(',', ':')) + ';\n')
    total += cleared
    print(n, d['name'], 'cleared', cleared)
print('TOTAL cleared', total)
