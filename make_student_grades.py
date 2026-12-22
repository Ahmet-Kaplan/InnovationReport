"""Öğrenci bazında proje not listesi üretir.

Kural: Bir gruptaki öğrencilerden biri formu gönderdiyse, o grubun proje notu
gruptaki tüm öğrencilere verilir. Grup üyeliği üç kaynaktan belirlenir:
  1. formdaki e-posta,
  2. formdaki ad (Türkçe karakter/homoglyf normalizasyonu ile),
  3. proje PDF'lerinde geçen öğrenci numarası (formu doldurmayan grup üyeleri).

Not, Excel ROUNDUP(puan, 0) ile yukarı yuvarlanıp tam sayıya çevrilir; harf notu
yuvarlanmış puandan hesaplanır.

Kullanım:
    python3 make_student_grades.py [--attendance-dir ../Attendance] \
        [--results-dir results] [--form "TUBITAK 2209 Project Document (1-215).xlsx"] \
        [--pdf-dir submissions_pdf_latest]

Öğrenci verileri hiçbir zaman depoya eklenmez; çıktılar results/ altında kalır.
"""

import argparse
import math
import re
import sys
from pathlib import Path
from collections import defaultdict
import pandas as pd
import pdfplumber

sys.path.insert(0, str(Path(__file__).resolve().parent))
from evaluate import load_submissions, find_column, normalise_group_name

parser = argparse.ArgumentParser(description="Öğrenci proje not listesi üret")
parser.add_argument("--attendance-dir", type=Path, default=Path('../Attendance'))
parser.add_argument("--results-dir", type=Path, default=Path('results'))
parser.add_argument("--pdf-dir", type=Path, default=Path('submissions_pdf_latest'))
parser.add_argument("--form", type=Path, default=None,
                    help="Forms exportu (.xlsx); varsayılan: proje kökündeki *1-215*.xlsx")
args = parser.parse_args()

BASE = Path(__file__).resolve().parent
ATT = (args.attendance_dir if args.attendance_dir.is_absolute()
       else BASE / args.attendance_dir).resolve()
OUT = (args.results_dir if args.results_dir.is_absolute()
       else BASE / args.results_dir).resolve()
PDFDIR = (args.pdf_dir if args.pdf_dir.is_absolute()
          else BASE / args.pdf_dir).resolve()
FORM = args.form if args.form else next(BASE.glob('*1-215*.xlsx'))

TR = str.maketrans({'İ': 'i', 'ı': 'i', 'Ş': 's', 'ş': 's', 'Ğ': 'g', 'ğ': 'g',
                    'Ü': 'u', 'ü': 'u', 'Ö': 'o', 'ö': 'o', 'Ç': 'c', 'ç': 'c'})


def tokens(v):
    s = str(v or '').translate(TR).lower()
    return [t for t in re.split(r'[^a-z0-9]+', s) if t]


def compact(v):
    t = tokens(v)
    if len(t) % 2 == 0 and t[:len(t) // 2] == t[len(t) // 2:]:
        t = t[:len(t) // 2]
    out = []
    for x in t:
        if not out or x != out[-1]:
            out.append(x)
    return ''.join(out)


def key_candidates(v):
    t = tokens(v)
    if len(t) % 2 == 0 and t[:len(t) // 2] == t[len(t) // 2:]:
        t = t[:len(t) // 2]
    out = []
    for x in t:
        if not out or x != out[-1]:
            out.append(x)
    return {''.join(out), normalise_group_name(str(v))}


# --------------------------------------------------------------------------
# 1. Roster (bölüm listeleri) + devam tablosundan e-posta
# --------------------------------------------------------------------------
parts = []
for f in sorted(ATT.glob('tum_ogrenciler_listesi_*.xlsx')):
    d = pd.read_excel(f, dtype=str)
    parts.append(d)
roster = pd.concat(parts, ignore_index=True)
roster['Öğrenci No'] = roster['Öğrenci No'].str.strip()
roster['Ad'] = roster['Ad'].fillna('').str.strip()
roster['Soyad'] = roster['Soyad'].fillna('').str.strip()
roster['Ad Soyad'] = (roster['Ad'] + ' ' + roster['Soyad']).str.strip()
roster['key'] = roster['Ad Soyad'].map(compact)
roster['Bölüm'] = (roster['Program Grubu'].fillna('')
                   .str.replace(r'\(.*?\)', '', regex=True).str.strip())
nos = set(roster['Öğrenci No'])

att = pd.read_csv(ATT / 'Devam_Tablosu_Haftalik.csv', encoding='utf-8-sig')
att['Öğrenci No'] = att['Öğrenci No'].astype(str).str.strip()
email_by_no = {}
for _, r in att.iterrows():
    e = str(r['E-posta']).strip().lower()
    if e and e != 'nan':
        email_by_no[r['Öğrenci No']] = e
roster['E-posta'] = roster['Öğrenci No'].map(email_by_no).fillna('')

# --------------------------------------------------------------------------
# 2. Grup notları ve kanonik grup -> temsilci eşlemesi
# --------------------------------------------------------------------------
merged = pd.read_csv(OUT / 'evaluation_summary.csv', encoding='utf-8-sig')
before = pd.read_csv(OUT / 'evaluation_summary_before_merge.csv', encoding='utf-8-sig')
by_sub = {r['Submission']: r for _, r in merged.iterrows()}

canon_rep = {}
for _, r in merged.iterrows():
    canon_rep.setdefault(normalise_group_name(r['Submission']), r['Submission'])

before['Olası tekrar (grup)'] = before['Olası tekrar (grup)'].fillna('')
for label, idxs in before[before['Olası tekrar (grup)'] != ''].groupby('Olası tekrar (grup)').groups.items():
    best = max(idxs, key=lambda i: (
        before.at[i, 'TOTAL'],
        len(str(before.at[i, 'Group Members']).split(' | ')),
        before.at[i, 'Submission']))
    rep = before.at[best, 'Submission']
    if rep in by_sub:
        for i in idxs:
            canon_rep[normalise_group_name(before.at[i, 'Submission'])] = rep


def resolve(name):
    rep = canon_rep.get(normalise_group_name(str(name)))
    return rep if rep in by_sub else None


bands = [(90, 'AA'), (85, 'BA'), (80, 'BB'), (75, 'CB'), (70, 'CC'),
         (65, 'DC'), (60, 'DD'), (50, 'FD'), (0, 'FF')]


def letter(score):
    for mn, g in bands:
        if score >= mn:
            return g
    return 'FF'


# --------------------------------------------------------------------------
# 3. Form: e-posta / ad -> grup ; birleşik özet: ad -> grup
# --------------------------------------------------------------------------
form = load_submissions(FORM, None)
cols = [str(c) for c in form.columns]
ncol = find_column(cols, ['Name'])
ecol = find_column(cols, ['Email'])
gcol = find_column(cols, ['Group Name'])

g_by_mail = defaultdict(set)
g_by_name = defaultdict(set)
for _, r in form.iterrows():
    g = resolve(r[gcol])
    if not g:
        continue
    e = str(r[ecol]).strip().lower()
    if e and e != 'nan':
        g_by_mail[e].add(g)
    g_by_name[compact(r[ncol])].add(g)

name_to_group = {}
for _, r in merged.iterrows():
    for m in str(r['Group Members']).split(' | '):
        m = m.strip()
        if not m or m.lower() == 'nan':
            continue
        for k in key_candidates(m):
            prev = name_to_group.get(k)
            if prev is None or r['TOTAL'] > by_sub[prev]['TOTAL']:
                name_to_group[k] = r['Submission']

# --------------------------------------------------------------------------
# 4. PDF'ler: öğrenci numarası -> grup (formu doldurmayan üyeler)
# --------------------------------------------------------------------------
pdf_group = {}
for _, r in before.iterrows():
    pdf_group[str(r['Source Document']).strip()] = resolve(r['Submission'])

no_groups = defaultdict(set)
name_groups = defaultdict(set)
for f in sorted(PDFDIR.glob('*.pdf')):
    g = pdf_group.get(f.name)
    if not g:
        continue
    try:
        with pdfplumber.open(f) as pdf:
            text = '\n'.join((p.extract_text() or '') for p in pdf.pages[:4])
    except Exception:
        continue
    flat = compact(text)
    for n in re.findall(r'\b\d{6,8}\b', text):
        if n in nos:
            no_groups[n].add(g)
    for k in roster['key']:
        if len(k) >= 7 and k in flat:
            name_groups[k].add(g)

# --------------------------------------------------------------------------
# 5. Her öğrenciye grup notu (gruptan biri form gönderdiyse tüm üyelere)
# --------------------------------------------------------------------------
rows = []
for _, s in roster.iterrows():
    groups = set()
    sources = []
    e = s['E-posta']
    if e and e in g_by_mail:
        groups |= g_by_mail[e]
        sources.append('e-posta')
    if s['key'] in g_by_name:
        groups |= g_by_name[s['key']]
        sources.append('ad')
    elif s['key'] in name_to_group:
        groups.add(name_to_group[s['key']])
        sources.append('ad')
    else:
        # yaklaşık ad eşleşmesi (ör. adın bölüm listesinde iki kez yazılması)
        tk = set(tokens(s['Ad Soyad']))
        found = []
        for k, g in name_to_group.items():
            kt = tokens(k)
            if len(kt) >= 4 and set(kt).issubset(tk):
                found.append(g)
        if len(set(found)) == 1:
            groups.add(found[0])
            sources.append('ad (yaklaşık)')
    if s['Öğrenci No'] in no_groups:
        groups |= no_groups[s['Öğrenci No']]
        sources.append('PDF grup üyesi')
    if s['key'] in name_groups:
        groups |= name_groups[s['key']]
        sources.append('PDF adı')

    if groups:
        best = max(groups, key=lambda g: by_sub[g]['TOTAL'])
        raw = float(by_sub[best]['TOTAL'])
        score = math.ceil(raw)          # Excel ROUNDUP(x, 0)
        rows.append({
            'Öğrenci No': s['Öğrenci No'], 'Ad': s['Ad'], 'Soyad': s['Soyad'],
            'Bölüm': s['Bölüm'], 'E-posta': s['E-posta'],
            'Grup': best, 'Ham Puan': raw, 'Proje Puanı': score,
            'Harf Notu': letter(score), 'Durum': 'Proje notu verildi',
            'Not Kaynağı': '+'.join(dict.fromkeys(sources)),
        })
    else:
        rows.append({
            'Öğrenci No': s['Öğrenci No'], 'Ad': s['Ad'], 'Soyad': s['Soyad'],
            'Bölüm': s['Bölüm'], 'E-posta': s['E-posta'],
            'Grup': '—', 'Ham Puan': '—', 'Proje Puanı': '—',
            'Harf Notu': '—', 'Durum': 'Grup bilgisi bulunamadı',
            'Not Kaynağı': '—',
        })

df = pd.DataFrame(rows)
df = df.sort_values(['Bölüm', 'Ad', 'Soyad']).reset_index(drop=True)
df.to_csv(OUT / 'student_project_grades.csv', index=False, encoding='utf-8-sig')

graded = df[df['Durum'] == 'Proje notu verildi']
summary = [['Öğrenci sayısı', len(df)], ['Proje notu verilen', len(graded)],
           ['Grup bilgisi bulunamayan', len(df) - len(graded)],
           ['--- Harf notu dağılımı (yuvarlanmış) ---', '']]
for g, c in graded['Harf Notu'].value_counts().sort_index().items():
    summary.append([g, int(c)])
summary.append(['--- Bölüm bazında ---', ''])
for b, g in df.groupby('Bölüm'):
    summary.append([b, f"{int((g['Durum'] == 'Proje notu verildi').sum())}/{len(g)} notlu"])
sm = pd.DataFrame(summary, columns=['Özet', 'Değer'])

with pd.ExcelWriter(OUT / 'student_project_grades.xlsx', engine='openpyxl') as w:
    df.to_excel(w, sheet_name='Öğrenci Not Listesi', index=False)
    sm.to_excel(w, sheet_name='Özet', index=False)
    ws = w.sheets['Öğrenci Not Listesi']
    for i, wd in enumerate([13, 14, 16, 42, 36, 24, 10, 12, 11, 20, 22], 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = wd
    ws.freeze_panes = 'A2'
    w.sheets['Özet'].column_dimensions['A'].width = 46
    w.sheets['Özet'].column_dimensions['B'].width = 22

print('Öğrenci:', len(df), '| notu verilen:', len(graded),
      '| grup bulunamayan:', len(df) - len(graded))
print('Not kaynağı:', graded['Not Kaynağı'].value_counts().to_dict())
print('Harf dağılımı:', graded['Harf Notu'].value_counts().sort_index().to_dict())
print('Harf notu değişen (ham -> yuvarlanmış):',
      sum(1 for _, r in graded.iterrows()
          if letter(r['Ham Puan']) != r['Harf Notu']))
