"""Öğrenci bazında proje not listesi üretir.

Kullanım:
    python3 make_student_grades.py [--attendance-dir ../Attendance] [--results-dir results]

Bölüm listeleri (tum_ogrenciler_listesi_*.xlsx) ve devam tablosundaki e-postalar
Attendance dizininden okunur; notlar evaluate.py çıktısı olan evaluation_summary.csv
dosyasından alınır. Çıktılar results/ altına yazılır (git tarafından yok sayılır).
Öğrenci verileri hiçbir zaman depoya eklenmez.
"""

import argparse
import re
import sys
from pathlib import Path
import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
from evaluate import load_submissions, find_column, normalise_group_name

parser = argparse.ArgumentParser(description="Öğrenci proje not listesi üret")
parser.add_argument("--attendance-dir", type=Path, default=Path('../Attendance'))
parser.add_argument("--results-dir", type=Path, default=Path('results'))
parser.add_argument("--form", type=Path, default=None,
                    help="Forms exportu (.xlsx); varsayılan: proje kökündeki *1-215*.xlsx")
args = parser.parse_args()

BASE=Path(__file__).resolve().parent
ATT=args.attendance_dir.resolve() if args.attendance_dir.is_absolute() else (BASE/args.attendance_dir).resolve()
OUT=args.results_dir.resolve() if args.results_dir.is_absolute() else (BASE/args.results_dir).resolve()
FORM=args.form if args.form else next(BASE.glob('*1-215*.xlsx'))

TR=str.maketrans({'İ':'i','ı':'i','Ş':'s','ş':'s','Ğ':'g','ğ':'g','Ü':'u','ü':'u','Ö':'o','ö':'o','Ç':'c','ç':'c'})
def tokens(v):
    s=str(v or '').translate(TR).lower()
    return [t for t in re.split(r'[^a-z0-9]+',s) if t]
def norm_full(v):
    t=tokens(v)
    if len(t)%2==0 and t[:len(t)//2]==t[len(t)//2:]: t=t[:len(t)//2]
    out=[]
    for x in t:
        if not out or x!=out[-1]: out.append(x)
    return ''.join(out)
def key_candidates(v):
    t=tokens(v)
    if len(t)%2==0 and t[:len(t)//2]==t[len(t)//2:]: t=t[:len(t)//2]
    out=[]
    for x in t:
        if not out or x!=out[-1]: out.append(x)
    return {''.join(out), normalise_group_name(str(v))}

# --- bölüm listeleri (temel roster) ---
parts=[]
for f in sorted(ATT.glob('tum_ogrenciler_listesi_*.xlsx')):
    d=pd.read_excel(f,dtype=str); d['_src']=f.name; parts.append(d)
roster=pd.concat(parts,ignore_index=True)
roster['Öğrenci No']=roster['Öğrenci No'].str.strip()
roster['Ad']=roster['Ad'].fillna('').str.strip()
roster['Soyad']=roster['Soyad'].fillna('').str.strip()
roster['Ad Soyad']=(roster['Ad']+' '+roster['Soyad']).str.strip()
roster['Bölüm']=roster['Program Grubu'].fillna('').str.replace(r'\(.*?\)','',regex=True).str.strip()

# devam CSV'sinden e-posta (Öğrenci No ile)
att=pd.read_csv(ATT/'Devam_Tablosu_Haftalik.csv',encoding='utf-8-sig')
att['Öğrenci No']=att['Öğrenci No'].astype(str).str.strip()
email_by_no={}
for _,r in att.iterrows():
    e=str(r['E-posta']).strip().lower()
    if e and e!='nan': email_by_no[r['Öğrenci No']]=e
roster['E-posta']=roster['Öğrenci No'].map(email_by_no).fillna('')

# --- birleştirilmiş özet: ad -> (grup, puan, harf) ---
merged=pd.read_csv(OUT/'evaluation_summary.csv',encoding='utf-8-sig')
name_to_grade={}
for _,r in merged.iterrows():
    for m in str(r['Group Members']).split(' | '):
        m=m.strip()
        if not m or m.lower()=='nan': continue
        for k in key_candidates(m):
            prev=name_to_grade.get(k)
            val=(r['Submission'],float(r['TOTAL']),r['Grade'],tuple(tokens(m)))
            if prev is None or val[1]>prev[1]: name_to_grade[k]=val

# --- form: e-posta -> orijinal grup, ve orijinal grup -> temsilci ---
form=load_submissions(FORM,None)
cols=[str(c) for c in form.columns]
gcol=find_column(cols,['Group Name']); ecol=find_column(cols,['Email']); ncol=find_column(cols,['Name'])
group_by_email={}
for _,r in form.iterrows():
    e=str(r[ecol]).strip().lower()
    if e and e!='nan': group_by_email[e]=str(r[gcol]).strip()

before=pd.read_csv(OUT/'evaluation_summary_before_merge.csv',encoding='utf-8-sig')
before['Olası tekrar (grup)']=before['Olası tekrar (grup)'].fillna('')
rep_by_group={}
for label,idxs in before[before['Olası tekrar (grup)']!=''].groupby('Olası tekrar (grup)').groups.items():
    rep=max(idxs,key=lambda i:(before.at[i,'TOTAL'],len(str(before.at[i,'Group Members']).split(' | ')),before.at[i,'Submission']))
    repname=before.at[rep,'Submission']
    for i in idxs: rep_by_group[before.at[i,'Submission']]=repname
by_sub={r['Submission']:r for _,r in merged.iterrows()}

def grade_for_email(e):
    g=group_by_email.get(e)
    if not g: return None
    rep=rep_by_group.get(g,g)
    r=by_sub.get(rep)
    return (rep,float(r['TOTAL']),r['Grade']) if r is not None else None

rows=[]; unmatched=[]
for _,s in roster.iterrows():
    full=s['Ad Soyad']; cands=key_candidates(full)
    val=None; method=''
    g=grade_for_email(s['E-posta'])
    if g: val,method=g,'e-posta'
    else:
        for k in cands:
            if k in name_to_grade:
                val=name_to_grade[k]; method='ad'; break
    if val is None:
        # token-set containment, benzersiz aday
        tk=set(tokens(full))
        found=[v for k,v in name_to_grade.items() if len(v[3])>=4 and set(v[3]).issubset(tk)]
        if len({v[0] for v in found})==1:
            val=max(found,key=lambda v:v[1]); method='ad (yaklaşık)'
    rows.append({
        'Öğrenci No':s['Öğrenci No'],'Ad':s['Ad'],'Soyad':s['Soyad'],'Bölüm':s['Bölüm'],
        'E-posta':s['E-posta'],'Grup':val[0] if val else '',
        'Proje Puanı':val[1] if val else '', 'Harf Notu':val[2] if val else '',
        'Eşleşme':method or 'EŞLEŞMEDİ',
    })
    if val is None: unmatched.append((s['Öğrenci No'],full,s['Bölüm']))

df=pd.DataFrame(rows)
df=df.sort_values(['Bölüm','Ad Soyad'] if 'Ad Soyad' in df.columns else ['Bölüm','Ad']).reset_index(drop=True)
df.to_csv(OUT/'student_project_grades.csv',index=False,encoding='utf-8-sig')
df.to_excel(OUT/'student_project_grades.xlsx',index=False)

print('roster:',len(df),'| matched:',(df['Eşleşme']!='EŞLEŞMEDİ').sum(),'| unmatched:',len(unmatched))
print('methods:',df['Eşleşme'].value_counts().to_dict())
print('\nUNMATCHED (ilk 30):')
for r in unmatched[:30]: print(' ',r)
# formda olup bölüm listesinde olmayanlar
formkeys=set()
for _,r in form.iterrows():
    for k in key_candidates(r[ncol]): formkeys.add(k)
rosterkeys=set()
for _,s in roster.iterrows():
    for k in key_candidates(s['Ad Soyad']): rosterkeys.add(k)
print('\nFormda olup bölüm listesinde olmayan adlar:',sorted(formkeys-rosterkeys))


# --- son düzenleme: durum kolonu + özet sayfası ---
df=pd.read_csv(OUT/'student_project_grades.csv',encoding='utf-8-sig')
df['Durum']=df['Eşleşme'].apply(lambda x:'Proje teslim etmedi' if x=='EŞLEŞMEDİ' else 'Proje teslim etti')
df['Eşleşme Yöntemi']=df['Eşleşme'].replace('EŞLEŞMEDİ','—')
for c in ['Grup','Proje Puanı','Harf Notu']:
    df[c]=df[c].apply(lambda v:'—' if pd.isna(v) else v)
df=df[['Öğrenci No','Ad','Soyad','Bölüm','E-posta','Grup','Proje Puanı','Harf Notu','Durum','Eşleşme Yöntemi']]
df=df.sort_values(['Bölüm','Ad','Soyad']).reset_index(drop=True)
df.to_csv(OUT/'student_project_grades.csv',index=False,encoding='utf-8-sig')
sub=df[df['Durum']=='Proje teslim etti']
summ=[['Öğrenci listesi (Attendance)',len(df)],['Proje teslim eden',len(sub)],
      ['Proje teslim etmeyen',len(df)-len(sub)],['--- Harf notu dağılımı ---','']]
for g,c in sub['Harf Notu'].value_counts().sort_index().items(): summ.append([g,int(c)])
summ+=[['--- Bölüm bazında ---','']]
for b,g in df.groupby('Bölüm'):
    summ.append([b,f"{int((g['Durum']=='Proje teslim etti').sum())}/{len(g)} teslim"])
sm=pd.DataFrame(summ,columns=['Özet','Değer'])
with pd.ExcelWriter(OUT/'student_project_grades.xlsx',engine='openpyxl') as w:
    df.to_excel(w,sheet_name='Öğrenci Not Listesi',index=False)
    sm.to_excel(w,sheet_name='Özet',index=False)
    ws=w.sheets['Öğrenci Not Listesi']
    for i,wd in enumerate([13,14,16,44,38,24,12,11,20,17],1): ws.column_dimensions[ws.cell(1,i).column_letter].width=wd
    ws.freeze_panes='A2'
    w.sheets['Özet'].column_dimensions['A'].width=46
    w.sheets['Özet'].column_dimensions['B'].width=22
