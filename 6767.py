import sys
from pathlib import Path
import math
import pandas as pd

src = Path(sys.argv[1] if len(sys.argv)>1 else '2024_us (1).csv')
sector, form = 'INDUSTRY SECTOR', 'FORM TYPE'
keys = ['YEAR','COUNTRY','ST','COUNTY','CITY',sector,'TRIFD']
doc, unit = 'DOC_CTRL_NUM', 'UNIT OF MEASURE'
mass = ['5.1 - FUGITIVE AIR','5.2 - STACK AIR','TOTAL RELEASES']
fields = [k for k in keys if k!='COUNTRY']+[doc,form,unit]+mass
d = pd.read_csv(src, dtype=str, keep_default_na=False,
                usecols=lambda s: s.split('. ',1)[-1] in fields)
d.columns = [s.split('. ',1)[-1] for s in d]
for c in fields:
    d[c] = d[c].str.strip()
assert not d.eq('').any().any() and d[doc].is_unique
assert set(d.YEAR)=={'2024'} and set(d[form])=={'R','A'}
d['YEAR'] = d.YEAR.astype(int)
d['COUNTRY'] = 'US' 
factor = d[unit].map({'Pounds':0.00045359237, 'Grams':1e-6})
assert factor.notna().all()
for c,out in zip(mass,['FUG','STACK','TOTAL']):
    d[out] = (pd.to_numeric(d[c])*factor).where(d[form]=='R')
d['AIR'] = d.FUG + d.STACK
assert d.loc[d[form]=='R','AIR'].ge(0).all()

def summary(group):
    # Столбцы A и R содержат число записей каждого типа.
    p = d.pivot_table(index=group, columns=form, values=doc,
                      aggfunc='count', fill_value=0)
    p['Записей'] = p.A + p.R
    g = d.groupby(group)
    if 'TRIFD' not in group:
        p['Объектов'] = g.TRIFD.nunique()
    p[['5.1, т','5.2, т','Воздух, т','Всего TRI, т']] = (
        g[['FUG','STACK','AIR','TOTAL']].sum(min_count=1))
    assert p['Записей'].sum()==len(d)
    for k in ['A','R']:
        assert p[k].sum()==d[form].eq(k).sum()
    assert math.isclose(p['Воздух, т'].sum(), d.AIR.sum())
    return p.sort_values('Воздух, т',ascending=False).reset_index()

base = ['YEAR','COUNTRY']
tables = {
    'Отрасли': summary(base+[sector]),
    'Города': summary(base+['ST','CITY']),
    'Округа': summary(base+['ST','COUNTY']),
    'Объекты': summary(base+['ST','COUNTY','CITY','TRIFD']),
    'Сводная': summary(keys),
    'Итог': summary(base)}
print(tables['Итог'].to_string(index=False))
print('TRIFD с несколькими отраслями:',
      d.groupby('TRIFD')[sector].nunique().gt(1).sum())
print('Типы форм на объекте:')
print(d.groupby('TRIFD')[form].unique().map(
    lambda a: ''.join(sorted(a))).value_counts())

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter as letter
book = Workbook()
book.remove(book.active)
for name,t in tables.items():
    s = book.create_sheet(name)
    s.sheet_view.showGridLines = False
    s.column_dimensions['A'].width = 2.8
    s['B2'] = 'TRI 2024. Выбросы в воздух и общая масса по формам R'
    s['B3'] = name
    s['B5'] = ('Источник — '+src.name+
        '. COUNTRY обозначает охват файла США. A и R — число записей. '
        'Пустая масса означает отсутствие R.')
    s['B6'] = 'Суммы рассчитаны в Python. Для обновления повторно запустите analysis_tri.py.'
    for i in [2,3,5,6]:
        s.cell(i,2).font = Font(name='Helvetica Neue',size=14 if i==2 else 10,
                                bold=i==2,color='233B50')
    s.row_dimensions[2].height = 23
    s.freeze_panes = 'D8' if name!='Итог' else None
    end = letter(len(t.columns)+1)
    s.auto_filter.ref = f'B7:{end}{7+len(t)}'
    s.print_title_rows = '1:7'
    s.sheet_properties.pageSetUpPr.fitToPage = True
    s.page_setup.orientation = 'landscape'
    s.page_setup.fitToWidth, s.page_setup.fitToHeight = 1,0
    for side in ['top','bottom','left','right']:
        setattr(s.page_margins,side,0.25)
    for j,c in enumerate(t.columns,2):
        width = max(len(c)+7,14)
        if c in keys:
            width = max(width, t[c].astype(str).str.len().max()*1.35+4)
        s.column_dimensions[letter(j)].width = max(width,21 if ', т' in c else 0)

        s.cell(2,j).border=Border(bottom=Side(style='thin',color='9CB7C7'))
        h = s.cell(7,j,c)
        h.font = Font(name='Helvetica Neue',size=10,bold=True,color='233B50')
        h.fill = PatternFill('solid',fgColor='E0EBF1')
        h.alignment = Alignment(horizontal='center',vertical='center')
    plain = Font(name='Helvetica Neue',size=10)
    shade = PatternFill('solid',fgColor='F2F6F9')
    for i,row in enumerate(t.itertuples(index=False,name=None),8):
        s.row_dimensions[i].height=14
        for j,v in enumerate(row,2):
            cell=s.cell(i,j,None if pd.isna(v) else v)
            cell.font=plain
            if i%2: cell.fill=shade
            if isinstance(v,float):
                cell.number_format='[>=1]#,##0.000;[>0]0.000E+00;0'
            elif isinstance(v,int) and j!=2:
                cell.number_format='#,##0'
book.calculation.calcMode='autoNoTable'
book.calculation.iterate=True
book.calculation.iterateCount=100
book.calculation.iterateDelta=0.001
book.save('TRI_2024.xlsx')


air = 'Воздух, т'
objects = tables['Объекты'][air].dropna()
print('Медиана и среднее, т:', objects.median(), objects.mean())
for n in [1, 10, 100]:
    share = objects.nlargest(n).sum()/objects.sum()
    print('Первые', n, 'объектов:', f'{share:.2%}')
sectors = tables['Отрасли']
top = sectors.nlargest(5, 'Записей')[sector]
print('Общие отрасли двух пятёрок:', set(top) & set(sectors[sector][:5]))
print('Число объектов R по отраслям:')
print(d[d[form]=='R'].groupby(sector).TRIFD.nunique())
print('Масса по единицам:', d.groupby(unit).AIR.sum())