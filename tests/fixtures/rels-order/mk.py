# RELS-ORDER fixtures. usage: python mk.py <out dir> <3|2>   (3 = openpyxl 3.1.5, 2 = openpyxl 2.4.11 on PYTHONPATH)
# openpyxl writes <Relationship Type= Target= Id=> (Target before Id); Excel writes Id first.
import sys, os, datetime
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo
out, v = sys.argv[1], sys.argv[2]
assert openpyxl.__version__.startswith(v + '.'), openpyxl.__version__
def fix(wb):
    wb.properties.creator = '見本'; wb.properties.created = wb.properties.modified = datetime.datetime(2026, 1, 1)
    return wb
def base():
    wb = fix(openpyxl.Workbook()); a = wb.active; a.title = 'A'
    for r in (('name', 'kin'), ('a', 1), ('b', 2)): a.append(r)
    a['B4'] = '=SUM(B2:B3)'; a['B2'].number_format = '0.00'
    a['A1'].font = Font(bold=True); a['A1'].fill = PatternFill('solid', fgColor='FFFFFF00')
    b = wb.create_sheet('B'); b['A1'] = 5
    return wb
if v == '3':
    base().save(os.path.join(out, 'op3.xlsx'))
    wb = fix(openpyxl.Workbook()); a = wb.active; a.title = 'A'
    a['A1'] = 'top'; a['E1'] = 1
    for r in (('name', 'kin'), ('a', 1), ('b', 2), ('c', 3)): a.append(r)
    a['E2'] = '=SUM(Uri[kin])'
    t = Table(displayName='Uri', ref='A2:B5'); t.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True); a.add_table(t)
    wb.save(os.path.join(out, 'op3-hyou.xlsx'))
    # the same table with a totals row
    wb = fix(openpyxl.Workbook()); a = wb.active; a.title = 'A'
    a['A1'] = 'top'; a['E1'] = 1
    for r in (('name', 'kin'), ('a', 1), ('b', 2), ('c', 3), ('kei', '=SUBTOTAL(109,Uri[kin])')): a.append(r)
    t = Table(displayName='Uri', ref='A2:B6', totalsRowCount=1); t._initialise_columns(); t.autoFilter.ref = 'A2:B5'
    for c, n in zip(t.tableColumns, ('name', 'kin')): c.name = n
    t.tableColumns[0].totalsRowLabel = 'kei'; t.tableColumns[1].totalsRowFunction = 'sum'; a.add_table(t)
    wb.save(os.path.join(out, 'op3-shukei.xlsx'))
    here = os.path.dirname(os.path.abspath(__file__))
    wb = fix(openpyxl.load_workbook(os.path.join(here, '..', 'zero-height-gap-2026-11-08.xlsx'))); wb.save(os.path.join(out, 'op3-zero-height.xlsx'))
    wb = fix(openpyxl.load_workbook(os.path.join(here, '..', 'kazari-hiraku3.xlsx'))); wb.save(os.path.join(out, 'op3-kazari.xlsx'))
else:
    base().save(os.path.join(out, 'op2.xlsx'))
