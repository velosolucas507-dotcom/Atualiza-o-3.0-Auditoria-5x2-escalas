from io import BytesIO
from datetime import date, timedelta
from openpyxl import Workbook
from openpyxl.styles import PatternFill
from engine import audit_file

wb=Workbook(); ws=wb.active; ws.title='Escala de teste'
ws['A1']='ESCALA 5X2 - LOJA TESTE'
ws['A4']='COD.'; ws['B4']='COLABORADOR / FUNÇÃO'
start=date(2026,12,14)
for i in range(7):
    d=start+timedelta(days=i)
    ws.cell(4,3+i,f'{d.strftime("%A").upper()} {d.strftime("%d/%m/%Y")}')
ws['A5']=1001; ws['B5']='FUNCIONARIO TESTE'
vals=['08:24','FOLGA','08:24','08:24','08:24','FOLGA','08:24']
for i,v in enumerate(vals,3): ws.cell(5,i,v)
ws['H5'].fill=PatternFill('solid',fgColor='FFFF00')
b=BytesIO(); wb.save(b)
_, issues, meta=audit_file(b.getvalue(),store_model='normal_sunday_8h24')
rules=[x['rule'] for x in issues]
assert meta['sunday_hours_applied']==8.4
assert 'Folga antecipada - loja normal' not in rules, rules
assert 'Limite semanal de horas' not in rules, rules
assert 'Jornada do domingo - loja normal' not in rules, rules
print('OK | Modelo especial: domingo 08:24, quatro jornadas 08:24, folga antecipada e total semanal de 42h reconhecidos.')
