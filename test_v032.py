from io import BytesIO
from datetime import date, timedelta
from openpyxl import Workbook
from openpyxl.styles import PatternFill
from engine import audit_file


def make_book(values, yellow_cols=(), closed_cols=(), name='COLABORADOR TESTE'):
    wb=Workbook(); ws=wb.active; ws.title='Escala teste'
    ws['A1']='ESCALA 5X2 - LOJA TESTE'
    ws['A4']='COD.'; ws['B4']='COLABORADOR / FUNÇÃO'
    start=date(2026,12,21)
    for i in range(7):
        d=start+timedelta(days=i)
        head=f'{d.strftime("%A").upper()} {d.strftime("%d/%m/%Y")}'
        if i in closed_cols: head += ' FECHADO'
        ws.cell(4,3+i,head)
        ws.cell(5,3+i,values[i])
        if i in yellow_cols: ws.cell(5,3+i).fill=PatternFill('solid',fgColor='FFFF00')
    ws['A5']=1001; ws['B5']=name
    b=BytesIO(); wb.save(b); return b.getvalue()

# Regra modelo padrão: sexta fechada não pode ser considerada folga variável; sábado deve ter FOLGA.
values=['08:48','08:48','08:48','FOLGA','FOLGA','08:48','TRABALHANDO']
b=make_book(values,yellow_cols=(3,),closed_cols=(4,))
_,issues,meta=audit_file(b,store_model='standard_6h')
assert any(x['rule']=='Folga variável em feriado/fechamento' and 'G5' in x['cells'] for x in issues), [(x['rule'],x['cells']) for x in issues]

# Regra correta: folga fixa quinta, fechamento sexta, folga variável sábado, domingo trabalhado.
values=['08:48','08:48','08:48','FOLGA','FECHADO','FOLGA','TRABALHANDO']
b=make_book(values,yellow_cols=(3,),closed_cols=(4,))
_,issues,_=audit_file(b,store_model='standard_6h')
assert not any(x['rule']=='Folga variável em feriado/fechamento' for x in issues)
assert not any(x['rule']=='Folga variável antecipada - domingo padrão' for x in issues)

# Status FERIAS/AFASTADO gera ATENCAO e a data é excluída da contagem normal.
values=['08:48','FÉRIAS','08:48','FOLGA','FECHADO','FOLGA','TRABALHANDO']
b=make_book(values,yellow_cols=(3,),closed_cols=(4,))
_,issues,_=audit_file(b,store_model='standard_6h')
assert any(x['rule']=='Férias / afastamento' and x['classification']=='ATENÇÃO' for x in issues)
assert not any(x['rule']=='Preenchimento' and 'D5' in x['cells'] for x in issues)

# Status AFASTADO na identificação exclui o colaborador inteiro e gera apenas ATENCAO para o status.
b=make_book(['48:00','48:00','48:00','48:00','48:00','48:00','48:00'],name='COLABORADOR AFASTADO')
_,issues,_=audit_file(b,store_model='standard_6h')
assert any(x['rule']=='Férias / afastamento' and x['classification']=='ATENÇÃO' for x in issues)
assert not any(x['classification']=='ERRO' for x in issues), [(x['rule'],x['description']) for x in issues]
print('OK: folga variável em fechamento, folga válida no sábado, férias por data e afastamento no cadastro.')
