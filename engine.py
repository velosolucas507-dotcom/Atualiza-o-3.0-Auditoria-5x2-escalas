import re, unicodedata
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from io import BytesIO
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle

APP_VERSION = "0.3.2"
DAYS = ["segunda-feira", "terca-feira", "quarta-feira", "quinta-feira", "sexta-feira", "sabado", "domingo"]

def norm(value):
    s = unicodedata.normalize("NFKD", str(value or "")).encode("ascii", "ignore").decode("ascii").lower()
    return re.sub(r"\s+", " ", s).strip()

def text(value):
    return str(value).strip() if value is not None else ""

def parse_date_header(value, default_year=2026):
    raw = text(value).replace("\n", " ")
    m = re.search(r"(\d{1,2})/(\d{1,2})(?:/(\d{2,4}))?", raw)
    if not m:
        return None, False
    day, month = int(m.group(1)), int(m.group(2))
    year_raw = m.group(3)
    if year_raw:
        year = int(year_raw)
        if year < 100:
            year += 2000
    else:
        year = default_year if month >= 12 else default_year + 1 if month <= 2 else default_year
    try:
        return date(year, month, day), "fechad" in norm(raw)
    except ValueError:
        return None, False

def parse_minutes(value):
    if value is None:
        return None
    if isinstance(value, (int, float)) and 0 <= value < 1:
        return round(float(value) * 1440)
    raw = text(value).lower().replace("h", ":")
    m = re.fullmatch(r"(\d{1,2}):(\d{2})(?::(\d{2}))?", raw)
    if m:
        h, minute = int(m.group(1)), int(m.group(2))
        if h < 24 and minute < 60:
            return h * 60 + minute
    return None

def is_yellow(cell):
    f = cell.fill
    if not f or not f.fill_type:
        return False
    c = f.fgColor
    return c.type == "rgb" and bool(c.rgb) and c.rgb[-6:].upper() in {"FFFF00", "FFF2CC"}

def kind(value):
    raw = text(value)
    n = norm(raw)
    if not raw: return "VAZIO"
    if "ferias" in n: return "FERIAS"
    if "afastad" in n: return "AFASTADO"
    if n in {"folga", "f"}: return "FOLGA"
    if "fechad0" in n: return "OUTRO"
    if "fechado" in n: return "FECHADO"
    if n in {"trabalhando", "trabalho"}: return "TRABALHO_SEM_HORAS"
    if parse_minutes(value) is not None: return "JORNADA"
    return "OUTRO"

def cell_ref(col, row):
    return f"{get_column_letter(col)}{row}"

def add_issue(issues, severity, row, employee, period, refs, rule, description, recommendation):
    if isinstance(refs, str): refs = [x.strip() for x in refs.split(",") if x.strip()]
    refs = list(dict.fromkeys(refs))
    key = (severity, row, str(period), tuple(refs), rule)
    if any(x["_key"] == key for x in issues): return
    issues.append({"_key": key, "classification": severity, "branch": "", "employee": employee,
                   "row": row, "period": str(period), "cells": ", ".join(refs), "rule": rule,
                   "description": description, "recommendation": recommendation, "status": "Pendente"})

def locate_layout(ws):
    """Find header row and code/name columns without relying on fixed row/column indexes."""
    for r in range(1, min(ws.max_row, 40) + 1):
        code_col = name_col = None
        for c in range(1, ws.max_column + 1):
            h = norm(ws.cell(r, c).value)
            if code_col is None and (h in {"cod", "codigo", "matricula", "matricula do colaborador"} or h.startswith("cod.")):
                code_col = c
            if name_col is None and ("colaborador" in h or h in {"nome", "funcionario", "funcionario / funcao"}):
                name_col = c
        if code_col and name_col:
            return r, code_col, name_col
    return None, None, None

def identify_employees(ws, header_row, code_col, name_col):
    rows = []
    for r in range(header_row + 1, ws.max_row + 1):
        code, name = ws.cell(r, code_col).value, ws.cell(r, name_col).value
        code_text = text(code)
        if code_text and text(name) and (isinstance(code, (int, float)) or re.fullmatch(r"[A-Za-z0-9._/-]+", code_text)):
            if not norm(code_text).startswith("cod") and "semana" not in norm(name) and "colaborador / funcao" not in norm(name):
                rows.append(r)
    return rows

def discover_dates(ws, header_row, employee_rows):
    """Read every date-bearing column; ignore trailing date columns with no schedule data."""
    found = {}
    for col in range(1, ws.max_column + 1):
        dt, closed = parse_date_header(ws.cell(header_row, col).value)
        if dt:
            found[col] = {"date": dt, "closed": closed, "header": text(ws.cell(header_row, col).value)}
    if not found:
        return {}
    active_dates = []
    for col, meta in found.items():
        has_value = any(text(ws.cell(r, col).value) for r in employee_rows)
        if has_value or meta["closed"]:
            active_dates.append(meta["date"])
    if not active_dates:
        return {}
    horizon = max(active_dates)
    return {c: m for c, m in found.items() if m["date"] <= horizon}

def group_weeks(dates, start_date=date(2026, 12, 14)):
    groups = defaultdict(list)
    for col, meta in dates.items():
        dt = meta["date"]
        if dt >= start_date:
            monday = dt - timedelta(days=dt.weekday())
            groups[monday].append(col)
    return [(monday, sorted(cols, key=lambda c: dates[c]["date"])) for monday, cols in sorted(groups.items())]

def week_label(monday):
    sunday = monday + timedelta(days=6)
    return f"{monday.strftime('%d/%m/%Y')} a {sunday.strftime('%d/%m/%Y')}"

def employee_fixed_weekday(ws, row, date_map, weeks):
    marked = []
    for monday, cols in weeks:
        for col in cols:
            c = ws.cell(row, col)
            if is_yellow(c) and kind(c.value) == "FOLGA":
                marked.append((date_map[col]["date"].weekday(), date_map[col]["date"]))
    if not marked:
        return None, []
    # Baseline uses earliest week with a yellow fixed-day mark, then mode across all observed weeks.
    first_week = min(d for _, d in marked)
    first_monday = first_week - timedelta(days=first_week.weekday())
    baseline = [wd for wd, d in marked if d - timedelta(days=d.weekday()) == first_monday]
    if baseline:
        return Counter(baseline).most_common(1)[0][0], marked
    counts = Counter(wd for wd, _ in marked)
    ranked = counts.most_common()
    if len(ranked) > 1 and ranked[0][1] == ranked[1][1]:
        return None, marked
    return ranked[0][0], marked

def extract_branch(ws):
    title = text(ws["A1"].value)
    m = re.search(r"LOJA\s+\d+\s*\(([^)]+)\)", title, re.I)
    return m.group(1).strip() if m else "Nao identificada"

def audit_file(file_bytes, weekly_limit=42, max_consecutive=5, transition_limit=6,
               sunday_hours=6, apprentice_daily=4, extra_closed_dates=None,
               store_model="standard_6h"):
    """store_model: standard_6h or normal_sunday_8h24."""
    normal_sunday = store_model == "normal_sunday_8h24"
    sunday_minutes = 8 * 60 + 24 if normal_sunday else int(sunday_hours * 60)
    compensation_minutes = 8 * 60 + 24 if normal_sunday else 8 * 60 + 48
    compensation_label = "08:24" if normal_sunday else "08:48"
    wb = load_workbook(BytesIO(file_bytes))
    ws = None
    layout = None
    for candidate in wb.worksheets:
        hdr = locate_layout(candidate)
        if hdr[0] is not None:
            ws, layout = candidate, hdr
            break
    if ws is None:
        names = ", ".join(repr(x) for x in wb.sheetnames) or "nenhuma"
        raise ValueError(f"Nao localizei os cabecalhos de codigo e colaborador em nenhuma aba. Abas encontradas: {names}.")
    header_row, code_col, name_col = layout
    employees = identify_employees(ws, header_row, code_col, name_col)
    if not employees:
        raise ValueError("Os cabecalhos foram localizados, mas nao encontrei linhas de colaboradores com codigo e nome.")
    dates = discover_dates(ws, header_row, employees)
    if not dates:
        raise ValueError("Nao encontrei colunas com datas validas na linha dos cabecalhos.")
    # Date span actually populated by the workforce; trailing empty schedule dates are not audited.
    populated = [m["date"] for col, m in dates.items() if any(text(ws.cell(r, col).value) for r in employees)]
    first_date, last_date = min(populated), max(populated)
    dates = {c:m for c,m in dates.items() if first_date <= m["date"] <= last_date}
    weeks = group_weeks(dates)
    branch = extract_branch(ws)
    extra_closed_dates = extra_closed_dates or set()
    issues, correct_checks = [], Counter()
    transition_working_sundays = 0
    vacation_employees = set()
    leave_employees = set()
    date_to_col = {m["date"]: c for c,m in dates.items()}

    for row in employees:
        employee = text(ws.cell(row, name_col).value)
        role_data = " ".join(norm(ws.cell(row, c).value) for c in range(max(1,name_col-0), min(ws.max_column,name_col+3)+1))
        apprentice = "aprendiz" in role_data
        fixed_day, marked_days = employee_fixed_weekday(ws, row, dates, weeks)

        # FERIAS/AFASTADO: excluir somente as datas explicitamente sinalizadas das regras normais.
        # Cada intervalo é registrado como ATENCAO, nunca como ERRO por si só.
        excluded_dates = set()
        leave_marks = []
        # Status também pode estar escrito junto ao nome/função do colaborador.
        non_date_status = []
        for check_col in range(1, ws.max_column + 1):
            if check_col in dates:
                continue
            status_text = norm(ws.cell(row, check_col).value)
            if "ferias" in status_text:
                non_date_status.append("FERIAS")
            if "afastad" in status_text:
                non_date_status.append("AFASTADO")
        whole_row_status = "AFASTADO" if "AFASTADO" in non_date_status else "FERIAS" if "FERIAS" in non_date_status else None
        for col, meta in dates.items():
            status_kind = kind(ws.cell(row, col).value)
            if status_kind in {"FERIAS", "AFASTADO"}:
                excluded_dates.add(meta["date"])
                leave_marks.append((meta["date"], col, status_kind))
                if status_kind == "FERIAS": vacation_employees.add(employee)
                else: leave_employees.add(employee)
        if whole_row_status:
            excluded_dates.update(meta["date"] for meta in dates.values())
            if whole_row_status == "FERIAS": vacation_employees.add(employee)
            else: leave_employees.add(employee)
            leave_marks = [(min(m["date"] for m in dates.values()), min(dates), whole_row_status),
                           (max(m["date"] for m in dates.values()), max(dates), whole_row_status)]
        if leave_marks:
            leave_marks.sort()
            groups = []
            for mark in leave_marks:
                if not groups or (mark[0] - groups[-1][-1][0]).days > 1 or mark[2] != groups[-1][-1][2]:
                    groups.append([mark])
                else:
                    groups[-1].append(mark)
            for group in groups:
                status_name = "férias" if group[0][2] == "FERIAS" else "afastamento"
                refs = [cell_ref(x[1], row) for x in group]
                period = group[0][0].strftime("%d/%m/%Y") if len(group) == 1 else f"{group[0][0].strftime('%d/%m/%Y')} a {group[-1][0].strftime('%d/%m/%Y')}"
                add_issue(issues, "ATENÇÃO", row, employee, period, refs,
                          "Férias / afastamento",
                          f"Colaborador sinalizado como em {status_name}. O intervalo foi excluído das verificações automáticas normais.",
                          "Validar documentação e período. Os dias sinalizados não são contabilizados como folga comum; os demais dias continuam sujeitos à auditoria.")

        # Initial 6x1 transition, when the date exists in the uploaded schedule.
        transition_date = date(2026,12,13)
        if transition_date in date_to_col:
            sunday_col = date_to_col[transition_date]
            sunday_value = kind(ws.cell(row,sunday_col).value)
            if sunday_value in {"TRABALHO_SEM_HORAS","JORNADA"} and transition_date not in excluded_dates:
                transition_working_sundays += 1
                prior_off = [(d,c) for d,c in date_to_col.items() if d < transition_date and d >= transition_date-timedelta(days=7) and kind(ws.cell(row,c).value)=="FOLGA"]
                if prior_off:
                    last_off = max(d for d,_ in prior_off)
                    consecutive = (transition_date-last_off).days
                    if consecutive > transition_limit:
                        add_issue(issues,"ERRO",row,employee,"Transicao 6x1",[cell_ref(sunday_col,row)],"Transicao 6x1",f"{consecutive} dias consecutivos desde a ultima folga.","Revisar a escala anterior e a passagem para o 5x2.")
                    else: correct_checks["Transicao 6x1"] += 1
                else:
                    add_issue(issues,"ATENÇÃO",row,employee,"Transicao 6x1",[cell_ref(sunday_col,row)],"Transicao 6x1","Nao foi localizada folga anterior no trecho disponivel.","Conferir a escala anterior.")

        # Data integrity only inside the observed horizon. Dates beyond last populated date are excluded.
        for col, meta in dates.items():
            dt = meta["date"]
            if dt < date(2026,12,14) or dt in excluded_dates:
                continue
            c = ws.cell(row,col); k = kind(c.value)
            closed = meta["closed"] or dt in extra_closed_dates
            if closed:
                if k in {"JORNADA","TRABALHO_SEM_HORAS"}:
                    add_issue(issues,"ERRO",row,employee,dt.strftime("%d/%m/%Y"),[c.coordinate],"Feriado / loja fechada",f"Consta trabalho ({text(c.value)}) em dia de loja fechada.","Substituir por FECHADO ou justificar formalmente; preservar eventual folga fixa amarela.")
                continue
            if k == "FERIAS": vacation_employees.add(employee)
            if k == "VAZIO":
                add_issue(issues,"ATENÇÃO",row,employee,dt.strftime("%d/%m/%Y"),[c.coordinate],"Preenchimento","Celula vazia dentro do periodo preenchido da escala.","Confirmar se deveria constar jornada, folga, ferias ou outra ocorrencia.")
            elif k == "OUTRO":
                add_issue(issues,"ATENÇÃO",row,employee,dt.strftime("%d/%m/%Y"),[c.coordinate],"Integridade do lancamento",f"Valor nao reconhecido: '{text(c.value)}'.","Padronizar o lancamento. Verificar erros como FECHAD0.")

        # Fixed days and variable days, using calendar weekdays, not fixed column blocks.
        if fixed_day is None and marked_days:
            add_issue(issues,"ATENÇÃO",row,employee,"Ciclo 5x2",[],"Folga fixa","Nao foi possivel determinar um dia fixo unico pela marcacao amarela.","Conferir manualmente o dia da folga fixa.")
        elif fixed_day is not None:
            for monday, cols in weeks:
                for col in cols:
                    c=ws.cell(row,col); dt=dates[col]["date"]
                    if dt in excluded_dates: continue
                    if is_yellow(c) and kind(c.value)=="FOLGA" and dt.weekday()!=fixed_day:
                        add_issue(issues,"ERRO",row,employee,week_label(monday),[c.coordinate],"Folga fixa alterada",f"Folga fixa predominante: {DAYS[fixed_day]}; marcada em {DAYS[dt.weekday()]}.",f"Restabelecer a folga fixa em {DAYS[fixed_day]}; revisar a folga variavel sem alteracao automatica.")
                for col in cols:
                    c=ws.cell(row,col); dt=dates[col]["date"]
                    if dt in excluded_dates: continue
                    if kind(c.value)=="FOLGA" and not is_yellow(c) and dt.weekday()<fixed_day:
                        add_issue(issues,"ATENÇÃO",row,employee,week_label(monday),[c.coordinate],"Folga variavel antes da fixa",f"A folga variavel foi antecipada em relacao a folga fixa ({DAYS[fixed_day]}). A posicao, isoladamente, nao comprova irregularidade; a sequencia completa de dias trabalhados e verificada em regra separada.","Conferir se a antecipacao prejudica o descanso da semana seguinte. Se provocar mais de cinco dias consecutivos, o motor apontara a sequencia como ERRO.")

        # Consecutive working days over the complete observed date sequence.
        cycle=[]
        for col,meta in sorted(dates.items(),key=lambda x:x[1]["date"]):
            dt=meta["date"]
            if dt < date(2026,12,14): continue
            if dt in excluded_dates:
                continue
            k=kind(ws.cell(row,col).value)
            closed=meta["closed"] or dt in extra_closed_dates
            worked=(not closed) and k in {"JORNADA","TRABALHO_SEM_HORAS"}
            cycle.append((dt,col,worked))
        run=[]; previous=None
        for item in cycle:
            if previous and (item[0]-previous).days != 1:
                if len(run)>max_consecutive:
                    add_issue(issues,"ERRO",row,employee,f"{run[0][0].strftime('%d/%m')} a {run[-1][0].strftime('%d/%m/%Y')}",[cell_ref(x[1],row) for x in run],"Mais de 5 dias consecutivos",f"{len(run)} dias consecutivos de trabalho.",f"Ajustar a programacao para nao ultrapassar {max_consecutive} dias consecutivos.")
                run=[]
            if item[2]: run.append(item)
            else:
                if len(run)>max_consecutive:
                    add_issue(issues,"ERRO",row,employee,f"{run[0][0].strftime('%d/%m')} a {run[-1][0].strftime('%d/%m/%Y')}",[cell_ref(x[1],row) for x in run],"Mais de 5 dias consecutivos",f"{len(run)} dias consecutivos de trabalho.",f"Ajustar a programacao para nao ultrapassar {max_consecutive} dias consecutivos.")
                run=[]
            previous=item[0]
        if len(run)>max_consecutive:
            add_issue(issues,"ERRO",row,employee,f"{run[0][0].strftime('%d/%m')} a {run[-1][0].strftime('%d/%m/%Y')}",[cell_ref(x[1],row) for x in run],"Mais de 5 dias consecutivos",f"{len(run)} dias consecutivos de trabalho.",f"Ajustar a programacao para nao ultrapassar {max_consecutive} dias consecutivos.")

        # Weekly totals and Sunday compensation: only complete Monday-Sunday weeks are audited.
        for monday, cols in weeks:
            expected_dates=[monday+timedelta(days=i) for i in range(7)]
            week_col_map={dates[c]["date"]:c for c in cols}
            complete=all(d in week_col_map for d in expected_dates)
            # Se houver férias/afastamento em qualquer dia da semana, não concluir jornada/compensação semanal.
            if not complete or any(d in excluded_dates for d in expected_dates): continue
            total=0
            for dt in expected_dates:
                col=week_col_map[dt]; meta=dates[col]; c=ws.cell(row,col); k=kind(c.value)
                if meta["closed"] or dt in extra_closed_dates: continue
                if k=="JORNADA": total += parse_minutes(c.value) or 0
                elif k=="TRABALHO_SEM_HORAS" and dt.weekday()==6: total += sunday_minutes
                elif k=="TRABALHO_SEM_HORAS":
                    add_issue(issues,"ATENÇÃO",row,employee,dt.strftime("%d/%m/%Y"),[c.coordinate],"Jornada sem duracao","Dia marcado como TRABALHANDO sem duracao informada.","Confirmar a jornada efetiva para calcular a semana.")
            if total > int(weekly_limit*60):
                refs=[cell_ref(week_col_map[d],row) for d in expected_dates if kind(ws.cell(row,week_col_map[d]).value) in {"JORNADA","TRABALHO_SEM_HORAS"}]
                add_issue(issues,"ERRO",row,employee,week_label(monday),refs,"Limite semanal de horas",f"Total calculado: {total/60:.2f} horas; limite: {weekly_limit} horas.",f"Reorganizar a jornada para nao ultrapassar {weekly_limit} horas semanais.")
            else: correct_checks["Limite semanal"] += 1
            if apprentice:
                for dt in expected_dates:
                    col=week_col_map[dt]; mins=parse_minutes(ws.cell(row,col).value)
                    if mins is not None and mins>apprentice_daily*60:
                        add_issue(issues,"ATENÇÃO",row,employee,dt.strftime("%d/%m/%Y"),[cell_ref(col,row)],"Jornada de aprendiz",f"Jornada diaria de {mins/60:.2f}h acima da referencia de {apprentice_daily}h.","Conferir contrato e regra especifica aplicavel ao aprendiz.")
            sunday_dt=monday+timedelta(days=6); sunday_col=week_col_map[sunday_dt]
            sunday_cell=ws.cell(row,sunday_col)
            sunday_kind=kind(sunday_cell.value)
            if sunday_kind in {"TRABALHO_SEM_HORAS", "JORNADA"}:
                closed_cols=[week_col_map[d] for d in expected_dates if dates[week_col_map[d]]["closed"] or d in extra_closed_dates]
                # A folga variável vinculada ao domingo não pode ser lançada em feriado/fechamento.
                # O fechamento não substitui a folga: exigir FOLGA explícita em dia aberto, distinta da fixa amarela.
                prior_dates=[sunday_dt-timedelta(days=i) for i in range(1,7)]
                prior_cols=[date_to_col[d] for d in prior_dates if d in date_to_col and d not in excluded_dates]
                variable_offs=[c for c in prior_cols if kind(ws.cell(row,c).value)=="FOLGA" and not is_yellow(ws.cell(row,c))]
                invalid_closed_offs=[c for c in variable_offs if dates[c]["closed"] or dates[c]["date"] in extra_closed_dates]
                valid_variable_offs=[c for c in variable_offs if c not in invalid_closed_offs]
                if invalid_closed_offs:
                    add_issue(issues,"ERRO",row,employee,f"Semana anterior ao domingo {sunday_dt.strftime('%d/%m/%Y')}",[cell_ref(c,row) for c in invalid_closed_offs],"Folga variável em feriado/fechamento","A folga variável foi marcada em dia de feriado ou loja fechada. O fechamento não substitui a folga variável.","Transferir a marcação FOLGA para um dia aberto permitido, preservando a folga fixa e a sequência de descanso.")
                if not variable_offs and not normal_sunday:
                    add_issue(issues,"ERRO",row,employee,f"Semana anterior ao domingo {sunday_dt.strftime('%d/%m/%Y')}",[cell_ref(sunday_col,row)],"Folga variável antecipada - domingo padrão","Não foi localizada FOLGA variável explícita em dia aberto na semana anterior ao domingo trabalhado.","Registrar a folga variável como FOLGA em dia de funcionamento, sem utilizar o feriado/fechamento como substituto.")
                fixed_holiday=fixed_day is not None and any(dates[c]["date"].weekday()==fixed_day for c in closed_cols)
                expected_comp_days=4 if (not closed_cols or fixed_holiday) else 3
                got_comp_days=sum(1 for d in expected_dates if d != sunday_dt and parse_minutes(ws.cell(row,week_col_map[d]).value)==compensation_minutes)
                # Nas lojas de domingo normal, a jornada de domingo deve estar explicitamente registrada como 08:24.
                if normal_sunday and parse_minutes(sunday_cell.value) != sunday_minutes:
                    severity="ERRO" if sunday_kind=="JORNADA" else "ATENÇÃO"
                    add_issue(issues,severity,row,employee,f"Domingo {sunday_dt.strftime('%d/%m/%Y')}",[cell_ref(sunday_col,row)],"Jornada do domingo - loja normal",f"A loja foi configurada para domingo normal (08:24), mas a célula contém '{text(sunday_cell.value)}'.", "Registrar 08:24 no domingo trabalhado ou confirmar a duração efetiva antes de concluir a auditoria.")
                if got_comp_days < expected_comp_days:
                    add_issue(issues,"ERRO",row,employee,f"Domingo {sunday_dt.strftime('%d/%m/%Y')}",[cell_ref(sunday_col,row)],"Compensacao do domingo",f"Foram identificadas {got_comp_days} jornadas de {compensation_label}; referencia necessaria: {expected_comp_days}.",f"Conferir a composicao de compensacao: {expected_comp_days} x {compensation_label} + domingo de {compensation_label}.")
                else:
                    correct_checks["Compensacao dominical"] += 1
                # A folga antecipada deve estar escrita como FOLGA, separada da folga fixa amarela,
                # nos seis dias anteriores ao domingo de referência.
                if normal_sunday:
                    anticipatory=valid_variable_offs
                    if not anticipatory and not invalid_closed_offs:
                        add_issue(issues,"ERRO",row,employee,f"Semana anterior ao domingo {sunday_dt.strftime('%d/%m/%Y')}",[cell_ref(sunday_col,row)],"Folga antecipada - loja normal","Não foi localizada uma marcação explícita FOLGA, distinta da folga fixa amarela, nos seis dias anteriores ao domingo trabalhado.","Conceder e registrar a folga antecipada como FOLGA na semana anterior ao domingo correspondente; não substituir a folga fixa.")
                    else:
                        correct_checks["Folga antecipada dominical"] += 1

    # Workbook output: original worksheet remains intact except highlights/comments on flagged cells.
    audit_name="AUDITORIA - CORRECOES"
    if audit_name in wb.sheetnames: del wb[audit_name]
    audit=wb.create_sheet(audit_name); audit.sheet_view.showGridLines=False
    audit.merge_cells("A1:J1"); audit["A1"]=f"AUDITORIA DA ESCALA 5X2 - {branch.upper()}"
    audit["A1"].font=Font(bold=True,color="FFFFFF",size=16); audit["A1"].fill=PatternFill("solid",fgColor="17365D")
    audit.merge_cells("A2:J2"); audit["A2"]=f"Colaboradores: {len(employees)} | Periodo efetivamente preenchido: {first_date.strftime('%d/%m/%Y')} a {last_date.strftime('%d/%m/%Y')} | Auditor 5x2 v{APP_VERSION}"
    audit["A2"].font=Font(italic=True,color="666666")
    audit["A4"]="RESUMO DA AUDITORIA"; audit["A4"].font=Font(bold=True,color="FFFFFF"); audit["A4"].fill=PatternFill("solid",fgColor="2563EB")
    counts=Counter(x["classification"] for x in issues)
    summary=[("Colaboradores analisados",len(employees),"CORRETO"),("Periodo analisado",f"{first_date.strftime('%d/%m/%Y')} a {last_date.strftime('%d/%m/%Y')}","CORRETO"),("Folga fixa alterada",sum(x["rule"]=="Folga fixa alterada" for x in issues),"ERRO"),("Mais de 5 dias consecutivos",sum(x["rule"]=="Mais de 5 dias consecutivos" for x in issues),"ERRO"),("Limite semanal excedido",sum(x["rule"]=="Limite semanal de horas" for x in issues),"ERRO"),("Folga variavel antes da fixa",sum(x["rule"]=="Folga variavel antes da fixa" for x in issues),"ERRO"),("Compensacao dominical",sum(x["rule"]=="Compensacao do domingo" for x in issues),"ERRO"),("Jornada em dia fechado",sum(x["rule"]=="Feriado / loja fechada" for x in issues),"ERRO"),("Celulas vazias / integridade",sum(x["rule"] in {"Preenchimento","Integridade do lancamento"} for x in issues),"ATENÇÃO"),("Ferias / afastamentos",sum(x["rule"]=="Férias / afastamento" for x in issues),"ATENÇÃO"),("Total de erros",counts["ERRO"],"ERRO"),("Total de atencoes",counts["ATENÇÃO"],"ATENÇÃO")]
    for r,(label,value,status) in enumerate(summary,5):
        audit.cell(r,1,label); audit.cell(r,2,value); audit.cell(r,3,status)
        audit.cell(r,3).font=Font(bold=True); audit.cell(r,3).fill=PatternFill("solid",fgColor={"ERRO":"FEE2E2","ATENÇÃO":"FEF3C7","CORRETO":"DCFCE7"}[status])
    detail=18; audit.merge_cells(start_row=detail-1,start_column=1,end_row=detail-1,end_column=10)
    audit.cell(detail-1,1,"DETALHAMENTO DOS PONTOS DE AUDITORIA").font=Font(bold=True,color="FFFFFF"); audit.cell(detail-1,1).fill=PatternFill("solid",fgColor="2563EB")
    headers=["Classificacao","Filial","Colaborador","Linha original","Periodo / data","Celula(s)","Regra","Descricao do problema","Correcao recomendada","Situacao"]
    for col,h in enumerate(headers,1):
        c=audit.cell(detail,col,h); c.font=Font(bold=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor="334155"); c.alignment=Alignment(wrap_text=True)
    for idx,x in enumerate(sorted(issues,key=lambda z:(z["row"],z["period"],z["rule"])),detail+1):
        vals=[x["classification"],branch,x["employee"],x["row"],x["period"],x["cells"],x["rule"],x["description"],x["recommendation"],x["status"]]
        for col,v in enumerate(vals,1): audit.cell(idx,col,v).alignment=Alignment(wrap_text=True,vertical="top")
        audit.cell(idx,1).fill=PatternFill("solid",fgColor="FEE2E2" if x["classification"]=="ERRO" else "FEF3C7")
        for ref in re.findall(r"[A-Z]{1,3}\d+",x["cells"]):
            target=ws[ref]; target.fill=PatternFill("solid",fgColor="FCA5A5" if x["classification"]=="ERRO" else "FDE68A")
            target.comment=Comment(f"{x['classification']} - {x['rule']}\n{x['description']}\nSugestao: {x['recommendation']}","Auditor 5x2")
    for col,width in enumerate([16,20,30,14,24,22,30,58,62,18],1): audit.column_dimensions[get_column_letter(col)].width=width
    audit.freeze_panes=f"A{detail+1}"; audit.auto_filter.ref=f"A{detail}:J{max(detail,detail+len(issues))}"
    out=BytesIO(); wb.save(out)
    return out.getvalue(),issues,{"employees":len(employees),"branch":branch,"transition_sundays":transition_working_sundays,"vacation_employees":sorted(vacation_employees),"leave_employees":sorted(leave_employees),"correct_checks":dict(correct_checks),"first_date":first_date,"last_date":last_date,"sheet":ws.title,"header_row":header_row,"date_columns":len(dates),"store_model":store_model,"sunday_hours_applied":sunday_minutes/60}

def make_pdf_report(issues,meta,source_name):
    buffer=BytesIO(); doc=SimpleDocTemplate(buffer,pagesize=landscape(A4),rightMargin=12*mm,leftMargin=12*mm,topMargin=12*mm,bottomMargin=12*mm)
    styles=getSampleStyleSheet(); styles.add(ParagraphStyle(name="SmallCell",parent=styles["BodyText"],fontSize=7,leading=8))
    story=[Paragraph("AUDITOR 5x2 - RELATORIO DE AUDITORIA",styles["Title"]),Paragraph(f"Arquivo: {source_name} | Filial: {meta['branch']} | Colaboradores: {meta['employees']} | Periodo: {meta['first_date'].strftime('%d/%m/%Y')} a {meta['last_date'].strftime('%d/%m/%Y')} | Modelo dominical: {meta.get('store_model', 'standard_6h')}",styles["Normal"]),Spacer(1,5*mm)]
    counts=Counter(x["classification"] for x in issues)
    story.append(Paragraph(f"Resultado: {counts['ERRO']} erros e {counts['ATENÇÃO']} pontos de atencao.",styles["Heading2"]))
    story.append(Paragraph("A planilha original foi preservada. Recomendacoes nao alteram automaticamente jornadas ou folgas. Validar regras conforme contrato e instrumentos coletivos.",styles["BodyText"]))
    data=[["Classificacao","Colaborador","Linha","Periodo","Celulas","Regra","Achado","Correcao recomendada"]]
    for x in issues: data.append([x["classification"],x["employee"],str(x["row"]),x["period"],x["cells"],x["rule"],x["description"],x["recommendation"]])
    wrapped=[[Paragraph(str(v),styles["SmallCell"]) for v in row] for row in data]
    table=Table(wrapped,repeatRows=1,colWidths=[22*mm,34*mm,12*mm,25*mm,25*mm,34*mm,55*mm,65*mm])
    table.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#17365D")),("TEXTCOLOR",(0,0),(-1,0),colors.white),("GRID",(0,0),(-1,-1),0.3,colors.HexColor("#CBD5E1")),("VALIGN",(0,0),(-1,-1),"TOP")]))
    for i,x in enumerate(issues,1): table.setStyle(TableStyle([("BACKGROUND",(0,i),(0,i),colors.HexColor("#FEE2E2" if x["classification"]=="ERRO" else "#FEF3C7"))]))
    story.append(table); doc.build(story); return buffer.getvalue()

def counts_by_rule(issues,rule):
    return sum(1 for x in issues if x["rule"]==rule)
