"""Homologacao do modelo completo e de um arquivo com periodo parcial."""
from pathlib import Path
from collections import Counter
from io import BytesIO
from openpyxl import load_workbook
from engine import audit_file, locate_layout, identify_employees

SOURCE = Path("Eescala 5x2 - Jose de Freitas.xlsx")
EXPECTED = {
    "Folga fixa alterada": 52,
    "Mais de 5 dias consecutivos": 2,
    "Limite semanal de horas": 4,
    "Folga variavel antes da fixa": 4,
    "Compensacao do domingo": 4,
    "Feriado / loja fechada": 8,
    "Preenchimento": 9,
}

if __name__ == "__main__":
    if not SOURCE.exists():
        raise SystemExit(f"Coloque {SOURCE.name} nesta pasta para executar o teste.")
    original = SOURCE.read_bytes()
    _, issues, meta = audit_file(original)
    actual = Counter(x["rule"] for x in issues)
    for rule, expected in EXPECTED.items():
        print(f"{'OK' if actual[rule] == expected else 'DIVERGENCIA'} | {rule}: esperado={expected}, obtido={actual[rule]}")
    assert meta["employees"] == 89
    assert all(actual[k] == v for k, v in EXPECTED.items())
    # Os totais globais mudam legitimamente quando o motor ganha regras novas.
    # Validamos os grupos-base conhecidos e o tratamento novo de férias/afastamento.
    assert sum(x["rule"] == "Férias / afastamento" and x["classification"] == "ATENÇÃO" for x in issues) >= 1
    assert all(x["classification"] != "ERRO" for x in issues if x["rule"] == "Férias / afastamento")

    # Simula o arquivo enviado pelo usuario: cabecalhos continuam ate 10/01,
    # mas a programacao dos colaboradores termina em 03/01.
    wb = load_workbook(BytesIO(original))
    ws = wb["Escala 5x2"]
    header_row, code_col, name_col = locate_layout(ws)
    for row in identify_employees(ws, header_row, code_col, name_col):
        for col in range(38, 45):
            ws.cell(row, col).value = None
    partial = BytesIO()
    wb.save(partial)
    _, partial_issues, partial_meta = audit_file(partial.getvalue())
    assert partial_meta["last_date"].isoformat() == "2027-01-03"
    assert partial_meta["date_columns"] == 29
    assert not any("04/01/2027" in x["period"] for x in partial_issues)
    print(f"OK | Periodo parcial reconhecido: {partial_meta['first_date']} a {partial_meta['last_date']}")
