"""
Gera uma planilha de controle de FGTS fictícia, no mesmo layout esperado pelo
script, com duas duplicidades propositais para teste:

  - Carlos Eduardo Ramos: jan/2026 lançado duas vezes na aba "FGTS 2026"
  - Beatriz Almeida Costa: dez/2025 lançado na aba "FGTS 2025" e de novo na "FGTS 2026"

Uso:  python exemplos/gerar_planilha_exemplo.py
      (cria exemplos/controle_fgts_exemplo.xlsx — copie para a pasta entrada/ para testar)
"""
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

CABECALHO = ["FUNCIONÁRIO", "ADMISSÃO", "FGTS", "VALOR DEVIDO", "DATA DE RECOLHIMENTO"]
MESES = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"]


def bloco(ws, nome, admissao, ano, valor, meses_pagos, extras=(), competencia_como_data=False):
    ws.append(CABECALHO)
    for c in ws[ws.max_row]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="808080")
    for i in range(12):
        comp = datetime(ano, i + 1, 1) if competencia_como_data else f"{MESES[i]}/{str(ano)[2:]}"
        if i < meses_pagos:
            pagamento = datetime(ano, i + 2, 7) if i < 11 else datetime(ano + 1, 1, 7)
            ws.append([nome, admissao if i == 0 else None, comp, valor, pagamento])
        else:
            ws.append([nome, None, comp, None, None])
        if competencia_como_data:
            ws.cell(ws.max_row, 3).number_format = "mmm/yy"
    for linha in extras:
        ws.append(linha)
    ws.append([])
    ws.append([])


def main():
    wb = Workbook()
    ws = wb.active
    ws.title = "FGTS 2025"
    bloco(ws, "Ana Paula Ferreira", datetime(2019, 3, 1), 2025, 179.43, 12, competencia_como_data=True)
    bloco(ws, "Beatriz Almeida Costa", datetime(2021, 5, 10), 2025, 670.99, 12, competencia_como_data=True)

    ws = wb.create_sheet("FGTS 2026")
    bloco(ws, "Ana Paula Ferreira", None, 2026, 179.43, 2)
    bloco(ws, "Carlos Eduardo Ramos", datetime(2025, 8, 4), 2026, 211.09, 1,
          extras=[["Carlos Eduardo Ramos", None, "jan/26", 211.09, datetime(2026, 2, 20)]])
    bloco(ws, "Beatriz Almeida Costa", None, 2026, 670.99, 1,
          extras=[["Beatriz Almeida Costa", None, "dez/25", 670.99, datetime(2026, 1, 15)]])

    for planilha in wb.worksheets:
        planilha.column_dimensions["A"].width = 32
        for col in "BCDE":
            planilha.column_dimensions[col].width = 22
        for linha in planilha.iter_rows(min_row=1):
            linha[3].number_format = 'R$ #,##0.00'
            linha[1].number_format = linha[4].number_format = "dd/mm/yyyy"

    destino = Path(__file__).resolve().parent / "controle_fgts_exemplo.xlsx"
    wb.save(destino)
    print(f"Planilha de exemplo criada: {destino}")


if __name__ == "__main__":
    main()
