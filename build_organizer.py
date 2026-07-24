"""
build_organizer.py

Gera um "organizador de aditivo" com 5 abas (Dashboard, Alterações,
Pranchas, Quantitativos, Checklist Final) a partir de um CSV de entrada.

Nenhum dado de projeto fica no código-fonte — vem do CSV e dos
parâmetros de linha de comando. Não versione o CSV real do seu
projeto num repositório público; use o items_example.csv como
referência de formato.

Uso:
    python build_organizer.py alteracoes.csv saida.xlsx --titulo "NOME DO PROJETO"

CSV de entrada (cabeçalho obrigatório, nesta ordem):
    prancha,rev_de,rev_para,categoria,trecho,descricao
"""

import argparse
import csv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import DataBarRule, FormulaRule

# ---------- Paleta de cores (edite aqui para trocar a identidade visual) ----------
COLOR_ACCENT_1 = "00C4CC"   # seções / destaque principal
COLOR_ACCENT_2 = "7DADFF"   # sub-cabeçalhos
COLOR_DARK = "20213D"       # cabeçalhos de tabela / texto
COLOR_BAND = "CBCBCB"       # faixa zebrada
COLOR_BAND_LIGHT = "E8E8E8"
COLOR_INPUT = "FFF9DB"      # células de preenchimento manual
WHITE = "FFFFFF"

FONT_HEADER = Font(name="Arial", bold=True, color=WHITE, size=11)
FONT_SECTION = Font(name="Arial", bold=True, color=WHITE, size=12)
FONT_SUB = Font(name="Arial", bold=True, color=COLOR_DARK, size=10)
FONT_BODY = Font(name="Arial", size=10, color=COLOR_DARK)
FONT_TITLE = Font(name="Arial", bold=True, color=COLOR_DARK, size=16)
FONT_BIG_NUM = Font(name="Arial", bold=True, color=COLOR_DARK, size=20)

FILL_HEADER = PatternFill(start_color=COLOR_DARK, end_color=COLOR_DARK, fill_type="solid")
FILL_SECTION = PatternFill(start_color=COLOR_ACCENT_1, end_color=COLOR_ACCENT_1, fill_type="solid")
FILL_SUB = PatternFill(start_color=COLOR_ACCENT_2, end_color=COLOR_ACCENT_2, fill_type="solid")
FILL_BAND = PatternFill(start_color=COLOR_BAND, end_color=COLOR_BAND, fill_type="solid")
FILL_BAND_LIGHT = PatternFill(start_color=COLOR_BAND_LIGHT, end_color=COLOR_BAND_LIGHT, fill_type="solid")
FILL_INPUT = PatternFill(start_color=COLOR_INPUT, end_color=COLOR_INPUT, fill_type="solid")

thin = Side(style="thin", color="AFAFAF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center")

STATUS_ALTERACAO = ["Não iniciado", "Em andamento", "Aguardando quantitativo", "Concluído"]
CHECK_OPTS = ["☐", "☑"]

CHECKLIST_ITEMS = [
    "Desenho concluído",
    "Circuitos revisados",
    "Quadros revisados",
    "Alimentadores revisados",
    "Infraestrutura revisada",
    "Quantitativo atualizado",
    "Memorial atualizado",
    "Revisão emitida",
]


def load_alteracoes(csv_path):
    with open(csv_path, newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        required = {"prancha", "rev_de", "rev_para", "categoria", "trecho", "descricao"}
        missing = required - set(reader.fieldnames or [])
        if missing:
            raise ValueError(f"Colunas faltando no CSV: {sorted(missing)}")
        rows = []
        for r in reader:
            rows.append((r["prancha"], r["rev_de"], r["rev_para"], r["categoria"], r["trecho"], r["descricao"]))
        return rows


def style_header_row(ws, row, ncols, fill=FILL_HEADER, font=FONT_HEADER):
    for col in range(1, ncols + 1):
        c = ws.cell(row=row, column=col)
        c.fill = fill
        c.font = font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER


def band_row(ws, row, ncols, idx):
    fill = FILL_BAND_LIGHT if idx % 2 == 0 else None
    for col in range(1, ncols + 1):
        c = ws.cell(row=row, column=col)
        if fill:
            c.fill = fill
        c.border = BORDER
        if not c.font or c.font.name != "Arial":
            c.font = FONT_BODY


def build(alteracoes, titulo):
    seen = {}
    for prancha, rev_de, rev_para, categoria, _, _ in alteracoes:
        seen[prancha] = (categoria, rev_de, rev_para)
    pranchas = [(p, cat, rd, rp) for p, (cat, rd, rp) in seen.items()]

    wb = Workbook()

    # ---------------- Alterações ----------------
    ws_alt = wb.active
    ws_alt.title = "Alterações"
    alt_headers = ["Prancha", "Rev. De", "Rev. Para", "Categoria", "Trecho nº",
                   "Descrição / Justificativa", "Status", "Responsável", "Chave"]
    for col, h in enumerate(alt_headers, start=1):
        ws_alt.cell(row=1, column=col, value=h)
    style_header_row(ws_alt, 1, len(alt_headers))

    row = 2
    for prancha, rev_de, rev_para, categoria, trecho, desc in alteracoes:
        ws_alt.cell(row=row, column=1, value=prancha)
        ws_alt.cell(row=row, column=2, value=rev_de)
        ws_alt.cell(row=row, column=3, value=rev_para)
        ws_alt.cell(row=row, column=4, value=categoria)
        ws_alt.cell(row=row, column=5, value=trecho)
        ws_alt.cell(row=row, column=6, value=desc)
        ws_alt.cell(row=row, column=7, value="Não iniciado")
        ws_alt.cell(row=row, column=8, value="")
        ws_alt.cell(row=row, column=9, value=f"=A{row}&\"|\"&E{row}")
        ws_alt.cell(row=row, column=8).fill = FILL_INPUT
        band_row(ws_alt, row, len(alt_headers), row)
        ws_alt.cell(row=row, column=6).alignment = WRAP
        ws_alt.row_dimensions[row].height = 28
        row += 1
    last_alt = row - 1

    widths_alt = [42, 8, 8, 15, 9, 60, 22, 16, 0]
    for i, w in enumerate(widths_alt, start=1):
        if w:
            ws_alt.column_dimensions[get_column_letter(i)].width = w
    ws_alt.column_dimensions["I"].hidden = True
    ws_alt.freeze_panes = "A2"

    dv_status = DataValidation(type="list", formula1=f'"{",".join(STATUS_ALTERACAO)}"', allow_blank=True)
    ws_alt.add_data_validation(dv_status)
    dv_status.add(f"G2:G{last_alt}")

    status_colors = {"Concluído": "C6EFCE", "Em andamento": "FFEB9C",
                      "Aguardando quantitativo": "FFD966", "Não iniciado": "F2F2F2"}
    for label, color in status_colors.items():
        rule = FormulaRule(formula=[f'$G2="{label}"'], fill=PatternFill(start_color=color, end_color=color, fill_type="solid"))
        ws_alt.conditional_formatting.add(f"G2:G{last_alt}", rule)

    # ---------------- Pranchas ----------------
    ws_pr = wb.create_sheet("Pranchas")
    pr_headers = ["Prancha", "Categoria", "Revisão Atual", "Revisão Final", "Responsável", "Itens Checklist OK", "Status"]
    for col, h in enumerate(pr_headers, start=1):
        ws_pr.cell(row=1, column=col, value=h)
    style_header_row(ws_pr, 1, len(pr_headers))

    row = 2
    for prancha, categoria, rev_de, rev_para in pranchas:
        ws_pr.cell(row=row, column=1, value=prancha)
        ws_pr.cell(row=row, column=2, value=categoria)
        ws_pr.cell(row=row, column=3, value=rev_de)
        ws_pr.cell(row=row, column=4, value=rev_para)
        ws_pr.cell(row=row, column=5, value="")
        ws_pr.cell(row=row, column=5).fill = FILL_INPUT
        ws_pr.cell(row=row, column=6, value=f"=COUNTIF('Checklist Final'!C{row}:J{row},\"☑\")")
        ws_pr.cell(row=row, column=7, value=f'=IF(F{row}=8,"Concluído",IF(F{row}=0,"Não iniciado","Em andamento"))')
        band_row(ws_pr, row, len(pr_headers), row)
        row += 1
    last_pr = row - 1

    widths_pr = [42, 15, 12, 12, 16, 16, 16]
    for i, w in enumerate(widths_pr, start=1):
        ws_pr.column_dimensions[get_column_letter(i)].width = w
    ws_pr.freeze_panes = "A2"

    for label, color in {"Concluído": "C6EFCE", "Em andamento": "FFEB9C", "Não iniciado": "F2F2F2"}.items():
        rule = FormulaRule(formula=[f'$G2="{label}"'], fill=PatternFill(start_color=color, end_color=color, fill_type="solid"))
        ws_pr.conditional_formatting.add(f"G2:G{last_pr}", rule)

    dv_prancha = DataValidation(type="list", formula1=f"=Pranchas!$A$2:$A${last_pr}", allow_blank=True)
    ws_alt.add_data_validation(dv_prancha)
    dv_prancha.add(f"A2:A{last_alt}")

    # ---------------- Checklist Final ----------------
    ws_ck = wb.create_sheet("Checklist Final")
    ws_ck.cell(row=1, column=1, value="Prancha")
    ws_ck.cell(row=1, column=2, value="Categoria")
    for i, item in enumerate(CHECKLIST_ITEMS, start=3):
        ws_ck.cell(row=1, column=i, value=item)
    ck_ncols = 2 + len(CHECKLIST_ITEMS)
    style_header_row(ws_ck, 1, ck_ncols)

    row = 2
    for prancha, categoria, _, _ in pranchas:
        ws_ck.cell(row=row, column=1, value=prancha)
        ws_ck.cell(row=row, column=2, value=categoria)
        for c in range(3, ck_ncols + 1):
            ws_ck.cell(row=row, column=c, value="☐")
            ws_ck.cell(row=row, column=c).alignment = CENTER
        band_row(ws_ck, row, ck_ncols, row)
        row += 1
    last_ck = row - 1

    dv_check = DataValidation(type="list", formula1=f'"{",".join(CHECK_OPTS)}"', allow_blank=False)
    ws_ck.add_data_validation(dv_check)
    dv_check.add(f"C2:{get_column_letter(ck_ncols)}{last_ck}")

    rule_checked = FormulaRule(formula=['C2="☑"'], fill=PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"))
    ws_ck.conditional_formatting.add(f"C2:{get_column_letter(ck_ncols)}{last_ck}", rule_checked)

    widths_ck = [42, 15] + [16] * len(CHECKLIST_ITEMS)
    for i, w in enumerate(widths_ck, start=1):
        ws_ck.column_dimensions[get_column_letter(i)].width = w
    ws_ck.freeze_panes = "C2"

    # ---------------- Quantitativos ----------------
    ws_q = wb.create_sheet("Quantitativos")
    q_headers = ["Prancha", "Trecho nº", "Descrição (auto)", "Quantidade", "Unidade",
                 "Valor Unitário (R$)", "Valor Total (R$)", "Observações"]
    for col, h in enumerate(q_headers, start=1):
        ws_q.cell(row=1, column=col, value=h)
    style_header_row(ws_q, 1, len(q_headers))

    row = 2
    for prancha, rev_de, rev_para, categoria, trecho, desc in alteracoes:
        ws_q.cell(row=row, column=1, value=prancha)
        ws_q.cell(row=row, column=2, value=trecho)
        ws_q.cell(row=row, column=3,
                  value=f'=IFERROR(INDEX(Alterações!$F$2:$F${last_alt},MATCH(A{row}&"|"&B{row},Alterações!$I$2:$I${last_alt},0)),"")')
        for c in (4, 5, 6, 8):
            ws_q.cell(row=row, column=c).fill = FILL_INPUT
        ws_q.cell(row=row, column=7, value=f"=IFERROR(D{row}*F{row},0)")
        ws_q.cell(row=row, column=3).alignment = WRAP
        ws_q.cell(row=row, column=6).number_format = '#,##0.00'
        ws_q.cell(row=row, column=7).number_format = '#,##0.00'
        band_row(ws_q, row, len(q_headers), row)
        row += 1
    last_q = row - 1

    ws_q.cell(row=row, column=6, value="Total")
    ws_q.cell(row=row, column=6).font = Font(name="Arial", bold=True, color=COLOR_DARK)
    ws_q.cell(row=row, column=7, value=f"=SUM(G2:G{last_q})")
    ws_q.cell(row=row, column=7).font = Font(name="Arial", bold=True, color=COLOR_DARK)
    ws_q.cell(row=row, column=7).number_format = '#,##0.00'
    for c in range(1, len(q_headers) + 1):
        ws_q.cell(row=row, column=c).fill = FILL_SUB

    widths_q = [42, 10, 55, 12, 10, 18, 18, 30]
    for i, w in enumerate(widths_q, start=1):
        ws_q.column_dimensions[get_column_letter(i)].width = w
    ws_q.freeze_panes = "A2"

    dv_unidade = DataValidation(type="list", formula1='"un,m,m²,m³,kVA,ponto,cj,vb"', allow_blank=True)
    ws_q.add_data_validation(dv_unidade)
    dv_unidade.add(f"E2:E{last_q}")

    # ---------------- Dashboard ----------------
    ws_d = wb.create_sheet("Dashboard", 0)
    ws_d.sheet_view.showGridLines = False

    ws_d.merge_cells("B2:H2")
    ws_d.cell(row=2, column=2, value=titulo).font = FONT_TITLE

    cards = [
        ("Total de alterações", f"=COUNTA(Alterações!F2:F{last_alt})", None),
        ("Concluídas", f'=COUNTIF(Alterações!$G$2:$G${last_alt},"Concluído")', None),
        ("Aguardando quantitativo", f'=COUNTIF(Alterações!$G$2:$G${last_alt},"Aguardando quantitativo")', None),
        ("% Concluído", None, "pct"),
    ]

    card_col_start, card_row_label, card_row_value, card_width = 2, 4, 5, 2
    for i, (label, formula, kind) in enumerate(cards):
        c0 = card_col_start + i * (card_width + 1)
        c1 = c0 + card_width - 1
        ws_d.merge_cells(start_row=card_row_label, start_column=c0, end_row=card_row_label, end_column=c1)
        lbl = ws_d.cell(row=card_row_label, column=c0, value=label)
        lbl.font, lbl.fill, lbl.alignment = FONT_SUB, FILL_SUB, CENTER
        for cc in range(c0, c1 + 1):
            ws_d.cell(row=card_row_label, column=cc).fill = FILL_SUB
            ws_d.cell(row=card_row_label, column=cc).border = BORDER

        ws_d.merge_cells(start_row=card_row_value, start_column=c0, end_row=card_row_value, end_column=c1)
        val_cell = ws_d.cell(row=card_row_value, column=c0)
        if kind == "pct":
            val_cell.value = f"=IFERROR(C{card_row_value}/B{card_row_value},0)"
            val_cell.number_format = "0.0%"
        else:
            val_cell.value = formula
        val_cell.font, val_cell.alignment = FONT_BIG_NUM, CENTER
        for cc in range(c0, c1 + 1):
            ws_d.cell(row=card_row_value, column=cc).border = BORDER
            ws_d.cell(row=card_row_value, column=cc).fill = FILL_BAND_LIGHT
        ws_d.row_dimensions[card_row_value].height = 34

    pct_cell_ref = f"{get_column_letter(card_col_start + 3 * (card_width + 1))}{card_row_value}"
    bar_row = 7
    ws_d.cell(row=bar_row, column=2, value="Progresso geral").font = FONT_SUB
    ws_d.merge_cells(start_row=bar_row, start_column=2, end_row=bar_row, end_column=9)
    prog_row = bar_row + 1
    ws_d.merge_cells(start_row=prog_row, start_column=2, end_row=prog_row, end_column=9)
    prog_cell = ws_d.cell(row=prog_row, column=2, value=f"={pct_cell_ref}")
    prog_cell.number_format, prog_cell.font = "0.0%", FONT_BODY
    ws_d.conditional_formatting.add(
        f"B{prog_row}",
        DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color=COLOR_ACCENT_1, showValue=True)
    )
    for cc in range(2, 10):
        ws_d.cell(row=prog_row, column=cc).border = BORDER

    cat_row = prog_row + 3
    ws_d.cell(row=cat_row, column=2, value="Alterações por categoria").font = FONT_SECTION
    ws_d.merge_cells(start_row=cat_row, start_column=2, end_row=cat_row, end_column=5)
    for cc in range(2, 6):
        ws_d.cell(row=cat_row, column=cc).fill = FILL_SECTION
        ws_d.cell(row=cat_row, column=cc).border = BORDER

    categorias = sorted({c for *_, c, _, _ in alteracoes})
    r = cat_row + 1
    for label, col in zip(["Categoria", "Trechos", "Concluídos", "% Concl."], "BCDE"):
        cell = ws_d[f"{col}{r}"]
        cell.value, cell.font, cell.fill, cell.border = label, FONT_SUB, FILL_BAND, BORDER
    r += 1
    cat_first = r
    for cat in categorias:
        ws_d.cell(row=r, column=2, value=cat)
        ws_d.cell(row=r, column=3, value=f'=COUNTIF(Alterações!$D$2:$D${last_alt},$B{r})')
        ws_d.cell(row=r, column=4, value=f'=COUNTIFS(Alterações!$D$2:$D${last_alt},$B{r},Alterações!$G$2:$G${last_alt},"Concluído")')
        ws_d.cell(row=r, column=5, value=f"=IFERROR(D{r}/C{r},0)")
        ws_d.cell(row=r, column=5).number_format = "0.0%"
        for cc in range(2, 6):
            ws_d.cell(row=r, column=cc).border = BORDER
            ws_d.cell(row=r, column=cc).font = FONT_BODY
        r += 1
    cat_last = r - 1
    ws_d.conditional_formatting.add(
        f"E{cat_first}:E{cat_last}",
        DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color=COLOR_ACCENT_2, showValue=True)
    )

    st_row = cat_last + 2
    ws_d.cell(row=st_row, column=2, value="Alterações por status").font = FONT_SECTION
    ws_d.merge_cells(start_row=st_row, start_column=2, end_row=st_row, end_column=4)
    for cc in range(2, 5):
        ws_d.cell(row=st_row, column=cc).fill = FILL_SECTION
        ws_d.cell(row=st_row, column=cc).border = BORDER

    r = st_row + 1
    for label, col in zip(["Status", "Qtde", "% do total"], "BCD"):
        cell = ws_d[f"{col}{r}"]
        cell.value, cell.font, cell.fill, cell.border = label, FONT_SUB, FILL_BAND, BORDER
    r += 1
    st_first = r
    for status in STATUS_ALTERACAO:
        ws_d.cell(row=r, column=2, value=status)
        ws_d.cell(row=r, column=3, value=f'=COUNTIF(Alterações!$G$2:$G${last_alt},$B{r})')
        ws_d.cell(row=r, column=4, value=f"=IFERROR(C{r}/COUNTA(Alterações!$F$2:$F${last_alt}),0)")
        ws_d.cell(row=r, column=4).number_format = "0.0%"
        for cc in (2, 3, 4):
            ws_d.cell(row=r, column=cc).border = BORDER
            ws_d.cell(row=r, column=cc).font = FONT_BODY
        r += 1
    st_last = r - 1
    ws_d.conditional_formatting.add(
        f"D{st_first}:D{st_last}",
        DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color=COLOR_ACCENT_1, showValue=True)
    )

    for col, w in zip("ABCDEFGHIJ", [3, 16, 16, 16, 16, 16, 16, 16, 16, 3]):
        ws_d.column_dimensions[col].width = w

    wb.active = 0
    return wb


def main():
    ap = argparse.ArgumentParser(description="Gera o organizador de aditivo (5 abas) a partir de um CSV.")
    ap.add_argument("csv_path", help="CSV com colunas: prancha,rev_de,rev_para,categoria,trecho,descricao")
    ap.add_argument("out_path", help="Caminho do .xlsx de saída")
    ap.add_argument("--titulo", default="ORGANIZADOR DE ADITIVO", help="Título mostrado no Dashboard")
    args = ap.parse_args()

    alteracoes = load_alteracoes(args.csv_path)
    wb = build(alteracoes, args.titulo)
    wb.save(args.out_path)
    print(f"Planilha gerada: {args.out_path} ({len(alteracoes)} trechos)")


if __name__ == "__main__":
    main()
