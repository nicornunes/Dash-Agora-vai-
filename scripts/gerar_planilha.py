# -*- coding: utf-8 -*-
"""Gera Controle-de-Contas.xlsx, a planilha de controle de contas pessoais.

Uso:
    python3 scripts/gerar_planilha.py [caminho-de-saida.xlsx]

O arquivo gerado ainda NÃO tem valores em cache: as fórmulas são escritas como
texto. Rode scripts/build.sh para gerar, recalcular no LibreOffice e marcar o
workbook para recalcular na abertura.
"""
import datetime as dt
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

RAIZ = Path(__file__).resolve().parent.parent
OUT = Path(sys.argv[1]) if len(sys.argv) > 1 else RAIZ / "Controle-de-Contas.xlsx"

HOJE = dt.date.today()
ANO_REF = HOJE.year          # ano que o Dashboard abre selecionado
MES_REF = HOJE.month         # mês que o Dashboard abre selecionado
PRIMEIRA = 2                 # primeira linha de dados em Lançamentos
ULTIMA = 601                 # última linha com fórmulas auxiliares
L = "'Lançamentos'"          # referência curta à aba de lançamentos

# ---------------------------------------------------------------- paleta ----
AZUL_ESC = "1F3864"   # cabeçalhos / títulos
AZUL_MED = "2E5C8A"
CINZA_CLR = "F2F5F9"  # faixas alternadas / caixas
AMARELO = "FFF2CC"    # células de preenchimento do usuário
VERDE_CLR = "E2EFDA"
VERMELHO_CLR = "FCE4E4"
LARANJA_CLR = "FFF0DB"
BORDA = "B7C3D0"

F_INPUT = Font(name="Arial", size=10, color="0000FF")        # entrada digitada
F_LINK = Font(name="Arial", size=10, color="008000")         # link entre abas
F_BASE = Font(name="Arial", size=10)
F_BOLD = Font(name="Arial", size=10, bold=True)
F_HDR = Font(name="Arial", size=10, bold=True, color="FFFFFF")
F_TIT = Font(name="Arial", size=14, bold=True, color=AZUL_ESC)
F_SUB = Font(name="Arial", size=9, italic=True, color="595959")

FILL_HDR = PatternFill("solid", fgColor=AZUL_ESC)
FILL_HDR2 = PatternFill("solid", fgColor=AZUL_MED)
FILL_IN = PatternFill("solid", fgColor=AMARELO)
FILL_BOX = PatternFill("solid", fgColor=CINZA_CLR)
FILL_TOT = PatternFill("solid", fgColor="DDE5EE")

THIN = Side(style="thin", color=BORDA)
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

BRL = 'R$ #,##0.00;[Red]-R$ #,##0.00;"-"'
PCT = '0.0%;[Red]-0.0%;"-"'
DATA = "DD/MM/YYYY"
INT = '#,##0;[Red]-#,##0;"-"'

# ---------------------------------------------------------------- listas ----
CAT_DESPESA = [
    "Moradia", "Contas de Consumo", "Alimentação", "Transporte", "Saúde",
    "Educação", "Lazer", "Assinaturas", "Cartão de Crédito",
    "Empréstimos e Financiamentos", "Impostos e Taxas", "Vestuário",
    "Pets", "Outros",
]
CAT_RECEITA = [
    "Salário", "13º e Férias", "Freelance / Extra", "Rendimentos",
    "Reembolsos", "Outras Receitas",
]
FORMAS = ["Pix", "Dinheiro", "Cartão de Débito", "Cartão de Crédito",
          "Boleto", "Transferência", "Débito Automático"]
RECORRENCIA = ["Mensal", "Anual", "Parcelada", "Única"]
STATUS = ["Pendente", "Pago"]
TIPOS = ["Despesa", "Receita"]
MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho",
         "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]
MESES_ABR = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set",
             "Out", "Nov", "Dez"]

wb = Workbook()

# =============================================================== INSTRUÇÕES ==
ws = wb.active
ws.title = "Instruções"
ws.sheet_view.showGridLines = False
ws.column_dimensions["A"].width = 2
ws.column_dimensions["B"].width = 30
ws.column_dimensions["C"].width = 95

ws["B2"] = "Controle de Contas Pessoais"
ws["B2"].font = Font(name="Arial", size=18, bold=True, color=AZUL_ESC)
ws["B3"] = "Guia rápido de uso — leia antes de começar"
ws["B3"].font = F_SUB

linhas = [
    ("COMO USAR", ""),
    ("1. Lançamentos",
     "É a única aba onde você digita o dia a dia. Uma linha por conta a pagar ou receber. "
     "As colunas Ano, Mês e Situação são calculadas sozinhas — não digite nada nelas."),
    ("2. Dashboard",
     "Escolha o Ano e o Mês de referência (células amarelas). Todo o restante da planilha "
     "— Resumo Mensal, Categorias e os gráficos — segue essa escolha."),
    ("3. Categorias",
     "Preencha o Orçamento Mensal de cada categoria (coluna amarela) para acompanhar quanto "
     "sobrou ou estourou no ano."),
    ("4. Resumo Mensal",
     "Visão dos 12 meses do ano escolhido: previsto x realizado, pendências e saldo acumulado."),
    ("5. Listas",
     "Contém as opções das listas suspensas. Para criar uma categoria nova, acrescente-a "
     "nesta aba (nas colunas 'Categorias de Despesa/Receita' E na coluna 'Todas as Categorias')."),
    ("", ""),
    ("LEGENDA DE CORES", ""),
    ("Fundo amarelo", "Célula para você preencher ou escolher."),
    ("Texto azul", "Valor digitado por você."),
    ("Texto verde", "Valor trazido de outra aba — não edite."),
    ("Texto preto", "Fórmula automática — não edite."),
    ("Linha vermelha", "Conta vencida e ainda não paga."),
    ("Linha laranja", "Conta que vence nos próximos 7 dias."),
    ("Linha verde", "Conta já paga/recebida."),
    ("", ""),
    ("REGRAS DE CÁLCULO", ""),
    ("Previsto x Realizado",
     "'Valor Previsto' é quanto você espera pagar/receber. 'Valor Pago/Recebido' é o valor "
     "que de fato saiu ou entrou — preencha somente quando quitar a conta."),
    ("Mês de competência",
     "Todo lançamento é contabilizado no mês da DATA DE VENCIMENTO, não na data do pagamento."),
    ("Situação",
     "Pago = status Pago. Vencido = venceu e ainda está pendente. "
     "Vence em 7 dias = vence de hoje até 7 dias. A vencer = prazo maior."),
    ("Saldo Acumulado",
     "Soma dos saldos realizados de janeiro até o mês, dentro do ano de referência."),
    ("", ""),
    ("IMPORTANTE", ""),
    ("Linhas de exemplo",
     "As linhas marcadas com 'EXEMPLO' na coluna Observações servem só para você ver o "
     "formato esperado. Apague-as antes de usar a planilha para valer."),
    ("Limite de linhas",
     "As fórmulas cobrem os lançamentos até a linha 601 (600 lançamentos). Para ampliar, "
     "copie a última linha das colunas Ano, Mês e Situação para baixo e ajuste os "
     "intervalos das fórmulas nas abas de resumo."),
]

r = 5
for titulo, texto in linhas:
    if titulo and not texto:                       # cabeçalho de seção
        ws.cell(r, 2, titulo).font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
        ws.cell(r, 2).fill = FILL_HDR2
        ws.cell(r, 3).fill = FILL_HDR2
        r += 1
        continue
    if not titulo:
        r += 1
        continue
    c1 = ws.cell(r, 2, titulo)
    c1.font = F_BOLD
    c1.alignment = Alignment(vertical="top")
    c2 = ws.cell(r, 3, texto)
    c2.font = F_BASE
    c2.alignment = Alignment(vertical="top", wrap_text=True)
    ws.row_dimensions[r].height = 30 if len(texto) > 95 else 15
    r += 1

# amostras da legenda, aplicadas pela própria linha que descrevem
AMOSTRAS = {
    "Fundo amarelo": ("fill", AMARELO),
    "Texto azul": ("font", "0000FF"),
    "Texto verde": ("font", "008000"),
    "Texto preto": ("font", "000000"),
    "Linha vermelha": ("fill", VERMELHO_CLR),
    "Linha laranja": ("fill", LARANJA_CLR),
    "Linha verde": ("fill", VERDE_CLR),
}
for linha_ws in ws.iter_rows(min_col=2, max_col=2):
    cel = linha_ws[0]
    regra = AMOSTRAS.get(cel.value)
    if not regra:
        continue
    tipo, cor = regra
    if tipo == "fill":
        cel.fill = PatternFill("solid", fgColor=cor)
        ws.cell(cel.row, 3).fill = PatternFill("solid", fgColor=cor)
    else:
        cel.font = Font(name="Arial", size=10, bold=True, color=cor)

ws.cell(r + 1, 2, "Gerado em %s." % HOJE.strftime("%d/%m/%Y")).font = F_SUB

# ==================================================================== LISTAS ==
lst = wb.create_sheet("Listas")
lst.sheet_view.showGridLines = False
blocos = [
    ("A", "Tipo", TIPOS),
    ("C", "Categorias de Despesa", CAT_DESPESA),
    ("E", "Categorias de Receita", CAT_RECEITA),
    ("G", "Forma de Pagamento", FORMAS),
    ("I", "Recorrência", RECORRENCIA),
    ("K", "Status", STATUS),
    ("M", "Todas as Categorias", CAT_DESPESA + CAT_RECEITA),
]
for col, titulo, itens in blocos:
    lst.column_dimensions[col].width = 30
    c = lst["%s1" % col]
    c.value = titulo
    c.font = F_HDR
    c.fill = FILL_HDR
    c.border = BOX
    for i, item in enumerate(itens, start=2):
        cel = lst["%s%d" % (col, i)]
        cel.value = item
        cel.font = F_BASE
        cel.border = BOX
lst["A6"] = "Estas listas alimentam as caixas de seleção da aba Lançamentos."
lst["A6"].font = F_SUB
lst["A7"] = "Ao incluir uma categoria nova, adicione-a também em 'Todas as Categorias'."
lst["A7"].font = F_SUB

N_TODAS = len(CAT_DESPESA) + len(CAT_RECEITA) + 1  # última linha da coluna M

# ============================================================== LANÇAMENTOS ==
lan = wb.create_sheet("Lançamentos", 1)
cabec = [
    ("Vencimento", 12), ("Descrição", 34), ("Tipo", 11), ("Categoria", 24),
    ("Forma de Pagamento", 19), ("Recorrência", 13), ("Valor Previsto (R$)", 17),
    ("Valor Pago/Recebido (R$)", 20), ("Status", 11), ("Data do Pagamento", 16),
    ("Observações", 32), ("Ano", 7), ("Mês", 7), ("Situação", 17),
]
for i, (titulo, larg) in enumerate(cabec, start=1):
    c = lan.cell(1, i, titulo)
    c.font = F_HDR
    c.fill = FILL_HDR
    c.border = BOX
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    lan.column_dimensions[get_column_letter(i)].width = larg
lan.row_dimensions[1].height = 30
lan.freeze_panes = "C2"
lan.auto_filter.ref = "A1:N%d" % ULTIMA

for col, nota in (
    ("G1", "Quanto você espera pagar ou receber. Base do orçamento e do previsto."),
    ("H1", "Valor que efetivamente saiu ou entrou. Preencha ao quitar a conta."),
    ("L1", "Calculado a partir do Vencimento. Não edite."),
    ("M1", "Calculado a partir do Vencimento. Não edite."),
    ("N1", "Calculado. Pago / Vencido / Vence em 7 dias / A vencer."),
):
    lan[col].comment = Comment(nota, "Planilha")

def _dia(dia):
    """Data no mês de referência, sem estourar em meses curtos."""
    import calendar
    return dt.date(ANO_REF, MES_REF, min(dia, calendar.monthrange(ANO_REF, MES_REF)[1]))

NOTA_EX = "EXEMPLO — apague esta linha"
exemplos = [
    (_dia(5), "Aluguel", "Despesa", "Moradia", "Pix", "Mensal",
     2200.00, 2200.00, "Pago", _dia(5), NOTA_EX),
    (_dia(10), "Energia elétrica", "Despesa", "Contas de Consumo",
     "Débito Automático", "Mensal", 180.00, 193.45, "Pago", _dia(10), NOTA_EX),
    (_dia(15), "Fatura do cartão", "Despesa", "Cartão de Crédito",
     "Boleto", "Mensal", 1450.00, None, "Pendente", None, NOTA_EX),
    (_dia(20), "Plano de saúde", "Despesa", "Saúde", "Boleto",
     "Mensal", 480.00, None, "Pendente", None, NOTA_EX),
    (_dia(25), "Streaming", "Despesa", "Assinaturas",
     "Cartão de Crédito", "Mensal", 55.90, None, "Pendente", None, NOTA_EX),
    (_dia(5), "Salário", "Receita", "Salário", "Transferência",
     "Mensal", 7800.00, 7800.00, "Pago", _dia(5), NOTA_EX),
]

for r0, dados in enumerate(exemplos, start=PRIMEIRA):
    for c0, val in enumerate(dados, start=1):
        lan.cell(r0, c0, val)

for r0 in range(PRIMEIRA, ULTIMA + 1):
    lan.cell(r0, 12, '=IF($A{0}="","",YEAR($A{0}))'.format(r0))
    lan.cell(r0, 13, '=IF($A{0}="","",MONTH($A{0}))'.format(r0))
    lan.cell(r0, 14,
             '=IF($A{0}="","",IF($I{0}="Pago","Pago",'
             'IF($A{0}<TODAY(),"Vencido",'
             'IF($A{0}<=TODAY()+7,"Vence em 7 dias","A vencer"))))'.format(r0))
    for c0 in range(1, 15):
        cel = lan.cell(r0, c0)
        cel.border = BOX
        cel.font = F_INPUT if c0 <= 11 else F_BASE
        if c0 in (1, 10):
            cel.number_format = DATA
            cel.alignment = Alignment(horizontal="center")
        elif c0 in (7, 8):
            cel.number_format = BRL
        elif c0 in (3, 6, 9, 12, 13, 14):
            cel.alignment = Alignment(horizontal="center")
    lan.cell(r0, 12).fill = FILL_BOX
    lan.cell(r0, 13).fill = FILL_BOX
    lan.cell(r0, 14).fill = FILL_BOX
    for c0 in (1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11):
        lan.cell(r0, c0).fill = FILL_IN

validacoes = [
    ("C", "=Listas!$A$2:$A$3", "Escolha Despesa ou Receita."),
    ("D", "=Listas!$M$2:$M$%d" % N_TODAS, "Escolha uma categoria da aba Listas."),
    ("E", "=Listas!$G$2:$G$%d" % (len(FORMAS) + 1), "Escolha a forma de pagamento."),
    ("F", "=Listas!$I$2:$I$%d" % (len(RECORRENCIA) + 1), "Escolha a recorrência."),
    ("I", "=Listas!$K$2:$K$3", "Marque Pago somente após a quitação."),
]
for col, ref, msg in validacoes:
    dv = DataValidation(type="list", formula1=ref, allow_blank=True, showDropDown=False)
    dv.error = msg
    dv.errorTitle = "Valor inválido"
    dv.promptTitle = "Selecione uma opção"
    dv.prompt = msg
    lan.add_data_validation(dv)
    dv.add("%s%d:%s%d" % (col, PRIMEIRA, col, ULTIMA))

faixa = "A%d:N%d" % (PRIMEIRA, ULTIMA)
lan.conditional_formatting.add(faixa, FormulaRule(
    formula=['$N2="Vencido"'], fill=PatternFill("solid", fgColor=VERMELHO_CLR),
    font=Font(name="Arial", size=10, color="9C0006"), stopIfTrue=False))
lan.conditional_formatting.add(faixa, FormulaRule(
    formula=['$N2="Vence em 7 dias"'], fill=PatternFill("solid", fgColor=LARANJA_CLR),
    stopIfTrue=False))
lan.conditional_formatting.add(faixa, FormulaRule(
    formula=['$N2="Pago"'], fill=PatternFill("solid", fgColor=VERDE_CLR),
    stopIfTrue=False))
lan.conditional_formatting.add("H%d:H%d" % (PRIMEIRA, ULTIMA), FormulaRule(
    formula=['AND($I2="Pago",$H2="")'],
    fill=PatternFill("solid", fgColor="FFD966"), stopIfTrue=True))

# ============================================================ RESUMO MENSAL ==
res = wb.create_sheet("Resumo Mensal")
res.sheet_view.showGridLines = False
res["A1"] = "Resumo Mensal"
res["A1"].font = F_TIT
res["A2"] = "Previsto x realizado por mês, com base na data de vencimento."
res["A2"].font = F_SUB
res["A3"] = "Ano de referência:"
res["A3"].font = F_BOLD
res["B3"] = "='Dashboard'!$C$4"
res["B3"].font = F_LINK
res["B3"].alignment = Alignment(horizontal="center")
res["C3"] = "← definido no Dashboard"
res["C3"].font = F_SUB

hdr_res = ["Mês", "Nº", "Receitas Previstas", "Receitas Recebidas",
           "Despesas Previstas", "Despesas Pagas", "Pendente a Pagar",
           "Vencido em Aberto", "Saldo Previsto", "Saldo Realizado",
           "Saldo Acumulado"]
for i, titulo in enumerate(hdr_res, start=1):
    c = res.cell(5, i, titulo)
    c.font = F_HDR
    c.fill = FILL_HDR
    c.border = BOX
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
res.row_dimensions[5].height = 32
for i, larg in enumerate([13, 5, 16, 16, 16, 15, 15, 15, 15, 15, 16], start=1):
    res.column_dimensions[get_column_letter(i)].width = larg
res.freeze_panes = "A6"

G = "{0}!$G${1}:$G${2}".format(L, PRIMEIRA, ULTIMA)
H = "{0}!$H${1}:$H${2}".format(L, PRIMEIRA, ULTIMA)
CT = "{0}!$C${1}:$C${2}".format(L, PRIMEIRA, ULTIMA)
CA = "{0}!$D${1}:$D${2}".format(L, PRIMEIRA, ULTIMA)
ST = "{0}!$I${1}:$I${2}".format(L, PRIMEIRA, ULTIMA)
AN = "{0}!$L${1}:$L${2}".format(L, PRIMEIRA, ULTIMA)
ME = "{0}!$M${1}:$M${2}".format(L, PRIMEIRA, ULTIMA)
SI = "{0}!$N${1}:$N${2}".format(L, PRIMEIRA, ULTIMA)

for i, nome in enumerate(MESES):
    r0 = 6 + i
    res.cell(r0, 1, nome).font = F_BASE
    res.cell(r0, 2, i + 1).font = F_BASE
    res.cell(r0, 2).alignment = Alignment(horizontal="center")
    base = '{v},{ct},"{tipo}",{an},$B$3,{me},$B{r}'
    res.cell(r0, 3, "=SUMIFS(%s)" % base.format(v=G, ct=CT, tipo="Receita", an=AN, me=ME, r=r0))
    res.cell(r0, 4, "=SUMIFS(%s)" % base.format(v=H, ct=CT, tipo="Receita", an=AN, me=ME, r=r0))
    res.cell(r0, 5, "=SUMIFS(%s)" % base.format(v=G, ct=CT, tipo="Despesa", an=AN, me=ME, r=r0))
    res.cell(r0, 6, "=SUMIFS(%s)" % base.format(v=H, ct=CT, tipo="Despesa", an=AN, me=ME, r=r0))
    res.cell(r0, 7, '=SUMIFS(%s,%s,"Despesa",%s,$B$3,%s,$B%d,%s,"Pendente")'
             % (G, CT, AN, ME, r0, ST))
    res.cell(r0, 8, '=SUMIFS(%s,%s,"Despesa",%s,$B$3,%s,$B%d,%s,"Vencido")'
             % (G, CT, AN, ME, r0, SI))
    res.cell(r0, 9, "=C{0}-E{0}".format(r0))
    res.cell(r0, 10, "=D{0}-F{0}".format(r0))
    res.cell(r0, 11, "=J6" if i == 0 else "=K{0}+J{1}".format(r0 - 1, r0))
    for c0 in range(1, 12):
        cel = res.cell(r0, c0)
        cel.border = BOX
        if c0 >= 3:
            cel.font = F_BASE
            cel.number_format = BRL
        if i % 2 == 1:
            cel.fill = FILL_BOX

rt = 18
res.cell(rt, 1, "TOTAL DO ANO").font = F_BOLD
for c0 in range(3, 11):
    col = get_column_letter(c0)
    res.cell(rt, c0, "=SUM({0}6:{0}17)".format(col)).number_format = BRL
res.cell(rt, 11, "=K17").number_format = BRL
for c0 in range(1, 12):
    cel = res.cell(rt, c0)
    cel.font = F_BOLD
    cel.fill = FILL_TOT
    cel.border = BOX

res.cell(rt + 2, 1, "Saldo Previsto = Receitas Previstas − Despesas Previstas. "
                    "Saldo Realizado = Receitas Recebidas − Despesas Pagas.").font = F_SUB
res.cell(rt + 3, 1, "Saldo Acumulado reinicia a cada ano de referência.").font = F_SUB

res.conditional_formatting.add("I6:K18", FormulaRule(
    formula=["I6<0"], font=Font(name="Arial", size=10, color="9C0006"),
    fill=PatternFill("solid", fgColor=VERMELHO_CLR), stopIfTrue=False))
res.conditional_formatting.add("H6:H17", FormulaRule(
    formula=["H6>0"], font=Font(name="Arial", size=10, bold=True, color="9C0006"),
    stopIfTrue=False))

# ================================================================ CATEGORIAS ==
cat = wb.create_sheet("Categorias")
cat.sheet_view.showGridLines = False
cat["A1"] = "Despesas e Receitas por Categoria"
cat["A1"].font = F_TIT
cat["A2"] = "Valores previstos (tudo que foi lançado no mês), por data de vencimento."
cat["A2"].font = F_SUB
cat["A3"] = "Ano de referência:"
cat["A3"].font = F_BOLD
cat["B3"] = "='Dashboard'!$C$4"
cat["B3"].font = F_LINK
cat["B3"].alignment = Alignment(horizontal="center")
cat["C3"] = "← definido no Dashboard"
cat["C3"].font = F_SUB

cat.column_dimensions["A"].width = 30
for i in range(2, 14):
    cat.column_dimensions[get_column_letter(i)].width = 12
for i, larg in ((14, 14), (15, 13), (16, 16), (17, 15), (18, 15), (19, 10)):
    cat.column_dimensions[get_column_letter(i)].width = larg

def bloco_categorias(linha_hdr, titulo, categorias, tipo, com_orcamento):
    cat.cell(linha_hdr - 1, 1, titulo).font = Font(
        name="Arial", size=11, bold=True, color=AZUL_ESC)
    cat.cell(linha_hdr, 1, "Mês nº").font = F_SUB
    for m in range(12):
        c = cat.cell(linha_hdr, 2 + m, m + 1)
        c.font = F_SUB
        c.alignment = Alignment(horizontal="center")
    hdr = ["Categoria"] + MESES_ABR + ["Total do Ano", "Média Mensal"]
    if com_orcamento:
        hdr += ["Orçamento Mensal", "Orçamento Anual", "Diferença", "% Usado"]
    for i, t in enumerate(hdr, start=1):
        c = cat.cell(linha_hdr + 1, i, t)
        c.font = F_HDR
        c.fill = FILL_HDR
        c.border = BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cat.row_dimensions[linha_hdr + 1].height = 30

    inicio = linha_hdr + 2
    for i, nome in enumerate(categorias):
        r0 = inicio + i
        cat.cell(r0, 1, nome).font = F_BASE
        for m in range(12):
            col = get_column_letter(2 + m)
            cat.cell(r0, 2 + m,
                     '=SUMIFS({g},{ct},"{tp}",{ca},$A{r},{an},$B$3,{me},{c}${h})'.format(
                         g=G, ct=CT, tp=tipo, ca=CA, r=r0, an=AN, me=ME,
                         c=col, h=linha_hdr))
        cat.cell(r0, 14, "=SUM(B{0}:M{0})".format(r0))
        cat.cell(r0, 15, "=IFERROR(AVERAGE(B{0}:M{0}),0)".format(r0))
        if com_orcamento:
            cat.cell(r0, 16, 0).font = F_INPUT
            cat.cell(r0, 16).fill = FILL_IN
            cat.cell(r0, 17, "=P{0}*12".format(r0))
            cat.cell(r0, 18, "=Q{0}-N{0}".format(r0))
            cat.cell(r0, 19, '=IF(Q{0}=0,"",N{0}/Q{0})'.format(r0))
        ncols = 19 if com_orcamento else 15
        for c0 in range(1, ncols + 1):
            cel = cat.cell(r0, c0)
            cel.border = BOX
            if c0 >= 2:
                if c0 == 19:
                    cel.number_format = PCT
                else:
                    cel.number_format = BRL
                    if c0 != 16:
                        cel.font = F_BASE
            if i % 2 == 1:
                if c0 != 16:
                    cel.fill = FILL_BOX
    fim = inicio + len(categorias) - 1
    rtot = fim + 1
    cat.cell(rtot, 1, "TOTAL").font = F_BOLD
    ncols = 19 if com_orcamento else 15
    for c0 in range(2, ncols + 1):
        col = get_column_letter(c0)
        if c0 == 15:
            cat.cell(rtot, c0, "=IFERROR(N{0}/12,0)".format(rtot)).number_format = BRL
        elif c0 == 19:
            cat.cell(rtot, c0, '=IF(Q{0}=0,"",N{0}/Q{0})'.format(rtot)).number_format = PCT
        else:
            cat.cell(rtot, c0, "=SUM({0}{1}:{0}{2})".format(col, inicio, fim)).number_format = BRL
    for c0 in range(1, ncols + 1):
        cel = cat.cell(rtot, c0)
        cel.font = F_BOLD
        cel.fill = FILL_TOT
        cel.border = BOX
    if com_orcamento:
        cat.conditional_formatting.add("R{0}:R{1}".format(inicio, fim), FormulaRule(
            formula=["AND($P{0}>0,R{0}<0)".format(inicio)],
            fill=PatternFill("solid", fgColor=VERMELHO_CLR),
            font=Font(name="Arial", size=10, bold=True, color="9C0006"), stopIfTrue=False))
        cat.conditional_formatting.add("S{0}:S{1}".format(inicio, fim), FormulaRule(
            formula=["AND($P{0}>0,S{0}>1)".format(inicio)],
            fill=PatternFill("solid", fgColor=VERMELHO_CLR),
            font=Font(name="Arial", size=10, bold=True, color="9C0006"), stopIfTrue=False))
    return inicio, fim, rtot

DESP_INI, DESP_FIM, DESP_TOT = bloco_categorias(5, "DESPESAS", CAT_DESPESA, "Despesa", True)
REC_INI, REC_FIM, REC_TOT = bloco_categorias(DESP_TOT + 3, "RECEITAS", CAT_RECEITA,
                                             "Receita", False)
cat.cell(REC_TOT + 2, 1,
         "Preencha o Orçamento Mensal (coluna amarela) apenas nas categorias que quiser "
         "acompanhar; 0 desativa o alerta.").font = F_SUB
cat.cell(REC_TOT + 3, 1,
         "Diferença = Orçamento Anual − Total do Ano. Negativo (vermelho) = orçamento "
         "estourado.").font = F_SUB
cat.freeze_panes = "B7"

# ================================================================= DASHBOARD ==
dsh = wb.create_sheet("Dashboard", 0)
dsh.sheet_view.showGridLines = False
dsh["B2"] = "Painel de Controle de Contas"
dsh["B2"].font = Font(name="Arial", size=18, bold=True, color=AZUL_ESC)
dsh["B3"] = "Escolha o ano e o mês; toda a planilha acompanha esta seleção."
dsh["B3"].font = F_SUB

dsh.column_dimensions["A"].width = 2
for col, larg in (("B", 26), ("C", 16), ("D", 4), ("E", 26), ("F", 16),
                  ("G", 4), ("H", 26), ("I", 16)):
    dsh.column_dimensions[col].width = larg

dsh["B4"] = "Ano de referência"
dsh["B4"].font = F_BOLD
dsh["C4"] = ANO_REF
dsh["C4"].font = F_INPUT
dsh["C4"].number_format = "0"
dsh["B5"] = "Mês de referência (1 a 12)"
dsh["B5"].font = F_BOLD
dsh["C5"] = MES_REF
dsh["C5"].font = F_INPUT
dsh["C5"].number_format = "0"
dsh["E4"] = '=INDEX(\'Resumo Mensal\'!$A$6:$A$17,$C$5)&" / "&TEXT($C$4,"0")'
dsh["E4"].font = Font(name="Arial", size=12, bold=True, color=AZUL_MED)
dsh["E5"] = "Mês analisado nos indicadores abaixo"
dsh["E5"].font = F_SUB
for cel in ("C4", "C5"):
    dsh[cel].fill = FILL_IN
    dsh[cel].border = BOX
    dsh[cel].alignment = Alignment(horizontal="center")
dv_mes = DataValidation(type="whole", operator="between", formula1=1, formula2=12,
                        allow_blank=False)
dv_mes.error = "Informe um número de 1 a 12."
dv_mes.errorTitle = "Mês inválido"
dsh.add_data_validation(dv_mes)
dv_mes.add("C5")
dsh["C5"].comment = Comment("1 = Janeiro ... 12 = Dezembro.", "Planilha")

def kpi(cel_rot, cel_val, rotulo, formula, fmt=BRL, cor=AZUL_ESC):
    dsh[cel_rot] = rotulo
    dsh[cel_rot].font = Font(name="Arial", size=10, bold=True, color="404040")
    dsh[cel_rot].fill = FILL_BOX
    dsh[cel_rot].border = BOX
    dsh[cel_val] = formula
    dsh[cel_val].font = Font(name="Arial", size=12, bold=True, color=cor)
    dsh[cel_val].number_format = fmt
    dsh[cel_val].fill = FILL_BOX
    dsh[cel_val].border = BOX
    dsh[cel_val].alignment = Alignment(horizontal="right")

def idx(col):
    return "=INDEX('Resumo Mensal'!${0}$6:${0}$17,$C$5)".format(col)

dsh["B7"] = "INDICADORES DO MÊS"
for c in ("B7", "C7", "D7", "E7", "F7", "G7", "H7", "I7"):
    dsh[c].fill = FILL_HDR2
    dsh[c].font = Font(name="Arial", size=11, bold=True, color="FFFFFF")

kpi("B8", "C8", "Receitas previstas", idx("C"))
kpi("B9", "C9", "Receitas recebidas", idx("D"), cor="006100")
kpi("B10", "C10", "Despesas previstas", idx("E"))
kpi("B11", "C11", "Despesas pagas", idx("F"), cor="9C0006")
kpi("E8", "F8", "Saldo previsto do mês", idx("I"))
kpi("E9", "F9", "Saldo realizado do mês", idx("J"))
kpi("E10", "F10", "Saldo acumulado no ano", idx("K"))
kpi("E11", "F11", "Comprometimento da renda",
    "=IF($C$8=0,\"\",$C$10/$C$8)", fmt=PCT)
kpi("H8", "I8", "A pagar ainda neste mês", idx("G"))
kpi("H9", "I9", "Contas pendentes (qtd.)",
    '=COUNTIFS({ct},"Despesa",{an},$C$4,{me},$C$5,{st},"Pendente")'.format(
        ct=CT, an=AN, me=ME, st=ST), fmt=INT)
kpi("H10", "I10", "Vencido em aberto (R$)",
    '=SUMIFS({g},{ct},"Despesa",{si},"Vencido")'.format(g=G, ct=CT, si=SI), cor="9C0006")
kpi("H11", "I11", "Contas vencidas (qtd.)",
    '=COUNTIFS({ct},"Despesa",{si},"Vencido")'.format(ct=CT, si=SI), fmt=INT, cor="9C0006")

dsh["H12"] = "Vencidos consideram todas as datas, não só o mês selecionado."
dsh["H12"].font = F_SUB
dsh["E12"] = "Comprometimento = despesas previstas ÷ receitas previstas."
dsh["E12"].font = F_SUB

dsh["B14"] = "MAIORES DESPESAS DO MÊS"
for c in ("B14", "C14"):
    dsh[c].fill = FILL_HDR2
    dsh[c].font = Font(name="Arial", size=11, bold=True, color="FFFFFF")

faixa_cat = "'Categorias'!$A${0}:$A${1}".format(DESP_INI, DESP_FIM)
faixa_val = "INDEX('Categorias'!$B${0}:$M${1},0,$C$5)".format(DESP_INI, DESP_FIM)
for k in range(1, 6):
    r0 = 14 + k
    dsh.cell(r0, 2,
             '=IFERROR(IF(LARGE({v},{k})<=0,"",INDEX({c},MATCH(LARGE({v},{k}),{v},0))),"")'
             .format(v=faixa_val, c=faixa_cat, k=k)).font = F_BASE
    cval = dsh.cell(r0, 3,
                    '=IFERROR(IF(LARGE({v},{k})<=0,"",LARGE({v},{k})),"")'
                    .format(v=faixa_val, k=k))
    cval.number_format = BRL
    cval.font = F_BASE
    for c0 in (2, 3):
        dsh.cell(r0, c0).border = BOX
dsh["B20"] = "Categorias empatadas podem aparecer repetidas."
dsh["B20"].font = F_SUB

# gráficos ---------------------------------------------------------------
graf1 = BarChart()
graf1.type = "col"
graf1.style = 10
graf1.title = "Receitas recebidas x Despesas pagas por mês"
graf1.y_axis.title = "R$"
graf1.height = 8.5
graf1.width = 19
graf1.add_data(Reference(res, min_col=4, min_row=5, max_row=17), titles_from_data=True)
graf1.add_data(Reference(res, min_col=6, min_row=5, max_row=17), titles_from_data=True)
graf1.set_categories(Reference(res, min_col=1, min_row=6, max_row=17))
dsh.add_chart(graf1, "B22")

graf2 = LineChart()
graf2.style = 12
graf2.title = "Saldo acumulado no ano"
graf2.y_axis.title = "R$"
graf2.height = 8.5
graf2.width = 19
graf2.add_data(Reference(res, min_col=11, min_row=5, max_row=17), titles_from_data=True)
graf2.set_categories(Reference(res, min_col=1, min_row=6, max_row=17))
dsh.add_chart(graf2, "B40")

graf3 = PieChart()
graf3.title = "Despesas do ano por categoria"
graf3.height = 9
graf3.width = 13
graf3.add_data(Reference(cat, min_col=14, min_row=DESP_INI, max_row=DESP_FIM))
graf3.set_categories(Reference(cat, min_col=1, min_row=DESP_INI, max_row=DESP_FIM))
dsh.add_chart(graf3, "H22")

# --------------------------------------------------------- impressão -------
def preparar_impressao(aba, area=None, titulos=None, paisagem=True):
    aba.page_setup.orientation = "landscape" if paisagem else "portrait"
    aba.page_setup.paperSize = aba.PAPERSIZE_A4
    aba.page_setup.fitToWidth = 1
    aba.page_setup.fitToHeight = 0
    aba.sheet_properties.pageSetUpPr.fitToPage = True
    aba.print_options.horizontalCentered = True
    aba.page_margins.left = aba.page_margins.right = 0.4
    aba.page_margins.top = aba.page_margins.bottom = 0.5
    if area:
        aba.print_area = area
    if titulos:
        aba.print_title_rows = titulos
    aba.oddFooter.right.text = "Página &P de &N"
    aba.oddFooter.right.size = 8
    aba.oddFooter.left.text = "&A"
    aba.oddFooter.left.size = 8

preparar_impressao(dsh, area="A1:I60")
preparar_impressao(lan, titulos="1:1")
preparar_impressao(res, area="A1:K21", titulos="5:5")
preparar_impressao(cat, area="A1:S%d" % (REC_TOT + 3), titulos="6:6")
preparar_impressao(ws, area="A1:C32", paisagem=False)
preparar_impressao(lst, paisagem=False)

for aba in wb.worksheets:
    for linha in aba.iter_rows():
        for c in linha:
            if c.font is None or c.font.name is None:
                c.font = F_BASE
            elif c.font.name != "Arial":
                c.font = Font(name="Arial", size=c.font.size or 10, bold=c.font.bold,
                              italic=c.font.italic, color=c.font.color)

wb.active = 0
wb.save(OUT)
print("gerado:", OUT)
