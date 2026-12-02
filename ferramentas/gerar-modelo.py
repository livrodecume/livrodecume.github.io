"""Gera o modelo da planilha de catálogo que o app importa.

Uso: python ferramentas/gerar-modelo.py modelos/livro-de-cume-modelo.xlsx   (precisa de openpyxl)

Os títulos das colunas são lidos pelo app (PLAN em index.html): mude nos dois lugares.
Compatível com Excel 2007: listas por intervalo nomeado e sem comentários nas células.
"""
import sys
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

F, AZUL, CINZA, LINHA = "Arial", "2A52C2", "5A6660", "CDD3CD"
fill = lambda c: PatternFill("solid", start_color=c, end_color=c)
fi = Side(style="thin", color=LINHA); borda = Border(bottom=fi, right=fi)

LISTAS = {
    "Tipo": ("Tipo de via", ["Tradicional", "Esportiva", "Big wall", "Alpina / gelo"]),
    "Sistema": ("Sistema", ["Brasileiro", "Francês", "Americano (YDS)", "UIAA", "Alpino"]),
    "Protecao": ("Proteção", ["Fixa", "Mista", "Móvel"]),
    "Rocha": ("Rocha", ["Granito", "Gnaisse", "Quartzito", "Calcário", "Arenito", "Basalto", "Conglomerado", "Mármore", "Gelo ou neve", "Parede artificial", "Outra"]),
    "Percurso": ("Tipo de percurso", ["Trilha", "Travessia", "Circuito", "Ascensão"]),
    "Esforco": ("Esforço", ["Leve", "Leve superior", "Moderada", "Moderada superior", "Pesada", "Pesada superior", "Extra pesada"]),
    "Alpino": ("Grau alpino", ["F", "PD-", "PD", "PD+", "AD-", "AD", "AD+", "D-", "D", "D+", "TD-", "TD", "TD+", "ED1", "ED2", "ED3", "ED4", "ABO"]),
    "UF": ("UF", "AC AL AM AP BA CE DF ES GO MA MG MS MT PA PB PE PI PR RJ RN RO RR RS SC SE SP TO".split()),
    "Pais": ("País", ["Brasil", "Argentina", "Chile", "Peru", "Bolívia", "Equador", "Colômbia", "Venezuela", "Uruguai", "México", "Estados Unidos", "Canadá", "Portugal", "Espanha", "França", "Itália", "Suíça", "Alemanha", "Reino Unido", "Marrocos", "Nepal"]),
}
# (formato, operador, mínimo, máximo, mensagem)
NUM = {
    "num": ("0", "whole", "1", "9000", "Digite um número inteiro, sem a unidade. Ex.: 280"),
    "alt": ("0", "whole", "0", "9000", "Digite um número inteiro, em metros. Ex.: 2891"),
    "desn": ("0", "whole", "0", "50000", "Digite um número inteiro, em metros. Ex.: 1990"),
    "dec": ("0.0", "decimal", "0.1", "5000", "Digite só o número. Pode ter vírgula. Ex.: 7,5"),
}
UF = ("UF", 7, "Só para o Brasil.", "UF")
PAIS = ("País", 14, "Vazio = Brasil. Pode digitar um país que não esteja na lista.", "Pais")
CID = "Só o nome da cidade ou região. O estado vai na coluna ao lado."
FONTE = ("Fonte", 38, "De onde veio a informação e, se for o caso, quem autorizou.", None)

# aba: (para que serve, colunas (título, largura, ajuda, validação), exemplos)
ABAS = {
    "Vias": ("Vias de escalada, uma por linha.", [
        ("Via *", 32, "Obrigatório. Nome da via.", None),
        ("Setor ou montanha *", 24, "Obrigatório. Diferencia vias com o mesmo nome em lugares diferentes.", None),
        ("Cidade ou região", 20, CID, None), UF, PAIS,
        ("Tipo", 14, "Escolha na lista.", "Tipo"),
        ("Sistema", 17, "Sistema da graduação. Vazio = Brasileiro.", "Sistema"),
        ("Graduação", 16, "Escreva como no croqui. Ex.: 5º VI E2 D1, VIIb, 6a+, 5.10a. Veja a aba Como preencher.", None),
        ("Extensão (m)", 16, "Só o número, em metros.", "num"), ("Enfiadas", 12, "Só o número.", "num"),
        ("Proteção", 13, "Fixa: só proteção fixa. Móvel: só móvel. Mista: as duas.", "Protecao"),
        ("Rocha", 16, "Escolha na lista.", "Rocha"),
        ("Altitude do cume (m)", 14, "Só se a via chega a um cume.", "alt"), FONTE],
     [["Exemplo: Diedro dos Ventos", "Pão de Açúcar", "Rio de Janeiro", "RJ", "Brasil", "Tradicional", "Brasileiro", "5º VI E2 D1", 280, 7, "Mista", "Gnaisse", 396, "Caderneta pessoal"],
      ["Exemplo: Teto do Corvo", "Serra do Cipó", "Santana do Riacho", "MG", "Brasil", "Esportiva", "Brasileiro", "VIIb", 25, 1, "Fixa", "Calcário", None, "Guia impresso, com autorização do autor"],
      ["Exemplo: Ruta del Viento", "Fitz Roy", "El Chaltén", None, "Argentina", "Alpina / gelo", "Francês", "6a+", 600, 15, "Móvel", "Granito", 3405, "Caderneta pessoal"]]),
    "Trilhas": ("Trilhas, travessias, circuitos e rotas de ascensão, uma por linha.", [
        ("Nome *", 38, "Obrigatório. Na ascensão, escreva a montanha e a rota. Ex.: Aconcágua, rota normal.", None),
        ("Cidade ou região *", 22, "Obrigatório. Diferencia percursos com o mesmo nome. " + CID, None), UF, PAIS,
        ("Tipo", 13, "Trilha: ida e volta pelo mesmo caminho. Travessia: começa e termina em lugares diferentes. Circuito: volta ao início por outro caminho. Ascensão: rota de alpinismo.", "Percurso"),
        ("Montanha ou cume", 22, "Cume principal do percurso. Vazio se não passa por nenhum.", None),
        ("Distância (km)", 13, "Percurso total. Na ida e volta, some os dois trechos. Pode ter vírgula.", "dec"),
        ("Desnível + (m)", 13, "Soma de tudo o que se sobe no percurso total.", "desn"),
        ("Desnível − (m)", 13, "Soma de tudo o que se desce. Na ida e volta, é igual ao positivo.", "desn"),
        ("Duração (h)", 12, "Horas caminhando, somando todos os dias. Pode ter vírgula.", "dec"),
        ("Dias", 8, "Número de dias, contando o primeiro e o último.", "num"),
        ("Altitude máxima (m)", 14, "Ponto mais alto do percurso.", "alt"),
        ("Esforço", 19, "Método FEMERJ. Vazio = o app calcula por duração, distância e desnível.", "Esforco"),
        ("Grau alpino", 12, "Só para Ascensão.", "Alpino"), FONTE],
     [["Exemplo: Travessia Petrópolis x Teresópolis", "Petrópolis", "RJ", "Brasil", "Travessia", "Pedra do Sino", 23, 1990, 1880, 11, 3, 2263, "Pesada superior", None, "FEMERJ, Classificação de Trilhas (2015)"],
      ["Exemplo: Trilha do Mirante", "Itatiaia", "RJ", "Brasil", "Trilha", None, 7.5, 420, 420, 3.5, 1, 1150, None, None, "Valores ilustrativos"],
      ["Exemplo: Aconcágua, rota normal", "Mendoza", None, "Argentina", "Ascensão", "Aconcágua", 80, 4100, 4100, 70, 16, 6961, "Extra pesada", "F", "Valores ilustrativos"]]),
    "Montanhas": ("Montanhas e cumes, um por linha. Serve para metas, listas e para preencher altitude e local sozinho.", [
        ("Montanha *", 30, "Obrigatório. O nome mais usado.", None),
        ("Altitude (m) *", 13, "Obrigatório. Só o número, em metros.", "alt"),
        ("Cidade ou região", 26, CID, None), UF, PAIS,
        ("Serra ou cordilheira", 24, "Ex.: Serra da Mantiqueira, Andes.", None),
        ("Outros nomes", 34, "Separe com ponto e vírgula. O app reconhece a montanha por qualquer um deles.", None),
        ("Lista de cumes", 26, "Cria uma lista em Objetivos com as montanhas que tiverem o mesmo nome aqui. Para mais de uma, separe com ponto e vírgula.", None), FONTE],
     [["Exemplo: Pico da Bandeira", 2891, "Alto Caparaó", "MG", "Brasil", "Serra do Caparaó", None, "Cumes do Sudeste", "IBGE"],
      ["Exemplo: Aconcágua", 6961, "Mendoza", None, "Argentina", "Andes", "Cerro Aconcagua", None, "Catálogo do app"],
      ["Exemplo: Everest", 8849, "Khumbu", None, "Nepal", "Himalaia", "Sagarmatha; Chomolungma", None, "Catálogo do app"]]),
}
ULT = {"Vias": 2000, "Trilhas": 1000, "Montanhas": 1000}
# colunas que, juntas, identificam um item repetido
CHAVE = {"Vias": "AB", "Trilhas": "AB", "Montanhas": "AE"}

wb = Workbook(); wb.remove(wb.active)
for aba, (_, cols, exs) in ABAS.items():
    ws = wb.create_sheet(aba); ult = ULT[aba]; fim = L(len(cols))
    for c, (t, w, ajuda, val) in enumerate(cols, 1):
        col = L(c); ws.column_dimensions[col].width = w; num = NUM.get(val)
        h = ws.cell(1, c, t)
        h.font = Font(name=F, size=10, bold=True, color="FFFFFF"); h.fill = fill(AZUL if t.endswith("*") else CINZA)
        h.alignment = Alignment(vertical="center", horizontal="left", wrap_text=True); h.border = borda
        k = DataValidation(allow_blank=True); k.promptTitle, k.prompt, k.showInputMessage = t.replace(" *", "")[:32], ajuda[:255], True
        k.add(f"{col}1"); ws.add_data_validation(k)
        # formato na coluna inteira: o arquivo fica leve e a graduação continua sendo texto
        cd = ws.column_dimensions[col]; cd.font = Font(name=F, size=10); cd.border = borda; cd.number_format = num[0] if num else "@"
        cd.alignment = Alignment(vertical="center", horizontal="right" if num else "left")
        for i, ex in enumerate(exs):
            x = ws.cell(2 + i, c, ex[c - 1]); x.number_format = num[0] if num else "@"; x.border = borda; x.alignment = Alignment(vertical="center", horizontal="right" if num else "left"); x.font = Font(name=F, size=10, italic=True, color=CINZA); x.fill = fill("F1F3F0")
        if val:
            if num:
                d = DataValidation(type=num[1], operator="between", formula1=num[2], formula2=num[3], allow_blank=True); d.errorTitle, d.error = "Só o número", num[4]
            else:
                d = DataValidation(type="list", formula1=f"L_{val}", allow_blank=True); d.errorTitle, d.error = "Escolha na lista", "Use uma das opções da lista, para o app reconhecer."
            d.showErrorMessage = val != "Pais"; d.add(f"{col}2:{col}{ult}"); ws.add_data_validation(d)
        if t.endswith("*"):
            ws.conditional_formatting.add(f"{col}2:{col}{ult}", FormulaRule(formula=[f'AND(${col}2="",COUNTA($A2:${fim}2)>0)'], fill=fill("FFE699")))
    a, b = CHAVE[aba]
    conta = lambda crit: f"COUNTIFS(${a}$2:${a}${ult},$A2,${b}$2:${b}${ult},{crit})"
    # na aba Montanhas, país vazio e "Brasil" são a mesma coisa
    extra = f'+IF(${b}2="",{conta('"Brasil"')},IF(${b}2="Brasil",{conta('""')},0))' if aba == "Montanhas" else ""
    dup = f'AND($A2<>"",{conta(f'${b}2&""')}{extra}>1)'
    for col in (a, b):
        ws.conditional_formatting.add(f"{col}2:{col}{ult}", FormulaRule(formula=[dup], fill=fill("F8CBAD")))
    ws.row_dimensions[1].height = 32; ws.freeze_panes = "B2"; ws.auto_filter.ref = f"A1:{fim}{ult}"; ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = f"A1:{fim}30"; ws.print_title_rows = "1:1"

# ---------- Como preencher ----------
g = wb.create_sheet("Como preencher"); g.sheet_view.showGridLines = False
for c, w in zip("ABC", (26, 74, 46)): g.column_dimensions[c].width = w
r = 1
def linha(vals, bold=False, size=10, cor="19211E", fundo=None, junta=False):
    global r
    if junta: g.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    for i, v in enumerate(vals, 1):
        x = g.cell(r, i, v); x.font = Font(name=F, size=size, bold=bold, color=cor); x.alignment = Alignment(wrap_text=True, vertical="top"); x.number_format = "@"
        if fundo: x.fill = fill(fundo)
    if junta: g.row_dimensions[r].height = 22 if size > 11 else 16
    r += 1
linha(["Catálogo do Livro de Cume"], True, 14, junta=True); r += 1
for t in ["Há uma aba para Vias, uma para Trilhas e uma para Montanhas. Preencha só as que quiser, uma linha por item, a partir da linha 2.",
          "Só as colunas azuis, com *, são obrigatórias. O resto pode ficar vazio e ser completado depois.",
          "As linhas que começam com “Exemplo:” mostram o formato. Pode apagar; o app vai ignorá-las.",
          "Célula amarela: falta um dado obrigatório. Célula laranja: o mesmo item aparece duas vezes.",
          "Não mude o nome das abas nem os títulos da linha 1. A ordem das linhas não importa.",
          "Registre só dados que você pode usar: nome, local, grau e números. Não copie croquis, fotos, tracks nem descrições de guias."]: linha(["•  " + t], junta=True)
for aba, (desc, cols, exs) in ABAS.items():
    r += 1; linha([f"Aba {aba}"], True, 12, junta=True); linha([desc], cor=CINZA, junta=True)
    linha(["Coluna", "O que colocar", "Exemplo"], True, 10, "FFFFFF", CINZA)
    for c, (t, w, ajuda, val) in enumerate(cols):
        ex = next((e[c] for e in exs if e[c] is not None), ""); linha([t, ajuda, str(ex).replace("Exemplo: ", "").replace(".", ",") if isinstance(ex, float) else str(ex).replace("Exemplo: ", "")])
r += 1; linha(["Como escrever a graduação das vias"], True, 12, junta=True)
linha(["Sistema", "Formato", "Exemplos"], True, 10, "FFFFFF", CINZA)
for v in [["Brasileiro", "Grau geral, lance mais difícil, exposição e duração, na ordem do croqui. Em via esportiva, só o lance basta. Lances: I, Isup, II … VI, VIsup, VIIa, VIIb, VIIc … Xc.", "5º VI E2 D1   |   6º VIIa   |   VIIb"],
          ["Francês", "De 3 a 9c, com + quando houver.", "5c   |   6a+   |   7b"], ["Americano (YDS)", "De 5.4 a 5.15d. A partir de 5.10, sempre com a letra.", "5.9   |   5.10a   |   5.12c"],
          ["UIAA", "De III a XII, com + ou - quando houver.", "V+   |   VII-   |   IX"], ["Alpino", "De F a ABO, com + ou - quando houver.", "PD   |   AD+   |   TD-   |   ED1"]]: linha(v)
r += 1; linha(["Esforço em trilhas (método FEMERJ, valores médios)"], True, 12, junta=True)
linha(["Nível", "Duração, percurso e desnível positivo", "Desnível negativo"], True, 10, "FFFFFF", CINZA)
for v in [["Leve", "Até 1 h, até 3 km, até 200 m", "Até 400 m"], ["Leve superior", "1 a 2 h, até 6 km, 200 a 400 m", "400 a 600 m"], ["Moderada", "2 a 4 h, até 12 km, 400 a 600 m", "600 a 800 m"],
          ["Moderada superior", "4 a 6 h, até 18 km, 600 a 800 m", "800 a 1200 m"], ["Pesada", "6 a 8 h, até 24 km, 800 a 1200 m", "1200 a 2000 m"], ["Pesada superior", "8 a 12 h, até 36 km, 1200 a 2000 m", "2000 a 2600 m"],
          ["Extra pesada", "Mais de 12 h, a partir de 36 km, acima de 2000 m", "Acima de 2600 m"]]: linha(v)
linha(["Vale o nível em que está a maioria das características, com ajuste por obstáculos e piso."], cor=CINZA, junta=True)
g.page_setup.orientation = "landscape"; g.page_setup.fitToHeight = 0; g.sheet_properties.pageSetUpPr.fitToPage = True

# ---------- Listas ----------
l = wb.create_sheet("Listas"); l.sheet_view.showGridLines = False; l.freeze_panes = "A2"
for c, (k, (t, vs)) in enumerate(LISTAS.items(), 1):
    l.column_dimensions[L(c)].width = 20
    h = l.cell(1, c, t); h.font = Font(name=F, size=10, bold=True, color="FFFFFF"); h.fill = fill(CINZA)
    for i, v in enumerate(vs, 2): l.cell(i, c, v).font = Font(name=F, size=10)
    wb.defined_names[f"L_{k}"] = DefinedName(f"L_{k}", attr_text=f"Listas!${L(c)}$2:${L(c)}${len(vs) + 1}")
wb.save(sys.argv[1]); print("salvo | linhas do guia:", r - 1)
