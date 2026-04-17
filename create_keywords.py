from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb = Workbook()

# Colors
HDR_BG = "1A1816"
HDR_FG = "FFFFFF"
ROW_GOLD = "FFFDF0"
ROW_WHITE = "FFFFFF"
ACCENT_GOLD = "F0C400"
PRIORITY_MUITO_ALTA = "F0C400"
PRIORITY_ALTA = "F5D860"

def make_header_style(bold=True):
    return {
        "font": Font(name="Arial", bold=bold, color=HDR_FG, size=10),
        "fill": PatternFill("solid", start_color=HDR_BG, fgColor=HDR_BG),
        "alignment": Alignment(horizontal="center", vertical="center", wrap_text=True),
        "border": Border(
            bottom=Side(style="thin", color="444444"),
            right=Side(style="thin", color="444444"),
        )
    }

def apply_style(cell, style_dict):
    for attr, val in style_dict.items():
        setattr(cell, attr, val)

def style_header_row(ws, row_num, num_cols):
    s = make_header_style()
    for col in range(1, num_cols + 1):
        cell = ws.cell(row=row_num, column=col)
        apply_style(cell, s)

def style_data_row(ws, row_num, num_cols, is_odd):
    bg = ROW_GOLD if is_odd else ROW_WHITE
    for col in range(1, num_cols + 1):
        cell = ws.cell(row=row_num, column=col)
        cell.font = Font(name="Arial", size=10)
        cell.fill = PatternFill("solid", start_color=bg, fgColor=bg)
        cell.alignment = Alignment(vertical="center", wrap_text=True)

def set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

def add_autofilter(ws, num_cols):
    ws.auto_filter.ref = f"A1:{get_column_letter(num_cols)}1"

def freeze_top(ws):
    ws.freeze_panes = "A2"

# ─── SHEET 1 ────────────────────────────────────────────────────────────────
ws1 = wb.active
ws1.title = "Palavras-chave por Produto"
ws1.sheet_properties.tabColor = ACCENT_GOLD

headers1 = [
    "Produto", "Página", "Palavras-chave Primárias",
    "Palavras-chave Secundárias", "Intenção de Busca",
    "Volume Estimado", "Concorrência", "Prioridade"
]

products = [
    ("ACE 200i", "sport.html",
     "detector de metal ace 200i, ace 200i garrett",
     "detector iniciante, detector hobby, detector terrestre",
     "Transacional", "Alto", "Média", "Alta"),
    ("ACE 300i", "sport.html",
     "detector de metal ace 300i, ace 300i garrett",
     "detector intermediário, detector terrestre, ace series",
     "Transacional", "Alto", "Média", "Alta"),
    ("ACE 400i", "sport.html",
     "detector de metal ace 400i, ace 400i garrett",
     "detector avançado, terrestre, ace series",
     "Transacional", "Médio", "Média", "Alta"),
    ("ACE Apex", "sport.html",
     "garrett ace apex, ace apex detector",
     "multi-flex, multifrequência, z-lynk wireless",
     "Transacional", "Médio", "Alta", "Alta"),
    ("AT Pro", "sport.html",
     "garrett at pro, at pro detector",
     "submersível, aquático, waterproof detector",
     "Transacional", "Alto", "Alta", "Muito Alta"),
    ("AT Gold", "sport.html",
     "garrett at gold, at gold detector",
     "detector de ouro, 18khz, garimpo",
     "Transacional", "Médio", "Alta", "Muito Alta"),
    ("AT Max", "sport.html",
     "garrett at max, at max detector",
     "wireless, submersível, z-lynk",
     "Transacional", "Médio", "Alta", "Alta"),
    ("AXIOM", "sport.html",
     "garrett axiom, axiom detector ouro",
     "pulso de indução, garimpo profissional, pepita ouro",
     "Transacional", "Baixo", "Alta", "Muito Alta"),
    ("Goldmaster 24K", "sport.html",
     "garrett goldmaster 24k, goldmaster detector",
     "detector ouro, 18khz, nugget detector",
     "Transacional", "Baixo", "Média", "Alta"),
    ("PD 6500i", "seguranca.html",
     "garrett pd 6500i, pórtico detector metal",
     "detector segurança, walk-through, portal segurança",
     "Informacional/Transacional", "Médio", "Baixa", "Muito Alta"),
    ("Multi Zone", "seguranca.html",
     "garrett multi zone, detector multi zone",
     "pórtico 33 zonas, segurança aeroporto",
     "Informacional/Transacional", "Baixo", "Baixa", "Alta"),
    ("Paragon", "seguranca.html",
     "garrett paragon, paragon detector",
     "pórtico segurança, metal detector portal",
     "Informacional/Transacional", "Baixo", "Baixa", "Alta"),
    ("Super Scanner V", "seguranca.html",
     "garrett super scanner v, super scanner detector",
     "detector manual segurança, hand-held detector",
     "Transacional", "Médio", "Baixa", "Muito Alta"),
    ("SuperWand", "seguranca.html",
     "garrett superwand, superwand detector",
     "detector manual, handheld segurança",
     "Transacional", "Baixo", "Baixa", "Alta"),
    ("Pro-Pointer AT", "acessorios.html",
     "garrett pro pointer at, pro pointer detector",
     "pinpointer, localizador subaquático, pin pointer",
     "Transacional", "Alto", "Alta", "Muito Alta"),
    ("Pro-Pointer II", "acessorios.html",
     "garrett pro pointer ii, pro pointer 2",
     "pinpointer terrestre, localizador ponto",
     "Transacional", "Médio", "Média", "Alta"),
    ("Z-Lynk Wireless", "acessorios.html",
     "garrett z-lynk, zlynk wireless",
     "fone sem fio detector, wireless headphone garrett",
     "Informacional/Transacional", "Baixo", "Baixa", "Média"),
    ("Bobina 5x8 DD AT", "acessorios.html",
     "bobina garrett 5x8, bobina dd garrett",
     "coil detector, bobina at pro, bobina at gold",
     "Informacional/Transacional", "Baixo", "Baixa", "Média"),
    ("Bateia Classifier", "acessorios.html",
     "bateia garrett, classifier garrett",
     "bateia garimpo, peneira ouro, garimpo equipamento",
     "Informacional", "Baixo", "Baixa", "Baixa"),
]

ws1.append(headers1)
style_header_row(ws1, 1, len(headers1))
ws1.row_dimensions[1].height = 30

for i, row in enumerate(products, 1):
    ws1.append(list(row))
    style_data_row(ws1, i + 1, len(headers1), i % 2 == 1)
    # Highlight Prioridade column (col 8)
    pri = row[7]
    cell = ws1.cell(row=i + 1, column=8)
    if pri == "Muito Alta":
        cell.fill = PatternFill("solid", start_color=PRIORITY_MUITO_ALTA, fgColor=PRIORITY_MUITO_ALTA)
        cell.font = Font(name="Arial", size=10, bold=True, color="1A1816")
    elif pri == "Alta":
        cell.fill = PatternFill("solid", start_color=PRIORITY_ALTA, fgColor=PRIORITY_ALTA)
        cell.font = Font(name="Arial", size=10, bold=False, color="1A1816")

set_col_widths(ws1, [18, 18, 40, 40, 25, 18, 15, 12])
freeze_top(ws1)
add_autofilter(ws1, len(headers1))

# ─── SHEET 2 ────────────────────────────────────────────────────────────────
ws2 = wb.create_sheet("Palavras-chave Gerais")
ws2.sheet_properties.tabColor = "00C4B4"

headers2 = [
    "Categoria", "Palavra-chave", "Intenção",
    "Volume Estimado", "Concorrência", "Página Destino", "Observação"
]

general_kws = [
    ("Marca", "garrett brasil", "Navegacional", "Alto", "Baixa", "index.html", "Keyword de marca principal"),
    ("Marca", "garrett detectores brasil", "Navegacional", "Alto", "Baixa", "index.html", "Marca + país"),
    ("Marca", "distribuidora garrett brasil", "Navegacional", "Médio", "Baixa", "index.html", "Intent distribuidor"),
    ("Marca", "garrett original brasil", "Transacional", "Médio", "Baixa", "index.html", "Autenticidade"),
    ("Categoria", "detector de metal", "Informacional", "Muito Alto", "Alta", "index.html", "Head term principal"),
    ("Categoria", "detector de metal profissional", "Informacional/Transacional", "Alto", "Alta", "sport.html", "Long-tail profissional"),
    ("Categoria", "detector de metal barato", "Transacional", "Alto", "Alta", "sport.html", "Long-tail preço"),
    ("Categoria", "melhor detector de metal brasil", "Transacional", "Médio", "Alta", "index.html", "Comparativo"),
    ("Categoria", "detector de ouro", "Informacional/Transacional", "Alto", "Alta", "sport.html", "Ouro/garimpo"),
    ("Categoria", "detector de metal subaquático", "Informacional/Transacional", "Médio", "Alta", "sport.html", "Aquático"),
    ("Segurança", "pórtico detector de metal", "Informacional/Transacional", "Médio", "Baixa", "seguranca.html", "Institucional"),
    ("Segurança", "portal detector metal preço", "Transacional", "Médio", "Baixa", "seguranca.html", "Cotação"),
    ("Segurança", "detector metal segurança", "Informacional", "Médio", "Baixa", "seguranca.html", "Institucional"),
    ("Segurança", "detector metal aeroporto", "Informacional", "Baixo", "Baixa", "seguranca.html", "Nicho aeroporto"),
    ("Acessórios", "pinpointer garrett", "Transacional", "Médio", "Média", "acessorios.html", "Acessório popular"),
    ("Acessórios", "bobina detector de metal", "Informacional/Transacional", "Baixo", "Baixa", "acessorios.html", "Componente"),
    ("Local", "detector de metal brasília", "Transacional", "Baixo", "Baixa", "index.html", "Local SEO"),
    ("Local", "comprar detector de metal", "Transacional", "Alto", "Alta", "index.html", "Purchase intent"),
]

ws2.append(headers2)
style_header_row(ws2, 1, len(headers2))
ws2.row_dimensions[1].height = 30

for i, row in enumerate(general_kws, 1):
    ws2.append(list(row))
    style_data_row(ws2, i + 1, len(headers2), i % 2 == 1)

set_col_widths(ws2, [15, 35, 25, 15, 15, 18, 30])
freeze_top(ws2)
add_autofilter(ws2, len(headers2))

# ─── SHEET 3 ────────────────────────────────────────────────────────────────
ws3 = wb.create_sheet("Análise Competitiva")
ws3.sheet_properties.tabColor = "444444"

headers3 = [
    "Concorrente", "URL", "Produtos em Destaque",
    "Pontos Fortes", "Pontos Fracos", "Oportunidade para Garrett Brasil"
]

competitors = [
    ("Detector Pro", "www.detectorpro.com.br",
     "ACE Series, AT Pro",
     "Preço competitivo, envio rápido",
     "Pouca info técnica",
     "Conteúdo técnico mais detalhado"),
    ("Caça Tesouros", "www.cacatesouros.com.br",
     "Minelab, Garrett",
     "Variedade de marcas",
     "Sem foco Garrett",
     "Especialização Garrett exclusiva"),
    ("Metal Detector Brasil", "www.metaldetectorbrasil.com.br",
     "Diversas marcas",
     "Preço",
     "Design desatualizado",
     "UX/design superior"),
    ("Importados direto", "(vários)",
     "Produtos sem garantia",
     "Preço muito baixo",
     "Sem suporte/garantia",
     "Destaque garantia oficial Garrett"),
    ("Amazon.com.br", "www.amazon.com.br",
     "ACE Series",
     "Confiança, logística",
     "Sem especialização",
     "Atendimento especializado WA"),
]

ws3.append(headers3)
style_header_row(ws3, 1, len(headers3))
ws3.row_dimensions[1].height = 30

for i, row in enumerate(competitors, 1):
    ws3.append(list(row))
    style_data_row(ws3, i + 1, len(headers3), i % 2 == 1)

set_col_widths(ws3, [22, 30, 25, 28, 25, 35])
freeze_top(ws3)
add_autofilter(ws3, len(headers3))

# ─── SAVE ────────────────────────────────────────────────────────────────────
out = "C:/Users/info/OneDrive/Área de Trabalho/CLAUDE/garrett-brasil/keywords.xlsx"
wb.save(out)
print(f"Saved: {out}")
