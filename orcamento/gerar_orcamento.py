# -*- coding: utf-8 -*-
"""Gera o orcamento executivo detalhado - Projeto Jaqueline e Henrique."""
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

WB = openpyxl.Workbook()
WB.remove(WB.active)

FONT = "Arial"
BRL = 'R$ #,##0.00;[Red]-R$ #,##0.00;"-"'
NUM = '#,##0.00'

C_HEAD = "1F3B4D"
C_TITLE = "0F2027"
C_TOT = "D9E2EC"
C_EST = "FFF4CE"
C_OPT = "FBE4E4"

# 13 colunas, largura total ~214 unidades (~1.500 px): cabe inteiro a 100% numa tela 1920x1080.
# O link da cotação virou hyperlink no nome do fornecedor e a observação virou comentário de
# mouse na célula da descrição — nenhum conteúdo se perdeu, ver aba 19 para os links completos.
HEADERS = ["Item", "Ambiente", "Descrição / Especificação", "Ref. proj.", "Un", "Qtd",
           "R$ Unit Material", "R$ Total Material", "R$ Unit M.O.", "R$ Total M.O.",
           "R$ Total Item", "Fornecedor / Loja", "Base do preço"]
WIDTHS = [5, 16, 62, 8, 5, 8, 14, 15, 13, 14, 15, 26, 13]
LARGURA_MAX = 225  # unidades; acima disso a aba passa a exigir rolagem horizontal em 1920px

thin = Side(style="thin", color="B0BEC5")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

SHEETS = []  # (nome_aba, celula_total, rotulo_resumo, grupo)

DATA_HOJE = "01/08/2026"


def make_sheet(name, titulo, rows, resumo_label=None, grupo="PRINCIPAL"):
    ws = WB.create_sheet(name[:31])
    ws.sheet_view.showGridLines = False

    ws["A1"] = titulo
    ws["A1"].font = Font(name=FONT, size=13, bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor=C_TITLE)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(HEADERS))
    ws.row_dimensions[1].height = 26

    ws["A2"] = ("Cliente: Jaqueline e Henrique  |  Obra: São Caetano do Sul - SP  |  "
                "Projeto executivo de 14/07/2026  |  Cotações de " + DATA_HOJE)
    ws["A2"].font = Font(name=FONT, size=9, italic=True, color="44576A")
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(HEADERS))

    hr = 4
    for i, h in enumerate(HEADERS, start=1):
        c = ws.cell(row=hr, column=i, value=h)
        c.font = Font(name=FONT, size=10, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=C_HEAD)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[hr].height = 32

    r = hr + 1
    first = r
    n = 0
    for row in rows:
        if row[0] == "__SEC__":
            c = ws.cell(row=r, column=1, value=row[1])
            c.font = Font(name=FONT, size=10, bold=True, color="0F2027")
            for i in range(1, len(HEADERS) + 1):
                ws.cell(row=r, column=i).fill = PatternFill("solid", fgColor="EEF2F5")
                ws.cell(row=r, column=i).border = BORDER
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(HEADERS))
            r += 1
            continue
        amb, desc, ref, un, qtd, vmat, vmo, loja, link, base, obs = row
        n += 1
        ws.cell(row=r, column=1, value=n)
        ws.cell(row=r, column=2, value=amb)
        ws.cell(row=r, column=3, value=desc)
        ws.cell(row=r, column=4, value=ref)
        ws.cell(row=r, column=5, value=un)
        ws.cell(row=r, column=6, value=qtd)
        ws.cell(row=r, column=7, value=vmat)
        ws.cell(row=r, column=8, value="=F{0}*G{0}".format(r))
        ws.cell(row=r, column=9, value=vmo)
        ws.cell(row=r, column=10, value="=F{0}*I{0}".format(r))
        ws.cell(row=r, column=11, value="=H{0}+J{0}".format(r))
        ws.cell(row=r, column=12, value=loja)
        ws.cell(row=r, column=13, value=base)

        for i in range(1, len(HEADERS) + 1):
            c = ws.cell(row=r, column=i)
            c.border = BORDER
            c.font = Font(name=FONT, size=9)
            c.alignment = Alignment(vertical="top", wrap_text=(i in (3, 12)))
        ws.cell(row=r, column=6).number_format = NUM
        for i in (7, 8, 9, 10, 11):
            ws.cell(row=r, column=i).number_format = BRL

        # link da cotação vai no nome do fornecedor, para não gastar uma coluna inteira
        if link:
            cl = ws.cell(row=r, column=12)
            cl.hyperlink = link
            cl.font = Font(name=FONT, size=9, color="0563C1", underline="single")

        # observação vira comentário: aparece o triângulo vermelho e o texto ao passar o mouse
        if obs:
            cm = Comment(obs, "Orçamento")
            cm.width = 380
            cm.height = max(70, 20 + 13 * (len(obs) // 45 + 1))
            ws.cell(row=r, column=3).comment = cm

        if base and base.startswith("Estimativa"):
            ws.cell(row=r, column=13).fill = PatternFill("solid", fgColor=C_EST)
        r += 1

    last = r - 1
    tr = r
    ws.cell(row=tr, column=1, value="TOTAL")
    ws.merge_cells(start_row=tr, start_column=1, end_row=tr, end_column=7)
    for col, letra in ((8, "H"), (10, "J"), (11, "K")):
        ws.cell(row=tr, column=col, value="=SUM({0}{1}:{0}{2})".format(letra, first, last))
    for i in range(1, len(HEADERS) + 1):
        c = ws.cell(row=tr, column=i)
        c.font = Font(name=FONT, size=11, bold=True)
        c.fill = PatternFill("solid", fgColor=C_TOT)
        c.border = BORDER
        if i in (8, 10, 11):
            c.number_format = BRL
    ws.row_dimensions[tr].height = 22

    for i, w in enumerate(WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A5"
    assert sum(WIDTHS) <= LARGURA_MAX, "aba {0} larga demais: {1}".format(ws.title, sum(WIDTHS))

    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "4:4"

    if resumo_label:
        SHEETS.append((ws.title, tr, resumo_label, grupo))
    return ws


# ----------------------------------------------------------------------------
# 01 DEMOLICAO
# ----------------------------------------------------------------------------
make_sheet("01 DEMOLICAO", "01 · DEMOLIÇÃO E REMOÇÕES", [
    ("Área social", "Retirada completa da parede de drywall (incl. estrutura metálica, chapas e fiação a remanejar) para permitir acabamento contínuo do forro de gesso", "pág. 2", "m²", 6.0, 0, 95.0, "Empreiteiro local", "", "Estimativa", "Projeto exige retirada INTEGRAL da parede, não apenas parcial"),
    ("Geral", "Remoção de rodapé existente e preparo das paredes para rodapé embutido de 7 cm", "pág. 9-14", "m", 45.0, 0, 38.0, "Empreiteiro local", "", "Estimativa", "Rodapé embutido exige rasgo na alvenaria/drywall"),
    ("Geral", "Retirada de entulho até a caçamba (ensacamento e transporte interno)", "—", "vb", 1.0, 0, 900.0, "Empreiteiro local", "", "Estimativa", "Prédio: conferir horário de uso do elevador de serviço"),
    ("Geral", "Locação de caçamba 5 m³ com retirada (2 unidades)", "—", "un", 2.0, 580.0, 0, "Locadora local ABC", "", "Estimativa", "Valor médio praticado em São Caetano do Sul"),
    ("Geral", "Proteção de piso, esquadrias e áreas comuns durante a obra", "—", "vb", 1.0, 850.0, 450.0, "Empreiteiro local", "", "Estimativa", "Exigência da maioria dos condomínios"),
], "01 · Demolição e remoções")

# ----------------------------------------------------------------------------
# 02 ELETRICA
# ----------------------------------------------------------------------------
make_sheet("02 ELETRICA", "02 · ELÉTRICA", [
    ("__SEC__", "MÃO DE OBRA — PONTOS (contagem estimada sobre as plantas das pág. 6 e 7)"),
    ("Geral", "Ponto de tomada 2P+T baixa (H=0,30 m) e média (H=1,10 m), embutido em caixa 4x2", "pág. 6-7", "pt", 18.0, 0, 155.0, "Eletricista ABC", "", "Estimativa", "Faixa SP 2026: R$ 120 a R$ 200 por ponto comum"),
    ("Cozinha/Lav/Sacada/BWC", "Ponto de tomada 20 A em circuito dedicado (exigência da obs. da pág. 6)", "pág. 6-7", "pt", 10.0, 0, 235.0, "Eletricista ABC", "", "Estimativa", "Circuito dedicado custa mais que ponto comum"),
    ("Geral", "Ponto de tomada com medida especial 2P+T (alturas cotadas em planta: cabeceira 0,75 m, micro-ondas e torre 0,85 m, TV 1,00 e 1,45 m)", "pág. 7", "pt", 8.0, 0, 195.0, "Eletricista ABC", "", "Estimativa", "Alturas especiais exigem conferência com a marcenaria"),
    ("Geral", "Ponto de interruptor simples de 1, 2 e 3 teclas, embutido em caixa 4x2, H=1,10 m", "pág. 6-7", "pt", 12.0, 0, 150.0, "Eletricista ABC", "", "Estimativa", ""),
    ("Geral", "Ponto de luz no teto/forro e ponto de luz na parede (comandos A a S da planta)", "pág. 6", "pt", 19.0, 0, 160.0, "Eletricista ABC", "", "Estimativa", "Inclui os pontos que alimentam os perfis de LED"),
    ("Marcenaria", "Ponto de interruptor botão redondo embutido em marcenaria (acendimento dos LEDs)", "pág. 6", "pt", 6.0, 0, 185.0, "Eletricista ABC", "", "Estimativa", "Compatibilizar com o projeto de marcenaria"),
    ("Sala/Suíte", "Ponto de rede simples e ponto de televisão", "pág. 6-7", "pt", 4.0, 0, 190.0, "Eletricista ABC", "", "Estimativa", "2 pontos de rede + 2 pontos de TV"),
    ("Sala/Suíte", "Circuito elétrico dedicado para a condensadora do multi bi-split (23.000 BTU/h, 220 V)", "pág. 8", "pt", 1.0, 0, 480.0, "Eletricista ABC", "", "Estimativa", "Com multi-split é 1 circuito só, e não 2: a alimentação vai na condensadora e as evaporadoras são alimentadas pelo cabo de interligação. Ponto da sala já definido pela construtora — conferir bitola e se comporta a condensadora única"),
    ("Geral", "Revisão e adequação do quadro de distribuição (novos disjuntores e DR)", "—", "vb", 1.0, 0, 1150.0, "Eletricista ABC", "", "Estimativa", "Compatibilizar com os pontos existentes (obs. da pág. 6)"),
    ("__SEC__", "MATERIAL"),
    ("Geral", "Cabos flexíveis 750 V (1,5 / 2,5 / 4,0 e 6,0 mm²), eletrodutos, caixas 4x2 e 4x4, conduletes e fixação", "—", "vb", 1.0, 3200.0, 0, "Atacado elétrico ABC", "", "Estimativa", "Quantitativo fechado após levantamento de circuitos in loco"),
    ("Geral", "Disjuntores, DR, DPS e barramentos para o quadro", "—", "vb", 1.0, 1350.0, 0, "Atacado elétrico ABC", "", "Estimativa", ""),
    ("Geral", "Acabamentos: módulos de tomada 10 A / 20 A, interruptores e placas 4x2 e 4x4 (linha branca premium)", "—", "cj", 42.0, 68.0, 0, "Atacado elétrico ABC", "", "Estimativa", "Projeto não especifica a linha — confirmar padrão com o Jeferson"),
    ("Marcenaria", "Botão redondo de acionamento para embutir em marcenaria", "pág. 6", "un", 6.0, 95.0, 0, "Loja de iluminação", "", "Estimativa", ""),
], "02 · Elétrica")

# ----------------------------------------------------------------------------
# 03 HIDRAULICA
# ----------------------------------------------------------------------------
make_sheet("03 HIDRAULICA", "03 · HIDRÁULICA", [
    ("Cozinha", "Ponto de água fria e esgoto para lava-louças, H=0,40 m", "pág. 8", "pt", 2.0, 0, 390.0, "Encanador ABC", "", "Estimativa", "Passar pelo shaft se necessário (obs. da pág. 8)"),
    ("Lavanderia", "Ponto de água fria para tanque, H=1,15 m", "pág. 8", "pt", 1.0, 0, 390.0, "Encanador ABC", "", "Estimativa", ""),
    ("Lavanderia", "Ponto de água fria e esgoto para lava e seca, H=0,70 m", "pág. 8", "pt", 2.0, 0, 390.0, "Encanador ABC", "", "Estimativa", ""),
    ("BWCs", "Adequação de registros de gaveta e pressão para receber os acabamentos Deca", "pág. 30", "pt", 4.0, 0, 260.0, "Encanador ABC", "", "Estimativa", "Conferir a base já instalada antes de comprar o acabamento"),
    ("Geral", "Material hidráulico: tubos e conexões PPR/PVC, registros, sifões, flexíveis e vedação", "—", "vb", 1.0, 1150.0, 0, "Atacado hidráulico", "", "Estimativa", ""),
    ("Geral", "Teste de estanqueidade e fechamento dos rasgos", "—", "vb", 1.0, 180.0, 480.0, "Encanador ABC", "", "Estimativa", ""),
], "03 · Hidráulica")

# ----------------------------------------------------------------------------
# 04 GESSO
# ----------------------------------------------------------------------------
make_sheet("04 GESSO E FORRO", "04 · GESSO E FORRO", [
    ("Área social", "Forro de gesso acartonado com tabica de 3 cm, pé-direito 2,50 m", "pág. 4", "m²", 20.73, 92.0, 72.0, "Gesseiro ABC", "https://gessoemsaopaulo.com.br/blog/quanto-custa-forro-de-gesso-em-saopaulo/", "Estimativa", "Faixa SP 2026: R$ 160/m² instalado simples; com tabica sobe"),
    ("Suíte", "Forro de gesso acartonado com tabica de 3 cm, pé-direito 2,50 m", "pág. 4", "m²", 11.54, 92.0, 72.0, "Gesseiro ABC", "", "Estimativa", ""),
    ("Quarto 02", "Forro de gesso acartonado com tabica de 3 cm, pé-direito 2,50 m", "pág. 4", "m²", 10.00, 92.0, 72.0, "Gesseiro ABC", "", "Estimativa", "DENTRO do escopo do quarto de hóspedes (acabamento básico)"),
    ("Sacada", "Forro de gesso acartonado com tabica de 3 cm, pé-direito 2,50 m", "pág. 4", "m²", 3.01, 98.0, 78.0, "Gesseiro ABC", "", "Estimativa", "Área externa: prever chapa resistente à umidade (RU)"),
    ("BWC Suíte", "Forro de gesso acartonado com tabica de 3 cm, pé-direito existente", "pág. 4", "m²", 2.67, 98.0, 78.0, "Gesseiro ABC", "", "Estimativa", "Chapa RU"),
    ("BWC Social", "Forro de gesso acartonado com tabica de 3 cm, pé-direito existente", "pág. 4", "m²", 2.66, 98.0, 78.0, "Gesseiro ABC", "", "Estimativa", "Chapa RU"),
    ("Hall", "Forro de gesso acartonado, pé-direito existente", "pág. 4", "m²", 0.17, 92.0, 72.0, "Gesseiro ABC", "", "Estimativa", "Forro na cor Galho Seco (os demais são Branco Neve)"),
    ("Sala / Suíte", "Cortineiro iluminado conforme Detalhe 01, executado em gesso, com rasgo para fita de LED", "pág. 4", "m", 6.00, 130.0, 110.0, "Gesseiro ABC", "", "Estimativa", "2 trechos indicados na planta de gesso"),
    ("Geral", "Rasgos no forro para embutir os perfis de LED de 3 cm", "pág. 4-5", "m", 36.00, 22.0, 45.0, "Gesseiro ABC", "", "Estimativa", "Medidas exatas dos rasgos: conferir a planta de iluminação"),
    ("Geral", "Tratamento de juntas, massa, fita e lixamento para receber pintura", "—", "m²", 50.78, 16.0, 24.0, "Gesseiro ABC", "", "Estimativa", ""),
], "04 · Gesso e forro")

# ----------------------------------------------------------------------------
# 05 ILUMINACAO
# ----------------------------------------------------------------------------
make_sheet("05 ILUMINACAO", "05 · ILUMINAÇÃO", [
    ("__SEC__", "PERFIS E FITA DE LED NO GESSO — 20 W/m, 3000 K, IRC ≥ 80 (obs. da pág. 5)"),
    ("Geral", "Fita de LED 20 W/m, 3000 K, IRC ≥ 80, para os rasgos de gesso (jantar, cozinha/lavanderia, estar/corredor, sacada, suíte, quarto 02, 2 BWCs e 2 cortineiros)", "pág. 5", "m", 36.00, 78.0, 0, "André Iluminação / Nordecor", "https://www.andreiluminacao.com.br/fita-de-led/fita-led-20wm-dimerizavel-127v-3000k-irc80-240ledm-ip33-venda-a-metro-la-72735m-led-art", "Cotado", "Venda por metro; conferir se será dimerizável"),
    ("Geral", "Perfil de alumínio de 3 cm para embutir em gesso, com difusor leitoso", "pág. 5", "m", 36.00, 62.0, 0, "Loja de iluminação", "https://www.leroymerlin.com.br/perfil-de-led-slim-20mm-embutir-gesso-branco-kit-2x-1m-com-led-3-000k-20w-biv_1571485052", "Estimativa", "Projeto especifica perfis de 3 cm"),
    ("Geral", "Fonte/driver 12 V 100 W para fita de LED (720 W totais + folga de 25%)", "pág. 5", "un", 9.0, 165.0, 0, "Loja de iluminação", "", "Estimativa", "Prever local acessível para manutenção das fontes"),
    ("Geral", "Mão de obra de instalação de fita, perfil e fontes, com testes", "pág. 5", "m", 36.00, 0, 48.0, "Eletricista ABC", "", "Estimativa", ""),
    ("__SEC__", "LUMINÁRIAS DA TABELA DE ILUMINAÇÃO (pág. 5)"),
    ("Sala de jantar", "Lustre pendente Grape de teto, Starlux, dourado, para 16 lâmpadas G9 — instalar a 80 cm da mesa", "pág. 5", "un", 1.0, 891.0, 180.0, "Keluz / Mercado Livre", "https://www.keluz.com.br/pendente-grape-dourado-16xg9-starlux", "Cotado", "Preço promocional (de R$ 2.450,11 por R$ 891,00 no PIX) — confirmar antes de fechar. Instalar só depois que a mesa chegar (obs. pág. 5)"),
    ("Sala de jantar", "Lâmpada G9 3000 K para o pendente Grape", "pág. 5", "un", 16.0, 19.0, 0, "Loja de iluminação", "", "Estimativa", ""),
    ("Suíte", "Arandela bola de vidro 15 cm, ref. 494, G9, preta, Megalux — instalar a 105 cm do chão", "pág. 5", "un", 2.0, 265.0, 150.0, "Megalux", "", "Estimativa", ""),
    ("Suíte", "Lâmpada halopin G9 3000 K para as arandelas", "pág. 5", "un", 2.0, 19.0, 0, "Loja de iluminação", "", "Estimativa", ""),
    ("Geral", "Luminária de embutir no frame, 3000 K, IRC ≥ 80 (obs.: todas as de embutir são no frame)", "pág. 5", "un", 10.0, 168.0, 55.0, "Loja de iluminação", "", "Estimativa", "Quantidade a confirmar na planta de iluminação em escala"),
], "05 · Iluminação")

# ----------------------------------------------------------------------------
# 06 PISOS E REVESTIMENTOS
# ----------------------------------------------------------------------------
make_sheet("06 PISOS E REVEST", "06 · PISOS E REVESTIMENTOS", [
    ("__SEC__", "PISOS — quantidades da pág. 15, já com 15% de perda aplicada pelo projeto"),
    ("Social / Suíte / Qto 02", "Porcelanato Natural Bosco Bétula 20x121 cm, DAMME — 52,89 m² / 25 cx de 2,19 m² (HIPÓTESE A, conforme paginação da pág. 3)", "pág. 3 e 15", "cx", 25.0, 166.35, 0, "Construmarques", "https://www.construmarques.com.br/pisos-e-revestimentos/porcelanatos/porcelanatos-externos", "Cotado", "ATENÇÃO: divergência de especificação — ver aba PREMISSAS. A hipótese B (Eliane 84x84) está na aba 18"),
    ("BWC Suíte", "Porcelanato Acetinado Areia 84x84 cm, ELIANE — 3,08 m² / 2 cx de 2,12 m²", "pág. 15", "cx", 2.0, 133.56, 0, "Telhanorte", "https://www.telhanorte.com.br/porcelanato-areia-acetinado-84x84cm-retificado-caixa-2-12m2-eliane-2513811/p", "Cotado", "R$ 63,00/m²"),
    ("BWC Social", "Porcelanato Acetinado Travertino Clássico Satin 80x80 cm, BIANCOGRES — 3,07 m² / 2 cx de 2,60 m²", "pág. 15", "cx", 2.0, 207.74, 0, "Casa Rossi", "https://www.casarossi.com.br/pisos-e-revestimentos/porcelanatos/acetinado/porcelanato-retificado-biancogres-80x80cm-acetinado-travertino-classico-satin-2-60m", "Cotado", "R$ 79,90/m²; com desconto cai para R$ 181,74/cx"),
    ("Cozinha / Sacada", "Porcelanato Acetinado Dorcia Terrazzo Beige Satin 100x100 cm, BIANCOGRES — 4,72 m² / 2 cx de 3,00 m²", "pág. 15", "cx", 2.0, 315.0, 0, "Joli / Telhanorte", "https://www.joli.com.br/porcelanato-100x100-dorcia-terrazzo-beige-satin-cx3-00m2-biancogres/p", "Estimativa", "Loja não publica o preço; faixa de mercado R$ 95 a R$ 115/m²"),
    ("__SEC__", "REVESTIMENTOS DE PAREDE — quantidades das pág. 15 e 16"),
    ("BWC Suíte / Suíte", "Porcelanato Bosco Bétula 20x121 cm, DAMME, em parede — 5,31 m² / 3 cx", "pág. 15", "cx", 3.0, 166.35, 0, "Construmarques", "https://www.construmarques.com.br/pisos-e-revestimentos/porcelanatos/porcelanatos-externos", "Cotado", "Tabela rotula como BWC Suíte; vistas 21/22 e pág. 24 (revestir lateral da parede da cabeceira) confirmam uso em parede"),
    ("BWC Suíte", "Porcelanato Acetinado Areia 84x84 cm, ELIANE, em parede — 13,39 m² / 7 cx", "pág. 15", "cx", 7.0, 133.56, 0, "Telhanorte", "https://www.telhanorte.com.br/porcelanato-areia-acetinado-84x84cm-retificado-caixa-2-12m2-eliane-2513811/p", "Cotado", ""),
    ("BWC Social", "Porcelanato Acetinado Travertino Clássico Satin 80x80 cm, BIANCOGRES, em parede — 13,39 m² / 6 cx", "pág. 15", "cx", 6.0, 207.74, 0, "Casa Rossi", "https://www.casarossi.com.br/pisos-e-revestimentos/porcelanatos/acetinado/porcelanato-retificado-biancogres-80x80cm-acetinado-travertino-classico-satin-2-60m", "Cotado", "Tabela rotula como BWC Social — confere com a vista 26"),
    ("BWC Social", "Revestimento Ripa Cimento Acetinado 45x90 cm, BIANCOGRES — 5,31 m² / 3 cx de 2,00 m²", "pág. 16", "cx", 3.0, 140.82, 0, "Leroy Merlin", "https://www.leroymerlin.com.br/revestimento-interno-amadeirado-cinza-acetinado-borda-reta-45x90cm-ripa-cimento-biancogres_92035475", "Cotado", "R$ 70,41/m²"),
    ("__SEC__", "INSUMOS E MÃO DE OBRA DE ASSENTAMENTO"),
    ("Geral", "Argamassa colante ACIII saco 20 kg (consumo de 5 kg/m² em 101 m²)", "—", "sc", 26.0, 46.0, 0, "Leroy / Telhanorte", "", "Estimativa", ""),
    ("Geral", "Rejunte acrílico premium para junta de 1 mm (porcelanato retificado)", "—", "un", 8.0, 72.0, 0, "Leroy / Telhanorte", "", "Estimativa", "Definir a cor com o projeto"),
    ("Geral", "Nivelador de piso (clips e cunhas) e espaçadores — indispensável no formato 100x100 e 20x121", "—", "kit", 1.0, 380.0, 0, "Leroy / Telhanorte", "", "Estimativa", ""),
    ("Geral", "Assentamento de piso porcelanato de grande formato (52,89 + 3,08 + 3,07 + 4,72 m²)", "pág. 3", "m²", 63.76, 0, 92.0, "Assentador ABC", "", "Estimativa", "Paginação específica (20x121 amadeirado) encarece a mão de obra"),
    ("Geral", "Assentamento de revestimento em parede, com paginação e recortes (5,31 + 13,39 + 13,39 + 5,31 m²)", "pág. 15-16", "m²", 37.40, 0, 118.0, "Assentador ABC", "", "Estimativa", "Vistas 19 a 26 indicam início de paginação — seguir rigorosamente"),
    ("Geral", "Regularização e preparo de contrapiso antes do assentamento", "—", "m²", 63.76, 18.0, 32.0, "Assentador ABC", "", "Estimativa", "Confirmar nível do contrapiso entregue pela construtora"),
], "06 · Pisos e revestimentos")

# ----------------------------------------------------------------------------
# 07 PINTURA
# ----------------------------------------------------------------------------
make_sheet("07 PINTURA", "07 · PINTURA", [
    ("Geral", "Tinta acrílica Suvinil Toque Fosco Completo, cor Papel de Presente, lata 18 L (paredes da área social, suíte, quarto 02 e sacada)", "pág. 9-14", "lata", 2.0, 599.90, 0, "Tintacon / Marajá Tintas", "https://www.tintacon.com.br/produto/acrilico-fosco-completo-18l-premium-suvinil", "Cotado", "Rendimento de até 150 m² por demão; 2 demãos previstas"),
    ("Sala / Hall", "Tinta acrílica Suvinil Toque Fosco Completo, cor Galho Seco, galão 3,6 L", "pág. 9-14", "gl", 2.0, 179.90, 0, "Tintacon / Marajá Tintas", "https://www.tintacon.com.br/produto/acrilico-fosco-completo-18l-premium-suvinil", "Estimativa", "Galho Seco aparece nas vistas 01, 04, 05, 09, 10, 27 e 28 e no forro do hall"),
    ("Geral", "Tinta acrílica Suvinil, cor Branco Neve, lata 18 L, para o forro de gesso (50,78 m²)", "pág. 4", "lata", 1.0, 599.90, 0, "Hartz Tintas", "https://www.hartztintas.com.br/tinta-acrilico-fosco-completo-branco-neve-18-litros/branco", "Cotado", ""),
    ("Portas", "Esmalte acabamento branco para as portas do quarto 02, BWCs, suíte e sacada, galão 3,6 L", "pág. 9-14", "gl", 2.0, 215.0, 0, "Tintacon / Marajá Tintas", "", "Estimativa", "6 folhas de porta em esmalte branco"),
    ("Porta de entrada", "Esmalte acabamento Galho Seco para a porta de entrada, galão 3,6 L", "pág. 9 (V.01)", "gl", 1.0, 235.0, 0, "Tintacon / Marajá Tintas", "", "Estimativa", "Cor exclusiva da porta de entrada"),
    ("Geral", "Massa corrida acrílica 25 kg para preparo das paredes", "—", "sc", 4.0, 118.0, 0, "Leroy / Telhanorte", "", "Estimativa", ""),
    ("Geral", "Selador acrílico 18 L e fundo preparador", "—", "lata", 1.0, 285.0, 0, "Leroy / Telhanorte", "", "Estimativa", ""),
    ("Geral", "Lixas, fitas crepe, lonas, rolos e pincéis", "—", "vb", 1.0, 480.0, 0, "Leroy / Telhanorte", "", "Estimativa", ""),
    ("Geral", "Mão de obra de pintura de paredes: massa, lixamento, selador e 2 demãos", "pág. 9-14", "m²", 108.50, 0, 46.0, "Pintor ABC", "", "Estimativa", "Área estimada de parede; conferir in loco"),
    ("Geral", "Mão de obra de pintura do forro de gesso, 2 demãos", "pág. 4", "m²", 50.78, 0, 38.0, "Pintor ABC", "", "Estimativa", ""),
    ("Portas", "Mão de obra de pintura de porta em esmalte (lixamento, fundo e 2 demãos), por folha", "pág. 9-14", "un", 7.0, 0, 320.0, "Pintor ABC", "", "Estimativa", "6 portas internas + porta de entrada"),
    ("Geral", "Rodapé embutido na parede de 7 cm — fornecimento do perfil e execução do embutimento", "pág. 9-14", "m", 45.00, 78.0, 92.0, "Marceneiro / Gesseiro", "", "Estimativa", "Detalhe recorrente em quase todas as vistas; exige rasgo e acabamento"),
], "07 · Pintura e rodapé")

# ----------------------------------------------------------------------------
# 08 MARMORARIA
# ----------------------------------------------------------------------------
make_sheet("08 MARMORARIA", "08 · MARMORARIA", [
    ("__SEC__", "QUARTZO STELLAR (pág. 18)"),
    ("Cozinha / Lavanderia", "Bancada em Quartzo Stellar com saia de 4 cm e sóculo de 10 cm — área desenvolvida estimada", "pág. 18", "m²", 2.60, 1150.0, 460.0, "Marmoraria ABC", "https://blog.mistermarmoraria.com.br/pt/quartzo-e-quartzito/comparando-bancadas-em-quartzo-precos-e-vantagens", "Estimativa", "Medida final só após a marcenaria pronta (medição in loco)"),
    ("Lavanderia", "Tampo móvel para o tanque, em Quartzo Stellar", "pág. 18", "m²", 0.18, 1150.0, 520.0, "Marmoraria ABC", "", "Estimativa", "Peça pequena: marmorarias costumam cobrar mínimo de 0,50 m²"),
    ("Cozinha", "Bancada da ilha em Quartzo Stellar com saia de 5 cm — área desenvolvida estimada", "pág. 18", "m²", 2.40, 1150.0, 460.0, "Marmoraria ABC", "", "Estimativa", "Prever furo para a torre de tomadas redonda de 6 cm"),
    ("__SEC__", "QUARTZO PURE WHITE (pág. 19 e pág. 3)"),
    ("BWC Social", "Bancada em Quartzo Pure White com saia de 6 cm", "pág. 19", "m²", 0.75, 1180.0, 470.0, "Marmoraria ABC", "", "Estimativa", ""),
    ("BWC Suíte", "Bancada em Quartzo Pure White com saia de 6 cm", "pág. 19", "m²", 0.75, 1180.0, 470.0, "Marmoraria ABC", "", "Estimativa", ""),
    ("BWCs", "Nicho em Quartzo Pure White (1 por banheiro)", "pág. 19", "m²", 0.60, 1180.0, 520.0, "Marmoraria ABC", "", "Estimativa", "Nichos detalhados nas vistas frontais e cortes da pág. 19"),
    ("Soleiras", "Soleira em Quartzo Pure White", "pág. 3", "m²", 0.27, 1180.0, 420.0, "Marmoraria ABC", "", "Estimativa", "2 soleiras indicadas na paginação de piso"),
    ("__SEC__", "RECORTES E ACABAMENTOS (cobrados à parte pelas marmorarias)"),
    ("Cozinha", "Recorte para cuba de embutir undermount 40x40 cm, com polimento da borda", "pág. 18", "un", 1.0, 0, 420.0, "Marmoraria ABC", "", "Estimativa", ""),
    ("Lavanderia", "Recorte para o tanque de embutir Hera Compact 19", "pág. 18", "un", 1.0, 0, 420.0, "Marmoraria ABC", "", "Estimativa", ""),
    ("Cozinha", "Recorte para cooktop de indução 4 bocas", "pág. 18", "un", 1.0, 0, 330.0, "Marmoraria ABC", "", "Estimativa", ""),
    ("BWCs", "Recorte para cuba redonda de embutir 30 cm", "pág. 19", "un", 2.0, 0, 380.0, "Marmoraria ABC", "", "Estimativa", ""),
    ("Geral", "Furos para torneiras, dosador de detergente e torre de tomada", "pág. 18-19", "un", 6.0, 0, 95.0, "Marmoraria ABC", "", "Estimativa", ""),
    ("Geral", "Transporte, içamento e instalação das peças", "—", "vb", 1.0, 0, 950.0, "Marmoraria ABC", "", "Estimativa", ""),
], "08 · Marmoraria")

# ----------------------------------------------------------------------------
# 09 MARCENARIA
# ----------------------------------------------------------------------------
MARC_OBS = "Metro linear estimado a partir das vistas em escala 1/25 — medição final in loco pelo marceneiro. Valor por ml já inclui MDF, ferragens, corrediças, dobradiças, puxadores, montagem e ajustes (split material/M.O. de 70/30 aplicado aqui)"
def marc(amb, desc, ref, ml, preco_ml, obs=MARC_OBS):
    return (amb, desc, ref, "ml", ml, round(preco_ml * 0.70, 2), round(preco_ml * 0.30, 2),
            "Marcenaria ABC", "https://www.estillodesign.com.br/blog-valor-m2-moveis-planejados.html", "Estimativa", obs)

make_sheet("09 MARCENARIA", "09 · MARCENARIA — MDF Duratex linha Sense Off White Suave + Tauari Guararapes, internas brancas", [
    ("__SEC__", "AMBIENTES (faixa SP 2026 para padrão médio: R$ 3.500 a R$ 9.000 por metro linear)"),
    marc("Cozinha / Lavanderia", "Marcenaria da cozinha e lavanderia: armários inferiores e superiores, nichos de geladeira, lava-louças, lava e seca, robô aspirador, forno e depurador, gavetas, puxadores chanfro 45° e passante", "pág. 18 e 21", 3.60, 4500.0),
    marc("Cozinha", "Marcenaria da ilha: gavetas, nicho de micro-ondas com furo para tomada, puxadores cava e chanfro 45°, LED 10 W/m", "pág. 18 e 22", 2.20, 4500.0),
    marc("Sala de estar", "Painel de TV com frisos negativos de 1 cm, rack, prateleira com borda arredondada, porta mimetizada e furo para fiação", "pág. 22", 3.00, 4200.0),
    marc("Sala de jantar", "Canto alemão com banco baú, prateleiras com LED embutido, espelho, portas com ripado vazado de 2 cm e cabideiros redondos", "pág. 23", 3.50, 4000.0),
    marc("Sacada", "Marcenaria da churrasqueira com caixa do exaustor, gavetas e mesa com rodinha — compatibilizar com bancada e exaustor existentes", "pág. 23", 2.60, 4000.0),
    marc("Suíte", "Guarda-roupa: maleiros, cabideiros, gavetas, gavetas sapateira, nichos, puxadores cava e chanfro 45°, profundidade 0,60 m", "pág. 24", 3.20, 4200.0),
    marc("Suíte", "Cabeceira com LED 10 W/m, painel de TV com ripas de 2 cm e penteadeira com espelho inclinável e gavetas", "pág. 24", 3.80, 3800.0),
    marc("BWC Social", "Gabinete e espelheira: nichos de 0,15 m, prateleira com fita de LED em perfil U, suporte de papel higiênico embutido, espelho, gaveta", "pág. 20", 1.20, 4000.0),
    marc("BWC Suíte", "Gabinete e espelheira: nichos de 0,15 m, prateleira com fita de LED em perfil U, suporte de papel higiênico embutido, espelho, gaveta", "pág. 20", 1.20, 4000.0),
    marc("Quarto 02", "Mesa de escritório com profundidade de 0,50 m, gavetas com puxador chanfro 45° topo, prateleira de 0,30 m com borda arredondada e nicho", "pág. 25", 2.00, 3800.0,
         "ITEM DENTRO DO ESCOPO DO QUARTO DE HÓSPEDES (a 'mesa' solicitada). Guarda-roupa e cabeceira do mesmo ambiente estão na aba 17 (opcional)"),
    ("__SEC__", "INSUMOS COMPLEMENTARES DA MARCENARIA"),
    ("Marcenaria", "Fita de LED 10 W/m, 3000 K, para embutir na marcenaria (BWCs, cozinha, ilha, jantar, sacada, suíte e quarto 02)", "pág. 20-25", "m", 25.0, 62.0, 38.0, "Loja de iluminação", "", "Estimativa", "Perfil 'U' para fixação da fita já previsto nas prateleiras"),
    ("Marcenaria", "Perfil 'U' de alumínio para fixação da fita de LED nas prateleiras", "pág. 20-25", "m", 25.0, 48.0, 0, "Loja de iluminação", "", "Estimativa", ""),
    ("Marcenaria", "Fonte/driver 12 V 60 W para os LEDs da marcenaria", "pág. 20-25", "un", 5.0, 125.0, 0, "Loja de iluminação", "", "Estimativa", ""),
    ("Suíte / Quarto 02", "Tecido linho cinza claro para estofamento da cabeceira da suíte", "pág. 24", "m", 6.0, 185.0, 130.0, "Tapeçaria ABC", "", "Estimativa", "A cabeceira do quarto 02 está fora do escopo (aba 17)"),
    ("Sala de jantar", "Tecido bouclé bege para encosto e assento do banco baú do canto alemão", "pág. 23", "m", 8.0, 195.0, 130.0, "Tapeçaria ABC", "", "Estimativa", ""),
], "09 · Marcenaria")

# ----------------------------------------------------------------------------
# 10 VIDRACARIA
# ----------------------------------------------------------------------------
make_sheet("10 VIDRACARIA", "10 · VIDRAÇARIA E ESPELHOS", [
    ("BWC Suíte", "Box de correr em vidro temperado incolor 8 mm, com ferragens — conforme detalhe da pág. 17", "pág. 17", "un", 1.0, 720.0, 280.0, "Vidraçaria ABC", "", "Estimativa", "Medidas finais só após o revestimento assentado"),
    ("BWC Social", "Box de correr em vidro temperado incolor 8 mm, com ferragens — conforme detalhe da pág. 17", "pág. 17", "un", 1.0, 720.0, 280.0, "Vidraçaria ABC", "", "Estimativa", ""),
    ("BWC Social", "Espelho 4 mm com bisotê para a espelheira da marcenaria", "pág. 20", "m²", 0.80, 420.0, 130.0, "Vidraçaria ABC", "", "Estimativa", "Prever iluminação de espelho H=1,10 m (pág. 7)"),
    ("BWC Suíte", "Espelho 4 mm com bisotê para a espelheira da marcenaria", "pág. 20", "m²", 0.80, 420.0, 130.0, "Vidraçaria ABC", "", "Estimativa", "Prever iluminação de espelho H=0,78 m (pág. 7)"),
    ("Suíte", "Espelho da penteadeira, inclinável, conforme vista superior da pág. 24", "pág. 24", "un", 1.0, 520.0, 160.0, "Vidraçaria ABC", "", "Estimativa", "Mecanismo de inclinação a definir com o marceneiro"),
    ("Sala de jantar", "Espelho do canto alemão", "pág. 23", "m²", 0.96, 420.0, 140.0, "Vidraçaria ABC", "", "Estimativa", ""),
], "10 · Vidraçaria e espelhos")

# ----------------------------------------------------------------------------
# 11 METAIS E LOUCAS
# ----------------------------------------------------------------------------
make_sheet("11 METAIS E LOUCAS", "11 · METAIS E LOUÇAS", [
    ("__SEC__", "COZINHA E LAVANDERIA (pág. 18 e 28)"),
    ("Cozinha", "Cuba de embutir Tramontina Design Collection Quadrum 40 U, aço inox acetinado, 40x40 cm", "pág. 18 e 28", "un", 1.0, 1615.0, 0, "Tramontina Store", "https://www.tramontina.com.br/cuba-de-embutir-tramontina-design-collection-quadrum-40-u-em-aco-inox-com-acabamento-acetinado-40x40-cm/94005112.html", "Cotado", "R$ 1.700,00 com 5% de desconto à vista = R$ 1.615,00"),
    ("Cozinha", "Torneira monocomando giratória de filtro, Bela Metais, modelo Ibiza cromada", "pág. 18 e 28", "un", 1.0, 890.0, 0, "Bela Metais", "", "Estimativa", "Projeto indica cupom VIVIPEREIRA — confirmar validade"),
    ("Cozinha", "Dosador para detergente embutido, inox 500 ml, modelo Flat cromado", "pág. 18 e 28", "un", 1.0, 195.0, 0, "Bela Metais", "", "Estimativa", "Cupom VIVIPEREIRA"),
    ("Lavanderia", "Tanque de embutir Tramontina Hera Compact 19, inox 304, 40x35 cm", "pág. 18 e 28", "un", 1.0, 1450.0, 0, "Tramontina Store", "https://www.tramontina.com.br/tanque-de-encaixe-tramontina-hera-compact-19-em-aco-inox-escovado-40x35-cm/94404107.html", "Estimativa", "Loja não publicou o preço da versão sem tábua"),
    ("Lavanderia", "Torneira de parede, Pingoo, modelo Capivari prata", "pág. 18 e 28", "un", 1.0, 335.0, 0, "Pingoo.casa", "https://www.pingoo.casa/", "Estimativa", "Cupom VIVIPEREIRA"),
    ("Lavanderia", "Varal mágico 70 cm", "pág. 28", "un", 1.0, 189.0, 0, "Mercado Livre", "", "Estimativa", ""),
    ("__SEC__", "BWC SOCIAL E BWC SUÍTE (pág. 19 e 30)"),
    ("BWCs", "Cuba redonda de embutir 30 cm, branca, linha Slim — Deca", "pág. 19 e 30", "un", 2.0, 395.0, 0, "Deca", "", "Estimativa", ""),
    ("BWCs", "Torneira monocomando baixa para banheiro, inox, Bela Metais, modelo Adda escovada", "pág. 19 e 30", "un", 2.0, 625.0, 0, "Bela Metais", "", "Estimativa", "Cupom VIVIPEREIRA"),
    ("BWCs", "Vaso sanitário monobloco Painita, Pingoo, branco, com assento soft close", "pág. 31", "un", 2.0, 527.25, 0, "Calçadão / Bom Preço", "https://www.leroymerlin.com.br/vaso-sanitario-monobloco-painita-pingoo-casa-branco_1571804407", "Cotado", "De R$ 703,12 por R$ 527,25"),
    ("BWCs", "Chuveiro ducha Acqua Century Digital 7500 W, branco/cromado, Lorenzetti, 220 V", "pág. 30", "un", 2.0, 999.90, 0, "Leroy Merlin", "https://www.leroymerlin.com.br/chuveiro-lorenzetti-acqua-century-digital-220v-7500w-7510628_1571781725", "Cotado", "Conferir a voltagem disponível no apartamento (obs. da pág. 31)"),
    ("BWCs", "Acabamento para registro de gaveta e pressão, linha Black Deca, cromado", "pág. 30", "cj", 2.0, 345.0, 0, "Deca", "", "Estimativa", "Conferir a base já instalada antes de comprar (obs. do próprio projeto)"),
    ("BWCs", "Papeleira Docol Flat, ônix inox escovado", "pág. 30", "un", 2.0, 325.0, 0, "Docol", "", "Estimativa", ""),
    ("BWCs", "Porta-toalha inox redondo cromado, toalheiro argola metal", "pág. 30", "un", 2.0, 98.0, 0, "Amazon", "", "Estimativa", ""),
    ("BWCs", "Toalheiro barra simples 50 cm, cromado", "pág. 30", "un", 2.0, 115.0, 0, "Amazon", "", "Estimativa", ""),
    ("__SEC__", "INSTALAÇÃO"),
    ("Geral", "Instalação de louças, metais, cubas, tanque e chuveiros, com vedação e testes", "—", "pç", 18.0, 0, 255.0, "Encanador ABC", "", "Estimativa", ""),
], "11 · Metais e louças")

# ----------------------------------------------------------------------------
# 12 ELETRODOMESTICOS
# ----------------------------------------------------------------------------
make_sheet("12 ELETRODOMESTICOS", "12 · ELETRODOMÉSTICOS E ELETRÔNICOS", [
    ("Cozinha", "Geladeira Electrolux Frost Free Duplex Inverse 490 L, Efficient com AutoSense, inox (IB7S)", "pág. 21 e 27", "un", 1.0, 4065.43, 0, "Buscapé (menor preço)", "https://www.buscape.com.br/geladeira/geladeira-electrolux-ib7s-frost-free-inverse-490-litros-cor-inox", "Cotado", "Nicho de geladeira previsto na marcenaria (pág. 21). Dimensões: 189,5 x 69,9 x 74,9 cm — CONFERIR contra o nicho"),
    ("Cozinha", "Cooktop de indução 4 bocas Electrolux Unicook, vidro preto, 220 V (IE60P)", "pág. 18 e 27", "un", 1.0, 2669.0, 0, "Buscapé (menor preço)", "https://www.buscape.com.br/fogao/cooktop-electrolux-unicook-ie60p-4-bocas-acendimento-superautomatico", "Cotado", "Ponto 220 V previsto a H=0,85 m (pág. 7). Indução exige panelas ferromagnéticas"),
    ("Cozinha", "Forno elétrico de embutir Electrolux 50 L Efficient com PerfectCook360, preto (OE4EH)", "pág. 21 e 27", "un", 1.0, 1699.20, 0, "Buscapé (menor preço)", "https://www.buscape.com.br/forno/forno-de-embutir-eletrico-electrolux-50-l-oe4eh", "Cotado", "Ponto 127 V a H=0,85 m (pág. 7) — versão 127 V. Nicho: 45,6 x 59,6 x 61,3 cm"),
    ("Cozinha", "Lava-louças Electrolux 10 serviços, inox, com função Higienizar Compras (LL10X)", "pág. 21 e 27", "un", 1.0, 3609.78, 0, "Buscapé (menor preço)", "https://www.buscape.com.br/lava-loucas/lava-loucas-10-servicos-electrolux-ll10x-inox", "Cotado", "Nicho previsto. Dimensões 84,5 x 44,8 x 61 cm. Ponto AF+esgoto a H=0,40 m"),
    ("Cozinha", "Depurador de ar Fischer Slim de embutir 60 cm, frontal inox", "pág. 21", "un", 1.0, 762.21, 0, "Buscapé (menor preço)", "https://www.buscape.com.br/coifa-depurador-ar/depurador-de-ar-fischer-slim-60cm", "Cotado", "Nicho para depurador na marcenaria; ponto a H=1,70 m (pág. 7)"),
    ("Cozinha", "Micro-ondas Philco 28 L Limpa Fácil 1100 W, preto (PMO30P)", "pág. 22 e 27", "un", 1.0, 921.11, 0, "Magazine Luiza / Casas Bahia", "https://www.casasbahia.com.br/micro-ondas-philco-28-litros-limpa-facil-1100w-preto-pmo30p-127v/p/1576052602", "Cotado", "Nicho na marcenaria da ilha, com furo para tomada (pág. 22). Ponto a H=0,85 m"),
    ("Lavanderia", "Lava e seca 11 kg / 7 kg Midea HealthGuard Slim, titanium, conectada (MF201D11)", "pág. 21 e 27", "un", 1.0, 3550.0, 0, "Leroy Merlin / Midea", "https://www.leroymerlin.com.br/lava-e-seca-midea-slim-healthguard-11kg-7kg-titanium-conectada-com-funcao-turbo-mf201d11_1572478200", "Estimativa", "Lojas não publicaram o preço na consulta; faixa de mercado R$ 3.200 a R$ 3.900. Ponto AF+esgoto a H=0,70 m"),
    ("Lavanderia", "Robô aspirador Xiaomi Robot Vacuum H50, com base de autoesvaziamento, branco, bivolt (BHR08GUEU)", "pág. 27 (alterado)", "un", 1.0, 2248.12, 0, "Amazon / Nissei", "https://www.amazon.com.br/Aspirador-Vacuum-Autoesvaziamento-Branco-BHR08GUEU/dp/B0GYW68HVQ", "Cotado", "SUBSTITUI o Xiaomi S20+ do projeto, por decisão do cliente. CONFERIR o nicho do robô na marcenaria (pág. 18 e 21) contra a base de autoesvaziamento, que é maior"),
    ("Sala de TV / Suíte", "Smart TV Samsung 50 polegadas Crystal UHD 4K (linha U8100F)", "pág. 26", "un", 2.0, 1899.0, 0, "Amazon", "https://www.samsung.com/br/tvs/uhd-4k-tv/u8600f-50-inch-crystal-uhd-4k-smart-tv-un50u8600fgxzd/", "Cotado", "Furos para fiação previstos no painel da sala (pág. 22) e da suíte (pág. 24)"),
    ("Geral", "Instalação e ligação dos embutidos (lava-louças, lava e seca, cooktop, forno, depurador e micro-ondas)", "—", "un", 6.0, 0, 265.0, "Instalador ABC", "", "Estimativa", "Conferir voltagens antes da compra (obs. expressa da pág. 31)"),
    ("Geral", "Instalação e fixação das 2 Smart TVs nos painéis de marcenaria", "—", "un", 2.0, 180.0, 190.0, "Instalador ABC", "", "Estimativa", "Suporte incluso no material"),
], "12 · Eletrodomésticos e eletrônicos")

# ----------------------------------------------------------------------------
# 13 AR-CONDICIONADO
# ----------------------------------------------------------------------------
make_sheet("13 AR-CONDICIONADO", "13 · AR-CONDICIONADO — Fujitsu Airstage multi bi-split, quente e frio (1 condensadora, 2 evaporadoras)", [
    ("Área social + Suíte", "Kit multi bi-split inverter Fujitsu Airstage, quente e frio, 220 V: 1 condensadora AOBG24LAT3 de 23.000 BTU/h + 1 evaporadora hi-wall de 18.000 (área social) + 1 evaporadora hi-wall de 9.000 (suíte)", "pág. 8 (alterado)", "cj", 1.0, 12900.0, 0, "CentralAr", "https://www.centralar.com.br/p/ar-condicionado-multi-bi-split-fujitsu-inverter-1x9000-1x18000-btus-hw-220v-quente-frio-1f-aobg24lat3", "Estimativa", "A loja não publica o preço. Dois splits individuais R-32 sairiam por R$ 9.080 em equipamento — o multi custa mais, e a contrapartida é ocupar um único espaço de condensadora. Não cabe usar a condensadora de 18.000 (AOBG18LAC2): ela só aceita evaporadoras somando entre 14.000 e 24.000 BTU/h, e aqui a soma é 27.000"),
    ("Área social + Suíte", "Instalação do sistema multi: fixação das 2 evaporadoras e da condensadora, interligação frigorígena e elétrica, vácuo, carga e testes", "pág. 8", "cj", 1.0, 0, 2900.0, "Instalador ABC", "", "Estimativa", "Multi-split custa mais para instalar que dois splits individuais: são duas linhas frigorígenas independentes convergindo numa única condensadora"),
    ("Área social + Suíte", "Tubulação frigorígena excedente (além dos 3 m inclusos), com isolamento — 2 linhas independentes", "pág. 8", "m", 12.0, 95.0, 0, "Instalador ABC", "", "Estimativa", "Faixa de mercado 2026: R$ 70 a R$ 120 por metro adicional. Metragem real só sai medindo a distância de cada evaporadora até a condensadora"),
    ("Geral", "Suportes da condensadora, infra de dreno, canaleta e acabamento", "pág. 8", "vb", 1.0, 850.0, 0, "Instalador ABC", "", "Estimativa", ""),
    ("Geral", "Compatibilização das evaporadoras com o forro de gesso e a marcenaria", "pág. 4 e 8", "vb", 1.0, 0, 380.0, "Instalador ABC", "", "Estimativa", "Conferir as dimensões das evaporadoras Fujitsu contra os pontos da pág. 8 e contra o forro antes de fechar o gesso"),
    ("Área social", "DIMENSIONAMENTO CONFERIDO — 18.000 BTU/h para a área social não é exagero (linha informativa, sem custo)", "pág. 8", "vb", 1.0, 0, 0, "—", "", "Cálculo", "Carga térmica da área social (20,73 m², pé-direito 2,50 m): base de 20,73 m² x 700 BTU/h·m² = 14.511 · cozinha integrada (forno elétrico 50 L, cooktop, geladeira 490 L) = +2.500 · ocupação acima de 2 pessoas = +1.800. Total estimado ~18.800 BTU/h. Um equipamento de 12.000 ficaria claramente subdimensionado num ambiente que integra estar, jantar e cozinha"),
], "13 · Ar-condicionado")

# ----------------------------------------------------------------------------
# 14 MOBILIARIO
# ----------------------------------------------------------------------------
make_sheet("14 MOBILIARIO", "14 · MOBILIÁRIO E DECORAÇÃO", [
    ("Sala de jantar", "Mesa de jantar Maya retangular, tampo laminado, 140x90 cm, cinamomo", "pág. 26", "un", 1.0, 2454.90, 0, "MadeiraMadeira / Facilita Decor", "https://www.madeiramadeira.com.br/mesa-de-jantar-retangular-maya-140-cm-base-mdf-laminado-off-white-312245016.html", "Cotado", "R$ 2.209,41 à vista. Pendente Grape deve ser instalado depois da mesa (obs. pág. 5)"),
    ("Sala de jantar", "Cadeira Ravena com encosto anatômico, amêndoa, assento estofado em linho bege mescla impermeável", "pág. 26", "un", 2.0, 1290.0, 0, "Decorise", "", "Estimativa", "Projeto indica 2 unidades — os demais lugares são atendidos pelo banco baú do canto alemão"),
    ("Sacada / Ilha", "Banqueta Cristal em linho bege, metal dourado", "pág. 26", "un", 2.0, 890.0, 0, "Vale Ambientes", "", "Estimativa", ""),
    ("Sala de TV", "Sofá feito em linho bege sob medida, 1,70 x 0,95 m, base em madeira", "pág. 26", "un", 1.0, 6500.0, 0, "Loja de estofados / tapeçaria", "", "Estimativa", "Peça sob medida: valor só fecha com orçamento do estofador"),
    ("Cozinha", "Torre de tomada retrátil multiplug de embutir, inox, Kazalinda, furo de 6 cm", "pág. 18, 22, 26", "un", 2.0, 425.0, 0, "KaBuM", "", "Estimativa", "DIVERGÊNCIA: a tabela da pág. 26 indica 1 unidade, mas os desenhos mostram torre na bancada da cozinha E na ilha. Orçadas 2 — confirmar"),
    ("Suíte", "Espelho orgânico Vênus 150x60 cm com LED, Lopazzi", "pág. 29", "un", 1.0, 599.95, 0, "Lopazzi / Mercado Livre", "https://www.lopazzi.com.br/MLB-3630425285-espelho-orgnico-150x60-decoraco-escritorio-sala-banheiro-_JM", "Cotado", "Versão com LED bivolt"),
    ("Suíte", "Mesa lateral Freijó e preto, 30 cm", "pág. 29", "un", 1.0, 890.0, 0, "Westwing", "", "Estimativa", ""),
    ("Geral", "Frete e montagem do mobiliário", "—", "vb", 1.0, 0, 1200.0, "Diversos", "", "Estimativa", ""),
], "14 · Mobiliário e decoração")

# ----------------------------------------------------------------------------
# 15 CORTINAS E TAPETES
# ----------------------------------------------------------------------------
make_sheet("15 CORTINAS E TAPETES", "15 · CORTINAS E TAPETES", [
    ("Sala", "Tapete de sisal feito sob medida, cor bege", "pág. 17", "m²", 6.00, 420.0, 0, "Tapeçaria ABC", "", "Estimativa", "Medidas conforme detalhe da pág. 17; conferir in loco"),
    ("Suíte", "Tapete de sisal feito sob medida, cor cinza claro", "pág. 17", "m²", 4.32, 420.0, 0, "Tapeçaria ABC", "", "Estimativa", "O projeto escreve 'CINUZA CLARO' — assumido cinza claro"),
    ("Suíte", "Persiana romana blackout texturizado, off white, cordinha do lado direito", "pág. 17", "m²", 3.52, 480.0, 95.0, "Persianet / tapeçaria", "", "Estimativa", "Deve ultrapassar 10 cm de cada lado em relação à janela"),
    ("Sala", "Cortina de linho off white com blackout, embutida no cortineiro", "pág. 17", "vb", 1.0, 3750.0, 480.0, "Tapeçaria ABC", "", "Estimativa", "Inclui trilho, tecido com franzido e confecção. Compatibilizar com o cortineiro de gesso"),
    ("Sacada", "Cortina rolô blackout, tecido Ducatti cor Cream, com bandô branco, Persianet, recolhimento padrão, até o piso", "pág. 17", "m²", 5.06, 320.0, 85.0, "Persianet", "", "Estimativa", ""),
    ("Sacada", "Bandô branco para a cortina rolô", "pág. 17", "un", 1.0, 390.0, 0, "Persianet", "", "Estimativa", ""),
], "15 · Cortinas e tapetes")

# ----------------------------------------------------------------------------
# 16 SERVICOS GERAIS
# ----------------------------------------------------------------------------
make_sheet("16 SERVICOS GERAIS", "16 · SERVIÇOS GERAIS E CANTEIRO", [
    ("Geral", "Limpeza fina pós-obra (55 m² de área útil)", "—", "m²", 55.0, 0, 38.0, "Empresa de limpeza", "", "Estimativa", ""),
    ("Geral", "Frete e transporte de materiais até a obra (revestimentos, marmoraria, marcenaria e eletros)", "—", "vb", 1.0, 2800.0, 0, "Diversos", "", "Estimativa", "São Caetano do Sul — a maioria dos fornecedores cobra frete à parte"),
    ("Geral", "Taxa de obra do condomínio, seguro e uso de elevador de serviço", "—", "vb", 1.0, 1500.0, 0, "Condomínio", "", "Estimativa", "Valor varia muito por condomínio — confirmar com a administração"),
    ("Geral", "Administração de obra e acompanhamento técnico", "—", "vb", 1.0, 0, 4500.0, "Gerente de projetos", "", "Estimativa", "O projeto indica o Jeferson como gerente de projetos (WhatsApp 43-99655-7490)"),
    ("Geral", "ART/RRT de execução, quando exigida pelo condomínio", "—", "un", 1.0, 320.0, 0, "CREA / CAU", "", "Estimativa", "Muitos condomínios exigem antes de liberar a obra"),
    ("Geral", "Ferramental, consumíveis e descartáveis de obra", "—", "vb", 1.0, 1400.0, 0, "Diversos", "", "Estimativa", ""),
], "16 · Serviços gerais")

# ----------------------------------------------------------------------------
# 17 FORA DE ESCOPO
# ----------------------------------------------------------------------------
ws17 = make_sheet("17 FORA DE ESCOPO", "17 · FORA DE ESCOPO — QUARTO DE HÓSPEDES (opcional, NÃO entra no total principal)", [
    ("__SEC__", "MARCENARIA EXCLUÍDA (o cliente optou por fazer apenas o piso e a mesa)"),
    marc("Quarto 02", "Guarda-roupa: maleiros, cabideiros, nichos, gavetas, gavetas sapateira, puxadores cava e chanfro topo 45°, profundidade 0,55 m", "pág. 25", 2.80, 4200.0),
    marc("Quarto 02", "Cabeceira estofada em linho cinza claro, com puxador passante", "pág. 25", 1.60, 3000.0),
    ("Quarto 02", "Tecido linho cinza claro para a cabeceira do quarto 02", "pág. 25", "m", 4.0, 185.0, 130.0, "Tapeçaria ABC", "", "Estimativa", ""),
    ("__SEC__", "MOBILIÁRIO E DECORAÇÃO EXCLUÍDOS (tabela das pág. 29 e 26)"),
    ("Quarto 02", "Sofá-cama Cres 1,97 x 1,08 m", "pág. 29", "un", 1.0, 6800.0, 0, "Century", "https://meucentury.com/produto/cres/", "Estimativa", "Century não publica preço no site; faixa de mercado para sofá-cama sob medida"),
    ("Quarto 02", "Cadeira Sampa", "pág. 29", "un", 1.0, 1450.0, 0, "Duratta", "", "Estimativa", ""),
    ("Quarto 02", "Mesa lateral em madeira laminada Freijó, 51 x 51 cm", "pág. 29", "un", 1.0, 1190.0, 0, "Ammo", "", "Estimativa", ""),
    ("Quarto 02", "Quadro Floral e Tropical A10, por Vitor Costa, moldura slim 60x84 cm, marfim", "pág. 29", "un", 1.0, 690.0, 0, "Ammo / Mercado Livre", "", "Estimativa", ""),
    ("Quarto 02", "Pufe banco baú com encosto em bouclé", "pág. 29", "un", 1.0, 950.0, 0, "Flat Interiores / Mercado Livre", "", "Estimativa", ""),
    ("__SEC__", "TAPEÇARIA EXCLUÍDA"),
    ("Quarto 02", "Tapete de sisal feito sob medida, cor bege", "pág. 17", "m²", 3.00, 420.0, 0, "Tapeçaria ABC", "", "Estimativa", ""),
    ("Quarto 02", "Persiana romana blackout texturizado, off white, cordinha do lado direito", "pág. 17", "m²", 3.52, 480.0, 95.0, "Persianet / tapeçaria", "", "Estimativa", "Deve ultrapassar 10 cm de cada lado da janela"),
], "17 · Fora de escopo (opcional)", grupo="OPCIONAL")
for rr in range(5, ws17.max_row):
    for cc in range(1, len(HEADERS) + 1):
        cell = ws17.cell(row=rr, column=cc)
        if cell.fill.fgColor.rgb in (None, "00000000"):
            cell.fill = PatternFill("solid", fgColor=C_OPT)

# ----------------------------------------------------------------------------
# 18 ALTERNATIVA DE PISO
# ----------------------------------------------------------------------------
make_sheet("18 ALTERNATIVA PISO", "18 · HIPÓTESE B DO PISO PRINCIPAL (comparativo — NÃO entra no total principal)", [
    ("Social / Suíte / Qto 02", "Porcelanato Acetinado Bosco Bétula 84x84 cm, ELIANE — 52,89 m² / 25 cx de 2,12 m² (HIPÓTESE B, conforme tabela de quantitativos da pág. 15)", "pág. 15", "cx", 25.0, 133.56, 0, "Telhanorte", "https://www.telhanorte.com.br/porcelanato-areia-acetinado-84x84cm-retificado-caixa-2-12m2-eliane-2513811/p", "Estimativa", "Preço referenciado no Eliane Areia 84x84 (mesma linha e formato). A Eliane não tem 'Bosco Bétula' em 84x84 no catálogo consultado — mais um indício de erro na tabela do projeto"),
    ("BWC Suíte / Suíte", "Porcelanato Bosco Bétula 84x84 cm, ELIANE, em parede — 5,31 m² / 3 cx (HIPÓTESE B)", "pág. 15", "cx", 3.0, 133.56, 0, "Telhanorte", "", "Estimativa", ""),
    ("Comparativo", "Diferença de mão de obra: o formato 84x84 é mais simples de assentar que o 20x121 amadeirado (economia estimada de R$ 12/m² em 58,20 m²)", "—", "m²", 58.20, 0, -12.0, "Assentador ABC", "", "Estimativa", "Valor negativo = economia em relação à hipótese A"),
], "18 · Hipótese B do piso (comparativo)", grupo="COMPARATIVO")

# ----------------------------------------------------------------------------
# 00 RESUMO
# ----------------------------------------------------------------------------
rs = WB.create_sheet("00 RESUMO")
rs.sheet_view.showGridLines = False
rs["A1"] = "ORÇAMENTO EXECUTIVO — JAQUELINE E HENRIQUE"
rs["A1"].font = Font(name=FONT, size=16, bold=True, color="FFFFFF")
rs["A1"].fill = PatternFill("solid", fgColor=C_TITLE)
rs.merge_cells("A1:F1")
rs.row_dimensions[1].height = 32
rs["A2"] = ("Projeto executivo de 14/07/2026  ·  Obra em São Caetano do Sul – SP  ·  "
            "Cotações pesquisadas em " + DATA_HOJE)
rs["A2"].font = Font(name=FONT, size=10, italic=True, color="44576A")
rs.merge_cells("A2:F2")
rs["A3"] = ("Área útil considerada: 55,04 m² (Área social 24,45 + Suíte 11,54 + Quarto 02 10,00 + "
            "BWC Suíte 2,67 + BWC Social 2,66 + Sacada 3,01 + Hall 0,17, sendo a sacada área externa)")
rs["A3"].font = Font(name=FONT, size=9, color="44576A")
rs.merge_cells("A3:F3")

hdr = ["Frente de serviço", "Material (R$)", "Mão de obra (R$)", "Total (R$)", "% do total", "Aba"]
for i, h in enumerate(hdr, start=1):
    c = rs.cell(row=5, column=i, value=h)
    c.font = Font(name=FONT, size=11, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=C_HEAD)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = BORDER
rs.row_dimensions[5].height = 24

r = 6
principais = []
for aba, trow, label, grupo in SHEETS:
    if grupo != "PRINCIPAL":
        continue
    rs.cell(row=r, column=1, value=label)
    rs.cell(row=r, column=2, value="='{0}'!H{1}".format(aba, trow))
    rs.cell(row=r, column=3, value="='{0}'!J{1}".format(aba, trow))
    rs.cell(row=r, column=4, value="='{0}'!K{1}".format(aba, trow))
    rs.cell(row=r, column=6, value=aba)
    principais.append(r)
    r += 1

sub = r
rs.cell(row=sub, column=1, value="SUBTOTAL DA OBRA")
for col, letra in ((2, "B"), (3, "C"), (4, "D")):
    rs.cell(row=sub, column=col,
            value="=SUM({0}{1}:{0}{2})".format(letra, principais[0], principais[-1]))
for i in range(1, 7):
    c = rs.cell(row=sub, column=i)
    c.font = Font(name=FONT, size=11, bold=True)
    c.fill = PatternFill("solid", fgColor=C_TOT)

cont = sub + 1
rs.cell(row=cont, column=1, value="Reserva de contingência")
rs.cell(row=cont, column=2, value="=B{0}*$F${1}".format(sub, cont))
rs.cell(row=cont, column=3, value="=C{0}*$F${1}".format(sub, cont))
rs.cell(row=cont, column=4, value="=B{0}+C{0}".format(cont))
rs.cell(row=cont, column=5, value=None)
rs.cell(row=cont, column=6, value=0.08)
rs.cell(row=cont, column=6).number_format = "0.0%"
rs.cell(row=cont, column=6).font = Font(name=FONT, size=10, bold=True, color="0000FF")
rs.cell(row=cont, column=6).fill = PatternFill("solid", fgColor="FFFF00")

tot = cont + 1
rs.cell(row=tot, column=1, value="TOTAL GERAL DA OBRA (escopo principal)")
for letra, col in (("B", 2), ("C", 3), ("D", 4)):
    rs.cell(row=tot, column=col, value="={0}{1}+{0}{2}".format(letra, sub, cont))
for i in range(1, 7):
    c = rs.cell(row=tot, column=i)
    c.font = Font(name=FONT, size=12, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=C_HEAD)
rs.row_dimensions[tot].height = 26

for rr in principais:
    rs.cell(row=rr, column=5, value="=IFERROR(D{0}/$D${1},0)".format(rr, tot))
rs.cell(row=sub, column=5, value="=IFERROR(D{0}/$D${1},0)".format(sub, tot))

ind = tot + 2
rs.cell(row=ind, column=1, value="INDICADORES")
rs.cell(row=ind, column=1).font = Font(name=FONT, size=11, bold=True)
rs.cell(row=ind + 1, column=1, value="Custo por m² de área útil (55,04 m²)")
rs.cell(row=ind + 1, column=4, value="=D{0}/55.04".format(tot))
rs.cell(row=ind + 2, column=1, value="Participação de material no total")
rs.cell(row=ind + 2, column=4, value="=IFERROR(B{0}/D{0},0)".format(tot))
rs.cell(row=ind + 2, column=4).number_format = "0.0%"
rs.cell(row=ind + 3, column=1, value="Participação de mão de obra no total")
rs.cell(row=ind + 3, column=4, value="=IFERROR(C{0}/D{0},0)".format(tot))
rs.cell(row=ind + 3, column=4).number_format = "0.0%"

opc = ind + 5
rs.cell(row=opc, column=1, value="BLOCOS QUE NÃO ENTRAM NO TOTAL ACIMA")
rs.cell(row=opc, column=1).font = Font(name=FONT, size=11, bold=True)
rr = opc + 1
for aba, trow, label, grupo in SHEETS:
    if grupo == "PRINCIPAL":
        continue
    rs.cell(row=rr, column=1, value=label)
    rs.cell(row=rr, column=2, value="='{0}'!H{1}".format(aba, trow))
    rs.cell(row=rr, column=3, value="='{0}'!J{1}".format(aba, trow))
    rs.cell(row=rr, column=4, value="='{0}'!K{1}".format(aba, trow))
    rs.cell(row=rr, column=6, value=aba)
    rs.cell(row=rr, column=1).fill = PatternFill("solid", fgColor=C_OPT)
    rr += 1
rs.cell(row=rr, column=1, value="Total do escopo principal + quarto de hóspedes completo")
rs.cell(row=rr, column=4, value="=D{0}+D{1}".format(tot, opc + 1))
rs.cell(row=rr, column=1).font = Font(name=FONT, size=10, bold=True)
rs.cell(row=rr, column=4).font = Font(name=FONT, size=10, bold=True)

nota = rr + 2
notas = [
    "COMO LER ESTA PLANILHA",
    "· Cada aba traz material e mão de obra em colunas separadas; o total da aba alimenta este resumo por fórmula.",
    "· A coluna 'Base do preço' distingue Cotado (preço real, com link e data) de Estimativa (faixa de mercado da praça do ABC/SP). Estimativas aparecem em amarelo.",
    "· A célula amarela do percentual de contingência (F" + str(cont) + ") é editável — mude o número e todos os totais se ajustam.",
    "· A aba 17 reúne o que ficou fora do quarto de hóspedes, por decisão do cliente (só piso e mesa, mais os acabamentos básicos).",
    "· A aba 18 é o comparativo da hipótese alternativa de piso, por causa da divergência de especificação registrada na aba PREMISSAS.",
    "· Nada aqui substitui a medição in loco exigida pelo próprio projeto — marcenaria e marmoraria só fecham depois dela.",
]
for i, t in enumerate(notas):
    c = rs.cell(row=nota + i, column=1, value=t)
    c.font = Font(name=FONT, size=10, bold=(i == 0), color="0F2027" if i == 0 else "44576A")

for rr2 in range(6, rs.max_row + 1):
    for cc in (2, 3, 4):
        cel = rs.cell(row=rr2, column=cc)
        if cel.value is not None and cel.number_format in ("General",):
            cel.number_format = BRL
    if rs.cell(row=rr2, column=5).value is not None:
        rs.cell(row=rr2, column=5).number_format = "0.0%"
    for cc in range(1, 7):
        cel = rs.cell(row=rr2, column=cc)
        if cel.font.name != FONT:
            cel.font = Font(name=FONT, size=10)

for col, w in zip("ABCDEF", [52, 18, 18, 18, 12, 22]):
    rs.column_dimensions[col].width = w

# ----------------------------------------------------------------------------
# 19 COTACOES
# ----------------------------------------------------------------------------
cs = WB.create_sheet("19 COTACOES")
cs.sheet_view.showGridLines = False
cs["A1"] = "19 · COTAÇÕES PESQUISADAS — auditoria dos preços usados na planilha"
cs["A1"].font = Font(name=FONT, size=13, bold=True, color="FFFFFF")
cs["A1"].fill = PatternFill("solid", fgColor=C_TITLE)
cs.merge_cells("A1:E1")
cs.row_dimensions[1].height = 26
ch = ["Item cotado", "Loja / fonte (clique para abrir)", "Preço apurado (R$)", "Data da consulta", "Observação"]
for i, h in enumerate(ch, start=1):
    c = cs.cell(row=3, column=i, value=h)
    c.font = Font(name=FONT, size=10, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=C_HEAD)
    c.border = BORDER

COT = [
    ("Geladeira Electrolux IB7S 490 L inox", "Buscapé (menor preço do Brasil)", 4065.43, "https://www.buscape.com.br/geladeira/geladeira-electrolux-ib7s-frost-free-inverse-490-litros-cor-inox", "Na Benoit sai R$ 6.152,04 no PIX — vale comparar frete"),
    ("Cooktop indução Electrolux IE60P", "Buscapé (menor preço do Brasil)", 2669.00, "https://www.buscape.com.br/fogao/cooktop-electrolux-unicook-ie60p-4-bocas-acendimento-superautomatico", "Leroy Merlin: R$ 2.977,66 · Ramsons: R$ 3.300,57"),
    ("Forno de embutir Electrolux OE4EH 50 L", "Buscapé (menor preço do Brasil)", 1699.20, "https://www.buscape.com.br/forno/forno-de-embutir-eletrico-electrolux-50-l-oe4eh", "Conferir voltagem: ponto do projeto é 127 V"),
    ("Lava-louças Electrolux LL10X 10 serviços", "Buscapé (menor preço do Brasil)", 3609.78, "https://www.buscape.com.br/lava-loucas/lava-loucas-10-servicos-electrolux-ll10x-inox", "R$ 3.532,79 no PIX em uma das lojas"),
    ("Depurador Fischer Slim 60 cm inox", "Buscapé (menor preço do Brasil)", 762.21, "https://www.buscape.com.br/coifa-depurador-ar/depurador-de-ar-fischer-slim-60cm", "Zoom: R$ 779,53 · Leroy: R$ 850,00"),
    ("Micro-ondas Philco PMO30P 28 L", "Magazine Luiza / Casas Bahia", 921.11, "https://www.casasbahia.com.br/micro-ondas-philco-28-litros-limpa-facil-1100w-preto-pmo30p-127v/p/1576052602", "Há anúncios de PMO30 (sem o P) bem mais baratos — não é o mesmo modelo"),
    ("Robô Xiaomi Robot Vacuum H50 com base", "Saldão Center / Mega Eletrônicos", 2248.12, "https://www.amazon.com.br/Aspirador-Vacuum-Autoesvaziamento-Branco-BHR08GUEU/dp/B0GYW68HVQ", "Modelo BHR08GUEU, bivolt, LiDAR, 10.000 Pa, base de autoesvaziamento"),
    ("Smart TV Samsung 50\" Crystal UHD 4K U8100F", "Amazon", 1899.00, "https://www.samsung.com/br/tvs/uhd-4k-tv/u8600f-50-inch-crystal-uhd-4k-smart-tv-un50u8600fgxzd/", "Preço de oferta; 2 unidades no projeto"),
    ("Kit multi bi-split Fujitsu AOBG24LAT3 23.000 BTU/h QF (evap. 9.000 + 18.000)", "CentralAr", 0.00, "https://www.centralar.com.br/p/ar-condicionado-multi-bi-split-fujitsu-inverter-1x9000-1x18000-btus-hw-220v-quente-frio-1f-aobg24lat3", "É EXATAMENTE a configuração pedida: 1 condensadora, 2 evaporadoras. A loja não publica o preço — estimado em R$ 12.900. Chassi aceita até 3 evaporadoras"),
    ("Fujitsu AOBG18LAC2 18.000 BTU/h, 2 ambientes (descartada)", "General do Brasil (catálogo)", 0.00, "https://www.generalww.com/br/products/multi/2-3-4rooms/aobg18lac2.html", "NÃO SERVE: só aceita evaporadoras somando entre 14.000 e 24.000 BTU/h; o projeto precisa de 18.000 + 9.000 = 27.000"),
    ("Fujitsu Airstage Premium 9.000 BTU/h quente e frio, split individual (referência)", "Zoom (menor preço)", 2879.60, "https://www.zoom.com.br/ar-condicionado/ar-condicionado-split-hi-wall-fujitsu-premium-9000-btus-quente-frio-inverter-asbg09kmba-aobg09kmca", "ASBG09KMBA / AOBG09KMCA, R-32, Procel Ouro. Base do comparativo com o multi"),
    ("Fujitsu Airstage Premium 18.000 BTU/h só frio, split individual (referência)", "Eletrofrig", 5609.00, "https://eletrofrig.com.br/produto/ar-condicionado-18-000-btus-split-high-wall-inverter-fujitsu-frio/", "A versão quente e frio ficaria em ~R$ 6.200. Dois individuais somariam R$ 9.080 em equipamento"),
    ("Instalação de ar-condicionado — referência de mão de obra", "Lar Pontual / DBG (tabelas SP 2026)", 0.00, "https://larpontual.com.br/portal/valor-instalacao-ar-condicionado", "Instalação de R$ 450 a R$ 3.200 conforme complexidade. Tubulação além dos 3 m padrão: R$ 70 a R$ 120 por metro"),
    ("Porcelanato Damme Bosco Bétula 20x121 (caixa 2,19 m²)", "Construmarques", 166.35, "https://www.construmarques.com.br/pisos-e-revestimentos/porcelanatos/porcelanatos-externos", "3x de R$ 55,45 sem juros, 5% off no PIX. Equivale a R$ 75,96/m²"),
    ("Porcelanato Eliane Areia 84x84 acetinado (caixa 2,12 m²)", "Telhanorte", 133.56, "https://www.telhanorte.com.br/porcelanato-areia-acetinado-84x84cm-retificado-caixa-2-12m2-eliane-2513811/p", "R$ 63,00/m². Leroy: R$ 137,59/cx"),
    ("Porcelanato Biancogres Travertino Clássico Satin 80x80 (caixa 2,60 m²)", "Casa Rossi", 207.74, "https://www.casarossi.com.br/pisos-e-revestimentos/porcelanatos/acetinado/porcelanato-retificado-biancogres-80x80cm-acetinado-travertino-classico-satin-2-60m", "Com desconto vai a R$ 181,74/cx (R$ 69,90/m²)"),
    ("Revestimento Biancogres Ripa Cimento 45x90 (caixa 2,00 m²)", "Leroy Merlin", 140.82, "https://www.leroymerlin.com.br/revestimento-interno-amadeirado-cinza-acetinado-borda-reta-45x90cm-ripa-cimento-biancogres_92035475", "R$ 70,41/m². Preços variam de R$ 85,50 a R$ 227,80 entre lojas"),
    ("Tinta Suvinil Acrílico Fosco Completo 18 L", "Tintacon", 599.90, "https://www.tintacon.com.br/produto/acrilico-fosco-completo-18l-premium-suvinil", "Rendimento de até 150 m² por demão"),
    ("Cuba Tramontina Quadrum 40 U 40x40 inox acetinado", "Tramontina Store (oficial)", 1615.00, "https://www.tramontina.com.br/cuba-de-embutir-tramontina-design-collection-quadrum-40-u-em-aco-inox-com-acabamento-acetinado-40x40-cm/94005112.html", "R$ 1.700,00 com 5% off à vista"),
    ("Vaso sanitário monobloco Painita Pingoo", "Calçadão Materiais de Construção", 527.25, "https://www.leroymerlin.com.br/vaso-sanitario-monobloco-painita-pingoo-casa-branco_1571804407", "De R$ 703,12 por R$ 527,25. Dual flush 6/12 L, assento soft close"),
    ("Chuveiro Lorenzetti Acqua Century Digital 7500 W 220 V", "Leroy Merlin", 999.90, "https://www.leroymerlin.com.br/chuveiro-lorenzetti-acqua-century-digital-220v-7500w-7510628_1571781725", "Cód. 7510631 sai a R$ 966,00"),
    ("Pendente Grape dourado 16xG9 Starlux", "Keluz Iluminação", 891.00, "https://www.keluz.com.br/pendente-grape-dourado-16xg9-starlux", "PROMOÇÃO: de R$ 2.450,11 por R$ 891,00 no PIX (70% off). Ø 900 mm, altura 260 mm"),
    ("Espelho orgânico Vênus 150x60 com LED, Lopazzi", "Lopazzi / Mercado Livre", 599.95, "https://www.lopazzi.com.br/MLB-3630425285-espelho-orgnico-150x60-decoraco-escritorio-sala-banheiro-_JM", "Outro vendedor a R$ 537,68. Versão sem LED custa R$ 299,95"),
    ("Mesa de jantar Maya retangular 140x90", "Facilita Decor / MadeiraMadeira", 2454.90, "https://www.madeiramadeira.com.br/mesa-de-jantar-retangular-maya-140-cm-base-mdf-laminado-off-white-312245016.html", "R$ 2.209,41 à vista ou 10x de R$ 245,49"),
    ("Fita de LED 20 W/m 3000 K IRC 80, venda por metro", "André Iluminação", 78.00, "https://www.andreiluminacao.com.br/fita-de-led/fita-led-20wm-dimerizavel-127v-3000k-irc80-240ledm-ip33-venda-a-metro-la-72735m-led-art", "Atende a especificação da pág. 5 (20 W/m, 3000 K, IRC ≥ 80)"),
    ("Forro de gesso instalado — referência de mão de obra", "Gesso em São Paulo (tabela 2026)", 160.00, "https://gessoemsaopaulo.com.br/blog/quanto-custa-forro-de-gesso-em-saopaulo/", "Forro simples a partir de R$ 160/m² instalado; mão de obra isolada ~R$ 70/m²"),
    ("Ponto elétrico instalado — referência de mão de obra", "Tabelas de eletricista SP 2026", 150.00, "https://www.reformeconstrua.com.br/blog/preco-instalacao-eletrica-m2", "R$ 120 a R$ 200 por ponto comum; a partir de R$ 150 para circuito dedicado 20 A"),
    ("Marcenaria planejada — referência por metro linear", "Estillo Design (tabela SP 2026)", 4500.00, "https://www.estillodesign.com.br/blog-valor-m2-moveis-planejados.html", "SP 2026: R$ 3.500 a R$ 9.000/ml. Padrão médio: R$ 2.800 a R$ 4.200/m²"),
    ("Bancada em quartzo — referência de preço", "Mister Marmoraria (2026)", 0.00, "https://blog.mistermarmoraria.com.br/pt/quartzo-e-quartzito/comparando-bancadas-em-quartzo-precos-e-vantagens", "Fonte não publica valor fechado: preço depende de recortes, saias, cubas e emendas"),
]
r = 4
for nome, loja, preco, link, obs in COT:
    cs.cell(row=r, column=1, value=nome)
    cs.cell(row=r, column=2, value=loja)
    cs.cell(row=r, column=3, value=preco if preco else None)
    cs.cell(row=r, column=3).number_format = BRL
    cs.cell(row=r, column=4, value=DATA_HOJE)
    cs.cell(row=r, column=5, value=obs)
    for i in range(1, 6):
        c = cs.cell(row=r, column=i)
        c.border = BORDER
        c.font = Font(name=FONT, size=9)
        c.alignment = Alignment(vertical="top", wrap_text=(i in (1, 5)))
    # o link fica no nome da loja, para a aba caber na tela sem rolagem
    cs.cell(row=r, column=2).hyperlink = link
    cs.cell(row=r, column=2).font = Font(name=FONT, size=9, color="0563C1", underline="single")
    r += 1
for col, w in zip("ABCDE", [58, 34, 16, 14, 78]):
    cs.column_dimensions[col].width = w
cs.freeze_panes = "A4"
cs.page_setup.orientation = "landscape"
cs.page_setup.fitToWidth = 1
cs.page_setup.fitToHeight = 0
cs.sheet_properties.pageSetUpPr.fitToPage = True

# ----------------------------------------------------------------------------
# 20 PREMISSAS
# ----------------------------------------------------------------------------
ps = WB.create_sheet("20 PREMISSAS")
ps.sheet_view.showGridLines = False
ps["A1"] = "20 · PREMISSAS, DIVERGÊNCIAS E PENDÊNCIAS"
ps["A1"].font = Font(name=FONT, size=13, bold=True, color="FFFFFF")
ps["A1"].fill = PatternFill("solid", fgColor=C_TITLE)
ps.merge_cells("A1:D1")
ps.row_dimensions[1].height = 26
for i, h in enumerate(["#", "Assunto", "O que foi encontrado / assumido", "Ação necessária"], start=1):
    c = ps.cell(row=3, column=i, value=h)
    c.font = Font(name=FONT, size=10, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=C_HEAD)
    c.border = BORDER

PREM = [
    ("Divergência de especificação do piso principal",
     "A paginação de piso (pág. 3) e as vistas 21/22 especificam Porcelanato Natural Bosco Bétula (NTR20322) 20x121 cm da DAMME. A tabela de quantitativos (pág. 15) chama o mesmo item de Porcelanato Acetinado Bosco Bétula 0,84x0,84 m da ELIANE. São fabricante, formato, acabamento e preço diferentes — e a Eliane não tem Bosco Bétula em 84x84 no catálogo consultado.",
     "Confirmar com o Jeferson (WhatsApp 43-99655-7490) qual é o produto correto. A aba 06 orça a hipótese A (Damme 20x121) e a aba 18 traz o comparativo da hipótese B."),
    ("Rótulos de ambiente errados na tabela de quantitativos",
     "Na pág. 15, três linhas diferentes aparecem como 'LOCAL: BWC SUÍTE': os 5,31 m² de Bosco Bétula (que pelas vistas é revestimento de parede), os 13,39 m² de Areia (parede do BWC suíte) e os 13,39 m² de Travertino (que pela vista 26 é BWC social).",
     "Os ambientes foram reatribuídos pela conferência com as 30 vistas. Os m² foram mantidos como estão no projeto. Validar a reatribuição com o projetista."),
    ("Quantidades de revestimento conferem",
     "As metragens da pág. 15 batem com as áreas da planta com os 15% de perda declarados: 45,99 m² x 1,15 = 52,89 ✓ · 2,67 x 1,15 = 3,07 ✓ · 2,66 x 1,15 = 3,06 ✓. O número de caixas também fecha nos dois formatos (25 cx).",
     "Nenhuma. Os m² do projeto foram usados sem alteração — só os rótulos precisaram de correção."),
    ("Marcenaria sem quantitativo no projeto",
     "O projeto detalha 10 conjuntos de marcenaria em vistas e cortes (pág. 20 a 25), mas não traz tabela de metro linear nem de m² de painel. Os metros lineares da aba 09 foram estimados a partir das vistas frontais em escala 1/25.",
     "O valor da marcenaria (a maior frente do orçamento) só fecha com medição in loco. Levar as pág. 20 a 25 a pelo menos 3 marcenarias do ABC para orçamento comparativo."),
    ("Marmoraria também depende de medição",
     "Áreas desenvolvidas de Quartzo Stellar e Pure White foram estimadas a partir das vistas da pág. 18 e 19, incluindo saias de 4, 5 e 6 cm e sóculo de 10 cm.",
     "Marmorarias só medem depois da marcenaria instalada. Recortes e furos foram lançados em linhas próprias porque são cobrados à parte."),
    ("Ar-condicionado: multi bi-split em vez de dois splits individuais",
     "O projeto (pág. 8) especifica apenas as capacidades: 18.000 BTU/h na área social e 9.000 BTU/h na suíte. O cliente definiu Fujitsu quente e frio com UMA condensadora e DUAS evaporadoras. O produto que atende exatamente isso é a condensadora AOBG24LAT3 de 23.000 BTU/h com evaporadoras hi-wall de 18.000 e 9.000. A condensadora de 18.000 (AOBG18LAC2) não serve: só aceita evaporadoras somando entre 14.000 e 24.000 BTU/h, e aqui a soma é 27.000.",
     "Conferir as dimensões das evaporadoras contra os pontos da pág. 8 e contra o forro de gesso antes de fechar a compra."),
    ("Dimensionamento de 18.000 BTU/h para a área social está correto",
     "Cálculo de carga térmica da área social (20,73 m², pé-direito 2,50 m): base de 20,73 m² x 700 BTU/h·m² = 14.511 BTU/h · cozinha integrada, com forno elétrico de 50 L, cooktop e geladeira de 490 L = +2.500 · ocupação acima de 2 pessoas (mesa de jantar e sofá) = +1.800. Carga estimada de aproximadamente 18.800 BTU/h.",
     "Nenhuma. 18.000 BTU/h é o tamanho certo, se algo é o mínimo. Um equipamento de 12.000 ficaria subdimensionado num ambiente que integra estar, jantar e cozinha. A suíte, com 11,54 m², fecha bem com 9.000."),
    ("Multi-split usa gás R-410A, e não R-32",
     "A linha multi-split da Fujitsu no Brasil trabalha com R-410A. Os splits individuais da linha Premium usam R-32, que é mais moderno e tem GWP bem menor. O R-410A está em processo de phase-down.",
     "Decisão consciente do cliente pela condensadora única. Considerar que gás e peças de reposição do R-410A tendem a encarecer ao longo da vida do equipamento."),
    ("Fator de simultaneidade e ponto único de falha do multi-split",
     "A condensadora de 23.000 BTU/h atende evaporadoras que somam 27.000 BTU/h — cerca de 117% de sobrealocação. Isso é normal e permitido em multi-split, mas significa que, com os dois ambientes no máximo ao mesmo tempo, cada um entrega um pouco menos que o nominal. Além disso, se a condensadora parar, os dois ambientes param juntos.",
     "Na prática doméstica sala e suíte raramente pedem carga máxima ao mesmo tempo. Ponto positivo: a AOBG24LAT3 é chassi de até 3 ambientes, então sobra uma porta para climatizar o quarto 02 no futuro sem trocar a condensadora."),
    ("Infraestrutura do multi-split precisa ser conferida in loco",
     "O ponto de ar-condicionado da área social já foi definido pela construtora (pág. 8). O sistema multi exige que as DUAS linhas frigorígenas cheguem a uma única condensadora, e a alimentação elétrica passa a ser um único circuito dedicado na condensadora (as evaporadoras são alimentadas pelo cabo de interligação).",
     "Verificar se a infra deixada pela construtora comporta as duas linhas convergindo num só ponto de condensadora e se a bitola do circuito atende a condensadora de 23.000 BTU/h."),
    ("Substituição do robô aspirador",
     "O projeto (pág. 27) especifica o Xiaomi Robot Vacuum S20+. O cliente trocou pelo Xiaomi H50 com base de autoesvaziamento (BHR08GUEU).",
     "A base de autoesvaziamento é maior que a do S20+. CONFERIR o nicho do robô aspirador previsto na marcenaria (pág. 18 e 21) antes de fechar a marcenaria."),
    ("Escopo reduzido do quarto de hóspedes",
     "Por decisão do cliente, o Quarto 02 / Escritório (10,00 m²) entra com piso, mesa de escritório em marcenaria, forro de gesso, iluminação de LED, pintura e pontos elétricos.",
     "Guarda-roupa, cabeceira estofada, mobiliário solto, tapete e persiana do ambiente estão na aba 17 e NÃO entram no total principal."),
    ("Divergência na quantidade da torre de tomada",
     "A tabela de compras (pág. 26) indica 1 torre de tomada retrátil. Os desenhos mostram torre na bancada da cozinha/lavanderia (pág. 18) E na bancada da ilha (pág. 18 e 22).",
     "Orçadas 2 unidades. Confirmar com o projetista."),
    ("Voltagens dos eletrodomésticos",
     "O próprio projeto adverte na pág. 31: 'verificar voltagens dos eletros'. A planta da pág. 7 indica cooktop em 220 V e forno em 127 V, e todas as tomadas novas de cozinha, lavanderia, sacada e banheiro em 20 A.",
     "Conferir a voltagem disponível no apartamento ANTES de comprar qualquer eletrodoméstico — vários modelos não são bivolt."),
    ("Áreas de parede para pintura são estimadas",
     "O projeto não traz quantitativo de pintura. As áreas de parede (108,50 m²) e o perímetro de rodapé (45,00 m) foram estimados a partir das áreas de piso e do pé-direito de 2,50 m, descontando aberturas.",
     "Medir in loco antes de comprar tinta. O rendimento real da Suvinil varia com a cor e o número de demãos."),
    ("Contagem de pontos elétricos é estimada",
     "As plantas das pág. 6 e 7 não trazem tabela de quantitativo de pontos. A contagem (cerca de 79 pontos) foi estimada a partir das legendas e dos símbolos.",
     "Levar as pág. 6 e 7 ao eletricista para contagem oficial. O projeto exige compatibilização com os pontos existentes e com a marcenaria."),
    ("Preços cotados têm validade curta",
     "Todos os preços marcados como 'Cotado' foram apurados em " + DATA_HOJE + ", com link registrado na aba 19. Vários são preços promocionais — o pendente Grape, por exemplo, está com 70% de desconto.",
     "Revalidar antes de fechar cada compra. Materiais de construção e eletros oscilam bastante."),
    ("Cupons de desconto indicados pelo projeto",
     "O projeto indica o cupom VIVIPEREIRA para os itens da Bela Metais e da Pingoo (pág. 28 e 30).",
     "Confirmar se o cupom ainda está válido — pode reduzir a linha de metais."),
    ("Reserva de contingência",
     "Foi aplicada uma reserva de 8% sobre o subtotal, na aba RESUMO. É o percentual usual para reforma de apartamento com marcenaria e marmoraria sob medida.",
     "A célula do percentual é editável (amarela). Em obra com muita incerteza de medição, 10% a 12% é mais seguro."),
]
r = 4
for i, (assunto, achado, acao) in enumerate(PREM, start=1):
    ps.cell(row=r, column=1, value=i)
    ps.cell(row=r, column=2, value=assunto)
    ps.cell(row=r, column=3, value=achado)
    ps.cell(row=r, column=4, value=acao)
    for cc in range(1, 5):
        c = ps.cell(row=r, column=cc)
        c.border = BORDER
        c.font = Font(name=FONT, size=9, bold=(cc == 2))
        c.alignment = Alignment(vertical="top", wrap_text=True)
    ps.row_dimensions[r].height = 92
    r += 1
for col, w in zip("ABCD", [5, 30, 92, 72]):
    ps.column_dimensions[col].width = w
ps.freeze_panes = "A4"
ps.page_setup.orientation = "landscape"
ps.page_setup.fitToWidth = 1
ps.page_setup.fitToHeight = 0
ps.sheet_properties.pageSetUpPr.fitToPage = True

# ordem das abas: RESUMO primeiro, depois as frentes, e por fim COTACOES e PREMISSAS
ordem = ["00 RESUMO"] + [s for s in WB.sheetnames if s not in ("00 RESUMO", "19 COTACOES", "20 PREMISSAS")] \
        + ["19 COTACOES", "20 PREMISSAS"]
WB._sheets = [WB[n] for n in ordem]

# força Excel / Google Sheets / LibreOffice a calcular tudo ao abrir o arquivo
WB.calculation.fullCalcOnLoad = True

import os
os.makedirs("/home/user/blackjack/orcamento", exist_ok=True)
OUT = "/home/user/blackjack/orcamento/Orcamento_Jaqueline_Henrique.xlsx"
WB.save(OUT)
print("SALVO:", OUT)
print("ABAS:", WB.sheetnames)
