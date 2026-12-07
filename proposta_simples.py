#!/usr/bin/env python3
"""
MAPU — Proposta simples (1 página, paisagem) no visual oficial MAPU.
Valores lidos da planilha corrigida (RESUMO/RESULTADO); programa dia a dia em PROGRAMA.

Uso: python3 proposta_simples.py <planilha.xlsx> <saida.pdf> [--sem-termos]
"""
import sys
from pathlib import Path
from fpdf import FPDF
sys.path.insert(0, str(Path(__file__).parent))
import gerar_orcamento as m
import planilha_para_pdf as pp

PROGRAMA = [
    ("DIA 1", "25/10", "Voo Buenos Aires > Esquel e traslado ao lodge. Almoço na vinícola Nanty Fall com degustação de vinho e, se houver tempo, Campo de Tulipas. Check-in, jantar de boas-vindas e fogata."),
    ("DIA 2", "26/10", "Café da manhã. Descida ao Lago Lonconao. Almoço no MAPU. Cavalgada ao Lago Las Rosas. Jantar e fogata."),
    ("DIA 3", "27/10", "Café da manhã. Descida do rio de barco + almoço (lancha Yelcho). Degustação de cerveja. Jantar e fogata."),
    ("DIA 4", "28/10", "Café da manhã. Rafting Puente a Puente. Almoço na Antigua Casona. Futa Tour e relax no MAPU. Jantar degustação."),
    ("DIA 5", "29/10", "Café da manhã, check-out e traslado MAPU > Esquel para o voo de volta."),
]
INCLUIDO = ["4 noites nas cabanas indicadas", "Café da manhã, almoços e jantares do programa",
            "Bebidas, fogatas e degustação de cerveja",
            "Lonconao, rio de barco, rafting, cavalgada, Futa Tour e hot tub",
            "Traslados de chegada, partida e internos", "Quincho e extras do programa"]
NAO_INCLUIDO = ["Passagens aéreas (SP > Buenos Aires > Esquel)", "Noite e jantar de 24/10 (dia de viagem)", "Despesas pessoais"]


def build(xlsx, out, termos=True):
    data = pp.build_data(xlsx)
    c = pp.build_calcs(xlsx, data)
    cal, res, bp, rs = pp.read_workbook(xlsx)
    total = round(rs["E29"].value)  # total no cartão (planilha); à vista não é exibido
    pax = data["total_adults"] + data["total_infants"]
    t = m.TRANSLATIONS["pt"]
    W, H = 297.0, 210.0
    pdf = FPDF(orientation="L", unit="mm", format="A4")
    pdf.set_margins(0, 0, 0); pdf.set_auto_page_break(False); pdf.add_page()
    pdf.add_font("Disp", "", str(m.FONT_DISPLAY)); pdf.add_font("Heavy", "", str(m.FONT_HEAVY)); pdf.add_font("Medium", "", str(m.FONT_MEDIUM))
    pdf.set_fill_color(*m._BG); pdf.rect(-1, -1, W + 2, H + 2, "F")

    def txt(x, y, w, s, font="Medium", size=8, color=m._GL, align="L", h=4.5):
        pdf.set_font(font, size=size); pdf.set_text_color(*color); pdf.set_xy(x, y); pdf.cell(w, h, s, align=align)

    def sec(x, y, w, label):
        txt(x, y, w, label, "Heavy", 7.5, m._WHITE)
        pdf.set_draw_color(*m._LINE); pdf.line(x, y + 5.5, x + w, y + 5.5); return y + 9

    def para(x, y, w, s, size=8, lh=3.8, color=m._GL):
        pdf.set_font("Medium", size=size); pdf.set_text_color(*color); pdf.set_xy(x, y); pdf.multi_cell(w, lh, s); return pdf.get_y()

    txt(0, 11, W, "PROPOSTA · MAPU LODGE", "Heavy", 9, m._GL, "C", 4)
    txt(0, 17, W, "WILD PATAGÔNIA 2027", "Disp", 27, m._WHITE, "C", 12)
    sub = (f"CHECK-IN {m.date_fmt(data['checkin'], 'pt')}  ·  CHECK-OUT {m.date_fmt(data['checkout'], 'pt')}  ·  "
           f"{data['nights']} NOITES  ·  {pax} ADULTOS EM {len(data['cabins'])} " + ("CABANA" if len(data['cabins']) == 1 else "CABANAS"))
    txt(0, 32, W, sub, "Heavy", 8, m._GL, "C", 4)
    pdf.set_draw_color(*m._LINE); pdf.line(20, 40, W - 20, 40)

    # ESQUERDA — investimento
    LX, LW = 20, 82
    y = sec(LX, 46, LW, "INVESTIMENTO")
    txt(LX + LW * .40, y - 1, LW * .30, "POR CABANA", "Heavy", 6.5, m._GL, "R", 4)
    txt(LX + LW * .70, y - 1, LW * .30, "POR PESSOA", "Heavy", 6.5, m._GL, "R", 4)
    y += 3
    for col in "CDEF":
        name = str(res[f"{col}9"].value).strip()
        if name not in data["cabins"]:
            continue
        cab = round(res[f"{col}22"].value)
        n = sum(data["cabins"][name].values())
        txt(LX, y, LW * .40, f"Cabana {name.capitalize()}  ·  {n:02d} pax")
        txt(LX + LW * .40, y, LW * .30, m.fmt_clp(cab), align="R")
        txt(LX + LW * .70, y, LW * .30, m.fmt_clp(cab / n), align="R")
        y += 4.8
    y += 5
    pdf.set_fill_color(*m._BOX); pdf.rect(LX - 2, y, LW + 2, 18, "F")
    txt(LX, y + 2, 40, "TOTAL DO GRUPO", "Heavy", 8, m._WHITE, h=5)
    txt(LX, y + 6.8, 40, "Pesos Chilenos", "Medium", 5.5, m._GL, h=3)
    txt(LX, y + 1, LW - 2, m.fmt_clp(total), "Disp", 17, m._WHITE, "R", 11)
    txt(LX, y + 13, LW * .5, "POR PESSOA", "Heavy", 7, m._GL, h=4)
    txt(LX + LW * .5, y + 13, LW * .5 - 2, m.fmt_clp(total / pax), "Heavy", 9, m._WHITE, "R", 4)
    y += 23
    y = para(LX, y, LW, "Valores em pesos chilenos (CLP) para o programa completo ao lado." + ("" if len(data["cabins"]) == 1 else " A diferença entre cabanas refere-se apenas à hospedagem."), 7)
    usd = total / data["exchange"]
    y += 3
    txt(LX, y, LW * .6, f"Equivalente em USD (câmbio {data['exchange']} CLP/USD)", "Heavy", 6.8)
    txt(LX + LW * .6, y, LW * .4, "$ " + f"{round(usd):,}".replace(",", ".") + " USD", "Heavy", 8, m._GL, "R")

    # MEIO — programa
    MX, MW = 112, 100
    y = sec(MX, 46, MW, "PROGRAMA DIA A DIA")
    for dia, data_dia, desc in PROGRAMA:
        txt(MX, y, 22, dia, "Heavy", 9, m._WHITE)
        txt(MX, y + 4.6, 22, data_dia, "Medium", 7.5, m._GL)
        y = max(para(MX + 24, y + 0.4, MW - 24, desc, 7.5, 3.6), y + 9.5) + 4

    # DIREITA — incluído / não incluído / pagamento
    RX, RW = 222, W - 20 - 222
    y = sec(RX, 46, RW, "INCLUÍDO")
    for s in [x.replace('cabanas indicadas', 'cabana indicada') if len(data['cabins']) == 1 else x for x in INCLUIDO]:
        y = para(RX, y, RW, "· " + s, 7.5, 3.6) + 0.8
    y = sec(RX, y + 4, RW, "NÃO INCLUÍDO")
    for s in NAO_INCLUIDO:
        y = para(RX, y, RW, "· " + s, 7.5, 3.6) + 0.8
    y = sec(RX, y + 4, RW, t["formas_pagto_title"])
    y = para(RX, y, RW, t["formas_pagto_metodos"], 7, 3.3) + 0.5
    sinal = round(total * 0.25)
    para(RX, y, RW, t["formas_pagto_prazo"].format(sinal=m.fmt_clp(sinal), saldo=m.fmt_clp(total - sinal)), 7, 3.3)

    # RODAPÉ
    logo = m.LOGO_WHITE if m.LOGO_WHITE.exists() else m.LOGO_PATH
    if logo.exists():
        pdf.image(str(logo), x=(W - 17) / 2, y=H - 26, w=17)
    txt(20, H - 18, 60, "hola@mapuchile.com", "Heavy", 9, m._GL, h=5)
    txt(20, H - 13, 60, "+569 58642354", "Heavy", 9, m._GL, h=5)
    txt(W - 60, H - 13, 40, "mapuchile.com", "Heavy", 9, m._GL, "R", 5)
    pdf.output(str(out))
    if termos:
        m._append_policy_pdf(Path(out), "pt")
    return Path(out)


if __name__ == "__main__":
    a = [x for x in sys.argv[1:] if not x.startswith("--")]
    print(build(a[0], a[1], termos="--sem-termos" not in sys.argv))
