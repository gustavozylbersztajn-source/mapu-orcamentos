#!/usr/bin/env python3
"""
MAPU — Planilha corrigida -> data.json -> PDF oficial (layout Completo / tipo 2).

Uso:
    python3 planilha_para_pdf.py <planilha.xlsx> [pasta_saida] [--lang pt|es|en] [--agency]

Lê os valores já calculados (salvos pelo Excel) da planilha, sem recalcular nada:
  CALENDAR        -> datas, noites, nome do programa
  BUDGET RESUMO   -> cabanas, pax, hospedagem por cabana
  BASE PAX        -> refeições, bebidas, atividades, transporte, experiências, extras, quincho
  RESULTADO       -> totais por categoria e total final

Gera <slug>_data.json (mesmo formato do app) e o PDF usando generate_pdf() do
gerar_orcamento.py, com os totais da planilha sobrepondo o cálculo do Python.
Não escreve em Dropbox; a pasta de saída é local.
"""
import argparse
import json
import sys
from datetime import datetime, date
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).parent))
import gerar_orcamento as m

# (primeira_linha, ultima_linha) de cada bloco na aba BASE PAX
ROWS = {
    "food":        (6, 21),
    "drinks":      (27, 33),
    "activities":  (37, 46),
    "transport":   (50, 54),
    "experiences": (58, 60),
    "extras":      (64, 69),
    "quincho":     (73, 73),
}

NAMES_PT = {
    "BREAKFAST (ADULTO + CRIANÇA)": "Café da manhã",
    "SNACKS": "Snacks",
    "HOTTUBE": "Hot tub",
    "TREKKING 1/2 DAY": "Trekking meio dia",
    "TREKKING FULL DAY": "Trekking dia inteiro",
    "FLOTADA FAMILIAR": "Flotada familiar",
    "RAFTING 1/2 DAY": "Rafting meio dia",
    "RAFTING FULL DAY": "Rafting dia inteiro",
    "CABALGADA 1/2 DAY": "Cavalgada meio dia",
    "CABALGADA FULL DAY": "Cavalgada dia inteiro",
    "LANCHA YELCHO": "Lancha Yelcho",
    "RECREACAO INFANTIL 3HS": "Recreação infantil 3h",
    "TRANSFER AEROPORTO CHEGADA": "Transfer aeroporto (chegada)",
    "TRANSFER AEROPORTO PARTIDA": "Transfer aeroporto (partida)",
    "TRANSFERS INTERNO": "Transfers internos",
    "SUCOS": "Sucos", "OUTROS": "Outras bebidas", "CERVEJAS": "Cervejas",
    "VINHOS": "Vinhos", "DRINKS": "Drinks", "COOLER": "Cooler",
    "COORDENAÇÃO PRODUÇÃO": "Coordenação de produção",
    "EXTRA MÃO DE OBRA": "Mão de obra extra",
    "TAXA LIMPEZA CHECK IN / CHECKOUT": "Limpeza check-in / check-out",
    "TAXA LIMPEZA DIARIA": "Limpeza diária",
    "SOUVENIR": "Souvenir",
    "ASSISTENTE COORDENAÇÃO": "Assistente de coordenação",
    "QUINCHO DAY USE / CABIN": "Quincho day use",
}


def _name(raw):
    raw = " ".join(str(raw).split())
    if raw in NAMES_PT:
        return NAMES_PT[raw]
    import re
    mm = re.match(r"(LUNCH|DINNER) (\d+)(?: - (.*))?$", raw)
    if mm:
        kind = "Almoço" if mm.group(1) == "LUNCH" else "Jantar"
        extra = f" — {mm.group(3).title()}" if mm.group(3) else ""
        return f"{kind} {mm.group(2)}{extra}"
    return raw.title()


def _num(v):
    return v if isinstance(v, (int, float)) else 0


def read_workbook(xlsx):
    wb = openpyxl.load_workbook(xlsx, data_only=True)
    cal, res, bp, rs = wb["CALENDAR"], wb["BUDGET RESUMO"], wb["BASE PAX"], wb["RESULTADO"]
    return cal, res, bp, rs


def build_data(xlsx, lang="pt", agency=False, exchange=None):
    cal, res, bp, rs = read_workbook(xlsx)

    def d(v):
        return v.date() if isinstance(v, datetime) else v
    checkin, checkout = d(cal["C2"].value), d(cal["C3"].value)
    nights = (checkout - checkin).days
    client_raw = str(cal["K2"].value or rs["C3"].value or "PROGRAMA").strip()

    cabins = {}
    for col in "CDEF":
        name = res[f"{col}9"].value
        a, k = int(_num(res[f"{col}5"].value)), int(_num(res[f"{col}6"].value))
        ativa = res[f"{col}8"].value  # SIM = 1 / NÃO = 0
        if name and a + k > 0 and ativa != 0:
            cabins[str(name).strip()] = {"adults": a, "infants": k}

    extras_sel = {}
    for cat in ("drinks", "activities", "transport", "experiences", "extras", "quincho"):
        lo, hi = ROWS[cat]
        items = {}
        for r in range(lo, hi + 1):
            qty = _num(bp[f"B{r}"].value)
            if bp[f"A{r}"].value and qty > 0:
                info = {"name": _name(bp[f"A{r}"].value), "qty": qty}
                if cat == "activities":
                    info["is_per_pax"] = True
                if cat == "transport":
                    # chegada/partida = por passageiro; interno = por trecho
                    info["is_transfer"] = "INTERNO" not in str(bp[f"A{r}"].value).upper()
                    if not info["is_transfer"]:
                        info["is_per_pax"] = False
                items[r] = info
        extras_sel[cat] = items

    adults = sum(c["adults"] for c in cabins.values())
    infants = sum(c["infants"] for c in cabins.values())

    slug_client = client_raw.upper().replace(" ", "")
    return {
        "client_raw": client_raw, "client": slug_client,
        "checkin": checkin, "checkout": checkout, "nights": nights,
        "cabins": cabins, "total_adults": adults, "total_infants": infants,
        "exchange": exchange or m._fetch_exchange_rate(),
        "meals": {}, "mapu_team": 0,
        "agency": agency, "chilean_client": False, "lang": lang,
        "adjustments": {}, "email_cliente": "", "telefone_cliente": "",
        "tipo": 2, "extras_sel": extras_sel,
        "source_xlsx": Path(xlsx).name,
    }


def build_calcs(xlsx, data):
    """Totais vindos da planilha (RESULTADO / BUDGET RESUMO / BASE PAX)."""
    cal, res, bp, rs = read_workbook(xlsx)
    pax = data["total_adults"] + data["total_infants"]

    # Linhas de alimentação: valor de venda x quantidade x pax
    food_breakdown = []
    for r in range(*[ROWS["food"][0], ROWS["food"][1] + 1]):
        label, qty = bp[f"A{r}"].value, _num(bp[f"B{r}"].value)
        if not label or qty <= 0:
            continue
        price = _num(bp[f"D{r}"].value)
        if r == 6:   # café: cobrado por noite (qtd = noites), adulto/criança
            qty = data["nights"]
            adult = _num(bp["G6"].value) * data["total_adults"] * qty
            child = _num(bp["H6"].value) * data["total_infants"] * qty
            amount = adult + child
        else:
            amount = price * qty * pax
        food_breakdown.append({"label": _name(label), "qty": int(qty), "amount": round(amount)})

    cabin_breakdown = {}
    for col in "CDEF":
        name = res[f"{col}9"].value
        if name and str(name).strip() in data["cabins"]:
            c = data["cabins"][str(name).strip()]
            cabin_breakdown[str(name).strip()] = {
                "adults": c["adults"], "infants": c["infants"],
                "amount": round(_num(res[f"{col}10"].value)),
                "discount": 0,
                "food_amount": 0, "meal_plan": "",
            }

    def v(cell):
        return round(_num(rs[cell].value))

    # RESULTADO: E28 = total sem agência (cash); E32 = total com agência (cash)
    total = v("E28")
    total_agency = v("E32")
    final = total_agency if data["agency"] else total
    calcs = {
        "lodging": v("E11"), "food": v("E13"), "beverages": v("E15"),
        "activities": v("E17"), "transport": v("E19"),
        "experiences": v("E21"), "extras": v("E23"), "quincho": v("E25"),
        "mapu_team": 0, "extra_discount_pct": 0, "extra_discount_amt": 0,
        "discount_total": 0, "cabin_breakdown": cabin_breakdown,
        "food_breakdown": food_breakdown, "food_lines": [],
        "meal_plan": "", "food_embedded": False,
        "total": total, "total_bruto": total, "iva": 0,
        "agency_fee": (total_agency - total) if data["agency"] else 0,
        "cc_fee": 0, "cc_rate": 0.05,
        "total_cc": final,
    }
    calcs["usd_ref"] = final / data["exchange"]
    calcs["per_adult"] = final / max(data["total_adults"], 1)
    return calcs


def check_totals(calcs):
    parts = sum(calcs[k] for k in ("lodging", "food", "beverages", "activities",
                                   "transport", "experiences", "extras", "quincho"))
    fb = sum(x["amount"] for x in calcs["food_breakdown"])
    problems = []
    if parts != calcs["total"]:
        problems.append(f"soma das categorias ({parts:,}) != total da planilha ({calcs['total']:,})")
    if fb != calcs["food"]:
        problems.append(f"linhas de alimentação ({fb:,}) != alimentação da planilha ({calcs['food']:,})")
    return problems


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx")
    ap.add_argument("outdir", nargs="?", default=".")
    ap.add_argument("--lang", default="pt")
    ap.add_argument("--agency", action="store_true")
    a = ap.parse_args()

    data = build_data(a.xlsx, lang=a.lang, agency=a.agency)
    calcs = build_calcs(a.xlsx, data)
    problems = check_totals(calcs)
    for p in problems:
        print("  ⚠", p)

    client_path = Path(a.outdir)
    (client_path / "1. ORCAMENTO").mkdir(parents=True, exist_ok=True)
    slug = Path(a.xlsx).stem
    jp = m._save_data_json(data, client_path, slug)
    print("  ✓ JSON:", jp)
    pdf = m.generate_pdf(data, calcs, client_path, slug, "01")
    print("  ✓ PDF :", pdf)
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())
