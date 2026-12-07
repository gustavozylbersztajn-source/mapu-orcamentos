# Pendências MAPU orçamentos

## Bug do café da manhã (planilha base e gerador) — A FAZER
- Nas abas `BUDGET <CABANA>` o café é contado em dobro: `B31 = 'BASE PAX'!$B$6` (=1) alimenta `E31` (52.000), que entra em `E49`; `I31` já calcula os 4 cafés (208.000); `J49 = I49 + E49` soma ambos, resultando em 5 cafés em vez de 4.
- Correção: `B31 = 0` nas abas de cabana do template padrão `ANOMESDIA_nomecliente.xlsx` (edição manual no Excel, pois o Dropbox MCP não edita células).
- Gerador (`gerar_orcamento.py`, `populate_excel`): adicionar `"B31": 0` ao dict `cells` de cada cabana. Não aplicado ainda.
- Já corrigido manualmente apenas na planilha `20271025_WILDPATAGONIA.xlsx` (Wild Patagônia 2027).

## Wild Patagônia 2027 — em aberto
- Almoço Nanty Fall com quantidade 0 na BASE PAX e sem linha para degustação de vinho; PDF já os descreve como incluídos.
- PDF final precisa ser salvo manualmente em `4.ORCAMENTOS/2027/10/20271025_WILDPATAGONIA/1. ORCAMENTO/`; PDF e JSON antigos de teste (UAELD, datas 24–28/10) ainda estão na pasta.
- Scripts: `planilha_para_pdf.py` (JSON + PDF oficial) e `proposta_simples.py` (proposta de 1 página).
