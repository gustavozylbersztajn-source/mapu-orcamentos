# MAPU Lodge — regras para planilhas BOOKINGS (reservas)

Dono: Gustavo (fala português). Planilhas `BOOKINGS_2026.xlsx` / `BOOKINGS_2027.xlsx` no Dropbox
(`/Family Room/4.MAPU/4.RESERVAS/_2026`, `_2027`). Só entram **reservas** (4.RESERVAS), nunca orçamentos.

## Fonte dos dados (pasta de cada reserva: `_AAAA/MM/AAAAMMDD_CLIENTE_CABANA`)
- `3. RESERVA`: extratos do PMS (check-in/out, cabana, diária, país). É um retrato por data, não o saldo atual.
- `5. PAGAMENTOS`: pagamentos reais (único lugar para saber o que já foi pago).
- `6. BOLETAS`: boletas/facturas emitidas. **Define o IVA**: boleta/factura *exenta* = sem IVA; *afecta* = 19%.
  Não presumir IVA por nacionalidade quando houver boleta; ler a boleta.
- `1. ORCAMENTO` são modelos em branco/orçamentos: não usar como valor realizado.
- 2027 fica em `_2027` (com underscore). Ignorar subpastas `CANCELADAS`. ONTHEROAD: clientes em `6.CLIENTES/*`.

## Layout das abas mensais (`01`..`12`)
Uma coluna por reserva (a partir de D; pode haver colunas em branco antes). Linhas: 1 nome, 2 cabana, 3 check-in,
4 check-out, 5 diária, 6 noites, 7 subtotal cabana (valor SEM IVA), 8-10 serviços/consumos/produtos, 11 subtotal,
12 descontos, 13 IVA 19% (`=X7*0.19`, ou 0 se exento), 14 taxa cartão/PayPal (`=X7*0.04`; zerar se pago por transferência),
15 TOTAL COBRADO = 11+13-12 (o que o cliente paga), 16 TOTAL LÍQUIDO = 15-13-14 (o que fica para o dono).
Aba `TOTAL` soma os 12 meses. A taxa de cartão é DESCONTADA do total pago, nunca somada.

## Entrega
`put_file` do Dropbox não funciona nesta sessão: entregar via SendUserFile e commit em `entregas/`.
