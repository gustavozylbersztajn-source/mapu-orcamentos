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

## Reservas ainda em aberto (boleta/factura pendente)
- Gustavo só emite boleta/factura DEPOIS de receber o pagamento. Reserva sem boleta (ou com boleta parcial) não está
  "fechada": IVA, valores e pagamentos estão **a confirmar**. Nesses casos, usar o IVA presumido (19% se chileno, 0 se
  estrangeiro) e marcar como "IVA a confirmar – sem boleta" (comentário na célula do nome).
- Rotina: revisar as planilhas periodicamente (reler `5. PAGAMENTOS` e `6. BOLETAS`) e atualizar o que foi fechado.
- Em 10/12/2026, sem boleta: DUDU, JAIME, VERONICA, ROMI, MARIA JOSE (2027). Boleta parcial (só o 1º pagamento): CHRISTOPHE, FLAVIA, RICARDO, FABIO, JEREMY, MAX.

## Pasta `3. RESERVA` = histórico/follow-up da reserva
- Gustavo salva ali PDFs sequenciais do avanço de cada reserva (quando foi gerada, se foi paga, mudanças). Ler TODOS, do mais
  antigo ao mais recente; o mais recente manda (cabana, datas, valor). Também mostram a ORIGEM da reserva.

## Origem e comissão (decidido em 10/12/2026)
- Cada reserva tem linha de ORIGEM (Mini Hotel = sistema próprio/direto, Airbnb ou Booking) e linha de COMISSÃO DA PLATAFORMA,
  descontada no TOTAL LÍQUIDO (como a taxa de cartão). Airbnb/Booking: repasse (payout) é líquido da comissão.
- Controle de pagamentos: linhas Pago 1..Pago 6 (data no comentário), TOTAL JÁ RECEBIDO (antes "Total pago"), Saldo a receber (cobrado − recebido).

## Dica para presumir IVA quando ainda não há boleta
- Telefone do hóspede com +56 = chileno → normalmente boleta AFECTA (19%). Chileno é afecto; estrangeiro é exento.
- Isso só vale como presunção ("IVA a confirmar"); a boleta emitida manda.

## Rotina: conferir comissão das plataformas
- Sempre bater a comissão de cada reserva Booking/Airbnb com o documento da reserva (extranet/confirmação em `3. RESERVA`
  e payout em `5. PAGAMENTOS`). Fórmula padrão na planilha: Booking 15% do subtotal; Airbnb 0 (valor lançado = repasse líquido).
  Substituir pelo valor real do documento quando houver, e marcar "comissão confirmada" no comentário.

## Reservas canceladas
- Reserva cancelada sai da planilha BOOKINGS e a pasta vai para `_AAAA/CANCELADAS` (mover só com confirmação do Gustavo).
- 10/12/2026: JUAN (Booking, Coigue 21-23/01/2027) cancelou; removido da planilha 2027.

## Hóspedes (linhas 27-29 das abas mensais)
- ADULTOS, CRIANÇAS, TOTAL HÓSPEDES por reserva (fonte no comentário). O extrato PMS NÃO traz nº de hóspedes; vem de e-mail
  'Nueva reserva', extranet Booking, Airbnb, cartão de registro, orçamento (`*_data.json`), fechamento ONTHEROAD.
  Célula em branco = sem informação (não é zero). Preencher o restante com o que o Gustavo informar.
- Linha TOTAL RESERVAS (B4 de cada aba) = nº de check-ins do mês.

## Pendências / ideias anotadas
- [ ] Ver se o Mini Hotel (PMS) consegue incluir ADULTOS/CRIANÇAS no PDF do extrato ("Extrato"/Resumen Cta.) ou em algum relatório
  exportável de reservas. Hoje o extrato não traz nº de hóspedes, o que obriga a buscar em e-mails, extranets e cartões de registro.
  (Pedido do Gustavo em 10/12/2026; depende de ele checar as configurações/relatórios do Mini Hotel.)
- [ ] Preencher hóspedes das reservas ainda em branco (ver linhas 27-29) e confirmar Eden e Cassiana.
- [ ] Reler pagamentos de 2026 que o rate limit do Dropbox cortou (fev: Alfredo, Elena, Elinie, Maria Carolina, Maria Torquato etc.; MH Cesar/Rodrigo).
- [ ] Reserva JOB|THIAGO (dez/2026, evento) ainda não lançada.
- [ ] Conferir print de cancelados do Booking (Gustavo vai mandar) contra as planilhas.

## Estado em 10/12/2026 (para retomar)
- Entregas atuais em `entregas/`: `BOOKINGS_2026_atualizado.xlsx` e `BOOKINGS_2027.xlsx` (reenviar com SendUserFile quando o Gustavo pedir; ele abre no iPad/Excel).
- Planilhas já têm: IVA pela boleta, TOTAL COBRADO/LÍQUIDO, origem (lista suspensa) + comissão/taxa automáticas, Pago 1-6, saldo, TOTAL RESERVAS, hóspedes (linhas 27-29), aba 01 com TOTAL CABINS.
- Hóspedes 2027: Dudu 3 adultos + 1 criança + 1 bebê (informado pelo Gustavo; bebê contado em Crianças). Elvira, Macarena, John sem informação (pasta `2. DOCUMENTOS` vazia); Roni 2 adultos + 3 filhas (idades desconhecidas, crianças em branco).
- Hóspedes 2026: leitura de `2. DOCUMENTOS` em andamento (resultado em `hospedes_a.json` no scratchpad); lançar quando terminar.
- Juan (2027/01) cancelado: removido da planilha e pasta movida para `_2027/CANCELADAS`.
- Gustavo quer ir "imputando junto": aceitar números dados de cabeça e marcar como "informado pelo Gustavo".

## Entrega: sempre arquivos recalculados
- Arquivos salvos só com openpyxl não têm valores em cache: no iPad/Excel em leitura as fórmulas aparecem 0/vazias.
  Antes de entregar, passar por LibreOffice (`soffice --headless --convert-to xlsx --outdir calc arquivo.xlsx`) e entregar
  a versão recalculada de `calc/` (mantém comentários, listas suspensas e células mescladas).

## Saldo a receber: estadias já realizadas = pagas (regra do Gustavo, 10/12/2026)
- Reserva com check-out já passado está PAGA por inteiro. Se os comprovantes lidos somam menos que o cobrado, lançar no próximo
  slot Pago a diferença (fórmula `=ROUND(cobrado − pagamentos anteriores,0)`) com comentário "Informado pelo Gustavo: já paga".
  Só estadias futuras (ex.: dez/2026 em diante, 2027) mostram saldo a receber de verdade.

## Divergências: confiar nos valores do Gustavo (10/12/2026)
- Gustavo afirma que as reservas realizadas estão em dia, sem divergência. Se comprovante, boleta e planilha não batem em
  estadia passada (ex.: Matt +10.000, Renata +50.000, Maria Esther +35.000; pagamentos em USD/EUR sem valor em CLP), o valor
  lançado por ele na planilha manda; a diferença vem de comprovante não lido/câmbio/boleta emitida depois. Não tratar como dívida.
- Mesmo assim, ao ler comprovantes, registrar a diferença no comentário em vez de abrir saldo a receber.

## Pendência: conferir cobrado × recebido × boletas (decidido em 10/12/2026)
- Para estadias realizadas, o valor da reserva, o total já recebido e as boletas/facturas deveriam ser IGUAIS. Hoje não são em todas.
  Os complementos "Informado pelo Gustavo: já paga" na planilha 2026 só zeram o saldo; NÃO resolvem a divergência.
- Divergências abertas (cobrado / comprovantes lidos / boletas): Matt 1.300.000/1.290.000/1.290.000; Renata 1.560.000/1.510.000/1.510.000
  (USD/EUR convertidos); Maria Esther 900.000/270.000/865.000; Christophe 1.525.000/381.250/381.250; Ricardo 1.688.000/420.000/420.000;
  Flavia 1.525.000/1.525.000/1.137.580; Tulio 13.492.922/13.523.000; Laura 12.483.267/9.875.590/12.915.590.
  Comprovantes não lidos: fev (Emilia, Alfredo, Elena, Torquato, Elinie, e parte de Aurelio, Hernan, Agostina, Maria Esther, Juan Pablo,
  Juan Felipe, Bárbara) e abril (MH Cesar, MH Rodrigo).
- Plano quando o Gustavo for atualizando: ele passa os valores corretos; reler comprovantes pendentes; opcional: linhas
  TOTAL BOLETAS/FACTURAS e DIFERENÇA em cada reserva. Gustavo prefere ir passando as informações aos poucos.
