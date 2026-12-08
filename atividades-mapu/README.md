# MAPU · Atividades (sistema de reservas independente)

Sistema próprio do MAPU. **Não tem ligação com o sistema do Mitch** (outra planilha, outro script, outra página).

Planilha: "MAPU Atividades - Reservas" (conta Google do MAPU, mapuchilelodge@gmail.com). A página de reservas grava direto nela.

## Colocar no ar (uma vez)
1. Abra a planilha → Extensões → Apps Script.
2. Cole o conteúdo de `Code.gs` no arquivo `Código.gs` (apague o que estiver lá).
3. Crie um arquivo HTML chamado `Index` e cole o conteúdo de `Index.html`.
4. Implantar → Nova implantação → App da Web. Executar como: você. Quem pode acessar: qualquer pessoa. Autorize quando pedir. Copie o link: é a página de reservas (PT/EN/ES).

## Como funciona
- **Atividades** (aba): preencha uma linha por atividade (nome, duração, dificuldade, idade mínima, preço USD, Ativa = Sim, descrições PT/EN/ES). Só as ativas aparecem para o cliente.
- O cliente escolhe a atividade, a **data no calendário**, o horário preferido e o número de pessoas. Pode pedir várias atividades de uma vez.
- Cada atividade pedida vira uma linha na aba **Reservas**, com Status e Pagamento "Pendente". O cliente e o MAPU recebem e-mail.
- Para confirmar: selecione a linha em Reservas e use o menu **MAPU Atividades → Confirmar reserva da linha selecionada**. Marca "Confirmada" e avisa o cliente. Pagamento: mude a coluna Pagamento para "Pago".
- **Configuração** (aba): e-mail e WhatsApp do MAPU. Opcionais: "Inscrições abertas" (Sim/Não) e "Instruções de pagamento (PT/EN/ES)".

## Pendências
- Incluir mais atividades no guia (PDF PT/EN/ES) e na aba Atividades. Falta o conteúdo.
- O botão "Reserve online" dos PDFs ainda aponta para o site do Mitch; trocar para o link deste sistema depois de publicado.

## Sem o menu Extensões (ex.: iPad)
Abra script.google.com no navegador, crie um Novo projeto, cole `Code.gs` e crie o arquivo `Index`. O código já aponta para a planilha pelo ID. Nesse caso o menu "Confirmar reserva" não existe: confirme mudando o Status para "Confirmada" na planilha.

## Estado em 08/12/2026 (para retomar)
- App publicado na conta do MAPU (mapuchilelodge@gmail.com): página abre (PT/EN/ES), mas dá "sem permissão" ao ler a planilha.
- Causa: o `SHEET_ID` do `Code.gs` aponta para uma cópia cujo dono é a conta pessoal, não a do MAPU.
- Falta: refazer a cópia da planilha original logado só como MAPU (aba privada, Arquivo > Fazer uma cópia), trocar o `SHEET_ID` no `Code.gs`, colar no projeto do MAPU e publicar nova versão (Deploy > Manage deployments > lápis > New version).
- Depois: preencher a aba Atividades, fazer uma reserva de teste e trocar o botão "Reserve online" dos 3 PDFs pelo link do app.
- Não mexer no projeto "Untitled project" de 26/11 na conta do MAPU (pode ser do sistema do Mitch).
