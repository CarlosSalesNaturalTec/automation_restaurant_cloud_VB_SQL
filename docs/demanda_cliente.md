# Demanda: Food Control na nuvem

Fontes: **[S]** solicitação do responsável pelo produto; **[L]** funcionalidade do aplicativo atual (`doc/levantamento-inicial.md`). Do aplicativo atual aproveita-se apenas **o que** ele faz.

## 1. Objetivo [S]
Oferecer a vários bares e restaurantes um sistema online de operação e de relacionamento com o consumidor, com baixo custo de operação.

## 2. Acesso [S]
- Cada estabelecimento é identificado e acessado de forma simples pelo endereço (URL).
- A página inicial da aplicação apresenta o produto, suas funcionalidades e um formulário para aquisição.
- Aparelhos: computador ou tablet no caixa; celular para o garçom.
- Com computador: impressão em impressoras térmicas não fiscais Daruma ou Elgin.
- Sem computador: todos os recursos, exceto impressão.
- Sem integrações com outros sistemas.

## 3. Relacionamento com o consumidor (novo) [S]
- QR-code nas mesas leva direto à página do estabelecimento.
- A página exibe cardápio, promoções e o programa de relacionamento.
- Acúmulo de pontos conforme o consumo.
- Cadastro opcional: nome, e-mail, WhatsApp, data de nascimento (para brindes e promoções) e observações gerais.
- Módulo de relacionamento com o cliente para uso do estabelecimento.

## 4. Operação [L]
**Mesas e consumo:** mapa de mesas livres, ocupadas e avulsas; lançamento de itens com garçom, quantidade e observação; acréscimo ou desconto no preço; exclusão de item com motivo; transferência de mesa; venda rápida sem mesa.

**Conta:** gorjeta opcional de 10%, editável; pagamento parcial; vários meios de pagamento na mesma conta; troco; divisão por pagantes; extrato; encerramento.

**Caixa:** abertura com saldo inicial e garçons escalados; saídas; recebimentos por meio de pagamento; diárias e gorjetas; fechamento com resumo; consulta a caixas anteriores. Não fecha com contas em aberto.

**Crediário próprio:** responsável, contato e vencimento; recebimento total ou parcial.

**Estoque:** baixa na venda; ficha técnica com insumos; reposição por fornecedor; ajuste; estoque mínimo.

**Cadastros:** produtos, insumos, grupos, mesas, garçons, usuários.

**Relatórios:** caixas no período; produtos vendidos; cartões a receber; crediário; recebimentos; exclusões; gorjetas; preços alterados.

**Impressão:** extrato da mesa e gorjetas.

## 5. Comportamento esperado onde o aplicativo atual falha
- Valores sempre com centavos, em todos os totais.
- Venda rápida cobra a quantidade total, registra o meio de pagamento correto e não afeta nenhuma mesa.
- Pagamento parcial é sempre abatido do saldo.
- Crediário não conta como cartão nem é somado duas vezes; saldo inicial não é venda.
- Baixa e estorno de insumos respeitam a quantidade vendida ou excluída.
- Caixa fechado não muda. Correções geram novo registro.
- Transferir para mesa ocupada exige confirmação para juntar as contas.

## 6. Complementos [S]
Ver `respostas_cliente.md`: garçom sem smartphone com comanda de papel, praticidade com itens padrão e conteúdo do QR-code impresso.
