# Análise Preliminar de Discovery — Food Control na nuvem

## 1. Desconstrução do Problema
* **Dor Real do Negócio:** são duas dores distintas.
  * *Fornecedor:* o produto atual é instalado loja a loja, difícil de vender, atualizar e manter.
  * *Estabelecimento:* controla mesas e caixa em um único computador e não conhece nem fideliza quem consome.
* **Solução Assumida pelo Cliente:** sistema online para vários estabelecimentos, mantendo as funções atuais e acrescentando relacionamento por QR-code.
* **Avaliação crítica:**
  * O escopo reúne três produtos: operação, relacionamento e venda do próprio sistema. Entregar tudo junto atrasa a validação.
  * O garçom no celular cria uma necessidade nova: **como a cozinha e o bar ficam sabendo do pedido**. O aplicativo atual não resolve isso.
  * "Sem integrações" exclui confirmação automática de Pix e cartão, cobrança automática da assinatura e envio automático por WhatsApp.
  * Pontos têm valor financeiro. Acúmulo sem conferência da equipe abre espaço para fraude.

## 2. Mapeamento de Personas Ocultas
* **Administrador da plataforma (Natural Tecnologia):** recebe interessados, cria, suspende e acompanha estabelecimentos. Não foi citado, mas é indispensável.
* **Dono ou gerente:** cadastros, preços, promoções, pontos, relatórios, autorizações.
* **Operador de caixa:** abre e fecha caixa, encerra contas, imprime.
* **Garçom:** lança consumo pelo celular.
* **Cozinha e bar:** precisam receber os pedidos.
* **Consumidor identificado:** consulta cardápio, acumula e resgata pontos.
* **Consumidor anônimo:** só consulta; o cadastro é opcional.
* **Interessado na compra:** preenche o formulário de aquisição.

## 3. Avaliação de Maturidade e Lacunas Críticas
**Maturidade:** alta na operação, baixa em relacionamento e comercialização. **Cenário A.**

Lacunas levadas ao questionário:
1. Funcionamento durante queda de internet.
2. O que ocorre após o formulário de aquisição e como se cobra.
3. Aviso de pedidos à cozinha e ao bar.
4. O que o consumidor pode fazer pelo QR-code além de consultar.
5. Como o consumo é ligado ao consumidor.
6. Pontos em contas divididas.
7. Como o consumidor acessa seus pontos com segurança.
8. Como promoções e brindes chegam ao consumidor.
9. Regra de repasse da gorjeta.
10. Quem autoriza desconto, exclusão e ajuste de estoque.

Premissas adotadas, válidas se não houver objeção:
* Cada estabelecimento vê somente seus próprios dados, inclusive os consumidores e pontos.
* Não há migração de dados do aplicativo antigo.
* Um caixa aberto por vez em cada estabelecimento, como hoje.
* Pix entra como meio de pagamento apenas registrado, sem confirmação automática.
* Cada estabelecimento define conversão, validade e brindes do programa de pontos.
* Sem emissão de documento fiscal: o extrato impresso é apenas conferência.
* Um QR-code por mesa, gerado pelo sistema para impressão.
* Uso de dados pessoais somente com aceite, e exclusão a pedido.
* Sem reservas e sem entrega (delivery).

## 4. Estratégia de Mitigação de Riscos (MVP)
* **Entrega 1 — Operação:** estabelecimentos, acesso, cadastros, mesas, consumo, conta, caixa e impressão. Validar com um estabelecimento piloto.
* **Entrega 2 — Relacionamento:** página pública, cardápio, promoções, QR-code, cadastro e pontos.
* **Entrega 3 — Gestão e venda:** estoque com ficha técnica, crediário, relatórios completos, página do produto e formulário de aquisição.

Validar primeiro:
* Impressão real em uma Daruma e uma Elgin.
* Uso pelo garçom no celular em horário de pico, com a rede sem fio do local.
* Identificação do consumidor no encerramento sem atrasar a fila do caixa.
* Demora aceitável no primeiro acesso após período sem uso, consequência da prioridade de baixo custo.
