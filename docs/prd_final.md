# Product Requirements Document (PRD) — Food Control Online

## 1. Visão Geral e Problema
Bares e restaurantes de pequeno e médio porte controlam mesas, contas e caixa em um único computador ou no papel. Perdem tempo no lançamento, erram valores e não conhecem quem consome. Para a Natural Tecnologia, o produto atual, instalado loja a loja, é caro de vender, atualizar e manter.

**Objetivo:** oferecer um serviço online único para vários estabelecimentos, que:
* agilize o lançamento de pedidos, com ou sem celular na mão do garçom;
* feche contas e caixa com valores corretos;
* crie relacionamento com o consumidor por QR-code na mesa, com cardápio, promoções e pontos;
* tenha custo de operação muito baixo por estabelecimento.

**Princípio de uso:** praticidade no lançamento. Toda escolha já vem com um item padrão, e o usuário só mexe na exceção.

## 2. Personas
* **Administrador da plataforma (Natural Tecnologia):** recebe interessados, libera e suspende estabelecimentos. Quer vender e manter sem visitas técnicas.
* **Gerente ou dono:** cadastra produtos, equipe, promoções e regras; acompanha resultados. Quer controle e clientes que voltem.
* **Operador de caixa:** usa computador ou tablet. Lança comandas de papel, encerra contas, controla o caixa e imprime quando há computador. Quer velocidade e conferência fácil.
* **Garçom com smartphone:** lança pedidos na mesa. Quer poucos toques.
* **Garçom sem smartphone:** anota em comanda de papel e a entrega ao caixa. Quer que o pedido chegue logo à cozinha, em seu nome.
* **Equipe de produção (cozinha e bar):** prepara os pedidos. Quer fila clara, na ordem de chegada.
* **Consumidor:** consulta o cardápio sem cadastro. Se quiser, cadastra-se para pontos e brindes.
* **Interessado:** conhece o produto pela página inicial e pede contato.

## 3. Escopo do MVP
* **Dentro do Escopo**, em três entregas:
  * **Entrega 1 — Operação:** administração de estabelecimentos; acesso por endereço próprio; equipe e perfis; cadastros; mesas; lançamento pelo garçom e pelo caixa; cozinha e bar; conta e pagamentos; venda rápida; caixa; impressão.
  * **Entrega 2 — Relacionamento:** QR-code das mesas; página do estabelecimento; cardápio; promoções; chamar garçom e pedir conta; cadastro do consumidor; pontos e brindes; aniversariantes.
  * **Entrega 3 — Gestão e venda:** estoque com ficha técnica; crediário próprio; relatórios completos; página inicial do produto e formulário de aquisição.
* **Fora de Escopo:**
  * Emissão de documento fiscal. O extrato é apenas conferência.
  * Confirmação automática de Pix ou cartão; o meio de pagamento é apenas registrado.
  * Pedido feito pelo próprio consumidor.
  * Entrega em domicílio, aplicativos de entrega e reservas.
  * Envio automático de mensagens por WhatsApp e campanhas por e-mail.
  * Cobrança automática da assinatura.
  * Operação sem internet.
  * Migração de dados do aplicativo antigo.
  * Mais de um caixa aberto ao mesmo tempo no mesmo estabelecimento.
  * Impressão a partir de tablet ou celular.
  * Pontos compartilhados entre estabelecimentos.

## 4. Histórias de Usuário e Critérios de Aceitação

### Épico 1: Estabelecimentos e acesso
* **US 1.1:** Como administrador da plataforma, eu quero criar e suspender estabelecimentos para que cada cliente use o serviço de forma independente.
  * **Critérios de Aceitação:**
    * *Cenário 1:* criação
      * **Dado** um nome de endereço ainda não usado
      * **Quando** o administrador cria o estabelecimento
      * **Então** o endereço próprio passa a funcionar e o gerente recebe o acesso inicial
    * *Cenário 2:* endereço indisponível
      * **Dado** um nome já usado ou reservado pelo sistema
      * **Quando** o administrador tenta usá-lo
      * **Então** a criação é impedida e o sistema sugere uma alternativa
    * *Cenário 3:* suspensão
      * **Dado** um estabelecimento ativo
      * **Quando** o administrador o suspende
      * **Então** a equipe vê um aviso e não faz novos lançamentos, a página pública informa indisponibilidade e nenhum dado é apagado
* **US 1.2:** Como gerente, eu quero cadastrar a equipe com perfis para que cada pessoa acesse só o que precisa.
  * **Critérios de Aceitação:**
    * *Cenário 1:* garçom sem smartphone
      * **Dado** um garçom que não usará o sistema
      * **Quando** o gerente o cadastra sem acesso
      * **Então** ele não recebe login, mas pode ser escolhido nos lançamentos, na escala e nas gorjetas
    * *Cenário 2:* ação não permitida
      * **Dado** um garçom conectado
      * **Quando** ele tenta dar desconto, excluir item ou ajustar estoque
      * **Então** a ação é recusada, com orientação para procurar o caixa ou o gerente
    * *Cenário 3:* isolamento
      * **Dado** um usuário de um estabelecimento
      * **Quando** ele tenta abrir dados de outro
      * **Então** o acesso é negado e nenhum dado é exibido
    * *Cenário 4:* senha errada
      * **Dado** 5 tentativas seguidas com senha incorreta
      * **Quando** ocorre a tentativa seguinte
      * **Então** o acesso fica bloqueado por 15 minutos

### Épico 2: Lançamento de pedidos
* **US 2.1:** Como garçom com smartphone, eu quero lançar itens na mesa com poucos toques para que o pedido chegue logo à produção.
  * **Critérios de Aceitação:**
    * *Cenário 1:* lançamento padrão
      * **Dado** caixa aberto e a mesa selecionada
      * **Quando** o garçom toca em um produto e confirma
      * **Então** o item é lançado com quantidade 1, preço de cadastro e o próprio garçom, sem outro preenchimento
    * *Cenário 2:* vários itens
      * **Dado** a mesa selecionada
      * **Quando** o garçom toca em vários produtos, ou repetidamente no mesmo
      * **Então** as quantidades se somam e tudo é enviado em uma única confirmação
    * *Cenário 3:* caixa fechado
      * **Dado** que não há caixa aberto
      * **Quando** o garçom tenta lançar
      * **Então** o lançamento é impedido e a mensagem informa que o caixa precisa ser aberto
    * *Cenário 4:* lançamentos simultâneos
      * **Dado** dois usuários lançando na mesma mesa ao mesmo tempo
      * **Quando** ambos confirmam
      * **Então** todos os itens ficam registrados e o total da conta corresponde à soma
    * *Cenário 5:* falha de conexão
      * **Dado** um lançamento em envio
      * **Quando** a conexão cai
      * **Então** o sistema avisa que não foi concluído, mantém os itens na tela, e uma nova tentativa não duplica o pedido
* **US 2.2:** Como operador de caixa, eu quero lançar a comanda de papel de um garçom sem smartphone para que o pedido siga o mesmo caminho dos demais.
  * **Critérios de Aceitação:**
    * *Cenário 1:* lançamento da comanda
      * **Dado** uma comanda de papel entregue ao caixa
      * **Quando** o operador informa mesa, garçom e itens em uma única tela e confirma
      * **Então** todos os itens são lançados de uma vez, em nome do garçom, com o operador registrado como autor, e seguem para a produção
    * *Cenário 2:* garçom padrão
      * **Dado** uma mesa que já tem garçom responsável
      * **Quando** o operador seleciona a mesa
      * **Então** esse garçom já aparece escolhido e pode ser trocado
    * *Cenário 3:* mesa sem garçom
      * **Dado** uma mesa livre
      * **Quando** o operador inicia o lançamento
      * **Então** aparece escolhido o último garçom usado naquele aparelho e, se não houver, o primeiro da escala
    * *Cenário 4:* comanda seguinte
      * **Dado** uma comanda confirmada
      * **Quando** o lançamento termina
      * **Então** a tela volta pronta para a próxima, com o cursor na mesa
* **US 2.3:** Como equipe de produção, eu quero receber os pedidos em tela ou impressos para preparar na ordem certa.
  * **Critérios de Aceitação:**
    * *Cenário 1:* pedido em tela
      * **Dado** um grupo de produtos direcionado à cozinha
      * **Quando** um item desse grupo é lançado
      * **Então** ele aparece na tela da cozinha em até 3 segundos, com mesa, garçom, quantidade, observação e horário
    * *Cenário 2:* pedido impresso
      * **Dado** impressão de pedidos ativada e um computador conectado à impressora
      * **Quando** um item é lançado de qualquer aparelho
      * **Então** o pedido entra na fila de impressão desse computador
    * *Cenário 3:* falha de impressão
      * **Dado** um pedido na fila
      * **Quando** o computador está desligado ou a impressão não é confirmada
      * **Então** o pedido permanece pendente, com aviso ao caixa e opção de reimprimir
    * *Cenário 4:* item pronto
      * **Dado** um item na tela da produção
      * **Quando** a equipe o marca como pronto
      * **Então** ele sai da fila e aparece como pronto para o garçom e para o caixa
* **US 2.4:** Como operador de caixa ou gerente, eu quero excluir itens e alterar preços com registro para corrigir erros sem perder o controle.
  * **Critérios de Aceitação:**
    * *Cenário 1:* exclusão parcial
      * **Dado** 3 unidades lançadas de um produto
      * **Quando** o operador exclui 1
      * **Então** restam 2, o total é recalculado, o estoque correspondente é devolvido, a produção é avisada e ficam registrados motivo, autor e horário
    * *Cenário 2:* preços diferentes
      * **Dado** o mesmo produto lançado com dois preços
      * **Quando** o operador exclui um deles
      * **Então** somente o lançamento escolhido é afetado
    * *Cenário 3:* desconto maior que o preço
      * **Dado** um item de R$ 10,00
      * **Quando** o operador informa desconto de R$ 12,00
      * **Então** o desconto é recusado

### Épico 3: Mesas e contas
* **US 3.1:** Como membro da equipe, eu quero ver o mapa de mesas para saber onde atender.
  * **Critérios de Aceitação:**
    * *Cenário 1:* atualização
      * **Dado** o mapa aberto em vários aparelhos
      * **Quando** uma mesa é ocupada, liberada ou faz um chamado
      * **Então** todos mostram a mudança em até 3 segundos
    * *Cenário 2:* mesa avulsa
      * **Dado** um grupo sem mesa cadastrada
      * **Quando** a equipe cria uma mesa avulsa com uma descrição
      * **Então** ela recebe a próxima numeração livre e deixa o mapa após o encerramento
* **US 3.2:** Como membro da equipe, eu quero transferir uma conta de mesa para acompanhar o cliente.
  * **Critérios de Aceitação:**
    * *Cenário 1:* destino livre
      * **Dado** uma conta aberta
      * **Quando** ela é transferida para uma mesa livre
      * **Então** itens, pagamentos parciais e horário de abertura acompanham a conta, e a mesa de origem fica livre
    * *Cenário 2:* destino ocupado
      * **Dado** uma mesa de destino ocupada
      * **Quando** a transferência é solicitada
      * **Então** o sistema pergunta se deve juntar as contas, com "Não juntar" como padrão
* **US 3.3:** Como operador de caixa, eu quero encerrar contas com vários meios de pagamento para atender grupos sem erro.
  * **Critérios de Aceitação:**
    * *Cenário 1:* encerramento padrão
      * **Dado** uma conta de R$ 100,00 com gorjeta de 10%
      * **Quando** o operador abre o encerramento
      * **Então** a tela mostra total de R$ 110,00, meio de pagamento padrão escolhido e valor já preenchido, bastando confirmar
    * *Cenário 2:* pagamento misto
      * **Dado** um total de R$ 110,00
      * **Quando** o operador registra R$ 60,00 em Pix
      * **Então** o próximo pagamento já aparece com os R$ 50,00 restantes
    * *Cenário 3:* troco
      * **Dado** um saldo de R$ 50,00
      * **Quando** são recebidos R$ 60,00 em dinheiro
      * **Então** o sistema mostra troco de R$ 10,00 e registra R$ 50,00 como recebido
    * *Cenário 4:* valor insuficiente
      * **Dado** um saldo pendente
      * **Quando** o operador tenta encerrar
      * **Então** o encerramento é impedido e o valor que falta é mostrado
    * *Cenário 5:* pagamento parcial
      * **Dado** um pagamento parcial de R$ 30,00
      * **Quando** itens ou gorjeta são alterados depois
      * **Então** os R$ 30,00 continuam abatidos do saldo
    * *Cenário 6:* conta em alteração
      * **Dado** uma conta em encerramento
      * **Quando** outro usuário lança um item nela
      * **Então** o encerramento não é concluído com o valor antigo e o operador vê o novo total
* **US 3.4:** Como operador de caixa, eu quero fazer venda rápida para atender quem compra no balcão.
  * **Critérios de Aceitação:**
    * *Cenário 1:* quantidade maior que 1
      * **Dado** um produto de R$ 5,00
      * **Quando** são vendidas 3 unidades no débito
      * **Então** são registrados R$ 15,00 em débito, sem alterar nenhuma mesa

### Épico 4: Caixa e impressão
* **US 4.1:** Como operador de caixa, eu quero abrir e fechar o caixa para prestar contas do turno.
  * **Critérios de Aceitação:**
    * *Cenário 1:* abertura
      * **Dado** que não há caixa aberto
      * **Quando** o operador inicia a abertura
      * **Então** aparecem saldo inicial R$ 0,00 e os garçons da escala anterior já marcados, prontos para confirmar
    * *Cenário 2:* contas abertas
      * **Dado** ao menos uma conta aberta
      * **Quando** o operador tenta fechar o caixa
      * **Então** o fechamento é impedido e as mesas pendentes são listadas
    * *Cenário 3:* fechamento
      * **Dado** saldo inicial de R$ 100,00, R$ 500,55 recebidos em dinheiro e R$ 120,25 de saídas, incluídas diárias e gorjetas
      * **Quando** o operador fecha o caixa
      * **Então** o saldo esperado é R$ 480,30, separado por meio de pagamento, e o saldo inicial não é somado às vendas
    * *Cenário 4:* dinheiro insuficiente
      * **Dado** saídas maiores que o dinheiro disponível
      * **Quando** o operador tenta fechar
      * **Então** o sistema informa a diferença e permite registrar uma entrada de reforço antes de fechar
    * *Cenário 5:* caixa fechado
      * **Dado** um caixa já fechado
      * **Quando** é preciso corrigir um pagamento
      * **Então** o gerente registra um estorno no caixa aberto, com motivo, e o caixa fechado não muda
* **US 4.2:** Como garçom, eu quero receber a gorjeta correta para confiar no acerto.
  * **Critérios de Aceitação:**
    * *Cenário 1:* pagamento misto
      * **Dado** desconto de 10% para meios que não sejam dinheiro e uma gorjeta de R$ 10,00
      * **Quando** a conta é paga metade em dinheiro e metade em cartão
      * **Então** o garçom recebe R$ 9,50
* **US 4.3:** Como operador de caixa em um computador, eu quero imprimir em impressora térmica para entregar o extrato ao cliente.
  * **Critérios de Aceitação:**
    * *Cenário 1:* extrato
      * **Dado** um computador com impressora térmica não fiscal Daruma ou Elgin instalada
      * **Quando** o operador imprime o extrato
      * **Então** saem estabelecimento, mesa, itens, gorjeta, pagamentos parciais, total e valor por pagante, com o aviso de que não é documento fiscal
    * *Cenário 2:* sem computador
      * **Dado** um tablet ou celular
      * **Quando** o usuário consulta a conta
      * **Então** todos os valores aparecem na tela e nenhuma outra função é perdida

### Épico 5: QR-code e página do estabelecimento
* **US 5.1:** Como gerente, eu quero imprimir os QR-codes das mesas para colocá-los no salão.
  * **Critérios de Aceitação:**
    * *Cenário 1:* conteúdo
      * **Dado** uma mesa cadastrada
      * **Quando** o gerente gera o QR-code
      * **Então** a arte traz o QR-code, o **nome do estabelecimento** e o **número da mesa**, legíveis
    * *Cenário 2:* todas as mesas
      * **Dado** 30 mesas cadastradas
      * **Quando** o gerente abre a impressão
      * **Então** todas já vêm selecionadas e saem em um único arquivo, utilizável também em gráfica
    * *Cenário 3:* mudança de nome ou número
      * **Dado** um QR-code já impresso
      * **Quando** o nome do estabelecimento ou o número da mesa muda
      * **Então** o QR-code continua funcionando e o gerente é avisado para reimprimir a arte
* **US 5.2:** Como consumidor, eu quero ler o QR-code e ver cardápio e promoções para escolher sem esperar.
  * **Critérios de Aceitação:**
    * *Cenário 1:* acesso direto
      * **Dado** o QR-code de uma mesa
      * **Quando** o consumidor o lê com a câmera
      * **Então** abre direto a página do estabelecimento, no cardápio, sem instalação nem cadastro
    * *Cenário 2:* item indisponível
      * **Dado** um produto marcado como indisponível
      * **Quando** o cardápio é aberto
      * **Então** o produto não aparece
    * *Cenário 3:* promoção vencida
      * **Dado** uma promoção fora do período
      * **Quando** a página é aberta
      * **Então** ela não é exibida
* **US 5.3:** Como consumidor, eu quero chamar o garçom ou pedir a conta para não depender de contato visual.
  * **Critérios de Aceitação:**
    * *Cenário 1:* chamado
      * **Dado** a página aberta pelo QR-code da mesa
      * **Quando** o consumidor chama o garçom
      * **Então** o chamado aparece com o número da mesa para o caixa e os garçons com smartphone, até alguém atendê-lo
    * *Cenário 2:* repetição
      * **Dado** um chamado ainda não atendido
      * **Quando** o consumidor chama de novo
      * **Então** nenhum chamado duplicado é criado e ele vê que a equipe já foi avisada
    * *Cenário 3:* mesa livre
      * **Dado** uma mesa sem conta aberta
      * **Quando** alguém pede a conta
      * **Então** o pedido é recusado, com orientação para chamar o garçom

### Épico 6: Relacionamento com o consumidor
* **US 6.1:** Como consumidor, eu quero me cadastrar, se desejar, para acumular pontos e receber brindes.
  * **Critérios de Aceitação:**
    * *Cenário 1:* cadastro
      * **Dado** a página do estabelecimento
      * **Quando** o consumidor informa nome e WhatsApp, declara ter 18 anos ou mais e aceita o uso dos dados
      * **Então** o cadastro é criado; e-mail, data de nascimento e observações são opcionais
    * *Cenário 2:* sem aceite
      * **Dado** o formulário preenchido
      * **Quando** o aceite não é marcado
      * **Então** nenhum dado é salvo e o cardápio continua disponível
    * *Cenário 3:* WhatsApp repetido
      * **Dado** um WhatsApp já cadastrado no estabelecimento
      * **Quando** há novo cadastro com ele
      * **Então** não se cria outro cadastro nem se mostram dados do existente, e o consumidor é orientado a entrar ou falar com a equipe
* **US 6.2:** Como consumidor, eu quero consultar meus pontos com segurança para saber o que posso resgatar.
  * **Critérios de Aceitação:**
    * *Cenário 1:* código por e-mail
      * **Dado** um cadastro com e-mail
      * **Quando** o consumidor pede acesso
      * **Então** recebe um código válido por 10 minutos e, ao informá-lo, vê saldo, extrato e brindes
    * *Cenário 2:* código errado
      * **Dado** 5 códigos incorretos seguidos
      * **Quando** ocorre a tentativa seguinte
      * **Então** o acesso fica bloqueado por 15 minutos
    * *Cenário 3:* sem e-mail
      * **Dado** um cadastro sem e-mail
      * **Quando** o consumidor quer saber o saldo
      * **Então** a página o orienta a consultar a equipe, que localiza o cadastro pelo WhatsApp
* **US 6.3:** Como operador de caixa, eu quero ligar o pagamento ao consumidor para creditar pontos sem atrasar a fila.
  * **Critérios de Aceitação:**
    * *Cenário 1:* WhatsApp no pagamento
      * **Dado** a regra de 1 ponto por real e um pagamento de R$ 110,00, dos quais R$ 10,00 são gorjeta
      * **Quando** o operador informa o WhatsApp de um consumidor cadastrado e encerra
      * **Então** são creditados 100 pontos
    * *Cenário 2:* identificação pelo QR-code
      * **Dado** um consumidor que se identificou na mesa
      * **Quando** o operador abre o encerramento
      * **Então** o nome aparece como sugestão, e os pontos só são creditados após confirmação da equipe
    * *Cenário 3:* conta dividida
      * **Dado** dois consumidores que pagaram R$ 60,00 e R$ 40,00 de consumo
      * **Quando** ambos são ligados aos seus pagamentos
      * **Então** recebem 60 e 40 pontos
    * *Cenário 4:* sem cadastro
      * **Dado** um pagamento sem consumidor
      * **Quando** o operador encerra
      * **Então** a conta é encerrada sem nenhuma pergunta adicional
    * *Cenário 5:* estorno
      * **Dado** um pagamento que gerou pontos
      * **Quando** ele é estornado
      * **Então** os pontos são retirados e o extrato mostra o motivo; se já usados, o saldo fica negativo até novos créditos
* **US 6.4:** Como gerente, eu quero definir pontos, brindes e promoções para estimular o retorno.
  * **Critérios de Aceitação:**
    * *Cenário 1:* resgate
      * **Dado** um brinde de 200 pontos e um consumidor com 250
      * **Quando** o operador confirma o resgate
      * **Então** o saldo passa a 50, o brinde é lançado sem custo e, a partir da Entrega 3, o estoque é baixado
    * *Cenário 2:* saldo insuficiente
      * **Dado** um consumidor com 150 pontos
      * **Quando** se tenta resgatar o brinde de 200
      * **Então** o resgate é impedido e os pontos que faltam são mostrados
    * *Cenário 3:* mudança de regra
      * **Dado** pontos já acumulados
      * **Quando** o gerente altera a conversão
      * **Então** a nova regra vale só para pagamentos seguintes
* **US 6.5:** Como gerente, eu quero ver clientes e aniversariantes para enviar brindes e promoções.
  * **Critérios de Aceitação:**
    * *Cenário 1:* aniversariantes
      * **Dado** consumidores com data de nascimento
      * **Quando** o gerente abre a lista
      * **Então** vê os aniversariantes da semana e, para cada um, um botão que abre o WhatsApp com mensagem pronta, enviada pela própria equipe
    * *Cenário 2:* contato não autorizado
      * **Dado** um consumidor que não aceitou receber mensagens
      * **Quando** a lista é exibida
      * **Então** o botão de envio não aparece para ele
    * *Cenário 3:* exclusão a pedido
      * **Dado** um pedido de exclusão feito pelo consumidor
      * **Quando** o gerente o confirma
      * **Então** os dados pessoais e os pontos são apagados e as vendas permanecem sem identificação

### Épico 7: Estoque, crediário e relatórios
* **US 7.1:** Como gerente, eu quero que o estoque baixe com a venda para saber o que repor.
  * **Critérios de Aceitação:**
    * *Cenário 1:* ficha técnica
      * **Dado** um prato que usa 1 porção de frango e 1 de batata
      * **Quando** são lançadas 3 unidades
      * **Então** são baixadas 3 porções de cada; a exclusão de 1 unidade devolve 1 de cada
    * *Cenário 2:* estoque baixo
      * **Dado** um item no estoque mínimo ou abaixo dele
      * **Quando** o gerente abre o estoque
      * **Então** ele aparece destacado, sem impedir a venda
    * *Cenário 3:* reposição e ajuste
      * **Dado** um item cadastrado
      * **Quando** há reposição ou ajuste
      * **Então** o saldo muda e ficam registrados data, quantidade, fornecedor ou motivo, e autor
* **US 7.2:** Como operador de caixa, eu quero vender no crediário próprio e receber depois para atender clientes de confiança.
  * **Critérios de Aceitação:**
    * *Cenário 1:* venda
      * **Dado** responsável, contato e vencimento informados
      * **Quando** a conta é encerrada no crediário
      * **Então** o valor aparece como a receber, separado de dinheiro e cartão
    * *Cenário 2:* recebimento parcial
      * **Dado** uma dívida de R$ 80,00
      * **Quando** são recebidos R$ 30,00
      * **Então** restam R$ 50,00, o recebimento entra no caixa aberto e a venda original não muda nem é contada de novo
    * *Cenário 3:* pontos
      * **Dado** uma venda no crediário ligada a um consumidor
      * **Quando** há recebimento
      * **Então** os pontos são creditados proporcionalmente ao valor recebido
* **US 7.3:** Como gerente, eu quero relatórios por período para acompanhar o negócio.
  * **Critérios de Aceitação:**
    * *Cenário 1:* período padrão
      * **Dado** qualquer relatório
      * **Quando** ele é aberto
      * **Então** já mostra o mês atual, sem preenchimento, e o período pode ser alterado
    * *Cenário 2:* conferência
      * **Dado** os caixas fechados de um período
      * **Quando** o gerente compara vendas por produto e recebimentos
      * **Então** os totais conferem, centavo a centavo, considerados gorjetas, crediário e estornos

### Épico 8: Página inicial e aquisição
* **US 8.1:** Como interessado, eu quero conhecer o produto e pedir contato para contratar.
  * **Critérios de Aceitação:**
    * *Cenário 1:* envio
      * **Dado** a página inicial, com a descrição das funcionalidades
      * **Quando** o interessado envia nome, estabelecimento, cidade e WhatsApp
      * **Então** vê a confirmação e o pedido aparece para o administrador da plataforma como "Novo"
    * *Cenário 2:* dados incompletos
      * **Dado** um campo obrigatório vazio ou inválido
      * **Quando** ele tenta enviar
      * **Então** o campo é indicado e o que já foi preenchido permanece
    * *Cenário 3:* envio automatizado
      * **Dado** envios repetidos em sequência da mesma origem
      * **Quando** o limite é atingido
      * **Então** novos envios são recusados temporariamente

## 5. Requisitos Funcionais

**Acesso e perfis**
* **RF01:** cada estabelecimento tem endereço próprio, curto e único; a raiz apresenta o produto. (US 1.1, 8.1)
* **RF02:** permissões por perfil. (US 1.2)

| Ação | Garçom | Caixa | Gerente |
|---|---|---|---|
| Ver mesas, lançar itens, transferir, atender chamados | Sim | Sim | Sim |
| Alterar preço, excluir item, ajustar estoque | Não | Sim | Sim |
| Encerrar conta, operar caixa, receber crediário, ligar consumidor, resgatar brinde | Não | Sim | Sim |
| Estorno de pagamento, cadastros, equipe, regras, promoções, relatórios | Não | Não | Sim |

A equipe de produção acessa apenas a tela de pedidos. O administrador da plataforma gerencia estabelecimentos e interessados.

**Padrões de preenchimento**
* **RF03:** toda escolha apresenta um padrão, alterável pelo usuário. Confirmações de ações destrutivas têm como padrão a opção segura. (Todas as USs de lançamento)

| Escolha | Padrão |
|---|---|
| Quantidade | 1 |
| Grupo de produtos | Mais vendidos; sem histórico, o primeiro grupo |
| Garçom, no celular | O próprio usuário |
| Garçom, no caixa | O da mesa; senão, o último usado; senão, o primeiro da escala |
| Gorjeta | 10%, marcada |
| Meio de pagamento | Dinheiro, alterável pelo gerente |
| Valor do pagamento | Saldo restante |
| Pagantes | 1 |
| Motivo de exclusão | "Erro de lançamento" |
| Saldo inicial do caixa | R$ 0,00 |
| Escala de garçons | A do caixa anterior; no primeiro, todos |
| Vencimento do crediário | 30 dias |
| Período de relatórios | Mês atual |
| Destino do pedido | O do grupo do produto; padrão, cozinha |
| Fornecedor na reposição | O último usado para o item |

**Operação**
* **RF04:** lançamento por garçom com smartphone ou pelo caixa a partir de comanda de papel, com o mesmo resultado; registra garçom e autor. (US 2.1, 2.2)
* **RF05:** busca de produto por parte do nome ou código. (US 2.1, 2.2)
* **RF06:** cada estabelecimento escolhe tela, impressão, ambas ou nenhuma para a produção; padrão: tela. (US 2.3)
* **RF07:** exclusões e preços alterados guardam motivo, autor e horário. (US 2.4)
* **RF08:** mapa com mesas livres, ocupadas, avulsas e com chamado. (US 3.1)
* **RF09:** transferência e junção de contas. (US 3.2)
* **RF10:** meios de pagamento: dinheiro, Pix, débito, crédito por bandeira e crediário (este a partir da Entrega 3). Previsão de recebimento configurável; padrão: dinheiro e Pix no dia, débito em 2 dias, crédito em 30. (US 3.3)
* **RF11:** gorjeta opcional, calculada sobre o consumo. (US 3.3)
* **RF12:** venda rápida sem mesa. (US 3.4)

**Caixa e impressão**
* **RF13:** um caixa aberto por estabelecimento; registra saídas, reforços, recebimentos, diárias e gorjetas. (US 4.1)
* **RF14:** registros financeiros não são alterados nem apagados; correções geram estorno. (US 4.1)
* **RF15:** desconto da gorjeta em meios que não sejam dinheiro, definido por estabelecimento; padrão 10%; proporcional em pagamento misto. (US 4.2)
* **RF16:** impressão, somente em computador, de extrato, pedidos, gorjetas e resumo do caixa. (US 2.3, 4.3)

**Relacionamento**
* **RF17:** QR-code por mesa, com nome do estabelecimento e número da mesa na arte; impressão individual ou de todas. (US 5.1)
* **RF18:** página pública com cardápio, promoções, programa de pontos e acesso do consumidor. (US 5.2)
* **RF19:** chamar garçom e pedir conta, um chamado pendente de cada tipo por mesa. (US 5.3)
* **RF20:** cadastro opcional do consumidor, exclusivo de cada estabelecimento, com aceites separados para uso dos dados e para mensagens. (US 6.1, 6.5)
* **RF21:** pontos sobre o consumo pago, sem gorjeta, arredondados para baixo. Conversão, validade e brindes definidos pelo gerente; padrão: 1 ponto por real e validade de 12 meses. (US 6.3, 6.4)
* **RF27:** consulta de saldo, extrato e brindes com código por e-mail; sem e-mail, pela equipe. (US 6.2)
* **RF22:** lista de aniversariantes e envio de mensagem pela equipe. (US 6.5)

**Gestão**
* **RF23:** baixa e devolução de estoque no lançamento e na exclusão, com ficha técnica proporcional; reposição e ajuste. (US 2.4, 7.1)
* **RF24:** crediário com recebimento total ou parcial. (US 7.2)
* **RF25:** relatórios: caixas, produtos vendidos, cartões a receber, crediário, recebimentos, exclusões, gorjetas, preços alterados e pontos concedidos e resgatados. (US 7.3)
* **RF26:** acompanhamento de interessados: Novo, Em contato, Convertido, Descartado. (US 8.1)

## 6. Requisitos Não Funcionais
* **Praticidade:** com a mesa aberta, lançar um item frequente exige no máximo 3 toques. Uma comanda de papel com 5 itens é lançada em até 30 segundos por operador treinado.
* **Aparelhos:** funciona no navegador de computador, tablet e celular, sem instalação obrigatória.
* **Velocidade:** em uso normal, 95% das ações respondem em até 2 segundos. O primeiro acesso após período sem uso pode levar até 10 segundos.
* **Capacidade:** pelo menos 100 mesas e 20 aparelhos simultâneos por estabelecimento, sem que um afete outro.
* **Custo de operação:** até R$ 2,00 por estabelecimento por dia, em um dia de final de semana com 30 mesas. Nenhum gasto relevante quando não há uso.
* **Exatidão:** todos os valores com centavos. Uma operação é concluída por inteiro ou não é registrada.
* **Queda de internet:** o sistema avisa que está sem conexão, impede ações que não possam ser confirmadas e não perde o que já foi confirmado. A equipe segue em papel.
* **Segurança:** isolamento entre estabelecimentos, senhas nunca visíveis, registro de quem fez cada ação sensível.
* **Privacidade (LGPD):** aceite explícito, finalidade informada, consulta, correção e exclusão a pedido, em até 15 dias. A página pública nunca mostra dados de outros consumidores nem valores da conta.
* **Cópia de segurança:** diária, com retenção mínima de 7 dias e restauração testada antes da primeira venda.
* **Disponibilidade:** 99,5% ao mês, com manutenção fora do horário de maior movimento.

## 7. Métricas de Sucesso
Medidas após 60 dias de uso no estabelecimento piloto, salvo indicação.

| Métrica | Meta |
|---|---|
| Tempo entre a confirmação do lançamento e a chegada à produção | Até 3 segundos em 95% dos pedidos |
| Lançamentos feitos só com valores padrão | 70% ou mais |
| Caixas fechados com diferença causada pelo sistema | Zero |
| Itens excluídos por erro de lançamento | Menos de 2% |
| Consumidores que acessam o QR-code | 40% ou mais das contas com ao menos um acesso |
| Contas ligadas a consumidor cadastrado | 15% ou mais |
| Consumidores cadastrados que retornam em 60 dias | 25% ou mais |
| Custo de operação por estabelecimento em dia de referência | Até R$ 2,00 |
| Estabelecimentos ativos, 6 meses após a Entrega 3 | Meta a definir pela Natural Tecnologia |
