# Food Control: levantamento inicial para migração à nuvem

Base: commit `ff6930d`. Método: leitura integral do código VB6, dos esquemas Access e dos textos internos dos relatórios Crystal. **O sistema não foi executado** (exige Windows, VB6 e os OCX). Os defeitos da seção 7 vêm de análise estática e devem ser confirmados em uso.

## 1. Resumo

- Sistema desktop de bar e restaurante: mesas, consumo, fechamento de conta, caixa, gorjetas, crediário e estoque.
- VB6 com Access local. **A sincronização com MySQL está desativada**: as 11 chamadas estão comentadas. Hoje o sistema é 100% local, apesar do que diz o README.
- Regra de negócio, tela e banco estão misturados nos eventos dos formulários. Não há camada reaproveitável, testes ou transações.
- O volume é pequeno: cerca de 4.600 linhas de código no projeto (sem layout), mais 1.000 em telas abandonadas, 15 tabelas de operação e 9 relatórios.
- **Conclusão:** reescrever como aplicação web, usando este código como especificação das regras, e não portar o VB6. Os defeitos da seção 7 não devem ser copiados.

## 2. Arquitetura atual

```mermaid
flowchart LR
  UI[FoodControl.exe - VB6] -->|DAO 3.5| D[(dados.mdb - operação)]
  UI -->|DAO 3.5| S[(sec.mdb - usuários, empresa, parâmetros)]
  UI -->|DLL 32 bits| P[Impressora Daruma DR-700]
  UI -->|Crystal OCX| W[Impressora Windows]
  UI -.->|ADO/ODBC 3.51 - comentado| M[(MySQL na nuvem)]
```

| Dependência | Uso | Destino na nuvem |
|---|---|---|
| DAO 3.5 / Jet 3 | Todo o acesso a dados | API e banco relacional gerenciado |
| ADO 2.8 / MySQL ODBC 3.51 | Sincronização (inativa) | Eliminar |
| Crystal Reports OCX 4.6 | 9 relatórios `.rpt` | Reescrever (tela, PDF, CSV) |
| DarumaFrameWork.dll (x86) | Extrato e gorjetas | Agente local de impressão ou ESC/POS |
| DBGrid, TabCtl, MSMask, ComDlg (OCX) | Interface | Eliminar |

**O repositório não compila como está:** o módulo Daruma está em `assets/`, mas o projeto o procura em `code/`; faltam `midias\mesa.bmp` e `midias\mesa_red.bmp`.

## 3. Módulos

| Formulário | Função | Situação |
|---|---|---|
| `frm_login_cad` | Login; carrega empresa, parâmetros e caixa aberto | Ativo |
| `frm_menu` | Menu e relatórios por período | Ativo |
| `frm_extrato` | **Núcleo:** mapa de mesas, consumo, conta, venda rápida | Ativo |
| `frm_caixa` | Abertura, saídas, recebimentos, gorjetas, fechamento | Ativo |
| `frm_cred_proprio` | Recebimento de crediário (fiado) | Ativo |
| `frm_produtos`, `frm_produtos_reposição` | Produtos, insumos, ficha técnica, estoque | Ativo |
| `frm_mesas`, `frm_garcons`, `frm_usuarios` | Cadastros | Ativo |
| `frm_cloud_refresh` | Reenvio da fila ao MySQL | Acessível, mas nada alimenta a fila |
| `frm_mapa` | Mapa antigo | No projeto, sem acesso pelo menu |
| `frm_extrato_foodcontrol` | Versão antiga do extrato | Fora do projeto |
| `frm_clientes`, `frm_reservas` | Herança de sistema de hotel | Fora do projeto; suas tabelas não existem |

Também sem uso: backup, restauração, compactação, configuração de rede e log de erros (`gerais.bas`). **Nenhuma tela oferece backup.** Os botões "Importar" dos cadastros param em um `Exit Sub` antes de importar.

## 4. Dados

`dados.mdb` está vazio (modelo). `db1.mdb` tem o mesmo esquema e dados de exemplo: 35 produtos e insumos, 48 mesas, 5 garçons, 15 linhas de ficha técnica. Não há histórico de vendas no repositório.

| Tabela | Conteúdo | Observação |
|---|---|---|
| `tbl_lancamentos` | Consumo **e** pagamentos | Sem chave primária; ver abaixo |
| `tbl_lancamentos_exclusoes` | Auditoria de itens excluídos | Motivo obrigatório |
| `tbl_lancamentos_instrucoes` | Fila de SQL para a nuvem | Eliminar |
| `tbl_Mesas`, `tbl_Mesas_Duracao` | Mesas (L/O) e tempo de ocupação | `Numero` não é único |
| `tbl_Caixas`, `tbl_Caixas_Saidas` | Turnos de caixa e despesas | Totais em **inteiro** |
| `tbl_Produtos`, `tbl_Produtos_FichaTec` | Produtos e insumos; receita | `Insumo` = S/N; estoque inteiro |
| `tbl_Produtos_Reposições` | Entradas e ajustes de estoque | Fornecedor é texto livre |
| `tbl_Garcons`, `_habilitados`, `_Gorjetas` | Cadastro, escala por caixa, gorjetas | Diária e gorjeta acumulada em **inteiro** |
| `tbl_grupos`, `tbl_Cad_Log` | — | Sem uso nas telas ativas |
| `Dados`, `Tbl_Empresa`, `tbl_parametros` (`sec.mdb`) | Usuários, empresa, configuração | — |

Códigos de `tbl_lancamentos`:

- `Tipo`: `D` consumo, `C` pagamento, saldo inicial ou recebimento de crediário.
- `Forma_Pagam`: `T` consumo, `D` dinheiro, `C` cartão **e também crediário**.
- O meio de pagamento só existe no texto de `Descrição` (ex.: `FECHAMENTO: CARTÃO VISA`).

Problemas estruturais: nenhuma chave estrangeira; não existe a entidade "comanda" (a conta é a soma dos lançamentos abertos da mesa); produto e garçom são localizados pelo **nome**; nomes duplicados em várias tabelas.

Nos dados de exemplo, os produtos 17 e 30 têm receita, mas `Ficha_Tec` desligada (não baixam insumos), e a receita do produto 9 aponta para itens inexistentes.

## 5. Regras de negócio a preservar ou validar

**Mesa e conta**
- Exige caixa aberto. O primeiro lançamento ocupa a mesa e marca a abertura.
- Mesa avulsa: criada com o próximo número e uma descrição; apagada no encerramento.
- O item exige garçom habilitado no caixa. Preço pode ter acréscimo ou desconto livre, marcado como `preço_alterado`.
- Transferência leva os lançamentos abertos para outra mesa.
- Encerramento exige total pago igual ao total da conta; aceita vários meios, calcula troco e divide o valor por pagantes na impressão.

**Pagamentos:** previsão de recebimento: dinheiro no dia, débito D+2, demais cartões D+30, crediário na data informada (com responsável e contato). Pagamento parcial aceita dinheiro, Visa, Master e Hiper.

**Gorjeta:** 10% opcional e editável. O garçom recebe o valor integral em dinheiro; nos demais meios há desconto de 10%. Com vários meios, vale o **último** da ordem fixa do código.

**Caixa:** um único caixa aberto por vez. Abrir exige escala de garçons e saldo inicial. Fechar exige não haver lançamentos em aberto e saldo não negativo; diárias e gorjetas viram saídas.

**Estoque:** baixa no lançamento, não no encerramento. Produto com ficha técnica baixa os insumos. Saldo negativo é permitido.

**Perfis:** nível 1 acessa tudo; nível 2 não entra em Caixa nem em Usuários. O resto é livre para ambos, inclusive preço, exclusão de item, ajuste de estoque e crediário.

**Licença:** `limite_caixas` bloqueia novos caixas (versão de avaliação).

## 6. Relatórios e impressão

| Relatório | Conteúdo |
|---|---|
| `caixas` | Movimento de caixas no período |
| `produtos` | Produtos vendidos no período |
| `cartoes` | Cartões a receber |
| `crediario` | Crediário em aberto |
| `recebimentos`, `exclusoes`, `gorjetas`, `precos_alterados` | Detalhes de um caixa |
| `extrato` | Conta da mesa (impressora Windows) |

Na Daruma: extrato da mesa e gorjetas. O retorno da impressora é ignorado, então falhas passam em silêncio. Não há impressão de pedido em cozinha ou bar.

## 7. Defeitos encontrados

Não reproduzir no sistema novo. Prioridade para os que afetam dinheiro.

| # | Defeito | Local |
|---|---|---|
| 1 | Venda rápida registra o pagamento de **1 unidade**, qualquer que seja a quantidade | `frm_extrato.frm:4462` |
| 2 | Venda rápida em cartão é gravada como **dinheiro**; Hiper é gravado como Master | `frm_extrato.frm:4463-4466` |
| 3 | Pagamento da venda rápida fica em aberto na última mesa visitada e pode **abater a conta de outro cliente**; sem mesa visitada, vai para a mesa 0 e impede fechar o caixa | `frm_extrato.frm:4875`, `frm_caixa.frm:1472` |
| 4 | Recebimento de crediário também fica em aberto e impede fechar o caixa | `frm_cred_proprio.frm:270` |
| 5 | Totais do caixa e gorjetas do garçom são gravados em inteiros: **perdem centavos** | `frm_caixa.frm:1452`, `:1486` |
| 6 | Crediário entra como cartão na venda e de novo como dinheiro ao ser recebido; o saldo inicial também soma como venda | `frm_caixa.frm:1937` |
| 7 | Pagamento parcial deixa de ser abatido ao mudar gorjeta, lançar ou excluir item sem recarregar a mesa | `frm_extrato.frm:4723`, `:4810` |
| 8 | Receber crediário sobrescreve o lançamento original e altera caixas já fechados; é aceito sem caixa aberto | `frm_cred_proprio.frm:262` |
| 9 | Ficha técnica baixa insumos de **1 unidade**, qualquer que seja a quantidade | `frm_extrato.frm:4275`, `:4450` |
| 10 | Excluir item estorna o produto, não os insumos da ficha técnica | `frm_extrato.frm:3950` |
| 11 | Excluir item ignora o preço: pode apagar dois lançamentos do mesmo produto com preços diferentes | `frm_extrato.frm:3901` |
| 12 | Transferir para mesa ocupada junta as contas sem avisar; mesa avulsa de origem não é apagada; mesa nova fica sem hora de abertura | `frm_extrato.frm:4488` |
| 13 | Sem transações: queda no meio do encerramento deixa dados pela metade | Geral |
| 14 | "Cartões à Receber" só exclui dinheiro: tende a incluir crediário e saldo inicial | `cartoes.rpt` |

## 8. Segurança

- Senhas de usuário em texto puro, de 6 caracteres, visíveis na tela de cadastro.
- Segredos em código e configuração versionados neste repositório **público**. Devem ser considerados comprometidos e trocados.
- SQL montado por concatenação em todo o sistema.
- O cliente desktop foi desenhado para conectar direto ao MySQL; na nuvem, só a API deve acessar o banco.
- O crediário guarda nome e contato de clientes: aplicar LGPD.

## 9. Direção recomendada

- **Aplicação web** responsiva (balcão, tablet e celular do garçom), com **API** que concentra as regras e **PostgreSQL ou MySQL gerenciado**.
- **Agente local de impressão** na loja: o navegador não acessa a DLL Daruma nem a porta serial.
- Modelo novo: `comanda`, `item_comanda`, `pagamento` (com meio próprio), `movimento_caixa`, `movimento_estoque`, `titulo_receber`. Valores em decimal, registros financeiros sem sobrescrita, identificadores no lugar de nomes.
- Prever `empresa_id` desde o início se houver mais de um restaurante.

Etapas propostas:

1. **Preparação:** trocar segredos, responder à seção 10, obter uma base real.
2. **Fundação:** modelo de dados, autenticação, perfis, cadastros, importação do Access.
3. **Operação:** mesas, comanda, pagamentos, caixa, impressão. É o mínimo utilizável.
4. **Gestão:** crediário, estoque, relatórios.
5. **Virada:** piloto em paralelo com o sistema atual, conferindo caixas, e corte entre turnos.

Maiores riscos: queda de internet em horário de pico, impressão local, regras de gorjeta e de caixa não confirmadas e qualidade dos dados reais.

## 10. Decisões pendentes

1. O sistema atenderá um restaurante ou vários (SaaS)?
2. Precisa operar sem internet? Por quanto tempo? **É a resposta que mais altera arquitetura e custo.**
3. Emissão fiscal (NFC-e), Pix e cartão integrado entram no escopo? Hoje não existe nenhum.
4. Há clientes em produção? Existe uma base real para migrar e quanto histórico manter?
5. Qual impressora será usada? Haverá impressão na cozinha e no bar?
6. Garçons lançarão pedidos pelo celular?
7. Um caixa por vez ou vários simultâneos?
8. A regra da gorjeta (desconto de 10% fora do dinheiro) está correta? E com pagamento misto?
9. Quem pode dar desconto, excluir item e ajustar estoque?
10. Preferência de provedor de nuvem, linguagem, prazo e orçamento?
