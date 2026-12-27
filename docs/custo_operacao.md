# Projeção de custo de operação por estabelecimento

**Resultado: cerca de R$ 1,21 por dia** (US$ 0,21) para um estabelecimento de 30 mesas com movimento de final de semana.

Se todos os 30 dias do mês tivessem esse movimento, seriam cerca de **R$ 36 por mês**. Dias de semana custam menos.

É uma estimativa: o sistema ainda não existe. Deve ser refeita com o consumo real do piloto. Não inclui impostos, câmbio do cartão, suporte, desenvolvimento nem equipamentos da loja.

## Cenários (30 mesas, um dia)

| | Leve | **Referência** | Intenso |
|---|---|---|---|
| Contas por mesa | 2 | **3** | 4 |
| Contas no dia | 60 | **90** | 120 |
| Itens lançados | 360 | **900** | 1.800 |
| Consumidores | 150 | **270** | 480 |
| Acessos pelo QR-code | 60 | **162** | 432 |
| Dados por acesso ao cardápio | 1,5 MB | **2 MB** | 4 MB |
| Aparelhos da equipe | 4 | **7** | 10 |
| **Custo por dia** | R$ 0,61 | **R$ 1,21** | R$ 3,18 |
| **30 dias iguais** | R$ 18 | **R$ 36** | R$ 95 |

## Composição do cenário de referência

| Item | Uso estimado no dia | US$ | R$ |
|---|---|---|---|
| Servidor (Cloud Run) | 4.010 requisições; 1.703 s de 1 vCPU e 0,5 GiB | 0,062 | 0,35 |
| Páginas e imagens (Hosting) | 0,37 GB | 0,056 | 0,32 |
| E-mail com código | 40 envios | 0,041 | 0,23 |
| Banco (Firestore) | 48.295 leituras; 10.282 gravações | 0,036 | 0,20 |
| Saída de dados do servidor | 0,08 GB | 0,015 | 0,09 |
| Armazenamento | 0,5 GB | 0,004 | 0,02 |
| **Total** | | **0,213** | **1,21** |

## Premissas de uso
- Por item: 9 gravações e 25 leituras, somando pedido, conta, estoque, cozinha e atualização dos aparelhos.
- Por conta: 22 gravações e 72 leituras, da abertura ao encerramento, com um chamado pelo QR-code.
- Cada aparelho da equipe recarrega o sistema 10 vezes por dia, com 230 leituras por vez.
- Cardápio publicado como página pronta, com 5 leituras por acesso.
- 15% dos consumidores se identificam para pontuar.
- 0,3 s de servidor por requisição, sem contar atendimento simultâneo, mais 500 s de reinícios por instância mínima 0.

## Preços usados

| Item | US$ | Origem |
|---|---|---|
| Cloud Run em São Paulo, vCPU-segundo e GiB-segundo | 0,0000336 e 0,0000035 | Fontes secundárias; a página oficial confirma São Paulo no nível 2, mas não exibiu o valor |
| Cloud Run, milhão de requisições | 0,40 | [Oficial](https://cloud.google.com/run/pricing) |
| Firestore em São Paulo, 100 mil leituras e gravações | 0,045 e 0,135 | [Fonte secundária](https://www.zenifra.com/en/blog/alternativas-ao-firebase); a [página oficial](https://cloud.google.com/firestore/pricing) não exibiu o valor por região |
| Hosting, GB transferido | 0,15 | [Firebase](https://firebase.google.com/docs/hosting/usage-quotas-pricing) |
| Saída de dados para a América do Sul, GB | 0,19 | [Oficial](https://cloud.google.com/vpc/network-pricing) |
| E-mail, por envio | 0,001 | Suposição; serviço não escolhido |
| Armazenamento, GB por mês | 0,23 | Suposição |
| Dólar | R$ 5,70 | Arredondado da cotação de dezembro de 2026 |

Conferir na calculadora do Google Cloud, com a região São Paulo, antes de definir preço de venda.

## O que muda a conta
- **Cotas gratuitas não foram descontadas.** Valem para a conta inteira, não por estabelecimento. No banco, 50 mil leituras e 20 mil gravações por dia cobrem aproximadamente o primeiro estabelecimento. No piloto, o custo tende a ficar bem abaixo do projetado.
- **Imagens do cardápio** são o item mais sensível: no cenário intenso, respondem por metade do custo. Limitar tamanho e comprimir no envio.
- **Banco com mensalidade fixa (Cloud SQL)** custaria a partir de US$ 0,25 (R$ 1,44) por dia mesmo parado, no menor modelo e sem garantia de disponibilidade. Dividido entre muitos estabelecimentos, essa diferença diminui.
- **Custos fixos da plataforma:** domínio (anual) e cópias de segurança. Divididos entre os estabelecimentos, têm pouco peso.

## Escala (cenário de referência todos os dias, sem cotas gratuitas)

| Estabelecimentos | Por dia | 30 dias |
|---|---|---|
| 1 | R$ 1,21 | R$ 36 |
| 10 | R$ 12 | R$ 364 |
| 50 | R$ 61 | R$ 1.820 |
| 100 | R$ 121 | R$ 3.640 |
