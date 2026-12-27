# Arquitetura: decisões e propostas

Documento técnico, separado do PRD. **Definido** = pedido pelo responsável. **Aprovado** = recomendação aceita em 27/12/2026.

| Tema | Escolha | Situação |
|---|---|---|
| Nuvem | Google Cloud | Definido |
| Custo | Prioridade para baixo custo; instância mínima 0 | Definido |
| Clientes | Vários estabelecimentos no mesmo sistema | Definido |
| Integrações | Nenhuma | Definido |
| Impressoras | Térmicas não fiscais Daruma e Elgin, só com computador | Definido |
| Servidor | Cloud Run, mínimo 0 e limite máximo de instâncias | Aprovado |
| Páginas | Firebase Hosting; aplicação web instalável no celular (PWA) | Aprovado |
| Dados | Firestore | Aprovado |
| Login da equipe | Firebase Authentication | Aprovado |
| Região | São Paulo (`southamerica-east1`) | A validar |
| Envio do código por e-mail | Serviço de envio a escolher; única exceção a "sem integrações" | A validar |
| Imagens do cardápio | Cloud Storage | Aprovado |

## Endereços
- `/` apresentação do produto e formulário de aquisição
- `/{estabelecimento}` página do consumidor, destino do QR-code
- `/{estabelecimento}/mesa/{código}` a mesma página, com a mesa identificada
- `/{estabelecimento}/painel` acesso da equipe

Caminhos no mesmo domínio dispensam configurar um subdomínio por cliente. Reservar nomes como `painel`, `admin` e `login`.

## Banco de dados
| | Firestore (recomendado) | Cloud SQL |
|---|---|---|
| Custo sem uso | Próximo de zero | Mensalidade fixa, mesmo parado |
| Mapa de mesas ao vivo | Nativo | Exige desenvolvimento |
| Queda curta de internet | Cache local nativo no navegador | Exige desenvolvimento |
| Relatórios | Exigem totais pré-calculados | Mais simples e flexíveis |

Firestore atende melhor a prioridade de custo. O preço é modelar os relatórios com antecedência. Regras financeiras passam pelo servidor, em transações, com valores em centavos inteiros.

## Impressão
Imprimir pelo navegador usando o driver da impressora no computador, com modelo de 80 mm. Não exige instalar programa próprio e serve às duas marcas. Se for preciso controlar guilhotina ou imprimir sem confirmação, avaliar o modo quiosque do Chrome ou um agente local. **Testar cedo em uma impressora de cada marca.**

## Consequências a aceitar
- Com mínimo 0, o primeiro acesso após ociosidade pode demorar alguns segundos. Páginas estáticas não sofrem esse efeito.
- Isolamento entre estabelecimentos é requisito de segurança e precisa de testes automáticos.
- Dados do consumidor exigem consentimento, finalidade e exclusão a pedido (LGPD).
- Configurar alerta de orçamento desde o início.
- Projeção de custo: `custo_operacao.md`.
