# 📋 Agregador de Dados para o Imposto de Renda

Projeto desenvolvido como **desafio de projeto da [DIO](https://www.dio.me/)**, aplicando conceitos de Excel na construção de uma ferramenta completa para organizar e consolidar as informações necessárias à Declaração de Ajuste Anual do IRPF.

**Ano-calendário 2025 · Declaração entregue em 2026**

## 🎯 Objetivo

Todo ano a mesma cena: informes de rendimento espalhados pelo e-mail, recibos de médico numa pasta, boleto de escola em outra, e a dúvida clássica — *modelo completo ou simplificado?*

Esta planilha resolve isso reunindo tudo num único arquivo, com **menu de navegação**, **validações automáticas**, **controle de comprovantes** e um **resumo consolidado** que calcula o imposto pelos dois modelos e indica qual é mais vantajoso.

## 🧰 Conceitos e recursos aplicados

| Recurso | Onde foi usado |
|---|---|
| **Hiperlinks internos** | Menu de navegação e botão "Voltar ao MENU" em todas as abas |
| **Hiperlinks externos** | Links rápidos para o portal da Receita Federal e e-CAC |
| **Validação de dados** | Listas suspensas em 8 categorias diferentes de campo |
| **Intervalos nomeados** | Listas de validação e todos os limites legais |
| `PROCV` / `VLOOKUP` | Classificação automática de dedutibilidade e busca na tabela progressiva |
| `SOMASE` / `SUMIF` | Consolidação por tipo de rendimento e categoria de despesa |
| `CONT.VALORES` / `CONT.SE` | Contagem de dependentes e de pendências documentais |
| `SEERRO` / `IFERROR` | Tratamento de falhas nas buscas |
| `MÍN` / `MÁX` | Aplicação automática dos tetos legais de dedução |
| `SE` aninhado | Checklist de obrigatoriedade e escolha do melhor modelo |
| **Formatação condicional** | Semáforo de comprovantes (verde/amarelo/vermelho) |
| **Congelar painéis** | Cabeçalhos fixos em todas as abas de lançamento |
| **Comentários de célula** | Instruções contextuais nos campos que geram dúvida |

## 🗂️ Estrutura da planilha

O arquivo [`Agregador_IRPF.xlsx`](./Agregador_IRPF.xlsx) tem **10 abas**:

### `MENU` — a central de navegação

- Botões com hiperlink para todas as abas
- **Painel rápido** com rendimentos, deduções, imposto pelos dois modelos e contador de pendências
- **Links rápidos** para o portal Meu Imposto de Renda, Perguntas e Respostas, tabelas oficiais e e-CAC
- Instruções resumidas de uso

### `Resumo` — o consolidado

Calculado inteiramente por fórmulas a partir das outras abas:

- **Rendimentos** separados em tributáveis, isentos e de tributação exclusiva
- **Deduções do modelo completo**, cada uma com seu teto legal aplicado automaticamente
- **Comparativo Completo × Simplificado** com base de cálculo, alíquota, imposto devido e resultado final
- Indicação de qual modelo é mais vantajoso e de quanto é a diferença
- **Patrimônio**: bens, variação no ano, dívidas e patrimônio líquido
- **Checklist de obrigatoriedade** com os principais critérios da Receita

### Abas de lançamento

| Aba | Conteúdo |
|---|---|
| `Rendimentos` | Fonte pagadora, tipo, titularidade, valor, IRRF, INSS, 13º |
| `Dependentes` | Cadastro, parentesco, rendimentos e despesas do dependente |
| `Despesas Dedutíveis` | Categoria, prestador, valor pago, reembolso e valor líquido |
| `Pagamentos Efetuados` | Ficha de pagamentos com os códigos oficiais da Receita |
| `Doações` | Doações incentivadas e não incentivadas |
| `Bens e Direitos` | Grupo, discriminação, situação em 31/12 dos dois anos e variação |
| `Dívidas e Ônus` | Credor, saldos e variação |

Todas seguem o mesmo padrão: numeração automática, listas suspensas, colunas calculadas em cinza, controle de comprovante com semáforo e linha de totais.

### `Parâmetros` — a base de dados

Centraliza tudo que a planilha consulta:

- **8 listas de validação** (tipos de rendimento, parentesco, grupos de bens, tipos de dívida, etc.)
- **Tabela de categorias de despesa** com a flag de dedutibilidade — é ela que faz a coluna "Dedutível?" se preencher sozinha
- **Códigos de pagamento** oficiais da ficha de Pagamentos Efetuados
- **Tabela progressiva anual** do exercício 2026
- **Limites legais** de dedução e de obrigatoriedade

## 🧮 Automações que fazem o trabalho pesado

**Dedutibilidade automática** — ao escolher a categoria da despesa, a coluna "Dedutível?" é preenchida por `PROCV`:

```excel
=SEERRO(PROCV(B7; tab_categoria_despesa; 2; FALSO); "")
```

**Tetos legais aplicados sozinhos** — o limite de instrução é por pessoa, então multiplica pelo número de dependentes + 1:

```excel
=MÍNIMO(SOMASE(...; "Educação*"; ...); lim_instrucao * (1 + CONT.VALORES(Dependentes)))
```

O PGBL é limitado a 12% dos rendimentos tributáveis pela mesma lógica.

**Cálculo do imposto** — busca a faixa na tabela progressiva com `PROCV` aproximado:

```excel
=MÁXIMO(0; base * PROCV(base; tab_irpf; 2; VERDADEIRO) - PROCV(base; tab_irpf; 3; VERDADEIRO))
```

**Escolha do modelo**:

```excel
=SE(imposto_completo < imposto_simplificado; "COMPLETO"; SE(...; "SIMPLIFICADO"; "INDIFERENTE"))
```

## 📐 Valores oficiais utilizados (exercício 2026 / ano-calendário 2025)

**Tabela progressiva anual**

| Base de cálculo | Alíquota | Parcela a deduzir |
|---|---|---|
| Até R$ 28.467,20 | — | — |
| R$ 28.467,21 a R$ 33.919,80 | 7,5% | R$ 2.135,04 |
| R$ 33.919,81 a R$ 45.012,60 | 15,0% | R$ 4.679,03 |
| R$ 45.012,61 a R$ 55.976,16 | 22,5% | R$ 8.054,97 |
| Acima de R$ 55.976,16 | 27,5% | R$ 10.853,78 |

**Limites**

| Item | Valor |
|---|---|
| Dedução anual por dependente | R$ 2.275,08 |
| Limite anual de instrução (por pessoa) | R$ 3.561,50 |
| Limite do desconto simplificado (20%) | R$ 16.754,34 |
| Dedução PGBL | 12% dos rendimentos tributáveis |
| Obrigatoriedade — rendimentos tributáveis | acima de R$ 35.584,00 |
| Obrigatoriedade — rendimentos isentos | acima de R$ 200.000,00 |
| Obrigatoriedade — bens e direitos | acima de R$ 800.000,00 |

*Fonte: Receita Federal — tabelas do IRPF exercício 2026 e Instrução Normativa RFB nº 2.312/2026.*

## ⚠️ Premissas e limitações

- O limite de despesas com instrução é aplicado de forma **agregada** (limite por pessoa × número de pessoas), e não linha a linha por beneficiário.
- O checklist de obrigatoriedade cobre os três critérios mais comuns. Existem outros (ganho de capital, operações em bolsa, atividade rural, bens no exterior, mudança de residência) que devem ser verificados no site da Receita.
- As doações incentivadas abatem o **imposto devido**, não a base de cálculo — a planilha as registra, mas não aplica esse abatimento no comparativo.
- Não contempla carnê-leão, ganho de capital nem atividade rural.
- **Ferramenta de organização pessoal.** Não substitui o programa oficial da Receita Federal nem a orientação de um contador.

## 🖼️ Capturas de tela

_(salve suas imagens na pasta `/images` e referencie aqui)_

```md
![Menu de navegação](./images/menu.png)
![Resumo consolidado](./images/resumo.png)
![Aba de lançamentos](./images/rendimentos.png)
```

## 📚 Aprendizados

- **Separar dados de interface**: centralizar listas e parâmetros numa aba dedicada torna a planilha fácil de atualizar quando os valores mudam de ano para ano.
- **Validação de dados como prevenção**: lista suspensa em vez de digitação livre elimina a maior fonte de erro em fórmulas de consolidação — se o texto não bate exatamente, o `SOMASE` retorna zero silenciosamente.
- **Formatação como linguagem**: convencionar cores (creme = digite aqui, cinza = calculado, verde = resultado) faz a planilha se explicar sozinha.
- **Documentar limites e fontes** dentro do próprio arquivo evita que alguém use valores desatualizados sem perceber.

## 👤 Autor

Desenvolvido por **Filipe** como parte da trilha de Excel da [Digital Innovation One (DIO)](https://www.dio.me/).
