# 🏢 Simulador de Investimentos em Fundos Imobiliários (FIIs)

Projeto desenvolvido como desafio de código da trilha **Excel** da [Digital Innovation One (DIO)](https://www.dio.me/). O objetivo é aplicar, na prática, os conceitos de fórmulas, funções e boas práticas de planilhas para construir uma ferramenta que ajude investidores a simular aportes em Fundos de Investimento Imobiliário (FIIs) e visualizar a evolução do patrimônio e dos dividendos ao longo do tempo.

## 📌 Sobre o desafio

Fundos Imobiliários são ativos de renda variável negociados na B3 que distribuem, mensalmente, parte de seus rendimentos aos cotistas na forma de dividendos isentos de Imposto de Renda para pessoa física (nas condições vigentes na legislação). Antes de investir, é comum que o investidor tenha dúvidas como:

- Quanto devo investir por mês?
- Por quanto tempo devo manter o investimento?
- Qual retorno posso esperar considerando a taxa de rendimento (*dividend yield*) do fundo?
- Como a valorização da cota impacta meu patrimônio final?

Este simulador em Excel automatiza essas contas, mês a mês, para dar uma visão clara do potencial retorno.

## 🎯 Objetivos de aprendizagem

- Criar ferramentas de simulação de investimentos em Excel;
- Aplicar cálculos financeiros como rendimento mensal e cálculo de dividendos;
- Documentar processos técnicos de forma clara e estruturada;
- Utilizar o GitHub como ferramenta de compartilhamento de documentação técnica.

## 📂 Estrutura do repositório

```
├── README.md
├── Simulador_Investimentos_FIIs.xlsx
├── images/
│   └── (capturas de tela da planilha, opcional)
└── COMO-PUBLICAR-NO-GITHUB.md
```

## 🧮 Como o simulador funciona

A planilha `Simulador_Investimentos_FIIs.xlsx` possui duas abas:

### Aba "Simulador"

**1. Parâmetros de entrada** (células amarelas, editáveis pelo usuário):

| Parâmetro | Descrição |
|---|---|
| Valor Inicial Investido (R$) | Valor aplicado no fundo no momento inicial (mês 0) |
| Aporte Mensal (R$) | Valor investido adicionalmente todo mês |
| Taxa de Rendimento Mensal (Dividend Yield) | % médio de dividendos distribuído por mês |
| Taxa de Valorização Mensal da Cota | % médio de valorização (ou desvalorização) da cota por mês |
| Prazo da Simulação (meses) | Duração total da simulação |
| Reinvestir Dividendos? (S/N) | Define se os dividendos são reaplicados (juros compostos) ou retirados mensalmente |

**2. Tabela "Evolução mês a mês"**, calculada automaticamente com fórmulas para cada um dos meses do prazo escolhido (suporta até 360 meses / 30 anos):

| Coluna | Fórmula (lógica) |
|---|---|
| Patrimônio Inicial do Mês | Patrimônio final do mês anterior |
| Aporte do Mês | Valor fixo do aporte mensal |
| Base para Dividendo | Patrimônio inicial + aporte do mês |
| Dividendos do Mês | Base × Taxa de Rendimento Mensal |
| Valorização da Cota | Base × Taxa de Valorização Mensal |
| Patrimônio Final do Mês | Base + Valorização + Dividendo (se reinvestido) |
| Total Investido Acumulado | Soma de todos os aportes + valor inicial |
| Dividendos Acumulados | Soma de todos os dividendos recebidos no período |

**3. Resumo dos Resultados**, obtido com `INDEX` + `MATCH` buscando a linha correspondente ao mês final do prazo:

- Valor Total Investido
- Patrimônio Acumulado ao Final do Prazo
- Total de Dividendos Recebidos no Período
- Rendimento Médio Mensal em Dividendos
- Ganho Total (Patrimônio Final − Total Investido)
- Rentabilidade Total do Período (%)

### Aba "Instruções"

Contém o glossário dos conceitos (dividend yield, valorização de cota, reinvestimento) e as limitações do modelo, para deixar claro que se trata de uma ferramenta de estudo e planejamento — não uma promessa de rentabilidade futura.

## 🔧 Conceitos de Excel aplicados

- Funções financeiras e de referência: `INDEX`, `MATCH`, `IF`, `IFERROR`, `UPPER`
- Referências absolutas e nomeadas (*Named Ranges*): `ValorInicial`, `AporteMensal`, `TaxaRendimento`, `TaxaValorizacao`, `PrazoMeses`, `Reinveste`
- Validação de dados (lista suspensa S/N)
- Formatação condicional visual (cores para inputs, fórmulas e resultados)
- Formatação de números (moeda `R$`, percentual)
- Congelamento de painéis (`Freeze Panes`) para facilitar a leitura da tabela longa
- Boas práticas de organização: separação clara entre células de entrada (input) e células calculadas

## ▶️ Como usar

1. Baixe o arquivo [`Simulador_Investimentos_FIIs.xlsx`](./Simulador_Investimentos_FIIs.xlsx) e abra no Excel, LibreOffice Calc ou Google Sheets.
2. Vá até a aba **Simulador**.
3. Preencha as células amarelas com os seus parâmetros de investimento.
4. Acompanhe automaticamente:
   - a tabela de evolução mês a mês;
   - o resumo consolidado dos resultados no topo da planilha.
5. Consulte a aba **Instruções** para entender cada conceito e as limitações do modelo.

## 🖼️ Capturas de tela

> Adicione aqui prints da planilha preenchida, salvos na pasta `/images`, por exemplo:
>
> `![Visão geral do simulador](./images/simulador-visao-geral.png)`

## ⚠️ Aviso

Este material tem fins **educacionais**. As taxas de rendimento e valorização utilizadas são premissas definidas pelo usuário e não representam garantia de retorno. Rentabilidade passada de fundos imobiliários não é garantia de rentabilidade futura. Antes de investir, consulte as informações oficiais do fundo (relatório gerencial, regulamento) e, se necessário, um profissional de investimentos habilitado.

## 🚀 Sobre a construção deste projeto

Este repositório foi desenvolvido durante o desafio de projeto da trilha de Excel da DIO, seguindo as etapas:

1. Assistir às vídeo-aulas sobre fórmulas, funções e simulações financeiras em Excel;
2. Planejar as entradas, os cálculos intermediários e as saídas do simulador;
3. Construir a planilha aplicando fórmulas (sem valores fixos "chumbados"), formatação e validação de dados;
4. Documentar o processo e os conceitos utilizados neste `README.md`;
5. Publicar o repositório no GitHub para compartilhamento (veja [`COMO-PUBLICAR-NO-GITHUB.md`](./COMO-PUBLICAR-NO-GITHUB.md)).

## 🛠️ Tecnologias

- Microsoft Excel / LibreOffice Calc / Google Sheets
- Git & GitHub para versionamento e documentação

## 📚 Referências

- [DIO - Digital Innovation One](https://www.dio.me/)
- [Documentação do GitHub](https://docs.github.com/)
- [GitHub Markdown Guide](https://docs.github.com/pt/get-started/writing-on-github/getting-started-with-writing-and-formatting-on-github/basic-writing-and-formatting-syntax)

---

Feito com 💜 durante o desafio de Excel da [DIO](https://www.dio.me/).
