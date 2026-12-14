# Organizador do Imposto de Renda no Excel

Desafio de Projeto da [DIO](https://dio.me): uma ferramenta no Excel que reúne, num só arquivo, tudo o que você precisa ter em mãos antes de abrir o programa da declaração do Imposto de Renda.

É um **agregador de dados**: cada tipo de informação tem a sua aba, as entradas são controladas por listas e validações, e um menu central mostra o resumo, os alertas do que falta e links rápidos para os serviços da Receita Federal.

📥 **Arquivo:** [organizador-imposto-de-renda.xlsx](organizador-imposto-de-renda.xlsx)

> Todos os dados do arquivo são **fictícios** (contribuinte, CPF, empresas e valores). A ferramenta organiza informações: ela **não substitui** o programa oficial da Receita Federal nem a orientação de um contador.

## Telas

### Menu: navegação, resumo, alertas e links rápidos

![Menu do organizador](images/01-menu.png)

### Dados do contribuinte com validação automática

![Aba Contribuinte](images/02-contribuinte.png)

### A validação acusando erro

O CPF foi digitado com 7 números e o CEP ficou em branco. A coluna Validação aponta cada problema, e o alerta do Menu passa a mostrar *"⚠ 2 campo(s) a revisar"*.

![Validação com erro](images/06-validacao-com-erro.png)

### Rendimentos

![Aba Rendimentos](images/03-rendimentos.png)

### Pagamentos: a linha sem comprovante fica destacada

![Aba Pagamentos](images/04-pagamentos.png)

### Checklist de documentos

![Aba Documentos](images/05-documentos.png)

## Estrutura da Planilha

| Aba | O que guarda | Destaques |
|---|---|---|
| **Menu** | Painel inicial | Botões de navegação, resumo dos valores, alertas e links rápidos |
| **Contribuinte** | Nome, CPF, nascimento, endereço, conta para restituição e **ano-calendário** | Coluna de validação com ✔ / ⚠ / ✖ em cada campo |
| **Rendimentos** | Um informe de rendimentos por linha | Tipo (tributável, isento, exclusivo), valor, IR retido, 13º e se o informe já chegou |
| **Bens e Direitos** | Imóveis, veículos, contas e aplicações | Saldo em 31/12 do ano anterior e do ano-calendário, com variação calculada |
| **Pagamentos** | Saúde, educação, previdência, pensão, doações | Data validada dentro do ano-calendário, destaque para quem está sem comprovante |
| **Dependentes** | Nome, CPF, nascimento e parentesco | Idade calculada em 31/12 do ano-calendário |
| **Documentos** | Checklist do que juntar e onde conseguir | Status Pendente / Recebido / Não se aplica com cores |
| **Listas** (oculta) | Fonte de todas as listas suspensas e a tabela de bancos | Tudo com intervalos nomeados |

As abas de dados usam **Tabelas do Excel** (`tbRendimentos`, `tbBens`, `tbPagamentos`, `tbDependentes` e `tbDocumentos`), com filtro e linhas alternadas. Em todas as abas, o link **"← Voltar ao Menu"** fica no canto superior.

## Navegação

- **Botões do Menu:** células formatadas como botão com hiperlink interno para a célula A1 de cada aba.
- **Voltar ao Menu:** hiperlink interno no topo de todas as abas.
- **Links rápidos** para serviços oficiais:
  - [Meu Imposto de Renda (Receita Federal)](https://www.gov.br/receitafederal/pt-br/assuntos/meu-imposto-de-renda)
  - [e-CAC: Centro Virtual de Atendimento](https://cav.receita.fazenda.gov.br)
  - [Consulta de restituição](https://www.restituicao.receita.fazenda.gov.br)
- **Visual de aplicativo:** sem linhas de grade, e o Menu também sem os títulos de linha e coluna.

## Validações Automáticas

**Na entrada (validação de dados):** o Excel recusa o valor e mostra uma mensagem explicando o que digitar.

| Campo | Regra |
|---|---|
| Ano-calendário | Número inteiro entre 2020 e 2035 |
| CPF (contribuinte e dependentes) | Exatamente 11 números: `=E(NÚM.CARACT(D8)=11;ÉNÚM(--D8))` |
| CNPJ/CPF de fontes e prestadores | 11 ou 14 números, sem pontuação |
| CEP | Exatamente 8 números |
| Data de nascimento | Entre 01/01/1900 e hoje |
| Data do pagamento | Dentro do ano-calendário: entre `DATA(ano_calendario;1;1)` e `DATA(ano_calendario;12;31)` |
| Valores em R$ | Número decimal maior ou igual a zero |
| UF, banco, tipo de rendimento, grupo de bens, tipo de pagamento, parentesco, Sim/Não, status | Lista suspensa: não aceita valor fora da lista |

**Depois da entrada (fórmulas e formatação condicional):**

| Onde | O que acontece |
|---|---|
| Contribuinte, coluna Validação | Mostra ✔ OK, ⚠ Preencher ou ✖ com o motivo; a célula fica verde ou laranja |
| Rendimentos | Linha laranja quando o informe ainda não chegou; linha vermelha quando falta tipo ou valor |
| Bens e Direitos | Linha laranja quando conta, aplicação ou fundo está sem banco informado |
| Pagamentos | Linha laranja quando não há comprovante; vermelha quando a data está fora do ano-calendário |
| Documentos | Status em verde (Recebido), laranja (Pendente) ou cinza (Não se aplica) |
| Menu, Alertas | Cadastro completo ou quantos campos revisar, informes pendentes, pagamentos sem comprovante e progresso do checklist |

## Fórmulas do Resumo

O Menu soma as Tabelas com **referência estruturada**, então as linhas novas entram automaticamente no total:

```text
Rendimentos tributáveis   = SOMASES(tbRendimentos[Valor recebido]; tbRendimentos[Tipo de rendimento]; "Tributável")
Despesas com saúde        = SOMASES(tbPagamentos[Valor pago]; tbPagamentos[Tipo]; "Saúde")
Bens em 31/12             = SOMA(tbBens[Saldo 31/12 ano-calendário])
Pagamentos sem comprovante = CONT.SES(tbPagamentos[Tipo]; "<>"; tbPagamentos[Comprovante?]; "Não")
Cadastro do contribuinte  = SE(CONT.SE(cad_status;"✔*")=LINS(cad_status); "✔ Completo"; "⚠ " & ... & " campo(s) a revisar")
```

Outros cálculos:
- **Variação dos bens:** `=SE(E(E5="";F5="");"";F5-E5)`
- **Idade do dependente em 31/12:** `=SE(D5="";"";ano_calendario-ANO(D5))`
- **Subtítulo do Menu:** `="Ano-calendário "&ano_calendario&" · Declaração "&(ano_calendario+1)`, que muda sozinho quando você troca o ano.

## Intervalos Nomeados

| Nome | Conteúdo |
|---|---|
| `ano_calendario` | Ano-calendário informado na aba Contribuinte; controla validações de data, idade dos dependentes e títulos |
| `cad_status` | Coluna de validação do cadastro, usada no alerta do Menu |
| `lst_bancos` | Rótulos "código - banco" (ex.: `260 - Nubank`), montados com `=código&" - "&nome` |
| `lst_tipo_rend`, `lst_grupo_bens`, `lst_tipo_desp` | Tipos de rendimento, grupos de bens e tipos de pagamento |
| `lst_sim_nao`, `lst_para_quem`, `lst_parentesco`, `lst_status_doc`, `lst_uf` | Demais listas suspensas |

Para incluir um banco ou um tipo novo, basta acrescentá-lo na aba **Listas** (Página Inicial → Formatar → Ocultar e Reexibir → Reexibir Planilha) e ajustar o intervalo nomeado em Fórmulas → Gerenciador de Nomes.

## Como Usar

1. Abra o arquivo e vá em **Contribuinte**: defina o ano-calendário e preencha os seus dados até ficar tudo ✔.
2. Conforme os informes chegarem, lance cada um em **Rendimentos** e marque *Informe recebido?*.
3. Lance contas, aplicações e bens em **Bens e Direitos** com os saldos de 31/12.
4. Registre consultas, escola, plano de saúde e previdência em **Pagamentos**, marcando se tem comprovante.
5. Cadastre os **Dependentes** e acompanhe o **Checklist de Documentos**.
6. Volte ao **Menu**: quando os alertas zerarem, você tem tudo em mãos para abrir o programa da Receita.

## Minha Experiência

O que mais pesou no projeto foi pensar na ferramenta como um **aplicativo** e não como uma planilha: quem usa não deveria precisar saber onde ficam as fórmulas. Por isso:

- **Validar na entrada é melhor do que corrigir depois.** A lista suspensa e a validação personalizada (como CPF com 11 números ou data dentro do ano) impedem o erro antes que ele chegue ao resumo.
- **A validação que avisa complementa a que bloqueia.** Nem todo problema pode ser recusado na digitação (um campo vazio, um comprovante que ainda não chegou), então a formatação condicional e os alertas do Menu mostram o que está pendente.
- **Um parâmetro central evita retrabalho.** Com o `ano_calendario`, trocar o ano atualiza de uma vez as validações de data, a idade dos dependentes e os títulos.
- **Tabelas e referências estruturadas** deixam o resumo correto mesmo quando a pessoa adiciona linhas, sem precisar ajustar fórmula.

## Arquivos

```text
organizador-imposto-de-renda.xlsx   planilha completa, com dados fictícios
images/                             capturas de tela das abas
README.md                           esta documentação
```
