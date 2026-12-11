# Plano de teste do MVP

Execute `.\tests\Validate-Project.ps1` para verificações estáticas, `.\tests\New-TestWorkbook.ps1` para gerar `Modelo_Teste.xlsx` e `.\tests\Run-ExcelTests.ps1` para testes do parser com Excel COM. Os testes funcionais precisam ser executados no Excel desktop Windows; o build COM também requer acesso confiável ao projeto VBA.

A guia **Auditoria** aparece na faixa de opções do Excel, não como uma planilha do `Modelo_Teste.xlsx`. A planilha de relatório é criada somente quando a auditoria é executada.

## Casos do parser e classificador

| # | Caso | Resultado esperado |
|---|---|---|
| 1 | `=A1` | Precedente local A1 |
| 2 | `=$A$1` | Precedente local A1 |
| 3 | `=A$1+$B2` | Dois precedentes locais |
| 4 | `=SUM(A1:A5)` | Intervalo local A1:A5 |
| 5 | `=A1+B1+C1` | Três precedentes locais |
| 6 | `=Sheet2!A1` | Precedente na outra aba |
| 7 | `='Planejamento 1'!$B$5` | Precedente em aba com espaço |
| 8 | `='Planejamento 1'!A1:B5` | Intervalo em aba com espaço |
| 9 | `=Sheet2!A1+Sheet3!B2` | Precedentes em duas abas |
| 10 | `=SUM(A1,Sheet2!B2)` | Precedentes locais e entre abas |
| 11 | Nome definido que aponta para `Dados!A1:A5` | Precedente do intervalo nomeado |
| 12 | Nome definido local de aba que aponta para uma faixa | Precedente da faixa nomeada |
| 13 | Nome definido que contém constante | Não tratar como faixa precedente |
| 14 | `='[Fonte.xlsx]Dados'!A1` | Não analisada; sem correção |
| 15 | `=[Fonte.xlsx]Dados!A1` | Não analisada; sem correção |
| 16 | `=Tabela1[Receita]` | Não analisada; sem correção |
| 17 | `=SUM(Tabela1[Receita])` | Não analisada; sem correção |
| 18 | `=LET(x,A1,x*2)` | Não analisada; sem correção |
| 19 | `=LAMBDA(x,x+1)(A1)` | Não analisada; sem correção |
| 20 | `="A1!B2"` | Texto literal não vira referência |
| 21 | `=A1+0` | Zero ignorado pela exceção padrão |
| 22 | `=A1+1` | Um ignorado pela exceção padrão |
| 23 | `=A1-1` | Menos um ignorado pela exceção padrão |
| 24 | `=A1+12` | Doze ignorado pela exceção padrão |
| 25 | `=A1+100` | Cem ignorado pela exceção padrão |
| 26 | `=A1+1000` | Mil ignorado pela exceção padrão |
| 27 | `=A1+365` | Constante detectada |
| 28 | `=A1` com referência à célula A1 | O número no endereço não é hardcode |
| 29 | `=SUM(A:A)` | Não analisada; sem correção |
| 30 | `=SUM(1:10)` | Não analisada; sem correção |

O parser ainda precisa ser comparado à tabela no Excel para confirmar a compatibilidade das expressões regulares do VBScript.RegExp com a versão-alvo. Casos que falham devem permanecer sem alteração.

## Modelo de teste funcional

Preparar `Modelo_Teste.xlsx` com abas:

- `Entradas`: números, textos, datas, vazios e cabeçalho.
- `Calculos`: fórmulas locais, referências entre abas, hardcodes e padrões contíguos; incluir anomalia com dois vizinhos concordantes e outra sem sugestão inequívoca.
- `Erros`: `#REF!`, `#DIV/0!`, `#N/D`, `#NOME?`, `#VALOR!`, `#NUM!` e `#NULO!`.
- `Externo`: referência a uma pasta externa controlada.
- `Tabela`: tabela estruturada e referência nomeada.
- `Grande`: 100 mil células para medição.

Verificar os atalhos e cinco saltos com retorno, confirmação/cancelamento da colorização, restauração da fonte, integridade de valores e fórmulas, correção individual, aceitação por categoria, rejeição, cancelamento, desfazer e proteção contra desfazer fórmula editada após o reparo. Registrar Excel, arquitetura, processador, memória, tamanho da pasta e falsos positivos.
