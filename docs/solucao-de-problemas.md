# Solução de problemas

## O build informa que o Excel não pôde ser iniciado

O build depende do Excel desktop para Windows e da automação COM. Excel para Web, Excel para Mac e o runtime sem interface não atendem a esse requisito.

## O build/exportação não acessa `VBProject`

O suplemento exige acesso confiável ao modelo de objeto VBA. Verifique a opção em **Central de Confiabilidade > Configurações de Macro**. Em dispositivos gerenciados, peça à TI para avaliar a política; não contorne controles corporativos.

## A guia Auditoria não aparece

Confirme se o arquivo `.xlam` foi instalado e marcado em **Arquivo > Opções > Suplementos > Gerenciar Suplementos do Excel**. Se a Ribbon não carregar, recompile a partir da fonte e verifique a mensagem de erro do build.

## Uma fórmula aparece como não analisada

O analisador não altera fórmulas que contenham recursos que não consegue interpretar com segurança, incluindo referências externas/estruturadas, LET, LAMBDA ou `#REF!`. O item permanece no relatório como não analisado.

## A varredura demora em arquivos grandes

O progresso é mostrado acima de 5.000 células. A medição de desempenho depende do Excel, processador, memória e tamanho real do modelo; registre esses dados antes de comparar com os critérios de desempenho.

## O desfazer não restaura uma fórmula

O desfazer é próprio do suplemento e cobre apenas a operação de correção mais recente nesta sessão. Se uma fórmula foi editada depois da correção, o suplemento a deixa intacta para evitar sobrescrever a edição e registra o item como não desfeito.
