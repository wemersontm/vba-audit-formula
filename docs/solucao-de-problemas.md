# Solução de problemas

## O build informa que o Excel não pôde ser iniciado

O build depende do Excel desktop para Windows e da automação COM. Excel para Web, Excel para Mac e o runtime sem interface não atendem a esse requisito.

## O build/exportação não acessa `VBProject`

O suplemento exige acesso confiável ao modelo de objeto VBA. Verifique a opção em **Central de Confiabilidade > Configurações de Macro**. Em dispositivos gerenciados, peça à TI para avaliar a política; não contorne controles corporativos.

## A guia Auditoria não aparece

1. Instale o suplemento com `.\build\Install-Addin.ps1` (não dependa apenas de duplo clique no arquivo `.xlam`) e marque **WM Formula Audit** em **Arquivo > Opções > Suplementos > Gerenciar: Suplementos do Excel > Ir**.
2. Se o `.xlam` foi baixado da internet ou sincronizado via nuvem, clique com o botão direito no arquivo, abra **Propriedades** e marque **Desbloquear** (ou execute `Unblock-File` no PowerShell) para remover o bloqueio *Mark of the Web*.
3. Verifique se o Excel desabilitou o suplemento em **Arquivo > Opções > Suplementos > Gerenciar: Itens Desabilitados > Ir**.
4. Para diagnosticar falhas na Ribbon, habilite **Arquivo > Opções > Avançado > Geral > Mostrar erros de interface do usuário do suplemento**, feche e reabra o Excel. Se ainda não carregar, recompile com `.\build\Build-Addin.ps1` e valide com `.\tests\Validate-Project.ps1`.

## Uma fórmula aparece como não analisada

O analisador não altera fórmulas que contenham recursos que não consegue interpretar com segurança, incluindo referências externas/estruturadas, LET, LAMBDA ou `#REF!`. O item permanece no relatório como não analisado.

## A varredura demora em arquivos grandes

O progresso é mostrado acima de 5.000 células. A medição de desempenho depende do Excel, processador, memória e tamanho real do modelo; registre esses dados antes de comparar com os critérios de desempenho.

## O desfazer não restaura uma fórmula

O desfazer é próprio do suplemento e cobre apenas a operação de correção mais recente nesta sessão. Se uma fórmula foi editada depois da correção, o suplemento a deixa intacta para evitar sobrescrever a edição e registra o item como não desfeito.
