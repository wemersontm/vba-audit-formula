# WM Formula Audit

Suplemento VBA para auditar modelos no Excel desktop para Windows. O repositório contém as fontes VBA, a definição da Ribbon e scripts PowerShell para compilar e instalar o `.xlam`.

## Requisitos

- Excel desktop para Windows (Microsoft 365 ou Excel 2016+).
- PowerShell 5.1 ou superior.
- Acesso permitido ao projeto VBA pelo Excel: **Arquivo > Opções > Central de Confiabilidade > Configurações de Macro > Confiar no acesso ao modelo de objeto do projeto VBA**. A política corporativa pode impedir essa opção.

## Compilar

Na raiz do repositório, execute:

```powershell
.\build\Build-Addin.ps1
```

O script cria `dist\wm-formula-audit.xlam`, importa os módulos fonte, grava a Ribbon e valida o arquivo resultante. O Excel precisa estar instalado e permitir automação COM. `dist\` é saída local e não é versionada.

## Instalar

```powershell
.\build\Install-Addin.ps1
```

O script copia o suplemento compilado para a pasta de suplementos do usuário; a ativação no Excel é feita em **Arquivo > Opções > Suplementos > Gerenciar Suplementos do Excel > Ir**.

## Funcionalidades do MVP

- Classificação visual de entradas, fórmulas locais, referências internas e links externos, limitada à cor da fonte e precedida de confirmação.
- Navegação entre precedentes e dependentes, com histórico de retorno.
- Varredura de erros, constantes em fórmulas e fórmulas fora do padrão local.
- Relatório em nova aba e sugestão segura para fórmulas atípicas, com confirmação individual ou por categoria, cópia de segurança em memória e desfazer próprio.

Fórmulas complexas não interpretadas são identificadas como não analisadas, sem alteração. As fontes ainda requerem build e validação no Excel desktop antes de uso em modelos reais.

## Estrutura

- `src/modules/`: módulos VBA `.bas`.
- `src/classes/`: classes VBA `.cls`.
- `src/forms/`: formulários exportados do VBA, quando necessários.
- `ribbon/`: XML da Ribbon.
- `build/`: scripts de compilação, exportação e instalação.
- `tests/`: casos de teste e instruções para o modelo de teste.
- `docs/`: instalação, uso e solução de problemas.

## Limitações de validação

O build requer Excel para Windows e acesso confiável ao projeto VBA. A automação COM e os testes de integração não podem ser executados em ambientes sem Excel desktop. Consulte `docs/solucao-de-problemas.md`.
