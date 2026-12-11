# Instalação e uso

## Compilar a partir do código

1. Use Windows com Excel desktop 2016+ instalado.
2. No Excel, habilite o acesso confiável ao modelo de objeto VBA, se a política da TI permitir.
3. Abra PowerShell na raiz deste repositório e execute `.\build\Build-Addin.ps1`.
4. Confirme a criação de `dist\wm-formula-audit.xlam`.
5. Execute `.\build\Install-Addin.ps1` ou copie o arquivo para uma pasta aprovada pela TI.
6. No Excel, abra **Arquivo > Opções > Suplementos**. Em **Gerenciar: Suplementos do Excel**, selecione **Ir**, marque WM Formula Audit e confirme. A guia **Auditoria** aparece na faixa de opções, não como uma planilha; se não aparecer, feche e reabra o Excel após confirmar o suplemento.

## Classificação visual

Na guia **Auditoria**, escolha **Colorir seleção**. Confirme se a ação deve se limitar à seleção (Sim), à área usada da aba ativa (Não) ou ser cancelada. Uma segunda confirmação informa o tamanho da faixa. Apenas a cor da fonte das células classificadas é alterada; valores, fórmulas e outros formatos não são modificados.

- Azul: números digitados.
- Preto: fórmulas internas.
- Verde: referências a outras abas.
- Vermelho: links externos.

Textos e vazios são ignorados. **Ignorar cabeçalhos** ignora a linha 1. **Restaurar fonte** retorna a fonte preta nas células marcadas pelo suplemento durante a sessão atual.

## Navegação

Selecione uma única célula e use **Precedentes**, **Dependentes** ou os atalhos `Ctrl+Shift+[`, `Ctrl+Shift+]` e `Ctrl+Shift+Backspace`. A janela de resultados é não modal; clicar em um resultado navega para a célula. O histórico mantém até 50 posições. Dependentes são reconstruídos por varredura das fórmulas da pasta ativa quando solicitados.

O analisador oferece suporte a referências A1, intervalos, referências a abas (incluindo nomes com espaços) e nomes definidos que apontem para faixas. Fórmulas externas, estruturadas, LET/LAMBDA, nomes definidos sem faixa e outras sintaxes não suportadas não são corrigidas; fórmulas não analisáveis são registradas.

## Auditoria e correções

**Executar auditoria** cria uma nova aba `Auditoria_AAAAMMDD_HHMM`, com contagem por tipo, detalhes e hiperlinks. São verificados os erros de fórmula previstos, constantes numéricas e fórmulas fora do padrão em vizinhanças contíguas. A lista de exceções numéricas pode ser alterada em **Opções > Exceções de constantes**; separe os valores por ponto e vírgula.

Uma sugestão de correção aparece apenas quando as fórmulas vizinhas dos dois lados concordam em `FormulaR1C1`. Revise as informações no relatório. A confirmação de categoria aplica todas as sugestões daquela categoria; a opção de revisão individual permite aceitar, rejeitar ou parar. A fórmula só é alterada após confirmação. Use **Desfazer reparos** para restaurar a operação mais recente, desde que a fórmula não tenha sido alterada depois.

## Observações

- Faça cópia de segurança antes de usar em modelos importantes.
- O recurso de colorização não pode ser revertido pelo Ctrl+Z; use **Restaurar fonte** na mesma sessão.
- Use **Sobre** para consultar a versão do suplemento.
- A distribuição ampla exige assinatura corporativa e validação da TI.
