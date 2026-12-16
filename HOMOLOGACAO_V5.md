# Roteiro de homologação V5.0

Execute os testes em cópia de trabalho, sem alterar a base de produção.

1. Confirme que PARAM V5 e PLANO DE ACAO estão instalados no XLSM, e que a instalação não recria tabelas nem apaga registros.
2. Abra o PBIP, atualize e compare os indicadores da página 11 com a CENTRAL e o DASHBOARD da referência selecionada.
3. Na página 12, valide posições mensais parciais e fechadas e os comparativos históricos. Sem histórico fechado, as variações devem ficar em branco.
4. Na página 13, confira a classificação de cada RCA elegível, o ranking, a ausência de score sem base e os empates.
5. Em cópia de teste, altere pesos mantendo 100%; confirme que o score muda sem afetar o faturamento. Teste pesos inválidos e restaure os originais.
6. Na página 14, gere prioridades na planilha, valide a prevenção de duplicidades e o efeito de status e prazos.
7. Confira importação, atualização, filtros, exportação de PDFs, backups e vínculo entre Excel e BI.
8. Compare sempre com a data atual da planilha; não reutilize valores de uma referência anterior.

A execução das rotinas M, DAX e VBA depende do ambiente Windows com Excel e Power BI Desktop. Preserve um backup antes de cada teste.
