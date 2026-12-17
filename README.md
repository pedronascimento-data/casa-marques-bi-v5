# Casa Marques | Inteligência Comercial — Power BI V5.0

Projeto corporativo de Business Intelligence em formato Power BI Project (PBIP), integrado a uma central de Excel com dados do WinThor.

## Funcionalidades

- Visão executiva, desempenho financeiro e ritmo comercial.
- Desempenho por RCA, cobertura, mix e operação diária.
- Evolução histórica, diagnóstico comercial e projeções.
- Scorecard, gestão de prioridades e plano de ação.
- Modelo semântico com consultas Power Query (M), medidas DAX e relacionamentos.
- 14 páginas e identidade visual corporativa.

## Estrutura do repositório

- `BI Executivo - Casa Marques.pbip`: ponto de entrada do projeto.
- `BI Executivo - Casa Marques.Report/`: definição dos relatórios PBIR, visuais e recursos gráficos.
- `BI Executivo - Casa Marques.SemanticModel/`: modelo TMDL, relações, consultas e medidas.
- `CM_Gestao_V50.bas`: módulo VBA complementar à central de Excel homologada.
- `LEIA-ME.txt` e `DICIONARIO_V5.txt`: documentação operacional e conceitual.
- `HOMOLOGACAO_V5.md`: roteiro de verificação sem dados reais.

## Como abrir e atualizar

1. Faça o clone do repositório, mantendo a estrutura das pastas.
2. Abra o arquivo PBIP no Power BI Desktop para Windows.
3. Em **Transformar dados**, ajuste a consulta `CaminhoArquivo` se o caminho do seu XLSM for diferente do ambiente original.
4. Use a planilha operacional homologada, importe as rotinas 111, 322 e 335, atualize os painéis e salve-a.
5. No Power BI, clique em **Atualizar**; verifique as datas e indicadores.

## Proteção de informações

Este repositório é público para apresentação da estrutura técnica do projeto, não para distribuição de dados comerciais. A planilha de produção, os arquivos XLS exportados do ERP, os CSVs com resultados reais, PDFs, backups e caches do Power BI não fazem parte do versionamento. A consulta exige acesso autorizado à fonte Excel. O filtro pessoal salvo em uma segmentação foi limpo nesta cópia para evitar a exposição de nomes de vendedores.

Este repositório versiona o projeto e não publica o relatório interativo no Power BI Service. Não contém licença pública de distribuição. Preserve a confidencialidade das informações comerciais.

**Versão:** V5.0 definitiva — dezembro de 2026.
