# Issue codes (generated from backend/app/excel/issues.py + ingestion/Databricks layer)

## error
- `BLOCK_NO_DATA` — O bloco não tem linhas de dados (tem apenas o cabeçalho ou está vazio).
- `BLOCK_ONLY_ERRORS` — Todas as células de dados do bloco estão vazias ou com erro; não há dados que possam ser usados.
- `DUPLICATE_COLUMN_NAME` — Nome de coluna duplicado no mapeamento: "{column}".
- `FILE_CORRUPT` — Não foi possível ler o arquivo: ele parece estar corrompido ou incompleto. {detail}
- `FILE_EMPTY` — O arquivo está vazio (0 bytes).
- `FILE_ENCRYPTED` — O arquivo está protegido por senha.
- `FORMULA_NO_CACHED_VALUE` — A coluna "{column}" tem {affected_count} fórmula(s) sem resultado salvo: o arquivo foi gerado sem que o Excel calculasse essas fórmulas. As fórmulas não são calculadas na importação, então esses valores ficariam vazios.
- `HEADER_ROW_OUT_OF_RANGE` — A linha de cabeçalho {header_row} está fora do intervalo do bloco ({cell_range}).
- `NO_COLUMNS_INCLUDED` — Nenhuma coluna foi incluída no mapeamento.
- `UNSUPPORTED_FORMAT` — Formato de arquivo não suportado{detail}. Formatos aceitos: .xlsx, .xlsm, .xls, .xlsb e .csv.
- `WRONG_PASSWORD` — A senha informada está incorreta.

## warning
- `CAST_FAILED` — {affected_count} valor(es) da coluna "{column}" não puderam ser convertidos para {type_label} e ficarão vazios (ex.: {examples}).
- `CSV_RAGGED_ROWS` — {affected_count} linha(s) do CSV têm uma quantidade de colunas diferente da linha de cabeçalho.
- `DATA_CONNECTIONS` — O arquivo tem {count} conexão(ões) com fontes de dados externas. As conexões não são atualizadas: são usados os valores salvos nas abas.
- `EXTERNAL_LINKS` — O arquivo tem {count} vínculo(s) com outra(s) planilha(s) ({targets}). Os vínculos não são atualizados: é usado o último valor salvo no arquivo.
- `FORMULA_ERRORS` — {affected_count} erro(s) de fórmula na coluna "{column}" ({codes}); esses valores ficarão vazios.
- `HEADER_NOT_DETECTED` — Não foi encontrada uma linha de cabeçalho (a primeira linha já contém dados). As colunas receberam nomes genéricos (col_1, col_2...).
- `HEADER_NOT_FIRST_ROW` — O cabeçalho foi encontrado na linha {header_row}, abaixo de {title_rows} linha(s) de título que serão ignoradas.
- `LARGE_FILE` — Arquivo grande ({size_mb} MB, cerca de {cells} células). Para agilizar a análise, os tipos das colunas foram identificados a partir de uma amostra das linhas.
- `MERGED_CELLS` — Há células mescladas na área de dados: o valor da célula mesclada foi repetido nas demais células da mesclagem ({affected_count} célula(s) preenchida(s)).
- `MIXED_TYPES` — A coluna "{column}" mistura tipos de valor ({detail}). Como nenhum tipo chega a 95% dos valores, a coluna foi mantida como texto (STRING) e nenhum valor foi perdido; {affected_count} valor(es) não seguem o tipo predominante.
- `MIXED_TYPES_PARTIAL` — A coluna "{column}" foi identificada como {type_label}, com {conformity}% dos valores compatíveis: {affected_count} valor(es) incompatível(is) ficarão vazios (ex.: {examples}).
- `MULTI_ROW_HEADER` — O cabeçalho ocupa {header_rows} linhas (com células mescladas ou agrupadas); os textos de cada coluna foram combinados em um único nome (ex.: {example}).
- `PIVOT_TABLE` — Tabela dinâmica "{name}" {where}: o conteúdo é um resumo (dados agregados) e não deve ser importado como dado original.{source}
- `POWER_QUERY_DATA_MODEL` — O arquivo usa {parts}. As consultas do Power Query e o modelo de dados não são importados: são importados apenas os valores já salvos nas abas, que podem estar desatualizados.
- `TOTAL_ROWS_DETECTED` — {affected_count} linha(s) de total ou subtotal encontrada(s) (linha(s) {rows}); sugerimos excluí-las.
- `VBA_MACROS_PRESENT` — O arquivo contém macros (VBA). As macros não são executadas: são importados apenas os valores salvos nas abas, que podem estar desatualizados.

## info
- `BLANK_ROWS_SKIPPED` — {affected_count} linha(s) totalmente vazia(s) dentro do bloco foram ignoradas.
- `CHARTS_IGNORED` — {affected_count} gráfico(s) na aba "{sheet}" serão ignorados.
- `COLUMN_NAMES_SANITIZED` — {affected_count} nome(s) de coluna ajustado(s) para o padrão de nomes do catálogo (letras minúsculas sem acento, números e "_"): {examples}. O nome original fica guardado na descrição da coluna.
- `COMMENTS_IGNORED` — {affected_count} comentário(s) ou anotação(ões) na aba "{sheet}" serão ignorados.
- `CONDITIONAL_FORMATTING_IGNORED` — A aba "{sheet}" tem {affected_count} regra(s) de formatação condicional; elas são ignoradas.
- `CSV_FORMAT_DETECTED` — Arquivo CSV lido com o separador {delimiter} e a codificação de caracteres {encoding}.
- `DATA_VALIDATION_IGNORED` — A aba "{sheet}" tem {affected_count} regra(s) de validação de dados; elas são ignoradas.
- `DATE_1904_EPOCH` — O arquivo usa o sistema de datas 1904 (comum em planilhas criadas no Mac). As datas foram convertidas considerando esse sistema.
- `DATE_SERIAL_CONVERTED` — Coluna "{column}": datas do Excel{epoch} convertidas para {type_label}.
- `EXCEL_TABLE_TOTALS_ROW` — A tabela do Excel "{name}" tem uma linha de totais ({cell_range}); ela foi excluída automaticamente.
- `FORMATTED_NUMBER_DECIMAL` — Coluna "{column}" com formato de {kind}: convertida para {type_label}.{pct_note}
- `FORMULAS_CACHED` — {affected_count} célula(s) com fórmula em {columns}: foi usado o último resultado calculado e salvo no arquivo.
- `HIDDEN_COLUMNS` — {affected_count} coluna(s) oculta(s) no bloco (coluna(s) {columns}); elas são incluídas por padrão.
- `HIDDEN_ROWS` — {affected_count} linha(s) oculta(s) no bloco (linha(s) {rows}); elas são incluídas por padrão.
- `IMAGES_IGNORED` — {affected_count} imagem(ns) na aba "{sheet}" serão ignoradas.
- `MULTIPLE_BLOCKS` — A aba "{sheet}" tem {count} blocos de dados; cada um vira uma tabela.
- `MULTIPLE_SHEETS` — O arquivo tem {count} abas; cada aba (ou bloco de dados) vira uma tabela separada.
- `NUMBER_TEXT_CONVERTED` — Coluna "{column}": números gravados como texto no padrão {locale} (ex.: {example}) foram convertidos para {type_label}.{pct_note}
- `SHAPES_IGNORED` — {affected_count} forma(s) ou caixa(s) de texto na aba "{sheet}" serão ignoradas.
- `SHEET_EMPTY` — A aba "{sheet}" não tem dados.
- `SHEET_HIDDEN` — A aba "{sheet}" está {state}. Ela é incluída por padrão.
- `TEXT_CELLS_IGNORED` — Texto solto fora dos blocos de dados na aba "{sheet}" ({cell_range}) foi ignorado.
- `TEXT_DATES_PARSED` — Coluna "{column}": datas gravadas como texto (ex.: {example}) foram lidas no formato {date_format} e convertidas para {type_label}.
- `XLSB_LIMITED` — Arquivo .xlsb: formatos de célula, células mescladas e linhas ocultas não podem ser lidos neste formato; datas podem aparecer como números.
- `XLS_LIMITED` — Arquivo .xls (formato antigo do Excel): as fórmulas não são verificadas; são usados os valores salvos.

## Ingestion-time (in IngestionResult.issues and _ingestion_issues)
- Results carry file + sheet + block analysis issues of severity warning/error (de-duplicated) plus extraction issues.
- `BLOCK_EXCLUDED_BY_USER` (info) — block with include=false (not_converted, table null)
- `NO_DATA_BLOCKS` (error) — readable file with no data block (file row: block_id/sheet/table null)
- `ROWS_EXCLUDED` (warning) — rows excluded by the mapping; affected_count = rows excluded; message says N of M rows written
- `TABLE_NAME_STARTS_WITH_DIGIT` (warning) — table name accepted but starts with a digit
- `ORIGINAL_UPLOAD_FAILED` (warning), `AUDIT_WRITE_FAILED` (warning)
- Mapped Databricks errors (severity error): `STORAGE_UNAVAILABLE`, `TABLE_ALREADY_EXISTS`, `SCHEMA_MISMATCH`, `PERMISSION_DENIED`, `READ_ONLY_TARGET`, `CATALOG_NOT_FOUND`, `SCHEMA_NOT_FOUND`, `TABLE_NOT_FOUND`, `WAREHOUSE_UNAVAILABLE`, `UNAUTHENTICATED`, `DATABRICKS_ERROR`
