"""Catalog of stable issue codes: severity, pt-BR message template and pt-BR suggested action.

`make_issue(code, **ctx)` builds an `Issue`. Context keys matching Issue fields (sheet, block_id, column,
cell_range, affected_count) are copied to the Issue; every key is available to the message templates.
Missing template keys render as an empty string (never raises).
"""
from __future__ import annotations

import string
from typing import Any

from backend.app.models import SEVERITY_RANK, Issue, Status

# code -> (severity, message template, suggested action template)
CATALOG: dict[str, tuple[str, str, str]] = {
    # ---- file level ---------------------------------------------------------------------------------
    # Severity "error" at file level is reserved for problems that prevent the conversion (encrypted,
    # wrong password, corrupt, empty, unsupported). Everything else is "warning" or "info".
    "FILE_ENCRYPTED": (
        "error",
        "O arquivo está protegido por senha.",
        "Informe a senha do arquivo para continuar a análise.",
    ),
    "WRONG_PASSWORD": (
        "error",
        "A senha informada está incorreta.",
        "Confira a senha (maiúsculas e minúsculas fazem diferença) e tente novamente.",
    ),
    "FILE_CORRUPT": (
        "error",
        "Não foi possível ler o arquivo: ele parece estar corrompido ou incompleto. {detail}",
        "Abra o arquivo no Excel, salve-o novamente como .xlsx e reenvie.",
    ),
    "FILE_EMPTY": (
        "error",
        "O arquivo está vazio (0 bytes).",
        "Verifique se o arquivo correto foi selecionado e reenvie.",
    ),
    "UNSUPPORTED_FORMAT": (
        "error",
        "Formato de arquivo não suportado{detail}. Formatos aceitos: .xlsx, .xlsm, .xls, .xlsb e .csv.",
        "Converta o arquivo para .xlsx ou .csv e reenvie.",
    ),
    "LARGE_FILE": (
        "warning",
        "Arquivo grande ({size_mb} MB, cerca de {cells} células). Para agilizar a análise, os tipos das "
        "colunas foram identificados a partir de uma amostra das linhas.",
        "Confira os tipos das colunas na prévia; valores que não se encaixarem no tipo escolhido serão "
        "informados na conversão.",
    ),
    "MULTIPLE_SHEETS": (
        "info",
        "O arquivo tem {count} abas; cada aba (ou bloco de dados) vira uma tabela separada.",
        "Desmarque as abas ou os blocos que não devem ser convertidos.",
    ),
    "VBA_MACROS_PRESENT": (
        "warning",
        "O arquivo contém macros (VBA). As macros não são executadas: são importados apenas os valores "
        "salvos nas abas, que podem estar desatualizados.",
        "Se as macros atualizam os dados, abra o arquivo no Excel, execute-as, salve e reenvie.",
    ),
    "EXTERNAL_LINKS": (
        "warning",
        "O arquivo tem {count} vínculo(s) com outra(s) planilha(s) ({targets}). Os vínculos não são "
        "atualizados: é usado o último valor salvo no arquivo.",
        "Atualize os vínculos no Excel antes de enviar ou importe diretamente a planilha de origem.",
    ),
    "PIVOT_TABLE": (
        "warning",
        "Tabela dinâmica \"{name}\" {where}: o conteúdo é um resumo (dados agregados) e não deve ser "
        "importado como dado original.{source}",
        "Importe a planilha de origem da tabela dinâmica em vez do resumo.",
    ),
    "POWER_QUERY_DATA_MODEL": (
        "warning",
        "O arquivo usa {parts}. As consultas do Power Query e o modelo de dados não são importados: são "
        "importados apenas os valores já salvos nas abas, que podem estar desatualizados.",
        "Para importar dados atualizados, abra o arquivo no Excel, use Dados > Atualizar Tudo, salve e "
        "reenvie. Dados que existem apenas no modelo de dados precisam ser carregados em uma aba para "
        "serem importados.",
    ),
    "DATA_CONNECTIONS": (
        "warning",
        "O arquivo tem {count} conexão(ões) com fontes de dados externas. As conexões não são atualizadas: "
        "são usados os valores salvos nas abas.",
        "Se precisar de dados recentes, atualize as conexões no Excel antes de enviar.",
    ),
    "DATE_1904_EPOCH": (
        "info",
        "O arquivo usa o sistema de datas 1904 (comum em planilhas criadas no Mac). As datas foram "
        "convertidas considerando esse sistema.",
        "Nenhuma ação necessária; confira as datas na prévia.",
    ),
    "CSV_FORMAT_DETECTED": (
        "info",
        "Arquivo CSV lido com o separador {delimiter} e a codificação de caracteres {encoding}.",
        "Se os dados aparecerem em uma única coluna ou com acentos trocados, salve o arquivo como "
        "\"CSV UTF-8\" e reenvie.",
    ),
    "CSV_RAGGED_ROWS": (
        "warning",
        "{affected_count} linha(s) do CSV têm uma quantidade de colunas diferente da linha de cabeçalho.",
        "Verifique os separadores e as aspas dessas linhas no arquivo de origem.",
    ),
    "XLSB_LIMITED": (
        "info",
        "Arquivo .xlsb: formatos de célula, células mescladas e linhas ocultas não podem ser lidos neste "
        "formato; datas podem aparecer como números.",
        "Se possível, salve o arquivo como .xlsx para uma análise mais precisa.",
    ),
    "XLS_LIMITED": (
        "info",
        "Arquivo .xls (formato antigo do Excel): as fórmulas não são verificadas; são usados os valores "
        "salvos.",
        "Se possível, salve o arquivo como .xlsx para uma análise mais precisa.",
    ),
    # ---- sheet level --------------------------------------------------------------------------------
    "SHEET_HIDDEN": (
        "info",
        "A aba \"{sheet}\" está {state}. Ela é incluída por padrão.",
        "Desmarque os blocos desta aba se ela não deve ser convertida.",
    ),
    "SHEET_EMPTY": (
        "info",
        "A aba \"{sheet}\" não tem dados.",
        "Nenhuma ação necessária.",
    ),
    "MULTIPLE_BLOCKS": (
        "info",
        "A aba \"{sheet}\" tem {count} blocos de dados; cada um vira uma tabela.",
        "Confira os intervalos encontrados e desmarque os blocos indesejados.",
    ),
    "CHARTS_IGNORED": (
        "info",
        "{affected_count} gráfico(s) na aba \"{sheet}\" serão ignorados.",
        "Nenhuma ação necessária.",
    ),
    "IMAGES_IGNORED": (
        "info",
        "{affected_count} imagem(ns) na aba \"{sheet}\" serão ignoradas.",
        "Nenhuma ação necessária.",
    ),
    "SHAPES_IGNORED": (
        "info",
        "{affected_count} forma(s) ou caixa(s) de texto na aba \"{sheet}\" serão ignoradas.",
        "Nenhuma ação necessária.",
    ),
    "COMMENTS_IGNORED": (
        "info",
        "{affected_count} comentário(s) ou anotação(ões) na aba \"{sheet}\" serão ignorados.",
        "Se os comentários contêm informação importante, transforme-os em uma coluna.",
    ),
    "DATA_VALIDATION_IGNORED": (
        "info",
        "A aba \"{sheet}\" tem {affected_count} regra(s) de validação de dados; elas são ignoradas.",
        "Nenhuma ação necessária.",
    ),
    "CONDITIONAL_FORMATTING_IGNORED": (
        "info",
        "A aba \"{sheet}\" tem {affected_count} regra(s) de formatação condicional; elas são ignoradas.",
        "Nenhuma ação necessária.",
    ),
    "TEXT_CELLS_IGNORED": (
        "info",
        "Texto solto fora dos blocos de dados na aba \"{sheet}\" ({cell_range}) foi ignorado.",
        "Nenhuma ação necessária; se for um dado, organize-o em formato de tabela.",
    ),
    # ---- block level --------------------------------------------------------------------------------
    "HEADER_NOT_FIRST_ROW": (
        "warning",
        "O cabeçalho foi encontrado na linha {header_row}, abaixo de {title_rows} linha(s) de título que "
        "serão ignoradas.",
        "Confirme a linha do cabeçalho e ajuste-a se estiver errada.",
    ),
    "HEADER_NOT_DETECTED": (
        "warning",
        "Não foi encontrada uma linha de cabeçalho (a primeira linha já contém dados). As colunas receberam "
        "nomes genéricos (col_1, col_2...).",
        "Se a primeira linha for o cabeçalho (por exemplo, anos como 2024, 2025), defina a linha 1 como "
        "cabeçalho no mapeamento; caso contrário, renomeie as colunas.",
    ),
    "HEADER_ROW_OUT_OF_RANGE": (
        "error",
        "A linha de cabeçalho {header_row} está fora do intervalo do bloco ({cell_range}).",
        "Escolha uma linha de cabeçalho dentro do intervalo do bloco.",
    ),
    "MULTI_ROW_HEADER": (
        "warning",
        "O cabeçalho ocupa {header_rows} linhas (com células mescladas ou agrupadas); os textos de cada "
        "coluna foram combinados em um único nome (ex.: {example}).",
        "Confira os nomes das colunas e ajuste-os se necessário.",
    ),
    "MERGED_CELLS": (
        "warning",
        "Há células mescladas na área de dados: o valor da célula mesclada foi repetido nas demais células "
        "da mesclagem ({affected_count} célula(s) preenchida(s)).",
        "Confira se repetir o valor faz sentido para estas colunas.",
    ),
    "FORMULAS_CACHED": (
        "info",
        "{affected_count} célula(s) com fórmula em {columns}: foi usado o último resultado calculado e "
        "salvo no arquivo.",
        "Nenhuma ação necessária.",
    ),
    "FORMULA_NO_CACHED_VALUE": (
        "error",
        "A coluna \"{column}\" tem {affected_count} fórmula(s) sem resultado salvo: o arquivo foi gerado "
        "sem que o Excel calculasse essas fórmulas. As fórmulas não são calculadas na importação, então "
        "esses valores ficariam vazios.",
        "Abra o arquivo no Excel, salve-o (para gravar os resultados das fórmulas) e reenvie, ou exclua "
        "esta coluna.",
    ),
    "FORMULA_ERRORS": (
        "warning",
        "{affected_count} erro(s) de fórmula na coluna \"{column}\" ({codes}); esses valores ficarão vazios.",
        "Corrija as fórmulas no Excel se esses valores forem necessários.",
    ),
    "MIXED_TYPES": (
        "warning",
        "A coluna \"{column}\" mistura tipos de valor ({detail}). Como nenhum tipo chega a 95% dos "
        "valores, a coluna foi mantida como texto (STRING) e nenhum valor foi perdido; {affected_count} "
        "valor(es) não seguem o tipo predominante.",
        "Se preferir outro tipo, escolha-o no mapeamento; nesse caso, os {affected_count} valor(es) "
        "incompatíveis ficarão vazios. Você também pode padronizar os valores na planilha de origem.",
    ),
    "MIXED_TYPES_PARTIAL": (
        "warning",
        "A coluna \"{column}\" foi identificada como {type_label}, com {conformity}% dos valores "
        "compatíveis: {affected_count} valor(es) incompatível(is) ficarão vazios (ex.: {examples}).",
        "Corrija esses valores na planilha de origem ou, para mantê-los, altere o tipo da coluna para texto "
        "(STRING) no mapeamento.",
    ),
    "DATE_SERIAL_CONVERTED": (
        "info",
        "Coluna \"{column}\": datas do Excel{epoch} convertidas para {type_label}.",
        "Nenhuma ação necessária; confira as datas na prévia.",
    ),
    "TEXT_DATES_PARSED": (
        "info",
        "Coluna \"{column}\": datas gravadas como texto (ex.: {example}) foram lidas no formato "
        "{date_format} e convertidas para {type_label}.",
        "Confira se o dia e o mês foram interpretados corretamente.",
    ),
    "NUMBER_TEXT_CONVERTED": (
        "info",
        "Coluna \"{column}\": números gravados como texto no padrão {locale} (ex.: {example}) foram "
        "convertidos para {type_label}.{pct_note}",
        "Confira os valores convertidos na prévia.",
    ),
    "FORMATTED_NUMBER_DECIMAL": (
        "info",
        "Coluna \"{column}\" com formato de {kind}: convertida para {type_label}.{pct_note}",
        "Nenhuma ação necessária.",
    ),
    "COLUMN_NAMES_SANITIZED": (
        "info",
        "{affected_count} nome(s) de coluna ajustado(s) para o padrão de nomes do catálogo (letras "
        "minúsculas sem acento, números e \"_\"): {examples}. O nome original fica guardado na descrição "
        "da coluna.",
        "Revise os nomes sugeridos e altere-os se desejar.",
    ),
    "DUPLICATE_COLUMN_NAME": (
        "error",
        "Nome de coluna duplicado no mapeamento: \"{column}\".",
        "Dê nomes diferentes a todas as colunas incluídas.",
    ),
    "TOTAL_ROWS_DETECTED": (
        "warning",
        "{affected_count} linha(s) de total ou subtotal encontrada(s) (linha(s) {rows}); sugerimos excluí-las.",
        "Confirme a exclusão dessas linhas para não duplicar valores somados.",
    ),
    "HIDDEN_ROWS": (
        "info",
        "{affected_count} linha(s) oculta(s) no bloco (linha(s) {rows}); elas são incluídas por padrão.",
        "Exclua essas linhas no mapeamento se elas não devem ser importadas.",
    ),
    "HIDDEN_COLUMNS": (
        "info",
        "{affected_count} coluna(s) oculta(s) no bloco (coluna(s) {columns}); elas são incluídas por padrão.",
        "Desmarque essas colunas no mapeamento se elas não devem ser importadas.",
    ),
    "BLANK_ROWS_SKIPPED": (
        "info",
        "{affected_count} linha(s) totalmente vazia(s) dentro do bloco foram ignoradas.",
        "Nenhuma ação necessária.",
    ),
    "EXCEL_TABLE_TOTALS_ROW": (
        "info",
        "A tabela do Excel \"{name}\" tem uma linha de totais ({cell_range}); ela foi excluída "
        "automaticamente.",
        "Nenhuma ação necessária.",
    ),
    "BLOCK_NO_DATA": (
        "error",
        "O bloco não tem linhas de dados (tem apenas o cabeçalho ou está vazio).",
        "Desmarque este bloco ou ajuste a linha do cabeçalho.",
    ),
    "BLOCK_ONLY_ERRORS": (
        "error",
        "Todas as células de dados do bloco estão vazias ou com erro; não há dados que possam ser usados.",
        "Corrija a planilha de origem ou desmarque este bloco.",
    ),
    "NO_COLUMNS_INCLUDED": (
        "error",
        "Nenhuma coluna foi incluída no mapeamento.",
        "Inclua pelo menos uma coluna.",
    ),
    "CAST_FAILED": (
        "warning",
        "{affected_count} valor(es) da coluna \"{column}\" não puderam ser convertidos para {type_label} e "
        "ficarão vazios (ex.: {examples}).",
        "Altere o tipo da coluna (por exemplo, para texto – STRING) ou corrija os valores na planilha de "
        "origem.",
    ),
}

# Business-friendly label for column types; the technical name stays in parentheses because it is what the
# user sees (and picks) in the mapping screen.
TYPE_LABELS: dict[str, str] = {
    "STRING": "texto",
    "BIGINT": "número inteiro",
    "DOUBLE": "número",
    "DECIMAL(38,10)": "número decimal",
    "DATE": "data",
    "TIMESTAMP": "data e hora",
    "BOOLEAN": "verdadeiro/falso",
}


def type_label(typ: Any) -> str:
    """'DECIMAL(38,10)' -> 'número decimal (DECIMAL(38,10))'."""
    if not typ:
        return ""
    label = TYPE_LABELS.get(str(typ))
    return f"{label} ({typ})" if label else str(typ)


ISSUE_FIELDS = ("sheet", "block_id", "column", "cell_range", "affected_count")


class _SafeDict(dict):
    def __missing__(self, key: str) -> str:
        return ""


_fmt = string.Formatter()


def _render(template: str, ctx: dict[str, Any]) -> str:
    try:
        return _fmt.vformat(template, (), _SafeDict({k: ("" if v is None else v) for k, v in ctx.items()}))
    except Exception:  # pragma: no cover - malformed template/context must never break analysis
        return template


def make_issue(code: str, **ctx: Any) -> Issue:
    severity, msg, action = CATALOG.get(code, ("warning", code, ""))
    severity = ctx.pop("severity", severity)
    fields = {k: ctx[k] for k in ISSUE_FIELDS if ctx.get(k) is not None}
    ctx.setdefault("type_label", type_label(ctx.get("type")))
    rng = ctx.get("cell_range")
    if isinstance(rng, str) and ":" in rng and rng.split(":")[0] == rng.split(":")[1]:
        ctx["cell_range"] = rng.split(":")[0]  # message shows "A17", the Issue field keeps "A17:A17"
    return Issue(
        code=code,
        severity=severity,  # type: ignore[arg-type]
        message=" ".join(_render(msg, ctx).split()),
        suggested_action=_render(action, ctx) or None,
        **fields,
    )


def worst(issues: list[Issue]) -> Status:
    rank = max((SEVERITY_RANK[i.severity] for i in issues), default=0)
    return ("ok", "warning", "error")[rank]  # type: ignore[return-value]
