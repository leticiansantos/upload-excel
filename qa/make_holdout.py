"""Generate the HOLDOUT QA corpus (qa/fixtures_holdout/) and expected specs (qa/expected_holdout/).

Usage: qa/.venv/bin/python qa/make_holdout.py
Deterministic (no randomness, fixed workbook timestamps); wipes both output dirs first.
Spec format: qa/SPEC_FORMAT.md, plus the extensions below.

Holdout cases are NEW (never shown to the backend team). Descriptions are pt-BR; items marked
"AMBÍGUO:" are deliberately NOT asserted.

Spec extensions used by this corpus (the harness must be extended to support them):
- expect.unique_table_names: true
    Across ALL blocks of the file (every sheet), the analysis' `suggested_table_name` values must be
    pairwise distinct (case-insensitive).
- expect.sheet_row_total: {"Dados": 19}
    Sum of the ingested Delta row counts of all non-error blocks of that sheet must equal N
    (independent of how many blocks the sheet was split into).
- expect.max_block_rows: 100
    No block in the file may have an analysis row_count greater than N.
- expect.alternatives: [ {<expect dict>}, {<expect dict>} ]
    The result must satisfy AT LEAST ONE of the alternative expect dicts (each is a normal `expect`
    body: file_status, file_issues, convertible, blocks, ...). Used when two behaviours are both
    acceptable (e.g. content sniffing succeeds OR a clear error is returned). `file_status` may also
    be a regex-style string such as "ok|warning".
- Block `columns` entries may carry only `name` (type omitted) and `columns_subset: true` may list
  only a few names; `delta.sql[].equals` compares strings after numeric normalisation (1352.2400 == 1352.24).
"""
from __future__ import annotations

import csv
import datetime as dt
import io
import re
import shutil
import unicodedata
import zipfile
from decimal import Decimal
from pathlib import Path

import openpyxl
import xlrd
import xlsxwriter
import xlwt
import yaml

ROOT = Path(__file__).resolve().parent
FIX = ROOT / "fixtures_holdout"
EXP = ROOT / "expected_holdout"

DEC = "DECIMAL(38,10)"
FIXED_TS = dt.datetime(2026, 1, 1, 12, 0, 0)
SPECS: list[dict] = []
EXPECT_FAIL_OPEN: set[str] = set()  # fixtures that intentionally do not open with their nominal reader


def spec(fixture: str, description: str, expect: dict, password: str | None = None) -> None:
    SPECS.append({"fixture": fixture, "description": description, "catalog": ["holdout"],
                  "password": password, "expect": expect})


def new_openpyxl() -> openpyxl.Workbook:
    wb = openpyxl.Workbook()
    wb.properties.created = FIXED_TS
    wb.properties.modified = FIXED_TS
    return wb


def new_xlsxwriter(path: Path) -> xlsxwriter.Workbook:
    wb = xlsxwriter.Workbook(path)
    wb.set_properties({"created": FIXED_TS})
    return wb


def zip_replace(path: Path, replace: dict) -> None:
    tmp = path.with_suffix(path.suffix + ".tmp")
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename in replace:
                data = replace[item.filename](data)
            zout.writestr(item, data)
    tmp.replace(path)


def ptbr(x: Decimal) -> str:
    """Format a Decimal as pt-BR text: 1.234,56 (no sign handling)."""
    s = f"{abs(x):,.2f}"
    return s.replace(",", "§").replace(".", ",").replace("§", ".")


# ------------------------------------------------------------ h01 sheet names (special chars + collisions)
def h01():
    name = "h01_sheet_names.xlsx"
    wb = new_openpyxl()
    plan = [("Vendas 2026 (Q1)", 5), ("Relatório & Custos", 6), ("Vendas", 3), ("VENDAS ", 4)]
    ws0 = wb.active
    ws0.title = plan[0][0]
    for k, (title, n) in enumerate(plan):
        ws = ws0 if k == 0 else wb.create_sheet(title)
        ws.append(["Código", "Descrição", "Valor"])
        for i in range(1, n + 1):
            ws.append([i, f"Item {title.strip()} {i}", i * 10 + k])
    wb.save(FIX / name)
    blocks = [{"sheet": t, "nth": 0, "header_row": 1, "row_count": n, "delta": {"row_count": n}} for t, n in plan]
    blocks[0]["delta"]["values"] = [{"source_row": 2, "column": "valor", "equals": "10"}]
    blocks[2]["delta"]["values"] = [{"source_row": 2, "column": "valor", "equals": "12"}]
    blocks[3]["delta"]["values"] = [{"source_row": 2, "column": "valor", "equals": "13"}]
    spec(name, "Nomes de aba com espaços, parênteses, acentos e '&' ('Vendas 2026 (Q1)', 'Relatório & Custos') e duas "
               "abas cujo nome sanitiza para o mesmo nome de tabela ('Vendas' e 'VENDAS ' com espaço final). "
               "Cada aba vira um bloco com os dados corretos e o suggested_table_name deve ser único no arquivo "
               "(unique_table_names). AMBÍGUO: o formato exato dos nomes de tabela (ex.: vendas_2026_q1) e o sufixo "
               "usado para desambiguar não são verificados; AMBÍGUO: se o nome da aba é reportado com ou sem o espaço final.", {
        "format": "xlsx", "sheet_count": 4, "block_count": 4, "convertible": True,
        "unique_table_names": True, "forbidden_issues": ["CORRUPT", "ERROR"],
        "blocks": blocks})


# ------------------------------------------------------------ h02 numeric header (years)
def h02():
    name = "h02_numeric_header_years.xlsx"
    wb = new_openpyxl()
    ws = wb.active
    ws.title = "Anos"
    ws.append([2024, 2025, 2026])  # numeric (not text) header cells
    for i in range(1, 11):
        ws.append([100 + i, 200 + i * 2, 300 + i * 3])
    wb.save(FIX / name)
    spec(name, "Cabeçalho com anos como NÚMEROS (2024, 2025, 2026) sobre dados numéricos: a linha 1 deve continuar sendo "
               "o cabeçalho (10 linhas de dados, a primeira linha de dados é a 2). AMBÍGUO: nomes finais das colunas "
               "(_2024 ou col_2024) — só se exige nomes válidos e únicos.", {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "blocks": [{"sheet": "Anos", "nth": 0, "range": "A1:C11", "header_row": 1, "header_rows": 1,
                    "row_count": 10, "columns_valid_names": True,
                    "delta": {"row_count": 10,
                              "sql": [{"query": "SELECT count(*), min(_source_row), max(_source_row) FROM {table}",
                                       "equals": [["10", "2", "11"]]}]}}]})


# ------------------------------------------------------------ h03 blank row inside table
def h03():
    name = "h03_blank_row_inside.xlsx"
    wb = new_openpyxl()
    ws = wb.active
    ws.title = "Dados"
    ws.append(["ID", "Nome", "Valor"])
    for r in range(2, 22):  # rows 2..21 ; row 6 left blank
        if r == 6:
            continue
        ws.cell(row=r, column=1, value=r - 1)
        ws.cell(row=r, column=2, value=f"Nome {r - 1:02d}")
        ws.cell(row=r, column=3, value=(r - 1) * 5)
    wb.save(FIX / name)
    spec(name, "Tabela de 20 linhas de dados (linhas 2 a 21) com a linha 6 totalmente vazia no meio: 19 linhas de dados "
               "reais. AMBÍGUO: dividir em 2 blocos (A1:C5 e A7:C21) ou manter 1 bloco — ambos aceitos; o que se exige é "
               "que o total ingerido na aba seja 19 linhas (sheet_row_total), sem perder nem duplicar linhas, "
               "e que a linha vazia 6 não vire registro. Verificação de valores via _source_row: 5 -> id 4, 7 -> id 6 "
               "(se o 2º bloco não tiver cabeçalho próprio, as linhas podem sair com colunas genéricas — por isso só o "
               "total é afirmado).", {
        "format": "xlsx", "block_count_min": 1, "convertible": True,
        "sheet_row_total": {"Dados": 19}})


# ------------------------------------------------------------ h04 far sparse cell
def h04():
    name = "h04_far_sparse_cell.xlsx"
    wb = new_openpyxl()
    ws = wb.active
    ws.title = "Dados"
    ws.append(["ID", "Produto", "Preço"])
    for i in range(1, 11):
        ws.append([i, f"Produto {i}", i * 2.5])
    ws["Z5000"] = "x"
    wb.save(FIX / name)
    spec(name, "Dados em A1:C11 e uma célula perdida 'x' em Z5000. Não pode surgir um bloco de ~5000 linhas "
               "(max_block_rows); o bloco A1:C11 deve ter 10 linhas. AMBÍGUO: se a célula Z5000 vira um bloco extra "
               "(BLOCK_NO_DATA/ilha de 1 célula) — permitido, mas jamais com mais de 100 linhas.", {
        "format": "xlsx", "block_count_min": 1, "max_block_rows": 100, "convertible": True,
        "blocks": [{"sheet": "Dados", "nth": 0, "range": "A1:C11", "header_row": 1, "row_count": 10,
                    "columns": [{"name": "id", "type": "BIGINT"}, {"name": "produto", "type": "STRING"},
                                {"name": "preco", "type": "DOUBLE"}],
                    "delta": {"row_count": 10,
                              "values": [{"source_row": 11, "column": "produto", "equals": "Produto 10"},
                                         {"source_row": 11, "column": "preco", "equals": "25"}]}}]})


# ------------------------------------------------------------ h05 wrong <dimension>
def _patch_dimension(path: Path, ref: str) -> None:
    def fn(data: bytes) -> bytes:
        new, n = re.subn(rb'<dimension ref="[^"]*"\s*/>', f'<dimension ref="{ref}"/>'.encode(), data)
        assert n == 1, f"dimension tag not found in {path.name}"
        return new
    zip_replace(path, {"xl/worksheets/sheet1.xml": fn})


def h05():
    # variant a: dimension claims A1:Z100000 while data is A1:C11
    name = "h05a_dimension_huge.xlsx"
    wb = new_openpyxl()
    ws = wb.active
    ws.title = "Dados"
    ws.append(["ID", "Nome", "Valor"])
    for i in range(1, 11):
        ws.append([i, f"Nome {i}", i * 1.5])
    wb.save(FIX / name)
    _patch_dimension(FIX / name, "A1:Z100000")
    spec(name, "Tag <dimension> do XML da aba mentindo (A1:Z100000) enquanto os dados reais são A1:C11: o conversor deve "
               "ler as células reais (10 linhas), sem criar milhares de linhas vazias nem estourar tempo/memória.", {
        "format": "xlsx", "block_count": 1, "convertible": True, "max_block_rows": 100,
        "blocks": [{"sheet": "Dados", "nth": 0, "range": "A1:C11", "header_row": 1, "row_count": 10,
                    "columns": [{"name": "id", "type": "BIGINT"}, {"name": "nome", "type": "STRING"},
                                {"name": "valor", "type": "DOUBLE"}],
                    "delta": {"row_count": 10,
                              "values": [{"source_row": 11, "column": "nome", "equals": "Nome 10"}]}}]})

    # variant b: dimension claims just A1 while data is A1:D30
    name = "h05b_dimension_a1_only.xlsx"
    wb = new_openpyxl()
    ws = wb.active
    ws.title = "Dados"
    ws.append(["ID", "Nome", "Qtd", "Valor"])
    for i in range(1, 30):
        ws.append([i, f"Nome {i}", i * 2, i * 0.5])
    wb.save(FIX / name)
    _patch_dimension(FIX / name, "A1")
    spec(name, "Tag <dimension> dizendo apenas 'A1' enquanto os dados reais são A1:D30: o conversor não pode confiar na "
               "dimensão e deve ler as 29 linhas de dados (e 4 colunas).", {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "blocks": [{"sheet": "Dados", "nth": 0, "range": "A1:D30", "header_row": 1, "row_count": 29,
                    "columns": [{"name": "id", "type": "BIGINT"}, {"name": "nome", "type": "STRING"},
                                {"name": "qtd", "type": "BIGINT"}, {"name": "valor", "type": "DOUBLE"}],
                    "delta": {"row_count": 29,
                              "values": [{"source_row": 30, "column": "nome", "equals": "Nome 29"},
                                         {"source_row": 30, "column": "qtd", "equals": "58"}],
                              "sql": [{"query": "SELECT sum(qtd) FROM {table}", "equals": [["870"]]}]}}]})


# ------------------------------------------------------------ h06 pt-BR edge text numbers
def h06():
    name = "h06_ptbr_edge_numbers.xlsx"
    wb = new_xlsxwriter(FIX / name)
    ws = wb.add_worksheet("Texto")
    text = wb.add_format({"num_format": "@"})
    headers = ["id", "contabil", "moeda_neg", "milhar", "pct", "usd", "sci", "bool", "espaco"]
    for c, h in enumerate(headers):
        ws.write_string(0, c, h)
    n = 20
    contabil_sum = Decimal(0)
    moeda_sum = Decimal(0)
    for i in range(1, n + 1):
        r = i
        ws.write_number(r, 0, i)
        # contabil: odd -> (x) accounting negative, even -> positive
        amt = (Decimal(i) * Decimal("1234.56")).quantize(Decimal("0.01"))
        if i % 2 == 1:
            ws.write_string(r, 1, f"({ptbr(amt)})", text)
            contabil_sum -= amt
        else:
            ws.write_string(r, 1, ptbr(amt), text)
            contabil_sum += amt
        # moeda_neg
        k = i % 4
        if k == 1:
            ws.write_string(r, 2, "R$ -10,00", text)
            moeda_sum -= 10
        elif k == 2:
            ws.write_string(r, 2, "-R$10,00", text)
            moeda_sum -= 10
        elif k == 3:
            ws.write_string(r, 2, "R$ 1.234,56", text)
            moeda_sum += Decimal("1234.56")
        else:
            ws.write_string(r, 2, "R$ 5,00", text)
            moeda_sum += 5
        # milhar: pt-BR column where a lone "1.234" appears (row i=7)
        ws.write_string(r, 3, "1.234" if i == 7 else ["1.234,5", "2.345,5", "12,5", "999,25"][i % 4], text)
        ws.write_string(r, 4, ["12,5 %", "7 %", "100 %", "0,5 %"][i % 4], text)
        ws.write_string(r, 5, ["US$ 12,00", "US$ 1.500,25", "US$ 0,99"][i % 3], text)
        ws.write_string(r, 6, ["1,5e3", "2,5e2"][i % 2], text)
        ws.write_string(r, 7, "VERDADEIRO" if i % 2 else "FALSO", text)
        ws.write_string(r, 8, ["1 234,56", "2 345,67", "10,00"][i % 3], text)
    wb.close()
    q = lambda d: str(d.quantize(Decimal("0.0000000001")))
    spec(name, "Números pt-BR como TEXTO em colunas de 20 linhas. Afirmado: 'contabil' com negativo contábil '(1.234,56)' "
               "-> DECIMAL(38,10) e valor -1234.56 (linha 2); 'moeda_neg' com 'R$ -10,00' e '-R$10,00' -> DECIMAL e "
               "valores -10 (linhas 2 e 3); 'milhar' (pt-BR com '1.234,5') e 'pct' ('12,5 %') -> DECIMAL(38,10). "
               "AMBÍGUO (não afirmado): 'milhar' linha 8 ('1.234' isolado: 1234 ou 1,234?), valor de 'pct' (12,5 ou 0,125), "
               "'usd' ('US$ 12,00' é moeda estrangeira: DECIMAL ou STRING), 'sci' ('1,5e3' notação científica pt-BR), "
               "'bool' (VERDADEIRO/FALSO: BOOLEAN ou STRING) e 'espaco' ('1 234,56' com espaço como milhar).", {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "blocks": [{"sheet": "Texto", "nth": 0, "header_row": 1, "row_count": n,
                    "columns": [{"name": "id", "type": "BIGINT"}, {"name": "contabil", "type": DEC},
                                {"name": "moeda_neg", "type": DEC}, {"name": "milhar", "type": DEC},
                                {"name": "pct", "type": DEC}, {"name": "usd"}, {"name": "sci"},
                                {"name": "bool"}, {"name": "espaco"}],
                    "delta": {"row_count": n,
                              "types": {"contabil": DEC, "moeda_neg": DEC, "milhar": DEC, "pct": DEC},
                              "values": [{"source_row": 2, "column": "contabil", "equals": "-1234.56"},
                                         {"source_row": 3, "column": "contabil", "equals": "2469.12"},
                                         {"source_row": 2, "column": "moeda_neg", "equals": "-10"},
                                         {"source_row": 3, "column": "moeda_neg", "equals": "-10"},
                                         {"source_row": 4, "column": "moeda_neg", "equals": "1234.56"},
                                         {"source_row": 2, "column": "milhar", "equals": "2345.5"}],
                              "sql": [{"query": "SELECT sum(contabil), sum(moeda_neg) FROM {table}",
                                       "equals": [[q(contabil_sum), q(moeda_sum)]]}]}}]})


# ------------------------------------------------------------ h07 CSV utf-8 BOM
def h07():
    name = "h07_csv_utf8_bom.csv"
    buf = io.StringIO()
    w = csv.writer(buf, delimiter=",", lineterminator="\n", quoting=csv.QUOTE_MINIMAL)
    w.writerow(["id", "nome", "notas", "valor"])
    w.writerow([1, "José", "Silva, João", "1234.5"])
    w.writerow([2, "Ana", "linha 1\nlinha 2", "10.25"])
    w.writerow([3, 'Maria "Mimi"', "ok", "0.5"])
    w.writerow([4, "Bia", "a;b,c", "99.99"])
    w.writerow([5, "Caio", "ação", "7"])
    (FIX / name).write_bytes(b"\xef\xbb\xbf" + buf.getvalue().encode("utf-8"))
    spec(name, "CSV UTF-8 com BOM, vírgula, campos entre aspas com quebra de linha e vírgula embutidas, aspas escapadas e "
               "decimais com ponto. O BOM não pode vazar para o nome da 1ª coluna (deve ser exatamente 'id'). Valores "
               "exatos; 5 registros. AMBÍGUO: _source_row dos registros após a quebra de linha embutida (número do registro "
               "vs linha física) — por isso só a linha 2 é checada por _source_row e o resto por id; tipo de 'valor' "
               "(DOUBLE vs DECIMAL) não é afirmado.", {
        "format": "csv", "block_count": 1, "convertible": True,
        "blocks": [{"sheet": "*", "nth": 0, "row_count": 5,
                    "columns": [{"name": "id", "type": "BIGINT"}, {"name": "nome", "type": "STRING"},
                                {"name": "notas", "type": "STRING"}, {"name": "valor"}],
                    "delta": {"row_count": 5,
                              "values": [{"source_row": 2, "column": "nome", "equals": "José"},
                                         {"source_row": 2, "column": "notas", "equals": "Silva, João"},
                                         {"source_row": 2, "column": "valor", "equals": "1234.5"}],
                              "sql": [{"query": "SELECT notas FROM {table} WHERE id = 2", "equals": [["linha 1\nlinha 2"]]},
                                      {"query": "SELECT nome FROM {table} WHERE id = 3", "equals": [['Maria "Mimi"']]},
                                      {"query": "SELECT notas FROM {table} WHERE id = 4", "equals": [["a;b,c"]]},
                                      {"query": "SELECT notas FROM {table} WHERE id = 5", "equals": [["ação"]]},
                                      {"query": "SELECT round(sum(valor), 2) FROM {table}", "equals": [["1352.24"]]}]}}]})


# ------------------------------------------------------------ h08 CSV cp1252 with non-latin-1 chars
def h08():
    name = "h08_csv_cp1252_euro.csv"
    buf = io.StringIO()
    w = csv.writer(buf, delimiter=";", lineterminator="\r\n")
    w.writerow(["id", "texto", "valor"])
    w.writerow([1, "Preço: 10 €", "1.234,56"])
    w.writerow([2, "“aspas” e – travessão", "10,00"])
    w.writerow([3, "Ação – não", "5,5"])
    (FIX / name).write_bytes(buf.getvalue().encode("cp1252"))
    spec(name, "CSV Windows-1252 com ';' e caracteres fora do latin-1 (€ 0x80, “ ” 0x93/0x94, – 0x96) além de acentos. "
               "A decodificação não pode tratar como latin-1 (0x80-0x9F viram controles) nem como UTF-8 com '?'/U+FFFD: "
               "'€', aspas curvas e travessão devem sobreviver. Valores pt-BR '1.234,56' -> DECIMAL(38,10).", {
        "format": "csv", "block_count": 1, "convertible": True, "forbidden_issues": ["CORRUPT"],
        "blocks": [{"sheet": "*", "nth": 0, "row_count": 3,
                    "columns": [{"name": "id", "type": "BIGINT"}, {"name": "texto", "type": "STRING"},
                                {"name": "valor", "type": DEC}],
                    "delta": {"row_count": 3,
                              "values": [{"source_row": 2, "column": "texto", "equals": "Preço: 10 €"},
                                         {"source_row": 3, "column": "texto", "equals": "“aspas” e – travessão"},
                                         {"source_row": 4, "column": "texto", "equals": "Ação – não"},
                                         {"source_row": 2, "column": "valor", "equals": "1234.56"},
                                         {"source_row": 4, "column": "valor", "equals": "5.5"}]}}]})


# ------------------------------------------------------------ h09 CSV ragged rows
def h09():
    name = "h09_csv_ragged.csv"
    lines = ["id,nome,valor", "1,Ana,10", "2,Bruno", "3,Carla,30,EXTRA,MAIS", "4,Duda,40", "5", "6,Edu,60"]
    (FIX / name).write_bytes(("\n".join(lines) + "\n").encode("utf-8"))
    spec(name, "CSV com linhas irregulares: linhas com campos faltando (linhas 3 e 6) e com campos sobrando (linha 4). "
               "Deve emitir aviso CSV_RAGGED_ROWS (warning), manter os 6 registros e preencher com NULL o que faltou. "
               "AMBÍGUO: o destino dos campos extras (descartados ou colunas extras genéricas) — não afirmado.", {
        "format": "csv", "block_count": 1, "convertible": True,
        "blocks": [{"sheet": "*", "nth": 0, "row_count": 6, "columns_subset": True,
                    "columns": [{"name": "id", "type": "BIGINT"}, {"name": "nome"}, {"name": "valor"}],
                    "issues": [{"code": "CSV_RAGGED_ROWS", "severity": "warning"}],
                    "delta": {"row_count": 6,
                              "values": [{"source_row": 2, "column": "nome", "equals": "Ana"},
                                         {"source_row": 3, "column": "nome", "equals": "Bruno"},
                                         {"source_row": 3, "column": "valor", "is_null": True},
                                         {"source_row": 4, "column": "nome", "equals": "Carla"},
                                         {"source_row": 4, "column": "valor", "equals": "30"},
                                         {"source_row": 6, "column": "nome", "is_null": True},
                                         {"source_row": 6, "column": "id", "equals": "5"},
                                         {"source_row": 7, "column": "valor", "equals": "60"}]}}]})


# ------------------------------------------------------------ h10 header-only sheet + fully empty column
def h10():
    name = "h10_header_only_empty_col.xlsx"
    wb = new_openpyxl()
    ws = wb.active
    ws.title = "SoCabecalho"
    ws.append(["id", "nome", "valor"])
    ws2 = wb.create_sheet("ColunaVazia")
    ws2.append(["id", "nome", "observacao"])
    for i in range(1, 11):
        ws2.append([i, f"Nome {i}", None])
    wb.save(FIX / name)
    spec(name, "Duas abas: 'SoCabecalho' só tem a linha de cabeçalho (sem dados) -> bloco com erro BLOCK_NO_DATA, não "
               "ingerido; 'ColunaVazia' tem 10 linhas e uma coluna 'observacao' com cabeçalho mas totalmente vazia -> "
               "a coluna deve existir (3 colunas) com 0 valores não nulos e 10 linhas. AMBÍGUO: tipo da coluna vazia "
               "(STRING ou outro nulável) e o range exato do bloco (A1:C11 ou A1:B11) — não afirmados; AMBÍGUO: status "
               "agregado do arquivo (warning vs error).", {
        "format": "xlsx", "sheet_count": 2, "convertible": True,
        "blocks": [{"sheet": "SoCabecalho", "nth": 0, "status": "error", "ingest": False,
                    "issues": [{"code": "BLOCK_NO_DATA"}]},
                   {"sheet": "ColunaVazia", "nth": 0, "header_row": 1, "row_count": 10,
                    "columns": [{"name": "id", "type": "BIGINT"}, {"name": "nome", "type": "STRING"},
                                {"name": "observacao"}],
                    "delta": {"row_count": 10,
                              "sql": [{"query": "SELECT count(observacao), count(nome) FROM {table}",
                                       "equals": [["0", "10"]]}]}}]})


# ------------------------------------------------------------ h11 Excel Table without header row
def h11():
    name = "h11_table_no_header_row.xlsx"
    wb = new_xlsxwriter(FIX / name)
    ws = wb.add_worksheet("Dados")
    rows = [["Notebook", 10, 2500.5], ["Mouse", 25, 49.9], ["Teclado", 18, 120.0], ["Monitor", 7, 899.99],
            ["Cabo", 100, 9.5], ["Webcam", 12, 210.0], ["Headset", 9, 330.0], ["Hub USB", 40, 75.25]]
    ws.add_table("A1:C8", {"header_row": False, "data": rows, "style": None,
                           "columns": [{"header": "Produto"}, {"header": "Qtd"}, {"header": "Preco"}]})
    wb.close()
    spec(name, "Tabela do Excel (ListObject) com headerRowCount=0: A1:C8 contém apenas dados (8 linhas), sem linha de "
               "cabeçalho nas células. Nenhuma linha de dados pode ser consumida como cabeçalho: 8 linhas ingeridas, "
               "_source_row de 1 a 8. AMBÍGUO: nomes das colunas (Produto/Qtd/Preco do XML da tabela, Column1.., col_1.. "
               "ou valores da linha 1) e o campo source (excel_table vs detecção) — não afirmados.", {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "blocks": [{"sheet": "Dados", "nth": 0, "row_count": 8,
                    "delta": {"row_count": 8,
                              "sql": [{"query": "SELECT count(*), min(_source_row), max(_source_row) FROM {table}",
                                       "equals": [["8", "1", "8"]]}]}}]})


# ------------------------------------------------------------ h12 durations / times / ms datetimes
def h12():
    name = "h12_times_durations.xlsx"
    wb = new_xlsxwriter(FIX / name)
    ws = wb.add_worksheet("Tempos")
    dur = wb.add_format({"num_format": "[h]:mm"})
    tm = wb.add_format({"num_format": "hh:mm"})
    ts = wb.add_format({"num_format": "yyyy-mm-dd hh:mm:ss.000"})
    ws.write_row(0, 0, ["id", "duracao", "hora", "momento"])
    data = [(1, 36.5, 9.5, dt.datetime(2026, 5, 1, 10, 15, 30)),
            (2, 49.25, 18.75, dt.datetime(2026, 5, 1, 10, 15, 30, 250000)),
            (3, 100.0, 0.0, dt.datetime(2026, 5, 2, 23, 59, 59))]
    for i, (id_, d, t, m) in enumerate(data, start=1):
        ws.write_number(i, 0, id_)
        ws.write_number(i, 1, d / 24, dur)
        ws.write_number(i, 2, t / 24, tm)
        ws.write_datetime(i, 3, m, ts)
    ws.set_column(0, 3, 24)
    wb.close()
    spec(name, "Colunas de tempo: 'duracao' (formato [h]:mm, ex.: 36:30 = 1,5208 dias), 'hora' (hh:mm, só horário) e "
               "'momento' (datetime com formato de milissegundos). Afirmado: 'momento' é TIMESTAMP e a linha 2 vale "
               "2026-05-01 10:15:30 (segundos exatos). AMBÍGUO (não afirmado): tipo/valor de 'duracao' (> 24h: DOUBLE em "
               "dias, STRING '36:30', ou intervalo), tipo/valor de 'hora' (TIMESTAMP 1899-12-30, STRING ou DOUBLE) e o "
               "valor com .250 s da linha 3.", {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "blocks": [{"sheet": "Tempos", "nth": 0, "range": "A1:D4", "header_row": 1, "row_count": 3,
                    "columns_subset": True,
                    "columns": [{"name": "id", "type": "BIGINT"}, {"name": "duracao"}, {"name": "hora"},
                                {"name": "momento", "type": "TIMESTAMP"}],
                    "delta": {"row_count": 3, "types": {"momento": "TIMESTAMP"},
                              "sql": [{"query": "SELECT date_format(momento, 'yyyy-MM-dd HH:mm:ss') FROM {table} WHERE _source_row = 2",
                                       "equals": [["2026-05-01 10:15:30"]]},
                                      {"query": "SELECT date_format(momento, 'yyyy-MM-dd HH:mm:ss') FROM {table} WHERE _source_row = 4",
                                       "equals": [["2026-05-02 23:59:59"]]}]}}]})


# ------------------------------------------------------------ h13 wrong extension
def h13():
    def write_xls(path: Path) -> None:
        wb = xlwt.Workbook(encoding="utf-8")
        ws = wb.add_sheet("Dados")
        for c, h in enumerate(["ID", "Nome", "Valor"]):
            ws.write(0, c, h)
        for i, (n, v) in enumerate([("José", 10.5), ("Ana", 20.25), ("Zé", 30.0), ("Bia", 40.75), ("Caio", 50.0)], start=1):
            ws.write(i, 0, i)
            ws.write(i, 1, n)
            ws.write(i, 2, v)
        wb.save(str(path))

    def write_xlsx(path: Path) -> None:
        wb = new_openpyxl()
        ws = wb.active
        ws.title = "Dados"
        ws.append(["ID", "Nome", "Valor"])
        for i, (n, v) in enumerate([("José", 10.5), ("Ana", 20.25), ("Zé", 30.0), ("Bia", 40.75), ("Caio", 50.0)], start=1):
            ws.append([i, n, v])
        wb.save(path)

    ok_block = {"sheet": "Dados", "nth": 0, "row_count": 5,
                "columns": [{"name": "id", "type": "BIGINT"}, {"name": "nome", "type": "STRING"},
                            {"name": "valor", "type": "DOUBLE"}],
                "delta": {"row_count": 5,
                          "values": [{"source_row": 2, "column": "nome", "equals": "José"},
                                     {"source_row": 3, "column": "valor", "equals": "20.25"},
                                     {"source_row": 6, "column": "nome", "equals": "Caio"}]}}

    def alts(fmt_hint: str) -> dict:
        return {"alternatives": [
            {"file_status": "ok|warning", "convertible": True, "block_count": 1, "blocks": [ok_block]},
            {"file_status": "error", "convertible": False,
             "file_issues": [{"code": "UNSUPPORTED_FORMAT|FILE_CORRUPT", "severity": "error"}]}]}

    name = "h13a_xls_content_named_xlsx.xlsx"
    write_xls(FIX / name)
    EXPECT_FAIL_OPEN.add(name)
    spec(name, "Arquivo .xls (BIFF8, xlwt) salvo com extensão .xlsx. AMBÍGUO: o conversor pode detectar o formato pelo "
               "conteúdo (então deve converter corretamente 5 linhas) OU recusar com erro claro "
               "(UNSUPPORTED_FORMAT|FILE_CORRUPT). Qualquer uma é aceita (alternatives); o que não é aceito é um "
               "resultado 'ok' com dados errados/vazios, ou erro sem issue explicativa. Delta não afirmado no ramo de erro.",
         alts("xls"))

    name = "h13b_xlsx_content_named_xls.xls"
    write_xlsx(FIX / name)
    EXPECT_FAIL_OPEN.add(name)
    spec(name, "Arquivo .xlsx (OOXML/zip) salvo com extensão .xls. Mesmo critério de h13a: converter corretamente pelo "
               "conteúdo OU erro claro (UNSUPPORTED_FORMAT|FILE_CORRUPT).", alts("xlsx"))


# ------------------------------------------------------------ h14 accented file name
def h14():
    name = unicodedata.normalize("NFC", "h14_Relatório Final (v2) – março.xlsx")
    wb = new_openpyxl()
    ws = wb.active
    ws.title = "Dados"
    ws.append(["ID", "Nome"])
    for i, n in enumerate(["Ana", "João", "Célia"], start=1):
        ws.append([i, n])
    wb.save(FIX / name)
    spec(name, "Nome do arquivo com acentos, espaços, parênteses e travessão (–): a coluna de linhagem _source_file deve "
               "ser exatamente o nome original, sem normalização/escape. AMBÍGUO: se o prefixo 'h14_' é mantido por "
               "quem faz o upload — o nome comparado é o mesmo do arquivo enviado.", {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "blocks": [{"sheet": "Dados", "nth": 0, "row_count": 3,
                    "delta": {"row_count": 3,
                              "values": [{"source_row": 3, "column": "nome", "equals": "João"}],
                              "sql": [{"query": "SELECT DISTINCT _source_file FROM {table}", "equals": [[name]]},
                                      {"query": "SELECT DISTINCT _source_sheet FROM {table}", "equals": [["Dados"]]}]}}]})


# ------------------------------------------------------------ h15 large numbers / precision
def h15():
    name = "h15_large_numbers.xlsx"
    wb = new_xlsxwriter(FIX / name)
    ws = wb.add_worksheet("Precisao")
    text = wb.add_format({"num_format": "@"})
    cur = wb.add_format({"num_format": '"R$" #,##0.00'})
    ws.write_row(0, 0, ["id_num", "id_txt", "valor", "ajuste"])
    id_nums = [123456789012345, 123456789012346, 999999999999999, 100000000000000, 1, 42]
    id_txts = ["9007199254740993", "9007199254740995", "9007199254740997", "1234567890123456", "1000000000000001",
               "9007199254740999"]
    for i in range(6):
        r = i + 1
        ws.write_number(r, 0, id_nums[i])
        ws.write_string(r, 1, id_txts[i], text)
    # valor: 0.1+0.2 as formula with cached double, as plain double, and normal values (currency format)
    ws.write_formula(1, 2, "=0.1+0.2", cur, 0.30000000000000004)
    ws.write_number(2, 2, 0.30000000000000004, cur)
    ws.write_number(3, 2, 1234.5, cur)
    ws.write_number(4, 2, 0.1, cur)
    ws.write_number(5, 2, 0.2, cur)
    ws.write_number(6, 2, 99.99, cur)
    for i, v in enumerate([-0.0, 1.5, 2.5, 0.0, -1.5, 3.0]):
        ws.write_number(i + 1, 3, v)
    wb.close()
    spec(name, "Precisão: 'id_num' com inteiros numéricos de 15 dígitos (123456789012345, ...) deve ficar BIGINT e exato "
               "(sem 1.23456789012345E14 nem perda); 'id_txt' guarda ids de 16 dígitos como TEXTO "
               "('9007199254740993' > 2^53) e o valor deve permanecer exatamente '9007199254740993' (nunca "
               "9007199254740992 por passar por double); 'valor' (formato moeda; 0,1+0,2 como fórmula e como número) -> "
               "DECIMAL(38,10) com 0.3 na linha 2 (sem 0.30000000000000004). AMBÍGUO (não afirmado): tipo de 'id_txt' "
               "(STRING ou BIGINT, desde que exato), zero negativo em 'ajuste' (-0.0 vs 0) e se aparece "
               "FORMULAS_CACHED.", {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "blocks": [{"sheet": "Precisao", "nth": 0, "range": "A1:D7", "header_row": 1, "row_count": 6,
                    "columns": [{"name": "id_num", "type": "BIGINT"}, {"name": "id_txt"}, {"name": "valor", "type": DEC},
                                {"name": "ajuste"}],
                    "delta": {"row_count": 6, "types": {"id_num": "BIGINT", "valor": DEC},
                              "values": [{"source_row": 2, "column": "id_num", "equals": "123456789012345"},
                                         {"source_row": 3, "column": "id_num", "equals": "123456789012346"},
                                         {"source_row": 4, "column": "id_num", "equals": "999999999999999"},
                                         {"source_row": 2, "column": "id_txt", "equals": "9007199254740993"},
                                         {"source_row": 3, "column": "id_txt", "equals": "9007199254740995"},
                                         {"source_row": 7, "column": "id_txt", "equals": "9007199254740999"},
                                         {"source_row": 2, "column": "valor", "equals": "0.3"},
                                         {"source_row": 3, "column": "valor", "equals": "0.3"},
                                         {"source_row": 4, "column": "valor", "equals": "1234.5"}],
                              "sql": [{"query": "SELECT CAST(id_txt AS STRING) FROM {table} WHERE _source_row = 2",
                                       "equals": [["9007199254740993"]]},
                                      {"query": "SELECT sum(id_num) FROM {table}", "equals": [[str(sum(id_nums))]]}]}}]})


# ------------------------------------------------------------ h16 horizontal merged cells inside data
def h16():
    name = "h16_merged_horizontal.xlsx"
    wb = new_xlsxwriter(FIX / name)
    ws = wb.add_worksheet("Dados")
    ws.write_row(0, 0, ["ID", "Região", "Cidade", "UF", "Valor"])
    regs = [("Sul", "Curitiba", "PR"), ("Sul", "Porto Alegre", "RS"), ("Norte", "Manaus", "AM"),
            ("Leste", "Salvador", "BA"), None, ("Oeste", "Cuiabá", "MT"), ("Sul", "Florianópolis", "SC"),
            ("Norte", "Belém", "PA"), ("Leste", "Recife", "PE")]
    for i, rg in enumerate(regs, start=1):
        ws.write_number(i, 0, i)
        if rg is None:
            ws.merge_range(i, 1, i, 3, "Sem informação (B:D mesclado)")  # Excel row 6
        else:
            ws.write_string(i, 1, rg[0])
            ws.write_string(i, 2, rg[1])
            ws.write_string(i, 3, rg[2])
        ws.write_number(i, 4, i * 100)
    wb.close()
    spec(name, "Tabela A1:E10 em que a linha 6 tem as colunas B:D mescladas horizontalmente com um único texto "
               "('Sem informação (B:D mesclado)'). Afirmado apenas: o aviso MERGED_CELLS é emitido e o arquivo é "
               "convertível. AMBÍGUO (não afirmado): se o valor é replicado nas 3 colunas, só na 1ª (demais NULL) ou "
               "se a linha é descartada; contagem de linhas e tipos.", {
        "format": "xlsx", "block_count_min": 1, "convertible": True,
        "file_issues": [{"code": "MERGED_CELLS", "severity": "warning"}],
        "forbidden_issues": ["CORRUPT"],
        "blocks": [{"sheet": "Dados", "nth": 0, "header_row": 1,
                    "issues": [{"code": "MERGED_CELLS", "severity": "warning"}]}]})


def verify() -> None:
    print("\nverification:")
    for p in sorted(FIX.iterdir()):
        status = ""
        try:
            if p.suffix == ".xlsx":
                wb = openpyxl.load_workbook(p)
                status = "openpyxl OK " + ", ".join(f"{ws.title!r}:{ws.max_row}x{ws.max_column}" for ws in wb.worksheets)
            elif p.suffix == ".xls":
                wb = xlrd.open_workbook(p)
                status = "xlrd OK " + ", ".join(f"{s.name!r}:{s.nrows}x{s.ncols}" for s in wb.sheets())
            else:
                raw = p.read_bytes()
                raw.decode("utf-8-sig" if raw.startswith(b"\xef\xbb\xbf") else "cp1252")
                status = f"text OK ({len(raw)} bytes)"
        except Exception as e:  # noqa: BLE001
            status = f"open FAILED ({type(e).__name__}) " + ("[EXPECTED: wrong extension]" if p.name in EXPECT_FAIL_OPEN else "[UNEXPECTED]")
        print(f"  {p.name:55s} {status}")
    # wrong-extension files must open with the OTHER reader
    xlrd.open_workbook(FIX / "h13a_xls_content_named_xlsx.xlsx")
    openpyxl.load_workbook(io.BytesIO((FIX / "h13b_xlsx_content_named_xls.xls").read_bytes()))
    print("  h13 cross-check OK (h13a opens with xlrd, h13b opens with openpyxl)")
    # h05 dimension sanity
    for n, ref in [("h05a_dimension_huge.xlsx", b"A1:Z100000"), ("h05b_dimension_a1_only.xlsx", b'"A1"')]:
        with zipfile.ZipFile(FIX / n) as z:
            assert ref in z.read("xl/worksheets/sheet1.xml"), n
    print("  h05 dimension patches present")


def main() -> None:
    for d in (FIX, EXP):
        if d.exists():
            shutil.rmtree(d)
        d.mkdir(parents=True)
    for fn in [h01, h02, h03, h04, h05, h06, h07, h08, h09, h10, h11, h12, h13, h14, h15, h16]:
        fn()
    for s in SPECS:
        stem = Path(s["fixture"]).stem
        (EXP / f"{stem}.yaml").write_text(yaml.safe_dump(s, allow_unicode=True, sort_keys=False, width=140), encoding="utf-8")
    print(f"{len(SPECS)} holdout fixtures in {FIX}")
    for s in SPECS:
        print("  -", s["fixture"])
    verify()


if __name__ == "__main__":
    main()
