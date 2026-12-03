"""Generate the QA Excel fixture corpus (qa/fixtures/) and expected-result specs (qa/expected/).

Usage: qa/.venv/bin/python qa/make_fixtures.py
Reproducible: deterministic data (no randomness without seed), regenerates everything on each run.
Spec format: qa/SPEC_FORMAT.md.
"""
from __future__ import annotations

import csv
import datetime as dt
import io
import random
import shutil
import struct
import zipfile
import zlib
from pathlib import Path

import msoffcrypto
from msoffcrypto.format.ooxml import OOXMLFile
import openpyxl
import xlsxwriter
import xlwt
import yaml

ROOT = Path(__file__).resolve().parent
FIX = ROOT / "fixtures"
EXP = ROOT / "expected"
TMP = ROOT / "results" / "_tmp"

DEC = "DECIMAL(38,10)"
CURRENCY_FMT = '"R$" #,##0.00'
SPECS: list[dict] = []


def spec(fixture: str, description: str, catalog: list[int], expect: dict, password: str | None = None) -> None:
    SPECS.append({"fixture": fixture, "description": description, "catalog": catalog,
                  "password": password, "expect": expect})


def tiny_png() -> bytes:
    def chunk(t: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + t + data + struct.pack(">I", zlib.crc32(t + data) & 0xFFFFFFFF)
    raw = b"\x00\xff\x00\x00" * 1  # 1x1 RGB red
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


def zip_patch(path: Path, add: dict[str, bytes], replace: dict[str, callable] | None = None) -> None:
    """Rewrite an xlsx zip adding parts and transforming existing ones (name -> fn(bytes)->bytes)."""
    replace = replace or {}
    tmp = path.with_suffix(path.suffix + ".tmp")
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename in replace:
                data = replace[item.filename](data)
            zout.writestr(item.filename, data)
        for name, data in add.items():
            zout.writestr(name, data)
    tmp.replace(path)


def add_ct_override(part: str, ctype: str):
    def fn(data: bytes) -> bytes:
        return data.replace(b"</Types>", f'<Override PartName="{part}" ContentType="{ctype}"/></Types>'.encode())
    return fn


def chain(*fns):
    def fn(data: bytes) -> bytes:
        for f in fns:
            data = f(data)
        return data
    return fn


# ---------------------------------------------------------------- 01 clean single table
def f01():
    name = "01_clean_single.xlsx"
    wb = xlsxwriter.Workbook(FIX / name)
    ws = wb.add_worksheet("Vendas")
    bold = wb.add_format({"bold": True})
    dfmt = wb.add_format({"num_format": "dd/mm/yyyy"})
    cfmt = wb.add_format({"num_format": CURRENCY_FMT})
    ws.write_row(0, 0, ["ID", "Cliente", "Data Venda", "Quantidade", "Valor"], bold)
    for i in range(1, 11):
        ws.write_number(i, 0, i)
        ws.write_string(i, 1, f"Cliente {i:02d}" if i != 3 else "José da Silva")
        ws.write_datetime(i, 2, dt.datetime(2026, 1, i * 2), dfmt)
        ws.write_number(i, 3, i * 3)
        ws.write_number(i, 4, round(i * 123.45, 2), cfmt)
    wb.close()
    spec(name, "Tabela única limpa, cabeçalho na linha 1, datas e moeda formatadas.", [1, 16, 17], {
        "format": "xlsx", "file_status": "ok", "sheet_count": 1, "block_count": 1, "convertible": True,
        "forbidden_issues": ["ERROR", "CORRUPT", "MERGED", "FORMULA"],
        "blocks": [{"sheet": "Vendas", "nth": 0, "range": "A1:E11", "header_row": 1, "header_rows": 1,
                    "row_count": 10, "status": "ok",
                    "columns": [{"name": "id", "type": "BIGINT"}, {"name": "cliente", "type": "STRING"},
                                {"name": "data_venda", "type": "DATE"}, {"name": "quantidade", "type": "BIGINT"},
                                {"name": "valor", "type": DEC}],
                    "delta": {"row_count": 10, "result_status": "converted",
                              "types": {"id": "BIGINT", "data_venda": "DATE", "valor": DEC},
                              "values": [{"source_row": 2, "column": "valor", "equals": "123.45"},
                                         {"source_row": 2, "column": "data_venda", "equals": "2026-01-02"},
                                         {"source_row": 4, "column": "cliente", "equals": "José da Silva"},
                                         {"source_row": 11, "column": "valor", "equals": "1234.5"},
                                         {"source_row": 11, "column": "data_venda", "equals": "2026-01-20"}],
                              "sql": [{"query": "SELECT sum(quantidade), min(_source_row), max(_source_row) FROM {table}",
                                       "equals": [["165", "2", "11"]]}]}}]})


# ---------------------------------------------------------------- 02 multi-tab + hidden sheets
def f02():
    name = "02_multi_tab_hidden.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Clientes"
    ws.append(["Código", "Nome", "Cidade"])
    for i, (n, c) in enumerate([("Ana", "São Paulo"), ("Bruno", "Curitiba"), ("Célia", "Recife"),
                                ("Davi", "Belém"), ("Érica", "Goiânia")], start=1):
        ws.append([i, n, c])
    ws = wb.create_sheet("Produtos")
    ws.append(["SKU", "Descrição", "Preço"])
    for r in [("P-001", "Caneta", 2.5), ("P-002", "Caderno", 15.9), ("P-003", "Mochila", 129.0), ("P-004", "Régua", 4.75)]:
        ws.append(list(r))
    ws = wb.create_sheet("Pedidos")
    ws.append(["Pedido", "SKU", "Qtd"])
    for i in range(1, 9):
        ws.append([1000 + i, f"P-00{(i % 4) + 1}", i * 2])
    ws = wb.create_sheet("Oculta")
    ws.append(["Chave", "Valor"])
    for i in range(3):
        ws.append([f"k{i}", i])
    ws.sheet_state = "hidden"
    ws = wb.create_sheet("MuitoOculta")
    ws.append(["Segredo", "Valor"])
    ws.append(["x", 1])
    ws.sheet_state = "veryHidden"
    wb.save(FIX / name)
    spec(name, "Cinco abas: três visíveis, uma oculta e uma 'veryHidden'.", [1, 14], {
        "format": "xlsx", "sheet_count": 5, "hidden_sheets": ["Oculta", "MuitoOculta"], "block_count": 5,
        "convertible": True,
        "file_issues": [{"code": "HIDDEN", "severity": "info"}],
        "blocks": [
            {"sheet": "Clientes", "nth": 0, "range": "A1:C6", "row_count": 5,
             "columns": [{"name": "codigo", "type": "BIGINT"}, {"name": "nome", "type": "STRING"}, {"name": "cidade", "type": "STRING"}],
             "delta": {"row_count": 5, "values": [{"source_row": 4, "column": "cidade", "equals": "Recife"},
                                                  {"source_row": 6, "column": "nome", "equals": "Érica"}]}},
            {"sheet": "Produtos", "nth": 0, "range": "A1:C5", "row_count": 4,
             "columns": [{"name": "sku", "type": "STRING"}, {"name": "descricao", "type": "STRING"}, {"name": "preco"}],
             "delta": {"row_count": 4, "values": [{"source_row": 3, "column": "preco", "equals": "15.9"}]}},
            {"sheet": "Pedidos", "nth": 0, "range": "A1:C9", "row_count": 8, "delta": {"row_count": 8}},
            {"sheet": "Oculta", "nth": 0, "row_count": 3, "delta": {"row_count": 3}},
            {"sheet": "MuitoOculta", "nth": 0, "row_count": 1},
        ]})


# ---------------------------------------------------------------- 03 islands + Excel Tables
def f03():
    name = "03_islands_and_tables.xlsx"
    wb = xlsxwriter.Workbook(FIX / name)
    ws = wb.add_worksheet("Resumo")
    ws.write_row(0, 0, ["Mês", "Receita", "Despesa"])
    for i, m in enumerate(["Jan", "Fev", "Mar", "Abr", "Mai"], start=1):
        ws.write_row(i, 0, [m, 1000 * i, 600 * i])
    ws.write_row(0, 4, ["Indicador", "Valor", "Unidade"])
    ws.write_row(1, 4, ["Margem", 40, "%"])
    ws.write_row(2, 4, ["Clientes", 312, "un"])
    ws.write_row(3, 4, ["Ticket", 87.5, "R$"])
    ws.write_row(9, 0, ["Observação", "Responsável"])
    ws.write_row(10, 0, ["Revisar março", "Ana"])
    ws.write_row(11, 0, ["Fechar abril", "Bruno"])
    ws.write_row(12, 0, ["Auditar maio", "Célia"])
    ws2 = wb.add_worksheet("Tabelas")
    ws2.add_table("B2:D7", {"name": "tbl_vendas", "columns": [{"header": "Produto"}, {"header": "Unidades"}, {"header": "Receita"}],
                            "data": [["A", 10, 100.0], ["B", 20, 250.0], ["C", 5, 75.5], ["D", 8, 96.0], ["E", 1, 12.0]]})
    ws2.add_table("G2:H6", {"name": "tbl_metas", "total_row": True,
                            "columns": [{"header": "Vendedor", "total_string": "Total"},
                                        {"header": "Meta", "total_function": "sum", "total_value": 600}],
                            "data": [["Ana", 100], ["Bruno", 200], ["Célia", 300]]})
    wb.close()
    spec(name, "Três ilhas de dados numa aba e duas Excel Tables (ListObjects), uma com linha de total.", [2, 19], {
        "format": "xlsx", "block_count": 5, "convertible": True,
        "blocks": [
            {"sheet": "Resumo", "range": "A1:C6", "nth": 0, "source": "detected_island", "row_count": 5,
             "columns": [{"name": "mes", "type": "STRING"}, {"name": "receita", "type": "BIGINT"}, {"name": "despesa", "type": "BIGINT"}],
             "delta": {"row_count": 5, "values": [{"source_row": 6, "column": "receita", "equals": "5000"}]}},
            {"sheet": "Resumo", "range": "E1:G4", "nth": 1, "source": "detected_island", "row_count": 3,
             "columns": [{"name": "indicador"}, {"name": "valor"}, {"name": "unidade", "type": "STRING"}],
             "delta": {"row_count": 3, "values": [{"source_row": 4, "column": "valor", "equals": "87.5"}]}},
            {"sheet": "Resumo", "range": "A10:B13", "nth": 2, "source": "detected_island", "row_count": 3, "header_row": 10,
             "columns": [{"name": "observacao"}, {"name": "responsavel"}],
             "delta": {"row_count": 3, "values": [{"source_row": 13, "column": "responsavel", "equals": "Célia"}]}},
            {"sheet": "Tabelas", "range": "B2:D7", "nth": 0, "source": "excel_table", "header_row": 2, "row_count": 5,
             "columns": [{"name": "produto"}, {"name": "unidades", "type": "BIGINT"}, {"name": "receita"}],
             "delta": {"row_count": 5, "sql": [{"query": "SELECT sum(unidades) FROM {table}", "equals": [["44"]]}]}},
            {"sheet": "Tabelas", "nth": 1, "source": "excel_table", "header_row": 2, "row_count": 3, "excluded_rows_contains_or_absent": [6],
             "delta": {"row_count": 3, "sql": [{"query": "SELECT sum(meta) FROM {table}", "equals": [["600"]]}]}},
        ]})


# ---------------------------------------------------------------- 04 header on row 5
def f04():
    name = "04_header_row5.xlsx"
    wb = xlsxwriter.Workbook(FIX / name)
    ws = wb.add_worksheet("Relatório")
    title = wb.add_format({"bold": True, "font_size": 14})
    ws.merge_range("A1:D1", "Relatório de Vendas - Março 2026", title)
    ws.write("A2", "Gerado em 02/04/2026 pelo sistema ERP")
    ws.write("A3", "Valores em R$; dados sujeitos a revisão")
    ws.write_row(4, 0, ["Filial", "Data", "Produto", "Valor"], wb.add_format({"bold": True}))
    dfmt = wb.add_format({"num_format": "dd/mm/yyyy"})
    for i in range(20):
        r = 5 + i
        ws.write(r, 0, ["SP", "RJ", "MG", "RS"][i % 4])
        ws.write_datetime(r, 1, dt.datetime(2026, 3, 1 + i), dfmt)
        ws.write(r, 2, f"Produto {i + 1}")
        ws.write_number(r, 3, 100 + i * 10)
    wb.close()
    spec(name, "Título mesclado, notas acima e cabeçalho real na linha 5.", [3, 4], {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "blocks": [{"sheet": "Relatório", "nth": 0, "range": "A5:D25", "header_row": 5, "header_rows": 1, "row_count": 20,
                    "issues": [{"code": "HEADER"}],
                    "columns": [{"name": "filial", "type": "STRING"}, {"name": "data", "type": "DATE"},
                                {"name": "produto", "type": "STRING"}, {"name": "valor", "type": "BIGINT"}],
                    "delta": {"row_count": 20,
                              "values": [{"source_row": 6, "column": "data", "equals": "2026-03-01"},
                                         {"source_row": 25, "column": "valor", "equals": "290"}]}}]})


# ---------------------------------------------------------------- 05 two-row merged header
def f05():
    name = "05_multirow_merged_header.xlsx"
    wb = xlsxwriter.Workbook(FIX / name)
    ws = wb.add_worksheet("Consolidado")
    h = wb.add_format({"bold": True, "align": "center"})
    ws.merge_range("A1:A2", "Região", h)
    ws.merge_range("B1:C1", "Vendas", h)
    ws.merge_range("D1:E1", "Custos", h)
    ws.write_row(1, 1, ["Q1", "Q2", "Q1", "Q2"], h)
    for i, reg in enumerate(["Norte", "Nordeste", "Centro-Oeste", "Sudeste", "Sul", "Exterior"]):
        ws.write_row(2 + i, 0, [reg, 100 + i, 110 + i, 50 + i, 55 + i])
    wb.close()
    spec(name, "Cabeçalho em duas linhas com células mescladas (Vendas/Custos × Q1/Q2).", [4], {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "blocks": [{"sheet": "Consolidado", "nth": 0, "range": "A1:E8", "header_row": 1, "header_rows": 2, "row_count": 6,
                    "issues": [{"code": "HEADER|MERGED"}],
                    "columns": [{"name": "regiao", "type": "STRING"}, {"name": "vendas_q1", "type": "BIGINT"},
                                {"name": "vendas_q2", "type": "BIGINT"}, {"name": "custos_q1", "type": "BIGINT"},
                                {"name": "custos_q2", "type": "BIGINT"}],
                    "delta": {"row_count": 6, "values": [{"source_row": 3, "column": "regiao", "equals": "Norte"},
                                                         {"source_row": 8, "column": "custos_q2", "equals": "60"}],
                              "comments": {"vendas_q1": "Vendas"}}}]})


# ---------------------------------------------------------------- 06 merged cells in data
def f06():
    name = "06_merged_data.xlsx"
    wb = xlsxwriter.Workbook(FIX / name)
    ws = wb.add_worksheet("Vendedores")
    ws.write_row(0, 0, ["Região", "Vendedor", "Mês", "Valor"])
    ws.merge_range("A2:A4", "Sul")
    ws.merge_range("A5:A7", "Norte")
    ws.write("A8", "Centro-Oeste")
    vend = ["Ana", "Bia", "Caio", "Duda", "Edu", "Fábio", "Gil"]
    for i in range(7):
        ws.write_row(1 + i, 1, [vend[i], "Jan", 1000 + i * 100])
    wb.close()
    spec(name, "Coluna Região com células mescladas verticalmente (deve ser preenchida para baixo).", [5], {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "blocks": [{"sheet": "Vendedores", "nth": 0, "range": "A1:D8", "row_count": 7, "status": "warning",
                    "issues": [{"code": "MERGED", "severity": "warning"}],
                    "delta": {"row_count": 7, "result_status": "converted_with_warnings",
                              "values": [{"source_row": 3, "column": "regiao", "equals": "Sul"},
                                         {"source_row": 4, "column": "regiao", "equals": "Sul"},
                                         {"source_row": 7, "column": "regiao", "equals": "Norte"},
                                         {"source_row": 8, "column": "regiao", "equals": "Centro-Oeste"}],
                              "sql": [{"query": "SELECT count(*) FROM {table} WHERE regiao IS NULL", "equals": [["0"]]}]}}]})


# ---------------------------------------------------------------- 07 formulas with cached values
def f07():
    name = "07_formulas_cached.xlsx"
    wb = xlsxwriter.Workbook(FIX / name)
    ws = wb.add_worksheet("Calculo")
    ws.write_row(0, 0, ["Preço", "Qtd", "Total", "Desconto"])
    for i in range(10):
        r = i + 1
        price, qty = 10 + i, i + 1
        total = price * qty
        ws.write_number(r, 0, price)
        ws.write_number(r, 1, qty)
        cached = 999 if r == 4 else total  # row 5: stale cached value on purpose
        ws.write_formula(r, 2, f"=A{r + 1}*B{r + 1}", None, cached)
        ws.write_formula(r, 3, f"=IF(C{r + 1}>100,C{r + 1}*0.1,0)", None, round(cached * 0.1, 2) if cached > 100 else 0)
    wb.close()
    spec(name, "Fórmulas com valor em cache; a linha 5 tem cache 'desatualizado' (999) que deve ser usado sem recálculo.", [6], {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "file_issues": [{"code": "FORMULA", "severity": "info"}],
        "forbidden_issues": ["NO_CACHED|NOT_CACHED|MISSING_CACHE"],
        "blocks": [{"sheet": "Calculo", "nth": 0, "range": "A1:D11", "row_count": 10,
                    "columns": [{"name": "preco"}, {"name": "qtd", "type": "BIGINT"}, {"name": "total"}, {"name": "desconto"}],
                    "delta": {"row_count": 10,
                              "values": [{"source_row": 2, "column": "total", "equals": "10"},
                                         {"source_row": 5, "column": "total", "equals": "999"},
                                         {"source_row": 5, "column": "desconto", "equals": "99.9"},
                                         {"source_row": 11, "column": "total", "equals": "190"}],
                              "sql": [{"query": "SELECT count(*) FROM {table} WHERE total IS NULL", "equals": [["0"]]}]}}]})


# ---------------------------------------------------------------- 08 formulas without cached values
def f08():
    name = "08_formulas_no_cache.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Gerado"
    ws.append(["Preço", "Qtd", "Total"])
    for i in range(10):
        r = i + 2
        ws.append([10 + i, i + 1, f"=A{r}*B{r}"])
    wb.save(FIX / name)
    spec(name, "Arquivo gerado por sistema (openpyxl): fórmulas sem valor em cache. Deve virar erro na coluna, sem recálculo.", [7], {
        "format": "xlsx", "block_count": 1,
        "blocks": [{"sheet": "Gerado", "nth": 0, "range": "A1:C11", "row_count": 10, "status": "error",
                    "issues": [{"code": "FORMULA.*(CACHE|VALUE)", "severity": "error", "column": "total", "affected_count": 10}],
                    "columns": [{"name": "preco"}, {"name": "qtd", "type": "BIGINT"}, {"name": "total"}]}]})


# ---------------------------------------------------------------- 09 formula errors
def f09():
    name = "09_formula_errors.xlsx"
    wb = xlsxwriter.Workbook(FIX / name)
    ws = wb.add_worksheet("Margens")
    ws.write_row(0, 0, ["Receita", "Custo", "Margem", "Obs"])
    errs = {2: "#DIV/0!", 4: "#N/A", 6: "#REF!"}
    for i in range(10):
        r = i + 1
        rec = 0 if i == 2 else 1000 + i * 100
        cost = 600 + i * 50
        ws.write_number(r, 0, rec)
        ws.write_number(r, 1, cost)
        val = errs.get(i, round((rec - cost) / rec, 4) if rec else "#DIV/0!")
        formula = f"=(A{r + 1}-B{r + 1})/A{r + 1}" if i != 6 else "=#REF!/A7"
        if i == 4:
            formula = "=VLOOKUP(\"x\",Z1:Z2,1,FALSE)"
        ws.write_formula(r, 2, formula, None, val)
        ws.write_string(r, 3, "#N/A" if i == 8 else "ok")  # literal text that only looks like an error
    wb.close()
    spec(name, "Coluna Margem com #DIV/0!, #N/A e #REF! (cache tipo erro) e um texto literal '#N/A' na coluna Obs.", [8], {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "blocks": [{"sheet": "Margens", "nth": 0, "range": "A1:D11", "row_count": 10, "status": "warning",
                    "issues": [{"code": "FORMULA_ERROR|CELL_ERROR|ERROR_VALUE|ERROR", "severity": "warning",
                                "column": "margem", "affected_count": 3}],
                    "delta": {"row_count": 10, "result_status": "converted_with_warnings",
                              "values": [{"source_row": 4, "column": "margem", "is_null": True},
                                         {"source_row": 6, "column": "margem", "is_null": True},
                                         {"source_row": 8, "column": "margem", "is_null": True},
                                         {"source_row": 2, "column": "margem", "equals": "0.4"},
                                         {"source_row": 10, "column": "obs", "equals": "#N/A"}],
                              "sql": [{"query": "SELECT count(*) FROM {table} WHERE margem IS NULL", "equals": [["3"]]}]}}]})


# ---------------------------------------------------------------- 10 macros (.xlsm)
def f10():
    name = "10_macros.xlsm"
    TMP.mkdir(parents=True, exist_ok=True)
    vba = TMP / "vbaProject.bin"
    vba.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"QA-DUMMY-VBA-PROJECT" * 20)
    wb = xlsxwriter.Workbook(FIX / name)
    ws = wb.add_worksheet("Dados")
    ws.write_row(0, 0, ["Lote", "Peso (kg)", "Aprovado"])
    for i in range(5):
        ws.write_row(1 + i, 0, [f"L{i + 1}", 10.5 + i, i % 2 == 0])
    wb.add_vba_project(str(vba))
    wb.close()
    spec(name, "Pasta .xlsm com vbaProject.bin: não executa macros, converte valores salvos e avisa.", [9], {
        "format": "xlsm", "block_count": 1, "convertible": True,
        "file_issues": [{"code": "VBA|MACRO", "severity": "warning"}],
        "blocks": [{"sheet": "Dados", "nth": 0, "row_count": 5,
                    "columns": [{"name": "lote", "type": "STRING"}, {"name": "peso_kg"}, {"name": "aprovado", "type": "BOOLEAN"}],
                    "delta": {"row_count": 5, "values": [{"source_row": 2, "column": "aprovado", "equals": "true"},
                                                         {"source_row": 3, "column": "aprovado", "equals": "false"}]}}]})


# ---------------------------------------------------------------- 11 external links
def f11():
    name = "11_external_links.xlsx"
    wb = xlsxwriter.Workbook(FIX / name)
    ws = wb.add_worksheet("Orcamento")
    ws.write_row(0, 0, ["Item", "Orçado", "Realizado"])
    vals = [1500, 2300, 800, 4100]
    for i, v in enumerate(vals):
        ws.write(1 + i, 0, f"Conta {i + 1}")
        ws.write_formula(1 + i, 1, f"=[1]Plan1!B{2 + i}", None, v)
        ws.write_number(1 + i, 2, v - 100)
    wb.close()
    ext = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
           '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
           'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
           '<externalBook r:id="rId1"><sheetNames><sheetName val="Plan1"/></sheetNames>'
           '<sheetDataSet><sheetData sheetId="0">'
           + "".join(f'<row r="{2 + i}"><cell r="B{2 + i}"><v>{v}</v></cell></row>' for i, v in enumerate(vals))
           + '</sheetData></sheetDataSet></externalBook></externalLink>').encode()
    ext_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" '
                'Target="file:///C:/Financeiro/Orcamento_2026.xlsx" TargetMode="External"/></Relationships>').encode()
    zip_patch(FIX / name, {"xl/externalLinks/externalLink1.xml": ext, "xl/externalLinks/_rels/externalLink1.xml.rels": ext_rels}, {
        "[Content_Types].xml": add_ct_override("/xl/externalLinks/externalLink1.xml",
                                               "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"),
        "xl/_rels/workbook.xml.rels": lambda d: d.replace(b"</Relationships>",
            b'<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" '
            b'Target="externalLinks/externalLink1.xml"/></Relationships>'),
        "xl/workbook.xml": lambda d: d.replace(b"</sheets>", b'</sheets><externalReferences><externalReference r:id="rId99"/></externalReferences>'),
    })
    openpyxl.load_workbook(FIX / name)  # sanity: must stay loadable
    spec(name, "Fórmulas que apontam para outra pasta (Orcamento_2026.xlsx) com valor em cache 'congelado'.", [6, 10], {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "file_issues": [{"code": "EXTERNAL", "severity": "warning"}],
        "blocks": [{"sheet": "Orcamento", "nth": 0, "row_count": 4,
                    "columns": [{"name": "item"}, {"name": "orcado"}, {"name": "realizado"}],
                    "delta": {"row_count": 4, "values": [{"source_row": 2, "column": "orcado", "equals": "1500"},
                                                         {"source_row": 5, "column": "orcado", "equals": "4100"}]}}]})


# ---------------------------------------------------------------- 12 pivot part
def f12():
    name = "12_pivot.xlsx"
    wb = xlsxwriter.Workbook(FIX / name)
    ws = wb.add_worksheet("Dados")
    ws.write_row(0, 0, ["Região", "Produto", "Valor"])
    for i in range(12):
        ws.write_row(1 + i, 0, [["Sul", "Norte", "Leste"][i % 3], f"P{i % 4}", 100 + i])
    pv = wb.add_worksheet("Dinamica")
    pv.write_row(2, 0, ["Rótulos de Linha", "Soma de Valor"])
    pv.write_row(3, 0, ["Leste", 100 + 2 + 105 + 108 + 111 - 100 * 0])
    pv.write_row(4, 0, ["Norte", 101 + 104 + 107 + 110])
    pv.write_row(5, 0, ["Sul", 100 + 103 + 106 + 109])
    pv.write_row(6, 0, ["Total Geral", sum(100 + i for i in range(12))])
    wb.close()
    pt = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotTableDefinition '
          b'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="TabelaDinamica1" cacheId="1" '
          b'dataCaption="Valores"><location ref="A3:B7" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>'
          b'</pivotTableDefinition>')
    pc = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotCacheDefinition '
          b'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cacheSource type="worksheet">'
          b'<worksheetSource ref="A1:C13" sheet="Dados"/></cacheSource></pivotCacheDefinition>')
    zip_patch(FIX / name, {"xl/pivotTables/pivotTable1.xml": pt, "xl/pivotCache/pivotCacheDefinition1.xml": pc}, {
        "[Content_Types].xml": chain(
            add_ct_override("/xl/pivotTables/pivotTable1.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"),
            add_ct_override("/xl/pivotCache/pivotCacheDefinition1.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml")),
    })
    openpyxl.load_workbook(FIX / name)
    spec(name, "Aba de dados + aba com pivot (partes xl/pivotTables e xl/pivotCache injetadas; sem relacionamento com a aba — limitação do gerador).", [11, 19], {
        "format": "xlsx", "convertible": True, "block_count_min": 2,
        "file_issues": [{"code": "PIVOT", "severity": "warning"}],
        "blocks": [{"sheet": "Dados", "nth": 0, "range": "A1:C13", "row_count": 12, "allow_dropped_issues": ["PIVOT_TABLE"],
                    "delta": {"row_count": 12, "result_status": "converted"}},
                   {"sheet": "Dinamica", "nth": 0, "issues": [{"code": "PIVOT", "severity": "warning"}],
                    "delta": {"result_status": "converted_with_warnings"}}]})


# ---------------------------------------------------------------- 13 power query / data model
def f13():
    name = "13_power_query.xlsx"
    wb = xlsxwriter.Workbook(FIX / name)
    ws = wb.add_worksheet("Consulta1")
    ws.write_row(0, 0, ["id", "nome"])
    for i in range(4):
        ws.write_row(1 + i, 0, [i + 1, f"n{i}"])
    wb.close()
    mashup = '<?xml version="1.0" encoding="utf-16"?><DataMashup xmlns="http://schemas.microsoft.com/DataMashup">UEsDBBQAAgAIAA==</DataMashup>'.encode("utf-16")
    conns = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
             b'<connection id="1" keepAlive="1" name="Consulta - Consulta1" type="5" refreshedVersion="8" background="1" saveData="1">'
             b'<dbPr connection="Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Consulta1;" command="SELECT * FROM [Consulta1]"/>'
             b'</connection></connections>')
    zip_patch(FIX / name, {"customXml/item1.xml": mashup, "xl/connections.xml": conns}, {
        "[Content_Types].xml": add_ct_override("/xl/connections.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml")})
    openpyxl.load_workbook(FIX / name)
    spec(name, "Power Query: customXml com DataMashup (UTF-16, como no Excel real) e xl/connections.xml Mashup.OleDb. Dados salvos na aba são convertíveis; a consulta não.", [12], {
        "format": "xlsx", "block_count": 1,
        "file_issues": [{"code": "POWER_QUERY|MASHUP|DATA_MODEL|CONNECTION", "severity": "error|warning"}],
        "blocks": [{"sheet": "Consulta1", "nth": 0, "row_count": 4}]})

    name = "13b_data_model.xlsx"
    wb = xlsxwriter.Workbook(FIX / name)
    ws = wb.add_worksheet("Resumo")
    ws.write_row(0, 0, ["Mes", "Total"])
    ws.write_row(1, 0, ["Jan", 10])
    wb.close()
    zip_patch(FIX / name, {"xl/model/item.data": b"QA-DUMMY-POWERPIVOT-MODEL" * 40})
    spec(name, "Data Model (Power Pivot) em xl/model/item.data: não extraível, deve ser informado.", [12], {
        "format": "xlsx",
        "file_issues": [{"code": "DATA_MODEL|POWER_PIVOT|MODEL", "severity": "error|warning"}],
        "blocks": [{"sheet": "Resumo", "nth": 0, "row_count": 1}]})


# ---------------------------------------------------------------- 14 charts, images, comments, validation
def f14():
    name = "14_charts_images_validation.xlsx"
    wb = xlsxwriter.Workbook(FIX / name)
    ws = wb.add_worksheet("Dados")
    ws.write_row(0, 0, ["Mês", "Status", "Valor"])
    for i, m in enumerate(["Jan", "Fev", "Mar", "Abr", "Mai", "Jun"]):
        ws.write_row(1 + i, 0, [m, "Aberto" if i % 2 else "Fechado", 50 + i * 7])
    ws.write_comment("A2", "Comentário do analista: revisar janeiro")
    ws.data_validation("B2:B7", {"validate": "list", "source": ["Aberto", "Fechado"]})
    ws.conditional_format("C2:C7", {"type": "cell", "criteria": ">", "value": 70, "format": wb.add_format({"bg_color": "#FFC7CE"})})
    chart = wb.add_chart({"type": "column"})
    chart.add_series({"categories": "=Dados!$A$2:$A$7", "values": "=Dados!$C$2:$C$7"})
    ws.insert_chart("E2", chart)
    png = TMP / "tiny.png"
    png.write_bytes(tiny_png())
    ws.insert_image("E20", str(png))
    cs = wb.add_chartsheet("Grafico")
    c2 = wb.add_chart({"type": "line"})
    c2.add_series({"values": "=Dados!$C$2:$C$7"})
    cs.set_chart(c2)
    wi = wb.add_worksheet("Imagem")
    wi.insert_image("B2", str(png))
    wb.close()
    spec(name, "Dados + gráfico embutido + imagem + comentário + validação + formatação condicional; uma chartsheet e uma aba só com imagem.", [13, 23], {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "sheet_blocks": {"Imagem": 0},
        "file_issues": [{"code": "CHART|DRAWING|IMAGE|OBJECT", "severity": "info"}],
        "blocks": [{"sheet": "Dados", "nth": 0, "range": "A1:C7", "row_count": 6,
                    "delta": {"row_count": 6, "values": [{"source_row": 7, "column": "valor", "equals": "85"}]}}]})


# ---------------------------------------------------------------- 15 hidden rows / cols
def f15():
    name = "15_hidden_rows_cols.xlsx"
    wb = xlsxwriter.Workbook(FIX / name)
    ws = wb.add_worksheet("Estoque")
    ws.write_row(0, 0, ["Item", "Local", "Custo Interno", "Saldo"])
    for i in range(10):
        ws.write_row(1 + i, 0, [f"Item {i + 1}", "CD1", 5 + i, 100 - i])
    ws.set_row(3, None, None, {"hidden": True})
    ws.set_row(4, None, None, {"hidden": True})
    ws.set_column("C:C", None, None, {"hidden": True})
    wb.close()
    spec(name, "Linhas 4–5 e coluna C ocultas: incluídas por padrão com aviso.", [14], {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "file_issues": [{"code": "HIDDEN", "severity": "info"}],
        "blocks": [{"sheet": "Estoque", "nth": 0, "range": "A1:D11", "row_count": 10,
                    "columns": [{"name": "item"}, {"name": "local"}, {"name": "custo_interno"}, {"name": "saldo"}],
                    "delta": {"row_count": 10, "values": [{"source_row": 4, "column": "saldo", "equals": "98"},
                                                          {"source_row": 5, "column": "custo_interno", "equals": "8"}]}}]})


# ---------------------------------------------------------------- 16 mixed types
def f16():
    name = "16_mixed_types.xlsx"
    wb = xlsxwriter.Workbook(FIX / name)
    ws = wb.add_worksheet("Misto")
    dfmt = wb.add_format({"num_format": "dd/mm/yyyy"})
    ws.write_row(0, 0, ["Código", "Valor", "Nota", "Data", "Ativo"])
    for i in range(100):
        r = i + 1
        ws.write(r, 0, i if i % 2 == 0 else f"A{i}")
        ws.write(r, 1, "n/d" if i in (10, 50, 90) else i * 3)
        ws.write(r, 2, "abc" if i % 10 == 0 else i)
        if i in (20, 40, 60, 80):
            ws.write_string(r, 3, "a definir")
        else:
            ws.write_datetime(r, 3, dt.datetime(2025, 1, 1) + dt.timedelta(days=i), dfmt)
        ws.write_boolean(r, 4, i % 3 == 0)
    wb.close()
    spec(name, "Tipos mistos: código 50/50 (→STRING), valor 97% número (→número, 3 nulos), nota 90% número (→STRING), data 96% data.", [15], {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "blocks": [{"sheet": "Misto", "nth": 0, "range": "A1:E101", "row_count": 100, "status": "warning",
                    "issues": [{"code": "MIXED|TYPE", "severity": "warning", "column": "valor", "affected_count": 3},
                               {"code": "^MIXED_TYPES$", "severity": "warning", "column": "codigo", "affected_count": 50},
                               {"code": "^MIXED_TYPES$", "severity": "warning", "column": "nota", "affected_count": 10},
                               {"code": "MIXED|TYPE", "severity": "warning", "column": "data", "affected_count": 4}],
                    "columns": [{"name": "codigo", "type": "STRING"}, {"name": "valor", "type": "BIGINT"},
                                {"name": "nota", "type": "STRING"}, {"name": "data", "type": "DATE"},
                                {"name": "ativo", "type": "BOOLEAN"}],
                    "delta": {"row_count": 100,
                              "values": [{"source_row": 2, "column": "codigo", "equals": "0"},
                                         {"source_row": 3, "column": "codigo", "equals": "A1"},
                                         {"source_row": 12, "column": "valor", "is_null": True},
                                         {"source_row": 13, "column": "valor", "equals": "33"},
                                         {"source_row": 2, "column": "nota", "equals": "abc"},
                                         {"source_row": 3, "column": "nota", "equals": "1"},
                                         {"source_row": 22, "column": "data", "is_null": True},
                                         {"source_row": 23, "column": "data", "equals": "2025-01-22"}],
                              "sql": [{"query": "SELECT count(valor), count(data), sum(CAST(ativo AS INT)) FROM {table}",
                                       "equals": [["97", "96", "34"]]}]}}]})


# ---------------------------------------------------------------- 17 dates: 1904 and 1900 systems
def f17():
    name = "17_dates_1904.xlsx"
    wb = xlsxwriter.Workbook(FIX / name, {"date_1904": True})
    ws = wb.add_worksheet("Datas")
    dfmt = wb.add_format({"num_format": "dd/mm/yyyy"})
    tfmt = wb.add_format({"num_format": "dd/mm/yyyy hh:mm:ss"})
    ws.write_row(0, 0, ["Evento", "Data", "Data Hora"])
    rows = [("Lançamento", dt.datetime(2026, 3, 15), dt.datetime(2026, 3, 15, 14, 30, 0)),
            ("Bissexto", dt.datetime(2024, 2, 29), dt.datetime(2024, 2, 29, 0, 0, 1)),
            ("Virada", dt.datetime(1999, 12, 31), dt.datetime(1999, 12, 31, 23, 59, 59)),
            ("Recente", dt.datetime(2026, 11, 19), dt.datetime(2026, 11, 19, 8, 5, 0))]
    for i, (e, d, t) in enumerate(rows):
        ws.write(1 + i, 0, e)
        ws.write_datetime(1 + i, 1, d, dfmt)
        ws.write_datetime(1 + i, 2, t, tfmt)
    wb.close()
    ts = "date_format({c}, 'yyyy-MM-dd HH:mm:ss')"
    spec(name, "Sistema de datas 1904 (Mac antigo): uma leitura ingênua desloca as datas em 1462 dias (~4 anos).", [16], {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "blocks": [{"sheet": "Datas", "nth": 0, "row_count": 4,
                    "columns": [{"name": "evento"}, {"name": "data", "type": "DATE"}, {"name": "data_hora", "type": "TIMESTAMP"}],
                    "delta": {"row_count": 4, "types": {"data": "DATE", "data_hora": "TIMESTAMP"},
                              "values": [{"source_row": 2, "column": "data", "equals": "2026-03-15"},
                                         {"source_row": 3, "column": "data", "equals": "2024-02-29"},
                                         {"source_row": 4, "column": "data", "equals": "1999-12-31"}],
                              "sql": [{"query": f"SELECT {ts.format(c='data_hora')} FROM {{table}} ORDER BY _source_row",
                                       "equals": [["2026-03-15 14:30:00"], ["2024-02-29 00:00:01"],
                                                  ["1999-12-31 23:59:59"], ["2026-11-19 08:05:00"]]}]}}]})

    name = "17b_dates_1900.xlsx"
    wb = xlsxwriter.Workbook(FIX / name)
    ws = wb.add_worksheet("Datas")
    dfmt = wb.add_format({"num_format": "dd/mm/yyyy"})
    ws.write_row(0, 0, ["Evento", "Data", "Serial Sem Formato", "Hora"])
    rows = [("Pós 1900-02-29 fictício", dt.datetime(1900, 3, 1)), ("Y2K", dt.datetime(2000, 2, 29)), ("Hoje", dt.datetime(2026, 11, 19))]
    hfmt = wb.add_format({"num_format": "hh:mm"})
    for i, (e, d) in enumerate(rows):
        ws.write(1 + i, 0, e)
        ws.write_datetime(1 + i, 1, d, dfmt)
        ws.write_number(1 + i, 2, 46000 + i)  # plain number: must NOT become a date
        ws.write_number(1 + i, 3, 0.5 + i * 0.25, hfmt)
    wb.close()
    spec(name, "Sistema 1900: data após o 29/02/1900 fictício do Lotus, ano 2000 bissexto, número serial SEM formato de data (deve continuar número) e coluna só-hora.", [16], {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "blocks": [{"sheet": "Datas", "nth": 0, "row_count": 3,
                    "columns": [{"name": "evento"}, {"name": "data", "type": "DATE"}, {"name": "serial_sem_formato", "type": "BIGINT"}, {"name": "hora"}],
                    "delta": {"row_count": 3,
                              "values": [{"source_row": 2, "column": "data", "equals": "1900-03-01"},
                                         {"source_row": 3, "column": "data", "equals": "2000-02-29"},
                                         {"source_row": 4, "column": "data", "equals": "2026-11-19"},
                                         {"source_row": 2, "column": "serial_sem_formato", "equals": "46000"}]}}]})


# ---------------------------------------------------------------- 18 pt-BR numbers as text
def f18():
    name = "18_ptbr_numbers_text.xlsx"
    wb = xlsxwriter.Workbook(FIX / name)
    ws = wb.add_worksheet("Financeiro")
    pfmt = wb.add_format({"num_format": "0.00%"})
    cfmt = wb.add_format({"num_format": CURRENCY_FMT})
    ws.write_row(0, 0, ["Produto", "Valor", "Preço", "Desconto", "Quantidade", "Taxa", "Custo", "Data Texto"])
    data = [("A", "1.234,56", "R$ 10,00", "15%", "1.000", 0.15, 1234.56, "03/04/2026"),
            ("B", "-2.500,00", "R$ 1.250,90", "0%", "250", 0.0, 10.0, "15/03/2026"),
            ("C", "0,99", "R$ 0,50", "7,5%", "12.345", 0.075, 0.5, "31/12/2025"),
            ("D", "1.000.000,00", "-R$ 30,00", "100%", "7", 1.0, 1000000.0, "01/01/2026"),
            ("E", "12,5", "R$ 99,99", "12%", "1.000.000", 0.12, 99.99, "29/02/2024"),
            ("F", "350", "R$ 5.000,00", "3,25%", "0", 0.0325, 5000.0, "10/10/2026")]
    for i, row in enumerate(data):
        r = i + 1
        for c in range(5):
            ws.write_string(r, c, row[c])
        ws.write_number(r, 5, row[5], pfmt)
        ws.write_number(r, 6, row[6], cfmt)
        ws.write_string(r, 7, row[7])
    wb.close()
    spec(name, "Números pt-BR gravados como texto ('1.234,56', 'R$ 10,00', '15%', '1.000') + percentual e moeda numéricos + data como texto dd/mm/aaaa.", [17], {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "blocks": [{"sheet": "Financeiro", "nth": 0, "range": "A1:H7", "row_count": 6,
                    "issues": [{"code": "LOCALE|PTBR|PT_BR|NUMERIC_TEXT|TEXT_NUMBER|NUMBER", "severity": "info|warning"}],
                    "columns": [{"name": "produto", "type": "STRING"}, {"name": "valor", "type": DEC}, {"name": "preco", "type": DEC},
                                {"name": "desconto", "type": DEC}, {"name": "quantidade"}, {"name": "taxa"},
                                {"name": "custo", "type": DEC}, {"name": "data_texto"}],
                    "delta": {"row_count": 6,
                              "values": [{"source_row": 2, "column": "valor", "equals": "1234.56"},
                                         {"source_row": 3, "column": "valor", "equals": "-2500"},
                                         {"source_row": 5, "column": "valor", "equals": "1000000"},
                                         {"source_row": 6, "column": "valor", "equals": "12.5"},
                                         {"source_row": 3, "column": "preco", "equals": "1250.9"},
                                         {"source_row": 5, "column": "preco", "equals": "-30"},
                                         {"source_row": 2, "column": "desconto", "equals": "0.15"},
                                         {"source_row": 4, "column": "desconto", "equals": "0.075"},
                                         {"source_row": 7, "column": "desconto", "equals": "0.0325"},
                                         {"source_row": 2, "column": "quantidade", "equals": "1000"},
                                         {"source_row": 4, "column": "quantidade", "equals": "12345"},
                                         {"source_row": 2, "column": "taxa", "equals": "0.15"},
                                         {"source_row": 2, "column": "custo", "equals": "1234.56"}],
                              "sql": [{"query": "SELECT CAST(data_texto AS STRING) FROM {table} WHERE _source_row = 2",
                                       "equals_any": [[["2026-04-03"]], [["03/04/2026"]]]}]}}]})


# ---------------------------------------------------------------- 19 column names
def f19():
    name = "19_column_names.xlsx"
    wb = xlsxwriter.Workbook(FIX / name)
    ws = wb.add_worksheet("Nomes")
    headers = ["Preço Unitário", None, "Preço Unitário", "Descrição do Item", "Nº Pedido", "1º Trimestre",
               "valor (R$)", "select", "  Espaço  ", "Ação/Reação", "PREÇO UNITÁRIO"]
    for c, h in enumerate(headers):
        if h is not None:
            ws.write_string(0, c, h)
    for i in range(6):
        ws.write_row(1 + i, 0, [i + 0.5, i, i * 2, f"d{i}", 100 + i, i, i * 1.5, "x", "y", "z", i])
    wb.close()
    spec(name, "Cabeçalhos com acento, vazio, duplicados (inclusive só por caixa), iniciando com dígito, palavra reservada e símbolos.", [18], {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "blocks": [{"sheet": "Nomes", "nth": 0, "range": "A1:K7", "row_count": 6, "columns_valid_names": True, "columns_subset": True,
                    "columns": [{"name": "preco_unitario"}, {"name": "col_2"}, {"name": "preco_unitario_2"},
                                {"name": "descricao_do_item"}, {"name": "espaco"}, {"name": "acao_reacao"}],
                    "delta": {"row_count": 6, "comments": {"preco_unitario": "Preço Unitário", "descricao_do_item": "Descrição do Item"},
                              "values": [{"source_row": 3, "column": "preco_unitario_2", "equals": "2"}]}}]})


# ---------------------------------------------------------------- 20 total/subtotal rows
def f20():
    name = "20_totals.xlsx"
    wb = xlsxwriter.Workbook(FIX / name)
    ws = wb.add_worksheet("Despesas")
    ws.write_row(0, 0, ["Categoria", "Item", "Valor"])
    vals = [120, 80, 45, 300, 15, 60, 90, 10, 25, 55]
    for i, v in enumerate(vals):
        ws.write_row(1 + i, 0, [["Viagem", "Material", "Serviço"][i % 3], f"Item {i + 1}", v])
    ws.write("A12", "Subtotal")
    ws.write_formula("C12", "=SUM(C2:C11)", None, sum(vals))
    ws.write("A13", "Total Geral")
    ws.write_formula("C13", "=C12*1.1", None, round(sum(vals) * 1.1, 2))
    wb.close()
    spec(name, "10 linhas de dados + 'Subtotal' e 'Total Geral' com SUM no fim: sugerir exclusão.", [19, 6], {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "blocks": [{"sheet": "Despesas", "nth": 0, "header_row": 1,
                    "issues": [{"code": "TOTAL", "severity": "warning"}],
                    "excluded_rows_contains": [12, 13],
                    "delta": {"row_count": 10, "result_status": "converted_with_warnings",
                              "sql": [{"query": "SELECT sum(valor), max(_source_row) FROM {table}", "equals": [["800", "11"]]}]}}]})


# ---------------------------------------------------------------- 21 wide sheet
def f21():
    name = "21_wide_250cols.xlsx"
    wb = xlsxwriter.Workbook(FIX / name)
    ws = wb.add_worksheet("Largo")
    ncols = 250
    ws.write_row(0, 0, [f"Métrica {j + 1:03d}" for j in range(ncols)])
    for i in range(50):
        ws.write_row(1 + i, 0, [i * j for j in range(ncols)])
    wb.close()
    spec(name, "Planilha larga: 250 colunas (até IP), 50 linhas.", [22], {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "blocks": [{"sheet": "Largo", "nth": 0, "range": "A1:IP51", "row_count": 50, "columns_subset": True,
                    "columns": [{"name": "metrica_001", "type": "BIGINT"}, {"name": "metrica_250", "type": "BIGINT"}],
                    "delta": {"row_count": 50, "values": [{"source_row": 51, "column": "metrica_250", "equals": str(49 * 249)}],
                              "sql": [{"query": "SELECT count(*) FROM main.information_schema.columns WHERE table_schema = 'excel_ingestion_qa' AND table_name = 'qa_21_wide_250cols_largo' AND column_name LIKE 'metrica%'",
                                       "equals": [["250"]]}]}}]})


# ---------------------------------------------------------------- 22 long sheet
def f22():
    name = "22_long_120k.xlsx"
    n = 120_000
    wb = xlsxwriter.Workbook(FIX / name, {"constant_memory": True})
    ws = wb.add_worksheet("Transacoes")
    dfmt = wb.add_format({"num_format": "yyyy-mm-dd"})
    ws.write_row(0, 0, ["ID", "Data", "Categoria", "Quantidade", "Preço", "Estornado"])
    base = dt.datetime(2025, 1, 1)
    for i in range(1, n + 1):
        ws.write_number(i, 0, i)
        ws.write_datetime(i, 1, base + dt.timedelta(days=i % 365), dfmt)
        ws.write_string(i, 2, ["A", "B", "C", "D"][i % 4])
        ws.write_number(i, 3, i % 10 + 1)
        ws.write_number(i, 4, (i % 100) + 0.25)
        ws.write_boolean(i, 5, i % 50 == 0)
    wb.close()
    qty = sum(i % 10 + 1 for i in range(1, n + 1))
    spec(name, "Planilha longa: 120.000 linhas × 6 colunas (streaming / desempenho).", [22], {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "blocks": [{"sheet": "Transacoes", "nth": 0, "range": f"A1:F{n + 1}", "row_count": n,
                    "columns": [{"name": "id", "type": "BIGINT"}, {"name": "data", "type": "DATE"}, {"name": "categoria"},
                                {"name": "quantidade", "type": "BIGINT"}, {"name": "preco"}, {"name": "estornado", "type": "BOOLEAN"}],
                    "delta": {"row_count": n,
                              "sql": [{"query": "SELECT sum(id), sum(quantidade), count_if(estornado), count(DISTINCT _source_row) FROM {table}",
                                       "equals": [[str(n * (n + 1) // 2), str(qty), str(n // 50), str(n)]]}],
                              "values": [{"source_row": n + 1, "column": "id", "equals": str(n)}]}}]})


# ---------------------------------------------------------------- 23 empty sheet
def f23():
    name = "23_empty_sheet.xlsx"
    wb = xlsxwriter.Workbook(FIX / name)
    wb.add_worksheet("Vazia")
    ws = wb.add_worksheet("SoFormatacao")
    fmt = wb.add_format({"bg_color": "#FFFF00", "border": 1})
    for r in range(20):
        for c in range(5):
            ws.write_blank(r, c, None, fmt)
    ws = wb.add_worksheet("Dados")
    ws.write_row(0, 0, ["a", "b"])
    for i in range(3):
        ws.write_row(1 + i, 0, [i, i * i])
    wb.close()
    spec(name, "Aba totalmente vazia, aba só com formatação (células em branco formatadas) e aba com 3 linhas.", [21], {
        "format": "xlsx", "block_count": 1, "convertible": True, "sheet_blocks": {"Vazia": 0, "SoFormatacao": 0},
        "blocks": [{"sheet": "Dados", "nth": 0, "range": "A1:B4", "row_count": 3, "delta": {"row_count": 3}}]})


# ---------------------------------------------------------------- 24 encrypted
def f24():
    name = "24_encrypted.xlsx"
    plain = io.BytesIO()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Salarios"
    ws.append(["Nome", "Salário"])
    for n, s in [("Ana", 8500.0), ("Bruno", 7200.5), ("Célia", 9100.0)]:
        ws.append([n, s])
    wb.save(plain)
    plain.seek(0)
    of = OOXMLFile(plain)
    with open(FIX / name, "wb") as fh:
        of.encrypt("Senha@123", fh)
    spec(name, "Pasta protegida por senha (ECMA-376 agile). Sem senha: needs_password; com 'Senha@123': converte.", [20], {
        "format": "xlsx", "needs_password": True,
        "file_issues": [{"code": "ENCRYPT|PASSWORD", "severity": "error"}],
        "after_password": {"block_count": 1, "file_status": "ok|warning"},
        "blocks": [{"sheet": "Salarios", "nth": 0, "row_count": 3,
                    "delta": {"row_count": 3, "values": [{"source_row": 3, "column": "salario", "equals": "7200.5"}]}}]},
         password="Senha@123")


# ---------------------------------------------------------------- 25 corrupted / fake
def f25():
    name = "25_corrupted.xlsx"
    data = (FIX / "01_clean_single.xlsx").read_bytes()
    (FIX / name).write_bytes(data[: len(data) // 2])
    spec(name, "Zip truncado pela metade (download interrompido).", [21], {
        "file_status": "error", "convertible": False, "block_count": 0,
        "file_issues": [{"code": "CORRUPT|INVALID|UNREADABLE|PARSE", "severity": "error"}]})
    name = "25b_fake_pdf.xlsx"
    (FIX / name).write_bytes(b"%PDF-1.4\n% arquivo PDF renomeado para .xlsx\n1 0 obj << /Type /Catalog >> endobj\n%%EOF\n")
    spec(name, "PDF renomeado para .xlsx.", [21], {
        "file_status": "error", "convertible": False, "block_count": 0,
        "file_issues": [{"code": "CORRUPT|INVALID|UNSUPPORTED|FORMAT|PARSE", "severity": "error"}]})


# ---------------------------------------------------------------- 26 legacy xls
def f26():
    name = "26_legacy.xls"
    wb = xlwt.Workbook(encoding="utf-8")
    ws = wb.add_sheet("Vendas")
    dstyle = xlwt.easyxf(num_format_str="DD/MM/YYYY")
    for c, h in enumerate(["Região", "Data", "Valor", "Observação"]):
        ws.write(0, c, h)
    ws.write_merge(1, 2, 0, 0, "Sul")
    ws.write(3, 0, "Norte")
    ws.write(4, 0, "Leste")
    for i in range(4):
        ws.write(1 + i, 1, dt.datetime(2026, 2, 1 + i), dstyle)
        ws.write(1 + i, 2, 1000.5 + i)
        ws.write(1 + i, 3, ["ação", "pão", "maçã", "ok"][i])
    ws2 = wb.add_sheet("Resumo")
    ws2.write(0, 0, "Total")
    ws2.write(0, 1, "Qtd")
    ws2.write(1, 0, 4006.0)
    ws2.write(1, 1, 4)
    wb.save(str(FIX / name))
    spec(name, "Formato legado .xls (BIFF8) com datas, célula mesclada e acentos.", [1, 5, 16], {
        "format": "xls", "sheet_count": 2, "convertible": True,
        "blocks": [{"sheet": "Vendas", "nth": 0, "range": "A1:D5", "row_count": 4,
                    "columns": [{"name": "regiao"}, {"name": "data", "type": "DATE"}, {"name": "valor"}, {"name": "observacao", "type": "STRING"}],
                    "delta": {"row_count": 4, "values": [{"source_row": 2, "column": "data", "equals": "2026-02-01"},
                                                         {"source_row": 3, "column": "regiao", "equals": "Sul"},
                                                         {"source_row": 4, "column": "observacao", "equals": "maçã"},
                                                         {"source_row": 5, "column": "valor", "equals": "1003.5"}]}},
                   {"sheet": "Resumo", "nth": 0, "row_count": 1}]})


# ---------------------------------------------------------------- 27 CSV ; latin-1
def f27():
    name = "27_ptbr_semicolon_latin1.csv"
    rows = [["id", "nome", "cidade", "valor", "data"],
            ["1", "José", "São Paulo", "1.234,56", "15/03/2026"],
            ["2", "Conceição", "Maceió", "-10,00", "01/02/2026"],
            ["3", "Araújo", "Goiânia", "0,5", "31/12/2025"],
            ["4", "Ângela", "Florianópolis", "1.000.000,00", "03/04/2026"],
            ["5", "Pedro", "Curitiba", "", "29/02/2024"]]
    buf = io.StringIO()
    csv.writer(buf, delimiter=";", lineterminator="\r\n").writerows(rows)
    (FIX / name).write_bytes(buf.getvalue().encode("latin-1"))
    spec(name, "CSV com ';', vírgula decimal pt-BR, datas dd/mm/aaaa, codificação latin-1 (Windows-1252) e CRLF.", [17, 21], {
        "format": "csv", "block_count": 1, "convertible": True,
        "blocks": [{"sheet": "*", "nth": 0, "row_count": 5,
                    "columns": [{"name": "id", "type": "BIGINT"}, {"name": "nome", "type": "STRING"}, {"name": "cidade", "type": "STRING"},
                                {"name": "valor", "type": DEC}, {"name": "data", "type": "DATE"}],
                    "delta": {"row_count": 5, "values": [{"source_row": 2, "column": "nome", "equals": "José"},
                                                         {"source_row": 3, "column": "nome", "equals": "Conceição"},
                                                         {"source_row": 5, "column": "cidade", "equals": "Florianópolis"},
                                                         {"source_row": 2, "column": "valor", "equals": "1234.56"},
                                                         {"source_row": 5, "column": "data", "equals": "2026-04-03"},
                                                         {"source_row": 6, "column": "valor", "is_null": True}]}}]})


# ---------------------------------------------------------------- 28 client-like messy report
def f28():
    name = "28_client_messy_report.xlsx"
    wb = xlsxwriter.Workbook(FIX / name)
    ws = wb.add_worksheet("Relatório")
    b = wb.add_format({"bold": True, "align": "center", "border": 1})
    cur = wb.add_format({"num_format": CURRENCY_FMT})
    pct = wb.add_format({"num_format": "0.0%"})
    sub = wb.add_format({"bold": True, "num_format": CURRENCY_FMT})
    ws.merge_range("A1:G1", "Empresa XYZ Ltda — Relatório Gerencial de Vendas", wb.add_format({"bold": True, "font_size": 14}))
    ws.write("A2", "Período: 01/01/2026 a 31/03/2026")
    ws.merge_range("A4:A5", "Região", b)
    ws.merge_range("B4:B5", "Vendedor", b)
    ws.merge_range("C4:E4", "Faturamento", b)
    ws.write_row(4, 2, ["Jan", "Fev", "Mar"], b)
    ws.merge_range("F4:F5", "Meta", b)
    ws.merge_range("G4:G5", "% Atingido", b)
    groups = [("Sul", [("Ana", 10000, 12000, 11000), ("Bia", 8000, 7500, 9100), ("Caio", 5000, 5200, 4800)]),
              ("Sudeste", [("Duda", 20000, 21000, 19500), ("Edu", 15000, 14800, 16000), ("Fábio", 9000, 9900, 10100), ("Gil", 3000, 3100, 2900)])]
    r = 5
    data_rows, sub_rows = [], []
    for reg, sellers in groups:
        start = r
        for (v, j, f, m) in sellers:
            meta = 30000
            ws.write(r, 1, v)
            ws.write_number(r, 2, j, cur)
            ws.write_number(r, 3, f, cur)
            ws.write_number(r, 4, m, cur)
            ws.write_number(r, 5, meta, cur)
            ws.write_formula(r, 6, f"=SUM(C{r + 1}:E{r + 1})/F{r + 1}", pct, round((j + f + m) / meta, 6))
            data_rows.append(r + 1)
            r += 1
        if len(sellers) > 1:
            ws.merge_range(start, 0, r - 1, 0, reg)
        ws.write(r, 0, f"Subtotal {reg}", sub)
        for c, col in zip(range(2, 6), "CDEF"):
            tot = sum(s[c - 1] for s in sellers) if c < 5 else 30000 * len(sellers)
            ws.write_formula(r, c, f"=SUM({col}{start + 1}:{col}{r})", sub, tot)
        sub_rows.append(r + 1)
        r += 1
    ws.write(r, 0, "Total Geral", sub)
    tot_jan = sum(s[1] for _, ss in groups for s in ss)
    ws.write_formula(r, 2, f"=C{sub_rows[0]}+C{sub_rows[1]}", sub, tot_jan)
    total_row = r + 1
    ws.write(r + 2, 0, "Fonte: ERP SAP — extraído em 02/04/2026. Valores sujeitos a revisão.")
    ws.write_row(3, 8, ["Status", "Descrição"], b)
    ws.write_row(4, 8, ["V", "Meta batida"])
    ws.write_row(5, 8, ["A", "Em atenção"])
    ws.write_row(6, 8, ["X", "Crítico"])
    ws.set_column("F:F", None, None, {"hidden": True})
    wb.close()
    excluded = sub_rows + [total_row]
    spec(name, "Relatório 'de cliente': título, cabeçalho em 2 linhas mesclado, região mesclada, subtotais por região, total geral, coluna oculta, nota de rodapé e uma legenda ao lado.", [3, 4, 5, 6, 14, 17, 19, 2], {
        "format": "xlsx", "convertible": True, "block_count_min": 2,
        "blocks": [{"sheet": "Relatório", "nth": 0, "range": f"A4:G{total_row}", "header_row": 4, "header_rows": 2,
                    "row_count": total_row - 5, "excluded_rows_contains": excluded,
                    "issues": [{"code": "MERGED"}, {"code": "TOTAL"}],
                    "columns_subset": True,
                    "columns": [{"name": "regiao", "type": "STRING"}, {"name": "vendedor", "type": "STRING"},
                                {"name": "faturamento_jan", "type": DEC}, {"name": "faturamento_fev", "type": DEC},
                                {"name": "faturamento_mar", "type": DEC}, {"name": "meta"}],
                    "delta": {"row_count": len(data_rows),
                              "values": [{"source_row": 6, "column": "regiao", "equals": "Sul"},
                                         {"source_row": 8, "column": "regiao", "equals": "Sul"},
                                         {"source_row": 13, "column": "regiao", "equals": "Sudeste"},
                                         {"source_row": 6, "column": "faturamento_jan", "equals": "10000"},
                                         {"source_row": 12, "column": "vendedor", "equals": "Fábio"}],
                              "sql": [{"query": "SELECT sum(faturamento_jan), count(*) FILTER (WHERE regiao IS NULL) FROM {table}",
                                       "equals": [[str(tot_jan), "0"]]}]}},
                   {"sheet": "Relatório", "range": "I4:J7", "nth": 1, "row_count": 3}]})
    return data_rows


# ---------------------------------------------------------------- 29 client-like registry (leading zeros, text ids)
def f29():
    name = "29_client_registry.xlsx"
    wb = xlsxwriter.Workbook(FIX / name)
    ws = wb.add_worksheet("Cadastro")
    ws.write_row(0, 0, ["Código", "CPF", "Nome", "Nascimento", "Ativo", "CEP", "Telefone"])
    rnd = random.Random(42)
    names = ["Maria  ", " João", "Luíza", "Antônio", "Zé", "Iara", "Ícaro", "Ônix"]
    for i in range(30):
        r = i + 1
        ws.write_string(r, 0, f"{i + 1:05d}")
        ws.write_string(r, 1, f"{rnd.randint(0, 999):03d}.{rnd.randint(0, 999):03d}.{rnd.randint(0, 999):03d}-{rnd.randint(0, 99):02d}")
        ws.write_string(r, 2, names[i % len(names)])
        ws.write_string(r, 3, f"{(i % 28) + 1:02d}/{(i % 12) + 1:02d}/19{70 + i % 30}")
        ws.write_string(r, 4, "Sim" if i % 2 == 0 else "Não")
        ws.write_string(r, 5, f"0{1000 + i}-{100 + i}")
        ws.write_string(r, 6, f"(11) 9{8000 + i}-{1000 + i}")
    fmt = wb.add_format({"border": 1})
    for r in range(31, 1000):  # formatted blank tail inflates max_row
        ws.write_blank(r, 0, None, fmt)
    wb.close()
    spec(name, "Cadastro: códigos/CPF/CEP como texto com zeros à esquerda (devem permanecer STRING), Sim/Não, data como texto, nomes com espaços, cauda de 969 linhas vazias formatadas.", [15, 18, 22], {
        "format": "xlsx", "block_count": 1, "convertible": True,
        "blocks": [{"sheet": "Cadastro", "nth": 0, "range": "A1:G31", "row_count": 30,
                    "columns": [{"name": "codigo", "type": "STRING"}, {"name": "cpf", "type": "STRING"}, {"name": "nome", "type": "STRING"},
                                {"name": "nascimento"}, {"name": "ativo"}, {"name": "cep", "type": "STRING"}, {"name": "telefone", "type": "STRING"}],
                    "delta": {"row_count": 30, "values": [{"source_row": 2, "column": "codigo", "equals": "00001"},
                                                          {"source_row": 31, "column": "codigo", "equals": "00030"},
                                                          {"source_row": 2, "column": "cep", "equals": "01000-100"}]}}]})


def main() -> None:
    if FIX.exists():
        shutil.rmtree(FIX)
    if EXP.exists():
        shutil.rmtree(EXP)
    FIX.mkdir(parents=True)
    EXP.mkdir(parents=True)
    TMP.mkdir(parents=True, exist_ok=True)
    for fn in [f01, f02, f03, f04, f05, f06, f07, f08, f09, f10, f11, f12, f13, f14, f15, f16, f17, f18, f19, f20,
               f21, f22, f23, f24, f25, f26, f27, f28, f29]:
        fn()
    for s in SPECS:
        stem = Path(s["fixture"]).stem
        (EXP / f"{stem}.yaml").write_text(yaml.safe_dump(s, allow_unicode=True, sort_keys=False, width=140), encoding="utf-8")
    print(f"{len(SPECS)} fixtures in {FIX}")
    print("NOTE: .xlsb not generated (no LibreOffice/soffice on this machine; pyxlsb is read-only).")


if __name__ == "__main__":
    main()
