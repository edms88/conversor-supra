"""Leitura, validação e exportação em memória."""
import csv
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, timezone
from decimal import Decimal, InvalidOperation
from io import BytesIO, StringIO
import json
from itertools import chain
from pathlib import PurePosixPath
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile, ZipFile, ZIP_DEFLATED

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException
import xlrd

MAPPING = {
    "d. liquidação": "data",
    "razão fornecedor": "descrição",
    "n.nota fiscal": "nr. doc",
    "v. pagamento": "valor",
    "v. desconto": "desconto",
    "v. multa atraso": "juros",
}
SUPRA_COLUMNS = tuple(MAPPING.values())
SUPRA_HEADERS = ("DATA", "DESCRIÇÃO", "NR. DOC", "VALOR", "DESCONTO", "JUROS")
SUPRA_SHEET = "Sheet1"
MONEY = ("valor", "desconto", "juros")
CENT = Decimal("0.01")


class InputError(ValueError):
    pass


@dataclass
class Result:
    arquivo: str
    aba: str | None
    colunas: list[str] = field(default_factory=list)
    linhas: list[tuple] = field(default_factory=list)
    originais: list[int] = field(default_factory=list)
    erros: list[str] = field(default_factory=list)
    avisos: list[str] = field(default_factory=list)
    duplicados: list[list[int]] = field(default_factory=list)
    totais: dict = field(default_factory=dict)
    arquivo_exportado: str | None = None
    totalizador: int | None = None
    linhas_vazias: int = 0
    colunas_vazias: list[str] = field(default_factory=list)
    documentos_vazios: list[int] = field(default_factory=list)


def blank(value):
    # Espaços em células são dados. A validação decide onde são inválidos.
    return value is None or value == ""


def book_type(name):
    return PurePosixPath(name).suffix.lower()


def sheets(name, content):
    ext = book_type(name)
    try:
        if ext == ".xlsx":
            book = load_workbook(BytesIO(content), read_only=True)
            try:
                return book.sheetnames
            finally:
                book.close()
        if ext == ".xls":
            book = xlrd.open_workbook(file_contents=content, on_demand=True)
            try:
                return book.sheet_names()
            finally:
                book.release_resources()
        if ext == ".csv":
            return []
    except (ValueError, OSError, KeyError, EOFError, BadZipFile, ParseError, InvalidFileException, xlrd.XLRDError) as exc:
        raise InputError("Não foi possível abrir o Excel. Confira o formato e a integridade do arquivo.") from exc
    raise InputError("Formato aceito: XLSX, XLS ou CSV.")


def document(value, fmt=""):
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        number = Decimal(str(value))
        if number.is_finite() and number == number.to_integral_value():
            digits = str(int(number))
            padding = fmt.split(";")[0]
            # Mantém como texto apenas quando a máscara carrega zeros significativos.
            if re.fullmatch(r"0+", padding):
                return digits.zfill(len(padding) + (number < 0))
            # O modelo SUPRA de referência grava documentos numéricos como número.
            return int(number)
        raise InputError("Documento numérico deve ser inteiro. Para outros identificadores, use texto.")
    if not isinstance(value, str):
        raise InputError("Documento deve ser texto ou inteiro.")
    return value


def csv_rows(content, separator):
    if content.startswith((b"\xff\xfe", b"\xfe\xff")):
        text = content.decode("utf-16")
    else:
        try:
            text = content.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = content.decode("cp1252")
    if "\x00" in text:
        raise InputError("CSV contém caracteres nulos.")
    if separator is None:
        candidates = (";", ",", "\t", "|")
        def score(delimiter):
            first = next(csv.reader(StringIO(text, newline=""), delimiter=delimiter), [])
            return sum(h.strip().lower() in MAPPING for h in first)
        separator = max(candidates, key=score)
    rows = []
    reader = csv.reader(StringIO(text, newline=""), delimiter=separator, strict=True)
    while True:
        line = reader.line_num + 1
        row = next(reader, None)
        if row is None:
            return rows
        rows.append((line, row))


def excel_rows(name, content, sheet):
    if book_type(name) == ".xls":
        book = xlrd.open_workbook(file_contents=content, formatting_info=True)
        try:
            tab = book.sheet_by_name(sheet)
            rows = []
            doc_index = None
            for line in range(tab.nrows):
                values = []
                for col, cell in enumerate(tab.row(line)):
                    value = cell.value
                    if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                        value = None
                    elif cell.ctype == xlrd.XL_CELL_DATE:
                        value = xlrd.xldate_as_datetime(value, book.datemode)
                    elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                        value = bool(value)
                    elif cell.ctype == xlrd.XL_CELL_ERROR:
                        raise InputError(f"Linha {line + 1}, coluna {get_column_letter(col + 1)}: erro de célula no Excel.")
                    if line and col == doc_index and not blank(value):
                        fmt = book.format_map[book.xf_list[cell.xf_index].format_key].format_str
                        value = read_document(value, fmt, line + 1)
                    values.append(value)
                if line == 0:
                    doc_index = doc_column(values)
                rows.append((line + 1, values))
            return rows
        finally:
            book.release_resources()

    with BytesIO(content) as cached, BytesIO(content) as formulas:
        values_book = load_workbook(cached, read_only=True, data_only=True)
        try:
            formula_book = load_workbook(formulas, read_only=True)
            try:
                rows = []
                doc_index = None
                for line, (values, source) in enumerate(
                    zip(values_book[sheet].rows, formula_book[sheet].rows, strict=True), 1
                ):
                    row = []
                    for col, (cell, original) in enumerate(zip(values, source, strict=True)):
                        value = cell.value
                        address = f"Linha {line}, coluna {get_column_letter(col + 1)}"
                        if cell.data_type == "e" or original.data_type == "f" and value is None:
                            raise InputError(f"{address}: célula com erro ou fórmula sem valor salvo.")
                        if line > 1 and col == doc_index and not blank(value):
                            value = read_document(value, cell.number_format, line)
                        row.append(value)
                    if line == 1:
                        doc_index = doc_column(row)
                    rows.append((line, row))
                return rows
            finally:
                formula_book.close()
        finally:
            values_book.close()


def doc_column(headers):
    return next((i for i, value in enumerate(headers)
                 if isinstance(value, str) and value.strip().lower() == "n.nota fiscal"), None)


def read_document(value, fmt, line):
    try:
        return document(value, fmt)
    except InputError as exc:
        raise InputError(f"Linha {line}, nr. doc: {exc}") from exc


def money(value):
    if isinstance(value, bool):
        raise InputError("valor monetário inválido")
    if isinstance(value, str):
        raw = value.strip()
        sign = ""
        if raw.startswith("(") and raw.endswith(")"):
            sign, raw = "-", raw[1:-1].strip()
        if raw.startswith(("-", "+")) and not sign:
            sign, raw = raw[0], raw[1:].strip()
        if raw.startswith("R$"):
            raw = raw[2:].strip()
        if re.fullmatch(r"(?:[0-9]+|[0-9]{1,3}(?:\.[0-9]{3})+),[0-9]{1,2}", raw):
            raw = raw.replace(".", "").replace(",", ".")
        elif re.fullmatch(r"[0-9]{1,3}(?:\.[0-9]{3})+", raw):
            raw = raw.replace(".", "")
        elif not re.fullmatch(r"[0-9]+(?:\.[0-9]{1,2})?", raw):
            raise InputError("valor monetário inválido. Use 1234,56, 1.234,56 ou 1234.56")
        value = sign + raw
    try:
        number = Decimal(str(value))
        if not number.is_finite() or abs(number) >= Decimal("10000000000000"):
            raise InputError("valor monetário fora da precisão de centavos do Excel")
        rounded = number.quantize(CENT)
        if abs(rounded - number) > (Decimal("0.000000001") if isinstance(value, float) else 0):
            raise InputError("valor monetário com mais de duas casas decimais")
        return rounded if rounded else Decimal("0.00")
    except InvalidOperation as exc:
        raise InputError("valor monetário inválido") from exc


def source_decimal(value):
    """Converte número da origem sem exigir precisão de centavos."""
    if isinstance(value, bool):
        raise InputError("valor numérico inválido")
    if isinstance(value, str):
        raw = value.strip()
        sign = ""
        if raw.startswith("(") and raw.endswith(")"):
            sign, raw = "-", raw[1:-1].strip()
        if raw.startswith(("-", "+")) and not sign:
            sign, raw = raw[0], raw[1:].strip()
        if raw.startswith("R$"):
            raw = raw[2:].strip()
        if re.fullmatch(r"(?:[0-9]+|[0-9]{1,3}(?:\\.[0-9]{3})+),[0-9]+", raw):
            raw = raw.replace(".", "").replace(",", ".")
        elif re.fullmatch(r"[0-9]{1,3}(?:\\.[0-9]{3})+", raw):
            raw = raw.replace(".", "")
        elif not re.fullmatch(r"[0-9]+(?:\\.[0-9]+)?", raw):
            raise InputError("valor numérico inválido")
        value = sign + raw
    try:
        number = Decimal(str(value))
        if not number.is_finite() or abs(number) >= Decimal("10000000000000"):
            raise InputError("valor numérico fora da precisão suportada")
        return number
    except InvalidOperation as exc:
        raise InputError("valor numérico inválido") from exc


def payment_date(value):
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime.combine(value, datetime.min.time())
    if isinstance(value, str):
        for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d/%m/%Y %H:%M:%S", "%Y-%m-%d %H:%M:%S"):
            try:
                return datetime.strptime(value.strip(), fmt)
            except ValueError:
                continue
    raise InputError("data inválida. Use DD/MM/AAAA ou AAAA-MM-DD")


def confirmed_footer(headers, rows):
    """Reconhece rodapé final conciliado, inclusive com drift residual de arredondamento."""
    if len(rows) < 2:
        return False
    footer = rows[-1][1]
    index = {h: i for i, h in enumerate(headers)}
    if any(not blank(footer[index[h]]) for h in ("data", "descrição", "nr. doc")):
        return False
    used = [i for i, value in enumerate(footer) if not blank(value)]
    if len(used) < 2 or index["valor"] not in used:
        return False

    try:
        exact_nonzero = 0
        nonzero_compared = 0
        all_exact = True

        for i in used:
            source_values = [
                source_decimal(row[i])
                for _, row in rows[:-1]
                if not blank(row[i])
            ]
            footer_value = source_decimal(footer[i])
            total = sum(source_values, Decimal(0))

            if footer_value != 0 or total != 0:
                nonzero_compared += 1

            if footer_value == total:
                if footer_value != 0 or total != 0:
                    exact_nonzero += 1
                continue

            all_exact = False

            # Alguns relatórios trazem o totalizador calculado sobre precisão interna
            # maior que a exibida nas linhas. Aceita somente o drift máximo compatível
            # com arredondamento individual para centavos.
            tolerance = (CENT / 2) * max(len(source_values), 1)
            if abs(footer_value - total) > tolerance:
                return False

        if all_exact:
            return any(source_decimal(footer[i]) for i in used)

        # Quando houver drift, exige que a maioria dos totais não-zero ainda concilie
        # exatamente. Isso evita confundir um lançamento incompleto com rodapé.
        return (
            nonzero_compared > 0
            and exact_nonzero >= 2
            and exact_nonzero * 2 >= nonzero_compared
        )
    except InputError:
        return False


def convert(name, content, sheet=None, separator=None):
    result = Result(name, sheet)
    try:
        ext = book_type(name)
        if ext == ".csv":
            rows = csv_rows(content, separator)
        elif ext in (".xls", ".xlsx") and sheet:
            rows = excel_rows(name, content, sheet)
        else:
            raise InputError("Selecione uma aba de um Excel válido ou envie um CSV.")
        validate_rows(rows, result)
    except (InputError, csv.Error, UnicodeError) as exc:
        result.erros.append(str(exc))
    except (ValueError, OSError, KeyError, EOFError, BadZipFile, ParseError, InvalidFileException, xlrd.XLRDError):
        result.erros.append("Não foi possível ler a aba ou o arquivo. Confira o formato e a integridade.")
    return result


def validate_rows(rows, result):
    if not rows:
        raise InputError("Arquivo vazio.")
    _, original = rows[0]
    width = max(map(lambda item: len(item[1]), rows))
    headers = [(str(value).strip().lower() if value is not None else "") for value in original]
    headers += [""] * (width - len(headers))
    data = []
    for line, values in rows[1:]:
        if all(blank(value) for value in values):
            result.linhas_vazias += 1
        else:
            data.append((line, list(values) + [None] * (width - len(values))))
    duplicate = [h for h, count in Counter(headers).items() if h and count > 1]
    if duplicate:
        result.erros.append("Cabeçalhos duplicados após normalização: " + ", ".join(duplicate))
    missing = [h for h in MAPPING if h not in headers]
    if missing:
        result.erros.append("Cabeçalhos obrigatórios ausentes: " + ", ".join(missing))
    populated = {i for i in range(width) if any(not blank(row[i]) for _, row in data)}
    unnamed = [get_column_letter(i + 1) for i in sorted(populated) if not headers[i]]
    if unnamed:
        result.erros.append("Colunas com dados e sem cabeçalho: " + ", ".join(unnamed))
    if result.erros:
        return
    headers = [MAPPING.get(h, h) for h in headers]
    collisions = [h for h, count in Counter(headers).items() if h and count > 1]
    if collisions:
        raise InputError("Cabeçalhos em conflito após o mapeamento: " + ", ".join(collisions))
    if confirmed_footer(headers, data):
        result.totalizador = data.pop()[0]
        result.avisos.append(f"Linha {result.totalizador}: totalizador final conciliado e separado dos lançamentos.")
        populated = {i for i in range(width) if any(not blank(row[i]) for _, row in data)}
    if not data:
        raise InputError("Nenhum lançamento encontrado.")
    # O arquivo final segue exatamente o leiaute SUPRA de referência:
    # DATA, DESCRIÇÃO, NR. DOC, VALOR, DESCONTO e JUROS.
    # Colunas adicionais da origem são úteis apenas para validação do rodapé e não são exportadas.
    core = list(SUPRA_COLUMNS)
    indexes = [headers.index(h) for h in core]
    result.colunas_vazias = [
        h for i, h in enumerate(headers)
        if h and i not in populated and i not in indexes
    ]
    result.colunas = core
    groups = defaultdict(list)
    totals = {h: Decimal(0) for h in MONEY if h in result.colunas}
    counts = Counter()
    for line, values in data:
        row = [values[i] for i in indexes]
        errors_before = len(result.erros)
        for i, h in enumerate(result.colunas[:len(core)]):
            try:
                row[i] = validate_value(h, row[i])
            except InputError as exc:
                result.erros.append(f"Linha {line}, {h}: {exc}.")
        if row[2] is None or isinstance(row[2], str) and not row[2].strip():
            result.documentos_vazios.append(line)
        result.linhas.append(tuple(row))
        result.originais.append(line)
        if len(result.erros) == errors_before:
            groups[tuple(row[:len(core)])].append(line)
            for h in totals:
                value = row[result.colunas.index(h)]
                if value is not None:
                    totals[h] += value
                    counts[h] += 1
    result.duplicados = [lines for lines in groups.values() if len(lines) > 1]
    if result.duplicados:
        result.avisos.append(f"{sum(map(len, result.duplicados))} linhas em grupos de duplicidade nos campos SUPRA. Linhas mantidas.")
    if result.documentos_vazios:
        result.avisos.append(f"{len(result.documentos_vazios)} lançamentos sem nr. doc. Linhas mantidas.")
    if not result.erros:
        result.totais = {h: format(v, ".2f") if counts[h] else None for h, v in totals.items()}


def validate_value(header, value):
    if blank(value) or isinstance(value, str) and not value.strip():
        if header in ("data", "descrição", "valor"):
            raise InputError("campo obrigatório vazio")
        return value if header == "nr. doc" and not blank(value) else None
    if header == "data":
        return payment_date(value)
    if header == "descrição" and not isinstance(value, str):
        raise InputError("descrição deve ser texto")
    if header == "nr. doc":
        return document(value)
    if header in MONEY:
        return money(value)
    return value


def xlsx_bytes(result):
    for row in chain((SUPRA_HEADERS,), result.linhas):
        for value in row:
            if isinstance(value, str) and (len(value) > 32767 or re.search(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", value)):
                raise InputError("Texto excede o limite de uma célula ou contém caracteres incompatíveis com Excel.")

    stream = BytesIO()
    book = Workbook()
    try:
        tab = book.active
        tab.title = SUPRA_SHEET

        thin = Side(style="thin")
        header_border = Border(left=thin, right=thin, top=thin, bottom=thin)

        for row_index, row in enumerate(chain((SUPRA_HEADERS,), result.linhas), 1):
            for col_index, value in enumerate(row, 1):
                export_value = float(value) if isinstance(value, Decimal) else value
                cell = tab.cell(
                    row_index,
                    col_index,
                    None if blank(export_value) else export_value,
                )

                if row_index == 1:
                    cell.font = Font(bold=True)
                    cell.alignment = Alignment(horizontal="center")
                    cell.border = header_border
                elif isinstance(value, datetime):
                    # Mesmo formato do arquivo-modelo enviado pelo usuário.
                    cell.number_format = "YYYY-MM-DD HH:MM:SS"

        book.save(stream)
    finally:
        book.close()

    return stream.getvalue()


def verify_xlsx(content, result):
    book = load_workbook(BytesIO(content), read_only=True, data_only=False)
    try:
        rows = iter(book[SUPRA_SHEET].values)
        if list(next(rows, ())) != list(SUPRA_HEADERS):
            raise InputError("Cabeçalhos divergentes na releitura.")

        totals = defaultdict(Decimal)
        count = 0
        for actual in rows:
            if count == len(result.linhas):
                raise InputError("Quantidade de linhas divergente na releitura.")

            for h, expected, value in zip(
                result.colunas,
                result.linhas[count],
                actual,
                strict=True,
            ):
                if isinstance(expected, Decimal):
                    value = money(value)
                    totals[h] += value
                elif blank(expected):
                    expected = None

                if value != expected:
                    raise InputError(
                        f"Valor divergente na releitura, linha {count + 2}, coluna {h}."
                    )

            count += 1

        if count != len(result.linhas):
            raise InputError("Quantidade de linhas divergente na releitura.")

        observed = {
            h: format(totals[h], ".2f") if h in totals else None
            for h in result.totais
        }
        if observed != result.totais:
            raise InputError("Totais divergentes na releitura.")
    finally:
        book.close()


def execution_zip(results):
    stream = BytesIO()
    reports = []
    used_export_names = set()
    with ZipFile(stream, "w", ZIP_DEFLATED) as archive:
        for i, result in enumerate(results, 1):
            result.arquivo_exportado = None
            if not result.erros:
                try:
                    payload = xlsx_bytes(result)
                    verify_xlsx(payload, result)
                except (InputError, ValueError, TypeError, OSError, BadZipFile) as exc:
                    detail = str(exc) if isinstance(exc, InputError) else "Valor incompatível com a exportação XLSX."
                    result.erros.append(f"Exportação não confirmada: {detail}")
                else:
                    stem = PurePosixPath(result.arquivo.replace("\\", "/")).stem
                    stem = re.sub(r"[^\w.-]+", "_", stem).strip("._")[:100] or "arquivo"
                    export_name = f"{stem}_SUPRA.xlsx"
                    if export_name in used_export_names:
                        suffix = 2
                        while f"{stem}_SUPRA_{suffix}.xlsx" in used_export_names:
                            suffix += 1
                        export_name = f"{stem}_SUPRA_{suffix}.xlsx"
                    used_export_names.add(export_name)
                    result.arquivo_exportado = f"convertidos/{export_name}"
                    archive.writestr(result.arquivo_exportado, payload)
            report = {key: value for key, value in vars(result).items() if key != "linhas"}
            report["quantidade_lancamentos"] = len(result.linhas)
            report["status"] = "erro" if result.erros else "verificado"
            report.pop("originais")
            reports.append(report)
        archive.writestr("relatorio_execucao.json", json.dumps({
            "executado_em": datetime.now(timezone.utc).isoformat(),
            "arquivos": reports,
        }, ensure_ascii=False, indent=2).encode("utf-8"))
    return stream.getvalue()
